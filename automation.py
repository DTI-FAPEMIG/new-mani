import os
import time
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import Select
from selenium.webdriver.common.action_chains import ActionChains

import config
from utils import wait_for_element, wait_and_click, find_member_pdfs, wait_and_switch_to_frame, find_and_click_in_all_frames
from excel_organizer import ExcelOrganizer

try:
    from webdriver_manager.chrome import ChromeDriverManager
except ImportError:
    ChromeDriverManager = None

class SEIAutomation:
    def __init__(self, update_status_callback=None):
        self.driver = None
        self.update_status = update_status_callback or (lambda msg: print(msg))
        
    def start_browser(self):
        self.update_status("Iniciando navegador...")
        options = webdriver.ChromeOptions()
        options.add_experimental_option('excludeSwitches', ['enable-logging'])
        
        # Usa chromedriver.exe local se existir na pasta do projeto (evita bloqueio de políticas corporativas)
        from selenium.webdriver.chrome.service import Service
        project_dir = os.path.dirname(os.path.abspath(__file__))
        local_driver_path = os.path.join(project_dir, "chromedriver.exe")
        
        if os.path.exists(local_driver_path):
            self.update_status("Usando ChromeDriver local...")
            service = Service(executable_path=local_driver_path)
            self.driver = webdriver.Chrome(service=service, options=options)
        else:
            self.update_status("ChromeDriver local não encontrado. Baixando/Verificando a versão correta da internet...")
            try:
                if ChromeDriverManager is None:
                    raise Exception("A biblioteca webdriver_manager não está instalada ou falhou ao importar.")
                service = Service(ChromeDriverManager().install())
                self.driver = webdriver.Chrome(service=service, options=options)
            except Exception as e:
                self.update_status(f"Aviso: Erro no webdriver-manager: {e}. Tentando fallback nativo do Selenium.")
                self.driver = webdriver.Chrome(options=options)
            
        self.driver.maximize_window()
        self.driver.get(config.SEI_URL)
        self.update_status("Aguardando login do usuário...")

    def post_login_routine(self):
        self.update_status("Fechando popups (ESC x3)...")
        # Enviar ESC 3 vezes para o body
        body = self.driver.find_element(By.TAG_NAME, 'body')
        for _ in range(3):
            body.send_keys(Keys.ESCAPE)
            time.sleep(0.5)

    def process_member(self, member_name: str, process_number: str, chamber_acronym: str, month_info: dict):
        if not process_number:
            self.update_status(f"Membro {member_name} não possui número de processo. Pulando.")
            return

        self.update_status(f"Processando: {member_name} - {process_number}")
        
        # Puxa os dados bancários e de pagamento para injetar no Comando de Liberação
        organizer = ExcelOrganizer(self.update_status)
        payment_data = organizer.get_member_payment_data(member_name, chamber_acronym, month_info["sigla"])
        
        # 1. Pesquisa Rápida
        try:
            self.driver.switch_to.default_content() # Garante estar fora de iframes, o SEI usa muitos iframes
            # Tentar achar o input e botão. O cabeçalho geralmente está no frame 'ifrVisualizacao' ou frame topo
            # Mas a barra de pesquisa rápida pode estar no frame principal.
            # O SEI normalmente usa 2 frames: ifrArvore e ifrVisualizacao. O menu superior fica no topo.
            
            search_input = wait_for_element(self.driver, By.ID, "txtPesquisaRapida", timeout=15)
            search_input.clear()
            search_input.send_keys(process_number)
            
            # Submeter a pesquisa
            try:
                search_button = wait_for_element(self.driver, By.CSS_SELECTOR, "span.infraAcaoBarraConjugada img[alt*='Pesquisa']", timeout=5)
                search_button.click()
            except:
                search_input.send_keys(Keys.RETURN)
                
            time.sleep(2) # Aguarda transição
        except Exception as e:
            self.update_status(f"Erro ao pesquisar o processo de {member_name}: {e}")
            return

        # O SEI carrega o processo na direita ('ifrVisualizacao') e a árvore/toolbar na esquerda ('ifrArvore' ou 'ifrConteudoVisualizacao')
        
        # 2. Verificar se está fechado e reabrir
        reabrir_xpath = (
            "//a[contains(@href, 'reabrir_processo') or contains(@href, 'processo_reabrir') "
            "or contains(@title, 'Reabrir') or @aria-label='Reabrir Processo' "
            "or img[contains(@alt, 'Reabrir') or contains(@title, 'Reabrir')]]"
        )
        if self.click_anywhere(By.XPATH, reabrir_xpath, timeout=5):
            self.update_status("Processo reaberto com sucesso.")
            time.sleep(3)
            # Voltar para o default content para garantir consistência após recarregar
            self.driver.switch_to.default_content()

        # 3. Descobrir os PDFs do membro
        current_year = datetime.now().year
        base_month_dir = os.path.join(config.BASE_DIR, "CAMARAS", str(current_year), chamber_acronym, month_info['pasta'])
        
        if not os.path.exists(base_month_dir):
            self.update_status(f"Aviso: Pasta do mês não encontrada: {base_month_dir}")
        else:
            pdf_files = find_member_pdfs(base_month_dir, member_name)
            
            if not pdf_files:
                self.update_status(f"Nenhum PDF encontrado em {base_month_dir}")
            else:
                for pdf_file in pdf_files:
                    self.upload_pdf(base_month_dir, pdf_file, month_info['sigla'])
                
        # 4. Incluir Comando de Liberação
        self.include_comando_liberacao(f"Comando de liberação {month_info['nome']}", month_info['sigla'], payment_data)
        
        # Voltar para o frame principal para o próximo processo
        self.driver.switch_to.default_content()

    def upload_pdf(self, folder_path, file_name, month_sigla):
        self.update_status(f"Anexando PDF: {file_name}")
        file_path = os.path.join(folder_path, file_name)
        doc_name = f"{os.path.splitext(file_name)[0]} {month_sigla}"
        current_date = datetime.now().strftime("%d/%m/%Y")
        
        try:
            # 1. Clicar em Incluir Documento
            time.sleep(6)
            if not self.click_anywhere(By.XPATH, "//a[contains(@href, 'documento_escolher_tipo') or img[contains(@alt, 'Incluir Documento')]]", timeout=10):
                self.update_status("Erro: Botão Incluir Documento não encontrado!")
                return
            
            # 2. Selecionar tipo "Externo" via teclado
            if not self.type_and_select_document_type("Externo", timeout=10):
                self.update_status("Erro: Opção 'Externo' não encontrada!")
                return
            
            # 3. Achar o frame onde o formulário de documento externo carregou
            if not self._switch_to_frame_with_element("selSerie", timeout=15):
                self.update_status("Erro: formulário de documento externo não carregou!")
                return
            
            # 4. Preencher o formulário
            tipo_select = wait_for_element(self.driver, By.ID, "selSerie", timeout=10)
            Select(tipo_select).select_by_visible_text("Documento")
            
            data_input = self.driver.find_element(By.ID, "txtDataElaboracao")
            data_input.clear()
            data_input.send_keys(current_date)
            data_input.send_keys(Keys.TAB)
            
            nato_radio = self.driver.find_element(By.ID, "optNato")
            if not nato_radio.is_selected():
                self.driver.execute_script("arguments[0].click();", nato_radio)
            
            nome_arvore = self.driver.find_element(By.ID, "txtNomeArvore")
            nome_arvore.clear()
            nome_arvore.send_keys(doc_name)
            
            publico_radio = self.driver.find_element(By.ID, "optPublico")
            self.driver.execute_script("arguments[0].click();", publico_radio)
            
            # Anexar Arquivo - Torna visível caso esteja oculto e dispara os eventos change/input
            file_input = wait_for_element(self.driver, By.ID, "filArquivo", timeout=10)
            self.driver.execute_script(
                "arguments[0].style.display = 'block'; "
                "arguments[0].style.opacity = '1'; "
                "arguments[0].style.visibility = 'visible'; "
                "arguments[0].style.height = 'auto'; "
                "arguments[0].style.width = 'auto';", 
                file_input
            )
            time.sleep(0.5)
            
            file_input.send_keys(file_path)
            time.sleep(1)
            
            # Disparar eventos para forçar o SEI a processar o arquivo anexado
            self.driver.execute_script(
                "arguments[0].dispatchEvent(new Event('change', { bubbles: true })); "
                "arguments[0].dispatchEvent(new Event('input', { bubbles: true }));", 
                file_input
            )
            time.sleep(2) # Aguardar processamento do arquivo
            
            salvar_btn = wait_for_element(self.driver, By.ID, "btnSalvar", timeout=10)
            self.driver.execute_script("arguments[0].scrollIntoView(true);", salvar_btn)
            time.sleep(0.5)
            self.driver.execute_script("arguments[0].click();", salvar_btn)
            
            # 5. Aguardar o upload e voltar à raiz do processo
            time.sleep(4)
            self.driver.switch_to.default_content()
            
            # Clicar no número do processo na árvore para voltar à visualização principal
            # Isso garante que o botão "Incluir Documento" fique disponível novamente
            try:
                if find_and_click_in_all_frames(self.driver, By.CSS_SELECTOR, "a.linkProcesso, a[href*='arvore_visualizar']"):
                    time.sleep(1)
            except:
                pass
            
        except Exception as e:
            self.update_status(f"Erro ao fazer upload do PDF {file_name}: {e}!")
            self.driver.switch_to.default_content()

    def include_comando_liberacao(self, doc_name, month_sigla, payment_data=None):
        self.update_status("Incluindo Comando de Liberação...")
        try:
            # 1. Clicar em Incluir Documento
            time.sleep(6)
            if not self.click_anywhere(By.XPATH, "//a[contains(@href, 'documento_escolher_tipo') or img[contains(@alt, 'Incluir Documento')]]", timeout=10):
                self.update_status("Erro: Botão Incluir Documento não encontrado!")
                return
            
            # 2. Selecionar "Comando de liberação" via teclado
            if not self.type_and_select_document_type("Comando de liberação", timeout=10):
                self.update_status("Erro: Opção 'Comando de liberação' não encontrada!")
                return
            
            # 3. Achar o frame onde o formulário carregou
            if not self._switch_to_frame_with_element("txtNomeArvore", timeout=15):
                self.update_status("Erro: formulário de Comando de Liberação não encontrado!")
                return
            
            # 4. Preencher formulário
            try:
                desc_input = self.driver.find_element(By.ID, "txtDescricao")
                desc_input.send_keys(config.DESCRICAO_COMANDO)
            except:
                pass

            nome_arvore = self.driver.find_element(By.ID, "txtNomeArvore")
            nome_arvore.clear()
            nome_arvore.send_keys(month_sigla)
            
            # Nível Restrito
            try:
                restrito_radio = wait_for_element(self.driver, By.ID, "optRestrito", timeout=5)
                self.driver.execute_script("arguments[0].scrollIntoView(true);", restrito_radio)
                time.sleep(0.3)
                self.driver.execute_script("arguments[0].click();", restrito_radio)
            except:
                pass
            
            # Hipótese Legal
            try:
                hipotese_select = wait_for_element(self.driver, By.ID, "selHipoteseLegal", timeout=8)
                self.driver.execute_script("arguments[0].scrollIntoView(true);", hipotese_select)
                time.sleep(0.3)
                select_obj = Select(hipotese_select)
                for option in select_obj.options:
                    if "Pessoal" in option.text or "pessoal" in option.text:
                        select_obj.select_by_visible_text(option.text)
                        break
            except:
                pass
            
            # 5. Salvar
            salvar_btn = wait_for_element(self.driver, By.ID, "btnSalvar", timeout=5)
            self.driver.execute_script("arguments[0].scrollIntoView(true);", salvar_btn)
            
            # Guardar os handles atuais antes de clicar no Salvar
            old_handles = self.driver.window_handles
            self.driver.execute_script("arguments[0].click();", salvar_btn)
            
            # 6. Preenchimento automático no editor (se houver dados do membro)
            if payment_data:
                self.update_status("Aguardando janela do editor abrir...")
                # Esperar a nova janela abrir
                for _ in range(30):
                    if len(self.driver.window_handles) > len(old_handles):
                        break
                    time.sleep(0.5)
                
                new_handles = self.driver.window_handles
                if len(new_handles) > len(old_handles):
                    self.driver.switch_to.window(new_handles[-1])
                    self.update_status("Aguardando o motor de texto (CKEditor) carregar...")
                    
                    # Espera ativa pelo CKEditor
                    ckeditor_ready = False
                    for _ in range(15):
                        try:
                            ready = self.driver.execute_script("return (typeof CKEDITOR !== 'undefined' && Object.keys(CKEDITOR.instances).length > 0);")
                            if ready:
                                ckeditor_ready = True
                                break
                        except:
                            pass
                        time.sleep(1)
                    
                    if ckeditor_ready:
                        self.update_status("Aguardando carregamento completo do editor (3s)...")
                        time.sleep(3)
                        
                        self.update_status("Injetando texto no Comando de Liberação...")
                        # Montar HTML
                        html_content = f'''
                        <p>Solicitamos o pagamento para o membro da Câmara de Avaliação de Projetos:</p>
                        <p>Nome: {payment_data.get('nome', '')}<br>
                        CPF: {payment_data.get('cpf', '')}<br>
                        PIS/PASEP: {payment_data.get('pis_pasep', '')}<br>
                        Conta Bancária: {payment_data.get('dados_bancarios', '')}<br>
                        Valor sem retenção INSS: R$ {payment_data.get('valor_bruto_total', '')}<br>
                        Contribuição Patronal (20%): R$ {payment_data.get('percentual_20', '')}</p>
                        '''
                        
                        js_code = f"""
                        var keys = Object.keys(CKEDITOR.instances);
                        var targetEditor = null;
                        
                        // 1. Procura o editor que contém o texto padrão do SEI
                        for (var i = 0; i < keys.length; i++) {{
                            var ed = CKEDITOR.instances[keys[i]];
                            if (ed.getData().indexOf('DIGITE SEU TEXTO AQUI') !== -1) {{
                                targetEditor = ed;
                                break;
                            }}
                        }}
                        
                        // 2. Fallback: pega o editor de ID 'txaTexto' ou o último carregado
                        if (!targetEditor) {{
                            if (CKEDITOR.instances['txaTexto']) {{
                                targetEditor = CKEDITOR.instances['txaTexto'];
                            }} else {{
                                targetEditor = CKEDITOR.instances[keys[keys.length - 1]];
                            }}
                        }}
                        
                        if (targetEditor) {{
                            targetEditor.setData(`{html_content}`);
                            targetEditor.updateElement();
                            return "ok";
                        }}
                        return "erro: nenhum editor válido encontrado";
                        """
                        try:
                            res = self.driver.execute_script(js_code)
                            if res == "ok":
                                self.update_status("Texto injetado. Focando no editor e aguardando 2s...")
                                time.sleep(2)
                                
                                # Tenta encontrar o iframe do editor para focar nele antes de mandar o atalho
                                try:
                                    editor_iframe = self.driver.find_element(By.CSS_SELECTOR, "iframe.cke_wysiwyg_frame")
                                    editor_iframe.click()
                                except:
                                    # Fallback: clica no body principal se o iframe não for encontrado
                                    body = self.driver.find_element(By.TAG_NAME, 'body')
                                    body.click()
                                
                                time.sleep(1)
                                self.update_status("Pressionando Ctrl+Alt+S para salvar...")
                                
                                # Envia o atalho Ctrl+Alt+S com ActionChains (mais confiável para combinações)
                                actions = ActionChains(self.driver)
                                actions.key_down(Keys.CONTROL).key_down(Keys.ALT).send_keys('s').key_up(Keys.ALT).key_up(Keys.CONTROL).perform()
                                
                                self.update_status("Aguardando 5s para o SEI processar o salvamento...")
                                time.sleep(5) # Aguarda o salvamento ser concluído no servidor com folga
                                
                                # Fecha a janela extra do editor de forma segura via driver
                                self.driver.close()
                            else:
                                self.update_status("Aviso: Falha ao injetar via JS.")
                        except Exception as ex:
                            self.update_status(f"Erro ao injetar texto/salvar no editor: {ex}")
                    else:
                        self.update_status("Aviso: CKEditor não carregou a tempo.")
                    
                    # Voltar para a principal independentemente do que aconteceu
                    self.driver.switch_to.window(old_handles[-1])
                else:
                    self.update_status("Aviso: A janela extra do editor não foi detectada. O bloqueador de pop-up pode estar ativo.")
            
            time.sleep(2)
            self.driver.switch_to.default_content()
            
        except Exception as e:
            self.update_status(f"Erro ao incluir comando de liberação: {e}")
            self.driver.switch_to.default_content()

    def switch_to_tree_frame(self):
        """
        Switches to the frame containing the process tree and toolbar.
        In standard SEI, this is 'ifrArvore' at the root level.
        In some customized SEI versions (like recent SEI MG), it is 'ifrConteudoVisualizacao' nested inside 'ifrVisualizacao'.
        """
        self.driver.switch_to.default_content()
        
        # Tentativa 1: Layout clássico (ifrArvore na raiz)
        try:
            wait_and_switch_to_frame(self.driver, "ifrArvore", timeout=3)
            return True
        except:
            pass
            
        # Tentativa 2: Layout aninhado (ifrVisualizacao -> ifrConteudoVisualizacao)
        self.driver.switch_to.default_content()
        try:
            wait_and_switch_to_frame(self.driver, "ifrVisualizacao", timeout=3)
            wait_and_switch_to_frame(self.driver, "ifrConteudoVisualizacao", timeout=3)
            return True
        except:
            pass
            
        self.update_status("Aviso: Não foi possível localizar o frame da árvore (ifrArvore ou ifrConteudoVisualizacao).")
        return False

    def click_anywhere(self, by, value, timeout=10):
        """
        Attempts to click an element by searching all nested frames until timeout.
        """
        end_time = time.time() + timeout
        while time.time() < end_time:
            self.driver.switch_to.default_content()
            if find_and_click_in_all_frames(self.driver, by, value):
                return True
            time.sleep(1)
        return False
        
    def _switch_to_frame_with_element(self, element_id, timeout=15):
        """
        Vasculha todos os iframes até encontrar o que contém o element_id.
        Mantém o driver posicionado nesse frame e retorna True.
        """
        end_time = time.time() + timeout
        while time.time() < end_time:
            self.driver.switch_to.default_content()
            if self._find_frame_with_id(element_id):
                return True
            time.sleep(1)
        return False
    
    def _find_frame_with_id(self, element_id):
        """Recursively searches frames for element_id. Returns True and stays in the frame if found."""
        try:
            el = self.driver.find_element(By.ID, element_id)
            if el.is_displayed():
                return True
        except:
            pass
        
        frames = self.driver.find_elements(By.TAG_NAME, "iframe")
        for frame in frames:
            try:
                self.driver.switch_to.frame(frame)
                if self._find_frame_with_id(element_id):
                    return True
                self.driver.switch_to.parent_frame()
            except:
                try:
                    self.driver.switch_to.parent_frame()
                except:
                    pass
        return False

    def _find_txtFiltro_in_frames(self):
        """
        Recursively searches all frames for the txtFiltro element.
        Returns True (and driver stays in that frame) if found.
        """
        try:
            el = self.driver.find_element(By.ID, "txtFiltro")
            if el.is_displayed():
                return True
        except:
            pass
        
        frames = self.driver.find_elements(By.TAG_NAME, "iframe")
        for frame in frames:
            try:
                self.driver.switch_to.frame(frame)
                if self._find_txtFiltro_in_frames():
                    return True
                self.driver.switch_to.parent_frame()
            except:
                try:
                    self.driver.switch_to.parent_frame()
                except:
                    pass
        return False

    def type_and_select_document_type(self, doc_type, timeout=10):
        """
        Interage diretamente com o campo txtFiltro via Selenium e clica na opção correspondente,
        garantindo estabilidade sem depender do foco do sistema operacional.
        """
        # Aguarda o txtFiltro aparecer em qualquer frame da página
        end_time = time.time() + timeout
        found = False
        while time.time() < end_time:
            self.driver.switch_to.default_content()
            if self._find_txtFiltro_in_frames():
                found = True
                break
            time.sleep(1)
        
        if not found:
            self.update_status(f"Erro: campo txtFiltro não carregou para '{doc_type}'!")
            return False
        
        try:
            # Já estamos no frame do txtFiltro, então localizamos o campo
            txt_filtro = self.driver.find_element(By.ID, "txtFiltro")
            
            # Rola para garantir que o elemento está visível, limpa e clica
            self.driver.execute_script("arguments[0].scrollIntoView(true);", txt_filtro)
            txt_filtro.clear()
            txt_filtro.click()
            time.sleep(0.5)
            
            # Envia o texto diretamente para o input HTML (livre de instabilidades de OS)
            txt_filtro.send_keys(doc_type)
            self.update_status(f"Digitado '{doc_type}' no filtro. Aguardando filtragem...")
            time.sleep(2.0)  # Aguarda o SEI filtrar a tabela (um pouco mais de tempo)
            
            clicked = False
            # O SEI tem uma tabela de documentos. Vamos buscar todos os links da página
            links = self.driver.find_elements(By.TAG_NAME, "a")
            
            # Tenta encontrar o link com o texto exato ou parcial
            for link in links:
                try:
                    if link.is_displayed():
                        text = link.text.strip().lower()
                        if text and doc_type.lower() in text:
                            self.driver.execute_script("arguments[0].scrollIntoView(true);", link)
                            self.driver.execute_script("arguments[0].click();", link)
                            clicked = True
                            break
                except:
                    pass
                    
            if not clicked:
                self.update_status("Link com texto não encontrado, tentando clicar no primeiro link visível da tabela...")
                # Tenta pegar o primeiro link visível dentro de qualquer tabela
                table_links = self.driver.find_elements(By.CSS_SELECTOR, "table tr a")
                for link in table_links:
                    try:
                        if link.is_displayed():
                            self.driver.execute_script("arguments[0].scrollIntoView(true);", link)
                            self.driver.execute_script("arguments[0].click();", link)
                            clicked = True
                            break
                    except:
                        pass
            
            if not clicked:
                self.update_status("Nenhum link pôde ser clicado. Tentando o fallback de teclado.")
                txt_filtro.send_keys(Keys.TAB)
                time.sleep(0.5)
                self.driver.switch_to.active_element.send_keys(Keys.ENTER)
                
            time.sleep(1.5)
            return True
            
        except Exception as e:
            self.update_status(f"Erro ao interagir com txtFiltro: {e}")
            return False
        
    def close(self):
        if self.driver:
            self.driver.quit()
