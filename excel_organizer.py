import os
import openpyxl
import xlwings as xw
from config import DADOS_MEMBROS_PATH, EXCEL_FILE_PATH
import tkinter as tk
from tkinter import messagebox

class ExcelOrganizer:
    def __init__(self, update_status_callback):
        self.update_status = update_status_callback

    def _load_member_data(self, month_acronym):
        self.update_status(f"Carregando banco de dados de membros (Mês: {month_acronym})...")
        try:
            wb_dados = openpyxl.load_workbook(DADOS_MEMBROS_PATH, data_only=True)
            
            if month_acronym not in wb_dados.sheetnames:
                self.update_status(f"Erro: Aba '{month_acronym}' não encontrada em DADOS MEMBROS DE CAMARA.xlsx")
                wb_dados.close()
                return None
                
            sheet_dados = wb_dados[month_acronym]
            
            member_db = {}
            current_row = 2
            while True:
                name_val = sheet_dados.cell(row=current_row, column=4).value # Col D = Name
                
                if name_val is None or str(name_val).strip() == "":
                    if sheet_dados.cell(row=current_row+1, column=4).value is None:
                        break
                    else:
                        current_row += 1
                        continue
                
                nome = str(name_val).strip()
                processo = sheet_dados.cell(row=current_row, column=5).value # Col E
                cpf = sheet_dados.cell(row=current_row, column=6).value      # Col F
                pis = sheet_dados.cell(row=current_row, column=7).value      # Col G
                conta = sheet_dados.cell(row=current_row, column=8).value    # Col H
                
                member_db[nome] = {
                    "processo": str(processo).strip() if processo else "",
                    "cpf": str(cpf).strip() if cpf else "",
                    "pis": str(pis).strip() if pis else "",
                    "conta": str(conta).strip() if conta else ""
                }
                current_row += 1
                
            wb_dados.close()
            return member_db
        except Exception as e:
            self.update_status(f"Erro ao ler banco de dados: {e}")
            return None

    def process(self, selected_members_data, chamber_acronym, month_acronym):
        member_db = self._load_member_data(month_acronym)
        if member_db is None:
            return

        selected_names = [m["nome"] for m in selected_members_data]

        self.update_status("Abrindo CONTROLE DE PAGAMENTO pelo Excel (pode demorar alguns segundos)...")
        
        # Uso do xlwings previne a quebra das planilhas .xlsm com macros/formulas ao salvar
        app = xw.App(visible=False)
        try:
            wb_controle = app.books.open(EXCEL_FILE_PATH)
            
            chamber_sheets = []
            for sheet in wb_controle.sheets:
                clean_name = sheet.name.strip()
                if clean_name.startswith(f"{chamber_acronym}-"):
                    suffix = clean_name.replace(f"{chamber_acronym}-", "")
                    if suffix.isdigit():
                        chamber_sheets.append(sheet)
                        
            main_sheet = next((s for s in chamber_sheets if s.name.strip() == f"{chamber_acronym}-1"), None)
            
            if not main_sheet:
                self.update_status(f"Aba principal {chamber_acronym}-1 não encontrada!")
                wb_controle.close()
                return
                
            self.update_status(f"Inserindo fórmulas dinâmicas para {len(selected_names)} membros...")
            
            current_row = 4
            while True:
                name_cell = main_sheet.range(f"B{current_row}").value
                if name_cell is None or str(name_cell).strip() == "":
                    break
                    
                nome = str(name_cell).strip()
                
                if nome in selected_names:
                    # 1. Preencher PROCV diretamente da base
                    db_info = member_db.get(nome, None)
                    if db_info:
                        main_sheet.range(f"S{current_row}").value = db_info["processo"]
                        main_sheet.range(f"T{current_row}").value = db_info["cpf"]
                        main_sheet.range(f"U{current_row}").value = db_info["conta"]
                        main_sheet.range(f"V{current_row}").value = db_info["pis"]
                    else:
                        self.update_status(f"Aviso: {nome} não encontrado no BD de membros.")
                    
                    # 2. Criar fórmula dinâmica do Excel para a Coluna X (Total)
                    # Exemplo: =SUM('CAG-1'!A4, 'CAG-2'!A4) + R4
                    sum_args = []
                    for c_sheet in chamber_sheets:
                        # Precisamos procurar o nome na aba equivalente para saber qual linha é
                        # Se os membros estiverem na mesma ordem em todas as abas, ótimo, mas vamos procurar:
                        c_row = 4
                        found = False
                        while True:
                            c_name = c_sheet.range(f"B{c_row}").value
                            if c_name is None or str(c_name).strip() == "":
                                break
                            if str(c_name).strip() == nome:
                                sum_args.append(f"'{c_sheet.name}'!A{c_row}")
                                found = True
                                break
                            c_row += 1
                    
                    # Constrói a fórmula
                    if sum_args:
                        sum_formula = f"=SUM({','.join(sum_args)})"
                        # Soma a Coluna R (SAP) do main_sheet (tratando possível vazio como 0 na fórmula ou somando direto)
                        # A fórmula completa seria: =SUM(...) + N(R4)  # N() converte texto vazio pra 0
                        formula_x = f"{sum_formula} + N(R{current_row})"
                        
                        # Atribui a fórmula (xlwings lida com a tradução automática pro idioma local usando .formula)
                        main_sheet.range(f"X{current_row}").formula = formula_x
                    
                    # 3. Fórmula de 20% (Col Y)
                    main_sheet.range(f"Y{current_row}").formula = f"=ROUND(X{current_row} * 0.20, 2)"
                    
                current_row += 1
                
            self.update_status("Salvando planilha com Segurança VBA...")
            wb_controle.save()
            self.update_status("Planilha salva com sucesso!")
            
        except Exception as e:
            import traceback
            traceback.print_exc()
            self.update_status(f"Erro ao salvar planilha: {e}")
        finally:
            # Garante que o Excel em background seja fechado
            if 'wb_controle' in locals():
                try:
                    wb_controle.close()
                except:
                    pass
            app.quit()
            
            # Show Tkinter popup
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            messagebox.showinfo(
                "Concluído", 
                "A planilha foi organizada e as fórmulas foram aplicadas com sucesso!", 
                parent=root
            )
            root.destroy()

    def get_member_payment_data(self, nome, chamber_acronym, month_acronym):
        """
        Retorna os dados bancários, CPF, PIS e calcula os valores totais 
        do membro para ser injetado no Comando de Liberação.
        """
        # 1. Puxa do Banco de Dados
        member_db = self._load_member_data(month_acronym)
        if not member_db:
            return None
            
        db_info = member_db.get(nome, None)
        if not db_info:
            return None
            
        # 2. Calcula Total acessando as abas
        total_val = 0.0
        
        try:
            wb_controle = openpyxl.load_workbook(EXCEL_FILE_PATH, data_only=True)
            chamber_sheets = []
            for s in wb_controle.sheetnames:
                clean_name = s.strip()
                if clean_name.startswith(f"{chamber_acronym}-"):
                    suffix = clean_name.replace(f"{chamber_acronym}-", "")
                    if suffix.isdigit():
                        chamber_sheets.append(s)
            
            # Soma todas as abas
            for c_sheet_name in chamber_sheets:
                c_sheet = wb_controle[c_sheet_name]
                c_row = 4
                while True:
                    c_name = c_sheet.cell(row=c_row, column=2).value
                    if c_name is None or str(c_name).strip() == "":
                        break
                    if str(c_name).strip() == nome:
                        # Achou na aba, soma a Coluna A
                        a_val = c_sheet.cell(row=c_row, column=1).value
                        if a_val:
                            try:
                                total_val += float(a_val)
                            except ValueError:
                                pass
                        
                        # Se for a aba 1, soma também o SAP (Col R)
                        if c_sheet_name.strip() == f"{chamber_acronym}-1":
                            r_val = c_sheet.cell(row=c_row, column=18).value
                            if r_val:
                                try:
                                    total_val += float(r_val)
                                except ValueError:
                                    pass
                        break
                    c_row += 1
            wb_controle.close()
        except Exception as e:
            self.update_status(f"Aviso: Erro ao calcular valor em memória: {e}")
            
        vinte_porcento = round(total_val * 0.20, 2)
        
        return {
            "nome": nome,
            "cpf": db_info.get("cpf", ""),
            "pis_pasep": db_info.get("pis", ""),
            "dados_bancarios": db_info.get("conta", ""),
            "valor_bruto_total": f"{total_val:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
            "percentual_20": f"{vinte_porcento:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        }
