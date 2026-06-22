import flet as ft
from gui import MANIGUI
from automation import SEIAutomation
from excel_organizer import ExcelOrganizer
import threading

def main(page: ft.Page):
    app_gui = None
    
    def start_automation_flow(data, chamber_acronym, month_info, update_status_callback):
        mode = app_gui.mode_radio.value
        
        if mode == "organizar":
            # Flow: Organizar Planilha
            organizer = ExcelOrganizer(update_status_callback)
            
            def run_organizer():
                try:
                    month_acronym = month_info["sigla"]
                    organizer.process(data, chamber_acronym, month_acronym)
                except Exception as e:
                    import traceback
                    update_status_callback(f"❌ Erro: {e}\n{traceback.format_exc()}")
                    
            threading.Thread(target=run_organizer, daemon=True).start()
            
        else:
            # Flow: MANI
            automation_bot = SEIAutomation(update_status_callback)
            
            def run_mani():
                try:
                    update_status_callback("⏳ Iniciando navegador Chrome...")
                    automation_bot.start_browser()
                    update_status_callback("✅ Chrome aberto. Faça o login no SEI.")
                    
                    def continue_after_login():
                        update_status_callback("▶ Continuando automação após login...")
                        automation_bot.post_login_routine()
                        
                        for i, row in enumerate(data, 1):
                            update_status_callback(f"[{i}/{len(data)}] Processando: {row['nome']}...")
                            automation_bot.process_member(row['nome'], row['processo'], chamber_acronym, month_info)
                            
                        update_status_callback("✅ Automação finalizada com sucesso!")
                        
                        # Popup final
                        import tkinter as tk
                        from tkinter import messagebox
                        root2 = tk.Tk()
                        root2.withdraw()
                        root2.attributes('-topmost', True)
                        messagebox.showinfo(
                            "Concluído", 
                            "A automação do MANI processou todos os nomes da planilha com sucesso!", 
                            parent=root2
                        )
                        root2.destroy()

                    # Exibe modal de Tkinter pedindo login (bloqueia essa thread até clicar em OK)
                    import tkinter as tk
                    from tkinter import messagebox
                    
                    # Criar janela root oculta para mostrar o popup por cima de tudo
                    root = tk.Tk()
                    root.withdraw()
                    root.attributes('-topmost', True) # Garante que fica sobreposta a todas as janelas
                    
                    messagebox.showinfo(
                        "Ação Necessária", 
                        "Por favor, faça o login no SEI na janela do navegador Chrome que foi aberta.\n\nDepois de logar com sucesso, clique em OK abaixo para iniciar o processamento.", 
                        parent=root
                    )
                    
                    root.destroy()
                    
                    # Após clicar em OK, continua
                    continue_after_login()
                    
                except Exception as e:
                    import traceback
                    update_status_callback(f"❌ Erro: {e}\n{traceback.format_exc()}")
                    
            # Start thread
            threading.Thread(target=run_mani, daemon=True).start()

    app_gui = MANIGUI(page, start_automation_flow)

if __name__ == "__main__":
    ft.app(target=main)
