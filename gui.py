import flet as ft
import sys
import config
from excel_reader import ExcelReader

class MANIGUI:
    def __init__(self, page: ft.Page, start_automation_callback):
        self.page = page
        self.start_automation_callback = start_automation_callback
        
        self.page.title = "SEI MG Automation Tool"
        self.page.window.width = 900
        self.page.window.height = 650
        

        # Theme setup
        self.page.theme_mode = ft.ThemeMode.DARK
        self.page.padding = 30

        # Build UI elements
        self.build_ui()

    def build_ui(self):
        # Header
        header = ft.Text(
            "MANI",
            size=28,
            weight=ft.FontWeight.BOLD,
            color=ft.Colors.BLUE_200
        )
        
        # Radio Buttons for Mode
        self.mode_radio = ft.RadioGroup(
            content=ft.Row([
                ft.Radio(value=op["value"], label=op["label"], disabled=op["disabled"]) 
                for op in config.OPCOES_MODO
            ]),
            value="mani"
        )
        
        # Chamber Dropdown
        chamber_options = [ft.dropdown.Option(key, f"{key} - {config.CAMARAS[key]}") for key in config.CAMARAS]
        self.chamber_dropdown = ft.Dropdown(
            label="Selecione a Câmara",
            options=chamber_options,
            width=700,
            on_select=self.validate_inputs
        )
        
        # Month Dropdown
        month_options = [ft.dropdown.Option(str(m["numero"]), f"Mês {m['numero']:02d} - {m['nome']}") for m in config.MESES]
        self.month_dropdown = ft.Dropdown(
            label="Selecione o Mês",
            options=month_options,
            width=700,
            on_select=self.validate_inputs
        )
        
        # Checkbox "All Names"
        self.all_names_checkbox = ft.Checkbox(
            label="Rodar automação para todos os nomes",
            value=True
        )
        
        # Run Button
        self.run_button = ft.ElevatedButton(
            content="Iniciar Automação",
            icon="play_arrow",
            disabled=True,
            on_click=self.on_run_click,
            style=ft.ButtonStyle(
                color=ft.Colors.WHITE,
                bgcolor=ft.Colors.BLUE_700,
            )
        )
        
        # Status Text
        self.status_text = ft.Text("", color=ft.Colors.YELLOW)

        # Assemble main view
        self.page.add(
            ft.Column([
                header,
                ft.Divider(height=30, color=ft.Colors.TRANSPARENT),
                ft.Text("Modo de Operação:", weight=ft.FontWeight.W_600),
                self.mode_radio,
                ft.Divider(height=20, color=ft.Colors.TRANSPARENT),
                self.chamber_dropdown,
                ft.Divider(height=10, color=ft.Colors.TRANSPARENT),
                self.month_dropdown,
                ft.Divider(height=10, color=ft.Colors.TRANSPARENT),
                self.all_names_checkbox,
                ft.Divider(height=30, color=ft.Colors.TRANSPARENT),
                self.run_button,
                ft.Divider(height=20, color=ft.Colors.TRANSPARENT),
                self.status_text
            ], horizontal_alignment=ft.CrossAxisAlignment.CENTER)
        )

    def validate_inputs(self, e=None):
        if self.chamber_dropdown.value and self.month_dropdown.value:
            self.run_button.disabled = False
        else:
            self.run_button.disabled = True
        self.page.update()

    def update_status(self, text):
        self.status_text.value = text
        self.page.update()

    def on_run_click(self, e):
        chamber_acronym = self.chamber_dropdown.value
        month_num = int(self.month_dropdown.value)
        
        # Get Month info dictionary
        month_info = next((m for m in config.MESES if m["numero"] == month_num), None)
        
        self.update_status(f"Lendo planilha para {chamber_acronym}...")
        
        excel = ExcelReader(config.EXCEL_FILE_PATH)
        data = excel.get_sheet_data(chamber_acronym)
        
        if data is None:
            self.update_status("Erro: Não foi possível ler os dados da planilha para a câmara selecionada.")
            return
            
        if len(data) == 0:
            self.update_status("Nenhum dado encontrado na aba selecionada.")
            return

        if not self.all_names_checkbox.value:
            self.show_member_selection_dialog(data, chamber_acronym, month_info)
        else:
            self.start_automation_callback(data, chamber_acronym, month_info, self.update_status)
            
    def show_member_selection_dialog(self, data, chamber_acronym, month_info):
        checkboxes = []
        for index, row in enumerate(data):
            cb = ft.Checkbox(label=f"{row['nome']} (Proc: {row['processo']})", value=False, data=row)
            checkboxes.append(cb)
            
        def select_all(e):
            for cb in checkboxes:
                cb.value = True
            self.page.update()
            
        def confirm_selection(e):
            selected_data = [cb.data for cb in checkboxes if cb.value]
            dialog.open = False
            self.page.update()
            
            if not selected_data:
                self.update_status("Nenhum membro selecionado. Automação cancelada.")
                return
                
            self.start_automation_callback(selected_data, chamber_acronym, month_info, self.update_status)
            
        def cancel_selection(e):
            dialog.open = False
            self.update_status("Seleção cancelada.")
            self.page.update()
            
        list_view = ft.ListView(controls=checkboxes, height=300, spacing=5)
        
        dialog = ft.AlertDialog(
            title=ft.Text("Selecione os Membros"),
            content=ft.Container(
                content=ft.Column([
                    ft.ElevatedButton("Selecionar Todos", on_click=select_all),
                    ft.Divider(),
                    list_view
                ]),
                width=400,
                height=400
            ),
            actions=[
                ft.TextButton("Confirmar", on_click=confirm_selection),
                ft.TextButton("Cancelar", on_click=cancel_selection)
            ],
            actions_alignment=ft.MainAxisAlignment.END,
            modal=True
        )
        
        self.page.overlay.append(dialog)
        dialog.open = True
        self.page.update()




