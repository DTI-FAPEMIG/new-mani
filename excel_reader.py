import openpyxl
from typing import List, Dict, Optional

class ExcelReader:
    def __init__(self, file_path: str):
        self.file_path = file_path
        
    def get_sheet_data(self, chamber_acronym: str) -> Optional[List[Dict[str, str]]]:
        """
        Reads the specified sheet (e.g. 'CAG-1') and extracts names and process numbers.
        Returns a list of dictionaries with 'nome' and 'processo'.
        """
        try:
            wb = openpyxl.load_workbook(self.file_path, data_only=True)
        except Exception as e:
            print(f"Error opening Excel file {self.file_path}: {e}")
            return None
            
        target_sheet = f"{chamber_acronym}-1"
        
        if target_sheet not in wb.sheetnames:
            print(f"Sheet {target_sheet} not found in {self.file_path}")
            return None
            
        sheet = wb[target_sheet]
        
        data = []
        # Leitura começa na linha 4
        current_row = 4
        
        while True:
            # Coluna B é 2 (nome do membro)
            name_cell = sheet.cell(row=current_row, column=2).value
            
            # Se a célula estiver vazia (ou contiver apenas espaços), termina o loop
            if name_cell is None or str(name_cell).strip() == "":
                break
                
            # Coluna S é 19 (número do processo)
            process_cell = sheet.cell(row=current_row, column=19).value
            
            data.append({
                "nome": str(name_cell).strip(),
                "processo": str(process_cell).strip() if process_cell else ""
            })
            
            current_row += 1
            
        wb.close()
        return data
