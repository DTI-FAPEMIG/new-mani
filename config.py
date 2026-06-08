import os

# --- CAMARAS ---
# Dicionário mapeando a sigla da câmara para o nome da pasta correspondente
CAMARAS = {
    "CAL": "Câmara de Ciência, Engenharia e Tecnologia de Alimentos",
    "CFL": "Câmara de Engenharia Florestal e Recursos Florestais",
    "CAG": "Câmara de Agronomia e Engenharia Agrícola",
    "CB I": "Câmara de Ciências Biológicas I",
    "CB II": "Câmara de Ciências Biológicas II",
    "CBTEC I": "Câmara de Biotecnologia I",
    "CBTEC II": "Câmara de Biotecnologia II",
    "CLA": "Câmara de Letras, Linguística e Artes",
    "CHS": "Câmara de Humanas e Sociais",
    "CEDU": "Câmara de Educação",
    "CZT": "Câmara de Zootecnia, Recursos Pesqueiros e Engenharia de Pesca",
    "CVT": "Câmara de Medicina Veterinária e Ciência e Tecnologia de Alimentos de Origem Animal",
    "CACE": "Câmara de Administração, Contabilidade e Economia",
    "CSA I": "Câmara de Ciências Sociais Aplicadas I",
    "CSA II": "Câmara de Ciências Sociais Aplicadas II",
    "ENG I": "Câmara de Engenharias I",
    "ENG II": "Câmara de Engenharias II",
    "ENG III": "Câmara de Engenharias III",
    "ENG IV": "Câmara de Engenharias IV",
    "CENS": "Câmara de Enfermagem, Nutrição e Saúde Coletiva",
    "CMFO": "Câmara de Medicina, Farmácia e Odontologia",
    "CEFTO": "Câmara de Educação Física, Fonoaudiologia, Fisioterapia e Terapia Ocupacional",
    "CME": "Câmara de Matemática e Estatística",
    "CFA": "Câmara de Física e Astronomia",
    "CQUI": "Câmara de Química",
    "CCOMP": "Câmara de Ciência e Engenharia da Computação",
    "CBIOD": "Câmara de Biodiversidade",
    "CGEO": "Câmara de Geociências",
    "CIN I": "Câmara de Inovação I",
    "CIN II": "Câmara de Inovação II ",
    "CIN III": "Câmara de Inovação III ",
    "CIN IV": "Câmara de Inovação IV",
    "INTER I": "Câmara Interdisciplinar I",
    "INTER II": "Câmara Interdisciplinar II",
    "CEPP": "Câmara de Políticas Públicas"
}

# --- MESES ---
# Lista de dicionários para os meses (número, nome, sigla e nome da pasta)
MESES = [
    {"numero": 1, "nome": "JANEIRO", "sigla": "JAN", "pasta": "01-JANEIRO"},
    {"numero": 2, "nome": "FEVEREIRO", "sigla": "FEV", "pasta": "02-FEVEREIRO"},
    {"numero": 3, "nome": "MARCO", "sigla": "MAR", "pasta": "03-MARCO"},
    {"numero": 4, "nome": "ABRIL", "sigla": "ABR", "pasta": "04-ABRIL"},
    {"numero": 5, "nome": "MAIO", "sigla": "MAI", "pasta": "05-MAIO"},
    {"numero": 6, "nome": "JUNHO", "sigla": "JUN", "pasta": "06-JUNHO"},
    {"numero": 7, "nome": "JULHO", "sigla": "JUL", "pasta": "07-JULHO"},
    {"numero": 8, "nome": "AGOSTO", "sigla": "AGO", "pasta": "08-AGOSTO"},
    {"numero": 9, "nome": "SETEMBRO", "sigla": "SET", "pasta": "09-SETEMBRO"},
    {"numero": 10, "nome": "OUTUBRO", "sigla": "OUT", "pasta": "10-OUTUBRO"},
    {"numero": 11, "nome": "NOVEMBRO", "sigla": "NOV", "pasta": "11-NOVEMBRO"},
    {"numero": 12, "nome": "DEZEMBRO", "sigla": "DEZ", "pasta": "12-DEZEMBRO"},
]

# --- CAMINHOS DE ARQUIVOS E PASTAS ---
# Diretório base
BASE_DIR = r"C:\MANI"
# Caminho da planilha Excel
EXCEL_FILE_PATH = os.path.join(BASE_DIR, "CONTROLE DE PAGAMENTO.xlsm")

# --- CONFIGURAÇÕES DE AUTOMAÇÃO ---
# URL do SEI MG
SEI_URL = "https://www.sei.mg.gov.br/sip/login.php?sigla_orgao_sistema=GOVMG&sigla_sistema=SEI&infra_url=L3NlaS8="

# Caminho do banco de dados de membros
DADOS_MEMBROS_PATH = os.path.join(BASE_DIR, "DADOS MEMBROS DE CAMARA.xlsx")

# Descrição do comando de liberação
# Deixe como string vazia por enquanto
DESCRICAO_COMANDO = ""

# --- OPÇÕES INICIAIS DA GUI ---
OPCOES_MODO = [
    {"label": "Organizar Planilha", "value": "organizar", "disabled": False},
    {"label": "MANI", "value": "mani", "disabled": False}
]
