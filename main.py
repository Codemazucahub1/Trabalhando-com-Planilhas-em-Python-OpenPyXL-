from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.worksheet import Worksheet

# Pasta onde está este arquivo Python
ROOT_FOLDER = Path(__file__).parent

# Caminho onde a planilha será salva
WORKBOOK_PATH = ROOT_FOLDER / 'workbook.xlsx'

# Cria um novo arquivo Excel
workbook = Workbook()

# Pega a planilha (aba) ativa
worksheet: Worksheet = workbook.active

# ==========================
# Cabeçalhos da planilha
# ==========================
# cell(linha, coluna, valor)
worksheet.cell(1, 1, 'Nome')
worksheet.cell(1, 2, 'Idade')
worksheet.cell(1, 3, 'Nota')

# Lista de alunos
# Cada lista representa uma linha da planilha
students = [
    ['João', 14, 5.5],
    ['Maria', 13, 9.7],
    ['Luiz', 15, 8.8],
    ['Alberto', 16, 10],
    ['Amanda', 18, 10],
]

# enumerate percorre a lista e também fornece o número da linha.
# start=2 porque a linha 1 já contém os cabeçalhos.
for i, students_row in enumerate(students, start=2):

    # Percorre cada informação do aluno.
    # start=1 porque a primeira coluna do Excel é a coluna 1.
    for j, student_column in enumerate(students_row, start=1):

        # Escreve o valor na célula correspondente.
        # i = linha
        # j = coluna
        # student_column = valor
        worksheet.cell(i, j, student_column)

# Salva a planilha no caminho definido
workbook.save(WORKBOOK_PATH)