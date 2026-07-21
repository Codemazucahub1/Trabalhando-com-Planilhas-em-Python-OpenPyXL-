Workbook  -> representa o arquivo Excel (.xlsx)

Worksheet -> representa uma aba da planilha

cell(linha, coluna, valor)
Exemplo:
cell(2, 1, 'João')
Escreve "João" na linha 2, coluna 1.

enumerate(lista, start=2)
Percorre a lista e retorna:
- o índice (i)
- o valor da lista

Neste código:
i = linha da planilha
j = coluna da planilha

Fluxo do programa:
1. Cria um arquivo Excel.
2. Pega a primeira aba.
3. Escreve os cabeçalhos.
4. Percorre cada aluno.
5. Percorre cada informação do aluno.
6. Escreve tudo nas células.
7. Salva a planilha.
