# utils.py
"""
Módulo com funções auxiliares e de utilidade geral para o projeto.
"""
from openpyxl.styles import Border, Side

def aplicar_borda_em_grade(aba, linha_inicio, linha_fim, coluna_inicio, coluna_fim):
    """Aplica borda fina em um intervalo de células de uma aba do openpyxl."""
    if linha_inicio > linha_fim or coluna_inicio > coluna_fim:
        return # Não faz nada se o intervalo for inválido

    border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )
    for row in aba.iter_rows(min_row=linha_inicio, max_row=linha_fim,
                             min_col=coluna_inicio, max_col=coluna_fim):
        for cell in row:
            cell.border = border