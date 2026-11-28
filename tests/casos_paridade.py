"""Casos de teste compartilhados entre Python e VBA (paridade de regras).

ESTA LISTA É A REFERÊNCIA OFICIAL. Os mesmos casos, com os mesmos
resultados esperados, estão replicados em src/vba/modCondoExcelTestes.bas.
Ao alterar uma regra, atualize: este arquivo, o módulo VBA de testes,
docs/REGRAS_DE_VALIDACAO.md e tests/TEST_PLAN.md.

Formato de cada caso:
    nome       identificador do caso
    linhas     lista de (unidade, descrição, valor); a primeira fica na linha 2
    total      conteúdo da célula do total esperado (E2)
    esperado   lista de (linha, código) na ordem do relatório; linha 0 = geral
    resultado  "APROVADO" ou "REVISAR"
    soma       soma esperada dos lançamentos válidos (texto)
    cabecalho  opcional; padrão ("Unidade", "Descrição", "Valor")
    varios_itens  opcional; True = modo "vários itens por unidade"
"""

T = "Taxa condominial"
LINHAS_OK = [(101, T, 450), (102, T, 450), (103, "Fundo de reserva", 45), (104, "Chamada extra", 30)]

CASOS = [
    dict(nome="C01_rateio_correto", linhas=LINHAS_OK, total=975,
         esperado=[], resultado="APROVADO", soma="975"),
    dict(nome="C02_unidade_duplicada", linhas=[(101, T, 450), (102, T, 450), (101, "Fundo de reserva", 50)],
         total=950, esperado=[(4, "UNIDADE_DUPLICADA")], resultado="REVISAR", soma="950"),
    dict(nome="C03_duplicada_espacos_e_caixa", linhas=[("A-101", T, 100), ("  a-101 ", T, 100)],
         total=200, esperado=[(3, "UNIDADE_DUPLICADA")], resultado="REVISAR", soma="200"),
    dict(nome="C04_unidade_vazia", linhas=[(101, T, 450), (None, T, 450)],
         total=900, esperado=[(3, "UNIDADE_VAZIA")], resultado="REVISAR", soma="900"),
    dict(nome="C05_unidade_apenas_espacos", linhas=[("   ", T, 450)],
         total=450, esperado=[(2, "UNIDADE_VAZIA")], resultado="REVISAR", soma="450"),
    dict(nome="C06_descricao_vazia", linhas=[(101, None, 450), (102, "   ", 450)],
         total=900, esperado=[(2, "DESCRICAO_VAZIA"), (3, "DESCRICAO_VAZIA")], resultado="REVISAR", soma="900"),
    dict(nome="C07_valor_vazio", linhas=[(101, T, None), (102, T, 450)],
         total=450, esperado=[(2, "VALOR_VAZIO")], resultado="REVISAR", soma="450"),
    dict(nome="C08_valor_textual", linhas=[(101, T, "abc"), (102, T, 450)],
         total=450, esperado=[(2, "VALOR_INVALIDO")], resultado="REVISAR", soma="450"),
    dict(nome="C09_valor_negativo", linhas=[(101, T, -10), (102, T, 450)],
         total=450, esperado=[(2, "VALOR_NEGATIVO")], resultado="REVISAR", soma="450"),
    dict(nome="C10_valor_zero", linhas=[(101, T, 0), (102, T, 450)],
         total=450, esperado=[(2, "VALOR_ZERO")], resultado="APROVADO", soma="450"),
    dict(nome="C11_divergencia_total", linhas=LINHAS_OK, total=1000,
         esperado=[(0, "DIVERGENCIA_TOTAL")], resultado="REVISAR", soma="975"),
    dict(nome="C12_diferenca_dentro_tolerancia", linhas=[(101, T, 450.01), (102, T, 450)],
         total=900, esperado=[(0, "DIFERENCA_DENTRO_TOLERANCIA")], resultado="APROVADO", soma="900.01"),
    dict(nome="C13_diferenca_acima_tolerancia", linhas=[(101, T, 450.02), (102, T, 450)],
         total=900, esperado=[(0, "DIVERGENCIA_TOTAL")], resultado="REVISAR", soma="900.02"),
    dict(nome="C14_sem_lancamentos", linhas=[], total=0,
         esperado=[(0, "SEM_LANCAMENTOS")], resultado="REVISAR", soma="0"),
    dict(nome="C15_linhas_totalmente_vazias",
         linhas=[(101, T, 450), (None, None, None), ("  ", None, "  "), (102, T, 450)],
         total=900, esperado=[], resultado="APROVADO", soma="900"),
    dict(nome="C16_linha_parcial", linhas=[(101, None, None)], total=0,
         esperado=[(2, "DESCRICAO_VAZIA"), (2, "VALOR_VAZIO")], resultado="REVISAR", soma="0"),
    dict(nome="C17_numero_como_texto_br", linhas=[(101, T, "1.234,56"), (102, T, "R$ 10,00")],
         total=1244.56, esperado=[(2, "VALOR_COMO_TEXTO"), (3, "VALOR_COMO_TEXTO")],
         resultado="APROVADO", soma="1244.56"),
    dict(nome="C18_texto_ambiguo_com_ponto", linhas=[(101, T, "450.00")], total=0,
         esperado=[(2, "VALOR_INVALIDO")], resultado="REVISAR", soma="0"),
    dict(nome="C19_mais_de_duas_casas", linhas=[(101, T, 10.125)], total=10.125,
         esperado=[(2, "VALOR_CASAS_DECIMAIS")], resultado="APROVADO", soma="10.125"),
    dict(nome="C20_total_vazio", linhas=LINHAS_OK, total=None,
         esperado=[(0, "TOTAL_ESPERADO_INVALIDO")], resultado="REVISAR", soma="975"),
    dict(nome="C21_total_texto_invalido", linhas=LINHAS_OK, total="abc",
         esperado=[(0, "TOTAL_ESPERADO_INVALIDO")], resultado="REVISAR", soma="975"),
    dict(nome="C22_total_negativo", linhas=LINHAS_OK, total=-975,
         esperado=[(0, "TOTAL_ESPERADO_INVALIDO")], resultado="REVISAR", soma="975"),
    dict(nome="C23_total_como_texto_br", linhas=LINHAS_OK, total="975,00",
         esperado=[], resultado="APROVADO", soma="975"),
    dict(nome="C24_precisao_decimal", linhas=[(101, T, 0.1), (102, T, 0.2)], total=0.3,
         esperado=[], resultado="APROVADO", soma="0.3"),
    dict(nome="C25_cabecalho_incorreto", cabecalho=("Apto", "Histórico", "Valor"), linhas=LINHAS_OK,
         total=975, esperado=[(1, "CABECALHO_INVALIDO")], resultado="REVISAR", soma="0"),
    dict(nome="C26_cabecalho_sem_acento_e_caixa", cabecalho=(" UNIDADE ", "descricao", "VALOR"),
         linhas=LINHAS_OK, total=975, esperado=[], resultado="APROVADO", soma="975"),
    dict(nome="C27_valor_logico", linhas=[(101, T, True)], total=0,
         esperado=[(2, "VALOR_INVALIDO")], resultado="REVISAR", soma="0"),
    dict(nome="C28_texto_negativo_br", linhas=[(101, T, "-10,00"), (102, T, 450)], total=450,
         esperado=[(2, "VALOR_COMO_TEXTO"), (2, "VALOR_NEGATIVO")], resultado="REVISAR", soma="450"),
    # --- Modo "vários itens por unidade" (v0.2) ---
    dict(nome="C29_varios_itens_aprovado", varios_itens=True,
         linhas=[(101, T, 450), (101, "Fundo de reserva", 45), (102, T, 450)],
         total=945, esperado=[], resultado="APROVADO", soma="945"),
    dict(nome="C30_varios_itens_lancamento_duplicado", varios_itens=True,
         linhas=[(101, T, 450), (101, "Fundo de reserva", 45), (" 101 ", "taxa condominial ", 450)],
         total=945, esperado=[(4, "LANCAMENTO_DUPLICADO")], resultado="REVISAR", soma="945"),
    dict(nome="C31_modo_padrao_mesmos_dados",
         linhas=[(101, T, 450), (101, "Fundo de reserva", 45), (102, T, 450)],
         total=945, esperado=[(3, "UNIDADE_DUPLICADA")], resultado="REVISAR", soma="945"),
    dict(nome="C32_varios_itens_sem_unidade_nao_compara", varios_itens=True,
         linhas=[(None, T, 450), (None, T, 450)],
         total=900, esperado=[(2, "UNIDADE_VAZIA"), (3, "UNIDADE_VAZIA")], resultado="REVISAR", soma="900"),
]

CABECALHO_PADRAO = ("Unidade", "Descrição", "Valor")
