"""Gera as planilhas de demonstração da pasta examples/.

Todos os dados são FICTÍCIOS. Uso (na raiz do projeto):

    python scripts/gerar_exemplos.py

Arquivos gerados:
    examples/Exemplo_Rateio.xlsx              - erros propositais (REVISAR)
    examples/Exemplo_Rateio_Valido.xlsx       - dados corretos (APROVADO)
    examples/Exemplo_Rateio_Varios_Itens.xlsx - vários itens por unidade
                                                (APROVADO com --varios-itens)
"""

from __future__ import annotations

import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "src" / "python"))

from condoexcel.modelo import criar_planilha_rateio  # noqa: E402

PASTA = RAIZ / "examples"

T = "Taxa condominial"

# (unidade, descrição, valor, comentário sobre o erro proposital)
LINHAS_COM_ERROS = [
    (101, T, 450.00, ""),
    (102, T, 450.00, ""),
    (103, T, 450.00, ""),
    (101, "Fundo de reserva", 45.00, "Unidade 101 repetida (UNIDADE_DUPLICADA)"),
    (None, T, 450.00, "Unidade não informada (UNIDADE_VAZIA)"),
    (104, None, 450.00, "Descrição vazia (DESCRICAO_VAZIA)"),
    (105, "   ", 450.00, "Descrição só com espaços (DESCRICAO_VAZIA)"),
    (106, T, "quatrocentos", "Valor em texto (VALOR_INVALIDO)"),
    (107, T, -450.00, "Valor negativo (VALOR_NEGATIVO)"),
    (108, T, None, "Valor não informado (VALOR_VAZIO)"),
    (None, None, None, "Linha totalmente vazia: ignorada"),
    (109, "Isenção - unidade do zelador", 0, "Valor zero: permitido, gera AVISO"),
    (110, T, "450,00", "Número digitado como texto: AVISO"),
    (111, "Consumo de água", 87.333, "Três casas decimais: AVISO"),
    (112, "Chamada extra", 30.00, ""),
]
TOTAL_COM_ERROS = 4500.00  # diferente da soma: DIVERGENCIA_TOTAL

LINHAS_VALIDAS = [
    (101, T, 450.00, ""),
    (102, T, 450.00, ""),
    (103, "Fundo de reserva", 45.00, ""),
    (104, "Chamada extra", 30.00, ""),
]
TOTAL_VALIDO = 975.00

F = "Fundo de reserva (10%)"
LINHAS_VARIOS_ITENS = [
    (101, T, 450.00, ""),
    (101, F, 45.00, "Mesma unidade, outro item: permitido com --varios-itens"),
    (102, T, 450.00, ""),
    (102, F, 45.00, ""),
    (103, T, 675.00, "Cobertura (fração ideal maior)"),
    (103, F, 67.50, ""),
    (103, "Chamada extra - pintura", 120.00, ""),
    (104, T, 450.00, ""),
    (104, F, 45.00, ""),
]
TOTAL_VARIOS_ITENS = 2347.50


def main() -> None:
    exemplos = [
        ("Exemplo_Rateio.xlsx", LINHAS_COM_ERROS, TOTAL_COM_ERROS,
         "Observações (dados fictícios; erros propositais para demonstração)"),
        ("Exemplo_Rateio_Valido.xlsx", LINHAS_VALIDAS, TOTAL_VALIDO, "Observações (dados fictícios)"),
        ("Exemplo_Rateio_Varios_Itens.xlsx", LINHAS_VARIOS_ITENS, TOTAL_VARIOS_ITENS,
         "Observações (dados fictícios; valide com --varios-itens)"),
    ]
    for nome, linhas, total, titulo in exemplos:
        caminho = criar_planilha_rateio(PASTA / nome, linhas, total, titulo, sobrescrever=True)
        print(f"Gerado: {caminho.relative_to(RAIZ)}")


if __name__ == "__main__":
    main()
