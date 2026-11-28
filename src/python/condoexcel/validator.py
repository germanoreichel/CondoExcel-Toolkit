"""Regras de negócio do Validador de Rateios Condominiais.

Este módulo é "puro": não abre arquivos, não usa Excel e não imprime nada.
Recebe os valores brutos das células e devolve um ``ResultadoValidacao``.
Isso permite testar as regras isoladamente e reaproveitá-las em futuras
interfaces (gráfica, web etc.).

As regras estão documentadas em docs/REGRAS_DE_VALIDACAO.md e possuem
implementação equivalente no VBA (src/vba/modCondoExcelRateio.bas).
"""

from __future__ import annotations

import datetime as _dt
import math
import re
import unicodedata
from collections.abc import Sequence
from dataclasses import dataclass, field
from decimal import Decimal
from typing import Any

from . import config as cfg

ERRO = "ERRO"
AVISO = "AVISO"

# Catálogo de regras: código -> (nome legível, severidade)
REGRAS: dict[str, tuple[str, str]] = {
    "ABA_NAO_ENCONTRADA": ("Aba de rateio não encontrada", ERRO),
    "CABECALHO_INVALIDO": ("Cabeçalho inválido", ERRO),
    "SEM_LANCAMENTOS": ("Planilha sem lançamentos", ERRO),
    "UNIDADE_VAZIA": ("Unidade sem identificação", ERRO),
    "UNIDADE_DUPLICADA": ("Unidade duplicada", ERRO),
    "LANCAMENTO_DUPLICADO": ("Lançamento duplicado", ERRO),
    "DESCRICAO_VAZIA": ("Descrição vazia", ERRO),
    "VALOR_VAZIO": ("Valor vazio", ERRO),
    "VALOR_INVALIDO": ("Valor não numérico", ERRO),
    "VALOR_NEGATIVO": ("Valor negativo", ERRO),
    "VALOR_ZERO": ("Valor igual a zero", AVISO),
    "VALOR_COMO_TEXTO": ("Número armazenado como texto", AVISO),
    "VALOR_CASAS_DECIMAIS": ("Valor com mais de duas casas decimais", AVISO),
    "TOTAL_ESPERADO_INVALIDO": ("Total esperado inválido", ERRO),
    "DIVERGENCIA_TOTAL": ("Divergência no total", ERRO),
    "DIFERENCA_DENTRO_TOLERANCIA": ("Diferença dentro da tolerância", AVISO),
}

ERROS_EXCEL = {"#N/A", "#N/D", "#DIV/0!", "#VALUE!", "#VALOR!", "#REF!", "#NAME?",
               "#NOME?", "#NUM!", "#NULL!", "#NULO!", "#SPILL!", "#CALC!"}


class FormulaSemValor:
    """Marca uma célula com fórmula cujo resultado não foi calculado/salvo.

    Ocorre em arquivos gerados por programas que não calculam fórmulas.
    """

    def __repr__(self) -> str:  # pragma: no cover - apenas depuração
        return "<FormulaSemValor>"


FORMULA_SEM_VALOR = FormulaSemValor()


# ---------------------------------------------------------------------------
# Estruturas de dados
# ---------------------------------------------------------------------------

@dataclass
class Ocorrencia:
    """Um problema encontrado na planilha."""

    linha: int | None  # None = problema geral (não ligado a uma linha)
    unidade: str
    codigo: str
    descricao: str

    @property
    def severidade(self) -> str:
        return REGRAS[self.codigo][1]

    @property
    def tipo(self) -> str:
        return REGRAS[self.codigo][0]


@dataclass
class TotalGrupo:
    """Subtotal de um grupo (uma unidade ou uma descrição)."""

    nome: str  # texto da primeira ocorrência, como está na planilha (sem espaços nas pontas)
    lancamentos: int = 0  # linhas analisadas do grupo (inclusive as com valor inválido)
    soma: Decimal = Decimal("0")  # soma dos valores válidos (mesma regra da soma geral)


SEM_UNIDADE = "(sem unidade)"
SEM_DESCRICAO = "(sem descrição)"


@dataclass
class DadosRateio:
    """Conteúdo bruto lido da planilha (sem nenhuma alteração)."""

    nome_aba: str
    cabecalho: Sequence[Any]
    linhas: Sequence[tuple[int, Any, Any, Any]]  # (nº da linha, unidade, descrição, valor)
    total_bruto: Any
    celula_total: str = cfg.CELULA_TOTAL_ESPERADO_PADRAO


@dataclass
class ResultadoValidacao:
    nome_aba: str = ""
    linhas_analisadas: int = 0
    quantidade_unidades: int = 0
    soma_lancamentos: Decimal = Decimal("0")
    total_esperado: Decimal | None = None
    diferenca: Decimal | None = None
    tolerancia: Decimal = cfg.TOLERANCIA_PADRAO
    permitir_varios_itens: bool = False
    ocorrencias: list[Ocorrencia] = field(default_factory=list)
    totais_por_unidade: list[TotalGrupo] = field(default_factory=list)
    totais_por_descricao: list[TotalGrupo] = field(default_factory=list)

    @property
    def quantidade_erros(self) -> int:
        return sum(1 for o in self.ocorrencias if o.severidade == ERRO)

    @property
    def quantidade_avisos(self) -> int:
        return sum(1 for o in self.ocorrencias if o.severidade == AVISO)

    @property
    def aprovado(self) -> bool:
        # Regra de integridade: nunca aprovar se existir qualquer ERRO.
        return self.quantidade_erros == 0

    @property
    def resultado_final(self) -> str:
        return "APROVADO" if self.aprovado else "REVISAR"

    def codigos(self) -> list[str]:
        return [o.codigo for o in self.ocorrencias]


# ---------------------------------------------------------------------------
# Funções auxiliares (espelhadas em modCondoExcelUtils.bas)
# ---------------------------------------------------------------------------

def aparar(texto: str) -> str:
    """Remove espaços, tabulações, quebras de linha e NBSP das pontas."""
    return texto.strip(cfg.ESPACOS)


def celula_vazia(valor: Any) -> bool:
    """Célula sem conteúdo ou contendo apenas espaços."""
    if valor is None:
        return True
    if isinstance(valor, str):
        return aparar(valor) == ""
    return False


def remover_acentos(texto: str) -> str:
    decomposto = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in decomposto if not unicodedata.combining(c))


def _numero_para_texto(numero: int | float) -> str:
    if isinstance(numero, float) and numero.is_integer():
        return str(int(numero))
    if isinstance(numero, float):
        # mesmo formato do VBA: vírgula decimal (ex.: 101,5)
        return formatar_numero_br(Decimal(format(numero, ".15g")), minimo_casas=0, agrupar=False)
    return str(numero)


def texto_da_celula(valor: Any) -> str:
    """Representação textual (aparada) de uma célula, para relatórios."""
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return "VERDADEIRO" if valor else "FALSO"
    if isinstance(valor, (int, float)):
        return _numero_para_texto(valor)
    if isinstance(valor, FormulaSemValor):
        return "(fórmula sem valor calculado)"
    if isinstance(valor, (_dt.datetime, _dt.date)):
        return valor.strftime("%d/%m/%Y")
    return aparar(str(valor))


def normalizar_unidade(valor: Any) -> str:
    """Chave de comparação: sem espaços nas pontas e em maiúsculas."""
    return texto_da_celula(valor).upper()


def normalizar_cabecalho(valor: Any) -> str:
    return remover_acentos(texto_da_celula(valor)).upper()


_RE_COM_MILHAR = re.compile(r"^\d{1,3}(\.\d{3})+(,\d+)?$")
_RE_SIMPLES = re.compile(r"^\d+(,\d+)?$")


def converter_texto_br(texto: str) -> Decimal | None:
    """Converte texto no formato brasileiro (ex.: '1.234,56') em Decimal.

    Aceita prefixo 'R$' e sinal negativo. Retorna None se o texto não for um
    número válido. O ponto só é aceito como separador de milhar; '450.00' é
    rejeitado por ser ambíguo.
    """
    t = aparar(texto)
    negativo = False
    if t.startswith("-"):
        negativo = True
        t = aparar(t[1:])
    if t[:2].upper() == "R$":
        t = aparar(t[2:])
    if not negativo and t.startswith("-"):
        negativo = True
        t = aparar(t[1:])
    if not (_RE_COM_MILHAR.match(t) or _RE_SIMPLES.match(t)):
        return None
    inteiro, _, decimal = t.partition(",")
    inteiro = inteiro.replace(".", "")
    if len(inteiro) > cfg.MAX_DIGITOS_INTEIROS or len(decimal) > cfg.MAX_DIGITOS_DECIMAIS:
        return None
    numero = Decimal(f"{inteiro}.{decimal or '0'}")
    return -numero if negativo else numero


def casas_decimais(numero: Decimal) -> int:
    expoente = numero.normalize().as_tuple().exponent
    return -expoente if isinstance(expoente, int) and expoente < 0 else 0


def formatar_numero_br(numero: Decimal, minimo_casas: int = 2, agrupar: bool = True) -> str:
    """Formata 1234.5 como '1.234,50' (mantém casas extras, se existirem)."""
    casas = max(minimo_casas, casas_decimais(numero))
    texto = f"{abs(numero):{',' if agrupar else ''}.{casas}f}"  # 1,234.50
    texto = texto.replace(",", "_").replace(".", ",").replace("_", ".")
    return ("-" if numero < 0 else "") + texto


def formatar_moeda(numero: Decimal) -> str:
    """Formata como moeda brasileira: 'R$ 1.234,56' ou '-R$ 10,00'."""
    return ("-R$ " if numero < 0 else "R$ ") + formatar_numero_br(abs(numero))


def _resumir(texto: str, limite: int = 50) -> str:
    return texto if len(texto) <= limite else texto[: limite - 3] + "..."


@dataclass
class ValorConvertido:
    tipo: str  # VAZIO | NUMERO | TEXTO_NUMERICO | INVALIDO
    numero: Decimal | None = None
    motivo: str = ""  # explicação quando INVALIDO


def converter_valor(valor: Any) -> ValorConvertido:
    """Interpreta o conteúdo de uma célula de valor."""
    if celula_vazia(valor):
        return ValorConvertido("VAZIO")
    if isinstance(valor, FormulaSemValor):
        return ValorConvertido(
            "INVALIDO",
            motivo="A célula contém uma fórmula sem resultado calculado. "
            "Abra e salve o arquivo no Excel antes de validar.",
        )
    if isinstance(valor, bool):
        return ValorConvertido(
            "INVALIDO", motivo="A célula contém um valor lógico (VERDADEIRO/FALSO), não um valor monetário."
        )
    if isinstance(valor, (_dt.datetime, _dt.date, _dt.time, _dt.timedelta)):
        return ValorConvertido("INVALIDO", motivo="A célula contém uma data/hora, não um valor monetário.")
    if isinstance(valor, int):
        return ValorConvertido("NUMERO", Decimal(valor))
    if isinstance(valor, float):
        if math.isnan(valor) or math.isinf(valor):
            return ValorConvertido("INVALIDO", motivo="A célula contém um número inválido.")
        # 15 dígitos significativos = mesma precisão exibida pelo Excel e usada
        # pelo CDec() do VBA. Evita resíduos binários como 0.30000000000000004.
        return ValorConvertido("NUMERO", Decimal(format(valor, ".15g")))
    if isinstance(valor, Decimal):
        return ValorConvertido("NUMERO", valor)
    if isinstance(valor, str):
        texto = aparar(valor)
        if texto.upper() in ERROS_EXCEL:
            return ValorConvertido("INVALIDO", motivo="A célula contém um erro de fórmula do Excel.")
        numero = converter_texto_br(texto)
        if numero is None:
            return ValorConvertido(
                "INVALIDO",
                motivo=f"O conteúdo '{_resumir(texto)}' não é um valor numérico válido. "
                "Use o formato brasileiro, por exemplo 1.234,56.",
            )
        return ValorConvertido("TEXTO_NUMERICO", numero)
    return ValorConvertido("INVALIDO", motivo="O conteúdo da célula não é um valor numérico válido.")


# ---------------------------------------------------------------------------
# Validação principal
# ---------------------------------------------------------------------------

def resultado_aba_nao_encontrada(nome_aba: str, abas_existentes: Sequence[str]) -> ResultadoValidacao:
    lista = ", ".join(abas_existentes) if abas_existentes else "(nenhuma)"
    r = ResultadoValidacao(nome_aba=nome_aba)
    r.ocorrencias.append(
        Ocorrencia(None, "", "ABA_NAO_ENCONTRADA",
                   f"A aba '{nome_aba}' não foi encontrada. Abas existentes: {lista}.")
    )
    return r


def validar_cabecalho(cabecalho: Sequence[Any]) -> Ocorrencia | None:
    encontrados = [normalizar_cabecalho(v) for v in list(cabecalho)[:3]]
    encontrados += [""] * (3 - len(encontrados))
    if tuple(encontrados) == cfg.CABECALHOS_ESPERADOS:
        return None
    lidos = " | ".join(texto_da_celula(v) or "(vazio)" for v in (list(cabecalho)[:3] + [None] * 3)[:3])
    return Ocorrencia(
        cfg.LINHA_CABECALHO, "", "CABECALHO_INVALIDO",
        f"Cabeçalho esperado nas colunas A, B e C da linha {cfg.LINHA_CABECALHO}: "
        f"Unidade | Descrição | Valor. Encontrado: {lidos}.",
    )


def _acumular(grupos: dict[str, TotalGrupo], chave: str, nome: str, valor: Decimal | None) -> None:
    """Soma um lançamento ao seu grupo (a ordem dos grupos é a da 1ª aparição)."""
    grupo = grupos.get(chave)
    if grupo is None:
        grupo = grupos[chave] = TotalGrupo(nome)
    grupo.lancamentos += 1
    if valor is not None:
        grupo.soma += valor


def validar(dados: DadosRateio, configuracao: cfg.Configuracao | None = None) -> ResultadoValidacao:
    """Valida os dados de um rateio. Nunca altera ``dados``."""
    configuracao = configuracao or cfg.Configuracao()
    r = ResultadoValidacao(nome_aba=dados.nome_aba, tolerancia=configuracao.tolerancia,
                           permitir_varios_itens=configuracao.permitir_varios_itens)

    problema_cabecalho = validar_cabecalho(dados.cabecalho)
    if problema_cabecalho:
        r.ocorrencias.append(problema_cabecalho)
        return r  # sem cabeçalho correto não é seguro interpretar as colunas

    primeira_ocorrencia: dict[str, int] = {}
    primeiro_lancamento: dict[tuple[str, str], int] = {}  # (unidade, descrição) -> linha
    grupos_unidade: dict[str, TotalGrupo] = {}
    grupos_descricao: dict[str, TotalGrupo] = {}
    soma = Decimal("0")

    for numero_linha, unidade, descricao, valor in dados.linhas:
        if celula_vazia(unidade) and celula_vazia(descricao) and celula_vazia(valor):
            continue  # linha totalmente vazia: ignorada
        r.linhas_analisadas += 1
        unidade_txt = texto_da_celula(unidade)

        # --- Unidade ---
        if celula_vazia(unidade):
            msg = ("A unidade contém apenas espaços." if isinstance(unidade, str) and unidade != ""
                   else "A linha possui lançamento, mas a unidade não foi informada.")
            r.ocorrencias.append(Ocorrencia(numero_linha, "", "UNIDADE_VAZIA", msg))
        else:
            chave = normalizar_unidade(unidade)
            if chave not in primeira_ocorrencia:
                primeira_ocorrencia[chave] = numero_linha
            elif not configuracao.permitir_varios_itens:
                r.ocorrencias.append(Ocorrencia(
                    numero_linha, unidade_txt, "UNIDADE_DUPLICADA",
                    f"A unidade '{unidade_txt}' já aparece na linha {primeira_ocorrencia[chave]}."))

        # --- Descrição ---
        if celula_vazia(descricao):
            msg = ("A descrição contém apenas espaços." if isinstance(descricao, str) and descricao != ""
                   else "A descrição não foi informada.")
            r.ocorrencias.append(Ocorrencia(numero_linha, unidade_txt, "DESCRICAO_VAZIA", msg))

        # --- Lançamento repetido (somente no modo "vários itens por unidade") ---
        descricao_txt = texto_da_celula(descricao)
        if configuracao.permitir_varios_itens and not celula_vazia(unidade) and not celula_vazia(descricao):
            par = (normalizar_unidade(unidade), descricao_txt.upper())
            if par in primeiro_lancamento:
                r.ocorrencias.append(Ocorrencia(
                    numero_linha, unidade_txt, "LANCAMENTO_DUPLICADO",
                    f"O lançamento '{_resumir(descricao_txt)}' da unidade '{unidade_txt}' "
                    f"já aparece na linha {primeiro_lancamento[par]}."))
            else:
                primeiro_lancamento[par] = numero_linha

        # --- Valor ---
        valor_somado: Decimal | None = None
        conv = converter_valor(valor)
        if conv.tipo == "VAZIO":
            r.ocorrencias.append(Ocorrencia(numero_linha, unidade_txt, "VALOR_VAZIO",
                                            "O valor não foi informado."))
        elif conv.tipo == "INVALIDO":
            r.ocorrencias.append(Ocorrencia(numero_linha, unidade_txt, "VALOR_INVALIDO", conv.motivo))
        else:
            numero = conv.numero
            assert numero is not None
            if conv.tipo == "TEXTO_NUMERICO":
                r.ocorrencias.append(Ocorrencia(
                    numero_linha, unidade_txt, "VALOR_COMO_TEXTO",
                    f"O valor '{_resumir(aparar(str(valor)))}' está armazenado como texto. "
                    f"Foi interpretado como {formatar_moeda(numero)}, mas fórmulas do Excel "
                    "(como SOMA) podem ignorá-lo."))
            if numero < 0:
                r.ocorrencias.append(Ocorrencia(
                    numero_linha, unidade_txt, "VALOR_NEGATIVO",
                    f"O valor {formatar_moeda(numero)} é negativo. "
                    "Lançamentos de rateio não podem ser negativos."))
                # valores negativos não entram na soma
            else:
                if numero == 0:
                    r.ocorrencias.append(Ocorrencia(
                        numero_linha, unidade_txt, "VALOR_ZERO",
                        "O valor é igual a zero. Confirme se o lançamento está correto."))
                casas = casas_decimais(numero)
                if casas > cfg.MAX_CASAS_DECIMAIS:
                    r.ocorrencias.append(Ocorrencia(
                        numero_linha, unidade_txt, "VALOR_CASAS_DECIMAIS",
                        f"O valor {formatar_numero_br(numero)} possui {casas} casas decimais. "
                        "Valores monetários normalmente têm até 2 casas (centavos)."))
                soma += numero
                valor_somado = numero

        # --- Subtotais por unidade e por descrição ---
        _acumular(grupos_unidade, normalizar_unidade(unidade), unidade_txt or SEM_UNIDADE, valor_somado)
        _acumular(grupos_descricao, descricao_txt.upper(), descricao_txt or SEM_DESCRICAO, valor_somado)

    r.soma_lancamentos = soma
    r.totais_por_unidade = list(grupos_unidade.values())
    r.totais_por_descricao = list(grupos_descricao.values())
    r.quantidade_unidades = len(primeira_ocorrencia)

    if r.linhas_analisadas == 0:
        r.ocorrencias.append(Ocorrencia(None, "", "SEM_LANCAMENTOS",
                                        "Nenhum lançamento foi encontrado abaixo do cabeçalho."))

    # --- Total esperado ---
    celula = dados.celula_total
    total: Decimal | None = None
    if configuracao.total_informado is not None:
        total = configuracao.total_informado
        origem = "informado na linha de comando"
    else:
        origem = f"célula {celula}"
        conv_total = converter_valor(dados.total_bruto)
        if conv_total.tipo == "VAZIO":
            r.ocorrencias.append(Ocorrencia(None, "", "TOTAL_ESPERADO_INVALIDO",
                                            f"O total esperado ({origem}) não foi informado."))
        elif conv_total.tipo == "INVALIDO":
            r.ocorrencias.append(Ocorrencia(None, "", "TOTAL_ESPERADO_INVALIDO",
                                            f"O total esperado ({origem}) não é um valor numérico válido."))
        else:
            total = conv_total.numero
    if total is not None and total < 0:
        r.ocorrencias.append(Ocorrencia(None, "", "TOTAL_ESPERADO_INVALIDO",
                                        f"O total esperado ({origem}) é negativo."))
        total = None

    if total is not None:
        r.total_esperado = total
        r.diferenca = soma - total
        diferenca_abs = abs(r.diferenca)
        detalhe = (f"Soma dos lançamentos ({formatar_moeda(soma)}) - total esperado "
                   f"({formatar_moeda(total)}) = {formatar_moeda(r.diferenca)}")
        if diferenca_abs > configuracao.tolerancia:
            r.ocorrencias.append(Ocorrencia(
                None, "", "DIVERGENCIA_TOTAL",
                f"{detalhe}, acima da tolerância de {formatar_moeda(configuracao.tolerancia)}."))
        elif diferenca_abs > 0:
            r.ocorrencias.append(Ocorrencia(
                None, "", "DIFERENCA_DENTRO_TOLERANCIA",
                f"{detalhe}, dentro da tolerância de {formatar_moeda(configuracao.tolerancia)}."))

    return r
