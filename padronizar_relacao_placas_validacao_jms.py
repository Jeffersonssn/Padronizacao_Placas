import pandas as pd
import re
import unicodedata
from pathlib import Path

# ============================================================
# CONFIGURAÇÃO
# ============================================================

# Pasta onde a planilha de origem será colocada.
PASTA_DADOS = Path(__file__).resolve().parent / "Dados"

# Nome do arquivo final.
ARQUIVO_SAIDA = "RELAÇÃO_DE_PLACAS_PADRONIZADA.xlsx"

# Colunas que serão mantidas.
COLUNAS_NECESSARIAS = [
    "NOME DO TRANSPORTADOR",
    "TIPO DO VEÍCULO",
    "PLACA"
]

ABA_JMS = "JMS"
ABA_RESUMO = "RESUMO DIVERGÊNCIAS"
ABA_RELACAO = "RELAÇÃO PADRONIZADA"

# ============================================================
# REGRAS DE PADRONIZAÇÃO
# ============================================================

REGRAS_TRANSPORTADOR = [
    # Específicas primeiro
    ("JET EXPRESS YUNYI", "JET EXPRESS (YUNYI)"),
    ("SOUSA CHIC", "TRANS CHIC"),

    # Transportadores
    ("PACHECO", "PACHECO E PACHECO"),
    ("DGARCIA TRANSPORTES" , "D GARCIA TRANSPORTES"),
    ("ACRION EXPRESS LOGISTICA E TRANSPORTES LTDA", "Acrion Express Logistica"),
    ("ACRION EXPRESS", "Acrion Express Logistica"),
    ("ACRIO EXPRESS", "Acrion Express Logistica"),
    ("CEOS", "CEOS EXPRESS"),
    ("EVEZEN", "EVEZEN LTDA"),
    ("DAY TRANSPORTES", "DAY TRANSPORTES LTDA"),
    ("FS VLMR", "FS VLMR"),
    ("SAMY", "Samy Transportes Ltda"),
    ("EASY CARGO", "EASY CARGO SOLUÇOES"),
    # FAP é uma sigla específica; não usar apenas "FAP" como
    # substring para evitar falsos positivos.
    ("FAP", "Fernando Augusto Pires LTDA"),
    ("FERNANDO AUGUSTO PIRES", "Fernando Augusto Pires LTDA"),
    ("DC FLEX", "DC FLEX"),
    ("3ZX", "3ZX Transportes"),
    ("LALALOG", "LALALOG EXPRESS LTDA"),
    ("MULLER ENXOVAIS", "MULLER ENXOVAIS LTDA"),
    ("DEBORA", "DEBORA TRANSPORTES"),
    ("BBR AGROLOG", "BBR Agrolog Ltda"),
    ("BBR AGROL", "BBR Agrolog Ltda"),
    ("VLX", "VLX LOGISTICA LTDA"),
    ("GF LOGISTICA", "GF LOGISTICA LTDA"),
    ("MAXXLOG", "MAXXLOG LOGISTICA"),
    ("JET EXPRESS", "JET EXPRESS"),
    ("GTI EXPRESS", "GTI EXPRESS"),
    ("TGA", "TGA TRANSPORTES"),
    ("JT EXPRESS", "JT EXPRESS BRAZIL"),
    ("FLIGHTCARGO", "FLIGHTCARGO TRANSPORTES"),
    ("TRANS CHIC", "TRANS CHIC"),
    ("LDJ", "LDJ TRANSPORTES LTDS"),
    ("FRANQUIA JET", "FRANQUIA JET"),
    ("F S-MOOCA", "F S-MOOCA-SP"),
    ("FSMOCA", "F S-MOOCA-SP"),
    ("JOSIAS VITORINO", "JOSIAS VITORINO DO NASCIMENTO"),
    ("BLIXX", "BLIXX INVESTIMENTOS"),
    ("FSMGUE02SP", "FSMGUE02SP"),
    ("JND", "JND TRANSPORTES LTDA"),
    ("SAMUEL MESSIAS", "SAMUEL MESSIAS DE ANDRADE"),
    ("LUIS FERNANDO", "LUIS FERNANDO DE MOURA"),
    ("PLLUGO", "PLLUGO"),
    ("YANES", "YANES LOGÍSTICA LTDA"),
    ("CSM LOGISTICA", "CSM LOGISTICA E TRANSPORTES"),
    ("LUIS MENEZES", "LUIS MENEZES OLIVEIRA"),
    ("CAPITAO EXPRESS", "CAPITAO EXPRESS"),
    ("SAO JOSE", "São José transportes"),
    ("WILLIAN PAULO", "WILLIAN PAULO VIANA DE BRITTO"),
    ("F DDM", "F DDM 02-SP"),
]


# ============================================================
# FUNÇÕES
# ============================================================

def remover_acentos(texto):
    texto = unicodedata.normalize("NFKD", texto)
    return "".join(
        c for c in texto
        if not unicodedata.combining(c)
    )


def limpar_texto(texto):
    """
    Remove:
    - espaços no início/fim;
    - espaços duplicados;
    - quebras de linha.
    """
    if pd.isna(texto):
        return ""

    texto = str(texto)
    texto = texto.replace("\n", " ").replace("\r", " ")
    texto = re.sub(r"\s+", " ", texto)

    return texto.strip()


def chave_comparacao(texto):
    """
    Cria uma versão para comparação:
    - remove acentos;
    - coloca em maiúsculas;
    - corrige espaços.
    """
    texto = limpar_texto(texto)
    texto = remover_acentos(texto)

    return texto.upper()


def padronizar_transportador(nome):
    """
    Procura uma palavra-chave dentro do nome.

    Exemplo:
        PACHECO TRANSPORTES LTDA
        PACHECO & PACHECO
        PACHECO E PACHECO TRANSPORTE

    Todos viram:
        PACHECO E PACHECO

    Se nenhuma regra for encontrada, o nome original é mantido,
    apenas com os espaços corrigidos.
    """

    nome = limpar_texto(nome)

    if not nome:
        return ""

    nome_busca = chave_comparacao(nome)

    for palavra_chave, nome_padrao in REGRAS_TRANSPORTADOR:

        palavra_busca = chave_comparacao(palavra_chave)

        # Siglas curtas (até 3 caracteres) devem ser palavras
        # independentes para evitar falsos positivos.
        if len(palavra_busca) <= 3:
            padrao = rf"(?<![A-Z0-9]){re.escape(palavra_busca)}(?![A-Z0-9])"

            if re.search(padrao, nome_busca):
                return nome_padrao

        # Para nomes/palavras maiores, mantém a busca por conteúdo.
        elif palavra_busca in nome_busca:
            return nome_padrao

    return nome


def encontrar_arquivo_entrada():
    """
    Procura arquivos .xlsx dentro da pasta configurada.

    O arquivo de saída é ignorado.

    Se houver mais de uma fonte, o script para para evitar
    processar a planilha errada.
    """

    if not PASTA_DADOS.exists():
        raise FileNotFoundError(
            f"\nA pasta não foi encontrada:\n"
            f"{PASTA_DADOS}\n\n"
            "Verifique se o caminho está correto."
        )

    arquivos_excel = []

    for arquivo in PASTA_DADOS.glob("*.xlsx"):

        # Ignora o arquivo que o próprio script gera.
        if arquivo.name.lower() == ARQUIVO_SAIDA.lower():
            continue

        # Ignora arquivos temporários do Excel.
        if arquivo.name.startswith("~$"):
            continue

        arquivos_excel.append(arquivo)

    if not arquivos_excel:
        raise FileNotFoundError(
            f"\nNenhuma planilha .xlsx encontrada em:\n"
            f"{PASTA_DADOS}\n\n"
            "Coloque a planilha de origem nessa pasta."
        )

    if len(arquivos_excel) > 1:

        nomes = "\n".join(
            f"  - {arquivo.name}"
            for arquivo in arquivos_excel
        )

        raise ValueError(
            "\nForam encontradas várias planilhas na pasta:\n\n"
            f"{nomes}\n\n"
            "Deixe somente a planilha de origem na pasta "
            "e execute novamente."
        )

    return arquivos_excel[0]


# ============================================================
# INÍCIO
# ============================================================

print("=" * 60)
print("PADRONIZAÇÃO DE RELAÇÃO DE PLACAS")
print("=" * 60)

print(f"\nPasta de origem:")
print(f"  {PASTA_DADOS}")

arquivo_entrada = encontrar_arquivo_entrada()

print(f"\nArquivo encontrado:")
print(f"  {arquivo_entrada.name}")

def padronizar_placa(placa):
    placa = limpar_texto(placa).upper()

    if not placa or placa == "NAN":
        return ""

    # Procura primeiro o padrão Mercosul: AAA1A23.
    # Aceita hífen ou espaços entre os caracteres.
    mercosul = re.search(
        r"([A-Z]{3})\s*-?\s*(\d[A-Z0-9])\s*-?\s*(\d{2})",
        placa
    )

    if mercosul:
        return "".join(mercosul.groups())

    # Também aceita o padrão antigo: AAA1234.
    antiga = re.search(
        r"([A-Z]{3})\s*-?\s*(\d{4})",
        placa
    )

    if antiga:
        return "".join(antiga.groups())

    # Caso não reconheça um dos formatos, remove espaços e
    # pontuações externas, sem descartar o conteúdo informado.
    return re.sub(r"[^A-Z0-9]", "", placa)


def localizar_colunas(df, nome_aba):
    """Localiza colunas por cabeçalho normalizado, tolerando espaços invisíveis."""
    aliases = {
        "NOME DO TRANSPORTADOR": [
            "NOME DO TRANSPORTADOR",
            "TRANSPORTADORA",
            "NOME TRANSPORTADORA",
            "NOME COMPLETO DO TRANSPORTADOR"
        ],
        "TIPO DO VEÍCULO": [
            "TIPO DO VEÍCULO",
            "TIPO DE VEICULO",
            "VEICULO",
            "VEÍCULO",
            "TIPO VEICULO",
            "MODELO DE VEÍCULO PLANEJADO",
            "TIPO DE VEÍCULO UTILIZADO"
        ],
        "PLACA": [
            "PLACA",
            "PLACA DO VEICULO",
            "PLACA DO VEÍCULO",
            "PLACA DO CARRO"
        ]
    }

    # Normaliza os cabeçalhos uma única vez: remove espaços extras,
    # quebras de linha, acentos e diferenças entre maiúsculas/minúsculas.
    colunas_por_chave = {}
    for coluna in df.columns:
        chave = chave_comparacao(limpar_texto(coluna))
        # Mantém a primeira coluna correspondente a cada chave.
        colunas_por_chave.setdefault(chave, coluna)

    selecao = {}
    faltantes = []

    for coluna_padrao, opcoes in aliases.items():
        coluna_encontrada = None
        for opcao in opcoes:
            chave = chave_comparacao(limpar_texto(opcao))
            if chave in colunas_por_chave:
                coluna_encontrada = colunas_por_chave[chave]
                break

        if coluna_encontrada is None:
            faltantes.append(coluna_padrao)
        else:
            selecao[coluna_padrao] = coluna_encontrada

    if faltantes:
        raise ValueError(
            f"A aba '{nome_aba}' não possui todas as colunas necessárias. "
            f"Faltando: {', '.join(faltantes)}. "
            f"Colunas encontradas: {', '.join(repr(c) for c in df.columns)}"
        )

    # Seleciona por posição, evitando KeyError quando existem cabeçalhos
    # duplicados ou nomes com espaços/caracteres invisíveis.
    indices = [list(df.columns).index(selecao[c]) for c in COLUNAS_NECESSARIAS]
    resultado = df.iloc[:, indices].copy()
    resultado.columns = COLUNAS_NECESSARIAS
    return resultado


def preparar_base(df):
    """Limpa e padroniza transportadora, tipo de veículo e placa."""
    df = df.copy()
    for coluna in COLUNAS_NECESSARIAS:
        df[coluna] = df[coluna].apply(limpar_texto)

    df["NOME DO TRANSPORTADOR"] = df["NOME DO TRANSPORTADOR"].apply(padronizar_transportador)
    df["TIPO DO VEÍCULO"] = df["TIPO DO VEÍCULO"].apply(limpar_texto).str.upper()
    df["PLACA"] = df["PLACA"].apply(padronizar_placa)
    return df


def validar_perfil_por_placa(df):
    """Marca placas associadas a mais de um tipo de veículo na própria aba."""
    tipos_por_placa = (
        df[df["PLACA"] != ""]
        .groupby("PLACA")["TIPO DO VEÍCULO"]
        .apply(lambda tipos: set(chave_comparacao(t) for t in tipos if chave_comparacao(t)))
    )
    divergentes = {placa for placa, tipos in tipos_por_placa.items() if len(tipos) > 1}

    df["VALIDAÇÃO"] = df.apply(
        lambda linha: "SEM PLACA" if not linha["PLACA"]
        else "SEM TIPO DE VEÍCULO" if not chave_comparacao(linha["TIPO DO VEÍCULO"])
        else "DIVERGÊNCIA" if linha["PLACA"] in divergentes
        else "OK",
        axis=1
    )
    return df


def comparar_jms_com_relacao(df_jms, df_relacao):
    """Compara cada registro JMS com os cadastros da relação principal pela placa."""
    relacao_por_placa = {}
    for _, linha in df_relacao.iterrows():
        placa = linha["PLACA"]
        if placa:
            relacao_por_placa.setdefault(placa, []).append(linha)

    resultados = []
    resumo = []

    for indice, linha in df_jms.iterrows():
        placa = linha["PLACA"]
        transportadora = linha["NOME DO TRANSPORTADOR"]
        tipo = linha["TIPO DO VEÍCULO"]
        registros_relacao = relacao_por_placa.get(placa, []) if placa else []

        problemas = []
        tipos_relacao = sorted({r["TIPO DO VEÍCULO"] for r in registros_relacao if chave_comparacao(r["TIPO DO VEÍCULO"])})
        transportadoras_relacao = sorted({r["NOME DO TRANSPORTADOR"] for r in registros_relacao if chave_comparacao(r["NOME DO TRANSPORTADOR"])})

        if not placa:
            problemas.append("PLACA NÃO INFORMADA NA JMS")
        elif not registros_relacao:
            problemas.append("PLACA NÃO ENCONTRADA NA RELAÇÃO")
        else:
            tipos_jms = chave_comparacao(tipo)
            tipos_relacao_chave = {chave_comparacao(t) for t in tipos_relacao}
            if not tipos_jms:
                problemas.append("TIPO DE VEÍCULO NÃO INFORMADO NA JMS")
            elif tipos_jms not in tipos_relacao_chave:
                problemas.append("TIPO DE VEÍCULO DIVERGENTE")

            transportadora_jms = chave_comparacao(transportadora)
            transportadoras_relacao_chave = {chave_comparacao(t) for t in transportadoras_relacao}
            if not transportadora_jms:
                problemas.append("TRANSPORTADORA NÃO INFORMADA NA JMS")
            elif transportadora_jms not in transportadoras_relacao_chave:
                problemas.append("TRANSPORTADORA NÃO VINCULADA À PLACA NA RELAÇÃO")

        status = "DIVERGÊNCIA" if problemas else "OK"
        resultados.append({
            "VALIDAÇÃO JMS": status,
            "DETALHE DA VALIDAÇÃO": "; ".join(problemas) if problemas else "Cadastro confere com a relação",
            "TIPOS NA RELAÇÃO": ", ".join(tipos_relacao),
            "TRANSPORTADORAS NA RELAÇÃO": ", ".join(transportadoras_relacao)
        })

        if problemas:
            resumo.append({
                "LINHA NA JMS": indice + 2,
                "PLACA": placa,
                "TRANSPORTADORA NA JMS": transportadora,
                "TIPO DE VEÍCULO NA JMS": tipo,
                "DIVERGÊNCIA ENCONTRADA": "; ".join(problemas),
                "TRANSPORTADORAS NA RELAÇÃO": ", ".join(transportadoras_relacao),
                "TIPOS NA RELAÇÃO": ", ".join(tipos_relacao)
            })

    df_jms = df_jms.copy()
    validacoes = pd.DataFrame(resultados, index=df_jms.index)
    df_jms = pd.concat([df_jms, validacoes], axis=1)
    return df_jms, pd.DataFrame(resumo)




# ============================================================
# LEITURA DAS ABAS DO ARQUIVO
# ============================================================

abas = pd.read_excel(arquivo_entrada, sheet_name=None)

if ABA_JMS not in abas:
    raise ValueError(
        f"A aba obrigatória '{ABA_JMS}' não foi encontrada. "
        f"Abas disponíveis: {', '.join(abas.keys())}"
    )

# A relação principal é a primeira aba do arquivo que não se chama JMS.
abas_principais = [nome for nome in abas if chave_comparacao(nome) != chave_comparacao(ABA_JMS)]
if not abas_principais:
    raise ValueError("Não foi encontrada uma aba principal além da aba JMS.")

nome_aba_principal = abas_principais[0]
print(f"\nAba principal identificada: {nome_aba_principal}")
print(f"Aba JMS identificada: {ABA_JMS}")

df = preparar_base(localizar_colunas(abas[nome_aba_principal], nome_aba_principal))
df = validar_perfil_por_placa(df)

df_jms = preparar_base(localizar_colunas(abas[ABA_JMS], ABA_JMS))
df_jms, df_resumo = comparar_jms_com_relacao(df_jms, df)


# ============================================================
# SALVAR
# ============================================================

arquivo_saida = PASTA_DADOS / ARQUIVO_SAIDA

with pd.ExcelWriter(arquivo_saida, engine="openpyxl") as writer:
    df.to_excel(writer, sheet_name=ABA_RELACAO, index=False)
    df_jms.to_excel(writer, sheet_name=ABA_JMS, index=False)
    if df_resumo.empty:
        pd.DataFrame(columns=[
            "LINHA NA JMS", "PLACA", "TRANSPORTADORA NA JMS",
            "TIPO DE VEÍCULO NA JMS", "DIVERGÊNCIA ENCONTRADA",
            "TRANSPORTADORAS NA RELAÇÃO", "TIPOS NA RELAÇÃO"
        ]).to_excel(writer, sheet_name=ABA_RESUMO, index=False)
    else:
        df_resumo.to_excel(writer, sheet_name=ABA_RESUMO, index=False)


# ============================================================
# RESULTADO
# ============================================================

print("\n" + "=" * 60)
print("PROCESSAMENTO CONCLUÍDO COM SUCESSO")
print("=" * 60)

print(f"\nArquivo de origem:")
print(f"  {arquivo_entrada}")

print(f"\nArquivo gerado:")
print(f"  {arquivo_saida}")

print(f"\nLinhas processadas: {len(df)}")

print("\nColunas mantidas:")
for coluna in COLUNAS_NECESSARIAS:
    print(f"  - {coluna}")

print("\nTratamentos realizados:")
print("  ✓ Espaços duplicados removidos")
print("  ✓ Espaços no início/fim removidos")
print("  ✓ Quebras de linha removidas")
print("  ✓ Transportadores padronizados por palavra-chave e siglas")
print("  ✓ Placas sem espaços")
print("  ✓ Placas convertidas para maiúsculas")
print("  ✓ Transportadores não reconhecidos mantidos")

print(f"\nRegistros analisados na aba JMS: {len(df_jms)}")
print(f"Divergências encontradas na comparação com JMS: {len(df_resumo)}")
print("Abas geradas: RELAÇÃO PADRONIZADA, JMS e RESUMO DIVERGÊNCIAS")

print("\nTudo pronto!")
