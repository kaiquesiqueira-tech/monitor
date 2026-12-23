"""
Gera o arquivo dados.js do monitor de compras a partir dos relatórios do Protheus.

Como usar:
    1) Exporte os três browses para Excel e salve na pasta ./dados com estes nomes:
         dados/mata110.xlsx      -> Solicitações de compra em aberto
         dados/mata121.xlsx      -> Pedidos de compra em aberto
         dados/PROD_EM_PP.xlsx   -> SBZ, produtos com ponto de pedido
    2) pip install pandas openpyxl
    3) python gerar_dados.py
    4) commit e push. O site atualiza sozinho.

O script não altera o index.html: toda a lógica da tela fica lá, os dados ficam aqui.
"""

import hashlib
import json
import os
import re
import sys
import zipfile
from datetime import date, datetime
from html import unescape
from pathlib import Path
from xml.etree import ElementTree

import pandas as pd

BASE = Path(__file__).parent
ENTRADA = BASE / "dados"
SAIDA = BASE / "dados.js"

PLANILHAS = (".xlsx", ".xlsm", ".xls")


def achar(inicio):
    """Acha o arquivo pelo comeco do nome, ignorando maiusculas, sobras como
    'mata121 (1).xlsx' e extensao duplicada como 'mata121.xlsx.xlsx'.
    Havendo mais de um, fica com o mais recente."""
    if not ENTRADA.exists():
        return None
    achados = [a for a in ENTRADA.iterdir()
               if a.is_file()
               and a.name.lower().replace(" ", "_").startswith(inicio.lower())
               and a.suffix.lower() in PLANILHAS
               and not a.name.startswith("~$")]
    return max(achados, key=lambda a: a.stat().st_mtime) if achados else None


def achar_todos(inicio):
    """Todos os arquivos que começam com o nome dado. Os saldos vêm em mais de um
    arquivo porque as filiais estão em grupos diferentes no Protheus."""
    if not ENTRADA.exists():
        return []
    return sorted(a for a in ENTRADA.iterdir()
                  if a.is_file()
                  and a.name.lower().replace(" ", "_").startswith(inicio.lower())
                  and a.suffix.lower() in PLANILHAS
                  and not a.name.startswith("~$"))


DEFEITOS = []         # planilhas que existem, mas não deu para aproveitar
SAIDA_DEFEITO = 3     # código de saída com planilha ruim ou faltando; o verificar.py mantém a base anterior


def defeito(arq):
    if arq.name not in DEFEITOS:
        DEFEITOS.append(arq.name)


def parar(problema, saida):
    """Base feita com planilha pela metade engana mais do que base velha: não gera nada."""
    print(f"{problema}. Nada foi gerado: continua valendo a base anterior. {saida}")
    sys.exit(SAIDA_DEFEITO)


def parar_se_houver_defeito():
    if DEFEITOS:
        parar("Planilha com defeito: " + ", ".join(DEFEITOS),
              "Se ela estiver aberta no Excel, feche; se nao, exporte de novo e salve por cima.")


def parar_se_faltar_saldo(parm, saldos):
    """Os grupos de filiais vêm em arquivos separados: com um só, a Reposição sai pela metade."""
    grupos = {chave[:2] for chave, valor in parm.items() if valor[0] > 0}
    faltam = sorted(grupos - {chave[:2] for chave in saldos})
    if faltam:
        parar("Falta a planilha de saldo das filiais que comecam com " + " e ".join(faltam),
              "Exporte do Protheus e salve na pasta dados.")


ARQ_SC = achar("mata110")
ARQ_PC = achar("mata121")
ARQ_PP = achar("PROD_EM_PP")
ARQ_SALDO = achar_todos("SALDO")
ARQ_CCUSTO = achar_todos("CENTRO")
ARQ_CLASSE = achar_todos("CLASSE")
ARQ_SB1 = achar_todos("SB1")


def conferir_arquivos():
    faltando = [nome for nome, arq in
                (("mata110", ARQ_SC), ("mata121", ARQ_PC), ("PROD_EM_PP", ARQ_PP),
                 ("SALDO", ARQ_SALDO or None))
                if arq is None]
    if faltando:
        if ENTRADA.exists():
            tem = [a.name for a in sorted(ENTRADA.iterdir()) if a.is_file()]
            print("O que existe la: " + (", ".join(tem) if tem else "nada"))
        parar("Falta na pasta dados: " + ", ".join(faltando), "Exporte do Protheus e salve nessa pasta.")
    for rotulo, arq in (("pedidos", ARQ_PC), ("solicitacoes", ARQ_SC), ("ponto de pedido", ARQ_PP)):
        print(f"  {rotulo}: {arq.name}")
    for arq in ARQ_SALDO:
        print(f"  saldo em estoque: {arq.name}")


def texto_codigo(v):
    """Código de centro de custo ou classe de valor, sem o .0 e sem zeros na frente."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        bruto = str(int(v))
    else:
        bruto = str(v).strip()
    limpo = bruto.lstrip("0")
    return limpo if limpo else bruto


def codigo(v):
    """Normaliza código de produto para 9 dígitos com zeros à esquerda."""
    if isinstance(v, float):
        v = int(v)
    return str(v).strip().zfill(9)


def filial(texto):
    """'020102-TGM - FILIAL BARRO ALTO' -> ('020102', 'TGM')."""
    cod, resto = str(texto).split("-", 1)
    empresa = resto.split(" - ")[0].strip()
    if "BARRO ALTO 2" in resto.upper():
        empresa += " 2"
    return cod.strip(), empresa


def data(v):
    return "" if pd.isna(v) else pd.Timestamp(v).strftime("%Y-%m-%d")


def inteiro(v):
    return "" if pd.isna(v) else str(int(v)).zfill(6)


# ---------------- cadastros grandes: ler uma vez só, e depressa ----------------
# O SB1 e os saldos levam quase todo o tempo da geração e não mudam a cada publicação.
# O que foi lido de cada um fica guardado dentro da pasta .git, que nunca é publicada, e
# vale enquanto o arquivo tiver o mesmo tamanho e a mesma data e este programa não mudar.

GUARDADOS = BASE / ".git" / "monitor_leituras"


def marca_do_arquivo(arq):
    info = arq.stat()
    programa = hashlib.sha1(Path(__file__).read_bytes()).hexdigest()
    return [arq.name, info.st_size, info.st_mtime_ns, programa]


def ler_uma_vez(arq, ler):
    """Devolve ler(arq), aproveitando a leitura guardada quando o arquivo é o mesmo.
    ler devolve None quando a planilha tem defeito, e isso não é guardado."""
    guardado = GUARDADOS / (arq.name + ".json")
    marca = marca_do_arquivo(arq)
    try:
        antes = json.loads(guardado.read_text(encoding="utf-8"))
        if antes["marca"] == marca:
            return antes["lido"]
    except (OSError, ValueError, KeyError, TypeError):
        pass
    lido = ler(arq)
    try:
        # arquivo trocado durante a leitura não pode ficar guardado como se fosse o novo
        if lido is not None and (BASE / ".git").is_dir() and marca_do_arquivo(arq) == marca:
            GUARDADOS.mkdir(exist_ok=True)
            provisorio = guardado.with_suffix(f".{os.getpid()}")
            try:
                provisorio.write_text(json.dumps({"marca": marca, "lido": lido}, ensure_ascii=False), encoding="utf-8")
                os.replace(provisorio, guardado)
            finally:
                if provisorio.exists():
                    provisorio.unlink()
    except OSError:
        pass                                 # sem guardar, só fica mais lento
    return lido


VAZIOS = {"", "#N/A", "#N/A N/A", "#NA", "-1.#IND", "-1.#QNAN", "-NaN", "-nan", "1.#IND", "1.#QNAN",
          "<NA>", "N/A", "NA", "NULL", "NaN", "None", "n/a", "nan", "null"}      # os mesmos do pandas


def ler_colunas(arq, obrigatorias, opcionais=(), vazios=("",)):
    """Lê só algumas colunas direto do XML da planilha, dez vezes mais rápido do que abrir
    tudo. Devolve ([nomes achados], [linhas]), ou None se o arquivo fugir do formato
    esperado: nesse caso quem chama usa a leitura comum, que também explica o defeito.
    vazios: textos que contam como célula vazia, iguais aos da leitura comum de cada planilha."""
    try:
        with zipfile.ZipFile(arq) as z:
            livro = z.read("xl/workbook.xml").decode("utf-8")
            ligacoes = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
            rid = re.search(r'<sheet\b[^>]*?\br:id="([^"]+)"', livro).group(1)
            alvo = next(t.group(1) for r in re.findall(r"<Relationship\b[^>]*>", ligacoes)
                        if f'Id="{rid}"' in r for t in [re.search(r'Target="([^"]+)"', r)])
            folha = z.read(alvo.lstrip("/") if alvo.startswith("/") else "xl/" + alvo).decode("utf-8")
            textos = []
            if "xl/sharedStrings.xml" in z.namelist():
                ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
                for si in ElementTree.fromstring(z.read("xl/sharedStrings.xml")).iter(ns + "si"):
                    partes = [t.text or "" for t in si.findall(ns + "t")]
                    partes += [t.text or "" for r in si.findall(ns + "r") for t in r.findall(ns + "t")]
                    textos.append("".join(partes))
    except Exception:
        return None
    # toda célula tem de dizer onde está logo no começo; fora disso, leitura comum
    if folha.count('<c r="') != len(re.findall(r"<c[\s>/]", folha)) or any("x005F_" in t for t in textos):
        return None

    def valor(atributos, dentro):
        tipo = re.search(r'\bt="([^"]+)"', atributos)
        tipo = tipo.group(1) if tipo else "n"
        if tipo == "inlineStr":
            bruto = unescape("".join(re.findall(r"<t\b[^>]*>(.*?)</t>", dentro or "", re.S)))
        else:
            v = re.search(r"<v[^>]*>(.*?)</v>", dentro or "", re.S)
            if not v or (tipo == "e" and vazios is VAZIOS):      # o pandas trata erro como vazio
                return None
            if tipo == "n":
                return float(v.group(1)) if re.search(r"[.eE]", v.group(1)) else int(v.group(1))
            bruto = textos[int(v.group(1))] if tipo == "s" else unescape(v.group(1))
        return None if bruto in vazios else bruto

    corpo = r'(\d+)"([^>]*?)(?:/>|>(.*?)</c>)'
    try:
        inicio, letras = 0, None
        for linha in re.finditer(r"<row\b[^>]*?(?:/>|>(.*?)</row>)", folha, re.S):
            nomes = {}
            for c in re.finditer(r'<c r="([A-Z]+)' + corpo, linha.group(1) or "", re.S):
                nomes.setdefault(str(valor(c.group(3), c.group(4)) or "").strip(), c.group(1))
            inicio += 1
            if all(o in nomes for o in obrigatorias):
                achadas = [n for n in (*obrigatorias, *opcionais) if n in nomes]
                letras = {nomes[n]: i for i, n in enumerate(achadas)}
                inicio = linha.end()
                break
            if inicio >= 15:
                return None
        if letras is None:
            return None
        linhas = {}
        for c in re.finditer(r'<c r="(' + "|".join(sorted(letras, key=len, reverse=True)) + ")" + corpo, folha[inicio:], re.S):
            v = valor(c.group(3), c.group(4))
            if v is not None:
                linhas.setdefault(int(c.group(2)), [None] * len(letras))[letras[c.group(1)]] = v
    except (ValueError, IndexError):
        return None
    return achadas, [linhas[n] for n in sorted(linhas)]


def ler_parametros_bruto():
    """Lê o SBZ e devolve os parâmetros de estoque por filial+produto."""
    lido = ler_uma_vez(ARQ_PP, lambda arq: ler_parametros_da_planilha())
    return (lido[0], lido[1]) if lido else ({}, 0)


def ler_parametros_da_planilha():
    df = abrir_planilha(ARQ_PP, ["Filial", "Codigo", "Ponto Pedido"], "ponto de pedido")
    if df is None:
        return None
    df = df.dropna(subset=["Codigo"]).copy()
    df["cod"] = df["Codigo"].apply(codigo)
    df["fil"] = df["Filial"].astype(int).astype(str).str.zfill(6)

    def num(coluna):
        return pd.to_numeric(df[coluna], errors="coerce").fillna(0)

    campos = {
        "pp": num("Ponto Pedido"),
        "lote": num("Lote Econom."),
        "emax": num("Estoq Maximo"),
        "seg": num("Seguranca"),
        "emb": num("Qtd.Embalag."),
        "ultpreco": num("Ult. Preco"),
    }

    parm = {}
    for i, linha in df.iterrows():
        chave = linha["fil"] + "|" + linha["cod"]
        valor = [
            float(campos["pp"][i]), float(campos["lote"][i]), float(campos["emax"][i]),
            float(campos["seg"][i]), float(campos["emb"][i]), float(campos["ultpreco"][i]),
            data(linha["Ult. Compra"]), data(linha["Cons.Inicial"]), data(linha["Data Incl."]),
            str(linha["Armazem Pad."]).strip().zfill(2),
        ]
        if chave not in parm or valor[0] > parm[chave][0]:
            parm[chave] = valor

    total_pp = len(df)  # linhas com código válido
    return [parm, total_pp]



def abrir_planilha(arq, obrigatorias, rotulo, como_texto=()):
    """Abre a planilha procurando a linha de cabeçalho, em vez de confiar numa
    posição fixa. Devolve None, explica o motivo e anota o defeito quando o arquivo
    não serve; com algum defeito anotado, a base não é gerada.
    como_texto: colunas que não podem virar número, para não perder o zero da frente."""
    try:
        cru = pd.read_excel(arq, header=None, nrows=15)
    except Exception as erro:
        print(f"  {rotulo}: nao consegui abrir {arq.name} ({erro})")
        defeito(arq)
        return None

    for i in range(len(cru)):
        linha = [str(v).strip() for v in cru.iloc[i].tolist()]
        if all(any(c == nome for c in linha) for nome in obrigatorias):
            tipos = {c: str for c in cru.iloc[i].tolist() if str(c).strip() in como_texto}
            df = pd.read_excel(arq, header=i, dtype=tipos)
            df.columns = [str(c).strip() for c in df.columns]
            if df.dropna(how="all").empty:
                print(f"  {rotulo}: {arq.name} nao tem nenhuma linha")
                defeito(arq)
                return None
            return df

    achadas = [str(v).strip() for v in cru.iloc[min(2, len(cru) - 1)].tolist()
               if str(v).strip() and str(v).strip() != "nan"]
    print(f"  {rotulo}: {arq.name} nao tem as colunas {', '.join(obrigatorias)}.")
    print(f"     colunas encontradas: {', '.join(achadas[:12]) or 'nenhuma'}")
    defeito(arq)
    return None


def ler_tipos(usados):
    """Tipo do produto (MC, ME, EP, SV...) e descrição, a partir do SB1.
    A chave é o grupo de empresas (02, 10) mais o código, porque o mesmo código pode
    ter tipo diferente em cada grupo."""
    tipos, descricoes = {}, {}
    for arq in ARQ_SB1:
        lido = ler_uma_vez(arq, ler_sb1)
        if lido is None:
            continue
        tipos.update((c, v) for c, v in lido[0].items() if c.split("|")[1] in usados)
        descricoes.update((c, v) for c, v in lido[1].items() if c.split("|")[1] in usados)

    if tipos:
        contagem = {}
        for t in tipos.values():
            contagem[t] = contagem.get(t, 0) + 1
        resumo = ", ".join(f"{t} {n}" for t, n in sorted(contagem.items(), key=lambda x: -x[1])[:8])
        print(f"  tipo do produto: {len(tipos)} itens classificados ({resumo})")
    return tipos, descricoes


def linhas_do_sb1(arq):
    """Leitura comum do SB1, com openpyxl: devolve (nomes, linhas) ou None com o defeito anotado."""
    try:
        import openpyxl
    except ImportError:
        print("  tipo do produto: openpyxl nao instalado; pulando o SB1")
        return None
    try:
        wb = openpyxl.load_workbook(arq, read_only=True, data_only=True)
    except Exception as erro:
        print(f"  tipo do produto: nao consegui abrir {arq.name} ({erro})")
        defeito(arq)
        return None
    colunas, linhas = None, []
    for linha in wb[wb.sheetnames[0]].iter_rows(values_only=True):
        if colunas is None:
            nomes = [str(v).strip() if v is not None else "" for v in linha]
            if "Codigo" in nomes and "Tipo" in nomes and "Filial" in nomes:
                achadas = [n for n in ("Filial", "Tipo", "Codigo", "Descricao") if n in nomes]
                colunas = [nomes.index(n) for n in achadas]
            continue
        linhas.append([linha[i] for i in colunas])
    wb.close()
    if colunas is None:
        print(f"  tipo do produto: {arq.name} sem as colunas Filial, Tipo e Codigo")
        defeito(arq)
        return None
    return achadas, linhas


def ler_sb1(arq):
    """[{grupo|código: tipo}, {grupo|código: descrição}] do cadastro inteiro."""
    lido = ler_colunas(arq, ["Filial", "Tipo", "Codigo"], ["Descricao"]) or linhas_do_sb1(arq)
    if lido is None:
        return None
    tipos, descricoes, lidas = {}, {}, 0
    for fil, tipo, bruto, *desc in lido[1]:
        if bruto is None:
            continue
        lidas += 1
        fil = str(fil or "").strip()
        try:
            fil = str(int(float(fil))).zfill(2)
        except ValueError:
            fil = fil.zfill(2)
        chave = fil + "|" + codigo(bruto)
        tipo = str(tipo or "").strip()
        if tipo:
            tipos[chave] = tipo
        desc = str(desc[0] or "").strip() if desc else ""
        if desc:
            descricoes[chave] = desc
    if not lidas:
        print(f"  tipo do produto: {arq.name} nao tem nenhuma linha")
        defeito(arq)
        return None
    return [tipos, descricoes]


def ler_centros_de_custo():
    """Descrição do centro de custo por filial. O arquivo já traz a coluna Filial,
    então a relação é direta."""
    nomes = {}
    for arq in ARQ_CCUSTO:
        df = abrir_planilha(arq, ["Filial", "C Custo"], "centro de custo")
        if df is None:
            continue
        for _, r in df.dropna(subset=["C Custo"]).iterrows():
            fil = str(r["Filial"]).split("-")[0].strip().zfill(6)
            cod = texto_codigo(r["C Custo"])
            desc = str(r.get("Desc Moeda 1", "")).strip()
            if cod and desc and desc.lower() != "nan":
                nomes[fil + "|" + cod] = desc
    return nomes


def ler_tabelas_de_classe():
    """Cada arquivo CLASSE_* é a tabela de uma empresa. Como o arquivo não diz a
    filial, a relação é descoberta pelo uso: para cada filial fica a tabela que
    reconhece mais códigos dos pedidos e solicitações dela."""
    tabelas = {}
    for arq in ARQ_CLASSE:
        df = abrir_planilha(arq, ["Cod Cl Valor"], "classe de valor")
        if df is None:
            continue
        col_cod = next((c for c in df.columns if "Cod" in c and "Valor" in c), None)
        col_desc = next((c for c in df.columns if "Desc" in c), None)
        if not col_cod or not col_desc:
            print(f"  classe de valor: {arq.name} sem as colunas de codigo e descricao")
            defeito(arq)
            continue
        nome = arq.stem.split("_")[-1].upper()
        tabelas[nome] = {texto_codigo(r[col_cod]): str(r[col_desc]).strip()
                         for _, r in df.dropna(subset=[col_cod]).iterrows()}
    return tabelas


def relacionar_classes(tabelas, usos):
    """usos: {filial: set de códigos de classe usados}. Devolve {filial|codigo: descrição}."""
    nomes = {}
    if not tabelas:
        return nomes
    for fil, codigos in sorted(usos.items()):
        if not codigos:
            continue
        placar = sorted(((sum(1 for c in codigos if c in t), nome)
                         for nome, t in tabelas.items()), reverse=True)
        acertos, escolhida = placar[0]
        if acertos == 0:
            print(f"  classe de valor: filial {fil} sem tabela correspondente")
            continue
        print(f"  classe de valor: filial {fil} -> {escolhida} ({acertos} de {len(codigos)} codigos)")
        for cod, desc in tabelas[escolhida].items():
            nomes[fil + "|" + cod] = desc
    return nomes


# só nomes que são quantidade em estoque; colunas de valor ficam de fora de propósito
COLUNAS_SALDO = ["Saldo Atual", "Saldo Atu.", "Saldo Atu", "Qtd Atual",
                 "Qtde Atual", "Quantidade Atual", "Saldo Fisico", "Saldo"]


def ler_saldo(arq):
    """Uma planilha SB2: {fil, cod, arm, saldo, desc}, uma lista por coluna."""
    rapido = ler_colunas(arq, ["Filial", "Produto"], ["Armazem", "Nome Cientif", *COLUNAS_SALDO], VAZIOS)
    if rapido and rapido[1]:
        df = pd.DataFrame(rapido[1], columns=rapido[0]).fillna(value=float("nan"))
    else:
        df = abrir_planilha(arq, ["Filial", "Produto"], "saldo em estoque")
    if df is None:
        return None
    col_saldo = next((c for c in COLUNAS_SALDO if c in df.columns), None)
    if not col_saldo:
        print(f"  saldo em estoque: {arq.name} sem coluna de saldo.")
        print(f"     colunas: {', '.join(list(df.columns)[:12])}")
        defeito(arq)
        return None
    if col_saldo != "Saldo Atual":
        print(f"  saldo em estoque: usando a coluna '{col_saldo}' de {arq.name}")

    df = df.dropna(subset=["Produto"]).copy()
    df["fil"] = df["Filial"].astype(int).astype(str).str.zfill(6)
    df["cod"] = df["Produto"].apply(codigo)
    df["arm"] = (pd.to_numeric(df["Armazem"], errors="coerce").fillna(0).astype(int)
                 if "Armazem" in df.columns else 1)
    df["saldo"] = pd.to_numeric(df[col_saldo], errors="coerce").fillna(0).astype(float)
    df["desc"] = (df["Nome Cientif"].astype(str).str.strip()
                  if "Nome Cientif" in df.columns else "")
    return {c: df[c].tolist() for c in ("fil", "cod", "arm", "saldo", "desc")}


def ler_saldos():
    """Junta os arquivos SB2 e devolve o saldo por filial+produto.
    Usa o armazém padrão 01, que é o mesmo do cadastro de ponto de pedido,
    e cai para a soma de todos os armazéns quando o item não está no 01."""
    if not ARQ_SALDO:
        return {}, {}
    partes = []
    for arq in ARQ_SALDO:
        lido = ler_uma_vez(arq, ler_saldo)
        if lido is not None:
            partes.append(pd.DataFrame(lido))

    if not partes:
        return {}, {}
    sb2 = pd.concat(partes, ignore_index=True)

    padrao = sb2[sb2["arm"] == 1].groupby(["fil", "cod"])["saldo"].sum()
    geral = sb2.groupby(["fil", "cod"])["saldo"].sum()
    saldos = {f + "|" + c: float(v) for (f, c), v in geral.items()}
    saldos.update({f + "|" + c: float(v) for (f, c), v in padrao.items()})

    descricoes = {}
    for fil, cod, desc in zip(sb2["fil"], sb2["cod"], sb2["desc"]):
        if desc and desc != "nan":
            descricoes.setdefault(fil + "|" + cod, desc)
    return saldos, descricoes


HISTORICO = BASE / "historico.js"
RESUMO = BASE / "resumo_do_dia.txt"


def gravar_historico(saida, reposicao):
    """Guarda um retrato por dia para o gráfico de tendência. Um dia só entra uma vez:
    rodando de novo no mesmo dia, o retrato é substituído pelo mais recente."""
    hoje = date.today()
    pc_cols, sc_cols = saida["pc_cols"], saida["sc_cols"]
    i = {c: n for n, c in enumerate(pc_cols)}
    j = {c: n for n, c in enumerate(sc_cols)}

    def atraso(linha):
        return (hoje - date.fromisoformat(linha[i["entrega"]])).days

    def idade(linha):
        return (hoje - date.fromisoformat(linha[j["emissao"]])).days

    pedidos = saida["pc"]
    solic = saida["sc"]
    vencidos = [l for l in pedidos if atraso(l) > 0]

    retrato = {
        "data": hoje.isoformat(),
        "v": 2,                       # critério do retrato: carteira inteira, como a tela mostra
        "pedidos": len(pedidos),
        "vencidos": len(vencidos),
        "valor_vencido": round(sum(l[i["qtd"]] * l[i["preco"]] for l in vencidos), 2),
        "solicitacoes": len(solic),
        "paradas30": len([l for l in solic if idade(l) > 30]),
        "abaixo_pp": len(reposicao),
        # contagem por documento, usada no resumo: um pedido com vários itens conta uma vez
        "ped_abertos": len({(l[i["filial"]], l[i["pedido"]]) for l in pedidos}),
        "ped_vencidos": len({(l[i["filial"]], l[i["pedido"]]) for l in vencidos}),
        "sol_abertas": len({(l[j["filial"]], l[j["sc"]]) for l in solic}),
        "sol_paradas30": len({(l[j["filial"]], l[j["sc"]]) for l in solic if idade(l) > 30}),
    }

    antigos = []
    if HISTORICO.exists():
        texto = HISTORICO.read_text(encoding="utf-8")
        corte = texto.find("=")
        if corte > 0:
            try:
                antigos = json.loads(texto[corte + 1:].rstrip().rstrip(";"))
            except json.JSONDecodeError:
                antigos = []
    antigos = [r for r in antigos if r.get("data") != retrato["data"]]
    antigos.append(retrato)
    antigos.sort(key=lambda r: r["data"])
    antigos = antigos[-120:]                      # guarda os últimos 120 dias

    HISTORICO.write_text(
        "window.HISTORICO=" + json.dumps(antigos, ensure_ascii=False, separators=(",", ":")) + ";\n",
        encoding="utf-8")
    print(f"historico.js com {len(antigos)} dia(s) de retrato.")


def gravar_resumo(saida):
    """Texto pronto para colar no WhatsApp, com os pedidos vencidos há mais tempo."""
    hoje = date.today()
    i = {c: n for n, c in enumerate(saida["pc_cols"])}
    vencidos = [l for l in saida["pc"] if l[i["pp"]] == 2
                and (hoje - date.fromisoformat(l[i["entrega"]])).days > 0]
    vencidos.sort(key=lambda l: l[i["entrega"]])

    linhas = ["*MONITOR PC E SC — ALMOXARIFADO*", ""]
    if vencidos:
        linhas.append("*Informações do pedido:*")
        for l in vencidos[:12]:
            emissao = (date.fromisoformat(l[i["emissao"]]).strftime("%d/%m/%Y")
                       if l[i["emissao"]] else "não informada")
            linhas.append(f"• Pedido {l[i['pedido']]} — {l[i['emp']]} — {l[i['produto']]} — emissão {emissao}")
            linhas.append("  " + l[i["desc"]])
            if l[i["comprador"]]:
                linhas.append("  Comprador: " + l[i["comprador"]])
        if len(vencidos) > 12:
            linhas.append(f"…e mais {len(vencidos) - 12} itens.")
    else:
        linhas.append("Nenhum pedido vencido hoje.")

    RESUMO.write_text("\n".join(linhas), encoding="utf-8")
    print("resumo_do_dia.txt pronto para colar no WhatsApp.")


def main():
    conferir_arquivos()
    sc = abrir_planilha(ARQ_SC, ["Filial", "Numero da SC", "Produto"], "solicitacoes")
    pc = abrir_planilha(ARQ_PC, ["Filial", "Numero", "Produto"], "pedidos", como_texto=("Fornecedor",))
    if sc is None or pc is None:
        parar_se_houver_defeito()

    usados = {codigo(x) for x in pc["Produto"]} | {codigo(x) for x in sc["Produto"]}
    parm_todo, total_pp = ler_parametros_bruto()
    saldos, desc_sb2 = ler_saldos()
    parar_se_houver_defeito()
    parar_se_faltar_saldo(parm_todo, saldos)

    # saldo entra como 11º campo dos parâmetros
    for chave, valor in parm_todo.items():
        valor.append(saldos.get(chave, None))

    # o arquivo só leva o parâmetro de item que aparece em pedido, solicitação ou reposição
    abaixo = {c for c, v in parm_todo.items()
              if v[0] > 0 and v[10] is not None and v[10] < v[0]}
    parm = {c: v for c, v in parm_todo.items()
            if c.split("|")[1] in usados or c in abaixo}

    # Cadastro com ponto de pedido zerado não conta como ponto de pedido: o item existe
    # no SBZ, mas sem nível de reposição definido. Entra como "não tem".
    com_nivel = {c: v for c, v in parm.items() if v[0] > 0}

    # Melhor parâmetro do produto nas outras filiais — mas só dentro do mesmo grupo de
    # empresas. Entre grupos diferentes o mesmo código costuma ser outro produto:
    # 040800623 é saco de lixo no grupo 02 e retentor CAT no grupo 10.
    por_grupo = {}
    for chave, valor in com_nivel.items():
        fil, cod = chave.split("|")
        k = fil[:2] + "|" + cod
        if k not in por_grupo or valor[0] > por_grupo[k][0]:
            por_grupo[k] = valor

    zerados = len(parm) - len(com_nivel)
    if zerados:
        print(f"  {zerados} cadastros com ponto de pedido zerado tratados como sem ponto de pedido")

    def situacao(fil, cod):
        """2 = tem ponto de pedido na filial, 1 = em outra filial, 0 = não tem."""
        if fil + "|" + cod in com_nivel:
            return 2, com_nivel[fil + "|" + cod]
        if fil[:2] + "|" + cod in por_grupo:
            return 1, por_grupo[fil[:2] + "|" + cod]
        vazio = [0, 0, 0, 0, 0, 0, "", "", "", ""]
        if fil + "|" + cod in parm:          # existe no SBZ, porém sem nível: mantém o saldo
            vazio = list(parm[fil + "|" + cod])
            vazio[0] = 0
        return 0, vazio

    col_nome = next((c for c in ("Nome Fornecedor", "Nome Fornec", "Razao Social",
                                 "Nome do Fornecedor", "Fornecedor Nome", "Nome")
                     if c in pc.columns), None)
    if col_nome:
        print(f"  nome do fornecedor: coluna '{col_nome}'")

    col_solic = next((c for c in ("Solicitante", "Solicitado por", "Cod.Solicit",
                                  "Cod Solicitante", "Solicit", "Usuario")
                      if c in sc.columns), None)
    if col_solic:
        print(f"  solicitante: coluna '{col_solic}'")

    def texto(valor):
        """Centro de custo e classe de valor: o Excel às vezes entrega como número e
        às vezes como texto com zero na frente. Os zeros da frente são descartados
        para que documento e tabela de descrição sempre casem."""
        if pd.isna(valor):
            return ""
        if isinstance(valor, float) and valor.is_integer():
            bruto = str(int(valor))
        else:
            bruto = str(valor).strip()
        limpo = bruto.lstrip("0")
        return limpo if limpo else bruto

    pedidos = []
    for _, r in pc.iterrows():
        f, empresa = filial(r["Filial"])
        cod = codigo(r["Produto"])
        pp, p = situacao(f, cod)
        pedidos.append([
            f, empresa, str(r["Numero"]).zfill(6), cod, str(r["Descricao"]).strip(),
            float(r["Quantidade"]), str(r["Unidade"]).strip(), float(r["Prc Unitario"]),
            data(r["Data Emissao"]), data(r["Dt. Entrega"]), "" if pd.isna(r["Fornecedor"]) else str(r["Fornecedor"]).strip(),
            str(r["Comprador"]).strip(), inteiro(r["Numero da SC"]), cod[:4],
            texto(r.get("Centro Custo")), pp, p[0], p[1],
            "" if not col_nome or pd.isna(r[col_nome]) else str(r[col_nome]).strip(),
            texto(r.get("Classe Valor")),
        ])

    solicitacoes = []
    for _, r in sc.iterrows():
        f, empresa = filial(r["Filial"])
        cod = codigo(r["Produto"])
        pp, p = situacao(f, cod)
        solicitacoes.append([
            f, empresa, str(r["Numero da SC"]).zfill(6), str(r["Item da SC"]).zfill(4), cod,
            str(r["Descricao"]).strip(), float(r["Quantidade"]), str(r["Unid Medida"]).strip(),
            data(r["DT Emissao"]), cod[:4],
            texto(r.get("Centro Custo")), pp, p[0], p[1],
            texto(r.get("Classe Valor")),
            "" if not col_solic or pd.isna(r[col_solic]) else str(r[col_solic]).strip(),
        ])

    # sem a data não há como contar atraso nem idade: fica de fora, como na importação do app
    com_entrega = [l for l in pedidos if l[9]]
    com_emissao = [l for l in solicitacoes if l[8]]
    if len(com_entrega) < len(pedidos):
        print(f"  pedidos: {len(pedidos) - len(com_entrega)} linha(s) sem data de entrega ficaram de fora")
    if len(com_emissao) < len(solicitacoes):
        print(f"  solicitacoes: {len(solicitacoes) - len(com_emissao)} linha(s) sem data de emissao ficaram de fora")
    pedidos, solicitacoes = com_entrega, com_emissao

    # nomes das filiais a partir dos pedidos e solicitações
    nomes = {}
    for linha in pedidos:
        nomes[linha[0]] = linha[1]
    for linha in solicitacoes:
        nomes.setdefault(linha[0], linha[1])

    # itens abaixo do ponto de pedido
    # descrição vista em documentos, guardada por filial e por grupo de empresas
    desc_filial, desc_grupo = {}, {}
    for linha in pedidos:
        desc_filial.setdefault(linha[0] + "|" + linha[3], linha[4])
        desc_grupo.setdefault(linha[0][:2] + "|" + linha[3], linha[4])
    for linha in solicitacoes:
        desc_filial.setdefault(linha[0] + "|" + linha[4], linha[5])
        desc_grupo.setdefault(linha[0][:2] + "|" + linha[4], linha[5])

    def descricao_de(fil, cod):
        """Nunca pega a descrição de outro grupo de empresas: lá o código pode ser
        um produto completamente diferente."""
        return (desc_sb2.get(fil + "|" + cod)            # ficha de estoque da própria filial
                or desc_sb1.get(fil[:2] + "|" + cod)     # cadastro do produto no grupo
                or desc_filial.get(fil + "|" + cod)      # como aparece nos documentos da filial
                or desc_grupo.get(fil[:2] + "|" + cod)   # como aparece em outra filial do grupo
                or "Sem descrição no cadastro")

    reposicao = []
    for chave in sorted(abaixo):
        fil, cod = chave.split("|")
        v = parm_todo[chave]
        reposicao.append([fil, nomes.get(fil, fil), cod, descricao_de(fil, cod),
                          float(v[0]), float(v[1]), float(v[10])])

    # descrições de centro de custo e classe de valor, relacionadas por filial
    usos = {}
    i_cl_pc, i_fil = saida_indices = None, None
    for linha in pedidos:
        usos.setdefault(linha[0], set()).add(linha[19])
    for linha in solicitacoes:
        usos.setdefault(linha[0], set()).add(linha[14])
    for fil in usos:
        usos[fil].discard("")

    usados |= {c.split("|")[1] for c in abaixo}      # itens que só aparecem na Reposição
    tipos, desc_sb1 = ler_tipos(usados)
    nomes_cc = ler_centros_de_custo()
    nomes_cl = relacionar_classes(ler_tabelas_de_classe(), usos)
    parar_se_houver_defeito()

    # só entram no arquivo os pares que aparecem em algum documento
    usados_cc = {l[0] + "|" + l[14] for l in pedidos if l[14]} | {l[0] + "|" + l[10] for l in solicitacoes if l[10]}
    usados_cl = {l[0] + "|" + l[19] for l in pedidos if l[19]} | {l[0] + "|" + l[14] for l in solicitacoes if l[14]}
    cc_desc = {k: v for k, v in nomes_cc.items() if k in usados_cc}
    cl_desc = {k: v for k, v in nomes_cl.items() if k in usados_cl}
    print(f"  {len(cc_desc)} centros de custo e {len(cl_desc)} classes de valor com descrição")

    saida = {
        "pc_cols": ["filial", "emp", "pedido", "produto", "desc", "qtd", "um", "preco",
                    "emissao", "entrega", "forn", "comprador", "sc", "grupo", "cc",
                    "pp", "ppq", "lote", "fornnome", "classe"],
        "sc_cols": ["filial", "emp", "sc", "item", "produto", "desc", "qtd", "um",
                    "emissao", "grupo", "cc", "pp", "ppq", "lote", "classe", "solicitante"],
        "parm_cols": ["pp", "lote", "emax", "seg", "emb", "ultpreco",
                      "ultcompra", "consini", "dtincl", "armazem", "saldo"],
        "rep_cols": ["filial", "emp", "produto", "desc", "pp", "lote", "saldo"],
        "tipos": tipos,
        "ccdesc": cc_desc,
        "cldesc": cl_desc,
        "rep": reposicao,
        "pc": pedidos,
        "sc": solicitacoes,
        "parm": parm,
        "gerado": date.today().isoformat(),
        "hora": datetime.now().strftime("%H:%M"),
        "npp": total_pp,
    }

    SAIDA.write_text(
        "window.DADOS=" + json.dumps(saida, ensure_ascii=False, separators=(",", ":")) + ";\n",
        encoding="utf-8",
    )

    com_pp = sum(1 for linha in pedidos if linha[15] == 2)
    print(f"dados.js gerado com {len(pedidos)} linhas de pedido e {len(solicitacoes)} de solicitação.")
    print(f"{com_pp} linhas de pedido são de itens com ponto de pedido na própria filial.")
    if ARQ_SALDO:
        print(f"{len(reposicao)} itens estão abaixo do ponto de pedido.")
    gravar_historico(saida, reposicao)
    gravar_resumo(saida)
    print("Agora é só commitar e dar push.")


if __name__ == "__main__":
    main()
