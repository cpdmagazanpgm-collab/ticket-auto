"""Relatorio de Vendas GZ: le o relatorio exportado do sistema de vendas (TXT, XLS ou XLSX),
confere os valores, agrupa os departamentos, guarda os resultados e gera comparacoes e exportacoes.

Nao depende de Excel instalado nem da posicao das colunas: os campos sao encontrados pelo
nome do cabecalho e os departamentos pelo codigo (ex.: "000100 - LIDER")."""

import csv
import hashlib
import io
import json
import os
import re
import threading
import unicodedata
import uuid
from datetime import date, datetime, timedelta

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

TOLERANCIA = 0.011  # diferenca de centavos aceita por arredondamento

# campo interno -> nomes possiveis no cabecalho (ja normalizados: sem acento, minusculas)
CAMPOS = {
    "departamento": ("departamento", "depto"),
    "quantidade": ("quantidade",),
    "clientes": ("cli at", "clientes atendidos", "clientes"),
    "venda": ("venda", "valor de venda", "valor venda"),
    "acrescimo": ("acresc", "acrescimo", "acrescimos"),
    "finalizacoes": ("finaliz", "finalizacoes"),
    "cartao_vale": ("c vale", "cartao vale", "vale"),
    "venda_liquida": ("vd liquida", "venda liquida"),
    "rateio": ("rateio", "perc rateio", "percentual rateio"),
}
ROTULOS = {
    "departamento": "Departamento", "quantidade": "Quantidade vendida",
    "clientes": "Clientes atendidos", "venda": "Valor de venda", "acrescimo": "Acréscimos",
    "finalizacoes": "Finalizações", "cartao_vale": "Cartão/vale",
    "venda_liquida": "Venda líquida", "rateio": "Percentual de rateio",
}
OBRIGATORIOS = ("departamento", "venda")
NUMERICOS = ("quantidade", "clientes", "venda", "acrescimo", "finalizacoes", "cartao_vale",
             "venda_liquida", "rateio")
RE_CODIGO = re.compile(r"^\s*(\d{3,6})(?!\d)\s*(?:-\s*)?(.*)$")
DEMAIS = "Demais departamentos"

# Agrupamentos e exclusoes da planilha de referencia (RELATORIO DE VENDAS GZ.xlsx).
# Magazan = codigos 2xx (sem 221, que e Otica) + 000000, conferido com a aba VENDA GZ 22.
CONFIG_PADRAO = {
    "grupos": [
        {"nome": "Supermercado", "codigos": ["000100", "000102", "000103", "000105", "000500"]},
        {"nome": "Magazan", "codigos": ["000000"] + [f"000{n}" for n in range(201, 228) if n != 221]},
        {"nome": "Home Center", "codigos": ["000110"]},
        {"nome": "Farmácia", "codigos": ["000300"]},
        {"nome": "Ótica", "codigos": ["000221"]},
        {"nome": "Pet Shop", "codigos": ["000104"]},
    ],
    # Indicadores "Sem ...": base (grupo ou "Total da loja") menos os codigos excluidos.
    # Conferido: Supermercado sem 300/110/104/105 = 116.091,19 (VENDA GZ 22, "Sem Farm, HC, Pet e Buff").
    "exclusoes": [
        {"nome": "Sem Farm e HC", "base": "Supermercado", "codigos": ["000300", "000110"]},
        {"nome": "Sem Farm, HC, Pet e Buff", "base": "Supermercado", "codigos": ["000300", "000110", "000104", "000105"]},
    ],
}
BASE_TOTAL = "Total da loja"


class ErroRelatorio(Exception):
    """Problema que o usuario precisa ver (mensagem em portugues)."""


class EstruturaDesconhecida(ErroRelatorio):
    """Nao achei os campos. Traz uma previa para o usuario associar as colunas."""

    def __init__(self, previa, campos_ausentes):
        super().__init__("Não reconheci a estrutura deste arquivo. Associe as colunas abaixo.")
        self.previa = previa
        self.campos = [{"campo": c, "rotulo": ROTULOS[c], "obrigatorio": c in OBRIGATORIOS}
                       for c in CAMPOS]
        self.ausentes = campos_ausentes


# ------------------------------------------------------------------ leitura de numeros e datas
def normalizar(texto):
    t = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]+", " ", t.lower()).strip()


def numero(valor):
    """Aceita 1.234,56 / 1234,56 / 1234.56 / R$ 1.234,56 / (12,00). Vazio ou invalido vira None."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    t = str(valor).strip().replace("R$", "").replace("%", "").replace("\u00a0", "").replace(" ", "")
    if t in ("", "-", "--"):
        return None
    negativo = t.startswith("(") and t.endswith(")")
    t = t.strip("()")
    if "," in t and "." in t:
        if t.rfind(",") > t.rfind("."):
            t = t.replace(".", "").replace(",", ".")
        else:
            t = t.replace(",", "")
    elif "," in t:
        t = t.replace(",", ".")
    elif re.fullmatch(r"-?\d{1,3}(\.\d{3})+", t):      # 1.234 ou 1.234.567 = milhar
        t = t.replace(".", "")
    try:
        n = float(t)
    except ValueError:
        return None
    return -n if negativo else n


def _data_texto(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    m = re.fullmatch(r"\s*(\d{2})/(\d{2})/(\d{4})\s*", str(valor or ""))
    if not m:
        return None
    try:
        return date(int(m[3]), int(m[2]), int(m[1]))
    except ValueError:
        return None


# ------------------------------------------------------------------ leitura do arquivo
def _formato(dados):
    if dados[:4] == b"PK\x03\x04":
        return "xlsx"
    if dados[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "xls"
    return "txt"


def _separador(linhas):
    """Escolhe o separador que aparece de forma consistente nas linhas tabulares.
    Linhas de texto corrido (loja, periodo, titulo) nao contam."""
    melhor, pontos = None, 0
    for sep in ("\t", ";", "|", ","):
        cont = [linha.count(sep) for linha in linhas if sep in linha]
        if len(cont) < 2 or len(cont) < 0.3 * len(linhas):
            continue
        moda = max(set(cont), key=cont.count)
        consistencia = sum(1 for c in cont if c == moda) / len(cont)
        if moda > 0 and consistencia >= 0.6 and consistencia * moda > pontos:
            melhor, pontos = sep, consistencia * moda
    return melhor


def _linhas_texto(dados):
    if dados[:2] in (b"\xff\xfe", b"\xfe\xff"):
        texto = dados.decode("utf-16")
    else:
        try:
            texto = dados.decode("utf-8-sig")
        except UnicodeDecodeError:
            try:
                texto = dados.decode("cp1252")
            except UnicodeDecodeError:
                texto = dados.decode("latin-1")
    linhas = [l for l in texto.splitlines() if l.strip()]
    sep = _separador(linhas[:60])
    if sep is None:
        return [[l.strip()] for l in linhas]
    return [[c.strip() for c in linha] for linha in csv.reader(linhas, delimiter=sep)]


def _abas(dados):
    formato = _formato(dados)
    try:
        if formato == "xlsx":
            wb = load_workbook(io.BytesIO(dados), data_only=True, read_only=True)
            try:
                abas = [(ws.title, [list(l) for l in ws.iter_rows(values_only=True)])
                        for ws in wb.worksheets]
            finally:
                wb.close()
        elif formato == "xls":
            import xlrd
            bk = xlrd.open_workbook(file_contents=dados)
            abas = []
            for sh in bk.sheets():
                linhas = []
                for r in range(sh.nrows):
                    linha = []
                    for c in range(sh.ncols):
                        tipo, v = sh.cell_type(r, c), sh.cell_value(r, c)
                        if tipo == xlrd.XL_CELL_DATE:
                            v = xlrd.xldate_as_datetime(v, bk.datemode)
                        elif tipo in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK, xlrd.XL_CELL_ERROR):
                            v = None
                        linha.append(v)
                    linhas.append(linha)
                abas.append((sh.name, linhas))
        else:
            abas = [("texto", _linhas_texto(dados))]
    except ErroRelatorio:
        raise
    except Exception as erro:
        raise ErroRelatorio(f"Não consegui abrir este arquivo ({formato.upper()}): {erro}") from erro
    return formato, abas


def _colunas(linha):
    cols = {}
    for j, cel in enumerate(linha):
        n = normalizar(cel)
        if not n:
            continue
        for campo, aliases in CAMPOS.items():
            if n in aliases and campo not in cols:
                cols[campo] = j
    return cols


def _assinatura(linha):
    partes = [n for n in (normalizar(c) for c in linha) if n]
    return hashlib.sha1("|".join(partes).encode("utf-8")).hexdigest() if partes else ""


def _localizar(linhas, mapas, manual):
    """Devolve (indice_da_linha_de_cabecalho, {campo: coluna}, assinatura) ou None."""
    if manual:
        i = manual["linha"] - 1
        if 0 <= i < len(linhas):
            cols = {c: j for c, j in manual["campos"].items() if j is not None}
            return i, cols, _assinatura(linhas[i])
        return None
    melhor = None
    for i, linha in enumerate(linhas[:80]):
        cols = _colunas(linha)
        if all(c in cols for c in OBRIGATORIOS) and (melhor is None or len(cols) > len(melhor[1])):
            melhor = (i, cols, _assinatura(linha))
    if melhor:
        return melhor
    for i, linha in enumerate(linhas):          # mapeamento salvo em importacao anterior
        sig = _assinatura(linha)
        if sig and sig in mapas:
            return i, dict(mapas[sig]), sig
    return None


def _celula(linha, cols, campo):
    j = cols.get(campo)
    return linha[j] if j is not None and j < len(linha) else None


def _numero_linha(valor, n, campo, avisos):
    if valor is None or (isinstance(valor, str) and valor.strip() in ("", "-", "--")):
        return None
    r = numero(valor)
    if r is None:
        avisos.append(f"Linha {n}: não consegui ler o valor de {ROTULOS[campo]} ({valor!r}).")
    return r


def _extrair(linhas, i_cab, cols, avisos):
    deps, total = [], None
    for n, linha in enumerate(linhas[i_cab + 1:], start=i_cab + 2):
        rotulo = str(_celula(linha, cols, "departamento") or "").strip()
        if not rotulo:
            continue
        numeros = {c: _numero_linha(_celula(linha, cols, c), n, c, avisos) for c in NUMERICOS}
        if normalizar(rotulo).startswith("total"):
            total = {"linha": n, **numeros}
            continue
        m = RE_CODIGO.match(rotulo)
        if not m:
            if any(v is not None for v in numeros.values()):
                avisos.append(f"Linha {n}: não identifiquei o código do departamento ({rotulo!r}); linha ignorada.")
            continue
        if numeros["venda"] is None:
            avisos.append(f"Linha {n} ({m.group(1)}): sem valor de venda; linha ignorada.")
            continue
        deps.append({"linha": n, "codigo": m.group(1).zfill(6),
                     "nome": m.group(2).strip() or f"Departamento {m.group(1).zfill(6)}", **numeros})
    return deps, total


def _metadados(linhas, i_cab, avisos):
    textos, data_rel = [], None
    for linha in linhas[:i_cab]:
        linha_periodo = any("periodo" in normalizar(c) for c in linha if c not in (None, ""))
        for c in linha:
            if c in (None, ""):
                continue
            textos.append(str(c))
            d = _data_texto(c)
            if d and data_rel is None and not linha_periodo:
                data_rel = d
    bloco = "\n".join(textos)
    m = re.search(r"\bloja\b\W*(\d+)", bloco, re.I)
    loja = m.group(1) if m else ""
    if not loja:
        avisos.append("Loja não identificada no relatório.")
    ini = fim = None
    m = re.search(r"Per.{1,2}odo:?\s*(\d{2}/\d{2}/\d{4})\s*(?:-|a|até)\s*(\d{2}/\d{2}/\d{4})", bloco, re.I)
    if m:
        ini, fim = _data_texto(m.group(1)), _data_texto(m.group(2))
    if fim is None:
        fim = data_rel
    if ini is None:
        ini = fim
        if ini is not None:
            avisos.append("Período não encontrado; usei a data do relatório como período.")
    if data_rel is None:
        data_rel = fim
    if data_rel is None:
        raise ErroRelatorio("Não encontrei a data do relatório nem o período de movimentação.")
    m = re.search(r"Relat.{1,3}rio:\s*([^\n]+)", bloco, re.I)
    if m and "departamento" not in normalizar(m.group(1)):
        avisos.append(f"O relatório é do tipo “{m.group(1).strip()}”, e não o de departamento. "
                      "Confira antes de usar os números.")
    m = re.search(r"Valor:\s*(\S+)", bloco, re.I)
    if m and normalizar(m.group(1)).startswith("liquid"):
        base = "liquido"
    else:
        base = "bruto"
        if not m:
            avisos.append("O relatório não indica se o valor é bruto ou líquido; usei o valor de venda.")
    return loja, data_rel, ini, fim, base


def ler_relatorio(dados, nome, mapas=None, manual=None):
    """Le um relatorio (TXT, XLS ou XLSX) e devolve um dicionario pronto para guardar.

    `mapas` e o mapeamento salvo de importacoes anteriores; `manual` e o mapeamento escolhido
    pelo usuario quando a estrutura nao e reconhecida: {"linha": n, "campos": {campo: coluna}}."""
    formato, abas = _abas(dados)
    achado, titulo, linhas = None, "", []
    for titulo, linhas in abas:
        achado = _localizar(linhas, mapas or {}, manual)
        if achado:
            break
    if not achado:
        previa_linhas = abas[0][1] if abas else []
        previa = [[str(c or "")[:40] for c in linha[:20]] for linha in previa_linhas[:15]]
        ausentes = [c for c in OBRIGATORIOS if c not in _colunas_de_todas(previa_linhas)]
        raise EstruturaDesconhecida(previa, ausentes)
    i_cab, cols, assinatura = achado
    ausentes = [c for c in OBRIGATORIOS if c not in cols]
    if ausentes:
        raise EstruturaDesconhecida([[str(c or "")[:40] for c in l[:20]] for l in linhas[:15]], ausentes)

    avisos = []
    deps, total = _extrair(linhas, i_cab, cols, avisos)
    if not deps:
        raise ErroRelatorio("Nenhum departamento com código foi encontrado no relatório.")
    loja, data_rel, ini, fim, base = _metadados(linhas, i_cab, avisos)

    for d in deps:
        calc = d["venda"] + abs(d["acrescimo"] or 0) - abs(d["finalizacoes"] or 0) - abs(d["cartao_vale"] or 0)
        d["liquida_calculada"] = round(calc, 2)
        d["liquida"] = d["venda_liquida"] if d["venda_liquida"] is not None else round(calc, 2)
        d["faturamento"] = d["liquida"] if base == "liquido" else d["venda"]

    rel = {
        "formato": formato, "planilha": titulo, "arquivo": nome,
        "loja": loja, "data_relatorio": data_rel.isoformat(),
        "periodo_inicio": ini.isoformat(), "periodo_fim": fim.isoformat(), "valor_base": base,
        "assinatura": assinatura,
        "cabecalho": {"linha": i_cab + 1, "campos": cols},
        "departamentos": deps, "total_informado": total, "avisos": avisos,
    }
    rel["validacoes"] = conferir(rel)
    return rel


def _colunas_de_todas(linhas):
    cols = {}
    for linha in linhas:
        cols.update(_colunas(linha))
    return cols


def conferir(rel):
    """Compara o que o relatorio informa com o que foi calculado. Nada e corrigido em silencio."""
    res = []

    def add(nivel, msg, esperado=None, informado=None):
        res.append({"nivel": nivel, "mensagem": msg,
                    "esperado": None if esperado is None else round(esperado, 2),
                    "informado": None if informado is None else round(informado, 2)})

    deps, tot = rel["departamentos"], rel["total_informado"]
    soma_venda = sum(d["venda"] for d in deps)
    soma_cli = sum(d["clientes"] or 0 for d in deps)
    soma_liq = sum(d["liquida"] for d in deps)
    if tot:
        for campo, rotulo, soma in (("venda", "vendas", soma_venda), ("clientes", "clientes", soma_cli),
                                    ("venda_liquida", "vendas líquidas", soma_liq)):
            if tot.get(campo) is None:
                continue
            ok = abs(soma - tot[campo]) <= TOLERANCIA
            add("ok" if ok else "erro", f"Soma dos departamentos x total do relatório ({rotulo})",
                soma, tot[campo])
    else:
        add("aviso", "O relatório não traz linha de total para conferir.")
    for d in deps:
        if d["venda_liquida"] is not None and abs(d["liquida_calculada"] - d["venda_liquida"]) > TOLERANCIA:
            add("aviso", f"{d['codigo']} {d['nome']}: venda líquida informada difere do cálculo "
                         "(venda + acréscimos − finalizações − cartão/vale)",
                d["liquida_calculada"], d["venda_liquida"])
        if d["rateio"] is not None and soma_venda:
            calc = d["venda"] / soma_venda * 100
            if abs(calc - d["rateio"]) > 0.01:
                add("aviso", f"{d['codigo']} {d['nome']}: percentual de rateio informado difere do cálculo",
                    calc, d["rateio"])
    codigos = [d["codigo"] for d in deps]
    repetidos = sorted({c for c in codigos if codigos.count(c) > 1})
    if repetidos:
        add("aviso", "Código de departamento repetido no relatório: " + ", ".join(repetidos))
    return res


def _grupo_de(codigo, config):
    for g in config["grupos"]:
        if codigo in g["codigos"]:
            return g["nome"]
    return DEMAIS


# ------------------------------------------------------------------ armazenamento
def _codigo6(valor):
    return str(valor).strip().zfill(6)


class Armazem:
    """Guarda cada importacao em um JSON proprio (dados_gz/relatorios) e o original em dados_gz/originais."""

    def __init__(self, pasta):
        self.pasta = pasta
        self.trava = threading.Lock()
        self.rel_dir = os.path.join(pasta, "relatorios")
        self.orig_dir = os.path.join(pasta, "originais")
        os.makedirs(self.rel_dir, exist_ok=True)
        os.makedirs(self.orig_dir, exist_ok=True)
        self.arq_config = os.path.join(pasta, "config.json")
        self.arq_mapas = os.path.join(pasta, "mapeamentos.json")

    @staticmethod
    def _ler(caminho, padrao):
        if not os.path.exists(caminho):
            return json.loads(json.dumps(padrao))
        with open(caminho, encoding="utf-8") as arq:
            return json.load(arq)

    @staticmethod
    def _gravar(caminho, dados):
        tmp = caminho + ".tmp"
        with open(tmp, "w", encoding="utf-8") as arq:
            json.dump(dados, arq, ensure_ascii=False, indent=1)
        os.replace(tmp, caminho)

    def todos(self):
        """Todas as importacoes, inclusive as substituidas (nada e apagado)."""
        out = []
        for nome in os.listdir(self.rel_dir):
            if nome.endswith(".json"):
                out.append(self._ler(os.path.join(self.rel_dir, nome), {}))
        return sorted(out, key=lambda r: (r["periodo_inicio"], r["importado_em"]))

    def ativos(self):
        return [r for r in self.todos() if not r.get("substituido_por")]

    def ativo_por_hash(self, sha):
        return next((r for r in self.ativos() if r["sha256"] == sha), None)

    def conflito(self, loja, ini, fim):
        return next((r for r in self.ativos()
                     if r["loja"] == loja and r["periodo_inicio"] == ini and r["periodo_fim"] == fim), None)

    def salvar(self, rel, sha, dados, substitui=None):
        with self.trava:
            agora = datetime.now()
            rel_id = f"{agora:%Y%m%d%H%M%S}-{uuid.uuid4().hex[:6]}"
            rel = {**rel, "id": rel_id, "sha256": sha, "importado_em": agora.isoformat(timespec="seconds"),
                   "substituido_por": None}
            ext = {"xlsx": ".xlsx", "xls": ".xls"}.get(rel["formato"], ".txt")
            orig = os.path.join(self.orig_dir, sha + ext)
            if not os.path.exists(orig):
                with open(orig, "wb") as arq:
                    arq.write(dados)
            self._gravar(os.path.join(self.rel_dir, rel_id + ".json"), rel)
            if substitui:
                antigo = self._ler(os.path.join(self.rel_dir, substitui + ".json"), None)
                antigo["substituido_por"] = rel_id
                self._gravar(os.path.join(self.rel_dir, substitui + ".json"), antigo)
        return rel_id

    def config(self):
        cfg = self._ler(self.arq_config, CONFIG_PADRAO)
        return cfg

    def salvar_config(self, cfg):
        limpo = validar_config(cfg)
        with self.trava:
            self._gravar(self.arq_config, limpo)
        return limpo

    def mapas(self):
        return self._ler(self.arq_mapas, {})

    def salvar_mapa(self, assinatura, campos):
        if not assinatura:
            return
        with self.trava:
            mapas = self.mapas()
            mapas[assinatura] = {c: j for c, j in campos.items() if j is not None}
            self._gravar(self.arq_mapas, mapas)


def validar_config(cfg):
    grupos, exclusoes, vistos = [], [], {}
    nomes = set()
    for g in cfg.get("grupos", []):
        nome = str(g.get("nome", "")).strip()
        if not nome or nome == DEMAIS:
            raise ErroRelatorio("Cada grupo precisa de um nome (e não pode ser 'Demais departamentos').")
        if nome in nomes:
            raise ErroRelatorio(f"O grupo '{nome}' está repetido.")
        nomes.add(nome)
        codigos = _codigos(g.get("codigos", []))
        for c in codigos:
            if c in vistos:
                raise ErroRelatorio(f"O departamento {c} está nos grupos '{vistos[c]}' e '{nome}'. "
                                    "Cada departamento só pode estar em um grupo.")
            vistos[c] = nome
        grupos.append({"nome": nome, "codigos": codigos})
    for ex in cfg.get("exclusoes", []):
        nome = str(ex.get("nome", "")).strip()
        if not nome:
            raise ErroRelatorio("Cada indicador de exclusão precisa de um nome.")
        base = str(ex.get("base") or BASE_TOTAL).strip()
        if base != BASE_TOTAL and base not in nomes:
            raise ErroRelatorio(f"O indicador '{nome}' usa a base '{base}', que não existe nos grupos.")
        exclusoes.append({"nome": nome, "base": base, "codigos": _codigos(ex.get("codigos", []))})
    return {"grupos": grupos, "exclusoes": exclusoes}


def _codigos(valor):
    if isinstance(valor, str):
        valor = re.split(r"[,;\s]+", valor)
    saida = []
    for c in valor:
        c = str(c).strip()
        if not c:
            continue
        if not c.isdigit() or len(c) > 6:
            raise ErroRelatorio(f"Código de departamento inválido: {c!r}. Use até 6 números, ex.: 000100.")
        saida.append(_codigo6(c))
    return saida


def importar(armazem, dados, nome, substituir=False, manual=None, progresso=lambda p, t: None):
    """Importa um relatorio. Devolve um dicionario com 'estado': ok, ja_importado ou conflito."""
    sha = hashlib.sha256(dados).hexdigest()
    progresso(10, "Conferindo o arquivo")
    ja = armazem.ativo_por_hash(sha)
    if ja:
        return {"estado": "ja_importado", "id": ja["id"], "data": ja["data_relatorio"],
                "importado_em": ja["importado_em"]}
    progresso(30, "Lendo o relatório")
    rel = ler_relatorio(dados, nome, mapas=armazem.mapas(), manual=manual)
    if manual:
        armazem.salvar_mapa(rel["assinatura"], manual["campos"])
    progresso(70, "Conferindo os valores")
    conflito = armazem.conflito(rel["loja"], rel["periodo_inicio"], rel["periodo_fim"])
    if conflito and not substituir:
        return {"estado": "conflito", "id": conflito["id"], "importado_em": conflito["importado_em"],
                "data": conflito["data_relatorio"], "loja": rel["loja"]}
    progresso(85, "Gravando os resultados")
    rel_id = armazem.salvar(rel, sha, dados, substitui=conflito["id"] if conflito else None)
    progresso(100, "Pronto")
    return {"estado": "ok", "id": rel_id, "substituiu": conflito["id"] if conflito else None,
            "avisos": rel["avisos"], "validacoes": rel["validacoes"], "data": rel["data_relatorio"],
            "loja": rel["loja"]}


# ------------------------------------------------------------------ calculo e visoes
def selecionar(relatorios, loja=None, ini=None, fim=None):
    """Relatorios ativos, um por loja e periodo (o importado mais recente), dentro do intervalo."""
    mais_novo = {}
    for r in relatorios:
        if r.get("substituido_por"):
            continue
        if loja and r["loja"] != loja:
            continue
        if ini and r["periodo_inicio"] < ini.isoformat():
            continue
        if fim and r["periodo_fim"] > fim.isoformat():
            continue
        chave = (r["loja"], r["periodo_inicio"], r["periodo_fim"])
        if chave not in mais_novo or r["importado_em"] > mais_novo[chave]["importado_em"]:
            mais_novo[chave] = r
    return sorted(mais_novo.values(), key=lambda r: (r["periodo_inicio"], r["loja"]))


def consolidar(relatorios):
    """Soma os departamentos de varios relatorios. Mesmo codigo = mesmo departamento."""
    dep = {}
    for rel in relatorios:
        for d in rel["departamentos"]:
            acc = dep.setdefault(d["codigo"], {"codigo": d["codigo"], "nome": d["nome"], "quantidade": 0.0,
                                               "clientes": 0.0, "venda": 0.0, "liquida": 0.0,
                                               "faturamento": 0.0})
            acc["nome"] = d["nome"]
            acc["quantidade"] += d["quantidade"] or 0
            acc["clientes"] += d["clientes"] or 0
            acc["venda"] += d["venda"]
            acc["liquida"] += d["liquida"]
            acc["faturamento"] += d["faturamento"]
    return dep


def _somar(nome, membros, total_fat):
    fat = sum(d["faturamento"] for d in membros)
    cli = sum(d["clientes"] for d in membros)
    return {"nome": nome, "venda": sum(d["venda"] for d in membros),
            "liquida": sum(d["liquida"] for d in membros), "faturamento": fat, "clientes": cli,
            "quantidade": sum(d["quantidade"] for d in membros),
            "participacao": fat / total_fat if total_fat else 0,
            "ticket": fat / cli if cli else None, "departamentos": len(membros)}


def montar_visao(relatorios, config, depto=None):
    dep = consolidar(relatorios)
    total_fat = sum(d["faturamento"] for d in dep.values())
    total_cli = sum(d["clientes"] for d in dep.values())
    lista = []
    for d in dep.values():
        item = {**d, "grupo": _grupo_de(d["codigo"], config),
                "ticket": d["faturamento"] / d["clientes"] if d["clientes"] else None,
                "participacao": d["faturamento"] / total_fat if total_fat else 0,
                "participacao_clientes": d["clientes"] / total_cli if total_cli else 0}
        lista.append(item)
    lista.sort(key=lambda d: -d["faturamento"])

    ordem = [g["nome"] for g in config["grupos"]] + [DEMAIS]
    grupos = []
    for nome in ordem:
        membros = [d for d in lista if d["grupo"] == nome]
        if membros or nome != DEMAIS:
            grupos.append(_somar(nome, membros, total_fat))
    exclusoes = []
    for ex in config["exclusoes"]:
        excl = set(ex["codigos"])
        base = ex.get("base") or BASE_TOTAL
        universo = lista if base == BASE_TOTAL else [d for d in lista if d["grupo"] == base]
        membros = [d for d in universo if d["codigo"] not in excl]
        exclusoes.append({**_somar(ex["nome"], membros, total_fat), "base": base, "excluidos": ex["codigos"]})

    total = _somar("Total da loja", lista, total_fat)
    visiveis = [d for d in lista if not depto or d["codigo"] == depto]
    filtro = None
    if depto:
        filtro = _somar(next((d["nome"] for d in lista if d["codigo"] == depto), depto),
                        visiveis, total_fat)
        filtro["codigo"] = depto
    datas = sorted({r["data_relatorio"] for r in relatorios})
    return {
        "total": total, "filtro": filtro, "grupos": grupos, "exclusoes": exclusoes,
        "departamentos": visiveis, "ranking": visiveis[:10],
        "dias": [{"data": r["data_relatorio"], "loja": r["loja"], "periodo": periodo_texto(r["periodo_inicio"], r["periodo_fim"]),
                  "faturamento": sum(d["faturamento"] for d in r["departamentos"]),
                  "clientes": sum(d["clientes"] or 0 for d in r["departamentos"]),
                  "id": r["id"], "importado_em": r["importado_em"]} for r in relatorios],
        "lojas": sorted({r["loja"] for r in relatorios if r["loja"]}),
        "opcoes_departamento": [{"codigo": d["codigo"], "nome": d["nome"]} for d in lista],
        "dias_com_dados": len(datas),
        "periodo": periodo_texto(min((r["periodo_inicio"] for r in relatorios), default=""),
                            max((r["periodo_fim"] for r in relatorios), default="")),
        "alertas": [{"data": r["data_relatorio"], "loja": r["loja"], **v}
                    for r in relatorios for v in r["validacoes"] if v["nivel"] != "ok"]
                   + [{"data": r["data_relatorio"], "loja": r["loja"], "nivel": "aviso", "mensagem": a}
                      for r in relatorios for a in r["avisos"]],
    }


def periodo_texto(ini, fim):
    if not ini:
        return ""
    a = _data_iso(ini)
    b = _data_iso(fim)
    return f"{a:%d/%m/%Y}" if a == b else f"{a:%d/%m/%Y} a {b:%d/%m/%Y}"


def _data_iso(texto):
    return date.fromisoformat(texto)


def intervalo(tipo, d):
    """Periodo (inicio, fim) que contem a data d, para comparar dia, semana, mes ou ano."""
    if tipo == "dia":
        return d, d
    if tipo == "semana":
        ini = d - timedelta(days=d.weekday())
        return ini, ini + timedelta(days=6)
    if tipo == "mes":
        ini = d.replace(day=1)
        fim = (ini + timedelta(days=32)).replace(day=1) - timedelta(days=1)
        return ini, fim
    if tipo == "ano":
        return date(d.year, 1, 1), date(d.year, 12, 31)
    raise ErroRelatorio("Escolha dia, semana, mês ou ano para comparar.")


def comparar(relatorios, config, tipo, data_a, data_b, loja=None):
    ini_a, fim_a = intervalo(tipo, data_a)
    ini_b, fim_b = intervalo(tipo, data_b)
    ra = selecionar(relatorios, loja, ini_a, fim_a)
    rb = selecionar(relatorios, loja, ini_b, fim_b)
    if not ra and not rb:
        raise ErroRelatorio("Não há relatórios importados nestes dois períodos. "
                            "Importe os relatórios e tente de novo.")
    if not ra or not rb:
        faltou = "primeiro" if not ra else "segundo"
        raise ErroRelatorio(f"Não há relatório importado para o {faltou} período. "
                            "Importe os relatórios que faltam e tente de novo.")

    def resumo(lista, ini, fim):
        dep = consolidar(lista)
        fat = sum(d["faturamento"] for d in dep.values())
        cli = sum(d["clientes"] for d in dep.values())
        return dep, {"periodo": periodo_texto(ini.isoformat(), fim.isoformat()), "dias": len({r["data_relatorio"] for r in lista}),
                     "faturamento": fat, "clientes": cli, "ticket": fat / cli if cli else None}

    dep_a, a = resumo(ra, ini_a, fim_a)
    dep_b, b = resumo(rb, ini_b, fim_b)

    def var(atual, anterior):
        return (atual - anterior) / anterior if anterior else None

    linhas = []
    for codigo in sorted(set(dep_a) | set(dep_b)):
        da, db = dep_a.get(codigo), dep_b.get(codigo)
        fa = da["faturamento"] if da else 0.0
        fb = db["faturamento"] if db else 0.0
        nome = (db or da)["nome"]
        linhas.append({"codigo": codigo, "nome": nome, "grupo": _grupo_de(codigo, config),
                       "anterior": fa, "atual": fb, "diferenca": fb - fa, "variacao": var(fb, fa),
                       "clientes_anterior": da["clientes"] if da else 0, "clientes_atual": db["clientes"] if db else 0})
    linhas.sort(key=lambda l: -l["diferenca"])
    diff = b["faturamento"] - a["faturamento"]
    return {
        "tipo": tipo, "anterior": a, "atual": b,
        "diferenca": diff, "variacao": var(b["faturamento"], a["faturamento"]),
        "clientes_variacao": var(b["clientes"], a["clientes"]),
        "ticket_diferenca": (b["ticket"] - a["ticket"]) if a["ticket"] and b["ticket"] else None,
        "departamentos": linhas,
        "cresceram": [l for l in linhas if l["diferenca"] > TOLERANCIA][:10],
        "cairam": sorted([l for l in linhas if l["diferenca"] < -TOLERANCIA], key=lambda l: l["diferenca"])[:10],
    }


# ------------------------------------------------------------------ exportacao
def _csv_numero(v):
    return "" if v is None else f"{v:.2f}".replace(".", ",")


def exportar_csv(visao):
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";")
    w.writerow(["Código", "Departamento", "Grupo", "Quantidade", "Clientes", "Venda", "Venda líquida",
                "Faturamento", "Ticket médio", "Participação (%)"])
    for d in visao["departamentos"]:
        w.writerow([d["codigo"], d["nome"], d["grupo"], _csv_numero(d["quantidade"]), _csv_numero(d["clientes"]),
                    _csv_numero(d["venda"]), _csv_numero(d["liquida"]), _csv_numero(d["faturamento"]),
                    _csv_numero(d["ticket"]), _csv_numero(d["participacao"] * 100)])
    w.writerow([])
    w.writerow(["Grupo", "", "", "", "Clientes", "Venda", "Venda líquida", "Faturamento", "Ticket médio", "Participação (%)"])
    for g in visao["grupos"] + visao["exclusoes"]:
        w.writerow([g["nome"], "", "", "", _csv_numero(g["clientes"]), _csv_numero(g["venda"]),
                    _csv_numero(g["liquida"]), _csv_numero(g["faturamento"]), _csv_numero(g["ticket"]),
                    _csv_numero(g["participacao"] * 100)])
    return ("\ufeff" + buf.getvalue()).encode("utf-8")


def exportar_xlsx(visao):
    wb = Workbook()
    negrito = Font(bold=True)
    t = visao["total"]

    def aba(nome, cabecalho, linhas, formatos):
        ws = wb.create_sheet(nome)
        ws.append(cabecalho)
        for c in ws[1]:
            c.font = negrito
        for linha in linhas:
            ws.append(linha)
        for col, fmt in formatos.items():
            for c in ws[col][1:]:
                c.number_format = fmt
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = max(12, min(40, max(len(str(c.value or "")) for c in col) + 2))
        ws.freeze_panes = "A2"
        return ws

    wb.remove(wb.active)
    resumo = [["Período", visao["periodo"]], ["Lojas", ", ".join(visao["lojas"])],
              ["Dias com relatório", visao["dias_com_dados"]], [],
              ["Venda total", t["venda"]], ["Venda líquida total", t["liquida"]],
              ["Faturamento considerado", t["faturamento"]], ["Clientes", t["clientes"]],
              ["Ticket médio geral", t["ticket"]], ["Departamentos", t["departamentos"]]]
    ws = wb.create_sheet("Resumo geral")
    for linha in resumo:
        ws.append(linha)
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 34
    for r in (5, 6, 7, 9):
        ws.cell(r, 2).number_format = 'R$ #,##0.00'
    ws.cell(8, 2).number_format = "#,##0"
    for r in range(1, 11):
        ws.cell(r, 1).font = negrito

    dep_linhas = [[d["codigo"], d["nome"], d["grupo"], d["quantidade"], d["clientes"], d["venda"], d["liquida"],
                   d["faturamento"], d["participacao"]] for d in visao["departamentos"]]
    aba("Departamentos", ["Código", "Departamento", "Grupo", "Quantidade", "Clientes", "Venda", "Venda líquida",
                          "Faturamento", "Participação"], dep_linhas,
        {"F": "#,##0.00", "G": "#,##0.00", "H": "#,##0.00", "I": "0.00%", "D": "#,##0", "E": "#,##0"})

    grp = [[g["nome"], g["departamentos"], g["venda"], g["liquida"], g["faturamento"], g["participacao"], g["ticket"]]
           for g in visao["grupos"]] + [[e["nome"] + " (indicador)", "", e["venda"], e["liquida"], e["faturamento"],
                                         e["participacao"], e["ticket"]] for e in visao["exclusoes"]]
    aba("Agrupamentos", ["Grupo", "Departamentos", "Venda", "Venda líquida", "Faturamento", "Participação", "Ticket médio"],
        grp, {"C": "#,##0.00", "D": "#,##0.00", "E": "#,##0.00", "F": "0.00%", "G": "#,##0.00"})

    cli = [[d["codigo"], d["nome"], d["clientes"], d["participacao_clientes"], d["quantidade"]]
           for d in visao["departamentos"]]
    aba("Clientes", ["Código", "Departamento", "Clientes atendidos", "Participação em clientes", "Quantidade vendida"],
        cli, {"C": "#,##0", "D": "0.00%", "E": "#,##0"})

    tic = [[d["codigo"], d["nome"], d["faturamento"], d["clientes"], d["ticket"]] for d in visao["departamentos"]]
    tic += [["", g["nome"] + " (grupo)", g["faturamento"], g["clientes"], g["ticket"]] for g in visao["grupos"]]
    aba("Ticket médio", ["Código", "Departamento", "Faturamento", "Clientes", "Ticket médio"], tic,
        {"C": "#,##0.00", "D": "#,##0", "E": "#,##0.00"})

    saida = io.BytesIO()
    wb.save(saida)
    return saida.getvalue()


def exportar_pdf(visao):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    def moeda(v):
        return "" if v is None else "R$ " + f"{v:,.2f}".replace(",", "@").replace(".", ",").replace("@", ".")

    def pct(v):
        return "" if v is None else f"{v * 100:.2f}%".replace(".", ",")

    def inteiro(v):
        return "" if v is None else f"{v:,.0f}".replace(",", ".")

    estilos = getSampleStyleSheet()
    saida = io.BytesIO()
    doc = SimpleDocTemplate(saida, pagesize=landscape(A4), leftMargin=28, rightMargin=28, topMargin=28, bottomMargin=28,
                            title="Relatório de Vendas GZ")
    t = visao["total"]
    historia = [Paragraph("Relatório de Vendas GZ", estilos["Title"]),
                Paragraph(f"Período: {visao['periodo']} · Lojas: {', '.join(visao['lojas'])} · "
                          f"Faturamento: {moeda(t['faturamento'])} · Clientes: {inteiro(t['clientes'])} · "
                          f"Ticket médio: {moeda(t['ticket'])}", estilos["Normal"]), Spacer(1, 12)]

    def tabela(titulo, cabecalho, linhas):
        historia.append(Paragraph(titulo, estilos["Heading2"]))
        tb = Table([cabecalho] + linhas, repeatRows=1)
        tb.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#9f0000")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 8),
            ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#fdf1f1")]),
            ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#e5e7eb")),
        ]))
        historia.extend([tb, Spacer(1, 10)])

    tabela("Departamentos", ["Código", "Departamento", "Grupo", "Clientes", "Venda", "Venda líquida",
                             "Faturamento", "Ticket", "Part."],
           [[d["codigo"], d["nome"], d["grupo"], inteiro(d["clientes"]), moeda(d["venda"]), moeda(d["liquida"]),
             moeda(d["faturamento"]), moeda(d["ticket"]), pct(d["participacao"])] for d in visao["departamentos"]])
    tabela("Agrupamentos e indicadores",
           ["Grupo", "Departamentos", "Clientes", "Faturamento", "Ticket", "Participação"],
           [[g["nome"], g["departamentos"], inteiro(g["clientes"]), moeda(g["faturamento"]), moeda(g["ticket"]),
             pct(g["participacao"])] for g in visao["grupos"] + visao["exclusoes"]])
    doc.build(historia)
    return saida.getvalue()
