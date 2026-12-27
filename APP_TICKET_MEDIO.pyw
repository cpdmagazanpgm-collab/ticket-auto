"""APP TICKET MEDIO - le o Relatorio de Vendas GZ, recebe os valores manuais,
grava na planilha Ticket Medio pelo proprio Excel e gera os PDFs."""

import base64
import glob
import io
import json
import os
import re
import secrets
import shutil
import subprocess
import tempfile
import threading
import time
import traceback
import webbrowser
from datetime import date, datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs, unquote

from openpyxl import load_workbook

import relatorio_gz as rg

PASTA_APP = os.path.dirname(os.path.abspath(__file__))
PASTA_BACKUP = os.path.join(PASTA_APP, "backups")
ARMAZEM_GZ = rg.Armazem(os.path.join(PASTA_APP, "dados_gz"))

# Setores que vem do relatorio: nome no relatorio -> (aba, col venda, col clientes, col data, rotulo)
AUTOMATICOS = {
    "PETSHOP": ("PET BTeVET", "C", "D", "B", "Pets Líder"),
    "SUPERMERCADO": ("SUP", "H", "I", "A", "Supermercado"),
    "FARMACIA": ("FARMA", "H", "I", "A", "Farmácia"),
    "HOME CENTER": ("HOME CENTER", "H", "I", "A", "Home Center"),
}

# Setores digitados na tela: rotulo -> (aba, col venda, col clientes, col data)
MANUAIS = {
    "Banho e Tosa": ("PET BTeVET", "G", "H", "B"),
    "Consultório": ("PET BTeVET", "K", "L", "B"),
    "J Restaurante": ("J RESTAURANTE", "H", "I", "A"),
}

# Aba -> nome do PDF
PDFS = {
    "PET BTeVET": "PET",
    "SUP": "SUPERMERCADO",
    "FARMA": "FARMACIA",
    "HOME CENTER": "HOME CENTER",
    "J RESTAURANTE": "J RESTAURANTE",
}


# ------------------------------------------------------------------ numeros
def ler_dinheiro(texto):
    """Aceita 1.395,35 / 1395,35 / 1395.35 / R$ 1.395,35."""
    t = re.sub(r"^R\$\s*", "", texto.strip(), flags=re.IGNORECASE)
    if re.fullmatch(r"\d{1,3}(\.\d{3})+(,\d{1,2})?", t):
        t = t.replace(".", "").replace(",", ".")
    elif re.fullmatch(r"\d+(,\d{1,2})?", t):
        t = t.replace(",", ".")
    elif not re.fullmatch(r"\d+\.\d{1,2}", t):
        raise ValueError(f"Valor de venda inválido: {texto!r}. Exemplo: 1.395,35")
    return float(t)


def ler_clientes(texto):
    t = texto.strip()
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        t = t.replace(".", "")
    if not re.fullmatch(r"\d+", t):
        raise ValueError(f"Quantidade de clientes inválida: {texto!r}. Use um número inteiro.")
    return int(t)


def dinheiro(valor):
    if not isinstance(valor, (int, float)):
        return ""
    return f"{valor:,.2f}".replace(",", "@").replace(".", ",").replace("@", ".")


# ------------------------------------------------------------------ planilhas
def planilhas_da_pasta():
    return [a for a in glob.glob(os.path.join(glob.escape(PASTA_APP), "*.xlsx"))
            if not os.path.basename(a).startswith("~$")]


def nomes_das_abas(arquivo):
    try:
        wb = load_workbook(arquivo, read_only=True)
        abas = wb.sheetnames
        wb.close()
        return abas
    except Exception:
        return []


def relatorio_mais_recente():
    achados = [a for a in planilhas_da_pasta()
               if any(re.match(r"\s*VENDA GZ\s*\d+", n, re.I) for n in nomes_das_abas(a))]
    return max(achados, key=os.path.getmtime) if achados else None


def planilhas_ticket():
    achados = [a for a in planilhas_da_pasta()
               if {"PET BTeVET", "SUP", "FARMA"} <= set(nomes_das_abas(a))]
    return sorted(achados, key=os.path.getmtime, reverse=True)


def ler_relatorio(arquivo):
    """Devolve (data, {setor: (venda, clientes)}) da aba VENDA GZ de maior numero."""
    wb = load_workbook(arquivo, data_only=True)
    abas = [n for n in wb.sheetnames if re.match(r"\s*VENDA GZ\s*\d+", n, re.I)]
    if not abas:
        raise ValueError("Este arquivo não é o Relatório de Vendas (não tem aba VENDA GZ).")
    ws = wb[max(abas, key=lambda n: int(re.search(r"\d+", n).group()))]

    data = None
    for linha in ws.iter_rows(min_row=1, max_row=3):
        for c in linha:
            m = re.search(r"(\d{2})/(\d{2})/(\d{4})", str(c.value or ""))
            if m and data is None:
                data = date(int(m[3]), int(m[2]), int(m[1]))
    if data is None:
        raise ValueError("Não encontrei a data no topo do relatório. "
                         "Abra o relatório no Excel, salve e tente de novo.")

    valores = {}
    for n in range(1, ws.max_row + 1):
        nome = str(ws.cell(n, 2).value or "").upper()
        for setor in AUTOMATICOS:
            if setor in nome:
                valores[setor] = (ws.cell(n, 3).value, ws.cell(n, 5).value)
    return data, valores


# ------------------------------------------------------------------ PDF do Relatorio GZ
PASTA_GZ = os.path.join(PASTA_APP, "relatorios_pdf")


def ler_gz(arquivo):
    """Le todas as linhas da aba VENDA GZ mais recente, na ordem da planilha."""
    wb = load_workbook(arquivo, data_only=True)
    abas = [n for n in wb.sheetnames if re.match(r"\s*VENDA GZ\s*\d+", n, re.I)]
    ws = wb[max(abas, key=lambda n: int(re.search(r"\d+", n).group()))]
    info = {"dia": str(ws["B2"].value or ""), "setores": [], "grupos": [], "extras": [],
            "total": None, "atualizado": ""}
    for n in range(4, ws.max_row + 1):
        codigo, nome, venda = (str(ws.cell(n, 1).value or "").strip(),
                               str(ws.cell(n, 2).value or "").strip(), ws.cell(n, 3).value)
        if "ATUALIZADO EM" in nome.upper():
            if isinstance(venda, datetime):
                info["atualizado"] = f"{venda:%d/%m/%Y às %H:%M}"
            continue
        if not nome or not isinstance(venda, (int, float)):
            continue
        qtd = ws.cell(n, 5).value
        qtd = int(qtd) if isinstance(qtd, (int, float)) else None
        linha = {"nome": nome, "venda": venda, "clientes": qtd,
                 "ticket": venda / qtd if qtd else None}
        if codigo.lower().startswith("total"):
            info["total"] = linha
        elif re.match(r"\d{6}", codigo):
            info["setores"].append(linha)
        elif nome.upper() in ("SUPERMERCADO", "MAGAZAN"):
            info["grupos"].append(linha)
        else:
            info["extras"].append(linha)
    return info


def gerar_pdf_gz(info, data):
    """Desenha o relatorio em uma pagina A4 nas cores da loja. Devolve o caminho."""
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.colors import HexColor, white
    from reportlab.lib.utils import ImageReader
    from reportlab.pdfgen import canvas

    vermelho, escuro, tinta, cinza, claro = (HexColor(c) for c in
                                             ("#e60000", "#9f0000", "#172033", "#64748b", "#fdf1f1"))
    os.makedirs(PASTA_GZ, exist_ok=True)
    destino = os.path.join(PASTA_GZ, f"RELATORIO DE VENDAS GZ {data:%d-%m-%Y}.pdf")
    try:
        open(destino, "ab").close()
    except PermissionError:       # PDF aberto em outro programa
        destino = destino[:-4] + f" {datetime.now():%H%M%S}.pdf"

    largura, altura = A4
    m = 36
    util = largura - 2 * m
    c = canvas.Canvas(destino, pagesize=A4)
    c.setTitle(f"Relatório de Vendas GZ {data:%d/%m/%Y}")

    def texto(x, y, t, tam=10, cor=tinta, negrito=False, alinhar="e"):
        c.setFillColor(cor)
        c.setFont("Helvetica-Bold" if negrito else "Helvetica", tam)
        {"e": c.drawString, "d": c.drawRightString, "c": c.drawCentredString}[alinhar](x, y, str(t))

    def caixa(x, y, w, h, cor, raio=8):
        c.setFillColor(cor)
        c.roundRect(x, y, w, h, raio, stroke=0, fill=1)

    # cabecalho
    logo = re.search(r'data:image/png;base64,([A-Za-z0-9+/=]+)', PAGINA.split('class="logo"')[1]).group(1)
    img = ImageReader(io.BytesIO(base64.b64decode(logo)))
    lw, lh = img.getSize()
    c.drawImage(img, m, altura - 62, width=190, height=190 * lh / lw, mask="auto")
    texto(largura - m, altura - 44, "RELATÓRIO DE VENDAS", 16, escuro, True, "d")
    texto(largura - m, altura - 59, "por setores · Loja 36 Paragominas", 9, cinza, alinhar="d")
    c.setFillColor(vermelho)
    c.rect(0, altura - 82, largura, 5, stroke=0, fill=1)
    caixa(m, altura - 116, util, 24, claro)
    texto(largura / 2, altura - 108, info["dia"], 11, escuro, True, "c")

    # destaques
    total = info["total"] or {"venda": sum(s["venda"] for s in info["setores"]), "clientes": None,
                              "ticket": None, "nome": "TOTAL"}
    cartoes = [("VENDA TOTAL DA LOJA", "R$ " + dinheiro(total["venda"])),
               ("CLIENTES", f"{total['clientes']:,}".replace(",", ".") if total["clientes"] else "-"),
               ("TICKET MÉDIO", "R$ " + dinheiro(total["ticket"]) if total["ticket"] else "-")]
    cw = (util - 20) / 3
    for i, (rotulo, valor) in enumerate(cartoes):
        x = m + i * (cw + 10)
        caixa(x, altura - 190, cw, 62, vermelho if i == 0 else claro, 10)
        texto(x + 14, altura - 148, rotulo, 8, white if i == 0 else cinza, True)
        texto(x + 14, altura - 174, valor, 19, white if i == 0 else escuro, True)

    colunas = (m + 10, m + 250, m + 320, m + 400, largura - m - 10)

    def tabela(y, titulo, linhas):
        texto(m, y, titulo, 12, escuro, True)
        y -= 26
        caixa(m, y, util, 18, escuro, 5)
        for x, t, a in zip(colunas, ("SETOR", "VENDA (R$)", "CLIENTES", "TICKET (R$)", "% DA LOJA"),
                           ("e", "d", "d", "d", "d")):
            texto(x, y + 6, t, 8, white, True, a)
        for i, s in enumerate(linhas):
            y -= 26
            if i % 2:
                caixa(m, y, util, 26, claro, 4)
            parte = s["venda"] / total["venda"] if total["venda"] else 0
            texto(colunas[0], y + 11, s["nome"], 10, tinta, True)
            texto(colunas[1], y + 11, dinheiro(s["venda"]), 10, alinhar="d")
            texto(colunas[2], y + 11, "-" if s["clientes"] is None else s["clientes"], 10, alinhar="d")
            texto(colunas[3], y + 11, dinheiro(s["ticket"]) or "-", 10, alinhar="d")
            texto(colunas[4], y + 11, f"{parte:.1%}".replace(".", ","), 10, escuro, True, "d")
            caixa(colunas[0], y + 3, 150, 3, HexColor("#ffdada"), 1.5)
            caixa(colunas[0], y + 3, max(3, 150 * min(1, max(0, parte))), 3, vermelho, 1.5)
        return y

    y = tabela(altura - 220, "Vendas por setor", info["setores"])
    y = tabela(y - 30, "Resumo", info["grupos"] + info["extras"])
    texto(m, 30, "Atualizado em " + info["atualizado"] if info["atualizado"] else "", 8, cinza)
    texto(largura - m, 30, "Grupo Líder · Loja 36", 8, cinza, alinhar="d")
    c.showPage()
    c.save()
    return destino


# ------------------------------------------------------------------ Excel
def abrir_excel():
    import win32com.client
    excel = win32com.client.DispatchEx("Excel.Application")  # instancia separada
    excel.Visible = False
    excel.DisplayAlerts = False
    return excel


def serial_excel(d):
    return (d - date(1899, 12, 30)).days


def achar_linha(ws, coluna, data):
    alvo = serial_excel(data)
    for n in range(1, 61):
        v = ws.Range(f"{coluna}{n}").Value2
        if isinstance(v, (int, float)) and int(v) == alvo:
            return n
    return None


def mes_da_planilha(wb, data):
    """True se o primeiro dia da aba PET BTeVET e do mesmo mes da data."""
    v = wb.Sheets("PET BTeVET").Range("B8").Value2
    return isinstance(v, (int, float)) and int(v) == serial_excel(data.replace(day=1))


def localizar_ticket(excel, data, escolhido=None):
    """Acha a planilha do mes e le o que ja esta lancado nos campos manuais."""
    for arquivo in ([escolhido] if escolhido else planilhas_ticket()):
        wb = excel.Workbooks.Open(os.path.abspath(arquivo), UpdateLinks=0, ReadOnly=True)
        try:
            if not mes_da_planilha(wb, data):
                continue
            atuais = {}
            nomes = [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)]
            for rotulo, (aba, cv, cq, cd) in MANUAIS.items():
                if aba in nomes:
                    ws = wb.Sheets(aba)
                    linha = achar_linha(ws, cd, data)
                    if linha:
                        atuais[rotulo] = (ws.Range(f"{cv}{linha}").Value2,
                                          ws.Range(f"{cq}{linha}").Value2)
            return arquivo, atuais
        finally:
            wb.Close(SaveChanges=False)
    return None, {}


def gravar(excel, arquivo, data, valores, manuais, gerar_pdf, progresso=lambda p, t: None):
    """Grava, salva e exporta. Devolve a lista de mensagens."""
    msgs = []
    progresso(20, "Abrindo a planilha")
    wb = excel.Workbooks.Open(os.path.abspath(arquivo), UpdateLinks=0)
    try:
        if wb.ReadOnly:
            raise ValueError("A planilha Ticket Médio está aberta em outro lugar. "
                             "Feche no Excel e clique em salvar de novo.")

        lancamentos = [(rot, aba, cv, cq, cd, valores[s])
                       for s, (aba, cv, cq, cd, rot) in AUTOMATICOS.items() if s in valores]
        lancamentos += [(rot, *MANUAIS[rot], v) for rot, v in manuais.items()]

        # Primeiro localiza todas as linhas; so grava se todas existirem
        destinos = []
        for rot, aba, cv, cq, cd, (venda, qtd) in lancamentos:
            ws = wb.Sheets(aba)
            linha = achar_linha(ws, cd, data)
            if not linha:
                raise ValueError(f"Data {data:%d/%m/%Y} não encontrada na aba {aba}. Nada foi gravado.")
            destinos.append((rot, ws, f"{cv}{linha}", f"{cq}{linha}", venda, qtd))

        progresso(35, "Fazendo a cópia de segurança")
        os.makedirs(PASTA_BACKUP, exist_ok=True)
        base = os.path.splitext(os.path.basename(arquivo))[0]
        shutil.copy2(arquivo, os.path.join(PASTA_BACKUP, f"{base} {datetime.now():%Y-%m-%d %H%M%S}.xlsx"))

        progresso(45, "Gravando os valores")
        for rot, ws, cel_v, cel_q, venda, qtd in destinos:
            ws.Range(cel_v).Value = venda
            ws.Range(cel_q).Value = qtd
            msgs.append(f"{rot}: R$ {dinheiro(venda)} | {qtd} clientes")

        progresso(55, "Recalculando e salvando")
        excel.CalculateFull()
        wb.Save()
        msgs.append("Planilha salva.")

        if gerar_pdf:
            pasta = os.path.splitext(os.path.abspath(arquivo))[0] + "_pdfs"
            os.makedirs(pasta, exist_ok=True)
            nomes = [wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)]
            for i, (aba, nome) in enumerate(PDFS.items()):
                if aba not in nomes:
                    continue
                progresso(65 + i * 7, f"Gerando o PDF {nome}")
                try:
                    wb.Sheets(aba).ExportAsFixedFormat(
                        Type=0, Filename=os.path.join(pasta, nome + ".pdf"),
                        Quality=0, IncludeDocProperties=True, IgnorePrintAreas=False)
                    msgs.append(f"PDF gerado: {nome}.pdf")
                except Exception:
                    msgs.append(f"ERRO no PDF {nome}.pdf (feche o PDF se estiver aberto).")
            msgs.append(f"Pasta dos PDFs: {pasta}")
    finally:
        wb.Close(SaveChanges=False)
    return msgs


# ------------------------------------------------------------------ tela
PAGINA = r"""<!doctype html><html lang="pt-BR"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Ticket Médio – Loja 36</title><style>
@font-face{font-family:"Sora";font-weight:100 800;font-display:swap;src:url(data:font/woff2;base64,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) format("woff2")}
@font-face{font-family:"Manrope";font-weight:100 800;font-display:swap;src:url(data:font/woff2;base64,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) format("woff2")}
:root{--azul:#e60000;--roxo:#b30000;--tinta:#172033;--suave:#64748b;--linha:#e2e8f0;--sombra:0 1px 2px rgba(15,23,42,.06),0 12px 32px -8px rgba(127,0,0,.18)}
*{box-sizing:border-box;margin:0;padding:0}
body{font-family:"Manrope","Segoe UI",sans-serif;color:var(--tinta);background:#fbf5f5;min-height:100vh;padding:0 16px 130px}
header{margin:0 -16px;padding:24px 16px 76px;text-align:center;background:#fff;position:relative;box-shadow:0 10px 30px -18px rgba(127,0,0,.35)}
header::after{content:"";position:absolute;left:0;right:0;bottom:0;height:6px;background:linear-gradient(90deg,#b30000,#ff1f1f,#b30000,#ff1f1f,#b30000);background-size:200% 100%;animation:faixa 5s linear infinite}
@keyframes faixa{to{background-position:-200% 0}}
.logo{width:min(380px,90%);height:auto;animation:sobe .7s both}
.caixa{max-width:760px;margin:auto}
header h1{font-size:22px;margin-top:12px;color:#b30000}header p{color:var(--suave);font-size:14px}
.selo{display:inline-block;margin-top:12px;padding:6px 14px;border-radius:99px;background:#d90000;color:#fff;box-shadow:0 8px 18px -8px rgba(217,0,0,.7);font-weight:600;font-size:14px}
.selo.alerta{background:#fff;color:#b30000;border:2px dashed #d90000}
main{max-width:760px;margin:-46px auto 0;position:relative}
.card{background:#fff;border-radius:20px;box-shadow:var(--sombra);padding:22px;margin-bottom:18px}

@keyframes sobe{from{opacity:0;transform:translateY(24px)}}
h2{font-size:16px;margin-bottom:14px;display:flex;align-items:center;gap:10px}
h2 b{width:28px;height:28px;border-radius:9px;display:grid;place-items:center;color:#fff;font-size:14px;background:linear-gradient(135deg,var(--azul),var(--roxo));box-shadow:0 6px 14px -4px rgba(217,0,0,.7)}
.solta{border:2px dashed #ffb8b8;border-radius:16px;padding:20px;text-align:center;cursor:pointer;background:#fffafa;transition:.25s;display:block;width:100%;font:inherit;color:inherit}
.solta:hover,.solta.sobre{border-color:var(--azul);background:#fff0f0;transform:translateY(-3px);box-shadow:0 14px 28px -14px rgba(217,0,0,.55)}
.solta strong{display:block;font-size:15px}.solta span{color:var(--suave);font-size:13px;overflow-wrap:anywhere}
.icone{font-size:30px;display:inline-block;animation:flutua 2.6s ease-in-out infinite}
@keyframes flutua{50%{transform:translateY(-6px)}}
.planilha{margin-top:12px;display:flex;gap:10px;align-items:center;font-size:13px;color:var(--suave)}
select{flex:1;min-width:0;font:inherit;padding:9px 12px;border-radius:10px;border:1px solid var(--linha);background:#fff;box-shadow:0 2px 6px rgba(15,23,42,.06)}
.grade{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}
.setor{border-radius:16px;padding:14px 16px;border:1px solid var(--linha);background:linear-gradient(160deg,#fff,#f8fafc);box-shadow:0 6px 16px -10px rgba(15,23,42,.3);transition:.25s;animation:sobe .5s both}
.setor:hover{transform:translateY(-4px);box-shadow:0 18px 30px -16px rgba(217,0,0,.55)}
.setor small{color:var(--suave);font-weight:600}.setor .v{font-size:23px;font-weight:700;font-variant-numeric:tabular-nums}.setor em{font-style:normal;font-size:13px;color:var(--suave)}
.vazio{grid-column:1/-1;color:var(--suave);text-align:center;padding:12px}
.manual{border:1px solid var(--linha);border-radius:16px;padding:14px;margin-bottom:12px;display:grid;grid-template-columns:1.3fr 1fr .7fr;gap:12px;align-items:end;transition:.25s}
.manual:focus-within{border-color:#ff8a8a;box-shadow:0 14px 30px -18px rgba(217,0,0,.7);transform:translateY(-2px)}
.manual strong{display:block}.manual .tm{font-size:13px;color:var(--azul);font-weight:600;margin-top:4px}
label{font-size:12px;color:var(--suave);font-weight:600}
input[type=text]{width:100%;margin-top:4px;font:600 17px "Manrope","Segoe UI",sans-serif;text-align:right;padding:10px 12px;border-radius:11px;border:1.5px solid var(--linha);background:#f8fafc;outline:0;transition:.2s}
input[type=text]:focus{border-color:var(--azul);background:#fff;box-shadow:0 0 0 4px rgba(217,0,0,.15)}
input.ruim{border-color:#ef4444!important;background:#fef2f2!important;animation:treme .4s}
@keyframes treme{25%{transform:translateX(-6px)}75%{transform:translateX(6px)}}
.dica{font-size:13px;color:var(--suave)}
.barra{position:fixed;left:0;right:0;bottom:0;padding:14px 16px;background:rgba(255,255,255,.85);backdrop-filter:blur(12px);box-shadow:0 -10px 30px -14px rgba(15,23,42,.25)}
.barra .caixa{display:flex;gap:16px;align-items:center}
.chave{display:flex;align-items:center;gap:10px;cursor:pointer;font-size:14px;font-weight:600;white-space:nowrap}
.chave input{appearance:none;width:44px;height:25px;border-radius:99px;background:#cbd5e1;position:relative;cursor:pointer;transition:.25s}
.chave input::after{content:"";position:absolute;width:19px;height:19px;border-radius:50%;background:#fff;top:3px;left:3px;box-shadow:0 2px 5px rgba(0,0,0,.3);transition:.25s cubic-bezier(.3,1.5,.6,1)}
.chave input:checked{background:var(--azul)}.chave input:checked::after{left:22px}
.btn{position:relative;overflow:hidden;border:0;border-radius:14px;font:700 16px "Manrope","Segoe UI",sans-serif;padding:15px 24px;cursor:pointer;color:#fff;background:linear-gradient(135deg,var(--azul),var(--roxo));box-shadow:0 5px 0 #7f0000,0 16px 26px -10px rgba(217,0,0,.8);transition:transform .15s,box-shadow .15s,filter .2s}
.btn:hover:not(:disabled){transform:translateY(-2px);filter:brightness(1.1);box-shadow:0 7px 0 #7f0000,0 22px 30px -10px rgba(217,0,0,.85)}
.btn:active:not(:disabled){transform:translateY(5px);box-shadow:0 0 0 #7f0000,0 6px 12px -8px rgba(217,0,0,.8)}
.btn:disabled{cursor:default;background:#cbd5e1;box-shadow:0 5px 0 #94a3b8}
.btn.claro{background:#fff;color:var(--tinta);box-shadow:0 5px 0 #cbd5e1,0 12px 20px -12px rgba(15,23,42,.4)}
.btn.claro:hover:not(:disabled){box-shadow:0 7px 0 #cbd5e1,0 18px 24px -12px rgba(15,23,42,.45)}
.barra .btn{flex:1}
.onda{position:absolute;border-radius:50%;background:rgba(255,255,255,.55);transform:scale(0);animation:onda .6s ease-out forwards;pointer-events:none}
.claro .onda{background:rgba(217,0,0,.25)}
@keyframes onda{to{transform:scale(1);opacity:0}}
.veu{position:fixed;inset:0;background:rgba(15,23,42,.55);backdrop-filter:blur(5px);display:none;place-items:center;padding:16px;z-index:5}
.veu.aberto{display:grid}
.modal{background:#fff;border-radius:22px;padding:28px;width:min(430px,100%);max-height:100%;overflow:auto;text-align:center;box-shadow:0 40px 80px -20px rgba(0,0,0,.5);animation:pula .4s cubic-bezier(.3,1.5,.6,1)}
@keyframes pula{from{opacity:0;transform:scale(.8)}}
.modal h3{font-size:20px;margin:10px 0 8px}.modal .txt{color:var(--suave);white-space:pre-line;overflow-wrap:anywhere;text-align:left;font-size:14px}
.acoes{display:flex;gap:12px;justify-content:center;margin-top:22px}
.giro{width:58px;height:58px;border-radius:50%;border:6px solid #ffe0e0;border-top-color:var(--azul);margin:auto;animation:gira .8s linear infinite}
@keyframes gira{to{transform:rotate(360deg)}}
.marca{width:70px;height:70px;border-radius:50%;margin:auto;display:grid;place-items:center;font-size:38px;font-weight:700;color:#fff;background:#d90000;box-shadow:0 14px 28px -8px rgba(217,0,0,.7);animation:pula .6s cubic-bezier(.3,1.8,.6,1)}
.marca.erro{background:#4b4b4b;box-shadow:0 14px 28px -8px rgba(0,0,0,.5)}.marca.pergunta{background:var(--azul);box-shadow:0 14px 28px -8px rgba(217,0,0,.7)}
.papel{position:fixed;top:-12px;width:9px;height:14px;z-index:9;pointer-events:none;animation:cai linear forwards}
@keyframes cai{to{transform:translateY(105vh) rotate(720deg)}}
@media(max-width:560px){.grade{grid-template-columns:1fr}.manual{grid-template-columns:1fr 1fr}.manual>div:first-child{grid-column:1/-1}.barra .caixa{flex-direction:column;gap:10px}.barra .btn{width:100%}}
@media(prefers-reduced-motion:reduce){*{animation:none!important;transition:none!important}.giro{animation:gira 1.5s linear infinite!important}}
h1,h2,h3,.setor .v,.navlinks button,.btn,#pct{font-family:"Sora","Segoe UI",sans-serif}
header h1{font-size:30px;font-weight:800;letter-spacing:-1.2px;background:linear-gradient(90deg,#7f0000,#e60000,#ff4d4d,#e60000,#7f0000);background-size:200% 100%;-webkit-background-clip:text;background-clip:text;color:transparent;animation:faixa 6s linear infinite}
h2{font-weight:700;letter-spacing:-.3px}.setor .v{font-weight:700;letter-spacing:-.8px}.btn{letter-spacing:-.2px}
.nav{position:fixed;top:0;left:0;right:0;z-index:4;background:rgba(255,255,255,.9);backdrop-filter:blur(14px);box-shadow:0 10px 30px -18px rgba(127,0,0,.55);transform:translateY(-110%);transition:transform .45s cubic-bezier(.2,.9,.2,1)}
.nav.visivel{transform:none}
.nav .caixa{display:flex;align-items:center;gap:16px;padding:10px 16px}
.nav img{height:22px;width:auto}
.navlinks{position:relative;display:flex;margin-left:auto;background:#fbeeee;border-radius:12px;padding:4px}
.navlinks button{position:relative;z-index:1;border:0;background:none;cursor:pointer;width:102px;padding:8px 0;font-size:13px;font-weight:600;color:#7f1d1d;transition:color .3s}
.navlinks button.ativo{color:#fff}
.pilula{position:absolute;top:4px;bottom:4px;left:4px;width:102px;border-radius:9px;background:linear-gradient(135deg,#e60000,#b30000);box-shadow:0 8px 16px -6px rgba(217,0,0,.8);transition:transform .45s cubic-bezier(.3,1.4,.5,1)}
.rolagem{height:4px;background:linear-gradient(90deg,#ff6b6b,#e60000,#7f0000);transform-origin:left;transform:scaleX(0)}
section{scroll-margin-top:72px}
.andamento{display:flex;align-items:center;gap:16px}
.anel{flex:none;width:66px;height:66px;border-radius:50%;display:grid;place-items:center;background:conic-gradient(#e60000 calc(var(--p)*1%),#ffe0e0 0);transition:--p .7s cubic-bezier(.2,.8,.2,1)}
@property --p{syntax:"<number>";inherits:false;initial-value:0}
.anel span{width:52px;height:52px;border-radius:50%;background:#fff;display:grid;place-items:center;font-weight:700;font-size:14px}
.passos{flex:1;min-width:0}.passos strong{font-size:15px}.passos small{display:block;color:var(--suave)}
.trilho{height:10px;border-radius:99px;background:#ffe0e0;overflow:hidden;margin-top:8px}
.trilho i{display:block;height:100%;width:0;border-radius:99px;background:linear-gradient(90deg,#ff4d4d,#e60000,#9f0000);position:relative;overflow:hidden;transition:width .7s cubic-bezier(.2,.8,.2,1)}
.trilho i::after,.esq::after{content:"";position:absolute;inset:0;background:linear-gradient(100deg,transparent 30%,rgba(255,255,255,.75) 50%,transparent 70%);animation:brilho 1.4s linear infinite}
@keyframes brilho{from{transform:translateX(-100%)}to{transform:translateX(100%)}}
.esq{position:relative;overflow:hidden;height:98px;border-radius:16px;background:#fbe9e9}
.topo{position:fixed;top:0;left:0;height:4px;width:35%;z-index:8;background:linear-gradient(90deg,transparent,#e60000,#ff6b6b);display:none;animation:corre 1.1s ease-in-out infinite}
.carregando .topo{display:block}
@keyframes corre{from{transform:translateX(-100%)}to{transform:translateX(300%)}}
.revela{opacity:0;transform:translateY(36px) scale(.98);transition:opacity .6s,transform .6s cubic-bezier(.2,.9,.2,1)}
.revela.visto{opacity:1;transform:none}
.abertura{position:fixed;inset:0;z-index:10;background:#fff;display:grid;place-content:center;justify-items:center;gap:22px;transition:opacity .5s,visibility .5s}
.abertura img{width:min(320px,75vw);animation:respira 1.3s ease-in-out infinite}
.abertura .trilho{width:220px}.abertura .trilho i{width:100%;animation:enche 1.2s ease-out both}
@keyframes enche{from{width:0}}@keyframes respira{50%{transform:scale(1.05)}}
.abertura.some{opacity:0;visibility:hidden}
.modal .trilho{margin-top:18px}
@media(max-width:620px){.nav img{display:none}.navlinks{margin:auto;width:100%}.navlinks button,.pilula{width:25%}.pilula{width:calc((100% - 8px)/4)}.navlinks button{flex:1;font-size:12px}}
@media(prefers-reduced-motion:reduce){.revela{opacity:1;transform:none}.topo{animation:none;width:100%}}
.painel[hidden]{display:none}.painel{border-top:6px solid #e60000}
.painel-topo{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap}.painel h3{font-size:20px;color:#9f0000;letter-spacing:-.4px}.painel small{color:var(--suave);font-weight:600}
.painel .btn{font-size:14px;padding:11px 20px}
.kpis{display:grid;grid-template-columns:1.4fr 1fr 1fr;gap:10px;margin:18px 0}
.kpi{border-radius:16px;padding:14px;background:#fff0f0;transition:.25s}.kpi:hover{transform:translateY(-4px);box-shadow:0 14px 26px -16px rgba(217,0,0,.7)}
.kpi:first-child{background:linear-gradient(135deg,#e60000,#9f0000);color:#fff}.kpi small{color:inherit;opacity:.8;font-size:11px}
.gz-link{display:inline-block;margin-top:6px;color:#9f0000;font-weight:700;text-decoration:none;font-size:13px}.gz-link:hover{text-decoration:underline}
.kpi div{font-family:"Sora",sans-serif;font-weight:700;font-size:21px;letter-spacing:-.8px;overflow-wrap:anywhere}
.linha{padding:8px 10px;border-radius:12px;transition:.2s}.linha:hover{background:#fff5f5;transform:translateX(4px)}
.linha p{display:flex;justify-content:space-between;gap:10px;font-size:14px;font-weight:700}.linha em{display:block;font-style:normal;font-size:12px;color:var(--suave)}
.linha .trilho{height:7px;margin-top:5px}.linha .trilho i{transition:width 1.1s cubic-bezier(.2,.8,.2,1)}
@media(max-width:560px){.kpis{grid-template-columns:1fr}}
</style></head><body>
<div class="abertura" id="abertura"><img alt="" data-logo><div class="trilho"><i></i></div></div>
<div class="topo"></div>
<nav class="nav" id="nav"><div class="caixa"><img alt="Grupo Líder" data-logo><div class="navlinks"><span class="pilula" id="pilula"></span><button class="ativo">Relatório</button><button>Conferir</button><button>Preencher</button><button>Salvar</button></div></div><div class="rolagem" id="rolagem"></div></nav>
<header><div class="caixa"><img class="logo" alt="Grupo Líder" src="data:image/png;base64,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"><h1>Ticket Médio</h1><p>Líder Paragominas · Loja 36</p><span class="selo" id="selo">Nenhum relatório carregado</span><a class="gz-link" href="/gz?t=__TOKEN__">Relatório de Vendas GZ (painel completo) →</a></div></header>
<main>
 <div class="card andamento"><div class="anel" id="anel" style="--p:0"><span id="pct">0%</span></div><div class="passos"><strong>Preenchimento do dia</strong><small id="falta">Carregue o relatório para começar.</small><div class="trilho"><i id="barraP"></i></div></div></div>
 <section class="card"><h2><b>1</b>Relatório de Vendas GZ</h2>
  <button class="solta" id="solta"><span class="icone">📊</span><strong id="nomeRel">Clique ou arraste o relatório aqui</strong><span>arquivo .xlsx do dia</span></button>
  <input type="file" id="arquivo" accept=".xlsx" hidden>
  <div class="planilha" id="linhaPlan" hidden><label for="plan">Planilha</label><select id="plan"></select></div>
 </section>
 <section class="card"><h2><b>2</b>Conferir o que veio do relatório</h2><div class="grade" id="setores"><p class="vazio">Os valores aparecem aqui.</p></div></section>
 <section class="card"><h2><b>3</b>Preencher manualmente</h2><div id="manuais"></div><p class="dica">Campo em branco não altera a planilha. Sem movimento: digite 0 e 0.</p></section>
 <div class="card painel" id="painel" hidden><div class="painel-topo"><div><h3>Relatório de Vendas</h3><small id="gzDia"></small></div><button class="btn" id="verPdf">Abrir PDF</button></div>
  <div class="kpis" id="kpis"></div><div id="barras"></div><p class="dica" id="gzPdf"></p></div>
</main>
<div class="barra"><div class="caixa"><label class="chave"><input type="checkbox" id="pdf" checked>Gerar PDFs</label><button class="btn" id="salvar" disabled>Salvar na planilha</button></div></div>
<div class="veu" id="veu" role="dialog" aria-modal="true"><div class="modal" id="modal"></div></div>
<script>
const TOKEN="__TOKEN__",$=id=>document.getElementById(id);
const NOMES=["Banho e Tosa","Consultório","J Restaurante"];
let dados=null,ocupado=false;
const moeda=v=>v.toLocaleString("pt-BR",{style:"currency",currency:"BRL"});
function criar(tag,cls,txt){const e=document.createElement(tag);if(cls)e.className=cls;if(txt!==undefined)e.textContent=txt;return e}
function numero(t){t=t.trim().replace(/^R\$\s*/i,"");if(/^\d{1,3}(\.\d{3})+(,\d{1,2})?$/.test(t))return +t.replace(/\./g,"").replace(",",".");if(/^\d+(,\d{1,2})?$/.test(t))return +t.replace(",",".");if(/^\d+\.\d{1,2}$/.test(t))return +t;return NaN}
function inteiro(t){t=t.trim();if(/^\d{1,3}(\.\d{3})+$/.test(t))t=t.replace(/\./g,"");return /^\d+$/.test(t)?+t:NaN}

NOMES.forEach((nome,i)=>{
 const bloco=criar("div","manual"),tit=criar("div"),tm=criar("div","tm","Ticket médio: —");tit.append(criar("strong","",nome),tm);bloco.append(tit);
 ["Venda (R$)","Clientes"].forEach((rot,j)=>{const l=criar("label","",rot),c=criar("input");c.type="text";c.id="c"+i+j;c.inputMode=j?"numeric":"decimal";c.autocomplete="off";c.placeholder=j?"0":"0,00";
  c.oninput=()=>{c.classList.remove("ruim");ticket(i)};
  c.onblur=()=>{if(!c.value.trim())return;const n=(j?inteiro:numero)(c.value);if(isNaN(n))c.classList.add("ruim");else if(!j)c.value=n.toLocaleString("pt-BR",{minimumFractionDigits:2,maximumFractionDigits:2})};
  c.onkeydown=e=>{if(e.key!=="Enter")return;const p=$("c"+(j?(i+1)+"0":i+"1"));p?p.focus():$("salvar").focus();e.preventDefault()};
  l.append(c);bloco.append(l)});
 bloco.tm=tm;$("manuais").append(bloco)});
function ticket(i){const v=numero($("c"+i+0).value),c=inteiro($("c"+i+1).value);$("manuais").children[i].tm.textContent="Ticket médio: "+(isNaN(v)||isNaN(c)?"—":moeda(c?v/c:0))}

function contar(el,fim,fmt){if(matchMedia("(prefers-reduced-motion:reduce)").matches){el.textContent=fmt(fim);return}const t0=performance.now();(function p(t){const k=Math.min(1,Math.max(0,(t-t0)/900));el.textContent=fmt(fim*(1-Math.pow(1-k,3)));if(k<1)requestAnimationFrame(p)})(t0)}

function relatorio(g){
 $("painel").hidden=false;$("gzDia").textContent=g.dia;$("verPdf").hidden=!g.pdf;
 $("gzPdf").textContent=g.pdf?"PDF salvo na pasta relatorios_pdf: "+g.pdf:"Não foi possível gerar o PDF. Abra o app pelo ABRIR_APP.bat para instalar o que falta.";
 const t=g.total||{venda:g.setores.reduce((a,s)=>a+s.venda,0),clientes:0,ticket:0},int=v=>Math.round(v).toLocaleString("pt-BR");
 $("kpis").replaceChildren(...[["VENDA TOTAL DA LOJA",t.venda,moeda],["CLIENTES",t.clientes||0,int],["TICKET MÉDIO",t.ticket||0,moeda]].map(([r,v,f])=>{const k=criar("div","kpi"),n=criar("div");k.append(criar("small","",r),n);contar(n,v,f);return k}));
 $("barras").replaceChildren(...g.setores.map(s=>{const l=criar("div","linha"),p=criar("p"),tr=criar("div","trilho"),i=criar("i"),parte=t.venda?s.venda/t.venda:0;
  p.append(criar("span","",s.nome),criar("span","",moeda(s.venda)));tr.append(i);setTimeout(()=>i.style.width=Math.min(100,Math.max(0,parte*100))+"%",100);
  l.append(p,tr,criar("em","",(parte*100).toLocaleString("pt-BR",{maximumFractionDigits:1})+"% da loja"+(s.clientes===null?"":" · "+int(s.clientes)+" clientes · ticket "+moeda(s.ticket||0))));return l}))}
$("verPdf").onclick=()=>window.open("/pdf?t="+TOKEN,"_blank");
function mostrar(d){
 dados=d.vazio?null:d;$("salvar").disabled=!dados;if(!dados)return;relatorio(d.gz);
 $("selo").textContent="Lançamento: "+d.data+(d.hoje?"":"  ·  não é a data de hoje");$("selo").classList.toggle("alerta",!d.hoje);
 $("nomeRel").textContent=d.relatorio;
 $("plan").replaceChildren(...d.planilhas.map(n=>new Option(n,n,false,n===d.planilha)));$("linhaPlan").hidden=false;
 $("setores").replaceChildren(...d.setores.map((s,i)=>{const c=criar("div","setor"),v=criar("div","v"),t=criar("em","",s.clientes.toLocaleString("pt-BR")+" clientes · ticket "+moeda(s.clientes?s.venda/s.clientes:0));c.style.animationDelay=i*.08+"s";c.append(criar("small","",s.nome),v,t);contar(v,s.venda,moeda);return c}));
 d.manuais.forEach((m,i)=>{$("c"+i+0).value=m.venda;$("c"+i+1).value=m.clientes;ticket(i)});
}
function limpar(){$("painel").hidden=true;dados=null;$("salvar").disabled=true;$("linhaPlan").hidden=true;$("selo").textContent="Nenhum relatório carregado";$("selo").classList.remove("alerta");$("nomeRel").textContent="Clique ou arraste o relatório aqui";$("setores").replaceChildren(criar("p","vazio","Os valores aparecem aqui."));NOMES.forEach((_,i)=>{$("c"+i+0).value=$("c"+i+1).value="";ticket(i)})}

function modal(tipo,titulo,texto,botoes){
 const m=$("modal");m.replaceChildren(tipo==="giro"?criar("div","giro"):criar("div","marca "+tipo,{ok:"✓",erro:"!",pergunta:"?"}[tipo]),criar("h3","",titulo));
 if(texto)m.append(criar("div","txt",texto));
 $("veu").classList.add("aberto");
 return new Promise(res=>{if(!botoes)return;const a=criar("div","acoes");botoes.forEach(([rot,val,cls])=>{const b=criar("button","btn "+(cls||""),rot);b.onclick=()=>{fechar();res(val)};a.append(b)});m.append(a);a.lastChild.focus()});
}
const fechar=()=>$("veu").classList.remove("aberto");

async function api(caminho,corpo,extra){
 let r;try{r=await fetch("/api/"+caminho,{method:"POST",headers:{"X-Token":TOKEN,...extra},body:corpo})}catch(e){throw new Error("O programa foi encerrado. Feche esta janela e abra o app de novo.")}
 const j=await r.json();if(!r.ok)throw new Error(j.erro);return j}
async function executar(titulo,fn){if(ocupado)return;ocupado=true;document.activeElement.blur();modal("giro",titulo,"Aguarde, o Excel está trabalhando.");
 try{const r=await fn();fechar();return r}catch(e){await modalErro(e)}finally{ocupado=false}}
const modalErro=e=>modal("erro","Não deu certo",e.message,[["Entendi",1]]);
function travar(sim){document.body.classList.toggle("carregando",sim);document.querySelectorAll(".manual input").forEach(c=>c.disabled=sim)}
async function carregar(fn){if(ocupado)return;ocupado=true;limpar();travar(true);salvo=false;progredir();
 $("setores").replaceChildren(...[0,1,2,3].map(()=>criar("div","esq")));$("falta").textContent="Lendo o relatório, aguarde o Excel…";
 let d,erro;try{d=await fn()}catch(e){erro=e}
 ocupado=false;travar(false);$("abertura").classList.add("some");
 if(erro){limpar();progredir();await modalErro(erro);return}
 if(d.vazio)limpar();else mostrar(d);progredir();if(dados)$("c00").focus({preventScroll:true})}
let salvo=false;
function progredir(){let p=0,faltam=[];if(dados){p=40;NOMES.forEach((n,i)=>{if(!isNaN(numero($("c"+i+0).value))&&!isNaN(inteiro($("c"+i+1).value)))p+=15;else faltam.push(n)})}if(salvo)p=100;
 $("anel").style.setProperty("--p",p);$("pct").textContent=p+"%";$("barraP").style.width=p+"%";
 $("falta").textContent=!dados?"Carregue o relatório para começar.":salvo?"Concluído! Dia salvo na planilha.":faltam.length?"Falta preencher: "+faltam.join(", "):"Tudo preenchido. Agora é só salvar."}
document.addEventListener("input",e=>{if(e.target.closest(".manual")){salvo=false;progredir()}});

document.querySelectorAll("[data-logo]").forEach(i=>i.src=document.querySelector(".logo").src);
const secoes=[...document.querySelectorAll("section")],abas=[...document.querySelectorAll(".navlinks button")];
let atual=-1,fixado=0;
function marcar(n){if(n===atual)return;atual=n;$("pilula").style.transform=`translateX(${n*100}%)`;abas.forEach((b,i)=>b.classList.toggle("ativo",i===n))}
function rolar(){const max=document.documentElement.scrollHeight-innerHeight;$("nav").classList.toggle("visivel",scrollY>150);$("rolagem").style.transform=`scaleX(${max>0?Math.min(1,scrollY/max):0})`;
 if(Date.now()<fixado)return;let n=0;secoes.forEach((c,i)=>{if(c.getBoundingClientRect().top<innerHeight*.4)n=i});if(max>0&&scrollY>=max-4)n=2;marcar(n)}
abas.forEach((b,i)=>b.onclick=()=>{fixado=Date.now()+900;marcar(i);if(i<3)secoes[i].scrollIntoView({behavior:"smooth"});else{scrollTo({top:document.documentElement.scrollHeight,behavior:"smooth"});$("salvar").focus({preventScroll:true})}});
addEventListener("scroll",rolar,{passive:true});addEventListener("resize",rolar);rolar();
const olho=new IntersectionObserver(v=>v.forEach(x=>{if(x.isIntersecting){x.target.classList.add("visto");olho.unobserve(x.target)}}),{threshold:.08});
document.querySelectorAll("main .card").forEach(c=>{c.classList.add("revela");olho.observe(c)});
function enviar(f){if(f)carregar(()=>api("relatorio",f,{"X-Nome":encodeURIComponent(f.name)}))}

$("solta").onclick=()=>$("arquivo").click();
$("arquivo").onchange=e=>{enviar(e.target.files[0]);e.target.value=""};
addEventListener("dragover",e=>{e.preventDefault();$("solta").classList.add("sobre")});
addEventListener("dragleave",e=>{if(!e.relatedTarget)$("solta").classList.remove("sobre")});
addEventListener("drop",e=>{e.preventDefault();$("solta").classList.remove("sobre");enviar(e.dataTransfer.files[0])});
$("plan").onchange=()=>{const nome=$("plan").value;carregar(()=>api("planilha",JSON.stringify({nome})))};

function confete(){if(matchMedia("(prefers-reduced-motion:reduce)").matches)return;for(let i=0;i<90;i++){const p=criar("i","papel");p.style.cssText=`left:${Math.random()*100}vw;background:${["#e60000","#b30000","#ff6b6b","#808080","#ffd5d5"][i%5]};animation-duration:${1.6+Math.random()*1.8}s;animation-delay:${Math.random()*.5}s`;document.body.append(p);setTimeout(()=>p.remove(),4200)}}

$("salvar").onclick=async()=>{
 const manuais={},vazios=[];
 for(let i=0;i<NOMES.length;i++){const a=$("c"+i+0),b=$("c"+i+1),v=a.value.trim(),c=b.value.trim();
  if(!v&&!c){vazios.push(NOMES[i]);continue}
  const ruim=isNaN(numero(v))?a:isNaN(inteiro(c))?b:null;
  if(ruim){ruim.classList.remove("ruim");void ruim.offsetWidth;ruim.classList.add("ruim");ruim.focus();return}
  manuais[NOMES[i]]=[v,c]}
 let txt="Os valores serão gravados no dia "+dados.data+".";
 if(!dados.hoje)txt+="\n\nATENÇÃO: essa não é a data de hoje.";
 if(vazios.length)txt+="\n\nFicaram em branco: "+vazios.join(", ")+".";
 if(!await modal("pergunta","Confirmar lançamento",txt,[["Voltar",0,"claro"],["Gravar",1]]))return;
 const r=await executar("Salvando na planilha",async()=>{
  const trilho=criar("div","trilho"),barra=criar("i");trilho.append(barra);$("modal").append(trilho);barra.style.width="5%";
  const relogio=setInterval(async()=>{try{const g=await api("progresso");if(ocupado&&g.p){barra.style.width=g.p+"%";const t=$("modal").querySelector(".txt");if(t)t.textContent=g.t+"… "+g.p+"%"}}catch(e){}},350);
  try{return await api("salvar",JSON.stringify({data:dados.data,manuais,pdf:$("pdf").checked}))}finally{clearInterval(relogio)}});
 if(r){salvo=true;progredir();const falhou=r.mensagens.some(m=>m.startsWith("ERRO"));if(!falhou)confete();modal(falhou?"erro":"ok",falhou?"Salvo, mas faltou PDF":"Tudo salvo!",r.mensagens.join("\n"),[["Fechar",1]])}
};
document.addEventListener("pointerdown",e=>{const b=e.target.closest(".btn:not(:disabled)");if(!b)return;const r=b.getBoundingClientRect(),d=Math.max(r.width,r.height)*2,o=criar("span","onda");o.style.cssText=`width:${d}px;height:${d}px;left:${e.clientX-r.left-d/2}px;top:${e.clientY-r.top-d/2}px`;b.append(o);setTimeout(()=>o.remove(),600)});
setInterval(()=>api("sinal").catch(()=>{}),10000);
carregar(()=>api("iniciar"));
</script></body></html>
"""


# ------------------------------------------------------------------ servidor local
TOKEN = secrets.token_urlsafe(24)
TRAVA = threading.Lock()          # um trabalho no Excel por vez
SESSAO = {}                       # relatorio carregado
PROGRESSO = {"p": 0, "t": ""}
ULTIMO_SINAL = [time.time()]
PASTA_TEMP = tempfile.mkdtemp(prefix="ticket_medio_")


def registrar_erro():
    with open(os.path.join(PASTA_APP, "erro.log"), "a", encoding="utf-8") as log:
        log.write(f"\n{datetime.now()}\n{traceback.format_exc()}")


def com_excel(funcao):
    """Executa funcao(excel) preparando o COM na thread atual."""
    try:
        import pythoncom
    except ImportError:
        pythoncom = None
    if pythoncom:
        pythoncom.CoInitialize()
    excel = None
    try:
        excel = abrir_excel()
        return funcao(excel)
    finally:
        if excel:
            excel.Quit()
        excel = None
        if pythoncom:
            pythoncom.CoUninitialize()


def carregar(relatorio=None, ticket=None):
    relatorio = relatorio or relatorio_mais_recente()
    if not relatorio:
        return {"vazio": True}
    SESSAO.clear()
    data, valores = ler_relatorio(relatorio)
    faltando = [r for s, (*_, r) in AUTOMATICOS.items()
                if not all(isinstance(x, (int, float)) for x in valores.get(s, (None, None)))]
    if faltando:
        raise ValueError("Relatório sem valor para: " + ", ".join(faltando) +
                         ". Abra no Excel, atualize, salve e carregue de novo.")
    gz = ler_gz(relatorio)
    try:
        SESSAO["pdf"] = gerar_pdf_gz(gz, data)
        gz["pdf"] = os.path.basename(SESSAO["pdf"])
    except Exception:          # o PDF nao impede o lancamento
        registrar_erro()
        gz["pdf"] = None
    arquivo, atuais = com_excel(lambda e: localizar_ticket(e, data, ticket))
    if not arquivo:
        raise ValueError(f"Não achei a planilha Ticket Médio de {data:%m/%Y}. "
                         "Coloque-a na mesma pasta do app.")
    SESSAO.update(relatorio=relatorio, data=data, valores=valores, ticket=arquivo)
    num = lambda x: x if isinstance(x, (int, float)) else None
    return {
        "gz": gz,
        "data": f"{data:%d/%m/%Y}",
        "hoje": data == date.today(),
        "relatorio": os.path.basename(relatorio),
        "planilha": os.path.basename(arquivo),
        "planilhas": [os.path.basename(a) for a in planilhas_ticket()],
        "setores": [{"nome": r, "venda": valores[s][0], "clientes": int(valores[s][1])}
                    for s, (*_, r) in AUTOMATICOS.items()],
        "manuais": [{"nome": r,
                     "venda": dinheiro(num(atuais.get(r, (None, None))[0])),
                     "clientes": "" if num(atuais.get(r, (None, None))[1]) is None
                     else str(int(atuais[r][1]))} for r in MANUAIS],
    }


def avancar(p, t):
    PROGRESSO.update(p=p, t=t)


def salvar(pedido):
    avancar(8, "Iniciando o Excel")
    if not SESSAO or pedido.get("data") != f"{SESSAO['data']:%d/%m/%Y}":
        raise ValueError("A tela está desatualizada. Carregue o relatório de novo.")
    manuais = {}
    for rotulo in MANUAIS:
        v, c = (str(x).strip() for x in pedido["manuais"].get(rotulo, ("", "")))
        if not v and not c:
            continue
        if not v or not c:
            raise ValueError(f"{rotulo}: preencha a venda E os clientes (ou deixe os dois em branco).")
        manuais[rotulo] = (ler_dinheiro(v), ler_clientes(c))
    msgs = com_excel(lambda e: gravar(e, SESSAO["ticket"], SESSAO["data"], SESSAO["valores"],
                                      manuais, bool(pedido.get("pdf")), avancar))
    return {"mensagens": msgs}


# ------------------------------------------------------------------ Relatorio de Vendas GZ
PENDENTES = {}      # arquivo aguardando associacao de colunas ou confirmacao de substituicao
JOBS = {}           # importacoes em segundo plano: id -> andamento e resultado
LOGO_DATA = re.search(r'class="logo" alt="Grupo Líder" src="(data:image/png;base64,[^"]+)"', PAGINA).group(1)


def _guardar_pendente(dados, nome):
    pid = secrets.token_urlsafe(12)
    if len(PENDENTES) >= 20:
        PENDENTES.pop(next(iter(PENDENTES)))
    PENDENTES[pid] = (dados, nome)
    return pid


def _gz_processar(job, dados, nome, substituir, manual):
    def andamento(p, t):
        JOBS[job].update(p=p, t=t)
    try:
        res = rg.importar(ARMAZEM_GZ, dados, nome, substituir, manual, andamento)
        if res["estado"] == "conflito":
            res["pendente"] = _guardar_pendente(dados, nome)
        JOBS[job].update(estado=res["estado"], resultado=res, p=100, t="Pronto")
    except rg.EstruturaDesconhecida as erro:
        JOBS[job].update(estado="estrutura", p=100, t="Aguardando a associação das colunas",
                         resultado={"mensagem": str(erro), "previa": erro.previa, "campos": erro.campos,
                                    "pendente": _guardar_pendente(dados, nome)})
    except rg.ErroRelatorio as erro:
        JOBS[job].update(estado="erro", erro=str(erro), p=100)
    except Exception:
        registrar_erro()
        JOBS[job].update(estado="erro", p=100,
                         erro="Não consegui importar este arquivo. Veja o erro.log na pasta do app.")


def _gz_importar(cab, corpo):
    pendente = unquote(cab.get("X-Pendente") or "")
    if pendente:
        if pendente not in PENDENTES:
            raise rg.ErroRelatorio("O arquivo já não está disponível. Escolha o relatório de novo.")
        dados, nome = PENDENTES.pop(pendente)
    else:
        dados = corpo
        nome = re.split(r"[\\/]", unquote(cab.get("X-Nome") or "relatorio"))[-1]
    if not dados:
        raise rg.ErroRelatorio("O arquivo está vazio.")
    if not nome.lower().endswith((".txt", ".xls", ".xlsx")):
        raise rg.ErroRelatorio("Escolha um arquivo TXT, XLS ou XLSX.")
    manual = None
    if cab.get("X-Mapa"):
        mapa = json.loads(unquote(cab.get("X-Mapa")))
        manual = {"linha": int(mapa["linha"]),
                  "campos": {c: (None if j is None else int(j)) for c, j in mapa["campos"].items()}}
    job = secrets.token_urlsafe(10)
    JOBS[job] = {"p": 2, "t": "Recebendo o arquivo", "estado": "executando"}
    threading.Thread(target=_gz_processar,
                     args=(job, dados, nome, cab.get("X-Substituir") == "1", manual), daemon=True).start()
    return {"job": job}


def _data_req(texto):
    if not texto:
        return None
    try:
        return date.fromisoformat(texto)
    except ValueError:
        raise rg.ErroRelatorio(f"Data inválida: {texto}")


def _filtros(dados):
    return (dados.get("loja") or None, _data_req(dados.get("inicio")), _data_req(dados.get("fim")),
            dados.get("depto") or None)


def _gz_lista():
    todos = ARMAZEM_GZ.todos()
    itens = [{"id": r["id"], "loja": r["loja"], "data": r["data_relatorio"],
              "periodo": rg.periodo_texto(r["periodo_inicio"], r["periodo_fim"]),
              "importado_em": r["importado_em"], "arquivo": r["arquivo"],
              "substituido": bool(r.get("substituido_por")),
              "alertas": sum(1 for v in r["validacoes"] if v["nivel"] != "ok") + len(r["avisos"]),
              "faturamento": sum(d["faturamento"] for d in r["departamentos"])} for r in todos]
    return {"relatorios": itens[::-1], "lojas": sorted({r["loja"] for r in todos if r["loja"]}),
            "config": ARMAZEM_GZ.config()}


def _gz_visao(dados):
    loja, ini, fim, depto = _filtros(dados)
    return rg.montar_visao(rg.selecionar(ARMAZEM_GZ.todos(), loja, ini, fim), ARMAZEM_GZ.config(), depto)


def _gz_comparar(dados):
    try:
        a, b = date.fromisoformat(dados["a"]), date.fromisoformat(dados["b"])
    except (KeyError, TypeError, ValueError):
        raise rg.ErroRelatorio("Escolha uma data em cada período para comparar.")
    return rg.comparar(ARMAZEM_GZ.todos(), ARMAZEM_GZ.config(), dados.get("tipo", "mes"), a, b,
                       dados.get("loja") or None)


def _gz_config(dados):
    if "config" not in dados:
        raise rg.ErroRelatorio("Configuração não recebida.")
    return ARMAZEM_GZ.salvar_config(dados["config"])


def tratar_gz(caminho, cab, corpo):
    if caminho == "/api/gz/importar":
        return _gz_importar(cab, corpo)
    dados = json.loads(corpo or b"{}")
    if caminho == "/api/gz/job":
        job = JOBS.get(str(dados.get("id", "")))
        if job is None:
            raise rg.ErroRelatorio("Importação não encontrada. Tente de novo.")
        return dict(job)
    if caminho == "/api/gz/lista":
        return _gz_lista()
    if caminho == "/api/gz/visao":
        return _gz_visao(dados)
    if caminho == "/api/gz/comparar":
        return _gz_comparar(dados)
    if caminho == "/api/gz/config":
        return _gz_config(dados)
    raise rg.ErroRelatorio("Operação não encontrada.")


def _gz_exportar(consulta):
    def campo(k):
        return (consulta.get(k) or [""])[0]
    loja, ini, fim, depto = _filtros({"loja": campo("loja"), "inicio": campo("inicio"),
                                      "fim": campo("fim"), "depto": campo("depto")})
    relatorios = rg.selecionar(ARMAZEM_GZ.todos(), loja, ini, fim)
    if not relatorios:
        raise rg.ErroRelatorio("Não há dados no filtro para exportar.")
    visao = rg.montar_visao(relatorios, ARMAZEM_GZ.config(), depto)
    base = f"relatorio_vendas_gz_{ini or 'todos'}_{fim or 'todos'}" + (f"_loja{loja}" if loja else "")
    formato = campo("formato")
    if formato == "csv":
        return rg.exportar_csv(visao), "text/csv; charset=utf-8", base + ".csv"
    if formato == "xlsx":
        return (rg.exportar_xlsx(visao), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                base + ".xlsx")
    if formato == "pdf":
        return rg.exportar_pdf(visao), "application/pdf", base + ".pdf"
    raise rg.ErroRelatorio("Formato de exportação inválido.")


def pagina_gz():
    with open(os.path.join(PASTA_APP, "relatorio_gz.html"), encoding="utf-8") as arq:
        return arq.read().replace("__TOKEN__", TOKEN).replace("__LOGO__", LOGO_DATA).encode("utf-8")


class Tratador(BaseHTTPRequestHandler):
    def log_message(self, *args):      # .pyw nao tem console
        pass

    def responder(self, codigo, corpo, tipo="application/json; charset=utf-8", cabecalhos=None):
        dados = corpo if isinstance(corpo, bytes) else json.dumps(corpo).encode()
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(dados)))
        self.send_header("Cache-Control", "no-store")
        for nome, valor in (cabecalhos or {}).items():
            self.send_header(nome, valor)
        self.end_headers()
        self.wfile.write(dados)

    def local(self):
        return self.headers.get("Host", "").split(":")[0] == "127.0.0.1"

    def do_GET(self):
        url = urlparse(self.path)
        if self.local() and parse_qs(url.query).get("t") == [TOKEN] and url.path in ("/gz", "/api/gz/exportar"):
            if url.path == "/gz":
                return self.responder(200, pagina_gz(), "text/html; charset=utf-8")
            try:
                dados, tipo, nome = _gz_exportar(parse_qs(url.query))
            except rg.ErroRelatorio as erro:
                return self.responder(400, {"erro": str(erro)})
            except Exception:
                registrar_erro()
                return self.responder(500, {"erro": "Não consegui gerar o arquivo. Veja o erro.log."})
            return self.responder(200, dados, tipo, {"Content-Disposition": f'attachment; filename="{nome}"'})
        if (self.local() and url.path == "/pdf" and parse_qs(url.query).get("t") == [TOKEN]
                and os.path.isfile(SESSAO.get("pdf", ""))):
            with open(SESSAO["pdf"], "rb") as arq:
                return self.responder(200, arq.read(), "application/pdf")
        if self.local() and url.path == "/" and parse_qs(url.query).get("t") == [TOKEN]:
            self.responder(200, PAGINA.replace("__TOKEN__", TOKEN).encode(), "text/html; charset=utf-8")
        else:
            self.responder(403, {"erro": "Acesso negado"})

    def do_POST(self):
        if not self.local() or self.headers.get("X-Token") != TOKEN:
            return self.responder(403, {"erro": "Acesso negado"})
        ULTIMO_SINAL[0] = time.time()
        try:
            tamanho = int(self.headers.get("Content-Length") or 0)
            if tamanho > 30_000_000:
                raise ValueError("Arquivo grande demais.")
            corpo = self.rfile.read(tamanho)
            if self.path == "/api/sinal":
                return self.responder(200, {})
            if self.path == "/api/progresso":
                return self.responder(200, PROGRESSO)
            if self.path.startswith("/api/gz/"):
                try:
                    return self.responder(200, tratar_gz(self.path, self.headers, corpo))
                except rg.ErroRelatorio as erro:
                    return self.responder(400, {"erro": str(erro)})
            with TRAVA:
                if self.path == "/api/iniciar":
                    resposta = carregar()
                elif self.path == "/api/relatorio":
                    nome = os.path.basename(unquote(self.headers.get("X-Nome", "")).replace("\\", "/"))
                    if not nome.lower().endswith(".xlsx"):
                        raise ValueError("Escolha um arquivo .xlsx (Relatório de Vendas GZ).")
                    destino = os.path.join(PASTA_TEMP, nome)
                    with open(destino, "wb") as arq:
                        arq.write(corpo)
                    resposta = carregar(destino)
                elif self.path == "/api/planilha":
                    nome = json.loads(corpo)["nome"]
                    escolha = [a for a in planilhas_ticket() if os.path.basename(a) == nome]
                    if not escolha or not SESSAO:
                        raise ValueError("Planilha não encontrada.")
                    resposta = carregar(SESSAO["relatorio"], escolha[0])
                elif self.path == "/api/salvar":
                    resposta = salvar(json.loads(corpo))
                else:
                    return self.responder(404, {"erro": "Não encontrado"})
            self.responder(200, resposta)
        except Exception as erro:
            registrar_erro()
            self.responder(400, {"erro": str(erro)})
        finally:
            ULTIMO_SINAL[0] = time.time()


def abrir_janela(url):
    """Abre em modo aplicativo no Edge ou Chrome; senao, no navegador padrao."""
    for base in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        for resto in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
            exe = os.path.join(os.environ.get(base, ""), resto)
            if os.environ.get(base) and os.path.isfile(exe):
                subprocess.Popen([exe, f"--app={url}", "--window-size=860,980"])
                return
    webbrowser.open(url)


def vigiar(servidor):
    """Encerra o programa se a janela for fechada (10 min sem sinal)."""
    while True:
        time.sleep(15)
        if time.time() - ULTIMO_SINAL[0] > 600 and not TRAVA.locked():
            servidor.shutdown()
            return


def main():
    servidor = ThreadingHTTPServer(("127.0.0.1", 0), Tratador)
    threading.Thread(target=vigiar, args=(servidor,), daemon=True).start()
    abrir_janela(f"http://127.0.0.1:{servidor.server_port}/?t={TOKEN}")
    servidor.serve_forever()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        registrar_erro()
        raise
