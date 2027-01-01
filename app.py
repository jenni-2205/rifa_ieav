"""
IEAV - Rifa TV 77 polegadas
App Flask em um único arquivo Python + um único template HTML (templates/index.html).
Login exclusivo: Alan e Vitória (senha inicial: Ieav2027).
Valor: R$ 10,00 por nome | Prêmio maior vendedor: R$ 700,00.
"""
import csv
import io
import json
import os
import re
import secrets
import sqlite3
import time
import unicodedata
from datetime import datetime, timedelta
from functools import wraps

from flask import (
    Flask, Response, abort, flash, g, jsonify, redirect,
    render_template, request, send_file, session, url_for,
)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from werkzeug.security import check_password_hash, generate_password_hash

try:
    from PIL import Image, ImageChops
except ImportError:
    Image = None
    ImageChops = None

# ---------------------------------------------------------------- configuração

BASE = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE, "static")
os.makedirs(STATIC_DIR, exist_ok=True)

DB_PATH = os.environ.get("IEAV_DB", os.path.join(BASE, "rifa_tv77.db"))

VALOR_UNIDADE = 10            # cada R$ 10 = 1 nome
META_PADRAO = 10000           # em reais (editável em Banco & Config)
PREMIO_VENDEDOR_PADRAO = 700  # prêmio para quem vender mais nomes
PREMIO_PRINCIPAL_PADRAO = "TV 77 polegadas"
TITULO_PADRAO = 'Rifa TV 77" — IEAV'
SENHA_PADRAO = "Ieav2027"
MAX_NOMES_POR_VENDA = 200     # trava contra erro de digitação em venda manual
MAX_NOMES_POR_LINHA_EXCEL = 1000

USUARIOS_INICIAIS = ["Alan", "Vitória"]

# Suporta "logo ieav.jfif", "logo_ieav.png", "logo.jpg", etc.
LOGO_BASES = ("logo ieav", "logo_ieav", "logo-ieav", "logo")
EXTS_LOGO = (".png", ".jpg", ".jpeg", ".jfif", ".webp")
MIMES_LOGO = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".jfif": "image/jpeg",
    ".webp": "image/webp",
}

# Fallback vetorial fiel ao logo IEAV (coração vermelho, batimento branco com seta e cruz amarela)
LOGO_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">'
    '<defs><clipPath id="heartClip">'
    '<path d="M46 84 C46 84 8 60 8 37 C8 22 20 14 32 14 C39 14 44 19 46 25 '
    'C48 19 53 14 60 14 C72 14 84 22 84 37 C84 60 46 84 46 84 Z"/>'
    '</clipPath></defs>'
    '<path d="M46 84 C46 84 8 60 8 37 C8 22 20 14 32 14 C39 14 44 19 46 25 '
    'C48 19 53 14 60 14 C72 14 84 22 84 37 C84 60 46 84 46 84 Z" fill="#E30613"/>'
    '<polyline clip-path="url(#heartClip)" '
    'points="6,54 18,54 22,42 25,65 30,31 35,62 38,54 47,54" '
    'fill="none" stroke="#FFFFFF" stroke-width="3.6" stroke-linejoin="round" stroke-linecap="round"/>'
    '<polygon points="46,48 54,54 46,60" fill="#FFFFFF"/>'
    '<path d="M56 7 H70 V27 H89 V41 H70 V91 H56 V41 H37 V27 H56 Z" fill="#FFEA00"/>'
    '</svg>'
)

_logo_cache = {}  # (caminho, mtime, modo) -> bytes

app = Flask(__name__)


def _chave_secreta():
    env = os.environ.get("IEAV_SECRET")
    if env:
        return env
    caminho = os.path.join(BASE, ".secret_key")
    if not os.path.exists(caminho):
        with open(caminho, "w", encoding="utf-8") as f:
            f.write(secrets.token_hex(32))
    with open(caminho, encoding="utf-8") as f:
        return f.read().strip()


app.secret_key = _chave_secreta()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    MAX_CONTENT_LENGTH=8 * 1024 * 1024,  # 8 MB (Excel + Logo)
)

# ---------------------------------------------------------------- utilidades


def norm(texto):
    t = unicodedata.normalize("NFKD", str(texto or ""))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", t).strip().lower()


def limpar_nome(texto, limite=80):
    return re.sub(r"\s+", " ", str(texto or "")).strip()[:limite]


def brl(valor):
    s = f"{float(valor):,.2f}"
    return "R$ " + s.replace(",", "X").replace(".", ",").replace("X", ".")


def agora():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def parse_valor(txt):
    if isinstance(txt, (int, float)):
        return float(txt)
    t = str(txt or "").strip().replace("R$", "").replace(" ", "")
    if not t:
        return None
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    try:
        return float(t)
    except ValueError:
        return None


def fmt_contato(val):
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return limpar_nome(val, 60)


@app.template_filter("quando")
def quando(valor):
    try:
        return datetime.strptime(valor, "%Y-%m-%d %H:%M:%S").strftime("%d/%m %H:%M")
    except (TypeError, ValueError):
        return valor or ""


@app.template_filter("numero")
def numero(valor):
    return f"{int(valor):04d}"


app.jinja_env.filters["brl"] = brl


def _listar_arquivos_logo():
    encontrados = []
    for pasta in (STATIC_DIR, BASE):
        try:
            nomes = os.listdir(pasta)
        except OSError:
            continue
        for fname in nomes:
            stem, ext = os.path.splitext(fname)
            if stem.lower() in LOGO_BASES and ext.lower() in EXTS_LOGO:
                caminho = os.path.join(pasta, fname)
                if os.path.isfile(caminho):
                    encontrados.append((pasta, stem.lower(), ext.lower(), caminho))
    return encontrados


def encontrar_logo():
    """Procura 'logo ieav.*', 'logo_ieav.*', 'logo-ieav.*' ou 'logo.*' em static/ e na raiz."""
    arquivos = _listar_arquivos_logo()
    if not arquivos:
        return None, None
    ordem_pasta = {STATIC_DIR: 0, BASE: 1}
    ordem_nome = {n: i for i, n in enumerate(LOGO_BASES)}
    ordem_ext = {e: i for i, e in enumerate(EXTS_LOGO)}
    arquivos.sort(key=lambda x: (ordem_pasta.get(x[0], 9), ordem_nome.get(x[1], 9), ordem_ext.get(x[2], 9)))
    return arquivos[0][3], arquivos[0][2]


def validar_imagem(raw, ext):
    if ext == ".png":
        return raw.startswith(b"\x89PNG\r\n\x1a\n")
    if ext in (".jpg", ".jpeg", ".jfif"):
        return raw.startswith(b"\xff\xd8\xff")
    if ext == ".webp":
        return len(raw) >= 12 and raw[:4] == b"RIFF" and raw[8:12] == b"WEBP"
    return False


def _gerar_logo_processado(caminho, tamanho=None, forcar_recorte=False):
    """Recorta margens externas uniformes (ex.: fundo branco do .jfif) preservando
    integralmente o batimento cardíaco branco interno. Retorna bytes PNG ou None."""
    if Image is None:
        return None
    mtime = int(os.path.getmtime(caminho))
    chave = (caminho, mtime, tamanho or 0, int(forcar_recorte))
    if chave in _logo_cache:
        return _logo_cache[chave]
    try:
        im_orig = Image.open(caminho)
        if im_orig.mode in ("RGBA", "LA") or (im_orig.mode == "P" and "transparency" in im_orig.info):
            im = im_orig.convert("RGBA")
            alpha = im.split()[-1]
            bbox = alpha.getbbox()
            fundo = (255, 255, 255, 0)
            if not bbox:
                return None
            im_crop = im.crop(bbox)
        else:
            im = im_orig.convert("RGB")
            canto = im.getpixel((0, 0))
            bg = Image.new("RGB", im.size, canto)
            diff = ImageChops.difference(im, bg).convert("L")
            mask = diff.point(lambda p: 255 if p > 20 else 0)
            bbox = mask.getbbox()
            fundo = canto
            if bbox:
                area_orig = im.width * im.height
                area_bbox = (bbox[2] - bbox[0]) * (bbox[3] - bbox[1])
                if forcar_recorte or area_bbox < area_orig * 0.78:
                    im_crop = im.crop(bbox)
                elif tamanho is None:
                    return None
                else:
                    im_crop = im
            elif tamanho is None:
                return None
            else:
                im_crop = im

        lado = max(im_crop.size)
        margem = max(4, int(lado * 0.08))
        tela = lado + margem * 2
        if im_crop.mode == "RGBA":
            canvas = Image.new("RGBA", (tela, tela), fundo)
            canvas.paste(im_crop, ((tela - im_crop.width) // 2, (tela - im_crop.height) // 2), im_crop)
        else:
            canvas = Image.new("RGB", (tela, tela), fundo)
            canvas.paste(im_crop, ((tela - im_crop.width) // 2, (tela - im_crop.height) // 2))

        if tamanho is not None:
            resample = Image.Resampling.LANCZOS if hasattr(Image, "Resampling") else Image.LANCZOS
            canvas = canvas.resize((tamanho, tamanho), resample)

        buf = io.BytesIO()
        canvas.save(buf, format="PNG")
        data = buf.getvalue()
        _logo_cache.clear()
        _logo_cache[chave] = data
        return data
    except Exception:
        return None


# ---------------------------------------------------------------- banco

SCHEMA = """
CREATE TABLE IF NOT EXISTS usuarios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nome TEXT NOT NULL,
    nome_norm TEXT NOT NULL UNIQUE,
    senha_hash TEXT NOT NULL,
    admin INTEGER NOT NULL DEFAULT 1,
    ativo INTEGER NOT NULL DEFAULT 1,
    criado_em TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS vendedores (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nome TEXT NOT NULL,
    nome_norm TEXT NOT NULL UNIQUE,
    ativo INTEGER NOT NULL DEFAULT 1,
    criado_em TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS vendas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    compra_id INTEGER NOT NULL,
    vendedor_id INTEGER NOT NULL REFERENCES vendedores(id),
    comprador TEXT NOT NULL,
    contato TEXT NOT NULL DEFAULT '',
    valor INTEGER NOT NULL DEFAULT 10,
    pago INTEGER NOT NULL DEFAULT 1,
    origem TEXT NOT NULL DEFAULT 'app',
    registrado_por TEXT NOT NULL DEFAULT '',
    criado_em TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_vendas_vend ON vendas(vendedor_id, pago);
CREATE INDEX IF NOT EXISTS idx_vendas_compra ON vendas(compra_id);
CREATE TABLE IF NOT EXISTS sorteios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    venda_id INTEGER,
    numero INTEGER,
    comprador TEXT NOT NULL,
    vendedor TEXT NOT NULL,
    contato TEXT NOT NULL DEFAULT '',
    premio TEXT NOT NULL DEFAULT '',
    sorteado_em TEXT NOT NULL,
    sorteado_por TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS config (
    chave TEXT PRIMARY KEY,
    valor TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS import_previas (
    token TEXT PRIMARY KEY,
    usuario_id INTEGER NOT NULL,
    nome_arquivo TEXT NOT NULL,
    dados_json TEXT NOT NULL,
    avisos_json TEXT NOT NULL,
    criado_em TEXT NOT NULL
);
"""


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
    return g.db


@app.teardown_appcontext
def fechar_db(_exc):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def nova_compra_id(db):
    return db.execute("SELECT COALESCE(MAX(compra_id), 0) + 1 FROM vendas").fetchone()[0]


def get_cfg(db, chave, padrao):
    r = db.execute("SELECT valor FROM config WHERE chave=?", (chave,)).fetchone()
    return r["valor"] if r else str(padrao)


def set_cfg(db, chave, valor):
    db.execute(
        "INSERT INTO config (chave, valor) VALUES (?, ?) "
        "ON CONFLICT(chave) DO UPDATE SET valor=excluded.valor",
        (chave, str(valor)),
    )


def obter_config(db):
    return {
        "meta": int(get_cfg(db, "meta", META_PADRAO)),
        "premio_vendedor": int(get_cfg(db, "premio_vendedor", PREMIO_VENDEDOR_PADRAO)),
        "premio_principal": get_cfg(db, "premio_principal", PREMIO_PRINCIPAL_PADRAO),
        "titulo": get_cfg(db, "titulo", TITULO_PADRAO),
    }


def obter_ou_criar_vendedor(db, nome):
    limpo = limpar_nome(nome, 60)
    nn = norm(limpo)
    if not nn:
        return None
    r = db.execute("SELECT id, nome FROM vendedores WHERE nome_norm=?", (nn,)).fetchone()
    if r:
        return dict(r)
    cur = db.execute(
        "INSERT INTO vendedores (nome, nome_norm, ativo, criado_em) VALUES (?,?,1,?)",
        (limpo, nn, agora()),
    )
    return {"id": cur.lastrowid, "nome": limpo}


def init_db():
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    db.executescript(SCHEMA)

    for nome in USUARIOS_INICIAIS:
        nn = norm(nome)
        if not db.execute("SELECT 1 FROM usuarios WHERE nome_norm=?", (nn,)).fetchone():
            db.execute(
                "INSERT INTO usuarios (nome, nome_norm, senha_hash, admin, ativo, criado_em) "
                "VALUES (?,?,?,1,1,?)",
                (nome, nn, generate_password_hash(SENHA_PADRAO), agora()),
            )
        if not db.execute("SELECT 1 FROM vendedores WHERE nome_norm=?", (nn,)).fetchone():
            db.execute(
                "INSERT INTO vendedores (nome, nome_norm, ativo, criado_em) VALUES (?,?,1,?)",
                (nome, nn, agora()),
            )

    padroes = {
        "meta": str(META_PADRAO),
        "premio_vendedor": str(PREMIO_VENDEDOR_PADRAO),
        "premio_principal": PREMIO_PRINCIPAL_PADRAO,
        "titulo": TITULO_PADRAO,
    }
    for k, v in padroes.items():
        if not db.execute("SELECT 1 FROM config WHERE chave=?", (k,)).fetchone():
            db.execute("INSERT INTO config (chave, valor) VALUES (?, ?)", (k, v))

    db.commit()
    db.close()


# ---------------------------------------------------------------- importação Excel / CSV

CABECALHOS = {
    "vendedor": [
        "vendedor", "vendedora", "responsavel", "resp", "lider",
        "membro", "equipe", "revendedor", "quem vendeu", "por",
    ],
    "comprador": [
        "comprador", "compradora", "nome do comprador", "nome na rifa",
        "participante", "cliente", "pagante", "nome completo", "nome", "nomes",
    ],
    "qtd": [
        "quantidade", "qtde", "qtd", "quant", "cotas", "numeros",
        "rifas", "qtd nomes", "qtd de nomes", "quantidade de nomes", "unidades",
    ],
    "valor": [
        "valor pago", "valor total", "valor", "total", "preco", "quantia", "pago r$",
    ],
    "contato": [
        "contato", "whatsapp", "whats", "zap", "telefone", "celular", "cel", "tel", "fone",
    ],
    "pago": [
        "pago", "status", "situacao", "confirmado", "pagamento", "quitado", "pg", "ok",
    ],
}

VALORES_PAGO = {
    "sim", "s", "ok", "pago", "paga", "pg", "confirmado", "confirmada",
    "quitado", "quitada", "true", "verdadeiro", "1", "x", "pix",
    "dinheiro", "cartao", "recebido", "pago pix", "feito",
}
VALORES_PEND = {
    "nao", "n", "pendente", "pend", "aberto", "aguardando", "fiado",
    "deve", "devendo", "false", "falso", "0", "falta", "a pagar",
}
NOMES_TOTAL = {"total", "total geral", "subtotal", "soma", "resumo"}


def _classificar_cabecalho(celula):
    h = norm(celula)
    if not h:
        return None
    for campo, aliases in CABECALHOS.items():
        if h in aliases:
            return campo
    if any(p in h for p in ("vended", "respons", "lider", "membro")):
        return "vendedor"
    if any(p in h for p in ("comprad", "particip", "cliente", "rifa")):
        return "comprador"
    if any(p in h for p in ("qtd", "quant", "cota", "numero")):
        return "qtd"
    if any(p in h for p in ("contato", "whats", "telef", "celul", "fone", "zap")):
        return "contato"
    if any(p in h for p in ("status", "situac", "pagam", "confirm", "quitad")):
        return "pago"
    if "valor" in h or "r$" in h or "preco" in h:
        return "valor"
    return None


def _interpretar_pago(val):
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return val > 0
    s = str(val or "")
    if "✅" in s or "✔" in s or "☑" in s:
        return True
    ns = norm(s)
    if ns in VALORES_PAGO:
        return True
    if ns in VALORES_PEND or not ns:
        return False
    if "pag" in ns and "nao" not in ns and "a pag" not in ns:
        return True
    return False


def _interpretar_qtd(val):
    if val is None or str(val).strip() == "":
        return None
    if isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return int(round(val))
    m = re.search(r"\d+", str(val))
    return int(m.group(0)) if m else None


def ler_planilha_bytes(raw, nome_arquivo):
    ext = os.path.splitext(nome_arquivo.lower())[1]
    avisos = []
    if ext in (".xlsx", ".xlsm"):
        try:
            wb = load_workbook(io.BytesIO(raw), data_only=True, read_only=True)
        except Exception:
            return None, ["Não foi possível abrir o arquivo Excel. Salve como .xlsx e tente novamente."]
        if len(wb.sheetnames) > 1:
            avisos.append(
                f"O arquivo possui {len(wb.sheetnames)} abas. Foi lida a aba ativa: “{wb.active.title}”."
            )
        ws = wb.active
        linhas = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return linhas, avisos
    if ext == ".csv":
        texto = None
        for enc in ("utf-8-sig", "utf-8", "latin-1"):
            try:
                texto = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if texto is None:
            return None, ["Não foi possível ler a codificação do arquivo CSV."]
        amostra = texto[:2048]
        delim = ";" if amostra.count(";") >= amostra.count(",") else ","
        linhas = [r for r in csv.reader(io.StringIO(texto), delimiter=delim)]
        return linhas, avisos
    if ext == ".xls":
        return None, ["Formato antigo (.xls) não suportado. No Excel, use 'Salvar como' > 'Pasta de Trabalho do Excel (.xlsx)'."]
    return None, ["Envie um arquivo .xlsx (Excel) ou .csv."]


def parse_planilha(linhas, avisos_iniciais=None, vendedor_padrao="Geral"):
    avisos = list(avisos_iniciais or [])
    if not linhas:
        return [], avisos + ["A planilha está vazia."]

    idx_cab = None
    mapa = {}
    for i, row in enumerate(linhas[:12]):
        cand = {}
        for j, cel in enumerate(row):
            campo = _classificar_cabecalho(cel)
            if campo and campo not in cand:
                cand[campo] = j
        if "comprador" in cand and len(cand) >= 2:
            idx_cab = i
            mapa = cand
            break
        if "vendedor" in cand and "comprador" in cand:
            idx_cab = i
            mapa = cand
            break

    if idx_cab is None:
        return [], avisos + [
            "Não identifiquei os cabeçalhos da planilha. Use ao menos as colunas "
            "“Vendedor”, “Comprador” e “Quantidade” (ou baixe a planilha modelo)."
        ]

    if "vendedor" not in mapa:
        avisos.append(f"Coluna “Vendedor” não encontrada: as vendas serão atribuídas a “{vendedor_padrao}”.")
    if "qtd" not in mapa and "valor" not in mapa:
        avisos.append("Colunas “Quantidade” e “Valor” não encontradas: cada linha contará como 1 nome.")
    if "pago" not in mapa:
        avisos.append("Coluna “Pago/Status” não encontrada: todas as linhas entrarão como pagas.")

    def celula(row, campo):
        j = mapa.get(campo)
        if j is None or j >= len(row):
            return None
        return row[j]

    entradas = []
    ultimo_vendedor = None
    usou_forward_fill = 0

    for num_linha, row in enumerate(linhas[idx_cab + 1:], start=idx_cab + 2):
        if not row or all(c is None or str(c).strip() == "" for c in row):
            continue

        vend_raw = celula(row, "vendedor") if "vendedor" in mapa else vendedor_padrao
        comp_raw = celula(row, "comprador")
        vend = limpar_nome(vend_raw, 60)
        comp = limpar_nome(comp_raw, 80)

        if norm(vend) in NOMES_TOTAL or norm(comp) in NOMES_TOTAL:
            continue
        if not comp:
            continue

        if not vend:
            if ultimo_vendedor:
                vend = ultimo_vendedor
                usou_forward_fill += 1
            else:
                vend = vendedor_padrao
                avisos.append(f"Linha {num_linha}: sem vendedor informado; atribuída a “{vendedor_padrao}”.")
        else:
            ultimo_vendedor = vend

        qtd = _interpretar_qtd(celula(row, "qtd")) if "qtd" in mapa else None
        if qtd is None and "valor" in mapa:
            v = parse_valor(celula(row, "valor"))
            if v is not None and v > 0:
                if abs(v / VALOR_UNIDADE - round(v / VALOR_UNIDADE)) > 1e-6:
                    avisos.append(
                        f"Linha {num_linha} ({comp}): valor {brl(v)} não é múltiplo de {brl(VALOR_UNIDADE)} — ignorada."
                    )
                    continue
                qtd = int(round(v / VALOR_UNIDADE))
        if qtd is None:
            if "qtd" not in mapa and "valor" not in mapa:
                qtd = 1
            else:
                avisos.append(f"Linha {num_linha} ({comp}): quantidade inválida ou vazia — ignorada.")
                continue

        if qtd <= 0:
            avisos.append(f"Linha {num_linha} ({comp}): quantidade menor ou igual a zero — ignorada.")
            continue
        if qtd > MAX_NOMES_POR_LINHA_EXCEL:
            avisos.append(
                f"Linha {num_linha} ({comp}): quantidade muito alta ({qtd}, máx. {MAX_NOMES_POR_LINHA_EXCEL}) — ignorada."
            )
            continue

        contato = fmt_contato(celula(row, "contato"))
        pago = _interpretar_pago(celula(row, "pago")) if "pago" in mapa else True

        entradas.append({
            "vendedor": vend,
            "comprador": comp,
            "contato": contato,
            "qtd": qtd,
            "ok": pago,
        })

    if usou_forward_fill:
        avisos.append(
            f"{usou_forward_fill} linha(s) estavam com o vendedor em branco e herdaram o vendedor da linha acima."
        )

    return entradas, avisos


def resumo_importacao(entradas, vendedores_existentes_norm):
    por_vend = {}
    for e in entradas:
        r = por_vend.setdefault(
            e["vendedor"],
            {"ok": 0, "pend": 0, "novo": norm(e["vendedor"]) not in vendedores_existentes_norm},
        )
        r["ok" if e["ok"] else "pend"] += e["qtd"]
    linhas = sorted(por_vend.items(), key=lambda kv: (-(kv[1]["ok"] + kv[1]["pend"]), kv[0].lower()))
    tot_ok = sum(v["ok"] for _, v in linhas)
    tot_pend = sum(v["pend"] for _, v in linhas)
    return linhas, tot_ok, tot_pend


def aplicar_importacao(db, entradas, modo="sincronizar", contar_sem_check=False, por="Sistema"):
    cache_vend = {}

    def get_vid(nome):
        nn = norm(nome)
        if nn not in cache_vend:
            cache_vend[nn] = obter_ou_criar_vendedor(db, nome)["id"]
        return cache_vend[nn]

    if modo == "adicionar":
        inseridas = 0
        for e in entradas:
            vid = get_vid(e["vendedor"])
            cid = nova_compra_id(db)
            pago = 1 if (e["ok"] or contar_sem_check) else 0
            for _ in range(e["qtd"]):
                db.execute(
                    "INSERT INTO vendas (compra_id, vendedor_id, comprador, contato, valor, pago, origem, registrado_por, criado_em)"
                    " VALUES (?,?,?,?,?,?,'importado',?,?)",
                    (cid, vid, e["comprador"], e["contato"], VALOR_UNIDADE, pago, por, agora()),
                )
                inseridas += 1
        return inseridas, 0

    desejado = {}
    for e in entradas:
        vid = get_vid(e["vendedor"])
        k = (vid, norm(e["comprador"]))
        d = desejado.setdefault(k, {"nome": e["comprador"], "contato": e["contato"], "ok": 0, "pend": 0})
        if e["contato"] and not d["contato"]:
            d["contato"] = e["contato"]
        d["ok" if (e["ok"] or contar_sem_check) else "pend"] += e["qtd"]

    sorteados = {
        r["venda_id"]
        for r in db.execute("SELECT venda_id FROM sorteios WHERE venda_id IS NOT NULL")
    }

    existentes = {}
    for r in db.execute(
        "SELECT id, vendedor_id, comprador FROM vendas WHERE origem='importado' ORDER BY id"
    ):
        existentes.setdefault((r["vendedor_id"], norm(r["comprador"])), []).append(r["id"])

    inseridas = removidas = 0
    for k in set(desejado) | set(existentes):
        want = desejado.get(k)
        ids = existentes.get(k, [])
        ids.sort(key=lambda i: (0 if i in sorteados else 1, i))
        total = (want["ok"] + want["pend"]) if want else 0

        if len(ids) > total:
            extra = [i for i in ids[total:] if i not in sorteados]
            if extra:
                db.executemany("DELETE FROM vendas WHERE id=?", [(i,) for i in extra])
                removidas += len(extra)
            ids = [i for i in ids if i not in set(extra)]

        if len(ids) < total:
            cid = nova_compra_id(db)
            for _ in range(total - len(ids)):
                cur = db.execute(
                    "INSERT INTO vendas (compra_id, vendedor_id, comprador, contato, valor, pago, origem, registrado_por, criado_em)"
                    " VALUES (?,?,?,?,?,0,'importado',?,?)",
                    (cid, k[0], want["nome"], want["contato"], VALOR_UNIDADE, por, agora()),
                )
                ids.append(cur.lastrowid)
                inseridas += 1

        if want:
            db.executemany(
                "UPDATE vendas SET pago=?, comprador=?, contato=CASE WHEN ?!='' THEN ? ELSE contato END WHERE id=?",
                [
                    (1 if i < want["ok"] else 0, want["nome"], want["contato"], want["contato"], vid_row)
                    for i, vid_row in enumerate(ids)
                ],
            )
    return inseridas, removidas


# ---------------------------------------------------------------- autenticação e segurança

_falhas = {}  # ip -> [timestamps]


def bloqueado(ip):
    t = time.time()
    _falhas[ip] = [x for x in _falhas.get(ip, []) if t - x < 600]
    return len(_falhas[ip]) >= 8


def usuario_atual():
    if "usuario" not in g:
        g.usuario = None
        uid = session.get("uid")
        if uid:
            r = get_db().execute(
                "SELECT * FROM usuarios WHERE id=? AND ativo=1", (uid,)
            ).fetchone()
            g.usuario = dict(r) if r else None
    return g.usuario


def login_obrigatorio(f):
    @wraps(f)
    def interno(*a, **kw):
        if not usuario_atual():
            session.pop("uid", None)
            return redirect(url_for("login"))
        return f(*a, **kw)
    return interno


@app.before_request
def proteger_csrf():
    if request.method == "POST":
        tok = session.get("csrf")
        enviado = request.form.get("csrf") or request.headers.get("X-CSRF")
        if not tok or not enviado or not secrets.compare_digest(tok, enviado):
            abort(400)


@app.context_processor
def contexto():
    if "csrf" not in session:
        session["csrf"] = secrets.token_hex(16)
    logo_path, ext = encontrar_logo()
    if logo_path:
        logo_v = int(os.path.getmtime(logo_path))
        logo_nome = os.path.basename(logo_path)
        favicon_mime = "image/png" if Image is not None else MIMES_LOGO.get(ext, "image/jpeg")
    else:
        logo_v = 0
        logo_nome = ""
        favicon_mime = "image/svg+xml"
    return {
        "csrf": session["csrf"],
        "usuario": usuario_atual(),
        "VALOR_UNIDADE": VALOR_UNIDADE,
        "cfg": obter_config(get_db()),
        "tem_logo": bool(logo_path),
        "logo_nome": logo_nome,
        "logo_v": logo_v,
        "favicon_mime": favicon_mime,
    }


def render_erro(titulo, texto, status):
    return render_template("index.html", tela="erro", titulo_erro=titulo, texto_erro=texto), status


@app.errorhandler(403)
def erro_403(_e):
    return render_erro("Acesso restrito", "Esta área é exclusiva para Alan e Vitória.", 403)


@app.errorhandler(400)
def erro_400(_e):
    return render_erro("Sessão expirada", "Atualize a página e tente novamente.", 400)


@app.errorhandler(404)
def erro_404(_e):
    return render_erro("Página não encontrada", "O endereço acessado não existe.", 404)


@app.errorhandler(413)
def erro_413(_e):
    return render_erro("Arquivo muito grande", "O limite máximo de envio é 8 MB.", 413)


@app.route("/logo")
def logo():
    caminho, ext = encontrar_logo()
    if not caminho:
        return Response(LOGO_SVG, mimetype="image/svg+xml",
                        headers={"Cache-Control": "no-store, max-age=0"})
    crop_png = _gerar_logo_processado(caminho, tamanho=None, forcar_recorte=False)
    if crop_png is not None:
        return Response(crop_png, mimetype="image/png",
                        headers={"Cache-Control": "no-store, max-age=0"})
    resp = send_file(caminho, mimetype=MIMES_LOGO.get(ext, "image/jpeg"))
    resp.headers["Cache-Control"] = "no-store, max-age=0"
    return resp


@app.route("/favicon.ico")
def favicon():
    caminho, ext = encontrar_logo()
    if not caminho:
        return Response(LOGO_SVG, mimetype="image/svg+xml",
                        headers={"Cache-Control": "no-store, max-age=0"})
    icon_png = _gerar_logo_processado(caminho, tamanho=64, forcar_recorte=True)
    if icon_png is not None:
        return Response(icon_png, mimetype="image/png",
                        headers={"Cache-Control": "no-store, max-age=0"})
    resp = send_file(caminho, mimetype=MIMES_LOGO.get(ext, "image/jpeg"))
    resp.headers["Cache-Control"] = "no-store, max-age=0"
    return resp


@app.route("/login", methods=["GET", "POST"])
def login():
    if usuario_atual():
        return redirect(url_for("vender"))
    if request.method == "POST":
        ip = request.remote_addr or "?"
        if bloqueado(ip):
            flash("Muitas tentativas. Aguarde alguns minutos.", "erro")
            return render_template("index.html", tela="login", nome_digitado="")
        nome = request.form.get("nome", "")
        senha = request.form.get("senha", "")
        r = get_db().execute(
            "SELECT * FROM usuarios WHERE nome_norm=? AND ativo=1", (norm(nome),)
        ).fetchone()
        if r and check_password_hash(r["senha_hash"], senha):
            session.clear()
            session["uid"] = r["id"]
            session["csrf"] = secrets.token_hex(16)
            return redirect(url_for("vender"))
        _falhas.setdefault(ip, []).append(time.time())
        flash("Usuário ou senha incorretos. Acesso liberado apenas para Alan e Vitória.", "erro")
        return render_template("index.html", tela="login", nome_digitado=nome)
    return render_template("index.html", tela="login", nome_digitado="")


@app.post("/sair")
def sair():
    session.clear()
    return redirect(url_for("login"))


@app.route("/senha", methods=["GET", "POST"])
@login_obrigatorio
def trocar_senha():
    db = get_db()
    u = usuario_atual()
    if request.method == "POST":
        atual = request.form.get("atual", "")
        nova = request.form.get("nova", "")
        conf = request.form.get("confirma", "")
        if not check_password_hash(u["senha_hash"], atual):
            flash("A senha atual está incorreta.", "erro")
        elif len(nova) < 6:
            flash("A nova senha precisa ter pelo menos 6 caracteres.", "erro")
        elif nova != conf:
            flash("A confirmação não confere com a nova senha.", "erro")
        else:
            db.execute(
                "UPDATE usuarios SET senha_hash=? WHERE id=?",
                (generate_password_hash(nova), u["id"]),
            )
            db.commit()
            flash("Senha alterada com sucesso.", "ok")
            return redirect(url_for("vender"))
    usuarios = db.execute("SELECT id, nome, criado_em FROM usuarios ORDER BY nome").fetchall()
    return render_template("index.html", tela="senha", usuarios=usuarios)


@app.post("/admin/usuarios/<int:uid>/resetar")
@login_obrigatorio
def resetar_senha(uid):
    db = get_db()
    r = db.execute("SELECT nome FROM usuarios WHERE id=?", (uid,)).fetchone()
    if not r:
        abort(404)
    db.execute(
        "UPDATE usuarios SET senha_hash=? WHERE id=?",
        (generate_password_hash(SENHA_PADRAO), uid),
    )
    db.commit()
    flash(f"A senha de {r['nome']} voltou para a padrão ({SENHA_PADRAO}).", "ok")
    return redirect(url_for("trocar_senha"))


# ---------------------------------------------------------------- helpers de resumo


def calcular_ranking(db):
    linhas = db.execute(
        """SELECT vd.id, vd.nome,
                  SUM(CASE WHEN v.pago=1 THEN 1 ELSE 0 END) AS qtd,
                  SUM(CASE WHEN v.pago=0 THEN 1 ELSE 0 END) AS pend
           FROM vendedores vd
           JOIN vendas v ON v.vendedor_id=vd.id
           GROUP BY vd.id
           ORDER BY qtd DESC, pend DESC, vd.nome"""
    ).fetchall()
    ranking, pos_ant, qtd_ant = [], 0, None
    pos_idx = 0
    for r in linhas:
        if r["qtd"] > 0:
            pos_idx += 1
            if r["qtd"] != qtd_ant:
                pos_ant, qtd_ant = pos_idx, r["qtd"]
            pos = pos_ant
        else:
            pos = 0
        ranking.append({
            "pos": pos,
            "id": r["id"],
            "nome": r["nome"],
            "qtd": r["qtd"],
            "pend": r["pend"],
            "valor": r["qtd"] * VALOR_UNIDADE,
        })
    return ranking


def resumo_geral(db):
    tot = db.execute(
        "SELECT COUNT(*) AS n, COALESCE(SUM(pago),0) AS pagos FROM vendas"
    ).fetchone()
    cfg = obter_config(db)
    arrecadado = tot["pagos"] * VALOR_UNIDADE
    meta = cfg["meta"]
    falta = max(meta - arrecadado, 0)
    rk = calcular_ranking(db)
    lideres = [r for r in rk if r["pos"] == 1 and r["qtd"] > 0]
    segundo_qtd = next((r["qtd"] for r in rk if r["qtd"] > 0 and lideres and r["qtd"] < lideres[0]["qtd"]), 0)
    return {
        "total_nomes": tot["n"],
        "pagos": tot["pagos"],
        "pendentes": tot["n"] - tot["pagos"],
        "arrecadado": arrecadado,
        "meta": meta,
        "falta": falta,
        "faltam_nomes": -(-falta // VALOR_UNIDADE) if falta else 0,
        "pct": min(100, round(arrecadado * 100 / meta)) if meta else 0,
        "ranking": rk,
        "lideres": lideres,
        "segundo_qtd": segundo_qtd,
        "maior": rk[0]["qtd"] if rk and rk[0]["qtd"] > 0 else 1,
    }


# ---------------------------------------------------------------- vender


@app.route("/")
def inicio():
    return redirect(url_for("vender"))


@app.route("/vender", methods=["GET", "POST"])
@login_obrigatorio
def vender():
    db = get_db()
    u = usuario_atual()
    vendedores = db.execute("SELECT id, nome FROM vendedores WHERE ativo=1 ORDER BY nome").fetchall()
    vend_padrao = db.execute(
        "SELECT id FROM vendedores WHERE nome_norm=?", (norm(u["nome"]),)
    ).fetchone()
    vend_sel_id = vend_padrao["id"] if vend_padrao else (vendedores[0]["id"] if vendedores else None)

    if request.method == "POST":
        vendedor_novo = limpar_nome(request.form.get("vendedor_novo", ""), 60)
        vid_raw = request.form.get("vendedor_id", "")
        comprador = limpar_nome(request.form.get("comprador", ""), 80)
        contato = fmt_contato(request.form.get("contato", ""))
        pago = 1 if request.form.get("pago") == "1" else 0
        qtd_raw = request.form.get("qtd", "").strip()

        erro = None
        vend_obj = None
        if vendedor_novo:
            vend_obj = obter_ou_criar_vendedor(db, vendedor_novo)
        elif vid_raw.isdigit():
            r = db.execute("SELECT id, nome FROM vendedores WHERE id=?", (int(vid_raw),)).fetchone()
            if r:
                vend_obj = dict(r)
        if not vend_obj:
            erro = "Selecione um vendedor ou informe um novo nome."

        try:
            qtd = int(qtd_raw)
        except ValueError:
            qtd = 0

        if not erro and not comprador:
            erro = "Informe o nome de quem comprou."
        elif not erro and qtd <= 0:
            erro = "Informe a quantidade de nomes (mínimo 1)."
        elif not erro and qtd > MAX_NOMES_POR_VENDA:
            erro = f"Quantidade acima do limite por registro ({MAX_NOMES_POR_VENDA} nomes)."

        if erro:
            flash(erro, "erro")
            res = resumo_geral(db)
            ultimas = _ultimas_vendas(db)
            return render_template(
                "index.html", tela="vender", vendedores=vendedores,
                vend_sel_id=vend_sel_id, form=request.form, ultimas=ultimas, res=res,
            )

        cid = nova_compra_id(db)
        ids = []
        for _ in range(qtd):
            cur = db.execute(
                "INSERT INTO vendas (compra_id, vendedor_id, comprador, contato, valor, pago, origem, registrado_por, criado_em)"
                " VALUES (?,?,?,?,?,?,'app',?,?)",
                (cid, vend_obj["id"], comprador, contato, VALOR_UNIDADE, pago, u["nome"], agora()),
            )
            ids.append(cur.lastrowid)
        db.commit()
        nums = ", ".join(f"#{numero(i)}" for i in ids[:10]) + (" …" if len(ids) > 10 else "")
        status_txt = "pago" if pago else "pendente"
        flash(
            f"Registrado ({status_txt}): {comprador} — {qtd} {'nome' if qtd == 1 else 'nomes'} "
            f"({brl(qtd * VALOR_UNIDADE)}) no ranking de {vend_obj['nome']} [{nums}].",
            "ok",
        )
        return redirect(url_for("vender"))

    res = resumo_geral(db)
    ultimas = _ultimas_vendas(db)
    return render_template(
        "index.html", tela="vender", vendedores=vendedores,
        vend_sel_id=vend_sel_id, form={}, ultimas=ultimas, res=res,
    )


def _ultimas_vendas(db, limite=30):
    return db.execute(
        """SELECT v.compra_id, v.origem, vd.nome AS vendedor, v.comprador, v.contato,
                  COUNT(*) AS qtd, SUM(v.pago) AS pagos,
                  MIN(v.id) AS n_ini, MAX(v.id) AS n_fim, MAX(v.criado_em) AS quando
           FROM vendas v
           JOIN vendedores vd ON vd.id=v.vendedor_id
           GROUP BY v.compra_id, v.origem
           ORDER BY MAX(v.id) DESC LIMIT ?""",
        (limite,),
    ).fetchall()


# ---------------------------------------------------------------- ranking


@app.route("/ranking")
@login_obrigatorio
def ranking():
    db = get_db()
    return render_template("index.html", tela="ranking", res=resumo_geral(db))


# ---------------------------------------------------------------- sorteio


@app.route("/sorteio")
@login_obrigatorio
def sorteio():
    db = get_db()
    elegiveis = db.execute(
        "SELECT COUNT(*) FROM vendas WHERE pago=1 "
        "AND id NOT IN (SELECT venda_id FROM sorteios WHERE venda_id IS NOT NULL)"
    ).fetchone()[0]
    historico = db.execute("SELECT * FROM sorteios ORDER BY id DESC LIMIT 40").fetchall()
    return render_template("index.html", tela="sorteio", elegiveis=elegiveis, historico=historico)


@app.post("/sorteio/sortear")
@login_obrigatorio
def sortear():
    db = get_db()
    cfg = obter_config(db)
    premio = limpar_nome(request.form.get("premio", ""), 80) or cfg["premio_principal"]
    cand = db.execute(
        """SELECT v.id, v.comprador, v.contato, vd.nome AS vendedor
           FROM vendas v
           JOIN vendedores vd ON vd.id=v.vendedor_id
           WHERE v.pago=1
             AND v.id NOT IN (SELECT venda_id FROM sorteios WHERE venda_id IS NOT NULL)"""
    ).fetchall()
    if not cand:
        return jsonify(erro="Não há nomes pagos disponíveis para sortear."), 400
    w = secrets.choice(cand)
    sorteado_em = agora()
    cur = db.execute(
        "INSERT INTO sorteios (venda_id, numero, comprador, vendedor, contato, premio, sorteado_em, sorteado_por)"
        " VALUES (?,?,?,?,?,?,?,?)",
        (w["id"], w["id"], w["comprador"], w["vendedor"], w["contato"], premio, sorteado_em, usuario_atual()["nome"]),
    )
    db.commit()
    return jsonify(
        id=cur.lastrowid,
        numero=numero(w["id"]),
        comprador=w["comprador"],
        vendedor=w["vendedor"],
        contato=w["contato"],
        premio=premio,
        quando=quando(sorteado_em),
        sorteado_por=usuario_atual()["nome"],
        restantes=len(cand) - 1,
    )


@app.post("/sorteio/<int:sid>/excluir")
@login_obrigatorio
def excluir_sorteio(sid):
    db = get_db()
    db.execute("DELETE FROM sorteios WHERE id=?", (sid,))
    db.commit()
    flash("Sorteio removido. O número voltou para a lista de elegíveis.", "ok")
    return redirect(url_for("sorteio"))


# ---------------------------------------------------------------- admin: importar Excel


def _limpar_previas_antigas(db):
    limite = (datetime.now() - timedelta(hours=12)).strftime("%Y-%m-%d %H:%M:%S")
    db.execute("DELETE FROM import_previas WHERE criado_em < ?", (limite,))


@app.route("/admin/importar", methods=["GET", "POST"])
@login_obrigatorio
def admin_importar():
    db = get_db()
    u = usuario_atual()
    _limpar_previas_antigas(db)

    if request.method == "GET":
        return render_template("index.html", tela="importar", etapa="form", avisos=[])

    acao = request.form.get("acao", "previa")

    if acao == "aplicar":
        token = request.form.get("token", "")
        r = db.execute(
            "SELECT * FROM import_previas WHERE token=? AND usuario_id=?",
            (token, u["id"]),
        ).fetchone()
        if not r:
            flash("A prévia expirou. Envie a planilha novamente.", "erro")
            return redirect(url_for("admin_importar"))
        entradas = json.loads(r["dados_json"])
        modo = "adicionar" if request.form.get("modo") == "adicionar" else "sincronizar"
        contar_sem_check = request.form.get("contar") == "1"
        ins, rem = aplicar_importacao(
            db, entradas, modo=modo, contar_sem_check=contar_sem_check, por=u["nome"]
        )
        db.execute("DELETE FROM import_previas WHERE token=?", (token,))
        db.commit()
        flash(f"Importação concluída ({modo}): {ins} nomes adicionados e {rem} removidos.", "ok")
        return redirect(url_for("ranking"))

    arq = request.files.get("arquivo")
    if not arq or not arq.filename:
        flash("Selecione um arquivo Excel (.xlsx) ou CSV antes de enviar.", "erro")
        return render_template("index.html", tela="importar", etapa="form", avisos=[])

    raw = arq.read()
    linhas_cruas, avisos_arq = ler_planilha_bytes(raw, arq.filename)
    if linhas_cruas is None:
        flash(avisos_arq[0], "erro")
        return render_template("index.html", tela="importar", etapa="form", avisos=avisos_arq)

    entradas, avisos = parse_planilha(linhas_cruas, avisos_arq, vendedor_padrao=u["nome"])
    if not entradas:
        flash("Não encontrei nenhuma venda válida na planilha.", "erro")
        return render_template("index.html", tela="importar", etapa="form", avisos=avisos)

    token = secrets.token_hex(16)
    db.execute(
        "INSERT INTO import_previas (token, usuario_id, nome_arquivo, dados_json, avisos_json, criado_em)"
        " VALUES (?,?,?,?,?,?)",
        (token, u["id"], limpar_nome(arq.filename, 120), json.dumps(entradas, ensure_ascii=False),
         json.dumps(avisos, ensure_ascii=False), agora()),
    )
    db.commit()

    existentes_norm = {r["nome_norm"] for r in db.execute("SELECT nome_norm FROM vendedores")}
    resumo, tot_ok, tot_pend = resumo_importacao(entradas, existentes_norm)
    return render_template(
        "index.html", tela="importar", etapa="previa", token=token,
        nome_arquivo=arq.filename, avisos=avisos, linhas=resumo,
        amostra=entradas[:25], total_linhas=len(entradas),
        tot_ok=tot_ok, tot_pend=tot_pend,
    )


@app.route("/admin/modelo.xlsx")
@login_obrigatorio
def baixar_modelo_xlsx():
    wb = Workbook()
    ws = wb.active
    ws.title = "Rifa TV 77"
    cab = ["Vendedor", "Comprador", "Quantidade", "Contato", "Pago"]
    ws.append(cab)

    fill = PatternFill("solid", fgColor="D90416")
    font = Font(color="FFFFFF", bold=True)
    for col in range(1, len(cab) + 1):
        c = ws.cell(row=1, column=col)
        c.fill = fill
        c.font = font
        c.alignment = Alignment(horizontal="center")

    exemplos = [
        ["Alan", "Maria Silva", 3, "(11) 99999-0001", "Sim"],
        ["Vitória", "João Santos", 2, "(11) 98888-0002", "Sim"],
        ["Pedro", "Ana Oliveira", 1, "(11) 97777-0003", "Não"],
    ]
    for ex in exemplos:
        ws.append(ex)

    larguras = [20, 28, 14, 20, 12]
    for idx, larg in enumerate(larguras, start=1):
        ws.column_dimensions[chr(64 + idx)].width = larg

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="modelo_rifa_tv77.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


# ---------------------------------------------------------------- admin: banco, config e logo


@app.route("/admin/banco")
@login_obrigatorio
def admin_banco():
    db = get_db()
    q = request.args.get("q", "").strip()
    vend = request.args.get("vend", "")
    status = request.args.get("status", "")
    p_raw = request.args.get("p", "1")
    pagina = max(int(p_raw), 1) if p_raw.isdigit() else 1

    onde, params = ["1=1"], []
    if q:
        q_num = q.lstrip("#")
        if q_num.isdigit():
            onde.append("(v.id = ? OR v.comprador LIKE ? OR v.contato LIKE ? OR vd.nome LIKE ?)")
            params += [int(q_num), f"%{q}%", f"%{q}%", f"%{q}%"]
        else:
            onde.append("(v.comprador LIKE ? OR v.contato LIKE ? OR vd.nome LIKE ?)")
            params += [f"%{q}%", f"%{q}%", f"%{q}%"]
    if vend.isdigit():
        onde.append("v.vendedor_id=?")
        params.append(int(vend))

    where = " AND ".join(onde)
    having = {
        "pendentes": "HAVING SUM(v.pago) < COUNT(*)",
        "confirmados": "HAVING SUM(v.pago) = COUNT(*)",
    }.get(status, "")

    por_pagina = 80
    linhas = db.execute(
        f"""SELECT v.compra_id, v.origem, vd.nome AS vendedor, v.comprador, v.contato,
                   COUNT(*) AS qtd, SUM(v.pago) AS pagos,
                   MIN(v.id) AS n_ini, MAX(v.id) AS n_fim, MAX(v.criado_em) AS quando,
                   MAX(v.registrado_por) AS registrado_por
            FROM vendas v
            JOIN vendedores vd ON vd.id=v.vendedor_id
            WHERE {where}
            GROUP BY v.compra_id, v.origem {having}
            ORDER BY MAX(v.id) DESC LIMIT ? OFFSET ?""",
        params + [por_pagina + 1, (pagina - 1) * por_pagina],
    ).fetchall()

    res = resumo_geral(db)
    vendedores = db.execute("SELECT id, nome FROM vendedores ORDER BY nome").fetchall()
    return render_template(
        "index.html", tela="banco", linhas=linhas[:por_pagina],
        tem_mais=len(linhas) > por_pagina, pagina=pagina,
        q=q, vend=vend, status=status, vendedores=vendedores, res=res,
    )


@app.post("/admin/compra/<int:cid>/confirmar")
@login_obrigatorio
def confirmar_compra(cid):
    db = get_db()
    db.execute("UPDATE vendas SET pago=1 WHERE compra_id=?", (cid,))
    db.commit()
    flash("Pagamento confirmado.", "ok")
    return redirect(request.referrer or url_for("admin_banco"))


@app.post("/admin/compra/<int:cid>/excluir")
@login_obrigatorio
def excluir_compra(cid):
    db = get_db()
    n = db.execute("DELETE FROM vendas WHERE compra_id=?", (cid,)).rowcount
    db.commit()
    flash(f"{n} {'nome removido' if n == 1 else 'nomes removidos'}.", "ok")
    return redirect(request.referrer or url_for("admin_banco"))


@app.post("/admin/config")
@login_obrigatorio
def salvar_config():
    db = get_db()
    meta = parse_valor(request.form.get("meta"))
    premio_v = parse_valor(request.form.get("premio_vendedor"))
    premio_p = limpar_nome(request.form.get("premio_principal", ""), 80)
    titulo = limpar_nome(request.form.get("titulo", ""), 80)

    if meta is not None and meta > 0:
        set_cfg(db, "meta", int(meta))
    if premio_v is not None and premio_v >= 0:
        set_cfg(db, "premio_vendedor", int(premio_v))
    if premio_p:
        set_cfg(db, "premio_principal", premio_p)
    if titulo:
        set_cfg(db, "titulo", titulo)
    db.commit()
    flash("Configurações atualizadas.", "ok")
    return redirect(url_for("admin_banco"))


@app.post("/admin/logo")
@login_obrigatorio
def upload_logo():
    arq = request.files.get("logo")
    if not arq or not arq.filename:
        flash("Selecione uma imagem (.png, .jpg, .jpeg, .jfif ou .webp).", "erro")
        return redirect(url_for("admin_banco"))
    ext = os.path.splitext(arq.filename.lower())[1]
    if ext not in EXTS_LOGO:
        flash("Formato inválido. Use PNG, JPG, JPEG, JFIF ou WEBP.", "erro")
        return redirect(url_for("admin_banco"))
    raw = arq.read()
    if not validar_imagem(raw, ext):
        flash("O arquivo não parece ser uma imagem válida para essa extensão.", "erro")
        return redirect(url_for("admin_banco"))

    for _pasta, _stem, _ext, antigo in _listar_arquivos_logo():
        try:
            os.remove(antigo)
        except OSError:
            pass
    _logo_cache.clear()

    destino = os.path.join(STATIC_DIR, f"logo ieav{ext}")
    with open(destino, "wb") as f:
        f.write(raw)
    flash("Logo e ícone da aba atualizados com sucesso!", "ok")
    return redirect(url_for("admin_banco"))


@app.post("/admin/logo/remover")
@login_obrigatorio
def remover_logo():
    for _pasta, _stem, _ext, antigo in _listar_arquivos_logo():
        try:
            os.remove(antigo)
        except OSError:
            pass
    _logo_cache.clear()
    flash("Arquivo de logo removido (voltou para o ícone padrão IEAV).", "ok")
    return redirect(url_for("admin_banco"))


@app.route("/admin/exportar.xlsx")
@login_obrigatorio
def exportar_xlsx():
    db = get_db()
    wb = Workbook()
    ws = wb.active
    ws.title = "Vendas"
    ws.append(["Número", "Vendedor", "Comprador", "Contato", "Valor", "Pago", "Origem", "Registrado por", "Data"])
    for r in db.execute(
        """SELECT v.id, vd.nome, v.comprador, v.contato, v.valor, v.pago, v.origem, v.registrado_por, v.criado_em
           FROM vendas v JOIN vendedores vd ON vd.id=v.vendedor_id ORDER BY v.id"""
    ):
        ws.append([
            numero(r["id"]), r["nome"], r["comprador"], r["contato"],
            r["valor"], "Sim" if r["pago"] else "Não",
            r["origem"], r["registrado_por"], r["criado_em"],
        ])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name="rifa_tv77_vendas.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/admin/exportar.csv")
@login_obrigatorio
def exportar_csv():
    db = get_db()
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=";")
    w.writerow(["numero", "vendedor", "comprador", "contato", "valor", "pago", "origem", "registrado_por", "data"])
    for r in db.execute(
        """SELECT v.id, vd.nome, v.comprador, v.contato, v.valor, v.pago, v.origem, v.registrado_por, v.criado_em
           FROM vendas v JOIN vendedores vd ON vd.id=v.vendedor_id ORDER BY v.id"""
    ):
        w.writerow([
            numero(r["id"]), r["nome"], r["comprador"], r["contato"],
            r["valor"], "sim" if r["pago"] else "não",
            r["origem"], r["registrado_por"], r["criado_em"],
        ])
    return Response(
        "\ufeff" + buf.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=rifa_tv77_vendas.csv"},
    )


init_db()

if __name__ == "__main__":
    host = os.environ.get("IEAV_HOST", "127.0.0.1")
    port = int(os.environ.get("IEAV_PORT", "5000"))
    app.run(host=host, port=port, debug=False)