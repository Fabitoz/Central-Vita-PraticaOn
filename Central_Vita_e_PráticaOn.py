import os
import sys
import re
import unicodedata
import traceback
import tkinter as tk
from tkinter import messagebox, filedialog
import shutil
import json
import uuid
import base64
import importlib
import webbrowser
import math
import time
from datetime import date, datetime, timedelta

# ================= SISTEMA ANTI-FECHAMENTO =================
def capturar_erro_fatal(exc_type, exc_value, exc_traceback):
    erro = "".join(traceback.format_exception(exc_type, exc_value, exc_traceback))
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror("Erro Crítico de Inicialização", f"O sistema falhou ao iniciar. O erro foi:\n\n{erro}")
    sys.exit(1)

sys.excepthook = capturar_erro_fatal

try:
    import customtkinter as ctk
except ImportError:
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror("Erro", "A biblioteca 'customtkinter' não está instalada.\nInstale via CMD: pip install customtkinter")
    sys.exit(1)

# ---------- Bibliotecas pesadas: só são carregadas quando a função que as usa é acionada ----------
# (pandas, PyMuPDF, lxml, Pillow, pypdf e openpyxl levavam vários segundos para importar na abertura.)
class _ImportTardio:
    def __init__(self, modulo, pacote_pip):
        self._modulo = modulo
        self._pip = pacote_pip
        self._obj = None

    def __getattr__(self, nome):
        if self._obj is None:
            try:
                self._obj = importlib.import_module(self._modulo)
            except ImportError:
                if getattr(sys, "frozen", False):  # rodando como .exe instalado
                    messagebox.showerror("Erro", f"O recurso '{self._pip}' não foi incluído nesta versão do app.\nBaixe a versão mais recente do instalador ou avise o suporte.")
                else:
                    messagebox.showerror("Erro", f"A biblioteca '{self._pip}' não está instalada.\nInstale via CMD: pip install {self._pip}")
                raise
        return getattr(self._obj, nome)

pd = _ImportTardio("pandas", "pandas")                 # conversor de XML/CSV para Excel e Leitor de NF-e
fitz = _ImportTardio("pymupdf", "PyMuPDF")             # PDF -> imagem (módulo "pymupdf" = antigo "fitz")
etree = _ImportTardio("lxml.etree", "lxml")            # Leitor de NF-e
Image = _ImportTardio("PIL.Image", "Pillow")           # conversões JPG/PNG <-> PDF e PNG <-> JPG
_pypdf = _ImportTardio("pypdf", "pypdf")               # unir/separar PDFs
_openpyxl_styles = _ImportTardio("openpyxl.styles", "openpyxl")
_ImageOps = _ImportTardio("PIL.ImageOps", "Pillow")        # corrige a rotação das fotos (EXIF)
_qrcode = _ImportTardio("qrcode", "qrcode[pil]")           # Gerador de QR Code (única biblioteca nova)  # negrito no cabeçalho do Excel

def _declarar_dependencias_para_o_build():
    # NUNCA é chamada. Existe só para o PyInstaller (AutoPyToExe) "enxergar" as bibliotecas que o app
    # carrega por importlib (texto) e colocá-las dentro do .exe. Sem isto elas ficam de fora do instalador.
    import pandas, pymupdf, pypdf, openpyxl, openpyxl.styles, qrcode, qrcode.image.pil  # noqa: F401
    import lxml.etree, lxml._elementpath  # noqa: F401
    import PIL.Image, PIL.ImageOps  # noqa: F401

def PdfReader(*args, **kwargs):
    return _pypdf.PdfReader(*args, **kwargs)

def PdfWriter(*args, **kwargs):
    return _pypdf.PdfWriter(*args, **kwargs)

def Font(*args, **kwargs):
    return _openpyxl_styles.Font(*args, **kwargs)

# Namespace padrão de todo XML de NF-e emitido pela Sefaz/Receita.
NFE_NAMESPACE = {"nfe": "http://www.portalfiscal.inf.br/nfe"}


# ================= CONFIGURAÇÕES E DADOS =================
def obter_caminho_recurso(nome_arquivo):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, nome_arquivo)

# ---------- Paleta (claro, escuro) e fontes "vivas" ----------
# Cada cor é um par (claro, escuro): o CustomTkinter troca sozinho entre os dois quando o tema muda.
# O valor entre aspas em _C("#...") é a cor original do tema escuro.
_PALETA = {
    "#0F0F0F": ("#E3E7ED", "#0F0F0F"),  # fundo do app
    "#0A0A0A": ("#CBD2DC", "#0A0A0A"),
    "#121212": ("#EEF1F5", "#121212"),  # menu lateral
    "#1A1A1A": ("#F8F9FB", "#1A1A1A"),  # cartões
    "#262626": ("#D2D9E2", "#262626"),  # painéis e botões
    "#2D2D2D": ("#BAC3D0", "#2D2D2D"),  # hover e bordas
    "#333333": ("#8590A0", "#333333"),
    "#444444": ("#6B7280", "#444444"),
    "#555555": ("#4B5563", "#555555"),
    "#808080": ("#5B6472", "#808080"),  # textos secundários
    "#D1D1D1": ("#2B2F36", "#D1D1D1"),
    "#E5E5E5": ("#333333", "#E5E5E5"),
    "#FFFFFF": ("#111111", "#FFFFFF"),  # texto principal
    "#000000": ("#FFFFFF", "#000000"),  # texto sobre botões claros/verdes
    "#FF4444": ("#D32F2F", "#FF4444"),
    "#AA0000": ("#B71C1C", "#AA0000"),
    "#2E8BFF": ("#1A6FE0", "#2E8BFF"),
    "#1A66CC": ("#0F55B8", "#1A66CC"),
    "#00FF66": ("#00A844", "#00FF66"),
    "#00CC52": ("#008A38", "#00CC52"),
    "#FFB300": ("#B26A00", "#FFB300"),
}

def _C(cor_escura):
    return _PALETA.get(cor_escura.upper(), cor_escura)

ESCALA_FONTE = 1.0
_FONTES_CACHE = {}

def _f(familia, tamanho, *estilos):
    # Devolve uma CTkFont compartilhada. Ao mudar o tamanho da fonte nas Configurações,
    # todas elas são reconfiguradas e o app inteiro se atualiza sem reiniciar.
    chave = (familia, tamanho, estilos)
    item = _FONTES_CACHE.get(chave)
    if item is None:
        fonte = ctk.CTkFont(family=familia, size=max(7, round(tamanho * ESCALA_FONTE)),
                            weight="bold" if "bold" in estilos else "normal",
                            slant="italic" if "italic" in estilos else "roman",
                            underline="underline" in estilos)
        item = _FONTES_CACHE[chave] = (fonte, tamanho)
    return item[0]

def _aplicar_escala_fontes(escala):
    global ESCALA_FONTE
    ESCALA_FONTE = escala
    for fonte, base in _FONTES_CACHE.values():
        fonte.configure(size=max(7, round(base * escala)))

COLOR_BG = _C("#0F0F0F")
COLOR_CARD = _C("#1A1A1A")
COLOR_ACCENT = _C("#FFFFFF")
COLOR_HOVER_WHITE = _C("#E5E5E5") 
COLOR_HOVER = _C("#2D2D2D")
COLOR_SUBTITLE = _C("#808080")
COLOR_DANGER = _C("#FF4444")
COLOR_VITA_BLUE = _C("#2E8BFF")
COLOR_OVERLAY_GRAY = _C("#0A0A0A")
COLOR_SUCCESS_HOVER = _C("#00CC52")

# Fonte de ícones usada no checkbox da lista de afazeres das Anotações.
# Precisa estar instalada na máquina (o instalador do app cuida disso).
FONTE_ICONES = "Font Awesome 6 Free Solid"
CHECKBOX_VAZIO = "\uf0c8"    # ícone "square" (preenchido, sem check) da Font Awesome 6 Free Solid
CHECKBOX_MARCADO = "\uf14a"  # ícone "square-check" da Font Awesome 6 Free Solid
SEPARADOR_CHECKBOX = "  | "  # fica entre a caixinha e o texto da tarefa
ICONE_OLHO = "\uf06e"          # "eye" (Font Awesome 6 Free Solid): mostrar a senha
ICONE_OLHO_RISCADO = "\uf070"  # "eye-slash": ocultar a senha
ICONE_IMPRIMIR = "\uf02f"      # "print"

# ---------- Filtros da Renomeação de PDFs (ignoram maiúsculas/minúsculas e acentos) ----------
def _normalizar_nome_arquivo(texto):
    decomposto = unicodedata.normalize("NFD", texto)
    return "".join(c for c in decomposto if unicodedata.category(c) != "Mn").lower().strip()

def _montar_padrao_nome(nome_regex):
    # aceita: [000-]NomeDoDocumento[-092026]  (prefixo numérico e sufixo mês/ano são opcionais)
    return re.compile(rf"^(?:(\d+)\s*-\s*)?(?:{nome_regex})(?:\s*[-_]\s*\d{{6}})?$")

PADRAO_RECIBO_PAGAMENTO = _montar_padrao_nome(r"recibo[\s_]*de[\s_]*pagamento")
PADRAO_EXTRATO_MENSAL = _montar_padrao_nome(r"extrato[\s_]*mensal")
PADRAO_RELATORIO_LIQUIDOS = _montar_padrao_nome(r"(?:relatorio|relacao)[\s_]*de[\s_]*liquidos")
PADRAO_DCTFWEB = re.compile(r"^(?:(\d+)\s*-\s*)?recibo_\d+_(\d{2})(\d{4})_\d+_\d+$")  # grupos: empresa (opcional), mês, ano

PASTA_APPDATA = os.path.join(os.environ.get('APPDATA', os.path.expanduser('~')), 'CentralVitaApp')
os.makedirs(PASTA_APPDATA, exist_ok=True)
ARQUIVO_NOTAS = os.path.join(PASTA_APPDATA, 'anotacoes.json')
ARQUIVO_SENHAS = os.path.join(PASTA_APPDATA, 'senhas.json')
ARQUIVO_PRAZOS = os.path.join(PASTA_APPDATA, 'prazos.json')
ARQUIVO_CONFIG = os.path.join(PASTA_APPDATA, 'config.json')
ARQUIVO_MESTRA = os.path.join(PASTA_APPDATA, 'senha_mestra.json')
ARQUIVO_ALARMES = os.path.join(PASTA_APPDATA, 'alarmes.json')
ARQUIVO_PASTAS = os.path.join(PASTA_APPDATA, 'pastas.json')

# ---------- Ícone do app embutido no código (não depende de nenhuma pasta nem do instalador) ----------
ICONE_APP_B64 = """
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
zRebbbPItYYMovqf6mnQoEEJ7zFlyhSKRqKOD6EbpMViRES0efNmCoVCKTmEnLdHH32UiMhq93Xb7BMRffTRR+2a7vnz5wtpDVfa
11577bItVJLS6SagDMCZ7iCAWABLlixxCstwO3UffvghKYpCoVDIdpZE07lmzZo4P8JMaxgG3X///Z0uaCZMeXk5nTp1yjbbokPa
fLGZRo4cSQBc+eLvgwcPpoaGBietbtjvdvz4cerXr193mP9gEIAL+/Sp02QYZi3RDd3x7jWNKisr7cKOJ8+vhv6KLly4QLqhuwqb
iOjAtwfommuu6VRh83WvV7/uEEvX7bwREVUtrvLkhwkAgFatWuUitGmZzDz9/vePdJqUWUsAsSAe//fH3YUmFPju3bupqKjIY845
7UsvveS2AoKz9Z8LF3qUlUj4mtGjR1NLS4vj+HH3zyCqra2lsrIyD6ninUZN0+y0/B7bt2+nq6++Oq1xisATgAuyZ2Eh7fpml0mC
qNNucm1+6smnPDWHC7K0tJRqa2tdbS4Tqb6+nm666aYOrQCfz8vLo5qaGqH2u/MxZ84cTz447VUFV9GXX37pSsskikQiXRKpDDwB
xAKprKykaDRq9ukFx8kwDKqrq6P+5eUeRfL3Of86xySA0P+OaWbNe/vttz1Kixc+N2vWLItIOumsfKsGb9myhXr06JHQEj388MNO
HtiKRc2077//fod5yFkCcMEoikLr169PaM5fr672FCIToqCggL744gt37dPM3kE4HKY777zTRTa/Z5eUlNDhvx32OKS6plNrayuN
GzfOcw9OW1ZWRrW1ta5oIfcezp0715Xx/uwhAAAaNmwYNV1ocrqFghltaWmh0aNHe5TA3ysqKigcDrvaXybPZ5995lt7xWc///zz
CU3/m2++6atA/r148WIPcTkw9dxzz2VC+cEigFhAf/zjaz6FaZrSTZv8+/ec9t13303YpfRrv/n7kCFD6HzjeVc8gj/r6n6gAQMG
JGx+RowYYccy7HiERZxDhw5R7969u6vbF3wC+JpTw+kS6rpOM2bM8FUkD9zU/1Rvd710w0xHhkHHjh2j0tJSlzI43dq1a03SRWO2
D+E4oE96ngfAJuCGDRtcaUXr9cADD/imlQRohwQAaO7cuS6vXjTn+/fvp169eiXsiv3hD//l7VJaztgrr7xiP4evnzJlCsViMd+u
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
"""

def _gravar_icone_embutido():
    # Grava o ícone embutido na pasta de dados do app e devolve o caminho (o Tk precisa de um arquivo .ico).
    import base64
    caminho = os.path.join(PASTA_APPDATA, "icone_app.ico")
    try:
        dados = base64.b64decode("".join(ICONE_APP_B64.split()))
        if not os.path.exists(caminho) or os.path.getsize(caminho) != len(dados):
            with open(caminho, "wb") as f:
                f.write(dados)
        return caminho
    except Exception:
        return None

# ---------- Versão do app e atualizações ----------
# A cada lançamento: aumente VERSAO_APP aqui, gere o instalador novo e atualize o versao.json no GitHub.
VERSAO_APP = "1.6"
URL_VERSAO = "https://raw.githubusercontent.com/Fabitoz/Central-Vita-PraticaOn/main/versao.json"
URL_REPOSITORIO = "https://github.com/Fabitoz/Central-Vita-PraticaOn"

# ---------- Configurações do usuário (tema, tamanho da fonte, verificação de atualizações) ----------
ESCALAS_FONTE = {"Pequena": 0.9, "Normal": 1.0, "Grande": 1.15, "Muito grande": 1.3}
CONFIG_PADRAO = {"tema": "dark", "fonte": "Normal", "verificar_atualizacoes": True, "desligamento_alvo": 0.0, "desligamento_agendado_em": 0.0, "iniciar_com_windows": False, "inicio_windows_configurado": False, "fonte_cnpj": "invertexto", "token_invertexto": "", "senhas_bloqueio_modo": "tempo", "senhas_bloqueio_minutos": 10, "atalho_legado_limpo": False}

def _carregar_config():
    cfg = dict(CONFIG_PADRAO)
    try:
        with open(ARQUIVO_CONFIG, "r", encoding="utf-8") as f:
            salvo = json.load(f)
        if isinstance(salvo, dict):
            cfg.update({k: v for k, v in salvo.items() if k in CONFIG_PADRAO})
    except Exception:
        pass
    if cfg["tema"] not in ("dark", "light"):
        cfg["tema"] = "dark"
    if cfg["fonte"] not in ESCALAS_FONTE:
        cfg["fonte"] = "Normal"
    cfg["verificar_atualizacoes"] = bool(cfg["verificar_atualizacoes"])
    cfg["iniciar_com_windows"] = bool(cfg["iniciar_com_windows"])
    cfg["inicio_windows_configurado"] = bool(cfg["inicio_windows_configurado"])
    cfg["atalho_legado_limpo"] = bool(cfg["atalho_legado_limpo"])
    if cfg["fonte_cnpj"] not in ("invertexto", "brasilapi"):
        cfg["fonte_cnpj"] = "invertexto"
    cfg["token_invertexto"] = str(cfg["token_invertexto"] or "")
    if cfg["senhas_bloqueio_modo"] not in ("tempo", "sair", "ambos"):
        cfg["senhas_bloqueio_modo"] = "tempo"
    try:
        cfg["senhas_bloqueio_minutos"] = int(cfg["senhas_bloqueio_minutos"])
    except (TypeError, ValueError):
        cfg["senhas_bloqueio_minutos"] = 10
    if cfg["senhas_bloqueio_minutos"] not in (1, 2, 5, 10, 15, 30, 60):
        cfg["senhas_bloqueio_minutos"] = 10
    for chave in ("desligamento_alvo", "desligamento_agendado_em"):
        try:
            cfg[chave] = float(cfg[chave] or 0)
        except (TypeError, ValueError):
            cfg[chave] = 0.0
    return cfg

def _salvar_config():
    try:
        with open(ARQUIVO_CONFIG, "w", encoding="utf-8") as f:
            json.dump(CONFIG, f, ensure_ascii=False, indent=2)
    except Exception:
        pass

CONFIG = _carregar_config()
ESCALA_FONTE = ESCALAS_FONTE[CONFIG["fonte"]]

# ---------- Proteção das senhas (Windows DPAPI: só o mesmo usuário do Windows consegue ler) ----------
def _dpapi(dados, proteger):
    import ctypes
    from ctypes import wintypes

    class BLOB(ctypes.Structure):
        _fields_ = [("cbData", wintypes.DWORD), ("pbData", ctypes.POINTER(ctypes.c_char))]

    buf = ctypes.create_string_buffer(dados, len(dados))
    entrada = BLOB(len(dados), ctypes.cast(buf, ctypes.POINTER(ctypes.c_char)))
    saida = BLOB()
    funcao = ctypes.windll.crypt32.CryptProtectData if proteger else ctypes.windll.crypt32.CryptUnprotectData
    if not funcao(ctypes.byref(entrada), None, None, None, None, 0, ctypes.byref(saida)):
        raise OSError("Falha na criptografia do Windows")
    try:
        return ctypes.string_at(saida.pbData, saida.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree.argtypes = [ctypes.c_void_p]
        ctypes.windll.kernel32.LocalFree(ctypes.cast(saida.pbData, ctypes.c_void_p))

# ---------- Senha mestra: AES-256-GCM, chave derivada por scrypt (biblioteca "cryptography") ----------
# Uma chave de dados aleatória (DEK) cifra as senhas. Ela fica guardada "embrulhada" três vezes: pela senha mestra,
# pelo código de recuperação e (opcional) pela palavra-chave. Qualquer um dos três abre a DEK; trocar a senha mestra só re-embrulha a DEK.
_DEK = None  # chave de dados, só na memória e só enquanto o Gerenciador de Senhas estiver destrancado
_ALFABETO_CODIGO = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"  # sem I, O, 0 e 1 para não confundir

def _mestra_ler():
    try:
        with open(ARQUIVO_MESTRA, "r", encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) and d.get("wrap_senha") else None
    except Exception:
        return None

def _mestra_configurada():
    return _mestra_ler() is not None

def _mestra_gravar(d):
    tmp = ARQUIVO_MESTRA + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ARQUIVO_MESTRA)

def _kdf_scrypt(segredo, sal):
    from cryptography.hazmat.primitives.kdf.scrypt import Scrypt
    return Scrypt(salt=sal, length=32, n=2 ** 15, r=8, p=1).derive(segredo.encode("utf-8"))

def _norm_palavra(texto):
    import unicodedata
    return unicodedata.normalize("NFKC", (texto or "").strip()).casefold()

def _norm_codigo(texto):
    return re.sub(r"[^A-Z0-9]", "", (texto or "").upper())

def _embrulhar(segredo, dek):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    sal, nonce = os.urandom(16), os.urandom(12)
    ct = AESGCM(_kdf_scrypt(segredo, sal)).encrypt(nonce, dek, b"cv-mestra")
    return {"sal": base64.b64encode(sal).decode(), "nonce": base64.b64encode(nonce).decode(), "ct": base64.b64encode(ct).decode()}

def _desembrulhar(segredo, w):
    # Devolve a DEK ou None se o segredo estiver errado.
    try:
        from cryptography.hazmat.primitives.ciphers.aead import AESGCM
        chave = _kdf_scrypt(segredo, base64.b64decode(w["sal"]))
        return AESGCM(chave).decrypt(base64.b64decode(w["nonce"]), base64.b64decode(w["ct"]), b"cv-mestra")
    except Exception:
        return None

def _gerar_codigo_recuperacao():
    import secrets
    bruto = "".join(secrets.choice(_ALFABETO_CODIGO) for _ in range(20))
    return "-".join(bruto[i:i + 4] for i in range(0, 20, 4))

def _mestra_criar(senha, palavra=""):
    global _DEK
    dek = os.urandom(32)
    codigo = _gerar_codigo_recuperacao()
    _mestra_gravar({"versao": 1, "wrap_senha": _embrulhar(senha, dek), "wrap_codigo": _embrulhar(_norm_codigo(codigo), dek),
                    "wrap_palavra": _embrulhar(_norm_palavra(palavra), dek) if _norm_palavra(palavra) else None})
    _DEK = dek
    return codigo

def _mestra_destrancar(senha):
    global _DEK
    d = _mestra_ler()
    dek = _desembrulhar(senha, d["wrap_senha"]) if d else None
    if dek is None:
        return False
    _DEK = dek
    return True

def _mestra_recuperar(segredo):
    # Aceita o código de recuperação ou a palavra-chave. Devolve a DEK (sem destrancar) ou None.
    d = _mestra_ler()
    if not d:
        return None
    dek = _desembrulhar(_norm_codigo(segredo), d["wrap_codigo"]) if d.get("wrap_codigo") and _norm_codigo(segredo) else None
    if dek is None and d.get("wrap_palavra") and _norm_palavra(segredo):
        dek = _desembrulhar(_norm_palavra(segredo), d["wrap_palavra"])
    return dek

def _mestra_redefinir(dek, nova_senha):
    global _DEK
    d = _mestra_ler()
    d["wrap_senha"] = _embrulhar(nova_senha, dek)
    _mestra_gravar(d)
    _DEK = dek

def _mestra_novo_codigo():
    d = _mestra_ler()
    codigo = _gerar_codigo_recuperacao()
    d["wrap_codigo"] = _embrulhar(_norm_codigo(codigo), _DEK)
    _mestra_gravar(d)
    return codigo

def _mestra_definir_palavra(palavra):
    d = _mestra_ler()
    d["wrap_palavra"] = _embrulhar(_norm_palavra(palavra), _DEK) if _norm_palavra(palavra) else None
    _mestra_gravar(d)

def _mestra_remover():
    global _DEK
    try:
        os.remove(ARQUIVO_MESTRA)
    except FileNotFoundError:
        pass
    _DEK = None

def _limpar_dek():
    global _DEK
    _DEK = None

def _cifrar_mestra(texto):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    nonce = os.urandom(12)
    return "mk1:" + base64.b64encode(nonce + AESGCM(_DEK).encrypt(nonce, texto.encode("utf-8"), b"cv-senha")).decode("ascii")

def _decifrar_mestra(valor):
    from cryptography.hazmat.primitives.ciphers.aead import AESGCM
    bruto = base64.b64decode(valor[4:])
    return AESGCM(_DEK).decrypt(bruto[:12], bruto[12:], b"cv-senha").decode("utf-8")

def _proteger_senha(texto):
    if not texto:
        return ""
    if _DEK is not None:
        return _cifrar_mestra(texto)
    if _mestra_configurada():
        raise RuntimeError("Gerenciador de Senhas bloqueado")
    bruto = texto.encode("utf-8")
    try:
        return "dpapi:" + base64.b64encode(_dpapi(bruto, True)).decode("ascii")
    except Exception:
        return "b64:" + base64.b64encode(bruto).decode("ascii")  # plano B (sem criptografia real)

def _revelar_senha(valor):
    if not valor:
        return ""
    try:
        if valor.startswith("mk1:"):
            return _decifrar_mestra(valor) if _DEK is not None else ""
        if valor.startswith("dpapi:"):
            return _dpapi(base64.b64decode(valor[6:]), False).decode("utf-8")
        if valor.startswith("b64:"):
            return base64.b64decode(valor[4:]).decode("utf-8")
    except Exception:
        return ""
    return valor


def _transformar_segredos(dados, fn):
    # Aplica fn (ex.: revelar ou proteger) à senha principal e às senhas dos itens extras de um bloco.
    copia = dict(dados)
    copia["senha"] = fn(dados.get("senha", ""))
    if "itens_extras" in dados:
        novos = []
        for it in (dados.get("itens_extras") or []):
            it = dict(it)
            if "senha" in it:
                it["senha"] = fn(it.get("senha", ""))
            novos.append(it)
        copia["itens_extras"] = novos
    return copia


# ---------- Helpers de números, tamanhos e nomes de arquivo (usados nas novas abas) ----------
def _parse_num_br(texto):
    # aceita "1.234,56", "1234,56", "1234.56", "15%" e "R$ 10"
    t = texto.strip().replace("R$", "").replace("%", "").replace(" ", "")
    if not t:
        raise ValueError("vazio")
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif t.count(".") > 1:
        t = t.replace(".", "")
    valor = float(t)
    if not math.isfinite(valor):
        raise ValueError("número inválido")
    return valor

def _fmt_br(valor, casas_max=4):
    s = f"{valor:,.{casas_max}f}"
    inteiro, dec = s.split(".")
    dec = dec.rstrip("0").ljust(2, "0")
    return inteiro.replace(",", ".") + "," + dec

def _fmt_tamanho(n):
    n = float(n)
    for unidade in ("B", "KB", "MB"):
        if n < 1024:
            return f"{int(n)} {unidade}" if unidade == "B" else f"{_fmt_br(n, 2)} {unidade}"
        n /= 1024
    return f"{_fmt_br(n, 2)} GB"

def _nome_arquivo_seguro(nome, padrao):
    limpo = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "", nome).strip().strip(".")
    return limpo or padrao

# ---------- Helpers fiscais, de datas e de XML (abas de CNPJ, chave, NFS-e/CT-e, prazos e páginas de PDF) ----------
def _limpar_cnpj(texto):
    return re.sub(r"[^0-9A-Za-z]", "", texto).upper()

def _dv_cnpj(base):
    # Vale para CNPJ numérico e para o novo CNPJ alfanumérico (valor do caractere = código ASCII - 48).
    pesos1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    pesos2 = [6] + pesos1
    def calc(seq, pesos):
        resto = sum((ord(c) - 48) * p for c, p in zip(seq, pesos)) % 11
        return "0" if resto < 2 else str(11 - resto)
    d1 = calc(base, pesos1)
    d2 = calc(base + d1, pesos2)
    return d1 + d2

def _cnpj_valido(cnpj):
    return bool(re.fullmatch(r"[0-9A-Z]{12}\d{2}", cnpj)) and len(set(cnpj)) > 1 and _dv_cnpj(cnpj[:12]) == cnpj[12:]

def _fmt_cnpj(c):
    return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"

# ---------- Nomes das abas novas ----------
ABA_CEP = "📮 Consulta de CEP"
ABA_CNPJ_LOTE = "📋 Conferência de CNPJ em Lote"
ABA_EXTENSO = "🔢 Número para Extenso"
ABA_IMG_OTIM = "📐 Redimensionar Imagens"
ABA_CONFIG = "🔧 Configurações"
ABA_DESTDA = "📒 Planilha do DeSTDA (BETA)"

# ---------- Internet: CEP (ViaCEP, com BrasilAPI de reserva) e CNPJ (BrasilAPI + endereço completado pelo CEP) ----------
class _CepNaoEncontrado(Exception):
    pass

def _http_json(url, timeout=15):
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "CentralVita/1.0", "Accept": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))

def _sem_acento_maiusculo(texto):
    decomposto = unicodedata.normalize("NFD", texto or "")
    return "".join(c for c in decomposto if unicodedata.category(c) != "Mn").upper().strip()

def _consultar_cep(cep):
    # Roda fora da thread da interface. Tenta o ViaCEP; se ele estiver fora do ar ou não achar o CEP, tenta a BrasilAPI.
    import urllib.error
    nao_achou = False
    try:
        d = _http_json(f"https://viacep.com.br/ws/{cep}/json/")
        if isinstance(d, dict) and not d.get("erro"):
            return {"cep": d.get("cep") or cep, "logradouro": d.get("logradouro") or "", "complemento": d.get("complemento") or "",
                    "bairro": d.get("bairro") or "", "cidade": d.get("localidade") or "", "uf": d.get("uf") or "",
                    "estado": d.get("estado") or "", "ibge": d.get("ibge") or "", "ddd": d.get("ddd") or "", "fonte": "ViaCEP"}
        nao_achou = True
    except Exception:
        pass
    try:
        d = _http_json(f"https://brasilapi.com.br/api/cep/v2/{cep}")
        return {"cep": d.get("cep") or cep, "logradouro": d.get("street") or "", "complemento": "",
                "bairro": d.get("neighborhood") or "", "cidade": d.get("city") or "", "uf": d.get("state") or "",
                "estado": "", "ibge": "", "ddd": "", "fonte": "BrasilAPI"}
    except urllib.error.HTTPError as e:
        if e.code in (400, 404):
            raise _CepNaoEncontrado()
        raise
    except Exception:
        if nao_achou:
            raise _CepNaoEncontrado()
        raise

def _completar_endereco_cep(d):
    # Se a BrasilAPI (CNPJ) veio sem logradouro, bairro, município ou UF, completa pelo CEP (ViaCEP).
    # O número NÃO existe no CEP: se faltar no CNPJ, o endereço continua sendo tratado como incompleto.
    cep = re.sub(r"\D", "", str(d.get("cep") or ""))
    campos = [("logradouro", "logradouro", "Logradouro"), ("bairro", "bairro", "Bairro"), ("municipio", "cidade", "Município"), ("uf", "uf", "UF")]
    if len(cep) != 8 or all(str(d.get(k) or "").strip() for k, _, _ in campos):
        return
    try:
        r = _consultar_cep(cep)
    except Exception:
        return
    completados = []
    for chave_cnpj, chave_cep, rotulo in campos:
        if not str(d.get(chave_cnpj) or "").strip() and r.get(chave_cep):
            valor = _sem_acento_maiusculo(r[chave_cep])
            if chave_cnpj == "logradouro":
                # o logradouro do CEP já traz o tipo ("Rua X"), então o tipo da BrasilAPI deixa de ser usado
                partes = valor.split(" ", 1)
                valor = partes[0].capitalize() + (" " + partes[1] if len(partes) > 1 else "")
                d["_logradouro_com_tipo"] = True
            d[chave_cnpj] = valor
            completados.append(rotulo)
    if completados:
        d["_completado_cep"] = (completados, r.get("fonte") or "ViaCEP")

def _consultar_cnpj_api(cnpj):
    d = _http_json(f"https://brasilapi.com.br/api/cnpj/v1/{cnpj}")
    _completar_endereco_cep(d)
    return d

# ---------- Número por extenso ----------
_UNID_EXT = ["zero", "um", "dois", "três", "quatro", "cinco", "seis", "sete", "oito", "nove", "dez", "onze", "doze", "treze",
             "quatorze", "quinze", "dezesseis", "dezessete", "dezoito", "dezenove"]
_DEZ_EXT = ["", "", "vinte", "trinta", "quarenta", "cinquenta", "sessenta", "setenta", "oitenta", "noventa"]
_CENT_EXT = ["", "cento", "duzentos", "trezentos", "quatrocentos", "quinhentos", "seiscentos", "setecentos", "oitocentos", "novecentos"]
_ESCALAS_EXTENSO = {2: ("milhão", "milhões"), 3: ("bilhão", "bilhões"), 4: ("trilhão", "trilhões")}

def _extenso_ate_999(n):
    if n == 100:
        return "cem"
    partes = []
    c, resto = divmod(n, 100)
    if c:
        partes.append(_CENT_EXT[c])
    if resto:
        if resto < 20:
            partes.append(_UNID_EXT[resto])
        else:
            d, u = divmod(resto, 10)
            partes.append(_DEZ_EXT[d] + (" e " + _UNID_EXT[u] if u else ""))
    return " e ".join(partes)

def _extenso_inteiro(n):
    if n == 0:
        return "zero"
    grupos = []
    while n:
        n, g = divmod(n, 1000)
        grupos.append(g)
    partes = []
    for i in range(len(grupos) - 1, -1, -1):
        g = grupos[i]
        if g == 0:
            continue
        if i == 0:
            txt = _extenso_ate_999(g)
        elif i == 1:
            txt = "mil" if g == 1 else f"{_extenso_ate_999(g)} mil"
        else:
            sing, plur = _ESCALAS_EXTENSO[i]
            txt = f"{_extenso_ate_999(g)} {sing if g == 1 else plur}"
        partes.append((g, txt))
    resultado = partes[0][1]
    for k in range(1, len(partes)):
        g, txt = partes[k]
        ultimo = k == len(partes) - 1
        resultado += (" e " if ultimo and (g < 100 or g % 100 == 0) else " ") + txt
    return resultado

def _ler_numero_br(texto):
    from decimal import Decimal
    t = texto.upper().replace("R$", "").replace(" ", "").strip()
    negativo = t.startswith("-")
    t = t.lstrip("-+")
    if not t:
        raise ValueError("Digite um número.")
    if "," in t and "." in t and t.rfind(".") > t.rfind(","):
        raise ValueError("Formato ambíguo. Use ponto no milhar e vírgula nos centavos (ex.: 1.234,56).")
    if "," in t:
        t = t.replace(".", "").replace(",", ".")
    elif "." in t and re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        t = t.replace(".", "")
    if not re.fullmatch(r"\d+(\.\d+)?", t):
        raise ValueError("Número inválido. Use só dígitos, ponto e vírgula (ex.: 1.234,56).")
    if len(t.split(".")[0].lstrip("0") or "0") > 15:
        raise ValueError("Número grande demais (máximo: 999 trilhões).")
    return negativo, Decimal(t)

def _numero_por_extenso(texto, moeda=True):
    # Devolve (texto por extenso, valor formatado).
    from decimal import Decimal, ROUND_HALF_UP
    negativo, d = _ler_numero_br(texto)
    if moeda:
        valor = d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
        reais = int(valor)
        centavos = int((valor - reais) * 100)
        partes = []
        if reais > 0 or centavos == 0:
            unidade = "real" if reais in (0, 1) else ("de reais" if reais > 0 and reais % 10**6 == 0 else "reais")
            partes.append(f"{_extenso_inteiro(reais)} {unidade}")
        if centavos > 0:
            partes.append(f"{_extenso_inteiro(centavos)} {'centavo' if centavos == 1 else 'centavos'}")
        extenso = " e ".join(partes)
        valor_fmt = "R$ " + f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        if negativo and valor > 0:
            extenso, valor_fmt = "menos " + extenso, "-" + valor_fmt
        return extenso, valor_fmt
    texto_num = format(d, "f")
    parte_int, _, frac = texto_num.partition(".")
    frac = frac.rstrip("0")[:15]
    extenso = _extenso_inteiro(int(parte_int))
    valor_fmt = f"{int(parte_int):,}".replace(",", ".")
    if frac:
        extenso += " vírgula " + "zero " * (len(frac) - len(frac.lstrip("0"))) + _extenso_inteiro(int(frac))
        valor_fmt += "," + frac
    if negativo and d > 0:
        extenso, valor_fmt = "menos " + extenso, "-" + valor_fmt
    return extenso, valor_fmt

# ---------- Redimensionar/comprimir imagens ----------
def _fmt_tamanho(b):
    if b < 1024 * 1024:
        return f"{b / 1024:.0f} KB"
    return f"{b / (1024 * 1024):.2f} MB".replace(".", ",")

def _codificar_imagem(img, formato, qualidade):
    import io
    buf = io.BytesIO()
    if formato == "JPEG":
        img.save(buf, "JPEG", quality=qualidade, optimize=True)
    else:
        img.save(buf, "PNG", optimize=True)
    return buf.getvalue()

def _otimizar_imagem(img, formato, qualidade, alvo_kb):
    # Com tamanho-alvo: baixa a qualidade (só JPG, até 45) e depois reduz as dimensões em 10% por vez.
    dados = _codificar_imagem(img, formato, qualidade)
    if not alvo_kb:
        return dados
    alvo = alvo_kb * 1024
    q, atual = qualidade, img
    for _ in range(40):
        if len(dados) <= alvo:
            break
        if formato == "JPEG" and q > 45:
            q = max(45, q - 10)
        else:
            larg, alt = atual.size
            if min(larg, alt) <= 100:
                break
            atual = atual.resize((max(1, int(larg * 0.9)), max(1, int(alt * 0.9))), getattr(Image, "Resampling", Image).LANCZOS)
        dados = _codificar_imagem(atual, formato, q)
    return dados

def _processar_imagem_otimizada(caminho, pasta_saida, max_larg, max_alt, qualidade, alvo_kb, modo):
    tam_antes = os.path.getsize(caminho)
    img = _ImageOps.exif_transpose(Image.open(caminho))  # respeita a rotação das fotos de celular
    if modo == "jpg":
        formato = "JPEG"
    elif modo == "png":
        formato = "PNG"
    else:
        formato = "PNG" if os.path.splitext(caminho)[1].lower() == ".png" else "JPEG"
    if max_larg or max_alt:
        img.thumbnail((max_larg or 10**6, max_alt or 10**6), getattr(Image, "Resampling", Image).LANCZOS)  # só reduz, mantém a proporção
    if formato == "JPEG" and img.mode != "RGB":
        if img.mode in ("RGBA", "LA", "P"):
            rgba = img.convert("RGBA")
            fundo = Image.new("RGB", rgba.size, (255, 255, 255))
            fundo.paste(rgba, mask=rgba.split()[-1])
            img = fundo
        else:
            img = img.convert("RGB")
    elif formato == "PNG" and img.mode not in ("RGB", "RGBA", "L", "LA", "P"):
        img = img.convert("RGBA")
    dados = _otimizar_imagem(img, formato, qualidade, alvo_kb)
    nome = os.path.splitext(os.path.basename(caminho))[0]
    ext = ".jpg" if formato == "JPEG" else ".png"
    saida = os.path.join(pasta_saida, f"{nome}_reduzida{ext}")
    n = 2
    while os.path.exists(saida):
        saida = os.path.join(pasta_saida, f"{nome}_reduzida_{n}{ext}")
        n += 1
    with open(saida, "wb") as f:
        f.write(dados)
    return saida, tam_antes, len(dados)

# ---------- Verificador de atualizações ----------
def _versao_tupla(texto):
    partes = [int(p) for p in re.findall(r"\d+", str(texto))][:4]
    return tuple(partes + [0] * (4 - len(partes)))

def _buscar_versao_remota():
    d = _http_json(URL_VERSAO, timeout=10)
    if not isinstance(d, dict) or not str(d.get("versao") or "").strip():
        raise ValueError("arquivo de versão inválido")
    return {"versao": str(d["versao"]).strip(),
            "link": str(d.get("link") or (URL_REPOSITORIO + "/releases/latest")).strip(),
            "novidades": str(d.get("novidades") or "").strip(),
            "instalador": str(d.get("instalador") or "").strip(),   # link direto do .msi (opcional)
            "sha256": str(d.get("sha256") or "").strip()}           # código de verificação do .msi (opcional)

def _baixar_instalador(url, destino, sha256_esperado, estado):
    # Roda numa thread: NÃO mexe na interface, só atualiza o dicionário "estado".
    import hashlib, urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "CentralVita-Atualizador"})
    h = hashlib.sha256()
    with urllib.request.urlopen(req, timeout=30) as r, open(destino, "wb") as f:
        estado["total"] = int(r.headers.get("Content-Length") or 0)
        while True:
            if estado.get("cancelar"):
                raise RuntimeError("cancelado")
            bloco = r.read(65536)
            if not bloco:
                break
            f.write(bloco)
            h.update(bloco)
            estado["baixado"] += len(bloco)
    if sha256_esperado and h.hexdigest().lower() != sha256_esperado.strip().lower():
        raise ValueError("O arquivo baixado não confere com o código de verificação (SHA-256). Tente de novo.")

def _dv_chave(chave43):
    soma, peso = 0, 2
    for c in reversed(chave43):
        soma += (ord(c) - 48) * peso
        peso = 2 if peso == 9 else peso + 1
    resto = soma % 11
    return "0" if resto < 2 else str(11 - resto)

def _fmt_tel(tel):
    d = re.sub(r"\D", "", tel or "")
    if len(d) == 10: return f"({d[:2]}) {d[2:6]}-{d[6:]}"
    if len(d) == 11: return f"({d[:2]}) {d[2:7]}-{d[7:]}"
    return tel or ""

def _fmt_cnae(c):
    # 6201500 -> 6201-5/00 ; códigos curtos (ex.: 0 de "Dispensada") ganham zeros à esquerda -> 0000-0/00
    d = re.sub(r"\D", "", str(c if c is not None else ""))
    if not d:
        return ""
    d = d.zfill(7)
    return f"{d[:4]}-{d[4]}/{d[5:]}" if len(d) == 7 else d

# Códigos CNAE (7 dígitos, só números) que a Receita marca com "(Dispensada *)" e que a BrasilAPI não sinaliza.
# Se a API já mandar a palavra "Dispensada" na descrição, ela é mantida e padronizada; para os demais, é só incluir o código aqui.
CNAES_DISPENSADOS = set()

def _cnae_com_dispensa(codigo, descricao):
    cod = _fmt_cnae(codigo)
    desc = (descricao or "").strip()
    if re.search(r"\(?\s*dispensada\s*\*?\s*\)?\s*$", desc, re.IGNORECASE):
        desc = re.sub(r"\s*\(?\s*dispensada?\s*\*?\s*\)?\s*$", "", desc, flags=re.IGNORECASE).strip()
        desc = f"{desc} (Dispensada *)".strip()
    elif re.sub(r"\D", "", cod) in CNAES_DISPENSADOS:
        desc = f"{desc} (Dispensada *)".strip()
    return f"{cod} | {desc}".strip(" |")

def _pascoa(ano):
    a = ano % 19
    b, c = divmod(ano, 100)
    d, e = divmod(b, 4)
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i, k = divmod(c, 4)
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    mes, dia = divmod(h + l - 7 * m + 114, 31)
    return datetime(ano, mes, dia + 1).date()

def _feriados_br(ano, facultativos=True):
    # Feriados nacionais (+ Carnaval e Corpus Christi, dias sem expediente bancário). Estaduais/municipais não entram.
    fixos = {(1, 1): "Confraternização Universal", (4, 21): "Tiradentes", (5, 1): "Dia do Trabalho",
             (9, 7): "Independência do Brasil", (10, 12): "Nossa Senhora Aparecida", (11, 2): "Finados",
             (11, 15): "Proclamação da República", (11, 20): "Consciência Negra", (12, 25): "Natal"}
    dias = {datetime(ano, m, d).date(): nome for (m, d), nome in fixos.items()}
    pascoa = _pascoa(ano)
    dias[pascoa - timedelta(days=2)] = "Sexta-feira Santa"
    if facultativos:
        dias[pascoa - timedelta(days=48)] = "Carnaval (segunda-feira)"
        dias[pascoa - timedelta(days=47)] = "Carnaval (terça-feira)"
        dias[pascoa + timedelta(days=60)] = "Corpus Christi"
    return dias

def _parse_paginas(texto, total):
    # "1-3, 5, 8-" -> índices (base 0), na ordem digitada e sem repetir
    indices = []
    for parte in re.split(r"[;,]", texto):
        parte = parte.strip()
        if not parte:
            continue
        m = re.fullmatch(r"(\d+)\s*(?:-\s*(\d*))?", parte)
        if not m:
            raise ValueError(f"Trecho inválido: '{parte}'. Use o formato 1-3, 5, 8-10.")
        ini = int(m.group(1))
        if m.group(2) is None:
            fim = ini
        else:
            fim = int(m.group(2)) if m.group(2) else total
        if ini < 1 or fim < ini or fim > total:
            raise ValueError(f"'{parte}' está fora do intervalo do PDF (1 a {total}).")
        for p in range(ini - 1, fim):
            if p not in indices:
                indices.append(p)
    if not indices:
        raise ValueError("Informe as páginas (ex.: 1-3, 5, 8-10).")
    return indices

def _nome_local(e):
    return e.tag.rsplit("}", 1)[-1] if isinstance(e.tag, str) else ""

def _achar(contexto, *nomes):
    # Primeiro elemento descendente com um dos nomes (ignora namespace), respeitando a ordem dos nomes.
    if contexto is None:
        return None
    for nome in nomes:
        for e in contexto.iter():
            if _nome_local(e) == nome:
                return e
    return None

def _filho(contexto, *nomes):
    if contexto is None:
        return None
    for nome in nomes:
        for e in contexto:
            if _nome_local(e) == nome:
                return e
    return None

def _txt(e):
    return (e.text or "").strip() if e is not None else ""

def _texto_xml(contexto, *nomes):
    return _txt(_achar(contexto, *nomes))

def _texto_filho(contexto, *nomes):
    return _txt(_filho(contexto, *nomes))

def _moeda_xml(valor):
    if not valor:
        return ""
    try:
        return "R$ " + _fmt_br(float(valor), 2)
    except ValueError:
        return valor

def _data_xml_br(valor):
    if not valor:
        return ""
    try:
        dt = datetime.fromisoformat(valor)
    except ValueError:
        return valor
    return dt.strftime("%d/%m/%Y") if len(valor) <= 10 else dt.strftime("%d/%m/%Y %H:%M")

def _identificar_xml(raiz):
    nomes = {_nome_local(e) for e in raiz.iter()}
    if "infCte" in nomes: return "cte"
    if "infNFe" in nomes: return "nfe"
    if nomes & {"infNFSe", "InfNfse", "InfNFSe", "CompNfse"}: return "nfse"
    return None

def _resumo_cte(raiz):
    inf = _achar(raiz, "infCte")
    r = []
    def sec(titulo): r.append((f"== {titulo} ==", ""))
    def add(campo, valor): r.append((campo, valor or ""))

    ide, emit, rem, exped, receb, dest = (_filho(inf, n) for n in ("ide", "emit", "rem", "exped", "receb", "dest"))
    vprest, imp = _filho(inf, "vPrest"), _filho(inf, "imp")

    sec("CT-e")
    add("Chave de Acesso", (inf.get("Id") or "").replace("CTe", "", 1))
    add("Número", _texto_filho(ide, "nCT"))
    add("Série", _texto_filho(ide, "serie"))
    add("Data de Emissão", _data_xml_br(_texto_filho(ide, "dhEmi")))
    add("Tipo do CT-e", {"0": "Normal", "1": "Complemento de valores", "2": "Anulação", "3": "Substituto"}.get(_texto_filho(ide, "tpCTe"), _texto_filho(ide, "tpCTe")))
    add("Modal", {"01": "Rodoviário", "02": "Aéreo", "03": "Aquaviário", "04": "Ferroviário", "05": "Dutoviário", "06": "Multimodal"}.get(_texto_filho(ide, "modal"), _texto_filho(ide, "modal")))
    add("CFOP", _texto_filho(ide, "CFOP"))
    add("Natureza da Prestação", _texto_filho(ide, "natOp"))
    add("Início da Prestação", "/".join(x for x in (_texto_filho(ide, "xMunIni"), _texto_filho(ide, "UFIni")) if x))
    add("Fim da Prestação", "/".join(x for x in (_texto_filho(ide, "xMunFim"), _texto_filho(ide, "UFFim")) if x))
    prot = _achar(raiz, "infProt")
    if prot is not None:
        add("Protocolo de Autorização", _texto_filho(prot, "nProt"))
        add("Situação", " - ".join(x for x in (_texto_filho(prot, "cStat"), _texto_filho(prot, "xMotivo")) if x))

    sec("EMITENTE (TRANSPORTADOR)")
    add("Nome", _texto_filho(emit, "xNome")); add("CNPJ", _texto_filho(emit, "CNPJ")); add("Inscrição Estadual", _texto_filho(emit, "IE"))

    for titulo, parte in (("REMETENTE", rem), ("EXPEDIDOR", exped), ("RECEBEDOR", receb), ("DESTINATÁRIO", dest)):
        if parte is not None:
            sec(titulo)
            add("Nome", _texto_filho(parte, "xNome")); add("CNPJ/CPF", _texto_filho(parte, "CNPJ", "CPF"))

    toma3, toma4 = _filho(ide, "toma3"), _filho(ide, "toma4")
    papeis = {"0": "Remetente", "1": "Expedidor", "2": "Recebedor", "3": "Destinatário", "4": "Outros"}
    if toma3 is not None:
        cod = _texto_filho(toma3, "toma")
        parte = {"0": rem, "1": exped, "2": receb, "3": dest}.get(cod)
        sec("TOMADOR DO SERVIÇO")
        add("Papel", papeis.get(cod, cod)); add("Nome", _texto_filho(parte, "xNome")); add("CNPJ/CPF", _texto_filho(parte, "CNPJ", "CPF"))
    elif toma4 is not None:
        sec("TOMADOR DO SERVIÇO")
        add("Papel", "Outros"); add("Nome", _texto_filho(toma4, "xNome")); add("CNPJ/CPF", _texto_filho(toma4, "CNPJ", "CPF"))

    sec("VALORES")
    add("Valor Total da Prestação", _moeda_xml(_texto_filho(vprest, "vTPrest")))
    add("Valor a Receber", _moeda_xml(_texto_filho(vprest, "vRec")))
    comps = [f"{_texto_filho(c, 'xNome')}: {_moeda_xml(_texto_filho(c, 'vComp'))}" for c in (vprest if vprest is not None else []) if _nome_local(c) == "Comp"]
    if comps:
        add("Componentes", "\n".join(comps))
    add("Base de Cálculo do ICMS", _moeda_xml(_texto_xml(imp, "vBC")))
    add("Alíquota do ICMS (%)", _texto_xml(imp, "pICMS"))
    add("Valor do ICMS", _moeda_xml(_texto_xml(imp, "vICMS")))

    carga = _achar(inf, "infCarga")
    if carga is not None:
        sec("CARGA")
        add("Valor da Carga", _moeda_xml(_texto_filho(carga, "vCarga")))
        add("Produto Predominante", _texto_filho(carga, "proPred"))
        unidades = {"00": "m³", "01": "kg", "02": "ton", "03": "un", "04": "litros", "05": "MMBTU"}
        qtds = [f"{_texto_filho(q, 'tpMed') or 'Qtd.'}: {_texto_filho(q, 'qCarga')} {unidades.get(_texto_filho(q, 'cUnid'), '')}".strip() for q in carga if _nome_local(q) == "infQ"]
        if qtds:
            add("Quantidades", "\n".join(qtds))

    docs = _achar(inf, "infDoc")
    chaves = [_txt(c) for c in (docs.iter() if docs is not None else []) if _nome_local(c) == "chave" and _txt(c)]
    if chaves:
        sec(f"DOCUMENTOS TRANSPORTADOS ({len(chaves)})")
        for c in chaves[:30]:
            add("Chave", c)
        if len(chaves) > 30:
            add("...", f"(+{len(chaves) - 30} chaves; veja 'Ver Todos os Campos')")
    return r

def _resumo_nfse(raiz):
    inf = _achar(raiz, "infNFSe", "InfNfse", "InfNFSe")
    if inf is None:
        inf = raiz
    nacional = _nome_local(inf) == "infNFSe"
    r = []
    def sec(titulo): r.append((f"== {titulo} ==", ""))
    def add(campo, valor): r.append((campo, valor or ""))

    sec("NFS-e (PADRÃO NACIONAL)" if nacional else "NFS-e (PADRÃO ABRASF / MUNICIPAL)")
    add("Número", _texto_filho(inf, "nNFSe", "Numero", "NumeroNfse"))
    if nacional:
        add("Chave de Acesso", (inf.get("Id") or "").removeprefix("NFS"))
    add("Código de Verificação", _texto_filho(inf, "CodigoVerificacao"))
    add("Data de Emissão", _data_xml_br(_texto_xml(raiz, "DataEmissao", "dhEmi", "dhProc")))
    add("Competência", _data_xml_br(_texto_xml(raiz, "Competencia", "dCompet")))
    add("Natureza da Operação", _texto_xml(raiz, "NaturezaOperacao"))

    prest = _achar(raiz, "PrestadorServico", "Prestador", "emit")
    sec("PRESTADOR")
    add("Nome", _texto_xml(prest, "RazaoSocial", "xNome")); add("Nome Fantasia", _texto_xml(prest, "NomeFantasia", "xFant"))
    add("CNPJ", _texto_xml(prest, "Cnpj", "CNPJ")); add("Inscrição Municipal", _texto_xml(prest, "InscricaoMunicipal", "IM"))

    toma = _achar(raiz, "TomadorServico", "Tomador", "toma")
    sec("TOMADOR")
    add("Nome", _texto_xml(toma, "RazaoSocial", "xNome")); add("CNPJ/CPF", _texto_xml(toma, "Cnpj", "CNPJ", "Cpf", "CPF"))

    sec("SERVIÇO")
    add("Item da Lista / Cód. Tributação", _texto_xml(raiz, "ItemListaServico", "cTribNac"))
    add("CNAE", _texto_xml(raiz, "CodigoCnae", "CNAE"))
    add("Discriminação", _texto_xml(raiz, "Discriminacao", "xDescServ"))

    sec("VALORES")
    add("Valor dos Serviços", _moeda_xml(_texto_xml(raiz, "ValorServicos", "vServ")))
    add("Deduções", _moeda_xml(_texto_xml(raiz, "ValorDeducoes")))
    add("Base de Cálculo", _moeda_xml(_texto_xml(raiz, "BaseCalculo", "vBC")))
    add("Alíquota do ISS", _texto_xml(raiz, "Aliquota", "pAliqAplic", "pAliq"))
    add("Valor do ISS", _moeda_xml(_texto_xml(raiz, "ValorIss", "vISSQN")))
    retido = _texto_xml(raiz, "IssRetido")
    add("ISS Retido", {"1": "Sim", "2": "Não"}.get(retido, retido))
    add("Valor Líquido", _moeda_xml(_texto_xml(raiz, "ValorLiquidoNfse", "vLiq")))
    return r

def _todos_os_campos(raiz):
    campos = []
    def visitar(e, caminho):
        nome = _nome_local(e)
        if not nome or nome == "Signature" or len(campos) >= 3000:
            return
        atual = f"{caminho}/{nome}" if caminho else nome
        filhos = [f for f in e if isinstance(f.tag, str)]
        texto = (e.text or "").strip()
        if not filhos and texto:
            campos.append((atual, texto))
        for atributo, valor in e.attrib.items():
            campos.append((f"{atual}@{atributo.rsplit('}', 1)[-1]}", valor))
        for f in filhos:
            visitar(f, atual)
    visitar(raiz, "")
    return campos

# Tema escolhido nas Configurações (padrão: escuro). Não seguimos o tema do Windows para o app ficar sempre previsível.
ctk.set_appearance_mode(CONFIG["tema"])

# ================= FUNÇÕES AUXILIARES DA VERSÃO 1.5 =================
ABA_IP = "🌐 Meu IP"
ABA_ANO = "🌞 Ano em Andamento"
ABA_SALARIO = "💰 Valor do Salário Mínimo"
ABA_BOLETO = "🏦 Leitor de Boleto (BETA)"
ABA_PDF_SENHA = "🔒 Proteger e Remover Senha de PDF (BETA)"
ABA_CNAE_LOTE = "🔎 Consulta de CNAEs em Lote (BETA)"
ABA_OBJETO_SOCIAL = "🧹 Formatação de Objeto Social"

# ----- Ano em Andamento: estações do ano (hemisfério Sul, horário de Brasília) -----
# Algoritmo de Jean Meeus ("Astronomical Algorithms", cap. 27): instante dos equinócios e solstícios.
_TERMOS_ESTACAO = (
    (485, 324.96, 1934.136), (203, 337.23, 32964.467), (199, 342.08, 20.186), (182, 27.85, 445267.112),
    (156, 73.14, 45036.886), (136, 171.52, 22518.443), (77, 222.54, 65928.934), (74, 296.72, 3034.906),
    (70, 243.58, 9037.513), (58, 119.81, 33718.147), (52, 297.17, 150.678), (50, 21.02, 2281.226),
    (45, 247.54, 29929.562), (44, 325.15, 31555.956), (29, 60.93, 4443.417), (18, 155.12, 67555.328),
    (17, 288.79, 4562.452), (16, 198.04, 62894.029), (14, 199.76, 31436.921), (12, 95.39, 14577.848),
    (12, 287.11, 31931.756), (12, 320.81, 34777.259), (9, 227.73, 1222.114), (8, 15.45, 16859.074),
)
_COEF_ESTACAO = {
    "marco": (2451623.80984, 365242.37404, 0.05169, -0.00411, -0.00057),
    "junho": (2451716.56767, 365241.62603, 0.00325, 0.00888, -0.00030),
    "setembro": (2451810.21715, 365242.01767, -0.11575, 0.00337, 0.00078),
    "dezembro": (2451900.05952, 365242.74049, -0.06223, -0.00823, 0.00032),
}
_NOME_ESTACAO = {"marco": "Outono", "junho": "Inverno", "setembro": "Primavera", "dezembro": "Verão"}

def _instante_estacao(ano, chave):
    c = _COEF_ESTACAO[chave]
    y = (ano - 2000) / 1000.0
    jde0 = c[0] + c[1] * y + c[2] * y ** 2 + c[3] * y ** 3 + c[4] * y ** 4
    t = (jde0 - 2451545.0) / 36525.0
    w = math.radians(35999.373 * t - 2.47)
    dl = 1 + 0.0334 * math.cos(w) + 0.0007 * math.cos(2 * w)
    soma = sum(a * math.cos(math.radians(b + cc * t)) for a, b, cc in _TERMOS_ESTACAO)
    jde = jde0 + 0.00001 * soma / dl
    segundos = (jde - 2440587.5) * 86400.0 - 69.0 - 3 * 3600  # tempo terrestre -> UT (≈69 s) -> UTC-3
    return datetime(1970, 1, 1) + timedelta(seconds=segundos)

def _rotulo_estacao(nome, inicio):
    return f"{nome} {inicio.year}-{inicio.year + 1}" if nome == "Verão" else f"{nome} {inicio.year}"

def _info_ano(agora):
    hoje = agora.date()
    ano = hoje.year
    bissexto = (ano % 4 == 0 and ano % 100 != 0) or ano % 400 == 0
    total_dias = 366 if bissexto else 365
    dia = hoje.timetuple().tm_yday
    ano_iso, semana, dia_semana = hoje.isocalendar()[0], hoje.isocalendar()[1], hoje.isocalendar()[2]
    semanas_ano = date(ano_iso, 12, 28).isocalendar()[1]
    seg = hoje - timedelta(days=dia_semana - 1)
    eventos = []
    for a in (ano - 1, ano, ano + 1):
        for chave in ("marco", "junho", "setembro", "dezembro"):
            eventos.append((_instante_estacao(a, chave), _NOME_ESTACAO[chave]))
    eventos.sort()
    idx = max(i for i, (inst, _) in enumerate(eventos) if inst <= agora)
    return {
        "dia": dia, "total_dias": total_dias, "faltam_dias": total_dias - dia, "bissexto": bissexto,
        "semana": semana, "ano_iso": ano_iso, "semanas_ano": semanas_ano, "sem_ini": seg, "sem_fim": seg + timedelta(days=6),
        "atual": (eventos[idx][1], eventos[idx][0]), "proximas": [(n, i) for i, n in [(e[0], e[1]) for e in eventos[idx + 1: idx + 4]]],
    }

# ----- Valor do Salário Mínimo -----
SALARIO_MINIMO_TABELA = (
    ("2000-04-03", 151.00), ("2001-04-01", 180.00), ("2002-04-01", 200.00), ("2003-04-01", 240.00), ("2004-05-01", 260.00),
    ("2005-05-01", 300.00), ("2006-04-01", 350.00), ("2007-04-01", 380.00), ("2008-03-01", 415.00), ("2009-02-01", 465.00),
    ("2010-01-01", 510.00), ("2011-01-01", 540.00), ("2011-03-01", 545.00), ("2012-01-01", 622.00), ("2013-01-01", 678.00),
    ("2014-01-01", 724.00), ("2015-01-01", 788.00), ("2016-01-01", 880.00), ("2017-01-01", 937.00), ("2018-01-01", 954.00),
    ("2019-01-01", 998.00), ("2020-01-01", 1039.00), ("2020-02-01", 1045.00), ("2021-01-01", 1100.00), ("2022-01-01", 1212.00),
    ("2023-01-01", 1302.00), ("2023-05-01", 1320.00), ("2024-01-01", 1412.00), ("2025-01-01", 1518.00), ("2026-01-01", 1621.00),
)

def _salario_linhas(tabela):
    # Lista (mais recente primeiro) com vigência, valor e % de reajuste sobre o valor anterior.
    linhas, anterior = [], None
    for dt, valor in tabela:
        d = datetime.strptime(dt, "%Y-%m-%d").date()
        linhas.append({"vigencia": d, "valor": valor, "reajuste": ((valor / anterior - 1) * 100) if anterior else None})
        anterior = valor
    return list(reversed(linhas))

def _salario_do_banco_central(tabela):
    # Série 1619 do SGS do Banco Central. Só aproveita o que for MAIS NOVO que a tabela do app e plausível (evita lixo).
    dados, ultimo_erro = None, None
    for url in ("https://api.bcb.gov.br/dados/serie/bcdata.sgs.1619/dados/ultimos/36?formato=json",
                f"https://api.bcb.gov.br/dados/serie/bcdata.sgs.1619/dados?formato=json&dataInicial=01/01/{date.today().year - 2}&dataFinal=31/12/{date.today().year + 1}"):
        try:
            dados = _http_json(url, timeout=20)
            break
        except Exception as e:
            ultimo_erro = e
    if dados is None:
        raise ultimo_erro
    if not isinstance(dados, list):
        raise ValueError("resposta inesperada do Banco Central")
    ultimo_dt = datetime.strptime(tabela[-1][0], "%Y-%m-%d").date()
    ultimo_valor = tabela[-1][1]
    novos, anterior = [], ultimo_valor
    for r in dados:
        d = datetime.strptime(r["data"], "%d/%m/%Y").date()
        v = float(str(r["valor"]).replace(",", "."))
        if d > ultimo_dt and v != anterior and anterior < v <= anterior * 1.5:
            novos.append((d.strftime("%Y-%m-%d"), v))
            anterior = v
    return tuple(tabela) + tuple(novos), bool(novos)

# ----- Leitor de Boleto -----
_BANCOS = {
    "001": "Banco do Brasil", "003": "Banco da Amazônia", "004": "Banco do Nordeste", "033": "Santander", "041": "Banrisul",
    "070": "BRB", "077": "Banco Inter", "104": "Caixa Econômica Federal", "136": "Unicred", "197": "Stone", "208": "BTG Pactual",
    "212": "Banco Original", "237": "Bradesco", "260": "Nu Pagamentos (Nubank)", "290": "PagBank (PagSeguro)", "318": "Banco BMG",
    "323": "Mercado Pago", "336": "C6 Bank", "341": "Itaú Unibanco", "380": "PicPay", "422": "Banco Safra", "633": "Banco Rendimento",
    "655": "Banco Votorantim (BV)", "745": "Citibank", "748": "Sicredi", "756": "Sicoob",
}
_SEGMENTOS_ARRECADACAO = {"1": "Prefeituras", "2": "Saneamento", "3": "Energia elétrica e gás", "4": "Telecomunicações",
                          "5": "Órgãos governamentais", "6": "Carnês e assemelhados", "7": "Multas de trânsito", "9": "Uso exclusivo do banco"}

def _dv_mod10(digitos):
    soma, peso = 0, 2
    for ch in reversed(digitos):
        p = int(ch) * peso
        soma += p // 10 + p % 10
        peso = 1 if peso == 2 else 2
    return (10 - soma % 10) % 10

def _dv_mod11_barras(digitos):
    soma, peso = 0, 2
    for ch in reversed(digitos):
        soma += int(ch) * peso
        peso = 2 if peso == 9 else peso + 1
    dv = 11 - soma % 11
    return 1 if dv in (0, 10, 11) else dv

def _dv_mod11_arrecadacao(digitos):
    soma, peso = 0, 2
    for ch in reversed(digitos):
        soma += int(ch) * peso
        peso = 2 if peso == 9 else peso + 1
    resto = soma % 11
    if resto in (0, 1):
        return 0
    return 1 if resto == 10 else 11 - resto

def _vencimento_por_fator(fator, hoje):
    # Fator de vencimento: dias desde 07/10/1997. O ciclo reiniciou em 22/02/2025 (1000), por isso escolhemos o ciclo mais próximo de hoje.
    if fator == 0:
        return None
    base = date(1997, 10, 7)
    candidatos = [base + timedelta(days=fator + 9000 * k) for k in range(0, 4)]
    return min(candidatos, key=lambda d: abs((d - hoje).days))

def _ler_boleto(texto, hoje=None):
    # Devolve (lista de (campo, valor), conferido_ok, mensagem_de_alerta). Levanta ValueError se não for um código reconhecível.
    hoje = hoje or date.today()
    d = re.sub(r"\D", "", texto or "")
    if len(d) not in (44, 47, 48):
        raise ValueError("O código deve ter 47 dígitos (boleto bancário), 48 (conta de consumo/tributo) ou 44 (código de barras).")
    dados, avisos = [], []
    if len(d) == 48 or (len(d) == 44 and d[0] == "8"):
        if len(d) == 48:
            blocos = [d[i * 12:(i + 1) * 12] for i in range(4)]
            barras = "".join(b[:11] for b in blocos)
        else:
            barras, blocos = d, None
        ident = barras[2]
        if barras[0] != "8":
            raise ValueError("Código de arrecadação inválido: deveria começar com 8.")
        calc = _dv_mod10 if ident in "67" else _dv_mod11_arrecadacao
        ok = calc(barras[:3] + barras[4:]) == int(barras[3])
        if blocos:
            for i, b in enumerate(blocos):
                if calc(b[:11]) != int(b[11]):
                    ok = False
                    avisos.append(f"o dígito verificador do bloco {i + 1} não confere")
        valor = int(barras[4:15]) / 100 if ident in "68" else None
        dados.append(("Tipo", "Conta de consumo / tributo (arrecadação)"))
        dados.append(("Segmento", _SEGMENTOS_ARRECADACAO.get(barras[1], f"Código {barras[1]}")))
        dados.append(("Valor", ("R$ " + _fmt_br(valor, 2)) if valor is not None else "Valor de referência (não é em reais); veja no documento"))
        dados.append(("Vencimento", "Não é padronizado neste tipo de código; confira no documento"))
        dados.append(("Código de barras", barras))
        if blocos:
            dados.append(("Linha digitável", " ".join(f"{b[:11]}-{b[11]}" for b in blocos)))
    else:
        if len(d) == 47:
            c1, c2, c3, dvg, c5 = d[0:10], d[10:21], d[21:32], d[32], d[33:47]
            barras = d[0:4] + dvg + c5 + d[4:9] + d[10:20] + d[21:31]
            ok = (_dv_mod10(c1[:9]) == int(c1[9]) and _dv_mod10(c2[:10]) == int(c2[10]) and _dv_mod10(c3[:10]) == int(c3[10]))
            if not ok:
                avisos.append("os dígitos verificadores dos campos da linha digitável não conferem")
        else:
            barras, ok = d, True
        dv_ok = _dv_mod11_barras(barras[:4] + barras[5:]) == int(barras[4])
        if not dv_ok:
            avisos.append("o dígito verificador geral do código de barras não confere")
        ok = ok and dv_ok
        banco, moeda, fator = barras[0:3], barras[3], int(barras[5:9])
        valor = int(barras[9:19]) / 100
        venc = _vencimento_por_fator(fator, hoje)
        l1 = barras[0:4] + barras[19:24]
        l2, l3 = barras[24:34], barras[34:44]
        linha = f"{l1[:5]}.{l1[5:]}{_dv_mod10(l1)} {l2[:5]}.{l2[5:]}{_dv_mod10(l2)} {l3[:5]}.{l3[5:]}{_dv_mod10(l3)} {barras[4]} {barras[5:19]}"
        dados.append(("Tipo", "Boleto bancário"))
        dados.append(("Banco", f"{banco} - {_BANCOS.get(banco, 'banco não listado no app')}"))
        dados.append(("Moeda", "Real (R$)" if moeda == "9" else f"Código {moeda}"))
        dados.append(("Valor", "R$ " + _fmt_br(valor, 2) if valor else "Sem valor definido (o pagador informa)"))
        if venc:
            dif = (venc - hoje).days
            situacao = "vence hoje" if dif == 0 else (f"vence em {dif} dia(s)" if dif > 0 else f"vencido há {-dif} dia(s)")
            dados.append(("Vencimento", f"{venc.strftime('%d/%m/%Y')} ({situacao})"))
        else:
            dados.append(("Vencimento", "Sem data de vencimento (contra apresentação)"))
        dados.append(("Código de barras", barras))
        dados.append(("Linha digitável", linha))
    dados.append(("Conferência", "✔ Dígitos verificadores conferem." if ok else "⚠ Atenção: " + "; ".join(avisos) + ". Pode haver erro de digitação ou boleto adulterado."))
    return dados, ok

# ----- Consulta de CNAEs em lote (Simples Nacional) -----
class _CnaeNaoEncontrado(Exception):
    pass

def _consultar_cnae_conube(codigo):
    import urllib.error
    try:
        d = _http_json(f"https://abrirempresa.conube.com.br/util/getCnaeById?id={codigo}", timeout=12)
    except urllib.error.HTTPError as e:
        if e.code in (400, 404):
            raise _CnaeNaoEncontrado()
        raise
    c = d.get("cnae") if isinstance(d, dict) else None
    if not c:
        raise _CnaeNaoEncontrado()
    sn = c.get("simplesNacional") or {}
    tipo = ((c.get("fundamento") or "").strip().split("\n")[0]).lower()
    if sn.get("impedido") or "impedit" in tipo:
        perm = "negado"
    elif sn.get("concomitante") or "ambig" in tipo:
        perm = "meio_termo"
    else:
        perm = "concedido"
    return {"codigo": c.get("subclasse") or _fmt_cnae(codigo), "descricao": (c.get("descricao") or "").strip(),
            "anexo": None if perm == "negado" else (sn.get("anexo") or None),
            "aliquota": None if perm == "negado" else (c.get("aliquota") or None),
            "permissao": perm, "fonte": "Conube"}

def _consultar_cnae_site(codigo):
    # Reserva: página pública da Conube (cnae-simples.com.br): tem descrição e alíquota, mas não traz anexo nem permissão.
    import urllib.error
    try:
        d = _http_json(f"https://www.cnae-simples.com.br/page-data/cnae/{codigo}/page-data.json", timeout=15)
    except urllib.error.HTTPError as e:
        if e.code in (400, 404):
            raise _CnaeNaoEncontrado()
        raise
    c = ((d.get("result") or {}).get("pageContext") or {}).get("cnae")
    if not c:
        raise _CnaeNaoEncontrado()
    aliquota = (c.get("aliquota") or "").strip()
    negado = "%" not in aliquota and ("não poderá" in aliquota.lower() or "nao podera" in aliquota.lower())
    return {"codigo": c.get("subclasse") or _fmt_cnae(codigo), "descricao": (c.get("descricao") or "").strip(),
            "anexo": None, "aliquota": None if negado else (aliquota or None),
            "permissao": "negado_deduzido" if negado else "indisponivel", "fonte": "Conube"}



# ----- Iniciar junto com o Windows (registro do usuário: não precisa de administrador) -----
_CHAVE_RUN = r"Software\Microsoft\Windows\CurrentVersion\Run"
_CHAVE_RUN_APROVADO = r"Software\Microsoft\Windows\CurrentVersion\Explorer\StartupApproved\Run"
_NOME_RUN = "CentralVitaPraticaOn"

def _comando_inicializacao():
    if getattr(sys, "frozen", False):
        return f'"{sys.executable}"'
    exe = sys.executable
    pyw = os.path.join(os.path.dirname(exe), "pythonw.exe")  # rodando pelo .py: usa pythonw para não abrir janela preta
    if os.path.exists(pyw):
        exe = pyw
    return f'"{exe}" "{os.path.abspath(sys.argv[0])}"'

def _inicio_windows_comando():
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _CHAVE_RUN) as k:
            return winreg.QueryValueEx(k, _NOME_RUN)[0]
    except Exception:
        return None

def _inicio_windows_ativo():
    if _inicio_windows_comando() is None:
        return False
    try:  # se a pessoa desativou pelo Gerenciador de Tarefas > Inicializar, o Windows marca aqui
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _CHAVE_RUN_APROVADO) as k:
            dado = winreg.QueryValueEx(k, _NOME_RUN)[0]
            if isinstance(dado, (bytes, bytearray)) and dado and dado[0] % 2 == 1:
                return False
    except Exception:
        pass
    return True

def _definir_inicio_windows(ativo):
    try:
        import winreg
        if ativo:
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, _CHAVE_RUN) as k:
                winreg.SetValueEx(k, _NOME_RUN, 0, winreg.REG_SZ, _comando_inicializacao())
            try:  # remove a marca de "desativado" do Gerenciador de Tarefas, se existir
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _CHAVE_RUN_APROVADO, 0, winreg.KEY_SET_VALUE) as k:
                    winreg.DeleteValue(k, _NOME_RUN)
            except OSError:
                pass
        else:
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, _CHAVE_RUN, 0, winreg.KEY_SET_VALUE) as k:
                    winreg.DeleteValue(k, _NOME_RUN)
            except FileNotFoundError:
                pass
        return True, ""
    except Exception as e:
        return False, str(e)

def _limpar_atalhos_inicializacao_legados():
    # TEMPORÁRIO (versão 1.6; apagar na 1.7): até a 1.5 o instalador criava um atalho do app na pasta "Inicializar" do Windows.
    # Agora o app tem o próprio interruptor, então remove esse atalho antigo para o app não abrir duas vezes.
    # Só apaga atalhos que apontam para ESTE executável. Devolve True se removeu algum.
    if sys.platform != "win32" or not getattr(sys, "frozen", False):
        return False
    import subprocess
    pastas = [os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Start Menu", "Programs", "Startup"),
              os.path.join(os.environ.get("PROGRAMDATA", ""), "Microsoft", "Windows", "Start Menu", "Programs", "Startup")]
    meu_exe = os.path.normcase(os.path.abspath(sys.executable))
    removeu = False
    for pasta in pastas:
        try:
            atalhos = [n for n in os.listdir(pasta) if n.lower().endswith(".lnk")]
        except OSError:
            continue
        for nome in atalhos:
            caminho = os.path.join(pasta, nome)
            try:
                comando = "[Console]::OutputEncoding=[Text.Encoding]::UTF8; (New-Object -ComObject WScript.Shell).CreateShortcut(" + _ps_q(caminho) + ").TargetPath"
                r = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", comando], capture_output=True, creationflags=0x08000000, timeout=20)
                alvo = r.stdout.decode("utf-8", "ignore").strip()
            except Exception:
                continue
            if alvo and os.path.normcase(os.path.abspath(alvo)) == meu_exe:
                try:
                    os.remove(caminho)
                    removeu = True
                except OSError:
                    pass  # pasta de todos os usuários exige administrador: nesse caso o instalador é quem remove
    return removeu

# ----- Alarmes: agendados no Agendador de Tarefas do Windows (tocam com o app fechado) -----
ABA_ALARMES = "⏰ Alarmes"
PASTA_SONS_WINDOWS = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Media")
PASTA_SONS_PROPRIOS = os.path.join(PASTA_APPDATA, "sons_alarmes")  # cópia dos sons que o usuário escolheu
EXT_SONS_PROPRIOS = (".wav", ".mp3", ".wma", ".m4a")
_DIAS_CURTOS = ("Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom")
_DIAS_PS = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
_TAREFA_ALARME = "CentralVita_Alarme_"
_TAREFA_ADIAR = "CentralVita_Adiar_"

def _sons_windows():
    try:
        return sorted(n for n in os.listdir(PASTA_SONS_WINDOWS) if n.lower().endswith(".wav"))
    except Exception:
        return []

def _som_padrao():
    sons = _sons_windows()
    for preferido in ("Alarm01.wav", "Alarm02.wav", "Ring01.wav"):
        if preferido in sons:
            return preferido
    return sons[0] if sons else ""

def _comando_tarefa():
    # (programa, argumentos-base) que o Windows vai executar quando o alarme disparar.
    if getattr(sys, "frozen", False):
        return sys.executable, ""
    exe = sys.executable
    pyw = os.path.join(os.path.dirname(exe), "pythonw.exe")
    if os.path.exists(pyw):
        exe = pyw
    return exe, f'"{os.path.abspath(sys.argv[0])}"'

def _alarmes_carregar():
    dados = {"exe": "", "alarmes": []}
    try:
        with open(ARQUIVO_ALARMES, "r", encoding="utf-8") as f:
            salvo = json.load(f)
        dados["exe"] = str(salvo.get("exe", ""))
        for a in salvo.get("alarmes", []):
            if isinstance(a, dict) and a.get("id") and re.fullmatch(r"\d{2}:\d{2}", str(a.get("hora", ""))):
                dados["alarmes"].append({"id": str(a["id"]), "nome": str(a.get("nome") or "Alarme"), "hora": a["hora"],
                                         "dias": sorted({int(d) for d in a.get("dias", []) if str(d) in "0123456"}),
                                         "som": str(a.get("som") or ""), "ativo": bool(a.get("ativo", True)),
                                         "som_tipo": "proprio" if a.get("som_tipo") == "proprio" else "windows", "som_arquivo": str(a.get("som_arquivo") or "")})
    except Exception:
        pass
    return dados

def _alarmes_gravar(dados):
    dados = dict(dados)
    dados["exe"] = "|".join(_comando_tarefa())
    tmp = ARQUIVO_ALARMES + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ARQUIVO_ALARMES)

def _resumo_dias(dias):
    dias = sorted(dias)
    if not dias:
        return "Uma vez"
    if len(dias) == 7:
        return "Todos os dias"
    if dias == [0, 1, 2, 3, 4]:
        return "Seg a Sex"
    return ", ".join(_DIAS_CURTOS[d] for d in dias)

def _proxima_ocorrencia(hhmm, agora=None):
    agora = agora or datetime.now()
    h, m = int(hhmm[:2]), int(hhmm[3:])
    alvo = agora.replace(hour=h, minute=m, second=0, microsecond=0)
    return alvo if alvo > agora else alvo + timedelta(days=1)

def _ps_q(texto):
    return "'" + texto.replace("'", "''") + "'"

def _script_ps_alarmes(alarmes, agora=None):
    exe, arg_base = _comando_tarefa()
    linhas = ["$ErrorActionPreference = 'Stop'",
              f"Get-ScheduledTask -TaskName '{_TAREFA_ALARME}*' -ErrorAction SilentlyContinue | Unregister-ScheduledTask -Confirm:$false",
              "$cfg = New-ScheduledTaskSettingsSet -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 10)"]
    for a in alarmes:
        if not a.get("ativo"):
            continue
        arg = f"{arg_base} --alarme {a['id']}".strip()
        linhas.append(f"$acao = New-ScheduledTaskAction -Execute {_ps_q(exe)} -Argument {_ps_q(arg)}")
        dias = a.get("dias") or []
        if not dias:
            quando = _proxima_ocorrencia(a["hora"], agora).strftime("%Y-%m-%dT%H:%M:%S")
            linhas.append(f"$gat = New-ScheduledTaskTrigger -Once -At ([datetime]{_ps_q(quando)})")
        elif len(dias) == 7:
            linhas.append(f"$gat = New-ScheduledTaskTrigger -Daily -At ([datetime]{_ps_q(a['hora'])})")
        else:
            nomes = ",".join(_DIAS_PS[d] for d in dias)
            linhas.append(f"$gat = New-ScheduledTaskTrigger -Weekly -DaysOfWeek {nomes} -At ([datetime]{_ps_q(a['hora'])})")
        linhas.append(f"Register-ScheduledTask -TaskName {_ps_q(_TAREFA_ALARME + a['id'])} -Action $acao -Trigger $gat -Settings $cfg -Description 'Alarme da Central Vita e PraticaOn' -Force | Out-Null")
    return "\n".join(linhas)

def _rodar_powershell(script, timeout=90):
    import subprocess
    codificado = base64.b64encode(script.encode("utf-16-le")).decode()
    r = subprocess.run(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-EncodedCommand", codificado],
                       capture_output=True, creationflags=0x08000000, timeout=timeout)
    if r.returncode != 0:
        detalhe = (r.stderr or r.stdout or b"").decode("utf-8", errors="replace").strip().splitlines()
        raise RuntimeError(detalhe[0] if detalhe else f"código {r.returncode}")

def _sincronizar_alarmes(alarmes):
    # Recria no Windows as tarefas de todos os alarmes ativos (e remove as dos alarmes apagados ou desligados).
    _rodar_powershell(_script_ps_alarmes(alarmes))
    return sum(1 for a in alarmes if a.get("ativo"))

def _agendar_adiar(alarme_id, minutos):
    exe, arg_base = _comando_tarefa()
    quando = (datetime.now() + timedelta(minutes=minutos)).strftime("%Y-%m-%dT%H:%M:%S")
    arg = f"{arg_base} --alarme {alarme_id}".strip()
    _rodar_powershell("\n".join([
        "$ErrorActionPreference = 'Stop'",
        "$cfg = New-ScheduledTaskSettingsSet -WakeToRun -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 10)",
        f"$acao = New-ScheduledTaskAction -Execute {_ps_q(exe)} -Argument {_ps_q(arg)}",
        f"$gat = New-ScheduledTaskTrigger -Once -At ([datetime]{_ps_q(quando)})",
        f"Register-ScheduledTask -TaskName {_ps_q(_TAREFA_ADIAR + alarme_id)} -Action $acao -Trigger $gat -Settings $cfg -Description 'Alarme adiado' -Force | Out-Null"]), timeout=40)

def _apagar_tarefa(nome):
    import subprocess
    try:
        subprocess.run(["schtasks.exe", "/delete", "/tn", nome, "/f"], capture_output=True, creationflags=0x08000000, timeout=20)
    except Exception:
        pass

def _tocar_som(nome, repetir=False):
    # Toca um som da pasta de sons do Windows (só .wav). Sem arquivo, usa o bipe do sistema.
    try:
        import winsound
        caminho = os.path.join(PASTA_SONS_WINDOWS, nome) if nome else ""
        if caminho and os.path.exists(caminho):
            flags = winsound.SND_FILENAME | winsound.SND_ASYNC | (winsound.SND_LOOP if repetir else 0)
            winsound.PlaySound(caminho, flags)
        else:
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except Exception:
        pass

def _mci(comando):
    # Interface de mídia do próprio Windows (winmm): toca MP3, WMA e M4A sem biblioteca extra. Devolve 0 se deu certo.
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(255)
        return ctypes.windll.winmm.mciSendStringW(comando, buf, 254, 0)
    except Exception:
        return -1

def _parar_som():
    try:
        import winsound
        winsound.PlaySound(None, winsound.SND_PURGE)
    except Exception:
        pass
    _mci("stop cvsom")
    _mci("close cvsom")

def _tocar_arquivo_proprio(caminho, repetir=False):
    # Toca um arquivo de som escolhido pelo usuário. Devolve False se não conseguiu.
    _parar_som()
    try:
        if os.path.splitext(caminho)[1].lower() == ".wav":
            import winsound
            winsound.PlaySound(caminho, winsound.SND_FILENAME | winsound.SND_ASYNC | (winsound.SND_LOOP if repetir else 0))
            return True
        if _mci(f'open "{caminho}" type mpegvideo alias cvsom') != 0:
            return False
        return _mci("play cvsom repeat" if repetir else "play cvsom") == 0
    except Exception:
        return False

def _alarme_tem_som_proprio(a):
    return a.get("som_tipo") == "proprio" and bool(a.get("som_arquivo")) and os.path.exists(a["som_arquivo"])

def _tocar_alarme(a, repetir=False):
    if _alarme_tem_som_proprio(a) and _tocar_arquivo_proprio(a["som_arquivo"], repetir):
        return
    _tocar_som(a.get("som"), repetir)

def _nome_som_alarme(a):
    if a.get("som_tipo") == "proprio" and a.get("som_arquivo"):
        return os.path.basename(a["som_arquivo"])
    return os.path.splitext(a.get("som") or "")[0] or "Bipe do Windows"


class AlarmeDisparo(ctk.CTk):
    """Janelinha que abre sozinha quando um alarme dispara (o Windows executa o app com --alarme <id>)."""
    def __init__(self, alarme_id):
        super().__init__()
        _apagar_tarefa(_TAREFA_ADIAR + alarme_id)  # se veio de um "adiar", remove a tarefa temporária
        dados = _alarmes_carregar()
        self.alarme = next((a for a in dados["alarmes"] if a["id"] == alarme_id), None) or \
            {"id": alarme_id, "nome": "Alarme", "hora": datetime.now().strftime("%H:%M"), "dias": [1], "som": _som_padrao(), "ativo": True}
        self.title("Alarme")
        self.geometry("440x300")
        self.resizable(False, False)
        self.attributes("-topmost", True)
        self.protocol("WM_DELETE_WINDOW", self.desligar)
        ctk.CTkLabel(self, text="⏰", font=_f("Montserrat", 34)).pack(pady=(16, 0))
        ctk.CTkLabel(self, text=self.alarme["hora"], font=_f("Montserrat", 34, "bold"), text_color=COLOR_VITA_BLUE).pack()
        ctk.CTkLabel(self, text=self.alarme["nome"], font=_f("Montserrat", 15, "bold")).pack(pady=(0, 14))
        ctk.CTkButton(self, text="Desligar alarme", width=300, height=42, fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color="white", font=_f("Montserrat", 13, "bold"), command=self.desligar).pack(pady=4)
        linha = ctk.CTkFrame(self, fg_color="transparent")
        linha.pack(pady=4)
        for minutos in (5, 10):
            ctk.CTkButton(linha, text=f"Adiar {minutos} min", width=145, height=36, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", font=_f("Montserrat", 12, "bold"), command=lambda m=minutos: self.adiar(m)).pack(side="left", padx=5)
        _tocar_alarme(self.alarme, repetir=True)
        if not (self.alarme.get("som") or _alarme_tem_som_proprio(self.alarme)):
            self._bipe()
        self.after(5 * 60 * 1000, self.desligar)  # se ninguém atender, para depois de 5 minutos
        self.after(300, lambda: (self.lift(), self.focus_force()))

    def _bipe(self):
        _tocar_som("")
        self._job_bipe = self.after(1500, self._bipe)

    def _encerrar(self):
        _parar_som()
        self.destroy()

    def desligar(self):
        a = self.alarme
        if not a.get("dias"):  # alarme de uma vez só: desativa e remove a tarefa
            try:
                dados = _alarmes_carregar()
                for item in dados["alarmes"]:
                    if item["id"] == a["id"]:
                        item["ativo"] = False
                _alarmes_gravar(dados)
            except Exception:
                pass
            _apagar_tarefa(_TAREFA_ALARME + a["id"])
        self._encerrar()

    def adiar(self, minutos):
        _parar_som()
        try:
            _agendar_adiar(self.alarme["id"], minutos)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível adiar o alarme:\n{e}")
        self._encerrar()


# ----- Consulta de CNPJ pela Invertexto (precisa de token) -----
def _proteger_token(texto):
    if not texto:
        return ""
    bruto = texto.encode("utf-8")
    try:
        return "dpapi:" + base64.b64encode(_dpapi(bruto, True)).decode("ascii")
    except Exception:
        return "b64:" + base64.b64encode(bruto).decode("ascii")

def _revelar_token(valor):
    if not valor:
        return ""
    try:
        if valor.startswith("dpapi:"):
            return _dpapi(base64.b64decode(valor[6:]), False).decode("utf-8")
        if valor.startswith("b64:"):
            return base64.b64decode(valor[4:]).decode("utf-8")
    except Exception:
        return ""
    return valor

def _consultar_cnpj_invertexto(cnpj, token):
    import urllib.request
    req = urllib.request.Request(f"https://api.invertexto.com/v1/cnpj/{cnpj}",
                                 headers={"User-Agent": "CentralVita/1.0", "Accept": "application/json", "Authorization": f"Bearer {token}"})
    with urllib.request.urlopen(req, timeout=20) as resp:
        return json.loads(resp.read().decode("utf-8"))

_ROTULOS_INV = {
    "cnpj": "CNPJ", "razao_social": "Razão Social", "nome_fantasia": "Nome Fantasia", "capital_social": "Capital Social", "porte": "Porte",
    "natureza_juridica": "Natureza Jurídica", "situacao": "Situação Cadastral", "situacao_cadastral": "Situação Cadastral",
    "data_situacao": "Data da Situação", "data_situacao_cadastral": "Data da Situação", "motivo_situacao": "Motivo da Situação",
    "data_inicio": "Início das Atividades", "data_inicio_atividade": "Início das Atividades", "inicio_atividade": "Início das Atividades",
    "matriz_filial": "Matriz/Filial", "tipo": "Matriz/Filial", "endereco": "Endereço", "telefone1": "Telefone 1", "telefone2": "Telefone 2",
    "email": "E-mail", "atividade_principal": "Atividade Principal", "atividades_secundarias": "Atividades Secundárias",
    "socios": "Sócios/Administradores", "qsa": "Sócios/Administradores", "simples": "Simples Nacional", "optante_simples": "Optante pelo Simples",
    "optante_mei": "Optante pelo MEI", "nome": "Nome", "qualificacao": "Qualificação", "data_entrada": "Data de entrada", "cnpj_cpf": "CPF/CNPJ", "data_opcao_simples": "Data da opção pelo Simples", "data_exclusao_simples": "Data da exclusão do Simples", "data_opcao_mei": "Data da opção pelo MEI", "data_exclusao_mei": "Data da exclusão do MEI", "ente_federativo": "Ente Federativo Responsável", "regime_tributario": "Regime Tributário",
}
_SIGLAS_INV = {"cnpj", "cnae", "cep", "uf", "mei", "cpf", "ddd", "ibge"}

def _rotulo_inv(chave):
    k = str(chave).strip()
    if k in _ROTULOS_INV:
        return _ROTULOS_INV[k]
    palavras = re.sub(r"([a-z])(\d)", r"\1 \2", k.replace("_", " ")).split()
    if not palavras:
        return k
    saida = [p.upper() if p.lower() in _SIGLAS_INV else p.lower() for p in palavras]
    saida[0] = saida[0].capitalize() if saida[0].lower() not in _SIGLAS_INV else saida[0]
    return " ".join(saida)

def _dinheiro_extenso(v):
    try:
        n = float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None
    txt = "R$ " + _fmt_br(n, 2)
    try:  # sempre mostra o valor por extenso ao lado: R$ 10,00 (dez reais)
        txt += f" ({_numero_por_extenso(f'{n:.2f}'.replace('.', ','), moeda=True)[0]})"
    except Exception:
        pass
    return txt

def _escalar_inv(chave, v):
    k = str(chave).lower()
    if isinstance(v, bool):
        return "Sim" if v else "Não"
    if "capital" in k:
        d = _dinheiro_extenso(v)
        if d:
            return d
    t = str(v).strip()
    m = re.match(r"^(\d{4})-(\d{2})-(\d{2})(?:[T ].*)?$", t)
    if m:
        return f"{m.group(3)}/{m.group(2)}/{m.group(1)}"
    dig = re.sub(r"\D", "", t)
    if "cnpj" in k and len(dig) == 14:
        return _fmt_cnpj(dig)
    if ("telefone" in k or k.startswith("fone")) and len(dig) in (10, 11):
        try:
            return _fmt_tel(dig)
        except Exception:
            return t
    return t

def _montar_dados_cnpj_invertexto(d):
    # Mostra TUDO o que a API devolveu (na ordem dela), com rótulos em português.
    saida = []
    vazio = (None, "", [], {})

    def add(rotulo, valor):
        if valor not in vazio:
            saida.append((rotulo, str(valor)))

    def resumo(v):
        if isinstance(v, dict):
            return ", ".join(f"{_rotulo_inv(k)}: {_escalar_inv(k, x)}" for k, x in v.items() if x not in vazio and not isinstance(x, (dict, list)))
        if isinstance(v, list):
            return "; ".join(item_lista("", i) for i in v if i not in vazio)
        return str(v)

    def item_lista(chave, it):
        if isinstance(it, dict):
            cod, desc = it.get("codigo"), it.get("descricao")
            if it and set(it.keys()) <= {"codigo", "descricao"} and cod not in vazio:
                if re.fullmatch(r"\d{7}", re.sub(r"\D", "", str(cod))):
                    return _cnae_com_dispensa(cod, desc)
                return f"{cod} - {desc}" if desc else str(cod)
            partes = [f"{_rotulo_inv(k)}: {_escalar_inv(k, x)}" for k, x in it.items() if x not in vazio and not isinstance(x, (dict, list))]
            partes += [f"{_rotulo_inv(k)}: {resumo(x)}" for k, x in it.items() if isinstance(x, (dict, list)) and x]
            return " | ".join(partes)
        return _escalar_inv(chave, it)

    def tratar(prefixo, chave, v):
        if v in vazio:
            return
        rotulo = f"{prefixo} – {_rotulo_inv(chave)}" if prefixo else _rotulo_inv(chave)
        if isinstance(v, dict):
            if chave == "endereco":
                usados = {"tipo_logradouro", "logradouro", "numero", "complemento", "bairro", "municipio", "cidade", "uf", "cep"}
                tipo = str(v.get("tipo_logradouro") or "").strip().capitalize()
                rua = " ".join(x for x in (tipo, str(v.get("logradouro") or "").strip()) if x)
                if str(v.get("numero") or "").strip():
                    rua += f", N° {str(v['numero']).strip()}"
                if str(v.get("complemento") or "").strip():
                    rua += f" (COMPL.: {str(v['complemento']).strip()})"
                cidade = " - ".join(x for x in (str(v.get("municipio") or v.get("cidade") or "").strip(), str(v.get("uf") or "").strip()) if x)
                local = ", ".join(x for x in (str(v.get("bairro") or "").strip(), cidade) if x)
                cep = re.sub(r"\D", "", str(v.get("cep") or ""))
                cep = f"{cep[:5]}-{cep[5:]}" if len(cep) == 8 else cep
                add("Endereço", " | ".join(x for x in (rua, local, cep) if x))
                for k, x in v.items():
                    if k not in usados:
                        tratar("Endereço", k, x)
                return
            if chave in ("situacao", "situacao_cadastral"):
                add("Situação Cadastral", v.get("nome") or v.get("descricao") or v.get("situacao"))
                add("Data da Situação", _escalar_inv("data", v.get("data")) if v.get("data") else None)
                add("Motivo da Situação", v.get("motivo"))
                for k, x in v.items():
                    if k not in ("nome", "descricao", "situacao", "data", "motivo"):
                        tratar("Situação", k, x)
                return
            if v and set(v.keys()) <= {"codigo", "descricao", "nome"}:
                add(rotulo, item_lista(chave, {k: x for k, x in v.items() if k != "nome"}) if "nome" not in v else f"{v.get('codigo', '')} - {v['nome']}".strip(" -"))
                return
            for k, x in v.items():
                tratar(rotulo, k, x)
            return
        if isinstance(v, list):
            if any(isinstance(i, (dict, list)) for i in v):
                add(rotulo, "\n".join("• " + item_lista(chave, i) for i in v if i not in vazio))
            else:
                add(rotulo, ", ".join(_escalar_inv(chave, i) for i in v if i not in vazio))
            return
        add(rotulo, _escalar_inv(chave, v))

    for k, v in d.items():
        tratar("", k, v)
    return saida

# Atributo criado por cada aba -> aba que o cria (usado para montar a aba certa sob demanda).
_ATRIBUTOS_DE_ABAS = {
    '_after_salvo_nota': "📝 Anotações",
    '_after_salvo_senha': "🔐 Gerenciador de Senhas",
    '_alarmes_sync_pendente': ABA_ALARMES,
    '_alarmes_sync_rodando': ABA_ALARMES,
    '_cnae_cancelar': ABA_CNAE_LOTE,
    '_cnae_rodando': ABA_CNAE_LOTE,
    '_dek_recuperada': "🔐 Gerenciador de Senhas",
    '_desl_alvo': "🔌 Desligamento Completo",
    '_desl_limpeza_feita': "🔌 Desligamento Completo",
    '_desl_ultimo': "🔌 Desligamento Completo",
    '_extenso_atual': ABA_EXTENSO,
    '_info_atualizacao': ABA_CONFIG,
    '_lote_cancelar': ABA_CNPJ_LOTE,
    '_mestra_ate': "🔐 Gerenciador de Senhas",
    '_mestra_falhas': "🔐 Gerenciador de Senhas",
    '_pdf_senha_arq': ABA_PDF_SENHA,
    '_senhas_ultimo_uso': "🔐 Gerenciador de Senhas",
    '_verificando_atualizacao': ABA_CONFIG,
    'alerta_label': "🔌 Desligamento Completo",
    'ano_dia_barra': ABA_ANO,
    'ano_dia_grande': ABA_ANO,
    'ano_dia_info': ABA_ANO,
    'ano_est_barra': ABA_ANO,
    'ano_est_grande': ABA_ANO,
    'ano_est_info': ABA_ANO,
    'ano_sem_barra': ABA_ANO,
    'ano_sem_grande': ABA_ANO,
    'ano_sem_info': ABA_ANO,
    'arquivos_img_otim': ABA_IMG_OTIM,
    'boleto_dados': ABA_BOLETO,
    'botoes_formatacao_toolbar': "📝 Anotações",
    'botoes_notas': "📝 Anotações",
    'botoes_senhas': "🔐 Gerenciador de Senhas",
    'btn_add_login': "🔐 Gerenciador de Senhas",
    'btn_add_slot': "⏱️ Calculadora de Horas",
    'btn_ajuda_botoes': "📝 Anotações",
    'btn_baixar_atualizacao': ABA_CONFIG,
    'btn_baixar_instalador': ABA_CONFIG,
    'btn_cep': ABA_CEP,
    'btn_cnae_consultar': ABA_CNAE_LOTE,
    'btn_cnae_parar': ABA_CNAE_LOTE,
    'btn_cnpj': "🏢 Consulta de CNPJ",
    'btn_copiar_login': "🔐 Gerenciador de Senhas",
    'btn_copiar_senha': "🔐 Gerenciador de Senhas",
    'btn_desl_agendar': "🔌 Desligamento Completo",
    'btn_desl_agora': "🔌 Desligamento Completo",
    'btn_desl_cancelar': "🔌 Desligamento Completo",
    'btn_destda_exportar': ABA_DESTDA,
    'btn_excluir_nota': "📝 Anotações",
    'btn_excluir_senha': "🔐 Gerenciador de Senhas",
    'btn_exportar_nfe': "🧾 Leitor de NF-e (BETA)",
    'btn_img_otim': ABA_IMG_OTIM,
    'btn_ip': ABA_IP,
    'btn_limpar_slots': "⏱️ Calculadora de Horas",
    'btn_local_salvamento': "📝 Anotações",
    'btn_lote': ABA_CNPJ_LOTE,
    'btn_lote_cancelar': ABA_CNPJ_LOTE,
    'btn_lote_exportar': ABA_CNPJ_LOTE,
    'btn_mostrar_senha': "🔐 Gerenciador de Senhas",
    'btn_nfse_alternar': "📜 Leitor de NFS-e/CT-e (BETA)",
    'btn_nfse_exportar': "📜 Leitor de NFS-e/CT-e (BETA)",
    'btn_nova_nota': "📝 Anotações",
    'btn_procurar': "📄 Renomeação de PDFs",
    'btn_saiba_mais_cnpj': "🏢 Consulta de CNPJ",
    'btn_salario_bcb': ABA_SALARIO,
    'btn_salvar_nota': "📝 Anotações",
    'btn_salvar_senha': "🔐 Gerenciador de Senhas",
    'btn_sobre_limpeza': "🔌 Desligamento Completo",
    'btn_token_inv': "🏢 Consulta de CNPJ",
    'btn_verificar_atualizacao': ABA_CONFIG,
    'card_salario': ABA_SALARIO,
    'cep_dados': ABA_CEP,
    'cnpj_dados': "🏢 Consulta de CNPJ",
    'descricoes_compressao': "📉 Comprimir PDF",
    'destda_detalhe': ABA_DESTDA,
    'destda_resumo': ABA_DESTDA,
    'dir_card': "📄 Renomeação de PDFs",
    'display_calc': "🧮 Calculadora Científica",
    'editor_header': "📝 Anotações",
    'editor_toolbar': "📝 Anotações",
    'entries_desl': "🔌 Desligamento Completo",
    'entry_boleto': ABA_BOLETO,
    'entry_caminho': "📄 Renomeação de PDFs",
    'entry_cep': ABA_CEP,
    'entry_chave': "🔑 Conferência de Chave (BETA)",
    'entry_cnpj': "🏢 Consulta de CNPJ",
    'entry_data1': "📅 Calculadora de Datas",
    'entry_data_fim': "📅 Calculadora de Datas",
    'entry_data_ini': "📅 Calculadora de Datas",
    'entry_destda_cnpj': ABA_DESTDA,
    'entry_dia_util': "📆 Prazos de Vencimento",
    'entry_dias': "📅 Calculadora de Datas",
    'entry_extenso': ABA_EXTENSO,
    'entry_hora_fim': "⏱️ Calculadora de Horas",
    'entry_hora_ini': "⏱️ Calculadora de Horas",
    'entry_img_alt': ABA_IMG_OTIM,
    'entry_img_kb': ABA_IMG_OTIM,
    'entry_img_larg': ABA_IMG_OTIM,
    'entry_login_senha': "🔐 Gerenciador de Senhas",
    'entry_pdf_senha_atual': ABA_PDF_SENHA,
    'entry_pdf_senha_conf': ABA_PDF_SENHA,
    'entry_pdf_senha_nova': ABA_PDF_SENHA,
    'entry_prazo_data': "📆 Prazos de Vencimento",
    'entry_prazo_desc': "📆 Prazos de Vencimento",
    'entry_qr_nome': "📱 Gerador de QR Code",
    'entry_senha': "🔐 Gerenciador de Senhas",
    'entry_titulo_nota': "📝 Anotações",
    'entry_titulo_senha': "🔐 Gerenciador de Senhas",
    'frame_center': "🔌 Desligamento Completo",
    'frame_logins_extras': "🔐 Gerenciador de Senhas",
    'frame_res_box': "⏱️ Calculadora de Horas",
    'frame_slots_scroll': "⏱️ Calculadora de Horas",
    'imagens_pdf': "📑 Juntar Imagens em PDF",
    'ip_dados': ABA_IP,
    'lbl_alarmes_status': ABA_ALARMES,
    'lbl_ano_hoje': ABA_ANO,
    'lbl_boleto_status': ABA_BOLETO,
    'lbl_cnae_status': ABA_CNAE_LOTE,
    'lbl_datas_nota': "📝 Anotações",
    'lbl_desc_compressao': "📉 Comprimir PDF",
    'lbl_desl_aviso': "🔌 Desligamento Completo",
    'lbl_desl_status': "🔌 Desligamento Completo",
    'lbl_dia_util': "📆 Prazos de Vencimento",
    'lbl_img_otim': ABA_IMG_OTIM,
    'lbl_ip_status': ABA_IP,
    'lbl_novidades_atualizacao': ABA_CONFIG,
    'lbl_qr_preview': "📱 Gerador de QR Code",
    'lbl_qualidade_img': ABA_IMG_OTIM,
    'lbl_res_data_add': "📅 Calculadora de Datas",
    'lbl_res_data_diff': "📅 Calculadora de Datas",
    'lbl_res_horas_diff': "⏱️ Calculadora de Horas",
    'lbl_salario_info': ABA_SALARIO,
    'lbl_salario_status': ABA_SALARIO,
    'lbl_salario_valor': ABA_SALARIO,
    'lbl_soma_total': "⏱️ Calculadora de Horas",
    'lbl_status_atualizacao': ABA_CONFIG,
    'lbl_status_cep': ABA_CEP,
    'lbl_status_chave': "🔑 Conferência de Chave (BETA)",
    'lbl_status_cnpj': "🏢 Consulta de CNPJ",
    'lbl_status_extenso': ABA_EXTENSO,
    'lbl_status_img_otim': ABA_IMG_OTIM,
    'lbl_status_lote': ABA_CNPJ_LOTE,
    'lbls_contador': "🔤 Contador de Caracteres",
    'itens_extras': "🔐 Gerenciador de Senhas",
    'btns_add_extras': "🔐 Gerenciador de Senhas",
    'menu_pasta_senha': "🔐 Gerenciador de Senhas",
    'menu_pasta_nota': "📝 Anotações",
    'lote_linhas': ABA_CNPJ_LOTE,
    'nfe_dados_extraidos': "🧾 Leitor de NF-e (BETA)",
    'nfse_campos': "📜 Leitor de NFS-e/CT-e (BETA)",
    'nfse_modo_todos': "📜 Leitor de NFS-e/CT-e (BETA)",
    'nfse_resumo': "📜 Leitor de NFS-e/CT-e (BETA)",
    'nota_atual_id': "📝 Anotações",
    'notas_data': "📝 Anotações",
    'notas_editor': "📝 Anotações",
    'notas_paned': "📝 Anotações",
    'notas_sidebar': "📝 Anotações",
    'opt_img_formato': ABA_IMG_OTIM,
    'org_paginas': "🔄 Editar Páginas de PDF (BETA)",
    'org_unir': "✂️ Unir e Separar PDFs",
    'overlay_senhas': "🔐 Gerenciador de Senhas",
    'rodape_desligamento': "🔌 Desligamento Completo",
    'salario_tabela': ABA_SALARIO,
    'scroll_alarmes': ABA_ALARMES,
    'scroll_boleto': ABA_BOLETO,
    'scroll_cep': ABA_CEP,
    'scroll_cnpj': "🏢 Consulta de CNPJ",
    'scroll_imagens_pdf': "📑 Juntar Imagens em PDF",
    'scroll_ip': ABA_IP,
    'scroll_lista_notas': "📝 Anotações",
    'scroll_lista_senhas': "🔐 Gerenciador de Senhas",
    'scroll_prazos': "📆 Prazos de Vencimento",
    'scroll_ren': "📄 Renomeação de PDFs",
    'scroll_salario': ABA_SALARIO,
    'scroll_simbolos': "🎨 Símbolos para Copiar",
    'seg_compressao': "📉 Comprimir PDF",
    'seg_extenso': ABA_EXTENSO,
    'seg_fonte': ABA_CONFIG,
    'seg_fonte_cnpj': "🏢 Consulta de CNPJ",
    'seg_tema': ABA_CONFIG,
    'senha_atual_id': "🔐 Gerenciador de Senhas",
    'senha_visivel': "🔐 Gerenciador de Senhas",
    'simbolos_botoes': "🎨 Símbolos para Copiar",
    'slider_qualidade_img': ABA_IMG_OTIM,
    'slots_container': "⏱️ Calculadora de Horas",
    'slots_horas': "⏱️ Calculadora de Horas",
    'sw_inicio_windows': ABA_CONFIG,
    'sw_verificar_auto': ABA_CONFIG,
    'textbox_chave': "🔑 Conferência de Chave (BETA)",
    'textbox_conteudo_nota': "📝 Anotações",
    'textbox_destda': ABA_DESTDA,
    'textbox_nfe': "🧾 Leitor de NF-e (BETA)",
    'textbox_nfse': "📜 Leitor de NFS-e/CT-e (BETA)",
    'txt_cnae_entrada': ABA_CNAE_LOTE,
    'txt_cnae_saida': ABA_CNAE_LOTE,
    'txt_contador': "🔤 Contador de Caracteres",
    'txt_extenso': ABA_EXTENSO,
    'txt_lote': ABA_CNPJ_LOTE,
    'txt_objeto_entrada': ABA_OBJETO_SOCIAL,
    'txt_objeto_saida': ABA_OBJETO_SOCIAL,
    'lbl_objeto_status': ABA_OBJETO_SOCIAL,
    'txt_lote_resultado': ABA_CNPJ_LOTE,
    'txt_qr': "📱 Gerador de QR Code",
    'var_a4_pdf': "📑 Juntar Imagens em PDF",
    'var_avisar_prazos': "📆 Prazos de Vencimento",
    'var_fac_prazos': "📆 Prazos de Vencimento",
}


class OrganizadorPDFs:
    """Cartões com miniatura da 1ª página, arrastar para reordenar, girar e ver o PDF. Usado em 'Unir PDFs' e em 'Editar Páginas de PDF'."""
    def __init__(self, app, pai, titulo="ORGANIZAR E JUNTAR PDFs", texto_juntar="Juntar PDFs", ao_selecionar=None):
        self.app = app
        self.titulo = titulo
        self.texto_juntar = texto_juntar
        self.ao_selecionar = ao_selecionar
        self.org_sel = None
        self._montar(pai)

    def _notificar(self):
        if self.ao_selecionar:
            self.ao_selecionar()

    def _org_selecionado(self):
        if self.org_sel is not None and 0 <= self.org_sel < len(self.org_pdfs):
            return self.org_pdfs[self.org_sel]
        return None

    def _montar(self, aba):
        self.org_pdfs = []      # cada item: caminho, nome, tamanho, paginas, rot (graus), thumb (imagem PIL da 1ª página)
        self._org_cards = []
        self._org_imgs = []
        self._org_drag = None
        self._org_cols = 0
        self._org_agendado = None

        topo = ctk.CTkFrame(aba, fg_color="transparent")
        topo.pack(fill="x", padx=15, pady=(12, 2))
        ctk.CTkLabel(topo, text=self.titulo, font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(side="left")
        ctk.CTkButton(topo, text="Limpar", width=80, height=34, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", font=_f("Montserrat", 12, "bold"), command=self._org_limpar).pack(side="right")
        ctk.CTkButton(topo, text="A–Z", width=60, height=34, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", font=_f("Montserrat", 12, "bold"), command=self._org_ordenar_az).pack(side="right", padx=(0, 6))
        ctk.CTkButton(topo, text="+ Adicionar PDFs", width=150, height=34, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self._org_adicionar).pack(side="right", padx=(0, 6))

        self.lbl_org_info = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE)
        self.lbl_org_info.pack(anchor="w", padx=17)

        self.scroll_org = ctk.CTkScrollableFrame(aba, height=320, fg_color=_C("#262626"), corner_radius=12)
        self.scroll_org.pack(fill="x", padx=15, pady=8)
        self.scroll_org.bind("<Configure>", self._org_ao_redimensionar)

        ctk.CTkButton(aba, text=self.texto_juntar, height=40, font=_f("Montserrat", 12, "bold"), command=self._org_juntar, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(fill="x", padx=15, pady=(0, 15))
        self._org_renderizar()

    def _org_carregar(self, caminho):
        leitor = PdfReader(caminho)
        if leitor.is_encrypted and not leitor.decrypt(""):
            raise ValueError("O PDF está protegido por senha.")
        try:
            thumb = self.app._pdf_pagina_imagem(caminho, 0, 0.4)
        except Exception:
            thumb = None
        return {"caminho": caminho, "nome": os.path.basename(caminho), "tamanho": os.path.getsize(caminho),
                "paginas": len(leitor.pages), "rot": 0, "thumb": thumb}

    def _org_adicionar(self):
        arquivos = filedialog.askopenfilenames(title="Selecione os PDFs", filetypes=[("Arquivos PDF", "*.pdf")])
        if not arquivos:
            return
        falhas = []
        try:
            self.app.configure(cursor="watch")
            self.app.update_idletasks()
            for caminho in arquivos:
                try:
                    self.org_pdfs.append(self._org_carregar(caminho))
                except Exception as e:
                    falhas.append(f"{os.path.basename(caminho)}: {e}")
        finally:
            self.app.configure(cursor="")
        self._org_renderizar()
        if falhas:
            messagebox.showerror("Erro", "Não foi possível abrir:\n\n" + "\n".join(falhas))

    def _org_limpar(self):
        self.org_pdfs = []
        self.org_sel = None
        self._org_renderizar()

    def _org_ordenar_az(self):
        escolhido = self._org_selecionado()
        self.org_pdfs.sort(key=lambda it: self.app._chave_natural(it["nome"]))
        if escolhido is not None:
            self.org_sel = next((k for k, it in enumerate(self.org_pdfs) if it is escolhido), None)
        self._org_renderizar()

    def _org_girar(self, i):
        self.org_pdfs[i]["rot"] = (self.org_pdfs[i]["rot"] + 90) % 360
        self._org_renderizar()

    def _org_remover(self, i):
        del self.org_pdfs[i]
        if self.org_sel == i:
            self.org_sel = None
        elif self.org_sel is not None and self.org_sel > i:
            self.org_sel -= 1
        self._org_renderizar()

    def _org_calc_colunas(self):
        largura = self.scroll_org.winfo_width()
        if largura < 100:
            return 3
        return max(1, (largura - 30) // 200)

    def _org_ao_redimensionar(self, _evento=None):
        if self._org_agendado:
            self.app.after_cancel(self._org_agendado)
        self._org_agendado = self.app.after(150, self._org_reflow)

    def _org_reflow(self):
        self._org_agendado = None
        if self._org_calc_colunas() != self._org_cols and self.org_pdfs:
            self._org_renderizar()

    def _org_renderizar(self):
        for w in self.scroll_org.winfo_children():
            w.destroy()
        self._org_cards = []
        self._org_imgs = []
        if self.org_sel is not None and self.org_sel >= len(self.org_pdfs):
            self.org_sel = None
        if self.org_sel is None and self.org_pdfs:
            self.org_sel = 0  # seleciona o primeiro automaticamente
        self._notificar()
        total_pag = sum(it["paginas"] for it in self.org_pdfs)
        self.lbl_org_info.configure(text=(f"{len(self.org_pdfs)} arquivo(s) • {total_pag} página(s) no total. Clique para selecionar e arraste para mudar a ordem." if self.org_pdfs else ""))
        if not self.org_pdfs:
            ctk.CTkLabel(self.scroll_org, text="Nenhum PDF adicionado ainda.\nClique em “+ Adicionar PDFs”.", font=_f("Montserrat", 12, "italic"), text_color=COLOR_SUBTITLE).pack(pady=40)
            return
        cols = self._org_cols = self._org_calc_colunas()
        for i, item in enumerate(self.org_pdfs):
            card = ctk.CTkFrame(self.scroll_org, width=180, height=262, fg_color=_C("#1A1A1A"), corner_radius=10, border_width=2, border_color=(COLOR_VITA_BLUE if i == self.org_sel else _C("#1A1A1A")))
            card.grid(row=i // cols, column=i % cols, padx=8, pady=8)
            card.pack_propagate(False)
            self._org_cards.append(card)

            acoes = ctk.CTkFrame(card, fg_color="transparent")
            acoes.pack(fill="x", padx=4, pady=(4, 0))
            ctk.CTkButton(acoes, text="✖", width=28, height=26, fg_color="transparent", hover_color=COLOR_DANGER, text_color=COLOR_ACCENT, command=lambda i=i: self._org_remover(i)).pack(side="right")
            ctk.CTkButton(acoes, text="↻", width=28, height=26, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=i: self._org_girar(i)).pack(side="right")
            ctk.CTkButton(acoes, text="🔍", width=28, height=26, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=i: self._org_ver(i)).pack(side="right")

            if item["thumb"] is not None:
                img = item["thumb"].rotate(-item["rot"], expand=True) if item["rot"] else item["thumb"].copy()
                img.thumbnail((150, 160))
                ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=img.size)
                self._org_imgs.append(ctk_img)
                miniatura = ctk.CTkLabel(card, text="", image=ctk_img)
            else:
                miniatura = ctk.CTkLabel(card, text="📄", font=_f("Segoe UI Emoji", 48), text_color=COLOR_SUBTITLE)
            miniatura.pack(pady=(4, 2), expand=True)

            nome = item["nome"] if len(item["nome"]) <= 22 else item["nome"][:19] + "..."
            lbl_nome = ctk.CTkLabel(card, text=nome, font=_f("Montserrat", 11, "bold"), text_color=COLOR_ACCENT)
            lbl_nome.pack()
            lbl_info = ctk.CTkLabel(card, text=f"{_fmt_tamanho(item['tamanho'])} • {item['paginas']} pág.", font=_f("Montserrat", 10), text_color=COLOR_SUBTITLE)
            lbl_info.pack(pady=(0, 8))

            for w in (card, miniatura, lbl_nome, lbl_info):
                w.bind("<ButtonPress-1>", lambda e, i=i: self._org_press(e, i), add="+")
                w.bind("<B1-Motion>", self._org_motion, add="+")
                w.bind("<ButtonRelease-1>", self._org_release, add="+")

    def _org_indice_em(self, x_root, y_root):
        for idx, card in enumerate(self._org_cards):
            try:
                x0, y0 = card.winfo_rootx(), card.winfo_rooty()
                if x0 <= x_root <= x0 + card.winfo_width() and y0 <= y_root <= y0 + card.winfo_height():
                    return idx
            except Exception:
                pass
        return None

    def _org_destacar(self, alvo):
        for idx, card in enumerate(self._org_cards):
            try:
                card.configure(border_color=COLOR_ACCENT if idx == alvo else (COLOR_VITA_BLUE if idx == self.org_sel else _C("#1A1A1A")))
            except Exception:
                pass

    def _org_press(self, evento, i):
        self._org_drag = {"i": i, "x": evento.x_root, "y": evento.y_root, "ativo": False}

    def _org_motion(self, evento):
        d = self._org_drag
        if not d:
            return
        if not d["ativo"] and abs(evento.x_root - d["x"]) + abs(evento.y_root - d["y"]) > 8:
            d["ativo"] = True
            self.app.configure(cursor="fleur")
        if d["ativo"]:
            self._org_destacar(self._org_indice_em(evento.x_root, evento.y_root))

    def _org_release(self, evento):
        d, self._org_drag = self._org_drag, None
        self.app.configure(cursor="")
        if not d:
            return
        if not d["ativo"]:  # clique simples: seleciona o PDF
            self.org_sel = d["i"]
            self._org_destacar(None)
            self._notificar()
            return
        alvo = self._org_indice_em(evento.x_root, evento.y_root)
        self._org_destacar(None)
        if alvo is not None and alvo != d["i"]:
            self.org_pdfs.insert(alvo, self.org_pdfs.pop(d["i"]))
            self.org_sel = alvo
            self.app.after(10, self._org_renderizar)

    def _org_ver(self, i):
        item = self.org_pdfs[i]
        janela = ctk.CTkToplevel(self.app)
        janela.title(item["nome"])
        janela.geometry("640x780")
        janela.transient(self.app)
        estado = {"p": 0}
        lbl_img = ctk.CTkLabel(janela, text="")
        lbl_img.pack(expand=True, fill="both", padx=10, pady=(10, 4))
        barra = ctk.CTkFrame(janela, fg_color="transparent")
        barra.pack(pady=(0, 12))
        lbl_pag = ctk.CTkLabel(barra, text="", font=_f("Montserrat", 12, "bold"), text_color=COLOR_ACCENT, width=140)

        def mostrar():
            try:
                pil = self.app._pdf_pagina_imagem(item["caminho"], estado["p"], 1.4)
            except Exception as e:
                messagebox.showerror("Erro", f"Não foi possível exibir a página:\n{e}")
                return
            if item["rot"]:
                pil = pil.rotate(-item["rot"], expand=True)
            pil.thumbnail((600, 680))
            img = ctk.CTkImage(light_image=pil, dark_image=pil, size=pil.size)
            lbl_img.configure(image=img)
            lbl_img.image = img
            lbl_pag.configure(text=f"Página {estado['p'] + 1} de {item['paginas']}")

        def mudar(delta):
            novo = estado["p"] + delta
            if 0 <= novo < item["paginas"]:
                estado["p"] = novo
                mostrar()

        ctk.CTkButton(barra, text="◀", width=40, fg_color=COLOR_VITA_BLUE, command=lambda: mudar(-1)).pack(side="left")
        lbl_pag.pack(side="left", padx=8)
        ctk.CTkButton(barra, text="▶", width=40, fg_color=COLOR_VITA_BLUE, command=lambda: mudar(1)).pack(side="left")
        mostrar()
        janela.after(150, janela.lift)

    def _org_juntar(self):
        if len(self.org_pdfs) < 2:
            messagebox.showwarning("Atenção", "Adicione pelo menos 2 PDFs para juntar.")
            return
        base = os.path.dirname(self.org_pdfs[0]["caminho"])
        saida = filedialog.asksaveasfilename(title="Salvar PDF unido como...", initialdir=base, initialfile="pdfs_unidos.pdf", defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not saida:
            return
        if os.path.abspath(saida) in {os.path.abspath(it["caminho"]) for it in self.org_pdfs}:
            messagebox.showwarning("Atenção", "Escolha um nome diferente dos arquivos que estão sendo unidos.")
            return
        try:
            self.app.configure(cursor="watch")
            self.app.update_idletasks()
            writer = PdfWriter()
            for item in self.org_pdfs:
                leitor = PdfReader(item["caminho"])
                if leitor.is_encrypted:
                    leitor.decrypt("")
                for pagina in leitor.pages:
                    if item["rot"]:
                        pagina.rotate(item["rot"])
                    writer.add_page(pagina)
            with open(saida, "wb") as f:
                writer.write(f)
            messagebox.showinfo("Sucesso", f"{len(self.org_pdfs)} PDFs juntados com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao juntar os PDFs:\n{e}")
        finally:
            self.app.configure(cursor="")


GRUPOS_MENU = [
    ("Utilitários", ["📝 Anotações", "🔐 Gerenciador de Senhas", "🔤 Contador de Caracteres", "📆 Prazos de Vencimento", "🎨 Símbolos para Copiar", "🏢 Consulta de CNPJ", ABA_CEP, ABA_IP, ABA_ANO, ABA_SALARIO, ABA_BOLETO, ABA_ALARMES]),
    ("Automatizadores", ["📄 Renomeação de PDFs", "📱 Gerador de QR Code", ABA_CNPJ_LOTE, ABA_CNAE_LOTE, ABA_OBJETO_SOCIAL, ABA_EXTENSO]),
    ("Calculadoras", ["🧮 Calculadora Científica", "💯 Calculadora de Percentuais", "⏱️ Calculadora de Horas", "📅 Calculadora de Datas"]),
    ("Arquivos", ["✂️ Unir e Separar PDFs", "📉 Comprimir PDF", "📑 Juntar Imagens em PDF", "🔄 Editar Páginas de PDF (BETA)", "🖼️ Conversor entre PDF e Imagens", "🔁 Conversor entre Imagens", "📊 XML ou CSV para Excel (BETA)", ABA_IMG_OTIM, ABA_PDF_SENHA]),
    ("Fiscal", ["🧾 Leitor de NF-e (BETA)", "📜 Leitor de NFS-e/CT-e (BETA)", "🔑 Conferência de Chave (BETA)", ABA_DESTDA]),
    ("Sistema", [ABA_CONFIG, "🔌 Desligamento Completo"]),
]

# O que cada função oferece (aparece na aba Bem-vindo, logo abaixo do nome de cada função).
DESCRICOES_FUNCOES = {
    "📝 Anotações": ["Várias anotações com título, organizadas em pastas", "Negrito, itálico, sublinhado, listas e caixinhas de tarefas", "Imprime a anotação com todas as formatações"],
    "🔐 Gerenciador de Senhas": ["Guarda logins, senhas e textos avulsos em blocos, organizados em pastas", "Senha mestra com recuperação e bloqueio automático", "Botão de olhinho para ver a senha que está sendo digitada"],
    "🔤 Contador de Caracteres": ["Conta caracteres e palavras do texto digitado ou colado, na hora"],
    "📆 Prazos de Vencimento": ["Calcula prazos e datas de vencimento, com dias úteis"],
    "🎨 Símbolos para Copiar": ["Símbolos diversos para copiar e colar com um clique"],
    "🏢 Consulta de CNPJ": ["Consulta dados públicos do CNPJ, com duas formas de consulta (Invertexto e BrasilAPI)"],
    ABA_CEP: ["Busca o endereço completo pelo CEP"],
    ABA_IP: ["Mostra sua localização aproximada, dados técnicos da localização e o tipo de conexão", "Disponibiliza a bandeira do país para download em “.svg” e “.png”"],
    ABA_ANO: ["Mostra o dia, a semana e a estação do ano em andamento"],
    ABA_SALARIO: ["Mostra o valor do salário mínimo"],
    ABA_BOLETO: ["Lê a linha digitável ou o código de barras do boleto, sem precisar de internet"],
    ABA_ALARMES: ["Alarmes agendados no Windows, que tocam até com o app fechado", "Sons do Windows ou sons próprios (WAV, MP3, WMA e M4A)", "Adiar por 5 ou 10 minutos"],
    "📄 Renomeação de PDFs": ["Renomeia PDFs em lote (feito para o Setor de RH)"],
    "📱 Gerador de QR Code": ["Gera o QR Code de um conteúdo, com prévia, e salva a imagem"],
    ABA_CNPJ_LOTE: ["Confere uma lista de CNPJs de uma vez"],
    ABA_CNAE_LOTE: ["Mostra o Anexo, a alíquota e se o Simples Nacional permite cada CNAE"],
    ABA_OBJETO_SOCIAL: ["Transforma a lista de CNAEs em só os nomes das atividades, sem números, sem acentos e separados por “ - ”"],
    ABA_EXTENSO: ["Escreve números e valores por extenso"],
    "🧮 Calculadora Científica": ["Calculadora com funções científicas"],
    "💯 Calculadora de Percentuais": ["Calcula percentuais a partir de dois valores"],
    "⏱️ Calculadora de Horas": ["Cálculos com horas"],
    "📅 Calculadora de Datas": ["Cálculos com datas"],
    "✂️ Unir e Separar PDFs": ["Une vários PDFs em um só", "Separa um PDF página por página"],
    "📉 Comprimir PDF": ["Reduz o tamanho do PDF, com níveis de compressão"],
    "📑 Juntar Imagens em PDF": ["Junta várias imagens em um único PDF, com a ordem que você escolher"],
    "🔄 Editar Páginas de PDF (BETA)": ["Mostra todas as páginas de um PDF para girar, excluir, reordenar e extrair", "Salva o PDF editado"],
    "🖼️ Conversor entre PDF e Imagens": ["Converte cada página de um PDF em imagem", "Junta imagens (JPG/PNG) em um PDF"],
    "🔁 Conversor entre Imagens": ["Converte PNG em JPG e JPG em PNG"],
    "📊 XML ou CSV para Excel (BETA)": ["Converte arquivos XML ou CSV em planilha do Excel"],
    ABA_IMG_OTIM: ["Reduz o peso e o tamanho de fotos e imagens (JPG, PNG, WEBP, BMP), sem alterar os originais"],
    ABA_PDF_SENHA: ["Protege um PDF com senha", "Remove a senha de um PDF, desde que você a conheça"],
    "🧾 Leitor de NF-e (BETA)": ["Lê o XML da NF-e e mostra os dados da nota"],
    "📜 Leitor de NFS-e/CT-e (BETA)": ["Lê o XML de NFS-e (padrão nacional ou ABRASF) e de CT-e"],
    "🔑 Conferência de Chave (BETA)": ["Confere a chave de acesso de 44 caracteres (dígito verificador, UF, emissão, CNPJ, modelo, série e número)"],
    ABA_DESTDA: ["Planilha de apoio da DeSTDA: ICMS-ST e DIFAL por UF a partir dos XMLs"],
    ABA_CONFIG: ["Tema claro/escuro e tamanho da fonte", "Verificador de atualizações e botão para baixar o instalador", "Opção de iniciar o app junto com o Windows"],
    "🔌 Desligamento Completo": ["Desliga o PC automaticamente, com agendamento por tempo", "Limpeza simples de arquivos temporários e da área de transferência"],
}


class EditorPaginasPDF:
    """Abre UM PDF e mostra todas as páginas dele: gira, exclui, reordena (arrastando) e extrai páginas, e salva o PDF editado."""
    def __init__(self, app, pai):
        self.app = app
        self.caminho = None
        self.total = 0
        self.paginas = []       # ordem atual: {"orig": índice original, "rot": giro extra em graus, "sel": selecionada}
        self._thumbs = {}       # índice original -> imagem PIL (miniatura)
        self._cards = []
        self._imgs = []
        self._drag = None
        self._cols = 0
        self._agendado = None
        self._fila_thumbs = []
        self._geracao = 0
        self._montar(pai)

    # ---------- tela ----------
    def _montar(self, aba):
        topo = ctk.CTkFrame(aba, fg_color="transparent")
        topo.pack(fill="x", padx=15, pady=(12, 2))
        ctk.CTkLabel(topo, text="EDITAR PÁGINAS DE PDF", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(side="left")
        ctk.CTkButton(topo, text="Fechar PDF", width=100, height=34, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", font=_f("Montserrat", 12, "bold"), command=self.fechar).pack(side="right")
        ctk.CTkButton(topo, text="Abrir PDF", width=110, height=34, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.abrir).pack(side="right", padx=(0, 6))

        self.lbl_info = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, anchor="w", justify="left", wraplength=640)
        self.lbl_info.pack(anchor="w", padx=17)

        barra = ctk.CTkFrame(aba, fg_color="transparent")
        barra.pack(fill="x", padx=15, pady=(6, 2))
        barra2 = ctk.CTkFrame(aba, fg_color="transparent")  # segunda linha: a primeira não comportava todos os botões
        barra2.pack(fill="x", padx=15, pady=(0, 2))
        estilo = dict(height=32, font=_f("Montserrat", 11, "bold"), fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT)
        self.botoes_selecao = []
        for texto, cmd, largura in (("↻ Girar", lambda: self.girar_selecionadas(90), 84), ("↺ Girar", lambda: self.girar_selecionadas(270), 84),
                                    ("Excluir", self.excluir_selecionadas, 76), ("Extrair", self.extrair_selecionadas, 76)):
            b = ctk.CTkButton(barra, text=texto, width=largura, command=cmd, **estilo)
            if texto == "Excluir":
                b.configure(fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color="white")
            b.pack(side="left", padx=(0, 6))
            self.botoes_selecao.append(b)
        ctk.CTkButton(barra2, text="Selecionar todas", width=120, command=lambda: self.selecionar(True), **estilo).pack(side="left", padx=(0, 6))
        ctk.CTkButton(barra2, text="Limpar seleção", width=110, command=lambda: self.selecionar(False), **estilo).pack(side="left", padx=(0, 6))
        ctk.CTkButton(barra2, text="Restaurar tudo", width=110, command=self.restaurar, **estilo).pack(side="left")

        linha_txt = ctk.CTkFrame(aba, fg_color="transparent")
        linha_txt.pack(fill="x", padx=15, pady=(2, 2))
        ctk.CTkLabel(linha_txt, text="Selecionar por número:", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(side="left")
        self.entry_sel = ctk.CTkEntry(linha_txt, width=170, height=30, fg_color=_C("#262626"), border_width=0, placeholder_text="ex.: 1-3, 5, 8-10")
        self.entry_sel.pack(side="left", padx=8)
        self.entry_sel.bind("<Return>", lambda e: self.selecionar_por_texto())
        ctk.CTkButton(linha_txt, text="Selecionar", width=90, command=self.selecionar_por_texto, **{**estilo, "height": 30}).pack(side="left")

        self.scroll = ctk.CTkScrollableFrame(aba, height=360, fg_color=_C("#262626"), corner_radius=12)
        self.scroll.pack(fill="x", padx=15, pady=8)
        self.scroll.bind("<Configure>", self._ao_redimensionar)

        self.btn_salvar = ctk.CTkButton(aba, text="Salvar PDF editado", height=40, font=_f("Montserrat", 12, "bold"), command=self.salvar, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE)
        self.btn_salvar.pack(fill="x", padx=15, pady=(0, 15))
        self._renderizar()

    # ---------- abrir / fechar / restaurar ----------
    def abrir(self):
        caminho = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("Arquivos PDF", "*.pdf")])
        if not caminho:
            return
        try:
            leitor = PdfReader(caminho)
            if leitor.is_encrypted and not leitor.decrypt(""):
                raise ValueError("O PDF está protegido por senha.")
            total = len(leitor.pages)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o PDF:\n{e}")
            return
        self.caminho, self.total = caminho, total
        self._thumbs = {}
        self.paginas = [{"orig": i, "rot": 0, "sel": False} for i in range(total)]
        self._renderizar()

    def fechar(self):
        self.caminho, self.total, self.paginas, self._thumbs = None, 0, [], {}
        self._renderizar()

    def restaurar(self):
        if not self.caminho:
            return
        self.paginas = [{"orig": i, "rot": 0, "sel": False} for i in range(self.total)]
        self._renderizar()

    # ---------- seleção e ações ----------
    def _marcadas(self):
        return [i for i, p in enumerate(self.paginas) if p["sel"]]

    def selecionar(self, valor):
        for p in self.paginas:
            p["sel"] = valor
        self._pintar_bordas()
        self._atualizar_info()

    def selecionar_por_texto(self):
        if not self.paginas:
            return
        try:
            indices = _parse_paginas(self.entry_sel.get().strip(), len(self.paginas))
        except ValueError as e:
            messagebox.showerror("Páginas inválidas", str(e))
            return
        for p in self.paginas:
            p["sel"] = False
        for i in indices:
            self.paginas[i]["sel"] = True
        self._pintar_bordas()
        self._atualizar_info()

    def girar_selecionadas(self, graus):
        marcadas = self._marcadas()
        if not marcadas:
            messagebox.showinfo("Girar", "Clique nas páginas para selecioná-las (ou use ↻ no próprio cartão).")
            return
        for i in marcadas:
            self.paginas[i]["rot"] = (self.paginas[i]["rot"] + graus) % 360
        self._renderizar()

    def _girar_uma(self, i, graus):
        self.paginas[i]["rot"] = (self.paginas[i]["rot"] + graus) % 360
        self._renderizar()

    def _excluir_uma(self, i):
        if len(self.paginas) <= 1:
            messagebox.showerror("Erro", "Não é possível excluir todas as páginas do PDF.")
            return
        del self.paginas[i]
        self._renderizar()

    def excluir_selecionadas(self):
        marcadas = self._marcadas()
        if not marcadas:
            messagebox.showinfo("Excluir", "Clique nas páginas para selecioná-las (ou use ✖ no próprio cartão).")
            return
        if len(marcadas) >= len(self.paginas):
            messagebox.showerror("Erro", "Não é possível excluir todas as páginas do PDF.")
            return
        self.paginas = [p for p in self.paginas if not p["sel"]]
        self._renderizar()

    def extrair_selecionadas(self):
        marcadas = self._marcadas()
        if not marcadas:
            messagebox.showinfo("Extrair", "Clique nas páginas que deseja extrair para um novo PDF.")
            return
        self._gravar([self.paginas[i] for i in marcadas], "extraido", f"{len(marcadas)} página(s) extraída(s) para o novo PDF.")

    def salvar(self):
        if not self.paginas:
            messagebox.showwarning("Atenção", "Abra um PDF primeiro.")
            return
        self._gravar(self.paginas, "editado", f"PDF salvo com {len(self.paginas)} página(s).")

    def _gravar(self, paginas, sufixo, resumo):
        if not self.caminho:
            return
        origem = self.caminho
        base = os.path.splitext(os.path.basename(origem))[0]
        saida = filedialog.asksaveasfilename(title="Salvar PDF como...", initialdir=os.path.dirname(origem), initialfile=f"{base}_{sufixo}.pdf", defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not saida:
            return
        if os.path.abspath(saida) == os.path.abspath(origem):
            messagebox.showwarning("Atenção", "Escolha um nome diferente do arquivo original para não sobrescrevê-lo.")
            return
        try:
            self.app.configure(cursor="watch")
            self.app.update_idletasks()
            leitor = PdfReader(origem)
            if leitor.is_encrypted:
                leitor.decrypt("")
            writer = PdfWriter()
            for p in paginas:
                pagina = leitor.pages[p["orig"]]
                if p["rot"]:
                    pagina.rotate(p["rot"])
                writer.add_page(pagina)
            with open(saida, "wb") as f:
                writer.write(f)
            messagebox.showinfo("Sucesso", resumo)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao processar o PDF:\n{e}")
        finally:
            self.app.configure(cursor="")

    # ---------- desenho dos cartões ----------
    def _atualizar_info(self):
        if not self.caminho:
            self.lbl_info.configure(text="")
            return
        self.lbl_info.configure(text=f"{os.path.basename(self.caminho)}  •  {len(self.paginas)} de {self.total} página(s)  •  {len(self._marcadas())} selecionada(s). Clique para selecionar e arraste para mudar a ordem.")

    def _calc_colunas(self):
        largura = self.scroll.winfo_width()
        if largura < 100:
            return 3
        return max(1, (largura - 30) // 150)

    def _ao_redimensionar(self, _evento=None):
        if self._agendado:
            self.app.after_cancel(self._agendado)
        self._agendado = self.app.after(150, self._reflow)

    def _reflow(self):
        self._agendado = None
        if self.paginas and self._calc_colunas() != self._cols:
            self._renderizar()

    def _imagem_do_cartao(self, pagina):
        pil = self._thumbs.get(pagina["orig"])
        if pil is None:
            return None
        img = pil.rotate(-pagina["rot"], expand=True) if pagina["rot"] else pil.copy()
        img.thumbnail((110, 130))
        return ctk.CTkImage(light_image=img, dark_image=img, size=img.size)

    def _renderizar(self):
        self._geracao += 1
        for w in self.scroll.winfo_children():
            w.destroy()
        self._cards, self._imgs, self._fila_thumbs = [], [], []
        self._atualizar_info()
        for b in self.botoes_selecao:
            b.configure(state="normal" if self.paginas else "disabled")
        self.btn_salvar.configure(state="normal" if self.paginas else "disabled")
        if not self.paginas:
            ctk.CTkLabel(self.scroll, text="Nenhum PDF aberto.\nClique em “Abrir PDF” para ver, girar, excluir,\nreordenar e extrair as páginas dele.", font=_f("Montserrat", 12, "italic"), text_color=COLOR_SUBTITLE).pack(pady=50)
            return
        cols = self._cols = self._calc_colunas()
        for i, pagina in enumerate(self.paginas):
            card = ctk.CTkFrame(self.scroll, width=138, height=214, fg_color=_C("#1A1A1A"), corner_radius=10, border_width=2, border_color=COLOR_VITA_BLUE if pagina["sel"] else _C("#1A1A1A"))
            card.grid(row=i // cols, column=i % cols, padx=6, pady=6)
            card.pack_propagate(False)
            self._cards.append(card)

            acoes = ctk.CTkFrame(card, fg_color="transparent")
            acoes.pack(fill="x", padx=2, pady=(3, 0))
            ctk.CTkButton(acoes, text="✖", width=26, height=24, fg_color="transparent", hover_color=COLOR_DANGER, text_color=COLOR_ACCENT, command=lambda i=i: self._excluir_uma(i)).pack(side="right")
            ctk.CTkButton(acoes, text="↻", width=26, height=24, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=i: self._girar_uma(i, 90)).pack(side="right")
            ctk.CTkButton(acoes, text="↺", width=26, height=24, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=i: self._girar_uma(i, 270)).pack(side="right")
            ctk.CTkButton(acoes, text="🔍", width=26, height=24, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=i: self._ver(i)).pack(side="right")

            img = self._imagem_do_cartao(pagina)
            if img is not None:
                self._imgs.append(img)
                miniatura = ctk.CTkLabel(card, text="", image=img)
            else:
                miniatura = ctk.CTkLabel(card, text="…", font=_f("Montserrat", 20), text_color=COLOR_SUBTITLE)
                self._fila_thumbs.append((i, pagina["orig"], miniatura))
            miniatura.pack(pady=(2, 2), expand=True)
            rot = f"  ({pagina['rot']}°)" if pagina["rot"] else ""
            lbl = ctk.CTkLabel(card, text=f"Pág. {pagina['orig'] + 1}{rot}", font=_f("Montserrat", 11, "bold"), text_color=COLOR_ACCENT)
            lbl.pack(pady=(0, 8))
            for w in (card, miniatura, lbl):
                w.bind("<ButtonPress-1>", lambda e, i=i: self._press(e, i), add="+")
                w.bind("<B1-Motion>", self._motion, add="+")
                w.bind("<ButtonRelease-1>", self._release, add="+")
        if self._fila_thumbs:
            geracao = self._geracao
            self.app.after(30, lambda: self._gerar_miniaturas(geracao))

    def _gerar_miniaturas(self, geracao):
        # Gera algumas miniaturas por vez para a tela não travar em PDFs grandes.
        if geracao != self._geracao or not self.caminho:
            return
        for _ in range(4):
            if not self._fila_thumbs:
                return
            idx, orig, rotulo = self._fila_thumbs.pop(0)
            try:
                self._thumbs[orig] = self.app._pdf_pagina_imagem(self.caminho, orig, 0.3)
                if idx < len(self.paginas) and self.paginas[idx]["orig"] == orig:
                    img = self._imagem_do_cartao(self.paginas[idx])
                    self._imgs.append(img)
                    rotulo.configure(image=img, text="")
            except Exception:
                try:
                    rotulo.configure(text="📄")
                except Exception:
                    pass
        if self._fila_thumbs:
            self.app.after(20, lambda: self._gerar_miniaturas(geracao))

    def _pintar_bordas(self, alvo=None):
        for idx, card in enumerate(self._cards):
            try:
                cor = COLOR_ACCENT if idx == alvo else (COLOR_VITA_BLUE if self.paginas[idx]["sel"] else _C("#1A1A1A"))
                card.configure(border_color=cor)
            except Exception:
                pass

    # ---------- clicar (seleciona) e arrastar (reordena) ----------
    def _indice_em(self, x_root, y_root):
        for idx, card in enumerate(self._cards):
            try:
                x0, y0 = card.winfo_rootx(), card.winfo_rooty()
                if x0 <= x_root <= x0 + card.winfo_width() and y0 <= y_root <= y0 + card.winfo_height():
                    return idx
            except Exception:
                pass
        return None

    def _press(self, evento, i):
        self._drag = {"i": i, "x": evento.x_root, "y": evento.y_root, "ativo": False}

    def _motion(self, evento):
        d = self._drag
        if not d:
            return
        if not d["ativo"] and abs(evento.x_root - d["x"]) + abs(evento.y_root - d["y"]) > 8:
            d["ativo"] = True
            self.app.configure(cursor="fleur")
        if d["ativo"]:
            self._pintar_bordas(self._indice_em(evento.x_root, evento.y_root))

    def _release(self, evento):
        d, self._drag = self._drag, None
        self.app.configure(cursor="")
        if not d:
            return
        if not d["ativo"]:  # clique simples: marca/desmarca a página
            self.paginas[d["i"]]["sel"] = not self.paginas[d["i"]]["sel"]
            self._pintar_bordas()
            self._atualizar_info()
            return
        alvo = self._indice_em(evento.x_root, evento.y_root)
        self._pintar_bordas()
        if alvo is not None and alvo != d["i"]:
            self.paginas.insert(alvo, self.paginas.pop(d["i"]))
            self.app.after(10, self._renderizar)

    def _ver(self, i):
        pagina = self.paginas[i]
        janela = ctk.CTkToplevel(self.app)
        janela.title(f"{os.path.basename(self.caminho)} — página {pagina['orig'] + 1}")
        janela.geometry("640x780")
        janela.transient(self.app)
        lbl_img = ctk.CTkLabel(janela, text="")
        lbl_img.pack(expand=True, fill="both", padx=10, pady=10)
        try:
            pil = self.app._pdf_pagina_imagem(self.caminho, pagina["orig"], 1.4)
            if pagina["rot"]:
                pil = pil.rotate(-pagina["rot"], expand=True)
            pil.thumbnail((600, 700))
            img = ctk.CTkImage(light_image=pil, dark_image=pil, size=pil.size)
            lbl_img.configure(image=img)
            lbl_img.image = img
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível exibir a página:\n{e}")
            janela.destroy()
            return
        janela.after(150, janela.lift)


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self._refrescar_tags = []  # funções que refazem as fontes das tags de texto quando o tamanho da fonte muda

        try:
            import ctypes
            myappid = 'vita.praticaon.central.1.0'
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(myappid)
        except Exception:
            pass

        self.title("Central Vita & PráticaOn")
        self.geometry("756x781")
        self.configure(fg_color=COLOR_BG)

        # Ícone da janela: tenta o ícone embutido no executável e, se não achar,
        # usa o ícone gravado pelo instalador. Aplicado após 300 ms para o
        # CustomTkinter não sobrescrever com o ícone padrão (pena azul).
        def _aplicar_icone():
            # Procura o ícone ao lado do .py, ao lado do .exe, na pasta Icons do instalador e na pasta atual.
            pastas = []
            try:
                pastas.append(os.path.dirname(os.path.abspath(__file__)))
            except NameError:
                pass
            pastas.append(os.path.dirname(os.path.abspath(sys.argv[0])))
            pastas.append(os.path.dirname(os.path.abspath(sys.executable)))
            nomes_icone = ("Central Vita e PráticaOn.ico", "computador.ico")
            candidatos = [obter_caminho_recurso(n) for n in nomes_icone]
            for pasta in pastas:
                for sub in ("", "Icons"):
                    base_ico = os.path.join(pasta, sub) if sub else pasta
                    candidatos.extend(os.path.join(base_ico, n) for n in nomes_icone)
                    try:  # se o nome for outro, usa o primeiro .ico da pasta
                        candidatos.extend(os.path.join(base_ico, n) for n in sorted(os.listdir(base_ico)) if n.lower().endswith(".ico"))
                    except OSError:
                        pass
            candidatos.append(r"C:\Program Files\Vita Contabilidade & PráticaOn Contábil\Central Vita e PráticaOn\Icons\Central Vita e PráticaOn.ico")
            # Pasta de instalação atual (Program Files (x86)): usa computador.ico ou, se o nome for outro, o primeiro .ico que achar.
            for base in (os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), os.environ.get("ProgramFiles", r"C:\Program Files")):
                pasta_inst = os.path.join(base, "Fábio - Vita e PráticaOn", "Central Vita & PráticaOn")
                candidatos.append(os.path.join(pasta_inst, "computador.ico"))
                try:
                    candidatos.extend(os.path.join(pasta_inst, n) for n in sorted(os.listdir(pasta_inst)) if n.lower().endswith(".ico"))
                except OSError:
                    pass
            icone_embutido = _gravar_icone_embutido()
            if icone_embutido:
                candidatos.insert(0, icone_embutido)  # o ícone embutido tem prioridade
            # Registro de diagnóstico: mostra quais caminhos foram testados e qual funcionou (pasta de dados do app, icone_log.txt).
            registro = [f"executavel: {sys.executable}", f"argv0: {sys.argv[0]}", f"empacotado (PyInstaller): {getattr(sys, 'frozen', False)}"]
            try:
                for caminho in candidatos:
                    if not os.path.exists(caminho):
                        continue
                    try:
                        self.iconbitmap(caminho)
                        registro.append(f"OK: {caminho}")
                        return
                    except Exception as e:
                        registro.append(f"FALHOU: {caminho} -> {e}")
                registro.append("Nenhum ícone encontrado. Caminhos testados:")
                registro.extend("  " + c for c in candidatos)
            finally:
                try:
                    with open(os.path.join(PASTA_APPDATA, "icone_log.txt"), "w", encoding="utf-8") as f:
                        f.write("\n".join(registro))
                except Exception:
                    pass

        self.after(300, _aplicar_icone)

        # --- CONTAINER PRINCIPAL ---
        self.main_container = ctk.CTkFrame(self, fg_color="transparent")
        self.main_container.pack(expand=True, fill="both")

        # --- BOTÃO MENU HAMBÚRGUER ---
        self.btn_menu = ctk.CTkButton(
            self.main_container, text="☰", width=40, height=40,
            font=_f("Montserrat", 22), fg_color="transparent", text_color=COLOR_ACCENT,
            hover_color=COLOR_HOVER, command=self.toggle_sidebar
        )
        self.btn_menu.place(x=15, y=15)

        self.header_frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        self.header_frame.pack(pady=(20, 15), fill="x", padx=60) 

        self.text_header_frame = ctk.CTkFrame(self.header_frame, fg_color="transparent")
        self.text_header_frame.pack(anchor="center")
        
        # Wi-Fi / Boas-vindas
        self.lbl_welcome = ctk.CTkLabel(self.text_header_frame, text="Bem-vindo(a) à Central ", font=_f("Fraunces 9pt Black Italic", 26), text_color=COLOR_ACCENT)
        self.lbl_welcome.pack(side="left")

        # Link Vita
        self.lbl_vita_link = ctk.CTkLabel(self.text_header_frame, text="Vita", font=_f("Fraunces 9pt Black Italic", 24), text_color=COLOR_VITA_BLUE, cursor="hand2")
        self.lbl_vita_link.pack(side="left")
        self.lbl_vita_link.bind("<Button-1>", lambda e: webbrowser.open("http://www.vitacontabil.com.br/"))

        # Conectivo E e PráticaOn
        self.lbl_and = ctk.CTkLabel(self.text_header_frame, text=" & ", font=_f("Fraunces 9pt Black Italic", 24), text_color=COLOR_ACCENT)
        self.lbl_and.pack(side="left")
        self.lbl_pratica = ctk.CTkLabel(self.text_header_frame, text="PráticaOn", font=_f("Fraunces 9pt Black Italic", 24), text_color=COLOR_VITA_BLUE, cursor="hand2")
        self.lbl_pratica.pack(side="left")
        self.lbl_pratica.bind("<Button-1>", lambda e: webbrowser.open("https://praticaoncontabil.com.br/"))
        self.lbl_punct = ctk.CTkLabel(self.text_header_frame, text="!", font=_f("Fraunces 9pt Black Italic", 24), text_color=COLOR_ACCENT)
        self.lbl_punct.pack(side="left")

        # --- NAVEGAÇÃO CUSTOMIZADA E ABAS ---
        self.abas_disponiveis = [
            "👋 Bem-Vindo",
            "📝 Anotações", 
            "🔐 Gerenciador de Senhas",
            "🎨 Símbolos para Copiar", 
            "📄 Renomeação de PDFs", 
            "🧮 Calculadora Científica",
            "⏱️ Calculadora de Horas",
            "📅 Calculadora de Datas",
            "✂️ Unir e Separar PDFs",
            "🖼️ Conversor entre PDF e Imagens",
            "🔁 Conversor entre Imagens",
            "📊 XML ou CSV para Excel (BETA)",
            "🧾 Leitor de NF-e (BETA)",
            "📉 Comprimir PDF",
            "📑 Juntar Imagens em PDF",
            "🔤 Contador de Caracteres",
            "💯 Calculadora de Percentuais",
            "📱 Gerador de QR Code",
            "📆 Prazos de Vencimento",
            "🏢 Consulta de CNPJ",
            ABA_CEP,
            ABA_CNPJ_LOTE,
            ABA_EXTENSO,
            ABA_IMG_OTIM,
            ABA_CONFIG,
            "🔄 Editar Páginas de PDF (BETA)",
            "📜 Leitor de NFS-e/CT-e (BETA)",
            "🔑 Conferência de Chave (BETA)",
            ABA_DESTDA,
            "🔌 Desligamento Completo",
            ABA_IP,
            ABA_ANO,
            ABA_SALARIO,
            ABA_BOLETO,
            ABA_PDF_SENHA,
            ABA_CNAE_LOTE,
            ABA_ALARMES,
            ABA_OBJETO_SOCIAL,
        ]
        self.aba_atual = "👋 Bem-Vindo"

        # Container para os conteúdos das abas
        self.content_container = ctk.CTkFrame(self.main_container, fg_color=COLOR_CARD, corner_radius=15)
        self.content_container.pack(expand=True, fill="both", padx=20, pady=(0, 10))

        # Dicionário de frames de conteúdo
        self.frames_conteudo = {}
        for nome_aba in self.abas_disponiveis:
            frame = ctk.CTkFrame(self.content_container, fg_color="transparent")
            self.frames_conteudo[nome_aba] = frame

        # Inicialização das Abas
        # Só a tela de Bem-Vindo é montada na abertura. Cada uma das outras é montada na primeira vez
        # que a pessoa a abre (veja _garantir_aba): é isso que faz o app abrir rápido.
        self.nota_atual_id = None   # o Desligamento Completo consulta estes dois, mesmo que as abas nunca sejam abertas
        self.senha_atual_id = None
        self._lazy_ativo = False
        self._abas_pendentes = {
            "📝 Anotações": self.setup_aba_notas,
            "🔐 Gerenciador de Senhas": self.setup_aba_senhas,
            "🔤 Contador de Caracteres": self.setup_aba_contador,
            "💯 Calculadora de Percentuais": self.setup_aba_percentuais,
            "📉 Comprimir PDF": self.setup_aba_comprimir_pdf,
            "📑 Juntar Imagens em PDF": self.setup_aba_juntar_imagens,
            "📱 Gerador de QR Code": self.setup_aba_qrcode,
            "📄 Renomeação de PDFs": self.setup_aba_renomeacao,
            "🎨 Símbolos para Copiar": self.setup_aba_simbolos,
            "🧮 Calculadora Científica": self.setup_aba_calculadora,
            "⏱️ Calculadora de Horas": self.setup_aba_horas,
            "📅 Calculadora de Datas": self.setup_aba_datas,
            "✂️ Unir e Separar PDFs": self.setup_aba_pdf_tools,
            "🖼️ Conversor entre PDF e Imagens": self.setup_aba_pdf_imagem,
            "🔁 Conversor entre Imagens": self.setup_aba_png_jpg,
            "📊 XML ou CSV para Excel (BETA)": self.setup_aba_xml_csv_excel,
            "🧾 Leitor de NF-e (BETA)": self.setup_aba_nfe,
            "📜 Leitor de NFS-e/CT-e (BETA)": self.setup_aba_nfse_cte,
            "🔑 Conferência de Chave (BETA)": self.setup_aba_chave_nfe,
            ABA_DESTDA: self.setup_aba_destda,
            "📆 Prazos de Vencimento": self.setup_aba_prazos,
            "🏢 Consulta de CNPJ": self.setup_aba_cnpj,
            ABA_CEP: self.setup_aba_cep,
            ABA_CNPJ_LOTE: self.setup_aba_cnpj_lote,
            ABA_EXTENSO: self.setup_aba_extenso,
            ABA_IMG_OTIM: self.setup_aba_imagens_otimizar,
            ABA_CONFIG: self.setup_aba_config,
            "🔄 Editar Páginas de PDF (BETA)": self.setup_aba_paginas_pdf,
            "🔌 Desligamento Completo": self.setup_aba_desligamento,
            ABA_IP: self.setup_aba_ip,
            ABA_ANO: self.setup_aba_ano,
            ABA_SALARIO: self.setup_aba_salario,
            ABA_BOLETO: self.setup_aba_boleto,
            ABA_PDF_SENHA: self.setup_aba_pdf_senha,
            ABA_CNAE_LOTE: self.setup_aba_cnae_lote,
            ABA_ALARMES: self.setup_aba_alarmes,
            ABA_OBJETO_SOCIAL: self.setup_aba_objeto_social,
        }
        self.setup_aba_bem_vindo()
        self.after_idle(lambda: setattr(self, "_lazy_ativo", True))
        if CONFIG["verificar_atualizacoes"]:
            self.after(3000, lambda: self.verificar_atualizacao(silencioso=True))
        self.after(1200, lambda: self._garantir_aba("📆 Prazos de Vencimento"))  # o aviso de prazos ao abrir depende desta aba
        self.after(3000, self._reparar_inicio_windows)
        self.after(4000, self._alarmes_reparar)
        if (CONFIG.get("desligamento_alvo") or 0) > time.time():  # há desligamento agendado: retoma a contagem
            self.after(1500, lambda: self._garantir_aba("🔌 Desligamento Completo"))

        self.selecionar_aba(self.aba_atual)

        # --- FOOTER ---
        self.footer_frame = ctk.CTkFrame(self.main_container, fg_color="transparent")
        self.footer_frame.pack(side="bottom", fill="x", pady=(5, 18), padx=20)
        self.footer = ctk.CTkLabel(self.footer_frame, text="© Fábio, Gemini e Claude | Vita Contabilidade & PráticaOn Contábil", font=_f("Montserrat", 12, "bold"), text_color=_C("#333333"))
        self.footer.pack(anchor="center")

        # --- BOTÃO "?" ---
        self.btn_sobre = ctk.CTkLabel(self, text="?", font=_f("Montserrat", 18, "bold"), text_color=_C("#FFFFFF"), cursor="hand2")
        self.btn_sobre.place(relx=1.0, rely=0.0, x=-30, y=25, anchor="ne")
        self.btn_sobre.bind("<Enter>", lambda e: self.btn_sobre.configure(text_color=_C("#808080")))
        self.btn_sobre.bind("<Leave>", lambda e: self.btn_sobre.configure(text_color=_C("#FFFFFF")))
        self.btn_sobre.bind("<Button-1>", lambda e: self.mostrar_overlay_sobre())

        self.overlay_frame = None

        # --- SIDEBAR (MENU) ---
        # O frame externo continua fixo (não rola) e é só quem tem a borda e o botão de
        # fechar, sempre visível no topo. Todo o conteúdo (título + grupos de botões) fica
        # dentro de um CTkScrollableFrame interno, que ganha uma barra de rolagem sozinho
        # quando os itens não cabem na altura da tela -- foi isso que resolvia não dar
        # pra descer e ver as últimas funções do menu.
        self.sidebar_frame = ctk.CTkFrame(self, width=340, corner_radius=0, fg_color=_C("#121212"), border_width=1, border_color=_C("#2D2D2D"))
        self.sidebar_visible = False

        # Botão Fechar colocado exatamente sobre o botão hambúrguer
        self.btn_close_sidebar = ctk.CTkButton(
            self.sidebar_frame, text="✖", width=40, height=40, 
            font=_f("Montserrat", 16), fg_color="transparent", text_color=COLOR_ACCENT, 
            hover_color=COLOR_DANGER, command=self.toggle_sidebar
        )
        self.btn_close_sidebar.place(x=15, y=15)

        # LARGURA_ITEM_MENU: usada tanto no CTkScrollableFrame quanto em cada botão/item.
        # O CustomTkinter não redimensiona sozinho a largura "de desenho" desses widgets
        # (ela fica presa no padrão da biblioteca -- 200px no scrollable frame, 140px no
        # botão -- mesmo que o "pack(fill='x')" estique fisicamente o widget). Por isso
        # alargar só o sidebar_frame não bastava: era preciso dizer explicitamente a
        # largura de cada um deles.
        LARGURA_ITEM_MENU = 300

        self.sidebar_scroll = ctk.CTkScrollableFrame(self.sidebar_frame, width=LARGURA_ITEM_MENU, fg_color="transparent", corner_radius=0)
        self.sidebar_scroll.pack(fill="both", expand=True, padx=0, pady=(60, 10))

        ctk.CTkLabel(self.sidebar_scroll, text="Menu de Funções", font=_f("Fraunces 9pt Black Italic", 24), text_color=COLOR_HOVER_WHITE).pack(pady=(5, 20))

        # Ícones "problemáticos" que o Tk insiste em desenhar com uma fonte de texto
        # simples em vez do emoji colorido, criando aquele espaço enorme entre o ícone
        # e o nome (mesmo caso da tesourinha "✂️"). Para esses, separamos o ícone do
        # texto em dois labels, cada um na sua fonte, e juntamos como se fosse um botão só.
        ICONES_EMOJI_SEPARADO = ("✂️ Unir e Separar PDFs", "🖼️ Conversor entre PDF e Imagens")

        def _adicionar_item_sidebar(nome_aba):
            if nome_aba in ICONES_EMOJI_SEPARADO:
                icone, texto = nome_aba.split(" ", 1)

                item_aba = ctk.CTkFrame(self.sidebar_scroll, fg_color="transparent", width=LARGURA_ITEM_MENU, height=40)
                item_aba.pack(fill="x", padx=15, pady=2)
                item_aba.pack_propagate(False)

                lbl_icone = ctk.CTkLabel(item_aba, text=icone, font=_f("Segoe UI Emoji", 14), text_color=COLOR_ACCENT)
                lbl_icone.pack(side="left", padx=(10, 6))
                lbl_texto = ctk.CTkLabel(item_aba, text=texto, font=_f("Montserrat", 14, "bold"), text_color=COLOR_ACCENT, anchor="w")
                lbl_texto.pack(side="left", fill="x", expand=True)

                def _abrir_item(event=None, n=nome_aba):
                    self.selecionar_aba_sidebar(n)

                for widget in (item_aba, lbl_icone, lbl_texto):
                    widget.configure(cursor="hand2")
                    widget.bind("<Button-1>", _abrir_item)
                    widget.bind("<Enter>", lambda e, f=item_aba: f.configure(fg_color=COLOR_HOVER))
                    widget.bind("<Leave>", lambda e, f=item_aba: f.configure(fg_color="transparent"))
            else:
                btn = ctk.CTkButton(self.sidebar_scroll, text=nome_aba, anchor="w", width=LARGURA_ITEM_MENU, height=40, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 14, "bold"), command=lambda n=nome_aba: self.selecionar_aba_sidebar(n))
                btn.pack(fill="x", padx=15, pady=2)

        # Item avulso (fora de qualquer grupo) -- continua acessível como antes.
        _adicionar_item_sidebar("👋 Bem-Vindo")

        # Agrupamento das demais abas por categoria, conforme solicitado.
        self.grupos_menu = GRUPOS_MENU

        for nome_grupo, itens_grupo in self.grupos_menu:
            ctk.CTkLabel(self.sidebar_scroll, text=nome_grupo.upper(), font=_f("Montserrat", 10, "bold"), text_color=COLOR_SUBTITLE).pack(anchor="w", padx=25, pady=(14, 4))
            for nome_aba in itens_grupo:
                _adicionar_item_sidebar(nome_aba)

    def toggle_sidebar(self):
        if self.sidebar_visible:
            self.sidebar_frame.place_forget()
            self.sidebar_visible = False
        else:
            self.sidebar_frame.place(x=0, y=0, relheight=1.0)
            self.sidebar_frame.tkraise()
            self.sidebar_visible = True

    def selecionar_aba_sidebar(self, nome_aba):
        self.selecionar_aba(nome_aba)
        self.toggle_sidebar()

    def _garantir_aba(self, nome_aba):
        # Monta a aba na primeira vez que ela é necessária.
        setup = self._abas_pendentes.pop(nome_aba, None)
        if setup is None:
            return
        try:
            setup()
        except Exception:
            messagebox.showerror("Erro", f"Não foi possível abrir esta função:\n\n{traceback.format_exc()}")

    def __getattr__(self, nome):
        # Rede de segurança: se algum código pedir um widget/dado de uma aba ainda não montada, monta só a aba dona dele.
        aba = _ATRIBUTOS_DE_ABAS.get(nome)
        if aba is not None and self.__dict__.get("_lazy_ativo") and aba in self.__dict__.get("_abas_pendentes", ()):
            self._garantir_aba(aba)
            if nome in self.__dict__:
                return self.__dict__[nome]
        raise AttributeError(nome)

    def selecionar_aba(self, nome_aba):
        self._garantir_aba(nome_aba)
        # Senha mestra: se a pessoa escolheu "Ao sair da aba", bloqueia assim que ela sair do Gerenciador de Senhas.
        if (CONFIG.get("senhas_bloqueio_modo") in ("sair", "ambos") and self.aba_atual == "🔐 Gerenciador de Senhas"
                and nome_aba != self.aba_atual and _DEK is not None):
            self._bloquear_senhas()
        if nome_aba == ABA_ANO:
            self._ano_atualizar()
        elif nome_aba == ABA_ALARMES:
            self._alarmes_listar()
        elif nome_aba == "🔐 Gerenciador de Senhas":
            self._senhas_ultimo_uso = time.time()
        self.aba_atual = nome_aba
        # Oculta todos os frames
        for frame in self.frames_conteudo.values():
            frame.pack_forget()
        # Mostra o frame selecionado
        self.frames_conteudo[nome_aba].pack(expand=True, fill="both", padx=10, pady=10)

    # ================= MÓDULO 0: BEM-VINDO =================
    def setup_aba_bem_vindo(self):
        aba = self.frames_conteudo["👋 Bem-Vindo"]

        cartao = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        cartao.pack(expand=True, fill="both")

        FONTE_BEMVINDO = ("Montserrat", 14)
        texto_bv = ctk.CTkTextbox(cartao, fg_color="transparent", text_color=_C("#FFFFFF"), font=_f(*FONTE_BEMVINDO), border_width=0, wrap="word")
        texto_bv.pack(expand=True, fill="both", padx=30, pady=25)

        # CTkTextbox.tag_config() bloqueia a opção "font" (ver nota na aba de Anotações),
        # então aplicamos a tag de negrito direto no tkinter.Text interno, já escalada.
        def _tags_bem_vindo():
            _fonte_negrito = texto_bv._apply_font_scaling((FONTE_BEMVINDO[0], max(7, round(FONTE_BEMVINDO[1] * ESCALA_FONTE)), "bold"))
            texto_bv._textbox.tag_config("negrito_bv", font=_fonte_negrito)
        _tags_bem_vindo()
        self._refrescar_tags.append(_tags_bem_vindo)

        def inserir(trecho, negrito=False):
            texto_bv.insert("end", trecho, "negrito_bv" if negrito else None)

        inserir("Bem-vindo(a) à ")
        inserir("Central de Automação da Vita & PráticaOn Contábil", negrito=True)
        inserir(".\n\n")
        inserir(
            "Este app foi criado no intuito de facilitar a rotina pesada de nossos "
            "colaboradores. No momento, ele conta com algumas funcionalidades como:\n\n"
        )
        # Segue a mesma ordem do menu das três barrinhas: grupos em ordem e cada função numerada, com o que ela oferece logo abaixo.
        texto_bv._textbox.tag_config("topico_bv", lmargin1=22, lmargin2=36)
        numero = 0
        for nome_grupo, itens_grupo in GRUPOS_MENU:
            inserir(f"{nome_grupo.upper()}\n", negrito=True)
            for nome_aba in itens_grupo:
                numero += 1
                nome_limpo = re.sub(r"^[^\wÀ-ÿ]+", "", nome_aba)  # sem o emoji do menu
                inserir(f"{numero}. {nome_limpo}\n", negrito=True)
                topicos = DESCRICOES_FUNCOES.get(nome_aba, [])
                if len(topicos) > 1:  # funções com um único informativo ficam só com o nome
                    for topico in topicos:
                        texto_bv.insert("end", f"• {topico}\n", "topico_bv")
            inserir("\n")
        inserir("\n")
        inserir("Caso você, usuário, tenha alguma dúvida, reclamação ou sugestão: Clique no botão ")
        inserir("'?'", negrito=True)
        inserir(
            " que pode ser encontrado no canto superior direito do app, clique no meu "
            "e-mail para copiá-lo e me envie uma mensagem que farei o que for possível "
            "para tornar essa experiência ainda melhor.\n\n"
        )
        inserir("Atenciosamente,\nFábio.", negrito=True)

        texto_bv.configure(state="disabled")

    # ================= MÓDULO 1: ANOTAÇÕES =================
    def carregar_dados_notas(self):
        if os.path.exists(ARQUIVO_NOTAS):
            try:
                with open(ARQUIVO_NOTAS, "r", encoding="utf-8") as f:
                    self.notas_data = json.load(f)
            except Exception:
                self.notas_data = {}
        else:
            self.notas_data = {}

    def salvar_dados_notas(self):
        try:
            with open(ARQUIVO_NOTAS, "w", encoding="utf-8") as f:
                json.dump(self.notas_data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar arquivo de dados: {e}")

    def setup_aba_notas(self):
        aba = self.frames_conteudo["📝 Anotações"]
        self.notas_data = {}
        self.nota_atual_id = None
        self._after_salvo_nota = None
        self.botoes_notas = {}
        
        self.carregar_dados_notas()

        self.notas_paned = ctk.CTkFrame(aba, fg_color="transparent")
        self.notas_paned.pack(expand=True, fill="both", padx=0, pady=0)

        self.notas_sidebar = ctk.CTkFrame(self.notas_paned, width=180, fg_color=_C("#121212"), corner_radius=12)
        self.notas_sidebar.pack(side="left", fill="y", padx=(0, 10))
        self.notas_sidebar.pack_propagate(False)

        self.btn_nova_nota = ctk.CTkButton(self.notas_sidebar, text="+ Nova Anotação", command=self.criar_nova_nota, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"))
        self.btn_nova_nota.pack(pady=(15, 4), padx=10, fill="x")
        ctk.CTkButton(self.notas_sidebar, text="📁 Nova Pasta", command=lambda: self._pasta_nova("notas"), fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold")).pack(pady=(0, 10), padx=10, fill="x")

        self.btn_ajuda_botoes = ctk.CTkLabel(self.notas_sidebar, text="O que cada botão faz?", font=_f("Montserrat", 11, "bold", "italic"), text_color=COLOR_SUBTITLE, cursor="hand2")
        self.btn_ajuda_botoes.pack(side="bottom", pady=(0, 10))
        self.btn_ajuda_botoes.bind("<Enter>", lambda e: self.btn_ajuda_botoes.configure(text_color=COLOR_ACCENT))
        self.btn_ajuda_botoes.bind("<Leave>", lambda e: self.btn_ajuda_botoes.configure(text_color=COLOR_SUBTITLE))
        self.btn_ajuda_botoes.bind("<Button-1>", lambda e: self.mostrar_overlay_ajuda_botoes_notas())

        self.btn_local_salvamento = ctk.CTkLabel(self.notas_sidebar, text="Onde é salvo?", font=_f("Montserrat", 11, "bold", "italic"), text_color=COLOR_SUBTITLE, cursor="hand2")
        self.btn_local_salvamento.pack(side="bottom", pady=15)
        self.btn_local_salvamento.bind("<Enter>", lambda e: self.btn_local_salvamento.configure(text_color=COLOR_ACCENT))
        self.btn_local_salvamento.bind("<Leave>", lambda e: self.btn_local_salvamento.configure(text_color=COLOR_SUBTITLE))
        self.btn_local_salvamento.bind("<Button-1>", lambda e: self.mostrar_overlay_local_salvamento())

        self.scroll_lista_notas = ctk.CTkScrollableFrame(self.notas_sidebar, fg_color="transparent")
        self.scroll_lista_notas.pack(expand=True, fill="both", padx=5, pady=(0, 0))

        self.notas_editor = ctk.CTkFrame(self.notas_paned, fg_color=_C("#262626"), corner_radius=12)
        self.notas_editor.pack(side="left", expand=True, fill="both")

        self.editor_header = ctk.CTkFrame(self.notas_editor, fg_color="transparent")
        self.editor_header.pack(fill="x", padx=15, pady=(15, 10))

        self.entry_titulo_nota = ctk.CTkEntry(self.editor_header, font=_f("Montserrat", 16, "bold"), fg_color=_C("#1A1A1A"), border_width=0, placeholder_text="Título da Anotação")
        self.entry_titulo_nota.pack(side="left", expand=True, fill="x", padx=(0, 10))

        self.btn_excluir_nota = ctk.CTkButton(self.editor_header, text="Excluir", width=60, fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 12, "bold"), command=self.excluir_nota_atual)
        self.btn_excluir_nota.pack(side="right")
        self.menu_pasta_nota = ctk.CTkOptionMenu(self.editor_header, values=["Sem pasta"], width=118, dynamic_resizing=False, font=_f("Montserrat", 11), dropdown_font=_f("Montserrat", 11), command=lambda nome: self._pasta_mover_item("notas", nome))
        self.menu_pasta_nota.pack(side="right", padx=(0, 8))

        FONTE_NOTA = ("Montserrat", 13)
        self.textbox_conteudo_nota = ctk.CTkTextbox(self.notas_editor, fg_color=_C("#1A1A1A"), text_color=_C("#FFFFFF"), font=_f(*FONTE_NOTA), border_width=0, wrap="word")
        self.textbox_conteudo_nota.pack(expand=True, fill="both", padx=15, pady=(0, 4))
        self.lbl_datas_nota = ctk.CTkLabel(self.notas_editor, text="", anchor="w", justify="left", font=_f("Montserrat", 10), text_color=COLOR_SUBTITLE)
        self.lbl_datas_nota.pack(fill="x", padx=17, pady=(0, 8))

        # --- Tags de formatação de texto (negrito, itálico, sublinhado e caixinha de afazeres) ---
        # OBS: CTkTextbox.tag_config() bloqueia a opção "font" de propósito (por causa do
        # escalonamento por DPI do CustomTkinter). Por isso aplicamos as tags direto no
        # tkinter.Text interno (self.textbox_conteudo_nota._textbox), já escalando a fonte
        # manualmente com o mesmo método que o próprio CTkTextbox usa internamente.
        def _fonte_escalada(*estilos):
            return self.textbox_conteudo_nota._apply_font_scaling((FONTE_NOTA[0], max(7, round(FONTE_NOTA[1] * ESCALA_FONTE))) + estilos)

        _text_interno = self.textbox_conteudo_nota._textbox

        def _tags_notas():
            _text_interno.tag_config("negrito", font=_fonte_escalada("bold"))
            _text_interno.tag_config("italico", font=_fonte_escalada("italic"))
            _text_interno.tag_config("negrito_italico", font=_fonte_escalada("bold", "italic"))
            _text_interno.tag_config("checkbox", font=_fonte_escalada("bold"))
            _text_interno.tag_config("checkbox_icone", font=self.textbox_conteudo_nota._apply_font_scaling((FONTE_ICONES, max(7, round((FONTE_NOTA[1] + 2) * ESCALA_FONTE)))))
        _tags_notas()
        self._refrescar_tags.append(_tags_notas)
        self.textbox_conteudo_nota.tag_config("sublinhado", underline=True)
        self.textbox_conteudo_nota.bind("<Button-1>", self._clique_checkbox)

        # --- Barra de formatação (rodapé da área de escrita) ---
        self.editor_toolbar = ctk.CTkFrame(self.notas_editor, fg_color="transparent")
        self.editor_toolbar.pack(fill="x", padx=15, pady=(0, 10))

        def _criar_botao_formatacao(texto, comando, fonte, largura=36):
            botao = ctk.CTkButton(self.editor_toolbar, text=texto, width=largura, height=32, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=fonte, corner_radius=8, command=comando)
            botao.pack(side="left", padx=(0, 6))
            return botao

        self.botoes_formatacao_toolbar = [
            _criar_botao_formatacao("B", self.alternar_negrito, _f("Montserrat", 14, "bold")),
            _criar_botao_formatacao("I", self.alternar_italico, _f("Montserrat", 14, "bold", "italic")),
            _criar_botao_formatacao("S", self.alternar_sublinhado, _f("Montserrat", 14, "bold", "underline")),
            _criar_botao_formatacao("•", self.alternar_lista_marcadores, _f("Montserrat", 16, "bold")),
            _criar_botao_formatacao("1.", self.alternar_lista_numerada, _f("Montserrat", 12, "bold")),
            _criar_botao_formatacao("✂", self.reiniciar_numeracao, _f("Montserrat", 15, "bold")),
            _criar_botao_formatacao(CHECKBOX_MARCADO, self.alternar_lista_afazeres, _f(FONTE_ICONES, 15), largura=40),
            _criar_botao_formatacao(ICONE_IMPRIMIR, self.imprimir_nota_atual, _f(FONTE_ICONES, 14), largura=40),
        ]

        self.btn_salvar_nota = ctk.CTkButton(self.notas_editor, text="Salvar Anotação", command=self.salvar_nota_atual, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), height=40)
        self.btn_salvar_nota.pack(fill="x", padx=15, pady=(0, 15))

        self.atualizar_lista_notas()
        self.limpar_editor() 

    def criar_nova_nota(self, pasta=None):
        if self.nota_atual_id: self.salvar_nota_atual(silencioso=True)
        novo_id = str(uuid.uuid4())
        agora = datetime.now().isoformat(timespec="seconds")
        self.notas_data[novo_id] = {"titulo": "Nova Anotação", "conteudo": "", "criada_em": agora, "alterada_em": agora}
        if pasta:
            self.notas_data[novo_id]["pasta"] = pasta
            for pst in self._pastas_lista("notas"):
                if pst["id"] == pasta and not pst["aberta"]:
                    pst["aberta"] = True
                    self._pastas_salvar()
        self.salvar_dados_notas()
        self.atualizar_lista_notas()
        self.abrir_nota(novo_id)

    def atualizar_lista_notas(self):
        self.botoes_notas = self._renderizar_lista_pastas("notas", self.scroll_lista_notas, self.notas_data, self.nota_atual_id, self.abrir_nota)
        self._pasta_sincronizar_menu("notas")

    def abrir_nota(self, nota_id):
        if self.nota_atual_id and self.nota_atual_id != nota_id: self.salvar_nota_atual(silencioso=True)
        self.nota_atual_id = nota_id
        dados = self.notas_data[nota_id]
        
        self.entry_titulo_nota.configure(state="normal")
        self.entry_titulo_nota.delete(0, tk.END)
        self.entry_titulo_nota.insert(0, dados["titulo"])
        
        self.textbox_conteudo_nota.configure(state="normal")
        self.textbox_conteudo_nota.delete("1.0", tk.END)
        self._aplicar_texto_com_marcacao(dados["conteudo"])
        self._negritar_prefixos_de_lista()
        
        self.btn_excluir_nota.configure(state="normal")
        self.btn_salvar_nota.configure(state="normal")
        for botao in self.botoes_formatacao_toolbar:
            botao.configure(state="normal")
        self.atualizar_lista_notas()
        self._atualizar_datas_nota()

    def salvar_nota_atual(self, silencioso=False):
        if not self.nota_atual_id: return
        novo_titulo = self.entry_titulo_nota.get().strip() or "Sem Título"
        novo_conteudo = self._texto_com_marcacao()
        nota = self.notas_data[self.nota_atual_id]
        if nota.get("titulo") != novo_titulo or nota.get("conteudo") != novo_conteudo:
            nota["alterada_em"] = datetime.now().isoformat(timespec="seconds")  # só muda a data se algo realmente mudou
        nota["titulo"] = novo_titulo
        nota["conteudo"] = novo_conteudo
        self.salvar_dados_notas()
        self.atualizar_lista_notas()
        self._atualizar_datas_nota()
        if not silencioso:
            # O texto original é fixo: antes ele era lido do botão, e um 2º clique dentro dos 2 s
            # "memorizava" o texto "Salvo!" como se fosse o original (e o botão ficava assim para sempre).
            self.btn_salvar_nota.configure(text="Salvo!", fg_color=_C("#00FF66"))
            if self._after_salvo_nota:
                self.after_cancel(self._after_salvo_nota)
            self._after_salvo_nota = self.after(2000, lambda: self.btn_salvar_nota.configure(text="Salvar Anotação", fg_color=COLOR_VITA_BLUE))

    def excluir_nota_atual(self):
        if not self.nota_atual_id: return
        if messagebox.askyesno("Confirmar", "Tem certeza que deseja excluir esta anotação permanentemente?"):
            del self.notas_data[self.nota_atual_id]
            self.salvar_dados_notas()
            self.limpar_editor()
            self.atualizar_lista_notas()

    def limpar_editor(self):
        self.nota_atual_id = None
        self.entry_titulo_nota.delete(0, tk.END)
        self.entry_titulo_nota.configure(state="disabled")
        self.textbox_conteudo_nota.delete("1.0", tk.END)
        self.textbox_conteudo_nota.configure(state="disabled")
        self.btn_excluir_nota.configure(state="disabled")
        self.btn_salvar_nota.configure(state="disabled")
        for botao in self.botoes_formatacao_toolbar:
            botao.configure(state="disabled")
        self._atualizar_datas_nota()
        self._pasta_sincronizar_menu("notas")

    @staticmethod
    def _fmt_data_nota(iso):
        try:
            dt = datetime.fromisoformat(iso)
            return f"{dt:%d/%m/%Y} às {dt:%H:%M}"
        except Exception:
            return "não registrada"

    @staticmethod
    def _data_aprox_arquivo(caminho):
        # Anotações antigas não guardaram a data: usa a data de criação do arquivo (no Windows, é a que o Explorador mostra).
        try:
            return f"aprox. {datetime.fromtimestamp(os.path.getctime(caminho)):%d/%m/%Y}"
        except Exception:
            return None

    def _atualizar_datas_nota(self):
        nota = self.notas_data.get(self.nota_atual_id) if self.nota_atual_id else None
        if not nota:
            self.lbl_datas_nota.configure(text="")
            return
        aprox = self._data_aprox_arquivo(ARQUIVO_NOTAS) or "não registrada"

        def formatar(iso):
            texto = self._fmt_data_nota(iso) if iso else ""
            return texto if texto and texto != "não registrada" else aprox

        self.lbl_datas_nota.configure(text=f"Criada em: {formatar(nota.get('criada_em'))}\nÚltima alteração: {formatar(nota.get('alterada_em'))}")

    # ---------- Imprimir a anotação (com negrito, itálico, sublinhado, listas e caixinhas) ----------
    def _nota_para_html(self, titulo, texto):
        import html
        partes_html = []
        negrito = italico = sublinhado = False
        for parte in re.split(r'(\*\*\*|\*\*|\*|__)', texto):
            if not parte:
                continue
            if parte == "***":
                negrito, italico = not negrito, not italico
            elif parte == "**":
                negrito = not negrito
            elif parte == "*":
                italico = not italico
            elif parte == "__":
                sublinhado = not sublinhado
            else:
                t = html.escape(parte).replace(CHECKBOX_MARCADO, "☑").replace(CHECKBOX_VAZIO, "☐")
                if negrito:
                    t = f"<b>{t}</b>"
                if italico:
                    t = f"<i>{t}</i>"
                if sublinhado:
                    t = f"<u>{t}</u>"
                partes_html.append(t)
        corpo = "".join(partes_html)
        return ("<!DOCTYPE html><html lang=\"pt-BR\"><head><meta charset=\"utf-8\"><title>" + html.escape(titulo) + "</title><style>"
                "@page { margin: 18mm; } body { font-family: Montserrat, 'Segoe UI', Arial, sans-serif; font-size: 12pt; color: #000; }"
                "h1 { font-size: 18pt; margin: 0 0 4pt 0; } .data { color: #666; font-size: 9pt; margin-bottom: 14pt; }"
                ".texto { white-space: pre-wrap; line-height: 1.45; word-wrap: break-word; }"
                "</style></head><body><h1>" + html.escape(titulo) + "</h1><div class=\"data\">Impresso em " + datetime.now().strftime("%d/%m/%Y às %H:%M") + "</div>"
                "<div class=\"texto\">" + corpo + "</div><script>window.onload = function () { window.print(); };</script></body></html>")

    def imprimir_nota_atual(self):
        if not self.nota_atual_id:
            return
        import tempfile, pathlib
        titulo = self.entry_titulo_nota.get().strip() or "Sem Título"
        conteudo = self._texto_com_marcacao()
        if not conteudo.strip():
            messagebox.showinfo("Imprimir", "A anotação está vazia.")
            return
        try:
            caminho = os.path.join(tempfile.gettempdir(), f"CentralVita_impressao_{uuid.uuid4().hex[:8]}.html")
            with open(caminho, "w", encoding="utf-8") as f:
                f.write(self._nota_para_html(titulo, conteudo))
            webbrowser.open(pathlib.Path(caminho).as_uri())  # abre no navegador, já com a janela de impressão
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível preparar a impressão:\n{e}")

    # ---------- Formatação de texto (negrito, itálico, sublinhado) ----------
    def _selecao_atual(self):
        tb = self.textbox_conteudo_nota
        try:
            return tb.index("sel.first"), tb.index("sel.last")
        except tk.TclError:
            return None, None

    def _estado_ativo_em(self, idx):
        tags = self.textbox_conteudo_nota.tag_names(idx)
        negrito = "negrito" in tags or "negrito_italico" in tags
        italico = "italico" in tags or "negrito_italico" in tags
        sublinhado = "sublinhado" in tags
        return negrito, italico, sublinhado

    def _selecao_totalmente_ativa(self, inicio, fim, checar):
        tb = self.textbox_conteudo_nota
        idx = inicio
        while tb.compare(idx, "<", fim):
            if not checar(idx):
                return False
            idx = tb.index(f"{idx}+1c")
        return True

    def _alternar_estilo_fonte(self, alvo):
        tb = self.textbox_conteudo_nota
        inicio, fim = self._selecao_atual()
        if inicio is None:
            messagebox.showinfo("Formatação", "Selecione o texto que deseja formatar.")
            return

        def checar(idx):
            negrito, italico, _ = self._estado_ativo_em(idx)
            return negrito if alvo == "negrito" else italico

        ligar = not self._selecao_totalmente_ativa(inicio, fim, checar)
        idx = inicio
        while tb.compare(idx, "<", fim):
            negrito, italico, _ = self._estado_ativo_em(idx)
            if alvo == "negrito":
                negrito = ligar
            else:
                italico = ligar
            prox = tb.index(f"{idx}+1c")
            for t in ("negrito", "italico", "negrito_italico"):
                tb.tag_remove(t, idx, prox)
            if negrito and italico:
                tb.tag_add("negrito_italico", idx, prox)
            elif negrito:
                tb.tag_add("negrito", idx, prox)
            elif italico:
                tb.tag_add("italico", idx, prox)
            idx = prox
        tb.focus_set()

    def alternar_negrito(self):
        self._alternar_estilo_fonte("negrito")

    def alternar_italico(self):
        self._alternar_estilo_fonte("italico")

    def alternar_sublinhado(self):
        tb = self.textbox_conteudo_nota
        inicio, fim = self._selecao_atual()
        if inicio is None:
            messagebox.showinfo("Formatação", "Selecione o texto que deseja formatar.")
            return
        ligar = not self._selecao_totalmente_ativa(inicio, fim, lambda idx: self._estado_ativo_em(idx)[2])
        if ligar:
            tb.tag_add("sublinhado", inicio, fim)
        else:
            tb.tag_remove("sublinhado", inicio, fim)
        tb.focus_set()

    # ---------- Listas (marcadores, numerada e de afazeres) ----------
    def _linhas_selecionadas(self):
        tb = self.textbox_conteudo_nota
        try:
            inicio = tb.index("sel.first linestart")
            fim = tb.index("sel.last linestart")
        except tk.TclError:
            inicio = tb.index("insert linestart")
            fim = inicio
        linhas = []
        linha_atual = inicio
        while True:
            linhas.append(linha_atual)
            if tb.compare(linha_atual, ">=", fim):
                break
            proxima = tb.index(f"{linha_atual} +1 line linestart")
            if tb.compare(proxima, "==", linha_atual):
                break
            linha_atual = proxima
        return linhas

    def _forcar_negrito(self, inicio, fim):
        tb = self.textbox_conteudo_nota
        idx = inicio
        while tb.compare(idx, "<", fim):
            _, italico, _ = self._estado_ativo_em(idx)
            prox = tb.index(f"{idx}+1c")
            for t in ("negrito", "italico", "negrito_italico"):
                tb.tag_remove(t, idx, prox)
            tb.tag_add("negrito_italico" if italico else "negrito", idx, prox)
            idx = prox

    def _negritar_prefixos_de_lista(self):
        # O "•" e os números das listas ("1.", "2."...) ficam sempre em negrito.
        tb = self.textbox_conteudo_nota
        total = int(tb.index("end-1c").split(".")[0])
        padrao = re.compile(r"^(•|\d+\.)(?=\s)")
        for n in range(1, total + 1):
            m = padrao.match(tb.get(f"{n}.0", f"{n}.end"))
            if m:
                self._forcar_negrito(f"{n}.{m.start(1)}", f"{n}.{m.end(1)}")

    def _proximo_numero_lista(self, linha_inicial):
        # Procura, de baixo para cima, o número da lista mais próximo e continua dele (se não houver, começa em 1).
        tb = self.textbox_conteudo_nota
        n = int(linha_inicial.split(".")[0]) - 1
        while n >= 1:
            m = re.match(r"^(\d+)\.\s", tb.get(f"{n}.0", f"{n}.end"))
            if m:
                return int(m.group(1)) + 1
            n -= 1
        return 1

    def reiniciar_numeracao(self):
        # Quebra a sequência: a linha atual vira "1." e as próximas numerações continuam dali.
        tb = self.textbox_conteudo_nota
        linha = tb.index("insert linestart")
        m = re.match(r"^(\d+\.|•)\s", tb.get(linha, f"{linha} lineend"))
        if m:
            tb.delete(linha, f"{linha}+{m.end()}c")
        tb.insert(linha, "1. ")
        self._negritar_prefixos_de_lista()
        tb.focus_set()

    def alternar_lista_marcadores(self):
        tb = self.textbox_conteudo_nota
        linhas = self._linhas_selecionadas()
        if not linhas:
            return
        # Com várias linhas selecionadas, as linhas vazias são puladas.
        alvo = [l for l in linhas if len(linhas) == 1 or tb.get(l, f"{l} lineend").strip()]
        if not alvo:
            return
        todas_tem = all(tb.get(l, f"{l} lineend").startswith("• ") for l in alvo)
        for l in alvo:
            texto = tb.get(l, f"{l} lineend")
            if todas_tem and texto.startswith("• "):
                tb.delete(l, f"{l}+2c")
            elif not todas_tem and not texto.startswith("• "):
                tb.insert(l, "• ")
        self._negritar_prefixos_de_lista()
        tb.focus_set()

    def alternar_lista_numerada(self):
        tb = self.textbox_conteudo_nota
        linhas = self._linhas_selecionadas()
        if not linhas:
            return
        # Com várias linhas selecionadas, as linhas vazias não recebem número (e não contam na sequência).
        alvo = [l for l in linhas if len(linhas) == 1 or tb.get(l, f"{l} lineend").strip()]
        if not alvo:
            return
        padrao_num = re.compile(r"^\d+\.\s")
        todas_tem = all(padrao_num.match(tb.get(l, f"{l} lineend")) for l in alvo)
        if todas_tem:
            for l in alvo:
                m = padrao_num.match(tb.get(l, f"{l} lineend"))
                if m:
                    tb.delete(l, f"{l}+{m.end()}c")
        else:
            n = self._proximo_numero_lista(alvo[0])  # continua do número anterior que já existir na anotação
            for l in alvo:
                if not padrao_num.match(tb.get(l, f"{l} lineend")):
                    tb.insert(l, f"{n}. ")
                n += 1
        self._negritar_prefixos_de_lista()
        tb.focus_set()

    def alternar_lista_afazeres(self):
        tb = self.textbox_conteudo_nota
        linhas = self._linhas_selecionadas()
        if not linhas:
            return

        def tem_checkbox(l):
            return tb.get(l, f"{l}+1c") in (CHECKBOX_VAZIO, CHECKBOX_MARCADO)

        todas_tem = all(tem_checkbox(l) for l in linhas)
        tamanho_prefixo = 1 + len(SEPARADOR_CHECKBOX)
        for l in linhas:
            if todas_tem and tem_checkbox(l):
                tb.delete(l, f"{l}+{tamanho_prefixo}c")
            elif not todas_tem and not tem_checkbox(l):
                tb.insert(l, SEPARADOR_CHECKBOX)
                tb.insert(l, CHECKBOX_VAZIO, ("checkbox", "checkbox_icone"))
        tb.focus_set()

    def _clique_checkbox(self, event):
        tb = self.textbox_conteudo_nota
        try:
            idx = tb.index(f"@{event.x},{event.y}")
        except tk.TclError:
            return
        if "checkbox" not in tb.tag_names(idx):
            return
        char_atual = tb.get(idx, f"{idx}+1c")
        tb.delete(idx, f"{idx}+1c")
        novo_char = CHECKBOX_MARCADO if char_atual == CHECKBOX_VAZIO else CHECKBOX_VAZIO
        tb.insert(idx, novo_char, ("checkbox", "checkbox_icone"))

    # ---------- Persistência da formatação (a nota é salva como texto simples com marcação) ----------
    def _delimitadores_transicao(self, antigo, novo):
        delimitadores = ("**", "*", "__")
        ponto = 0
        while ponto < 3 and antigo[ponto] == novo[ponto]:
            ponto += 1
        if ponto == 3:
            return ""
        saida = ""
        for i in range(2, ponto - 1, -1):
            if antigo[i]:
                saida += delimitadores[i]
        for i in range(ponto, 3):
            if novo[i]:
                saida += delimitadores[i]
        return saida

    def _texto_com_marcacao(self):
        tb = self.textbox_conteudo_nota
        fim_idx = tb.index("end-1c")
        resultado = []
        estado_atual = (False, False, False)
        idx = "1.0"
        while tb.compare(idx, "<", fim_idx):
            prox = tb.index(f"{idx}+1c")
            novo_estado = self._estado_ativo_em(idx)
            if novo_estado != estado_atual:
                resultado.append(self._delimitadores_transicao(estado_atual, novo_estado))
                estado_atual = novo_estado
            resultado.append(tb.get(idx, prox))
            idx = prox
        resultado.append(self._delimitadores_transicao(estado_atual, (False, False, False)))
        return "".join(resultado)

    def _aplicar_texto_com_marcacao(self, texto):
        tb = self.textbox_conteudo_nota
        padrao = re.compile(r'(\*\*\*|\*\*|\*|__)')
        negrito = italico = sublinhado = False
        for parte in padrao.split(texto):
            if not parte:
                continue
            if parte == "***":
                negrito, italico = not negrito, not italico
            elif parte == "**":
                negrito = not negrito
            elif parte == "*":
                italico = not italico
            elif parte == "__":
                sublinhado = not sublinhado
            else:
                tags = []
                if negrito and italico:
                    tags.append("negrito_italico")
                elif negrito:
                    tags.append("negrito")
                elif italico:
                    tags.append("italico")
                if sublinhado:
                    tags.append("sublinhado")
                tb.insert("end", parte, tuple(tags) if tags else None)
        # Garante que qualquer caixinha de afazeres já existente no texto continue
        # clicável (e que os dois estados continuem usando o ícone da Font Awesome)
        conteudo = tb.get("1.0", "end-1c")
        for i, ch in enumerate(conteudo):
            if ch in (CHECKBOX_VAZIO, CHECKBOX_MARCADO):
                tb.tag_add("checkbox", f"1.0+{i}c", f"1.0+{i+1}c")
                tb.tag_add("checkbox_icone", f"1.0+{i}c", f"1.0+{i+1}c")

    # ================= MÓDULO 2: RENOMEAÇÃO =================
    def setup_aba_renomeacao(self):
        aba = self.frames_conteudo["📄 Renomeação de PDFs"]
        self.dir_card = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        self.dir_card.pack(pady=(0, 15), padx=0, fill="x")
        
        self.entry_caminho = ctk.CTkEntry(self.dir_card, placeholder_text="Onde estão os arquivos?", height=35, border_width=0, fg_color=_C("#1A1A1A"))
        self.entry_caminho.pack(side="left", padx=(15, 10), pady=10, expand=True, fill="x")

        self.btn_procurar = ctk.CTkButton(self.dir_card, text="Explorar", width=80, height=35, command=self.selecionar_pasta, fg_color=COLOR_ACCENT, hover_color=COLOR_HOVER_WHITE, text_color=COLOR_BG, font=_f("Montserrat", 11, "bold"))
        self.btn_procurar.pack(side="right", padx=(0, 15), pady=10)

        self.scroll_ren = ctk.CTkScrollableFrame(aba, fg_color="transparent")
        self.scroll_ren.pack(expand=True, fill="both")

        self.criar_secao_ren(self.scroll_ren, "Remuneração e Folha", [
            ("Recibo de Pagamento", "bot_pagamento_mensal"),
            ("Recibo de Pró-Labore", "bot_pro_labore"),
            ("Recibo da 1° Parcela do 13° Salário", "bot_13_primeira"),
            ("Recibo da 2° Parcela do 13° Salário", "bot_13_segunda"),
            ("Relatório de Líquidos", "bot_relacao_liquidos"),
            ("Extrato Mensal", "bot_extrato_mensal"),
        ])
        self.criar_secao_ren(self.scroll_ren, "Férias e Adiantamentos", [
            ("Programação de Férias", "bot_programacao_ferias"),
            ("Recibo de Adiantamento", "bot_adiantamento"),
        ])
        self.criar_secao_ren(self.scroll_ren, "Encargos e Impostos", [
            ("Guia de INSS", "bot_inss"),
            ("Guia de FGTS", "bot_fgts"),
            ("Guia de DCTFWeb", "bot_dctfweb"),
        ])
        self.criar_secao_ren(self.scroll_ren, "Rescisões e Desligamentos", [
            ("Termo de Rescisão", "bot_termo_rescisao"),
            ("Termo de Quitação", "bot_termo_quitacao"),
        ])

    def criar_secao_ren(self, master, titulo, botoes):
        label = ctk.CTkLabel(master, text=titulo.upper(), font=_f("Montserrat", 10, "bold"), text_color=COLOR_SUBTITLE)
        label.pack(anchor="w", padx=5, pady=(10, 5))
        for texto, func in botoes:
            btn = ctk.CTkButton(master, text=f"  {texto}", command=getattr(self, func), height=40, fg_color=_C("#262626"), text_color=_C("#D1D1D1"), hover_color=COLOR_HOVER, anchor="w", font=_f("Montserrat", 11), corner_radius=8)
            btn.pack(fill="x", pady=2, padx=0)

    def selecionar_pasta(self):
        caminho = filedialog.askdirectory()
        if caminho:
            self.entry_caminho.delete(0, tk.END)
            self.entry_caminho.insert(0, caminho)

    def aplicar_renomeacao(self, tipo_documento, sufixo=None, padrao_nome=None):
        pasta = self.entry_caminho.get().strip()
        if not pasta or not os.path.exists(pasta):
            messagebox.showwarning("Aviso", "Por favor, selecione uma pasta válida primeiro.")
            return
        
        arquivos = [f for f in os.listdir(pasta) if f.lower().endswith('.pdf')]
        if not arquivos:
            messagebox.showinfo("Informação", "Nenhum arquivo PDF encontrado na pasta selecionada.")
            return

        arquivos_renomeados = 0
        for arquivo in arquivos:
            caminho_antigo = os.path.join(pasta, arquivo)
            nome_sem_ext = os.path.splitext(arquivo)[0]
            if padrao_nome and not padrao_nome.match(_normalizar_nome_arquivo(nome_sem_ext)):
                continue  # não pertence a este botão: não mexe

            if sufixo:
                novo_nome = f"{nome_sem_ext} - {sufixo}.pdf"
            elif tipo_documento == "PROGRAMAÇÃO DE FÉRIAS":
                match_ferias = re.search(r'^(.*?)\s*-\s*Programa[cç][aã]o\s*(?:de)?\s*F[eé]rias', nome_sem_ext, re.IGNORECASE)
                if match_ferias:
                    prefixo = match_ferias.group(1).strip()
                    if prefixo.endswith("-"):
                        prefixo = prefixo[:-1].strip()
                    novo_nome = f"{prefixo} - {tipo_documento}.pdf" if prefixo else f"{tipo_documento}.pdf"
                else:
                    match = re.match(r'^(\d+)\s*-\s*', arquivo)
                    prefixo = f"{match.group(1)} - " if match else ""
                    novo_nome = f"{prefixo}{tipo_documento}.pdf"
            else:
                match = re.match(r'^(\d+)\s*-\s*', arquivo)
                prefixo = f"{match.group(1)} - " if match else ""
                novo_nome = f"{prefixo}{tipo_documento}.pdf"

            caminho_novo = os.path.join(pasta, novo_nome)
            try:
                os.replace(caminho_antigo, caminho_novo)
                arquivos_renomeados += 1
            except Exception as e:
                print(f"Erro ao renomear {arquivo}: {e}")

        nome_sucesso = sufixo if sufixo else tipo_documento
        messagebox.showinfo("Sucesso", f"Renomeação de {arquivos_renomeados} arquivo(s) de '{nome_sucesso}' concluída com sucesso!")

    def bot_pagamento_mensal(self): self.aplicar_renomeacao("RECIBO DE PAGAMENTO", padrao_nome=PADRAO_RECIBO_PAGAMENTO)
    def bot_pro_labore(self): self.aplicar_renomeacao("RECIBO DE PRÓ-LABORE", padrao_nome=PADRAO_RECIBO_PAGAMENTO)
    def bot_13_primeira(self): self.aplicar_renomeacao("1° PARCELA DO 13° SALÁRIO", padrao_nome=PADRAO_RECIBO_PAGAMENTO)
    def bot_13_segunda(self): self.aplicar_renomeacao("2° PARCELA DO 13° SALÁRIO", padrao_nome=PADRAO_RECIBO_PAGAMENTO)
    def bot_relacao_liquidos(self): self.aplicar_renomeacao("RELATÓRIO DE LÍQUIDOS", padrao_nome=PADRAO_RELATORIO_LIQUIDOS)
    def bot_extrato_mensal(self): self.aplicar_renomeacao("EXTRATO MENSAL", padrao_nome=PADRAO_EXTRATO_MENSAL)
    def bot_programacao_ferias(self): self.aplicar_renomeacao("PROGRAMAÇÃO DE FÉRIAS")
    def bot_adiantamento(self): self.aplicar_renomeacao("RECIBO DE ADIANTAMENTO", padrao_nome=PADRAO_RECIBO_PAGAMENTO)
    def bot_inss(self): self.aplicar_renomeacao(None, sufixo="INSS")
    def bot_fgts(self): self.aplicar_renomeacao(None, sufixo="FGTS")
    def bot_termo_rescisao(self): self.aplicar_renomeacao("TERMO DE RESCISÃO")
    def bot_termo_quitacao(self): self.aplicar_renomeacao("TERMO DE QUITAÇÃO")
    def bot_dctfweb(self): self.aplicar_dctfweb()

    def aplicar_dctfweb(self):
        pasta = self.entry_caminho.get().strip()
        if not pasta or not os.path.exists(pasta):
            messagebox.showwarning("Aviso", "Por favor, selecione uma pasta válida primeiro.")
            return

        arquivos = [f for f in os.listdir(pasta) if f.lower().endswith('.pdf') and os.path.isfile(os.path.join(pasta, f))]
        movidos = 0
        ignorados = 0
        for arquivo in arquivos:
            nome_sem_ext = os.path.splitext(arquivo)[0]
            match = PADRAO_DCTFWEB.match(nome_sem_ext.strip().lower())
            if not match:
                continue  # não é um recibo de DCTFWeb: não mexe
            empresa, mes, ano = match.group(1), match.group(2), match.group(3)
            if not (1 <= int(mes) <= 12):
                ignorados += 1
                continue

            pasta_empresa = f"EMPRESA {empresa}" if empresa else "SEM EMPRESA INFORMADA"
            pasta_destino = os.path.join(pasta, pasta_empresa, f"{mes}.{ano}")
            caminho_novo = os.path.join(pasta_destino, "RECIBO DE DCTFWeb.pdf")
            try:
                os.makedirs(pasta_destino, exist_ok=True)
                if os.path.exists(caminho_novo):
                    ignorados += 1  # já existe um arquivo com esse nome na pasta do mês: não sobrescreve
                    continue
                shutil.move(os.path.join(pasta, arquivo), caminho_novo)
                movidos += 1
            except Exception as e:
                ignorados += 1
                print(f"Erro ao mover {arquivo}: {e}")

        if movidos == 0 and ignorados == 0:
            messagebox.showinfo("Informação", "Nenhum recibo de DCTFWeb encontrado na pasta selecionada.")
            return
        msg = f"{movidos} arquivo(s) de 'DCTFWeb' organizado(s) com sucesso!"
        if ignorados:
            msg += f"\n\n{ignorados} arquivo(s) não foram movidos (mês inválido ou já existe um arquivo com o mesmo nome na pasta)."
        messagebox.showinfo("Sucesso", msg)

    # ================= MÓDULO 3: SÍMBOLS PARA COPIAR =================
    def setup_aba_simbolos(self):
        aba = self.frames_conteudo["🎨 Símbolos para Copiar"]
        self.scroll_simbolos = ctk.CTkScrollableFrame(aba, fg_color="transparent")
        self.scroll_simbolos.pack(expand=True, fill="both")

        secoes_dados = [
            ("Símbolos de Estrelas", "★ ☆ ✡ ✦ ✧ ✩ ✪ ✫ ✬ ✭ ✮ ✯ ✰ ⁂ ⁎ ⁑ ✢ ✣ ✤ ✥ ✱ ✲ ✳ ✴ ✵ ✶ ✷ ✸ ✹ ✺ ✻ ✼ ✽ ✾ ✿ ❀ ❂ ❃ ❇ ❈ ❉ ❊ ❋ ❄ ❆ ❅ ⋆ ≛"),
            ("Marca Registrada, Escritório", "© ® ™ ℠ ℡ ℗ ‱ № ℀ ℁ ℅ ℆ ⅍ ☊ ☎ ☏ ⌨ ✁ ✂ ✃ ✄ ✆ ✇ ✈ ✉ ✎ ✏ ✐ ✑ ✒ ‰ § ¶ ☞ ☛ ☟ ☜ ☚"),
            ("Símbolos de Moedas", "¢ $ € £ ¥ ₮ ৲ ৳ ௹ ฿ ៛ ₠ ₡ ₢ ₣ ₤ ₥ ₦ ₧ ₨ ₩ ₪ ₫ ₭ ₯ ₰ ₱ ₲ ₳ ₴ ₵ ￥ ﷼ ¤ ƒ"),
            ("Símbolos de Agrupamento", "〈 〉 《 》 「 」 『 』 【 】 〔 〕 ︵ ︶ ︷ ︸ ︹ ︺ ︻ ︼ ︽ ︾ ︿ ﹀ ﹁ ﹂ ﹃ ﹄ ﹙ ﹚ ﹛ ﹜ ﹝ ﹞ ﹤ ﹥ （ ） ＜ ＞ ｛ ｝ 〖 〗 〘 〙 〚 〛 « » ‹ › 〱"),
            ("Símbolos de Xadrez e Cartas", "♔ ♕ ♖ ♗ ♘ ♙ ♚ ♛ ♜ ♝ ♞ ♟ ♤ ♠ ♧ ♣ ♡ ♥ ♢ ♦ ⚀ ⚁ ⚂ ⚃ ⚄ ⚅"),
            ("Símbolos de Notas Musicais", "♩ ♪ ♫ ♬ ♭ ♮ ♯ ° ø ؂ ≠ ≭"),
            ("Símbolos de Tempo e Unidade de Medida", "° ℃ ℉ ϟ ☀ ☁ ☂ ☃ ☉ ☼ ☽ ☾ ♁ ♨ ❄ ❅ ❆ ☇ ☈ ☄ ㎎ ㎏ ㎜ ㎝ ㎞ ㎡ ㏄ ㏎ ㏑ ㏒ ㏕"),
            ("Símbolos de Crenças", "✝ ✞ ✟ † ☦ ✠ ✙ ✚ ✛ ✜ ☧ ☨ ☩"),
            ("Símbolos de Coração", "♥ ♡ ❤ ❥ ❣ ❦ ❧ დ ღ ۵  ও"),
            ("Símbolos de Marca de Verificação", "✓ ✔ ✗ ✘ ☓ ∨ √ ✇ ☐ ☑ ☒ 㤄 㤥"),
            ("Símbolos de Masculino, Feminino e Pessoas", "♀ ♂ ☹ ☺ ☻ ☿ 〠 ヅ ツ ㋡ 웃 유 ü Ü ت シ ッ ㋛ ꑇ ꐦ ꐠ ꐡ ꐕ ꌇ ꌈ ꉕ ꈋ ꈌ ꆛ ꆜ ꃼ ☠ ☃ 〲 〴 ϡ ﭢ ⍢ ⍣ ⍤ ⍥ ⍨ ⍩ ὃ ὕ ὣ Ѷ Ӫ ӫ ⚣ ⚤ ⚥ ⚦ ⚧ ⚨ ⚢"),
            ("Símbolos de Matemática", "π ∞ Σ √ ∛ ∜ ∫ ∬ ∭ ∮ ∯ ∰ ∱ ∲ ∳ ∀ ∁ ∂ ∃ ∄ ∅ ∆ ∇ ∈ ∉ ∊ ∋ ∌ ∍ ∎ ∏ ∐ ∑ − ∓ ∔ ∕ ∖ ∗ ∘ ∙ ∝ ∟ ∠ ∡ ∢ ∣ ∤∥ ∦ ∧ ∨ ∩ ∪ ∴ ∵ ∶ ∷ ∸ ∹ ∺ ∻ ∼ ∽ ∾ ∿ ≀ ≁ ≂ ≃ ≄ ≅ ≆ ≇ ≈ ≉ ≊ ≋ ≌ ≍ ≎ ≏ ≐ ≑ ≒ ≓ ≔ ≕ ≖ ≗ ≘ ≙ ≚ ≛ ≜ ≝ ≞ ≟ ≠ ≡ ≢ ≣ ≤ ≥ ≦ ≧ ≨ ≩ ≪ ≫ ≬ ≭ ≮ ≯ ≰ ≱ ≲ ≳ ≴ ≵ ≶ ≷ ≸ ≹ ≺ ≻ ≼ ≽ ≦ ≧ ⊂ ⊃ ⊄ ⊅ ⊆ ⊇ ⊈ ⊉ ⊊ ⊋ ⊌ ⊍ ⊎ ⊏ ⊐ ⊑ ⊒ ⊓ ⊔ ⊕ ⊖ ⊗ ⊘ ⊙ ⊚ ⊛ ⊜ ⊝ ⊞ ⊟ ⊠ ⊡ ⊢ ⊣ ⊤ ⊥ ⊦ ⊧ ⊨ ⊩ ⊪ ⊫ ⊬ ⊭ ⊮ ⊯ ⊰ ⊱ ⊲ ⊳ ⊴ ⊵ ⊶ ⊷ ⊸ ⊹ ⊺ ⊻ ⊼ ⊽ ⊾ ⊿ ⋀ ⋁ ⋂ ⋃ ⋄ ⋅ ⋆ ⋇ ⋈ ⋉ ⋊ ⋋ ⋌ ⋍ ⋎ ⋏ ⋐ ⋑ ⋒ ⋓ ⋔ ⋕ ⋖ ⋗ ⋘ ⋙ ⋚ ⋛ ⋜ ⋝ ⋞ ⋟ ⋠ ⋡ ⋢ ⋣ ⋤ ⋥ ⋦ ⋧ ⋨ ⋩ ⋪ ⋫ ⋬ ⋭ ⋮ ⋯ ⋰ ⋱ ⁺ ⁻ ⁼ ⁽ ⁾ ⁿ ₊ ₋ ₌ ₍ ₎ ✖ ﹢ ﹣ ＋ － ／ ＝ ÷ ± × 𝕏"),
            ("Números Sobrescritos", "¹ ² ³ ⁴ ⁵ ⁶ ⁷ ⁸ ⁹ ⁰")
        ]
        
        self.simbolos_botoes = {} 
        for titulo, str_simbolos in secoes_dados:
            self.criar_secao_acordeao(titulo, str_simbolos)

    def criar_secao_acordeao(self, titulo, simbolos_str):
        btn_header = ctk.CTkButton(
            self.scroll_simbolos, text=f"▶ {titulo.upper()}", anchor="w", 
            fg_color=_C("#121212"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT,
            font=_f("Montserrat", 11, "bold"), corner_radius=8
        )
        btn_header.pack(fill="x", pady=(10, 2), padx=5)

        frame_grid = ctk.CTkFrame(self.scroll_simbolos, fg_color="transparent")
        btn_header.configure(command=lambda f=frame_grid, b=btn_header: self.toggle_acordeao(f, b))

        # Os botões só são criados na 1ª vez que a seção é aberta (criar centenas de botões
        # do CustomTkinter na inicialização era uma das causas da demora para abrir o app).
        def construir():
            col_atual = 0
            row_atual = 0
            max_cols = 5
            font_simbolo = _f("Segoe UI Symbol", 20)

            for simbolo in simbolos_str.split():
                btn = ctk.CTkButton(
                    frame_grid, text=simbolo, width=116, height=60,
                    fg_color=_C("#262626"), text_color=_C("#D1D1D1"), hover_color=COLOR_HOVER,
                    font=font_simbolo, corner_radius=8
                )
                btn.grid(row=row_atual, column=col_atual, padx=4, pady=4)
                btn.configure(command=lambda b=btn, s=simbolo: self.copiar_e_animar_simbolo(b, s))

                col_atual += 1
                if col_atual >= max_cols:
                    col_atual = 0
                    row_atual += 1

        frame_grid._construir_simbolos = construir

    def toggle_acordeao(self, frame_grid, btn_header):
        if frame_grid.winfo_ismapped():
            frame_grid.pack_forget()
            btn_header.configure(text=btn_header.cget("text").replace("▼", "▶"))
        else:
            construir = getattr(frame_grid, "_construir_simbolos", None)
            if construir:
                frame_grid._construir_simbolos = None
                construir()
            frame_grid.pack(fill="x", padx=5, pady=2, after=btn_header)
            btn_header.configure(text=btn_header.cget("text").replace("▶", "▼"))

    def copiar_e_animar_simbolo(self, btn, simbolo):
        try:
            self.clipboard_clear()
            self.clipboard_append(simbolo)
            self.update()
        except:
            pass
        
        btn.configure(fg_color=_C("#00FF66"), text_color=_C("#000000"), text="✓", hover_color=COLOR_SUCCESS_HOVER)
        self.after(3000, lambda: btn.configure(fg_color=_C("#262626"), text_color=_C("#D1D1D1"), text=simbolo, hover_color=COLOR_HOVER))


    # ================= PASTAS (Anotações e Gerenciador de Senhas) =================
    # Cada lista (notas/senhas) tem suas próprias pastas, guardadas em pastas.json. O item só guarda o id da pasta no campo "pasta".
    def _pastas_lista(self, tipo):
        if "_pastas_dados" not in self.__dict__:
            dados = {"notas": [], "senhas": []}
            try:
                with open(ARQUIVO_PASTAS, "r", encoding="utf-8") as f:
                    lido = json.load(f)
                for t in dados:
                    for p in (lido.get(t) or []):
                        if isinstance(p, dict) and p.get("id") and str(p.get("nome") or "").strip():
                            dados[t].append({"id": str(p["id"]), "nome": str(p["nome"]).strip(), "aberta": bool(p.get("aberta", True))})
            except Exception:
                pass
            self._pastas_dados = dados
        return self._pastas_dados[tipo]

    def _pastas_salvar(self):
        try:
            with open(ARQUIVO_PASTAS, "w", encoding="utf-8") as f:
                json.dump(self._pastas_dados, f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar as pastas: {e}")

    def _pasta_dados_do_tipo(self, tipo):
        if tipo == "notas":
            return self.notas_data, self.nota_atual_id, self.salvar_dados_notas, self.atualizar_lista_notas
        return self.senhas_data, self.senha_atual_id, self.salvar_dados_senhas, self.atualizar_lista_senhas

    def _pasta_nome_em_uso(self, tipo, nome, ignorar_id=None):
        alvo = nome.strip().lower()
        return any(p["nome"].lower() == alvo and p["id"] != ignorar_id for p in self._pastas_lista(tipo))

    def _pasta_nova(self, tipo):
        v = self._dialogo_campos("Nova pasta", "Digite o nome da nova pasta.", [("Nome da pasta", False)], "Criar")
        if not v:
            return
        nome = v[0].strip()[:40]
        if not nome:
            return
        if self._pasta_nome_em_uso(tipo, nome):
            messagebox.showwarning("Atenção", "Já existe uma pasta com esse nome.")
            return
        self._pastas_lista(tipo).append({"id": str(uuid.uuid4()), "nome": nome, "aberta": True})
        self._pastas_salvar()
        self._pasta_dados_do_tipo(tipo)[3]()

    def _pasta_renomear(self, tipo, pid):
        pasta = next((p for p in self._pastas_lista(tipo) if p["id"] == pid), None)
        if not pasta:
            return
        v = self._dialogo_campos("Renomear pasta", f"Novo nome para a pasta “{pasta['nome']}”.", [("Novo nome", False)], "Renomear")
        if not v:
            return
        nome = v[0].strip()[:40]
        if not nome:
            return
        if self._pasta_nome_em_uso(tipo, nome, ignorar_id=pid):
            messagebox.showwarning("Atenção", "Já existe uma pasta com esse nome.")
            return
        pasta["nome"] = nome
        self._pastas_salvar()
        self._pasta_dados_do_tipo(tipo)[3]()

    def _pasta_excluir(self, tipo, pid):
        pasta = next((p for p in self._pastas_lista(tipo) if p["id"] == pid), None)
        if not pasta:
            return
        dados, _atual, salvar, refazer = self._pasta_dados_do_tipo(tipo)
        itens = [i for i, d in dados.items() if d.get("pasta") == pid]
        msg = f"Excluir a pasta “{pasta['nome']}”?"
        if itens:
            coisa = "anotação(ões)" if tipo == "notas" else "senha(s)"
            msg += f"\n\nAs {len(itens)} {coisa} dentro dela NÃO serão apagadas: voltam para a lista, sem pasta."
        if not messagebox.askyesno("Excluir pasta", msg):
            return
        for i in itens:
            dados[i].pop("pasta", None)
        self._pastas_lista(tipo).remove(pasta)
        self._pastas_salvar()
        if itens:
            salvar()
        refazer()

    def _pasta_alternar(self, tipo, pid):
        pasta = next((p for p in self._pastas_lista(tipo) if p["id"] == pid), None)
        if pasta:
            pasta["aberta"] = not pasta["aberta"]
            self._pastas_salvar()
            self._pasta_dados_do_tipo(tipo)[3]()

    def _pasta_menu(self, tipo, pid, x, y):
        criar = self.criar_nova_nota if tipo == "notas" else self.criar_nova_senha
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Nova anotação nesta pasta" if tipo == "notas" else "Nova senha nesta pasta", command=lambda: criar(pasta=pid))
        menu.add_command(label="Renomear pasta", command=lambda: self._pasta_renomear(tipo, pid))
        menu.add_command(label="Excluir pasta", command=lambda: self._pasta_excluir(tipo, pid))
        try:
            menu.tk_popup(x, y)
        finally:
            menu.grab_release()

    def _renderizar_lista_pastas(self, tipo, scroll, dados, atual_id, abrir):
        # Desenha as pastas (abertas/fechadas) e, depois, os itens que não estão em nenhuma pasta. Devolve {id: botão}.
        for w in scroll.winfo_children():
            w.destroy()
        botoes = {}
        pastas = self._pastas_lista(tipo)
        ids_pastas = {p["id"] for p in pastas}

        def botao_item(pai, item_id, recuo):
            cor = COLOR_HOVER if item_id == atual_id else "transparent"
            b = ctk.CTkButton(pai, text=dados[item_id].get("titulo", "Sem Título"), anchor="w", fg_color=cor, text_color=COLOR_ACCENT, hover_color=COLOR_HOVER, command=lambda i=item_id: abrir(i))
            b.pack(fill="x", pady=2, padx=(recuo, 0))
            botoes[item_id] = b

        for p in pastas:
            itens = [i for i, d in dados.items() if d.get("pasta") == p["id"]]
            cab = ctk.CTkFrame(scroll, fg_color="transparent")
            cab.pack(fill="x", pady=(5, 1))
            nome = p["nome"] if len(p["nome"]) <= 13 else p["nome"][:12] + "…"
            btn = ctk.CTkButton(cab, text=f"{'▼' if p['aberta'] else '▶'} 📁 {nome} ({len(itens)})", anchor="w", height=30, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=lambda pid=p["id"]: self._pasta_alternar(tipo, pid))
            btn.pack(side="left", fill="x", expand=True)
            mais = ctk.CTkButton(cab, text="⋮", width=26, height=30, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 14, "bold"))
            mais.configure(command=lambda pid=p["id"], b=mais: self._pasta_menu(tipo, pid, b.winfo_rootx(), b.winfo_rooty() + b.winfo_height()))
            mais.pack(side="left", padx=(3, 0))
            btn.bind("<Button-3>", lambda e, pid=p["id"]: self._pasta_menu(tipo, pid, e.x_root, e.y_root), add="+")
            if p["aberta"]:
                if not itens:
                    ctk.CTkLabel(scroll, text="(pasta vazia)", font=_f("Montserrat", 10, "italic"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=(18, 0))
                for i in itens:
                    botao_item(scroll, i, 14)
        for i, d in dados.items():
            if d.get("pasta") not in ids_pastas:
                botao_item(scroll, i, 0)
        return botoes

    def _pasta_sincronizar_menu(self, tipo):
        # Mantém o seletor "Pasta" do editor igual às pastas existentes e à pasta do item aberto.
        if tipo == "notas":
            menu, dados, atual = self.__dict__.get("menu_pasta_nota"), self.__dict__.get("notas_data") or {}, self.__dict__.get("nota_atual_id")
        else:
            menu, dados, atual = self.__dict__.get("menu_pasta_senha"), self.__dict__.get("senhas_data") or {}, self.__dict__.get("senha_atual_id")
        if menu is None:
            return
        item = dados.get(atual) if atual else None
        pastas = self._pastas_lista(tipo)
        menu.configure(values=["Sem pasta"] + [p["nome"] for p in pastas], state="normal" if item else "disabled")
        menu.set(next((p["nome"] for p in pastas if item and p["id"] == item.get("pasta")), "Sem pasta"))

    def _pasta_mover_item(self, tipo, nome):
        dados, atual, salvar, refazer = self._pasta_dados_do_tipo(tipo)
        if not atual or atual not in dados:
            return
        pasta = next((p for p in self._pastas_lista(tipo) if p["nome"] == nome), None)
        if pasta:
            dados[atual]["pasta"] = pasta["id"]
            if not pasta["aberta"]:
                pasta["aberta"] = True
                self._pastas_salvar()
        else:
            dados[atual].pop("pasta", None)
        salvar()
        refazer()

    # ================= MÓDULO 3B: GERENCIADOR DE SENHAS =================
    def carregar_dados_senhas(self):
        self.senhas_data = {}
        if os.path.exists(ARQUIVO_SENHAS):
            try:
                with open(ARQUIVO_SENHAS, "r", encoding="utf-8") as f:
                    self.senhas_data = json.load(f)
            except Exception:
                self.senhas_data = {}

    def salvar_dados_senhas(self):
        try:
            with open(ARQUIVO_SENHAS, "w", encoding="utf-8") as f:
                json.dump(self.senhas_data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar arquivo de senhas: {e}")

    def setup_aba_senhas(self):
        aba = self.frames_conteudo["🔐 Gerenciador de Senhas"]
        self.senha_atual_id = None
        self.botoes_senhas = {}
        self._after_salvo_senha = None
        self.senha_visivel = False
        self.carregar_dados_senhas()

        paned = ctk.CTkFrame(aba, fg_color="transparent")
        paned.pack(expand=True, fill="both")

        sidebar = ctk.CTkFrame(paned, width=180, fg_color=_C("#121212"), corner_radius=12)
        sidebar.pack(side="left", fill="y", padx=(0, 10))
        sidebar.pack_propagate(False)

        ctk.CTkButton(sidebar, text="+ Nova Senha", command=self.criar_nova_senha, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold")).pack(pady=(15, 4), padx=10, fill="x")
        ctk.CTkButton(sidebar, text="📁 Nova Pasta", command=lambda: self._pasta_nova("senhas"), fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold")).pack(pady=(0, 10), padx=10, fill="x")
        ctk.CTkButton(sidebar, text="🔑 Senha Mestra", command=self._menu_mestra, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold")).pack(side="bottom", pady=(0, 12), padx=10, fill="x")

        self.scroll_lista_senhas = ctk.CTkScrollableFrame(sidebar, fg_color="transparent")
        self.scroll_lista_senhas.pack(expand=True, fill="both", padx=5, pady=(0, 0))

        editor = ctk.CTkFrame(paned, fg_color=_C("#262626"), corner_radius=12)
        editor.pack(side="left", expand=True, fill="both")

        header = ctk.CTkFrame(editor, fg_color="transparent")
        header.pack(fill="x", padx=15, pady=(15, 10))

        self.entry_titulo_senha = ctk.CTkEntry(header, font=_f("Montserrat", 16, "bold"), fg_color=_C("#1A1A1A"), border_width=0, placeholder_text="Título (ex.: Gmail, Prefeitura...)")
        self.entry_titulo_senha.pack(side="left", expand=True, fill="x", padx=(0, 10))

        self.btn_excluir_senha = ctk.CTkButton(header, text="Excluir", width=60, fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 12, "bold"), command=self.excluir_senha_atual)
        self.btn_excluir_senha.pack(side="right")
        self.menu_pasta_senha = ctk.CTkOptionMenu(header, values=["Sem pasta"], width=118, dynamic_resizing=False, font=_f("Montserrat", 11), dropdown_font=_f("Montserrat", 11), command=lambda nome: self._pasta_mover_item("senhas", nome))
        self.menu_pasta_senha.pack(side="right", padx=(0, 8))

        self.btn_salvar_senha = ctk.CTkButton(editor, text="Salvar Senha", command=self.salvar_senha_atual, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), height=40)
        self.btn_salvar_senha.pack(side="bottom", fill="x", padx=15, pady=(0, 15))

        campos = ctk.CTkScrollableFrame(editor, fg_color="transparent")
        campos.pack(fill="both", expand=True, padx=(10, 6), pady=(5, 8))

        ctk.CTkLabel(campos, text="Login (e-mail ou outro tipo de login)", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", pady=(0, 4))
        linha_login = ctk.CTkFrame(campos, fg_color="transparent")
        linha_login.pack(fill="x", pady=(0, 14))
        self.entry_login_senha = ctk.CTkEntry(linha_login, font=_f("Montserrat", 13), fg_color=_C("#1A1A1A"), border_width=0, height=38)
        self.entry_login_senha.pack(side="left", expand=True, fill="x", padx=(0, 8))
        self.btn_copiar_login = ctk.CTkButton(linha_login, text="Copiar", width=80, height=38, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=lambda: self.copiar_campo_senha(self.entry_login_senha, self.btn_copiar_login))
        self.btn_copiar_login.pack(side="left")

        ctk.CTkLabel(campos, text="Senha", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", pady=(0, 4))
        linha_senha = ctk.CTkFrame(campos, fg_color="transparent")
        linha_senha.pack(fill="x")
        self.entry_senha = ctk.CTkEntry(linha_senha, font=_f("Montserrat", 13), fg_color=_C("#1A1A1A"), border_width=0, height=38, show="•")
        self.entry_senha.pack(side="left", expand=True, fill="x", padx=(0, 8))
        self.btn_mostrar_senha = ctk.CTkButton(linha_senha, text=ICONE_OLHO, width=40, height=38, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f(FONTE_ICONES, 14), command=self.alternar_visibilidade_senha)
        self.btn_mostrar_senha.pack(side="left", padx=(0, 8))
        self.btn_copiar_senha = ctk.CTkButton(linha_senha, text="Copiar", width=80, height=38, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=lambda: self.copiar_campo_senha(self.entry_senha, self.btn_copiar_senha))
        self.btn_copiar_senha.pack(side="left")

        # Itens extras no mesmo bloco: outro login, outra senha, outro login e senha e texto avulso.
        self.itens_extras = []
        self.frame_logins_extras = ctk.CTkFrame(campos, fg_color="transparent")
        self.frame_logins_extras.pack(fill="x")
        self.btns_add_extras = []
        for n, (texto, tipo) in enumerate((("+ Adicionar outro login", "login"), ("+ Adicionar outra senha", "senha"),
                                           ("+ Adicionar outro login e senha", "login_senha"), ("+ Adicionar texto avulso", "texto"))):
            b = ctk.CTkButton(campos, text=texto, height=34, anchor="w", fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=lambda t=tipo: self._adicionar_item_extra(t))
            b.pack(fill="x", pady=((14, 4) if n == 0 else (0, 4)))
            self.btns_add_extras.append(b)
        self.btn_add_login = self.btns_add_extras[0]

        self.atualizar_lista_senhas()
        self.limpar_editor_senhas()

        # Senha mestra: tela de bloqueio por cima de tudo + bloqueio automático por inatividade
        self._mestra_falhas = 0
        self._mestra_ate = 0.0
        self._dek_recuperada = None
        self._senhas_ultimo_uso = time.time()
        self.overlay_senhas = ctk.CTkFrame(aba, fg_color=_C("#1A1A1A"), corner_radius=12)
        self.bind_all("<Key>", self._senhas_toque, add="+")
        self.bind_all("<Button-1>", self._senhas_toque, add="+")
        self.after(30000, self._senhas_tick)
        if _mestra_configurada():
            self._montar_bloqueio("entrar")

    def _widgets_editor_senhas(self):
        return (self.entry_titulo_senha, self.entry_login_senha, self.entry_senha)

    def _botoes_editor_senhas(self):
        return (self.btn_excluir_senha, self.btn_salvar_senha, self.btn_mostrar_senha, self.btn_copiar_login, self.btn_copiar_senha, *self.btns_add_extras)

    def _botao_olho(self, pai, entry, width=40, height=38, fg="#1A1A1A"):
        # O famoso "olhinho": mostra/oculta o que está sendo digitado no campo de senha.
        estado = {"visivel": False}
        btn = ctk.CTkButton(pai, text=ICONE_OLHO, width=width, height=height, fg_color=_C(fg), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f(FONTE_ICONES, 14))

        def alternar():
            estado["visivel"] = not estado["visivel"]
            entry.configure(show="" if estado["visivel"] else "•")
            btn.configure(text=ICONE_OLHO_RISCADO if estado["visivel"] else ICONE_OLHO)

        btn.configure(command=alternar)
        return btn

    def criar_nova_senha(self, pasta=None):
        if self.senha_atual_id: self.salvar_senha_atual(silencioso=True)
        novo_id = str(uuid.uuid4())
        self.senhas_data[novo_id] = {"titulo": "Nova Senha", "login": "", "senha": ""}
        if pasta:
            self.senhas_data[novo_id]["pasta"] = pasta
            for p in self._pastas_lista("senhas"):
                if p["id"] == pasta and not p["aberta"]:
                    p["aberta"] = True
                    self._pastas_salvar()
        self.salvar_dados_senhas()
        self.atualizar_lista_senhas()
        self.abrir_senha(novo_id)

    def atualizar_lista_senhas(self):
        self.botoes_senhas = self._renderizar_lista_pastas("senhas", self.scroll_lista_senhas, self.senhas_data, self.senha_atual_id, self.abrir_senha)
        self._pasta_sincronizar_menu("senhas")

    def abrir_senha(self, senha_id):
        if self.senha_atual_id and self.senha_atual_id != senha_id: self.salvar_senha_atual(silencioso=True)
        self.senha_atual_id = senha_id
        dados = self.senhas_data[senha_id]

        for w in self._widgets_editor_senhas():
            w.configure(state="normal")
            w.delete(0, tk.END)
        self.entry_titulo_senha.insert(0, dados.get("titulo", ""))
        self.entry_login_senha.insert(0, dados.get("login", ""))
        self.entry_senha.insert(0, _revelar_senha(dados.get("senha", "")))
        self._limpar_itens_extras()
        extras = dados.get("itens_extras")
        if extras is None:  # blocos antigos: só tinham logins extras
            extras = [{"tipo": "login", "login": v} for v in (dados.get("logins_extras") or [])]
        for item in extras:
            if isinstance(item, dict) and item.get("tipo") in ("login", "senha", "login_senha", "texto"):
                self._adicionar_item_extra(item["tipo"], item)

        self.senha_visivel = True
        self.alternar_visibilidade_senha()  # sempre abre com a senha oculta

        for b in self._botoes_editor_senhas():
            b.configure(state="normal")
        self.atualizar_lista_senhas()

    def salvar_senha_atual(self, silencioso=False):
        if not self.senha_atual_id: return
        if _DEK is None and _mestra_configurada(): return  # bloqueado: não mexe nas senhas
        anterior = self.senhas_data.get(self.senha_atual_id) or {}
        novo = {
            "titulo": self.entry_titulo_senha.get().strip() or "Sem Título",
            "login": self.entry_login_senha.get().strip(),
            "senha": _proteger_senha(self.entry_senha.get()),
            "itens_extras": self._coletar_itens_extras(),
        }
        if anterior.get("pasta"):
            novo["pasta"] = anterior["pasta"]
        self.senhas_data[self.senha_atual_id] = novo
        self.salvar_dados_senhas()
        self.atualizar_lista_senhas()
        if not silencioso:
            self.btn_salvar_senha.configure(text="Salvo!", fg_color=_C("#00FF66"))
            if self._after_salvo_senha:
                self.after_cancel(self._after_salvo_senha)
            self._after_salvo_senha = self.after(2000, lambda: self.btn_salvar_senha.configure(text="Salvar Senha", fg_color=COLOR_VITA_BLUE))

    def excluir_senha_atual(self):
        if not self.senha_atual_id: return
        if messagebox.askyesno("Confirmar", "Tem certeza que deseja excluir esta senha permanentemente?"):
            del self.senhas_data[self.senha_atual_id]
            self.salvar_dados_senhas()
            self.limpar_editor_senhas()
            self.atualizar_lista_senhas()

    # ---------- Itens extras do bloco: outro login, outra senha, outro login e senha, texto avulso ----------
    def _adicionar_item_extra(self, tipo, dados=None):
        if len(self.itens_extras) >= 20:
            messagebox.showinfo("Limite", "Cada bloco aceita até 20 itens extras.")
            return
        dados = dados or {}
        frame = ctk.CTkFrame(self.frame_logins_extras, fg_color="transparent")
        frame.pack(fill="x", pady=(14, 0))
        lbl = ctk.CTkLabel(frame, text="", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w")
        lbl.pack(fill="x", pady=(0, 4))
        item = {"tipo": tipo, "frame": frame, "label": lbl}

        def nova_linha():
            f = ctk.CTkFrame(frame, fg_color="transparent")
            f.pack(fill="x", pady=(0, 4))
            return f

        def entrada(pai, valor="", oculto=False):
            e = ctk.CTkEntry(pai, font=_f("Montserrat", 13), fg_color=_C("#1A1A1A"), border_width=0, height=38, show="•" if oculto else "")
            e.pack(side="left", expand=True, fill="x", padx=(0, 8))
            if valor:
                e.insert(0, valor)
            return e

        def copiar(pai, e):
            b = ctk.CTkButton(pai, text="Copiar", width=80, height=38, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"))
            b.configure(command=lambda: self.copiar_campo_senha(e, b))
            b.pack(side="left", padx=(0, 8))

        def remover(pai):
            ctk.CTkButton(pai, text="✕", width=38, height=38, fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 12, "bold"), command=lambda: self._remover_item_extra(item)).pack(side="left")

        def espaco(pai, largura, fim=False):
            ctk.CTkFrame(pai, width=largura, height=1, fg_color="transparent").pack(side="left", padx=(0, 0 if fim else 8))

        if tipo in ("login", "login_senha"):
            linha = nova_linha()
            item["login"] = entrada(linha, dados.get("login", ""))
            if tipo == "login_senha":
                espaco(linha, 40)  # alinha com o olhinho da linha da senha
            copiar(linha, item["login"])
            if tipo == "login":
                remover(linha)
            else:
                espaco(linha, 38, fim=True)  # alinha com o botão ✕ da linha da senha
        if tipo in ("senha", "login_senha"):
            linha = nova_linha()
            item["senha"] = entrada(linha, _revelar_senha(dados.get("senha", "")), oculto=True)
            self._botao_olho(linha, item["senha"]).pack(side="left", padx=(0, 8))
            copiar(linha, item["senha"])
            remover(linha)
        if tipo == "texto":
            item["rotulo"] = ctk.CTkEntry(frame, font=_f("Montserrat", 12), fg_color=_C("#1A1A1A"), border_width=0, height=32, placeholder_text="Título do texto (opcional, ex.: Pergunta secreta)")
            item["rotulo"].pack(fill="x", pady=(0, 4))
            if dados.get("rotulo"):
                item["rotulo"].insert(0, dados["rotulo"])
            linha = nova_linha()
            item["texto"] = ctk.CTkTextbox(linha, font=_f("Montserrat", 13), fg_color=_C("#1A1A1A"), border_width=0, height=80, wrap="word")
            item["texto"].pack(side="left", expand=True, fill="x", padx=(0, 8))
            if dados.get("texto"):
                item["texto"].insert("1.0", dados["texto"])
            lateral = ctk.CTkFrame(linha, fg_color="transparent")
            lateral.pack(side="left", anchor="n")
            btn_copiar = ctk.CTkButton(lateral, text="Copiar", width=80, height=38, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"))
            btn_copiar.configure(command=lambda: self._copiar_texto_extra(item, btn_copiar))
            btn_copiar.pack(pady=(0, 4))
            ctk.CTkButton(lateral, text="✕", width=80, height=38, fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 12, "bold"), command=lambda: self._remover_item_extra(item)).pack()
        self.itens_extras.append(item)
        self._renumerar_itens_extras()
        if not dados:
            foco = item.get("login") or item.get("senha") or item.get("rotulo")
            if foco is not None:
                foco.focus_set()

    def _copiar_texto_extra(self, item, botao):
        try:
            self.clipboard_clear()
            self.clipboard_append(item["texto"].get("1.0", "end-1c"))
            self.update()
        except Exception:
            pass
        botao.configure(text="Copiado!", fg_color=_C("#00FF66"), text_color=_C("#000000"))
        self.after(1500, lambda: botao.configure(text="Copiar", fg_color=_C("#1A1A1A"), text_color=COLOR_ACCENT))

    def _remover_item_extra(self, item):
        if item in self.itens_extras:
            self.itens_extras.remove(item)
        item["frame"].destroy()
        self._renumerar_itens_extras()

    def _renumerar_itens_extras(self):
        contagem = {"login": 1, "senha": 1, "login_senha": 1}  # o principal é o 1°
        for item in self.itens_extras:
            tipo = item["tipo"]
            if tipo == "texto":
                item["label"].configure(text="Texto avulso")
                continue
            contagem[tipo] += 1
            n = contagem[tipo]
            texto = {"login": f"{n}° Login (e-mail ou outro tipo de login)", "senha": f"{n}ª Senha", "login_senha": f"{n}° Login e senha"}[tipo]
            item["label"].configure(text=texto)

    def _coletar_itens_extras(self):
        saida = []
        for item in self.itens_extras:
            d = {"tipo": item["tipo"]}
            tem_conteudo = False
            if "login" in item:
                d["login"] = item["login"].get().strip()
                tem_conteudo = tem_conteudo or bool(d["login"])
            if "senha" in item:
                bruta = item["senha"].get()
                d["senha"] = _proteger_senha(bruta)
                tem_conteudo = tem_conteudo or bool(bruta)
            if "texto" in item:
                d["texto"] = item["texto"].get("1.0", "end-1c").strip()
                d["rotulo"] = item["rotulo"].get().strip()
                tem_conteudo = tem_conteudo or bool(d["texto"] or d["rotulo"])
            if tem_conteudo:
                saida.append(d)
        return saida

    def _limpar_itens_extras(self):
        for item in self.itens_extras:
            item["frame"].destroy()
        self.itens_extras = []

    def limpar_editor_senhas(self):
        self.senha_atual_id = None
        self._limpar_itens_extras()
        for w in self._widgets_editor_senhas():
            w.delete(0, tk.END)
            w.configure(state="disabled")
        for b in self._botoes_editor_senhas():
            b.configure(state="disabled")
        self._pasta_sincronizar_menu("senhas")

    def alternar_visibilidade_senha(self):
        self.senha_visivel = not self.senha_visivel
        self.entry_senha.configure(show="" if self.senha_visivel else "•")
        self.btn_mostrar_senha.configure(text=ICONE_OLHO_RISCADO if self.senha_visivel else ICONE_OLHO)

    def copiar_campo_senha(self, entry, botao):
        try:
            self.clipboard_clear()
            self.clipboard_append(entry.get())
            self.update()
        except Exception:
            pass
        botao.configure(text="Copiado!", fg_color=_C("#00FF66"), text_color=_C("#000000"))
        self.after(1500, lambda: botao.configure(text="Copiar", fg_color=_C("#1A1A1A"), text_color=COLOR_ACCENT))

    # ================= MÓDULO 3C: CONTADOR DE CARACTERES E PALAVRAS =================
    def setup_aba_contador(self):
        aba = self.frames_conteudo["🔤 Contador de Caracteres"]
        ctk.CTkLabel(aba, text="CONTADOR DE CARACTERES E PALAVRAS", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Digite ou cole o texto abaixo; a contagem é atualizada na hora.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 10))

        frame_stats = ctk.CTkFrame(aba, fg_color="transparent")
        frame_stats.pack(fill="x", padx=15)
        self.lbls_contador = {}
        itens = [("caracteres", "Caracteres"), ("sem_espacos", "Sem espaços"), ("palavras", "Palavras"), ("linhas", "Linhas"), ("paragrafos", "Parágrafos")]
        for col, (chave, rotulo) in enumerate(itens):
            frame_stats.grid_columnconfigure(col, weight=1, uniform="stats_contador")
            card = ctk.CTkFrame(frame_stats, fg_color=_C("#262626"), corner_radius=10)
            card.grid(row=0, column=col, padx=4, sticky="ew")
            lbl_num = ctk.CTkLabel(card, text="0", font=_f("Montserrat", 22, "bold"), text_color=COLOR_ACCENT)
            lbl_num.pack(pady=(10, 0))
            ctk.CTkLabel(card, text=rotulo, font=_f("Montserrat", 10, "bold"), text_color=COLOR_SUBTITLE).pack(pady=(0, 10))
            self.lbls_contador[chave] = lbl_num

        self.txt_contador = ctk.CTkTextbox(aba, fg_color=_C("#262626"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 13), border_width=0, wrap="word")
        self.txt_contador.pack(expand=True, fill="both", padx=15, pady=(12, 8))
        # <<Modified>> dispara em qualquer alteração (digitar, colar, recortar, apagar)
        self.txt_contador._textbox.bind("<<Modified>>", self._atualizar_contador, add="+")

        barra = ctk.CTkFrame(aba, fg_color="transparent")
        barra.pack(fill="x", padx=15, pady=(0, 12))
        for texto, comando in (("Colar", self._contador_colar), ("Copiar Texto", self._contador_copiar), ("Limpar", self._contador_limpar)):
            ctk.CTkButton(barra, text=texto, width=110, height=34, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=comando).pack(side="left", padx=(0, 8))

    def _atualizar_contador(self, event=None):
        tb = self.txt_contador._textbox
        if not tb.edit_modified():
            return
        tb.edit_modified(False)
        texto = tb.get("1.0", "end-1c")
        dados = {
            "caracteres": len(texto),
            "sem_espacos": len("".join(texto.split())),
            "palavras": len(texto.split()),
            "linhas": len(texto.splitlines()),
            "paragrafos": len([p for p in re.split(r"\n\s*\n", texto) if p.strip()]),
        }
        for chave, valor in dados.items():
            self.lbls_contador[chave].configure(text=f"{valor:,}".replace(",", "."))

    def _contador_colar(self):
        try:
            self.txt_contador.insert("insert", self.clipboard_get())
        except tk.TclError:
            pass

    def _contador_copiar(self):
        texto = self.txt_contador.get("1.0", "end-1c")
        if texto:
            self.clipboard_clear()
            self.clipboard_append(texto)
            self.update()

    def _contador_limpar(self):
        self.txt_contador.delete("1.0", "end")

    # ================= MÓDULO 4B: CALCULADORA DE PERCENTUAIS =================
    def setup_aba_percentuais(self):
        aba = self.frames_conteudo["💯 Calculadora de Percentuais"]
        ctk.CTkLabel(aba, text="CALCULADORA DE PERCENTUAIS", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Preencha os dois campos do cartão e clique em Calcular (ou aperte Enter).\nAceita 1.234,56 ou 1234.56.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center").pack(pady=(0, 8))

        scroll = ctk.CTkScrollableFrame(aba, fg_color="transparent")
        scroll.pack(expand=True, fill="both")

        def pct_de(p, v): return f"Resultado: {_fmt_br(p / 100 * v)}"
        def representa(a, b): return f"Resultado: {_fmt_br(a / b * 100)}%"
        def variacao(a, b):
            if a == 0:
                raise ZeroDivisionError
            v = (b - a) / a * 100
            if v > 0: return f"Aumento de {_fmt_br(v)}%"
            if v < 0: return f"Redução de {_fmt_br(abs(v))}%"
            return "Sem variação (0%)"
        def acresc_desc(p, v): return f"Com acréscimo: {_fmt_br(v * (1 + p / 100))}\nCom desconto: {_fmt_br(v * (1 - p / 100))}"
        def valor_total(a, p): return f"Resultado: {_fmt_br(a / (p / 100))}"

        # (título, frase [texto ou 0 = campo numérico], função)
        cartoes = [
            ("PORCENTAGEM DE UM VALOR", ["Quanto é", 0, "% de", 0, "?"], pct_de),
            ("QUANTO REPRESENTA", [0, "é quantos % de", 0, "?"], representa),
            ("VARIAÇÃO PERCENTUAL", ["De", 0, "para", 0], variacao),
            ("ACRÉSCIMO E DESCONTO", ["Aplicar", 0, "% sobre", 0], acresc_desc),
            ("VALOR TOTAL (INVERSO)", [0, "é", 0, "% de quanto?"], valor_total),
        ]

        for titulo, frase, funcao in cartoes:
            card = ctk.CTkFrame(scroll, fg_color=_C("#262626"), corner_radius=12)
            card.pack(fill="x", padx=10, pady=6)
            ctk.CTkLabel(card, text=titulo, font=_f("Montserrat", 12, "bold"), text_color=COLOR_VITA_BLUE).pack(anchor="w", padx=15, pady=(12, 6))
            linha = ctk.CTkFrame(card, fg_color="transparent")
            linha.pack(fill="x", padx=15)

            entradas = []
            for parte in frase:
                if parte == 0:
                    e = ctk.CTkEntry(linha, width=100, height=34, justify="center", fg_color=_C("#1A1A1A"), border_width=0, font=_f("Montserrat", 13))
                    e.pack(side="left", padx=4)
                    entradas.append(e)
                else:
                    ctk.CTkLabel(linha, text=parte, font=_f("Montserrat", 13), text_color=COLOR_ACCENT).pack(side="left", padx=2)

            lbl_res = ctk.CTkLabel(card, text="", font=_f("Montserrat", 14, "bold"), text_color=_C("#00FF66"), justify="left", anchor="w")
            lbl_res.pack(fill="x", padx=15, pady=(8, 12))

            def calcular(f=funcao, es=entradas, lbl=lbl_res):
                try:
                    a, b = (_parse_num_br(e.get()) for e in es)
                except ValueError:
                    lbl.configure(text="Preencha os dois campos com números válidos.", text_color=COLOR_DANGER)
                    return
                try:
                    lbl.configure(text=f(a, b), text_color=_C("#00FF66"))
                except ZeroDivisionError:
                    lbl.configure(text="Não é possível dividir por zero.", text_color=COLOR_DANGER)

            ctk.CTkButton(linha, text="Calcular", width=90, height=34, font=_f("Montserrat", 12, "bold"), command=calcular, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(side="right")
            for e in entradas:
                e.bind("<Return>", lambda ev, c=calcular: c())

    # ================= MÓDULO 7B: COMPRIMIR PDF =================
    def setup_aba_comprimir_pdf(self):
        aba = self.frames_conteudo["📉 Comprimir PDF"]
        frame = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame.pack(fill="x", padx=20, pady=(30, 15))

        ctk.CTkLabel(frame, text="COMPRIMIR PDF", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(frame, text="Reduz o tamanho de um PDF. Escolha o nível e depois o arquivo.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 15))

        self.descricoes_compressao = {
            "Leve": "Sem perda de qualidade: só remove dados redundantes. Reduz pouco.",
            "Média": "Recomendado: reduz a resolução das imagens para ~110 DPI, mantendo boa leitura.",
            "Forte": "Menor tamanho possível: imagens a ~72 DPI e mais compactadas. Pode perder nitidez.",
        }
        self.seg_compressao = ctk.CTkSegmentedButton(frame, values=["Leve", "Média", "Forte"], command=self._atualizar_desc_compressao, selected_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"))
        self.seg_compressao.pack(pady=(0, 10))
        self.lbl_desc_compressao = ctk.CTkLabel(frame, text="", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE, wraplength=480)
        self.lbl_desc_compressao.pack(pady=(0, 15))
        self.seg_compressao.set("Média")
        self._atualizar_desc_compressao("Média")

        ctk.CTkButton(frame, text="Selecionar PDF e Comprimir", width=230, height=40, font=_f("Montserrat", 12, "bold"), command=self.comprimir_pdf, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(pady=(5, 25))

    def _atualizar_desc_compressao(self, nivel):
        self.lbl_desc_compressao.configure(text=self.descricoes_compressao.get(nivel, ""))

    def comprimir_pdf(self):
        arquivo = filedialog.askopenfilename(title="Selecione o PDF para comprimir", filetypes=[("Arquivos PDF", "*.pdf")])
        if not arquivo:
            return
        nivel = self.seg_compressao.get()
        parametros = {
            "Média": dict(dpi_threshold=150, dpi_target=110, quality=75),
            "Forte": dict(dpi_threshold=110, dpi_target=72, quality=50),
        }
        aviso = ""
        documento = None
        try:
            self.configure(cursor="watch")
            self.update_idletasks()
            documento = fitz.open(arquivo)
            if documento.needs_pass:
                messagebox.showerror("Erro", "Este PDF está protegido por senha e não pode ser comprimido.")
                return
            if nivel in parametros:
                try:
                    documento.rewrite_images(**parametros[nivel])
                except AttributeError:
                    aviso = "\n\nObs.: sua versão do PyMuPDF não comprime imagens, então só a otimização sem perda foi aplicada. Para habilitar: pip install -U PyMuPDF"
            dados = documento.tobytes(garbage=4, clean=True, deflate=True, deflate_images=True, deflate_fonts=True)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao comprimir o PDF:\n{e}")
            return
        finally:
            if documento is not None:
                documento.close()
            self.configure(cursor="")

        tamanho_original = os.path.getsize(arquivo)
        if len(dados) >= tamanho_original:
            messagebox.showinfo("Sem ganho", f"Este PDF já está otimizado ({_fmt_tamanho(tamanho_original)}); não foi possível reduzi-lo mais com o nível {nivel}." + aviso)
            return

        base = os.path.splitext(os.path.basename(arquivo))[0]
        saida = filedialog.asksaveasfilename(title="Salvar PDF comprimido como...", initialdir=os.path.dirname(arquivo), initialfile=f"{base}_comprimido.pdf", defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not saida:
            return
        try:
            with open(saida, "wb") as f:
                f.write(dados)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar o arquivo:\n{e}")
            return
        reducao = (1 - len(dados) / tamanho_original) * 100
        messagebox.showinfo("Sucesso", f"PDF comprimido com sucesso!\n\nDe {_fmt_tamanho(tamanho_original)} para {_fmt_tamanho(len(dados))} ({_fmt_br(reducao, 1)}% menor).{aviso}")

    # ================= MÓDULO 8B: JUNTAR IMAGENS EM PDF =================
    def setup_aba_juntar_imagens(self):
        aba = self.frames_conteudo["📑 Juntar Imagens em PDF"]
        self.imagens_pdf = []

        ctk.CTkLabel(aba, text="JUNTAR IMAGENS EM UM PDF", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Adicione as imagens, ajuste a ordem (cada imagem vira uma página) e gere o PDF.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 10))

        barra = ctk.CTkFrame(aba, fg_color="transparent")
        barra.pack(fill="x", padx=15)
        ctk.CTkButton(barra, text="+ Adicionar Imagens", width=170, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.adicionar_imagens_pdf).pack(side="left", padx=(0, 8))
        ctk.CTkButton(barra, text="Limpar Lista", width=110, height=36, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", font=_f("Montserrat", 12, "bold"), command=self.limpar_imagens_pdf).pack(side="left")

        self.scroll_imagens_pdf = ctk.CTkScrollableFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        self.scroll_imagens_pdf.pack(expand=True, fill="both", padx=15, pady=10)

        self.var_a4_pdf = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(aba, text="Ajustar todas as páginas ao tamanho A4", variable=self.var_a4_pdf, font=_f("Montserrat", 12), text_color=COLOR_ACCENT, fg_color=COLOR_VITA_BLUE).pack(anchor="w", padx=20, pady=(0, 10))

        ctk.CTkButton(aba, text="Gerar PDF", height=40, font=_f("Montserrat", 12, "bold"), command=self.gerar_pdf_das_imagens, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(fill="x", padx=15, pady=(0, 15))
        self._renderizar_imagens_pdf()

    def adicionar_imagens_pdf(self):
        arquivos = filedialog.askopenfilenames(title="Selecione as imagens", filetypes=[("Imagens", "*.jpg *.jpeg *.png *.bmp *.webp *.tif *.tiff")])
        if arquivos:
            self.imagens_pdf.extend(arquivos)
            self._renderizar_imagens_pdf()

    def limpar_imagens_pdf(self):
        self.imagens_pdf = []
        self._renderizar_imagens_pdf()

    def _mover_imagem_pdf(self, i, delta):
        j = i + delta
        if 0 <= j < len(self.imagens_pdf):
            self.imagens_pdf[i], self.imagens_pdf[j] = self.imagens_pdf[j], self.imagens_pdf[i]
            self._renderizar_imagens_pdf()

    def _remover_imagem_pdf(self, i):
        if 0 <= i < len(self.imagens_pdf):
            del self.imagens_pdf[i]
            self._renderizar_imagens_pdf()

    def _renderizar_imagens_pdf(self):
        for w in self.scroll_imagens_pdf.winfo_children():
            w.destroy()
        if not self.imagens_pdf:
            ctk.CTkLabel(self.scroll_imagens_pdf, text="Nenhuma imagem adicionada ainda.", font=_f("Montserrat", 12, "italic"), text_color=COLOR_SUBTITLE).pack(pady=30)
            return
        for i, caminho in enumerate(self.imagens_pdf):
            linha = ctk.CTkFrame(self.scroll_imagens_pdf, fg_color=_C("#1A1A1A"), corner_radius=8)
            linha.pack(fill="x", pady=3, padx=3)
            nome = os.path.basename(caminho)
            if len(nome) > 42:
                nome = nome[:39] + "..."
            ctk.CTkLabel(linha, text=f"{i + 1}. {nome}", font=_f("Montserrat", 12), text_color=COLOR_ACCENT, anchor="w").pack(side="left", fill="x", expand=True, padx=(10, 5), pady=6)
            ctk.CTkButton(linha, text="✖", width=30, height=28, fg_color="transparent", hover_color=COLOR_DANGER, text_color=COLOR_ACCENT, command=lambda i=i: self._remover_imagem_pdf(i)).pack(side="right", padx=(0, 6))
            ctk.CTkButton(linha, text="▼", width=30, height=28, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=i: self._mover_imagem_pdf(i, 1)).pack(side="right")
            ctk.CTkButton(linha, text="▲", width=30, height=28, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=i: self._mover_imagem_pdf(i, -1)).pack(side="right")

    def _imagem_para_rgb(self, imagem):
        imagem = _ImageOps.exif_transpose(imagem)  # respeita a rotação das fotos de celular
        if imagem.mode in ("RGBA", "LA") or (imagem.mode == "P" and "transparency" in imagem.info):
            imagem = imagem.convert("RGBA")
            fundo = Image.new("RGB", imagem.size, "white")  # transparência vira fundo branco (não preto)
            fundo.paste(imagem, mask=imagem.split()[3])
            return fundo
        return imagem.convert("RGB")

    def _ajustar_a4(self, imagem):
        larg, alt = 1240, 1754  # A4 a 150 DPI
        if imagem.width > imagem.height:
            larg, alt = alt, larg  # imagem deitada -> página A4 deitada
        escala = min(larg / imagem.width, alt / imagem.height)
        novo = (max(1, int(imagem.width * escala)), max(1, int(imagem.height * escala)))
        redimensionada = imagem.resize(novo, getattr(Image, "Resampling", Image).LANCZOS)
        pagina = Image.new("RGB", (larg, alt), "white")
        pagina.paste(redimensionada, ((larg - novo[0]) // 2, (alt - novo[1]) // 2))
        return pagina

    def gerar_pdf_das_imagens(self):
        if not self.imagens_pdf:
            messagebox.showwarning("Atenção", "Adicione pelo menos uma imagem.")
            return
        saida = filedialog.asksaveasfilename(title="Salvar PDF como...", initialfile="imagens.pdf", defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not saida:
            return
        try:
            self.configure(cursor="watch")
            self.update_idletasks()
            paginas = []
            for caminho in self.imagens_pdf:
                with Image.open(caminho) as imagem:
                    pagina = self._imagem_para_rgb(imagem)
                if self.var_a4_pdf.get():
                    pagina = self._ajustar_a4(pagina)
                paginas.append(pagina)
            paginas[0].save(saida, "PDF", save_all=True, append_images=paginas[1:], resolution=150.0)
            messagebox.showinfo("Sucesso", f"PDF com {len(paginas)} página(s) gerado com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar o PDF:\n{e}")
        finally:
            self.configure(cursor="")

    # ================= MÓDULO 2B: GERADOR DE QR CODE =================
    def setup_aba_qrcode(self):
        aba = self.frames_conteudo["📱 Gerador de QR Code"]
        ctk.CTkLabel(aba, text="GERADOR DE QR CODE", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Informe o conteúdo e o nome do arquivo, gere a prévia e salve a imagem.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 10))

        corpo = ctk.CTkFrame(aba, fg_color="transparent")
        corpo.pack(expand=True, fill="both", padx=15, pady=(0, 10))

        esquerda = ctk.CTkFrame(corpo, fg_color=_C("#262626"), corner_radius=12)
        esquerda.pack(side="left", expand=True, fill="both", padx=(0, 10))

        ctk.CTkLabel(esquerda, text="Conteúdo (link, texto, Wi-Fi...)", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=15, pady=(15, 4))
        self.txt_qr = ctk.CTkTextbox(esquerda, height=110, fg_color=_C("#1A1A1A"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 13), border_width=0, wrap="word")
        self.txt_qr.pack(fill="x", padx=15)

        ctk.CTkLabel(esquerda, text="Nome do arquivo (sem extensão)", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=15, pady=(14, 4))
        self.entry_qr_nome = ctk.CTkEntry(esquerda, height=36, fg_color=_C("#1A1A1A"), border_width=0, font=_f("Montserrat", 13), placeholder_text="ex.: qrcode_site")
        self.entry_qr_nome.pack(fill="x", padx=15)

        ctk.CTkButton(esquerda, text="Gerar QR Code", height=40, font=_f("Montserrat", 12, "bold"), command=self.gerar_qrcode, fg_color=COLOR_VITA_BLUE).pack(fill="x", padx=15, pady=(18, 8))
        ctk.CTkButton(esquerda, text="Salvar Imagem", height=40, font=_f("Montserrat", 12, "bold"), command=self.salvar_qrcode, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(fill="x", padx=15, pady=(0, 15))

        direita = ctk.CTkFrame(corpo, fg_color=_C("#262626"), corner_radius=12, width=260)
        direita.pack(side="left", fill="y")
        direita.pack_propagate(False)
        self.lbl_qr_preview = ctk.CTkLabel(direita, text="A prévia aparece aqui", font=_f("Montserrat", 12, "italic"), text_color=COLOR_SUBTITLE)
        self.lbl_qr_preview.place(relx=0.5, rely=0.5, anchor="center")

    def _montar_qrcode(self):
        texto = self.txt_qr.get("1.0", "end").strip()
        if not texto:
            messagebox.showwarning("Atenção", "Digite o conteúdo do QR Code.")
            return None
        qr = _qrcode.QRCode(box_size=10, border=4)
        qr.add_data(texto)
        qr.make(fit=True)
        return qr.make_image(fill_color="black", back_color="white").get_image().convert("RGB")

    def gerar_qrcode(self):
        try:
            imagem = self._montar_qrcode()
            if imagem is None:
                return
            prev = imagem.resize((230, 230), getattr(Image, "Resampling", Image).NEAREST)
            self._qr_preview_ctk = ctk.CTkImage(light_image=prev, dark_image=prev, size=(230, 230))
            self.lbl_qr_preview.configure(image=self._qr_preview_ctk, text="")
        except ImportError:
            return  # a mensagem de instalação já foi exibida
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao gerar o QR Code:\n{e}")

    def salvar_qrcode(self):
        try:
            imagem = self._montar_qrcode()
            if imagem is None:
                return
            nome = _nome_arquivo_seguro(self.entry_qr_nome.get(), "qrcode")
            saida = filedialog.asksaveasfilename(title="Salvar QR Code", initialfile=nome, defaultextension=".png", filetypes=[("PNG", "*.png"), ("JPG", "*.jpg")])
            if not saida:
                return
            imagem.save(saida)
            messagebox.showinfo("Sucesso", "QR Code salvo com sucesso!")
        except ImportError:
            return
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar o QR Code:\n{e}")

    # ================= MÓDULO 4: CALCULADORA CIENTÍFICA =================
    def setup_aba_calculadora(self):
        aba = self.frames_conteudo["🧮 Calculadora Científica"]
        
        self.display_calc = ctk.CTkEntry(aba, font=_f("Segoe UI", 28, "bold"), justify="right", height=60, fg_color=_C("#121212"), border_width=0)
        self.display_calc.pack(fill="x", padx=20, pady=(20, 10))

        teclado_frame = ctk.CTkFrame(aba, fg_color="transparent")
        teclado_frame.pack(expand=True, fill="both", padx=20, pady=10)

        botoes_calc = [
            ('sin', 0, 0), ('cos', 0, 1), ('tan', 0, 2), ('pi', 0, 3), ('C', 0, 4, COLOR_DANGER),
            ('log', 1, 0), ('ln', 1, 1), ('(', 1, 2), (')', 1, 3), ('/', 1, 4, COLOR_VITA_BLUE),
            ('sqrt', 2, 0), ('7', 2, 1), ('8', 2, 2), ('9', 2, 3), ('*', 2, 4, COLOR_VITA_BLUE),
            ('^', 3, 0), ('4', 3, 1), ('5', 3, 2), ('6', 3, 3), ('-', 3, 4, COLOR_VITA_BLUE),
            ('e', 4, 0), ('1', 4, 1), ('2', 4, 2), ('3', 4, 3), ('+', 4, 4, COLOR_VITA_BLUE),
            ('!', 5, 0), ('0', 5, 1), ('.', 5, 2), ('DEL', 5, 3), ('=', 5, 4, _C("#00FF66"))
        ]

        for i in range(6):
            teclado_frame.rowconfigure(i, weight=1)
        for j in range(5):
            teclado_frame.columnconfigure(j, weight=1)

        for config in botoes_calc:
            txt = config[0]
            r = config[1]
            c = config[2]
            cor = config[3] if len(config) > 3 else _C("#262626")
            txt_color = _C("#000000") if txt == "=" else COLOR_ACCENT
            
            btn = ctk.CTkButton(
                teclado_frame, text=txt, font=_f("Segoe UI", 16, "bold"), 
                fg_color=cor, text_color=txt_color, hover_color=COLOR_HOVER if len(config) <= 3 else None,
                command=lambda t=txt: self.click_calculadora(t)
            )
            btn.grid(row=r, column=c, sticky="nsew", padx=3, pady=3)

    def click_calculadora(self, valor):
        atual = self.display_calc.get()
        
        if valor == 'C':
            self.display_calc.delete(0, tk.END)
        elif valor == 'DEL':
            self.display_calc.delete(len(atual)-1, tk.END)
        elif valor == '=':
            try:
                expressao = atual.replace('^', '**').replace('pi', str(math.pi)).replace('e', str(math.e))
                expressao = expressao.replace('sin', 'math.sin').replace('cos', 'math.cos').replace('tan', 'math.tan')
                expressao = expressao.replace('log', 'math.log10').replace('ln', 'math.log').replace('sqrt', 'math.sqrt')
                
                while '!' in expressao:
                    idx = expressao.find('!')
                    num = ""
                    i = idx - 1
                    while i >= 0 and (expressao[i].isdigit() or expressao[i] == '.'):
                        num = expressao[i] + num
                        i -= 1
                    expressao = expressao[:i+1] + f"math.factorial({int(num)})" + expressao[idx+1:]

                resultado = eval(expressao)
                self.display_calc.delete(0, tk.END)
                self.display_calc.insert(tk.END, str(resultado))
            except Exception:
                self.display_calc.delete(0, tk.END)
                self.display_calc.insert(tk.END, "Erro")
        else:
            if atual == "Erro":
                self.display_calc.delete(0, tk.END)
            self.display_calc.insert(tk.END, valor)


    # ================= MÓDULO 5: CALCULADORA DE HORAS =================
    def setup_aba_horas(self):
        aba = self.frames_conteudo["⏱️ Calculadora de Horas"]

        # --- 1ª OPÇÃO: DIFERENÇA ENTRE HORAS ---
        frame_diff = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_diff.pack(fill="x", padx=20, pady=(15, 10))
        ctk.CTkLabel(frame_diff, text="Diferença entre Horas", font=_f("Montserrat", 14, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 5))

        row3 = ctk.CTkFrame(frame_diff, fg_color="transparent")
        row3.pack(pady=10)
        self.entry_hora_ini = ctk.CTkEntry(row3, placeholder_text="Hora Inicial (HH:MM)", width=130, justify="center")
        self.entry_hora_ini.pack(side="left", padx=10)
        self.entry_hora_fim = ctk.CTkEntry(row3, placeholder_text="Hora Final (HH:MM)", width=130, justify="center")
        self.entry_hora_fim.pack(side="left", padx=10)

        ctk.CTkButton(frame_diff, text="Calcular Diferença", command=self.diff_horas, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold")).pack(pady=10)

        self.lbl_res_horas_diff = ctk.CTkLabel(frame_diff, text="Resultado: --:--", font=_f("Montserrat", 16, "bold"))
        self.lbl_res_horas_diff.pack(pady=(5, 15))

        # --- 2ª OPÇÃO: SOMAR MÚLTIPLAS HORAS (IDÊNTICO À IMAGEM ANEXADA) ---
        frame_add = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_add.pack(fill="both", expand=True, padx=20, pady=10)
        ctk.CTkLabel(frame_add, text="Somar Múltiplas Horas", font=_f("Montserrat", 14, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 5))

        container_multislot = ctk.CTkFrame(frame_add, fg_color="transparent")
        container_multislot.pack(fill="both", expand=True, padx=15, pady=5)

        # Lado Esquerdo: Lista Rolável de Slots
        self.frame_slots_scroll = ctk.CTkScrollableFrame(container_multislot, fg_color="transparent", width=260)
        self.frame_slots_scroll.pack(side="left", fill="both", expand=True, padx=(0, 10))

        # Grid interno para alinhar as colunas com perfeição
        self.slots_container = ctk.CTkFrame(self.frame_slots_scroll, fg_color="transparent")
        self.slots_container.pack(anchor="center")

        # Cabeçalhos das colunas
        ctk.CTkLabel(self.slots_container, text="Horas", font=_f("Montserrat", 12, "bold"), text_color=COLOR_SUBTITLE).grid(row=0, column=0, padx=5, pady=(0, 5))
        ctk.CTkLabel(self.slots_container, text="", width=10).grid(row=0, column=1)
        ctk.CTkLabel(self.slots_container, text="Minutos", font=_f("Montserrat", 12, "bold"), text_color=COLOR_SUBTITLE).grid(row=0, column=2, padx=5, pady=(0, 5))

        # Lado Direito: Caixa de Resultado Grande e Botões de Controle
        frame_controle = ctk.CTkFrame(container_multislot, fg_color="transparent")
        frame_controle.pack(side="right", fill="y", padx=(10, 0), pady=10)

        ctk.CTkLabel(frame_controle, text="Resultado", font=_f("Montserrat", 12, "bold"), text_color=COLOR_ACCENT).pack(pady=(0, 5))
        
        # Caixa estilizada do resultado
        self.frame_res_box = ctk.CTkFrame(frame_controle, fg_color=_C("#1A1A1A"), border_width=1, border_color=_C("#444444"), width=140, height=70)
        self.frame_res_box.pack(pady=(0, 15))
        self.frame_res_box.pack_propagate(False)
        
        self.lbl_soma_total = ctk.CTkLabel(self.frame_res_box, text="00:00", font=_f("Segoe UI", 26, "bold"), text_color=COLOR_ACCENT)
        self.lbl_soma_total.place(relx=0.5, rely=0.5, anchor="center")

        # Botão Limpar
        self.btn_limpar_slots = ctk.CTkButton(frame_controle, text="Limpar", fg_color=COLOR_VITA_BLUE, hover_color=_C("#1A66CC"), font=_f("Montserrat", 12, "bold"), command=self.limpar_slots, width=120, height=35)
        self.btn_limpar_slots.pack(pady=5)

        # Botão para expandir slots extras
        self.btn_add_slot = ctk.CTkButton(frame_controle, text="+ Adicionar Slot", fg_color=_C("#262626"), border_width=1, border_color=COLOR_SUBTITLE, hover_color=COLOR_HOVER, font=_f("Montserrat", 11, "bold"), command=self.adicionar_slot, width=120, height=30)
        self.btn_add_slot.pack(pady=5)

        # Inicializa com 5 slots padrão
        self.slots_horas = []
        for _ in range(5):
            self.adicionar_slot()

    def adicionar_slot(self):
        idx = len(self.slots_horas) + 1
        
        entry_h = ctk.CTkEntry(self.slots_container, width=65, justify="center", placeholder_text="00")
        entry_h.grid(row=idx, column=0, padx=5, pady=4)
        entry_h.bind("<KeyRelease>", self.atualizar_soma_total)

        lbl_colon = ctk.CTkLabel(self.slots_container, text=":", font=_f("Segoe UI", 14, "bold"), text_color=COLOR_SUBTITLE)
        lbl_colon.grid(row=idx, column=1, pady=4)

        entry_m = ctk.CTkEntry(self.slots_container, width=65, justify="center", placeholder_text="00")
        entry_m.grid(row=idx, column=2, padx=5, pady=4)
        entry_m.bind("<KeyRelease>", self.atualizar_soma_total)

        self.slots_horas.append({"h": entry_h, "m": entry_m, "colon": lbl_colon})

    def atualizar_soma_total(self, *args):
        total_minutos = 0
        for slot in self.slots_horas:
            h_str = slot["h"].get().strip()
            m_str = slot["m"].get().strip()

            try:
                h = int(h_str) if h_str else 0
            except ValueError:
                h = 0
            
            try:
                m = int(m_str) if m_str else 0
            except ValueError:
                m = 0

            if h < 0:
                total_minutos += h * 60 - abs(m)
            else:
                total_minutos += h * 60 + m

        sign = "-" if total_minutos < 0 else ""
        total_minutos = abs(total_minutos)
        horas_f = total_minutos // 60
        minutos_f = total_minutos % 60

        self.lbl_soma_total.configure(text=f"{sign}{horas_f:02d}:{minutos_f:02d}")

    def limpar_slots(self):
        for slot in self.slots_horas:
            slot["h"].destroy()
            slot["m"].destroy()
            slot["colon"].destroy()
        self.slots_horas = []
        for _ in range(5):
            self.adicionar_slot()
        self.lbl_soma_total.configure(text="00:00")

    def parse_hora(self, hora_str):
        sinal = -1 if "-" in hora_str else 1
        hora_str = re.sub(r'[^\d]', '', hora_str)
        if len(hora_str) == 4:
            h, m = int(hora_str[:2]), int(hora_str[2:])
        elif len(hora_str) <= 2 and len(hora_str) > 0:
            h, m = int(hora_str), 0
        elif len(hora_str) == 3:
            h, m = int(hora_str[:1]), int(hora_str[1:])
        else:
            raise ValueError
        return timedelta(hours=h, minutes=m) * sinal

    def format_timedelta(self, td):
        total_seconds = int(td.total_seconds())
        sign = "-" if total_seconds < 0 else ""
        total_seconds = abs(total_seconds)
        return f"{sign}{total_seconds // 3600:02d}:{(total_seconds % 3600) // 60:02d}"

    def diff_horas(self):
        try:
            h1, h2 = self.parse_hora(self.entry_hora_ini.get()), self.parse_hora(self.entry_hora_fim.get())
            diff = h2 - h1
            if diff.total_seconds() < 0: diff += timedelta(hours=24)
            self.lbl_res_horas_diff.configure(text=f"Resultado: {self.format_timedelta(diff)}")
        except: messagebox.showerror("Erro", "Formato de hora inválido.")


    # ================= MÓDULO 6: CALCULADORA DE DATAS =================
    def setup_aba_datas(self):
        aba = self.frames_conteudo["📅 Calculadora de Datas"]

        frame_add = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_add.pack(fill="x", padx=20, pady=(15, 10))
        ctk.CTkLabel(frame_add, text="Somar ou Subtrair Dias", font=_f("Montserrat", 14, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 5))

        row1 = ctk.CTkFrame(frame_add, fg_color="transparent")
        row1.pack(pady=10)
        self.entry_data1 = ctk.CTkEntry(row1, placeholder_text="DD/MM/AAAA", width=140, justify="center")
        self.entry_data1.pack(side="left", padx=10)
        self.entry_dias = ctk.CTkEntry(row1, placeholder_text="Dias (ex: 5, -3)", width=140, justify="center")
        self.entry_dias.pack(side="left", padx=10)

        ctk.CTkButton(frame_add, text="Calcular", command=self.calc_dias, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold")).pack(pady=10)
        self.lbl_res_data_add = ctk.CTkLabel(frame_add, text="Resultado: --/--/----", font=_f("Montserrat", 16, "bold"))
        self.lbl_res_data_add.pack(pady=(5, 15))


        frame_diff = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_diff.pack(fill="x", padx=20, pady=10)
        ctk.CTkLabel(frame_diff, text="Diferença entre Datas", font=_f("Montserrat", 14, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 5))

        row2 = ctk.CTkFrame(frame_diff, fg_color="transparent")
        row2.pack(pady=10)
        self.entry_data_ini = ctk.CTkEntry(row2, placeholder_text="Data Inicial", width=140, justify="center")
        self.entry_data_ini.pack(side="left", padx=10)
        self.entry_data_fim = ctk.CTkEntry(row2, placeholder_text="Data Final", width=140, justify="center")
        self.entry_data_fim.pack(side="left", padx=10)

        ctk.CTkButton(frame_diff, text="Calcular Diferença", command=self.diff_datas, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold")).pack(pady=10)
        self.lbl_res_data_diff = ctk.CTkLabel(frame_diff, text="Resultado: -- dias", font=_f("Montserrat", 16, "bold"))
        self.lbl_res_data_diff.pack(pady=(5, 15))

    def parse_data(self, data_str):
        data_str = re.sub(r'[^\d]', '', data_str)
        if len(data_str) == 8:
            return datetime.strptime(data_str, "%d%m%Y")
        elif len(data_str) == 6:
            return datetime.strptime(data_str, "%d%m%y")
        else:
            raise ValueError

    def calc_dias(self):
        texto_dias = self.entry_dias.get().strip()
        try:
            d = self.parse_data(self.entry_data1.get())
        except Exception:
            messagebox.showerror("Erro", "Data inicial inválida. Use DD/MM/AAAA ou DDMMAAAA.")
            return
        # Engano comum: digitar uma DATA no campo de dias. Nesse caso, mostra os dias entre as duas datas.
        parece_data = "/" in texto_dias or (texto_dias.isdigit() and len(texto_dias) == 8)
        if parece_data:
            try:
                d2 = self.parse_data(texto_dias)
            except Exception:
                parece_data = False
            else:
                self.lbl_res_data_add.configure(text=f"Resultado: {abs((d2 - d).days)} dias (de {d:%d/%m/%Y} até {d2:%d/%m/%Y})")
                self.entry_data1.delete(0, 'end')
                self.entry_data1.insert(0, d.strftime('%d/%m/%Y'))
                return
        try:
            dias = int(texto_dias.replace("+", "").replace(" ", ""))
        except ValueError:
            messagebox.showerror("Erro", "No campo de dias, digite um número inteiro (ex.: 30 para somar ou -30 para subtrair).\nPara saber quantos dias há entre duas datas, use o quadro de baixo.")
            return
        try:
            res = d + timedelta(days=dias)
        except OverflowError:
            messagebox.showerror("Erro", "O resultado passa do limite de datas (ano 1 a 9999).")
            return
        self.lbl_res_data_add.configure(text=f"Resultado: {res.strftime('%d/%m/%Y')}")
        self.entry_data1.delete(0, 'end')
        self.entry_data1.insert(0, d.strftime('%d/%m/%Y'))

    def diff_datas(self):
        try:
            d1, d2 = self.parse_data(self.entry_data_ini.get()), self.parse_data(self.entry_data_fim.get())
            res = (d2 - d1).days
            self.lbl_res_data_diff.configure(text=f"Resultado: {abs(res)} dias")
            
            self.entry_data_ini.delete(0, 'end')
            self.entry_data_ini.insert(0, d1.strftime('%d/%m/%Y'))
            self.entry_data_fim.delete(0, 'end')
            self.entry_data_fim.insert(0, d2.strftime('%d/%m/%Y'))
        except: messagebox.showerror("Erro", "Verifique as datas informadas. Padrão: DD/MM/AAAA ou DDMMAAAA")


    # ================= MÓDULO 7: UNIR E SEPARAR PDFs =================
    def setup_aba_pdf_tools(self):
        aba = ctk.CTkScrollableFrame(self.frames_conteudo["✂️ Unir e Separar PDFs"], fg_color="transparent")
        aba.pack(expand=True, fill="both")

        frame_unir = ctk.CTkFrame(aba, fg_color="transparent")
        frame_unir.pack(fill="x", padx=5, pady=(8, 5))
        self.org_unir = OrganizadorPDFs(self, frame_unir, titulo="UNIR PDFs", texto_juntar="Unir PDFs")

        frame_separar = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_separar.pack(fill="x", padx=20, pady=15)

        ctk.CTkLabel(frame_separar, text="SEPARAR PDF", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(frame_separar, text="Selecione um arquivo PDF para separá-lo página por página.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 15))
        ctk.CTkButton(frame_separar, text="Selecionar e Separar PDF", width=200, height=40, font=_f("Montserrat", 12, "bold"), command=self.separar_pdfs, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(pady=(5, 25))

    def separar_pdfs(self):
        arquivo = filedialog.askopenfilename(title="Selecione o PDF para separar", filetypes=[("Arquivos PDF", "*.pdf")])
        if arquivo:
            pasta_saida = filedialog.askdirectory(title="Selecione a pasta para salvar as páginas separadas")
            if pasta_saida:
                try:
                    reader = PdfReader(arquivo)
                    base_name = os.path.splitext(os.path.basename(arquivo))[0]
                    for i, page in enumerate(reader.pages):
                        writer = PdfWriter()
                        writer.add_page(page)
                        saida = os.path.join(pasta_saida, f"{base_name}_pag_{i+1}.pdf")
                        with open(saida, "wb") as f:
                            writer.write(f)
                    messagebox.showinfo("Sucesso", f"PDF separado em {len(reader.pages)} arquivos com sucesso!")
                except Exception as e:
                    messagebox.showerror("Erro", f"Erro ao separar o PDF:\n{e}")

    # ================= MÓDULO 8: PDF <-> JPG/PNG =================
    def setup_aba_pdf_imagem(self):
        aba = self.frames_conteudo["🖼️ Conversor entre PDF e Imagens"]

        frame_pdf_para_img = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_pdf_para_img.pack(fill="x", padx=20, pady=(30, 15))

        ctk.CTkLabel(frame_pdf_para_img, text="PDF PARA IMAGEM", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(frame_pdf_para_img, text="Selecione um PDF para converter cada página em uma imagem.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 15))

        frame_botoes_pdf_img = ctk.CTkFrame(frame_pdf_para_img, fg_color="transparent")
        frame_botoes_pdf_img.pack(pady=(5, 25))
        ctk.CTkButton(frame_botoes_pdf_img, text="Converter para JPG", width=170, height=40, font=_f("Montserrat", 12, "bold"), command=lambda: self.pdf_para_imagem("JPEG"), fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(side="left", padx=(0, 10))
        ctk.CTkButton(frame_botoes_pdf_img, text="Converter para PNG", width=170, height=40, font=_f("Montserrat", 12, "bold"), command=lambda: self.pdf_para_imagem("PNG"), fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(side="left")

        frame_img_para_pdf = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_img_para_pdf.pack(fill="x", padx=20, pady=15)

        ctk.CTkLabel(frame_img_para_pdf, text="IMAGEM PARA PDF", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(frame_img_para_pdf, text="Selecione uma ou mais imagens (JPG/PNG) para juntá-las em um único PDF.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 15))
        ctk.CTkButton(frame_img_para_pdf, text="Selecionar Imagens e Gerar PDF", width=230, height=40, font=_f("Montserrat", 12, "bold"), command=self.imagem_para_pdf, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(pady=(5, 25))

    def pdf_para_imagem(self, formato):
        arquivo = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("Arquivos PDF", "*.pdf")])
        if not arquivo:
            return
        pasta_saida = filedialog.askdirectory(title="Selecione a pasta para salvar as imagens")
        if not pasta_saida:
            return
        try:
            extensao = "jpg" if formato == "JPEG" else "png"
            documento = fitz.open(arquivo)
            base_name = os.path.splitext(os.path.basename(arquivo))[0]
            matriz = fitz.Matrix(2.0, 2.0)  # zoom 2x (~144 DPI), boa qualidade sem arquivos gigantes
            total_paginas = documento.page_count
            for i in range(total_paginas):
                pagina = documento.load_page(i)
                pixmap = pagina.get_pixmap(matrix=matriz)
                caminho_saida = os.path.join(pasta_saida, f"{base_name}_pag_{i + 1}.{extensao}")
                if formato == "JPEG":
                    # PyMuPDF não salva .jpg diretamente com boa compressão; convertemos via Pillow.
                    imagem = Image.frombytes("RGB", (pixmap.width, pixmap.height), pixmap.samples)
                    imagem.save(caminho_saida, "JPEG", quality=95)
                else:
                    pixmap.save(caminho_saida)
            documento.close()
            messagebox.showinfo("Sucesso", f"PDF convertido em {total_paginas} imagem(ns) .{extensao.upper()} com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao converter o PDF em imagem:\n{e}")

    def imagem_para_pdf(self):
        arquivos = filedialog.askopenfilenames(title="Selecione as imagens (JPG/PNG)", filetypes=[("Imagens", "*.jpg *.jpeg *.png"), ("JPG", "*.jpg *.jpeg"), ("PNG", "*.png")])
        if not arquivos:
            return
        saida = filedialog.asksaveasfilename(title="Salvar PDF como...", defaultextension=".pdf", filetypes=[("PDF", "*.pdf")])
        if not saida:
            return
        try:
            imagens = []
            for caminho in arquivos:
                imagem = Image.open(caminho)
                if imagem.mode != "RGB":
                    imagem = imagem.convert("RGB")
                imagens.append(imagem)

            primeira_imagem, *demais_imagens = imagens
            primeira_imagem.save(saida, save_all=True, append_images=demais_imagens)
            messagebox.showinfo("Sucesso", f"{len(imagens)} imagem(ns) convertida(s) em PDF com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao converter as imagens em PDF:\n{e}")

    # ================= MÓDULO 9: PNG <-> JPG =================
    def setup_aba_png_jpg(self):
        aba = self.frames_conteudo["🔁 Conversor entre Imagens"]

        frame_png_para_jpg = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_png_para_jpg.pack(fill="x", padx=20, pady=(30, 15))

        ctk.CTkLabel(frame_png_para_jpg, text="PNG PARA JPG", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(frame_png_para_jpg, text="Selecione uma ou mais imagens PNG para converter em JPG.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 15))
        ctk.CTkButton(frame_png_para_jpg, text="Selecionar e Converter para JPG", width=230, height=40, font=_f("Montserrat", 12, "bold"), command=lambda: self.converter_png_jpg("JPEG"), fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(pady=(5, 25))

        frame_jpg_para_png = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_jpg_para_png.pack(fill="x", padx=20, pady=15)

        ctk.CTkLabel(frame_jpg_para_png, text="JPG PARA PNG", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(frame_jpg_para_png, text="Selecione uma ou mais imagens JPG para converter em PNG.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 15))
        ctk.CTkButton(frame_jpg_para_png, text="Selecionar e Converter para PNG", width=230, height=40, font=_f("Montserrat", 12, "bold"), command=lambda: self.converter_png_jpg("PNG"), fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(pady=(5, 25))

    def converter_png_jpg(self, formato_destino):
        if formato_destino == "JPEG":
            arquivos = filedialog.askopenfilenames(title="Selecione as imagens PNG", filetypes=[("Imagens PNG", "*.png")])
        else:
            arquivos = filedialog.askopenfilenames(title="Selecione as imagens JPG", filetypes=[("Imagens JPG", "*.jpg *.jpeg")])
        if not arquivos:
            return

        pasta_saida = filedialog.askdirectory(title="Selecione a pasta para salvar as imagens convertidas")
        if not pasta_saida:
            return

        convertidas = 0
        for caminho in arquivos:
            try:
                imagem = Image.open(caminho)
                nome_sem_ext = os.path.splitext(os.path.basename(caminho))[0]
                if formato_destino == "JPEG":
                    if imagem.mode in ("RGBA", "P"):
                        imagem = imagem.convert("RGB")
                    caminho_saida = os.path.join(pasta_saida, f"{nome_sem_ext}.jpg")
                    imagem.save(caminho_saida, "JPEG", quality=95)
                else:
                    caminho_saida = os.path.join(pasta_saida, f"{nome_sem_ext}.png")
                    imagem.save(caminho_saida, "PNG")
                convertidas += 1
            except Exception as e:
                print(f"Erro ao converter {caminho}: {e}")

        extensao = "JPG" if formato_destino == "JPEG" else "PNG"
        messagebox.showinfo("Sucesso", f"{convertidas} imagem(ns) convertida(s) para .{extensao} com sucesso!")

    # ================= MÓDULO 10: XML/CSV PARA EXCEL =================
    def setup_aba_xml_csv_excel(self):
        aba = self.frames_conteudo["📊 XML ou CSV para Excel (BETA)"]

        frame_conversor = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_conversor.pack(fill="x", padx=20, pady=(30, 15))

        ctk.CTkLabel(frame_conversor, text="XML/CSV PARA EXCEL (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(
            frame_conversor,
            text="Selecione um arquivo .xml ou .csv para convertê-lo em uma\nplanilha Excel (.xlsx) já formatada.",
            font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center"
        ).pack(pady=(0, 15))
        ctk.CTkButton(frame_conversor, text="Selecionar Arquivo e Gerar Excel", width=230, height=40, font=_f("Montserrat", 12, "bold"), command=self.converter_xml_csv_para_excel, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(pady=(5, 25))

    def converter_xml_csv_para_excel(self):
        arquivo = filedialog.askopenfilename(
            title="Selecione o arquivo XML ou CSV",
            filetypes=[("XML ou CSV", "*.xml *.csv"), ("Arquivo XML", "*.xml"), ("Arquivo CSV", "*.csv")]
        )
        if not arquivo:
            return

        try:
            extensao = os.path.splitext(arquivo)[1].lower()

            # ---- Etapa 1: leitura com pandas ----
            if extensao == ".csv":
                try:
                    dados = pd.read_csv(arquivo, sep=None, engine="python", encoding="utf-8-sig")
                except Exception:
                    dados = pd.read_csv(arquivo, sep=";", encoding="latin-1")
            elif extensao == ".xml":
                dados = pd.read_xml(arquivo)
            else:
                messagebox.showwarning("Aviso", "Selecione um arquivo .xml ou .csv.")
                return

            if dados.empty:
                messagebox.showinfo("Informação", "Nenhum dado foi encontrado no arquivo selecionado.")
                return

            # ---- Etapa 2: limpeza e transformação simples dos dados ----
            dados = dados.dropna(how="all")
            for coluna in dados.select_dtypes(include="object").columns:
                dados[coluna] = dados[coluna].str.strip()

            saida = filedialog.asksaveasfilename(title="Salvar planilha Excel como...", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
            if not saida:
                return

            # ---- Etapa 3: escrita formatada com openpyxl (via pandas.ExcelWriter) ----
            with pd.ExcelWriter(saida, engine="openpyxl") as escritor:
                dados.to_excel(escritor, index=False, sheet_name="Dados")
                planilha = escritor.sheets["Dados"]

                for celula in planilha[1]:
                    celula.font = Font(bold=True)

                for coluna_celulas in planilha.columns:
                    letra_coluna = coluna_celulas[0].column_letter
                    maior_largura = max((len(str(c.value)) for c in coluna_celulas if c.value is not None), default=10)
                    planilha.column_dimensions[letra_coluna].width = min(maior_largura + 2, 50)

            messagebox.showinfo("Sucesso", f"Arquivo convertido para Excel com sucesso!\n{len(dados)} linha(s) exportada(s).")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao converter o arquivo para Excel:\n{e}")

    # ================= MÓDULO 11: LEITOR DE NF-E (BETA) =================
    def setup_aba_nfe(self):
        aba = self.frames_conteudo["🧾 Leitor de NF-e (BETA)"]
        self.nfe_dados_extraidos = None  # guarda o último XML lido, para o botão de exportar

        frame_topo = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_topo.pack(fill="x", padx=20, pady=(30, 15))

        ctk.CTkLabel(frame_topo, text="LEITOR DE NF-E (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(20, 10))
        ctk.CTkLabel(
            frame_topo,
            text="Selecione o XML de uma Nota Fiscal Eletrônica para extrair chave de acesso,\nemitente, destinatário, valores e itens.",
            font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center"
        ).pack(pady=(0, 15))

        frame_botoes_nfe = ctk.CTkFrame(frame_topo, fg_color="transparent")
        frame_botoes_nfe.pack(pady=(5, 25))
        ctk.CTkButton(frame_botoes_nfe, text="Selecionar XML e Extrair Dados", width=220, height=40, font=_f("Montserrat", 12, "bold"), command=self.ler_xml_nfe, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(side="left", padx=(0, 10))
        self.btn_exportar_nfe = ctk.CTkButton(frame_botoes_nfe, text="Exportar para Excel", width=170, height=40, font=_f("Montserrat", 12, "bold"), command=self.exportar_nfe_excel, fg_color="transparent", border_width=1, border_color=COLOR_SUBTITLE, text_color=COLOR_ACCENT, hover_color=COLOR_HOVER, state="disabled")
        self.btn_exportar_nfe.pack(side="left")

        self.textbox_nfe = ctk.CTkTextbox(aba, fg_color=_C("#1A1A1A"), text_color=_C("#FFFFFF"), font=_f("Consolas", 12), border_width=0, wrap="word")
        self.textbox_nfe.pack(expand=True, fill="both", padx=20, pady=(0, 20))
        self.textbox_nfe.insert("1.0", "Nenhuma NF-e carregada ainda.")
        self.textbox_nfe.configure(state="disabled")

    def _texto_xml_nfe(self, elemento, caminho):
        """Busca um campo dentro de um elemento do XML da NF-e, já tratando namespace e texto vazio."""
        if elemento is None:
            return ""
        alvo = elemento.find(caminho, NFE_NAMESPACE)
        return alvo.text.strip() if alvo is not None and alvo.text else ""

    def extrair_dados_nfe(self, caminho_arquivo):
        arvore = etree.parse(caminho_arquivo)
        raiz = arvore.getroot()

        # Funciona tanto para o XML "cru" da NF-e quanto para o protocolo completo
        # (nfeProc), já que procuramos a tag <infNFe> em qualquer profundidade.
        inf_nfe = raiz.find(".//nfe:infNFe", NFE_NAMESPACE)
        if inf_nfe is None:
            raise ValueError("Não foi encontrada a tag <infNFe> -- o arquivo selecionado não parece ser um XML de NF-e válido.")

        chave_acesso = (inf_nfe.get("Id") or "").replace("NFe", "", 1).strip()

        ide = inf_nfe.find("nfe:ide", NFE_NAMESPACE)
        emit = inf_nfe.find("nfe:emit", NFE_NAMESPACE)
        dest = inf_nfe.find("nfe:dest", NFE_NAMESPACE)
        total = inf_nfe.find("nfe:total/nfe:ICMSTot", NFE_NAMESPACE)

        cabecalho = {
            "Chave de Acesso": chave_acesso,
            "Número da NF-e": self._texto_xml_nfe(ide, "nfe:nNF"),
            "Série": self._texto_xml_nfe(ide, "nfe:serie"),
            "Data de Emissão": self._texto_xml_nfe(ide, "nfe:dhEmi") or self._texto_xml_nfe(ide, "nfe:dEmi"),
            "Natureza da Operação": self._texto_xml_nfe(ide, "nfe:natOp"),
            "Emitente": self._texto_xml_nfe(emit, "nfe:xNome"),
            "CNPJ/CPF Emitente": self._texto_xml_nfe(emit, "nfe:CNPJ") or self._texto_xml_nfe(emit, "nfe:CPF"),
            "Destinatário": self._texto_xml_nfe(dest, "nfe:xNome"),
            "CNPJ/CPF Destinatário": self._texto_xml_nfe(dest, "nfe:CNPJ") or self._texto_xml_nfe(dest, "nfe:CPF"),
            "Valor Total da NF-e": self._texto_xml_nfe(total, "nfe:vNF"),
            "Valor dos Produtos": self._texto_xml_nfe(total, "nfe:vProd"),
            "Valor do ICMS": self._texto_xml_nfe(total, "nfe:vICMS"),
            "Valor do IPI": self._texto_xml_nfe(total, "nfe:vIPI"),
        }

        itens = []
        for det in inf_nfe.findall("nfe:det", NFE_NAMESPACE):
            prod = det.find("nfe:prod", NFE_NAMESPACE)
            if prod is None:
                continue
            itens.append({
                "Item": det.get("nItem", ""),
                "Código": self._texto_xml_nfe(prod, "nfe:cProd"),
                "Descrição": self._texto_xml_nfe(prod, "nfe:xProd"),
                "NCM": self._texto_xml_nfe(prod, "nfe:NCM"),
                "CFOP": self._texto_xml_nfe(prod, "nfe:CFOP"),
                "Qtd.": self._texto_xml_nfe(prod, "nfe:qCom"),
                "Unid.": self._texto_xml_nfe(prod, "nfe:uCom"),
                "Valor Unit.": self._texto_xml_nfe(prod, "nfe:vUnCom"),
                "Valor Total": self._texto_xml_nfe(prod, "nfe:vProd"),
            })

        return cabecalho, itens

    def ler_xml_nfe(self):
        arquivo = filedialog.askopenfilename(title="Selecione o XML da NF-e", filetypes=[("Arquivo XML", "*.xml")])
        if not arquivo:
            return
        try:
            cabecalho, itens = self.extrair_dados_nfe(arquivo)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao ler o XML da NF-e:\n{e}")
            return

        self.nfe_dados_extraidos = {"cabecalho": cabecalho, "itens": itens}

        linhas = ["===== DADOS DA NOTA =====\n\n"]
        for chave, valor in cabecalho.items():
            linhas.append(f"{chave}: {valor or '-'}\n")

        linhas.append(f"\n===== ITENS ({len(itens)}) =====\n\n")
        if itens:
            for item in itens:
                linhas.append(
                    f"[{item['Item']}] {item['Descrição']}\n"
                    f"    NCM {item['NCM']} | CFOP {item['CFOP']} | Qtd {item['Qtd.']} {item['Unid.']} | "
                    f"Unit. {item['Valor Unit.']} | Total {item['Valor Total']}\n"
                )
        else:
            linhas.append("Nenhum item encontrado.\n")

        self.textbox_nfe.configure(state="normal")
        self.textbox_nfe.delete("1.0", "end")
        self.textbox_nfe.insert("1.0", "".join(linhas))
        self.textbox_nfe.configure(state="disabled")

        self.btn_exportar_nfe.configure(state="normal")

    def exportar_nfe_excel(self):
        if not self.nfe_dados_extraidos:
            messagebox.showwarning("Aviso", "Leia uma NF-e primeiro.")
            return

        saida = filedialog.asksaveasfilename(title="Salvar planilha da NF-e como...", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not saida:
            return

        try:
            cabecalho = self.nfe_dados_extraidos["cabecalho"]
            itens = self.nfe_dados_extraidos["itens"]

            colunas_itens = ["Item", "Código", "Descrição", "NCM", "CFOP", "Qtd.", "Unid.", "Valor Unit.", "Valor Total"]
            dados_cabecalho = pd.DataFrame(list(cabecalho.items()), columns=["Campo", "Valor"])
            dados_itens = pd.DataFrame(itens, columns=colunas_itens) if itens else pd.DataFrame(columns=colunas_itens)

            with pd.ExcelWriter(saida, engine="openpyxl") as escritor:
                dados_cabecalho.to_excel(escritor, index=False, sheet_name="Resumo")
                dados_itens.to_excel(escritor, index=False, sheet_name="Itens")

                for nome_planilha in ("Resumo", "Itens"):
                    planilha = escritor.sheets[nome_planilha]
                    for celula in planilha[1]:
                        celula.font = Font(bold=True)
                    for coluna_celulas in planilha.columns:
                        letra_coluna = coluna_celulas[0].column_letter
                        maior_largura = max((len(str(c.value)) for c in coluna_celulas if c.value is not None), default=10)
                        planilha.column_dimensions[letra_coluna].width = min(maior_largura + 2, 50)

            messagebox.showinfo("Sucesso", "Dados da NF-e exportados para Excel com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar a NF-e para Excel:\n{e}")

    def _definir_texto(self, textbox, texto):
        textbox.configure(state="normal")
        textbox.delete("1.0", "end")
        textbox.insert("1.0", texto)
        textbox.configure(state="disabled")

    def _copiar_para_area(self, texto):
        try:
            self.clipboard_clear()
            self.clipboard_append(texto)
            self.update()
        except Exception:
            pass

    # ================= MÓDULO 3D: PRAZOS DE VENCIMENTO =================
    DIAS_SEMANA = ["segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo"]

    def carregar_dados_prazos(self):
        self.prazos_data = {"avisar": True, "itens": []}
        if os.path.exists(ARQUIVO_PRAZOS):
            try:
                with open(ARQUIVO_PRAZOS, "r", encoding="utf-8") as f:
                    dados = json.load(f)
                if isinstance(dados, dict) and isinstance(dados.get("itens"), list):
                    self.prazos_data = {"avisar": bool(dados.get("avisar", True)), "itens": dados["itens"]}
            except Exception:
                pass

    def salvar_dados_prazos(self):
        try:
            with open(ARQUIVO_PRAZOS, "w", encoding="utf-8") as f:
                json.dump(self.prazos_data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar os prazos: {e}")

    def setup_aba_prazos(self):
        aba = self.frames_conteudo["📆 Prazos de Vencimento"]
        self.carregar_dados_prazos()

        # --- Cartão 1: dia útil do vencimento ---
        card1 = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        card1.pack(fill="x", padx=15, pady=(10, 8))
        ctk.CTkLabel(card1, text="O VENCIMENTO CAI EM DIA ÚTIL?", font=_f("Montserrat", 13, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(12, 6))
        linha = ctk.CTkFrame(card1, fg_color="transparent")
        linha.pack()
        self.entry_dia_util = ctk.CTkEntry(linha, placeholder_text="DD/MM/AAAA", width=150, height=34, justify="center", fg_color=_C("#1A1A1A"), border_width=0)
        self.entry_dia_util.pack(side="left", padx=(0, 8))
        self.entry_dia_util.bind("<Return>", lambda e: self.verificar_dia_util())
        ctk.CTkButton(linha, text="Verificar", width=90, height=34, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.verificar_dia_util).pack(side="left")
        self.var_fac_prazos = ctk.BooleanVar(value=True)
        ctk.CTkCheckBox(card1, text="Tratar Carnaval e Corpus Christi como sem expediente bancário", variable=self.var_fac_prazos, font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE, fg_color=COLOR_VITA_BLUE).pack(pady=(8, 4))
        self.lbl_dia_util = ctk.CTkLabel(card1, text="Considera feriados nacionais (estaduais e municipais não entram).", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="left", wraplength=560)
        self.lbl_dia_util.pack(padx=15, pady=(2, 12))

        # --- Cartão 2: lista de prazos ---
        card2 = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        card2.pack(expand=True, fill="both", padx=15, pady=(0, 10))
        cab = ctk.CTkFrame(card2, fg_color="transparent")
        cab.pack(fill="x", padx=15, pady=(12, 6))
        ctk.CTkLabel(cab, text="MEUS PRAZOS", font=_f("Montserrat", 13, "bold"), text_color=COLOR_VITA_BLUE).pack(side="left")
        self.var_avisar_prazos = ctk.BooleanVar(value=self.prazos_data.get("avisar", True))
        ctk.CTkSwitch(cab, text="Avisar ao abrir o app", variable=self.var_avisar_prazos, command=self._alternar_aviso_prazos, font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE).pack(side="right")

        add = ctk.CTkFrame(card2, fg_color="transparent")
        add.pack(fill="x", padx=15)
        self.entry_prazo_desc = ctk.CTkEntry(add, placeholder_text="Descrição (ex.: DAS - Cliente X)", height=34, fg_color=_C("#1A1A1A"), border_width=0)
        self.entry_prazo_desc.pack(side="left", expand=True, fill="x", padx=(0, 8))
        self.entry_prazo_data = ctk.CTkEntry(add, placeholder_text="DD/MM/AAAA", width=110, height=34, justify="center", fg_color=_C("#1A1A1A"), border_width=0)
        self.entry_prazo_data.pack(side="left", padx=(0, 8))
        self.entry_prazo_data.bind("<Return>", lambda e: self.adicionar_prazo())
        ctk.CTkButton(add, text="Adicionar", width=90, height=34, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.adicionar_prazo).pack(side="left")

        self.scroll_prazos = ctk.CTkScrollableFrame(card2, fg_color=_C("#1A1A1A"), corner_radius=8)
        self.scroll_prazos.pack(expand=True, fill="both", padx=15, pady=12)
        self._renderizar_prazos()
        self.after(1500, self._avisar_prazos_ao_abrir)

    def _eh_util(self, d, facultativos):
        return d.weekday() < 5 and d not in _feriados_br(d.year, facultativos)

    def _motivo_nao_util(self, d, facultativos):
        if d.weekday() == 5: return "sábado"
        if d.weekday() == 6: return "domingo"
        nome = _feriados_br(d.year, facultativos).get(d)
        return f"feriado: {nome}" if nome else None

    def _dia_util_vizinho(self, d, passo, facultativos):
        while True:
            d += timedelta(days=passo)
            if self._eh_util(d, facultativos):
                return d

    def verificar_dia_util(self):
        try:
            d = self.parse_data(self.entry_dia_util.get()).date()
        except ValueError:
            messagebox.showerror("Erro", "Data inválida. Use DD/MM/AAAA ou DDMMAAAA.")
            return
        self.entry_dia_util.delete(0, "end")
        self.entry_dia_util.insert(0, d.strftime("%d/%m/%Y"))
        fac = self.var_fac_prazos.get()
        motivo = self._motivo_nao_util(d, fac)
        fmt = lambda x: f"{x.strftime('%d/%m/%Y')} ({self.DIAS_SEMANA[x.weekday()]})"
        if motivo is None:
            self.lbl_dia_util.configure(text=f"✔ {fmt(d)} é dia útil: vence normalmente.", text_color=_C("#00FF66"))
        else:
            ant = self._dia_util_vizinho(d, -1, fac)
            prox = self._dia_util_vizinho(d, 1, fac)
            self.lbl_dia_util.configure(
                text=f"✖ {fmt(d)} não é dia útil ({motivo}).\nDia útil anterior (se antecipar): {fmt(ant)}\nPróximo dia útil (se prorrogar): {fmt(prox)}\nConfira na legislação se o tributo antecipa ou prorroga.",
                text_color=_C("#FFB300"))

    def _status_prazo(self, item):
        d = datetime.strptime(item["data"], "%Y-%m-%d").date()
        if item.get("concluido"):
            return "Concluído", COLOR_SUBTITLE
        delta = (d - datetime.now().date()).days
        if delta < 0: texto, cor = f"Vencido há {-delta} dia(s)", COLOR_DANGER
        elif delta == 0: texto, cor = "Vence hoje", _C("#FFB300")
        elif delta == 1: texto, cor = "Vence amanhã", _C("#FFB300")
        elif delta <= 3: texto, cor = f"Faltam {delta} dias", _C("#FFB300")
        else: texto, cor = f"Faltam {delta} dias", _C("#00FF66")
        if not self._eh_util(d, True):
            texto += "  •  cai em dia não útil"
        return texto, cor

    def adicionar_prazo(self):
        descricao = self.entry_prazo_desc.get().strip()
        if not descricao:
            messagebox.showwarning("Atenção", "Digite a descrição do prazo.")
            return
        try:
            d = self.parse_data(self.entry_prazo_data.get())
        except ValueError:
            messagebox.showerror("Erro", "Data inválida. Use DD/MM/AAAA ou DDMMAAAA.")
            return
        self.prazos_data["itens"].append({"id": str(uuid.uuid4()), "descricao": descricao, "data": d.strftime("%Y-%m-%d"), "concluido": False})
        self.salvar_dados_prazos()
        self.entry_prazo_desc.delete(0, "end")
        self.entry_prazo_data.delete(0, "end")
        self._renderizar_prazos()

    def _concluir_prazo(self, prazo_id):
        for item in self.prazos_data["itens"]:
            if item.get("id") == prazo_id:
                item["concluido"] = not item.get("concluido", False)
        self.salvar_dados_prazos()
        self._renderizar_prazos()

    def _excluir_prazo(self, prazo_id):
        if messagebox.askyesno("Confirmar", "Excluir este prazo?"):
            self.prazos_data["itens"] = [i for i in self.prazos_data["itens"] if i.get("id") != prazo_id]
            self.salvar_dados_prazos()
            self._renderizar_prazos()

    def _alternar_aviso_prazos(self):
        self.prazos_data["avisar"] = bool(self.var_avisar_prazos.get())
        self.salvar_dados_prazos()

    def _renderizar_prazos(self):
        for w in self.scroll_prazos.winfo_children():
            w.destroy()
        validos = []
        for item in self.prazos_data["itens"]:
            try:
                validos.append((item.get("concluido", False), datetime.strptime(item["data"], "%Y-%m-%d").date(), item))
            except Exception:
                continue
        if not validos:
            ctk.CTkLabel(self.scroll_prazos, text="Nenhum prazo cadastrado.", font=_f("Montserrat", 12, "italic"), text_color=COLOR_SUBTITLE).pack(pady=25)
            return
        for concluido, d, item in sorted(validos, key=lambda x: (x[0], x[1])):
            linha = ctk.CTkFrame(self.scroll_prazos, fg_color=_C("#262626"), corner_radius=8)
            linha.pack(fill="x", pady=3, padx=3)
            ctk.CTkButton(linha, text="✖", width=30, height=28, fg_color="transparent", hover_color=COLOR_DANGER, text_color=COLOR_ACCENT, command=lambda i=item["id"]: self._excluir_prazo(i)).pack(side="right", padx=(0, 6))
            ctk.CTkButton(linha, text="↺" if concluido else "✔", width=30, height=28, fg_color="transparent", hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, command=lambda i=item["id"]: self._concluir_prazo(i)).pack(side="right")
            texto_frame = ctk.CTkFrame(linha, fg_color="transparent")
            texto_frame.pack(side="left", fill="x", expand=True, padx=10, pady=6)
            ctk.CTkLabel(texto_frame, text=f"{d.strftime('%d/%m/%Y')}  •  {item.get('descricao', '')}", font=_f("Montserrat", 12, "bold"), text_color=COLOR_SUBTITLE if concluido else COLOR_ACCENT, anchor="w", justify="left", wraplength=360).pack(fill="x")
            status, cor = self._status_prazo(item)
            ctk.CTkLabel(texto_frame, text=status, font=_f("Montserrat", 11), text_color=cor, anchor="w").pack(fill="x")

    def _avisar_prazos_ao_abrir(self):
        if not self.prazos_data.get("avisar", True):
            return
        hoje = datetime.now().date()
        urgentes = []
        for item in self.prazos_data["itens"]:
            try:
                d = datetime.strptime(item["data"], "%Y-%m-%d").date()
            except Exception:
                continue
            if not item.get("concluido") and (d - hoje).days <= 3:
                urgentes.append((d, item))
        if not urgentes:
            return
        urgentes.sort(key=lambda x: x[0])
        linhas = []
        for d, item in urgentes[:10]:
            status, _ = self._status_prazo(item)
            linhas.append(f"• {d.strftime('%d/%m/%Y')} - {item.get('descricao', '')} ({status.split('  •')[0]})")
        if len(urgentes) > 10:
            linhas.append(f"... e mais {len(urgentes) - 10}.")
        messagebox.showwarning("Prazos de vencimento", "Atenção aos prazos:\n\n" + "\n".join(linhas))

    # ================= MÓDULO 2C: CONSULTA DE CNPJ =================
    def setup_aba_cnpj(self):
        aba = self.frames_conteudo["🏢 Consulta de CNPJ"]
        self.cnpj_dados = []

        ctk.CTkLabel(aba, text="CONSULTA DE CNPJ", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Consulta dados públicos do CNPJ (precisa de internet). Escolha a forma de consulta:", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 6))
        self.seg_fonte_cnpj = ctk.CTkSegmentedButton(aba, values=["Invertexto (mais recomendada)", "BrasilAPI"], command=self._cnpj_trocar_fonte, font=_f("Montserrat", 11, "bold"))
        self.seg_fonte_cnpj.set("BrasilAPI" if CONFIG.get("fonte_cnpj") == "brasilapi" else "Invertexto (mais recomendada)")
        self.seg_fonte_cnpj.pack(pady=(0, 4))
        self.btn_token_inv = ctk.CTkButton(aba, text="🔑 Token da Invertexto", width=180, height=28, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 10, "bold"), command=lambda: self._pedir_token_invertexto(False), state="normal" if CONFIG.get("fonte_cnpj") != "brasilapi" else "disabled")
        self.btn_token_inv.pack(pady=(0, 6))
        ctk.CTkLabel(aba, text="⚠ Atenção: as informações podem conter erros ou estar desatualizadas. Confira os dados antes de usá-los.", font=_f("Montserrat", 11, "bold"), text_color=_C("#FFB300"), wraplength=560, justify="center").pack(pady=(0, 8))

        linha = ctk.CTkFrame(aba, fg_color="transparent")
        linha.pack()
        self.entry_cnpj = ctk.CTkEntry(linha, width=260, height=38, justify="center", font=_f("Montserrat", 14), fg_color=_C("#262626"), border_width=0, placeholder_text="00.000.000/0000-00")
        self.entry_cnpj.pack(side="left", padx=(0, 8))
        self.entry_cnpj.bind("<Return>", lambda e: self.consultar_cnpj())
        ctk.CTkButton(linha, text="Colar", width=70, height=38, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._colar_cnpj).pack(side="left", padx=(0, 8))
        self.btn_cnpj = ctk.CTkButton(linha, text="Consultar", width=110, height=38, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.consultar_cnpj)
        self.btn_cnpj.pack(side="left")

        self.lbl_status_cnpj = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE)
        self.lbl_status_cnpj.pack(pady=(8, 4))

        # "Saiba Mais" e "Copiar Tudo" são empacotados primeiro, no rodapé, para nunca ficarem cortados em janelas baixas.
        self.btn_saiba_mais_cnpj = ctk.CTkLabel(aba, text="Saiba Mais", font=_f("Montserrat", 11, "bold", "italic"), text_color=COLOR_ACCENT, cursor="hand2")
        self.btn_saiba_mais_cnpj.pack(side="bottom", pady=(0, 10))
        ctk.CTkButton(aba, text="Copiar Tudo", height=36, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._copiar_tudo_cnpj).pack(side="bottom", fill="x", padx=15, pady=(0, 6))
        self.scroll_cnpj = ctk.CTkScrollableFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        self.scroll_cnpj.pack(expand=True, fill="both", padx=15, pady=(0, 8))
        self.btn_saiba_mais_cnpj.bind("<Enter>", lambda e: self.btn_saiba_mais_cnpj.configure(text_color=_C("#808080")))
        self.btn_saiba_mais_cnpj.bind("<Leave>", lambda e: self.btn_saiba_mais_cnpj.configure(text_color=COLOR_ACCENT))
        self.btn_saiba_mais_cnpj.bind("<Button-1>", lambda e: self.mostrar_overlay_saiba_mais_cnpj())

    def _colar_cnpj(self):
        try:
            texto = self.clipboard_get()
        except tk.TclError:
            return
        self.entry_cnpj.delete(0, "end")
        self.entry_cnpj.insert(0, texto.strip())

    def _cnpj_nome_fonte(self):
        return "Invertexto" if CONFIG.get("fonte_cnpj") != "brasilapi" else "BrasilAPI"

    def _cnpj_trocar_fonte(self, valor):
        CONFIG["fonte_cnpj"] = "brasilapi" if valor == "BrasilAPI" else "invertexto"
        _salvar_config()
        self.btn_token_inv.configure(state="normal" if CONFIG["fonte_cnpj"] == "invertexto" else "disabled")
        self.lbl_status_cnpj.configure(text=f"Forma de consulta: {self._cnpj_nome_fonte()}.", text_color=COLOR_SUBTITLE)

    def _pedir_token_invertexto(self, reconsultar=False):
        v = self._dialogo_campos("Token da Invertexto",
                                 "Para consultar pela Invertexto é preciso um token: crie uma conta em api.invertexto.com e copie o seu token (confira lá os limites do seu plano). Cole-o abaixo. Ele fica guardado só neste computador, protegido pelo Windows.",
                                 [("Token", False)], "Salvar")
        if v is None:
            return
        token = v[0].strip()
        if not token:
            messagebox.showwarning("Atenção", "Cole o token para continuar.")
            return
        CONFIG["token_invertexto"] = _proteger_token(token)
        _salvar_config()
        self.lbl_status_cnpj.configure(text="✔ Token da Invertexto salvo.", text_color=_C("#00FF66"))
        if reconsultar and len(_limpar_cnpj(self.entry_cnpj.get())) == 14:
            self.consultar_cnpj()

    def consultar_cnpj(self):
        cnpj = _limpar_cnpj(self.entry_cnpj.get())
        if len(cnpj) != 14:
            self.lbl_status_cnpj.configure(text="O CNPJ deve ter 14 caracteres.", text_color=COLOR_DANGER)
            return
        if not _cnpj_valido(cnpj):
            self.lbl_status_cnpj.configure(text="CNPJ inválido: os dígitos verificadores não conferem.", text_color=COLOR_DANGER)
            return
        self.entry_cnpj.delete(0, "end")
        self.entry_cnpj.insert(0, _fmt_cnpj(cnpj))
        self.btn_cnpj.configure(state="disabled", text="Consultando...")
        self.lbl_status_cnpj.configure(text=f"Buscando dados na {self._cnpj_nome_fonte()}...", text_color=COLOR_SUBTITLE)
        import queue, threading
        fila = queue.Queue()
        threading.Thread(target=self._buscar_cnpj_thread, args=(cnpj, fila, CONFIG.get("fonte_cnpj"), _revelar_token(CONFIG.get("token_invertexto", ""))), daemon=True).start()
        self.after(150, lambda: self._checar_fila_cnpj(fila))

    @staticmethod
    def _buscar_cnpj_thread(cnpj, fila, fonte, token):
        # Roda fora da thread da interface para o app não travar enquanto a internet responde.
        import urllib.error
        try:
            nota = ""
            if fonte != "brasilapi":
                if not token:
                    fila.put(("semtoken", None))
                    return
                try:
                    fila.put(("ok", ("Invertexto", _montar_dados_cnpj_invertexto(_consultar_cnpj_invertexto(cnpj, token)), "")))
                    return
                except urllib.error.HTTPError as e:
                    if e.code in (401, 403):
                        fila.put(("token_recusado", e.code))
                        return
                    if e.code == 404:
                        raise
                    nota = f"A Invertexto respondeu com erro {e.code}; os dados abaixo vieram da BrasilAPI."
                except (urllib.error.URLError, TimeoutError, ValueError):
                    nota = "Não foi possível falar com a Invertexto; os dados abaixo vieram da BrasilAPI."
            fila.put(("ok", ("BrasilAPI", _consultar_cnpj_api(cnpj), nota)))  # BrasilAPI + endereço completado pelo CEP (ViaCEP), se faltar
        except urllib.error.HTTPError as e:
            fila.put(("http", e.code))
        except (urllib.error.URLError, TimeoutError):
            fila.put(("rede", None))
        except Exception as e:
            fila.put(("erro", str(e)))

    def _checar_fila_cnpj(self, fila):
        import queue
        try:
            tipo, valor = fila.get_nowait()
        except queue.Empty:
            self.after(150, lambda: self._checar_fila_cnpj(fila))
            return
        self.btn_cnpj.configure(state="normal", text="Consultar")
        if tipo == "ok":
            fonte, dados, nota = valor
            self.cnpj_dados = (self._montar_dados_cnpj(dados) if fonte == "BrasilAPI" else dados) + [("Fonte da consulta", fonte)]
            self._renderizar_cnpj()
            if nota:
                self.lbl_status_cnpj.configure(text="⚠ " + nota, text_color=_C("#FFB300"))
            else:
                self.lbl_status_cnpj.configure(text=f"✔ Consulta concluída ({fonte}).", text_color=_C("#00FF66"))
            return
        if tipo == "semtoken":
            self.lbl_status_cnpj.configure(text="Para consultar pela Invertexto, informe o seu token (ou escolha a BrasilAPI).", text_color=_C("#FFB300"))
            self._pedir_token_invertexto(reconsultar=True)
            return
        if tipo == "token_recusado":
            self.lbl_status_cnpj.configure(text=f"A Invertexto recusou o token (erro {valor}). Confira se ele está correto.", text_color=COLOR_DANGER)
            if messagebox.askyesno("Token recusado", "A Invertexto recusou o token. Deseja informar outro token agora?"):
                self._pedir_token_invertexto(reconsultar=True)
            return
        nome = self._cnpj_nome_fonte()
        mensagens = {404: "CNPJ não encontrado na base.", 400: f"A {nome} não aceitou este CNPJ.", 429: "Muitas consultas seguidas ou limite do plano atingido. Aguarde um instante e tente de novo."}
        if tipo == "http":
            texto = mensagens.get(valor, f"A {nome} respondeu com erro {valor}. Tente novamente mais tarde.")
        elif tipo == "rede":
            texto = "Não foi possível conectar. Verifique sua internet."
        else:
            texto = f"Erro na consulta: {valor}"
        self.lbl_status_cnpj.configure(text=texto, text_color=COLOR_DANGER)

    def _montar_dados_cnpj(self, d):
        def sim_nao(v): return "Não informado" if v is None else ("Sim" if v else "Não")
        dados = []
        def add(campo, valor):
            if valor not in (None, "", []):
                dados.append((campo, str(valor)))

        cnpj = _limpar_cnpj(str(d.get("cnpj") or ""))
        add("CNPJ", _fmt_cnpj(cnpj) if len(cnpj) == 14 else cnpj)
        add("Razão Social", d.get("razao_social"))
        add("Nome Fantasia", d.get("nome_fantasia"))
        add("Matriz/Filial", d.get("descricao_identificador_matriz_filial"))
        add("Situação Cadastral", d.get("descricao_situacao_cadastral"))
        add("Data da Situação", _data_xml_br(d.get("data_situacao_cadastral") or ""))
        motivo = d.get("descricao_motivo_situacao_cadastral")
        if motivo and motivo.upper() != "SEM MOTIVO":
            add("Motivo da Situação", motivo)
        add("Início das Atividades", _data_xml_br(d.get("data_inicio_atividade") or ""))
        add("Natureza Jurídica", d.get("natureza_juridica"))
        add("Porte", d.get("descricao_porte") or d.get("porte"))
        capital = d.get("capital_social")
        if isinstance(capital, (int, float)) and not isinstance(capital, bool):
            capital_txt = "R$ " + _fmt_br(capital, 2)
            try:  # sempre mostra o valor por extenso ao lado: R$ 10,00 (dez reais)
                capital_txt += f" ({_numero_por_extenso(f'{capital:.2f}'.replace('.', ','), moeda=True)[0]})"
            except Exception:
                pass
            add("Capital Social", capital_txt)
        if d.get("cnae_fiscal") is not None:
            add("Atividade Principal", _cnae_com_dispensa(d.get("cnae_fiscal"), d.get("cnae_fiscal_descricao")))
        # Inclui todas as secundárias, inclusive as "(Dispensada *)" (código 0000-0/00 ou 9999-9/99).
        secundarias = [_cnae_com_dispensa(c.get("codigo"), c.get("descricao"))
                       for c in (d.get("cnaes_secundarios") or []) if isinstance(c, dict) and (c.get("codigo") is not None or c.get("descricao"))]
        add("Atividades Secundárias", "\n".join(secundarias))
        # Formato: Rua NOME, N° 0 (COMPL.: ...) | BAIRRO, MUNICIPIO - UF | 00000-000
        # Se o logradouro veio do ViaCEP, ele já traz o tipo ("Rua X"): o tipo da BrasilAPI não é usado.
        tipo_log = "" if d.get("_logradouro_com_tipo") else (d.get("descricao_tipo_de_logradouro") or "").strip().capitalize()
        rua = " ".join(x for x in (tipo_log, (d.get("logradouro") or "").strip()) if x)
        if (d.get("numero") or "").strip():
            rua += f", N° {d['numero'].strip()}"
        if (d.get("complemento") or "").strip():
            rua += f" (COMPL.: {d['complemento'].strip()})"
        cidade_uf = " - ".join(x for x in ((d.get("municipio") or "").strip(), (d.get("uf") or "").strip()) if x)
        local = ", ".join(x for x in ((d.get("bairro") or "").strip(), cidade_uf) if x)
        cep = re.sub(r"\D", "", str(d.get("cep") or ""))
        cep = f"{cep[:5]}-{cep[5:]}" if len(cep) == 8 else cep
        # Se a API não trouxe qualquer parte do endereço (exceto o complemento), não mostra endereço parcial: avisa para consultar a fonte oficial.
        campos_obrigatorios = ["logradouro", "numero", "bairro", "municipio", "uf"]
        if not d.get("_logradouro_com_tipo"):
            campos_obrigatorios.insert(0, "descricao_tipo_de_logradouro")
        if any(not str(d.get(c) or "").strip() for c in campos_obrigatorios) or len(cep) != 9:
            add("Endereço", "Endereço incompleto na base da API. Por favor, faça a consulta real.")
        else:
            add("Endereço", " | ".join(x for x in (rua, local, cep) if x))
            completado = d.get("_completado_cep")
            if completado:
                add("Obs. do Endereço", f"{', '.join(completado[0])} completado(s) pelo {completado[1]} a partir do CEP.")
        tels = [_fmt_tel(t) for t in (d.get("ddd_telefone_1"), d.get("ddd_telefone_2")) if t]
        add("Telefone", " / ".join(tels))
        add("E-mail", (d.get("email") or "").lower())
        add("Optante pelo Simples", sim_nao(d.get("opcao_pelo_simples")))
        add("Optante pelo MEI", sim_nao(d.get("opcao_pelo_mei")))
        regimes = [r for r in (d.get("regime_tributario") or []) if isinstance(r, dict)]
        if regimes:
            ultimo = max(regimes, key=lambda r: r.get("ano") or 0)
            add("Regime Tributário", f"{ultimo.get('forma_de_tributacao', '')} ({ultimo.get('ano', '')})")
        socios = [f"{s.get('nome_socio', '')} - {s.get('qualificacao_socio', '')}".strip(" -") for s in (d.get("qsa") or []) if isinstance(s, dict)]
        add("Sócios/Administradores", "\n".join(socios))
        return dados

    def _renderizar_cnpj(self):
        for w in self.scroll_cnpj.winfo_children():
            w.destroy()
        for campo, valor in self.cnpj_dados:
            linha = ctk.CTkFrame(self.scroll_cnpj, fg_color=_C("#1A1A1A"), corner_radius=8)
            linha.pack(fill="x", pady=3, padx=3)
            ctk.CTkLabel(linha, text=campo, width=130, anchor="nw", justify="left", wraplength=125, font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(side="left", anchor="n", padx=(10, 4), pady=8)
            ctk.CTkButton(linha, text="Copiar", width=60, height=26, fg_color="transparent", border_width=1, border_color=COLOR_SUBTITLE, hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 10, "bold"), command=lambda v=valor: self._copiar_para_area(v)).pack(side="right", anchor="n", padx=8, pady=8)
            ctk.CTkLabel(linha, text=valor, anchor="w", justify="left", wraplength=290, font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left", fill="x", expand=True, padx=4, pady=8)

    def _copiar_tudo_cnpj(self):
        if not self.cnpj_dados:
            messagebox.showwarning("Atenção", "Faça uma consulta primeiro.")
            return
        self._copiar_para_area("\n".join(f"{c}: {v}" for c, v in self.cnpj_dados))
        self.lbl_status_cnpj.configure(text="✔ Dados copiados para a área de transferência.", text_color=_C("#00FF66"))

    # ================= UTILIDADES COMPARTILHADAS DAS ABAS NOVAS =================
    def _executar_async(self, funcao, ao_terminar):
        # Roda a função numa thread e chama ao_terminar("ok", resultado) ou ao_terminar("erro", excecao) na interface.
        import queue, threading
        fila = queue.Queue()

        def trabalho():
            try:
                fila.put(("ok", funcao()))
            except Exception as e:
                fila.put(("erro", e))

        threading.Thread(target=trabalho, daemon=True).start()

        def checar():
            try:
                tipo, valor = fila.get_nowait()
            except queue.Empty:
                self.after(150, checar)
                return
            ao_terminar(tipo, valor)

        self.after(150, checar)

    def _renderizar_linhas_copiaveis(self, scroll, dados):
        for w in scroll.winfo_children():
            w.destroy()
        for campo, valor in dados:
            linha = ctk.CTkFrame(scroll, fg_color=_C("#1A1A1A"), corner_radius=8)
            linha.pack(fill="x", pady=3, padx=3)
            ctk.CTkLabel(linha, text=campo, width=130, anchor="nw", justify="left", wraplength=125, font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(side="left", anchor="n", padx=(10, 4), pady=8)
            ctk.CTkButton(linha, text="Copiar", width=60, height=26, fg_color="transparent", border_width=1, border_color=COLOR_SUBTITLE, hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 10, "bold"), command=lambda v=valor: self._copiar_para_area(v)).pack(side="right", anchor="n", padx=8, pady=8)
            ctk.CTkLabel(linha, text=valor, anchor="w", justify="left", wraplength=290, font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left", fill="x", expand=True, padx=4, pady=8)

    def _erro_rede_texto(self, tipo, valor, nao_encontrado=None):
        import urllib.error
        if nao_encontrado is not None and isinstance(valor, nao_encontrado):
            return "CEP não encontrado."
        if isinstance(valor, (urllib.error.URLError, TimeoutError)):
            return "Não foi possível conectar. Verifique sua internet."
        return f"Erro na consulta: {valor}"

    # ================= MÓDULO 7A: CONSULTA DE CEP =================
    def setup_aba_cep(self):
        aba = self.frames_conteudo[ABA_CEP]
        self.cep_dados = []

        ctk.CTkLabel(aba, text="CONSULTA DE CEP", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Busca o endereço pelo CEP no ViaCEP (precisa de internet).", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 6))
        ctk.CTkLabel(aba, text="⚠ Atenção: as informações podem conter erros ou estar desatualizadas. Confira os dados antes de usá-los.", font=_f("Montserrat", 11, "bold"), text_color=_C("#FFB300"), wraplength=560, justify="center").pack(pady=(0, 8))

        linha = ctk.CTkFrame(aba, fg_color="transparent")
        linha.pack()
        self.entry_cep = ctk.CTkEntry(linha, width=220, height=38, justify="center", font=_f("Montserrat", 14), fg_color=_C("#262626"), border_width=0, placeholder_text="00000-000")
        self.entry_cep.pack(side="left", padx=(0, 8))
        self.entry_cep.bind("<Return>", lambda e: self.consultar_cep())
        ctk.CTkButton(linha, text="Colar", width=70, height=38, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._colar_cep).pack(side="left", padx=(0, 8))
        self.btn_cep = ctk.CTkButton(linha, text="Consultar", width=110, height=38, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.consultar_cep)
        self.btn_cep.pack(side="left")

        self.lbl_status_cep = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE)
        self.lbl_status_cep.pack(pady=(8, 4))

        self.scroll_cep = ctk.CTkScrollableFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        self.scroll_cep.pack(expand=True, fill="both", padx=15, pady=(0, 8))
        ctk.CTkButton(aba, text="Copiar Tudo", height=36, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._copiar_tudo_cep).pack(fill="x", padx=15, pady=(0, 12))

    def _colar_cep(self):
        try:
            texto = self.clipboard_get()
        except tk.TclError:
            return
        self.entry_cep.delete(0, "end")
        self.entry_cep.insert(0, texto.strip())

    def consultar_cep(self):
        cep = re.sub(r"\D", "", self.entry_cep.get())
        if len(cep) != 8:
            self.lbl_status_cep.configure(text="O CEP deve ter 8 dígitos.", text_color=COLOR_DANGER)
            return
        self.entry_cep.delete(0, "end")
        self.entry_cep.insert(0, f"{cep[:5]}-{cep[5:]}")
        self.btn_cep.configure(state="disabled", text="Consultando...")
        self.lbl_status_cep.configure(text="Buscando o CEP no ViaCEP...", text_color=COLOR_SUBTITLE)
        self._executar_async(lambda: _consultar_cep(cep), self._ao_consultar_cep)

    def _ao_consultar_cep(self, tipo, valor):
        self.btn_cep.configure(state="normal", text="Consultar")
        if tipo != "ok":
            self.lbl_status_cep.configure(text=self._erro_rede_texto(tipo, valor, _CepNaoEncontrado), text_color=COLOR_DANGER)
            return
        r = valor
        cep = re.sub(r"\D", "", str(r.get("cep") or ""))
        cep_fmt = f"{cep[:5]}-{cep[5:]}" if len(cep) == 8 else cep
        cidade_uf = " - ".join(x for x in (r["cidade"], r["uf"]) if x)
        local = ", ".join(x for x in (r["bairro"], cidade_uf) if x)
        dados = []
        def add(campo, v):
            if v:
                dados.append((campo, str(v)))
        add("Endereço", " | ".join(x for x in (r["logradouro"], local, cep_fmt) if x))
        add("CEP", cep_fmt)
        add("Logradouro", r["logradouro"])
        add("Complemento", r["complemento"])
        add("Bairro", r["bairro"])
        add("Cidade", r["cidade"])
        add("UF", f"{r['uf']} ({r['estado']})" if r["uf"] and r["estado"] else r["uf"])
        add("Código IBGE", r["ibge"])
        add("DDD", r["ddd"])
        self.cep_dados = dados
        self._renderizar_linhas_copiaveis(self.scroll_cep, dados)
        aviso = "" if r["logradouro"] else " (CEP geral da cidade, sem rua)"
        self.lbl_status_cep.configure(text=f"✔ Consulta concluída via {r['fonte']}.{aviso}", text_color=_C("#00FF66"))

    def _copiar_tudo_cep(self):
        if not self.cep_dados:
            messagebox.showwarning("Atenção", "Faça uma consulta primeiro.")
            return
        self._copiar_para_area("\n".join(f"{c}: {v}" for c, v in self.cep_dados))
        self.lbl_status_cep.configure(text="✔ Dados copiados para a área de transferência.", text_color=_C("#00FF66"))

    # ================= MÓDULO 7B: CONFERÊNCIA DE CNPJ EM LOTE =================
    COLUNAS_LOTE = ["CNPJ", "Razão Social", "Nome Fantasia", "Situação Cadastral", "Data da Situação", "Início das Atividades",
                    "Natureza Jurídica", "Porte", "Capital Social", "Atividade Principal", "Endereço", "Telefone", "E-mail",
                    "Optante pelo Simples", "Optante pelo MEI", "Status da consulta"]

    def setup_aba_cnpj_lote(self):
        aba = self.frames_conteudo[ABA_CNPJ_LOTE]
        self.lote_linhas = []
        self._lote_cancelar = None

        ctk.CTkLabel(aba, text="CONFERÊNCIA DE CNPJ EM LOTE", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Cole uma lista de CNPJs (um por linha) e confira todos de uma vez (precisa de internet).", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 10))

        self.txt_lote = ctk.CTkTextbox(aba, height=120, fg_color=_C("#262626"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 12), border_width=0, wrap="word")
        self.txt_lote.pack(fill="x", padx=20)

        botoes = ctk.CTkFrame(aba, fg_color="transparent")
        botoes.pack(pady=(10, 0))
        ctk.CTkButton(botoes, text="Colar", width=70, height=36, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._colar_lote).pack(side="left", padx=(0, 8))
        ctk.CTkButton(botoes, text="Limpar", width=70, height=36, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._limpar_lote).pack(side="left", padx=(0, 8))
        self.btn_lote = ctk.CTkButton(botoes, text="Conferir", width=110, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.conferir_cnpj_lote)
        self.btn_lote.pack(side="left", padx=(0, 8))
        self.btn_lote_cancelar = ctk.CTkButton(botoes, text="Cancelar", width=90, height=36, fg_color=_C("#262626"), hover_color=COLOR_DANGER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), state="disabled", command=self._cancelar_lote)
        self.btn_lote_cancelar.pack(side="left")

        self.lbl_status_lote = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE)
        self.lbl_status_lote.pack(pady=(8, 4))

        self.txt_lote_resultado = ctk.CTkTextbox(aba, fg_color=_C("#262626"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 11), border_width=0, wrap="none", state="disabled")
        self.txt_lote_resultado.pack(expand=True, fill="both", padx=20, pady=(0, 8))

        self.btn_lote_exportar = ctk.CTkButton(aba, text="Exportar para Excel", height=36, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE, font=_f("Montserrat", 12, "bold"), state="disabled", command=self.exportar_lote_excel)
        self.btn_lote_exportar.pack(fill="x", padx=20, pady=(0, 12))

    def _colar_lote(self):
        try:
            texto = self.clipboard_get()
        except tk.TclError:
            return
        self.txt_lote.delete("1.0", "end")
        self.txt_lote.insert("1.0", texto.strip())

    def _limpar_lote(self):
        self.txt_lote.delete("1.0", "end")

    def _cancelar_lote(self):
        if self._lote_cancelar is not None:
            self._lote_cancelar.set()
            self.btn_lote_cancelar.configure(state="disabled")
            self.lbl_status_lote.configure(text="Cancelando após a consulta atual...", text_color=COLOR_SUBTITLE)

    def conferir_cnpj_lote(self):
        import queue, threading
        itens = [t for t in re.split(r"[\s,;]+", self.txt_lote.get("1.0", "end")) if t]
        cnpjs, vistos = [], set()
        for t in itens:
            c = _limpar_cnpj(t)
            if c in vistos:
                continue
            vistos.add(c)
            cnpjs.append((t, c))
        if not cnpjs:
            messagebox.showwarning("Atenção", "Cole pelo menos um CNPJ na caixa de texto.")
            return

        self.lote_linhas = []
        self.txt_lote_resultado.configure(state="normal")
        self.txt_lote_resultado.delete("1.0", "end")
        self.txt_lote_resultado.configure(state="disabled")
        self.btn_lote.configure(state="disabled", text="Conferindo...")
        self.btn_lote_cancelar.configure(state="normal")
        self.btn_lote_exportar.configure(state="disabled")
        self.lbl_status_lote.configure(text=f"Consultando 0/{len(cnpjs)}...", text_color=COLOR_SUBTITLE)

        fila = queue.Queue()
        self._lote_cancelar = threading.Event()
        cancelar = self._lote_cancelar
        threading.Thread(target=self._trabalho_lote, args=(cnpjs, fila, cancelar), daemon=True).start()
        self.after(200, lambda: self._checar_fila_lote(fila, len(cnpjs)))

    def _trabalho_lote(self, cnpjs, fila, cancelar):
        import time, urllib.error
        for t, c in cnpjs:
            if cancelar.is_set():
                break
            valido = len(c) == 14 and _cnpj_valido(c)
            linha = {"CNPJ": _fmt_cnpj(c) if len(c) == 14 else t}
            if not valido:
                linha["Status da consulta"] = "CNPJ inválido"
                fila.put(("linha", linha))
                continue
            tentativas = 0
            while True:
                try:
                    d = _consultar_cnpj_api(c)
                    linha.update(dict(self._montar_dados_cnpj(d)))
                    linha["CNPJ"] = _fmt_cnpj(c)
                    linha["Status da consulta"] = "OK"
                    break
                except urllib.error.HTTPError as e:
                    if e.code == 429 and tentativas < 2 and not cancelar.is_set():
                        tentativas += 1
                        time.sleep(3 * tentativas)
                        continue
                    linha["Status da consulta"] = {404: "Não encontrado na base", 400: "Não aceito pela API", 429: "Limite de consultas da API"}.get(e.code, f"Erro {e.code}")
                    break
                except (urllib.error.URLError, TimeoutError):
                    linha["Status da consulta"] = "Sem conexão"
                    break
                except Exception as e:
                    linha["Status da consulta"] = f"Erro: {e}"
                    break
            fila.put(("linha", linha))
            time.sleep(0.3)  # respeita o limite de consultas da API
        fila.put(("fim", None))

    def _checar_fila_lote(self, fila, total):
        import queue
        fim = False
        try:
            while True:
                tipo, linha = fila.get_nowait()
                if tipo == "linha":
                    self._adicionar_linha_lote(linha)
                    self.lbl_status_lote.configure(text=f"Consultando {len(self.lote_linhas)}/{total}...", text_color=COLOR_SUBTITLE)
                else:
                    fim = True
        except queue.Empty:
            pass
        if fim:
            self._finalizar_lote(total)
        else:
            self.after(200, lambda: self._checar_fila_lote(fila, total))

    def _adicionar_linha_lote(self, linha):
        self.lote_linhas.append(linha)
        status = linha.get("Status da consulta", "")
        if status == "OK":
            situacao = linha.get("Situação Cadastral", "")
            icone = "✔" if situacao.upper() == "ATIVA" else "⚠"
            resumo = f"{linha.get('Razão Social', '-')} | {situacao or '-'}"
        else:
            icone, resumo = "✖", status
        self.txt_lote_resultado.configure(state="normal")
        self.txt_lote_resultado.insert("end", f"{icone} {linha['CNPJ']} | {resumo}\n")
        self.txt_lote_resultado.see("end")
        self.txt_lote_resultado.configure(state="disabled")

    def _finalizar_lote(self, total):
        self.btn_lote.configure(state="normal", text="Conferir")
        self.btn_lote_cancelar.configure(state="disabled")
        feitos = len(self.lote_linhas)
        ativos = sum(1 for l in self.lote_linhas if l.get("Status da consulta") == "OK" and l.get("Situação Cadastral", "").upper() == "ATIVA")
        atencao = sum(1 for l in self.lote_linhas if l.get("Status da consulta") == "OK") - ativos
        falhas = feitos - ativos - atencao
        resumo = f"{ativos} ativo(s) ✔ | {atencao} com situação diferente de ATIVA ⚠ | {falhas} com falha ✖"
        if feitos < total:
            self.lbl_status_lote.configure(text=f"Cancelado em {feitos}/{total}. {resumo}", text_color=COLOR_DANGER)
        else:
            self.lbl_status_lote.configure(text=f"Concluído: {resumo}", text_color=_C("#00FF66"))
        if feitos:
            self.btn_lote_exportar.configure(state="normal")

    def exportar_lote_excel(self):
        if not self.lote_linhas:
            messagebox.showwarning("Atenção", "Faça a conferência primeiro.")
            return
        saida = filedialog.asksaveasfilename(title="Salvar planilha", initialfile="conferencia_cnpj_lote", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not saida:
            return
        try:
            tabela = pd.DataFrame(self.lote_linhas, columns=self.COLUNAS_LOTE)
            with pd.ExcelWriter(saida, engine="openpyxl") as escritor:
                tabela.to_excel(escritor, index=False, sheet_name="CNPJs")
                planilha = escritor.sheets["CNPJs"]
                for celula in planilha[1]:
                    celula.font = Font(bold=True)
                for coluna_celulas in planilha.columns:
                    maior = max((len(str(c.value)) for c in coluna_celulas if c.value is not None), default=10)
                    planilha.column_dimensions[coluna_celulas[0].column_letter].width = min(maior + 2, 50)
            messagebox.showinfo("Sucesso", f"Planilha salva com sucesso!\n{len(self.lote_linhas)} CNPJ(s) exportado(s).")
        except ImportError:
            return  # a mensagem de instalação já foi exibida
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao salvar a planilha:\n{e}")

    # ================= MÓDULO 7D: NÚMERO PARA EXTENSO =================
    def setup_aba_extenso(self):
        aba = self.frames_conteudo[ABA_EXTENSO]
        self._extenso_atual = ("", "")

        ctk.CTkLabel(aba, text="NÚMERO PARA EXTENSO", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Digite um número ou valor (ex.: 1.234,56) e veja como fica escrito por extenso.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 12))

        self.entry_extenso = ctk.CTkEntry(aba, width=320, height=40, justify="center", font=_f("Montserrat", 15), fg_color=_C("#262626"), border_width=0, placeholder_text="1.234,56")
        self.entry_extenso.pack()
        self.entry_extenso.bind("<KeyRelease>", lambda e: self._atualizar_extenso())

        self.seg_extenso = ctk.CTkSegmentedButton(aba, values=["Valor em reais (R$)", "Número simples"], fg_color=_C("#262626"), selected_color=COLOR_VITA_BLUE, unselected_color=_C("#262626"), font=_f("Montserrat", 12, "bold"), command=lambda v: self._atualizar_extenso())
        self.seg_extenso.set("Valor em reais (R$)")
        self.seg_extenso.pack(pady=(12, 8))

        self.lbl_status_extenso = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 12), text_color=COLOR_DANGER)
        self.lbl_status_extenso.pack(pady=(0, 4))

        self.txt_extenso = ctk.CTkTextbox(aba, height=130, fg_color=_C("#262626"), text_color=_C("#FFFFFF"), font=_f("Montserrat", 15), border_width=0, wrap="word", state="disabled")
        self.txt_extenso.pack(fill="x", padx=20, pady=(0, 10))

        botoes = ctk.CTkFrame(aba, fg_color="transparent")
        botoes.pack(fill="x", padx=20)
        ctk.CTkButton(botoes, text="Copiar por extenso", height=38, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_VITA_BLUE, command=lambda: self._copiar_extenso(False)).pack(side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(botoes, text="Copiar com o valor (entre parênteses)", height=38, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE, command=lambda: self._copiar_extenso(True)).pack(side="left", expand=True, fill="x", padx=(6, 0))

    def _atualizar_extenso(self):
        texto = self.entry_extenso.get().strip()
        extenso, valor_fmt, erro = "", "", ""
        if texto:
            try:
                extenso, valor_fmt = _numero_por_extenso(texto, moeda=self.seg_extenso.get().startswith("Valor"))
            except ValueError as e:
                erro = str(e)
        self._extenso_atual = (extenso, valor_fmt)
        self.lbl_status_extenso.configure(text=erro)
        self.txt_extenso.configure(state="normal")
        self.txt_extenso.delete("1.0", "end")
        self.txt_extenso.insert("1.0", extenso)
        self.txt_extenso.configure(state="disabled")

    def _copiar_extenso(self, com_valor):
        extenso, valor_fmt = self._extenso_atual
        if not extenso:
            messagebox.showwarning("Atenção", "Digite um número válido primeiro.")
            return
        self._copiar_para_area(f"{valor_fmt} ({extenso})" if com_valor else extenso)
        self.lbl_status_extenso.configure(text="✔ Copiado para a área de transferência.", text_color=_C("#00FF66"))
        self.after(2500, lambda: self.lbl_status_extenso.configure(text="", text_color=COLOR_DANGER))

    # ================= MÓDULO 10B: REDIMENSIONAR E COMPRIMIR IMAGENS =================
    def setup_aba_imagens_otimizar(self):
        aba = self.frames_conteudo[ABA_IMG_OTIM]
        self.arquivos_img_otim = []

        ctk.CTkLabel(aba, text="REDIMENSIONAR E COMPRIMIR IMAGENS", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Reduza o peso e o tamanho de fotos e imagens (JPG, PNG, WEBP, BMP). Os originais não são alterados.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 10))

        painel = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        painel.pack(fill="x", padx=20, pady=(0, 10))

        linha = ctk.CTkFrame(painel, fg_color="transparent")
        linha.pack(fill="x", padx=15, pady=(15, 8))
        ctk.CTkButton(linha, text="Selecionar imagens", width=160, height=36, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE, command=self._selecionar_imagens_otim).pack(side="left")
        self.lbl_img_otim = ctk.CTkLabel(linha, text="Nenhuma imagem selecionada", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE)
        self.lbl_img_otim.pack(side="left", padx=12)

        linha = ctk.CTkFrame(painel, fg_color="transparent")
        linha.pack(fill="x", padx=15, pady=6)
        ctk.CTkLabel(linha, text="Largura máx. (px):", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left")
        self.entry_img_larg = ctk.CTkEntry(linha, width=80, height=32, justify="center", fg_color=_C("#1A1A1A"), border_width=0, placeholder_text="opcional")
        self.entry_img_larg.pack(side="left", padx=(6, 18))
        ctk.CTkLabel(linha, text="Altura máx. (px):", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left")
        self.entry_img_alt = ctk.CTkEntry(linha, width=80, height=32, justify="center", fg_color=_C("#1A1A1A"), border_width=0, placeholder_text="opcional")
        self.entry_img_alt.pack(side="left", padx=6)

        linha = ctk.CTkFrame(painel, fg_color="transparent")
        linha.pack(fill="x", padx=15, pady=6)
        ctk.CTkLabel(linha, text="Qualidade (JPG):", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left")
        self.lbl_qualidade_img = ctk.CTkLabel(linha, text="75", width=30, font=_f("Montserrat", 12, "bold"), text_color=COLOR_VITA_BLUE)
        self.slider_qualidade_img = ctk.CTkSlider(linha, from_=10, to=100, number_of_steps=90, width=220, command=lambda v: self.lbl_qualidade_img.configure(text=str(int(v))))
        self.slider_qualidade_img.set(75)
        self.slider_qualidade_img.pack(side="left", padx=10)
        self.lbl_qualidade_img.pack(side="left")

        linha = ctk.CTkFrame(painel, fg_color="transparent")
        linha.pack(fill="x", padx=15, pady=6)
        ctk.CTkLabel(linha, text="Tamanho máx. por imagem (KB):", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left")
        self.entry_img_kb = ctk.CTkEntry(linha, width=80, height=32, justify="center", fg_color=_C("#1A1A1A"), border_width=0, placeholder_text="opcional")
        self.entry_img_kb.pack(side="left", padx=8)

        linha = ctk.CTkFrame(painel, fg_color="transparent")
        linha.pack(fill="x", padx=15, pady=6)
        ctk.CTkLabel(linha, text="Formato de saída:", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left")
        self.opt_img_formato = ctk.CTkOptionMenu(linha, values=["Manter formato original", "Converter para JPG", "Converter para PNG"], width=220, height=32, fg_color=_C("#1A1A1A"), button_color=COLOR_HOVER, font=_f("Montserrat", 12))
        self.opt_img_formato.pack(side="left", padx=8)

        self.btn_img_otim = ctk.CTkButton(painel, text="Processar e Salvar", height=40, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_VITA_BLUE, command=self.processar_imagens_otim)
        self.btn_img_otim.pack(fill="x", padx=15, pady=(14, 8))
        self.lbl_status_img_otim = ctk.CTkLabel(painel, text="Dica: PNG não usa a qualidade; para pesar menos, reduza as dimensões ou converta para JPG.", font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE, wraplength=560)
        self.lbl_status_img_otim.pack(padx=15, pady=(0, 14))

    def _selecionar_imagens_otim(self):
        arquivos = filedialog.askopenfilenames(title="Selecione as imagens", filetypes=[("Imagens", "*.jpg *.jpeg *.png *.webp *.bmp")])
        if not arquivos:
            return
        self.arquivos_img_otim = list(arquivos)
        n = len(self.arquivos_img_otim)
        self.lbl_img_otim.configure(text=f"{n} imagem(ns) selecionada(s)", text_color=COLOR_ACCENT)

    def processar_imagens_otim(self):
        if not self.arquivos_img_otim:
            messagebox.showwarning("Atenção", "Selecione as imagens primeiro.")
            return
        def numero(entry, rotulo):
            t = entry.get().strip()
            if not t:
                return None
            if not t.isdigit() or int(t) <= 0:
                raise ValueError(f"{rotulo}: digite um número inteiro maior que zero (ou deixe em branco).")
            return int(t)
        try:
            max_larg = numero(self.entry_img_larg, "Largura máxima")
            max_alt = numero(self.entry_img_alt, "Altura máxima")
            alvo_kb = numero(self.entry_img_kb, "Tamanho máximo")
        except ValueError as e:
            messagebox.showwarning("Atenção", str(e))
            return
        pasta = filedialog.askdirectory(title="Selecione a pasta para salvar as imagens")
        if not pasta:
            return
        qualidade = int(self.slider_qualidade_img.get())
        escolha = self.opt_img_formato.get()
        modo = "jpg" if "JPG" in escolha else ("png" if "PNG" in escolha else "manter")
        arquivos = list(self.arquivos_img_otim)

        def trabalho():
            ok, falhas, antes, depois = 0, [], 0, 0
            for caminho in arquivos:
                try:
                    _, a, d = _processar_imagem_otimizada(caminho, pasta, max_larg, max_alt, qualidade, alvo_kb, modo)
                    ok += 1
                    antes += a
                    depois += d
                except Exception as e:
                    falhas.append(f"{os.path.basename(caminho)}: {e}")
            return ok, falhas, antes, depois

        self.btn_img_otim.configure(state="disabled", text="Processando...")
        self.lbl_status_img_otim.configure(text=f"Processando {len(arquivos)} imagem(ns)...", text_color=COLOR_SUBTITLE)
        self._executar_async(trabalho, self._ao_processar_imagens_otim)

    def _ao_processar_imagens_otim(self, tipo, valor):
        self.btn_img_otim.configure(state="normal", text="Processar e Salvar")
        if tipo != "ok":
            self.lbl_status_img_otim.configure(text=f"Erro ao processar: {valor}", text_color=COLOR_DANGER)
            return
        ok, falhas, antes, depois = valor
        texto = f"✔ {ok} imagem(ns) salva(s)."
        if ok and antes:
            variacao = (1 - depois / antes) * 100
            texto += f" Tamanho: {_fmt_tamanho(antes)} → {_fmt_tamanho(depois)} ({'-' if variacao >= 0 else '+'}{abs(variacao):.0f}%)"
        if falhas:
            texto += f"  ✖ {len(falhas)} falha(s)."
            messagebox.showwarning("Algumas imagens falharam", "\n".join(falhas[:10]))
        self.lbl_status_img_otim.configure(text=texto, text_color=_C("#00FF66") if not falhas else COLOR_DANGER)

    # ================= MÓDULO S: CONFIGURAÇÕES (tema e fonte) E ATUALIZAÇÕES =================
    def setup_aba_config(self):
        aba = self.frames_conteudo[ABA_CONFIG]
        self._info_atualizacao = None
        self._verificando_atualizacao = False

        ctk.CTkLabel(aba, text="CONFIGURAÇÕES", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 10))

        # ---- Aparência ----
        card = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        card.pack(fill="x", padx=20, pady=(0, 12))
        ctk.CTkLabel(card, text="APARÊNCIA", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(anchor="w", padx=15, pady=(12, 6))

        # Os dois seletores ficam numa grade só: a coluna do rótulo se ajusta sozinha ao texto,
        # então "Tamanho da fonte" nunca encosta nos botões, em qualquer tamanho de fonte.
        grade = ctk.CTkFrame(card, fg_color="transparent")
        grade.pack(fill="x", padx=15, pady=4)
        grade.grid_columnconfigure(1, weight=1)
        self._seletor_linha = 0

        def seletor(rotulo, valores, atual, comando):
            linha = self._seletor_linha
            self._seletor_linha += 1
            ctk.CTkLabel(grade, text=rotulo, anchor="w", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).grid(row=linha, column=0, sticky="w", padx=(0, 18), pady=4)
            seg = ctk.CTkSegmentedButton(grade, values=valores, command=comando, font=_f("Montserrat", 12, "bold"),
                                         fg_color=_C("#444444"), unselected_color=_C("#444444"), unselected_hover_color=_C("#555555"),
                                         selected_color=COLOR_VITA_BLUE, selected_hover_color=_C("#1A66CC"))
            seg.set(atual)
            seg.grid(row=linha, column=1, sticky="ew", pady=4)
            return seg

        self.seg_tema = seletor("Tema", ["Escuro", "Claro"], "Claro" if CONFIG["tema"] == "light" else "Escuro", self._mudar_tema)
        self.seg_fonte = seletor("Tamanho da fonte", list(ESCALAS_FONTE), CONFIG["fonte"], self._mudar_fonte)
        ctk.CTkLabel(card, text="As mudanças valem na hora e ficam salvas para a próxima vez que abrir o app.", font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE, wraplength=520, justify="left").pack(anchor="w", padx=15, pady=(6, 12))

        # ---- Inicialização ----
        card_ini = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        card_ini.pack(fill="x", padx=20, pady=(0, 12))
        ctk.CTkLabel(card_ini, text="INICIALIZAÇÃO", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(anchor="w", padx=15, pady=(12, 6))
        self.sw_inicio_windows = ctk.CTkSwitch(card_ini, text="Iniciar junto com o Windows", font=_f("Montserrat", 12), command=self._alternar_inicio_windows)
        if sys.platform == "win32" and _inicio_windows_ativo():
            self.sw_inicio_windows.select()
        if sys.platform != "win32":
            self.sw_inicio_windows.configure(state="disabled")
        self.sw_inicio_windows.pack(anchor="w", padx=15, pady=(0, 4))
        ctk.CTkLabel(card_ini, text="O app abre sozinho quando você entrar no Windows. Vale só para o seu usuário do Windows.", font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE, wraplength=520, justify="left").pack(anchor="w", padx=15, pady=(0, 12))

        # ---- Atualizações ----
        card2 = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        card2.pack(fill="x", padx=20, pady=(0, 12))
        ctk.CTkLabel(card2, text="ATUALIZAÇÕES", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(anchor="w", padx=15, pady=(12, 6))
        ctk.CTkLabel(card2, text=f"Versão instalada: {VERSAO_APP}", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(anchor="w", padx=15)

        self.lbl_status_atualizacao = ctk.CTkLabel(card2, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, wraplength=520, justify="left")
        self.lbl_status_atualizacao.pack(anchor="w", padx=15, pady=(6, 0))
        self.lbl_novidades_atualizacao = ctk.CTkLabel(card2, text="", font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE, wraplength=520, justify="left")
        self.lbl_novidades_atualizacao.pack(anchor="w", padx=15, pady=(2, 0))

        botoes = ctk.CTkFrame(card2, fg_color="transparent")
        botoes.pack(fill="x", padx=15, pady=10)
        self.btn_verificar_atualizacao = ctk.CTkButton(botoes, text="Verificar agora", width=140, height=36, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_VITA_BLUE, command=self.verificar_atualizacao)
        self.btn_verificar_atualizacao.pack(side="left")
        self.btn_baixar_instalador = ctk.CTkButton(botoes, text="Baixar Instalador", width=175, height=36, font=_f("Montserrat", 12, "bold"), fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", command=self._baixar_instalador_para_pasta)
        self.btn_baixar_instalador.pack(side="left", padx=(10, 0))
        self.btn_baixar_atualizacao = ctk.CTkButton(botoes, text="Baixar atualização", width=160, height=36, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE, command=self._acao_atualizacao)

        self.sw_verificar_auto = ctk.CTkSwitch(card2, text="Verificar atualizações ao abrir o app", font=_f("Montserrat", 12), command=self._alternar_verificacao_auto)
        if CONFIG["verificar_atualizacoes"]:
            self.sw_verificar_auto.select()
        self.sw_verificar_auto.pack(anchor="w", padx=15, pady=(0, 14))

    # ---------- Baixar o instalador do app numa pasta escolhida ----------
    def _baixar_instalador_para_pasta(self):
        pasta = filedialog.askdirectory(title="Escolha a pasta onde o instalador será baixado", mustexist=True)
        if not pasta:
            return
        self.btn_baixar_instalador.configure(state="disabled", text="Buscando...")

        def depois(tipo, info):
            self.btn_baixar_instalador.configure(state="normal", text="Baixar Instalador")
            if tipo != "ok":
                messagebox.showerror("Erro", "Não foi possível consultar o instalador agora. Confira sua internet e tente de novo.")
                return
            url = (info.get("instalador") or "").strip()
            if not url.lower().startswith("https://"):
                if messagebox.askyesno("Baixar Instalador", "O link direto do instalador não está disponível no momento.\n\nDeseja abrir a página de download?"):
                    link = info.get("link") or ""
                    webbrowser.open(link if link.lower().startswith("https://") else URL_REPOSITORIO + "/releases/latest")
                return
            import urllib.parse
            nome = _nome_arquivo_seguro(urllib.parse.unquote(os.path.basename(urllib.parse.urlparse(url).path)), f"CentralVita_{info.get('versao', '')}.msi")
            destino = os.path.join(pasta, nome)
            if os.path.exists(destino) and not messagebox.askyesno("Substituir arquivo", f"Já existe um arquivo chamado “{nome}” nessa pasta.\n\nDeseja substituí-lo?"):
                return
            self._baixar_com_janela(url, destino, info.get("sha256", ""), lambda erro: self._instalador_baixado(destino, erro))

        self._executar_async(_buscar_versao_remota, depois)

    def _baixar_com_janela(self, url, destino, sha256, ao_concluir):
        import threading
        estado = {"baixado": 0, "total": 0, "fim": False, "erro": None, "cancelar": False}
        janela = ctk.CTkToplevel(self)
        janela.title("Baixando instalador")
        janela.geometry("420x170")
        janela.resizable(False, False)
        janela.transient(self)
        lbl = ctk.CTkLabel(janela, text="Iniciando o download...", font=_f("Montserrat", 12), text_color=COLOR_ACCENT)
        lbl.pack(pady=(24, 10))
        barra = ctk.CTkProgressBar(janela, width=340, progress_color=COLOR_VITA_BLUE)
        barra.set(0)
        barra.pack()

        def cancelar():
            estado["cancelar"] = True
            janela.destroy()

        ctk.CTkButton(janela, text="Cancelar", width=110, height=32, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", command=cancelar).pack(pady=18)
        janela.protocol("WM_DELETE_WINDOW", cancelar)
        janela.after(150, janela.lift)

        def trabalho():
            try:
                _baixar_instalador(url, destino, sha256, estado)
            except Exception as e:
                estado["erro"] = e
            finally:
                estado["fim"] = True

        threading.Thread(target=trabalho, daemon=True).start()

        def acompanhar():
            if estado["fim"]:
                if janela.winfo_exists():
                    janela.destroy()
                if estado["cancelar"] or estado["erro"]:
                    try:
                        os.remove(destino)  # não deixa arquivo pela metade
                    except OSError:
                        pass
                if not estado["cancelar"]:
                    ao_concluir(estado["erro"])
                return
            if janela.winfo_exists():
                baixado, total = estado["baixado"], estado["total"]
                if total:
                    barra.set(min(1, baixado / total))
                    lbl.configure(text=f"Baixando... {baixado / 1048576:.1f} de {total / 1048576:.1f} MB")
                else:
                    lbl.configure(text=f"Baixando... {baixado / 1048576:.1f} MB")
            self.after(150, acompanhar)

        self.after(150, acompanhar)

    def _instalador_baixado(self, destino, erro):
        if erro:
            messagebox.showerror("Erro", f"Não foi possível baixar o instalador:\n{erro}")
            return
        if messagebox.askyesno("Instalador baixado", f"O instalador foi salvo em:\n{destino}\n\nDeseja abrir a pasta?"):
            try:
                if sys.platform == "win32":
                    import subprocess
                    subprocess.Popen(["explorer", "/select,", os.path.normpath(destino)])
                else:
                    webbrowser.open(os.path.dirname(destino))
            except Exception:
                pass

    def _mudar_tema(self, valor):
        tema = "light" if valor == "Claro" else "dark"
        CONFIG["tema"] = tema
        _salvar_config()
        ctk.set_appearance_mode(tema)

    def _mudar_fonte(self, valor):
        CONFIG["fonte"] = valor
        _salvar_config()
        _aplicar_escala_fontes(ESCALAS_FONTE[valor])
        for refazer in self._refrescar_tags:  # tags de negrito/itálico/checkbox dos campos de texto
            try:
                refazer()
            except Exception:
                pass

    def _alternar_inicio_windows(self):
        quer = bool(self.sw_inicio_windows.get())
        ok, erro = _definir_inicio_windows(quer)
        if not ok:
            messagebox.showerror("Erro", f"Não foi possível alterar a inicialização com o Windows:\n{erro}")
            self.sw_inicio_windows.deselect() if quer else self.sw_inicio_windows.select()
            return
        CONFIG["iniciar_com_windows"] = quer
        CONFIG["inicio_windows_configurado"] = True
        _salvar_config()

    def _reparar_inicio_windows(self):
        if sys.platform != "win32":
            return
        if not CONFIG.get("atalho_legado_limpo"):  # roda uma vez só (apagar na 1.7)
            CONFIG["atalho_legado_limpo"] = True
            _salvar_config()

            def depois(tipo, removeu):
                if tipo == "ok" and removeu:  # quem iniciava pelo atalho continua iniciando, agora pelo interruptor do app
                    ok, _ = _definir_inicio_windows(True)
                    if ok:
                        CONFIG["iniciar_com_windows"] = True
                        CONFIG["inicio_windows_configurado"] = True
                        _salvar_config()
                        sw = self.__dict__.get("sw_inicio_windows")
                        if sw is not None:
                            sw.select()

            self._executar_async(_limpar_atalhos_inicializacao_legados, depois)
        if not CONFIG.get("inicio_windows_configurado"):
            # De fábrica o app já vem para iniciar junto com o Windows. Isso só acontece na primeira vez:
            # depois, o que a pessoa escolher no interruptor das Configurações é respeitado.
            ok, _ = _definir_inicio_windows(True)
            if ok:
                CONFIG["iniciar_com_windows"] = True
            CONFIG["inicio_windows_configurado"] = True
            _salvar_config()
            sw = self.__dict__.get("sw_inicio_windows")
            if ok and sw is not None:
                sw.select()
            return
        # Se o app mudou de pasta (reinstalação/atualização), atualiza o caminho registrado no Windows.
        if CONFIG.get("iniciar_com_windows") and _inicio_windows_comando() != _comando_inicializacao():
            _definir_inicio_windows(True)

    def _alternar_verificacao_auto(self):
        CONFIG["verificar_atualizacoes"] = bool(self.sw_verificar_auto.get())
        _salvar_config()

    def verificar_atualizacao(self, silencioso=False):
        self._garantir_aba(ABA_CONFIG)
        if self._verificando_atualizacao:
            return
        self._verificando_atualizacao = True
        if not silencioso:
            self.btn_verificar_atualizacao.configure(state="disabled", text="Verificando...")
            self.lbl_status_atualizacao.configure(text="Consultando a versão mais recente...", text_color=COLOR_SUBTITLE)
            self.lbl_novidades_atualizacao.configure(text="")
        self._executar_async(_buscar_versao_remota, lambda tipo, valor: self._ao_verificar_atualizacao(tipo, valor, silencioso))

    def _ao_verificar_atualizacao(self, tipo, valor, silencioso):
        self._verificando_atualizacao = False
        self.btn_verificar_atualizacao.configure(state="normal", text="Verificar agora")
        if tipo != "ok":
            if not silencioso:
                self.lbl_status_atualizacao.configure(text="Não foi possível verificar agora. Confira sua internet e tente de novo.", text_color=COLOR_DANGER)
            return
        info = valor
        if _versao_tupla(info["versao"]) > _versao_tupla(VERSAO_APP):
            self._info_atualizacao = info
            self.btn_baixar_atualizacao.configure(text="Baixar e instalar" if self._pode_atualizar_sozinho() else "Baixar atualização")
            self.lbl_status_atualizacao.configure(text=f"Nova versão disponível: {info['versao']} (você usa a {VERSAO_APP}).", text_color=_C("#00FF66"))
            self.lbl_novidades_atualizacao.configure(text=f"Novidades: {info['novidades']}" if info["novidades"] else "")
            self.btn_baixar_atualizacao.pack(side="left", padx=(10, 0))
            if silencioso:
                texto = f"Há uma nova versão da Central Vita & PráticaOn: {info['versao']} (você usa a {VERSAO_APP})."
                if info["novidades"]:
                    texto += f"\n\nNovidades: {info['novidades']}"
                if self._pode_atualizar_sozinho():
                    if messagebox.askyesno("Atualização disponível", texto + "\n\nDeseja baixar e instalar agora?"):
                        self._baixar_e_instalar_atualizacao()
                elif messagebox.askyesno("Atualização disponível", texto + "\n\nDeseja abrir a página de download agora?"):
                    self._abrir_download_atualizacao()
        else:
            self.btn_baixar_atualizacao.pack_forget()
            if not silencioso:
                self.lbl_status_atualizacao.configure(text=f"✔ Você já está na versão mais recente ({VERSAO_APP}).", text_color=_C("#00FF66"))

    def _pode_atualizar_sozinho(self):
        # Só no .exe instalado (Windows) e quando o versao.json traz o link direto de um .msi.
        info = self._info_atualizacao or {}
        url = (info.get("instalador") or "").lower()
        return bool(getattr(sys, "frozen", False) and sys.platform == "win32" and url.startswith("https://") and ".msi" in url)

    def _acao_atualizacao(self):
        if self._pode_atualizar_sozinho():
            self._baixar_e_instalar_atualizacao()
        else:
            self._abrir_download_atualizacao()

    def _baixar_e_instalar_atualizacao(self):
        info = self._info_atualizacao or {}
        if not messagebox.askyesno("Instalar atualização", f"O app vai baixar a versão {info.get('versao', '')}, fechar, instalar (o Windows vai pedir permissão de administrador) e abrir de novo.\n\nSalve o que estiver fazendo antes de continuar. Continuar?"):
            return
        import tempfile, threading, shutil
        pasta = os.path.join(tempfile.gettempdir(), "CentralVita_Atualizacao")
        shutil.rmtree(pasta, ignore_errors=True)
        os.makedirs(pasta, exist_ok=True)
        destino = os.path.join(pasta, f"CentralVita_{re.sub(r'[^0-9A-Za-z._-]', '', info.get('versao', 'nova'))}.msi")
        estado = {"baixado": 0, "total": 0, "fim": False, "erro": None, "cancelar": False}

        janela = ctk.CTkToplevel(self)
        janela.title("Baixando atualização")
        janela.geometry("420x170")
        janela.resizable(False, False)
        janela.transient(self)
        lbl = ctk.CTkLabel(janela, text="Iniciando o download...", font=_f("Montserrat", 12), text_color=COLOR_ACCENT)
        lbl.pack(pady=(24, 10))
        barra = ctk.CTkProgressBar(janela, width=340, progress_color=COLOR_VITA_BLUE)
        barra.set(0)
        barra.pack()

        def cancelar():
            estado["cancelar"] = True
            janela.destroy()

        ctk.CTkButton(janela, text="Cancelar", width=110, height=32, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", command=cancelar).pack(pady=18)
        janela.protocol("WM_DELETE_WINDOW", cancelar)
        janela.after(150, janela.lift)

        def trabalho():
            try:
                _baixar_instalador(info["instalador"], destino, info.get("sha256", ""), estado)
            except Exception as e:
                estado["erro"] = e
            finally:
                estado["fim"] = True

        threading.Thread(target=trabalho, daemon=True).start()

        def acompanhar():
            if estado["cancelar"] or not janela.winfo_exists():
                return
            if estado["fim"]:
                janela.destroy()
                if estado["erro"]:
                    messagebox.showerror("Erro", f"Não foi possível baixar a atualização:\n{estado['erro']}")
                else:
                    self._instalar_msi_e_reabrir(destino)
                return
            baixado, total = estado["baixado"], estado["total"]
            if total:
                barra.set(min(1, baixado / total))
                lbl.configure(text=f"Baixando... {baixado / 1048576:.1f} de {total / 1048576:.1f} MB")
            else:
                lbl.configure(text=f"Baixando... {baixado / 1048576:.1f} MB")
            self.after(150, acompanhar)

        self.after(150, acompanhar)

    def _instalar_msi_e_reabrir(self, msi):
        import subprocess, base64
        try:
            ps_msi = msi.replace("'", "''")
            ps_exe = sys.executable.replace("'", "''")
            # PowerShell (sem janela): roda o msiexec como administrador, espera terminar e abre o app de novo (sem privilégio de admin).
            comando = (f"Start-Process -FilePath msiexec.exe -ArgumentList '/i','\"{ps_msi}\"','/passive','/norestart' -Verb RunAs -Wait; "
                       f"Start-Sleep -Seconds 2; Start-Process -FilePath '{ps_exe}'")
            codificado = base64.b64encode(comando.encode("utf-16-le")).decode()
            # O .exe (onefile) deixa variáveis _PYI*/_MEIPASS2 apontando para a pasta temporária DELE, que é apagada quando ele fecha.
            # Se o app novo herdar isso, tenta carregar o python3xx.dll de uma pasta que já não existe ("Failed to load Python DLL").
            env = {k: v for k, v in os.environ.items() if not (k.upper().startswith("_PYI") or k.upper() == "_MEIPASS2")}
            env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
            subprocess.Popen(["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-EncodedCommand", codificado],
                             creationflags=0x08000000 | 0x00000200, close_fds=True, env=env)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível iniciar a instalação:\n{e}\n\nO instalador foi baixado em:\n{msi}")
            return
        self.after(400, self.destroy)  # fecha o app para o instalador poder substituir os arquivos

    def _abrir_download_atualizacao(self):
        link = (self._info_atualizacao or {}).get("link") or (URL_REPOSITORIO + "/releases/latest")
        if not link.lower().startswith("https://"):  # só abre links seguros
            link = URL_REPOSITORIO + "/releases/latest"
        webbrowser.open(link)

    # ================= MÓDULO 7C: GIRAR, EXTRAIR OU EXCLUIR PÁGINAS DE PDF =================
    def setup_aba_paginas_pdf(self):
        aba = ctk.CTkScrollableFrame(self.frames_conteudo["🔄 Editar Páginas de PDF (BETA)"], fg_color="transparent")
        aba.pack(expand=True, fill="both")
        self.org_paginas = EditorPaginasPDF(self, aba)

    @staticmethod
    def _chave_natural(texto):
        return [int(p) if p.isdigit() else p.lower() for p in re.split(r"(\d+)", texto)]

    def _pdf_pagina_imagem(self, caminho, pagina, zoom):
        doc = fitz.open(caminho)
        try:
            if getattr(doc, "needs_pass", False):
                doc.authenticate("")
            pix = doc[pagina].get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        finally:
            doc.close()

    # ================= MÓDULO 11B: LEITOR DE NFS-E / CT-E (BETA) =================
    def setup_aba_nfse_cte(self):
        aba = self.frames_conteudo["📜 Leitor de NFS-e/CT-e (BETA)"]
        self.nfse_resumo = None
        self.nfse_campos = None
        self.nfse_modo_todos = False

        frame_topo = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        frame_topo.pack(fill="x", padx=20, pady=(20, 10))
        ctk.CTkLabel(frame_topo, text="LEITOR DE XML DE NFS-E E CT-E (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(18, 8))
        ctk.CTkLabel(frame_topo, text="Selecione o XML de uma NFS-e (padrão nacional ou ABRASF) ou de um CT-e.\nO layout da NFS-e muda de prefeitura para prefeitura: se faltar algum campo,\nuse 'Ver Todos os Campos'.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center").pack(pady=(0, 12))

        botoes = ctk.CTkFrame(frame_topo, fg_color="transparent")
        botoes.pack(pady=(0, 18))
        ctk.CTkButton(botoes, text="Selecionar XML", width=150, height=38, font=_f("Montserrat", 12, "bold"), command=self.ler_xml_nfse_cte, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(side="left", padx=(0, 8))
        self.btn_nfse_alternar = ctk.CTkButton(botoes, text="Ver Todos os Campos", width=160, height=38, font=_f("Montserrat", 12, "bold"), command=self.alternar_visao_nfse, fg_color="transparent", border_width=1, border_color=COLOR_SUBTITLE, text_color=COLOR_ACCENT, hover_color=COLOR_HOVER, state="disabled")
        self.btn_nfse_alternar.pack(side="left", padx=(0, 8))
        self.btn_nfse_exportar = ctk.CTkButton(botoes, text="Exportar para Excel", width=150, height=38, font=_f("Montserrat", 12, "bold"), command=self.exportar_nfse_excel, fg_color="transparent", border_width=1, border_color=COLOR_SUBTITLE, text_color=COLOR_ACCENT, hover_color=COLOR_HOVER, state="disabled")
        self.btn_nfse_exportar.pack(side="left")

        self.textbox_nfse = ctk.CTkTextbox(aba, fg_color=_C("#1A1A1A"), text_color=_C("#FFFFFF"), font=_f("Consolas", 12), border_width=0, wrap="word")
        self.textbox_nfse.pack(expand=True, fill="both", padx=20, pady=(0, 20))
        self._definir_texto(self.textbox_nfse, "Nenhum XML carregado ainda.")

    def _texto_do_resumo(self, resumo):
        linhas = []
        for campo, valor in resumo:
            if campo.startswith("== "):
                linhas.append(f"\n{campo}\n")
            else:
                valor = (valor or "-").replace("\n", "\n    ")
                linhas.append(f"{campo}: {valor}\n")
        return "".join(linhas).lstrip("\n")

    def ler_xml_nfse_cte(self):
        arquivo = filedialog.askopenfilename(title="Selecione o XML da NFS-e ou do CT-e", filetypes=[("Arquivo XML", "*.xml")])
        if not arquivo:
            return
        try:
            parser = etree.XMLParser(resolve_entities=False, no_network=True)
            raiz = etree.parse(arquivo, parser).getroot()
            tipo = _identificar_xml(raiz)
            if tipo == "nfe":
                messagebox.showinfo("Aviso", "Este XML é de NF-e (produtos). Use o 'Leitor de NF-e' no menu Fiscal.")
                return
            if tipo == "cte":
                resumo = _resumo_cte(raiz)
            elif tipo == "nfse":
                resumo = _resumo_nfse(raiz)
            else:
                resumo = [("== LAYOUT NÃO RECONHECIDO ==", ""), ("Aviso", "Não identifiquei este XML como NFS-e ou CT-e. Clique em 'Ver Todos os Campos' para ver o conteúdo.")]
            campos = _todos_os_campos(raiz)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao ler o XML:\n{e}")
            return
        self.nfse_resumo, self.nfse_campos = resumo, campos
        self.nfse_modo_todos = False
        self.btn_nfse_alternar.configure(state="normal", text="Ver Todos os Campos")
        self.btn_nfse_exportar.configure(state="normal")
        self._definir_texto(self.textbox_nfse, self._texto_do_resumo(resumo))

    def alternar_visao_nfse(self):
        if self.nfse_resumo is None:
            return
        self.nfse_modo_todos = not self.nfse_modo_todos
        if self.nfse_modo_todos:
            texto = "\n".join(f"{c}: {v}" for c, v in self.nfse_campos) or "Nenhum campo encontrado."
            self.btn_nfse_alternar.configure(text="Ver Resumo")
        else:
            texto = self._texto_do_resumo(self.nfse_resumo)
            self.btn_nfse_alternar.configure(text="Ver Todos os Campos")
        self._definir_texto(self.textbox_nfse, texto)

    def exportar_nfse_excel(self):
        if self.nfse_resumo is None:
            messagebox.showwarning("Aviso", "Leia um XML primeiro.")
            return
        saida = filedialog.asksaveasfilename(title="Salvar planilha como...", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not saida:
            return
        try:
            df_resumo = pd.DataFrame(self.nfse_resumo, columns=["Campo", "Valor"])
            df_campos = pd.DataFrame(self.nfse_campos, columns=["Caminho", "Valor"])
            with pd.ExcelWriter(saida, engine="openpyxl") as escritor:
                for nome, df in (("Resumo", df_resumo), ("Todos os Campos", df_campos)):
                    df.to_excel(escritor, index=False, sheet_name=nome)
                    planilha = escritor.sheets[nome]
                    for celula in planilha[1]:
                        celula.font = Font(bold=True)
                    for coluna in planilha.columns:
                        maior = max((len(str(c.value)) for c in coluna if c.value is not None), default=10)
                        planilha.column_dimensions[coluna[0].column_letter].width = min(maior + 2, 60)
            messagebox.showinfo("Sucesso", "Dados exportados para Excel com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar para Excel:\n{e}")

    # ================= MÓDULO 11D: DeSTDA - PLANILHA DE APOIO (BETA) =================
    DESTDA_CAMPOS = ("vBCST", "vICMSST", "vFCPST", "vBCUFDest", "vFCPUFDest", "vICMSUFDest", "vICMSUFRemet")

    def setup_aba_destda(self):
        aba = self.frames_conteudo[ABA_DESTDA]
        self.destda_resumo = None
        self.destda_detalhe = None

        card = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        card.pack(fill="x", padx=20, pady=(25, 10))
        ctk.CTkLabel(card, text="DeSTDA - PLANILHA DE APOIO (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(18, 6))
        ctk.CTkLabel(
            card,
            text="Leia os XMLs das NF-e de saída do mês: o app soma o ICMS-ST e o DIFAL (EC 87/2015) por UF de destino.\n"
                 "Ainda NÃO gera o arquivo oficial de importação: use a planilha para conferir e lançar no programa da DeSTDA.\n"
                 "Notas de devolução e canceladas não são tratadas; confira antes de declarar.",
            font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center", wraplength=560
        ).pack(pady=(0, 12))

        linha = ctk.CTkFrame(card, fg_color="transparent")
        linha.pack(pady=(0, 10))
        ctk.CTkLabel(linha, text="CNPJ do contribuinte (opcional):", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(side="left", padx=(0, 8))
        self.entry_destda_cnpj = ctk.CTkEntry(linha, width=190, height=32, fg_color=_C("#1A1A1A"), border_width=0, placeholder_text="só notas emitidas por ele")
        self.entry_destda_cnpj.pack(side="left")

        botoes = ctk.CTkFrame(card, fg_color="transparent")
        botoes.pack(pady=(0, 20))
        ctk.CTkButton(botoes, text="Selecionar XMLs", width=160, height=40, font=_f("Montserrat", 12, "bold"), command=self.destda_selecionar_xmls, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE).pack(side="left", padx=(0, 8))
        ctk.CTkButton(botoes, text="Selecionar pasta", width=150, height=40, font=_f("Montserrat", 12, "bold"), command=self.destda_selecionar_pasta, fg_color=COLOR_VITA_BLUE).pack(side="left", padx=(0, 8))
        self.btn_destda_exportar = ctk.CTkButton(botoes, text="Exportar para Excel", width=170, height=40, font=_f("Montserrat", 12, "bold"), command=self.destda_exportar, fg_color="transparent", border_width=1, border_color=COLOR_SUBTITLE, text_color=COLOR_ACCENT, hover_color=COLOR_HOVER, state="disabled")
        self.btn_destda_exportar.pack(side="left")

        self.textbox_destda = ctk.CTkTextbox(aba, fg_color=_C("#1A1A1A"), text_color=_C("#FFFFFF"), font=_f("Consolas", 12), border_width=0, wrap="none")
        self.textbox_destda.pack(expand=True, fill="both", padx=20, pady=(0, 20))
        self._definir_texto(self.textbox_destda, "Nenhum XML lido ainda.")

    def destda_selecionar_xmls(self):
        arquivos = filedialog.askopenfilenames(title="Selecione os XMLs das NF-e", filetypes=[("XML", "*.xml")])
        if arquivos:
            self._destda_processar(list(arquivos))

    def destda_selecionar_pasta(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta com os XMLs (subpastas incluídas)")
        if not pasta:
            return
        arquivos = []
        for raiz, _pastas, nomes in os.walk(pasta):
            arquivos.extend(os.path.join(raiz, n) for n in nomes if n.lower().endswith(".xml"))
        if not arquivos:
            messagebox.showwarning("Atenção", "Nenhum arquivo .xml encontrado nessa pasta.")
            return
        self._destda_processar(sorted(arquivos))

    def _destda_ler_xml(self, caminho):
        from decimal import Decimal, InvalidOperation
        raiz = etree.parse(caminho).getroot()
        inf = raiz.find(".//nfe:infNFe", NFE_NAMESPACE)
        if inf is None:
            raise ValueError("não é o XML de uma NF-e")
        ide = inf.find("nfe:ide", NFE_NAMESPACE)
        emit = inf.find("nfe:emit", NFE_NAMESPACE)
        dest = inf.find("nfe:dest", NFE_NAMESPACE)

        def num(elemento, tag):
            txt = self._texto_xml_nfe(elemento, "nfe:" + tag)
            try:
                return Decimal(txt) if txt else Decimal("0")
            except InvalidOperation:
                return Decimal("0")

        soma = {c: Decimal("0") for c in self.DESTDA_CAMPOS}
        for det in inf.findall("nfe:det", NFE_NAMESPACE):
            imposto = det.find("nfe:imposto", NFE_NAMESPACE)
            if imposto is None:
                continue
            icms = imposto.find("nfe:ICMS", NFE_NAMESPACE)
            if icms is not None and len(icms):
                for campo in ("vBCST", "vICMSST", "vFCPST"):
                    soma[campo] += num(icms[0], campo)
            difal = imposto.find("nfe:ICMSUFDest", NFE_NAMESPACE)
            if difal is not None:
                for campo in ("vBCUFDest", "vFCPUFDest", "vICMSUFDest", "vICMSUFRemet"):
                    soma[campo] += num(difal, campo)

        return {
            "emitente_cnpj": self._texto_xml_nfe(emit, "nfe:CNPJ") or self._texto_xml_nfe(emit, "nfe:CPF"),
            "uf_emit": self._texto_xml_nfe(emit, "nfe:enderEmit/nfe:UF"),
            "uf_dest": self._texto_xml_nfe(dest, "nfe:enderDest/nfe:UF"),
            "tp_nf": self._texto_xml_nfe(ide, "nfe:tpNF"),
            "numero": self._texto_xml_nfe(ide, "nfe:nNF"),
            "data": (self._texto_xml_nfe(ide, "nfe:dhEmi") or self._texto_xml_nfe(ide, "nfe:dEmi"))[:10],
            "chave": (inf.get("Id") or "").replace("NFe", "", 1).strip(),
            "destinatario": self._texto_xml_nfe(dest, "nfe:xNome"),
            "dest_doc": self._texto_xml_nfe(dest, "nfe:CNPJ") or self._texto_xml_nfe(dest, "nfe:CPF"),
            "valores": soma,
        }

    def _destda_processar(self, arquivos):
        cnpj_filtro = re.sub(r"\D", "", self.entry_destda_cnpj.get())
        resumo, detalhe = {}, []
        lidas = internas = fora_filtro = sem_valor = 0
        problemas = []
        try:
            self.configure(cursor="watch")
            self.update_idletasks()
            for caminho in arquivos:
                try:
                    nf = self._destda_ler_xml(caminho)
                except Exception as e:
                    problemas.append(f"{os.path.basename(caminho)}: {e}")
                    continue
                if cnpj_filtro and re.sub(r"\D", "", nf["emitente_cnpj"]) != cnpj_filtro:
                    fora_filtro += 1
                    continue
                if nf["tp_nf"] == "0":  # entrada própria: fora do escopo desta planilha
                    fora_filtro += 1
                    continue
                lidas += 1
                if not nf["uf_dest"] or nf["uf_dest"] == nf["uf_emit"]:
                    internas += 1  # operação dentro da própria UF não entra na DeSTDA
                    continue
                v = nf["valores"]
                if not any(v.values()):
                    sem_valor += 1
                    continue
                linha_uf = resumo.setdefault(nf["uf_dest"], {"notas": 0, **{c: 0.0 for c in self.DESTDA_CAMPOS}})
                linha_uf["notas"] += 1
                for c in self.DESTDA_CAMPOS:
                    linha_uf[c] += float(v[c])
                detalhe.append({"UF destino": nf["uf_dest"], "Nº NF-e": nf["numero"], "Data": nf["data"], "Chave de acesso": nf["chave"],
                                "Destinatário": nf["destinatario"], "CNPJ/CPF destinatário": nf["dest_doc"],
                                **{c: float(v[c]) for c in self.DESTDA_CAMPOS}})
        finally:
            self.configure(cursor="")

        self.destda_resumo = resumo
        self.destda_detalhe = detalhe

        cab = f"{'UF':<4}{'Notas':>6}{'BC ST':>15}{'ICMS ST':>15}{'FCP ST':>13}{'BC DIFAL':>15}{'DIFAL dest.':>15}{'FCP dest.':>13}{'DIFAL rem.':>13}"
        linhas = [cab, "-" * len(cab)]
        tot = {"notas": 0, **{c: 0.0 for c in self.DESTDA_CAMPOS}}
        for uf in sorted(resumo):
            r = resumo[uf]
            linhas.append(f"{uf:<4}{r['notas']:>6}{_fmt_br(r['vBCST'], 2):>15}{_fmt_br(r['vICMSST'], 2):>15}{_fmt_br(r['vFCPST'], 2):>13}{_fmt_br(r['vBCUFDest'], 2):>15}{_fmt_br(r['vICMSUFDest'], 2):>15}{_fmt_br(r['vFCPUFDest'], 2):>13}{_fmt_br(r['vICMSUFRemet'], 2):>13}")
            for k in tot:
                tot[k] += r[k]
        if resumo:
            linhas.append("-" * len(cab))
            linhas.append(f"{'TOTAL':<4}{tot['notas']:>6}{_fmt_br(tot['vBCST'], 2):>15}{_fmt_br(tot['vICMSST'], 2):>15}{_fmt_br(tot['vFCPST'], 2):>13}{_fmt_br(tot['vBCUFDest'], 2):>15}{_fmt_br(tot['vICMSUFDest'], 2):>13}{_fmt_br(tot['vFCPUFDest'], 2):>13}{_fmt_br(tot['vICMSUFRemet'], 2):>13}")
        else:
            linhas.append("Nenhuma nota interestadual com ICMS-ST ou DIFAL encontrada.")
        linhas += ["", f"NF-e lidas: {lidas}  |  internas (fora da DeSTDA): {internas}  |  sem ST/DIFAL: {sem_valor}  |  ignoradas (outro CNPJ/entrada): {fora_filtro}"]
        if problemas:
            linhas += ["", f"Arquivos que não puderam ser lidos ({len(problemas)}):"] + [f"  - {p}" for p in problemas[:15]]
            if len(problemas) > 15:
                linhas.append(f"  ... e mais {len(problemas) - 15}.")
        self._definir_texto(self.textbox_destda, "\n".join(linhas))
        self.btn_destda_exportar.configure(state="normal" if resumo else "disabled")

    def destda_exportar(self):
        if not self.destda_resumo:
            messagebox.showwarning("Aviso", "Leia os XMLs primeiro.")
            return
        saida = filedialog.asksaveasfilename(title="Salvar planilha de apoio da DeSTDA", initialfile="DeSTDA_apoio.xlsx", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not saida:
            return
        try:
            nomes = {"vBCST": "BC ICMS-ST", "vICMSST": "ICMS-ST", "vFCPST": "FCP-ST", "vBCUFDest": "BC DIFAL", "vFCPUFDest": "FCP UF dest.", "vICMSUFDest": "DIFAL UF dest.", "vICMSUFRemet": "DIFAL UF remet."}
            linhas_resumo = [{"UF destino": uf, "Notas": r["notas"], **{nomes[c]: r[c] for c in self.DESTDA_CAMPOS}} for uf, r in sorted(self.destda_resumo.items())]
            df_resumo = pd.DataFrame(linhas_resumo)
            df_det = pd.DataFrame(self.destda_detalhe).rename(columns=nomes)
            with pd.ExcelWriter(saida, engine="openpyxl") as escritor:
                df_resumo.to_excel(escritor, index=False, sheet_name="Resumo por UF")
                df_det.to_excel(escritor, index=False, sheet_name="Detalhe por NF-e")
                for nome_planilha in ("Resumo por UF", "Detalhe por NF-e"):
                    planilha = escritor.sheets[nome_planilha]
                    for celula in planilha[1]:
                        celula.font = Font(bold=True)
                    for coluna_celulas in planilha.columns:
                        letra = coluna_celulas[0].column_letter
                        maior = max((len(str(c.value)) for c in coluna_celulas if c.value is not None), default=10)
                        planilha.column_dimensions[letra].width = min(maior + 2, 50)
            messagebox.showinfo("Sucesso", "Planilha de apoio exportada com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar a planilha:\n{e}")

    # ================= MÓDULO 11C: CONFERÊNCIA DE CHAVE DE ACESSO (BETA) =================
    def setup_aba_chave_nfe(self):
        aba = self.frames_conteudo["🔑 Conferência de Chave (BETA)"]
        topo = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        topo.pack(fill="x", padx=20, pady=(20, 10))
        ctk.CTkLabel(topo, text="CONFERÊNCIA DE CHAVE DE ACESSO (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(18, 8))
        ctk.CTkLabel(topo, text="Cole os 44 caracteres da chave de uma NF-e, NFC-e, CT-e ou MDF-e.\nO app confere o dígito verificador e mostra UF, emissão, CNPJ, modelo, série e número.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center").pack(pady=(0, 12))

        self.entry_chave = ctk.CTkEntry(topo, width=540, height=38, justify="center", font=_f("Consolas", 13), fg_color=_C("#1A1A1A"), border_width=0, placeholder_text="Cole a chave de acesso aqui")
        self.entry_chave.pack(pady=(0, 10))
        self.entry_chave.bind("<Return>", lambda e: self.conferir_chave())

        botoes = ctk.CTkFrame(topo, fg_color="transparent")
        botoes.pack(pady=(0, 18))
        ctk.CTkButton(botoes, text="Colar", width=90, height=36, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._colar_chave).pack(side="left", padx=(0, 8))
        ctk.CTkButton(botoes, text="Conferir", width=120, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.conferir_chave).pack(side="left", padx=(0, 8))
        ctk.CTkButton(botoes, text="Limpar", width=90, height=36, fg_color=_C("#1A1A1A"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._limpar_chave).pack(side="left")

        self.lbl_status_chave = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 15, "bold"))
        self.lbl_status_chave.pack(pady=(0, 6))
        self.textbox_chave = ctk.CTkTextbox(aba, fg_color=_C("#1A1A1A"), text_color=_C("#FFFFFF"), font=_f("Consolas", 12), border_width=0, wrap="word")
        self.textbox_chave.pack(expand=True, fill="both", padx=20, pady=(0, 20))
        self._definir_texto(self.textbox_chave, "Nenhuma chave conferida ainda.")

    def _colar_chave(self):
        try:
            texto = self.clipboard_get()
        except tk.TclError:
            return
        self.entry_chave.delete(0, "end")
        self.entry_chave.insert(0, texto.strip())
        self.conferir_chave()

    def _limpar_chave(self):
        self.entry_chave.delete(0, "end")
        self.lbl_status_chave.configure(text="")
        self._definir_texto(self.textbox_chave, "Nenhuma chave conferida ainda.")

    def conferir_chave(self):
        chave = re.sub(r"[^0-9A-Za-z]", "", self.entry_chave.get()).upper()
        if len(chave) != 44:
            self.lbl_status_chave.configure(text=f"✖ A chave tem {len(chave)} caracteres; o correto são 44.", text_color=COLOR_DANGER)
            self._definir_texto(self.textbox_chave, "")
            return
        if not re.fullmatch(r"\d{6}[0-9A-Z]{12}\d{26}", chave):
            self.lbl_status_chave.configure(text="✖ Caracteres inválidos (só o CNPJ pode ter letras).", text_color=COLOR_DANGER)
            self._definir_texto(self.textbox_chave, "")
            return

        esperado = _dv_chave(chave[:43])
        valida = esperado == chave[43]
        if valida:
            self.lbl_status_chave.configure(text="✔ Dígito verificador confere.", text_color=_C("#00FF66"))
        else:
            self.lbl_status_chave.configure(text=f"✖ Dígito verificador não confere (esperado {esperado}, informado {chave[43]}).", text_color=COLOR_DANGER)

        ufs = {"11": "RO", "12": "AC", "13": "AM", "14": "RR", "15": "PA", "16": "AP", "17": "TO", "21": "MA", "22": "PI", "23": "CE", "24": "RN", "25": "PB", "26": "PE", "27": "AL", "28": "SE", "29": "BA", "31": "MG", "32": "ES", "33": "RJ", "35": "SP", "41": "PR", "42": "SC", "43": "RS", "50": "MS", "51": "MT", "52": "GO", "53": "DF"}
        modelos = {"55": "NF-e", "65": "NFC-e", "57": "CT-e", "58": "MDF-e", "67": "CT-e OS", "59": "CF-e SAT", "63": "BP-e", "66": "NF3-e"}
        emissoes = {"1": "Normal", "2": "Contingência FS-IA", "3": "Contingência SCAN", "4": "Contingência EPEC", "5": "Contingência FS-DA", "6": "Contingência SVC-AN", "7": "Contingência SVC-RS", "9": "Contingência off-line NFC-e"}
        cnpj = chave[6:20]
        mes = int(chave[4:6])
        agrupada = " ".join(chave[i:i + 4] for i in range(0, 44, 4))
        linhas = [
            f"Chave:            {agrupada}",
            f"UF do emitente:   {ufs.get(chave[0:2], 'Código ' + chave[0:2] + ' desconhecido')}",
            f"Emissão (AAMM):   {chave[4:6]}/20{chave[2:4]}" + ("" if 1 <= mes <= 12 else "  (mês inválido)"),
            f"CNPJ emitente:    {_fmt_cnpj(cnpj)}  ({'CNPJ válido' if _cnpj_valido(cnpj) else 'dígitos do CNPJ não conferem'})",
            f"Modelo:           {chave[20:22]} - {modelos.get(chave[20:22], 'não identificado')}",
            f"Série:            {int(chave[22:25])}",
            f"Número:           {int(chave[25:34])}",
            f"Forma de emissão: {chave[34]} - {emissoes.get(chave[34], 'não identificada')}",
            f"Código numérico:  {chave[35:43]}",
            f"Dígito verif.:    {chave[43]}",
        ]
        self._definir_texto(self.textbox_chave, "\n".join(linhas))

    # ================= MÓDULO 12: DESLIGAMENTO AUTOMÁTICO =================
    def setup_aba_desligamento(self):
        aba = self.frames_conteudo["🔌 Desligamento Completo"]
        self._desl_alvo = None            # momento (time.time()) em que o PC desliga; None = nada agendado
        self._desl_limpeza_feita = False
        self._desl_ultimo = None

        # A aba rola se a janela for baixa; o aviso vermelho fica no final do conteúdo.
        rolagem = ctk.CTkScrollableFrame(aba, fg_color="transparent")
        rolagem.pack(expand=True, fill="both")
        self.frame_center = ctk.CTkFrame(rolagem, fg_color="transparent")
        self.frame_center.pack(pady=10)
        centro = self.frame_center

        ctk.CTkLabel(centro, text="DESLIGAMENTO AUTOMÁTICO", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(0, 4))
        ctk.CTkLabel(centro, text="Defina daqui a quanto tempo o computador deve desligar.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=(0, 18))

        # --- Campos do tempo (como o temporizador do relógio): Dia  Hora:Minuto:Segundo ---
        campos = ctk.CTkFrame(centro, fg_color="transparent")
        campos.pack()
        self.entries_desl = {}
        colunas = (("dia", "Dias", "0", 80, 0), ("hora", "Horas", "00", 80, 2), ("minuto", "Minutos", "00", 80, 4), ("segundo", "Segundos", "00", 80, 6))
        for chave, legenda, padrao, largura, col in colunas:
            e = ctk.CTkEntry(campos, width=largura, height=64, justify="center", font=_f("Montserrat", 30, "bold"), fg_color=_C("#262626"), border_width=0, text_color=COLOR_ACCENT)
            e.insert(0, padrao)
            e.grid(row=0, column=col, padx=2)
            ctk.CTkLabel(campos, text=legenda, font=_f("Montserrat", 10, "bold"), text_color=COLOR_SUBTITLE).grid(row=1, column=col, pady=(2, 0))
            e.bind("<KeyRelease>", lambda ev, k=chave: self._desl_sanear(k))
            e.bind("<FocusIn>", lambda ev, e=e: e.after(10, lambda: e.select_range(0, "end")))
            e.bind("<FocusOut>", lambda ev, k=chave: self._desl_completar(k))
            self.entries_desl[chave] = e
        for col, simbolo in ((1, ""), (3, ":"), (5, ":")):
            ctk.CTkLabel(campos, text=simbolo, font=_f("Montserrat", 30, "bold"), text_color=COLOR_SUBTITLE, width=18).grid(row=0, column=col)

        # --- Aviso embaixo do tempo: data e hora em que o computador será desligado ---
        self.lbl_desl_aviso = ctk.CTkLabel(centro, text="", font=_f("Montserrat", 13, "bold"), text_color=COLOR_ACCENT, justify="center")
        self.lbl_desl_aviso.pack(pady=(16, 2))
        self.lbl_desl_status = ctk.CTkLabel(centro, text="Nenhum desligamento agendado.", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE)
        self.lbl_desl_status.pack(pady=(0, 20))

        # --- Botões (nesta ordem) ---
        self.btn_desl_agendar = ctk.CTkButton(centro, text="Agendar Desligamento Automático", width=340, height=46, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_VITA_BLUE, hover_color=COLOR_HOVER, text_color="white", command=self._desl_agendar)
        self.btn_desl_agendar.pack(pady=5)
        self.btn_desl_cancelar = ctk.CTkButton(centro, text="Cancelar Desligamento Automático", width=340, height=46, font=_f("Montserrat", 12, "bold"), fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", command=self._desl_cancelar)
        self.btn_desl_cancelar.pack(pady=5)
        self.btn_desl_agora = ctk.CTkButton(centro, text="Desligar agora (10 segundos)", width=340, height=46, font=_f("Montserrat", 12, "bold"), fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color="white", command=self._desl_agora)
        self.btn_desl_agora.pack(pady=5)

        # --- Final da página: aviso em vermelho + "Sobre a limpeza simples" ---
        self.rodape_desligamento = ctk.CTkFrame(centro, fg_color="transparent")
        self.rodape_desligamento.pack(pady=(25, 10))
        self.alerta_label = ctk.CTkLabel(
            self.rodape_desligamento,
            text="Antes de desligar, o bot fará uma limpeza simples no sistema.\nPortanto, certifique-se de que o seu trabalho esteja finalizado e salvo.\nMantenha este app aberto até o desligamento para a limpeza ser feita.",
            font=_f("Montserrat", 12, "bold"), text_color=COLOR_DANGER, justify="center"
        )
        self.alerta_label.pack(pady=(0, 2))
        self.btn_sobre_limpeza = ctk.CTkLabel(self.rodape_desligamento, text="Sobre a limpeza simples.", font=_f("Montserrat", 11, "bold", "italic"), text_color=COLOR_ACCENT, cursor="hand2")
        self.btn_sobre_limpeza.pack(pady=(0, 8))
        self.btn_sobre_limpeza.bind("<Enter>", lambda e: self.btn_sobre_limpeza.configure(text_color=_C("#808080")))
        self.btn_sobre_limpeza.bind("<Leave>", lambda e: self.btn_sobre_limpeza.configure(text_color=COLOR_ACCENT))
        self.btn_sobre_limpeza.bind("<Button-1>", lambda e: self.mostrar_overlay_sobre_limpeza())

        # Se o app foi fechado e reaberto com um desligamento ainda pendente, retoma a contagem.
        alvo = float(CONFIG.get("desligamento_alvo") or 0)
        if alvo > time.time() and not self._desl_agendado_antes_do_boot():
            self._desl_alvo = alvo
            self._desl_modo_contagem(True)
        elif alvo:
            CONFIG["desligamento_alvo"] = 0.0
            _salvar_config()
        self._desl_atualizar_aviso()
        self.after(500, self._desl_tick)

    # ---------- Leitura e exibição do tempo ----------
    def _desl_ler_total(self):
        def n(chave):
            texto = self.entries_desl[chave].get().strip()
            return int(texto) if texto.isdigit() else 0
        return n("dia") * 86400 + n("hora") * 3600 + n("minuto") * 60 + n("segundo")

    def _desl_sanear(self, chave):
        e = self.entries_desl[chave]
        atual = e.get()
        limpo = "".join(c for c in atual if c.isdigit())[:2]
        if limpo != atual:
            e.delete(0, "end")
            e.insert(0, limpo)
        self._desl_atualizar_aviso()

    def _desl_completar(self, chave):
        if self._desl_alvo:
            return
        e = self.entries_desl[chave]
        texto = e.get().strip()
        valor = int(texto) if texto.isdigit() else 0
        e.delete(0, "end")
        e.insert(0, str(valor) if chave == "dia" else f"{valor:02d}")
        self._desl_atualizar_aviso()

    def _desl_preencher(self, total):
        total = max(0, int(total))
        dias, resto = divmod(total, 86400)
        horas, resto = divmod(resto, 3600)
        minutos, segundos = divmod(resto, 60)
        for chave, valor in (("dia", str(dias)), ("hora", f"{horas:02d}"), ("minuto", f"{minutos:02d}"), ("segundo", f"{segundos:02d}")):
            e = self.entries_desl[chave]
            estado = e.cget("state")
            e.configure(state="normal")
            e.delete(0, "end")
            e.insert(0, valor)
            e.configure(state=estado)

    @staticmethod
    def _desl_texto_data(momento):
        dt = datetime.fromtimestamp(momento)
        semana = ("segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo")[dt.weekday()]
        return f"{semana}, {dt:%d/%m/%Y} às {dt:%H:%M:%S}"

    def _desl_atualizar_aviso(self):
        if self._desl_alvo:
            alvo = self._desl_alvo
        else:
            total = self._desl_ler_total()
            if total <= 0:
                self.lbl_desl_aviso.configure(text="Defina um tempo para ver quando o computador será desligado.", text_color=COLOR_SUBTITLE)
                return
            alvo = time.time() + total
        self.lbl_desl_aviso.configure(text=f"O computador será desligado em:\n{self._desl_texto_data(alvo)}", text_color=COLOR_ACCENT)

    def _desl_modo_contagem(self, ativo):
        estado = "disabled" if ativo else "normal"
        for e in self.entries_desl.values():
            e.configure(state=estado)
        self.btn_desl_agendar.configure(state=estado)
        self.lbl_desl_status.configure(text="✔ Desligamento agendado. Para impedir, use “Cancelar Desligamento Automático”." if ativo else "Nenhum desligamento agendado.")

    def _desl_tick(self):
        try:
            if self._desl_alvo:
                restante = self._desl_alvo - time.time()
                if restante > 0:
                    mostrar = math.ceil(restante)
                    if mostrar != self._desl_ultimo:
                        self._desl_ultimo = mostrar
                        self._desl_preencher(mostrar)
                    if restante <= 20 and not self._desl_limpeza_feita:
                        self._desl_limpeza()
                else:
                    self._desl_preencher(0)
                    self.lbl_desl_status.configure(text="Desligando o computador...")
                    if restante < -30:  # o Windows não desligou: libera a tela
                        self._desl_parar()
            elif self.aba_atual == "🔌 Desligamento Completo":
                self._desl_atualizar_aviso()
        except Exception:
            pass
        self.after(500, self._desl_tick)

    # ---------- Ações ----------
    @staticmethod
    def _desl_comando(*args):
        import subprocess
        return subprocess.run(["shutdown.exe", *args], capture_output=True, creationflags=0x08000000, timeout=15)

    @staticmethod
    def _desl_agendado_antes_do_boot():
        # O agendamento do Windows some quando o PC reinicia; se o app agendou antes do último boot, o registro está velho.
        try:
            import ctypes
            boot = time.time() - ctypes.windll.kernel32.GetTickCount64() / 1000.0
            return float(CONFIG.get("desligamento_agendado_em") or 0) < boot - 5
        except Exception:
            return False

    def _desl_iniciar(self, total):
        try:
            self._desl_comando("/a")  # remove agendamento anterior (senão o Windows recusa com o erro 1190)
            r = self._desl_comando("/s", "/f", "/t", str(int(total)))
            if r.returncode != 0:
                raise RuntimeError(f"O Windows recusou o comando (código {r.returncode}).")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível agendar o desligamento:\n{e}")
            return False
        agora = time.time()
        self._desl_alvo = agora + total
        self._desl_limpeza_feita = False
        self._desl_ultimo = None
        CONFIG["desligamento_alvo"] = self._desl_alvo
        CONFIG["desligamento_agendado_em"] = agora
        _salvar_config()
        self._desl_modo_contagem(True)
        self._desl_preencher(total)
        self._desl_atualizar_aviso()
        return True

    def _desl_agendar(self):
        if self._desl_alvo:
            messagebox.showinfo("Atenção", "Já existe um desligamento agendado.\nCancele-o antes de agendar outro.")
            return
        total = self._desl_ler_total()
        if total <= 0:
            messagebox.showwarning("Atenção", "Informe um tempo maior que zero (ex.: 0 00:25:00).")
            return
        if total > 315360000:
            messagebox.showwarning("Atenção", "O Windows aceita no máximo 3650 dias.")
            return
        if self._desl_iniciar(total) and total <= 20:
            self._desl_limpeza()

    def _desl_parar(self):
        self._desl_alvo = None
        self._desl_ultimo = None
        CONFIG["desligamento_alvo"] = 0.0
        _salvar_config()
        self._desl_modo_contagem(False)
        self._desl_preencher(0)
        self._desl_atualizar_aviso()

    def _desl_cancelar(self):
        tinha = self._desl_alvo is not None
        try:
            ok = self._desl_comando("/a").returncode == 0
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível cancelar o desligamento:\n{e}")
            return
        if not tinha and not ok:
            messagebox.showinfo("Cancelar", "Não há nenhum desligamento agendado.")
            return
        self._desl_parar()
        messagebox.showinfo("Desligamento cancelado", "O desligamento automático foi cancelado.")

    def _desl_agora(self):
        if not messagebox.askyesno("Desligar agora", "O computador será desligado em 10 segundos, depois de uma limpeza simples no sistema.\n\nO seu trabalho está finalizado e salvo? Deseja continuar?"):
            return
        if self._desl_iniciar(10):
            self._desl_limpeza()

    def _desl_limpeza(self):
        import threading
        self._desl_limpeza_feita = True
        try:
            if self.nota_atual_id: self.salvar_nota_atual(silencioso=True)
            if self.senha_atual_id: self.salvar_senha_atual(silencioso=True)
        except Exception:
            pass
        try: self.clipboard_clear()
        except Exception: pass
        threading.Thread(target=self._desl_limpar_temp, daemon=True).start()

    @staticmethod
    def _desl_limpar_temp():
        try:
            pastas_temp = [os.environ.get('TEMP'), os.path.join(os.environ.get('WINDIR', 'C:\\Windows'), 'Temp')]
            for pasta in pastas_temp:
                if pasta and os.path.exists(pasta):
                    try:
                        itens = os.listdir(pasta)
                    except Exception:
                        continue
                    for item in itens:
                        caminho_item = os.path.join(pasta, item)
                        try:
                            if os.path.isfile(caminho_item) or os.path.islink(caminho_item): os.unlink(caminho_item)
                            elif os.path.isdir(caminho_item): shutil.rmtree(caminho_item)
                        except Exception: pass
        except Exception:
            pass


    # ================= MÓDULO 13: ANO EM ANDAMENTO =================
    def setup_aba_ano(self):
        aba = ctk.CTkScrollableFrame(self.frames_conteudo[ABA_ANO], fg_color="transparent")
        aba.pack(expand=True, fill="both")
        ctk.CTkLabel(aba, text="ANO EM ANDAMENTO", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        self.lbl_ano_hoje = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE)
        self.lbl_ano_hoje.pack(pady=(0, 8))

        def cartao(titulo):
            frame = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
            frame.pack(fill="x", padx=20, pady=8)
            ctk.CTkLabel(frame, text=titulo, font=_f("Montserrat", 13, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(14, 2))
            grande = ctk.CTkLabel(frame, text="", font=_f("Montserrat", 26, "bold"), text_color=COLOR_ACCENT)
            grande.pack()
            barra = ctk.CTkProgressBar(frame, width=420, height=10, progress_color=COLOR_VITA_BLUE, fg_color=_C("#1A1A1A"))
            barra.pack(pady=(6, 6))
            barra.set(0)
            info = ctk.CTkLabel(frame, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center", wraplength=520)
            info.pack(pady=(0, 14))
            return grande, barra, info

        self.ano_dia_grande, self.ano_dia_barra, self.ano_dia_info = cartao("Dia do Ano Hoje")
        self.ano_sem_grande, self.ano_sem_barra, self.ano_sem_info = cartao("Semana do Ano Hoje")
        self.ano_est_grande, self.ano_est_barra, self.ano_est_info = cartao("Estação do Ano Hoje")
        ctk.CTkLabel(aba, text="Hemisfério Sul, horário de Brasília. As datas das estações são calculadas astronomicamente. A semana segue o padrão ISO (começa na segunda-feira).",
                     font=_f("Montserrat", 10, "italic"), text_color=COLOR_SUBTITLE, wraplength=540, justify="center").pack(pady=(4, 14))
        self._ano_atualizar()

    @staticmethod
    def _fmt_dh(dt):
        return f"{dt:%d/%m/%Y} às {dt:%H:%M}"

    def _ano_atualizar(self):
        agora = datetime.now()
        i = _info_ano(agora)
        semana_nome = ("segunda-feira", "terça-feira", "quarta-feira", "quinta-feira", "sexta-feira", "sábado", "domingo")[agora.weekday()]
        self.lbl_ano_hoje.configure(text=f"Hoje: {semana_nome}, {agora:%d/%m/%Y}")
        self.ano_dia_grande.configure(text=f"Dia {i['dia']} de {i['total_dias']}")
        self.ano_dia_barra.set(i["dia"] / i["total_dias"])
        self.ano_dia_info.configure(text=f"Faltam {i['faltam_dias']} dias para o fim do ano.\n{agora.year} {'é' if i['bissexto'] else 'não é'} um ano bissexto ({i['total_dias']} dias).")
        self.ano_sem_grande.configure(text=f"Semana {i['semana']} de {i['semanas_ano']}")
        self.ano_sem_barra.set(i["semana"] / i["semanas_ano"])
        self.ano_sem_info.configure(text=f"De segunda, {i['sem_ini']:%d/%m/%Y}, a domingo, {i['sem_fim']:%d/%m/%Y}.\nJá passaram {i['semana'] - 1} semanas; faltam {i['semanas_ano'] - i['semana']}.")
        nome, inicio = i["atual"]
        prox_nome, prox_inicio = i["proximas"][0]
        total = (prox_inicio - inicio).total_seconds()
        self.ano_est_grande.configure(text=_rotulo_estacao(nome, inicio))
        self.ano_est_barra.set(max(0.0, min(1.0, (agora - inicio).total_seconds() / total)))
        falta = prox_inicio - agora
        horas = int(falta.total_seconds() // 3600) % 24
        seguintes = "\n".join(f"{_rotulo_estacao(n, t)}: {t:%d/%m/%Y} às {t:%H:%M}" for n, t in i["proximas"])
        self.ano_est_info.configure(text=f"Começou em {self._fmt_dh(inicio)}.\nFaltam {falta.days} dias e {horas} horas para o {prox_nome} ({self._fmt_dh(prox_inicio)}).\n\nPróximas estações:\n{seguintes}")

    # ================= MÓDULO 14: MEU IP =================
    def setup_aba_ip(self):
        aba = self.frames_conteudo[ABA_IP]
        self.ip_dados = []  # lista de (grupo, [(campo, valor), ...]) da última consulta
        self._ip_bandeira = None
        self._ip_img = None
        ctk.CTkLabel(aba, text="MEU IP", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Mostra onde você está (aproximadamente) e como está conectado. Precisa de internet.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, wraplength=640).pack(pady=(0, 6))
        ctk.CTkLabel(aba, text="⚠ A cidade é só uma estimativa e costuma ser a do provedor de internet, não a sua. Confira antes de usar.", font=_f("Montserrat", 11, "bold"), text_color=_C("#FFB300"), wraplength=640, justify="center").pack(pady=(0, 10))
        linha = ctk.CTkFrame(aba, fg_color="transparent")
        linha.pack()
        self.btn_ip = ctk.CTkButton(linha, text="Consultar meu IP", width=170, height=38, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.consultar_meu_ip)
        self.btn_ip.pack(side="left", padx=(0, 8))
        ctk.CTkButton(linha, text="Copiar Tudo", width=110, height=38, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._ip_copiar_tudo).pack(side="left")
        self.lbl_ip_status = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE)
        self.lbl_ip_status.pack(pady=(8, 4))
        self.scroll_ip = ctk.CTkScrollableFrame(aba, fg_color=_C("#262626"), corner_radius=12, height=300)
        self.scroll_ip.pack(fill="both", expand=True, padx=20, pady=(0, 15))

    _CONTINENTES_PT = {"AF": "África", "AN": "Antártida", "AS": "Ásia", "EU": "Europa", "NA": "América do Norte", "OC": "Oceania", "SA": "América do Sul"}

    @staticmethod
    def _ip_anexar_bandeira(dados):
        # Baixa a miniatura da bandeira (flagcdn.com) para mostrar na tela. Se falhar, só não mostra a imagem.
        codigo = (dados.get("codigo_pais") or "").lower()
        if re.fullmatch(r"[a-z]{2}", codigo):
            try:
                import urllib.request
                req = urllib.request.Request(f"https://flagcdn.com/w160/{codigo}.png", headers={"User-Agent": "CentralVita/1.0"})
                with urllib.request.urlopen(req, timeout=10) as r:
                    dados["bandeira_prev"] = r.read()
            except Exception:
                pass
        return dados

    @staticmethod
    def _consultar_ip_online():
        import socket
        local = ""
        try:
            s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            s.connect(("8.8.8.8", 80))  # não envia nada: só descobre qual placa de rede seria usada
            local = s.getsockname()[0]
            s.close()
        except Exception:
            try:
                local = socket.gethostbyname(socket.gethostname())
            except Exception:
                local = ""
        dados = {"local": local}
        try:
            d = _http_json("https://ipwho.is/?lang=pt-BR", timeout=12)
            if d.get("success", True) and d.get("ip"):
                con = d.get("connection") or {}
                tz = d.get("timezone") or {}
                dados.update({"ip": d.get("ip"), "tipo": d.get("type") or "", "cidade": d.get("city") or "", "estado": d.get("region") or "",
                              "pais": d.get("country") or "", "capital": d.get("capital") or "", "continente": d.get("continent") or "",
                              "codigo_pais": d.get("country_code") or "", "bandeira_svg": (d.get("flag") or {}).get("img") or "",
                              "latitude": d.get("latitude"), "longitude": d.get("longitude"),
                              "utc": tz.get("utc") or "", "fuso": tz.get("id") or "",
                              "provedor": con.get("isp") or con.get("org") or "", "fonte": "ipwho.is"})
                return App._ip_anexar_bandeira(dados)
        except Exception:
            pass
        try:
            d = _http_json("https://ipapi.co/json/", timeout=12)
            if d.get("ip") and not d.get("error"):
                off = str(d.get("utc_offset") or "")
                utc = f"{off[:3]}:{off[3:]}" if re.fullmatch(r"[+-]\d{4}", off) else off
                dados.update({"ip": d.get("ip"), "tipo": "IPv6" if ":" in d.get("ip", "") else "IPv4", "cidade": d.get("city") or "", "estado": d.get("region") or "",
                              "pais": d.get("country_name") or "", "capital": d.get("country_capital") or "",
                              "continente": App._CONTINENTES_PT.get(d.get("continent_code") or "", d.get("continent_code") or ""),
                              "codigo_pais": d.get("country_code") or "", "latitude": d.get("latitude"), "longitude": d.get("longitude"),
                              "utc": utc, "fuso": d.get("timezone") or "", "provedor": d.get("org") or "", "fonte": "ipapi.co"})
                return App._ip_anexar_bandeira(dados)
        except Exception:
            pass
        d = _http_json("https://api.ipify.org?format=json", timeout=12)  # último recurso: só o IP, sem cidade
        dados.update({"ip": d.get("ip"), "tipo": "IPv6" if ":" in str(d.get("ip")) else "IPv4", "fonte": "ipify.org (sem localização)"})
        return dados

    def consultar_meu_ip(self):
        self.btn_ip.configure(state="disabled")
        self.lbl_ip_status.configure(text="Consultando...", text_color=COLOR_SUBTITLE)

        def terminou(tipo, valor):
            self.btn_ip.configure(state="normal")
            if tipo == "erro":
                self.lbl_ip_status.configure(text=self._erro_rede_texto(tipo, valor), text_color=COLOR_DANGER)
                return
            self._ip_renderizar(valor)
            self.lbl_ip_status.configure(text=f"✔ Consulta concluída (fonte: {valor.get('fonte') or '—'}).", text_color=_C("#00FF66"))

        self._executar_async(self._consultar_ip_online, terminou)

    def _ip_renderizar(self, d):
        def v(chave):
            valor = d.get(chave)
            return str(valor) if valor not in (None, "") else "—"

        utc = d.get("utc") or ""
        utc_txt = (f"UTC{utc}" + (f" ({d['fuso']})" if d.get("fuso") else "")) if utc else (d.get("fuso") or "—")
        grupos = [
            ("📍 LOCALIZAÇÃO", [("Cidade (aproximada)", v("cidade")), ("Estado", v("estado")), ("Capital", v("capital")), ("País", v("pais")), ("Continente", v("continente"))]),
            ("🤓 DADOS DA LOCALIZAÇÃO (PARA NERDS)", [("Latitude", v("latitude")), ("Longitude", v("longitude")), ("UTC", utc_txt)]),
            ("🌐 TIPO DE CONEXÃO", [("IP público", v("ip")), ("Tipo", v("tipo")), ("IP local (rede interna)", v("local")), ("Provedor", v("provedor"))]),
        ]
        self.ip_dados = grupos
        codigo = (d.get("codigo_pais") or "").lower()
        self._ip_bandeira = {"codigo": codigo, "pais": d.get("pais") or "", "svg": d.get("bandeira_svg") or ""} if re.fullmatch(r"[a-z]{2}", codigo) else None
        self._ip_img = None
        if d.get("bandeira_prev"):
            try:
                import io
                pil = Image.open(io.BytesIO(d["bandeira_prev"])).convert("RGBA")
                largura = 72
                self._ip_img = ctk.CTkImage(light_image=pil, dark_image=pil, size=(largura, max(1, round(largura * pil.height / pil.width))))
            except Exception:
                self._ip_img = None

        scroll = self.scroll_ip
        for w in scroll.winfo_children():
            w.destroy()

        def cartao(campo):
            linha = ctk.CTkFrame(scroll, fg_color=_C("#1A1A1A"), corner_radius=8)
            linha.pack(fill="x", pady=3, padx=3)
            ctk.CTkLabel(linha, text=campo, width=150, anchor="nw", justify="left", wraplength=145, font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(side="left", anchor="n", padx=(10, 4), pady=8)
            return linha

        def botao_pequeno(pai, texto, comando, largura=60):
            return ctk.CTkButton(pai, text=texto, width=largura, height=26, fg_color="transparent", border_width=1, border_color=COLOR_SUBTITLE, hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 10, "bold"), command=comando)

        for n, (titulo, linhas) in enumerate(grupos):
            ctk.CTkLabel(scroll, text=titulo, font=_f("Montserrat", 11, "bold"), text_color=COLOR_VITA_BLUE, anchor="w").pack(fill="x", padx=8, pady=(10 if n else 4, 2))
            for campo, valor in linhas:
                linha = cartao(campo)
                botao_pequeno(linha, "Copiar", lambda t=valor: self._copiar_para_area(t)).pack(side="right", anchor="n", padx=8, pady=8)
                ctk.CTkLabel(linha, text=valor, anchor="w", justify="left", wraplength=330, font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left", fill="x", expand=True, padx=4, pady=8)
            if n == 0 and self._ip_bandeira:
                linha = cartao("Bandeira")
                botao_pequeno(linha, "Baixar .png", lambda: self._ip_baixar_bandeira("png"), 86).pack(side="right", anchor="n", padx=(0, 8), pady=8)
                botao_pequeno(linha, "Baixar .svg", lambda: self._ip_baixar_bandeira("svg"), 86).pack(side="right", anchor="n", padx=(0, 6), pady=8)
                if self._ip_img is not None:
                    ctk.CTkLabel(linha, text="", image=self._ip_img).pack(side="left", padx=4, pady=8)
                else:
                    ctk.CTkLabel(linha, text=(d.get("pais") or codigo.upper()), anchor="w", font=_f("Montserrat", 12), text_color=COLOR_ACCENT).pack(side="left", padx=4, pady=8)

    def _ip_copiar_tudo(self):
        if not self.ip_dados:
            return
        blocos = []
        for titulo, linhas in self.ip_dados:
            nome = re.sub(r"^[^\wÀ-ÿ]+", "", titulo).strip().capitalize()
            blocos.append(nome + "\n" + "\n".join(f"{c}: {v}" for c, v in linhas))
        self._copiar_para_area("\n\n".join(blocos))

    def _ip_baixar_bandeira(self, formato):
        info = self._ip_bandeira
        if not info:
            return
        codigo = info["codigo"]
        destino = filedialog.asksaveasfilename(title=f"Salvar bandeira (.{formato})", initialfile=f"bandeira_{codigo.upper()}.{formato}", defaultextension=f".{formato}", filetypes=[(f"Arquivo {formato.upper()}", f"*.{formato}")])
        if not destino:
            return
        urls = [f"https://flagcdn.com/w1280/{codigo}.png"] if formato == "png" else [f"https://flagcdn.com/{codigo}.svg", info.get("svg")]

        def baixar():
            import urllib.request
            ultimo = None
            for url in urls:
                if not url:
                    continue
                try:
                    req = urllib.request.Request(url, headers={"User-Agent": "CentralVita/1.0"})
                    with urllib.request.urlopen(req, timeout=20) as r:
                        conteudo = r.read()
                    if conteudo:
                        with open(destino, "wb") as f:
                            f.write(conteudo)
                        return destino
                except Exception as e:
                    ultimo = e
            raise ultimo or RuntimeError("Não foi possível baixar a bandeira.")

        def terminou(tipo, valor):
            if tipo == "ok":
                messagebox.showinfo("Bandeira salva", f"Arquivo salvo em:\n{valor}")
            else:
                messagebox.showerror("Erro", self._erro_rede_texto(tipo, valor))

        self._executar_async(baixar, terminou)

    # ================= MÓDULO 15: VALOR DO SALÁRIO MÍNIMO =================
    def setup_aba_salario(self):
        aba = self.frames_conteudo[ABA_SALARIO]
        self.salario_tabela = SALARIO_MINIMO_TABELA
        ctk.CTkLabel(aba, text="VALOR DO SALÁRIO MÍNIMO", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        self.card_salario = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        self.card_salario.pack(fill="x", padx=20, pady=(6, 6))
        self.lbl_salario_valor = ctk.CTkLabel(self.card_salario, text="", font=_f("Montserrat", 30, "bold"), text_color=COLOR_ACCENT)
        self.lbl_salario_valor.pack(pady=(14, 2))
        self.lbl_salario_info = ctk.CTkLabel(self.card_salario, text="", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, justify="center", wraplength=540)
        self.lbl_salario_info.pack(pady=(0, 14))
        linha = ctk.CTkFrame(aba, fg_color="transparent")
        linha.pack()
        self.btn_salario_bcb = ctk.CTkButton(linha, text="Verificar atualização (Banco Central)", width=250, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self._salario_verificar_bcb)
        self.btn_salario_bcb.pack(side="left", padx=(0, 8))
        ctk.CTkButton(linha, text="Copiar Tabela", width=120, height=36, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._salario_copiar).pack(side="left")
        self.lbl_salario_status = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE, wraplength=560, justify="center")
        self.lbl_salario_status.pack(pady=(6, 4))
        self.scroll_salario = ctk.CTkScrollableFrame(aba, fg_color=_C("#262626"), corner_radius=12, height=260)
        self.scroll_salario.pack(fill="both", expand=True, padx=20, pady=(0, 15))
        self._salario_renderizar()
        self._salario_verificar_bcb(silencioso=True)

    def _salario_renderizar(self):
        linhas = _salario_linhas(self.salario_tabela)
        hoje = date.today()
        vig = next((l for l in linhas if l["vigencia"] <= hoje), linhas[-1])
        v = vig["valor"]
        self.lbl_salario_valor.configure(text="R$ " + _fmt_br(v, 2))
        reaj = f"  •  Reajuste: {_fmt_br(vig['reajuste'], 2)}%" if vig["reajuste"] is not None else ""
        self.lbl_salario_info.configure(text=f"Vigente desde {vig['vigencia']:%d/%m/%Y}{reaj}\nPor dia (÷30): R$ {_fmt_br(v / 30, 2)}   •   Por hora (÷220): R$ {_fmt_br(v / 220, 2)}\n(Calculados pelo app; podem diferir 1 centavo do decreto.)")
        for w in self.scroll_salario.winfo_children():
            w.destroy()
        cab = ctk.CTkFrame(self.scroll_salario, fg_color="transparent")
        cab.pack(fill="x", padx=6, pady=(4, 2))
        for texto, larg in (("Vigência", 130), ("Valor", 130), ("Reajuste", 100)):
            ctk.CTkLabel(cab, text=texto, width=larg, font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(side="left")
        for l in linhas:
            atual = l is vig
            linha = ctk.CTkFrame(self.scroll_salario, fg_color=_C("#1A1A1A") if atual else "transparent", corner_radius=8)
            linha.pack(fill="x", padx=6, pady=1)
            cor = COLOR_VITA_BLUE if atual else COLOR_ACCENT
            ctk.CTkLabel(linha, text=f"{l['vigencia']:%d/%m/%Y}", width=130, font=_f("Montserrat", 12, "bold" if atual else "normal"), text_color=cor).pack(side="left", pady=3)
            ctk.CTkLabel(linha, text="R$ " + _fmt_br(l["valor"], 2), width=130, font=_f("Montserrat", 12, "bold" if atual else "normal"), text_color=cor).pack(side="left")
            ctk.CTkLabel(linha, text=(_fmt_br(l["reajuste"], 2) + "%") if l["reajuste"] is not None else "—", width=100, font=_f("Montserrat", 12), text_color=cor).pack(side="left")

    def _salario_copiar(self):
        linhas = _salario_linhas(self.salario_tabela)
        texto = "Vigência\tValor\tReajuste\n" + "\n".join(f"{l['vigencia']:%d/%m/%Y}\tR$ {_fmt_br(l['valor'], 2)}\t" + (f"{_fmt_br(l['reajuste'], 2)}%" if l["reajuste"] is not None else "—") for l in linhas)
        self._copiar_para_area(texto)

    def _salario_verificar_bcb(self, silencioso=False):
        self.btn_salario_bcb.configure(state="disabled")
        self.lbl_salario_status.configure(text="Verificando atualização no Banco Central...", text_color=COLOR_SUBTITLE)
        base = SALARIO_MINIMO_TABELA

        def terminou(tipo, valor):
            self.btn_salario_bcb.configure(state="normal")
            ultima = datetime.strptime(self.salario_tabela[-1][0], "%Y-%m-%d").date()
            if tipo == "erro":
                self.lbl_salario_status.configure(text=f"Não foi possível consultar o Banco Central ({str(valor)[:100]}). Mostrando a tabela do app (última vigência: {ultima:%d/%m/%Y}).", text_color=_C("#FFB300"))
                return
            tabela, novo = valor
            self.salario_tabela = tabela
            self._salario_renderizar()
            if novo:
                self.lbl_salario_status.configure(text="✔ Tabela atualizada com novo valor publicado pelo Banco Central.", text_color=_C("#00FF66"))
            else:
                self.lbl_salario_status.configure(text="✔ Conferido no Banco Central: nenhum valor mais novo que o da tabela do app.", text_color=_C("#00FF66"))

        self._executar_async(lambda: _salario_do_banco_central(base), terminou)

    # ================= MÓDULO 16: LEITOR DE BOLETO (BETA) =================
    def setup_aba_boleto(self):
        aba = self.frames_conteudo[ABA_BOLETO]
        self.boleto_dados = []
        ctk.CTkLabel(aba, text="LEITOR DE BOLETO (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Cole a linha digitável (47 ou 48 dígitos) ou o código de barras (44 dígitos). Funciona sem internet.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, wraplength=560).pack(pady=(0, 6))
        ctk.CTkLabel(aba, text="⚠ Versão BETA: o app só lê o código e confere os dígitos; ele não sabe se o boleto está em aberto. Confira os dados no app do seu banco antes de pagar.", font=_f("Montserrat", 11, "bold"), text_color=_C("#FFB300"), wraplength=560, justify="center").pack(pady=(0, 8))
        linha = ctk.CTkFrame(aba, fg_color="transparent")
        linha.pack(fill="x", padx=20)
        self.entry_boleto = ctk.CTkEntry(linha, height=38, font=_f("Montserrat", 12), fg_color=_C("#262626"), border_width=0, placeholder_text="00000.00000 00000.000000 00000.000000 0 00000000000000")
        self.entry_boleto.pack(side="left", fill="x", expand=True, padx=(0, 8))
        self.entry_boleto.bind("<Return>", lambda e: self.ler_boleto())
        ctk.CTkButton(linha, text="Colar", width=70, height=38, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self._colar_boleto).pack(side="left", padx=(0, 8))
        ctk.CTkButton(linha, text="Ler boleto", width=110, height=38, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.ler_boleto).pack(side="left")
        linha2 = ctk.CTkFrame(aba, fg_color="transparent")
        linha2.pack(pady=(8, 0))
        ctk.CTkButton(linha2, text="Copiar Tudo", width=110, height=30, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=lambda: self._copiar_para_area("\n".join(f"{c}: {v}" for c, v in self.boleto_dados)) if self.boleto_dados else None).pack(side="left", padx=4)
        ctk.CTkButton(linha2, text="Limpar", width=80, height=30, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=self._limpar_boleto).pack(side="left", padx=4)
        self.lbl_boleto_status = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE, wraplength=560)
        self.lbl_boleto_status.pack(pady=(6, 4))
        self.scroll_boleto = ctk.CTkScrollableFrame(aba, fg_color=_C("#262626"), corner_radius=12, height=300)
        self.scroll_boleto.pack(fill="both", expand=True, padx=20, pady=(0, 15))

    def _colar_boleto(self):
        try:
            texto = self.clipboard_get()
        except Exception:
            return
        self.entry_boleto.delete(0, "end")
        self.entry_boleto.insert(0, texto.strip())
        self.ler_boleto()

    def _limpar_boleto(self):
        self.entry_boleto.delete(0, "end")
        self.boleto_dados = []
        self.lbl_boleto_status.configure(text="")
        for w in self.scroll_boleto.winfo_children():
            w.destroy()

    def ler_boleto(self):
        try:
            dados, ok = _ler_boleto(self.entry_boleto.get())
        except ValueError as e:
            self.boleto_dados = []
            for w in self.scroll_boleto.winfo_children():
                w.destroy()
            self.lbl_boleto_status.configure(text=str(e), text_color=COLOR_DANGER)
            return
        self.boleto_dados = dados
        self._renderizar_linhas_copiaveis(self.scroll_boleto, dados)
        if ok:
            self.lbl_boleto_status.configure(text="✔ Código lido e dígitos verificadores conferem.", text_color=_C("#00FF66"))
        else:
            self.lbl_boleto_status.configure(text="⚠ Código lido, mas os dígitos verificadores NÃO conferem. Confira a digitação.", text_color=_C("#FFB300"))

    # ================= MÓDULO 17: PROTEGER E REMOVER SENHA DE PDF (BETA) =================
    def setup_aba_pdf_senha(self):
        aba = ctk.CTkScrollableFrame(self.frames_conteudo[ABA_PDF_SENHA], fg_color="transparent")
        aba.pack(expand=True, fill="both")
        self._pdf_senha_arq = {"proteger": None, "remover": None}
        ctk.CTkLabel(aba, text="PROTEGER E REMOVER SENHA DE PDF (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="⚠ Versão BETA. Guarde bem a senha: sem ela não há como abrir o PDF protegido. O app NÃO descobre senhas; para remover, é preciso saber a senha atual.", font=_f("Montserrat", 11, "bold"), text_color=_C("#FFB300"), wraplength=560, justify="center").pack(pady=(0, 8))

        def cartao(titulo):
            frame = ctk.CTkFrame(aba, fg_color=_C("#262626"), corner_radius=12)
            frame.pack(fill="x", padx=20, pady=8)
            ctk.CTkLabel(frame, text=titulo, font=_f("Montserrat", 14, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(16, 8))
            return frame

        def seletor(frame, qual):
            lbl = ctk.CTkLabel(frame, text="Nenhum PDF selecionado", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE, wraplength=500)
            ctk.CTkButton(frame, text="Selecionar PDF", width=180, height=34, fg_color=COLOR_ACCENT, text_color=COLOR_BG, hover_color=COLOR_HOVER_WHITE, font=_f("Montserrat", 12, "bold"), command=lambda: self._pdf_senha_escolher(qual, lbl)).pack()
            lbl.pack(pady=(6, 8))

        def campo(frame, dica):
            e = ctk.CTkEntry(frame, width=300, height=36, show="•", justify="center", font=_f("Montserrat", 13), fg_color=_C("#1A1A1A"), border_width=0, placeholder_text=dica)
            e.pack(pady=4)
            return e

        c1 = cartao("PROTEGER PDF COM SENHA")
        seletor(c1, "proteger")
        self.entry_pdf_senha_nova = campo(c1, "Digite a senha")
        self.entry_pdf_senha_conf = campo(c1, "Repita a senha")
        ctk.CTkButton(c1, text="Proteger e Salvar", width=200, height=40, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.proteger_pdf).pack(pady=(10, 18))

        c2 = cartao("REMOVER SENHA DO PDF")
        seletor(c2, "remover")
        self.entry_pdf_senha_atual = campo(c2, "Senha atual do PDF")
        ctk.CTkButton(c2, text="Remover Senha e Salvar", width=200, height=40, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.remover_senha_pdf).pack(pady=(10, 18))

    def _pdf_senha_escolher(self, qual, lbl):
        arquivo = filedialog.askopenfilename(title="Selecione o PDF", filetypes=[("Arquivos PDF", "*.pdf")])
        if arquivo:
            self._pdf_senha_arq[qual] = arquivo
            lbl.configure(text=os.path.basename(arquivo), text_color=COLOR_ACCENT)

    def _pdf_senha_saida(self, origem, sufixo):
        base = os.path.splitext(os.path.basename(origem))[0]
        saida = filedialog.asksaveasfilename(title="Salvar PDF como", defaultextension=".pdf", initialfile=f"{base}_{sufixo}.pdf", filetypes=[("Arquivos PDF", "*.pdf")])
        if not saida:
            return None
        if os.path.abspath(saida).lower() == os.path.abspath(origem).lower():
            messagebox.showerror("Erro", "Escolha um nome diferente do arquivo original para não sobrescrevê-lo.")
            return None
        return saida

    def proteger_pdf(self):
        origem = self._pdf_senha_arq["proteger"]
        senha, conf = self.entry_pdf_senha_nova.get(), self.entry_pdf_senha_conf.get()
        if not origem:
            messagebox.showwarning("Atenção", "Selecione o PDF que será protegido.")
            return
        if not senha:
            messagebox.showwarning("Atenção", "Digite a senha.")
            return
        if senha != conf:
            messagebox.showwarning("Atenção", "As senhas não são iguais.")
            return
        saida = self._pdf_senha_saida(origem, "protegido")
        if not saida:
            return
        doc = None
        try:
            doc = fitz.open(origem)
            if doc.needs_pass:
                messagebox.showerror("Erro", "Este PDF já tem senha. Remova a senha atual primeiro.")
                return
            doc.save(saida, encryption=fitz.PDF_ENCRYPT_AES_256, user_pw=senha, owner_pw=senha)
            messagebox.showinfo("Pronto", f"PDF protegido salvo em:\n{saida}\n\nGuarde a senha: não há como recuperá-la.")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível proteger o PDF:\n{e}")
        finally:
            try:
                if doc:
                    doc.close()
            except Exception:
                pass

    def remover_senha_pdf(self):
        origem = self._pdf_senha_arq["remover"]
        senha = self.entry_pdf_senha_atual.get()
        if not origem:
            messagebox.showwarning("Atenção", "Selecione o PDF que terá a senha removida.")
            return
        doc = None
        try:
            doc = fitz.open(origem)
            if doc.needs_pass:
                if not senha:
                    messagebox.showwarning("Atenção", "Este PDF tem senha. Digite a senha atual.")
                    return
                if not doc.authenticate(senha):
                    messagebox.showerror("Erro", "Senha incorreta.")
                    return
            elif not doc.is_encrypted:
                messagebox.showinfo("Informação", "Este PDF não tem senha nem restrições.")
                return
            saida = self._pdf_senha_saida(origem, "sem_senha")
            if not saida:
                return
            doc.save(saida, encryption=fitz.PDF_ENCRYPT_NONE)
            messagebox.showinfo("Pronto", f"PDF sem senha salvo em:\n{saida}")
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível remover a senha:\n{e}")
        finally:
            try:
                if doc:
                    doc.close()
            except Exception:
                pass

    # ================= MÓDULO 18: CONSULTA DE CNAEs EM LOTE (BETA) =================
    def setup_aba_cnae_lote(self):
        aba = self.frames_conteudo[ABA_CNAE_LOTE]
        self._cnae_cancelar = False
        self._cnae_rodando = False
        ctk.CTkLabel(aba, text="CONSULTA DE CNAEs EM LOTE (BETA)", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Cole os CNAEs (um por linha, ou separados por vírgula/espaço) para ver o Anexo, a alíquota e se o Simples Nacional permite.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, wraplength=560).pack(pady=(0, 6))
        ctk.CTkLabel(aba, text="⚠ Versão BETA: a consulta usa um serviço de terceiros (Conube) e pode errar ou ficar fora do ar. Confira antes de decidir.", font=_f("Montserrat", 11, "bold"), text_color=_C("#FFB300"), wraplength=560, justify="center").pack(pady=(0, 8))
        self.txt_cnae_entrada = ctk.CTkTextbox(aba, height=90, font=_f("Montserrat", 12), fg_color=_C("#262626"), border_width=0)
        self.txt_cnae_entrada.pack(fill="x", padx=20)
        linha = ctk.CTkFrame(aba, fg_color="transparent")
        linha.pack(pady=8)
        self.btn_cnae_consultar = ctk.CTkButton(linha, text="Consultar", width=110, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.consultar_cnaes_lote)
        self.btn_cnae_consultar.pack(side="left", padx=4)
        self.btn_cnae_parar = ctk.CTkButton(linha, text="Parar", width=80, height=36, fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color="white", font=_f("Montserrat", 12, "bold"), state="disabled", command=self._parar_cnaes)
        self.btn_cnae_parar.pack(side="left", padx=4)
        for texto, cmd in (("Colar", self._colar_cnaes), ("Copiar Resultado", self._copiar_cnaes), ("Limpar", self._limpar_cnaes)):
            ctk.CTkButton(linha, text=texto, width=110 if texto != "Limpar" else 80, height=36, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=cmd).pack(side="left", padx=4)
        self.lbl_cnae_status = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE, wraplength=560)
        self.lbl_cnae_status.pack(pady=(0, 4))
        self.txt_cnae_saida = ctk.CTkTextbox(aba, font=_f("Montserrat", 12), fg_color=_C("#262626"), border_width=0, wrap="word")
        self.txt_cnae_saida.pack(fill="both", expand=True, padx=20, pady=(0, 15))
        for tag, cor in (("verde", "#22A559"), ("vermelho", "#E53935"), ("amarelo", "#F2A900"), ("cinza", "#8A94A3"), ("titulo", "#2E8BFF")):
            self.txt_cnae_saida.tag_config(tag, foreground=cor)
        self.txt_cnae_saida._textbox.tag_config("negrito", font=self.txt_cnae_saida._apply_font_scaling(("Montserrat", max(7, round(12 * ESCALA_FONTE)), "bold")))
        self.txt_cnae_saida.configure(state="disabled")

    def _colar_cnaes(self):
        try:
            texto = self.clipboard_get()
        except Exception:
            return
        self.txt_cnae_entrada.insert("end", texto if texto.endswith("\n") else texto + "\n")

    def _copiar_cnaes(self):
        texto = self.txt_cnae_saida.get("1.0", "end").strip()
        if texto:
            self._copiar_para_area(texto)

    def _limpar_cnaes(self):
        if self._cnae_rodando:
            return
        self.txt_cnae_entrada.delete("1.0", "end")
        self.txt_cnae_saida.configure(state="normal")
        self.txt_cnae_saida.delete("1.0", "end")
        self.txt_cnae_saida.configure(state="disabled")
        self.lbl_cnae_status.configure(text="")

    def _parar_cnaes(self):
        self._cnae_cancelar = True
        self.btn_cnae_parar.configure(state="disabled")

    def _cnae_escrever(self, texto, tag=None):
        self.txt_cnae_saida.configure(state="normal")
        if tag:
            self.txt_cnae_saida.insert("end", texto, tag)
        else:
            self.txt_cnae_saida.insert("end", texto)
        self.txt_cnae_saida.configure(state="disabled")
        self.txt_cnae_saida.see("end")

    def consultar_cnaes_lote(self):
        if self._cnae_rodando:
            return
        bruto = self.txt_cnae_entrada.get("1.0", "end")
        itens, vistos = [], set()
        for pedaco in re.split(r"[\n,;\t ]+", bruto):
            if not pedaco.strip():
                continue
            digitos = re.sub(r"\D", "", pedaco)
            chave = digitos or pedaco
            if chave in vistos:
                continue
            vistos.add(chave)
            itens.append((pedaco.strip(), digitos))
        if not itens:
            messagebox.showwarning("Atenção", "Cole pelo menos um CNAE.")
            return
        self.txt_cnae_saida.configure(state="normal")
        self.txt_cnae_saida.delete("1.0", "end")
        self.txt_cnae_saida.configure(state="disabled")
        self._cnae_cancelar = False
        self._cnae_rodando = True
        self.btn_cnae_consultar.configure(state="disabled")
        self.btn_cnae_parar.configure(state="normal")
        import queue, threading
        fila = queue.Queue()

        def trabalho():
            import urllib.error
            falhas, usar_conube, avisou = 0, True, False
            for n, (original, cod) in enumerate(itens, 1):
                if self._cnae_cancelar:
                    break
                fila.put(("progresso", n, len(itens)))
                if len(cod) != 7:
                    fila.put(("item", {"invalido": original}))
                    continue
                res, achou = None, True
                if usar_conube:
                    try:
                        res = _consultar_cnae_conube(cod)
                        falhas = 0
                    except _CnaeNaoEncontrado:
                        achou = False
                    except Exception:
                        falhas += 1
                        if falhas >= 3:
                            usar_conube = False
                if res is None:
                    try:
                        res = _consultar_cnae_site(cod)
                        if not usar_conube and not avisou:
                            avisou = True
                            fila.put(("aviso", "A consulta principal da Conube não respondeu; usando a página pública da Conube, que não informa Anexo nem permissão."))
                    except _CnaeNaoEncontrado:
                        fila.put(("item", {"naoachou": cod}))
                        continue
                    except Exception as e:
                        fila.put(("item", {"erro": cod, "motivo": "sem conexão" if isinstance(e, (urllib.error.URLError, TimeoutError)) else str(e)}))
                        continue
                fila.put(("item", res))
                time.sleep(0.3)  # intervalo curto entre consultas, para não sobrecarregar o serviço
            fila.put(("fim",))

        threading.Thread(target=trabalho, daemon=True).start()
        self._cnae_checar_fila(fila)

    def _cnae_checar_fila(self, fila):
        import queue
        try:
            while True:
                msg = fila.get_nowait()
                tipo = msg[0]
                if tipo == "progresso":
                    self.lbl_cnae_status.configure(text=f"Consultando {msg[1]} de {msg[2]}...", text_color=COLOR_SUBTITLE)
                elif tipo == "aviso":
                    self.lbl_cnae_status.configure(text="⚠ " + msg[1], text_color=_C("#FFB300"))
                elif tipo == "item":
                    self._cnae_mostrar(msg[1])
                elif tipo == "fim":
                    self._cnae_rodando = False
                    self.btn_cnae_consultar.configure(state="normal")
                    self.btn_cnae_parar.configure(state="disabled")
                    self.lbl_cnae_status.configure(text="Consulta interrompida." if self._cnae_cancelar else "✔ Consulta concluída.", text_color=COLOR_SUBTITLE if self._cnae_cancelar else _C("#00FF66"))
                    return
        except queue.Empty:
            pass
        self.after(150, lambda: self._cnae_checar_fila(fila))

    def _cnae_mostrar(self, r):
        if "invalido" in r:
            self._cnae_escrever(f"✖ {r['invalido']}: código inválido (o CNAE tem 7 dígitos, ex.: 4930-2/02)\n\n", "cinza")
            return
        if "naoachou" in r:
            self._cnae_escrever(f"✖ {_fmt_cnae(r['naoachou'])}: CNAE não encontrado\n\n", "cinza")
            return
        if "erro" in r:
            self._cnae_escrever(f"✖ {_fmt_cnae(r['erro'])}: não foi possível consultar ({r['motivo']})\n\n", "cinza")
            return
        nao_se_aplica = r["permissao"] in ("negado", "negado_deduzido")
        self._cnae_escrever("• CNAE:", ("titulo", "negrito"))
        self._cnae_escrever(f" {r['codigo']} | {r['descricao']}\n", "titulo")
        self._cnae_escrever("• Anexo:", "negrito")
        self._cnae_escrever(f" {r['anexo'] or ('Não se aplica' if nao_se_aplica else 'Indisponível nesta fonte')}\n")
        self._cnae_escrever("• Alíquota:", "negrito")
        self._cnae_escrever(f" {r['aliquota'] or ('Não se aplica' if nao_se_aplica else 'Indisponível nesta fonte')}\n")
        self._cnae_escrever("• Permissão do Simples:", "negrito")
        self._cnae_escrever(" ")
        perm = r["permissao"]
        if perm == "concedido":
            self._cnae_escrever("Concedido\n", "verde")
        elif perm == "negado":
            self._cnae_escrever("Negado\n", "vermelho")
        elif perm == "negado_deduzido":
            self._cnae_escrever("Negado (deduzido da alíquota; confirme no site da Conube)\n", "vermelho")
        elif perm == "meio_termo":
            self._cnae_escrever("Meio termo (consulte o site de consulta CONUBE)\n", "amarelo")
        else:
            self._cnae_escrever("Não informada nesta fonte (consulte o site de consulta CONUBE)\n", "amarelo")
        self._cnae_escrever("• Fonte:", ("cinza", "negrito"))
        self._cnae_escrever(f" {r['fonte']}\n\n", "cinza")
    # ---------- Senha mestra (tela de bloqueio, recuperação e configurações) ----------
    MINUTOS_BLOQUEIO_SENHAS = 10

    def _senhas_toque(self, event=None):
        if self.aba_atual == "🔐 Gerenciador de Senhas":
            self._senhas_ultimo_uso = time.time()

    def _senhas_tick(self):
        try:
            if CONFIG.get("senhas_bloqueio_modo") in ("tempo", "ambos") and _DEK is not None and time.time() - self._senhas_ultimo_uso > CONFIG.get("senhas_bloqueio_minutos", 10) * 60:
                self._bloquear_senhas()
        except Exception:
            pass
        self.after(30000, self._senhas_tick)

    def _bloquear_senhas(self):
        if not _mestra_configurada():
            return
        if self.senha_atual_id and _DEK is not None:
            self.salvar_senha_atual(silencioso=True)
        self.limpar_editor_senhas()
        _limpar_dek()
        self.atualizar_lista_senhas()
        self._montar_bloqueio("entrar")

    def _desbloqueou(self):
        self.overlay_senhas.place_forget()
        self._senhas_ultimo_uso = time.time()
        self.atualizar_lista_senhas()

    def _mestra_espera(self):
        resto = self._mestra_ate - time.time()
        if resto > 0:
            self.lbl_mestra_msg.configure(text=f"Muitas tentativas erradas. Aguarde {int(resto) + 1} s.")
            return True
        return False

    def _mestra_falha(self):
        self._mestra_falhas += 1
        if self._mestra_falhas >= 3:
            self._mestra_ate = time.time() + 5 * (self._mestra_falhas - 2)

    def _montar_bloqueio(self, modo):
        ov = self.overlay_senhas
        for w in ov.winfo_children():
            w.destroy()
        centro = ctk.CTkFrame(ov, fg_color="transparent")
        centro.place(relx=0.5, rely=0.5, anchor="center")

        def cabecalho(titulo, sub):
            ctk.CTkLabel(centro, text=titulo, font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(0, 6))
            ctk.CTkLabel(centro, text=sub, font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, wraplength=380, justify="center").pack(pady=(0, 14))

        def campo(oculto=True):
            if oculto:  # com o olhinho para ver o que está sendo digitado
                linha = ctk.CTkFrame(centro, fg_color="transparent")
                linha.pack(pady=4)
                e = ctk.CTkEntry(linha, width=270, height=40, justify="center", font=_f("Montserrat", 13), fg_color=_C("#262626"), border_width=0, show="•")
                e.pack(side="left")
                self._botao_olho(linha, e, width=42, height=40, fg="#262626").pack(side="left", padx=(8, 0))
                return e
            e = ctk.CTkEntry(centro, width=320, height=40, justify="center", font=_f("Montserrat", 13), fg_color=_C("#262626"), border_width=0)
            e.pack(pady=4)
            return e

        def botao(texto, cmd, cor=COLOR_VITA_BLUE, largura=320, texto_cor="white"):
            b = ctk.CTkButton(centro, text=texto, width=largura, height=38, fg_color=cor, text_color=texto_cor, hover_color=COLOR_HOVER, font=_f("Montserrat", 12, "bold"), command=cmd)
            b.pack(pady=4)
            return b

        self.lbl_mestra_msg = ctk.CTkLabel(centro, text="", font=_f("Montserrat", 11, "bold"), text_color=COLOR_DANGER, wraplength=380)
        if modo == "entrar":
            cabecalho("🔒 Gerenciador de Senhas bloqueado", "Digite a senha mestra para continuar.")
            self.entry_mestra = campo()
            self.entry_mestra.bind("<Return>", lambda e: self._mestra_tentar_entrar())
            botao("Entrar", self._mestra_tentar_entrar)
            self.lbl_mestra_msg.pack(pady=(2, 6))
            botao("Esqueci a senha mestra", lambda: self._montar_bloqueio("recuperar"), cor="transparent", texto_cor=COLOR_SUBTITLE)
            botao("Sair desta tela", lambda: self.selecionar_aba("👋 Bem-Vindo"), cor=_C("#262626"), texto_cor=COLOR_ACCENT)
        elif modo == "recuperar":
            cabecalho("Recuperar acesso", "Digite o código de recuperação gerado pelo app ou a palavra-chave que você cadastrou.")
            self.entry_mestra = campo(oculto=False)
            self.entry_mestra.bind("<Return>", lambda e: self._mestra_tentar_recuperar())
            botao("Continuar", self._mestra_tentar_recuperar)
            self.lbl_mestra_msg.pack(pady=(2, 6))
            botao("Cancelar", lambda: self._montar_bloqueio("entrar"), cor=_C("#262626"), texto_cor=COLOR_ACCENT)
            ctk.CTkLabel(centro, text="Não lembra nem do código nem da palavra-chave?", font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE).pack(pady=(14, 2))
            botao("Excluir todas as senhas e começar de novo", self._mestra_apagar_tudo, cor=COLOR_DANGER)
        else:  # redefinir
            cabecalho("Redefinir a senha mestra", "Código aceito. Crie a nova senha mestra (mínimo de 6 caracteres). Suas senhas guardadas continuam intactas.")
            ctk.CTkLabel(centro, text="Nova senha mestra", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(pady=(4, 0))
            self.entry_mestra = campo()
            ctk.CTkLabel(centro, text="Repita a nova senha mestra", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(pady=(6, 0))
            self.entry_mestra_conf = campo()
            self.entry_mestra_conf.bind("<Return>", lambda e: self._mestra_salvar_redefinicao())
            botao("Salvar nova senha mestra", self._mestra_salvar_redefinicao)
            self.lbl_mestra_msg.pack(pady=(2, 6))
            botao("Cancelar", lambda: (setattr(self, "_dek_recuperada", None), self._montar_bloqueio("entrar")), cor=_C("#262626"), texto_cor=COLOR_ACCENT)
        ov.place(x=0, y=0, relwidth=1, relheight=1)
        ov.lift()
        self.after(150, lambda: self.entry_mestra.focus_set())

    def _mestra_tentar_entrar(self):
        if self._mestra_espera():
            return
        if _mestra_destrancar(self.entry_mestra.get()):
            self._mestra_falhas = 0
            self._desbloqueou()
        else:
            self._mestra_falha()
            self.entry_mestra.delete(0, "end")
            self.lbl_mestra_msg.configure(text="Senha mestra incorreta.")

    def _mestra_tentar_recuperar(self):
        if self._mestra_espera():
            return
        dek = _mestra_recuperar(self.entry_mestra.get())
        if dek is None:
            self._mestra_falha()
            self.lbl_mestra_msg.configure(text="Código ou palavra-chave incorretos.")
            return
        self._mestra_falhas = 0
        self._dek_recuperada = dek
        self._montar_bloqueio("redefinir")

    def _mestra_salvar_redefinicao(self):
        nova, conf = self.entry_mestra.get(), self.entry_mestra_conf.get()
        if len(nova) < 6:
            self.lbl_mestra_msg.configure(text="A senha mestra precisa ter pelo menos 6 caracteres.")
            return
        if nova != conf:
            self.lbl_mestra_msg.configure(text="As senhas não são iguais.")
            return
        try:
            _mestra_redefinir(self._dek_recuperada, nova)
        except Exception as e:
            self.lbl_mestra_msg.configure(text=f"Não foi possível salvar: {e}")
            return
        self._dek_recuperada = None
        self._desbloqueou()
        messagebox.showinfo("Pronto", "Senha mestra redefinida. Suas senhas continuam guardadas.")

    def _mestra_apagar_tudo(self):
        if not messagebox.askyesno("Excluir todas as senhas", "ATENÇÃO: isto apaga TODAS as senhas guardadas e remove a senha mestra. Não dá para desfazer.\n\nDeseja mesmo excluir tudo e começar de novo?", icon="warning"):
            return
        self.senhas_data = {}
        self.salvar_dados_senhas()
        _mestra_remover()
        self.limpar_editor_senhas()
        self.atualizar_lista_senhas()
        self.overlay_senhas.place_forget()
        messagebox.showinfo("Pronto", "Todas as senhas foram excluídas. Você pode começar de novo e, se quiser, criar uma nova senha mestra.")

    # ---------- Janelas auxiliares ----------
    def _dialogo_campos(self, titulo, instrucao, campos, texto_ok="Confirmar"):
        # campos: lista de (rótulo, oculto). Devolve a lista de textos digitados, ou None se cancelar.
        resultado = {"v": None}
        jan = ctk.CTkToplevel(self)
        jan.title(titulo)
        jan.resizable(False, False)
        jan.transient(self)
        ctk.CTkLabel(jan, text=instrucao, font=_f("Montserrat", 12), text_color=COLOR_ACCENT, wraplength=380, justify="left").pack(padx=24, pady=(20, 8), anchor="w")
        entradas = []
        for rotulo, oculto in campos:
            ctk.CTkLabel(jan, text=rotulo, font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=24, pady=(6, 2))
            if oculto:
                linha_e = ctk.CTkFrame(jan, fg_color="transparent")
                linha_e.pack(padx=24, fill="x")
                e = ctk.CTkEntry(linha_e, width=332, height=36, font=_f("Montserrat", 13), show="•")
                e.pack(side="left")
                self._botao_olho(linha_e, e, width=40, height=36, fg="#333333").pack(side="left", padx=(8, 0))
            else:
                e = ctk.CTkEntry(jan, width=380, height=36, font=_f("Montserrat", 13))
                e.pack(padx=24)
            entradas.append(e)

        def ok(event=None):
            resultado["v"] = [e.get() for e in entradas]
            jan.destroy()

        linha = ctk.CTkFrame(jan, fg_color="transparent")
        linha.pack(pady=18)
        ctk.CTkButton(linha, text=texto_ok, width=140, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=ok).pack(side="left", padx=6)
        ctk.CTkButton(linha, text="Cancelar", width=110, height=36, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", font=_f("Montserrat", 12, "bold"), command=jan.destroy).pack(side="left", padx=6)
        jan.bind("<Return>", ok)
        jan.bind("<Escape>", lambda e: jan.destroy())
        jan.after(200, lambda: (jan.lift(), jan.grab_set(), entradas[0].focus_set()))
        self.wait_window(jan)
        return resultado["v"]

    def _mostrar_codigo_recuperacao(self, codigo):
        jan = ctk.CTkToplevel(self)
        jan.title("Código de recuperação")
        jan.resizable(False, False)
        jan.transient(self)
        ctk.CTkLabel(jan, text="Guarde este código de recuperação", font=_f("Montserrat", 14, "bold"), text_color=COLOR_VITA_BLUE).pack(padx=24, pady=(20, 6))
        ctk.CTkLabel(jan, text="Se você esquecer a senha mestra, este código (ou a palavra-chave, se cadastrou uma) é a única forma de recuperar o acesso. Anote em papel ou guarde em outro lugar seguro. O app não mostra este código de novo.", font=_f("Montserrat", 11), text_color=COLOR_ACCENT, wraplength=380, justify="left").pack(padx=24, pady=(0, 10))
        e = ctk.CTkEntry(jan, width=380, height=46, justify="center", font=_f("Montserrat", 18, "bold"), fg_color=_C("#262626"), border_width=0)
        e.insert(0, codigo)
        e.configure(state="readonly")
        e.pack(padx=24, pady=4)
        btn_copiar = ctk.CTkButton(jan, text="Copiar código", width=150, height=32, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=lambda: (self._copiar_para_area(codigo), btn_copiar.configure(text="Copiado!")))
        btn_copiar.pack(pady=(4, 8))
        var = tk.BooleanVar(value=False)
        btn_ok = ctk.CTkButton(jan, text="Concluir", width=150, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), state="disabled", command=jan.destroy)
        ctk.CTkCheckBox(jan, text="Já guardei o código em um lugar seguro", variable=var, font=_f("Montserrat", 11), command=lambda: btn_ok.configure(state="normal" if var.get() else "disabled")).pack(pady=(4, 8))
        btn_ok.pack(pady=(0, 20))
        jan.protocol("WM_DELETE_WINDOW", lambda: None)  # só fecha depois de marcar que guardou o código
        jan.after(200, lambda: (jan.lift(), jan.grab_set()))
        self.wait_window(jan)

    # ---------- Configurações da senha mestra ----------
    def _menu_mestra(self):
        if not _mestra_configurada():
            self._mestra_assistente_criar()
            return
        if _DEK is None:
            return
        jan = ctk.CTkToplevel(self)
        jan.title("Senha Mestra")
        jan.resizable(False, False)
        jan.transient(self)
        ctk.CTkLabel(jan, text="🔑 Senha Mestra", font=_f("Montserrat", 14, "bold"), text_color=COLOR_VITA_BLUE).pack(padx=30, pady=(18, 4))
        ctk.CTkLabel(jan, text="Ativada. Escolha abaixo quando o Gerenciador de Senhas deve bloquear sozinho.", font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE, wraplength=340, justify="center").pack(padx=30, pady=(0, 10))
        ctk.CTkLabel(jan, text="Quando bloquear", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(padx=30, pady=(0, 2))
        self._mestra_modos = {"sair": "Ao sair da aba", "tempo": "Pelo tempo", "ambos": "Os dois juntos"}
        seg = ctk.CTkSegmentedButton(jan, values=list(self._mestra_modos.values()), command=self._mestra_trocar_modo, font=_f("Montserrat", 11, "bold"))
        seg.set(self._mestra_modos.get(CONFIG.get("senhas_bloqueio_modo"), "Pelo tempo"))
        seg.pack(padx=30, pady=(0, 2))
        ctk.CTkLabel(jan, text="Ao sair da aba: bloqueia assim que você abrir outra aba.\nPelo tempo: bloqueia só depois do tempo sem uso.\nOs dois juntos: bloqueia ao sair da aba e também depois do tempo sem uso.", font=_f("Montserrat", 10), text_color=COLOR_SUBTITLE, wraplength=340, justify="center").pack(padx=30, pady=(0, 8))
        ctk.CTkLabel(jan, text="Bloquear depois de (sem usar o Gerenciador)", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE).pack(padx=30, pady=(0, 2))
        self._mestra_opcoes_tempo = {1: "1 minuto", 2: "2 minutos", 5: "5 minutos", 10: "10 minutos", 15: "15 minutos", 30: "30 minutos", 60: "1 hora"}
        menu_tempo = ctk.CTkOptionMenu(jan, values=list(self._mestra_opcoes_tempo.values()), command=self._mestra_trocar_tempo, width=300, dynamic_resizing=False, font=_f("Montserrat", 12))
        menu_tempo.set(self._mestra_opcoes_tempo.get(CONFIG.get("senhas_bloqueio_minutos", 10), "10 minutos"))
        menu_tempo.pack(padx=30, pady=(0, 12))
        self._mestra_menu_tempo = menu_tempo
        menu_tempo.configure(state="disabled" if CONFIG.get("senhas_bloqueio_modo") == "sair" else "normal")

        def acao(texto, cmd, cor=_C("#262626"), txt=COLOR_ACCENT):
            ctk.CTkButton(jan, text=texto, width=300, height=36, fg_color=cor, hover_color=COLOR_HOVER, text_color=txt, font=_f("Montserrat", 12, "bold"), command=lambda: (jan.destroy(), cmd())).pack(pady=4, padx=30)

        acao("Bloquear agora", self._bloquear_senhas)
        acao("Alterar a senha mestra", self._mestra_alterar)
        acao("Gerar novo código de recuperação", self._mestra_gerar_novo_codigo)
        acao("Definir ou alterar a palavra-chave", self._mestra_alterar_palavra)
        acao("Remover a senha mestra", self._mestra_remover_tudo, cor=COLOR_DANGER, txt="white")
        ctk.CTkButton(jan, text="Fechar", width=120, height=32, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", command=jan.destroy).pack(pady=(10, 18))
        jan.after(200, lambda: (jan.lift(), jan.grab_set()))

    def _mestra_trocar_modo(self, valor):
        CONFIG["senhas_bloqueio_modo"] = next((k for k, v in self._mestra_modos.items() if v == valor), "tempo")
        _salvar_config()
        try:  # o tempo só vale quando o bloqueio por tempo está ligado
            self._mestra_menu_tempo.configure(state="disabled" if CONFIG["senhas_bloqueio_modo"] == "sair" else "normal")
        except Exception:
            pass

    def _mestra_trocar_tempo(self, valor):
        for minutos, rotulo in self._mestra_opcoes_tempo.items():
            if rotulo == valor:
                CONFIG["senhas_bloqueio_minutos"] = minutos
        _salvar_config()
        self._senhas_ultimo_uso = time.time()

    def _mestra_assistente_criar(self):
        if not messagebox.askyesno("Criar senha mestra", "A senha mestra protege suas senhas com criptografia forte e bloqueia o Gerenciador de Senhas até você digitá-la.\n\nSe você esquecer a senha mestra, só consegue recuperar com o código gerado pelo app (ou a palavra-chave). Sem isso, as senhas se perdem.\n\nDeseja criar a senha mestra?"):
            return
        v = self._dialogo_campos("Criar senha mestra", "Crie a senha mestra (mínimo de 6 caracteres). A palavra-chave é opcional e serve como segunda forma de recuperação: escolha algo difícil de adivinhar.",
                                 [("Senha mestra", True), ("Repita a senha mestra", True), ("Palavra-chave de recuperação (opcional)", False)], "Criar")
        if not v:
            return
        senha, conf, palavra = v
        if len(senha) < 6:
            messagebox.showwarning("Atenção", "A senha mestra precisa ter pelo menos 6 caracteres.")
            return
        if senha != conf:
            messagebox.showwarning("Atenção", "As senhas não são iguais.")
            return
        palavra = palavra.strip()
        if palavra and len(palavra) < 4:
            messagebox.showwarning("Atenção", "A palavra-chave precisa ter pelo menos 4 caracteres (ou deixe em branco).")
            return
        if self.senha_atual_id:
            self.salvar_senha_atual(silencioso=True)
        try:
            codigo = _mestra_criar(senha, palavra)
            # passa as senhas já guardadas (principais e dos itens extras) para a nova criptografia
            self.senhas_data = {sid: _transformar_segredos(dados, lambda v: _proteger_senha(_revelar_senha(v))) for sid, dados in self.senhas_data.items()}
            self.salvar_dados_senhas()
        except Exception as e:
            _mestra_remover()
            self.carregar_dados_senhas()
            messagebox.showerror("Erro", f"Não foi possível criar a senha mestra:\n{e}")
            return
        self._senhas_ultimo_uso = time.time()
        if self.senha_atual_id:
            self.abrir_senha(self.senha_atual_id)
        self._mostrar_codigo_recuperacao(codigo)
        messagebox.showinfo("Pronto", "Senha mestra criada. As suas senhas já estão protegidas por ela.")

    def _mestra_alterar(self):
        v = self._dialogo_campos("Alterar senha mestra", "Digite a senha mestra atual e a nova (mínimo de 6 caracteres).", [("Senha mestra atual", True), ("Nova senha mestra", True), ("Repita a nova senha mestra", True)], "Alterar")
        if not v:
            return
        atual, nova, conf = v
        d = _mestra_ler()
        dek = _desembrulhar(atual, d["wrap_senha"]) if d else None
        if dek is None:
            messagebox.showerror("Erro", "A senha mestra atual está incorreta.")
            return
        if len(nova) < 6 or nova != conf:
            messagebox.showwarning("Atenção", "A nova senha precisa ter pelo menos 6 caracteres e as duas digitações devem ser iguais.")
            return
        _mestra_redefinir(dek, nova)
        messagebox.showinfo("Pronto", "Senha mestra alterada.")

    def _mestra_gerar_novo_codigo(self):
        if not messagebox.askyesno("Novo código", "Será gerado um novo código de recuperação e o código antigo deixará de funcionar. Continuar?"):
            return
        self._mostrar_codigo_recuperacao(_mestra_novo_codigo())

    def _mestra_alterar_palavra(self):
        v = self._dialogo_campos("Palavra-chave de recuperação", "Digite a nova palavra-chave (mínimo de 4 caracteres). Deixe em branco para remover. Escolha algo difícil de adivinhar.", [("Palavra-chave", False)], "Salvar")
        if v is None:
            return
        palavra = v[0].strip()
        if palavra and len(palavra) < 4:
            messagebox.showwarning("Atenção", "A palavra-chave precisa ter pelo menos 4 caracteres.")
            return
        _mestra_definir_palavra(palavra)
        messagebox.showinfo("Pronto", "Palavra-chave atualizada." if palavra else "Palavra-chave removida.")

    def _mestra_remover_tudo(self):
        v = self._dialogo_campos("Remover senha mestra", "Digite a senha mestra para confirmar. As senhas voltam a ser protegidas só pelo Windows (sem senha mestra).", [("Senha mestra", True)], "Remover")
        if not v:
            return
        d = _mestra_ler()
        if not d or _desembrulhar(v[0], d["wrap_senha"]) is None:
            messagebox.showerror("Erro", "Senha mestra incorreta.")
            return
        if self.senha_atual_id:
            self.salvar_senha_atual(silencioso=True)
        try:
            abertas = {sid: _transformar_segredos(dados, _revelar_senha) for sid, dados in self.senhas_data.items()}
            _mestra_remover()
            self.senhas_data = {sid: _transformar_segredos(dados, _proteger_senha) for sid, dados in abertas.items()}
            self.salvar_dados_senhas()
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível remover a senha mestra:\n{e}")
            return
        if self.senha_atual_id:
            self.abrir_senha(self.senha_atual_id)
        messagebox.showinfo("Pronto", "Senha mestra removida.")


    # ================= MÓDULO 20: FORMATAÇÃO DE OBJETO SOCIAL =================
    def setup_aba_objeto_social(self):
        aba = self.frames_conteudo[ABA_OBJETO_SOCIAL]
        ctk.CTkLabel(aba, text="FORMATAÇÃO DE OBJETO SOCIAL", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Cole a lista de CNAEs. O app deixa só os nomes das atividades, sem números, sem acentos e sem “não especificados anteriormente”, separados por “ - ”. Anexo, alíquota e outras informações são ignorados.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, wraplength=640, justify="center").pack(pady=(0, 8))
        self.txt_objeto_entrada = ctk.CTkTextbox(aba, height=190, font=_f("Montserrat", 12), fg_color=_C("#262626"), border_width=0, wrap="word")
        self.txt_objeto_entrada.pack(fill="x", padx=20)
        linha = ctk.CTkFrame(aba, fg_color="transparent")
        linha.pack(pady=8)
        ctk.CTkButton(linha, text="Formatar", width=110, height=36, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=self.formatar_objeto_social).pack(side="left", padx=4)
        for texto, cmd, largura in (("Colar", self._objeto_colar, 80), ("Copiar Resultado", self._objeto_copiar, 140), ("Limpar", self._objeto_limpar, 80)):
            ctk.CTkButton(linha, text=texto, width=largura, height=36, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=cmd).pack(side="left", padx=4)
        self.lbl_objeto_status = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE)
        self.lbl_objeto_status.pack(pady=(0, 4))
        self.txt_objeto_saida = ctk.CTkTextbox(aba, font=_f("Montserrat", 12), fg_color=_C("#262626"), border_width=0, wrap="word")
        self.txt_objeto_saida.pack(fill="both", expand=True, padx=20, pady=(0, 15))

    @staticmethod
    def _formatar_objeto_social(texto):
        # Devolve (texto formatado, quantidade de atividades).
        codigo = re.compile(r"^\W*(?:\d{4}\s*-?\s*\d\s*/?\s*\d{2}|\d{7})\s*(?:[|:;\-–—]\s*)?(.*)$")
        linhas = [l.strip() for l in texto.replace("\r", "\n").split("\n")]
        nomes = [m.group(1) for m in (codigo.match(l) for l in linhas) if m]  # Anexo, alíquota etc. não têm código: ficam de fora
        if not nomes:  # sem códigos: cada linha é um nome (ignorando linhas de informação adicional)
            extras = re.compile(r"^\W*(anexo|al[ií]quota|fator\s*r|simples|tributa|observa|obs\b|total|cnae|c[oó]digo|descri)", re.IGNORECASE)
            nomes = [l for l in linhas if l and not extras.match(l)]
        saida = []
        for bruto in nomes:
            nome = bruto.split("|")[0]                                   # o que vem depois de outro "|" é informação extra
            nome = re.sub(r"\(?\s*dispensad[ao]\s*\*?\s*\)?", " ", nome, flags=re.IGNORECASE)
            nome = re.sub(r"\bn[aã]o\s+especificad[oa]s?\s+anteriormente\b", " ", nome, flags=re.IGNORECASE)
            nome = unicodedata.normalize("NFD", nome)
            nome = "".join(c for c in nome if unicodedata.category(c) != "Mn")   # tira os acentos
            nome = re.sub(r"[\d*•·●▪■►➤]+", " ", nome)                           # tira números e marcadores
            nome = re.sub(r"\s+", " ", nome).strip(" -–—:;,.|")
            if nome:
                saida.append(nome)
        return " - ".join(saida), len(saida)

    def formatar_objeto_social(self):
        texto = self.txt_objeto_entrada.get("1.0", "end")
        if not texto.strip():
            self.lbl_objeto_status.configure(text="Cole a lista de CNAEs acima.", text_color=COLOR_DANGER)
            return
        resultado, qtd = self._formatar_objeto_social(texto)
        self.txt_objeto_saida.delete("1.0", "end")
        self.txt_objeto_saida.insert("1.0", resultado)
        if qtd:
            self.lbl_objeto_status.configure(text=f"✔ {qtd} atividade(s) formatada(s).", text_color=_C("#00FF66"))
        else:
            self.lbl_objeto_status.configure(text="Não encontrei nenhuma atividade no texto.", text_color=COLOR_DANGER)

    def _objeto_colar(self):
        try:
            texto = self.clipboard_get()
        except Exception:
            return
        self.txt_objeto_entrada.delete("1.0", "end")
        self.txt_objeto_entrada.insert("1.0", texto)
        self.formatar_objeto_social()

    def _objeto_copiar(self):
        texto = self.txt_objeto_saida.get("1.0", "end").strip()
        if texto:
            self._copiar_para_area(texto)
            self.lbl_objeto_status.configure(text="✔ Resultado copiado.", text_color=_C("#00FF66"))

    def _objeto_limpar(self):
        self.txt_objeto_entrada.delete("1.0", "end")
        self.txt_objeto_saida.delete("1.0", "end")
        self.lbl_objeto_status.configure(text="")

    # ================= MÓDULO 19: ALARMES =================
    def setup_aba_alarmes(self):
        aba = self.frames_conteudo[ABA_ALARMES]
        self._alarmes_sync_rodando = False
        self._alarmes_sync_pendente = False
        ctk.CTkLabel(aba, text="ALARMES", font=_f("Montserrat", 16, "bold"), text_color=COLOR_VITA_BLUE).pack(pady=(15, 4))
        ctk.CTkLabel(aba, text="Os alarmes ficam agendados no Windows e tocam mesmo com o app fechado. O computador precisa estar ligado.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE, wraplength=560, justify="center").pack(pady=(0, 4))
        ctk.CTkLabel(aba, text="⚠ Use os sons do Windows ou os seus próprios (WAV, MP3, WMA ou M4A). Para o alarme acordar o PC do modo suspenso, o Windows precisa permitir \"temporizadores de despertar\".", font=_f("Montserrat", 11, "bold"), text_color=_C("#FFB300"), wraplength=560, justify="center").pack(pady=(0, 8))
        ctk.CTkButton(aba, text="+ Novo Alarme", width=170, height=38, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=lambda: self._alarme_editor(None)).pack()
        self.lbl_alarmes_status = ctk.CTkLabel(aba, text="", font=_f("Montserrat", 11, "italic"), text_color=COLOR_SUBTITLE, wraplength=560)
        self.lbl_alarmes_status.pack(pady=(6, 4))
        self.scroll_alarmes = ctk.CTkScrollableFrame(aba, fg_color=_C("#262626"), corner_radius=12)
        self.scroll_alarmes.pack(fill="both", expand=True, padx=20, pady=(0, 15))
        self._alarmes_listar()

    def _alarmes_listar(self):
        self._alarmes_dados = _alarmes_carregar()
        for w in self.scroll_alarmes.winfo_children():
            w.destroy()
        alarmes = sorted(self._alarmes_dados["alarmes"], key=lambda a: a["hora"])
        if not alarmes:
            ctk.CTkLabel(self.scroll_alarmes, text="Nenhum alarme criado ainda.", font=_f("Montserrat", 12), text_color=COLOR_SUBTITLE).pack(pady=30)
            return
        for a in alarmes:
            card = ctk.CTkFrame(self.scroll_alarmes, fg_color=_C("#1A1A1A"), corner_radius=12)
            card.pack(fill="x", padx=6, pady=5)
            esq = ctk.CTkFrame(card, fg_color="transparent")
            esq.pack(side="left", padx=14, pady=10)
            ctk.CTkLabel(esq, text=a["hora"], font=_f("Montserrat", 26, "bold"), text_color=COLOR_ACCENT if a["ativo"] else COLOR_SUBTITLE).pack(anchor="w")
            ctk.CTkLabel(esq, text=f"{a['nome']}  •  {_resumo_dias(a['dias'])}", font=_f("Montserrat", 11), text_color=COLOR_SUBTITLE).pack(anchor="w")
            ctk.CTkLabel(esq, text="🔔 " + _nome_som_alarme(a), font=_f("Montserrat", 10), text_color=COLOR_SUBTITLE).pack(anchor="w")
            dir_ = ctk.CTkFrame(card, fg_color="transparent")
            dir_.pack(side="right", padx=10)
            sw = ctk.CTkSwitch(dir_, text="", width=46)
            sw.configure(command=lambda i=a["id"], s=sw: self._alarme_alternar(i, bool(s.get())))
            if a["ativo"]:
                sw.select()
            sw.pack(side="left", padx=(0, 10))
            ctk.CTkButton(dir_, text="Editar", width=70, height=32, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=lambda x=a: self._alarme_editor(x)).pack(side="left", padx=3)
            ctk.CTkButton(dir_, text="Excluir", width=70, height=32, fg_color=COLOR_DANGER, hover_color=_C("#AA0000"), text_color="white", font=_f("Montserrat", 11, "bold"), command=lambda i=a["id"]: self._alarme_excluir(i)).pack(side="left", padx=3)

    def _alarmes_salvar_e_sincronizar(self):
        try:
            _alarmes_gravar(self._alarmes_dados)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível salvar os alarmes:\n{e}")
            return
        self._alarmes_listar()
        self._alarmes_sincronizar()

    def _alarmes_sincronizar(self):
        # Pede ao Windows para recriar as tarefas dos alarmes (uma de cada vez, sem travar a tela).
        if self._alarmes_sync_rodando:
            self._alarmes_sync_pendente = True
            return
        self._alarmes_sync_rodando = True
        self.lbl_alarmes_status.configure(text="Agendando no Windows...", text_color=COLOR_SUBTITLE)
        alarmes = list(self._alarmes_dados["alarmes"])

        def terminou(tipo, valor):
            self._alarmes_sync_rodando = False
            if tipo == "erro":
                self.lbl_alarmes_status.configure(text=f"Não foi possível agendar no Windows: {valor}", text_color=COLOR_DANGER)
            else:
                self.lbl_alarmes_status.configure(text=f"✔ {valor} alarme(s) ativo(s) agendado(s) no Windows." if valor else "Nenhum alarme ativo agendado.", text_color=_C("#00FF66"))
            if self._alarmes_sync_pendente:
                self._alarmes_sync_pendente = False
                self._alarmes_sincronizar()

        self._executar_async(lambda: _sincronizar_alarmes(alarmes), terminou)

    def _alarmes_reparar(self):
        # Depois de uma atualização o app pode ter mudado de pasta: refaz as tarefas se o caminho registrado for outro.
        try:
            dados = _alarmes_carregar()
            if any(a["ativo"] for a in dados["alarmes"]) and dados["exe"] != "|".join(_comando_tarefa()):
                _alarmes_gravar(dados)
                import threading
                threading.Thread(target=lambda: _sincronizar_alarmes(dados["alarmes"]), daemon=True).start()
        except Exception:
            pass

    def _alarme_alternar(self, alarme_id, ativo):
        for a in self._alarmes_dados["alarmes"]:
            if a["id"] == alarme_id:
                a["ativo"] = ativo
        self._alarmes_salvar_e_sincronizar()

    def _alarme_excluir(self, alarme_id):
        if not messagebox.askyesno("Excluir alarme", "Excluir este alarme?"):
            return
        for a in self._alarmes_dados["alarmes"]:
            if a["id"] == alarme_id and a.get("som_tipo") == "proprio" and a.get("som_arquivo", "").startswith(PASTA_SONS_PROPRIOS):
                try:
                    os.remove(a["som_arquivo"])  # apaga a cópia do som próprio
                except OSError:
                    pass
        self._alarmes_dados["alarmes"] = [a for a in self._alarmes_dados["alarmes"] if a["id"] != alarme_id]
        self._alarmes_salvar_e_sincronizar()

    def _alarme_editor(self, alarme):
        a = dict(alarme) if alarme else {"id": uuid.uuid4().hex[:8], "nome": "Alarme", "hora": "07:00", "dias": [0, 1, 2, 3, 4], "som": _som_padrao(), "ativo": True, "som_tipo": "windows", "som_arquivo": ""}
        jan = ctk.CTkToplevel(self)
        jan.title("Editar alarme" if alarme else "Novo alarme")
        jan.resizable(False, False)
        jan.transient(self)
        ctk.CTkLabel(jan, text="Nome", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=24, pady=(18, 2))
        e_nome = ctk.CTkEntry(jan, width=400, height=36, font=_f("Montserrat", 13))
        e_nome.insert(0, a["nome"])
        e_nome.pack(padx=24)
        ctk.CTkLabel(jan, text="Horário", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=24, pady=(12, 2))
        linha_h = ctk.CTkFrame(jan, fg_color="transparent")
        linha_h.pack(anchor="w", padx=24)
        e_h = ctk.CTkEntry(linha_h, width=70, height=44, justify="center", font=_f("Montserrat", 22, "bold"))
        e_h.insert(0, a["hora"][:2])
        e_h.pack(side="left")
        ctk.CTkLabel(linha_h, text=":", font=_f("Montserrat", 22, "bold")).pack(side="left", padx=4)
        e_m = ctk.CTkEntry(linha_h, width=70, height=44, justify="center", font=_f("Montserrat", 22, "bold"))
        e_m.insert(0, a["hora"][3:])
        e_m.pack(side="left")
        ctk.CTkLabel(jan, text="Repetir nos dias (sem nenhum dia marcado, toca uma vez só)", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=24, pady=(12, 2))
        linha_d = ctk.CTkFrame(jan, fg_color="transparent")
        linha_d.pack(anchor="w", padx=24)
        vars_dias = []
        for i, nome in enumerate(_DIAS_CURTOS):
            v = tk.BooleanVar(value=i in a["dias"])
            ctk.CTkCheckBox(linha_d, text=nome, variable=v, width=52, checkbox_width=18, checkbox_height=18, font=_f("Montserrat", 11)).pack(side="left", padx=(0, 6))
            vars_dias.append(v)
        ctk.CTkLabel(jan, text="Som", font=_f("Montserrat", 11, "bold"), text_color=COLOR_SUBTITLE, anchor="w").pack(fill="x", padx=24, pady=(12, 2))
        modo = ctk.CTkSegmentedButton(jan, values=["Sons do Windows", "Sons próprios"], width=400, font=_f("Montserrat", 12, "bold"))
        modo.set("Sons próprios" if a.get("som_tipo") == "proprio" else "Sons do Windows")
        modo.pack(padx=24)
        area = ctk.CTkFrame(jan, fg_color="transparent")
        area.pack(fill="x", padx=24, pady=(8, 0))

        # --- lado "Sons do Windows" ---
        quadro_win = ctk.CTkFrame(area, fg_color="transparent")
        sons = _sons_windows()
        nomes = [os.path.splitext(s)[0] for s in sons] or ["Bipe do Windows"]
        atual = os.path.splitext(a.get("som") or "")[0]
        opcao = ctk.CTkOptionMenu(quadro_win, values=nomes, width=400, height=34, font=_f("Montserrat", 12), dynamic_resizing=False)
        opcao.set(atual if atual in nomes else nomes[0])
        opcao.pack()

        # --- lado "Sons próprios" ---
        quadro_prop = ctk.CTkFrame(area, fg_color="transparent")
        escolhido = {"arquivo": a.get("som_arquivo") or ""}
        lbl_arquivo = ctk.CTkLabel(quadro_prop, text="", font=_f("Montserrat", 11), text_color=COLOR_ACCENT, wraplength=400, justify="left", anchor="w")

        def atualizar_rotulo():
            lbl_arquivo.configure(text=os.path.basename(escolhido["arquivo"]) if escolhido["arquivo"] else "Nenhum arquivo escolhido. Formatos: WAV, MP3, WMA ou M4A.")

        def escolher_arquivo():
            caminho = filedialog.askopenfilename(parent=jan, title="Escolha o som do alarme", filetypes=[("Arquivos de som", " ".join("*" + e for e in EXT_SONS_PROPRIOS)), ("Todos os arquivos", "*.*")])
            if caminho:
                if os.path.splitext(caminho)[1].lower() not in EXT_SONS_PROPRIOS:
                    messagebox.showwarning("Atenção", "Formato não suportado. Use WAV, MP3, WMA ou M4A.", parent=jan)
                    return
                escolhido["arquivo"] = caminho
                atualizar_rotulo()

        ctk.CTkButton(quadro_prop, text="Escolher arquivo de som...", width=400, height=34, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=escolher_arquivo).pack()
        lbl_arquivo.pack(fill="x", pady=(6, 0))
        atualizar_rotulo()

        def trocar_modo(valor=None):
            quadro_prop.pack_forget()
            quadro_win.pack_forget()
            (quadro_prop if modo.get() == "Sons próprios" else quadro_win).pack(fill="x")

        modo.configure(command=trocar_modo)
        trocar_modo()

        def arquivo_som():
            nome = opcao.get()
            return nome + ".wav" if sons and nome + ".wav" in sons else ""

        def som_atual():
            proprio = modo.get() == "Sons próprios"
            return {"som": arquivo_som(), "som_tipo": "proprio" if proprio else "windows", "som_arquivo": escolhido["arquivo"] if proprio else ""}

        def testar():
            s = som_atual()
            if s["som_tipo"] == "proprio" and not _alarme_tem_som_proprio(s):
                messagebox.showwarning("Atenção", "Escolha um arquivo de som primeiro.", parent=jan)
                return
            if s["som_tipo"] == "proprio" and not _tocar_arquivo_proprio(s["som_arquivo"]):
                messagebox.showerror("Erro", "O Windows não conseguiu tocar esse arquivo. Tente outro formato (WAV ou MP3).", parent=jan)
                return
            if s["som_tipo"] == "windows":
                _tocar_som(s["som"])

        linha_s = ctk.CTkFrame(jan, fg_color="transparent")
        linha_s.pack(anchor="w", padx=24, pady=(6, 0))
        ctk.CTkButton(linha_s, text="▶ Testar", width=100, height=30, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=testar).pack(side="left", padx=(0, 6))
        ctk.CTkButton(linha_s, text="■ Parar", width=100, height=30, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=_parar_som).pack(side="left")

        def fechar():
            _parar_som()
            jan.destroy()

        def salvar():
            hh, mm = e_h.get().strip(), e_m.get().strip()
            if not (hh.isdigit() and mm.isdigit() and 0 <= int(hh) <= 23 and 0 <= int(mm) <= 59):
                messagebox.showwarning("Atenção", "Informe um horário válido (hora de 0 a 23 e minuto de 0 a 59).", parent=jan)
                return
            a["nome"] = e_nome.get().strip() or "Alarme"
            a["hora"] = f"{int(hh):02d}:{int(mm):02d}"
            a["dias"] = [i for i, v in enumerate(vars_dias) if v.get()]
            s = som_atual()
            if s["som_tipo"] == "proprio":
                if not escolhido["arquivo"] or not os.path.exists(escolhido["arquivo"]):
                    messagebox.showwarning("Atenção", "Escolha o arquivo de som do alarme.", parent=jan)
                    return
                try:  # guarda uma cópia: o alarme continua tocando mesmo se o arquivo original for movido ou apagado
                    os.makedirs(PASTA_SONS_PROPRIOS, exist_ok=True)
                    destino = os.path.join(PASTA_SONS_PROPRIOS, a["id"] + os.path.splitext(escolhido["arquivo"])[1].lower())
                    if os.path.abspath(escolhido["arquivo"]) != os.path.abspath(destino):
                        _parar_som()
                        shutil.copy2(escolhido["arquivo"], destino)
                    s["som_arquivo"] = destino
                except Exception as e:
                    messagebox.showerror("Erro", f"Não foi possível guardar o som:\n{e}", parent=jan)
                    return
            a.update(s)
            a["ativo"] = True
            lista = self._alarmes_dados["alarmes"]
            for i, item in enumerate(lista):
                if item["id"] == a["id"]:
                    lista[i] = a
                    break
            else:
                lista.append(a)
            fechar()
            self._alarmes_salvar_e_sincronizar()

        botoes = ctk.CTkFrame(jan, fg_color="transparent")
        botoes.pack(pady=18)
        ctk.CTkButton(botoes, text="Salvar", width=140, height=38, fg_color=COLOR_VITA_BLUE, font=_f("Montserrat", 12, "bold"), command=salvar).pack(side="left", padx=6)
        ctk.CTkButton(botoes, text="Cancelar", width=110, height=38, fg_color=_C("#444444"), hover_color=_C("#555555"), text_color="white", font=_f("Montserrat", 12, "bold"), command=fechar).pack(side="left", padx=6)
        jan.protocol("WM_DELETE_WINDOW", fechar)
        jan.after(200, lambda: (jan.lift(), jan.grab_set(), e_nome.focus_set()))


    # ================= OVERLAYS E FUNÇÕES GERAIS =================
    def mostrar_overlay_sobre(self):
        if self.overlay_frame is not None: return
        self.overlay_frame = ctk.CTkFrame(self, fg_color=COLOR_OVERLAY_GRAY, corner_radius=0)
        self.overlay_frame.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)
        
        card_popup = ctk.CTkFrame(self.overlay_frame, fg_color=COLOR_CARD, corner_radius=15, border_width=4, border_color=COLOR_VITA_BLUE, width=440, height=220)
        card_popup.place(relx=0.5, rely=0.5, anchor="center")
        card_popup.pack_propagate(False)
        
        content_frame = ctk.CTkFrame(card_popup, fg_color="transparent")
        content_frame.place(relx=0.5, rely=0.5, anchor="center")
        
        lbl_info = ctk.CTkLabel(content_frame, text="Para pedido de adição de funções, clique no e-mail para copiar:", font=_f("Montserrat", 12, "bold"), text_color=COLOR_ACCENT, wraplength=380, justify="center")
        lbl_info.pack(pady=(0, 10))
        
        lbl_email = ctk.CTkLabel(content_frame, text="fabio.sousa@vitacontabil.com.br", font=_f("Montserrat", 13, "bold", "underline"), text_color=COLOR_VITA_BLUE, cursor="hand2")
        lbl_email.pack(pady=(0, 5))
        
        lbl_status = ctk.CTkLabel(content_frame, text="", font=_f("Montserrat", 11, "bold", "italic"), text_color=_C("#00FF66"))
        lbl_status.pack(pady=(0, 15))
        
        def copiar_para_clipboard(event):
            self.clipboard_clear()
            self.clipboard_append("fabio.sousa@vitacontabil.com.br")
            self.update()
            lbl_status.configure(text="E-mail copiado para a área de transferência!")
            self.after(2500, lambda: lbl_status.configure(text="") if self.overlay_frame else None)
            
        lbl_email.bind("<Button-1>", copiar_para_clipboard)
        
        btn_fechar = ctk.CTkButton(content_frame, text="Fechar", width=100, height=35, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 11, "bold"), command=self.fechar_overlays)
        btn_fechar.pack()

    def mostrar_overlay_sobre_limpeza(self):
        if self.overlay_frame is not None: return
        self.overlay_frame = ctk.CTkFrame(self, fg_color=COLOR_OVERLAY_GRAY, corner_radius=0)
        self.overlay_frame.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)
        
        card_popup = ctk.CTkFrame(self.overlay_frame, fg_color=COLOR_CARD, corner_radius=15, border_width=4, border_color=COLOR_DANGER, width=600, height=480)
        card_popup.place(relx=0.5, rely=0.5, anchor="center")
        card_popup.pack_propagate(False)

        content_frame = ctk.CTkFrame(card_popup, fg_color="transparent")
        content_frame.place(relx=0.5, rely=0.5, anchor="center")

        titulo_frame_1 = ctk.CTkFrame(content_frame, fg_color="transparent")
        titulo_frame_1.pack(pady=(0, 5))
        ctk.CTkLabel(titulo_frame_1, text="O que irá acontecer?", font=_f("Fraunces 9pt Black Italic", 22), text_color=COLOR_ACCENT).pack()

        texto_oque = "• As pastas de arquivos temporários (temp e %temp%) serão esvaziadas;\n• A área de transferência (histórico de copiar e colar) será limpa."
        ctk.CTkLabel(content_frame, text=texto_oque, font=_f("Montserrat", 13), text_color=COLOR_ACCENT, justify="center").pack(pady=(0, 25))

        titulo_frame_2 = ctk.CTkFrame(content_frame, fg_color="transparent")
        titulo_frame_2.pack(pady=(0, 5))
        ctk.CTkLabel(titulo_frame_2, text="Por que será feito isso?", font=_f("Fraunces 9pt Black Italic", 22), text_color=COLOR_ACCENT).pack()

        texto_porque = (
            "Esta ação é realizada porque o acúmulo de lixo digital deixa o sistema\n"
            "lento com o tempo. Ao limpar os arquivos temporários, liberamos espaço\n"
            "em disco e garantimos que o computador inicie mais rápido no próximo uso.\n\n"
            "Além disso, limpamos a área de transferência por que é uma boa prática\n"
            "de segurança, evitando que dados sensíveis copiados fiquem expostos\n"
            "na memória."
        )
        
        ctk.CTkLabel(content_frame, text=texto_porque, font=_f("Montserrat", 13), text_color=COLOR_ACCENT, justify="center").pack(pady=(0, 30))
        ctk.CTkButton(content_frame, text="Entendi!", width=110, height=40, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self.fechar_overlays).pack()

    def _overlay_rico(self, cor_borda, partes, largura=600):
        # Janela de informações do app: borda colorida, texto centralizado e tamanho ajustado ao conteúdo.
        if self.overlay_frame is not None: return
        self.overlay_frame = ctk.CTkFrame(self, fg_color=COLOR_OVERLAY_GRAY, corner_radius=0)
        self.overlay_frame.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)
        card = ctk.CTkFrame(self.overlay_frame, fg_color=COLOR_CARD, corner_radius=15, border_width=4, border_color=cor_borda)
        card.place(relx=0.5, rely=0.5, anchor="center")
        texto = ctk.CTkTextbox(card, width=largura - 52, height=120, fg_color="transparent", text_color=COLOR_ACCENT, font=_f("Montserrat", 13), border_width=0, wrap="word", activate_scrollbars=False)
        texto.pack(padx=26, pady=(26, 6))
        interno = texto._textbox
        interno.tag_config("centro", justify="center")
        interno.tag_config("negrito", font=texto._apply_font_scaling(("Montserrat", max(7, round(13 * ESCALA_FONTE)), "bold")), justify="center")
        interno.tag_config("titulo", font=texto._apply_font_scaling(("Fraunces 9pt Black Italic", max(7, round(22 * ESCALA_FONTE)))), justify="center")
        interno.tag_config("icone", font=texto._apply_font_scaling((FONTE_ICONES, max(7, round(13 * ESCALA_FONTE)))), justify="center")
        for trecho, tag in partes:
            texto.insert("end", trecho, tag)
        texto.configure(state="disabled")
        texto.bind("<MouseWheel>", lambda e: "break")  # sem rolagem: a janela se ajusta ao texto
        try:
            # Deixa a caixa bem alta por um instante, para o texto aparecer inteiro, mede onde o texto termina e encolhe até esse ponto.
            texto.configure(height=1500)
            self.update()
            info = interno.dlineinfo(interno.index("end-1c"))
            if info is None:
                raise ValueError("sem medida")
            limite = max(260, self.winfo_height() - 180)
            texto.configure(height=min(info[1] + info[3] + 28, limite))
        except Exception:
            texto.configure(height=min(520, max(260, self.winfo_height() - 180)))
        ctk.CTkButton(card, text="Entendi!", width=110, height=40, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self.fechar_overlays).pack(pady=(6, 24))

    def mostrar_overlay_saiba_mais_cnpj(self):
        partes = [("De onde vêm os dados?\n", "titulo"),
                  ("Da base pública de CNPJ que a Receita Federal divulga nos seus dados abertos, atualizada todo mês. Por isso uma mudança muito recente, como uma alteração de endereço, pode levar algumas semanas para aparecer.\n\n", "centro"),
                  ("O que significa cada situação cadastral?\n", "titulo")]
        for nome, descricao in (("Ativa:", "a empresa está regular no cadastro."),
                                ("Suspensa:", "o CNPJ está temporariamente impedido, geralmente por inconsistência cadastral."),
                                ("Inapta:", "a empresa deixou de entregar declarações obrigatórias."),
                                ("Baixada:", "a empresa foi encerrada."),
                                ("Nula:", "o CNPJ foi anulado, por exemplo por ter sido aberto de forma irregular.")):
            partes += [("• ", "centro"), (nome, "negrito"), (f" {descricao}\n", "centro")]
        self._overlay_rico(_C("#44E07C"), partes)

    def mostrar_overlay_ajuda_botoes_notas(self):
        partes = [("O que cada botão faz?\n", "titulo")]
        itens = (("B", "negrito", "Negrito: deixa o texto selecionado em negrito. Clique de novo para tirar."),
                 ("I", "negrito", "Itálico: deixa o texto selecionado em itálico. Clique de novo para tirar."),
                 ("S", "negrito", "Sublinhado: sublinha o texto selecionado. Clique de novo para tirar."),
                 ("•", "negrito", "Lista com marcadores: coloca um • no começo das linhas selecionadas (ou da linha onde está o cursor)."),
                 ("1.", "negrito", "Lista numerada: numera as linhas selecionadas, continuando do último número que já existir na anotação. Linhas vazias não recebem número."),
                 ("✂", "negrito", "Quebrar a sequência: a linha atual vira \"1.\" e a numeração recomeça dali. Serve para começar outra lista na mesma anotação."),
                 (CHECKBOX_MARCADO, "icone", "Lista de tarefas: coloca uma caixinha de marcar no começo das linhas."),
                 (ICONE_IMPRIMIR, "icone", "Imprimir: abre a anotação no navegador, com todas as formatações, já na janela de impressão."))
        for simbolo, tag, descricao in itens:
            partes += [(simbolo, tag), (f" = {descricao}\n", "centro")]
        self._overlay_rico(_C("#A15CFF"), partes)

    def mostrar_overlay_local_salvamento(self):
        if self.overlay_frame is not None: return
        self.overlay_frame = ctk.CTkFrame(self, fg_color=COLOR_OVERLAY_GRAY, corner_radius=0)
        self.overlay_frame.place(relx=0, rely=0, relwidth=1.0, relheight=1.0)
        
        card_popup = ctk.CTkFrame(self.overlay_frame, fg_color=COLOR_CARD, corner_radius=15, border_width=4, border_color=_C("#FFFFFF"), width=500, height=280)
        card_popup.place(relx=0.5, rely=0.5, anchor="center")
        card_popup.pack_propagate(False)

        content_frame = ctk.CTkFrame(card_popup, fg_color="transparent")
        content_frame.place(relx=0.5, rely=0.5, anchor="center")

        lbl_titulo = ctk.CTkLabel(content_frame, text="Local de Salvamento", font=_f("Fraunces 9pt Black Italic", 22), text_color=COLOR_ACCENT)
        lbl_titulo.pack(pady=(0, 15))

        lbl_desc = ctk.CTkLabel(content_frame, text="Suas anotações estão sendo salvas com segurança no seguinte local do seu computador:", font=_f("Montserrat", 13), text_color=COLOR_ACCENT, wraplength=400, justify="center")
        lbl_desc.pack(pady=(0, 15))

        lbl_path = ctk.CTkLabel(content_frame, text=ARQUIVO_NOTAS, font=_f("Montserrat", 12, "bold", "underline"), text_color=COLOR_VITA_BLUE, wraplength=450, justify="center", cursor="hand2")
        lbl_path.pack(pady=(0, 25))
        
        lbl_path.bind("<Enter>", lambda e: lbl_path.configure(text_color=_C("#FFFFFF")))
        lbl_path.bind("<Leave>", lambda e: lbl_path.configure(text_color=COLOR_VITA_BLUE))
        
        def abrir_pasta_salvamento(event):
            try: os.startfile(PASTA_APPDATA)
            except Exception: pass
                
        lbl_path.bind("<Button-1>", abrir_pasta_salvamento)

        btn_fechar = ctk.CTkButton(content_frame, text="Fechar", width=100, height=35, fg_color=_C("#262626"), hover_color=COLOR_HOVER, text_color=COLOR_ACCENT, font=_f("Montserrat", 12, "bold"), command=self.fechar_overlays)
        btn_fechar.pack()

    def fechar_overlays(self):
        if self.overlay_frame:
            self.overlay_frame.destroy()
            self.overlay_frame = None

# --- EXECUÇÃO DO APLICATIVO ---
if __name__ == "__main__":
    if "--alarme" in sys.argv:  # o Windows abre o app assim quando um alarme dispara
        try:
            _alarme_id = sys.argv[sys.argv.index("--alarme") + 1]
        except IndexError:
            _alarme_id = ""
        AlarmeDisparo(_alarme_id).mainloop()
    else:
        app = App()
        app.mainloop()