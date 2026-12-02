# -*- coding: utf-8 -*-
"""
Conversor de Processos para Markdown
Criado por Adriano Higino Freire — uso livre e gratuito (Licença MIT).

Converte os arquivos de uma pasta de processo (PDF, inclusive escaneado, DOCX,
DOC, RTF, ODT, PPTX, HTML, planilhas e imagens) em arquivos .md somente com
texto. O texto de toda imagem relevante (páginas escaneadas, imagens dentro de
PDFs e documentos do Word, arquivos de imagem) é extraído por OCR; a imagem em
si nunca vai para o .md.
"""

import os
import sys

# Aberto sem janela de terminal (pythonw), não existe saída padrão; algumas
# bibliotecas escrevem nela (barras de download) e falhariam. Redireciona para um log.
if sys.stdout is None or sys.stderr is None:
    try:
        _saida = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "registro_execucao.log"),
                      "a", encoding="utf-8", buffering=1)
    except Exception:
        _saida = open(os.devnull, "w")
    sys.stdout = sys.stdout or _saida
    sys.stderr = sys.stderr or _saida

# No Windows, impede que o OCR (Tesseract) abra janelas pretas de terminal.
if os.name == "nt":
    import subprocess as _sp

    _PopenOriginal = _sp.Popen

    class _PopenSemJanela(_PopenOriginal):
        def __init__(self, *args, **kwargs):
            kwargs.setdefault("creationflags", 0x08000000)  # CREATE_NO_WINDOW
            super().__init__(*args, **kwargs)

    _sp.Popen = _PopenSemJanela

import contextlib
import queue
import re
import shutil
import subprocess
import tempfile
import threading
import time
import traceback
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

APP_NOME = "Conversor de Processos para Markdown"
VERSAO = "1.4"
CRIADOR = "Adriano Higino Freire"
LICENCA = "Uso livre e gratuito (Licença MIT)"

BASE = Path(__file__).resolve().parent
TESSDATA_APP = BASE / "tessdata"
PAGINAS_POR_LOTE = 10
OCR_DPI = 300

# Página tratada como imagem: imagens cobrem >= 50% dela e há pouco texto embutido,
# ou quase nenhum texto embutido (ex.: texto convertido em desenho).
COBERTURA_PAGINA_IMAGEM = 0.5
TEXTO_MAX_PAGINA_IMAGEM = 300
TEXTO_MIN_PAGINA = 30

# Imagens pequenas (brasões, logotipos, ícones) são ignoradas.
IMG_PDF_FRACAO_MIN = 0.02     # fração da área da página
IMG_PDF_LADO_MIN = 40         # pontos (1/72 pol.)
IMG_PIXELS_MIN = 60_000       # largura x altura, para imagens de documentos do Word
IMG_LADO_PIXELS_MIN = 60

MARCA_IMAGEM = "§§IMAGEM§§"

EXT_PDF = {".pdf"}
EXT_DOCLING = {".docx", ".pptx", ".html", ".htm", ".xhtml"}
EXT_WORD_ANTIGO = {".doc", ".rtf", ".odt", ".wpd", ".docm", ".dot", ".dotx"}
EXT_PLANILHA = {".xlsx", ".xlsm", ".xls", ".ods", ".csv"}
EXT_IMAGEM = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp", ".gif"}
IGNORAR = {"thumbs.db", "desktop.ini", ".ds_store"}

# ===========================================================================
# Utilidades
# ===========================================================================
def nome_seguro(nome: str, limite: int = 150) -> str:
    nome = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", nome).strip().rstrip(".")
    return nome[:limite].rstrip() or "arquivo"


RE_NUMERO = re.compile(r"^\s*\[(\d+(?:\.\d+)*)\]\s*(.*)$")


def separar_numero(nome: str):
    """'[7] RG' -> ('7', 'RG'); 'RG' -> (None, 'RG')."""
    m = RE_NUMERO.match(nome)
    if m and m.group(2).strip():
        return m.group(1), m.group(2).strip()
    return None, nome.strip()


def chave_natural(texto: str):
    """Ordem natural: [2] antes de [10]."""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", texto)]


def nome_membro_zip(info) -> str:
    """Nome do arquivo dentro do .zip, com acentos corretos mesmo em .zip feitos no Windows."""
    if info.flag_bits & 0x800:
        return info.filename
    try:
        bruto = info.filename.encode("cp437")
    except UnicodeEncodeError:
        return info.filename
    for cod in ("utf-8", "cp850", "cp1252"):
        try:
            return bruto.decode(cod)
        except UnicodeDecodeError:
            continue
    return info.filename


def limpar_markdown(md: str) -> str:
    """Remove qualquer vestígio de imagem e espaços em excesso."""
    md = md.replace(MARCA_IMAGEM, "")
    md = re.sub(r"!\[[^\]]*\]\(data:[^)]*\)", "", md)
    md = re.sub(r"!\[[^\]]*\]\([^)]*\)", "", md)
    md = re.sub(r"<!--\s*image\s*-->", "", md, flags=re.I)
    md = re.sub(r"data:image/[a-z+]+;base64,[A-Za-z0-9+/=\s]+", "", md)
    md = re.sub(r"[ \t]+\n", "\n", md)
    md = re.sub(r"\n{3,}", "\n\n", md)
    return md.strip()


def inserir_textos_imagens(md: str, textos) -> str:
    """Troca cada marcador de imagem pelo texto lido nela (ou por nada)."""
    partes = md.split(MARCA_IMAGEM)
    saida = [partes[0]]
    for i, resto in enumerate(partes[1:]):
        t = textos[i] if i < len(textos) else ""
        if t:
            saida.append(f"\n\n[Texto extraído de imagem]\n{t}\n[Fim do texto da imagem]\n\n")
        saida.append(resto)
    return "".join(saida)


def localizar_tesseract():
    candidatos = [
        shutil.which("tesseract"),
        os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "Tesseract-OCR", "tesseract.exe"),
        os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), "Tesseract-OCR", "tesseract.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Tesseract-OCR", "tesseract.exe"),
    ]
    for c in candidatos:
        if c and os.path.isfile(c):
            return c
    return None


def localizar_libreoffice():
    candidatos = [
        shutil.which("soffice"),
        os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "LibreOffice", "program", "soffice.exe"),
        os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), "LibreOffice", "program", "soffice.exe"),
    ]
    for c in candidatos:
        if c and os.path.isfile(c):
            return c
    return None


def abrir_pasta(caminho: Path):
    try:
        if os.name == "nt":
            os.startfile(str(caminho))
        else:
            subprocess.Popen(["xdg-open", str(caminho)])
    except Exception:
        pass


def trava_pdfium():
    """O PDFium não aceita uso simultâneo; usa a mesma trava do Docling."""
    try:
        from docling.utils.locks import pypdfium2_lock
        return pypdfium2_lock
    except Exception:
        return contextlib.nullcontext()


class Cancelado(Exception):
    pass


class ErroOCR(Exception):
    pass


# ===========================================================================
# OCR (Tesseract, português)
# ===========================================================================
class MotorOCR:
    def __init__(self):
        self.cmd = localizar_tesseract()
        self.tessdata = str(TESSDATA_APP) if (TESSDATA_APP / "por.traineddata").exists() else None
        self.tmp = Path(tempfile.mkdtemp(prefix="conversor_ocr_"))

    @property
    def disponivel(self):
        return bool(self.cmd)

    def fechar(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def ler(self, imagem) -> str:
        """Texto da imagem (PIL). Devolve '' quando não há texto legível."""
        if not self.cmd or imagem is None:
            return ""
        from PIL import Image

        img = imagem
        if img.mode not in ("L", "RGB"):  # transparência vira fundo branco
            fundo = img.convert("RGBA")
            branco = Image.new("RGBA", fundo.size, (255, 255, 255, 255))
            branco.alpha_composite(fundo)
            img = branco
        img = img.convert("L")
        if max(img.size) < 1500:  # imagem de baixa resolução: amplia para o OCR ler melhor
            img = img.resize((img.width * 2, img.height * 2))
        arq = self.tmp / "imagem.png"
        img.save(arq, dpi=(OCR_DPI, OCR_DPI))
        cmd = [self.cmd, str(arq), "stdout", "-l", "por", "--psm", "3", "--dpi", str(OCR_DPI)]
        if self.tessdata:
            cmd += ["--tessdata-dir", self.tessdata]
        # Saída com a confiança de cada palavra. Pedida por parâmetro (e não pelo arquivo de
        # configuração "tsv"), que funciona com qualquer pasta de modelos.
        cmd += ["-c", "tessedit_create_tsv=1"]
        try:
            r = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, stdin=subprocess.DEVNULL,
                               timeout=900)
        except subprocess.TimeoutExpired:
            raise ErroOCR("o Tesseract demorou demais nesta imagem")
        except OSError as e:
            raise ErroOCR(f"não foi possível executar o Tesseract ({e})")
        saida = r.stdout.decode("utf-8", errors="replace")
        if r.returncode != 0 or not saida.startswith("level"):
            detalhe = r.stderr.decode("utf-8", errors="replace").strip().splitlines()
            detalhe = " ".join(l for l in detalhe if l.strip() and "Estimating resolution" not in l)[:300]
            raise ErroOCR(f"o Tesseract não devolveu o resultado esperado ({detalhe or 'sem detalhes'})")
        return self._montar(saida)

    @staticmethod
    def _montar(tsv: str) -> str:
        linhas, confs, letras_boas = {}, [], 0
        for linha in tsv.splitlines()[1:]:
            c = linha.split("\t")
            if len(c) < 12 or c[0] != "5":
                continue
            palavra = c[11].strip()
            if not palavra:
                continue
            try:
                conf = float(c[10])
            except ValueError:
                continue
            linhas.setdefault((int(c[2]), int(c[3]), int(c[4])), []).append(palavra)
            confs.append(conf)
            if conf >= 60:
                letras_boas += sum(ch.isalnum() for ch in palavra)
        # Sem texto legível (foto, desenho, borrão): não gera nada
        if not confs or letras_boas < 15 or sum(confs) / len(confs) < 50:
            return ""
        saida, ultimo = [], None
        for chave, palavras in linhas.items():
            if ultimo is not None and chave[:2] != ultimo:
                saida.append("")
            saida.append(" ".join(palavras))
            ultimo = chave[:2]
        return "\n".join(saida).strip()


# ===========================================================================
# Motor de conversão
# ===========================================================================
class Conversor:
    def __init__(self, origem: Path, destino: Path, subpastas: bool, forcar_ocr: bool, avisar):
        self.origem = origem
        self.destino = destino
        self.subpastas = subpastas
        self.forcar_ocr = forcar_ocr
        self.avisar = avisar            # função(tipo, dados)
        self.cancelar = threading.Event()
        self.ocr = MotorOCR()
        self._docling = None
        self._word = None
        self.feito = 0
        self.total = 1
        self.stats = {}
        self.falhas_ocr_total = 0
        self._falhas_avisadas = set()
        self._avisos_zip = {}
        self._tmp_zip = tempfile.mkdtemp(prefix="conversor_descompactados_")

    # ---------------- comunicação com a tela ----------------
    def log(self, msg):
        self.avisar("log", msg)

    def progresso(self, status):
        self.avisar("progresso", (self.feito, self.total, status))

    def checar_cancelamento(self):
        if self.cancelar.is_set():
            raise Cancelado()

    # ---------------- Docling (carregado sob demanda) ----------------
    def docling(self):
        if self._docling is not None:
            return self._docling
        self.progresso("Carregando o motor de conversão (a primeira vez pode demorar)...")
        from docling.datamodel.base_models import InputFormat
        from docling.datamodel.pipeline_options import PdfPipelineOptions
        from docling.document_converter import DocumentConverter, PdfFormatOption

        opcoes = PdfPipelineOptions()
        opcoes.do_ocr = False            # o OCR das imagens é feito pelo próprio programa
        opcoes.do_table_structure = True
        opcoes.generate_page_images = False
        opcoes.generate_picture_images = False
        try:
            from docling.datamodel.accelerator_options import AcceleratorOptions
            opcoes.accelerator_options = AcceleratorOptions(num_threads=max(1, (os.cpu_count() or 2) - 1))
        except Exception:
            pass
        self._docling = DocumentConverter(
            format_options={InputFormat.PDF: PdfFormatOption(pipeline_options=opcoes)}
        )
        return self._docling

    # ---------------- PDF ----------------
    def _pagina_e_imagem(self, pagina) -> bool:
        import pypdfium2.raw as pdfium_c

        larg, alt = pagina.get_size()
        area = max(larg * alt, 1)
        coberta = 0.0
        for obj in pagina.get_objects():
            if obj.type == pdfium_c.FPDF_PAGEOBJ_IMAGE:
                e, b, d, t = obj.get_bounds()
                coberta += max(0.0, d - e) * max(0.0, t - b)
        cobertura = min(1.0, coberta / area)
        tp = pagina.get_textpage()
        letras = len(tp.get_text_range().strip())
        tp.close()
        return letras < TEXTO_MIN_PAGINA or (cobertura >= COBERTURA_PAGINA_IMAGEM and letras < TEXTO_MAX_PAGINA_IMAGEM)

    def _renderizar(self, pdf, p):
        with trava_pdfium():
            return pdf[p - 1].render(scale=OCR_DPI / 72).to_pil()

    def ocr_seguro(self, imagem):
        """Texto da imagem; '' se não há texto legível; None se o OCR falhou (falha é avisada)."""
        try:
            return self.ocr.ler(imagem)
        except ErroOCR as e:
            self.stats["falhas_ocr"] = self.stats.get("falhas_ocr", 0) + 1
            self.falhas_ocr_total += 1
            if str(e) not in self._falhas_avisadas:
                self._falhas_avisadas.add(str(e))
                self.log(f"⚠ Falha no OCR: {e}")
            return None

    def _ocr_pagina(self, pdf, p):
        self.stats["paginas_ocr"] = self.stats.get("paginas_ocr", 0) + 1
        t = self.ocr_seguro(self._renderizar(pdf, p))
        return '(FALHA NO OCR: o texto desta página não foi extraído — veja o aviso no índice)' if t is None else (t or "(página sem texto reconhecível)")

    def _pagina_docling(self, doc, pdf, p, larg, alt):
        """Texto da página pelo Docling, com o texto das imagens relevantes no lugar delas."""
        from docling_core.types.doc import ImageRefMode, PictureItem

        md = doc.export_to_markdown(page_no=p, image_mode=ImageRefMode.PLACEHOLDER, image_placeholder=MARCA_IMAGEM)
        figuras = [it for it, _ in doc.iterate_items(page_no=p) if isinstance(it, PictureItem)]
        textos, render = [], None
        for fig in figuras:
            t = ""
            prov = next((pr for pr in fig.prov if pr.page_no == p), None)
            if prov is not None:
                caixa = prov.bbox.to_top_left_origin(page_height=alt)
                w, h = caixa.r - caixa.l, caixa.b - caixa.t
                if w * h >= IMG_PDF_FRACAO_MIN * larg * alt and min(w, h) >= IMG_PDF_LADO_MIN:
                    if render is None:
                        render = self._renderizar(pdf, p)
                    k = OCR_DPI / 72
                    recorte = render.crop((max(0, int(caixa.l * k)), max(0, int(caixa.t * k)),
                                           min(render.width, int(caixa.r * k)), min(render.height, int(caixa.b * k))))
                    t = self.ocr_seguro(recorte)
                    if t is None:
                        t = '(FALHA NO OCR: o texto desta imagem não foi extraído — veja o aviso no índice)'
                    elif t:
                        self.stats["imagens_ocr"] = self.stats.get("imagens_ocr", 0) + 1
            textos.append(t)
        return limpar_markdown(inserir_textos_imagens(md, textos))

    def converter_pdf(self, arq: Path, rotulo: str):
        import pypdfium2 as pdfium

        with trava_pdfium():
            pdf = pdfium.PdfDocument(str(arq))
            n = len(pdf)
            tamanhos = [pdf[i].get_size() for i in range(n)]
            tipo = {}
            for i in range(n):
                tipo[i + 1] = "imagem" if self.forcar_ocr else ("imagem" if self._pagina_e_imagem(pdf[i]) else "texto")
        partes = []
        try:
            for ini in range(1, n + 1, PAGINAS_POR_LOTE):
                self.checar_cancelamento()
                fim = min(ini + PAGINAS_POR_LOTE - 1, n)
                com_texto = [p for p in range(ini, fim + 1) if tipo[p] == "texto"]
                doc = None
                if com_texto:
                    self.progresso(f"{rotulo} — lendo páginas {ini} a {fim} de {n}")
                    try:
                        doc = self.docling().convert(str(arq), page_range=(com_texto[0], com_texto[-1]),
                                                     raises_on_error=False).document
                    except Exception:
                        doc = None
                for p in range(ini, fim + 1):
                    self.checar_cancelamento()
                    texto = ""
                    if tipo[p] == "texto" and doc is not None:
                        try:
                            larg, alt = tamanhos[p - 1]
                            texto = self._pagina_docling(doc, pdf, p, larg, alt)
                        except Exception:
                            texto = ""
                    if not texto:  # página em imagem, ou que o Docling não conseguiu ler
                        self.progresso(f"{rotulo} — OCR da página {p} de {n}")
                        texto = self._ocr_pagina(pdf, p)
                    partes.append(f"===== Página {p} de {n} =====\n\n{texto or '(página sem texto reconhecível)'}")
                    self.feito += 1
                    self.progresso(f"{rotulo} — página {p} de {n}")
        finally:
            with trava_pdfium():
                pdf.close()
        return "\n\n".join(partes), n

    # ---------------- Word, PowerPoint, HTML ----------------
    def converter_docling(self, arq: Path, rotulo: str):
        from docling_core.types.doc import ImageRefMode, PictureItem

        self.progresso(rotulo)
        doc = self.docling().convert(str(arq)).document
        md = doc.export_to_markdown(image_mode=ImageRefMode.PLACEHOLDER, image_placeholder=MARCA_IMAGEM)
        textos = []
        for fig, _ in doc.iterate_items():
            if not isinstance(fig, PictureItem):
                continue
            t = ""
            try:
                img = fig.get_image(doc)
            except Exception:
                img = None
            if img is not None and img.width * img.height >= IMG_PIXELS_MIN and min(img.size) >= IMG_LADO_PIXELS_MIN:
                self.checar_cancelamento()
                self.progresso(f"{rotulo} — lendo imagem")
                t = self.ocr_seguro(img)
                if t is None:
                    t = '(FALHA NO OCR: o texto desta imagem não foi extraído — veja o aviso no índice)'
                elif t:
                    self.stats["imagens_ocr"] = self.stats.get("imagens_ocr", 0) + 1
            textos.append(t)
        return limpar_markdown(inserir_textos_imagens(md, textos)), None

    def converter_word_antigo(self, arq: Path, rotulo: str):
        """DOC/RTF/ODT -> DOCX (pelo Word ou LibreOffice) -> Markdown."""
        self.progresso(rotulo)
        tmp = Path(tempfile.mkdtemp(prefix="conversor_doc_"))
        try:
            docx = tmp / (arq.stem + ".docx")
            if not self._para_docx_word(arq, docx):
                soffice = localizar_libreoffice()
                if not soffice:
                    raise RuntimeError("precisa do Microsoft Word ou do LibreOffice para ler este formato")
                subprocess.run([soffice, "--headless", "--convert-to", "docx", "--outdir", str(tmp), str(arq)],
                               stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
            if not docx.exists():
                raise RuntimeError("não foi possível abrir o documento")
            return self.converter_docling(docx, rotulo)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def _para_docx_word(self, arq: Path, saida: Path) -> bool:
        if os.name != "nt":
            return False
        try:
            import pythoncom
            import win32com.client
            if self._word is None:
                pythoncom.CoInitialize()
                self._word = win32com.client.DispatchEx("Word.Application")
                self._word.Visible = False
                self._word.DisplayAlerts = 0
            d = self._word.Documents.Open(str(arq), ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)
            d.SaveAs2(str(saida), FileFormat=16)
            d.Close(False)
            return saida.exists()
        except Exception:
            return False

    # ---------------- Imagens ----------------
    def converter_imagem(self, arq: Path, rotulo: str):
        from PIL import Image, ImageSequence

        self.progresso(f"{rotulo} — OCR")
        with Image.open(arq) as im:
            quadros = [q.copy() for q in ImageSequence.Iterator(im)]
        if len(quadros) == 1:
            t = self.ocr_seguro(quadros[0])
            if t is None:
                return '(FALHA NO OCR: o texto desta imagem não foi extraído — veja o aviso no índice)', None
            if t:
                self.stats["imagens_ocr"] = 1
            return t or "(imagem sem texto reconhecível)", None
        partes = []
        for i, q in enumerate(quadros, 1):
            self.checar_cancelamento()
            self.progresso(f"{rotulo} — OCR da página {i} de {len(quadros)}")
            t = self.ocr_seguro(q)
            if t is None:
                t = '(FALHA NO OCR: o texto desta página não foi extraído — veja o aviso no índice)'
            elif t:
                self.stats["imagens_ocr"] = self.stats.get("imagens_ocr", 0) + 1
            partes.append(f"===== Página {i} de {len(quadros)} =====\n\n{t or '(página sem texto reconhecível)'}")
        return "\n\n".join(partes), len(quadros)

    # ---------------- Planilhas ----------------
    def converter_planilha(self, arq: Path, rotulo: str):
        import pandas as pd

        self.progresso(rotulo)
        ext = arq.suffix.lower()
        if ext == ".csv":
            df = None
            for enc in ("utf-8-sig", "cp1252", "latin-1"):
                try:
                    df = pd.read_csv(arq, sep=None, engine="python", dtype=str, encoding=enc)
                    break
                except UnicodeDecodeError:
                    continue
            abas = {"CSV": df}
        else:
            motor = {".xls": "xlrd", ".ods": "odf"}.get(ext)
            abas = pd.read_excel(arq, sheet_name=None, dtype=str, engine=motor)
        partes = []
        for nome, df in abas.items():
            if df is None:
                continue
            df = df.dropna(how="all").dropna(axis=1, how="all").fillna("")
            df.columns = ["" if str(c).startswith("Unnamed") else str(c) for c in df.columns]
            corpo = df.to_markdown(index=False) if not df.empty else "(planilha vazia)"
            partes.append(f"## Planilha: {nome}\n\n{corpo}")
        return "\n\n".join(partes), None

    # ---------------- organização: árvore de arquivos, .zip e nomes ----------------
    def _ignorar(self, nome: str) -> bool:
        n = nome.lower()
        return n in IGNORAR or n == "__macosx" or nome.startswith("~$") or nome.startswith(".")

    def _no_pasta(self, pasta: Path, nome: str, origem_txt: str):
        """Nó de uma pasta comum: filhos em ordem natural de nome ([2] antes de [10])."""
        destino = self.destino.resolve()
        filhos = []
        for p in sorted(pasta.iterdir(), key=lambda x: chave_natural(x.name)):
            if self._ignorar(p.name):
                continue
            if p.is_dir():
                if p.resolve() == destino:
                    continue  # não reprocessa a pasta de destino
                filhos.append(self._no_pasta(p, p.name, f"{origem_txt}{p.name}/"))
            elif p.is_file():
                filhos.append(self._no_arquivo(p, f"{origem_txt}{p.name}"))
        return {"tipo": "pasta", "nome": nome, "filhos": filhos}

    def _no_arquivo(self, arq: Path, origem_txt: str):
        if arq.suffix.lower() == ".zip":
            no = self._no_zip(arq, origem_txt)
            if no is not None:
                return no
        return {"tipo": "arquivo", "nome": arq.name, "caminho": arq, "origem": origem_txt, "aviso": ""}

    def _no_zip(self, arq: Path, origem_txt: str):
        """Descompacta numa pasta temporária, na ordem em que os arquivos estão no .zip."""
        import zipfile

        self.progresso(f"Descompactando {arq.name}...")
        try:
            zf = zipfile.ZipFile(arq)
        except Exception:
            self._avisos_zip[str(arq)] = "arquivo compactado corrompido ou ilegível; copiado sem abrir"
            return None
        with zf:
            infos = [i for i in zf.infolist() if not i.is_dir()]
            if any(i.flag_bits & 0x1 for i in infos):
                self._avisos_zip[str(arq)] = "arquivo compactado protegido por senha; copiado sem abrir"
                return None
            destino_tmp = Path(tempfile.mkdtemp(prefix="conversor_zip_", dir=self._tmp_zip))
            raiz = {"tipo": "pasta", "nome": Path(arq.name).stem, "filhos": []}
            pastas = {(): raiz}
            try:
                for i, info in enumerate(infos):
                    partes = [p for p in nome_membro_zip(info).replace("\\", "/").split("/") if p not in ("", ".", "..")]
                    if not partes or any(self._ignorar(p) for p in partes):
                        continue
                    # cria os nós das pastas internas na ordem em que aparecem
                    for nivel in range(1, len(partes)):
                        chave = tuple(partes[:nivel])
                        if chave not in pastas:
                            no = {"tipo": "pasta", "nome": partes[nivel - 1], "filhos": []}
                            pastas[chave[:-1]]["filhos"].append(no)
                            pastas[chave] = no
                    real = destino_tmp / f"{i:05d}" / nome_seguro(partes[-1])
                    real.parent.mkdir(parents=True, exist_ok=True)
                    with zf.open(info) as src, open(real, "wb") as dst:
                        shutil.copyfileobj(src, dst)
                    pai = pastas[tuple(partes[:-1])]
                    pai["filhos"].append(self._no_arquivo(real, f"{origem_txt} › {'/'.join(partes)}"))
            except Exception:
                self._avisos_zip[str(arq)] = "não foi possível descompactar; copiado sem abrir"
                return None
        # .zip que só embrulha uma pasta: entra direto nela
        while len(raiz["filhos"]) == 1 and raiz["filhos"][0]["tipo"] == "pasta":
            raiz["filhos"] = raiz["filhos"][0]["filhos"]
        raiz["zip"] = True
        return raiz

    def _gerar_itens(self, no, prefixo, num, nomes, saida):
        """Percorre um contêiner (pasta ou .zip) e define o nome de saída de cada arquivo.

        Regra: contêiner numerado [2] -> filhos [2.1] Nome - arquivo, [2.2] ...
               contêiner sem número   -> filhos Nome - [1] arquivo, Nome - [2] ...
               um único filho sem número herda o número do contêiner.
        """
        filhos = no["filhos"]
        if num is not None:
            base = (prefixo, num, nomes + [no["nome"]])
        else:
            base = (prefixo + " - ".join(nomes + [no["nome"]]) + " - ", None, [])
        unico = len(filhos) == 1
        for pos, f in enumerate(filhos, 1):
            k, resto = separar_numero(f["nome"] if f["tipo"] == "pasta" else Path(f["nome"]).stem)
            if k is None:
                k = None if unico else str(pos)
            pre, n, ns = base
            n_filho = n if k is None else (k if n is None else f"{n}.{k}")
            if f["tipo"] == "pasta":
                f = dict(f, nome=resto)
                self._gerar_itens(f, pre, n_filho, ns, saida)
            else:
                rotulo = pre + (f"[{n_filho}] " if n_filho else "") + " - ".join(ns + [resto])
                saida.append(dict(f, base=rotulo))

    def listar(self):
        """Itens a converter, já com o nome de saída. Os .zip são descompactados aqui."""
        itens = []
        for p in sorted(self.origem.iterdir(), key=lambda x: chave_natural(x.name)):
            if self._ignorar(p.name):
                continue
            if p.is_dir():
                if not self.subpastas or p.resolve() == self.destino.resolve():
                    continue
                no = self._no_pasta(p, p.name, f"{p.name}/")
            elif p.is_file():
                no = self._no_arquivo(p, p.name)
            else:
                continue
            if no["tipo"] == "arquivo":
                # raiz: mantém o nome original, com ou sem numeração
                itens.append(dict(no, base=Path(no["nome"]).stem))
            else:
                k, resto = separar_numero(no["nome"])
                self._gerar_itens(dict(no, nome=resto), "", k, [], itens)
        for it in itens:
            it["aviso"] = self._avisos_zip.get(str(it["caminho"]), it.get("aviso", ""))
        return itens

    def contar_paginas(self, arq: Path) -> int:
        try:
            import pypdfium2 as pdfium
            with trava_pdfium():
                pdf = pdfium.PdfDocument(str(arq))
                n = len(pdf)
                pdf.close()
            return max(1, n)
        except Exception:
            return 1

    def _escolher_conversor(self, ext):
        if ext in EXT_PDF:
            return self.converter_pdf
        if ext in EXT_DOCLING:
            return self.converter_docling
        if ext in EXT_WORD_ANTIGO:
            return self.converter_word_antigo
        if ext in EXT_PLANILHA:
            return self.converter_planilha
        if ext in EXT_IMAGEM:
            return self.converter_imagem
        return None

    def _observacoes(self):
        obs = []
        if self.stats.get("paginas_ocr"):
            obs.append(f"OCR em {self.stats['paginas_ocr']} página(s)")
        if self.stats.get("imagens_ocr"):
            obs.append(f"texto extraído de {self.stats['imagens_ocr']} imagem(ns)")
        if self.stats.get("falhas_ocr"):
            obs.append(f"**ATENÇÃO: falha no OCR em {self.stats['falhas_ocr']} página(s)/imagem(ns)**")
        return "; ".join(obs)

    # ---------------- execução ----------------
    def executar(self):
        inicio = time.time()
        self.progresso("Procurando arquivos...")
        try:
            itens = self.listar()
        except Exception:
            shutil.rmtree(self._tmp_zip, ignore_errors=True)
            raise
        if not itens:
            shutil.rmtree(self._tmp_zip, ignore_errors=True)
            self.avisar("fim", {"erro": "Nenhum arquivo encontrado na pasta escolhida."})
            return
        if not self.ocr.disponivel:
            self.log("Aviso: Tesseract não encontrado — o texto das imagens não será extraído. Rode o instalador novamente.")
        else:
            self.log(f"OCR: Tesseract (português){' — modelo de alta precisão' if self.ocr.tessdata else ''}.")

        for it in itens:
            it["peso"] = self.contar_paginas(it["caminho"]) if it["caminho"].suffix.lower() in EXT_PDF else 1
        self.total = sum(it["peso"] for it in itens)
        n_zip = sum(1 for it in itens if " › " in it["origem"])
        self.log(f"{len(itens)} arquivo(s) encontrados" + (f", dos quais {n_zip} estavam em arquivos .zip." if n_zip else "."))

        temp = Path(tempfile.mkdtemp(prefix="conversor_saida_"))  # fora da pasta de destino
        registros, usados = [], set()
        cancelado = False

        try:
            for i, it in enumerate(itens, 1):
                self.checar_cancelamento()
                arq, rel = it["caminho"], it["origem"]
                rotulo = f"Arquivo {i} de {len(itens)}: {it['nome']}"
                ext = arq.suffix.lower()
                antes = self.feito
                self.stats = {}
                reg = {"origem": rel, "paginas": "", "situacao": "", "gerado": "", "obs": it.get("aviso", "")}
                try:
                    conversor = None if it.get("aviso") else self._escolher_conversor(ext)
                    if conversor:
                        texto, paginas = conversor(arq, rotulo)
                        cab = f"# {it['base']}\n\nArquivo original: {rel}\n"
                        if paginas:
                            cab += f"Páginas: {paginas}\n"
                        saida = self._reservar(temp, it["base"], ".md", usados)
                        saida.write_text(cab + "\n" + (texto or "(sem texto reconhecível)") + "\n", encoding="utf-8")
                        reg.update(situacao="Convertido", paginas=paginas or "", gerado=saida, obs=self._observacoes())
                        self.log(f"✔ Convertido: {rel}" + (f" ({reg['obs']})" if reg["obs"] else ""))
                    else:
                        self.progresso(rotulo)
                        saida = self._reservar(temp, it["base"], arq.suffix, usados)
                        shutil.copy2(arq, saida)
                        reg.update(situacao="Copiado (sem necessidade de conversão)" if not it.get("aviso")
                                   else "Copiado sem abrir", gerado=saida)
                        self.log(f"• Copiado: {rel}")
                except Cancelado:
                    raise
                except Exception as e:
                    saida = self._reservar(temp, it["base"], arq.suffix, usados)
                    try:
                        shutil.copy2(arq, saida)
                    except Exception:
                        pass
                    reg.update(situacao=f"Erro na conversão, original copiado ({e})", gerado=saida)
                    self.log(f"✖ Erro em {rel}: {e}")
                    with open(BASE / "registro_erros.log", "a", encoding="utf-8") as f:
                        f.write(f"\n[{datetime.now()}] {arq}\n{traceback.format_exc()}\n")
                self.feito = antes + it["peso"]
                self.progresso(rotulo)
                registros.append(reg)
        except Cancelado:
            cancelado = True
            self.log("Conversão cancelada. Os arquivos já processados foram mantidos.")
        finally:
            if self._word is not None:
                try:
                    self._word.Quit()
                except Exception:
                    pass
            self.ocr.fechar()
            shutil.rmtree(self._tmp_zip, ignore_errors=True)

        # ---------- grava tudo direto na pasta de destino, com os nomes já definidos ----------
        self.progresso("Organizando os arquivos...")

        for reg in registros:
            g = reg["gerado"]
            if not g or not Path(g).exists():
                reg["gerado"] = ""
                continue
            g = Path(g)
            alvo = self.destino / g.name
            if alvo.exists():
                alvo.unlink()  # atualiza a versão anterior do mesmo arquivo
            shutil.move(str(g), str(alvo))
            reg["gerado"] = alvo.name
        shutil.rmtree(temp, ignore_errors=True)

        indice = self._escrever_indice(registros, cancelado)

        convertidos = sum(r["situacao"] == "Convertido" for r in registros)
        copiados = sum(r["situacao"].startswith("Copiado") for r in registros)
        erros = sum(r["situacao"].startswith("Erro") for r in registros)
        self.feito = self.total
        self.progresso("Concluído")
        self.avisar("fim", {
            "pasta": self.destino, "indice": indice, "convertidos": convertidos, "copiados": copiados,
            "erros": erros, "falhas_ocr": self.falhas_ocr_total, "cancelado": cancelado, "minutos": (time.time() - inicio) / 60,
        })

    def _reservar(self, temp: Path, base: str, ext: str, usados: set) -> Path:
        """Nome único na pasta de destino (se repetir, acrescenta (2), (3)...)."""
        base = nome_seguro(base)
        candidato = temp / f"{base}{ext}"
        n = 2
        while candidato.name.lower() in usados:
            candidato = temp / f"{base} ({n}){ext}"
            n += 1
        usados.add(candidato.name.lower())
        return candidato

    def _escrever_indice(self, registros, cancelado) -> Path:
        def esc(v):
            return str(v).replace("|", "\\|")

        linhas = [
            f"# Índice dos arquivos — {self.origem.name}",
            "",
            f"- Pasta de origem: {self.origem}",
            f"- Convertido em: {datetime.now():%d/%m/%Y %H:%M}",
            f"- Total de arquivos: {len(registros)}",
        ]
        if cancelado:
            linhas.append("- **Atenção: a conversão foi interrompida antes do fim.**")
        linhas += ["", "| Arquivo original | Arquivo gerado | Páginas | Situação | Observações |",
                   "|---|---|---|---|---|"]
        for r in registros:
            linhas.append(f"| {esc(r['origem'])} | {esc(r['gerado'])} | {r['paginas']} | "
                          f"{esc(r['situacao'])} | {esc(r['obs'])} |")
        linhas += ["", f"_Gerado pelo {APP_NOME} v{VERSAO}, criado por {CRIADOR}. {LICENCA}._", ""]
        indice = self.destino / "00 INDICE.md"
        indice.write_text("\n".join(linhas), encoding="utf-8")
        return indice


# ===========================================================================
# Interface
# ===========================================================================
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NOME} v{VERSAO} — {CRIADOR}")
        self.geometry("780x600")
        self.minsize(660, 520)
        self.fila = queue.Queue()
        self.conversor = None
        self.origem = tk.StringVar()
        self.destino = tk.StringVar()
        self.subpastas = tk.BooleanVar(value=True)
        self.forcar_ocr = tk.BooleanVar(value=False)
        self._montar()
        self.after(150, self._ler_fila)
        self.protocol("WM_DELETE_WINDOW", self._fechar)

    def _montar(self):
        try:
            ttk.Style(self).theme_use("vista")
        except Exception:
            pass
        try:
            self.iconbitmap(str(BASE / "icone.ico"))
        except Exception:
            pass
        f = ttk.Frame(self, padding=16)
        f.pack(fill="both", expand=True)
        f.columnconfigure(1, weight=1)

        ttk.Label(f, text=APP_NOME, font=("Segoe UI", 15, "bold")).grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(f, text=f"Versão {VERSAO} · Criado por {CRIADOR} · {LICENCA}", foreground="#555").grid(
            row=1, column=0, columnspan=3, sticky="w", pady=(0, 14))

        ttk.Label(f, text="Pasta com os arquivos do processo:").grid(row=2, column=0, sticky="w")
        ttk.Entry(f, textvariable=self.origem).grid(row=2, column=1, sticky="ew", padx=6)
        self.bt_origem = ttk.Button(f, text="Escolher...", command=self._escolher_origem)
        self.bt_origem.grid(row=2, column=2)

        ttk.Label(f, text="Salvar os arquivos convertidos em:").grid(row=3, column=0, sticky="w", pady=8)
        ttk.Entry(f, textvariable=self.destino).grid(row=3, column=1, sticky="ew", padx=6)
        self.bt_destino = ttk.Button(f, text="Escolher...", command=self._escolher_destino)
        self.bt_destino.grid(row=3, column=2)

        ttk.Checkbutton(f, text="Incluir subpastas da pasta do processo", variable=self.subpastas).grid(
            row=4, column=0, columnspan=3, sticky="w", pady=(6, 0))
        ttk.Checkbutton(f, text="Forçar OCR em todas as páginas dos PDFs (use se o texto sair embaralhado; é mais lento)",
                        variable=self.forcar_ocr).grid(row=5, column=0, columnspan=3, sticky="w")

        botoes = ttk.Frame(f)
        botoes.grid(row=6, column=0, columnspan=3, sticky="w", pady=12)
        self.bt_converter = ttk.Button(botoes, text="Converter", command=self._iniciar)
        self.bt_converter.pack(side="left")
        self.bt_cancelar = ttk.Button(botoes, text="Cancelar", command=self._cancelar, state="disabled")
        self.bt_cancelar.pack(side="left", padx=8)
        ttk.Button(botoes, text="Sobre", command=self._sobre).pack(side="left")

        self.barra = ttk.Progressbar(f, mode="determinate", maximum=100)
        self.barra.grid(row=7, column=0, columnspan=3, sticky="ew")
        self.status = ttk.Label(f, text="Escolha as pastas e clique em Converter.")
        self.status.grid(row=8, column=0, columnspan=3, sticky="w", pady=(4, 8))

        self.log = ScrolledText(f, height=14, state="disabled", font=("Consolas", 9))
        self.log.grid(row=9, column=0, columnspan=3, sticky="nsew")
        f.rowconfigure(9, weight=1)

    # ---------------- ações ----------------
    def _escolher_origem(self):
        p = filedialog.askdirectory(title="Escolha a pasta com os arquivos do processo")
        if p:
            self.origem.set(os.path.normpath(p))

    def _escolher_destino(self):
        p = filedialog.askdirectory(title="Escolha onde salvar os arquivos convertidos")
        if p:
            self.destino.set(os.path.normpath(p))

    def _sobre(self):
        messagebox.showinfo("Sobre", (
            f"{APP_NOME} — versão {VERSAO}\n\n"
            f"Criado por {CRIADOR}.\n{LICENCA}: pode ser usado, copiado e distribuído "
            "gratuitamente, sem restrições.\n\n"
            "Converte PDFs (inclusive escaneados), documentos do Word, planilhas e imagens "
            "em arquivos .md somente com texto. O texto das imagens é extraído por OCR em português; "
            "imagens pequenas (brasões, logotipos) são ignoradas.\n\n"
            "Arquivos .zip são descompactados automaticamente, e os nomes seguem a numeração do "
            "processo (ex.: [2.1] Nome do zip - documento.md).\n\n"
            "Usa o Docling (código aberto) e o Tesseract OCR."))

    def _iniciar(self):
        origem, destino = Path(self.origem.get().strip()), Path(self.destino.get().strip())
        if not self.origem.get().strip() or not origem.is_dir():
            messagebox.showwarning("Atenção", "Escolha uma pasta de origem válida.")
            return
        if not self.destino.get().strip():
            messagebox.showwarning("Atenção", "Escolha a pasta onde salvar os arquivos convertidos.")
            return
        if origem.resolve() == destino.resolve():
            messagebox.showwarning("Atenção", "A pasta de destino deve ser diferente da pasta de origem.")
            return
        destino.mkdir(parents=True, exist_ok=True)

        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.barra["value"] = 0
        self._travar(True)
        self.conversor = Conversor(origem, destino, self.subpastas.get(), self.forcar_ocr.get(),
                                   lambda tipo, dados: self.fila.put((tipo, dados)))
        threading.Thread(target=self._rodar, daemon=True).start()

    def _rodar(self):
        try:
            self.conversor.executar()
        except Exception as e:
            with open(BASE / "registro_erros.log", "a", encoding="utf-8") as f:
                f.write(f"\n[{datetime.now()}]\n{traceback.format_exc()}\n")
            self.fila.put(("fim", {"erro": f"Ocorreu um erro inesperado: {e}"}))

    def _cancelar(self):
        if self.conversor:
            self.conversor.cancelar.set()
            self.status.configure(text="Cancelando... aguarde terminar a página atual.")

    def _travar(self, rodando: bool):
        estado = "disabled" if rodando else "normal"
        for b in (self.bt_converter, self.bt_origem, self.bt_destino):
            b.configure(state=estado)
        self.bt_cancelar.configure(state="normal" if rodando else "disabled")

    def _escrever_log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _ler_fila(self):
        try:
            while True:
                tipo, dados = self.fila.get_nowait()
                if tipo == "log":
                    self._escrever_log(dados)
                elif tipo == "progresso":
                    feito, total, status = dados
                    pct = min(100, 100 * feito / max(total, 1))
                    self.barra["value"] = pct
                    self.status.configure(text=f"{pct:.0f}% — {status}")
                elif tipo == "fim":
                    self._concluir(dados)
        except queue.Empty:
            pass
        self.after(150, self._ler_fila)

    def _concluir(self, r):
        self._travar(False)
        self.bell()
        if "erro" in r:
            self.status.configure(text=r["erro"])
            messagebox.showerror("Não foi possível concluir", r["erro"])
            return
        self.barra["value"] = 100
        titulo = "Conversão interrompida" if r["cancelado"] else "Conversão concluída"
        msg = (f"{r['convertidos']} arquivo(s) convertido(s) para .md\n"
               f"{r['copiados']} arquivo(s) copiado(s) sem conversão\n")
        if r["erros"]:
            msg += f"{r['erros']} arquivo(s) com erro (o original foi copiado; veja o índice)\n"
        if r.get("falhas_ocr"):
            msg += (f"\nATENÇÃO: o OCR falhou em {r['falhas_ocr']} página(s)/imagem(ns). "
                    "O texto desses trechos não foi extraído (veja o índice e os avisos na tela).\n")
        msg += (f"\nTempo: {r['minutos']:.1f} min\nPasta: {r['pasta']}\n"
                f"Índice: {r['indice'].name}\n\nDeseja abrir a pasta agora?")
        self.status.configure(text=f"{titulo}. Arquivos em: {r['pasta']}")
        if messagebox.askyesno(titulo, msg):
            abrir_pasta(r["pasta"])

    def _fechar(self):
        if self.conversor and self.bt_cancelar["state"] == "normal":
            if not messagebox.askyesno("Sair", "Há uma conversão em andamento. Deseja mesmo sair?"):
                return
            self.conversor.cancelar.set()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
