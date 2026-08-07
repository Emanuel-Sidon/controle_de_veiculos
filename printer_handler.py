import os
import sys
import subprocess
import platform
from typing import Optional

from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from reportlab.lib.units import mm
from PIL import Image as PILImage

# ── Base dir: resolve quando empacotado com PyInstaller
BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))

# ── Configurações de Impressão ────────────────────────────────────────────────
LOGO_FILE = os.path.join(BASE_DIR, "logo.png")
LARGURA_CUPOM_MM = 80   # Troque para 58 se sua impressora for de 58mm
NOME_IMPRESSORA = "EPSON TERMICA"  # None = usa impressora padrão do Windows

def _logo_para_escpos(caminho_logo: str, max_width_px: int = 400) -> Optional[bytes]:
    """
    Converte PNG/JPG para bytes ESC/POS raster (GS v 0).
    Compatível com EPSON TM-T20X.
    """
    try:
        from PIL import ImageOps
        img = PILImage.open(caminho_logo)

        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            fundo_branco = PILImage.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            fundo_branco.paste(img, mask=img.split()[-1] if img.mode in ("RGBA","LA") else None)
            img = fundo_branco
        else:
            img = img.convert("RGB")

        img = img.convert("L")
        img = ImageOps.autocontrast(img, cutoff=5)
        w_orig, h_orig = img.size
        
        if w_orig > max_width_px:
            ratio = max_width_px / w_orig
            img = img.resize((max_width_px, int(h_orig * ratio)), PILImage.Resampling.LANCZOS)

        img = img.point(lambda x: 0 if x < 230 else 255, "L")
        img = img.convert("1")

        w, h = img.size
        if w % 8 != 0:
            novo_w = w + (8 - w % 8)
            fundo = PILImage.new("1", (novo_w, h), 1)
            fundo.paste(img, (0, 0))
            img = fundo
            w = novo_w

        pixels = list(img.getdata())
        lin_bytes = w // 8
        raw = bytearray()
        
        for row_i in range(h):
            for byte_i in range(lin_bytes):
                byte_val = 0
                for bit in range(8):
                    px = pixels[row_i * w + byte_i * 8 + bit]
                    if px == 0:
                        byte_val |= (0x80 >> bit)
                raw.append(byte_val)

        xl = lin_bytes & 0xFF
        xh = (lin_bytes >> 8) & 0xFF
        yl = h & 0xFF
        yh = (h >> 8) & 0xFF
        
        return b'\x1dv0' + bytes([0x00, xl, xh, yl, yh]) + bytes(raw)
    except Exception as e:
        print(f"Erro ao converter logo para ESC/POS: {e}")
        return None


def _imprimir_escpos(
    senha: str, usuario: str, motorista: str, telefone: str, placa: str, 
    operacao: str, cif_fob: str, tipo: str, dt_hora: str, nf: str = "", chave_nf: str = ""
) -> None:
    """Envia cupom ESC/POS direto para EPSON TM-T20X via win32print."""
    ESC = b'\x1b'
    GS  = b'\x1d'

    INIT          = ESC + b'@'
    ALIGN_LEFT    = ESC + b'a\x00'
    ALIGN_CENTER  = ESC + b'a\x01'
    BOLD_ON       = ESC + b'E\x01'
    BOLD_OFF      = ESC + b'E\x00'
    FONT_NORMAL   = ESC + b'!\x00'
    FONT_2H       = ESC + b'!\x10'
    FONT_2HW      = ESC + b'!\x30'
    CUT           = GS  + b'VA\x03'
    LF            = b'\n'

    COLS = 42 if LARGURA_CUPOM_MM >= 80 else 32

    def enc(texto: str) -> bytes:
        return str(texto).encode('cp850', errors='replace')

    def linha_sep() -> bytes:
        return b'-' * COLS + LF

    def campo(label: str, valor: str) -> bytes:
        return enc(f"{label:<10}: {valor}") + LF

    buf = bytearray(INIT)

    # Logo
    logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), LOGO_FILE) if not os.path.isabs(LOGO_FILE) else LOGO_FILE
    if os.path.exists(logo_path):
        logo_bytes = _logo_para_escpos(
            logo_path,
            max_width_px=400 if LARGURA_CUPOM_MM >= 80 else 300
        )
        if logo_bytes:
            buf += ALIGN_CENTER + logo_bytes + LF

    # Cabeçalho
    buf += ALIGN_CENTER + LF
    buf += BOLD_ON + FONT_NORMAL + enc("CONTROLE DE VEICULOS") + LF + BOLD_OFF
    buf += linha_sep()

    # Senha em destaque
    buf += ALIGN_CENTER
    buf += BOLD_ON + FONT_NORMAL
    buf += enc("-- SENHA --") + LF
    buf += BOLD_OFF

    # Número da senha sozinho em fonte grande
    buf += BOLD_ON + FONT_2HW
    buf += enc(senha) + LF
    buf += FONT_NORMAL + BOLD_OFF
    buf += LF

    # Operação em altura dupla
    buf += BOLD_ON + FONT_2H
    buf += enc(operacao.upper()) + LF
    buf += FONT_NORMAL + BOLD_OFF
    buf += linha_sep()

    # Dados
    buf += ALIGN_LEFT
    buf += campo("Usuario",    usuario)
    buf += campo("Motorista",  motorista)
    buf += campo("Telefone",   telefone)
    buf += campo("Placa",      placa)
    buf += campo("Tipo do Veiculo", tipo)
    buf += campo("Modalidade", cif_fob)
    buf += campo("Data/Hora",  dt_hora)

    # NF Descarga
    if operacao.lower() == "descarga" and (nf or chave_nf):
        buf += linha_sep()
        buf += ALIGN_CENTER + BOLD_ON + enc("NOTA FISCAL DE DESCARGA") + LF + BOLD_OFF
        buf += ALIGN_LEFT
        if nf:
            buf += BOLD_ON + enc(f"NF N.: {nf}") + LF + BOLD_OFF
            
        if chave_nf:
            buf += LF 
            buf += enc("Chave de Acesso:") + LF
            buf += enc(chave_nf) + LF

    # Rodapé
    buf += LF + linha_sep()
    buf += ALIGN_CENTER + enc("*** FIM ***") + LF
    buf += LF + LF + CUT

    # Envia para impressora
    if platform.system() == "Windows":
        try:
            import win32print
            printer_name = NOME_IMPRESSORA or win32print.GetDefaultPrinter()
            hPrinter = win32print.OpenPrinter(printer_name)
            try:
                hJob = win32print.StartDocPrinter(hPrinter, 1, (f"Senha {senha}", None, "RAW"))
                win32print.StartPagePrinter(hPrinter)
                win32print.WritePrinter(hPrinter, bytes(buf))
                win32print.EndPagePrinter(hPrinter)
                win32print.EndDocPrinter(hPrinter)
            finally:
                win32print.ClosePrinter(hPrinter)
        except ImportError:
            raise RuntimeError(
                "Módulo win32print não encontrado. Execute: pip install pywin32"
            )
        except Exception as e:
            raise RuntimeError(f"Falha ao imprimir no Windows: {e}")
    else:
        try:
            proc = subprocess.Popen(["lpr", "-l"], stdin=subprocess.PIPE)
            proc.communicate(input=bytes(buf))
        except Exception as e:
            raise RuntimeError(f"Falha ao imprimir via lpr: {e}")


def gerar_senha_pdf(
    senha: str, usuario: str, motorista: str, telefone: str, placa: str, 
    operacao: str, cif_fob: str, tipo: str, dt_hora: str, nf: str = "", chave_nf: str = ""
) -> str:
    """
    1. Gera PDF de backup (para arquivo/conferência).
    2. Envia ESC/POS direto para a impressora térmica.
    Retorna o nome do arquivo PDF gerado.
    """
    MARGEM_MM = 3
    largura_pdf = LARGURA_CUPOM_MM * mm
    margem_pdf = MARGEM_MM * mm
    nome_arquivo = f"senha_{senha}_{operacao}.pdf"
    altura_pdf = 250 * mm
    
    c = canvas.Canvas(nome_arquivo, pagesize=(largura_pdf, altura_pdf))
    y = altura_pdf - (5 * mm)

    def _sep() -> None:
        nonlocal y
        c.setStrokeColorRGB(0.5, 0.5, 0.5)
        c.setLineWidth(0.4)
        c.setDash(2, 2)
        c.line(margem_pdf, y, largura_pdf - margem_pdf, y)
        c.setDash()
        y -= 4 * mm

    def _centro(texto: str, size: int, bold: bool = False, dep: int = 3) -> None:
        nonlocal y
        c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
        c.setFillColorRGB(0, 0, 0)
        c.drawCentredString(largura_pdf / 2, y, str(texto))
        y -= dep * mm

    def _esq(texto: str, size: int = 8, bold: bool = False, dep: int = 4) -> None:
        nonlocal y
        c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
        c.setFillColorRGB(0, 0, 0)
        c.drawString(margem_pdf, y, str(texto))
        y -= dep * mm

    logo_path = LOGO_FILE if os.path.isabs(LOGO_FILE) else os.path.join(os.path.dirname(os.path.abspath(__file__)), LOGO_FILE)
    if os.path.exists(logo_path):
        try:
            img = ImageReader(logo_path)
            iw, ih = img.getSize()
            logo_h = 15 * mm
            logo_w = min(logo_h * (iw / ih), (LARGURA_CUPOM_MM - 8) * mm)
            c.drawImage(
                logo_path, (largura_pdf - logo_w) / 2, y - logo_h,
                width=logo_w, height=logo_h,
                preserveAspectRatio=True, mask="auto"
            )
            y -= logo_h + (4 * mm)
        except Exception as e:
            print(f"Aviso: Falha ao desenhar logo no PDF. Erro: {e}")
            y -= 4 * mm

    _sep()
    _centro("SENHA", size=10, bold=True, dep=1)
    
    c.setFont("Helvetica-Bold", 48)
    lw = c.stringWidth(senha, "Helvetica-Bold", 48)
    c.drawString((largura_pdf - lw) / 2, y - 14 * mm, senha)
    y -= 20 * mm
    
    _centro(operacao.upper(), size=11, bold=True, dep=3)
    _sep()
    
    _esq(f"Usuario: {usuario}")
    _esq(f"Motorista: {motorista}")
    _esq(f"Telefone: {telefone}")
    _esq(f"Placa da Carreta: {placa}")
    _esq(f"Tipo do Veiculo: {tipo}")
    _esq(f"Modalidade: {cif_fob}")
    _esq(f"Data/Hora: {dt_hora}")
    
    if operacao.lower() == "descarga" and (nf or chave_nf):
        _sep()
        _centro("NOTA FISCAL DE DESCARGA", size=8, bold=True, dep=3)
        y -= 3 * mm
        if nf: 
            _esq(f"NF N.: {nf}", bold=True)
        if chave_nf:
            y -= 3 * mm
            _esq("Chave de Acesso:", size=7, dep=3)
            bloco = 44 if LARGURA_CUPOM_MM >= 80 else 18
            for i in range(0, len(chave_nf), bloco):
                _esq(chave_nf[i:i+bloco], size=7, dep=3)
                
    y -= 3 * mm
    _sep()
    _centro("* * * FIM  * * *", size=10, dep=5)
    c.save()

    # ── Impressão ESC/POS ─────────────────────────────────────────────────────
    try:
        _imprimir_escpos(
            senha, usuario, motorista, telefone, placa, operacao,
            cif_fob, tipo, dt_hora, nf, chave_nf
        )
    except Exception as e:
        # Apenas passamos a exception para frente (quem chamar deverá tratar)
        raise e

    return nome_arquivo
