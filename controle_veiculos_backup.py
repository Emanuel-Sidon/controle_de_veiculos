import tkinter as tk
from tkinter import ttk, messagebox
import ttkbootstrap as tb
from ttkbootstrap.constants import *
from ttkbootstrap.dialogs import DatePickerDialog
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from reportlab.pdfgen import canvas
from reportlab.lib.utils import ImageReader
from reportlab.lib.units import mm
from PIL import Image as PILImage
from datetime import datetime
import os
import json
import subprocess
import platform

# ── Configurações gerais ───────────────────────────────────────────────────────
EXCEL_FILE       = "controle_veiculos.xlsx"
COUNTER_FILE     = "contador_senha.json"
LOGO_FILE        = "logo.png"
LARGURA_CUPOM_MM = 80   # Troque para 58 se sua impressora for de 58mm

# Nome exato da impressora no Windows (deixe None para usar a padrão)
# Para ver o nome: Configurações > Bluetooth e dispositivos > Impressoras
# Exemplo: NOME_IMPRESSORA = "EPSON TM-T20X Receipt"
NOME_IMPRESSORA = None  # None = usa impressora padrão do Windows

# ── Colunas por aba ────────────────────────────────────────────────────────────
HEADERS_DESCARGA = [
    "Seq", "Senha", "Tipo", "CIF/FOB", "Operação",
    "Usuário", "Motorista", "Placa Cavalo", "Placa Carreta 1", "Placa Carreta 2",
    "Data/Hora Entrada", "NF Descarga", "Chave Acesso NF",
    "Data/Hora Saída", "Status"
]
HEADERS_CARREGAMENTO = [
    "Seq", "Senha", "Tipo", "CIF/FOB", "Operação",
    "Usuário", "Motorista", "Placa Cavalo", "Placa Carreta 1", "Placa Carreta 2",
    "Data/Hora Entrada", "Nota Fiscal Saída",
    "Data/Hora Saída", "Status"
]
HEADERS_CANCELADOS = [
    "Seq", "Senha", "Tipo", "CIF/FOB", "Operação",
    "Usuário", "Motorista", "Placa Cavalo", "Placa Carreta 1", "Placa Carreta 2",
    "Data/Hora Entrada", "NF Descarga", "Chave Acesso NF",
    "Nota Fiscal Saída", "Data/Hora Saída", "Status"
]

COL_W_DESC  = [6, 8, 18, 10, 15, 18, 28, 16, 16, 16, 22, 16, 50, 22, 12]
COL_W_CARR  = [6, 8, 18, 10, 15, 18, 28, 16, 16, 16, 22, 18, 22, 12]
COL_W_CANC  = [6, 8, 18, 10, 15, 18, 28, 16, 16, 16, 22, 16, 50, 18, 22, 12]

FILL_CANCEL = PatternFill(start_color="FF4444", end_color="FF4444", fill_type="solid")
FONT_CANCEL = Font(color="FFFFFF", bold=True)
FILL_HEADER = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
FONT_HEADER = Font(color="FFFFFF", bold=True)

ESTILOS_TABELA = {
    "Descarga":     "TableStyleMedium9",
    "Carregamento": "TableStyleMedium4",
    "Cancelados":   "TableStyleMedium3",
}

# ── Utilitários Excel ──────────────────────────────────────────────────────────
def _headers_for(titulo):
    if titulo == "Descarga":     return HEADERS_DESCARGA
    if titulo == "Carregamento": return HEADERS_CARREGAMENTO
    return HEADERS_CANCELADOS

def _widths_for(titulo):
    if titulo == "Descarga":     return COL_W_DESC
    if titulo == "Carregamento": return COL_W_CARR
    return COL_W_CANC

def _aplicar_tabela(ws, titulo):
    nome = f"Tabela_{titulo}"
    if nome in ws.tables:
        del ws.tables[nome]
    ultima_linha = max(ws.max_row, 1)
    ultima_col   = openpyxl.utils.get_column_letter(len(_headers_for(titulo)))
    ref = f"A1:{ultima_col}{ultima_linha}"
    tab = Table(displayName=nome, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name=ESTILOS_TABELA.get(titulo, "TableStyleMedium9"),
        showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(tab)

def _criar_aba(wb, titulo, primeiro=False):
    ws = wb.active if primeiro else wb.create_sheet(titulo)
    ws.title   = titulo
    headers    = _headers_for(titulo)
    widths     = _widths_for(titulo)
    ws.append(headers)
    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill      = FILL_HEADER
        cell.font      = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w
    ws.row_dimensions[1].height = 20
    _aplicar_tabela(ws, titulo)
    return ws

def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        _criar_aba(wb, "Descarga",     primeiro=True)
        _criar_aba(wb, "Carregamento")
        _criar_aba(wb, "Cancelados")
        wb.save(EXCEL_FILE)
    else:
        wb      = load_workbook(EXCEL_FILE)
        alterou = False
        for titulo in ["Descarga", "Carregamento", "Cancelados"]:
            if titulo not in wb.sheetnames:
                _criar_aba(wb, titulo)
                alterou = True
        if alterou:
            wb.save(EXCEL_FILE)

def get_sheet_name(operacao):
    return "Descarga" if operacao.strip().lower() == "descarga" else "Carregamento"

def get_next_seq(operacao):
    wb = load_workbook(EXCEL_FILE)
    return wb[get_sheet_name(operacao)].max_row

def get_next_senha(operacao):
    if not os.path.exists(COUNTER_FILE):
        data = {"carregamento": 0, "descarga": 0}
    else:
        with open(COUNTER_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
    key       = operacao.strip().lower()
    data[key] = (data[key] % 999) + 1
    with open(COUNTER_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    return str(data[key]).zfill(3)

def save_to_excel(row_data, operacao):
    wb  = load_workbook(EXCEL_FILE)
    aba = get_sheet_name(operacao)
    ws  = wb[aba]
    nome = f"Tabela_{aba}"
    if nome in ws.tables:
        del ws.tables[nome]
    ws.append(row_data)
    _aplicar_tabela(ws, aba)
    wb.save(EXCEL_FILE)

def find_row_by_filters(senha=None, placa=None, data_filtro=None, operacao_filtro=None):
    wb         = load_workbook(EXCEL_FILE)
    resultados = []
    abas = []
    if operacao_filtro and operacao_filtro != "Todas":
        abas = [operacao_filtro]
    else:
        abas = ["Descarga", "Carregamento"]

    for aba in abas:
        ws      = wb[aba]
        col_map = {h: i for i, h in enumerate(_headers_for(aba))}
        for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if row[1] is None:
                continue
            status_idx = col_map["Status"]
            status     = str(row[status_idx]).strip().lower() if row[status_idx] else "ativo"
            if status == "cancelado":
                continue
            placa_idx   = col_map["Placa Cavalo"]
            entrada_idx = col_map["Data/Hora Entrada"]
            senha_excel = str(row[1]).zfill(3)
            placa_excel = str(row[placa_idx]).upper().strip() if row[placa_idx] else ""
            match_senha = (not senha) or (senha_excel == senha.zfill(3))
            match_placa = (not placa) or (placa_excel == placa.upper().strip())
            match_data  = True
            if data_filtro and row[entrada_idx]:
                try:
                    dt = row[entrada_idx] if isinstance(row[entrada_idx], datetime) else \
                         datetime.strptime(str(row[entrada_idx]), "%d/%m/%Y %H:%M:%S")
                    match_data = dt.strftime("%d/%m/%Y") == data_filtro
                except:
                    match_data = False
            if match_senha and match_placa and match_data:
                resultados.append((aba, i, row))
    return resultados

def update_saida(aba, row_idx, dt_saida, nota_fiscal=None):
    wb      = load_workbook(EXCEL_FILE)
    ws      = wb[aba]
    col_map = {h: i+1 for i, h in enumerate(_headers_for(aba))}
    ws.cell(row=row_idx, column=col_map["Data/Hora Saída"], value=dt_saida)
    ws.cell(row=row_idx, column=col_map["Status"],          value="Ativo")
    if aba == "Carregamento" and nota_fiscal:
        ws.cell(row=row_idx, column=col_map["Nota Fiscal Saída"], value=nota_fiscal)
    wb.save(EXCEL_FILE)

def cancelar_registro(aba, row_idx):
    wb            = load_workbook(EXCEL_FILE)
    ws_origem     = wb[aba]
    ws_cancelados = wb["Cancelados"]
    headers_orig  = _headers_for(aba)
    headers_canc  = _headers_for("Cancelados")

    vals = {}
    for col_idx, h in enumerate(headers_orig, start=1):
        vals[h] = ws_origem.cell(row=row_idx, column=col_idx).value

    linha_canc = [vals.get(h, "") for h in headers_canc]
    idx_status = headers_canc.index("Status")
    linha_canc[idx_status] = "Cancelado"

    ws_origem.cell(row=row_idx, column=headers_orig.index("Status") + 1, value="Cancelado")
    for col in range(1, len(headers_orig) + 1):
        ws_origem.cell(row=row_idx, column=col).fill = FILL_CANCEL
        ws_origem.cell(row=row_idx, column=col).font = FONT_CANCEL

    nome_canc = "Tabela_Cancelados"
    if nome_canc in ws_cancelados.tables:
        del ws_cancelados.tables[nome_canc]
    ws_cancelados.append(linha_canc)
    ultima = ws_cancelados.max_row
    for col in range(1, len(headers_canc) + 1):
        ws_cancelados.cell(row=ultima, column=col).fill = FILL_CANCEL
        ws_cancelados.cell(row=ultima, column=col).font = FONT_CANCEL
    _aplicar_tabela(ws_cancelados, "Cancelados")
    wb.save(EXCEL_FILE)


# ── ESC/POS: Converte logo para raster ────────────────────────────────────────
def _logo_para_escpos(caminho_logo, max_width_px=400):
    """
    Converte PNG/JPG para bytes ESC/POS raster (GS v 0).
    Compatível com EPSON TM-T20X.
    """
    try:
        from PIL import ImageOps, ImageEnhance
        img = PILImage.open(caminho_logo)

        # Se tiver canal alpha (PNG transparente), cola em fundo branco
        if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
            fundo_branco = PILImage.new("RGB", img.size, (255, 255, 255))
            if img.mode == "P":
                img = img.convert("RGBA")
            fundo_branco.paste(img, mask=img.split()[-1] if img.mode in ("RGBA","LA") else None)
            img = fundo_branco
        else:
            img = img.convert("RGB")

        # Converte para escala de cinza
        img = img.convert("L")

        # Autocontraste para melhorar a binarização
        img = ImageOps.autocontrast(img, cutoff=5)

        # Redimensiona mantendo proporção
        w_orig, h_orig = img.size
        if w_orig > max_width_px:
            ratio = max_width_px / w_orig
            img   = img.resize((max_width_px, int(h_orig * ratio)), PILImage.LANCZOS)

        # Binariza: pixels escuros (< 160) viram preto, resto branco
        img = img.point(lambda x: 0 if x < 160 else 255, "L")

        # Converte para modo "1" (1 bit por pixel)
        img = img.convert("1")

        w, h = img.size
        # Alinha largura para múltiplo de 8
        if w % 8 != 0:
            novo_w = w + (8 - w % 8)
            fundo  = PILImage.new("1", (novo_w, h), 1)  # 1 = branco
            fundo.paste(img, (0, 0))
            img = fundo
            w   = novo_w

        pixels    = list(img.getdata())
        lin_bytes = w // 8
        raw = bytearray()
        for row_i in range(h):
            for byte_i in range(lin_bytes):
                byte_val = 0
                for bit in range(8):
                    px = pixels[row_i * w + byte_i * 8 + bit]
                    # No modo "1" do Pillow: 0 = preto, 255 = branco
                    if px == 0:
                        byte_val |= (0x80 >> bit)
                raw.append(byte_val)

        xl = lin_bytes & 0xFF
        xh = (lin_bytes >> 8) & 0xFF
        yl = h & 0xFF
        yh = (h >> 8) & 0xFF
        return b'\x1dv0' + bytes([0x00, xl, xh, yl, yh]) + bytes(raw)
    except Exception:
        return None


# ── ESC/POS: Monta buffer e imprime ───────────────────────────────────────────
def _imprimir_escpos(senha, usuario, motorista, placa, operacao,
                     cif_fob, tipo, dt_hora, nf="", chave_nf=""):
    """Envia cupom ESC/POS direto para EPSON TM-T20X via win32print."""

    ESC = b'\x1b'
    GS  = b'\x1d'

    INIT          = ESC + b'@'
    ALIGN_LEFT    = ESC + b'a\x00'
    ALIGN_CENTER  = ESC + b'a\x01'
    BOLD_ON       = ESC + b'E\x01'
    BOLD_OFF      = ESC + b'E\x00'
    FONT_NORMAL   = ESC + b'!\x00'
    FONT_2H       = ESC + b'!\x10'   # Altura dupla
    FONT_2HW      = ESC + b'!\x30'   # Altura + largura dupla
    CUT           = GS  + b'VA\x03'  # Corte parcial
    LF            = b'\n'

    COLS = 42 if LARGURA_CUPOM_MM >= 80 else 32

    def enc(texto):
        return str(texto).encode('cp850', errors='replace')

    def linha_sep():
        return b'-' * COLS + LF

    def centralizar(texto):
        t = str(texto)
        pad = max(0, (COLS - len(t)) // 2)
        return enc(' ' * pad + t) + LF

    def campo(label, valor):
        return enc(f"{label:<10}: {valor}") + LF

    buf = bytearray(INIT)

    # Logo
    logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), LOGO_FILE)
    if os.path.exists(logo_path):
        logo_bytes = _logo_para_escpos(logo_path,
                     max_width_px=400 if LARGURA_CUPOM_MM >= 80 else 300)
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

    # Número da senha sozinho em fonte grande (altura+largura dupla)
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
    buf += campo("Placa",      placa)
    buf += campo("Tipo",       tipo)
    buf += campo("Modalidade", cif_fob)
    buf += campo("Data/Hora",  dt_hora)

    # NF Descarga
    if operacao.lower() == "descarga" and (nf or chave_nf):
        buf += linha_sep()
        buf += ALIGN_CENTER + BOLD_ON + enc("NOTA FISCAL DE DESCARGA") + LF + BOLD_OFF
        buf += ALIGN_LEFT
        if nf:
            buf += BOLD_ON + campo("NF N.", nf) + BOLD_OFF
        if chave_nf:
            buf += enc("Chave de Acesso:") + LF
            bloco = COLS
            for i in range(0, len(chave_nf), bloco):
                buf += enc(chave_nf[i:i+bloco]) + LF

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
                hJob = win32print.StartDocPrinter(hPrinter, 1,
                           (f"Senha {senha}", None, "RAW"))
                win32print.StartPagePrinter(hPrinter)
                win32print.WritePrinter(hPrinter, bytes(buf))
                win32print.EndPagePrinter(hPrinter)
                win32print.EndDocPrinter(hPrinter)
            finally:
                win32print.ClosePrinter(hPrinter)
        except ImportError:
            raise RuntimeError(
                "Módulo win32print não encontrado.\n"
                "Execute: pip install pywin32"
            )
    else:
        proc = subprocess.Popen(["lpr", "-l"], stdin=subprocess.PIPE)
        proc.communicate(input=bytes(buf))


# ── Geração do cupom: PDF backup + ESC/POS impressora ─────────────────────────
def gerar_senha_pdf(senha, usuario, motorista, placa, operacao, cif_fob, tipo,
                    dt_hora, nf="", chave_nf=""):
    """
    1. Gera PDF de backup (para arquivo/conferência).
    2. Envia ESC/POS direto para a impressora térmica.
    """
    # ── PDF backup ────────────────────────────────────────────────────────────
    MARGEM_MM    = 3
    largura_pdf  = LARGURA_CUPOM_MM * mm
    margem_pdf   = MARGEM_MM * mm
    nome_arquivo = f"senha_{senha}_{operacao}.pdf"
    altura_pdf   = 250 * mm
    c = canvas.Canvas(nome_arquivo, pagesize=(largura_pdf, altura_pdf))
    y = altura_pdf - (5 * mm)

    def _sep():
        nonlocal y
        c.setStrokeColorRGB(0.5, 0.5, 0.5)
        c.setLineWidth(0.4); c.setDash(2, 2)
        c.line(margem_pdf, y, largura_pdf - margem_pdf, y)
        c.setDash(); y -= 4 * mm

    def _centro(texto, size, bold=False, dep=3):
        nonlocal y
        c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
        c.setFillColorRGB(0, 0, 0)
        c.drawCentredString(largura_pdf / 2, y, str(texto)); y -= dep * mm

    def _esq(texto, size=8, bold=False, dep=4):
        nonlocal y
        c.setFont("Helvetica-Bold" if bold else "Helvetica", size)
        c.setFillColorRGB(0, 0, 0)
        c.drawString(margem_pdf, y, str(texto)); y -= dep * mm

    logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), LOGO_FILE)
    if os.path.exists(logo_path):
        try:
            img = ImageReader(logo_path); iw, ih = img.getSize()
            logo_h = 15 * mm
            logo_w = min(logo_h * (iw / ih), (LARGURA_CUPOM_MM - 8) * mm)
            c.drawImage(logo_path, (largura_pdf - logo_w) / 2, y - logo_h,
                        width=logo_w, height=logo_h,
                        preserveAspectRatio=True, mask="auto")
            y -= logo_h + (4 * mm)
        except:
            y -= 4 * mm

    _sep()
    _centro("SENHA", size=10, bold=True, dep=1)
    c.setFont("Helvetica-Bold", 48)
    lw = c.stringWidth(senha, "Helvetica-Bold", 48)
    c.drawString((largura_pdf - lw) / 2, y - 14 * mm, senha)
    y -= 20 * mm
    _centro(operacao.upper(), size=11, bold=True, dep=3)
    _sep()
    _esq(f"Usuario  : {usuario}");  _esq(f"Motorista: {motorista}")
    _esq(f"Placa    : {placa}");    _esq(f"Tipo     : {tipo}")
    _esq(f"Modalidad: {cif_fob}"); _esq(f"Data/Hora: {dt_hora}")
    if operacao.lower() == "descarga" and (nf or chave_nf):
        _sep(); _centro("NOTA FISCAL DE DESCARGA", size=8, bold=True, dep=3)
        if nf: _esq(f"NF N.: {nf}", bold=True)
        if chave_nf:
            _esq("Chave de Acesso:", size=7, dep=3)
            bloco = 22 if LARGURA_CUPOM_MM >= 80 else 18
            for i in range(0, len(chave_nf), bloco):
                _esq(chave_nf[i:i+bloco], size=7, dep=3)
    y -= 3 * mm; _sep(); _centro("* * *  FIM  * * *", size=8, dep=3)
    c.save()

    # ── Impressão ESC/POS ─────────────────────────────────────────────────────
    try:
        _imprimir_escpos(senha, usuario, motorista, placa, operacao,
                         cif_fob, tipo, dt_hora, nf, chave_nf)
    except Exception as e:
        messagebox.showwarning("Impressão",
            f"Erro na impressão ESC/POS:\n{e}\n\n"
            f"PDF de backup salvo em:\n{nome_arquivo}\n\n"
            "Verifique se a impressora está configurada como padrão\n"
            "e se o módulo pywin32 está instalado.")

    return nome_arquivo


# ── Widget mini-calendário ─────────────────────────────────────────────────────
class DateEntry(ttk.Frame):
    """Campo de data com botão que abre mini calendário."""
    def __init__(self, parent, **kwargs):
        super().__init__(parent)
        self._var = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        self._entry = tb.Entry(self, textvariable=self._var, width=13)
        self._entry.pack(side=LEFT)
        tb.Button(self, text="📅", width=3, bootstyle=(SECONDARY, OUTLINE),
                  command=self._abrir_calendario).pack(side=LEFT, padx=(2, 0))

    def _abrir_calendario(self):
        try:
            dlg = DatePickerDialog(
                parent=self, title="Selecionar data",
                firstweekday=0, startdate=datetime.now()
            )
            if dlg.date_selected:
                self._var.set(dlg.date_selected.strftime("%d/%m/%Y"))
        except Exception:
            self._calendario_manual()

    def _calendario_manual(self):
        top = tk.Toplevel(self)
        top.title("Selecionar Data"); top.resizable(False, False); top.grab_set()
        hoje = datetime.now()
        self._cal_ano = tk.IntVar(value=hoje.year)
        self._cal_mes = tk.IntVar(value=hoje.month)
        nav = ttk.Frame(top); nav.pack(fill=X, padx=5, pady=5)
        tb.Button(nav, text="◀", width=3, bootstyle=SECONDARY,
                  command=lambda: self._cal_navegar(-1, top)).pack(side=LEFT)
        self._cal_titulo = ttk.Label(nav, text="", font=("Arial", 11, "bold"),
                                     width=18, anchor="center")
        self._cal_titulo.pack(side=LEFT, expand=True)
        tb.Button(nav, text="▶", width=3, bootstyle=SECONDARY,
                  command=lambda: self._cal_navegar(1, top)).pack(side=RIGHT)
        self._cal_frame = ttk.Frame(top); self._cal_frame.pack(padx=5, pady=5)
        self._cal_renderizar(top)

    def _cal_navegar(self, delta, top):
        mes = self._cal_mes.get() + delta; ano = self._cal_ano.get()
        if mes > 12: mes = 1;  ano += 1
        if mes < 1:  mes = 12; ano -= 1
        self._cal_mes.set(mes); self._cal_ano.set(ano); self._cal_renderizar(top)

    def _cal_renderizar(self, top):
        import calendar
        for w in self._cal_frame.winfo_children(): w.destroy()
        ano = self._cal_ano.get(); mes = self._cal_mes.get()
        meses_pt = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho",
                    "Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"]
        self._cal_titulo.config(text=f"{meses_pt[mes-1]} {ano}")
        dias_sem = ["Seg","Ter","Qua","Qui","Sex","Sáb","Dom"]
        for col, d in enumerate(dias_sem):
            ttk.Label(self._cal_frame, text=d, width=4,
                      font=("Arial", 9, "bold"), anchor="center").grid(row=0, column=col, padx=1, pady=1)
        cal = calendar.monthcalendar(ano, mes); hoje = datetime.now()
        for row_idx, semana in enumerate(cal, start=1):
            for col_idx, dia in enumerate(semana):
                if dia == 0:
                    ttk.Label(self._cal_frame, text="", width=4).grid(row=row_idx, column=col_idx)
                else:
                    eh_hoje = (dia == hoje.day and mes == hoje.month and ano == hoje.year)
                    estilo  = SUCCESS if eh_hoje else (SECONDARY, OUTLINE)
                    tb.Button(self._cal_frame, text=str(dia), width=4, bootstyle=estilo,
                              command=lambda d=dia, m=mes, a=ano, t=top:
                                  self._selecionar_dia(d, m, a, t)
                    ).grid(row=row_idx, column=col_idx, padx=1, pady=1)

    def _selecionar_dia(self, dia, mes, ano, top):
        self._var.set(f"{dia:02d}/{mes:02d}/{ano}"); top.destroy()

    def get(self): return self._var.get()
    def set(self, valor): self._var.set(valor)


# ── Interface Principal ────────────────────────────────────────────────────────
class App(tb.Window):
    def __init__(self):
        super().__init__(themename="flatly")
        self.title("Controle de Veículos")
        self.geometry("1150x750")
        self.resizable(True, True)
        init_excel()
        self._build_ui()

    def _build_ui(self):
        nb = ttk.Notebook(self)
        nb.pack(fill=BOTH, expand=True, padx=10, pady=10)
        self.tab_entrada    = ttk.Frame(nb)
        self.tab_saida      = ttk.Frame(nb)
        self.tab_registros  = ttk.Frame(nb)
        self.tab_cancelados = ttk.Frame(nb)
        nb.add(self.tab_entrada,    text="  📥 Entrada  ")
        nb.add(self.tab_saida,      text="  📤 Saída  ")
        nb.add(self.tab_registros,  text="  📋 Registros  ")
        nb.add(self.tab_cancelados, text="  ❌ Cancelados  ")
        self._build_tab_entrada()
        self._build_tab_saida()
        self._build_tab_registros()
        self._build_tab_cancelados()

    # ──────────────── ABA ENTRADA ────────────────
    def _build_tab_entrada(self):
        frame = ttk.LabelFrame(self.tab_entrada, text="Cadastro de Entrada", padding=15)
        frame.pack(fill=X, padx=15, pady=15)

        ttk.Label(frame, text="Usuário *").grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.ent_usuario = tb.Entry(frame, width=25)
        self.ent_usuario.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(frame, text="Nome do motorista *").grid(row=0, column=2, sticky=W, padx=5, pady=5)
        self.ent_motorista = tb.Entry(frame, width=35)
        self.ent_motorista.grid(row=0, column=3, padx=5, pady=5)

        ttk.Label(frame, text="Placa do cavalo *").grid(row=1, column=0, sticky=W, padx=5, pady=5)
        self.ent_placa_cavalo = tb.Entry(frame, width=20)
        self.ent_placa_cavalo.grid(row=1, column=1, padx=5, pady=5)

        ttk.Label(frame, text="Placa carreta 1").grid(row=1, column=2, sticky=W, padx=5, pady=5)
        self.ent_placa_carreta1 = tb.Entry(frame, width=20)
        self.ent_placa_carreta1.grid(row=1, column=3, padx=5, pady=5)

        ttk.Label(frame, text="Placa carreta 2").grid(row=2, column=0, sticky=W, padx=5, pady=5)
        self.ent_placa_carreta2 = tb.Entry(frame, width=20)
        self.ent_placa_carreta2.grid(row=2, column=1, padx=5, pady=5)

        ttk.Label(frame, text="Tipo do veículo *").grid(row=2, column=2, sticky=W, padx=5, pady=5)
        self.cmb_tipo = ttk.Combobox(frame,
            values=["Truck","Bitruck","Carreta Simples","Carreta Dupla",
                    "Vanderleia","Rodotrem","Outro"],
            width=25, state="readonly")
        self.cmb_tipo.grid(row=2, column=3, padx=5, pady=5)
        self.cmb_tipo.set("Carreta Simples")

        ttk.Label(frame, text="CIF ou FOB *").grid(row=3, column=0, sticky=W, padx=5, pady=5)
        self.cmb_cif_fob = ttk.Combobox(frame, values=["CIF","FOB"], width=18, state="readonly")
        self.cmb_cif_fob.grid(row=3, column=1, padx=5, pady=5)
        self.cmb_cif_fob.set("CIF")

        ttk.Label(frame, text="Operação *").grid(row=3, column=2, sticky=W, padx=5, pady=5)
        self.cmb_operacao = ttk.Combobox(frame,
            values=["Descarga","Carregamento"], width=18, state="readonly")
        self.cmb_operacao.grid(row=3, column=3, padx=5, pady=5)
        self.cmb_operacao.set("Descarga")
        self.cmb_operacao.bind("<<ComboboxSelected>>", self._alternar_campos_operacao)

        self.lbl_nf_desc = ttk.Label(frame, text="Nº Nota Fiscal (descarga)")
        self.lbl_nf_desc.grid(row=4, column=0, sticky=W, padx=5, pady=5)
        self.ent_nf_desc = tb.Entry(frame, width=25)
        self.ent_nf_desc.grid(row=4, column=1, padx=5, pady=5)

        self.lbl_chave_nf = ttk.Label(frame, text="Chave de Acesso NF (44 dígitos)")
        self.lbl_chave_nf.grid(row=4, column=2, sticky=W, padx=5, pady=5)
        self.ent_chave_nf = tb.Entry(frame, width=45)
        self.ent_chave_nf.grid(row=4, column=3, padx=5, pady=5, sticky=W)

        botoes = ttk.Frame(self.tab_entrada)
        botoes.pack(fill=X, padx=15, pady=10)
        tb.Button(botoes,
            text="✅  Registrar entrada e imprimir senha",
            bootstyle=SUCCESS, command=self._registrar_entrada
        ).pack(side=LEFT, padx=5)

        self.lbl_ultima_senha = ttk.Label(self.tab_entrada,
            text="Última senha gerada: ---", font=("Arial", 12, "bold"))
        self.lbl_ultima_senha.pack(anchor=W, padx=20, pady=5)
        self._alternar_campos_operacao()

    def _alternar_campos_operacao(self, event=None):
        is_desc = self.cmb_operacao.get().strip().lower() == "descarga"
        if is_desc:
            self.lbl_nf_desc.grid();  self.ent_nf_desc.grid()
            self.lbl_chave_nf.grid(); self.ent_chave_nf.grid()
        else:
            self.lbl_nf_desc.grid_remove();  self.ent_nf_desc.grid_remove()
            self.lbl_chave_nf.grid_remove(); self.ent_chave_nf.grid_remove()

    def _registrar_entrada(self):
        usuario      = self.ent_usuario.get().strip()
        motorista    = self.ent_motorista.get().strip()
        placa_cavalo = self.ent_placa_cavalo.get().strip().upper()
        placa_carr1  = self.ent_placa_carreta1.get().strip().upper()
        placa_carr2  = self.ent_placa_carreta2.get().strip().upper()
        tipo         = self.cmb_tipo.get().strip()
        cif_fob      = self.cmb_cif_fob.get().strip()
        operacao     = self.cmb_operacao.get().strip()

        if not usuario or not motorista or not placa_cavalo or not tipo or not cif_fob or not operacao:
            messagebox.showerror("Erro", "Preencha todos os campos obrigatórios com *.")
            return

        nf_desc  = ""
        chave_nf = ""
        if operacao.lower() == "descarga":
            nf_desc  = self.ent_nf_desc.get().strip()
            chave_nf = self.ent_chave_nf.get().strip()
            if chave_nf and len(chave_nf) != 44:
                if not messagebox.askyesno("Atenção",
                        f"A chave de acesso tem {len(chave_nf)} dígitos (esperado: 44).\n"
                        "Deseja continuar mesmo assim?"):
                    return

        dt_entrada = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        senha      = get_next_senha(operacao)
        seq        = get_next_seq(operacao)

        if operacao.lower() == "descarga":
            row = [seq, senha, tipo, cif_fob, operacao, usuario,
                   motorista, placa_cavalo, placa_carr1, placa_carr2,
                   dt_entrada, nf_desc, chave_nf, "", "Ativo"]
        else:
            row = [seq, senha, tipo, cif_fob, operacao, usuario,
                   motorista, placa_cavalo, placa_carr1, placa_carr2,
                   dt_entrada, "", "", "Ativo"]

        save_to_excel(row, operacao)
        gerar_senha_pdf(senha, usuario, motorista, placa_cavalo, operacao,
                        cif_fob, tipo, dt_entrada, nf_desc, chave_nf)

        self.lbl_ultima_senha.config(text=f"Última senha: {senha}  —  {operacao}  —  {usuario}")
        messagebox.showinfo("Sucesso", f"Entrada registrada!\nSenha gerada: {senha}")
        self._limpar_entrada()
        self._carregar_registros()

    def _limpar_entrada(self):
        for w in [self.ent_usuario, self.ent_motorista, self.ent_placa_cavalo,
                  self.ent_placa_carreta1, self.ent_placa_carreta2,
                  self.ent_nf_desc, self.ent_chave_nf]:
            w.delete(0, tk.END)
        self.cmb_tipo.set("Carreta Simples")
        self.cmb_cif_fob.set("CIF")
        self.cmb_operacao.set("Descarga")
        self._alternar_campos_operacao()

    # ──────────────── ABA SAÍDA ────────────────
    def _build_tab_saida(self):
        frame_busca = ttk.LabelFrame(self.tab_saida, text="Buscar registro", padding=15)
        frame_busca.pack(fill=X, padx=15, pady=15)

        ttk.Label(frame_busca, text="Senha").grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.busca_senha = tb.Entry(frame_busca, width=10)
        self.busca_senha.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(frame_busca, text="Placa").grid(row=0, column=2, sticky=W, padx=5, pady=5)
        self.busca_placa = tb.Entry(frame_busca, width=14)
        self.busca_placa.grid(row=0, column=3, padx=5, pady=5)

        ttk.Label(frame_busca, text="Operação").grid(row=0, column=4, sticky=W, padx=5, pady=5)
        self.busca_operacao = ttk.Combobox(frame_busca,
            values=["Todas", "Descarga", "Carregamento"], width=14, state="readonly")
        self.busca_operacao.grid(row=0, column=5, padx=5, pady=5)
        self.busca_operacao.set("Todas")

        ttk.Label(frame_busca, text="Data").grid(row=0, column=6, sticky=W, padx=5, pady=5)
        self.busca_data = DateEntry(frame_busca)
        self.busca_data.grid(row=0, column=7, padx=5, pady=5)

        tb.Button(frame_busca, text="🔍 Buscar",
                  bootstyle=INFO, command=self._buscar_registro_saida
        ).grid(row=0, column=8, padx=10, pady=5)

        frame_lista = ttk.LabelFrame(self.tab_saida, text="Resultados encontrados", padding=10)
        frame_lista.pack(fill=BOTH, expand=True, padx=15, pady=5)

        colunas  = ["Aba","Linha","Senha","Operação","Usuário","Motorista","Placa","Entrada","Status","Saída"]
        larguras = [100, 55, 65, 110, 100, 160, 100, 150, 80, 150]
        self.tree_saida = ttk.Treeview(frame_lista, columns=colunas, show="headings", height=10)
        for col, w in zip(colunas, larguras):
            self.tree_saida.heading(col, text=col)
            self.tree_saida.column(col, width=w, anchor="center")
        self.tree_saida.tag_configure("cancelado", background="#FF4444", foreground="white")
        sy = ttk.Scrollbar(frame_lista, orient=VERTICAL,   command=self.tree_saida.yview)
        sx = ttk.Scrollbar(frame_lista, orient=HORIZONTAL, command=self.tree_saida.xview)
        self.tree_saida.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side=RIGHT, fill=Y)
        sx.pack(side=BOTTOM, fill=X)
        self.tree_saida.pack(fill=BOTH, expand=True)

        frame_acoes = ttk.LabelFrame(self.tab_saida, text="Ações", padding=15)
        frame_acoes.pack(fill=X, padx=15, pady=10)

        self.lbl_nf_saida = ttk.Label(frame_acoes, text="Nota Fiscal Saída (carregamento) *")
        self.lbl_nf_saida.grid(row=0, column=0, sticky=W, padx=5, pady=5)
        self.ent_nota_fiscal = tb.Entry(frame_acoes, width=25)
        self.ent_nota_fiscal.grid(row=0, column=1, padx=5, pady=5)

        tb.Button(frame_acoes, text="🚚  Dar Baixa na Saída",
                  bootstyle=WARNING, command=self._dar_baixa_saida, width=24
        ).grid(row=0, column=2, padx=10, pady=5)

        tb.Button(frame_acoes, text="❌  Cancelar Registro",
                  bootstyle=DANGER, command=self._cancelar_registro, width=24
        ).grid(row=0, column=3, padx=10, pady=5)

    def _buscar_registro_saida(self):
        for item in self.tree_saida.get_children():
            self.tree_saida.delete(item)
        resultados = find_row_by_filters(
            senha=self.busca_senha.get().strip() or None,
            placa=self.busca_placa.get().strip() or None,
            data_filtro=self.busca_data.get().strip() or None,
            operacao_filtro=self.busca_operacao.get().strip()
        )
        if not resultados:
            messagebox.showinfo("Busca", "Nenhum registro ativo encontrado.")
            return
        for aba, linha, row in resultados:
            col_map = {h: i for i, h in enumerate(_headers_for(aba))}
            status  = row[col_map["Status"]] if "Status" in col_map else "Ativo"
            saida   = row[col_map.get("Data/Hora Saída", -1)] or "Pendente"
            usuario = row[col_map.get("Usuário", 5)] or ""
            tag     = "cancelado" if str(status).lower() == "cancelado" else ""
            self.tree_saida.insert("", END, tags=(tag,),
                values=[aba, linha, row[1], row[4], usuario,
                        row[col_map["Motorista"]], row[col_map["Placa Cavalo"]],
                        row[col_map["Data/Hora Entrada"]],
                        status or "Ativo", saida])

    def _dar_baixa_saida(self):
        sel = self.tree_saida.selection()
        if not sel:
            messagebox.showwarning("Atenção", "Selecione um registro na lista.")
            return
        valores  = self.tree_saida.item(sel[0], "values")
        aba      = valores[0]
        linha    = int(valores[1])
        operacao = str(valores[3]).strip().lower()
        nota     = self.ent_nota_fiscal.get().strip()
        dt_saida = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

        if operacao == "carregamento" and not nota:
            messagebox.showerror("Campo obrigatório",
                "A Nota Fiscal de Saída é obrigatória para CARREGAMENTO.\n"
                "Por favor, informe o número da nota fiscal antes de dar baixa.")
            self.ent_nota_fiscal.focus_set()
            return

        update_saida(aba, linha, dt_saida, nota or None)
        messagebox.showinfo("Sucesso", f"Saída registrada às {dt_saida}.")
        self.ent_nota_fiscal.delete(0, tk.END)
        self._buscar_registro_saida()
        self._carregar_registros()
        self._carregar_cancelados()

    def _cancelar_registro(self):
        sel = self.tree_saida.selection()
        if not sel:
            messagebox.showwarning("Atenção", "Selecione um registro na lista.")
            return
        valores = self.tree_saida.item(sel[0], "values")
        aba     = valores[0]
        linha   = int(valores[1])
        senha   = valores[2]
        motor   = valores[5]
        if not messagebox.askyesno("Cancelar Registro",
                f"Tem certeza que deseja CANCELAR?\n\nSenha: {senha}\nMotorista: {motor}"):
            return
        cancelar_registro(aba, linha)
        messagebox.showinfo("Cancelado", f"Registro da senha {senha} cancelado.")
        self._buscar_registro_saida()
        self._carregar_registros()
        self._carregar_cancelados()

    # ──────────────── ABA REGISTROS ────────────────
    def _build_tab_registros(self):
        topo = ttk.Frame(self.tab_registros)
        topo.pack(fill=X, padx=10, pady=10)
        ttk.Label(topo, text="Visualizar aba:").pack(side=LEFT, padx=5)
        self.cmb_visualiza_aba = ttk.Combobox(topo,
            values=["Descarga","Carregamento"], width=20, state="readonly")
        self.cmb_visualiza_aba.pack(side=LEFT, padx=5)
        self.cmb_visualiza_aba.set("Descarga")
        self.cmb_visualiza_aba.bind("<<ComboboxSelected>>", lambda e: self._carregar_registros())
        tb.Button(topo, text="🔄 Atualizar",
                  bootstyle=SECONDARY, command=self._carregar_registros).pack(side=LEFT, padx=5)
        tb.Button(topo, text="📂 Abrir Excel",
                  bootstyle=INFO, command=self._abrir_excel).pack(side=LEFT, padx=5)

        self._frame_tree_reg = ttk.Frame(self.tab_registros)
        self._frame_tree_reg.pack(fill=BOTH, expand=True, padx=10, pady=5)
        self.tree_registros = None
        self._carregar_registros()

    def _carregar_registros(self):
        aba     = self.cmb_visualiza_aba.get() if hasattr(self, "cmb_visualiza_aba") else "Descarga"
        headers = _headers_for(aba)

        if self.tree_registros is None or list(self.tree_registros["columns"]) != headers:
            for w in self._frame_tree_reg.winfo_children():
                w.destroy()
            self.tree_registros = ttk.Treeview(self._frame_tree_reg, columns=headers, show="headings")
            self.tree_registros.tag_configure("cancelado", background="#FFCCCC")
            for col in headers:
                self.tree_registros.heading(col, text=col)
                self.tree_registros.column(col, width=110, anchor="center")
            sy = ttk.Scrollbar(self._frame_tree_reg, orient=VERTICAL,   command=self.tree_registros.yview)
            sx = ttk.Scrollbar(self._frame_tree_reg, orient=HORIZONTAL, command=self.tree_registros.xview)
            self.tree_registros.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
            sy.pack(side=RIGHT, fill=Y)
            sx.pack(side=BOTTOM, fill=X)
            self.tree_registros.pack(fill=BOTH, expand=True)

        for item in self.tree_registros.get_children():
            self.tree_registros.delete(item)

        wb         = load_workbook(EXCEL_FILE)
        ws         = wb[aba]
        idx_status = headers.index("Status")
        for row in ws.iter_rows(min_row=2, values_only=True):
            status = str(row[idx_status]).strip().lower() if row[idx_status] else "ativo"
            tag    = "cancelado" if status == "cancelado" else ""
            self.tree_registros.insert("", END, tags=(tag,),
                values=[v if v is not None else "" for v in row])

    # ──────────────── ABA CANCELADOS ────────────────
    def _build_tab_cancelados(self):
        topo = ttk.Frame(self.tab_cancelados)
        topo.pack(fill=X, padx=10, pady=10)
        tb.Button(topo, text="🔄 Atualizar",
                  bootstyle=SECONDARY, command=self._carregar_cancelados).pack(side=LEFT, padx=5)
        tb.Button(topo, text="📂 Abrir Excel",
                  bootstyle=INFO, command=self._abrir_excel).pack(side=LEFT, padx=5)
        ttk.Label(topo, text="Todos os registros cancelados aparecem aqui.",
                  foreground="red").pack(side=LEFT, padx=15)

        frame_tree = ttk.Frame(self.tab_cancelados)
        frame_tree.pack(fill=BOTH, expand=True, padx=10, pady=5)
        headers = _headers_for("Cancelados")
        self.tree_cancelados = ttk.Treeview(frame_tree, columns=headers, show="headings")
        self.tree_cancelados.tag_configure("cancelado", background="#FFCCCC")
        for col in headers:
            self.tree_cancelados.heading(col, text=col)
            self.tree_cancelados.column(col, width=110, anchor="center")
        sy = ttk.Scrollbar(frame_tree, orient=VERTICAL,   command=self.tree_cancelados.yview)
        sx = ttk.Scrollbar(frame_tree, orient=HORIZONTAL, command=self.tree_cancelados.xview)
        self.tree_cancelados.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sy.pack(side=RIGHT, fill=Y)
        sx.pack(side=BOTTOM, fill=X)
        self.tree_cancelados.pack(fill=BOTH, expand=True)
        self._carregar_cancelados()

    def _carregar_cancelados(self):
        for item in self.tree_cancelados.get_children():
            self.tree_cancelados.delete(item)
        wb = load_workbook(EXCEL_FILE)
        ws = wb["Cancelados"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            self.tree_cancelados.insert("", END, tags=("cancelado",),
                values=[v if v is not None else "" for v in row])

    def _abrir_excel(self):
        try:
            if platform.system() == "Windows":
                os.startfile(EXCEL_FILE)
            elif platform.system() == "Darwin":
                subprocess.run(["open", EXCEL_FILE], check=False)
            else:
                subprocess.run(["xdg-open", EXCEL_FILE], check=False)
        except:
            messagebox.showerror("Erro", "Não foi possível abrir o arquivo Excel.")


# ── Iniciar ────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()