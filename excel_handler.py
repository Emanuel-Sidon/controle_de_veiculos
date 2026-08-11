"""
Modificado para resolver caminhos quando empacotado com PyInstaller.
Arquivo reorganizado para separar recursos empacotados (somente leitura) de dados do usuário (graváveis).
Inclui proteção/desproteção de planilhas baseada em senha definida em config.json (excel_password).
"""
import os
import sys
import json
import shutil
from datetime import datetime
from typing import List, Tuple, Dict, Any, Optional

import openpyxl
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.worksheet import Worksheet

# Importa módulo de configuração (config.py deve estar presente)
import config as cfg

# ── RESOURCE_DIR: resolve quando empacotado com PyInstaller (recursos somente leitura)
RESOURCE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))

# ── DATA_DIR: diretório gravável por usuário (onde armazenaremos Excel e contador)
APPDATA_DIR = os.getenv("APPDATA") or os.path.expanduser("~")
DATA_DIR = getattr(cfg, "DATA_DIR", os.path.join(APPDATA_DIR, "ControleDeVeiculos"))
os.makedirs(DATA_DIR, exist_ok=True)

# ── Caminhos
EXCEL_FILE = os.path.join(DATA_DIR, "controle_veiculos.xlsx")
COUNTER_FILE = os.path.join(DATA_DIR, "contador_senha.json")
TEMPLATE_EXCEL = os.path.join(RESOURCE_DIR, "controle_veiculos.xlsx")  # incluído no bundle como template

# ── Colunas por aba ─────────────────────────────────────────────────────────
HEADERS_DESCARGA = [
    "Seq", "Senha", "Tipo", "CIF/FOB", "Operação",
    "Usuário", "Motorista", "Telefone", "Placa Cavalo", "Placa Carreta 1", "Placa Carreta 2",
    "Data/Hora Entrada", "NF Descarga", "Chave Acesso NF",
    "Data/Hora Saída", "Status"
]

HEADERS_CARREGAMENTO = [
    "Seq", "Senha", "Tipo", "CIF/FOB", "Operação",
    "Usuário", "Motorista", "Telefone", "Placa Cavalo", "Placa Carreta 1", "Placa Carreta 2",
    "Data/Hora Entrada", "Nota Fiscal Saída",
    "Data/Hora Saída", "Status"
]

HEADERS_CANCELADOS = [
    "Seq", "Senha", "Tipo", "CIF/FOB", "Operação",
    "Usuário", "Motorista", "Telefone", "Placa Cavalo", "Placa Carreta 1", "Placa Carreta 2",
    "Data/Hora Entrada", "NF Descarga", "Chave Acesso NF",
    "Nota Fiscal Saída", "Data/Hora Saída", "Status"
]

COL_W_DESC = [6, 8, 18, 10, 15, 18, 28, 15, 16, 16, 16, 22, 16, 50, 22, 12]
COL_W_CARR = [6, 8, 18, 10, 15, 18, 28, 15, 16, 16, 16, 22, 18, 22, 12]
COL_W_CANC = [6, 8, 18, 10, 15, 18, 28, 15, 16, 16, 16, 22, 16, 50, 18, 22, 12]

FILL_CANCEL = PatternFill(start_color="FF4444", end_color="FF4444", fill_type="solid")
FONT_CANCEL = Font(color="FFFFFF", bold=True)
FILL_HEADER = PatternFill(start_color="1F3864", end_color="1F3864", fill_type="solid")
FONT_HEADER = Font(color="FFFFFF", bold=True)

ESTILOS_TABELA = {
    "Descarga": "TableStyleMedium9",
    "Carregamento": "TableStyleMedium4",
    "Cancelados": "TableStyleMedium3",
}

# ── Utilitários Excel ────────────────────────────────────────────────────────

def get_headers_for(titulo: str) -> List[str]:
    """Retorna os cabeçalhos apropriados com base na aba."""
    if titulo == "Descarga":
        return HEADERS_DESCARGA
    if titulo == "Carregamento":
        return HEADERS_CARREGAMENTO
    return HEADERS_CANCELADOS


def _widths_for(titulo: str) -> List[int]:
    """Retorna as larguras das colunas com base na aba."""
    if titulo == "Descarga":
        return COL_W_DESC
    if titulo == "Carregamento":
        return COL_W_CARR
    return COL_W_CANC


def _aplicar_tabela(ws: Worksheet, titulo: str) -> None:
    """Aplica o estilo de tabela do Excel para a aba especificada."""
    nome = f"Tabela_{titulo}"
    if nome in ws.tables:
        del ws.tables[nome]
        
    ultima_linha = max(ws.max_row, 1)
    ultima_col = openpyxl.utils.get_column_letter(len(get_headers_for(titulo)))
    ref = f"A1:{ultima_col}{ultima_linha}"
    
    tab = Table(displayName=nome, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name=ESTILOS_TABELA.get(titulo, "TableStyleMedium9"),
        showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False
    )
    ws.add_table(tab)

# ---------------- Proteção das planilhas (via openpyxl) ----------------

def _get_excel_password() -> str:
    """Lê a senha do excel do config.json (se disponível)."""
    try:
        config_path = os.path.join(DATA_DIR, "config.json")
        if os.path.exists(config_path):
            with open(config_path, "r", encoding="utf-8") as f:
                cfg_data = json.load(f)
            return cfg_data.get("excel_password") or ""
    except Exception:
        pass
    return ""


def protect_all_sheets(password: str) -> None:
    """Protege todas as planilhas do arquivo com a senha fornecida."""
    if not password:
        return
    wb = load_workbook(EXCEL_FILE)
    for ws in wb.worksheets:
        # ativa proteção e define a senha
        ws.protection.sheet = True
        try:
            ws.protection.password = password
        except Exception:
            # algumas versões do openpyxl podem ter API diferente; set attrs directly
            try:
                ws.protection.set_password(password)
            except Exception:
                pass
        # permitir selecionar células desbloqueadas
        ws.protection.selectLockedCells = False
        ws.protection.selectUnlockedCells = True
    wb.save(EXCEL_FILE)
    wb.close()


def unprotect_all_sheets(password: str) -> None:
    """Remove a proteção de todas as planilhas (API openpyxl não exige senha para isso via código)."""
    wb = load_workbook(EXCEL_FILE)
    for ws in wb.worksheets:
        try:
            ws.protection.sheet = False
            ws.protection.password = None
        except Exception:
            try:
                ws.protection.set_password(None)
            except Exception:
                pass
    wb.save(EXCEL_FILE)
    wb.close()

# ---------------------------------------------------------------------

def _criar_aba(wb: Workbook, titulo: str, primeiro: bool = False) -> Worksheet:
    """Cria uma nova aba e configura os cabeçalhos e larguras."""
    ws = wb.active if primeiro else wb.create_sheet(titulo)
    ws.title = titulo
    headers = get_headers_for(titulo)
    widths = _widths_for(titulo)
    
    ws.append(headers)
    for col_idx, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = FILL_HEADER
        cell.font = FONT_HEADER
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = w
        
    ws.row_dimensions[1].height = 20
    _aplicar_tabela(ws, titulo)
    return ws


def init_excel() -> None:
    """Inicializa o arquivo Excel criando as abas necessárias, caso não existam.

    Se existir um template empacotado (TEMPLATE_EXCEL), copia-o para o DATA_DIR na primeira execução.
    Caso contrário cria um novo Workbook conforme o comportamento anterior.
    Após criar ou atualizar o arquivo, aplica proteção se a senha estiver configurada.
    """
    created = False
    if not os.path.exists(EXCEL_FILE):
        # Tentar copiar template do bundle
        try:
            if os.path.exists(TEMPLATE_EXCEL):
                shutil.copyfile(TEMPLATE_EXCEL, EXCEL_FILE)
                created = True
            else:
                wb = Workbook()
                _criar_aba(wb, "Descarga", primeiro=True)
                _criar_aba(wb, "Carregamento")
                _criar_aba(wb, "Cancelados")
                wb.save(EXCEL_FILE)
                wb.close()
                created = True
        except Exception:
            # fallback: criar novo
            wb = Workbook()
            _criar_aba(wb, "Descarga", primeiro=True)
            _criar_aba(wb, "Carregamento")
            _criar_aba(wb, "Cancelados")
            wb.save(EXCEL_FILE)
            wb.close()
            created = True
    else:
        wb = load_workbook(EXCEL_FILE)
        alterou = False
        for titulo in ["Descarga", "Carregamento", "Cancelados"]:
            if titulo not in wb.sheetnames:
                _criar_aba(wb, titulo)
                alterou = True
        if alterou:
            wb.save(EXCEL_FILE)
        wb.close()

    # Aplicar proteção se configurada
    pwd = _get_excel_password()
    if pwd:
        try:
            protect_all_sheets(pwd)
        except Exception:
            pass


def get_sheet_name(operacao: str) -> str:
    """Retorna o nome da aba com base na operação selecionada."""
    return "Descarga" if operacao.strip().lower() == "descarga" else "Carregamento"


def get_next_seq(operacao: str) -> int:
    """Retorna a próxima sequência disponível (baseada na última linha do Excel)."""
    wb = load_workbook(EXCEL_FILE)
    seq = wb[get_sheet_name(operacao)].max_row
    wb.close()
    return seq


def get_next_senha(operacao: str) -> str:
    """Lê e incrementa o contador de senhas, salvando no arquivo JSON."""
    if not os.path.exists(COUNTER_FILE):
        data = {"carregamento": 0, "descarga": 0}
    else:
        try:
            with open(COUNTER_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
        except (json.JSONDecodeError, FileNotFoundError):
            data = {"carregamento": 0, "descarga": 0}

    key = operacao.strip().lower()
    if key not in data:
        data[key] = 0

    data[key] = (data[key] % 999) + 1
    
    with open(COUNTER_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
        
    return str(data[key]).zfill(3)


def save_to_excel(row_data: List[Any], operacao: str) -> None:
    """Salva os dados de uma nova entrada no Excel (desprotege/protege automaticamente)."""
    pwd = _get_excel_password()
    if pwd:
        try:
            unprotect_all_sheets(pwd)
        except Exception:
            pass

    wb = load_workbook(EXCEL_FILE)
    aba = get_sheet_name(operacao)
    ws = wb[aba]
    
    nome_tabela = f"Tabela_{aba}"
    if nome_tabela in ws.tables:
        del ws.tables[nome_tabela]
        
    ws.append(row_data)
    _aplicar_tabela(ws, aba)
    wb.save(EXCEL_FILE)
    wb.close()

    if pwd:
        try:
            protect_all_sheets(pwd)
        except Exception:
            pass


def find_row_by_filters(
    senha: Optional[str] = None, 
    placa: Optional[str] = None, 
    data_filtro: Optional[str] = None, 
    operacao_filtro: Optional[str] = None
) -> List[Tuple[str, int, Tuple[Any, ...]]]:
    """Busca registros no Excel com base em filtros."""
    wb = load_workbook(EXCEL_FILE, data_only=True)
    resultados = []
    
    if operacao_filtro and operacao_filtro != "Todas":
        abas = [operacao_filtro]
    else:
        abas = ["Descarga", "Carregamento"]

    for aba in abas:
        if aba not in wb.sheetnames:
            continue
            
        ws = wb[aba]
        col_map = {h: i for i, h in enumerate(get_headers_for(aba))}
        
        for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if row[1] is None:
                continue
                
            status_idx = col_map.get("Status", -1)
            status = str(row[status_idx]).strip().lower() if status_idx >= 0 and row[status_idx] else "ativo"
            
            if status == "cancelado":
                continue
                
            placa_idx = col_map.get("Placa Cavalo", -1)
            entrada_idx = col_map.get("Data/Hora Entrada", -1)
            
            senha_excel = str(row[1]).zfill(3)
            placa_excel = str(row[placa_idx]).upper().strip() if placa_idx >= 0 and row[placa_idx] else ""
            
            match_senha = (not senha) or (senha_excel == senha.zfill(3))
            match_placa = (not placa) or (placa_excel == placa.upper().strip())
            match_data = True
            
            if data_filtro and entrada_idx >= 0 and row[entrada_idx]:
                try:
                    dt = row[entrada_idx] if isinstance(row[entrada_idx], datetime) else \
                         datetime.strptime(str(row[entrada_idx]), "%d/%m/%Y %H:%M:%S")
                    match_data = dt.strftime("%d/%m/%Y") == data_filtro
                except ValueError:
                    match_data = False
                    
            if match_senha and match_placa and match_data:
                resultados.append((aba, i, row))
                
    wb.close()
    return resultados


def update_saida(aba: str, row_idx: int, dt_saida: str, nota_fiscal: Optional[str] = None) -> None:
    """Atualiza a data/hora de saída e a nota fiscal de um registro existente (desprotege/protege)."""
    pwd = _get_excel_password()
    if pwd:
        try:
            unprotect_all_sheets(pwd)
        except Exception:
            pass

    wb = load_workbook(EXCEL_FILE)
    if aba not in wb.sheetnames:
        wb.close()
        return

    ws = wb[aba]
    col_map = {h: i+1 for i, h in enumerate(get_headers_for(aba))}
    
    ws.cell(row=row_idx, column=col_map["Data/Hora Saída"], value=dt_saida)
    ws.cell(row=row_idx, column=col_map["Status"], value="Ativo")
    
    if aba == "Carregamento" and nota_fiscal and "Nota Fiscal Saída" in col_map:
        ws.cell(row=row_idx, column=col_map["Nota Fiscal Saída"], value=nota_fiscal)
        
    wb.save(EXCEL_FILE)
    wb.close()

    if pwd:
        try:
            protect_all_sheets(pwd)
        except Exception:
            pass


def cancelar_registro(aba: str, row_idx: int) -> None:
    """Cancela um registro e o move para a aba de Cancelados (desprotege/protege)."""
    pwd = _get_excel_password()
    if pwd:
        try:
            unprotect_all_sheets(pwd)
        except Exception:
            pass

    wb = load_workbook(EXCEL_FILE)
    
    if aba not in wb.sheetnames or "Cancelados" not in wb.sheetnames:
        wb.close()
        return

    ws_origem = wb[aba]
    ws_cancelados = wb["Cancelados"]
    
    headers_orig = get_headers_for(aba)
    headers_canc = get_headers_for("Cancelados")

    vals = {}
    for col_idx, h in enumerate(headers_orig, start=1):
        vals[h] = ws_origem.cell(row=row_idx, column=col_idx).value

    linha_canc = [vals.get(h, "") for h in headers_canc]
    
    idx_status = headers_canc.index("Status") if "Status" in headers_canc else -1
    if idx_status >= 0:
        linha_canc[idx_status] = "Cancelado"

    status_orig_col = headers_orig.index("Status") + 1 if "Status" in headers_orig else -1
    if status_orig_col >= 0:
        ws_origem.cell(row=row_idx, column=status_orig_col, value="Cancelado")
        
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
    wb.close()

    if pwd:
        try:
            protect_all_sheets(pwd)
        except Exception:
            pass


def read_all_records(aba: str) -> List[Tuple[Any, ...]]:
    """Lê todos os registros de uma aba (útil para a Treeview)."""
    wb = load_workbook(EXCEL_FILE, data_only=True)
    if aba not in wb.sheetnames:
        wb.close()
        return []

    ws = wb[aba]
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()
    return rows
