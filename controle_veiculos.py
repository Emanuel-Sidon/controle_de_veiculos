import os
import subprocess
import platform
import tkinter as tk
from tkinter import ttk, messagebox
from datetime import datetime
from typing import Optional, List, Tuple, Any

import ttkbootstrap as tb
from ttkbootstrap.dialogs import DatePickerDialog

# Imports dos módulos extraídos
import excel_handler
from excel_handler import (
    EXCEL_FILE,
    get_headers_for,
    init_excel,
    get_next_senha,
    get_next_seq,
    save_to_excel,
    find_row_by_filters,
    update_saida,
    cancelar_registro,
    read_all_records
)
from printer_handler import gerar_senha_pdf

# ── Widget mini-calendário ─────────────────────────────────────────────────────
class DateEntry(ttk.Frame):
    def __init__(self, parent: tk.Widget, **kwargs: Any) -> None:
        super().__init__(parent)
        self._var = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        self._entry = tb.Entry(self, textvariable=self._var, width=13)
        self._entry.pack(side=tk.LEFT)
        tb.Button(self, text="📅", width=3, bootstyle="secondary-outline",
                  command=self._abrir_calendario).pack(side=tk.LEFT, padx=(2, 0))

    def _abrir_calendario(self) -> None:
        try:
            dlg = DatePickerDialog(
                parent=self, title="Selecionar data",
                firstweekday=0, startdate=datetime.now()
            )
            if dlg.date_selected:
                self._var.set(dlg.date_selected.strftime("%d/%m/%Y"))
        except Exception:
            self._calendario_manual()

    def _calendario_manual(self) -> None:
        top = tk.Toplevel(self)
        top.title("Selecionar Data")
        top.resizable(False, False)
        top.grab_set()
        hoje = datetime.now()
        
        self._cal_ano = tk.IntVar(value=hoje.year)
        self._cal_mes = tk.IntVar(value=hoje.month)
        
        nav = ttk.Frame(top)
        nav.pack(fill=tk.X, padx=5, pady=5)
        
        tb.Button(nav, text="◀", width=3, bootstyle="secondary",
                  command=lambda: self._cal_navegar(-1, top)).pack(side=tk.LEFT)
                  
        self._cal_titulo = ttk.Label(nav, text="", font=("Arial", 11, "bold"),
                                     width=18, anchor="center")
        self._cal_titulo.pack(side=tk.LEFT, expand=True)
        
        tb.Button(nav, text="▶", width=3, bootstyle="secondary",
                  command=lambda: self._cal_navegar(1, top)).pack(side=tk.RIGHT)
                  
        self._cal_frame = ttk.Frame(top)
        self._cal_frame.pack(padx=5, pady=5)
        self._cal_renderizar(top)

    def _cal_navegar(self, delta: int, top: tk.Toplevel) -> None:
        mes = self._cal_mes.get() + delta
        ano = self._cal_ano.get()
        if mes > 12:
            mes = 1
            ano += 1
        if mes < 1:
            mes = 12
            ano -= 1
        self._cal_mes.set(mes)
        self._cal_ano.set(ano)
        self._cal_renderizar(top)

    def _cal_renderizar(self, top: tk.Toplevel) -> None:
        import calendar
        for w in self._cal_frame.winfo_children():
            w.destroy()
            
        ano = self._cal_ano.get()
        mes = self._cal_mes.get()
        meses_pt = ["Janeiro","Fevereiro","Março","Abril","Maio","Junho",
                    "Julho","Agosto","Setembro","Outubro","Novembro","Dezembro"]
                    
        self._cal_titulo.config(text=f"{meses_pt[mes-1]} {ano}")
        dias_sem = ["Seg","Ter","Qua","Qui","Sex","Sáb","Dom"]
        
        for col, d in enumerate(dias_sem):
            ttk.Label(self._cal_frame, text=d, width=4,
                      font=("Arial", 9, "bold"), anchor="center").grid(row=0, column=col, padx=1, pady=1)
                      
        cal = calendar.monthcalendar(ano, mes)
        hoje = datetime.now()
        
        for row_idx, semana in enumerate(cal, start=1):
            for col_idx, dia in enumerate(semana):
                if dia == 0:
                    ttk.Label(self._cal_frame, text="", width=4).grid(row=row_idx, column=col_idx)
                else:
                    eh_hoje = (dia == hoje.day and mes == hoje.month and ano == hoje.year)
                    estilo = "success" if eh_hoje else "secondary-outline"
                    tb.Button(
                        self._cal_frame, text=str(dia), width=4, bootstyle=estilo,
                        command=lambda d=dia, m=mes, a=ano, t=top: self._selecionar_dia(d, m, a, t)
                    ).grid(row=row_idx, column=col_idx, padx=1, pady=1)

    def _selecionar_dia(self, dia: int, mes: int, ano: int, top: tk.Toplevel) -> None:
        self._var.set(f"{dia:02d}/{mes:02d}/{ano}")
        top.destroy()

    def get(self) -> str:
        return self._var.get()
        
    def set(self, valor: str) -> None:
        self._var.set(valor)


# ── Interface Principal ────────────────────────────────────────────────────────
class App(tb.Window):
    def __init__(self) -> None:
        super().__init__(themename="flatly")
        self.title("Controle de Veículos")
        self.geometry("1150x750")
        self.resizable(True, True)
        
        init_excel()
        self._build_ui()

    def _build_ui(self) -> None:
        nb = ttk.Notebook(self)
        nb.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        self.tab_entrada = ttk.Frame(nb)
        self.tab_saida = ttk.Frame(nb)
        self.tab_registros = ttk.Frame(nb)
        self.tab_cancelados = ttk.Frame(nb)
        
        nb.add(self.tab_entrada, text="  📥 Entrada  ")
        nb.add(self.tab_saida, text="  📤 Saída  ")
        nb.add(self.tab_registros, text="  📋 Registros  ")
        nb.add(self.tab_cancelados, text="  ❌ Cancelados  ")
        
        self._build_tab_entrada()
        self._build_tab_saida()
        self._build_tab_registros()
        self._build_tab_cancelados()

    # ──────────────── ABA ENTRADA ────────────────
    def _build_tab_entrada(self) -> None:
        frame = ttk.LabelFrame(self.tab_entrada, text="Cadastro de Entrada", padding=15)
        frame.pack(fill=tk.X, padx=15, pady=15)

        # Linha 0
        ttk.Label(frame, text="Usuário *").grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.ent_usuario = tb.Entry(frame, width=25)
        self.ent_usuario.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(frame, text="Nome do motorista *").grid(row=0, column=2, sticky=tk.W, padx=5, pady=5)
        self.ent_motorista = tb.Entry(frame, width=35)
        self.ent_motorista.grid(row=0, column=3, padx=5, pady=5)

        # Linha 1
        ttk.Label(frame, text="Telefone *").grid(row=1, column=0, sticky=tk.W, padx=5, pady=5)
        self.ent_telefone = tb.Entry(frame, width=25)
        self.ent_telefone.grid(row=1, column=1, padx=5, pady=5)

        ttk.Label(frame, text="Placa do cavalo *").grid(row=1, column=2, sticky=tk.W, padx=5, pady=5)
        self.ent_placa_cavalo = tb.Entry(frame, width=20)
        self.ent_placa_cavalo.grid(row=1, column=3, padx=5, pady=5)

        # Linha 2
        ttk.Label(frame, text="Placa carreta 1").grid(row=2, column=0, sticky=tk.W, padx=5, pady=5)
        self.ent_placa_carreta1 = tb.Entry(frame, width=25)
        self.ent_placa_carreta1.grid(row=2, column=1, padx=5, pady=5)

        ttk.Label(frame, text="Placa carreta 2").grid(row=2, column=2, sticky=tk.W, padx=5, pady=5)
        self.ent_placa_carreta2 = tb.Entry(frame, width=20)
        self.ent_placa_carreta2.grid(row=2, column=3, padx=5, pady=5)

        # Linha 3
        ttk.Label(frame, text="Tipo do veículo *").grid(row=3, column=0, sticky=tk.W, padx=5, pady=5)
        self.cmb_tipo = ttk.Combobox(
            frame,
            values=["Truck","Bitruck","Carreta Simples","Carreta Dupla","Vanderleia","Rodotrem","Outro"],
            width=23, state="readonly"
        )
        self.cmb_tipo.grid(row=3, column=1, padx=5, pady=5)
        self.cmb_tipo.set("Carreta Simples")

        ttk.Label(frame, text="CIF ou FOB *").grid(row=3, column=2, sticky=tk.W, padx=5, pady=5)
        self.cmb_cif_fob = ttk.Combobox(frame, values=["CIF","FOB"], width=18, state="readonly")
        self.cmb_cif_fob.grid(row=3, column=3, padx=5, pady=5)
        self.cmb_cif_fob.set("CIF")

        # Linha 4 e 5
        ttk.Label(frame, text="Operação *").grid(row=4, column=0, sticky=tk.W, padx=5, pady=5)
        self.cmb_operacao = ttk.Combobox(
            frame, values=["Descarga","Carregamento"], width=23, state="readonly"
        )
        self.cmb_operacao.grid(row=4, column=1, padx=5, pady=5)
        self.cmb_operacao.set("Descarga")
        self.cmb_operacao.bind("<<ComboboxSelected>>", self._alternar_campos_operacao)

        self.lbl_nf_desc = ttk.Label(frame, text="Nº Nota Fiscal (descarga)")
        self.lbl_nf_desc.grid(row=4, column=2, sticky=tk.W, padx=5, pady=5)
        self.ent_nf_desc = tb.Entry(frame, width=20)
        self.ent_nf_desc.grid(row=4, column=3, padx=5, pady=5, sticky=tk.W)

        self.lbl_chave_nf = ttk.Label(frame, text="Chave de Acesso NF (44 dígitos)")
        self.lbl_chave_nf.grid(row=5, column=0, sticky=tk.W, padx=5, pady=5)
        self.ent_chave_nf = tb.Entry(frame, width=45)
        self.ent_chave_nf.grid(row=5, column=1, columnspan=3, padx=5, pady=5, sticky=tk.W)

        botoes = ttk.Frame(self.tab_entrada)
        botoes.pack(fill=tk.X, padx=15, pady=10)
        tb.Button(
            botoes, text="✅  Registrar entrada e imprimir senha",
            bootstyle="success", command=self._registrar_entrada
        ).pack(side=tk.LEFT, padx=5)

        self.lbl_ultima_senha = ttk.Label(
            self.tab_entrada, text="Última senha gerada: ---", font=("Arial", 12, "bold")
        )
        self.lbl_ultima_senha.pack(anchor=tk.W, padx=20, pady=5)
        self._alternar_campos_operacao()

    def _alternar_campos_operacao(self, event: Optional[tk.Event] = None) -> None:
        is_desc = self.cmb_operacao.get().strip().lower() == "descarga"
        if is_desc:
            self.lbl_nf_desc.grid()
            self.ent_nf_desc.grid()
            self.lbl_chave_nf.grid()
            self.ent_chave_nf.grid()
        else:
            self.lbl_nf_desc.grid_remove()
            self.ent_nf_desc.grid_remove()
            self.lbl_chave_nf.grid_remove()
            self.ent_chave_nf.grid_remove()

    def _registrar_entrada(self) -> None:
        usuario = self.ent_usuario.get().strip()
        motorista = self.ent_motorista.get().strip()
        telefone = self.ent_telefone.get().strip()
        placa_cavalo = self.ent_placa_cavalo.get().strip().upper()
        placa_carr1 = self.ent_placa_carreta1.get().strip().upper()
        placa_carr2 = self.ent_placa_carreta2.get().strip().upper()
        tipo = self.cmb_tipo.get().strip()
        cif_fob = self.cmb_cif_fob.get().strip()
        operacao = self.cmb_operacao.get().strip()

        if not usuario or not motorista or not telefone or not placa_cavalo or not tipo or not cif_fob or not operacao:
            messagebox.showerror("Erro", "Preencha todos os campos obrigatórios com *.")
            return

        nf_desc = ""
        chave_nf = ""
        if operacao.lower() == "descarga":
            nf_desc = self.ent_nf_desc.get().strip()
            chave_nf = self.ent_chave_nf.get().strip()
            if chave_nf and len(chave_nf) != 44:
                if not messagebox.askyesno(
                    "Atenção",
                    f"A chave de acesso tem {len(chave_nf)} dígitos (esperado: 44).\n"
                    "Deseja continuar mesmo assim?"
                ):
                    return

        dt_entrada = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        
        try:
            senha = get_next_senha(operacao)
            seq = get_next_seq(operacao)

            if operacao.lower() == "descarga":
                row = [seq, senha, tipo, cif_fob, operacao, usuario,
                       motorista, telefone, placa_cavalo, placa_carr1, placa_carr2,
                       dt_entrada, nf_desc, chave_nf, "", "Ativo"]
            else:
                row = [seq, senha, tipo, cif_fob, operacao, usuario,
                       motorista, telefone, placa_cavalo, placa_carr1, placa_carr2,
                       dt_entrada, "", "", "Ativo"]

            save_to_excel(row, operacao)
        except Exception as e:
            messagebox.showerror("Erro de Excel", f"Falha ao salvar no Excel:\n{e}")
            return

        try:
            nome_arquivo = gerar_senha_pdf(
                senha, usuario, motorista, telefone, placa_cavalo, operacao,
                cif_fob, tipo, dt_entrada, nf_desc, chave_nf
            )
        except Exception as e:
            messagebox.showwarning(
                "Impressão",
                f"Erro na impressão ESC/POS:\n{e}\n\n"
                f"PDF de backup salvo localmente.\n\n"
                "Verifique se a impressora está configurada corretamente."
            )

        self.lbl_ultima_senha.config(text=f"Última senha: {senha}  —  {operacao}  —  {usuario}")
        messagebox.showinfo("Sucesso", f"Entrada registrada!\nSenha gerada: {senha}")
        
        self._limpar_entrada()
        self._carregar_registros()

    def _limpar_entrada(self) -> None:
        for w in [self.ent_usuario, self.ent_motorista, self.ent_telefone, self.ent_placa_cavalo,
                  self.ent_placa_carreta1, self.ent_placa_carreta2,
                  self.ent_nf_desc, self.ent_chave_nf]:
            w.delete(0, tk.END)
            
        self.cmb_tipo.set("Carreta Simples")
        self.cmb_cif_fob.set("CIF")
        self.cmb_operacao.set("Descarga")
        self._alternar_campos_operacao()

    # ──────────────── ABA SAÍDA ────────────────
    def _build_tab_saida(self) -> None:
        frame_busca = ttk.LabelFrame(self.tab_saida, text="Buscar registro", padding=15)
        frame_busca.pack(fill=tk.X, padx=15, pady=15)

        ttk.Label(frame_busca, text="Senha").grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.busca_senha = tb.Entry(frame_busca, width=10)
        self.busca_senha.grid(row=0, column=1, padx=5, pady=5)

        ttk.Label(frame_busca, text="Placa").grid(row=0, column=2, sticky=tk.W, padx=5, pady=5)
        self.busca_placa = tb.Entry(frame_busca, width=14)
        self.busca_placa.grid(row=0, column=3, padx=5, pady=5)

        ttk.Label(frame_busca, text="Operação").grid(row=0, column=4, sticky=tk.W, padx=5, pady=5)
        self.busca_operacao = ttk.Combobox(
            frame_busca, values=["Todas", "Descarga", "Carregamento"], width=14, state="readonly"
        )
        self.busca_operacao.grid(row=0, column=5, padx=5, pady=5)
        self.busca_operacao.set("Todas")

        ttk.Label(frame_busca, text="Data").grid(row=0, column=6, sticky=tk.W, padx=5, pady=5)
        self.busca_data = DateEntry(frame_busca)
        self.busca_data.grid(row=0, column=7, padx=5, pady=5)

        tb.Button(
            frame_busca, text="🔍 Buscar", bootstyle="info", command=self._buscar_registro_saida
        ).grid(row=0, column=8, padx=10, pady=5)

        frame_lista = ttk.LabelFrame(self.tab_saida, text="Resultados encontrados", padding=10)
        frame_lista.pack(fill=tk.BOTH, expand=True, padx=15, pady=5)

        colunas = ["Aba","Linha","Senha","Operação","Usuário","Motorista","Placa","Entrada","Status","Saída"]
        larguras = [100, 55, 65, 110, 100, 160, 100, 150, 80, 150]
        
        self.tree_saida = ttk.Treeview(frame_lista, columns=colunas, show="headings", height=10)
        for col, w in zip(colunas, larguras):
            self.tree_saida.heading(col, text=col)
            self.tree_saida.column(col, width=w, anchor="center")
            
        self.tree_saida.tag_configure("cancelado", background="#FF4444", foreground="white")
        
        sy = ttk.Scrollbar(frame_lista, orient=tk.VERTICAL, command=self.tree_saida.yview)
        sx = ttk.Scrollbar(frame_lista, orient=tk.HORIZONTAL, command=self.tree_saida.xview)
        self.tree_saida.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        
        sy.pack(side=tk.RIGHT, fill=tk.Y)
        sx.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree_saida.pack(fill=tk.BOTH, expand=True)

        frame_acoes = ttk.LabelFrame(self.tab_saida, text="Ações", padding=15)
        frame_acoes.pack(fill=tk.X, padx=15, pady=10)

        self.lbl_nf_saida = ttk.Label(frame_acoes, text="Nota Fiscal Saída (carregamento) *")
        self.lbl_nf_saida.grid(row=0, column=0, sticky=tk.W, padx=5, pady=5)
        self.ent_nota_fiscal = tb.Entry(frame_acoes, width=25)
        self.ent_nota_fiscal.grid(row=0, column=1, padx=5, pady=5)

        tb.Button(
            frame_acoes, text="🚚  Dar Baixa na Saída", bootstyle="warning", 
            command=self._dar_baixa_saida, width=24
        ).grid(row=0, column=2, padx=10, pady=5)

        tb.Button(
            frame_acoes, text="❌  Cancelar Registro", bootstyle="danger", 
            command=self._cancelar_registro, width=24
        ).grid(row=0, column=3, padx=10, pady=5)

    def _buscar_registro_saida(self) -> None:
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
            col_map = {h: i for i, h in enumerate(get_headers_for(aba))}
            status = row[col_map["Status"]] if "Status" in col_map else "Ativo"
            saida = row[col_map.get("Data/Hora Saída", -1)] or "Pendente"
            usuario = row[col_map.get("Usuário", 5)] or ""
            
            tag = "cancelado" if str(status).lower() == "cancelado" else ""
            self.tree_saida.insert(
                "", tk.END, tags=(tag,),
                values=[
                    aba, linha, row[1], row[4], usuario,
                    row[col_map["Motorista"]], row[col_map["Placa Cavalo"]],
                    row[col_map["Data/Hora Entrada"]],
                    status or "Ativo", saida
                ]
            )

    def _dar_baixa_saida(self) -> None:
        sel = self.tree_saida.selection()
        if not sel:
            messagebox.showwarning("Atenção", "Selecione um registro na lista.")
            return
            
        valores = self.tree_saida.item(sel[0], "values")
        aba = valores[0]
        linha = int(valores[1])
        operacao = str(valores[3]).strip().lower()
        nota = self.ent_nota_fiscal.get().strip()
        dt_saida = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

        if operacao == "carregamento" and not nota:
            messagebox.showerror(
                "Campo obrigatório",
                "A Nota Fiscal de Saída é obrigatória para CARREGAMENTO.\n"
                "Por favor, informe o número da nota fiscal antes de dar baixa."
            )
            self.ent_nota_fiscal.focus_set()
            return

        try:
            update_saida(aba, linha, dt_saida, nota or None)
            messagebox.showinfo("Sucesso", f"Saída registrada às {dt_saida}.")
            self.ent_nota_fiscal.delete(0, tk.END)
            
            self._buscar_registro_saida()
            self._carregar_registros()
            self._carregar_cancelados()
        except Exception as e:
            messagebox.showerror("Erro de Excel", f"Falha ao dar baixa:\n{e}")

    def _cancelar_registro(self) -> None:
        sel = self.tree_saida.selection()
        if not sel:
            messagebox.showwarning("Atenção", "Selecione um registro na lista.")
            return
            
        valores = self.tree_saida.item(sel[0], "values")
        aba = valores[0]
        linha = int(valores[1])
        senha = valores[2]
        motor = valores[5]
        
        if not messagebox.askyesno(
            "Cancelar Registro",
            f"Tem certeza que deseja CANCELAR?\n\nSenha: {senha}\nMotorista: {motor}"
        ):
            return
            
        try:
            cancelar_registro(aba, linha)
            messagebox.showinfo("Cancelado", f"Registro da senha {senha} cancelado.")
            self._buscar_registro_saida()
            self._carregar_registros()
            self._carregar_cancelados()
        except Exception as e:
            messagebox.showerror("Erro de Excel", f"Falha ao cancelar:\n{e}")

    # ──────────────── ABA REGISTROS ────────────────
    def _build_tab_registros(self) -> None:
        topo = ttk.Frame(self.tab_registros)
        topo.pack(fill=tk.X, padx=10, pady=10)
        
        ttk.Label(topo, text="Visualizar aba:").pack(side=tk.LEFT, padx=5)
        self.cmb_visualiza_aba = ttk.Combobox(
            topo, values=["Descarga","Carregamento"], width=20, state="readonly"
        )
        self.cmb_visualiza_aba.pack(side=tk.LEFT, padx=5)
        self.cmb_visualiza_aba.set("Descarga")
        self.cmb_visualiza_aba.bind("<<ComboboxSelected>>", lambda e: self._carregar_registros())
        
        tb.Button(
            topo, text="🔄 Atualizar", bootstyle="secondary", command=self._carregar_registros
        ).pack(side=tk.LEFT, padx=5)
        
        tb.Button(
            topo, text="📂 Abrir Excel", bootstyle="info", command=self._abrir_excel
        ).pack(side=tk.LEFT, padx=5)

        self._frame_tree_reg = ttk.Frame(self.tab_registros)
        self._frame_tree_reg.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        self.tree_registros = None
        self._carregar_registros()

    def _carregar_registros(self) -> None:
        aba = self.cmb_visualiza_aba.get() if hasattr(self, "cmb_visualiza_aba") else "Descarga"
        headers = get_headers_for(aba)

        if self.tree_registros is None or list(self.tree_registros["columns"]) != headers:
            for w in self._frame_tree_reg.winfo_children():
                w.destroy()
                
            self.tree_registros = ttk.Treeview(self._frame_tree_reg, columns=headers, show="headings")
            self.tree_registros.tag_configure("cancelado", background="#FFCCCC")
            
            for col in headers:
                self.tree_registros.heading(col, text=col)
                self.tree_registros.column(col, width=110, anchor="center")
                
            sy = ttk.Scrollbar(self._frame_tree_reg, orient=tk.VERTICAL, command=self.tree_registros.yview)
            sx = ttk.Scrollbar(self._frame_tree_reg, orient=tk.HORIZONTAL, command=self.tree_registros.xview)
            self.tree_registros.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
            
            sy.pack(side=tk.RIGHT, fill=tk.Y)
            sx.pack(side=tk.BOTTOM, fill=tk.X)
            self.tree_registros.pack(fill=tk.BOTH, expand=True)

        for item in self.tree_registros.get_children():
            self.tree_registros.delete(item)

        try:
            rows = read_all_records(aba)
            idx_status = headers.index("Status") if "Status" in headers else -1
            
            for row in rows:
                status = str(row[idx_status]).strip().lower() if idx_status >= 0 and row[idx_status] else "ativo"
                tag = "cancelado" if status == "cancelado" else ""
                self.tree_registros.insert(
                    "", tk.END, tags=(tag,),
                    values=[v if v is not None else "" for v in row]
                )
        except Exception as e:
            print(f"Erro ao carregar registros: {e}")

    # ──────────────── ABA CANCELADOS ────────────────
    def _build_tab_cancelados(self) -> None:
        topo = ttk.Frame(self.tab_cancelados)
        topo.pack(fill=tk.X, padx=10, pady=10)
        
        tb.Button(
            topo, text="🔄 Atualizar", bootstyle="secondary", command=self._carregar_cancelados
        ).pack(side=tk.LEFT, padx=5)
        
        tb.Button(
            topo, text="📂 Abrir Excel", bootstyle="info", command=self._abrir_excel
        ).pack(side=tk.LEFT, padx=5)
        
        ttk.Label(
            topo, text="Todos os registros cancelados aparecem aqui.", foreground="red"
        ).pack(side=tk.LEFT, padx=15)

        frame_tree = ttk.Frame(self.tab_cancelados)
        frame_tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
        
        headers = get_headers_for("Cancelados")
        self.tree_cancelados = ttk.Treeview(frame_tree, columns=headers, show="headings")
        self.tree_cancelados.tag_configure("cancelado", background="#FFCCCC")
        
        for col in headers:
            self.tree_cancelados.heading(col, text=col)
            self.tree_cancelados.column(col, width=110, anchor="center")
            
        sy = ttk.Scrollbar(frame_tree, orient=tk.VERTICAL, command=self.tree_cancelados.yview)
        sx = ttk.Scrollbar(frame_tree, orient=tk.HORIZONTAL, command=self.tree_cancelados.xview)
        self.tree_cancelados.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        
        sy.pack(side=tk.RIGHT, fill=tk.Y)
        sx.pack(side=tk.BOTTOM, fill=tk.X)
        self.tree_cancelados.pack(fill=tk.BOTH, expand=True)
        self._carregar_cancelados()

    def _carregar_cancelados(self) -> None:
        for item in self.tree_cancelados.get_children():
            self.tree_cancelados.delete(item)
            
        try:
            rows = read_all_records("Cancelados")
            for row in rows:
                self.tree_cancelados.insert(
                    "", tk.END, tags=("cancelado",),
                    values=[v if v is not None else "" for v in row]
                )
        except Exception as e:
            print(f"Erro ao carregar cancelados: {e}")

    def _abrir_excel(self) -> None:
        try:
            if platform.system() == "Windows":
                os.startfile(EXCEL_FILE)
            elif platform.system() == "Darwin":
                subprocess.run(["open", EXCEL_FILE], check=False)
            else:
                subprocess.run(["xdg-open", EXCEL_FILE], check=False)
        except Exception as e:
            messagebox.showerror("Erro", f"Não foi possível abrir o arquivo Excel.\n{e}")

# ── Iniciar ────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    app = App()
    app.mainloop()