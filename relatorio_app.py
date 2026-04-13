import customtkinter as ctk
from tkinter import filedialog, messagebox
import tkinter as tk
import pandas as pd
import os
import re
import webbrowser
from decimal import Decimal, InvalidOperation
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# ── Paleta ────────────────────────────────────────────────────────────────────
COR_PRIMARIA   = "#B7322C"
COR_HOVER      = "#922A26"
COR_SECUNDARIA = "#334155"
COR_SEC_HOVER  = "#1F2937"
COR_TER_BG     = "#EEF2F7"
COR_TER_HOVER  = "#E2E8F0"
COR_BG         = "#F6F8FB"
COR_FRAME      = "#FFFFFF"
COR_BORDA      = "#E2E8F0"
COR_TEXTO      = "#0F172A"
COR_SUBTEXTO   = "#64748B"
COR_CHIP_AT    = "#B7322C"
COR_CHIP_IN    = "#EFF3F8"
COR_CARD_BG    = "#F8FAFC"
COR_CARD_HDR   = "#EEF2F7"
COR_IMEI_BG    = "#F8FAFC"
COR_IMEI_BORDA = "#E2E8F0"
COR_COPIAR_BG  = "#EEF2F7"
COR_COPIAR_HOV = "#E2E8F0"
COR_REF_BG     = "#FFF4F2"   # fundo do badge de referência
COR_REF_BORDA  = "#F8D2CC"
COR_SUCESSO    = "#15803D"
COR_ALERTA     = "#B45309"
COR_HEADER_BG  = "#FFFFFF"
COR_RESUMO_BG  = "#F8FAFC"

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("dark-blue")

URL_DOWNLOAD_ESTOQUE = os.environ.get(
    "URL_DOWNLOAD_ESTOQUE",
    "https://newadm-commerce.datasys.online/View/Administrativo/Relatorios/ListaRelatoriosEstoque.aspx",
)


def _normalizar_imei_chave(valor) -> str:
    if pd.isna(valor):
        return ""
    texto = str(valor).strip().lstrip("'")
    if not texto:
        return ""

    sci = re.fullmatch(r"[+-]?\d+(?:\.\d+)?[eE][+-]?\d+", texto)
    if sci:
        try:
            texto = format(Decimal(texto), "f")
        except InvalidOperation:
            pass

    if texto.endswith(".0"):
        while texto.endswith(".0"):
            texto = texto[:-2]

    texto = re.sub(r"\D", "", texto)
    return texto


def _normalizar_referencia(valor) -> str:
    if pd.isna(valor):
        return ""
    texto = str(valor).strip()
    if not texto or texto.lower() in ("nan", "none"):
        return ""
    texto = texto.lstrip("'’").strip()
    return texto


# ── Flash copiado ─────────────────────────────────────────────────────────────
def _flash_copied(root, btn: ctk.CTkButton, label_orig: str,
                  orig_fg=None, orig_text_color=None, orig_border=None):
    btn.configure(text="✅ Copiado!", fg_color=COR_SUCESSO,
                  hover_color="#166534", text_color="white",
                  border_color=COR_SUCESSO)
    orig_fg          = orig_fg          or COR_COPIAR_BG
    orig_text_color  = orig_text_color  or COR_TEXTO
    orig_border      = orig_border      or COR_BORDA
    root.after(1400, lambda: btn.configure(
        text=label_orig, fg_color=orig_fg,
        hover_color=COR_COPIAR_HOV, text_color=orig_text_color,
        border_color=orig_border))


# ══════════════════════════════════════════════════════════════════════════════
class RelatorioApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Relatório de Movimentação")
        self.geometry("1220x740")
        self.minsize(980, 640)
        self.configure(fg_color=COR_BG)
        self.df_mov     = None   # planilha de movimentação
        self.df_estoque = None   # CSV de estoque (opcional)
        self.arquivo_estoque = ""
        self.tipo_planilha = ""
        self._search_var = tk.StringVar(value="")
        self._ultimo_resultado = None
        self._flow_toggles = []
        self._data_sel  = tk.StringVar(value="")
        self._chips: dict[str, ctk.CTkButton] = {}

        self._build_ui()
        self.bind("<Control-f>", lambda _e: self._focar_busca())
        self.bind("<Escape>", lambda _e: self._limpar_busca())

    # ─────────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        hdr = ctk.CTkFrame(self, corner_radius=0, fg_color=COR_HEADER_BG, height=52)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text="📦  Relatório de Movimentação",
                     font=ctk.CTkFont(size=18, weight="bold"),
                     text_color=COR_TEXTO).pack(side="left", padx=18)
        ctk.CTkFrame(self, height=1, fg_color=COR_BORDA).pack(fill="x")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=12, pady=8)
        body.columnconfigure(0, weight=0, minsize=185)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(0, weight=1)
        self._body = body

        esq = ctk.CTkFrame(body, corner_radius=12, fg_color=COR_FRAME,
                            border_width=1, border_color=COR_BORDA, width=185)
        esq.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        esq.pack_propagate(False)
        esq.grid_propagate(False)
        self._left_panel = esq
        self._build_left(esq)

        dir_ = ctk.CTkFrame(body, corner_radius=12, fg_color=COR_FRAME,
                             border_width=0, border_color=COR_BORDA)
        dir_.grid(row=0, column=1, sticky="nsew")
        self._build_right(dir_)
        self._aplicar_densidade_sidebar()

    # ── PAINEL ESQUERDO ───────────────────────────────────────────────────────
    def _build_left(self, p):
        P = {"padx": 10}

        # Botão Gerar fixo no fundo
        self.btn_gerar = ctk.CTkButton(
            p, text="⚡  Gerar Relatório",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=38, fg_color=COR_PRIMARIA, hover_color=COR_HOVER,
            text_color="white", state="disabled",
            command=self._gerar_relatorio)
        self.btn_gerar.pack(side="bottom", fill="x", padx=10, pady=(0, 10))
        ctk.CTkFrame(p, height=1, fg_color=COR_BORDA).pack(
            side="bottom", fill="x", padx=10, pady=(0, 3))

        # Título
        ctk.CTkLabel(p, text="Configurações",
                     font=ctk.CTkFont(size=12, weight="bold"),
                     text_color=COR_PRIMARIA).pack(anchor="w", pady=(10, 4), **P)
        ctk.CTkFrame(p, height=1, fg_color=COR_BORDA).pack(fill="x", **P)

        # ── Arquivo de movimentação ──
        ctk.CTkLabel(p, text="Arquivo de Movimentação  (Excel/CSV)",
                     font=ctk.CTkFont(size=11, weight="bold"),
                     text_color=COR_TEXTO).pack(anchor="w", pady=(10, 2), **P)
        self.lbl_mov = ctk.CTkLabel(
            p, text="Nenhum arquivo selecionado\n→ Selecione para começar",
            font=ctk.CTkFont(size=11), text_color=COR_SUBTEXTO,
            anchor="w", wraplength=165)
        self.lbl_mov.pack(anchor="w", **P)
        self.btn_movimentacao = ctk.CTkButton(
            p, text="📂  Selecionar movimentação",
            height=30, fg_color=COR_SECUNDARIA, hover_color=COR_SEC_HOVER,
            text_color="white",
            command=self._carregar_movimentacao)
        self.btn_movimentacao.pack(fill="x", pady=(4, 0), **P)
        self.btn_modelo = ctk.CTkButton(
            p, text="📄  Abrir planilha modelo",
            height=28, fg_color=COR_TER_BG, hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            command=self._abrir_planilha_modelo)
        self.btn_modelo.pack(fill="x", pady=(4, 0), **P)

        # ── Status do estoque (auto-carregado) ──
        self.lbl_estoque = ctk.CTkLabel(
            p, text="📦 Estoque: não carregado",
            font=ctk.CTkFont(size=11), text_color=COR_SUBTEXTO,
            anchor="w", wraplength=165)
        self.lbl_estoque.pack(anchor="w", pady=(4, 0), **P)

        self.btn_estoque_manual = ctk.CTkButton(
            p, text="📂  Selecionar estoque manual",
            height=30, fg_color=COR_SECUNDARIA, hover_color=COR_SEC_HOVER,
            text_color="white",
            command=self._selecionar_estoque_manual)
        self.btn_estoque_manual.pack(fill="x", pady=(4, 0), **P)

        self.btn_link_estoque = ctk.CTkButton(
            p, text="🌐  Abrir link do estoque",
            height=28, fg_color=COR_TER_BG, hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            command=self._abrir_link_estoque)
        self.btn_link_estoque.pack(fill="x", pady=(4, 0), **P)

        # ── Destino ── (hidden initially)
        self._destino_frame = ctk.CTkFrame(p, fg_color="transparent")
        ctk.CTkLabel(self._destino_frame, text="Destino",
                     font=ctk.CTkFont(size=11, weight="bold"),
                     text_color=COR_TEXTO).pack(anchor="w", pady=(10, 2), **P)
        self.combo_destino = ctk.CTkComboBox(
            self._destino_frame, values=["(Carregar movimentação primeiro)"], state="disabled",
            fg_color="white", border_color=COR_BORDA,
            button_color=COR_PRIMARIA, button_hover_color=COR_HOVER,
            text_color=COR_TEXTO)
        self.combo_destino.pack(fill="x", **P)

        # ── Data — chips verticais ── (hidden initially)
        self._data_frame = ctk.CTkFrame(p, fg_color="transparent")
        ctk.CTkLabel(self._data_frame, text="Data  (opcional)",
                     font=ctk.CTkFont(size=11, weight="bold"),
                     text_color=COR_TEXTO).pack(anchor="w", pady=(10, 3), **P)

        self._chips_scroll = ctk.CTkScrollableFrame(
            self._data_frame, fg_color="#F5F7FA", corner_radius=8, height=140)
        self._chips_scroll.pack(fill="x", expand=False, **P)
        self._chips_scroll.columnconfigure(0, weight=1)
        ctk.CTkLabel(self._chips_scroll,
                     text="Carregue a movimentação primeiro",
                     font=ctk.CTkFont(size=11),
                     text_color=COR_SUBTEXTO).grid(
            row=0, column=0, padx=6, pady=4, sticky="w")

        self.btn_limpar_data = ctk.CTkButton(
            self._data_frame, text="✕  Todas as datas (sem filtro)",
            height=26, fg_color=COR_CHIP_IN, hover_color="#E2E8F0",
            text_color=COR_SUBTEXTO, font=ctk.CTkFont(size=11),
            border_width=1, border_color=COR_BORDA,
            command=self._limpar_data)
        self.btn_limpar_data.pack(anchor="w", pady=(5, 0), **P)
        self._atualizar_estado_dependente(False)

    # ── PAINEL DIREITO ────────────────────────────────────────────────────────
    def _build_right(self, p):
        top = ctk.CTkFrame(p, fg_color="transparent")
        top.pack(fill="x", padx=14, pady=(8, 3))
        top.columnconfigure(0, weight=1)

        ttl = ctk.CTkFrame(top, fg_color="transparent")
        ttl.grid(row=0, column=0, sticky="w")
        ctk.CTkLabel(
            ttl,
            text="📋 Resultado",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color=COR_PRIMARIA,
        ).pack(anchor="w")
        ctk.CTkLabel(
            ttl,
            text="Fluxos agrupados por origem e destino",
            font=ctk.CTkFont(size=11),
            text_color=COR_SUBTEXTO,
        ).pack(anchor="w", pady=(0, 1))

        self.lbl_total = ctk.CTkLabel(
            top,
            text="",
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color=COR_TEXTO,
            fg_color="transparent",
            corner_radius=8,
            padx=2,
            pady=2,
        )
        self.lbl_total.grid(row=0, column=1, sticky="e")

        self._tools_frame = ctk.CTkFrame(p, fg_color="transparent")
        self._tools_frame.pack(fill="x", padx=14, pady=(0, 6))
        self._tools_frame.pack_forget()  # Hide initially
        self._tools_frame.columnconfigure(0, weight=1)

        busca_row = ctk.CTkFrame(self._tools_frame, fg_color="transparent")
        busca_row.grid(row=0, column=0, sticky="ew")
        busca_row.columnconfigure(0, weight=1)

        self.entry_busca = ctk.CTkEntry(
            busca_row,
            textvariable=self._search_var,
            placeholder_text="Buscar IMEI, referência ou fluxo...",
            height=30,
            border_color=COR_BORDA,
            fg_color="white",
            text_color=COR_TEXTO,
        )
        self.entry_busca.grid(row=0, column=0, sticky="ew")
        self.entry_busca.bind("<KeyRelease>", lambda _e: self._aplicar_busca())

        ctk.CTkButton(
            busca_row,
            text="Limpar",
            width=70,
            height=30,
            fg_color=COR_TER_BG,
            hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            border_width=1,
            border_color=COR_BORDA,
            command=self._limpar_busca,
        ).grid(row=0, column=1, padx=(6, 0))

        acoes = ctk.CTkFrame(self._tools_frame, fg_color="transparent")
        acoes.grid(row=1, column=0, sticky="w", pady=(6, 0))

        ctk.CTkButton(
            acoes,
            text="Abrir todos",
            width=100,
            height=27,
            fg_color=COR_TER_BG,
            hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            border_width=1,
            border_color=COR_BORDA,
            command=self._expandir_todos,
        ).pack(side="left", padx=(0, 6))

        ctk.CTkButton(
            acoes,
            text="Fechar todos",
            width=106,
            height=27,
            fg_color=COR_TER_BG,
            hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            border_width=1,
            border_color=COR_BORDA,
            command=self._recolher_todos,
        ).pack(side="left")

        # Export buttons
        self.btn_export_txt = ctk.CTkButton(
            acoes,
            text="📄 Exportar TXT",
            width=120,
            height=27,
            fg_color=COR_TER_BG,
            hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            border_width=1,
            border_color=COR_BORDA,
            state="disabled",
            command=self._exportar_txt,
        )
        self.btn_export_txt.pack(side="left", padx=(10, 6))

        self.btn_export_xlsx = ctk.CTkButton(
            acoes,
            text="📊 Exportar XLSX",
            width=130,
            height=27,
            fg_color=COR_TER_BG,
            hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            border_width=1,
            border_color=COR_BORDA,
            state="disabled",
            command=self._exportar_xlsx,
        )
        self.btn_export_xlsx.pack(side="left")

        self.btn_pendencias = ctk.CTkButton(
            acoes,
            text="⚠️ Sem referência",
            width=140,
            height=27,
            fg_color=COR_TER_BG,
            hover_color=COR_TER_HOVER,
            text_color=COR_TEXTO,
            border_width=1,
            border_color=COR_BORDA,
            state="disabled",
            command=self._mostrar_sem_referencia,
        )
        self.btn_pendencias.pack(side="left", padx=(6, 0))

        ctk.CTkLabel(
            acoes,
            text="Ctrl+F busca  •  Esc limpa",
            font=ctk.CTkFont(size=10),
            text_color=COR_SUBTEXTO,
        ).pack(side="left", padx=(8, 0))

        ctk.CTkFrame(p, height=1, fg_color=COR_BORDA).pack(fill="x", padx=14)

        self._scroll_result = ctk.CTkScrollableFrame(
            p, fg_color="transparent", corner_radius=0)
        self._scroll_result.pack(fill="both", expand=True, padx=10, pady=(8, 10))
        self._scroll_result.columnconfigure(0, weight=1)

        # Initial state: empty
        self.btn_export_txt.configure(state="disabled")
        self.btn_export_xlsx.configure(state="disabled")
        self.btn_pendencias.configure(state="disabled")

    # ── Carregamento de arquivos ───────────────────────────────────────────────

    def _carregar_movimentacao(self):
        caminho = filedialog.askopenfilename(
            title="Selecionar arquivo de Movimentação",
            filetypes=[("Excel/CSV", "*.xlsx *.xls *.csv"), ("Todos", "*.*")])
        if not caminho:
            return
        try:
            if caminho.lower().endswith(".csv"):
                self.df_mov = pd.read_csv(caminho, sep=None, engine="python",
                                          encoding="utf-8-sig")
            else:
                self.df_mov = pd.read_excel(caminho)
            self.df_mov.columns = self.df_mov.columns.str.strip().str.upper()

            self.df_mov, self.tipo_planilha = self._normalizar_planilha_movimentacao(self.df_mov)

            self.lbl_mov.configure(
                text=f"{os.path.basename(caminho)}  [{self.tipo_planilha}]", text_color=COR_TEXTO)

            # Auto-busca CSV de estoque na mesma pasta
            self._auto_carregar_estoque(os.path.dirname(caminho))

            destinos = sorted(
                self.df_mov["DESTINO"].astype(str).str.upper().dropna().unique())
            datas = sorted(
                [d for d in self.df_mov["DATA"].astype(str).str[:10].dropna().unique() if str(d).strip()],
                reverse=True)

            self.combo_destino.configure(values=["TODOS"] + list(destinos), state="normal")
            self.combo_destino.set("TODOS")

            self._popular_chips(list(datas))
            self._atualizar_estado_dependente(True)

            # Show filters after loading
            self._destino_frame.pack(fill="x", padx=10)
            self._data_frame.pack(fill="x", padx=10)

        except Exception as e:
            self._atualizar_estado_dependente(False)
            messagebox.showerror("Erro ao abrir movimentação", str(e))

    def _normalizar_planilha_movimentacao(self, df: pd.DataFrame):
        colunas = set(df.columns)

        formato_renov = {"DESTINO", "IMEI"}.issubset(colunas) and ("MODELO" in colunas or "CAPACIDADE" in colunas)
        formato_modelo = {"ORIGEM", "DESTINO"}.issubset(colunas) and ("IMEI" in colunas or "IMEI2" in colunas)

        if formato_renov:
            df_n = df.copy()
            for coluna in ["ORIGEM", "DATA", "MODELO", "CAPACIDADE", "MARCA"]:
                if coluna not in df_n.columns:
                    df_n[coluna] = ""
            df_n["ORIGEM"] = df_n["ORIGEM"].replace("", "SEM_ORIGEM")
            return df_n, "RENOV"

        if formato_modelo:
            base_cols = [c for c in ["ORIGEM", "DESTINO", "DATA", "MODELO", "CAPACIDADE", "MARCA"] if c in df.columns]
            linhas = []
            for coluna_imei in ["IMEI", "IMEI2"]:
                if coluna_imei in df.columns:
                    tmp = df[base_cols + [coluna_imei]].copy()
                    tmp = tmp.rename(columns={coluna_imei: "IMEI"})
                    linhas.append(tmp)
            if not linhas:
                raise ValueError("Planilha modelo sem colunas IMEI/IMEI2 preenchíveis.")

            df_n = pd.concat(linhas, ignore_index=True)
            df_n["IMEI"] = df_n["IMEI"].astype(str).str.strip()
            df_n = df_n[df_n["IMEI"].notna() & (df_n["IMEI"] != "")]

            for coluna in ["ORIGEM", "DESTINO", "DATA", "MODELO", "CAPACIDADE", "MARCA"]:
                if coluna not in df_n.columns:
                    df_n[coluna] = ""
            df_n["ORIGEM"] = df_n["ORIGEM"].replace("", "SEM_ORIGEM")
            return df_n, "MODELO"

        raise ValueError(
            "Formato de planilha não reconhecido.\n\n"
            "RENOV: DESTINO, IMEI (+ MODELO/CAPACIDADE)\n"
            "MODELO: ORIGEM, DESTINO, IMEI/IMEI2"
        )

    def _abrir_planilha_modelo(self):
        base_app = os.path.dirname(os.path.abspath(__file__))
        caminho = os.path.join(base_app, "modelo_movimentacao.xlsx")
        try:
            if not os.path.exists(caminho):
                colunas = ["IMEI", "IMEI2", "ORIGEM", "DESTINO"]
                modelo = pd.DataFrame([
                    {
                        "IMEI": "351234567890123",
                        "IMEI2": "351234567890131",
                        "ORIGEM": "TRIAGEM",
                        "DESTINO": "NOVOS DISPONIVEIS",
                    }
                ], columns=colunas)

                with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
                    modelo.to_excel(writer, index=False, sheet_name="MODELO")
                    ws = writer.book["MODELO"]

                    fill_header = PatternFill(fill_type="solid", fgColor="C0392B")
                    fill_linha = PatternFill(fill_type="solid", fgColor="FDF2F2")
                    font_header = Font(color="FFFFFF", bold=True)
                    fonte_padrao = Font(color="1A1A1A")
                    alinhamento = Alignment(vertical="center", horizontal="left")
                    borda = Border(
                        left=Side(style="thin", color="E0E0E0"),
                        right=Side(style="thin", color="E0E0E0"),
                        top=Side(style="thin", color="E0E0E0"),
                        bottom=Side(style="thin", color="E0E0E0"),
                    )

                    ws.freeze_panes = "A2"
                    ws.row_dimensions[1].height = 24

                    for col_idx, col_name in enumerate(colunas, start=1):
                        cell = ws.cell(row=1, column=col_idx)
                        cell.fill = fill_header
                        cell.font = font_header
                        cell.alignment = alinhamento
                        cell.border = borda

                        largura = 28 if col_name in ("IMEI", "IMEI2") else 24
                        ws.column_dimensions[get_column_letter(col_idx)].width = largura

                    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=len(colunas)):
                        for cell in row:
                            cell.fill = fill_linha
                            cell.font = fonte_padrao
                            cell.alignment = alinhamento
                            cell.border = borda

                    tabela_ref = f"A1:{get_column_letter(len(colunas))}{ws.max_row}"
                    tabela = Table(displayName="TabelaModelo", ref=tabela_ref)
                    estilo_tabela = TableStyleInfo(
                        name="TableStyleMedium2",
                        showFirstColumn=False,
                        showLastColumn=False,
                        showRowStripes=True,
                        showColumnStripes=False,
                    )
                    tabela.tableStyleInfo = estilo_tabela
                    ws.add_table(tabela)

            os.startfile(caminho)
        except Exception as e:
            messagebox.showerror("Erro ao abrir modelo", str(e))

    def _exportar_txt(self):
        if not self._ultimo_resultado:
            return
        try:
            from tkinter import filedialog
            caminho = filedialog.asksaveasfilename(
                defaultextension=".txt",
                filetypes=[("Arquivo TXT", "*.txt"), ("Todos", "*.*")],
                title="Salvar relatório como TXT"
            )
            if not caminho:
                return
            with open(caminho, "w", encoding="utf-8") as f:
                fluxos = self._ultimo_resultado["fluxos"]
                destino = self._ultimo_resultado["destino"]
                data = self._ultimo_resultado["data"]
                f.write(f"Relatório de Movimentação - {destino}")
                if data:
                    f.write(f" - {data}")
                f.write("\n\n")
                for fluxo_nome, fluxo_info in fluxos.items():
                    f.write(f"Fluxo: {fluxo_nome}\n")
                    f.write(f"IMEIs ({len(fluxo_info['imeis'])}):\n")
                    for imei in fluxo_info["imeis"]:
                        f.write(f"  {imei}\n")
                    f.write("\n")
            messagebox.showinfo("Exportado", f"Relatório salvo em {caminho}")
        except Exception as e:
            messagebox.showerror("Erro ao exportar TXT", str(e))

    def _exportar_xlsx(self):
        if not self._ultimo_resultado:
            return
        try:
            from tkinter import filedialog
            caminho = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Arquivo Excel", "*.xlsx"), ("Todos", "*.*")],
                title="Salvar relatório como XLSX"
            )
            if not caminho:
                return
            with pd.ExcelWriter(caminho, engine="openpyxl") as writer:
                fluxos = self._ultimo_resultado["fluxos"]
                for fluxo_nome, fluxo_info in fluxos.items():
                    df_fluxo = pd.DataFrame({
                        "IMEI": fluxo_info["imeis"],
                        "Referência": "",
                        "Modelo": "",
                    })
                    # Add refs if available
                    for i, imei in enumerate(fluxo_info["imeis"]):
                        for grupo in fluxo_info["grupos"].values():
                            if imei in grupo["imeis"]:
                                df_fluxo.at[i, "Referência"] = grupo["ref"]
                                df_fluxo.at[i, "Modelo"] = grupo["label"]
                                break
                    sheet_name = fluxo_nome.replace(" -> ", "_").replace(" ", "_")[:31]
                    df_fluxo.to_excel(writer, sheet_name=sheet_name, index=False)
            messagebox.showinfo("Exportado", f"Relatório salvo em {caminho}")
        except Exception as e:
            messagebox.showerror("Erro ao exportar XLSX", str(e))

    def _mostrar_sem_referencia(self):
        if not self._ultimo_resultado or "sem_ref" not in self._ultimo_resultado:
            return
        sem_ref = self._ultimo_resultado["sem_ref"]
        if not sem_ref:
            messagebox.showinfo("Sem pendências", "Todos os aparelhos têm referência.")
            return
        texto = f"Aparelhos sem referência ({len(sem_ref)}):\n\n" + "\n".join(sem_ref[:50])  # Limit to 50
        if len(sem_ref) > 50:
            texto += f"\n... e mais {len(sem_ref) - 50}"
        messagebox.showinfo("Pendências", texto)

    def _auto_carregar_estoque(self, pasta: str):
        """Busca automaticamente o CSV de estoque na mesma pasta da movimentação."""
        import glob
        base_app = os.path.dirname(os.path.abspath(__file__))
        pastas_busca = [pasta]
        if base_app not in pastas_busca:
            pastas_busca.append(base_app)

        candidatos = []
        for pasta_busca in pastas_busca:
            candidatos += glob.glob(os.path.join(pasta_busca, "Rel_Estoque*.csv"))
            candidatos += glob.glob(os.path.join(pasta_busca, "*[Ee]stoque*.csv"))
            candidatos += glob.glob(os.path.join(pasta_busca, "*[Ss]erial*.csv"))

        candidatos = sorted(dict.fromkeys(candidatos))
        if not candidatos:
            self.df_estoque = None
            self.arquivo_estoque = ""
            self.lbl_estoque.configure(
                text="📦 Estoque: nenhum CSV encontrado na pasta",
                text_color=COR_SUBTEXTO)
            return
        # Sort by modification time, most recent first
        candidatos.sort(key=os.path.getmtime, reverse=True)
        try:
            caminho = candidatos[0]
            self._carregar_estoque_do_arquivo(caminho)
        except Exception as e:
            self.df_estoque = None
            self.arquivo_estoque = ""
            self.lbl_estoque.configure(
                text=f"📦 Estoque: erro ao carregar ({e})",
                text_color="#e67e22")

    def _carregar_estoque_do_arquivo(self, caminho: str):
        df = pd.read_csv(caminho, sep=";", encoding="utf-8-sig",
                         dtype=str, low_memory=False)
        df.columns = df.columns.str.strip()
        if "Serial" not in df.columns:
            raise ValueError("CSV de estoque sem coluna 'Serial'.")
        df["SerialKey"] = df["Serial"].apply(_normalizar_imei_chave)
        self.df_estoque = df
        self.arquivo_estoque = caminho
        mtime = os.path.getmtime(caminho)
        from datetime import datetime
        data_hora = datetime.fromtimestamp(mtime).strftime("%d/%m/%Y %H:%M")
        self.lbl_estoque.configure(
            text=f"📦 Estoque: {os.path.basename(caminho)} ({len(df):,} regs, {data_hora})",
            text_color="#27ae60")

    def _selecionar_estoque_manual(self):
        caminho = filedialog.askopenfilename(
            title="Selecionar arquivo de estoque de seriais",
            filetypes=[("CSV", "*.csv"), ("Todos", "*.*")])
        if not caminho:
            return
        try:
            self._carregar_estoque_do_arquivo(caminho)
            messagebox.showinfo("Estoque carregado", "Arquivo de estoque atualizado com sucesso.")
        except Exception as e:
            messagebox.showerror("Erro no estoque", str(e))

    def _abrir_link_estoque(self):
        if URL_DOWNLOAD_ESTOQUE:
            webbrowser.open(URL_DOWNLOAD_ESTOQUE)
            return
        messagebox.showinfo(
            "Link não configurado",
            "Não foi possível identificar um link de estoque válido.\n"
            "Defina a variável de ambiente URL_DOWNLOAD_ESTOQUE se quiser sobrescrever o link padrão."
        )

    # ── Chips de data ──────────────────────────────────────────────────────────

    def _popular_chips(self, datas: list):
        for w in self._chips_scroll.winfo_children():
            w.destroy()
        self._chips.clear()
        self._data_sel.set("")

        if not datas:
            ctk.CTkLabel(self._chips_scroll, text="Sem datas",
                         font=ctk.CTkFont(size=11),
                         text_color=COR_SUBTEXTO).grid(
                row=0, column=0, padx=6, pady=4)
            return

        for i, d in enumerate(datas):
            compacto = False
            btn = ctk.CTkButton(
                self._chips_scroll, text=d,
                height=24 if compacto else 28, corner_radius=6,
                fg_color=COR_CHIP_IN, hover_color="#d0d0d0",
                text_color=COR_TEXTO,
                border_width=1, border_color=COR_BORDA,
                font=ctk.CTkFont(size=10 if compacto else 11), anchor="w",
                command=lambda dd=d: self._selecionar_data(dd))
            btn.grid(row=i, column=0, sticky="ew", padx=4, pady=2)
            self._chips[d] = btn

    def _selecionar_data(self, data: str):
        if self._data_sel.get() == data:
            self._limpar_data()
            return
        self._data_sel.set(data)
        for d, btn in self._chips.items():
            if d == data:
                btn.configure(fg_color=COR_CHIP_AT, text_color="white",
                               border_color=COR_CHIP_AT, hover_color=COR_HOVER)
            else:
                btn.configure(fg_color=COR_CHIP_IN, text_color=COR_TEXTO,
                               border_color=COR_BORDA, hover_color="#d0d0d0")

    def _limpar_data(self):
        self._data_sel.set("")
        for btn in self._chips.values():
            btn.configure(fg_color=COR_CHIP_IN, text_color=COR_TEXTO,
                           border_color=COR_BORDA, hover_color="#d0d0d0")

    # ── Gerar relatório ────────────────────────────────────────────────────────

    def _gerar_relatorio(self):
        if self.df_mov is None:
            return

        destino = self.combo_destino.get().strip().upper()
        data    = self._data_sel.get().strip()

        if "ORIGEM" not in self.df_mov.columns:
            self.df_mov["ORIGEM"] = "SEM_ORIGEM"

        if destino == "TODOS":
            df_f = self.df_mov.copy()
        else:
            df_f = self.df_mov[
                self.df_mov["DESTINO"].astype(str).str.upper().str.strip() == destino
            ].copy()
        if data:
            df_f = df_f[df_f["DATA"].astype(str).str[:10] == data]
        df_f = df_f[df_f["IMEI"].notna()]

        if df_f.empty:
            messagebox.showwarning("Sem resultados",
                "Nenhum resultado encontrado para os filtros selecionados.")
            return

        # Normaliza IMEI para cruzar com estoque
        df_f["IMEI_STR"] = df_f["IMEI"].astype(str).str.strip()
        df_f["IMEI_KEY"] = df_f["IMEI"].apply(_normalizar_imei_chave)

        # Monta nome do modelo (Marca + Modelo + Capacidade)
        for coluna in ["MODELO", "CAPACIDADE", "MARCA"]:
            if coluna not in df_f.columns:
                df_f[coluna] = ""

        marca = df_f["MARCA"].astype(str).str.strip()
        modelo = df_f["MODELO"].astype(str).str.strip()
        capacidade = df_f["CAPACIDADE"].astype(str).str.strip()

        df_f["NOME_MODELO"] = (marca + " " + modelo + " " + capacidade).str.replace(r"\s+", " ", regex=True).str.strip()
        df_f.loc[df_f["NOME_MODELO"] == "", "NOME_MODELO"] = "SEM_MODELO"

        # Cruza com estoque para pegar referência (APS primeiro)
        if self.df_estoque is not None:
            base_mapa = self.df_estoque[
                self.df_estoque["SerialKey"].astype(str).str.len() > 0
            ].copy()
            for coluna in ["RFID", "Produto", "Codigo Comercial", "Descricao"]:
                if coluna not in base_mapa.columns:
                    base_mapa[coluna] = ""

            def _escolher_ref_linha(linha):
                candidatos = [
                    _normalizar_referencia(linha.get("RFID", "")),
                    _normalizar_referencia(linha.get("Produto", "")),
                    _normalizar_referencia(linha.get("Codigo Comercial", "")),
                ]
                candidatos = [r for r in candidatos if r]
                for r in candidatos:
                    if r.upper().startswith("APS"):
                        return r
                return candidatos[0] if candidatos else ""

            base_mapa["REF_ESCOLHIDA"] = base_mapa.apply(_escolher_ref_linha, axis=1)
            base_mapa["PRIOR_APS"] = base_mapa["REF_ESCOLHIDA"].astype(str).str.upper().str.startswith("APS").astype(int)
            base_mapa["PRIOR_REF"] = base_mapa["REF_ESCOLHIDA"].astype(str).str.len().gt(0).astype(int)
            base_mapa["PRIOR_DESC"] = base_mapa["Descricao"].astype(str).str.len().gt(0).astype(int)

            base_mapa = base_mapa.sort_values(
                by=["SerialKey", "PRIOR_APS", "PRIOR_REF", "PRIOR_DESC"],
                ascending=[True, False, False, False],
            )
            base_mapa = base_mapa.drop_duplicates(subset=["SerialKey"], keep="first")

            colunas = [c for c in ["REF_ESCOLHIDA", "Descricao"] if c in base_mapa.columns]
            mapa = base_mapa.set_index("SerialKey")[colunas].to_dict("index")
        else:
            mapa = {}

        def _info_estoque(imei: str):
            info = mapa.get(imei, {})
            ref = _normalizar_referencia(info.get("REF_ESCOLHIDA", ""))
            desc = str(info.get("Descricao", "")).strip()
            return ref, desc or ""

        # Agrupa por fluxo (ORIGEM -> DESTINO) e mantém grupos por referência
        fluxos_dict: dict[str, dict] = {}
        total_com_ref = 0
        sem_ref = []
        for _, row in df_f.iterrows():
            imei = row["IMEI_KEY"]  # Use normalized IMEI for display/copy
            imei_key = row["IMEI_KEY"]
            ref, desc = _info_estoque(imei_key)
            nome_modelo = row["NOME_MODELO"]
            origem = str(row.get("ORIGEM", "SEM_ORIGEM")).strip().upper() or "SEM_ORIGEM"
            dest_linha = str(row.get("DESTINO", "SEM_DESTINO")).strip().upper() or "SEM_DESTINO"
            fluxo = f"{origem} -> {dest_linha}"

            if ref:
                total_com_ref += 1
                chave = ref
                label_grupo = nome_modelo
                ref_grupo   = ref
                desc_grupo  = desc
            else:
                sem_ref.append(imei)
                chave       = nome_modelo
                label_grupo = nome_modelo
                ref_grupo   = ""
                desc_grupo  = ""

            if fluxo not in fluxos_dict:
                fluxos_dict[fluxo] = {
                    "grupos": {},
                    "imeis": [],
                    "qtd_com_ref": 0,
                    "refs_count": {},
                }

            grupos_fluxo = fluxos_dict[fluxo]["grupos"]
            if chave not in grupos_fluxo:
                grupos_fluxo[chave] = {
                    "label":  label_grupo,
                    "ref":    ref_grupo,
                    "desc":   desc_grupo,
                    "imeis":  [],
                }
            grupos_fluxo[chave]["imeis"].append(imei)
            fluxos_dict[fluxo]["imeis"].append(imei)
            if ref:
                fluxos_dict[fluxo]["qtd_com_ref"] += 1
                refs_count = fluxos_dict[fluxo]["refs_count"]
                refs_count[ref] = refs_count.get(ref, 0) + 1

        total_geral = sum(
            len(g["imeis"])
            for fluxo in fluxos_dict.values()
            for g in fluxo["grupos"].values()
        )
        self._ultimo_resultado = {
            "fluxos": fluxos_dict,
            "destino": destino,
            "data": data,
            "total": total_geral,
            "sem_ref": sem_ref,
        }
        self._render_cards(fluxos_dict, destino, data, total_geral)
        self.lbl_total.configure(text=f"Total: {total_geral} aparelho(s) · Com referência: {total_com_ref}")

        # Show tools after generating results
        self._tools_frame.pack(fill="x", padx=14, pady=(0, 6))

        # Enable export buttons
        self.btn_export_txt.configure(state="normal")
        self.btn_export_xlsx.configure(state="normal")
        self.btn_pendencias.configure(state="normal" if sem_ref else "disabled")

    # ── Renderização ──────────────────────────────────────────────────────────

    def _render_cards(self, fluxos: dict, destino: str, data: str, total: int):
        compacto = False  # Removed compact mode
        resumo_fonte = 10 if compacto else 11
        pad_tile_x = 4 if compacto else 5
        pad_tile_y = 3 if compacto else 4
        pad_hdr_x = 5 if compacto else 6
        pad_hdr_y_top = 3 if compacto else 4
        pad_hdr_y_bottom = 1 if compacto else 2
        txt_hint_size = 9 if compacto else 10
        detalhes_pad = 5 if compacto else 6

        busca = self._search_var.get().strip().lower()
        for w in self._scroll_result.winfo_children():
            w.destroy()
        self._flow_toggles = []

        fluxos_filtrados = {}
        for nome_fluxo, fluxo_info in fluxos.items():
            if not busca:
                fluxos_filtrados[nome_fluxo] = fluxo_info
                continue

            texto_fluxo = nome_fluxo.lower()
            refs = " ".join(str(r).lower() for r in fluxo_info.get("refs_count", {}).keys())
            imeis = " ".join(str(i).lower() for i in fluxo_info.get("imeis", []))
            if busca in texto_fluxo or busca in refs or busca in imeis:
                fluxos_filtrados[nome_fluxo] = fluxo_info

        if not fluxos_filtrados:
            self._render_empty_state(
                "Sem resultados para os filtros",
                "Nenhum fluxo encontrado. Ajuste a busca, destino ou data e tente novamente.",
                show_generate=False,
            )
            self.lbl_total.configure(text="")
            return

        total = sum(len(f.get("imeis", [])) for f in fluxos_filtrados.values())

        resumo = ctk.CTkFrame(
            self._scroll_result,
            corner_radius=8,
            fg_color=COR_RESUMO_BG,
            border_width=1,
            border_color=COR_BORDA,
        )
        resumo.grid(row=0, column=0, sticky="ew", padx=4, pady=(4, 8))
        txt = f"🏢 {destino}"
        if data:
            txt += f"  •  📅 {data}"
        txt += f"  •  📦 {total} aparelho(s)  •  🔀 {len(fluxos_filtrados)} fluxo(s)"
        ctk.CTkLabel(
            resumo,
            text=txt,
            font=ctk.CTkFont(size=resumo_fonte, weight="bold"),
            text_color=COR_TEXTO,
            anchor="w",
            justify="left",
        ).pack(fill="x", padx=9, pady=(4 if compacto else 5))

        grid = ctk.CTkFrame(self._scroll_result, fg_color="transparent")
        grid.grid(row=1, column=0, sticky="nsew", padx=2, pady=(2, 8))
        largura_area = self._scroll_result.winfo_width()
        if largura_area <= 1:
            largura_area = self.winfo_width()
        colunas = 1 if largura_area < 1150 else 2
        for c in range(colunas):
            grid.columnconfigure(c, weight=1)

        def _copiar_fluxo(imeis_fluxo: list, botao: ctk.CTkButton):
            self._copiar_texto("\n".join(imeis_fluxo), botao, "📋 Copiar IMEIs")

        for idx, (nome_fluxo, fluxo_info) in enumerate(fluxos_filtrados.items()):
            col = idx % colunas
            row = idx // colunas

            qtd_fluxo = len(fluxo_info.get("imeis", []))
            qtd_com_ref = int(fluxo_info.get("qtd_com_ref", 0))
            qtd_sem_ref = qtd_fluxo - qtd_com_ref

            origem, destino_fluxo = (nome_fluxo.split(" -> ", 1) + [""])[:2]

            tile = ctk.CTkFrame(
                grid,
                corner_radius=7 if compacto else 8,
                fg_color=COR_FRAME,
                border_width=0,
                border_color=COR_BORDA,
                width=340,
            )
            tile.grid(row=row, column=col, sticky="nsew", padx=pad_tile_x, pady=pad_tile_y)
            tile.columnconfigure(0, weight=1)
            ctk.CTkFrame(tile, height=1, fg_color=COR_BORDA).grid(
                row=6, column=0, sticky="ew", padx=8, pady=(2, 0)
            )

            hdr = ctk.CTkFrame(tile, corner_radius=7, fg_color="#F8FAFC")
            hdr.grid(row=0, column=0, sticky="ew", padx=pad_hdr_x, pady=(pad_hdr_y_top, pad_hdr_y_bottom))
            hdr.columnconfigure(0, weight=1)

            btn_toggle = ctk.CTkButton(
                hdr,
                text="▶",
                width=24,
                height=22,
                fg_color=COR_COPIAR_BG,
                hover_color=COR_COPIAR_HOV,
                text_color=COR_TEXTO,
                border_width=1,
                border_color=COR_BORDA,
                font=ctk.CTkFont(size=11, weight="bold"),
            )
            btn_toggle.pack(side="right", padx=(4, 6), pady=(4, 4))

            btn_fluxo = ctk.CTkButton(
                hdr,
                text="📋",
                width=24,
                height=22,
                fg_color=COR_TER_BG,
                hover_color=COR_TER_HOVER,
                text_color=COR_TEXTO,
                border_width=1,
                border_color=COR_BORDA,
                font=ctk.CTkFont(size=10),
            )
            btn_fluxo.pack(side="right", padx=(0, 4), pady=(4, 4))
            btn_fluxo.configure(command=lambda v=fluxo_info.get("imeis", []), b=btn_fluxo: _copiar_fluxo(v, b))

            txt_hdr = ctk.CTkFrame(hdr, fg_color="transparent")
            txt_hdr.pack(fill="both", expand=True)
            ctk.CTkLabel(
                txt_hdr,
                text=f"{origem}",
                font=ctk.CTkFont(size=10 if compacto else 11, weight="bold"),
                text_color="#334155",
                anchor="w",
            ).pack(fill="x", padx=8, pady=(6, 0))
            ctk.CTkLabel(
                txt_hdr,
                text=f"→ {destino_fluxo}",
                font=ctk.CTkFont(size=10 if compacto else 11, weight="bold"),
                text_color="#0F172A",
                anchor="w",
            ).pack(fill="x", padx=8, pady=(0, 6))

            linha_stats = ctk.CTkFrame(tile, fg_color="transparent")
            linha_stats.grid(row=1, column=0, sticky="ew", padx=7, pady=(1, 0))
            ctk.CTkLabel(
                linha_stats,
                text=f"📦 Total {qtd_fluxo}",
                font=ctk.CTkFont(size=9 if compacto else 10, weight="bold"),
                text_color=COR_TEXTO,
                fg_color="#F1F5F9",
                corner_radius=10,
                padx=8,
                pady=2,
            ).pack(side="left")
            ctk.CTkLabel(
                linha_stats,
                text=f"✅ Ref {qtd_com_ref}",
                font=ctk.CTkFont(size=9 if compacto else 10, weight="bold"),
                text_color=COR_SUCESSO,
                fg_color="#ECFDF3",
                corner_radius=10,
                padx=8,
                pady=2,
            ).pack(side="left", padx=(8, 0))
            ctk.CTkLabel(
                linha_stats,
                text=f"⚠ Sem {qtd_sem_ref}",
                font=ctk.CTkFont(size=9 if compacto else 10, weight="bold"),
                text_color=COR_ALERTA,
                fg_color="#FFF7ED",
                corner_radius=10,
                padx=8,
                pady=2,
            ).pack(side="left", padx=(8, 0))

            ctk.CTkLabel(
                tile,
                text="Clique para expandir os aparelhos do fluxo",
                font=ctk.CTkFont(size=txt_hint_size),
                text_color=COR_SUBTEXTO,
                anchor="w",
            ).grid(row=2, column=0, sticky="ew", padx=8, pady=(3, 0))

            detalhes = ctk.CTkFrame(tile, fg_color="#FBFCFE", corner_radius=8,
                                     border_width=1, border_color=COR_BORDA)
            detalhes.grid(row=3, column=0, sticky="nsew", padx=detalhes_pad, pady=(2, 5))
            detalhes.grid_remove()

            detalhes_lista = ctk.CTkFrame(detalhes, fg_color="transparent")
            detalhes_lista.pack(fill="x", expand=True, padx=3, pady=3)
            detalhes_lista.columnconfigure(0, weight=1)

            grupos_fluxo = fluxo_info.get("grupos", {})
            row_det = 0
            for _, grupo in grupos_fluxo.items():
                ref_txt = (grupo.get("ref") or "SEM_REFERENCIA").strip() or "SEM_REFERENCIA"
                modelo_txt = (grupo.get("label") or "-").strip() or "-"
                qtd_grupo = len(grupo.get("imeis", []))

                cab_grupo = ctk.CTkFrame(detalhes_lista, fg_color="#F8FAFC", corner_radius=6,
                                         border_width=1, border_color="#E5EAF1")
                cab_grupo.grid(row=row_det, column=0, sticky="ew", padx=2, pady=(3, 1))
                cab_grupo.columnconfigure(1, weight=1)

                ref_badge = ctk.CTkLabel(
                    cab_grupo,
                    text=f"REF: {ref_txt}",
                    font=ctk.CTkFont(family="Courier New", size=10 if compacto else 11, weight="bold"),
                    text_color=COR_PRIMARIA,
                    fg_color=COR_REF_BG,
                    corner_radius=5,
                    padx=8,
                    pady=3,
                )
                ref_badge.grid(row=0, column=0, padx=(6, 6), pady=(6, 2), sticky="w")

                btn_copy_ref = ctk.CTkButton(
                    cab_grupo,
                    text="📋 Ref",
                    width=54,
                    height=22,
                    fg_color=COR_REF_BG,
                    hover_color=COR_COPIAR_HOV,
                    text_color=COR_PRIMARIA,
                    border_width=1,
                    border_color=COR_REF_BORDA,
                    font=ctk.CTkFont(size=10),
                )
                btn_copy_ref.grid(row=0, column=2, padx=(4, 6), pady=(6, 2), sticky="e")
                if ref_txt != "SEM_REFERENCIA":
                    btn_copy_ref.configure(
                        command=lambda r=ref_txt, b=btn_copy_ref: self._copiar_texto(
                            r, b, "📋 Ref", COR_REF_BG, COR_PRIMARIA, COR_REF_BORDA
                        )
                    )
                else:
                    btn_copy_ref.configure(state="disabled")

                ctk.CTkLabel(
                    cab_grupo,
                    text=f"Modelo: {modelo_txt}   ·   QTD: {qtd_grupo}",
                    font=ctk.CTkFont(size=9 if compacto else 10),
                    text_color=COR_SUBTEXTO,
                    anchor="w",
                ).grid(row=1, column=0, columnspan=3, sticky="w", padx=8, pady=(0, 3))

                row_det += 1

                for imei in grupo.get("imeis", []):
                    box_imei = ctk.CTkFrame(
                        detalhes_lista,
                        corner_radius=6,
                        fg_color=COR_IMEI_BG,
                        border_width=1,
                        border_color=COR_IMEI_BORDA,
                    )
                    box_imei.grid(row=row_det, column=0, sticky="ew", padx=4, pady=(0, 2))
                    box_imei.columnconfigure(0, weight=1)

                    ctk.CTkLabel(
                        box_imei,
                        text=imei,
                        font=ctk.CTkFont(family="Courier New", size=10 if compacto else 11),
                        text_color=COR_TEXTO,
                        anchor="w",
                    ).grid(row=0, column=0, sticky="w", padx=(8, 4), pady=3)

                    btn_imei = ctk.CTkButton(
                        box_imei,
                        text="📋",
                        width=24,
                        height=21,
                        fg_color=COR_COPIAR_BG,
                        hover_color=COR_COPIAR_HOV,
                        text_color=COR_TEXTO,
                        border_width=1,
                        border_color=COR_BORDA,
                        font=ctk.CTkFont(size=10),
                    )
                    btn_imei.grid(row=0, column=1, padx=(2, 6), pady=3)
                    btn_imei.configure(
                        command=lambda v=imei, b=btn_imei: self._copiar_texto(v, b, "📋")
                    )
                    row_det += 1

            estado = {"aberto": False}

            def _alternar_det(_evt=None, area=detalhes, botao=btn_toggle, st=estado):
                st["aberto"] = not st["aberto"]
                if st["aberto"]:
                    area.grid()
                    botao.configure(text="▼")
                else:
                    area.grid_remove()
                    botao.configure(text="▶")

            def _set_aberto(valor: bool, area=detalhes, botao=btn_toggle, st=estado):
                st["aberto"] = bool(valor)
                if st["aberto"]:
                    area.grid()
                    botao.configure(text="▼")
                else:
                    area.grid_remove()
                    botao.configure(text="▶")

            self._flow_toggles.append(_set_aberto)

            btn_toggle.configure(command=_alternar_det)
            hdr.bind("<Button-1>", _alternar_det)
            txt_hdr.bind("<Button-1>", _alternar_det)

    def _aplicar_busca(self):
        if not self._ultimo_resultado:
            return
        self._render_cards(
            self._ultimo_resultado["fluxos"],
            self._ultimo_resultado["destino"],
            self._ultimo_resultado["data"],
            self._ultimo_resultado["total"],
        )

    def _expandir_todos(self):
        for toggle in self._flow_toggles:
            toggle(True)

    def _recolher_todos(self):
        for toggle in self._flow_toggles:
            toggle(False)

    def _focar_busca(self):
        if hasattr(self, "entry_busca"):
            self.entry_busca.focus_set()
            self.entry_busca.icursor("end")

    def _limpar_busca(self):
        self._search_var.set("")
        self._aplicar_busca()

    def _render_empty_state(self, titulo: str, mensagem: str, show_generate: bool = True):
        for w in self._scroll_result.winfo_children():
            w.destroy()

        card = ctk.CTkFrame(
            self._scroll_result,
            corner_radius=10,
            fg_color="#F8FAFC",
            border_width=1,
            border_color=COR_BORDA,
        )
        card.grid(row=0, column=0, sticky="ew", padx=8, pady=28)

        ctk.CTkLabel(
            card,
            text=titulo,
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=COR_TEXTO,
        ).pack(anchor="w", padx=16, pady=(14, 4))

        ctk.CTkLabel(
            card,
            text="🧭",
            font=ctk.CTkFont(size=28),
            text_color=COR_SUBTEXTO,
        ).pack(anchor="w", padx=16, pady=(0, 2))

        ctk.CTkLabel(
            card,
            text=mensagem,
            justify="left",
            font=ctk.CTkFont(size=11),
            text_color=COR_SUBTEXTO,
        ).pack(anchor="w", padx=16, pady=(0, 10))

        actions = ctk.CTkFrame(card, fg_color="transparent")
        actions.pack(anchor="w", padx=16, pady=(0, 14))

        if show_generate:
            ctk.CTkButton(
                actions,
                text="⚡ Gerar relatório",
                height=30,
                fg_color=COR_PRIMARIA,
                hover_color=COR_HOVER,
                text_color="white",
                state="normal" if self.df_mov is not None else "disabled",
                command=self._gerar_relatorio,
            ).pack(side="left")

        mover_primario = self.df_mov is None
        ctk.CTkButton(
            actions,
            text="📂 Selecionar movimentação",
            height=30,
            fg_color=COR_PRIMARIA if mover_primario else COR_SECUNDARIA,
            hover_color=COR_HOVER if mover_primario else COR_SEC_HOVER,
            text_color="white",
            command=self._carregar_movimentacao,
        ).pack(side="left", padx=(8, 0) if show_generate else (0, 0))

    def _render_initial_state(self):
        for w in self._scroll_result.winfo_children():
            w.destroy()

        card = ctk.CTkFrame(
            self._scroll_result,
            corner_radius=10,
            fg_color="#F8FAFC",
            border_width=1,
            border_color=COR_BORDA,
        )
        card.grid(row=0, column=0, sticky="ew", padx=8, pady=28)

        ctk.CTkLabel(
            card,
            text="Bem-vindo ao Relatório de Movimentação",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color=COR_TEXTO,
        ).pack(anchor="w", padx=16, pady=(14, 4))

        ctk.CTkLabel(
            card,
            text="🚀",
            font=ctk.CTkFont(size=28),
            text_color=COR_SUBTEXTO,
        ).pack(anchor="w", padx=16, pady=(0, 2))

        steps = ctk.CTkFrame(card, fg_color="transparent")
        steps.pack(anchor="w", padx=16, pady=(0, 10))

        step1 = ctk.CTkFrame(steps, fg_color="transparent")
        step1.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(step1, text="1.", font=ctk.CTkFont(size=12, weight="bold"), text_color=COR_PRIMARIA).pack(side="left")
        ctk.CTkLabel(step1, text="Selecione o arquivo de movimentação (Excel/CSV)", font=ctk.CTkFont(size=11), text_color=COR_TEXTO).pack(side="left", padx=(4, 0))

        step2 = ctk.CTkFrame(steps, fg_color="transparent")
        step2.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(step2, text="2.", font=ctk.CTkFont(size=12, weight="bold"), text_color=COR_PRIMARIA).pack(side="left")
        ctk.CTkLabel(step2, text="Confirme o estoque de seriais (auto-carregado)", font=ctk.CTkFont(size=11), text_color=COR_TEXTO).pack(side="left", padx=(4, 0))

        step3 = ctk.CTkFrame(steps, fg_color="transparent")
        step3.pack(fill="x", pady=(0, 8))
        ctk.CTkLabel(step3, text="3.", font=ctk.CTkFont(size=12, weight="bold"), text_color=COR_PRIMARIA).pack(side="left")
        ctk.CTkLabel(step3, text="Gere o relatório agrupado por fluxo", font=ctk.CTkFont(size=11), text_color=COR_TEXTO).pack(side="left", padx=(4, 0))

        actions = ctk.CTkFrame(card, fg_color="transparent")
        actions.pack(anchor="w", padx=16, pady=(0, 14))

        ctk.CTkButton(
            actions,
            text="📂 Selecionar movimentação",
            height=30,
            fg_color=COR_PRIMARIA,
            hover_color=COR_HOVER,
            text_color="white",
            command=self._carregar_movimentacao,
        ).pack(side="left")

    def _atualizar_estado_dependente(self, habilitado: bool):
        estado = "normal" if habilitado else "disabled"
        self.btn_gerar.configure(state=estado)
        self.combo_destino.configure(state=estado)
        self.btn_limpar_data.configure(state=estado)
        if not habilitado:
            self.combo_destino.configure(values=["(Carregar movimentação primeiro)"])
            self.combo_destino.set("(Carregar movimentação primeiro)")
            self._data_sel.set("")
            # Hide filters
            self._destino_frame.pack_forget()
            self._data_frame.pack_forget()

    def _aplicar_densidade_sidebar(self):
        compacto = False  # Always non-compact
        largura = 185 if compacto else 240
        wrap = 165 if compacto else 220

        if hasattr(self, "_body"):
            self._body.columnconfigure(0, minsize=largura)
        if hasattr(self, "_left_panel"):
            self._left_panel.configure(width=largura)

        self.lbl_mov.configure(
            wraplength=wrap,
            font=ctk.CTkFont(size=10 if compacto else 11),
        )
        self.lbl_estoque.configure(
            wraplength=wrap,
            font=ctk.CTkFont(size=10 if compacto else 11),
        )

        self.btn_gerar.configure(
            height=36 if compacto else 40,
            font=ctk.CTkFont(size=12 if compacto else 13, weight="bold"),
        )
        self.btn_movimentacao.configure(height=28 if compacto else 32)
        self.btn_modelo.configure(height=26 if compacto else 30)
        self.btn_estoque_manual.configure(height=28 if compacto else 32)
        self.btn_link_estoque.configure(height=26 if compacto else 30)
        self.btn_limpar_data.configure(
            height=24 if compacto else 28,
            font=ctk.CTkFont(size=10 if compacto else 11),
        )
        self._chips_scroll.configure(height=140 if compacto else 220)

    def _criar_card(self, row: int, modelo: str, ref: str,
                    desc: str, imeis: list):
        card = ctk.CTkFrame(self._scroll_result, corner_radius=10,
                             fg_color=COR_CARD_BG,
                             border_width=1, border_color=COR_BORDA)
        card.grid(row=row, column=0, sticky="ew", padx=4, pady=5)
        card.columnconfigure(0, weight=1)

        # ── Cabeçalho do card ──────────────────────────────────────────────
        hdr = ctk.CTkFrame(card, fg_color="transparent")
        hdr.grid(row=0, column=0, sticky="ew", padx=14, pady=(10, 4))
        hdr.columnconfigure(1, weight=1)

        # Badge qtd
        badge = ctk.CTkFrame(hdr, corner_radius=20,
                              fg_color=COR_PRIMARIA, width=38, height=26)
        badge.grid(row=0, column=0, rowspan=2, padx=(0, 10))
        badge.pack_propagate(False)
        ctk.CTkLabel(badge, text=str(len(imeis)),
                     font=ctk.CTkFont(size=11, weight="bold"),
                     text_color="white").pack(expand=True)

        # Nome do modelo
        lbl_modelo = ctk.CTkLabel(hdr, text=f"📱  {modelo}",
                      font=ctk.CTkFont(size=13, weight="bold"),
                      text_color=COR_TEXTO, anchor="w")
        lbl_modelo.grid(row=0, column=1, sticky="w")

        btn_toggle = ctk.CTkButton(
            hdr, text="▶",
            width=28, height=26,
            fg_color=COR_COPIAR_BG, hover_color=COR_COPIAR_HOV,
            text_color=COR_TEXTO,
            border_width=1, border_color=COR_BORDA,
            font=ctk.CTkFont(size=12, weight="bold"))
        btn_toggle.grid(row=0, column=2, rowspan=2, padx=(8, 0))

        # Linha de referência + botão copiar ref
        if ref:
            ref_row = ctk.CTkFrame(hdr, fg_color="transparent")
            ref_row.grid(row=1, column=1, sticky="w", pady=(2, 0))

            ref_badge = ctk.CTkFrame(ref_row, corner_radius=6,
                                      fg_color=COR_REF_BG,
                                      border_width=1, border_color=COR_REF_BORDA)
            ref_badge.pack(side="left")
            ctk.CTkLabel(ref_badge,
                         text=f"REF: {ref}",
                         font=ctk.CTkFont(family="Courier New",
                                          size=12, weight="bold"),
                         text_color=COR_PRIMARIA).pack(padx=8, pady=3)

            btn_ref = ctk.CTkButton(
                ref_row, text="📋 Ref",
                width=70, height=26,
                fg_color=COR_REF_BG, hover_color=COR_COPIAR_HOV,
                text_color=COR_PRIMARIA,
                border_width=1, border_color=COR_REF_BORDA,
                font=ctk.CTkFont(size=11))
            btn_ref.pack(side="left", padx=(6, 0))
            btn_ref.configure(
                command=lambda r=ref, b=btn_ref: self._copiar_texto(
                    r, b, "📋 Ref", COR_REF_BG, COR_PRIMARIA, COR_REF_BORDA))

            if desc:
                ctk.CTkLabel(ref_row,
                             text=f"  {desc}",
                             font=ctk.CTkFont(size=11),
                             text_color=COR_SUBTEXTO).pack(side="left", padx=(8, 0))
        else:
            ctk.CTkLabel(hdr, text="sem referência no estoque",
                         font=ctk.CTkFont(size=11),
                         text_color=COR_SUBTEXTO).grid(
                row=1, column=1, sticky="w", pady=(2, 0))

        # ── Corpo colapsável ───────────────────────────────────────────────
        corpo = ctk.CTkFrame(card, fg_color="transparent")
        corpo.grid(row=1, column=0, sticky="ew")
        corpo.columnconfigure(0, weight=1)

        acao_row = ctk.CTkFrame(corpo, fg_color="transparent")
        acao_row.grid(row=0, column=0, sticky="w", padx=14, pady=(0, 6))

        ctk.CTkLabel(acao_row,
                     text=f"QTD: {len(imeis)}",
                     font=ctk.CTkFont(size=11),
                     text_color=COR_SUBTEXTO).pack(side="left", padx=(0, 12))

        todos_imeis = "\n".join(imeis)
        btn_todos = ctk.CTkButton(
            acao_row, text="📋 Copiar todos os IMEIs",
            height=28,
            fg_color=COR_COPIAR_BG, hover_color=COR_COPIAR_HOV,
            text_color=COR_TEXTO,
            border_width=1, border_color=COR_BORDA,
            font=ctk.CTkFont(size=11))
        btn_todos.pack(side="left")
        btn_todos.configure(
            command=lambda v=todos_imeis, b=btn_todos: self._copiar_texto(
                v, b, "📋 Copiar todos os IMEIs"))

        ctk.CTkFrame(corpo, height=1, fg_color=COR_BORDA
                     ).grid(row=1, column=0, sticky="ew", padx=10)

        lista = ctk.CTkFrame(corpo, fg_color="transparent")
        lista.grid(row=2, column=0, sticky="ew", padx=10, pady=(6, 10))
        lista.columnconfigure(1, weight=1)

        for i, imei in enumerate(imeis):
            ctk.CTkLabel(lista, text=f"{i+1:02d}.",
                         font=ctk.CTkFont(size=11),
                         text_color=COR_SUBTEXTO,
                         width=30, anchor="e").grid(
                row=i, column=0, padx=(4, 6), pady=2)

            box = ctk.CTkFrame(lista, corner_radius=6,
                                fg_color=COR_IMEI_BG,
                                border_width=1, border_color=COR_IMEI_BORDA)
            box.grid(row=i, column=1, sticky="ew", pady=2)
            box.columnconfigure(0, weight=1)

            ctk.CTkLabel(box, text=imei,
                         font=ctk.CTkFont(family="Courier New", size=12),
                         text_color=COR_TEXTO, anchor="w").grid(
                row=0, column=0, padx=(10, 4), pady=4, sticky="w")

            btn_c = ctk.CTkButton(
                box, text="📋",
                width=32, height=26,
                fg_color=COR_COPIAR_BG, hover_color=COR_COPIAR_HOV,
                text_color=COR_TEXTO,
                border_width=1, border_color=COR_BORDA,
                font=ctk.CTkFont(size=12))
            btn_c.grid(row=0, column=1, padx=(0, 6), pady=3)
            btn_c.configure(
                command=lambda v=imei, b=btn_c: self._copiar_texto(v, b, "📋"))

        estado = {"aberto": False}
        corpo.grid_remove()

        def _alternar_card(_evt=None):
            estado["aberto"] = not estado["aberto"]
            if estado["aberto"]:
                corpo.grid()
                btn_toggle.configure(text="▼")
            else:
                corpo.grid_remove()
                btn_toggle.configure(text="▶")

        btn_toggle.configure(command=_alternar_card)
        hdr.bind("<Button-1>", _alternar_card)
        lbl_modelo.bind("<Button-1>", _alternar_card)
        badge.bind("<Button-1>", _alternar_card)

    # ── Copiar ────────────────────────────────────────────────────────────────

    def _copiar_texto(self, texto: str, btn: ctk.CTkButton, label_orig: str,
                      orig_fg=None, orig_text_color=None, orig_border=None):
        self.clipboard_clear()
        self.clipboard_append(texto)
        _flash_copied(self, btn, label_orig, orig_fg, orig_text_color, orig_border)


# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = RelatorioApp()
    app.mainloop()
