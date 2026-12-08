import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import customtkinter as ctk

import pythoncom

# A interface fica na raiz do projeto; os módulos do robô ficam no pacote src/
from src.robo_mediador import (
    APP_CONFIG_DIR,
    PASTA_LOG_PERMANENTE,
    load_last_excel_path,
    load_last_work_path,
    main,
    save_last_excel_path,
    save_last_work_path,
    stop_execution,
)
from src.enviar_email import enviar_relatorio

AUTO_CLOSE_MS = 4000
APP_TITLE = "Robô Mediador"
LIMITE_CAMINHO = 72
LIMITE_DETALHE = 100

COR_VERDE = "#5AD46D"
COR_VERDE_BOTAO = "#1C5A24"
COR_VERDE_HOVER = "#1C6D27"
COR_FUNDO = "#050805"
COR_CARD = "#0A120C"
COR_CARD_HOVER = "#112016"
COR_BORDA = "#1B2A1E"
COR_TEXTO = "#F0F8ED"
COR_TEXTO_SECUNDARIO = "#8FA894"
COR_SUCESSO = "#5AD46D"
COR_ERRO = "#E07E72"
COR_NEUTRO = "#F3F5E8"

ctk.set_appearance_mode("dark")


def resource_path(relative_path):
    if hasattr(sys, "_MEIPASS"):
        base_path = sys._MEIPASS
    else:
        base_path = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base_path, relative_path)


class App:
    def __init__(self, root, auto_start=False):
        self.root = root
        self.auto_start = auto_start
        self.caminho_arquivo = None
        self.caminho_download = None
        self.process_running = False
        self.browser_instance = None
        self.erro_fatal = None
        self.email_enviado = False
        self.leitura_publicada = None  # None: o robô não informou (ex.: erro fatal, tratado à parte)
        self.mensagem_final = ""
        self.interrompido = False
        self.thread = None
        self.resumo = {
            "lojas": 0,
            "processadas": 0,
            "puladas": 0,
            "falhas": 0,
        }
        self._tooltip = None
        self._tooltip_after = None

        self.root.title(APP_TITLE)
        self.root.geometry("960x770")
        self.root.minsize(860, 720)
        self.root.configure(fg_color=COR_FUNDO)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        try:
            self.root.iconbitmap(resource_path(os.path.join("src", "mediador_icon.ico")))
        except Exception:
            pass

        self._montar_layout()
        self._configurar_estado_inicial()
        self.load_initial_settings()
        self.root.after(50, self._centralizar)

        if self.auto_start:
            self.root.after(500, self.auto_start_process)

    def _montar_layout(self):
        self.root.grid_rowconfigure(0, weight=1)
        self.root.grid_columnconfigure(0, weight=1)

        self.container = ctk.CTkFrame(self.root, fg_color="transparent")
        self.container.grid(row=0, column=0, sticky="nsew", padx=30, pady=24)
        self.container.grid_columnconfigure(0, weight=1)
        self.container.grid_rowconfigure(3, weight=1)

        self._montar_cabecalho()
        self._montar_card_origem()
        self._montar_card_status()
        self._montar_card_atividade()
        self._montar_rodape()

    def _montar_cabecalho(self):
        self.header = ctk.CTkFrame(self.container, fg_color="transparent")
        self.header.grid(row=0, column=0, sticky="ew")
        self.header.grid_columnconfigure(1, weight=1)

        self.header_marca = ctk.CTkFrame(
            self.header,
            width=18,
            height=18,
            fg_color=COR_VERDE,
            corner_radius=0,
        )
        self.header_marca.grid(row=0, column=0, sticky="w", padx=(0, 16))
        self.header_marca.grid_propagate(False)

        self.label_titulo = ctk.CTkLabel(
            self.header,
            text=APP_TITLE.upper(),
            font=("Segoe UI", 26, "bold"),
            text_color=COR_TEXTO,
            anchor="w",
        )
        self.label_titulo.grid(row=0, column=1, sticky="w")

        self.botao_ajuda = ctk.CTkButton(
            self.header,
            text="COMO USAR",
            width=126,
            height=36,
            fg_color="transparent",
            hover_color=COR_CARD_HOVER,
            border_width=1,
            border_color=COR_BORDA,
            text_color=COR_TEXTO_SECUNDARIO,
            font=("Segoe UI", 11, "bold"),
            corner_radius=0,
            command=self.mostra_guia,
        )
        self.botao_ajuda.grid(row=0, column=2, sticky="e")

        self.header_linha = ctk.CTkFrame(
            self.container, height=1, fg_color=COR_BORDA
        )
        self.header_linha.grid(row=0, column=0, sticky="sew", pady=(16, 0))
        self.header_linha.grid_propagate(False)

    def _montar_card_origem(self):
        self.card_origem = ctk.CTkFrame(self.container, fg_color="transparent")
        self.card_origem.grid(row=1, column=0, sticky="ew", pady=(24, 18))
        self.card_origem.grid_columnconfigure(0, weight=1)

        self.label_origem = ctk.CTkLabel(
            self.card_origem,
            text="ORIGEM DOS DADOS",
            font=("Segoe UI", 10, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
        )
        self.label_origem.grid(row=0, column=0, columnspan=2, sticky="w", padx=0)

        self.label_origem_desc = ctk.CTkLabel(
            self.card_origem,
            text="Selecione a base de dados e a pasta de trabalho usadas pelo robô.",
            font=("Segoe UI", 13),
            text_color=COR_TEXTO,
            anchor="w",
        )
        self.label_origem_desc.grid(
            row=1, column=0, columnspan=2, sticky="w", padx=0, pady=(6, 0)
        )

        self.label_base_titulo = ctk.CTkLabel(
            self.card_origem,
            text="BASE DE DADOS (EXCEL)",
            font=("Segoe UI", 9, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
        )
        self.label_base_titulo.grid(
            row=2, column=0, columnspan=2, sticky="w", padx=0, pady=(14, 4)
        )

        self.path_frame_base = ctk.CTkFrame(
            self.card_origem,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=0,
        )
        self.path_frame_base.grid(
            row=3, column=0, sticky="ew", padx=(0, 14), pady=0
        )
        self.path_frame_base.grid_columnconfigure(0, weight=1)

        self.label_caminho_base = ctk.CTkLabel(
            self.path_frame_base,
            text="Nenhuma base de dados selecionada",
            width=180,
            height=22,
            font=("Segoe UI", 12),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
            justify="left",
            wraplength=0,
        )
        self.label_caminho_base.grid(row=0, column=0, sticky="ew", padx=16, pady=15)
        self.label_caminho_base.bind(
            "<Enter>",
            lambda _e: self._agendar_tooltip(
                self.label_caminho_base, self.caminho_arquivo
            ),
        )
        self.label_caminho_base.bind("<Leave>", self._cancelar_tooltip)

        self.botao_excel = ctk.CTkButton(
            self.card_origem,
            text="SELECIONAR BASE  ↗",
            width=180,
            height=48,
            fg_color="transparent",
            hover_color=COR_CARD_HOVER,
            border_width=1,
            border_color=COR_VERDE,
            text_color=COR_VERDE,
            font=("Segoe UI", 11, "bold"),
            corner_radius=0,
            command=self.selecionar_excel,
        )
        self.botao_excel.grid(row=3, column=1, sticky="e")

        self.label_pasta_titulo = ctk.CTkLabel(
            self.card_origem,
            text="PASTA DE TRABALHO",
            font=("Segoe UI", 9, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
        )
        self.label_pasta_titulo.grid(
            row=4, column=0, columnspan=2, sticky="w", padx=0, pady=(14, 4)
        )

        self.path_frame_pasta = ctk.CTkFrame(
            self.card_origem,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            corner_radius=0,
        )
        self.path_frame_pasta.grid(
            row=5, column=0, sticky="ew", padx=(0, 14), pady=0
        )
        self.path_frame_pasta.grid_columnconfigure(0, weight=1)

        self.label_caminho_pasta = ctk.CTkLabel(
            self.path_frame_pasta,
            text="Nenhuma pasta de trabalho selecionada",
            width=180,
            height=22,
            font=("Segoe UI", 12),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
            justify="left",
            wraplength=0,
        )
        self.label_caminho_pasta.grid(row=0, column=0, sticky="ew", padx=16, pady=15)
        self.label_caminho_pasta.bind(
            "<Enter>",
            lambda _e: self._agendar_tooltip(
                self.label_caminho_pasta, self.caminho_download
            ),
        )
        self.label_caminho_pasta.bind("<Leave>", self._cancelar_tooltip)

        self.botao_pasta = ctk.CTkButton(
            self.card_origem,
            text="SELECIONAR PASTA  ↗",
            width=180,
            height=48,
            fg_color="transparent",
            hover_color=COR_CARD_HOVER,
            border_width=1,
            border_color=COR_VERDE,
            text_color=COR_VERDE,
            font=("Segoe UI", 11, "bold"),
            corner_radius=0,
            command=self.selecionar_pasta_downloads,
        )
        self.botao_pasta.grid(row=5, column=1, sticky="e")

    def _montar_card_status(self):
        self.card_status = ctk.CTkFrame(self.container, fg_color="transparent")
        self.card_status.grid(row=2, column=0, sticky="ew", pady=(0, 20))
        self.card_status.grid_columnconfigure(0, weight=1)

        self.label_status_titulo = ctk.CTkLabel(
            self.card_status,
            text="STATUS DA EXECUÇÃO",
            font=("Segoe UI", 10, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
        )
        self.label_status_titulo.grid(row=0, column=0, sticky="w", padx=0)

        self.status_line = ctk.CTkFrame(self.card_status, fg_color="transparent")
        self.status_line.grid(row=1, column=0, sticky="ew", padx=0, pady=(10, 0))
        self.status_line.grid_columnconfigure(1, weight=1)

        self.status_dot = ctk.CTkLabel(
            self.status_line,
            text="■",
            width=20,
            font=("Segoe UI", 14),
            text_color=COR_NEUTRO,
        )
        self.status_dot.grid(row=0, column=0, sticky="nw", padx=(0, 12), pady=(6, 0))

        self.label_status = ctk.CTkLabel(
            self.status_line,
            text="SELECIONE A BASE DE DADOS PARA COMEÇAR",
            font=("Segoe UI", 28, "bold"),
            text_color=COR_VERDE,
            anchor="w",
            justify="left",
            wraplength=820,
        )
        self.label_status.grid(row=0, column=1, sticky="ew")

        self.label_detalhe = ctk.CTkLabel(
            self.card_status,
            text="",
            height=18,
            font=("Segoe UI", 12),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
            justify="left",
            wraplength=760,
        )
        self.label_detalhe.grid(row=2, column=0, sticky="w", padx=0, pady=(10, 0))

        self.progress = ctk.CTkProgressBar(
            self.card_status,
            height=2,
            corner_radius=0,
            mode="indeterminate",
            fg_color=COR_BORDA,
            progress_color=COR_VERDE,
            border_width=0,
        )
        self.progress.grid(row=3, column=0, sticky="ew", padx=0, pady=(6, 0))
        self.progress.grid_remove()

        self.actions = ctk.CTkFrame(self.card_status, fg_color="transparent")
        self.actions.grid(row=4, column=0, sticky="ew", padx=0, pady=(12, 0))
        self.actions.grid_columnconfigure(0, weight=0)
        self.actions.grid_columnconfigure(1, weight=0)
        self.actions.grid_columnconfigure(2, weight=1)

        self.botao_iniciar = ctk.CTkButton(
            self.actions,
            text="INICIAR PROCESSAMENTO",
            width=248,
            height=48,
            fg_color=COR_VERDE_BOTAO,
            hover_color=COR_VERDE_HOVER,
            text_color=COR_TEXTO,
            text_color_disabled="#5C6B5E",
            font=("Segoe UI", 11, "bold"),
            corner_radius=0,
            command=self.iniciar_processamento,
        )
        self.botao_iniciar.grid(row=0, column=0, sticky="w")

        self.botao_logs = ctk.CTkButton(
            self.actions,
            text="ABRIR LOGS",
            width=146,
            height=48,
            fg_color="transparent",
            hover_color=COR_CARD_HOVER,
            border_width=1,
            border_color=COR_BORDA,
            text_color=COR_TEXTO,
            font=("Segoe UI", 11, "bold"),
            corner_radius=0,
            command=self.abrir_logs,
        )
        self.botao_logs.grid(row=0, column=1, sticky="w", padx=(12, 0))

        self.loja_inicial_frame = ctk.CTkFrame(
            self.actions, fg_color="transparent"
        )
        self.loja_inicial_frame.grid(row=0, column=2, sticky="e")

        self.label_loja_inicial = ctk.CTkLabel(
            self.loja_inicial_frame,
            text="LOJA INICIAL (OPCIONAL)",
            font=("Segoe UI", 9, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="e",
        )
        self.label_loja_inicial.grid(row=0, column=0, sticky="e", padx=(0, 10))

        self.entry_loja_inicial = ctk.CTkEntry(
            self.loja_inicial_frame,
            width=190,
            height=48,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            text_color=COR_TEXTO,
            placeholder_text="Padrão: loja 1",
            placeholder_text_color=COR_TEXTO_SECUNDARIO,
            font=("Segoe UI", 12),
            corner_radius=0,
        )
        self.entry_loja_inicial.grid(row=0, column=1, sticky="e")

    def _montar_card_atividade(self):
        self.card_atividade = ctk.CTkFrame(self.container, fg_color="transparent")
        self.card_atividade.grid(row=3, column=0, sticky="nsew", pady=(0, 16))
        self.card_atividade.grid_columnconfigure(0, weight=1)

        self.label_atividade_titulo = ctk.CTkLabel(
            self.card_atividade,
            text="ATIVIDADE",
            height=16,
            font=("Segoe UI", 10, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
        )
        self.label_atividade_titulo.grid(row=0, column=0, sticky="w", padx=0)

        self.label_loja_atual = ctk.CTkLabel(
            self.card_atividade,
            text="AGUARDANDO INÍCIO",
            font=("Segoe UI", 21, "bold"),
            text_color=COR_TEXTO,
            anchor="w",
            justify="left",
            wraplength=820,
        )
        self.label_loja_atual.grid(row=1, column=0, sticky="ew", padx=0, pady=(4, 0))

        self.label_detalhe_atividade = ctk.CTkLabel(
            self.card_atividade,
            text="",
            height=18,
            font=("Segoe UI", 12),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
            justify="left",
            wraplength=820,
        )
        self.label_detalhe_atividade.grid(
            row=2,
            column=0,
            sticky="ew",
            padx=0,
            pady=(2, 12),
        )

        self.resumo_divisor = ctk.CTkFrame(
            self.card_atividade, height=1, fg_color=COR_BORDA
        )
        self.resumo_divisor.grid(row=3, column=0, sticky="ew", pady=(0, 8))
        self.resumo_divisor.grid_propagate(False)

        self.label_resumo_titulo = ctk.CTkLabel(
            self.card_atividade,
            text="RESUMO DA EXECUÇÃO",
            height=14,
            font=("Segoe UI", 10, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
        )
        self.label_resumo_titulo.grid(
            row=4,
            column=0,
            sticky="w",
            padx=0,
            pady=(0, 4),
        )

        self.resumo_frame = ctk.CTkFrame(self.card_atividade, fg_color="transparent")
        self.resumo_frame.grid(row=5, column=0, sticky="ew", padx=0)
        for coluna in range(4):
            self.resumo_frame.grid_columnconfigure(
                coluna, weight=1, uniform="resumo"
            )

        self.valor_lojas = self._criar_metrica(self.resumo_frame, 0, "LOJAS")
        self.valor_processadas = self._criar_metrica(
            self.resumo_frame, 1, "PROCESSADAS"
        )
        self.valor_puladas = self._criar_metrica(self.resumo_frame, 2, "PULADAS")
        self.valor_falhas = self._criar_metrica(self.resumo_frame, 3, "FALHAS")

    def _criar_metrica(self, pai, coluna, rotulo):
        bloco = ctk.CTkFrame(pai, fg_color="transparent")
        bloco.grid(row=0, column=coluna, sticky="w")

        valor = ctk.CTkLabel(
            bloco,
            text="0",
            height=30,
            font=("Segoe UI", 20, "bold"),
            text_color=COR_VERDE,
            anchor="w",
        )
        valor.grid(row=0, column=0, sticky="w")

        legenda = ctk.CTkLabel(
            bloco,
            text=rotulo,
            height=14,
            font=("Segoe UI", 9, "bold"),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
        )
        legenda.grid(row=1, column=0, sticky="w", pady=(2, 0))
        return valor

    def _montar_rodape(self):
        self.footer = ctk.CTkFrame(self.container, fg_color="transparent")
        self.footer.grid(row=4, column=0, sticky="ew", pady=(14, 0))
        self.footer.grid_columnconfigure(0, weight=1)

        self.label_destino = ctk.CTkLabel(
            self.footer,
            text=self._texto_rodape(),
            font=("Segoe UI", 10),
            text_color=COR_TEXTO_SECUNDARIO,
            anchor="w",
            justify="left",
            wraplength=860,
        )
        self.label_destino.grid(row=0, column=0, sticky="ew")

    def _texto_rodape(self):
        base = self.caminho_arquivo or "não selecionada"
        destino = self.caminho_download or "não selecionada"
        return f"BASE  ·  {base}\nDESTINO  ·  {destino}"

    def _configurar_estado_inicial(self):
        self._resetar_resumo()
        self._definir_status(
            "Selecione a base de dados para começar",
            COR_NEUTRO,
            "",
        )
        self.label_atividade_titulo.configure(text="ATIVIDADE")
        self._definir_atividade("Aguardando início", "")
        self._atualizar_botao_iniciar()

    def _centralizar(self):
        try:
            import ctypes
            from ctypes import wintypes

            user32 = ctypes.windll.user32
            area = wintypes.RECT()
            user32.SystemParametersInfoW(0x0030, 0, ctypes.byref(area), 0)

            hwnd = user32.GetParent(self.root.winfo_id()) or self.root.winfo_id()
            janela = wintypes.RECT()
            user32.GetWindowRect(hwnd, ctypes.byref(janela))

            largura = janela.right - janela.left
            altura = janela.bottom - janela.top
            area_largura = area.right - area.left
            area_altura = area.bottom - area.top

            x = area.left + max((area_largura - largura) // 2, 0)
            y = area.top + max((area_altura - altura) // 2, 0)
            self.root.geometry(f"+{x}+{y}")
            return
        except Exception:
            pass

        largura = self.root.winfo_width()
        altura = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() - largura) // 2
        y = (self.root.winfo_screenheight() - altura) // 2
        self.root.geometry(f"+{max(x, 0)}+{max(y, 0)}")

    def _definir_status(self, titulo, cor, detalhe):
        self.status_dot.configure(text_color=cor)
        self.label_status.configure(text=(titulo or "").upper())
        self.label_detalhe.configure(
            text=self._resumir_texto(detalhe or "", LIMITE_DETALHE)
        )
        if detalhe:
            self.label_detalhe.grid()
        else:
            self.label_detalhe.grid_remove()

    def _definir_atividade(self, loja, detalhe):
        self.label_loja_atual.configure(text=(loja or "—").upper())
        self.label_detalhe_atividade.configure(
            text=self._resumir_texto(detalhe or "", LIMITE_DETALHE)
        )

    def _resumir_texto(self, texto, limite):
        if len(texto) <= limite:
            return texto
        return texto[: limite - 3].rstrip() + "..."

    def _resumir_caminho(self, caminho):
        return self._resumir_texto(caminho, LIMITE_CAMINHO)

    def _agendar_tooltip(self, label, caminho, _evento=None):
        self._cancelar_tooltip()
        if not caminho or len(caminho) <= LIMITE_CAMINHO:
            return
        self._tooltip_after = self.root.after(
            350, lambda: self._mostrar_tooltip(label, caminho)
        )

    def _mostrar_tooltip(self, label, caminho):
        self._tooltip_after = None
        if not caminho or len(caminho) <= LIMITE_CAMINHO:
            return
        if self._tooltip is not None and self._tooltip.winfo_exists():
            return

        self._tooltip = tk.Toplevel(self.root)
        self._tooltip.wm_overrideredirect(True)
        self._tooltip.configure(bg=COR_BORDA)
        try:
            self._tooltip.attributes("-topmost", True)
        except Exception:
            pass

        quadro = tk.Frame(self._tooltip, bg=COR_CARD, padx=12, pady=9)
        quadro.pack(padx=1, pady=1)
        tk.Label(
            quadro,
            text=caminho,
            bg=COR_CARD,
            fg=COR_TEXTO,
            font=("Segoe UI", 10),
            justify="left",
            wraplength=640,
        ).pack()

        x = label.winfo_rootx()
        y = label.winfo_rooty() + label.winfo_height() + 8
        self._tooltip.wm_geometry(f"+{x}+{y}")

    def _cancelar_tooltip(self, _evento=None):
        if self._tooltip_after is not None:
            try:
                self.root.after_cancel(self._tooltip_after)
            except Exception:
                pass
            self._tooltip_after = None
        if self._tooltip is not None:
            try:
                self._tooltip.destroy()
            except Exception:
                pass
            self._tooltip = None

    def _resetar_resumo(self):
        self.resumo = {
            "lojas": 0,
            "processadas": 0,
            "puladas": 0,
            "falhas": 0,
        }
        self._atualizar_resumo()

    def _atualizar_resumo(self):
        self.valor_lojas.configure(text=str(self.resumo["lojas"]))
        self.valor_processadas.configure(text=str(self.resumo["processadas"]))
        self.valor_puladas.configure(text=str(self.resumo["puladas"]))
        self.valor_falhas.configure(text=str(self.resumo["falhas"]))

    def _registrar_resultado_loja(self, resultado):
        if resultado == "PROCESSADA":
            self.resumo["processadas"] += 1
        elif resultado == "PULADA":
            self.resumo["puladas"] += 1
        else:
            self.resumo["falhas"] += 1
        self._atualizar_resumo()

    def _atualizar_botao_iniciar(self):
        if self.process_running:
            self.botao_iniciar.configure(
                state="disabled",
                text="PROCESSANDO…",
                fg_color=COR_VERDE_BOTAO,
                text_color=COR_TEXTO,
                text_color_disabled=COR_TEXTO,
                border_width=0,
            )
        elif self.caminho_arquivo and self.caminho_download:
            self.botao_iniciar.configure(
                state="normal",
                text="INICIAR PROCESSAMENTO",
                fg_color=COR_VERDE_BOTAO,
                text_color=COR_TEXTO,
                border_width=0,
            )
        else:
            self.botao_iniciar.configure(
                state="disabled",
                text="INICIAR PROCESSAMENTO",
                fg_color=COR_CARD,
                text_color="#4E5C4E",
                text_color_disabled="#4E5C4E",
                border_width=1,
                border_color=COR_BORDA,
            )

    def _set_processing_state(self, ativo):
        self.process_running = ativo
        estado = "disabled" if ativo else "normal"
        self.botao_excel.configure(state=estado)
        self.botao_pasta.configure(state=estado)
        self.botao_logs.configure(state=estado)
        self.entry_loja_inicial.configure(state=estado)
        try:
            self.entry_loja_inicial._entry.configure(
                cursor="no" if ativo else "xterm"
            )
        except Exception:
            pass
        self._atualizar_botao_iniciar()

        if ativo:
            self.progress.grid()
            self.progress.start()
        else:
            try:
                self.progress.stop()
            except Exception:
                pass
            self.progress.grid_remove()

    def _atualizar_rodape(self):
        self.label_destino.configure(text=self._texto_rodape())

    def load_initial_settings(self):
        last_path = load_last_work_path()
        if last_path and os.path.exists(last_path):
            self.caminho_download = last_path
            self.label_caminho_pasta.configure(
                text=self._resumir_caminho(last_path),
                text_color=COR_TEXTO,
            )

        last_excel_path = load_last_excel_path()
        if last_excel_path and os.path.exists(last_excel_path):
            self.caminho_arquivo = last_excel_path
            self.label_caminho_base.configure(
                text=self._resumir_caminho(last_excel_path),
                text_color=COR_TEXTO,
            )

        self._atualizar_rodape()
        self._atualizar_botao_iniciar()

        if self.caminho_arquivo and self.caminho_download:
            self._definir_status(
                "Pronto para processamento",
                COR_NEUTRO,
                "Base de dados e pasta de trabalho carregadas.",
            )
            self._definir_atividade("Aguardando início", "")
        elif self.caminho_arquivo:
            self._definir_status(
                "Selecione a pasta de trabalho",
                COR_NEUTRO,
                "A base de dados foi carregada.",
            )
        elif self.caminho_download:
            self._definir_status(
                "Selecione a base de dados",
                COR_NEUTRO,
                "A pasta de trabalho foi carregada.",
            )

    def auto_start_process(self):
        last_excel_path = load_last_excel_path()

        if not self.caminho_download:
            self._definir_status(
                "Execução automática",
                COR_ERRO,
                "Pasta de trabalho não definida. Não é possível iniciar automaticamente.",
            )
            return

        if not last_excel_path or not os.path.exists(last_excel_path):
            self._definir_status(
                "Execução automática",
                COR_ERRO,
                "Última base de dados não encontrada. Não é possível iniciar automaticamente.",
            )
            return

        self.caminho_arquivo = last_excel_path
        self.iniciar_processamento()

    def selecionar_excel(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a base de dados",
            filetypes=[("Arquivos Excel", "*.xlsx *.xlsb")],
        )
        if not caminho:
            self._definir_status(
                "Selecione a base de dados",
                COR_NEUTRO,
                "O arquivo deve ser .xlsx ou .xlsb.",
            )
            return

        self.caminho_arquivo = caminho
        save_last_excel_path(caminho)
        self.label_caminho_base.configure(
            text=self._resumir_caminho(caminho),
            text_color=COR_TEXTO,
        )
        self._atualizar_rodape()
        self._atualizar_botao_iniciar()

        if self.caminho_download:
            self._definir_status(
                "Pronto para processamento",
                COR_NEUTRO,
                "Base de dados e pasta de trabalho carregadas.",
            )
        else:
            self._definir_status(
                "Selecione a pasta de trabalho",
                COR_NEUTRO,
                "A base de dados foi carregada.",
            )

    def selecionar_pasta_downloads(self):
        caminho = filedialog.askdirectory(
            title="Selecione a pasta de trabalho principal"
        )
        if not caminho:
            self._definir_status(
                "Pasta de trabalho",
                COR_NEUTRO,
                "Nenhuma pasta de trabalho selecionada.",
            )
            return

        self.caminho_download = caminho
        save_last_work_path(caminho)
        self.label_caminho_pasta.configure(
            text=self._resumir_caminho(caminho),
            text_color=COR_TEXTO,
        )
        self._atualizar_rodape()
        self._atualizar_botao_iniciar()

        if self.caminho_arquivo:
            self._definir_status(
                "Pronto para processamento",
                COR_NEUTRO,
                "Base de dados e pasta de trabalho carregadas.",
            )
        else:
            self._definir_status(
                "Selecione a base de dados",
                COR_NEUTRO,
                "A pasta de trabalho foi carregada.",
            )

    def iniciar_processamento(self):
        if self.process_running:
            return

        if not self.caminho_arquivo or not self.caminho_download:
            messagebox.showwarning(
                "Atenção",
                "Por favor, selecione a base de dados Excel e a pasta de trabalho antes de iniciar.",
            )
            return

        loja_inicial = self.entry_loja_inicial.get().strip()

        self.erro_fatal = None
        self.email_enviado = False
        self.leitura_publicada = None
        self.mensagem_final = ""
        self.interrompido = False
        self._set_processing_state(True)
        self._definir_status(
            "Processando...",
            COR_VERDE,
            "Consultando o Mediador e baixando os documentos.",
        )
        self.label_atividade_titulo.configure(text="EM EXECUÇÃO")
        self._definir_atividade(
            "Preparando...",
            "Lendo a base de dados e abrindo o navegador.",
        )
        self._resetar_resumo()

        self.thread = threading.Thread(
            target=self.executar_main,
            args=(self.caminho_download, loja_inicial),
            daemon=True,
        )
        self.thread.start()

    def executar_main(self, download_path, loja_inicial):
        pythoncom.CoInitialize()
        erro = None
        try:
            main(
                self.caminho_arquivo,
                base_path_param=download_path,
                loja_inicial=loja_inicial,
                update_callback=self.update_processing_store_label,
                progresso_callback=self._receber_progresso,
            )
        except Exception as exc:
            erro = str(exc)
        finally:
            self.process_running = False
            if self.browser_instance:
                try:
                    self.browser_instance.quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()
            try:
                self.root.after(0, self._finalizar_processamento, erro)
            except Exception:
                pass

    def update_processing_store_label(self, loja_info):
        def atualizar():
            self.label_loja_atual.configure(text=f"LOJA {loja_info}".upper())

        try:
            self.root.after(0, atualizar)
        except Exception:
            pass

    def _receber_progresso(self, dados):
        try:
            self.root.after(0, self._atualizar_atividade, dados)
        except Exception:
            pass

    def _atualizar_atividade(self, dados):
        etapa = dados.get("etapa")

        if etapa == "inicio":
            total = dados.get("total_lojas", 0)
            self.resumo["lojas"] = total
            self._atualizar_resumo()
            base = os.path.basename(dados.get("base") or self.caminho_arquivo or "")
            if dados.get("retomada"):
                self._definir_atividade(
                    "Retomando a leitura de hoje",
                    f"Continua depois da loja {dados['retomada']}: {total} loja(s) restantes. Base: {base}",
                )
            else:
                self._definir_atividade(
                    "Base de dados carregada",
                    f"{total} loja(s) serão avaliadas. Base: {base}",
                )
        elif etapa == "navegador":
            self._definir_atividade(
                "Abrindo navegador",
                dados.get("mensagem", "Entrando no Mediador."),
            )
        elif etapa == "loja":
            numero = dados.get("numero", "")
            cnpj = dados.get("cnpj", "")
            municipio = dados.get("municipio", "")
            indice = dados.get("indice", 0)
            total = dados.get("total_lojas", 0)

            partes = []
            if municipio:
                partes.append(municipio)
            if indice and total:
                partes.append(f"Loja {indice} de {total}")

            titulo = f"Loja {numero}"
            if cnpj:
                titulo += f" · CNPJ {cnpj}"

            self._definir_atividade(titulo, " | ".join(partes) or "Loja em processamento.")
        elif etapa == "loja_resultado":
            numero = dados.get("numero", "")
            cnpj = dados.get("cnpj", "")
            resultado = dados.get("resultado", "")
            motivo = dados.get("motivo") or ""
            indice = dados.get("indice", 0)
            total = dados.get("total_lojas", 0)

            titulo = f"Loja {numero}"
            if cnpj:
                titulo += f" · CNPJ {cnpj}"

            detalhe = f"Loja {indice} de {total} | Resultado: {resultado}"
            if motivo:
                detalhe += f" | {motivo}"

            self._definir_atividade(titulo, detalhe)
            self._registrar_resultado_loja(resultado)
        elif etapa == "publicando":
            self._definir_atividade(
                "Publicando a leitura",
                dados.get("mensagem", "Trocando a leitura oficial pela nova."),
            )
        elif etapa == "finalizando":
            self.erro_fatal = dados.get("erro_fatal")
            self.email_enviado = bool(dados.get("email_enviado"))
            self.leitura_publicada = dados.get("leitura_publicada")
            self.mensagem_final = dados.get("mensagem", "")
            self.interrompido = bool(dados.get("interrompido"))
            self._definir_atividade(
                "Finalizando execução",
                dados.get("mensagem", "Finalizando a execução."),
            )

    def _finalizar_processamento(self, erro):
        self.process_running = False
        try:
            self.progress.stop()
        except Exception:
            pass
        self.progress.grid_remove()
        self.label_atividade_titulo.configure(text="ÚLTIMA ATIVIDADE")
        self._atualizar_rodape()

        if erro:
            self._definir_status(
                "Erro ao processar",
                COR_ERRO,
                f"{erro}. Consulte os logs para mais detalhes.",
            )
            messagebox.showerror("Erro", f"Ocorreu um erro: {erro}")
        elif self.erro_fatal:
            self._definir_status(
                "Erro ao processar",
                COR_ERRO,
                f"{self.erro_fatal} Consulte os logs para mais detalhes.",
            )
        elif self.interrompido:
            self._definir_status(
                "Execução interrompida",
                COR_NEUTRO,
                "O processamento foi interrompido pelo usuário.",
            )
        elif self.leitura_publicada is False:
            # Ex.: nenhum documento baixado ou pasta oficial em uso na hora da troca: continua valendo a leitura anterior
            self._definir_status(
                "Leitura não publicada",
                COR_ERRO,
                self.mensagem_final or "A leitura anterior foi mantida. Consulte os logs.",
            )
        else:
            detalhe = (
                "Relatório enviado por e-mail."
                if self.email_enviado
                else "Processamento concluído. Verifique os logs."
            )
            self._definir_status("Execução concluída", COR_SUCESSO, detalhe)

        self._set_processing_state(False)
        self._atualizar_botao_iniciar()

        if not erro and not self.erro_fatal and not self.interrompido:
            self.root.after(AUTO_CLOSE_MS, self.root.destroy)

    def abrir_logs(self):
        try:
            os.makedirs(PASTA_LOG_PERMANENTE, exist_ok=True)
            os.startfile(PASTA_LOG_PERMANENTE)
        except Exception as erro:
            messagebox.showerror(
                "Abrir logs",
                f"Não foi possível abrir a pasta de logs.\n\n{erro}",
            )

    def mostra_guia(self):
        janela = ctk.CTkToplevel(self.root)
        janela.title("Como usar")
        janela.geometry("680x480")
        janela.minsize(560, 400)
        janela.configure(fg_color=COR_FUNDO)
        janela.transient(self.root)
        janela.grid_rowconfigure(1, weight=1)
        janela.grid_columnconfigure(0, weight=1)

        titulo = ctk.CTkLabel(
            janela,
            text="COMO USAR O ROBÔ",
            font=("Segoe UI", 20, "bold"),
            text_color=COR_VERDE,
            anchor="w",
        )
        titulo.grid(row=0, column=0, sticky="w", padx=24, pady=(22, 12))

        texto = ctk.CTkTextbox(
            janela,
            fg_color=COR_CARD,
            border_width=1,
            border_color=COR_BORDA,
            text_color=COR_TEXTO,
            font=("Segoe UI", 13),
            corner_radius=0,
        )
        texto.grid(row=1, column=0, sticky="nsew", padx=24, pady=(0, 16))
        texto.insert(
            "1.0",
            "1. Selecione a base de dados no formato Excel (.xlsx ou .xlsb).\n\n"
            "2. Selecione a pasta de trabalho onde o robô vai gravar os Downloads, "
            "o Histórico e os Logs.\n\n"
            "3. Opcionalmente, informe o número da loja em que o processamento deve começar. "
            "Se ficar em branco, o robô começa pela primeira loja da base.\n\n"
            "4. Clique em INICIAR PROCESSAMENTO.\n\n"
            "O robô consulta o Mediador para cada loja e baixa, renomeia e converte os "
            "documentos na pasta _Leitura em andamento. Se a execução chegar ao fim com "
            "pelo menos um documento, ele envia o relatório por e-mail e essa leitura passa "
            "a ser a oficial (Downloads, Histórico e Logs); a oficial anterior fica em "
            "_Leitura anterior <data>. Se der errado, a leitura oficial não muda.\n\n"
            "Se a execução for interrompida, rodar de novo no mesmo dia (sem loja inicial) "
            "continua de onde parou; em outro dia, começa do zero.\n\n"
            "Os logs permanentes ficam em:\n"
            f"{PASTA_LOG_PERMANENTE}\n\n"
            "Use o botão ABRIR LOGS para acessar essa pasta.",
        )
        texto.configure(state="disabled")

        botao_fechar = ctk.CTkButton(
            janela,
            text="FECHAR",
            width=120,
            height=44,
            fg_color="transparent",
            hover_color=COR_CARD_HOVER,
            border_width=1,
            border_color=COR_BORDA,
            text_color=COR_TEXTO,
            font=("Segoe UI", 11, "bold"),
            corner_radius=0,
            command=janela.destroy,
        )
        botao_fechar.grid(row=2, column=0, sticky="e", padx=24, pady=(0, 20))

        janela.grab_set()
        janela.after(60, janela.lift)

    def on_close(self):
        if self.process_running:
            if messagebox.askyesno(
                "Confirmação",
                "O processo ainda não foi concluído. Deseja sair e encerrar a aplicação?",
            ):
                stop_execution()
                self.root.destroy()
                sys.exit()
            return

        self._cancelar_tooltip()
        self.root.destroy()
        sys.exit()


if __name__ == "__main__":
    ctk.set_appearance_mode("dark")
    root = ctk.CTk()
    should_auto_start = "--auto-start" in sys.argv
    app = App(root, auto_start=should_auto_start)
    root.mainloop()
    sys.exit()
