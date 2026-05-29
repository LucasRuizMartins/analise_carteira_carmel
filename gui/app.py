"""
gui/app.py — Interface Gráfica Tkinter (SRP).

Uso:
    python main.py --gui
"""

from __future__ import annotations

import logging
import threading
import tkinter as tk
from tkinter import messagebox, scrolledtext
from typing import Optional

import pandas as pd

from core.alert_engine import AlertEngine
from core.config_manager import ConfigManager
from core.data_processor import DataProcessor
from core.email_builder import EmailBuilder
from core.email_sender import EmailSender
from persistence.metadata_store import MetadataStore

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Paleta de cores
# ---------------------------------------------------------------------------
_COR_BG = "#1a1a2e"
_COR_PANEL = "#16213e"
_COR_CARD = "#0f3460"
_COR_ACCENT = "#04AA6D"
_COR_DANGER = "#e94560"
_COR_WARN = "#f0a500"
_COR_TEXT = "#eaeaea"
_COR_TEXT_DIM = "#8892a4"
_COR_BTN_HOVER = "#05c87e"
_FONTE_TITULO = ("Segoe UI", 20, "bold")
_FONTE_LABEL = ("Segoe UI", 10)
_FONTE_LABEL_BOLD = ("Segoe UI", 10, "bold")
_FONTE_STATUS = ("Segoe UI", 9)
_FONTE_LOG = ("Consolas", 9)

# E-mail de teste (envio individual para validação)
_EMAIL_TESTE = "lucas@carmelcapital.com.br"


class UnificadorApp(tk.Tk):
    """
    Janela principal do Unificador CD.

    Responsabilidade única: orquestrar a UI — conecta eventos de
    botão aos serviços do domínio, exibe status e log ao usuário.
    """

    def __init__(self) -> None:
        super().__init__()

        # --- Serviços (Dependency Injection) ---
        self._config = ConfigManager()
        self._processor = DataProcessor(self._config)
        self._engine = AlertEngine()
        self._builder = EmailBuilder()
        self._sender = EmailSender()
        self._store = MetadataStore()

        # --- Estado interno ---
        self._html_email: Optional[str] = None
        self._total_alertas: int = 0
        self._em_execucao: bool = False
        self._var_dias_corte = tk.IntVar(value=7)  # Padrão: 7 dias
        self._dias_corte_usado: Optional[int] = None

        # --- Janela ---
        self.title("Unificador CD — Carmel Capital")
        self.geometry("860x700")
        self.resizable(True, True)
        self.configure(bg=_COR_BG)

        self._construir_ui()
        self._atualizar_status_labels()
        self._verificar_relatorio_em_disco()

    # ------------------------------------------------------------------
    # Construção da UI
    # ------------------------------------------------------------------

    def _construir_ui(self) -> None:
        self._frame_header()
        self._frame_status()
        self._frame_acoes()
        self._frame_log()
        self._frame_rodape()

    def _frame_header(self) -> None:
        frame = tk.Frame(self, bg=_COR_BG, pady=18)
        frame.pack(fill="x")
        tk.Label(frame, text="⬡  UNIFICADOR CD", font=_FONTE_TITULO,
                 bg=_COR_BG, fg=_COR_ACCENT).pack()
        tk.Label(frame, text="Sistema de Alertas FIDC — Carmel Capital",
                 font=_FONTE_STATUS, bg=_COR_BG, fg=_COR_TEXT_DIM).pack()
        tk.Frame(self, bg=_COR_CARD, height=1).pack(fill="x", padx=20)

    def _frame_status(self) -> None:
        frame = tk.Frame(self, bg=_COR_PANEL, padx=20, pady=14)
        frame.pack(fill="x", padx=20, pady=(14, 6))

        tk.Label(frame, text="📊  Status da Última Execução",
                 font=_FONTE_LABEL_BOLD, bg=_COR_PANEL, fg=_COR_TEXT
                 ).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 8))

        for row, (rotulo, attr) in enumerate([
            ("Última geração do relatório:", "_lbl_ultima_geracao"),
            ("Último envio de e-mail:", "_lbl_ultimo_email"),
            ("Alertas detectados (última geração):", "_lbl_alertas"),
        ], start=1):
            tk.Label(frame, text=rotulo, font=_FONTE_LABEL,
                     bg=_COR_PANEL, fg=_COR_TEXT_DIM
                     ).grid(row=row, column=0, sticky="w", padx=(0, 16), pady=(4, 0))
            lbl = tk.Label(frame, text="—", font=_FONTE_LABEL_BOLD,
                           bg=_COR_PANEL, fg=_COR_ACCENT)
            lbl.grid(row=row, column=1, sticky="w", pady=(4, 0))
            setattr(self, attr, lbl)

    def _frame_acoes(self) -> None:
        """
        Painel com botões de ação.

        Botões de envio ficam separados por modo:
          - 🧪 Testar (só eu)  → envia apenas para _EMAIL_TESTE
          - ✉  Enviar para Todos → envia para a lista completa de destinatários
        """
        frame = tk.Frame(self, bg=_COR_BG, pady=10)
        frame.pack(fill="x", padx=20)

        # --- Configuração de Janela de Corte ---
        tk.Label(frame, text="Janela de Corte (dias):", font=_FONTE_LABEL,
                 bg=_COR_BG, fg=_COR_TEXT_DIM).pack(side="left", padx=(0, 4))
        
        # Widget Spinbox para seleção numérica
        spn = tk.Spinbox(
            frame, from_=1, to=90, textvariable=self._var_dias_corte,
            width=5, font=_FONTE_LABEL_BOLD, bg=_COR_PANEL, fg=_COR_TEXT,
            buttonbackground=_COR_CARD, relief="flat", justify="center"
        )
        spn.pack(side="left", padx=(0, 20))

        # Gerar Relatório
        self._btn_gerar = self._criar_botao(
            frame, "▶  Gerar Relatório Unificado", _COR_ACCENT, self._on_gerar,
        )
        self._btn_gerar.pack(side="left", padx=(0, 12))

        # Enviar só para mim (teste)
        self._btn_teste = self._criar_botao(
            frame, "🧪  Testar", _COR_WARN,
            self._on_enviar_teste, estado=tk.DISABLED,
        )
        self._btn_teste.pack(side="left", padx=(0, 6))

        # Enviar para todos
        self._btn_todos = self._criar_botao(
            frame, "✉  Enviar para Todos", _COR_DANGER,
            self._on_enviar_todos, estado=tk.DISABLED,
        )
        self._btn_todos.pack(side="left")

        # Limpar Log
        self._criar_botao(
            frame, "🗑  Limpar Log", _COR_CARD, self._limpar_log,
        ).pack(side="right")

    def _frame_log(self) -> None:
        frame = tk.Frame(self, bg=_COR_BG)
        frame.pack(fill="both", expand=True, padx=20, pady=(6, 0))
        tk.Label(frame, text="📋  Log de Execução", font=_FONTE_LABEL_BOLD,
                 bg=_COR_BG, fg=_COR_TEXT_DIM).pack(anchor="w")
        self._txt_log = scrolledtext.ScrolledText(
            frame, font=_FONTE_LOG, bg="#0d0d1a", fg=_COR_TEXT,
            insertbackground=_COR_TEXT, relief="flat", bd=0,
            wrap="word", state="disabled", height=16,
        )
        self._txt_log.pack(fill="both", expand=True, pady=(4, 0))
        self._txt_log.tag_config("INFO", foreground=_COR_TEXT)
        self._txt_log.tag_config("OK", foreground=_COR_ACCENT)
        self._txt_log.tag_config("ERRO", foreground=_COR_DANGER)
        self._txt_log.tag_config("AVISO", foreground=_COR_WARN)

    def _frame_rodape(self) -> None:
        frame = tk.Frame(self, bg=_COR_CARD, height=28)
        frame.pack(fill="x", side="bottom")
        tk.Label(frame, text="Carmel Capital © Tecnologia — Unificador CD v2.1",
                 font=("Segoe UI", 8), bg=_COR_CARD, fg=_COR_TEXT_DIM,
                 ).pack(side="right", padx=12, pady=5)

    # ------------------------------------------------------------------
    # Helpers de UI
    # ------------------------------------------------------------------

    def _criar_botao(
        self, parent: tk.Widget, texto: str, cor: str,
        comando, estado: str = tk.NORMAL,
    ) -> tk.Button:
        btn = tk.Button(
            parent, text=texto, font=_FONTE_LABEL_BOLD,
            bg=cor, fg="#fff", activebackground=_COR_BTN_HOVER,
            activeforeground="#fff", relief="flat", cursor="hand2",
            padx=14, pady=8, command=comando, state=estado,
        )
        btn.bind("<Enter>", lambda e: btn.config(bg=_COR_BTN_HOVER))
        btn.bind("<Leave>", lambda e: btn.config(bg=cor))
        return btn

    def _log(self, mensagem: str, nivel: str = "INFO") -> None:
        """Escreve no log (thread-safe)."""
        self.after(0, self._escrever_log, mensagem, nivel)

    def _escrever_log(self, mensagem: str, nivel: str) -> None:
        self._txt_log.config(state="normal")
        self._txt_log.insert("end", f"[{nivel}] {mensagem}\n", nivel)
        self._txt_log.see("end")
        self._txt_log.config(state="disabled")

    def _limpar_log(self) -> None:
        self._txt_log.config(state="normal")
        self._txt_log.delete("1.0", "end")
        self._txt_log.config(state="disabled")

    def _set_botoes(
        self,
        gerar: bool = True,
        email: bool = False,
    ) -> None:
        """Habilita/desabilita todos os botões de ação (thread-safe)."""
        def _aplicar() -> None:
            self._btn_gerar.config(state=tk.NORMAL if gerar else tk.DISABLED)
            self._btn_teste.config(state=tk.NORMAL if email else tk.DISABLED)
            self._btn_todos.config(state=tk.NORMAL if email else tk.DISABLED)
        self.after(0, _aplicar)

    def _atualizar_status_labels(self) -> None:
        geracao = self._store.ler_ultima_geracao() or "Nunca executado"
        email = self._store.ler_ultimo_envio_email() or "Nunca enviado"
        alertas = self._store.ler_total_alertas()
        self._lbl_ultima_geracao.config(text=geracao)
        self._lbl_ultimo_email.config(text=email)
        self._lbl_alertas.config(
            text=str(alertas) if alertas else "—",
            fg=_COR_DANGER if alertas > 0 else _COR_ACCENT,
        )

    def _verificar_relatorio_em_disco(self) -> None:
        """
        Habilita os botões de envio se o Excel consolidado já existir em disco.
        Chamado na inicialização — permite enviar sem precisar gerar primeiro.
        """
        path = self._config.get_path_consolidado()
        if path.exists():
            self._log(
                f"Relatório disponível em disco: {path.name}  "
                f"— botões de envio habilitados.",
                "OK",
            )
            self._set_botoes(gerar=True, email=True)
        else:
            self._log(
                "Nenhum relatório em disco encontrado. Gere o relatório primeiro.",
                "AVISO",
            )

    # ------------------------------------------------------------------
    # Handlers de eventos
    # ------------------------------------------------------------------

    def _on_gerar(self) -> None:
        if self._em_execucao:
            messagebox.showwarning("Em execução", "Aguarde a operação em andamento.")
            return
        self._em_execucao = True
        self._set_botoes(gerar=False, email=False)
        threading.Thread(target=self._tarefa_gerar, daemon=True).start()

    def _on_enviar_teste(self) -> None:
        """Envia apenas para o e-mail de teste (lucas@carmelcapital.com.br)."""
        if self._em_execucao:
            messagebox.showwarning("Em execução", "Aguarde a operação em andamento.")
            return
        confirmar = messagebox.askyesno(
            "Confirmar Envio de Teste",
            f"Enviar relatório APENAS para:\n{_EMAIL_TESTE}",
        )
        if not confirmar:
            return
        self._em_execucao = True
        self._set_botoes(gerar=False, email=False)
        threading.Thread(
            target=self._tarefa_enviar_email,
            args=([_EMAIL_TESTE],),
            daemon=True,
        ).start()

    def _on_enviar_todos(self) -> None:
        """Envia para a lista completa de destinatários."""
        if self._em_execucao:
            messagebox.showwarning("Em execução", "Aguarde a operação em andamento.")
            return
        dest = self._config.get_destinatarios()
        confirmar = messagebox.askyesno(
            "Confirmar Envio para Todos",
            f"Enviar relatório para {len(dest)} destinatário(s)?\n\n"
            + "\n".join(dest),
        )
        if not confirmar:
            return
        self._em_execucao = True
        self._set_botoes(gerar=False, email=False)
        threading.Thread(
            target=self._tarefa_enviar_email,
            args=(dest,),
            daemon=True,
        ).start()

    # ------------------------------------------------------------------
    # Tarefas em background
    # ------------------------------------------------------------------

    def _carregar_html_se_necessario(self) -> bool:
        """
        Garante que self._html_email esteja populado.

        Se já houver HTML em memória (gerado nesta sessão) e a janela de
        corte for a mesma, usa diretamente.
        Caso contrário, lê o Excel consolidado do disco, processa pelo
        AlertEngine e constrói o HTML via EmailBuilder.

        Returns:
            True se o HTML estiver pronto, False se o arquivo não existir.
        """
        dias_corte = self._var_dias_corte.get()

        if self._html_email and self._dias_corte_usado == dias_corte:
            self._log(f"Usando HTML já gerado em memória (corte: {dias_corte} dias).", "INFO")
            return True

        path = self._config.get_path_consolidado()
        if not path.exists():
            self._log(
                f"Arquivo não encontrado: {path}. Gere o relatório primeiro.",
                "ERRO",
            )
            return False

        self._log(f"Carregando relatório do disco: {path.name}...", "INFO")
        try:
            df_global = pd.read_excel(path)
            if "NOME_FUNDO" not in df_global.columns:
                self._log("Coluna 'NOME_FUNDO' não encontrada no Excel.", "ERRO")
                return False

            dados = {
                fundo: grupo.reset_index(drop=True)
                for fundo, grupo in df_global.groupby("NOME_FUNDO")
            }
            self._log(f"  ✓ {len(dados)} fundos carregados do disco.", "OK")

            self._log("Recalculando alertas Z-Score...", "INFO")
            relatorio = self._engine.processar(dados)

            self.after(0, lambda: self._var_dias_corte.set(dias_corte)) # Sincroniza se necessário

            hoje_dt = pd.to_datetime("today")
            data_corte = hoje_dt - pd.Timedelta(days=dias_corte)
            self._html_email, total_osc, fundos_c_alerta = self._builder.build(
                relatorio, data_corte, hoje_dt.strftime("%d/%m/%Y")
            )
            self._dias_corte_usado = dias_corte
            self._log(
                f"  ✓ HTML pronto (corte: {dias_corte} dias) — {total_osc} oscilações.",
                "OK",
            )
            return True

        except Exception as exc:
            self._log(f"Erro ao carregar relatório do disco: {exc}", "ERRO")
            logger.exception("Erro em _carregar_html_se_necessario")
            return False

    def _tarefa_gerar(self) -> None:
        """Pipeline completo de consolidação + análise (thread separada)."""
        try:
            self._log("=== Iniciando geração do relatório... ===", "INFO")

            self._log("▶ Etapa 1 — Consolidando fundos...", "INFO")
            dados = self._processor.consolidar()
            self._log(f"  ✓ {len(dados)} fundos carregados.", "OK")

            path_saida = self._config.get_path_consolidado()
            try:
                self._processor.salvar(dados, path_saida)
                self._log(f"  ✓ Excel salvo em: {path_saida}", "OK")
            except Exception as exc:
                self._log(f"  ⚠ Não foi possível salvar o Excel: {exc}", "AVISO")

            self._log("▶ Etapa 2 — Calculando alertas Z-Score...", "INFO")
            relatorio = self._engine.processar(dados)
            self._total_alertas = sum(
                len(df) for df in relatorio.values() if not df.empty
            )
            self._log(f"  ✓ Análise concluída — {self._total_alertas} alertas.", "OK")

            self._log("▶ Etapa 3 — Construindo HTML do e-mail...", "INFO")
            dias_corte = self._var_dias_corte.get()
            hoje_dt = pd.to_datetime("today")
            data_corte = hoje_dt - pd.Timedelta(days=dias_corte)
            self._html_email, total_osc, fundos_c_alerta = self._builder.build(
                relatorio, data_corte, hoje_dt.strftime("%d/%m/%Y")
            )
            self._dias_corte_usado = dias_corte
            self._log(
                f"  ✓ HTML gerado (corte: {dias_corte} dias) — {total_osc} oscilações.",
                "OK",
            )

            self._store.registrar_geracao(self._total_alertas)
            self.after(0, self._atualizar_status_labels)
            self._log("=== Relatório gerado com sucesso! ===", "OK")
            self._set_botoes(gerar=True, email=True)

        except Exception as exc:
            self._log(f"ERRO durante a geração: {exc}", "ERRO")
            logger.exception("Erro na geração do relatório")
            self._set_botoes(gerar=True, email=False)
            self.after(
                0,
                lambda: messagebox.showerror(
                    "Erro", f"Falha na geração do relatório:\n{exc}"
                ),
            )
        finally:
            self._em_execucao = False

    def _tarefa_enviar_email(self, destinatarios: list[str]) -> None:
        """
        Envia o e-mail para a lista informada (thread separada).

        Carrega o HTML do disco automaticamente se não estiver em memória.

        Args:
            destinatarios: Lista de endereços de e-mail de destino.
        """
        try:
            self._log("=== Iniciando envio de e-mail... ===", "INFO")
            self._log(f"  Destinatários: {', '.join(destinatarios)}", "INFO")

            if not self._carregar_html_se_necessario():
                self._log("Envio cancelado — HTML não disponível.", "ERRO")
                return

            hoje_dt = pd.to_datetime("today")
            assunto = f"Relatório de Alertas FIDC - {hoje_dt.strftime('%d/%m/%Y')}"
            self._sender.enviar(self._html_email, destinatarios, assunto)

            self._store.registrar_envio_email()
            self.after(0, self._atualizar_status_labels)

            self._log(
                f"  ✓ E-mail enviado para {len(destinatarios)} destinatário(s).",
                "OK",
            )
            self._log("=== Envio concluído com sucesso! ===", "OK")

        except RuntimeError as exc:
            self._log(f"ERRO ao enviar e-mail: {exc}", "ERRO")
            self.after(
                0,
                lambda: messagebox.showerror(
                    "Erro de Envio", f"Falha ao enviar o e-mail:\n{exc}"
                ),
            )
        except Exception as exc:
            self._log(f"ERRO inesperado: {exc}", "ERRO")
            logger.exception("Erro inesperado no envio de e-mail")
        finally:
            self._em_execucao = False
            self._set_botoes(gerar=True, email=True)
