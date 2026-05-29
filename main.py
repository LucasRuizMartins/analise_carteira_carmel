"""
main.py — Ponto de entrada do Unificador CD.

Uso:
    # Modo CLI (pipeline completo no terminal):
    python main.py

    # Modo GUI (interface Tkinter):
    python main.py --gui

    # Com parâmetros customizados (CLI):
    python main.py --dias-corte 14 --janela 90 --threshold 2.5 --sem-excel
"""

from __future__ import annotations

import argparse
import logging
import sys

import pandas as pd

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger(__name__)

# Quando empacotado como .exe, abre sempre o GUI
if getattr(sys, "frozen", False) and "--gui" not in sys.argv:
    sys.argv.append("--gui")


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------


def _parse_args() -> argparse.Namespace:
    """Analisa os argumentos da linha de comando."""
    parser = argparse.ArgumentParser(
        prog="unificador_cd",
        description="Unificador CD — Relatório de Alertas FIDC.",
    )
    parser.add_argument(
        "--gui",
        action="store_true",
        help="Abre a interface gráfica Tkinter.",
    )
    parser.add_argument(
        "--dias-corte",
        type=int,
        default=7,
        metavar="N",
        help="Janela de dias retroativos para filtrar alertas no e-mail (padrão: 7).",
    )
    parser.add_argument(
        "--janela",
        type=int,
        default=80,
        metavar="N",
        help="Número de dias históricos por fundo para o Z-Score (padrão: 80).",
    )
    parser.add_argument(
        "--threshold",
        type=float,
        default=2.0,
        metavar="T",
        help="Limiar de desvios padrão para o alerta Z-Score (padrão: 2.0).",
    )
    parser.add_argument(
        "--sem-excel",
        action="store_true",
        help="Não salva o arquivo Excel consolidado.",
    )
    parser.add_argument(
        "--sem-email",
        action="store_true",
        help="Executa o pipeline sem enviar e-mail.",
    )
    return parser.parse_args()


# ---------------------------------------------------------------------------
# Modo GUI
# ---------------------------------------------------------------------------


def _iniciar_gui() -> None:
    """Inicializa e exibe a interface gráfica Tkinter."""
    try:
        from gui.app import UnificadorApp  # noqa: PLC0415

        app = UnificadorApp()
        app.mainloop()
    except ImportError as exc:
        logger.error("Erro ao importar GUI: %s", exc)
        sys.exit(1)
    except Exception as exc:
        logger.error("Erro inesperado na GUI: %s", exc)
        sys.exit(1)


# ---------------------------------------------------------------------------
# Modo CLI
# ---------------------------------------------------------------------------


def _executar_cli(args: argparse.Namespace) -> None:
    """
    Executa o pipeline completo no terminal.

    Args:
        args: Argumentos parseados da linha de comando.
    """
    from core.alert_engine import AlertEngine  # noqa: PLC0415
    from core.config_manager import ConfigManager  # noqa: PLC0415
    from core.data_processor import DataProcessor  # noqa: PLC0415
    from core.email_builder import EmailBuilder  # noqa: PLC0415
    from core.email_sender import EmailSender  # noqa: PLC0415
    from persistence.metadata_store import MetadataStore  # noqa: PLC0415

    config = ConfigManager()
    processor = DataProcessor(config)
    engine = AlertEngine(janela_dias=args.janela, threshold=args.threshold)
    builder = EmailBuilder()
    sender = EmailSender()
    store = MetadataStore()

    # --- Etapa 1: Consolidação ---
    logger.info("=== Etapa 1: Consolidação dos Fundos ===")
    dados = processor.consolidar()

    if not args.sem_excel:
        try:
            path_saida = config.get_path_consolidado()
            processor.salvar(dados, path_saida)
        except Exception as exc:
            logger.warning("Não foi possível salvar o Excel consolidado: %s", exc)

    # --- Etapa 2: Análise de Variação ---
    logger.info("=== Etapa 2: Análise de Variação (Z-Score) ===")
    relatorio = engine.processar(dados)

    total_alertas = sum(len(df) for df in relatorio.values() if not df.empty)

    # --- Etapa 3: Formatação e Envio ---
    logger.info("=== Etapa 3: Formatação e Envio do E-mail ===")
    hoje_dt = pd.to_datetime("today")
    data_hoje = hoje_dt.strftime("%d/%m/%Y")
    data_corte = hoje_dt - pd.Timedelta(days=args.dias_corte)

    html, total_osc, fundos_c_alerta = builder.build(relatorio, data_corte, data_hoje)

    logger.info(
        "Resumo: %d oscilações em %d fundos.", total_osc, fundos_c_alerta
    )

    # Persiste metadados de geração
    store.registrar_geracao(total_alertas)

    if not args.sem_email:
        try:
            destinatarios = config.get_destinatarios()
            assunto = f"Relatório de Alertas FIDC - {data_hoje}"
            sender.enviar(html, destinatarios, assunto)
            store.registrar_envio_email()
        except RuntimeError as exc:
            logger.error("Falha no envio de e-mail: %s", exc)
    else:
        logger.info("Envio de e-mail ignorado (--sem-email).")

    logger.info("=== Pipeline concluído com sucesso. ===")


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------


def main() -> None:
    """Ponto de entrada principal."""
    args = _parse_args()

    if args.gui:
        _iniciar_gui()
    else:
        _executar_cli(args)


if __name__ == "__main__":
    main()
