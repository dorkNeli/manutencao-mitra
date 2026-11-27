"""Controle de Manutencao - Mitra Itaguai."""
import sys


def verificar(caminho: str) -> int:
    """Teste rapido sem janela, usado na geracao do .exe."""
    import datetime as dt
    import os
    import tempfile

    from manutencao.arquivo import recurso
    from manutencao.dados import BaseManutencao
    from manutencao.relatorio import gerar_pdf
    from manutencao.xlsx import Pasta

    pasta = Pasta(caminho)
    base = BaseManutencao(pasta)
    base.preparar("verificacao")
    nova = BaseManutencao(Pasta(pasta.to_bytes()))
    assert len(nova.ocorrencias()) > 0
    assert os.path.exists(recurso("logo.png"))
    with tempfile.TemporaryDirectory() as d:
        gerar_pdf(os.path.join(d, "r.pdf"), nova.ocorrencias(), 2026, 10,
                  logo=recurso("logo.png"), hoje=dt.date(2026, 11, 27))
    import tkinter  # noqa: F401
    return 0


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--verificar":
        sys.exit(verificar(sys.argv[2]))
    from manutencao.gui import main
    main()
