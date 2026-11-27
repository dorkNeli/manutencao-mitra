# Controle de Manutenção — Mitra Itaguaí

Programa Windows (Tkinter) para a Estela registrar ocorrências, visitas técnicas e status
dos equipamentos direto na planilha `Manutencao Galpao Geral.xlsx`.

- `manutencao/xlsx.py` — edição cirúrgica do .xlsx (preserva logo WPS, fotos e formatação).
- `manutencao/dados.py` — regras: colunas, status, carga inicial, histórico, cadastros.
- `manutencao/arquivo.py` — trava do Excel, backup, gravação atômica, fotos.
- `manutencao/relatorio.py` — relatório mensal em PDF.
- `manutencao/gui.py` — telas.

Testes: `python -m pytest tests`. O `.exe` é gerado pelo GitHub Actions
(`.github/workflows/build.yml`) em Windows; a pasta pronta para o pen drive sai como artefato
`ManutencaoMitra.zip`.
