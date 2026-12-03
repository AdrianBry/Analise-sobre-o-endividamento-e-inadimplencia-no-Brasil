"""Verificações rápidas dos arquivos necessários ao dashboard hospedado."""
from pathlib import Path
import sys
import pandas as pd

ROOT = Path(__file__).resolve().parent
REQUIRED_FILES = [
    ROOT / "Análise Inadimplência" / "dataset" / "base_inadimplencia.xlsx",
    ROOT / "Análise Inadimplência" / "dataset" / "indicadores_bcb.xlsx",
    ROOT / "Análise PEIC" / "Resultados_Excel" / "Resultados_PEIC.xlsx",
    ROOT / "dashboard" / "dashboard.py",
]
PEIC_SHEETS = {
    "Dados_Tratados", "Indicadores", "Tipos_Divida", "Comprometimento",
    "Correlacao_Pearson", "Correlacao_Spearman",
}

errors = []
for path in REQUIRED_FILES:
    if path.is_file():
        print(f"[OK] {path.relative_to(ROOT)}")
    else:
        errors.append(f"Arquivo ausente: {path.relative_to(ROOT)}")
        print(f"[ERRO] {errors[-1]}")

peic = ROOT / "Análise PEIC" / "Resultados_Excel" / "Resultados_PEIC.xlsx"
if peic.is_file():
    try:
        sheets = set(pd.ExcelFile(peic).sheet_names)
        missing = PEIC_SHEETS - sheets
        if missing:
            errors.append("Abas ausentes na planilha PEIC: " + ", ".join(sorted(missing)))
            print(f"[ERRO] {errors[-1]}")
        else:
            print("[OK] Abas esperadas da planilha PEIC encontradas")
    except Exception as exc:
        errors.append(f"Não foi possível abrir a planilha PEIC: {exc}")
        print(f"[ERRO] {errors[-1]}")

if errors:
    sys.exit(1)
print("\nEstrutura básica validada.")
