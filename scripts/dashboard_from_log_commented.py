"""
dashboard_from_log_commented.py
--------------------------------
Lee `email_log.csv` y genera KPIs + gráficos.
"""

import pandas as pd
import matplotlib.pyplot as plt
from pathlib import Path

def load_log(path: Path) -> pd.DataFrame:
    """Carga CSV, normaliza columnas y crea columna 'Week' (inicio de semana)."""
    if not path.exists():
        raise SystemExit("No se encontró 'email_log.csv'. Ejecutá primero classify_emails_commented.py.")
    df = pd.read_csv(path, parse_dates=["Timestamp"], infer_datetime_format=True)
    df["Category"] = df["Category"].fillna("Unclassified")
    df["Owner"] = df["Owner"].fillna("")
    df["Week"] = df["Timestamp"].dt.to_period("W").apply(lambda p: p.start_time)
    return df

def export_kpis(df: pd.DataFrame) -> None:
    """Calcula y escribe KPIs a kpi_summary.csv."""
    total = len(df)
    classified = (df["Category"] != "Unclassified").sum()
    unclassified = total - classified
    rate = round(classified/total, 3) if total else 0.0
    out = pd.DataFrame({"Metric": ["Total emails","Classified","Unclassified","Classification Rate"],
                        "Value": [total, classified, unclassified, rate]})
    out.to_csv("kpi_summary.csv", index=False)

def chart_by_category(df: pd.DataFrame) -> None:
    """Bar chart por categoría."""
    counts = df["Category"].value_counts().sort_values(ascending=False)
    plt.figure()
    counts.plot(kind="bar")
    plt.title("Emails por Categoría"); plt.xlabel("Categoría"); plt.ylabel("Cantidad")
    plt.tight_layout(); plt.savefig("emails_por_categoria.png", dpi=200); plt.close()

def chart_by_owner(df: pd.DataFrame) -> None:
    """Bar chart por owner (omite vacíos)."""
    counts = df[df["Owner"]!=""]["Owner"].value_counts().sort_values(ascending=False)
    plt.figure()
    counts.plot(kind="bar")
    plt.title("Emails por Owner"); plt.xlabel("Owner"); plt.ylabel("Cantidad")
    plt.tight_layout(); plt.savefig("emails_por_owner.png", dpi=200); plt.close()

def chart_weekly_volume(df: pd.DataFrame) -> None:
    """Línea con volumen semanal."""
    weekly = df.groupby("Week")["Subject"].count()
    plt.figure()
    plt.plot(weekly.index, weekly.values)
    plt.title("Volumen semanal de emails"); plt.xlabel("Semana"); plt.ylabel("Emails")
    plt.tight_layout(); plt.savefig("volumen_semanal.png", dpi=200); plt.close()

def main() -> None:
    """Pipeline completo de dashboard."""
    df = load_log(Path("email_log.csv"))
    export_kpis(df)
    chart_by_category(df)
    chart_by_owner(df)
    chart_weekly_volume(df)
    print("Generado: kpi_summary.csv, emails_por_categoria.png, emails_por_owner.png, volumen_semanal.png")

if __name__ == "__main__":
    main()
