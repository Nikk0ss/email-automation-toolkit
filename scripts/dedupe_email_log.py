import pandas as pd
from pathlib import Path

# Dedupea email_log.csv por EntryID y guarda:
# - email_log_dedup.csv (último registro por EntryID)
# - email_log_latest_week.csv (semana actual, dedupeada)

log_path = Path("email_log.csv")
if not log_path.exists():
    raise SystemExit("No se encontró 'email_log.csv'. Ejecutá primero classify_emails.py.")

df = pd.read_csv(log_path, parse_dates=["Timestamp"], infer_datetime_format=True)

# Último por EntryID
df_sorted = df.sort_values("Timestamp")
dedup = df_sorted.drop_duplicates(subset=["EntryID"], keep="last")
dedup.to_csv("email_log_dedup.csv", index=False, encoding="utf-8")

# Semana ISO actual
week_now = pd.Timestamp.now().isocalendar().week
latest_week = dedup[dedup["Timestamp"].dt.isocalendar().week == week_now]
latest_week.to_csv("email_log_latest_week.csv", index=False, encoding="utf-8")

print("Generado: email_log_dedup.csv, email_log_latest_week.csv")