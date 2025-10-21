# Email Automation Toolkit (Outlook + Python)

Automatiza la **clasificación de correos** en Outlook (Windows) y genera un **dashboard** desde los logs — sin Power Automate.

## Estructura
```
email-automation-toolkit/
├─ scripts/
│  ├─ classify_emails.py                 # Clasificador principal (mueve y loggea)
│  ├─ classify_emails_commented.py       # Versión con comentarios pedagógicos
│  ├─ run_loop.py                        # Ejecuta el clasificador cada N minutos
│  ├─ run_loop_commented.py              # Idem, comentado
│  ├─ dashboard_from_log.py              # KPIs + gráficos desde email_log.csv
│  ├─ dashboard_from_log_commented.py    # Idem, comentado
│  └─ dedupe_email_log.py                # Deduper: EntryID único y corte semanal
├─ config/
│  ├─ rules.json                         # Reglas efectivas (sin comentarios)
│  └─ rules.jsonc                        # Guía de reglas con comentarios
├─ samples/
│  └─ tera_shipments_sample.csv          # Ejemplo para dashboards de operaciones
├─ docs/
│  ├─ README_PY_ONLY.txt                 # Guía rápida de instalación/uso
│  ├─ PowerAutomate_Flow_Outline.md      # (opcional) Alternativa Power Automate
│  └─ OfficeScript_WeeklyReport.ts       # (opcional) Script para Excel Online
├─ .gitignore
├─ LICENSE
└─ requirements.txt
```

## Requisitos
- Windows + Outlook (Microsoft 365) con sesión iniciada
- Python 3.10+ y `pip`

## Instalación rápida
```bash
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
```

## Uso
1) Editá `config/rules.json` (keywords, categorías, owner, carpeta destino).
2) Ejecutá el clasificador **una vez**:
```bash
cd scripts
python classify_emails.py
```
Se crearán/actualizarán `email_log.csv` y `email_log.xlsx` en el directorio actual.

3) Modo continuo (cada 5 min):
```bash
python run_loop.py
```

4) Dashboard desde el log:
```bash
python dashboard_from_log.py
```
Salida: `kpi_summary.csv`, `emails_por_categoria.png`, `emails_por_owner.png`, `volumen_semanal.png`.

5) Limpieza de duplicados y semana actual:
```bash
python dedupe_email_log.py
```
Salida: `email_log_dedup.csv` y `email_log_latest_week.csv`.

## Campos del log
- `Timestamp`, `ReceivedTime`, `From`, `SenderEmail`, `SenderDomain`
- `Subject`, `Category`, `Owner`, `MatchedKeyword`, `MovedTo`
- `HasAttachment`, `AttachmentCount`, `SizeKB`, `EntryID`

## Licencia
MIT. Cambiá la licencia si necesitás otra (Apache-2.0, GPLv3, etc.).