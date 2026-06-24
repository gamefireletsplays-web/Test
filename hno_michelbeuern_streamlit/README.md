# HNO Michelbeuern Termin-Demo

Streamlit-Demo für eine gemeinsame Terminvergabe mit 100 synthetischen Patient:innen in Wien.

## Inhalt

- `streamlit_app.py` – die komplette Web-App
- `requirements.txt` – Pakete für Streamlit Community Cloud
- `data/HNO_Michelbeuern_Wien_100_Patienten_Demo.xlsx` – synthetische Demo-Daten

## Lokal starten

```bash
pip install -r requirements.txt
streamlit run streamlit_app.py
```

## Auf Streamlit Community Cloud deployen

1. Alle Dateien in ein GitHub-Repository hochladen.
2. Bei Streamlit Community Cloud eine neue App erstellen.
3. Repository, Branch und Main file path auswählen.
4. Main file path: `streamlit_app.py`.

## Wichtig zur Datenhaltung

Die App nutzt SQLite als gemeinsame Datenbankdatei im laufenden Streamlit-Server. Damit sehen alle gleichzeitig geöffneten Browser denselben Datenstand.

Für eine dauerhafte echte Produktivlösung sollte statt SQLite ein externer zentraler Datenbankdienst verwendet werden, zum Beispiel PostgreSQL/Supabase. SQLite in Streamlit Community Cloud ist für diese Vorführung geeignet, aber nicht als endgültige Patientendatenbank.

## Datenschutz

Alle Daten sind synthetisch. Die SVNR-Werte sind fiktive Demo-Nummern und dürfen nicht als echte Sozialversicherungsnummern verwendet werden.
