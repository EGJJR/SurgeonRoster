# Surgeon Roster Dashboard

A Streamlit app for managing surgeon rosters. Supports local testing with mock data and is designed to connect to Snowflake for production.

## Features

- **View Roster** — Browse all surgeons in a data table
- **Add Surgeon** — Add surgeons with provider, practice, specialty, and institute details
- **Edit Surgeon** — Update existing surgeon records
- **Remove Surgeon** — Delete surgeons with confirmation

## Quick Start

```bash
pip install -r requirements.txt
streamlit run surgeon_roster_dashboard_local_test.py
```

Runs at **http://localhost:8501**.

## Project Structure

| File | Description |
|------|-------------|
| `surgeon_roster_dashboard_local_test.py` | Main app — local test mode with mock data |
| `surgeon_roster_dashboard.py` | Production version (Snowflake) |
| `dropdown_options.json` | Dropdown options for forms |
| `requirements.txt` | Python dependencies |

## Data Model

Surgeon records include provider (name, NPI), employment (EE type, status), practice and specialty, institute/location, and flags (core physician, CAJR, onboarding, etc.). Timestamps track creation and updates.

## Notes

- **Local mode**: Data lives in Streamlit session state and is lost on restart.
- **Production**: Use `surgeon_roster_dashboard.py` with a configured Snowflake connection.
