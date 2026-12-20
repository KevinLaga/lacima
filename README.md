<h1 align="center">La Cima</h1>

<p align="center">
  A Django app I built to run the daily paperwork of a blueberry packing operation:<br>
  shipments, packaging inventory, production, harvest and credits, all in one place.
</p>

<p align="center">
  <img alt="Python" src="https://img.shields.io/badge/Python-3.11-3776AB?logo=python&logoColor=white">
  <img alt="Django" src="https://img.shields.io/badge/Django-5.2-092E20?logo=django&logoColor=white">
  <img alt="PostgreSQL" src="https://img.shields.io/badge/PostgreSQL-production-4169E1?logo=postgresql&logoColor=white">
  <img alt="SQLite" src="https://img.shields.io/badge/SQLite-local-003B57?logo=sqlite&logoColor=white">
</p>

## Why I made it

The company I work for tracked shipments, production and packaging stock in separate spreadsheets, and every invoice and weekly report was put together by hand. I replaced that with one web app. People enter data once, and the reports and invoices come out of it as Excel files. It saves the team around 10 hours a week.

The app is in Spanish because that is what the people using it speak.

## What it does

**Shipments (`empaques`)**
- Capture shipments with their items, presentations and sizes.
- Export an Excel invoice for a single shipment or for any date range, filtered by company or product.
- Remisiones and pedimentos, plus a daily report you can look up by shipment or tracking number.
- Packaging warehouse with a kardex (every movement of every item).
- Daily production sheet, with Excel exports for the day and for the week.

**Harvest (`arandano`)**
- Daily production by field (campo) and variety, and where each load went.
- Inventory ledger that tracks production and outputs.

**Credits (`creditos`)**
- Credits with collateral, interest rates, payment plans and payments (abonos).

**Users**
- Login with password reset.
- Two roles, created with one command: *Capturista* only enters data and *Gestor* can see lists and export reports.

## Built with

- Python 3.11 and Django 5.2
- openpyxl for the Excel files
- SQLite on my machine, PostgreSQL in production (through `DATABASE_URL`)
- WhiteNoise and Gunicorn for deployment

## Run it locally

You need Python 3.11 or newer.

```bash
git clone https://github.com/KevinLaga/lacima.git
cd lacima

# Windows (PowerShell)
python -m venv venv
.\venv\Scripts\Activate.ps1

# macOS / Linux
# python3 -m venv venv && source venv/bin/activate

pip install -r requirements.txt
python manage.py migrate
python manage.py setup_roles
python manage.py createsuperuser
python manage.py runserver
```

Then open http://127.0.0.1:8000 and log in with the user you just created.

For a real deployment set these environment variables: `SECRET_KEY`, `DEBUG=False`, `ALLOWED_HOSTS` and `DATABASE_URL`.

## Project layout

```
lacima/      project settings and urls
empaques/    shipments, packaging inventory, production, reports
arandano/    harvest production and inventory ledger
creditos/    credits, collateral and payments
```

## About me

I'm Kevin Gonzalez, a systems engineer from Baja California Sur. This is the project I'm proudest of, because people use it every day.

[LinkedIn](https://www.linkedin.com/in/kevin-laga-879415447/) · [GitHub](https://github.com/KevinLaga)
