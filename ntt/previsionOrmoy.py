# .\venv\Scripts\python.exe .\ntt\previsionOrmoy.py

import os
from datetime import datetime

import requests
import pandas as pd

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo


LAT = 48.52
LON = 2.42
JOURS = 4

URL = "https://api.open-meteo.com/v1/meteofrance"

DESTINATAIRE = "matthieu.gaudry@vinci-energies.com"
SUJET_MAIL = "Prévisions météo Ormoy - Import Power Automate"


params = {
    "latitude": LAT,
    "longitude": LON,
    "timezone": "Europe/Paris",
    "forecast_days": JOURS,
    "daily": ",".join([
        "temperature_2m_max",
        "temperature_2m_min",
        "precipitation_sum",
        "rain_sum",
        "snowfall_sum",
    ]),
    "hourly": "temperature_2m,precipitation,rain,snowfall",
}


r = requests.get(
    URL,
    params=params,
    timeout=30,
    verify=False
)

r.raise_for_status()
data = r.json()


df_jour = pd.DataFrame(data["daily"])

df_jour = df_jour.rename(columns={
    "time": "Date",
    "temperature_2m_max": "Temperature_max_C",
    "temperature_2m_min": "Temperature_min_C",
    "precipitation_sum": "Precipitations_totales_mm",
    "rain_sum": "Pluie_mm",
    "snowfall_sum": "Neige_cm",
})

df_jour["Date"] = pd.to_datetime(df_jour["Date"])

df_jour.insert(0, "Lieu", "Ormoy")
df_jour["Latitude"] = LAT
df_jour["Longitude"] = LON
df_jour
