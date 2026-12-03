# .\venv\Scripts\python.exe .\ntt\previsionOrmoy.py

import os
import time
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


VERIFY_SSL = os.getenv("GITHUB_ACTIONS") == "true"

for tentative in range(1, 6):
    try:
        r = requests.get(
            URL,
            params=params,
            timeout=(15, 60),
            verify=VERIFY_SSL
        )
        r.raise_for_status()
        break
    except requests.exceptions.RequestException as erreur:
        print(f"Tentative {tentative}/5 échouée : {erreur}")
        if tentative == 5:
            raise
        time.sleep(10 * tentative)

data = r.json()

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
df_jour["Source"] = "Open-Meteo - modèles Météo-France AROME/ARPEGE"
df_jour["Date_import"] = datetime.now().replace(microsecond=0)

print(df_jour.to_string(index=False))


df_heure = pd.DataFrame(data["hourly"])

df_heure = df_heure.rename(columns={
    "time": "Date_heure",
    "temperature_2m": "Temperature_C",
    "precipitation": "Precipitations_mm",
    "rain": "Pluie_mm",
    "snowfall": "Neige_cm",
})

df_heure["Date_heure"] = pd.to_datetime(df_heure["Date_heure"])
df_heure.insert(0, "Lieu", "Ormoy")


dossier_script = os.path.dirname(os.path.abspath(__file__))

nom_fichier = (
    "Meteo_Ormoy_"
    + datetime.now().strftime("%Y-%m-%d")
    + ".xlsx"
)

chemin_excel = os.path.join(dossier_script, nom_fichier)


with pd.ExcelWriter(chemin_excel, engine="openpyxl") as writer:
    df_jour.to_excel(
        writer,
        sheet_name="Previsions_journalieres",
        index=False
    )

    df_heure.to_excel(
        writer,
        sheet_name="Previsions_horaires",
        index=False
    )


classeur = load_workbook(chemin_excel)


feuille_jour = classeur["Previsions_journalieres"]

reference_jour = (
    f"A1:"
    f"{feuille_jour.cell(1, feuille_jour.max_column).column_letter}"
    f"{feuille_jour.max_row}"
)

tableau_jour = Table(
    displayName="PrevisionsMeteo",
    ref=reference_jour
)

style_jour = TableStyleInfo(
    name="TableStyleMedium2",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False
)

tableau_jour.tableStyleInfo = style_jour
feuille_jour.add_table(tableau_jour)


feuille_heure = classeur["Previsions_horaires"]

reference_heure = (
    f"A1:"
    f"{feuille_heure.cell(1, feuille_heure.max_column).column_letter}"
    f"{feuille_heure.max_row}"
)

tableau_heure = Table(
    displayName="PrevisionsHoraires",
    ref=reference_heure
)

style_heure = TableStyleInfo(
    name="TableStyleMedium4",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False
)

tableau_heure.tableStyleInfo = style_heure
feuille_heure.add_table(tableau_heure)


for feuille in [feuille_jour, feuille_heure]:
    feuille.freeze_panes = "A2"

    for cellule in feuille[1]:
        cellule.font = Font(
            bold=True,
            color="FFFFFF"
        )

        cellule.fill = PatternFill(
            fill_type="solid",
            fgColor="4472C4"
        )

        cellule.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    for colonne in feuille.columns:
        longueur_max = 0
        lettre_colonne = colonne[0].column_letter

        for cellule in colonne:
            if cellule.value is not None:
                longueur_max = max(
                    longueur_max,
                    len(str(cellule.value))
                )

        feuille.column_dimensions[lettre_colonne].width = min(
            longueur_max + 2,
            45
        )


classeur.save(chemin_excel)

print(f"\nFichier Excel créé : {chemin_excel}")


if os.getenv("GITHUB_ACTIONS") != "true":
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application")

    mail = outlook.CreateItem(0)

    mail.To = DESTINATAIRE
    mail.Subject = SUJET_MAIL

    mail.HTMLBody = f"""
    <html>
        <body>
            <p>Bonjour,</p>

            <p>
                Vous trouverez en pièce jointe les prévisions météo
                pour Ormoy sur les {JOURS} prochains jours.
            </p>

            <p>
                Le fichier contient un tableau Excel nommé
                <strong>PrevisionsMeteo</strong>, destiné à être traité
                automatiquement par Power Automate.
            </p>

            <p>
                Source : Open-Meteo, à partir des modèles
                Météo-France AROME et ARPEGE.
            </p>

            <p>Cordialement,</p>
            <p>Matthieu Robot</p>
        </body>
    </html>
    """

    mail.Attachments.Add(chemin_excel)

    mail.Send()

    print(f"Mail envoyé à : {DESTINATAIRE}")

else:
    import smtplib
    from email.message import EmailMessage

    msg = EmailMessage()
    msg["From"] = os.environ["SMTP_USER"]
    msg["To"] = os.environ["MAIL_DESTINATAIRE"]
    msg["Subject"] = SUJET_MAIL

    msg.set_content(
        f"Bonjour,\n\n"
        f"Vous trouverez en pièce jointe les prévisions météo pour Ormoy "
        f"sur les {JOURS} prochains jours.\n\n"
        f"Source : Open-Meteo, modèles Météo-France AROME et ARPEGE.\n\n"
        f"Matthieu Robot"
    )

    with open(chemin_excel, "rb") as fichier:
        msg.add_attachment(
            fichier.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=nom_fichier
        )

    with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=60) as smtp:
        smtp.login(os.environ["SMTP_USER"], os.environ["SMTP_PASSWORD"])
        smtp.send_message(msg)

    print(f"Mail envoyé à : {os.environ['MAIL_DESTINATAIRE']}")
