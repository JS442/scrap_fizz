# Fizz usage report / Rapport d'utilisation Fizz

## Français

Ce script se connecte à votre compte Fizz, récupère les données d'utilisation,
les soldes du portefeuille et les prix des forfaits, puis crée un rapport Excel.
Le projet n'est pas affilié à Fizz. Utilisez-le conformément aux conditions
d'utilisation de Fizz; les changements du site peuvent interrompre l'extraction.

### Prérequis

- Python 3.10 ou plus récent
- Google Chrome installé
- Un compte Fizz

### Installation

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
Copy-Item fizz_infos_private.example.py fizz_infos_private.py
```

Modifiez `fizz_infos_private.py` avec votre adresse courriel, votre mot de passe
Fizz et, si vous le souhaitez, les numéros et noms associés à votre compte.
Ce fichier est ignoré par Git. Ne transmettez et ne publiez jamais ce fichier.

Dans `fizz_infos.py`, définissez `language` à `"fr"` pour les messages et le
classeur Excel en français, ou à `"en"` pour l'anglais. La langue du site Fizz
lui-même est déterminée par les paramètres de votre compte.

### Utilisation

```powershell
py fizz_scrap_excel.py
```

Le navigateur Chrome s'ouvre pour se connecter à Fizz. Un fichier Excel daté
est créé dans le dossier du projet et ouvert automatiquement si le système le
permet.

### Confidentialité et publication

Les identifiants, numéros de téléphone et noms sont des données privées.
`fizz_infos_private.py` et les classeurs Excel sont ignorés par Git; vérifiez
toujours `git status` avant de publier.

## English

This script signs in to your Fizz account, retrieves usage data, wallet
balances, and plan prices, then creates an Excel report.
This project is not affiliated with Fizz. Use it in accordance with Fizz's
terms of service; changes to the website may interrupt data extraction.

### Requirements

- Python 3.10 or newer
- Google Chrome installed
- A Fizz account

### Installation

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
Copy-Item fizz_infos_private.example.py fizz_infos_private.py
```

Edit `fizz_infos_private.py` with your email address, Fizz password, and,
optionally, the phone numbers and names associated with your account. This
file is ignored by Git. Never share or publish it.

In `fizz_infos.py`, set `language` to `"en"` for English messages and an
English-language Excel workbook, or `"fr"` for French. The language of the
Fizz website itself is controlled by your account settings.

### Run

```powershell
py fizz_scrap_excel.py
```

Chrome opens to sign in to Fizz. A dated Excel workbook is created in the
project directory and opened automatically when the operating system allows it.

### Privacy and publishing

Login details, phone numbers, and names are private. `fizz_infos_private.py`
and Excel workbooks are excluded by Git; always review `git status` before
publishing.
