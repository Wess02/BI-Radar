# BI Radar

BI Radar analyse les sources des modèles sémantiques de projets Power BI au format PBIP. Il affiche un inventaire dans le navigateur et permet de télécharger les résultats dans un classeur Excel.

## Prérequis

- Windows 10/11
- Python 3.14 (ou une version compatible avec les dépendances de `requirements.txt`)
- Les fichiers `app.py`, `requirements.txt` et `logo_eqd.png` dans le même dossier

## Installation locale

Ouvrez PowerShell dans le dossier du projet, puis exécutez :

```powershell
py -3.14 -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
```

Si PowerShell bloque l'activation de l'environnement virtuel, lancez cette commande dans la fenêtre PowerShell courante, puis réessayez l'activation :

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
```

## Démarrer l'application

Depuis le dossier du projet, avec l'environnement virtuel activé :

```powershell
python -m streamlit run app.py
```

Ouvrez ensuite l'adresse affichée dans le terminal, généralement <http://localhost:8501>. Pour arrêter l'application, faites `Ctrl+C` dans PowerShell.

## Utilisation

1. Préparez une archive ZIP du dossier du projet Power BI (PBIP).
2. Dans BI Radar, chargez un ou plusieurs fichiers `.zip`.
3. Consultez les onglets et appliquez les filtres souhaités.
4. Téléchargez le classeur Excel depuis le bouton de la page.

L'archive doit contenir le modèle sémantique du projet, avec des fichiers `.tmdl` ou `.bim`. Un fichier `.pbix` simplement renommé en `.zip` ne convient pas.

## Accès par d'autres personnes

Le démarrage local rend l'application accessible uniquement depuis votre ordinateur. Pour la partager sur le réseau, l'application doit tourner sur une machine ou un service d'hébergement accessible aux utilisateurs, et le port réseau doit être autorisé. Ne publiez pas l'application sur Internet sans authentification et validation des règles de sécurité de votre organisation, en particulier si les archives PBIP contiennent des informations internes.

Un déploiement sur Google Cloud Run nécessite un projet GCP autorisé, une configuration d'hébergement et une stratégie d'accès pour les utilisateurs. Demandez à l'administrateur GCP/Cloud de l'organisation de valider ces éléments avant publication.
