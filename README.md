# Centre de Pilotage — Dashboard temps réel + Assistant IA

## Installation

```bash
pip install -r requirements.txt
```

## Lancer le dashboard

Place `app.py`, `dashboard.html`, `telecom_data.xlsx` et
`Objectifs_2025_Complet.xlsx` dans le **même dossier**, puis :

```bash
python app.py
```

Ouvre `http://localhost:5000`. Le dashboard se met à jour tout seul
(quelques secondes) dès que tu modifies et sauvegardes les fichiers Excel.

## Activer l'assistant IA (chatbot Gemini — gratuit, sans carte bancaire)

Le bouton de chat flottant (en bas à droite) appelle un backend `/api/chat`
qui utilise l'API Google Gemini (modèle `gemini-2.5-flash`). C'est le seul
grand fournisseur qui offre un vrai tier gratuit permanent, **sans carte
bancaire**, avec un quota confortable pour un usage dashboard en réunion
(plusieurs centaines de questions par jour).

1. Va sur https://aistudio.google.com/app/apikey, connecte-toi avec un
   compte Google, clique sur "Create API key" — la clé apparaît
   immédiatement, elle commence par `AIza`.
   *(Exception : si tu es dans l'UE/UK/Suisse, Google peut demander
   d'activer la facturation même pour le tier gratuit — pas un souci pour
   un compte hors de ces zones.)*
2. Avant de lancer le serveur, définis la variable d'environnement, **dans
   le même terminal** que celui où tu lances `python app.py` :

   **macOS / Linux / Git Bash (MINGW64) sur Windows :**
   ```bash
   export GEMINI_API_KEY="AIza...ta-cle..."
   python app.py
   ```

   **Windows (PowerShell) :**
   ```powershell
   $env:GEMINI_API_KEY="AIza...ta-cle..."
   python app.py
   ```

   Ou, plus simple mais moins sûr (ne partage jamais ce fichier ensuite) :
   ouvre `app.py`, cherche la ligne `GEMINI_API_KEY = os.environ.get(...)`
   et colle ta clé directement entre guillemets juste après.

3. Relance `python app.py`. Le terminal doit afficher
   `Assistant IA : actif (modèle gemini-2.5-flash)` — si tu vois encore
   `INDISPONIBLE`, la variable n'a pas été transmise (vérifie que tu es
   bien dans le même terminal, sans avoir ouvert un nouvel onglet entre les
   deux commandes).

Sans clé configurée, tout le reste du dashboard (KPI, graphiques,
temps réel) continue de fonctionner normalement — seule la bulle de chat
indique "Indisponible".

## Comment répond l'assistant

À chaque question posée dans le chat, le serveur reconstruit un résumé
texte des données **actuellement en cache** (scores par pilier, chaque
indicateur avec objectif/réalisation/taux/statut, trajectoire mensuelle) et
l'envoie au modèle comme contexte. L'assistant répond donc toujours à
partir des derniers chiffres lus dans l'Excel — pas de données inventées.

## Diagnostic

- `http://localhost:5000/api/health` : chemins des fichiers Excel détectés,
  dernière erreur éventuelle, statut du chatbot.
- `http://localhost:5000/api/chat/status` : SDK installé ? clé configurée ?
- `http://localhost:5000/api/reload` : force une relecture immédiate des
  fichiers Excel.
