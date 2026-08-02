# -*- coding: utf-8 -*-
"""
CENTRE DE PILOTAGE — Backend Flask (temps réel + assistant IA)
================================================================
VERSION GOOGLE SHEETS (déploiement Render)
--------------------------------------------------------------
Les données sont lues depuis deux Google Sheets (comptes de service,
accès en lecture seule, feuilles privées), au lieu de fichiers .xlsx
locaux (impossible à mettre à jour "en direct" sur Render, car le disque
n'est réécrit que lors d'un déploiement Git).

Le thread de fond re-télécharge les données depuis Google Sheets toutes
les WATCH_INTERVAL secondes et ne remplace le cache que si les données ont
réellement changé (comparaison par hash), pour éviter de spammer les logs.

IMPORTANT : Google Sheets renvoie le TEXTE AFFICHÉ dans chaque cellule
(via get_all_values), pas la valeur numérique brute. Une cellule formatée
en pourcentage arrive donc sous la forme "100%" (texte), pas 1.0 (nombre).
La fonction _parse_numeric_cell() ci-dessous gère cette conversion.

------------------------------------------------------------------
CONFIGURATION REQUISE (variables d'environnement, sur Render : Environment)
------------------------------------------------------------------
  GOOGLE_CREDENTIALS   -> contenu COMPLET du fichier JSON du compte de
                           service (copier-coller tout le JSON tel quel)
  SCORE_SHEET_ID        -> l'ID du Google Sheet contenant l'onglet
                           "Calcul score" (dans l'URL du sheet :
                           https://docs.google.com/spreadsheets/d/CET_ID/edit)
  OBJ_SHEET_ID           -> l'ID du Google Sheet contenant l'onglet
                           "Objectifs 2025"
                           (peut être le MÊME ID que SCORE_SHEET_ID si tu
                           mets les deux onglets dans le même classeur)
  GEMINI_API_KEY         -> clé API Gemini pour l'assistant IA (optionnel)

N'oublie pas de partager chaque Google Sheet (bouton "Partager") avec
l'adresse email du compte de service (champ "client_email" dans le JSON),
avec le rôle "Lecteur". Les sheets restent privés pour tout le monde
d'autre.

------------------------------------------------------------------
requirements.txt : doit contenir
------------------------------------------------------------------
  flask
  flask-cors
  pandas
  gspread
  google-auth
  google-genai   (optionnel, pour l'assistant IA)

Lancement (identique) :
    pip install -r requirements.txt
    python server.py
Puis ouvrir http://localhost:5000
"""
from flask import Flask, jsonify, request, send_from_directory
from flask_cors import CORS
import pandas as pd
import unicodedata
import os
import json
import time
import hashlib
import threading
import traceback

app = Flask(__name__, static_folder='.')
CORS(app)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

WATCH_INTERVAL = 20  # secondes entre deux re-lectures des Google Sheets
# (Google Sheets API a un quota — évite de descendre sous ~10s en usage
# continu. 15-30s est largement suffisant pour un affichage TV.)

MONTH_COLS = ['janv-25', 'févr-25', 'mars-25', 'avr-25', 'mai-25', 'juin-25',
              'juil-25', 'août-25', 'sept-25', 'oct-25', 'nov-25', 'déc-25']

PILIER_ALIASES = {
    'commercial': 'COMMERCIAL',
    'technique': 'TECHNIQUE',
    'strategique': 'STRATEGIQUE',
    'financier': 'FINANCIER',
}

CAT_LABEL = {
    'COMMERCIAL': 'Commercial', 'TECHNIQUE': 'Technique',
    'STRATEGIQUE': 'Stratégique', 'FINANCIER': 'Financier',
}

NAME_FIXES = {
    'pos': 'POS',
    'pv signéss': 'PV Signés',
    'pvs signés': 'PV Signés',
    'encaissement': 'Encaissement',
    'jugement': 'Jugement',
    'ebitda*': 'EBITDA',
}


def norm_key(s):
    if s is None:
        return ''
    s = str(s).strip()
    s = unicodedata.normalize('NFKD', s).encode('ascii', 'ignore').decode('ascii')
    return s.strip().lower()


def clean_name(name):
    name = str(name).strip()
    name = ' '.join(name.split())
    return NAME_FIXES.get(name.lower(), name)


def status_for(taux_pct):
    """3 paliers de couleur :
       - >= 100%           -> excellent (vert)
       - > 80% et < 100%   -> warning   (orange)
       - <= 80%            -> critical  (rouge)
    """
    if taux_pct >= 100:
        return 'excellent'
    if taux_pct > 80:
        return 'warning'
    return 'critical'


# ---------------------------------------------------------------------------
# Connexion Google Sheets (compte de service, lecture seule)
# ---------------------------------------------------------------------------
import gspread
from google.oauth2.service_account import Credentials

SCORE_SHEET_ID = os.environ.get('SCORE_SHEET_ID', '').strip()
OBJ_SHEET_ID = os.environ.get('OBJ_SHEET_ID', '').strip()

_creds = None
_gsheets_error = None
try:
    creds_json = os.environ.get('GOOGLE_CREDENTIALS', '').strip()
    if not creds_json:
        raise RuntimeError("Variable d'environnement GOOGLE_CREDENTIALS absente.")
    creds_dict = json.loads(creds_json)
    scopes = ["https://www.googleapis.com/auth/spreadsheets.readonly"]
    _creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
except Exception as e:
    _gsheets_error = str(e)
    traceback.print_exc()


def _get_gspread_client():
    """Crée un NOUVEAU client gspread à chaque appel, au lieu de réutiliser
    un client/connexion unique créé au démarrage.

    Pourquoi : sur le plan gratuit de Render, le serveur se met en veille
    après une période d'inactivité. À son réveil, une connexion HTTPS
    gardée en mémoire depuis avant la mise en veille peut être "périmée"
    côté réseau, ce qui provoque des erreurs SSL du type
    "decryption failed or bad record mac" lors du premier appel à l'API
    Google Sheets. Recréer le client (donc une connexion neuve) à chaque
    cycle de lecture (toutes les WATCH_INTERVAL secondes) évite ce piège,
    au prix d'un tout petit coût supplémentaire négligeable.
    """
    if _creds is None:
        raise RuntimeError(f"Credentials Google non initialisés : {_gsheets_error}")
    return gspread.authorize(_creds)


def _parse_numeric_cell(val):
    """Convertit une cellule Google Sheets (texte tel qu'affiché) en nombre.

    Google Sheets, via get_all_values(), renvoie toujours du TEXTE — jamais
    le nombre brut. Une cellule formatée en pourcentage arrive donc comme
    "100%" (et pas 1.0). Cette fonction gère :
      - les pourcentages :      "100%"   -> 1.0   (divisé par 100, comme
                                                     le ferait Excel en interne)
      - les espaces insécables/normaux utilisés comme séparateur de
        milliers : "1 234"      -> 1234.0
      - les virgules décimales à la française : "12,5" -> 12.5
      - les chaînes vides ou non convertibles -> None
    """
    if val is None:
        return None
    s = str(val).strip()
    if s == '':
        return None
    is_percent = s.endswith('%')
    if is_percent:
        s = s[:-1].strip()
    s = s.replace('\xa0', '').replace(' ', '').replace(',', '.')
    try:
        f = float(s)
    except ValueError:
        return None
    return f / 100 if is_percent else f


def _values_to_df(values):
    """Convertit une liste de listes (gspread get_all_values) en DataFrame
    de TEXTE BRUT (juste les chaînes vides -> NaN). Volontairement, cette
    fonction NE tente PAS de deviner quelles colonnes sont numériques
    (une ancienne version le faisait par colonne entière, mais c'était peu
    fiable dès qu'une colonne mélangeait texte/vide/nombres : elle
    désactivait la conversion pour TOUTE la colonne, laissant des valeurs
    comme "9,5" en texte brut, ce qui faisait planter float() plus loin).

    La conversion numérique se fait maintenant explicitement, cellule par
    cellule, à l'endroit où le code sait précisément ce que représente
    chaque colonne (voir parse_calcul_score / parse_objectifs_trend, qui
    appellent _parse_numeric_cell() directement sur les champs concernés).
    """
    df = pd.DataFrame(values)
    df = df.replace('', pd.NA)
    return df


def _open_worksheet(sheet_id, worksheet_title):
    gc = _get_gspread_client()
    sh = gc.open_by_key(sheet_id)
    return sh.worksheet(worksheet_title)


def parse_calcul_score():
    """
    Parse l'onglet Google Sheets 'Calcul score'.

    Colonnes attendues (sans en-tête, index 0-based) :
      0 = Pilier, 1 = Sous-catégorie, 2 = Indicateur, 3 = (vide),
      4 = Poids, 5 = Objectif 2025, 6 = Réalisation 2025,
      7 = Taux de réalisation, 8 = score, 9 = note

    Certains indicateurs apparaissent deux fois (corrections en cours d'année) :
      - note contenant "annuler" -> ligne ignorée
      - sinon, entre deux lignes identiques (même pilier + même nom), on garde
        la DERNIÈRE (valeur corrigée/à jour).
    """
    ws = _open_worksheet(SCORE_SHEET_ID, 'Calcul score')
    values = ws.get_all_values()
    df = _values_to_df(values)
    rows = df.values.tolist()

    categories_raw = {}
    order_hint = {}
    cat_label_raw = {}
    current_pilier_raw = None
    global_score = None

    for r in rows[1:]:
        r = (list(r) + [None] * 10)[:10]
        c0, c1, c2, c3, c4, c5, c6, c7, c8, c9 = r

        empties = [pd.isna(x) for x in (c1, c2, c3, c4, c5, c6, c7)]
        c8_num = _parse_numeric_cell(c8) if pd.notna(c8) else None
        if pd.notna(c0) and all(empties) and c8_num is not None:
            global_score = c8_num * 100
            continue

        if pd.notna(c0) and str(c0).strip():
            current_pilier_raw = str(c0).strip()

        pilier_key = PILIER_ALIASES.get(norm_key(current_pilier_raw), None)
        if not pilier_key:
            continue

        if pilier_key not in cat_label_raw and current_pilier_raw:
            cat_label_raw[pilier_key] = current_pilier_raw

        name_src = c2 if pd.notna(c2) and str(c2).strip() else (c1 if pd.notna(c1) and str(c1).strip() else None)
        if not name_src:
            continue

        poids_raw = _parse_numeric_cell(c4) if pd.notna(c4) else None
        poids = poids_raw if poids_raw is not None else 0

        note = str(c9).strip() if pd.notna(c9) else None
        if note and 'annuler' in norm_key(note):
            continue

        objectif = _parse_numeric_cell(c5) if pd.notna(c5) else None
        realisation = _parse_numeric_cell(c6) if pd.notna(c6) else None
        taux_frac_raw = _parse_numeric_cell(c7) if pd.notna(c7) else None

        # On affiche un indicateur dès qu'il a un NOM et AU MOINS une vraie
        # donnée chiffrée (objectif, réalisation ou taux), même si son
        # poids est à 0 dans Excel/Google Sheets. Un poids à 0 signifie
        # juste que l'indicateur ne compte pas dans le score pondéré du
        # pilier (contribution nulle, mathématiquement neutre) — il reste
        # légitime de l'afficher pour information (ex: "pos", "Jugement").
        # En revanche, une ligne totalement vide (aucune des 3 valeurs
        # renseignée) est ignorée : c'est probablement une ligne de
        # catégorie/sous-titre sans indicateur réel.
        has_real_data = (objectif is not None) or (realisation is not None) or (taux_frac_raw is not None)
        if not has_real_data:
            continue

        name = clean_name(name_src)
        taux_frac = taux_frac_raw if taux_frac_raw is not None else 0
        taux_pct = taux_frac * 100
        score_contrib = poids * taux_frac

        anomaly = bool(objectif and objectif > 10 and taux_pct < 50)

        indicator = {
            'name': name,
            'poids': round(poids * 100, 1),
            'objectif': objectif,
            'realisation': realisation,
            'value': round(taux_pct, 2),
            'score_contrib': score_contrib,
            'status': status_for(taux_pct),
            'note': note,
            'anomaly': anomaly,
        }

        cat_dict = categories_raw.setdefault(pilier_key, {})
        key = norm_key(name)
        if key not in cat_dict:
            order_hint.setdefault(pilier_key, []).append(key)
        cat_dict[key] = indicator

    result = {}
    for cat, cat_dict in categories_raw.items():
        ordered_indicators = [cat_dict[k] for k in order_hint.get(cat, cat_dict.keys())]
        poids_sum = sum(i['poids'] for i in ordered_indicators) / 100.0
        score_sum = sum(i['score_contrib'] for i in ordered_indicators)
        cat_score = (score_sum / poids_sum * 100) if poids_sum > 0 else 0
        result[cat] = {
            'score': round(cat_score, 1),
            # Libellé dynamique : texte exact lu dans la colonne "Pilier".
            # Si l'utilisateur renomme "MOBILE" en "MOBILEE" (ou tout autre
            # libellé) dans Google Sheets, le dashboard reprend
            # automatiquement ce nouveau texte, sans modification de code.
            'label': cat_label_raw.get(cat, CAT_LABEL.get(cat, cat)),
            'indicators': ordered_indicators,
        }

    if global_score is None:
        all_scores = [c['score'] for c in result.values()]
        global_score = sum(all_scores) / len(all_scores) if all_scores else 0

    return result, round(global_score, 1)


def parse_objectifs_trend():
    """Parse l'onglet Google Sheets 'Objectifs 2025' (header=2 -> on saute
    les 2 premières lignes et on prend la 3e comme en-tête, comme le faisait
    pd.read_excel(..., header=2) sur le fichier Excel d'origine)."""
    if not OBJ_SHEET_ID:
        return None
    try:
        ws = _open_worksheet(OBJ_SHEET_ID, 'Objectifs 2025')
    except Exception:
        traceback.print_exc()
        return None

    values = ws.get_all_values()
    if len(values) < 4:
        return None
    header = [str(c).strip() for c in values[2]]
    data_rows = values[3:]
    df = pd.DataFrame(data_rows, columns=header)
    df = df.replace('', pd.NA)

    if 'Pilier' not in df.columns:
        return None
    df['Pilier'] = df['Pilier'].ffill()
    df = df.dropna(subset=['Indicateur'])

    # Conversion numérique des colonnes utilisées dans le calcul (gère
    # aussi les pourcentages texte, ex: colonnes mensuelles en "xx%")
    for col in ['Poids', 'Objectif 2025'] + [m for m in MONTH_COLS if m in df.columns]:
        df[col] = df[col].apply(lambda v: _parse_numeric_cell(v) if pd.notna(v) else None)

    labels_fr = ['Jan', 'Fév', 'Mar', 'Avr', 'Mai', 'Jun', 'Jul', 'Aoû', 'Sep', 'Oct', 'Nov', 'Déc']
    series = {}
    for pilier_raw, group in df.groupby('Pilier'):
        pilier_key = PILIER_ALIASES.get(norm_key(pilier_raw))
        if not pilier_key:
            continue
        monthly_pct = []
        for m in MONTH_COLS:
            if m not in group.columns:
                monthly_pct.append(None)
                continue
            weights = group['Poids'].astype(float)
            objectifs = group['Objectif 2025'].astype(float).replace(0, pd.NA)
            month_vals = group[m].astype(float)
            pct = (month_vals / objectifs * 100).clip(lower=0, upper=150)
            weighted = (pct * weights).sum() / weights.sum() if weights.sum() else pct.mean()
            monthly_pct.append(round(float(weighted), 1) if pd.notna(weighted) else None)
        series[pilier_key] = monthly_pct

    # Score global mensuel : moyenne des piliers disponibles ce mois-là
    # (on ignore les mois où un pilier n'a pas de valeur, plutôt que de
    # compter 0, pour ne pas fausser artificiellement la courbe).
    global_series = []
    for i in range(12):
        vals = [series[c][i] for c in series if series[c][i] is not None]
        global_series.append(round(sum(vals) / len(vals), 1) if vals else None)

    return {'labels': labels_fr, 'series': series, 'global_series': global_series}


def build_payload():
    if _creds is None:
        raise RuntimeError(f"Connexion Google Sheets impossible : {_gsheets_error}")
    if not SCORE_SHEET_ID:
        raise RuntimeError("Variable d'environnement SCORE_SHEET_ID absente.")

    categories, global_score = parse_calcul_score()
    try:
        trend = parse_objectifs_trend()
    except Exception:
        traceback.print_exc()
        trend = None
    indicators_count = sum(len(c['indicators']) for c in categories.values())
    anomalies_count = sum(1 for c in categories.values() for i in c['indicators'] if i['anomaly'])
    return {
        'categories': categories,
        'global_score': global_score,
        'trend': trend,
        'source': 'google_sheets',
        'indicators_count': indicators_count,
        'anomalies_count': anomalies_count,
        'timestamp': time.strftime('%d/%m/%Y %H:%M:%S'),
    }


# ---------------------------------------------------------------------------
# Cache + rafraîchissement périodique depuis Google Sheets
# ---------------------------------------------------------------------------
DATA_CACHE = {}
_lock = threading.Lock()
_last_hash = None


def _hash_payload(payload):
    """Hash simple pour détecter si les données ont réellement changé
    (évite de recalculer/spammer les logs à chaque tick si rien n'a bougé)."""
    try:
        raw = json.dumps(payload.get('categories', {}), sort_keys=True, default=str)
    except Exception:
        raw = str(payload)
    return hashlib.md5(raw.encode('utf-8')).hexdigest()


def load_data(force_log=True):
    global DATA_CACHE, _last_hash
    try:
        payload = build_payload()
        new_hash = _hash_payload(payload)
        changed = new_hash != _last_hash
        with _lock:
            DATA_CACHE = payload
            _last_hash = new_hash
        if changed or force_log:
            print(f"[OK] Données rechargées depuis Google Sheets : "
                  f"{payload['indicators_count']} indicateurs, "
                  f"score global {payload['global_score']}% ({payload['timestamp']})"
                  f"{' [CHANGEMENT DETECTE]' if changed else ''}")
    except Exception as e:
        traceback.print_exc()
        with _lock:
            DATA_CACHE = {
                'categories': {}, 'global_score': 0, 'trend': None, 'source': 'error',
                'indicators_count': 0, 'anomalies_count': 0,
                'timestamp': time.strftime('%d/%m/%Y %H:%M:%S'), 'error': str(e),
            }


def watcher_loop():
    while True:
        time.sleep(WATCH_INTERVAL)
        try:
            load_data(force_log=False)
        except Exception:
            traceback.print_exc()


load_data()
threading.Thread(target=watcher_loop, daemon=True).start()


# ---------------------------------------------------------------------------
# Assistant IA (API Google Gemini — gratuite, sans carte bancaire)
# ---------------------------------------------------------------------------
GEMINI_API_KEY = os.environ.get('GEMINI_API_KEY', '').strip()
CHAT_MODEL = 'gemini-2.5-flash'

_gemini_client = None
_gemini_import_error = None
try:
    from google import genai
    from google.genai import types as genai_types
    if GEMINI_API_KEY:
        _gemini_client = genai.Client(api_key=GEMINI_API_KEY)
except Exception as e:
    _gemini_import_error = str(e)


def build_data_context():
    with _lock:
        data = dict(DATA_CACHE)
    if not data or not data.get('categories'):
        return "Aucune donnée disponible pour le moment (Google Sheets n'a pas pu être lu)."

    lines = [
        f"Date/heure de la dernière lecture des Google Sheets : {data.get('timestamp')}",
        f"Score global pondéré 2025 : {data.get('global_score')}%",
        f"Nombre total d'indicateurs suivis : {data.get('indicators_count')}",
        f"Indicateurs à vérifier (anomalie potentielle) : {data.get('anomalies_count')}",
        "",
        "Détail par pilier :",
    ]
    for cat, catdata in data['categories'].items():
        cat_label = catdata.get('label') or CAT_LABEL.get(cat, cat)
        lines.append(f"\n• {cat_label} — score du pilier : {catdata['score']}%")
        for ind in catdata['indicators']:
            note = f" (note source : {ind['note']})" if ind.get('note') else ""
            anom = " [A VERIFIER]" if ind.get('anomaly') else ""
            lines.append(
                f"   - {ind['name']} : objectif={ind['objectif']}, "
                f"réalisation={ind['realisation']}, taux={ind['value']}%, "
                f"poids={ind['poids']}%, statut={ind['status']}{note}{anom}"
            )

    trend = data.get('trend')
    if trend and trend.get('series'):
        lines.append("\nTrajectoire mensuelle cumulée (% de l'objectif annuel atteint, par mois) :")
        for cat, vals in trend['series'].items():
            cat_label = (data['categories'].get(cat) or {}).get('label') or CAT_LABEL.get(cat, cat)
            serie = ', '.join(f"{m}:{v}%" for m, v in zip(trend['labels'], vals) if v is not None)
            lines.append(f"   - {cat_label} : {serie}")

    return "\n".join(lines)


CHAT_SYSTEM_PROMPT = """Tu es l'assistant intégré au "Centre de Pilotage", un dashboard d'indicateurs de performance (KPI) télécom pour l'année 2025, affiché sur un écran de salle de réunion.

Ton rôle : aider les personnes en réunion à comprendre les chiffres affichés, en répondant en français, de façon concise, professionnelle et directement exploitable à l'oral.

Règles :
- Base-toi UNIQUEMENT sur les données ci-dessous (état actuel, lu en direct depuis Google Sheets). Ne les invente jamais.
- Si une donnée demandée n'est pas dans le contexte, dis-le clairement plutôt que de deviner.
- Sois bref par défaut (quelques phrases ou une petite liste) sauf si on te demande une analyse détaillée.
- Tu peux commenter les tendances, comparer les piliers entre eux, expliquer pourquoi un score est bas, ou suggérer sur quel indicateur se concentrer.
- N'utilise pas de formules de politesse creuses ; va droit au but, comme un analyste qui présente en réunion.

DONNÉES ACTUELLES DU DASHBOARD :
{context}
"""


@app.route('/api/chat', methods=['POST'])
def chat():
    if _gemini_import_error:
        return jsonify({'error': "Le SDK Google Gemini n'est pas installé côté serveur. "
                                  "Lancez : pip install google-genai"}), 500
    if not GEMINI_API_KEY or _gemini_client is None:
        return jsonify({'error': "Clé API Gemini manquante. Définissez la variable "
                                  "d'environnement GEMINI_API_KEY (clé gratuite sur "
                                  "https://aistudio.google.com/app/apikey)."}), 500

    body = request.get_json(silent=True) or {}
    message = (body.get('message') or '').strip()
    history = body.get('history') or []
    if not message:
        return jsonify({'error': 'Message vide.'}), 400

    system_prompt = CHAT_SYSTEM_PROMPT.format(context=build_data_context())

    contents = []
    for h in history[-12:]:
        role = h.get('role')
        content = h.get('content')
        if role in ('user', 'assistant') and isinstance(content, str) and content.strip():
            gemini_role = 'model' if role == 'assistant' else 'user'
            contents.append({'role': gemini_role, 'parts': [{'text': content}]})
    contents.append({'role': 'user', 'parts': [{'text': message}]})

    try:
        resp = _gemini_client.models.generate_content(
            model=CHAT_MODEL,
            contents=contents,
            config=genai_types.GenerateContentConfig(
                system_instruction=system_prompt,
                max_output_tokens=800,
            ),
        )
        text = resp.text or ''
        return jsonify({'reply': text})
    except Exception as e:
        traceback.print_exc()
        return jsonify({'error': f"Erreur lors de l'appel à l'API Gemini : {e}"}), 500


@app.route('/api/chat/status')
def chat_status():
    return jsonify({
        'sdk_installed': _gemini_import_error is None,
        'api_key_configured': bool(GEMINI_API_KEY),
        'model': CHAT_MODEL,
    })


# ---------------------------------------------------------------------------
# Endpoints données
# ---------------------------------------------------------------------------
@app.route('/api/data')
def get_data():
    with _lock:
        return jsonify(DATA_CACHE)


@app.route('/api/reload')
def reload_data():
    load_data()
    with _lock:
        return jsonify(DATA_CACHE)


@app.route('/api/health')
def health():
    return jsonify({
        'gsheets_connected': _creds is not None,
        'gsheets_error': _gsheets_error,
        'score_sheet_id_set': bool(SCORE_SHEET_ID),
        'obj_sheet_id_set': bool(OBJ_SHEET_ID),
        'last_error': DATA_CACHE.get('error'),
        'chat_sdk_installed': _gemini_import_error is None,
        'chat_api_key_configured': bool(GEMINI_API_KEY),
    })


@app.route('/')
def index():
    return send_from_directory(BASE_DIR, 'dashboard.html')


if __name__ == '__main__':
    print('\n' + '=' * 62)
    print('  CENTRE DE PILOTAGE — serveur temps réel (Google Sheets)')
    print('=' * 62)
    print(f"  Connexion Google Sheets : {'OK' if _creds else 'ERREUR -> ' + str(_gsheets_error)}")
    print(f"  SCORE_SHEET_ID défini   : {bool(SCORE_SHEET_ID)}")
    print(f"  OBJ_SHEET_ID défini     : {bool(OBJ_SHEET_ID)}")
    print(f"  Rafraîchissement        : toutes les {WATCH_INTERVAL}s")
    print(f"  Score global            : {DATA_CACHE.get('global_score', 0)}%")
    print(f"  Indicateurs             : {DATA_CACHE.get('indicators_count', 0)}")
    if DATA_CACHE.get('error'):
        print(f"  !! ERREUR AU DEMARRAGE : {DATA_CACHE['error']}")
    print('-' * 62)
    if _gemini_import_error:
        print("  Assistant IA       : INDISPONIBLE (pip install google-genai)")
    elif not GEMINI_API_KEY:
        print("  Assistant IA       : INDISPONIBLE (variable GEMINI_API_KEY absente)")
    else:
        print(f"  Assistant IA       : actif (modèle {CHAT_MODEL})")
    print('=' * 62)
    print('  http://localhost:5000')
    print('  Rechargement manuel : http://localhost:5000/api/reload')
    print('  Diagnostic          : http://localhost:5000/api/health')
    print('=' * 62 + '\n')
    app.run(host='0.0.0.0', port=5000, debug=False, use_reloader=False)
