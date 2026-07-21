# -*- coding: utf-8 -*-
"""
CENTRE DE PILOTAGE — Backend Flask (temps réel + assistant IA)
================================================================
Lit en direct :
  - telecom_data.xlsx           (feuille "Calcul score")  -> indicateurs réels / scores
  - Objectifs_2025_Complet.xlsx (feuille "Objectifs 2025") -> trajectoire mensuelle

Le fichier est relu AUTOMATIQUEMENT dès qu'il est modifié sur le disque
(surveillance de la date de modification en tâche de fond, toutes les 3s).

Expose en plus /api/chat : un assistant conversationnel (Gemini, via l'API
Google — gratuite, sans carte bancaire) qui répond aux questions sur les
indicateurs affichés, en se basant sur les données EN DIRECT (le contexte
envoyé au modèle est reconstruit à chaque question à partir du cache le
plus récent).

Configuration de la clé API (une des deux méthodes) :
  1) variable d'environnement :  export GEMINI_API_KEY="...."
  2) ou colle ta clé directement dans GEMINI_API_KEY ci-dessous (déconseillé
     si tu partages ce fichier / le mets sur un dépôt public).
  Clé gratuite sur : https://aistudio.google.com/app/apikey

Lancement :
    pip install -r requirements.txt
    python app.py
Puis ouvrir http://localhost:5000
"""
from flask import Flask, jsonify, request, send_from_directory
from flask_cors import CORS
import pandas as pd
import unicodedata
import os
import time
import threading
import traceback

app = Flask(__name__, static_folder='.')
CORS(app)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))


# --- Localisation robuste des fichiers sources -----------------------------
def _find_file(*candidates):
    for name in candidates:
        p = os.path.join(BASE_DIR, name)
        if os.path.exists(p):
            return p
    return os.path.join(BASE_DIR, candidates[0])


SCORE_FILE = _find_file('telecom_data.xlsx', 'telecom data.xlsx')
OBJ_FILE = _find_file('Objectifs_2025_Complet.xlsx', 'Objectifs 2025 Complet.xlsx')

WATCH_INTERVAL = 3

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


def parse_calcul_score():
    """
    Parse la feuille 'Calcul score' de telecom_data.xlsx.

    Colonnes réelles (sans en-tête, index 0-based) :
      0 = Pilier, 1 = Sous-catégorie, 2 = Indicateur, 3 = (vide),
      4 = Poids, 5 = Objectif 2025, 6 = Réalisation 2025,
      7 = Taux de réalisation, 8 = score, 9 = note

    Certains indicateurs apparaissent deux fois (corrections en cours d'année) :
      - note contenant "annuler" -> ligne ignorée
      - sinon, entre deux lignes identiques (même pilier + même nom), on garde
        la DERNIÈRE (valeur corrigée/à jour).
    """
    df = pd.read_excel(SCORE_FILE, sheet_name='Calcul score', header=None)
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
        if pd.notna(c0) and all(empties) and pd.notna(c8):
            global_score = float(c8) * 100
            continue

        if pd.notna(c0) and str(c0).strip():
            current_pilier_raw = str(c0).strip()

        pilier_key = PILIER_ALIASES.get(norm_key(current_pilier_raw), None)
        if not pilier_key:
            continue

        # On mémorise le texte EXACT du pilier tel qu'écrit dans Excel
        # (première occurrence rencontrée), pour l'afficher tel quel côté
        # dashboard, sans dépendre d'un libellé codé en dur.
        if pilier_key not in cat_label_raw and current_pilier_raw:
            cat_label_raw[pilier_key] = current_pilier_raw

        name_src = c2 if pd.notna(c2) and str(c2).strip() else (c1 if pd.notna(c1) and str(c1).strip() else None)
        if not name_src:
            continue

        poids = float(c4) if pd.notna(c4) else 0
        if poids <= 0:
            continue

        note = str(c9).strip() if pd.notna(c9) else None
        if note and 'annuler' in norm_key(note):
            continue

        name = clean_name(name_src)
        objectif = float(c5) if pd.notna(c5) else None
        realisation = float(c6) if pd.notna(c6) else None
        taux_frac = float(c7) if pd.notna(c7) else 0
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
            # Libellé dynamique : texte exact lu dans la colonne "Pilier" du
            # fichier Excel. Si l'utilisateur renomme "MOBILE" en "MOBILEE"
            # (ou tout autre libellé) dans Excel, le dashboard reprend
            # automatiquement ce nouveau texte, sans modification de code.
            'label': cat_label_raw.get(cat, CAT_LABEL.get(cat, cat)),
            'indicators': ordered_indicators,
        }

    if global_score is None:
        all_scores = [c['score'] for c in result.values()]
        global_score = sum(all_scores) / len(all_scores) if all_scores else 0

    return result, round(global_score, 1)


def parse_objectifs_trend():
    if not os.path.exists(OBJ_FILE):
        return None
    df = pd.read_excel(OBJ_FILE, sheet_name='Objectifs 2025', header=2)
    df.columns = [str(c).strip() for c in df.columns]
    if 'Pilier' not in df.columns:
        return None
    df['Pilier'] = df['Pilier'].ffill()
    df = df.dropna(subset=['Indicateur'])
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
    return {'labels': labels_fr, 'series': series}


def build_payload():
    if not os.path.exists(SCORE_FILE):
        raise FileNotFoundError(
            f"Fichier introuvable : {SCORE_FILE}. "
            f"Placez 'telecom_data.xlsx' dans le même dossier que app.py."
        )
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
        'source': 'excel',
        'indicators_count': indicators_count,
        'anomalies_count': anomalies_count,
        'timestamp': time.strftime('%d/%m/%Y %H:%M:%S'),
    }


# ---------------------------------------------------------------------------
# Cache + surveillance "temps réel" des fichiers Excel
# ---------------------------------------------------------------------------
DATA_CACHE = {}
_lock = threading.Lock()
_last_mtimes = {}


def _current_mtimes():
    m = {}
    for f in (SCORE_FILE, OBJ_FILE):
        try:
            m[f] = os.path.getmtime(f)
        except OSError:
            m[f] = None
    return m


def load_data():
    global DATA_CACHE, _last_mtimes
    try:
        payload = build_payload()
        with _lock:
            DATA_CACHE = payload
            _last_mtimes = _current_mtimes()
        print(f"[OK] Données rechargées : {payload['indicators_count']} indicateurs, "
              f"score global {payload['global_score']}% ({payload['timestamp']})")
    except Exception as e:
        traceback.print_exc()
        with _lock:
            DATA_CACHE = {
                'categories': {}, 'global_score': 0, 'trend': None, 'source': 'error',
                'indicators_count': 0, 'anomalies_count': 0,
                'timestamp': time.strftime('%d/%m/%Y %H:%M:%S'), 'error': str(e),
            }
            # NB: on ne met PAS à jour _last_mtimes ici -> si l'échec est dû à
            # un verrou temporaire du fichier (Excel en cours de sauvegarde),
            # le watcher réessaiera au prochain tick (3s) au lieu d'attendre
            # un nouveau changement du fichier.


def watcher_loop():
    while True:
        try:
            current = _current_mtimes()
            if current != _last_mtimes:
                print("[WATCH] Changement détecté sur le fichier Excel -> rechargement…")
                load_data()
        except Exception:
            traceback.print_exc()
        time.sleep(WATCH_INTERVAL)


load_data()
threading.Thread(target=watcher_loop, daemon=True).start()


# ---------------------------------------------------------------------------
# Assistant IA (API Google Gemini — gratuite, sans carte bancaire)
# ---------------------------------------------------------------------------
# Clé API : variable d'environnement de préférence. Tu peux aussi la coller
# directement ici entre guillemets si tu préfères (déconseillé si ce fichier
# est partagé ou versionné) :
GEMINI_API_KEY = os.environ.get('GEMINI_API_KEY', '').strip()
CHAT_MODEL = 'gemini-2.5-flash'

_gemini_client = None
_gemini_import_error = None
try:
    from google import genai
    from google.genai import types as genai_types
    if GEMINI_API_KEY:
        _gemini_client = genai.Client(api_key=GEMINI_API_KEY)
except Exception as e:  # SDK non installé
    _gemini_import_error = str(e)


def build_data_context():
    """Résume les données actuellement en cache (les plus fraîches) en texte
    lisible, injecté dans le prompt système de Claude à chaque question."""
    with _lock:
        data = dict(DATA_CACHE)
    if not data or not data.get('categories'):
        return "Aucune donnée disponible pour le moment (le fichier Excel n'a pas pu être lu)."

    lines = [
        f"Date/heure de la dernière lecture du fichier Excel : {data.get('timestamp')}",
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
- Base-toi UNIQUEMENT sur les données ci-dessous (état actuel, lu en direct depuis le fichier Excel). Ne les invente jamais.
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
                                  "https://aistudio.google.com/app/apikey), ou éditez "
                                  "app.py, puis relancez le serveur."}), 500

    body = request.get_json(silent=True) or {}
    message = (body.get('message') or '').strip()
    history = body.get('history') or []
    if not message:
        return jsonify({'error': 'Message vide.'}), 400

    system_prompt = CHAT_SYSTEM_PROMPT.format(context=build_data_context())

    # Gemini utilise les rôles 'user' / 'model' (pas 'assistant')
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
        'score_file': SCORE_FILE, 'score_file_exists': os.path.exists(SCORE_FILE),
        'obj_file': OBJ_FILE, 'obj_file_exists': os.path.exists(OBJ_FILE),
        'last_error': DATA_CACHE.get('error'),
        'chat_sdk_installed': _gemini_import_error is None,
        'chat_api_key_configured': bool(GEMINI_API_KEY),
    })


@app.route('/')
def index():
    return send_from_directory(BASE_DIR, 'dashboard.html')


if __name__ == '__main__':
    print('\n' + '=' * 62)
    print('  CENTRE DE PILOTAGE — serveur temps réel')
    print('=' * 62)
    print(f"  Fichier scores     : {SCORE_FILE}  (existe: {os.path.exists(SCORE_FILE)})")
    print(f"  Fichier objectifs  : {OBJ_FILE}  (existe: {os.path.exists(OBJ_FILE)})")
    print(f"  Surveillance       : toutes les {WATCH_INTERVAL}s (auto-reload au moindre changement)")
    print(f"  Score global       : {DATA_CACHE.get('global_score', 0)}%")
    print(f"  Indicateurs        : {DATA_CACHE.get('indicators_count', 0)}")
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
