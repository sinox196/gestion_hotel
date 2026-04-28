import os
import sys
import glob
import pandas as pd
from flask import Flask, render_template, request, redirect, session, url_for
from werkzeug.utils import secure_filename
from datetime import datetime
import re
from urllib.parse import quote
import threading
import webbrowser

# --- 1. CONFIGURATION ROBUSTE (COMPATIBLE EXE & SCRIPT) ---
# Si l'app est gelée (exe), on utilise sys._MEIPASS pour les fichiers internes (templates)
# et sys.executable pour les fichiers externes (uploads, base de données)
if getattr(sys, 'frozen', False):
    # Mode EXE : Les ressources internes sont dans le dossier temporaire
    INTERNAL_DIR = sys._MEIPASS
    # L'exécutable est ici (pour stocker les uploads à côté de l'exe, pas en temp)
    EXEC_DIR = os.path.dirname(sys.executable)
else:
    # Mode Script Python classique
    INTERNAL_DIR = os.path.dirname(os.path.abspath(__file__))
    EXEC_DIR = INTERNAL_DIR

TEMPLATE_DIR = os.path.join(INTERNAL_DIR, 'templates')
STATIC_DIR = os.path.join(INTERNAL_DIR, 'static')
UPLOAD_FOLDER = os.path.join(EXEC_DIR, 'uploads')

print("--- DIAGNOSTIC DÉMARRAGE ---")
print(f"📁 Mode Exe : {getattr(sys, 'frozen', False)}")
print(f"📁 Dossier Interne : {INTERNAL_DIR}")
print(f"📁 Dossier Uploads : {UPLOAD_FOLDER}")
if os.path.exists(TEMPLATE_DIR):
    print(f"✅ Templates trouvés : {len(os.listdir(TEMPLATE_DIR))} fichiers")
else:
    print("❌ ERREUR CRITIQUE : Dossier 'templates' introuvable !")
print("----------------------------")

app = Flask(__name__, template_folder=TEMPLATE_DIR, static_folder=STATIC_DIR)
app.secret_key = 'ma_cle_secrete_hotel_atlantic_x5'

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)


# --- 2. FONCTIONS MÉTIER ---
def search_specific_file():
    """Scanne le Bureau et Téléchargements pour 'ETAT_X5_ART3'."""
    target_keyword = "ETAT_X5_ART3"
    user_home = os.path.expanduser("~")

    search_dirs = [
        os.path.join(user_home, "Desktop"),
        os.path.join(user_home, "OneDrive", "Desktop"),
        os.path.join(user_home, "Bureau"),
        os.path.join(user_home, "OneDrive", "Bureau"),
        os.path.join(user_home, "Downloads"),
        os.path.join(user_home, "Documents")
    ]

    candidates = []
    for directory in search_dirs:
        if os.path.exists(directory):
            for ext in ["*.csv", "*.xls", "*.xlsx"]:
                pattern = os.path.join(directory, f"*{target_keyword}*{ext}")
                found_files = glob.glob(pattern)
                candidates.extend(found_files)

    if not candidates: return None
    return max(candidates, key=os.path.getmtime)


def to_float(val):
    if pd.isna(val) or val is None: return 0.0
    s = str(val).strip()
    if not s: return 0.0
    s_clean = s.replace('\xa0', '').replace(' ', '')
    try:
        return float(s_clean.replace(',', '.'))
    except:
        pass
    try:
        match = re.search(r'[-+]?[\d]+(?:[.,]\d+)?', s_clean)
        if match: return float(match.group(0).replace(',', '.'))
    except:
        pass
    return 0.0


def parse_sales_file(filepath):
    products = []
    metadata = {'serveur': 'Inconnu', 'date': 'Inconnue', 'source': os.path.basename(filepath)}
    df = None

    # Lecture
    is_binary = False
    try:
        with open(filepath, 'rb') as f:
            if f.read(8) == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1': is_binary = True
    except:
        pass

    try:
        if is_binary:
            try:
                df = pd.read_excel(filepath, header=None, engine='xlrd')
            except:
                df = pd.read_excel(filepath, header=None)
        else:
            for enc in ['utf-8', 'utf-8-sig', 'cp1252', 'latin1']:
                try:
                    df = pd.read_csv(filepath, sep=None, engine='python', header=None, encoding=enc,
                                     on_bad_lines='skip')
                    if not df.empty and len(df.columns) > 1: break
                except:
                    continue
    except Exception as e:
        return [], metadata, f"Erreur lecture: {e}"

    if df is None or df.empty: return [], metadata, "Fichier vide."

    # Mapping
    col_mapping = {'name': -1, 'qte': -1, 'prix': -1, 'total': -1}
    df_str = df.astype(str).apply(lambda x: x.str.strip().str.upper())

    for idx, row in df_str.iterrows():
        text = " ".join(row.values)
        if 'SERVEUR' in text and metadata['serveur'] == 'Inconnu':
            m = re.search(r'SERVEUR\s*[:]?\s*(\w+)', text)
            if m: metadata['serveur'] = m.group(1)
        if metadata['date'] == 'Inconnue':
            m = re.search(r'(\d{2}[/-]\d{2}[/-]\d{4})', text)
            if m: metadata['date'] = m.group(1)

        vals = row.values.tolist()
        if 'DESIGNATION' in vals:
            try:
                col_mapping['name'] = vals.index('DESIGNATION')
                for i, v in enumerate(vals):
                    if 'QTE' in v or 'QUANT' in v: col_mapping['qte'] = i
                    if 'PRIX' in v: col_mapping['prix'] = i
                    if 'MONTANT' in v or 'TOTAL' in v: col_mapping['total'] = i
                break
            except:
                pass

    if col_mapping['name'] == -1: col_mapping = {'name': 0, 'qte': 1, 'prix': 2, 'total': 3}

    for idx, row in df.iterrows():
        if len(row) <= max(col_mapping['name'], col_mapping['qte']): continue
        raw_name = str(row[col_mapping['name']]).strip()

        if len(raw_name) < 2: continue
        ignores = ['DESIGNATION', 'VENTE', 'CAISSE', 'TOTAL', 'RAPPORT', 'SERVEUR', 'IDTIKET', 'MONTANT', 'ETAT',
                   'PAGE', '.XLS']
        if any(x in raw_name.upper() for x in ignores): continue
        if re.match(r'^[\d.,]+$', raw_name): continue

        qte = to_float(row[col_mapping['qte']])
        if qte <= 0: continue

        prix = 0.0
        if col_mapping['prix'] != -1 and len(row) > col_mapping['prix']:
            prix = to_float(row[col_mapping['prix']])

        total = 0.0
        if col_mapping['total'] != -1 and len(row) > col_mapping['total']:
            total = to_float(row[col_mapping['total']])

        if total == 0: total = qte * prix
        products.append({'designation': raw_name, 'qte': qte, 'prix': prix, 'total': total})

    if not products: return [], metadata, "Aucun produit trouvé."
    return products, metadata, "OK"


# --- 3. ROUTES ---

@app.route('/', methods=['GET', 'POST'])
def index():
    ctx = {'tables': [], 'labels': [], 'values': [], 'revenues': [],
           'total_ca': 0, 'total_art': 0, 'metadata': {}, 'comparatif': [], 'auto_mode': False}

    filepath = None

    if request.method == 'POST':
        if 'file' in request.files:
            file = request.files['file']
            if file.filename != '':
                filename = secure_filename(file.filename)
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file.save(filepath)
                session['active_file'] = filepath

    elif request.method == 'GET':
        if request.args.get('manual'):
            session.pop('active_file', None)
            return render_template('index.html')

        latest_auto_file = search_specific_file()

        if latest_auto_file:
            filepath = latest_auto_file
            ctx['auto_mode'] = True
            session['active_file'] = filepath
        elif session.get('active_file') and os.path.exists(session.get('active_file')):
            filepath = session.get('active_file')

    if not filepath:
        return render_template('index.html', error="Aucun fichier 'ETAT_X5_ART3' trouvé sur le Bureau.")

    products, metadata, msg = parse_sales_file(filepath)
    ctx['metadata'] = metadata

    if not products:
        if not ctx['auto_mode']: session.pop('active_file', None)
        tpl = 'index.html' if ctx['auto_mode'] else 'dashboard.html'
        err_msg = f"Fichier trouvé ({os.path.basename(filepath)}) mais illisible : {msg}" if ctx['auto_mode'] else msg
        return render_template(tpl, error=err_msg, **ctx)

    df_prod = pd.DataFrame(products)
    grouped = df_prod.groupby('designation')[['qte', 'total']].sum().reset_index()

    comp_dict = {}
    for _, row in grouped.iterrows():
        k = str(row['designation']).strip().upper()
        comp_dict[k] = {
            'name': row['designation'], 'sold_qty': row['qte'], 'sold_total': row['total'],
            'bought_qty': 0, 'bought_total': 0, 'seuil': 0
        }

    panier = session.get('panier', [])
    for item in panier:
        k = str(item['produit']).strip().upper()
        if k in comp_dict:
            comp_dict[k]['bought_qty'] += item['qte']
            comp_dict[k]['bought_total'] += item['total']
            if item.get('seuil'): comp_dict[k]['seuil'] = max(comp_dict[k]['seuil'], item.get('seuil'))
        else:
            comp_dict[k] = {
                'name': item['produit'], 'sold_qty': 0, 'sold_total': 0,
                'bought_qty': item['qte'], 'bought_total': item['total'],
                'seuil': item.get('seuil', 0)
            }

    final = []
    total_sales = 0
    total_purchases = 0

    for k, v in comp_dict.items():
        v['delta_qty'] = v['bought_qty'] - v['sold_qty']
        v['solde_financier'] = v['sold_total'] - v['bought_total']  # Recette - Coût
        v['seuil_atteint'] = (v['seuil'] > 0 and v['delta_qty'] <= v['seuil'])

        total_sales += v['sold_total']
        total_purchases += v['bought_total']
        final.append(v)

    final.sort(key=lambda x: x['sold_qty'], reverse=True)
    sorted_stock = grouped.sort_values(by='qte', ascending=False)

    ctx.update({
        'comparatif': final,
        'tables': [sorted_stock.to_html(classes='table table-striped table-sm', index=False)],
        'total_ca': round(sorted_stock['total'].sum(), 3),
        'total_art': int(sorted_stock['qte'].sum()),
        'labels': sorted_stock['designation'].tolist(),
        'values': sorted_stock['qte'].tolist(),
        'revenues': sorted_stock['total'].tolist(),
        'total_sales_ca': total_sales,
        'total_purchases_cost': total_purchases,
        'global_balance': total_sales - total_purchases
    })

    session['bilan_data'] = ctx
    return render_template('dashboard.html', **ctx)


@app.route('/achat', methods=['GET', 'POST'])
def achat():
    if 'panier' not in session: session['panier'] = []
    if 'fournisseur' not in session: session['fournisseur'] = ""
    if 'telephone' not in session: session['telephone'] = ""

    if request.method == 'POST':
        action = request.form.get('action')
        if action == 'add':
            try:
                p = {
                    'produit': request.form.get('produit'),
                    'prix': float(request.form.get('prix')),
                    'qte': float(request.form.get('qte')),
                    'seuil': float(request.form.get('seuil') or 0)
                }
                p['total'] = p['prix'] * p['qte']
                session['fournisseur'] = request.form.get('fournisseur')
                session['telephone'] = request.form.get('telephone')
                panier = session['panier']
                panier.append(p)
                session['panier'] = panier
            except:
                pass
        elif action == 'delete':
            try:
                idx = int(request.form.get('index'))
                panier = session['panier']
                del panier[idx]
                session['panier'] = panier
            except:
                pass
        elif action == 'clear':
            session.pop('panier', None)
            return redirect(url_for('achat'))

    articles = []
    if 'bilan_data' in session and 'labels' in session['bilan_data']:
        articles = session['bilan_data']['labels']
        articles.sort()

    total = sum(i['total'] for i in session.get('panier', []))
    return render_template('achat.html',
                           panier=session.get('panier', []),
                           fournisseur=session.get('fournisseur', ''),
                           telephone=session.get('telephone', ''),
                           total_general=total,
                           articles=articles,
                           msg=request.args.get('msg'))


@app.route('/bilan')
def bilan():
    data = session.get('bilan_data')
    if not data or 'total_sales_ca' not in data: return redirect(url_for('index'))
    return render_template('bilan.html', **data)


@app.route('/send_whatsapp', methods=['POST'])
def send_whatsapp():
    try:
        phone = request.form.get('telephone_final') or session.get('telephone')
        panier = session.get('panier', [])
        fournisseur = session.get('fournisseur') or "Fournisseur"

        if not panier: return redirect(url_for('achat', msg="❌ Panier vide"))
        if not phone: return redirect(url_for('achat', msg="❌ Téléphone manquant"))

        nums = ''.join(filter(str.isdigit, phone))
        if len(nums) == 8: nums = "216" + nums

        txt = f"🏨 *COMMANDE HOTEL ATLANTIC*\n"
        txt += f"📅 {datetime.now().strftime('%d/%m/%Y')} | 👤 {fournisseur}\n"
        txt += "------------------------------\n"
        for i in panier:
            txt += f"▫️ {i['produit']} : {i['qte']} x {i['prix']} = {i['total']:.2f}\n"
        txt += "------------------------------\n"
        txt += f"💰 *TOTAL: {sum(x['total'] for x in panier):.3f} TND*"

        user_agent = request.headers.get('User-Agent', '').lower()
        is_mobile = "android" in user_agent or "iphone" in user_agent or "ipad" in user_agent
        base_url = "https://api.whatsapp.com/send" if is_mobile else "https://web.whatsapp.com/send"

        return redirect(f"{base_url}?phone={nums}&text={quote(txt)}")

    except Exception as e:
        return redirect(url_for('achat', msg=f"Erreur: {e}"))


# --- OUVERTURE AUTO NAVIGATEUR ---
def open_browser():
    webbrowser.open_new('http://127.0.0.1:5000/')


if __name__ == '__main__':
    # Lance le navigateur après 1 seconde
    if os.environ.get("WERKZEUG_RUN_MAIN") == "true":
        pass  # Évite double ouverture en mode debug
    else:
        threading.Timer(1, open_browser).start()

    app.run(debug=True, port=5000)