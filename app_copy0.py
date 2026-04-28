import os
import glob
import pandas as pd
from flask import Flask, render_template, request, redirect, session, url_for
from werkzeug.utils import secure_filename
import pywhatkit as kit
from datetime import datetime
import re
import io

app = Flask(__name__)
app.secret_key = 'ma_cle_secrete_hotel_atlantic_x5'

app.config['UPLOAD_FOLDER'] = 'uploads'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

# Chemin dynamique vers le dossier téléchargements
AUTO_IMPORT_FOLDER = os.path.join(os.path.expanduser("~"), "Downloads")


# --- FONCTIONS UTILITAIRES ---
def to_float(val):
    """
    Extrait le premier nombre valide d'une chaîne.
    """
    if pd.isna(val) or val is None: return 0.0
    s = str(val).strip()
    if not s: return 0.0

    # Nettoyage
    s_clean = s.replace('\xa0', '').replace(' ', '')
    try:
        return float(s_clean.replace(',', '.'))
    except ValueError:
        pass

    # Extraction Regex (ex: "1.0 kg")
    try:
        match = re.search(r'[-+]?[\d]+(?:[.,]\d+)?', s_clean)
        if match:
            return float(match.group(0).replace(',', '.'))
    except:
        pass
    return 0.0


def get_latest_file(directory):
    if not os.path.exists(directory): return None
    list_of_files = glob.glob(os.path.join(directory, '*.csv')) + \
                    glob.glob(os.path.join(directory, '*.xls*'))
    if not list_of_files: return None
    return max(list_of_files, key=os.path.getmtime)


def parse_sales_file(filepath):
    products = []
    metadata = {
        'serveur': 'Inconnu', 'date': 'Inconnue', 'ticket_debut': 'Inconnu',
        'ticket_fin': 'Inconnu', 'source': os.path.basename(filepath)
    }

    df = None

    # --- DÉTECTION TYPE DE FICHIER (Signature Binaire) ---
    is_binary_excel = False
    try:
        with open(filepath, 'rb') as f:
            header = f.read(8)
            # Signature OLECF (Excel 97-2003) : D0 CF 11 E0 A1 B1 1A E1
            if header == b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1':
                is_binary_excel = True
    except:
        pass

    # --- LECTURE ---
    try:
        if is_binary_excel:
            # C'est un vrai .XLS binaire -> Utiliser read_excel (nécessite xlrd)
            try:
                df = pd.read_excel(filepath, header=None, engine='xlrd')
            except ImportError:
                return [], metadata, "Erreur: La librairie 'xlrd' est manquante. Ajoutez-la dans requirements.txt."
            except Exception as e:
                # Si xlrd échoue, on tente le moteur par défaut
                df = pd.read_excel(filepath, header=None)
        else:
            # C'est probablement un CSV ou Texte
            # On tente plusieurs encodages
            for enc in ['utf-8', 'utf-8-sig', 'cp1252', 'latin1']:
                try:
                    df = pd.read_csv(filepath, sep=None, engine='python', header=None, encoding=enc,
                                     on_bad_lines='skip')
                    if not df.empty and len(df.columns) > 1:
                        break
                except:
                    continue
    except Exception as e:
        return [], metadata, f"Erreur lecture fatale: {e}"

    if df is None or df.empty:
        return [], metadata, "Fichier vide ou illisible."

    # --- REPÉRAGE COLONNES ---
    col_mapping = {'name': -1, 'qte': -1, 'prix': -1, 'total': -1}

    # Conversion du DataFrame en chaînes pour la recherche
    df_str = df.astype(str).apply(lambda x: x.str.strip().str.upper())

    for idx, row in df_str.iterrows():
        row_vals = row.values.tolist()
        row_text = " ".join(row_vals)

        # Métadonnées
        if 'SERVEUR' in row_text and metadata['serveur'] == 'Inconnu':
            match = re.search(r'SERVEUR\s*[:]?\s*(\w+)', row_text)
            if match: metadata['serveur'] = match.group(1)
        if metadata['date'] == 'Inconnue':
            match = re.search(r'(\d{2}[/-]\d{2}[/-]\d{4})', row_text)
            if match: metadata['date'] = match.group(1)

        # En-tête Colonnes
        if 'DESIGNATION' in row_vals:
            try:
                col_mapping['name'] = row_vals.index('DESIGNATION')
                for i, v in enumerate(row_vals):
                    if 'QTE' in v or 'QUANT' in v: col_mapping['qte'] = i
                    if 'PRIX' in v: col_mapping['prix'] = i
                    if 'MONTANT' in v or 'TOTAL' in v: col_mapping['total'] = i
                break
            except:
                pass

    # Valeurs par défaut si en-tête introuvable
    if col_mapping['name'] == -1:
        col_mapping = {'name': 0, 'qte': 1, 'prix': 2, 'total': 3}

    # --- EXTRACTION ---
    for idx, row in df.iterrows():
        if len(row) <= max(col_mapping['name'], col_mapping['qte']): continue

        # Récupération Nom
        raw_name = str(row[col_mapping['name']]).strip()

        # FILTRES (Mise à jour pour exclure ETAT_X5_ART3)
        if len(raw_name) < 2: continue

        ignores = [
            'DESIGNATION', 'VENTE', 'CAISSE', 'TOTAL', 'RAPPORT',
            'SERVEUR', 'IDTIKET', 'MONTANT',
            'ETAT', 'PAGE', '.XLS'  # <--- AJOUT ICI
        ]

        if any(x in raw_name.upper() for x in ignores): continue
        if re.match(r'^[\d.,]+$', raw_name): continue  # Exclure "3.0"

        # QUANTITÉ
        qte_val = row[col_mapping['qte']]
        qte = to_float(qte_val)

        if qte <= 0: continue

        # PRIX & TOTAL
        prix = 0.0
        if col_mapping['prix'] != -1 and len(row) > col_mapping['prix']:
            prix = to_float(row[col_mapping['prix']])

        total = 0.0
        if col_mapping['total'] != -1 and len(row) > col_mapping['total']:
            total = to_float(row[col_mapping['total']])

        if total == 0: total = qte * prix

        products.append({
            'designation': raw_name,
            'qte': qte,
            'prix': prix,
            'total': total
        })

    if not products:
        return [], metadata, f"Aucun produit trouvé (Mode Binaire: {is_binary_excel}). Vérifiez le contenu."

    return products, metadata, "OK"


# --- ROUTES ---

@app.route('/', methods=['GET', 'POST'])
def index():
    ctx = {'tables': [], 'labels': [], 'values': [], 'revenues': [],
           'total_ca': 0, 'total_art': 0, 'metadata': {},
           'comparatif': [], 'auto_mode': False}

    filepath = None
    if request.method == 'POST':
        if 'file' in request.files:
            file = request.files['file']
            if file.filename != '':
                filename = secure_filename(file.filename)
                filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
                file.save(filepath)
    elif request.method == 'GET':
        if request.args.get('manual'): return render_template('index.html')
        auto_file = get_latest_file(AUTO_IMPORT_FOLDER)
        if auto_file:
            filepath = auto_file
            ctx['auto_mode'] = True

    if not filepath: return render_template('index.html')

    products, metadata, msg = parse_sales_file(filepath)
    ctx['metadata'] = metadata

    if not products:
        if ctx['auto_mode']:
            return render_template('index.html', error=f"Mode Auto: {msg}")
        return render_template('dashboard.html', error=msg, **ctx)

    df_prod = pd.DataFrame(products)
    sales_grouped = df_prod.groupby('designation')[['qte', 'total']].sum().reset_index()

    comp_dict = {}
    for index, row in sales_grouped.iterrows():
        name_key = str(row['designation']).strip().upper()
        comp_dict[name_key] = {
            'name': row['designation'], 'sold_qty': row['qte'], 'sold_total': row['total'],
            'bought_qty': 0, 'bought_total': 0, 'seuil': 0
        }

    panier = session.get('panier', [])
    for item in panier:
        name_key = str(item['produit']).strip().upper()
        item_seuil = item.get('seuil', 0)
        if name_key in comp_dict:
            comp_dict[name_key]['bought_qty'] += item['qte']
            comp_dict[name_key]['bought_total'] += item['total']
            if item_seuil > 0: comp_dict[name_key]['seuil'] = max(comp_dict[name_key]['seuil'], item_seuil)
        else:
            comp_dict[name_key] = {
                'name': item['produit'], 'sold_qty': 0, 'sold_total': 0,
                'bought_qty': item['qte'], 'bought_total': item['total'],
                'seuil': item_seuil
            }

    final_comparison = []
    total_sales_ca = 0
    total_purchases_cost = 0
    for key, data in comp_dict.items():
        delta_qty = data['sold_qty'] - data['bought_qty']
        solde_financier = data['sold_total'] - data['bought_total']
        total_sales_ca += data['sold_total']
        total_purchases_cost += data['bought_total']
        stock_restant = data['bought_qty'] - data['sold_qty']
        seuil_atteint = False
        if data['seuil'] > 0 and stock_restant <= data['seuil']: seuil_atteint = True
        final_comparison.append({
            'name': data['name'],
            'sold_qty': data['sold_qty'], 'sold_total': data['sold_total'],
            'bought_qty': data['bought_qty'], 'bought_total': data['bought_total'],
            'delta_qty': delta_qty, 'solde_financier': solde_financier,
            'seuil': data['seuil'], 'seuil_atteint': seuil_atteint
        })
    final_comparison.sort(key=lambda x: x['sold_qty'], reverse=True)

    session['bilan_data'] = {
        'metadata': metadata, 'comparatif': final_comparison,
        'total_sales_ca': total_sales_ca, 'total_purchases_cost': total_purchases_cost,
        'global_balance': total_sales_ca - total_purchases_cost
    }
    stock = sales_grouped.sort_values(by='qte', ascending=False)

    # FIX: Update ctx with values instead of passing them as args to avoid collisions
    ctx['comparatif'] = final_comparison
    ctx['tables'] = [stock.to_html(classes='table table-striped table-sm', index=False)]
    ctx['total_ca'] = round(stock['total'].sum(), 2)
    ctx['total_art'] = int(stock['qte'].sum())
    ctx['labels'] = stock['designation'].tolist()
    ctx['values'] = stock['qte'].tolist()
    ctx['revenues'] = stock['total'].tolist()

    return render_template('dashboard.html', **ctx)


# --- ROUTES ---

@app.route('/achat', methods=['GET', 'POST'])
def achat():
    if 'panier' not in session: session['panier'] = []
    if 'fournisseur' not in session: session['fournisseur'] = ""
    if 'telephone' not in session: session['telephone'] = ""

    if request.method == 'POST':
        action = request.form.get('action')
        if action == 'add':
            try:
                fournisseur = request.form.get('fournisseur')
                telephone = request.form.get('telephone', '').strip()
                produit = request.form.get('produit')
                if not produit: raise ValueError
                prix = float(request.form.get('prix'))
                qte = float(request.form.get('qte'))
                seuil = float(request.form.get('seuil') or 0)
                total = prix * qte
                session['fournisseur'] = fournisseur
                session['telephone'] = telephone
                panier = session['panier']
                panier.append({'produit': produit, 'prix': prix, 'qte': qte, 'total': total, 'seuil': seuil})
                session['panier'] = panier
            except:
                pass
        elif action == 'delete':
            try:
                index = int(request.form.get('index'))
                panier = session['panier']
                del panier[index]
                session['panier'] = panier
            except:
                pass
        elif action == 'clear':
            session.pop('panier', None)
            session.pop('fournisseur', None)
            session.pop('telephone', None)
            return redirect(url_for('achat'))

    total = sum(i['total'] for i in session.get('panier', []))
    msg = request.args.get('msg')
    return render_template('achat.html', panier=session.get('panier', []), fournisseur=session.get('fournisseur', ''),
                           telephone=session.get('telephone', ''), total_general=total, msg=msg)


@app.route('/bilan')
def bilan():
    data = session.get('bilan_data')
    if not data: return redirect(url_for('index'))
    return render_template('bilan.html', **data)


@app.route('/send_whatsapp', methods=['POST'])
def send_whatsapp():
    try:
        phone = request.form.get('telephone_final') or session.get('telephone')
        panier = session.get('panier', [])
        fournisseur = session.get('fournisseur')
        if not panier: return redirect(url_for('achat', msg="❌ Panier vide"))
        if not phone or len(phone) < 8: return redirect(url_for('achat', msg="❌ Téléphone invalide"))

        phone_clean = ''.join(filter(str.isdigit, phone))
        if len(phone_clean) == 8:
            phone_clean = "+216" + phone_clean
        elif not phone.startswith('+'):
            phone_clean = "+" + phone_clean

        total = sum(i['total'] for i in panier)
        msg = f"🏨 *COMMANDE HOTEL ATLANTIC*\n📅 {datetime.now().strftime('%d/%m/%Y')} | 👤 {fournisseur}\n------------------------------\n"
        for i in panier: msg += f"▫️ {i['produit']} (x{i['qte']})\n"
        msg += "------------------------------\n"
        msg += f"💰 *TOTAL: {total:.3f} TND*"

        kit.sendwhatmsg_instantly(phone_clean, msg, 15, True, 5)
        return redirect(url_for('achat', msg="✅ Envoi en cours..."))
    except Exception as e:
        return redirect(url_for('achat', msg=f"❌ Erreur: {e}"))


if __name__ == '__main__':
    app.run(debug=True, port=5000)