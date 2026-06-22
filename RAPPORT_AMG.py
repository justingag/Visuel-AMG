#!/usr/bin/env python3
"""
====================================================================
GÉNÉRATEUR HTML — Assurance Maladies Graves
IG Gestion Privée de Patrimoine — Lehoux et Associés

Usage :
    python3 generer_rapport_amg.py <fichier.xlsm> [sortie.html]

Exemples :
    python3 generer_rapport_amg.py David_Drouin_TRI_AMG_2023.xlsm
    python3 generer_rapport_amg.py Martin_Tremblay_AMG_2024.xlsm rapport_tremblay.html

Le script lit directement la page "Calcul" du fichier Excel et génère
un document HTML complet prêt à présenter au client.
====================================================================
"""

import sys
import os
from openpyxl import load_workbook


# ── HELPERS DE FORMAT ────────────────────────────────────────────
def money(v):
    if v is None or v == 0:
        return '—'
    return f"{int(round(v)):,}\u00a0$".replace(',', '\u00a0')

def pct(v, decimals=2):
    if v is None or v == 0:
        return '—'
    return f"{v * 100:.{decimals}f}\u202f%"

def pct_hyp(v):
    if v is None:
        return '—'
    return f"{v * 100:.2f}\u202f%"

def age_str(v):
    if v is None:
        return '—'
    return f"{v} ans"


# ── LECTURE DU FICHIER EXCEL ─────────────────────────────────────
def lire_calcul(chemin_fichier):
    """
    Lit toutes les données nécessaires depuis la page Calcul.
    Retourne un dict avec toutes les valeurs.
    """
    wb = load_workbook(chemin_fichier, keep_vba=True, data_only=True)

    if 'Calcul' not in wb.sheetnames:
        raise ValueError(f"La page 'Calcul' est introuvable dans {chemin_fichier}. Pages disponibles : {wb.sheetnames}")

    ws = wb['Calcul']

    # ── Infos client ──
    d = {
        'nom':         (ws['B1'].value or '').strip(),
        'age':          ws['B3'].value,
        'annee_base':   ws['B4'].value,
        'couverture':   ws['B5'].value,
        'prime_tot':    ws['B6'].value,
        'prime_pers':   ws['B7'].value,   # portion actionnaire
        'taux_div':     ws['B8'].value,
        'taux_corp':    ws['B10'].value,
        'taux_imrtd':   ws['B11'].value,
        'depot_soc':    ws['B12'].value,  # 27 198$ — base corporative
        'portion_corpo': ws['D19'].value,
        'portion_perso': ws['E19'].value,
    }

    # ── Trouver dynamiquement l'année d'activation (I = 1) ──
    # L'année d'activation réelle est la première année où J > 0 (remboursement effectif)
    # I=1 s'active un an avant J (I est en début de période), donc J s'active l'année suivante
    activation_row = None
    for row in range(19, 54):
        j_val = ws.cell(row, 10).value
        r_val = ws.cell(row, 18).value
        if j_val and j_val > 0 and r_val and r_val > 0:
            activation_row = row
            break

    if activation_row is None:
        raise ValueError("Impossible de trouver l'année d'activation du remboursement (J > 0 et R > 0).")

    d['activation_row']    = activation_row
    d['activation_an']     = ws.cell(activation_row, 1).value   # ex: 16
    d['activation_age']    = ws.cell(activation_row, 2).value   # ex: 58
    d['activation_annee']  = ws.cell(activation_row, 3).value   # ex: 2038
    d['activation_remb']   = ws.cell(activation_row, 10).value  # J — remboursement
    d['activation_R']      = ws.cell(activation_row, 18).value  # col R
    d['activation_S']      = ws.cell(activation_row, 19).value  # col S
    d['activation_T']      = ws.cell(activation_row, 20).value  # col T

    # ── Trouver l'année juste AVANT l'activation (pour l'affichage "an 15") ──
    pre_activation_row = activation_row - 1
    d['pre_activation_an']   = ws.cell(pre_activation_row, 1).value
    d['pre_activation_age']  = ws.cell(pre_activation_row, 2).value

    # ── Données du tableau — jalons clés ──
    # Ans 1, 5, 10, puis 15–20 individuellement, puis toutes les 5 ans jusqu'à l'âge 65
    target_years = {1, 5, 10, 15, 16, 17, 18, 19, 20}
    milestones = []

    for row in range(19, 54):
        an = ws.cell(row, 1).value
        age = ws.cell(row, 2).value
        if an is None:
            continue
        if age is not None and age > 65:
            continue
        is_activation = (row == activation_row)
        include = (
            an in target_years or
            is_activation or
            (an > 20 and an % 5 == 0) or
            age == 65
        )
        if include:
            milestones.append({
                'label':      f"An {an} — {ws.cell(row, 3).value}",
                'age':         age,
                'primes_cum':  ws.cell(row, 7).value,
                'remb':        ws.cell(row, 10).value,
                'R':           ws.cell(row, 18).value,
                'S':           ws.cell(row, 19).value,
                'T':           ws.cell(row, 20).value,
                'hl':          is_activation,
            })

    d['milestones'] = milestones

    # ── Prime société (calculée) ──
    d['prime_soc'] = (d['prime_tot'] or 0) - (d['prime_pers'] or 0)

    return d


# ── GÉNÉRATION DU HTML ───────────────────────────────────────────
def generer_html(d):
    """
    Génère le HTML complet à partir du dictionnaire de données.
    """

    # Construire les rangées du tableau
    rows_html = ''
    for m in d['milestones']:
        hl_class = ' class="hl"' if m['hl'] else ''
        badge    = ' <span class="key-badge">ANNÉE CLÉ</span>' if m['hl'] else ''
        R_html   = f'<span class="td-b1">{pct(m["R"])}</span>' if m['R'] else '<span class="td-grey">—</span>'
        S_html   = f'<span class="td-b2">{pct(m["S"])}</span>' if m['S'] else '<span class="td-grey">—</span>'
        T_html   = f'<span class="td-b3">{pct(m["T"])}</span>' if m.get('T') else '<span class="td-grey">—</span>'
        remb_html = money(m['remb']) if m['remb'] else '<span class="td-grey">—</span>'
        rows_html += f'''
        <tr{hl_class}>
          <td>{m["label"]}{badge}</td>
          <td>{m["age"]}</td>
          <td>{money(m["primes_cum"])}</td>
          <td>{remb_html}</td>
          <td>{R_html}</td>
          <td>{S_html}</td>
          <td>{T_html}</td>
        </tr>'''

    annee_doc = (d['activation_annee'] or 0) - d['activation_an']

    html = f'''<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Analyse AMG — {d["nom"]}</title>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=Sora:wght@400;600;700;800&display=swap" rel="stylesheet">
<style>
  :root {{
    --navy:    #1E1A34;
    --navy2:   #161230;
    --blue:    #0072CE;
    --blue2:   #1282C5;
    --bluemed: #4969B1;
    --slate:   #7E93A7;
    --slatel:  #C5D3DE;
    --white:   #FFFFFF;
    --bg:      #EDF1F6;
    --bg2:     #F4F7FA;
    --border:  #D0D9E4;
    --blult:   #E8F3FC;
    --blumedl: #EBF0F9;
    --red:     #B03A2E;
    --redlt:   #FAF0EE;
    --green:   #1A6B45;
    --greenlt: #EEF7F2;
    --greylt:  #F4F6F9;
    --text:    #1E1A34;
    --text2:   #5A6A7A;
  }}
  * {{ margin: 0; padding: 0; box-sizing: border-box; }}
  body {{ font-family: 'Inter', sans-serif; background: var(--bg); color: var(--text); }}
  .page {{ max-width: 1080px; margin: 0 auto; padding: 36px 28px 64px; }}

  header {{ background: var(--navy); border-radius: 14px 14px 0 0; position: relative; overflow: hidden; }}
  .hdr-inner {{ display: flex; justify-content: space-between; align-items: center; padding: 34px 44px; }}
  .hdr-stripe {{ height: 3px; background: linear-gradient(90deg, var(--blue) 0%, var(--blue2) 50%, transparent 100%); }}
  .hdr-left .eyebrow {{ font-size: 10px; font-weight: 600; letter-spacing: 0.2em; text-transform: uppercase; color: var(--slate); margin-bottom: 10px; }}
  .hdr-left h1 {{ font-family: 'Sora', sans-serif; font-size: 26px; font-weight: 700; color: var(--white); line-height: 1.25; margin-bottom: 8px; }}
  .hdr-left h1 span {{ color: var(--blue2); }}
  .hdr-left .firm {{ font-size: 12px; color: var(--slate); letter-spacing: 0.04em; }}
  .hdr-right {{ text-align: right; }}
  .hdr-right .lbl {{ font-size: 10px; font-weight: 600; letter-spacing: 0.16em; text-transform: uppercase; color: var(--slate); margin-bottom: 6px; }}
  .hdr-right .name {{ font-family: 'Sora', sans-serif; font-size: 22px; font-weight: 600; color: var(--white); margin-bottom: 4px; }}
  .hdr-right .meta {{ font-size: 12px; color: var(--slatel); opacity: 0.65; }}

  .profil {{ background: var(--bluemed); display: flex; border-radius: 0 0 14px 14px; overflow: hidden; margin-bottom: 28px; }}
  .p-item {{ flex: 1; padding: 20px 26px; border-right: 1px solid rgba(255,255,255,0.12); }}
  .p-item:last-child {{ border-right: none; }}
  .p-item .pl {{ font-size: 10px; font-weight: 600; text-transform: uppercase; letter-spacing: 0.13em; color: rgba(255,255,255,0.55); margin-bottom: 5px; }}
  .p-item .pv {{ font-size: 20px; font-weight: 700; color: var(--white); letter-spacing: -0.02em; }}
  .p-item .pv.accent {{ color: var(--slatel); }}

  .sec {{ display: flex; align-items: center; gap: 12px; margin: 32px 0 16px; }}
  .sec-bar {{ width: 4px; height: 24px; background: linear-gradient(180deg, var(--blue) 0%, var(--bluemed) 100%); border-radius: 2px; flex-shrink: 0; }}
  .sec h2 {{ font-family: 'Sora', sans-serif; font-size: 17px; font-weight: 700; color: var(--navy); }}
  .sec .badge {{ margin-left: auto; font-size: 10px; font-weight: 600; color: var(--blue); background: var(--blult); padding: 4px 12px; border-radius: 20px; letter-spacing: 0.05em; flex-shrink: 0; }}

  .double {{ display: grid; grid-template-columns: 1fr 52px 1fr; border-radius: 12px; overflow: hidden; box-shadow: 0 4px 20px rgba(30,26,52,0.10); }}
  .d-box {{ padding: 28px 32px; }}
  .d-box.red   {{ background: var(--redlt); }}
  .d-box.green {{ background: var(--greenlt); }}
  .d-sep {{ background: var(--navy); display: flex; align-items: center; justify-content: center; flex-direction: column; gap: 2px; font-family: 'Sora', sans-serif; font-size: 11px; font-weight: 700; letter-spacing: 0.16em; color: var(--slatel); }}
  .d-chip {{ display: inline-block; font-size: 9px; font-weight: 700; letter-spacing: 0.14em; text-transform: uppercase; padding: 3px 10px; border-radius: 20px; margin-bottom: 12px; }}
  .d-box.red   .d-chip {{ background: var(--red);   color: var(--white); }}
  .d-box.green .d-chip {{ background: var(--green);  color: var(--white); }}
  .d-title {{ font-family: 'Sora', sans-serif; font-size: 15px; font-weight: 600; line-height: 1.35; margin-bottom: 8px; }}
  .d-box.red   .d-title {{ color: var(--red); }}
  .d-box.green .d-title {{ color: var(--green); }}
  .d-sub {{ font-size: 12px; color: #666; margin-bottom: 16px; }}
  .d-amount {{ font-size: 44px; font-weight: 700; line-height: 1; letter-spacing: -0.03em; margin-bottom: 8px; }}
  .d-box.red   .d-amount {{ color: var(--red); }}
  .d-box.green .d-amount {{ color: var(--green); }}
  .d-note {{ font-size: 11px; color: #888; font-style: italic; }}

  .rcards {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; }}
  .rcard {{ border-radius: 12px; overflow: hidden; box-shadow: 0 4px 18px rgba(30,26,52,0.09); }}
  .rcard .rt {{ padding: 16px 20px 14px; }}
  .rcard.c1 .rt {{ background: var(--blue); }}
  .rcard.c2 .rt {{ background: var(--navy); }}
  .rcard.c3 .rt {{ background: var(--bluemed); }}
  .rcard .rt-tag {{ font-size: 9px; font-weight: 700; letter-spacing: 0.18em; text-transform: uppercase; color: rgba(255,255,255,0.5); margin-bottom: 4px; }}
  .rcard .rt-title {{ font-family: 'Sora', sans-serif; font-size: 13px; font-weight: 600; color: var(--white); line-height: 1.35; }}
  .rcard .rb {{ background: var(--white); padding: 20px 20px 18px; }}
  .rcard .rb-desc {{ font-size: 11px; color: #666; font-style: italic; line-height: 1.5; margin-bottom: 14px; min-height: 32px; }}
  .rcard .rb-num {{ font-size: 52px; font-weight: 700; line-height: 1; letter-spacing: -0.03em; }}
  .rcard.c1 .rb-num {{ color: var(--blue); }}
  .rcard.c2 .rb-num {{ color: var(--navy); }}
  .rcard.c3 .rb-num {{ color: var(--bluemed); }}

  .hgrid {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px; }}
  .hcard {{ background: var(--white); border: 1px solid var(--border); border-radius: 10px; padding: 16px 18px; transition: box-shadow 0.15s, border-color 0.15s; }}
  .hcard:hover {{ box-shadow: 0 4px 14px rgba(30,26,52,0.08); border-color: var(--blue2); }}
  .hcard .hl {{ font-size: 11px; font-weight: 500; color: #666; margin-bottom: 5px; }}
  .hcard .hv {{ font-size: 24px; font-weight: 700; color: var(--navy); letter-spacing: -0.02em; margin-bottom: 3px; }}
  .hcard .hr {{ font-size: 10px; color: var(--slate); font-style: italic; }}

  .twrap {{ border-radius: 12px; overflow: hidden; box-shadow: 0 4px 18px rgba(30,26,52,0.08); }}
  table {{ width: 100%; border-collapse: collapse; background: var(--white); }}
  thead tr {{ background: var(--navy); }}
  thead th {{ padding: 13px 16px; font-size: 10px; font-weight: 600; letter-spacing: 0.09em; text-transform: uppercase; color: rgba(255,255,255,0.5); text-align: right; }}
  thead th:first-child {{ text-align: left; color: var(--slatel); }}
  tbody tr {{ border-bottom: 1px solid var(--bg); transition: background 0.1s; }}
  tbody tr:hover {{ background: var(--bg2); }}
  tbody tr.hl {{ background: var(--blult); border-top: 2px solid var(--blue); border-bottom: 2px solid var(--blue); }}
  tbody tr.hl:hover {{ background: #dceefa; }}
  tbody td {{ padding: 12px 16px; font-size: 13px; text-align: right; }}
  tbody td:first-child {{ text-align: left; font-weight: 500; }}
  tbody tr.hl td {{ font-weight: 600; color: var(--navy); }}
  .key-badge {{ display: inline-block; background: var(--blue); color: var(--white); font-size: 8px; font-weight: 700; padding: 2px 6px; border-radius: 8px; letter-spacing: 0.06em; margin-left: 6px; vertical-align: middle; }}
  .td-b1 {{ color: var(--blue); font-weight: 600; }}
  .td-b2 {{ color: var(--navy); font-weight: 600; }}
  .td-b3 {{ color: var(--bluemed); font-weight: 600; }}
  .td-grey {{ color: var(--slatel); }}

  footer {{ margin-top: 44px; padding-top: 18px; border-top: 1px solid var(--border); display: flex; justify-content: space-between; align-items: center; gap: 20px; }}
  .f-left {{ display: flex; align-items: center; gap: 12px; }}
  .f-logo {{ width: 30px; height: 30px; background: var(--navy); border-radius: 6px; display: flex; align-items: center; justify-content: center; font-family: 'Sora', sans-serif; font-size: 12px; font-weight: 700; color: var(--white); flex-shrink: 0; }}
  footer p {{ font-size: 11px; color: #9AA5B4; font-style: italic; line-height: 1.5; max-width: 540px; }}
  .f-right {{ text-align: right; flex-shrink: 0; }}
  .f-right .fn {{ font-size: 12px; font-weight: 600; color: var(--navy); margin-bottom: 2px; }}
  .f-right .fd {{ font-size: 11px; color: var(--slate); }}

  @keyframes fu {{ from {{ opacity: 0; transform: translateY(14px); }} to {{ opacity: 1; transform: translateY(0); }} }}
  .f1 {{ animation: fu 0.45s ease both; }}
  .f2 {{ animation: fu 0.45s 0.06s ease both; }}
  .f3 {{ animation: fu 0.45s 0.12s ease both; }}
  .f4 {{ animation: fu 0.45s 0.18s ease both; }}
  .f5 {{ animation: fu 0.45s 0.24s ease both; }}
  .f6 {{ animation: fu 0.45s 0.30s ease both; }}
</style>
</head>
<body>
<div class="page">

  <header class="f1">
    <div class="hdr-inner">
      <div class="hdr-left">
        <div class="eyebrow">IG Gestion Privée de Patrimoine</div>
        <h1>Assurance <span>Maladies Graves</span><br>Analyse Personnalisée</h1>
        <div class="firm">Lehoux et Associés &nbsp;·&nbsp; Propulse les Bâtisseurs d'Ici</div>
      </div>
      <div class="hdr-right">
        <div class="lbl">Préparé pour</div>
        <div class="name">{d["nom"]}</div>
        <div class="meta">Analyse {annee_doc} &nbsp;·&nbsp; Confidentiel</div>
      </div>
    </div>
    <div class="hdr-stripe"></div>
  </header>

  <div class="profil f2">
    <div class="p-item">
      <div class="pl">Âge actuel</div>
      <div class="pv">{age_str(d["age"])}</div>
    </div>
    <div class="p-item">
      <div class="pl">Couverture assurée</div>
      <div class="pv">{money(d["couverture"])}</div>
    </div>
    <div class="p-item">
      <div class="pl">Prime annuelle totale</div>
      <div class="pv">{money(d["prime_tot"])}</div>
    </div>
    <div class="p-item">
      <div class="pl">Début du remboursement</div>
      <div class="pv">An {d["pre_activation_an"]} · Âge {d["pre_activation_age"]}</div>
    </div>
  </div>

  <div class="sec f3"><div class="sec-bar"></div><h2>Le double bénéfice</h2></div>
  <div class="double f3">
    <div class="d-box green">
      <div class="d-chip">Maladie grave</div>
      <div class="d-title">Prestation reçue<br>libre d'impôt</div>
      <div class="d-sub">Protège votre entreprise</div>
      <div class="d-amount">{money(d["couverture"])}</div>
      <div class="d-note">Non imposable · Disponible selon les termes du contrat</div>
    </div>
    <div class="d-sep"><span>O</span><span>U</span></div>
    <div class="d-box green">
      <div class="d-chip">Aucune maladie grave</div>
      <div class="d-title">Remboursement de<br>toutes les primes</div>
      <div class="d-sub">Dès l'an {d["pre_activation_an"]} · Croissant chaque année</div>
      <div class="d-amount">{money(d["activation_remb"])}</div>
      <div class="d-note">Primes cumulées sur {d["pre_activation_an"]} ans · Premier remboursement à l'an {d["pre_activation_an"]}</div>
    </div>
  </div>

  <div class="sec f4">
    <div class="sec-bar"></div>
    <h2>Rendements équivalents de placement après {d["pre_activation_an"]} ans</h2>
  </div>
  <div class="rcards f4">
    <div class="rcard c1">
      <div class="rt">
        <div class="rt-title">Rendement brut équivalent avant impôt<br>(sans besoin)</div>
      </div>
      <div class="rb">
        <div class="rb-num">{pct(d["activation_R"])}</div>
      </div>
    </div>
    <div class="rcard c2">
      <div class="rt">
        <div class="rt-title">Rendement brut équivalent avant impôt<br>(avec besoin)</div>
      </div>
      <div class="rb">
        <div class="rb-num">{pct(d["activation_S"])}</div>
      </div>
    </div>
    <div class="rcard c3">
      <div class="rt">
        <div class="rt-title">Rendement brut équivalent après impôt<br>(si maladie grave)</div>
      </div>
      <div class="rb">
        <div class="rb-num">{pct(d["activation_T"])}</div>
      </div>
    </div>
  </div>

  <div class="sec f5"><div class="sec-bar"></div><h2>Hypothèses du modèle</h2></div>
  <div class="hgrid f5">
    <div class="hcard">
      <div class="hl">Prime annuelle totale</div>
      <div class="hv">{money(d["prime_tot"])}</div>
    </div>
    <div class="hcard">
      <div class="hl">Portion corpo</div>
      <div class="hv">{money(d["portion_corpo"])}</div>
    </div>
    <div class="hcard">
      <div class="hl">Portion perso</div>
      <div class="hv">{money(d["portion_perso"])}</div>
    </div>
    <div class="hcard">
      <div class="hl">Taux corpo</div>
      <div class="hv">{pct_hyp(d["taux_corp"])}</div>
    </div>
    <div class="hcard">
      <div class="hl">IMRTDND</div>
      <div class="hv">{pct_hyp(d["taux_imrtd"])}</div>
    </div>
    <div class="hcard">
      <div class="hl">Taux dividendes</div>
      <div class="hv">{pct_hyp(d["taux_div"])}</div>
    </div>
  </div>

  <div class="sec f5"><div class="sec-bar"></div><h2>Évolution du contrat — années clés</h2></div>
  <div class="twrap f5">
    <table>
      <thead>
        <tr>
          <th>Année</th>
          <th>Âge</th>
          <th>Primes cumulées</th>
          <th>Remboursement de primes</th>
          <th>Rendement brut éq. avant impôt (sans besoin)</th>
          <th>Rendement brut éq. avant impôt (avec besoin)</th>
          <th>Rendement brut éq. après impôt (si maladie grave)</th>
        </tr>
      </thead>
      <tbody>{rows_html}
      </tbody>
    </table>
  </div>

  <footer>
    <div class="f-left">
      <div class="f-logo">IG</div>
      <p>Document préparé à titre informatif uniquement. Les résultats sont basés sur les hypothèses fiscales en vigueur et peuvent varier selon votre situation personnelle et corporative.</p>
    </div>
    <div class="f-right">
      <div class="fn">Lehoux et Associés</div>
      <div class="fd">Analyse {annee_doc} · Confidentiel</div>
    </div>
  </footer>

</div>
</body>
</html>'''

    return html


# ── MAIN ─────────────────────────────────────────────────────────
def main():
    if len(sys.argv) < 2:
        print(__doc__)
        print("ERREUR : Spécifie un fichier Excel en argument.")
        print("  Ex : python3 generer_rapport_amg.py MonClient_AMG_2024.xlsm")
        sys.exit(1)

    chemin_excel = sys.argv[1]

    if not os.path.exists(chemin_excel):
        print(f"ERREUR : Fichier introuvable — {chemin_excel}")
        sys.exit(1)

    # Nom du fichier de sortie
    if len(sys.argv) >= 3:
        chemin_sortie = sys.argv[2]
    else:
        base = os.path.splitext(os.path.basename(chemin_excel))[0]
        chemin_sortie = f"rapport_{base}.html"

    print(f"Lecture de {chemin_excel}...")
    donnees = lire_calcul(chemin_excel)

    print(f"Client : {donnees['nom']} — {donnees['age']} ans — couverture {money(donnees['couverture'])}")
    print(f"Activation remboursement : an {donnees['activation_an']} (rangée {donnees['activation_row']})")
    print(f"R={pct(donnees['activation_R'])}  S={pct(donnees['activation_S'])}  T={pct(donnees['activation_T'])}")

    print(f"\nGénération du HTML...")
    html = generer_html(donnees)

    with open(chemin_sortie, 'w', encoding='utf-8') as f:
        f.write(html)

    print(f"✅ Rapport généré : {chemin_sortie}")


if __name__ == '__main__':
    main()
