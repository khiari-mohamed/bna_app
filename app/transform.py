import pandas as pd
import io
import unicodedata
from typing import Tuple
from openpyxl import load_workbook
from openpyxl.styles import Alignment, PatternFill, Font, Border, Side


def normalize(text):
    if text is None or pd.isna(text):
        return ""
    text = str(text)
    text = unicodedata.normalize("NFKD", text)
    text = "".join(c for c in text if not unicodedata.combining(c))
    text = text.replace("\u00A0", " ")
    text = text.replace(" :", ":").replace(": ", ":")
    while "  " in text:
        text = text.replace("  ", " ")
    return text.strip().lower()


def find_sheet_by_keyword(xls: pd.ExcelFile, keywords) -> str:
    for k in keywords:
        for name in xls.sheet_names:
            if k.lower() in name.lower():
                return name
    return None


def get_default_mapping():
    return {
        normalize("Refus de paiement"): {'Upload Justificatif': '', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': 'Passage Cx (attribut créance Cx)'},
        normalize("Vente du véhicule"): {'Upload Justificatif': 'X', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': "Upload 'une copie du contrat de vente. 7 jours puis passage Cx"},
        normalize("Client en voyage"): {'Upload Justificatif': '', 'Paiement en ligne': 'X', 'Action SI': 'X', 'Détail Action': 'Paiement en ligne delai 7 j si non Cx'},
        normalize("Accord : promesse de règlement"): {'Upload Justificatif': '', 'Paiement en ligne': 'X', 'Action SI': 'X', 'Détail Action': 'Détecter la date de promesse - vérifier si la quittance est payée - Si oui : Réglé Sinon : Cx'},
        normalize("Voiture hors circulation (panne, épave, volé..)"): {'Upload Justificatif': 'X', 'Paiement en ligne': '', 'Action SI': '', 'Détail Action': 'Upload justificatif'},
        normalize("A déjà payer :Prime réglée"): {'Upload Justificatif': '', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': "Interroger le système et vérifier que c'est réglé ou attestation edité ou quittence inser FC Sinon alerte au gestionnaire ou Cx"},
        normalize("Faux numéro"): {'Upload Justificatif': '', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': 'Passage Cx'},
        normalize("Véhicule saisie par le Leasing"): {'Upload Justificatif': 'X', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': "Upload justificatif. Si Ok : changer l'identifiant du débiteur"},
        normalize("2éme assurance:résiliation"): {'Upload Justificatif': '', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': 'Passage Cx'},
        normalize("Demande résiliation du contrat transmis"): {'Upload Justificatif': 'X', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': 'Upload de la demande de résiliation avec décharge BNA Assurance. Sinon Cx'},
        normalize("Maladie"): {'Upload Justificatif': '', 'Paiement en ligne': 'X', 'Action SI': 'X', 'Détail Action': 'Paiement en ligne delai 7 j si non Cx'},
        normalize("Agence fermée"): {'Upload Justificatif': '', 'Paiement en ligne': 'X', 'Action SI': '', 'Détail Action': "Orienter vers l'agence la plus proche ou paiement en ligne"},
        normalize("Change d'assurance"): {'Upload Justificatif': '', 'Paiement en ligne': '', 'Action SI': '', 'Détail Action': 'Passage Cx'}
    }


def generate_recap_dataframe(df_in: pd.DataFrame, recap_df: pd.DataFrame = None) -> Tuple[pd.DataFrame, list]:
    df = df_in[df_in["LIB_DETAIL"].notna()].copy()
    counts = df["LIB_DETAIL"].value_counts()
    total = counts.sum()
    
    map_dict = get_default_mapping()
    
    if recap_df is not None and not recap_df.empty:
        for _, r in recap_df.iterrows():
            lib = r.get('LIB_DETAIL', '')
            if pd.notna(lib) and normalize(lib) != 'total':
                key = normalize(lib)
                
                def clean_val(v):
                    if pd.isna(v):
                        return ''
                    s = str(v).strip()
                    return '' if s.lower() in ['nan', 'none', ''] else s
                
                map_dict[key] = {
                    'Upload Justificatif': clean_val(r.get('Upload Justificatif')),
                    'Paiement en ligne': clean_val(r.get('Paiement en ligne')),
                    'Action SI': clean_val(r.get('Action SI')),
                    'Détail Action': clean_val(r.get('Détail Action'))
                }
    
    rows = []
    unmapped = []
    
    for lib, nbre in counts.items():
        pct = f"{round((nbre / total) * 100)}%"
        lib_str = str(lib).strip()
        key = normalize(lib_str)
        
        if key in map_dict:
            m = map_dict[key]
            row = {
                "LIB_DETAIL": lib_str,
                "NBRE": nbre,
                "%": pct,
                "Upload Justificatif": m['Upload Justificatif'],
                "Paiement en ligne": m['Paiement en ligne'],
                "Action SI": m['Action SI'],
                "Détail Action": m['Détail Action']
            }
        else:
            unmapped.append(lib_str)
            row = {
                "LIB_DETAIL": lib_str,
                "NBRE": nbre,
                "%": pct,
                "Upload Justificatif": "",
                "Paiement en ligne": "",
                "Action SI": "",
                "Détail Action": ""
            }
        rows.append(row)
    
    rows.append({
        "LIB_DETAIL": "Total",
        "NBRE": total,
        "%": "100%",
        "Upload Justificatif": "",
        "Paiement en ligne": "",
        "Action SI": "",
        "Détail Action": ""
    })
    
    return pd.DataFrame(rows), unmapped


def generate_recap_excel_bytes(input_bytes: bytes) -> Tuple[bytes, list, list]:
    xls = pd.ExcelFile(io.BytesIO(input_bytes))
    sheet_2024 = find_sheet_by_keyword(xls, ['2024'])
    if sheet_2024 is None:
        raise ValueError('Could not find a sheet name containing "2024"')
    
    sheet_recap = find_sheet_by_keyword(xls, ['recap', 'récap'])
    df_in = xls.parse(sheet_2024, dtype=str)
    recap_df = xls.parse(sheet_recap, dtype=str) if sheet_recap else None
    
    df_recap, unmapped = generate_recap_dataframe(df_in, recap_df)
    preview_data = df_recap.to_dict('records')
    
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        df_recap.to_excel(writer, sheet_name='Récap', index=False)
    
    wb = load_workbook(out)
    ws = wb['Récap']
    
    header_fill = PatternFill("solid", fgColor="D9D9D9")
    gray_fill = PatternFill("solid", fgColor="F2F2F2")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )
    bold = Font(bold=True)
    
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = bold
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=7):
        for cell in row:
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center", vertical="center")
    
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=1):
        row[0].alignment = Alignment(horizontal="left", vertical="center")
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=7, max_col=7):
        row[0].alignment = Alignment(horizontal="left", vertical="center")
    
    last = ws.max_row
    for cell in ws[last]:
        cell.font = bold
        cell.fill = gray_fill
    
    ws.column_dimensions['A'].width = 45
    ws.column_dimensions['B'].width = 10
    ws.column_dimensions['C'].width = 8
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 18
    ws.column_dimensions['F'].width = 12
    ws.column_dimensions['G'].width = 80
    
    final = io.BytesIO()
    wb.save(final)
    return final.getvalue(), unmapped, preview_data
