import io
import pandas as pd
from app.transform import generate_recap_excel_bytes, generate_recap_dataframe


def make_sample_workbook_bytes():
    df_2024 = pd.DataFrame({
        'LIB_DETAIL': ['Vente du véhicule', 'Vente du véhicule', 'Client en voyage', 'Refus de paiement']
    })

    df_recap_map = pd.DataFrame([
        {'LIB_DETAIL': 'Vente du véhicule', 'Upload Justificatif': 'X', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': "Upload contrat"},
        {'LIB_DETAIL': 'Client en voyage', 'Upload Justificatif': '', 'Paiement en ligne': 'X', 'Action SI': '', 'Détail Action': "Paiement en ligne"},
        {'LIB_DETAIL': 'Refus de paiement', 'Upload Justificatif': '', 'Paiement en ligne': '', 'Action SI': 'X', 'Détail Action': "Passage Cx"}
    ])

    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        df_2024.to_excel(writer, sheet_name='2024', index=False)
        df_recap_map.to_excel(writer, sheet_name='Récap', index=False)
    return out.getvalue()


def test_generate_recap_bytes_and_contents():
    wb_bytes = make_sample_workbook_bytes()
    out_bytes, unmapped = generate_recap_excel_bytes(wb_bytes)
    assert isinstance(unmapped, list)
    assert len(unmapped) == 0
    xls = pd.ExcelFile(io.BytesIO(out_bytes))
    assert 'Récap' in xls.sheet_names
    df_res = xls.parse('Récap')
    assert df_res.shape[0] == 4
    row_vdv = df_res[df_res['LIB_DETAIL'] == 'Vente du véhicule']
    assert not row_vdv.empty
    assert int(row_vdv.iloc[0]['NBRE']) == 2


def test_generate_recap_dataframe_basic():
    df_in = pd.DataFrame({'LIB_DETAIL': ['A', 'B', 'A', None]})
    df_map = pd.DataFrame([{'LIB_DETAIL': 'A', 'Upload Justificatif': 'X', 'Paiement en ligne': '', 'Action SI': ''}])
    df_recap, unmapped = generate_recap_dataframe(df_in, df_map)
    assert any(df_recap['LIB_DETAIL'] == 'A')
    assert any(df_recap['LIB_DETAIL'] == 'B')
    assert any(df_recap['LIB_DETAIL'] == 'Total')
