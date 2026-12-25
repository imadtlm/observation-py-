import streamlit as st
from openpyxl import load_workbook
from io import BytesIO
from numbers import Number

st.set_page_config(page_title="Observations des élèves", page_icon="📝", layout="wide")

st.title("Générateur d'observations des élèves")
st.write(
    "Importez un classeur Excel : les observations seront calculées à partir "
    "de la moyenne générale, sans enregistrer durablement le fichier."
)

# Les seuils sont testés du plus élevé au plus faible.
DEFAULT_RULES = [
    (18, "نتائج ممتازة، أحسنت"),
    (16, "نتائج جد مرضية، واصل الاجتهاد"),
    (14, "نتائج جيدة، واصل العمل"),
    (12, "نتائج حسنة، يمكنك تحقيق الأفضل"),
    (10, "نتائج مقبولة، حاول تحسين مستواك"),
    (8, "نتائج ضعيفة، يتطلب الأمر مزيدا من العمل"),
    (5, "نتائج غير كافية، يجب تدارك النقائص"),
    (0, "نتائج متدنية، يستوجب الأمر بذل مجهود كبير"),
]

def to_number(value):
    """Convertit une valeur Excel en nombre; renvoie None si elle est vide/invalide."""
    if value is None or value == "":
        return None
    if isinstance(value, Number):
        return float(value)
    try:
        return float(str(value).strip().replace(",", "."))
    except (TypeError, ValueError):
        return None

def observation_for(mean, rules):
    for threshold, wording in rules:
        if mean >= threshold:
            return wording
    return rules[-1][1]

def process_workbook(uploaded_file, rules):
    source = BytesIO(uploaded_file.getvalue())
    wb = load_workbook(source)
    changed = 0
    skipped = 0
    details = []

    for ws in wb.worksheets:
        # Les modèles transmis comportent les en-têtes en ligne 8
        # et les élèves à partir de la ligne 9.
        if ws.max_row < 9 or ws.max_column < 8:
            continue

        # Vérification légère des intitulés pour éviter de traiter une feuille étrangère.
        headers = " ".join(
            str(ws.cell(8, col).value or "") for col in range(5, 9)
        ).lower()
        if not any(word in headers for word in ("النشاطات", "الفرض", "الإختبار", "الاختبار")):
            # On conserve aussi la compatibilité avec les feuilles ayant les colonnes attendues
            # mais des en-têtes différents : elles seront simplement ignorées.
            continue

        sheet_changed = 0
        for row in range(9, ws.max_row + 1):
            values = [to_number(ws.cell(row, col).value) for col in (5, 6, 7)]

            # Une ligne sans notes complètes n'est pas modifiée.
            if any(value is None for value in values):
                if any(ws.cell(row, col).value is not None for col in (1, 2, 3)):
                    skipped += 1
                continue

            evaluation, devoir, composition = values

            # Contrôle des notes sur 20.
            if any(value < 0 or value > 20 for value in values):
                skipped += 1
                continue

            mean = (((evaluation + devoir) / 2) + (composition * 2)) / 3
            ws.cell(row, 8).value = observation_for(mean, rules)
            changed += 1
            sheet_changed += 1

        if sheet_changed:
            details.append((ws.title, sheet_changed))

    result = BytesIO()
    wb.save(result)
    result.seek(0)
    return result.getvalue(), changed, skipped, details

st.subheader("1. Importer le fichier Excel")
uploaded = st.file_uploader("Choisir un fichier .xlsx", type=["xlsx"])

with st.expander("2. Personnaliser les observations", expanded=False):
    st.caption("Chaque observation s'applique à partir du seuil indiqué, jusqu'au seuil supérieur.")
    rules = []
    for index, (default_threshold, default_text) in enumerate(DEFAULT_RULES):
        c1, c2 = st.columns([1, 4])
        threshold = c1.number_input(
            f"Seuil {index + 1} (/20)",
            min_value=0.0,
            max_value=20.0,
            value=float(default_threshold),
            step=0.5,
            key=f"threshold_{index}",
        )
        wording = c2.text_input(
            f"Observation {index + 1}",
            value=default_text,
            key=f"wording_{index}",
        )
        rules.append((threshold, wording))

    rules = sorted(rules, key=lambda item: item[0], reverse=True)
    if not rules or rules[-1][0] > 0:
        st.warning("Le seuil le plus bas doit être égal à 0 pour couvrir toutes les moyennes.")

if uploaded is not None:
    if st.button("Générer les observations", type="primary"):
        try:
            if rules[-1][0] != 0:
                st.error("Veuillez définir un seuil de 0 pour la dernière catégorie.")
            else:
                output, changed, skipped, details = process_workbook(uploaded, rules)
                st.session_state["output_file"] = output
                st.session_state["output_name"] = uploaded.name.rsplit(".", 1)[0] + "_observations.xlsx"
                st.session_state["changed"] = changed
                st.session_state["skipped"] = skipped
                st.session_state["details"] = details
        except Exception as exc:
            st.error(f"Impossible de traiter ce classeur : {exc}")

if "output_file" in st.session_state:
    st.success(f"Traitement terminé : {st.session_state['changed']} observation(s) générée(s).")
    if st.session_state["skipped"]:
        st.info(
            f"{st.session_state['skipped']} ligne(s) ignorée(s), car une note est absente "
            "ou invalide (hors de l'intervalle 0–20)."
        )
    if st.session_state["details"]:
        st.write("Détail par feuille :")
        st.dataframe(
            [{"Feuille": name, "Observations générées": count}
             for name, count in st.session_state["details"]],
            hide_index=True,
            use_container_width=True,
        )
    st.download_button(
        "Télécharger le fichier Excel traité",
        data=st.session_state["output_file"],
        file_name=st.session_state["output_name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

st.caption(
    "Confidentialité : le fichier est traité en mémoire pendant la session. "
    "Cette application ne contient aucune base de données ni fonction d'archivage."
)
