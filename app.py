import streamlit as st
from openpyxl import load_workbook
from io import BytesIO
from numbers import Number
from statistics import mean, median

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

def is_grade_sheet(ws):
    """Identifie un onglet de notes à partir des en-têtes existants."""
    if ws.max_row < 9 or ws.max_column < 8:
        return False

    headers = " ".join(
        str(ws.cell(8, col).value or "") for col in range(5, 9)
    ).lower()
    return any(
        word in headers
        for word in ("النشاطات", "الفرض", "الإختبار", "الاختبار")
    )

def read_grade_rows(ws):
    """Renvoie les lignes avec trois notes valides et le nombre de lignes ignorées."""
    valid_rows = []
    skipped = 0

    for row in range(9, ws.max_row + 1):
        values = [to_number(ws.cell(row, col).value) for col in (5, 6, 7)]
        if any(value is None for value in values):
            if any(ws.cell(row, col).value is not None for col in (1, 2, 3)):
                skipped += 1
            continue

        if any(value < 0 or value > 20 for value in values):
            skipped += 1
            continue

        valid_rows.append((row, values))

    return valid_rows, skipped

def calculate_mean(values):
    evaluation, devoir, composition = values
    return (((evaluation + devoir) / 2) + (composition * 2)) / 3

def analyze_workbook(uploaded_file):
    """Calcule les statistiques des onglets de notes sans modifier le classeur."""
    wb = load_workbook(BytesIO(uploaded_file.getvalue()), read_only=True, data_only=True)
    classes = []

    for ws in wb.worksheets:
        if not is_grade_sheet(ws):
            continue

        rows, skipped = read_grade_rows(ws)
        averages = [calculate_mean(values) for _, values in rows]
        component_averages = (
            [mean(values[index] for _, values in rows) for index in range(3)]
            if rows else []
        )
        distribution = {
            "Moins de 10": sum(value < 10 for value in averages),
            "10 à moins de 12": sum(10 <= value < 12 for value in averages),
            "12 à moins de 14": sum(12 <= value < 14 for value in averages),
            "14 à moins de 16": sum(14 <= value < 16 for value in averages),
            "16 à 20": sum(value >= 16 for value in averages),
        }

        classes.append({
            "name": ws.title,
            "student_count": len(averages),
            "skipped": skipped,
            "average": mean(averages) if averages else None,
            "median": median(averages) if averages else None,
            "lowest": min(averages) if averages else None,
            "highest": max(averages) if averages else None,
            "component_averages": component_averages,
            "distribution": distribution,
        })

    wb.close()
    return classes

def process_workbook(uploaded_file, rules):
    source = BytesIO(uploaded_file.getvalue())
    wb = load_workbook(source)
    changed = 0
    skipped = 0
    details = []

    for ws in wb.worksheets:
        if not is_grade_sheet(ws):
            continue

        valid_rows, sheet_skipped = read_grade_rows(ws)
        skipped += sheet_skipped
        for row, values in valid_rows:
            average = calculate_mean(values)
            ws.cell(row, 8).value = observation_for(average, rules)
            changed += 1

        if valid_rows:
            details.append((ws.title, len(valid_rows)))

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

if uploaded is not None:
    try:
        class_statistics = analyze_workbook(uploaded)
    except Exception as exc:
        class_statistics = None
        st.error(f"Impossible de lire les statistiques de ce classeur : {exc}")

    st.subheader("Statistiques par classe")
    if class_statistics is not None and not class_statistics:
        st.info(
            "Aucun onglet de notes reconnu. Vérifiez que les en-têtes sont en ligne 8 "
            "et que les notes sont en colonnes E, F et G."
        )
    elif class_statistics:
        for class_stats in class_statistics:
            st.markdown(f"### {class_stats['name']}")
            if class_stats["student_count"] == 0:
                st.info("Aucune note complète et valide à afficher pour cette classe.")
                continue

            metrics = st.columns(4)
            metrics[0].metric("Élèves avec notes valides", class_stats["student_count"])
            metrics[1].metric("Moyenne de classe", f"{class_stats['average']:.2f} / 20")
            metrics[2].metric("Médiane", f"{class_stats['median']:.2f} / 20")
            metrics[3].metric(
                "Min. / max.",
                f"{class_stats['lowest']:.2f} / {class_stats['highest']:.2f}",
            )

            chart_columns = st.columns(2)
            with chart_columns[0]:
                st.caption("Répartition des moyennes générales")
                st.bar_chart(
                    {
                        "Tranche de moyenne": list(class_stats["distribution"].keys()),
                        "Nombre d'élèves": list(class_stats["distribution"].values()),
                    },
                    x="Tranche de moyenne",
                    y="Nombre d'élèves",
                    use_container_width=True,
                )
            with chart_columns[1]:
                st.caption("Moyenne par type d'évaluation (/20)")
                st.bar_chart(
                    {
                        "Type d'évaluation": ["Évaluation", "Devoir", "Composition"],
                        "Moyenne": class_stats["component_averages"],
                    },
                    x="Type d'évaluation",
                    y="Moyenne",
                    use_container_width=True,
                )

            if class_stats["skipped"]:
                st.caption(
                    f"{class_stats['skipped']} ligne(s) ignorée(s) "
                    "car une note est manquante ou invalide."
                )

st.caption(
    "Confidentialité : le fichier est traité en mémoire pendant la session. "
    "Cette application ne contient aucune base de données ni fonction d'archivage."
)
