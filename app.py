import io
import re
import unicodedata
import zipfile
from datetime import datetime

import pandas as pd
import streamlit as st
from pypdf import PdfReader, PdfWriter


st.set_page_config(
    page_title="InformeFusion",
    page_icon="📄",
    layout="wide",
)


BLOCS = {
    "informe_1": "Informe oficial - part 1",
    "informe_2": "Informe oficial - part 2",
    "informe_3": "Informe oficial - part 3",
    "religio": "Informe de Religió",
    "psi": "PSI / Pla de suport individualitzat",
    "observacions": "Observacions escrites",
}

ORDRE_PER_DEFECTE = ["informe_1", "informe_2", "informe_3", "religio", "psi", "observacions"]
PARAULES_IGNORADES = {
    "pdf", "informe", "informes", "oficial", "notes", "nota", "creuetes", "creueta",
    "psi", "pis", "pla", "suport", "individualitzat", "observacions", "observacio",
    "part", "pagina", "pag", "trim", "trimestre", "final", "alumne", "alumna",
    "educacio", "primaria", "classe", "curs", "esfera", "religio", "religion",
}


def normalitza_text(text: str) -> str:
    """Converteix un text a una forma fàcil de comparar."""
    if text is None:
        return ""
    text = str(text).strip().lower()
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = re.sub(r"[^a-z0-9\s]", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def tokens_text(text: str, ignora_generiques: bool = False) -> list[str]:
    """Retorna paraules normalitzades útils per comparar noms."""
    text_norm = normalitza_text(text)
    tokens = [token for token in text_norm.split() if token]
    if ignora_generiques:
        tokens = [t for t in tokens if t not in PARAULES_IGNORADES]
    return tokens


def nom_seguretat_fitxer(text: str) -> str:
    """Neteja el nom final perquè sigui vàlid com a nom de fitxer."""
    text = str(text).strip()
    text = re.sub(r"[\\/:*?\"<>|]", "-", text)
    text = re.sub(r"\s+", " ", text)
    return text[:180]


def llegeix_alumnes(uploaded_file, sense_capcalera=False):
    if uploaded_file is None:
        return None

    nom = uploaded_file.name.lower()
    header = None if sense_capcalera else 0

    if nom.endswith(".csv"):
        return pd.read_csv(uploaded_file, header=header)
    return pd.read_excel(uploaded_file, header=header)


def extreu_nom_alumne(row, mode, columna_nom, columna_cognoms, columna_nom_complet):
    if mode == "Una columna amb nom complet":
        return str(row[columna_nom_complet]).strip()
    nom = str(row[columna_nom]).strip()
    cognoms = str(row[columna_cognoms]).strip()
    return f"{cognoms}, {nom}".strip(", ")


def separa_nom_cognoms(nom_alumne: str):
    """Intenta separar cognoms i nom quan el format és 'Cognoms, Nom'."""
    if "," in str(nom_alumne):
        cognoms, nom = str(nom_alumne).split(",", 1)
        return tokens_text(nom, True), tokens_text(cognoms, True)
    tokens = tokens_text(nom_alumne, True)
    return [], tokens


def prepara_fitxers(files):
    resultat = []
    for f in files or []:
        contingut = f.read()
        nom_original = f.name
        nom_sense_extensio = nom_original.rsplit(".", 1)[0]
        resultat.append({
            "nom_original": nom_original,
            "nom_normalitzat": normalitza_text(nom_sense_extensio),
            "tokens": set(tokens_text(nom_sense_extensio, True)),
            "bytes": contingut,
        })
    return resultat


def puntuacio_coincidencia(nom_alumne, fitxer):
    """
    Retorna una puntuació interna de coincidència.
    No s'ensenya a l'usuari. Serveix per acceptar casos com:
    - 'El Ouahabi Aceituno, Tarek'
    - PDF: 'Tarek El Ouahabi PSI.pdf'
    encara que falti el segon cognom.
    """
    tokens_alumne = set(tokens_text(nom_alumne, True))
    tokens_fitxer = fitxer["tokens"]

    if not tokens_alumne or not tokens_fitxer:
        return 0

    nom_tokens, cognom_tokens = separa_nom_cognoms(nom_alumne)
    nom_tokens = set(nom_tokens)
    cognom_tokens = set(cognom_tokens)

    presents = tokens_alumne & tokens_fitxer
    cobertura = len(presents) / len(tokens_alumne)

    # Cas ideal: totes les parts del nom de l'alumne apareixen al fitxer.
    if tokens_alumne.issubset(tokens_fitxer):
        return 100

    # Format habitual de llistat: cognoms, nom.
    # Accepta nom + algun cognom encara que falti un segon cognom.
    if nom_tokens and cognom_tokens:
        te_nom = bool(nom_tokens & tokens_fitxer)
        cognoms_presents = len(cognom_tokens & tokens_fitxer)
        if te_nom and cognoms_presents >= 1 and len(presents) >= 2:
            return int(80 + min(19, cobertura * 19))

        # També accepta els dos cognoms encara que no aparegui el nom.
        if len(cognom_tokens & tokens_fitxer) >= min(2, len(cognom_tokens)) and len(presents) >= 2:
            return int(70 + min(20, cobertura * 20))

    # Cas general: si coincideixen gairebé totes les parts i com a mínim 2 paraules.
    if len(presents) >= 2 and cobertura >= 0.60:
        return int(60 + min(20, cobertura * 20))

    return 0


def busca_pdf_per_nom(nom_alumne, fitxers):
    """
    Relaciona un PDF amb un alumne segons les parts del nom que apareixen al nom de l'arxiu.
    Prioritza la coincidència completa, però permet que falti algun cognom si hi ha prou seguretat.
    """
    if not fitxers:
        return None, ""

    candidats = []
    for fitxer in fitxers:
        puntuacio = puntuacio_coincidencia(nom_alumne, fitxer)
        if puntuacio > 0:
            tokens_extres = len(fitxer["tokens"] - set(tokens_text(nom_alumne, True)))
            llargada_nom = len(fitxer["nom_normalitzat"])
            candidats.append((puntuacio, -tokens_extres, -llargada_nom, fitxer))

    if not candidats:
        return None, ""

    candidats.sort(key=lambda item: (item[0], item[1], item[2], item[3]["nom_original"]), reverse=True)
    millor = candidats[0][3]

    # Si hi ha més d'una coincidència amb la mateixa força, ho avisem dins del ZIP.
    empatats = [c[3]["nom_original"] for c in candidats[1:] if c[0] == candidats[0][0]]
    if empatats:
        avis = (
            f"Més d'una coincidència possible. S'ha triat {millor['nom_original']}. "
            f"Altres candidats: {', '.join(empatats)}"
        )
        return millor, avis

    return millor, ""


def claus_nom_compacte(nom):
    if "," in nom:
        cognoms, nom_propi = nom.split(",", 1)
        return {"".join(tokens_text(nom_propi + " " + cognoms)),
                "".join(tokens_text(cognoms + " " + nom_propi))}
    return {"".join(tokens_text(nom))}


def assigna_bloc(alumnes, fitxers):
    # Prioritza noms complets, també quan no hi ha espais.
    candidats = [[] for _ in alumnes]
    avisos = ["" for _ in alumnes]
    for fitxer in fitxers:
        compacte = "".join(t for t in tokens_text(fitxer["nom_normalitzat"], True)
                           if not t.isdigit())
        exactes = [i for i, alumne in enumerate(alumnes)
                   if compacte and compacte in claus_nom_compacte(alumne)]
        if not exactes:
            punts = [puntuacio_coincidencia(alumne, fitxer) for alumne in alumnes]
            maxim = max(punts, default=0)
            exactes = [i for i, p in enumerate(punts) if p == maxim and p > 0]
        if len(exactes) == 1:
            candidats[exactes[0]].append(fitxer)
        elif len(exactes) > 1:
            for i in exactes:
                avisos[i] += f"Coincidència ambigua: {fitxer['nom_original']}. "
    resultat = []
    for i, possibles in enumerate(candidats):
        if len(possibles) == 1:
            resultat.append((possibles[0], avisos[i]))
        elif len(possibles) > 1:
            resultat.append((None, avisos[i] + "Diversos PDFs candidats: " +
                             ", ".join(f["nom_original"] for f in possibles)))
        else:
            resultat.append((None, avisos[i]))
    return resultat


def afegeix_pdf(writer, pdf_bytes):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    for page in reader.pages:
        writer.add_page(page)


def construeix_nom_pdf(alumne, titol_base, format_nom_sortida):
    if format_nom_sortida == "Alumne - Document":
        return nom_seguretat_fitxer(f"{alumne} - {titol_base}.pdf")
    if format_nom_sortida == "Document - Alumne":
        return nom_seguretat_fitxer(f"{titol_base} - {alumne}.pdf")
    return nom_seguretat_fitxer(f"{alumne}.pdf")


def genera_zip(taula, ordre, titol_base, format_nom_sortida):
    buffer_zip = io.BytesIO()
    errors = []
    avisos = []
    generats = 0

    with zipfile.ZipFile(buffer_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        for registre in taula:
            writer = PdfWriter()
            afegit = False

            for bloc in ordre:
                fitxer = registre.get(bloc)
                if fitxer is None:
                    continue
                try:
                    afegeix_pdf(writer, fitxer["bytes"])
                    afegit = True
                except Exception as e:
                    errors.append(
                        f"{registre['alumne']}: error llegint {BLOCS.get(bloc, bloc)} "
                        f"({fitxer['nom_original']}): {e}"
                    )

            if afegit:
                pdf_buffer = io.BytesIO()
                writer.write(pdf_buffer)
                nom_final = construeix_nom_pdf(registre["alumne"], titol_base, format_nom_sortida)
                zf.writestr(nom_final, pdf_buffer.getvalue())
                generats += 1
            else:
                errors.append(f"{registre['alumne']}: no s'ha trobat cap PDF per unificar.")

        for registre in taula:
            for bloc in BLOCS:
                avis = registre.get(f"avis_{bloc}")
                if avis:
                    avisos.append(f"{registre['alumne']} - {BLOCS[bloc]}: {avis}")

        contingut_avisos = avisos + errors
        if contingut_avisos:
            zf.writestr("AVISOS.txt", "\n".join(contingut_avisos))

    buffer_zip.seek(0)
    return buffer_zip, generats, contingut_avisos


st.title("📄 InformeFusion")
st.caption("App web elaborada per Daniel Jiménez Gil - Escola Pau Casals (Viladecans)")
st.caption("Unifica informes oficials, Religió, PSI i observacions en un únic PDF per alumne.")

with st.expander("Funcionament i protecció de dades", expanded=True):
    st.write(
        "Aquesta aplicació processa els arxius durant la sessió i genera un ZIP final. "
        "No desa els PDFs en cap carpeta permanent. Tot i així, cal utilitzar-la només en un entorn autoritzat pel centre."
    )

with st.expander("Com s'han de pujar els informes oficials?", expanded=True):
    st.markdown(
        """
        - Si l'informe oficial de notes és **un únic PDF per alumne**, puja aquests PDFs només a **Informe oficial - part 1**.
        - Si l'informe oficial surt dividit en **dos o tres PDFs per alumne**, separa abans els arxius en dues o tres carpetes al teu ordinador:
          - una carpeta amb totes les **parts 1**;
          - una altra carpeta amb totes les **parts 2**;
          - si existeix, una tercera carpeta amb totes les **parts 3**.
        - Després puja cada grup d'arxius al seu apartat corresponent.
        - No barregis les diferents parts en el mateix carregador, perquè l'aplicació no pot saber amb seguretat quin PDF ha d'anar primer.
        - L’informe de Religió, el PSI i les observacions són opcionals: només s'afegiran als alumnes que tinguin un PDF corresponent.
        """
    )

col1, col2 = st.columns([1, 1])

with col1:
    st.subheader("1. Llistat d'alumnes")
    st.markdown(
        """
        **Com ha de ser el llistat d'alumnes?**

        - **Dues columnes (recomanat):** una de nom i una de cognoms, amb els dos cognoms junts a la mateixa cel·la, si en té dos.
        - No utilitzis un llistat que contingui només els noms, sense cognoms.
        - Es recomana una primera fila amb les capçaleres (nom i cognoms). Si no n'hi ha, marca la casella corresponent.
        - Un cop carregat el llistat, selecciona el format i les columnes correctes.
        """
    )
    excel_alumnes = st.file_uploader(
        "Puja un Excel o CSV amb el llistat de la classe",
        type=["xlsx", "xls", "csv"],
    )

    sense_capcalera = st.checkbox(
        "El llistat no té capçalera i la primera fila ja és un alumne",
        value=False,
    )

    df = None
    alumnes = []
    if excel_alumnes:
        try:
            df = llegeix_alumnes(excel_alumnes, sense_capcalera)
            if sense_capcalera:
                df.columns = [f"Columna {i + 1}" for i in range(len(df.columns))]

            st.success("Llistat carregat correctament.")
            st.dataframe(df.head(10), use_container_width=True)

            columnes = list(df.columns)
            mode_nom = st.radio(
                "Com està escrit el nom de l'alumne?",
                ["Una columna amb nom complet", "Una columna de nom i una de cognoms"],
            )

            if mode_nom == "Una columna amb nom complet":
                columna_nom_complet = st.selectbox("Columna amb el nom complet", columnes)
                columna_nom = columna_cognoms = None
            else:
                columna_nom = st.selectbox("Columna del nom", columnes)
                columna_cognoms = st.selectbox("Columna dels cognoms", columnes)
                columna_nom_complet = None

            alumnes = []
            for _, row in df.iterrows():
                alumne = extreu_nom_alumne(
                    row,
                    mode_nom,
                    columna_nom,
                    columna_cognoms,
                    columna_nom_complet,
                )
                if alumne and alumne.lower() != "nan":
                    alumnes.append(alumne)

            st.info(f"Alumnes detectats: {len(alumnes)}")
        except Exception as e:
            st.error(f"No he pogut llegir el llistat: {e}")

with col2:
    st.subheader("2. PDFs")
    zona_pdf, zona_recompte = st.columns([4, 1])
    with zona_pdf:
        pdf_informe_1 = st.file_uploader(
            "Informe oficial - part 1 / notes / creuetes",
            type=["pdf"],
            accept_multiple_files=True,
            help="Sempre s'ha d'omplir aquest apartat. Si l'informe oficial només té un PDF per alumne, puja'l aquí.",
        )
    with zona_recompte:
        if pdf_informe_1:
            st.markdown(f":green[**{len(pdf_informe_1)} {'document' if len(pdf_informe_1) == 1 else 'documents'}**]")
        else:
            st.caption("0 documents")
    zona_pdf, zona_recompte = st.columns([4, 1])
    with zona_pdf:
        pdf_informe_2 = st.file_uploader(
            "Informe oficial - part 2, només si existeix",
            type=["pdf"],
            accept_multiple_files=True,
            help="Només s'ha d'omplir si l'informe oficial de notes surt dividit en dos o tres PDFs per alumne.",
        )
    with zona_recompte:
        if pdf_informe_2:
            st.markdown(f":green[**{len(pdf_informe_2)} {'document' if len(pdf_informe_2) == 1 else 'documents'}**]")
        else:
            st.caption("0 documents")
    zona_pdf, zona_recompte = st.columns([4, 1])
    with zona_pdf:
        pdf_informe_3 = st.file_uploader(
            "Informe oficial - part 3, només si existeix",
            type=["pdf"],
            accept_multiple_files=True,
            help="Només s’ha d’omplir si l’informe oficial surt dividit en tres PDFs per alumne.",
        )
    with zona_recompte:
        if pdf_informe_3:
            st.markdown(f":green[**{len(pdf_informe_3)} {'document' if len(pdf_informe_3) == 1 else 'documents'}**]")
        else:
            st.caption("0 documents")
    zona_pdf, zona_recompte = st.columns([4, 1])
    with zona_pdf:
        pdf_religio = st.file_uploader(
            "Informe de Religió, només si n’hi ha",
            type=["pdf"],
            accept_multiple_files=True,
            help="Puja els informes de Religió dels alumnes que en tinguin.",
        )
    with zona_recompte:
        if pdf_religio:
            st.markdown(f":green[**{len(pdf_religio)} {'document' if len(pdf_religio) == 1 else 'documents'}**]")
        else:
            st.caption("0 documents")
    zona_pdf, zona_recompte = st.columns([4, 1])
    with zona_pdf:
        pdf_psi = st.file_uploader(
            "PSI / Pla de suport individualitzat, només si n'hi ha",
            type=["pdf"],
            accept_multiple_files=True,
            help="Es detecta pel nom de l'arxiu. Pot faltar algun segon cognom si el nom i un cognom coincideixen.",
        )
    with zona_recompte:
        if pdf_psi:
            st.markdown(f":green[**{len(pdf_psi)} {'document' if len(pdf_psi) == 1 else 'documents'}**]")
        else:
            st.caption("0 documents")
    zona_pdf, zona_recompte = st.columns([4, 1])
    with zona_pdf:
        pdf_observacions = st.file_uploader(
            "Observacions escrites (Només tercer trimestre, notes finals)",
            type=["pdf"],
            accept_multiple_files=True,
        )
    with zona_recompte:
        if pdf_observacions:
            st.markdown(f":green[**{len(pdf_observacions)} {'document' if len(pdf_observacions) == 1 else 'documents'}**]")
        else:
            st.caption("0 documents")

st.subheader("3. Configuració")
conf1, conf2 = st.columns([1, 1])
with conf1:
    titol_base = st.text_input("Nom base dels PDFs finals", value="Informe final")
    nom_zip_base = st.text_input("Nom del ZIP final", value="informes_unificats")
with conf2:
    opcions_ordre = list(BLOCS.keys())
    ordre = st.multiselect(
        "Ordre d'unificació",
        options=opcions_ordre,
        default=ORDRE_PER_DEFECTE,
        format_func=lambda codi: BLOCS[codi],
    )
    format_nom_sortida = st.radio(
        "Format del nom dels PDFs finals",
        ["Alumne - Document", "Document - Alumne", "Només alumne"],
        index=0,
        horizontal=True,
    )

st.info(
    "La coincidència es fa pel nom de l'arxiu, també si el nom complet no té espais. L'aplicació prioritza les coincidències completes, "
    "però també accepta casos habituals en què apareixen el nom i un cognom encara que falti un segon cognom."
)

st.subheader("4. Revisió i generació")

if alumnes and ordre:
    fitxers = {
        "informe_1": prepara_fitxers(pdf_informe_1),
        "informe_2": prepara_fitxers(pdf_informe_2),
        "informe_3": prepara_fitxers(pdf_informe_3),
        "religio": prepara_fitxers(pdf_religio),
        "psi": prepara_fitxers(pdf_psi),
        "observacions": prepara_fitxers(pdf_observacions),
    }

    registres = []
    files_revisio = []
    assignacions = {bloc: assigna_bloc(alumnes, fitxers[bloc]) for bloc in BLOCS}
    for i, alumne in enumerate(alumnes):
        registre = {"alumne": alumne}
        fila = {"Alumne": alumne}

        for bloc, etiqueta in BLOCS.items():
            pdf, avis = assignacions[bloc][i]
            registre[bloc] = pdf
            registre[f"avis_{bloc}"] = avis
            fila[etiqueta] = pdf["nom_original"] if pdf else "—"

        registres.append(registre)
        files_revisio.append(fila)

    st.dataframe(pd.DataFrame(files_revisio), use_container_width=True)

    if st.button("Generar ZIP amb els informes unificats", type="primary"):
        zip_buffer, generats, avisos = genera_zip(registres, ordre, titol_base, format_nom_sortida)
        data_actual = datetime.now().strftime("%Y%m%d_%H%M")
        st.success(f"PDFs generats: {generats}")
        if avisos:
            st.warning("Hi ha avisos. També trobaràs un fitxer AVISOS.txt dins del ZIP.")
        st.download_button(
            "Descarregar ZIP",
            data=zip_buffer,
            file_name=nom_seguretat_fitxer(f"{nom_zip_base}_{data_actual}.zip"),
            mime="application/zip",
        )
else:
    st.info("Puja el llistat d'alumnes i selecciona l'ordre per començar.")
