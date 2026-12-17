import io
import os
import re
import zipfile
from dataclasses import dataclass, field, replace
from typing import Dict, List, Optional, Set, Tuple
from lxml import etree
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import nsdecls, qn

NBSP = "\u00A0"  # Espace insécable Word
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


@dataclass
class SegmentTexte:
    texte: str
    italique: bool = False
    gras: bool = False
    petites_majuscules: bool = False
    exposant: bool = False
    note_id: Optional[str] = None


@dataclass
class ParagrapheBrut:
    segments: List[SegmentTexte] = field(default_factory=list)
    niveau_titre: int = 0  # 0 = normal, 1 = H1, 2 = H2
    est_liste: bool = False
    est_citation: bool = False

    @property
    def texte_complet(self) -> str:
        return "".join(s.texte for s in self.segments if not s.note_id).strip()


@dataclass
class NoteBasDePage:
    note_id: str
    segments: List[SegmentTexte] = field(default_factory=list)


@dataclass
class DocumentSource:
    paragraphes: List[ParagrapheBrut] = field(default_factory=list)
    notes: Dict[str, NoteBasDePage] = field(default_factory=dict)
    nb_graphiques: int = 0
    avertissements: List[str] = field(default_factory=list)


# 1. EXTRACTION MULTI-FORMATS EN MÉMOIRE VIVE (.docx, .odt, .md, .txt) les autres formats ne sont pas traités

def extraire_document(flux_ou_chemin, extension: str) -> DocumentSource:
    ext = extension.lower()
    if ext == ".docx":
        return _lire_docx_complet(flux_ou_chemin)
    elif ext == ".odt":
        return _lire_odt_xml(flux_ou_chemin)
    elif ext in (".md", ".txt"):
        return _lire_texte_ou_md(flux_ou_chemin, is_md=(ext == ".md"))
    raise ValueError(f"Format non supporté : {ext}. Formats acceptés : .docx, .odt, .md, .txt")


def _w(nom: str) -> str:
    """Nom qualifié WordprocessingML."""
    return f"{{{W_NS}}}{nom}"


def _propriete_active(rPr, nom: str) -> bool:
    """Vrai si la propriété est présente et non désactivée (<w:i w:val="0"/>)."""
    elem = rPr.find(_w(nom)) if rPr is not None else None
    return elem is not None and elem.get(_w("val")) not in ("0", "false", "off")


def _segments_paragraphe(p, notes: Dict[str, NoteBasDePage]) -> List[SegmentTexte]:
    """Lit tous les runs d'un paragraphe, y compris liens hypertextes et insertions suivies."""
    segs: List[SegmentTexte] = []
    for r in p.iter(_w("r")):
        # Ignore les runs d'un autre paragraphe (zones de texte)
        if next(r.iterancestors(_w("p")), None) is not p:
            continue
        rPr = r.find(_w("rPr"))
        ital, gras = _propriete_active(rPr, "i"), _propriete_active(rPr, "b")
        caps = _propriete_active(rPr, "smallCaps")
        va = rPr.find(_w("vertAlign")) if rPr is not None else None
        expo = va is not None and va.get(_w("val")) == "superscript"
        for child in r:
            if child.tag == _w("t") and child.text:
                segs.append(SegmentTexte(child.text, ital, gras, petites_majuscules=caps, exposant=expo))
            elif child.tag in (_w("tab"), _w("br")):
                segs.append(SegmentTexte(" ", italique=ital, gras=gras))
            elif child.tag == _w("noBreakHyphen"):
                segs.append(SegmentTexte("\u2011", italique=ital, gras=gras))
            elif child.tag == _w("footnoteReference"):
                fn_id = child.get(_w("id"))
                if fn_id in notes:
                    segs.append(SegmentTexte("", note_id=fn_id))
    return segs


def _fusionner_segments(segments: List[SegmentTexte]) -> List[SegmentTexte]:
    """Fusionne les segments voisins de même mise en forme (Word fragmente les runs)."""
    resultat: List[SegmentTexte] = []
    for seg in segments:
        prec = resultat[-1] if resultat else None
        if prec and not seg.note_id and not prec.note_id and replace(prec, texte="") == replace(seg, texte=""):
            resultat[-1] = replace(prec, texte=prec.texte + seg.texte)
        else:
            resultat.append(replace(seg))
    return resultat


def _lire_docx_complet(flux_ou_chemin) -> DocumentSource:
    if isinstance(flux_ou_chemin, io.BytesIO):
        flux_ou_chemin.seek(0)
    doc = Document(flux_ou_chemin)
    src = DocumentSource()

    if isinstance(flux_ou_chemin, io.BytesIO):
        flux_ou_chemin.seek(0)

    # Extraction des notes de bas de page depuis word/footnotes.xml
    with zipfile.ZipFile(flux_ou_chemin, "r") as z:
        if "word/footnotes.xml" in z.namelist():
            xml_notes = etree.fromstring(z.read("word/footnotes.xml"))
            for fn in xml_notes.findall(_w("footnote")):
                fn_id = fn.get(_w("id"))
                if fn.get(_w("type")) in ("separator", "continuationSeparator") or fn_id in ("-1", "0"):
                    continue
                segs_note: List[SegmentTexte] = []
                for p in fn.findall(_w("p")):
                    segs_p = _segments_paragraphe(p, {})
                    if segs_note and segs_p:
                        segs_note.append(SegmentTexte(" "))
                    segs_note.extend(segs_p)
                if segs_note:
                    # L'espace qui suit le numéro de note est retiré (il est recréé à l'écriture)
                    segs_note[0].texte = segs_note[0].texte.lstrip()
                    src.notes[fn_id] = NoteBasDePage(note_id=fn_id, segments=_fusionner_segments(segs_note))

    if doc.tables:
        src.avertissements.append(f"{len(doc.tables)} tableau(x) non repris : à réinsérer manuellement.")

    # Extraction des paragraphes, runs et appels de notes
    for p in doc.paragraphs:
        if p._element.findall(f".//{{{W_NS}}}drawing") or p._element.findall(f".//{{{W_NS}}}pict"):
            src.nb_graphiques += 1

        niveau = 0
        st_name = p.style.name if p.style else ""
        # Niveau 1 de Word = titre de l'article ; 2 = partie ; 3 = sous-partie
        if st_name.startswith(("Heading 3", "Titre 3")):
            niveau = 2
        elif st_name.startswith(("Heading 1", "Titre 1", "Heading 2", "Titre 2")):
            niveau = 1

        est_liste = "List" in st_name or "Liste" in st_name or p._element.find(f".//{{{W_NS}}}numPr") is not None
        est_citation = "Quote" in st_name or "Citation" in st_name

        segs = _fusionner_segments(_segments_paragraphe(p._element, src.notes))

        p_brut = ParagrapheBrut(
            segments=segs, niveau_titre=niveau, est_liste=est_liste, est_citation=est_citation
        )
        if p_brut.texte_complet or any(s.note_id for s in segs):
            src.paragraphes.append(p_brut)

    return src


def _lire_odt_xml(flux_ou_chemin) -> DocumentSource:
    """Parseur ODT natif via zipfile + lxml (sans dépendance externe odfpy)."""
    if isinstance(flux_ou_chemin, io.BytesIO):
        flux_ou_chemin.seek(0)

    src = DocumentSource()
    ns = {
        "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
        "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
        "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
        "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
        "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    }

    with zipfile.ZipFile(flux_ou_chemin, "r") as z:
        if "content.xml" not in z.namelist():
            raise ValueError("Fichier .odt invalide : content.xml introuvable.")
        root = etree.fromstring(z.read("content.xml"))

    styles_italiques, styles_gras = set(), set()
    for st in root.findall(".//style:style", namespaces=ns):
        nom = st.get(f"{{{ns['style']}}}name")
        t_props = st.find("style:text-properties", namespaces=ns)
        if t_props is not None:
            if t_props.get(f"{{{ns['fo']}}}font-style") == "italic":
                styles_italiques.add(nom)
            if t_props.get(f"{{{ns['fo']}}}font-weight") == "bold":
                styles_gras.add(nom)

    compteur_notes = 1

    def _parcourir_noeud(elem, segs_cibles: List[SegmentTexte], ital=False, gras=False):
        nonlocal compteur_notes
        if elem.text:
            segs_cibles.append(SegmentTexte(elem.text, italique=ital, gras=gras))

        for child in elem:
            tag = etree.QName(child).localname
            if tag == "span":
                st_name = child.get(f"{{{ns['text']}}}style-name")
                _parcourir_noeud(
                    child,
                    segs_cibles,
                    ital=(ital or st_name in styles_italiques),
                    gras=(gras or st_name in styles_gras),
                )
            elif tag == "s":
                nb_esp = int(child.get(f"{{{ns['text']}}}c") or 1)
                segs_cibles.append(SegmentTexte(" " * nb_esp, italique=ital, gras=gras))
            elif tag == "tab":
                segs_cibles.append(SegmentTexte(" ", italique=ital, gras=gras))
            elif tag == "note" and child.get(f"{{{ns['text']}}}note-class") == "footnote":
                nid = str(compteur_notes)
                compteur_notes += 1
                segs_note = []
                body = child.find("text:note-body", namespaces=ns)
                if body is not None:
                    for p_note in body:
                        _parcourir_noeud(p_note, segs_note)
                if segs_note:
                    src.notes[nid] = NoteBasDePage(note_id=nid, segments=segs_note)
                    segs_cibles.append(SegmentTexte("", note_id=nid))
            elif tag == "frame":
                src.nb_graphiques += 1
            else:
                _parcourir_noeud(child, segs_cibles, ital=ital, gras=gras)

            if child.tail:
                segs_cibles.append(SegmentTexte(child.tail, italique=ital, gras=gras))

    office_text = root.find(".//office:body/office:text", namespaces=ns)
    if office_text is not None:
        for elem in office_text:
            tag = etree.QName(elem).localname
            if tag in ("p", "h"):
                niveau = int(elem.get(f"{{{ns['text']}}}outline-level") or 0) if tag == "h" else 0
                st_name = elem.get(f"{{{ns['text']}}}style-name") or ""
                segs = []
                _parcourir_noeud(
                    elem,
                    segs,
                    ital=(st_name in styles_italiques),
                    gras=(st_name in styles_gras),
                )
                p_brut = ParagrapheBrut(segments=_fusionner_segments(segs), niveau_titre=niveau)
                if p_brut.texte_complet or any(s.note_id for s in segs):
                    src.paragraphes.append(p_brut)

    return src


def _lire_texte_ou_md(flux_ou_chemin, is_md: bool) -> DocumentSource:
    src = DocumentSource()
    if isinstance(flux_ou_chemin, io.BytesIO):
        donnees = flux_ou_chemin.getvalue()
    else:
        with open(flux_ou_chemin, "rb") as f:
            donnees = f.read()
    try:
        texte = donnees.decode("utf-8-sig")  # gère aussi le BOM
    except UnicodeDecodeError:
        texte = donnees.decode("cp1252")
        src.avertissements.append("Fichier non UTF-8 : lu en Windows-1252, vérifier les accents.")
    lignes = texte.splitlines()

    lignes_corps = []
    for ligne in lignes:
        m_note = re.match(r"^\[\^([^\]]+)\]:\s*(.+)$", ligne.strip())
        if m_note and is_md:
            nid, contenu = m_note.group(1), m_note.group(2)
            src.notes[nid] = NoteBasDePage(note_id=nid, segments=[SegmentTexte(contenu)])
        else:
            lignes_corps.append(ligne)

    for ligne in lignes_corps:
        ligne = ligne.strip()
        if not ligne:
            continue
        niveau = 0
        est_liste = False
        est_citation = False

        if is_md:
            if ligne.startswith("## "):
                niveau = 1
                ligne = ligne[3:].strip()
            elif ligne.startswith("### "):
                niveau = 2
                ligne = ligne[4:].strip()
            elif ligne.startswith("# "):
                niveau = 1
                ligne = ligne[2:].strip()
            elif ligne.startswith("> "):
                est_citation = True
                ligne = ligne[2:].strip()
            elif re.match(r"^[-–*]\s+", ligne):
                est_liste = True
                ligne = re.sub(r"^[-–*]\s+", "", ligne)

            segs = []
            tokens = re.split(r"(\[\^[^\]]+\]|\*\*[^*]+\*\*|\*[^*]+\*)", ligne)
            for tok in tokens:
                if not tok:
                    continue
                if tok.startswith("[^") and tok.endswith("]"):
                    nid = tok[2:-1]
                    if nid in src.notes:
                        segs.append(SegmentTexte("", note_id=nid))
                elif tok.startswith("**") and tok.endswith("**"):
                    segs.append(SegmentTexte(tok[2:-2], gras=True))
                elif tok.startswith("*") and tok.endswith("*"):
                    segs.append(SegmentTexte(tok[1:-1], italique=True))
                else:
                    segs.append(SegmentTexte(tok))
            src.paragraphes.append(
                ParagrapheBrut(
                    segments=segs, niveau_titre=niveau, est_liste=est_liste, est_citation=est_citation
                )
            )
        else:
            src.paragraphes.append(ParagrapheBrut(segments=[SegmentTexte(ligne)]))

    return src


# 2. Passage au nettoyage typographique des documents précédemment normalisés. On a associé à chaque paragraphe son type avant.

MOIS_FR = r"(?:janvier|février|mars|avril|mai|juin|juillet|août|septembre|octobre|novembre|décembre)"


def _est_anglais(texte: str) -> bool:
    """Heuristique : mots-outils anglais présents et aucun mot-outil français."""
    mots = set(re.findall(r"[a-zàâéèêîôûç]+", texte.lower()))
    return bool(mots & {"the", "of", "and", "is", "on", "for", "to", "an", "with", "how", "what"}) and not (
        mots & {"le", "la", "les", "de", "des", "du", "et", "une", "est", "pour", "dans"}
    )


def nettoyer_typographie_fr(texte: str, lier_noms: bool = True) -> str:
    """Applique l'intégralité des règles typographiques françaises de la charte RCE."""
    if not texte:
        return texte

    # Suppression des césures conditionnelles (Pages/LibreOffice) et doubles espaces
    texte = texte.replace("\u00AD", "")
    texte = re.sub(r"[ \t]{2,}", " ", texte)

    # Protéger les URLs avant d'insérer les espaces insécables devant ':'
    urls = []
    def _masquer_url(m):
        urls.append(m.group(0))
        return f"__URL_{len(urls)-1}__"
    # Les numéros de page sont protégés comme les URL (p. 1031 sans séparateur)
    texte = re.sub(r"https?://[^\s,);]+|(?<=\bp\.)\s*\d+(?:[-–]\d+)?", _masquer_url, texte)

    # Apostrophes typographiques et tiret d'incise saisi avec un trait d'union
    texte = re.sub(r"(?<=\w)'", "’", texte)
    texte = re.sub(r"(?<=[^\d\s]) - (?=[^\d\s])", " – ", texte)

    # Ponctuation double (; : ! ?) et symboles d'unité (% € £ $) -> espace insécable avant
    texte = re.sub(r"(?<!\d)\s*([;:!?]+)|(?<=\d)\s*([;!?]+|:(?!\d))", lambda m: NBSP + (m.group(1) or m.group(2)), texte)
    texte = re.sub(r"(?<=\d)\s*([%€£$])", rf"{NBSP}\1", texte)

    # Guillemets français (« et ») avec espaces insécables intérieures (y compris sur titres/citations EN)
    texte = re.sub(r'["“]([^"”]+)["”]', rf"«{NBSP}\1{NBSP}»", texte)
    texte = re.sub(r"«\s*", f"«{NBSP}", texte)
    texte = re.sub(r"\s*»", f"{NBSP}»", texte)

    # Tirets : remplacement des cadratins (—) par demi-cadratins (–)
    # Incises entourées d'espaces insécables (éludé si suivi d'un point)
    texte = texte.replace("—", "–")
    texte = re.sub(r"\s+–\s+", rf"{NBSP}–{NBSP}", texte)
    texte = re.sub(r"\s+–([,.;:])", rf"{NBSP}–\1", texte)

    # Points de suspension et "etc." (jamais suivi de …, toujours précédé d'une virgule)
    texte = texte.replace("...", "…")
    texte = re.sub(r"\betc\.?\s*…+", "etc.", texte, flags=re.IGNORECASE)
    texte = re.sub(r"([^,\s(])\s+etc\.", r"\1, etc.", texte, flags=re.IGNORECASE)

    # Nombres >= 1 000 (séparateur de milliers insécable, hors années 1500-2099)
    def _formater_nombre(m):
        num = m.group(0)
        if num.startswith("0") or len(num) == 4 and num[:2] in ("15", "16", "17", "18", "19", "20"):
            return num
        return f"{int(num):,}".replace(",", NBSP)

    texte = re.sub(r"(?<![\w./-])\d{4,}(?![\w/-]|\.\d)", _formater_nombre, texte)

    # Dates et heures
    texte = re.sub(
        rf"\b(\d{{1,2}}(?:er)?)\s+({MOIS_FR})\s+(\d{{4}})\b",
        rf"\1{NBSP}\2{NBSP}\3",
        texte,
        flags=re.IGNORECASE,
    )
    texte = re.sub(rf"\b(\d{{1,2}}(?:er)?)\s+({MOIS_FR})\b", rf"\1{NBSP}\2", texte, flags=re.IGNORECASE)
    texte = re.sub(rf"\b(années)\s+(\d{{4}})\b", rf"\1{NBSP}\2", texte, flags=re.IGNORECASE)
    texte = re.sub(r"\b(Mai)\s+(68)\b", rf"\1{NBSP}\2", texte)
    # Heures en chiffres sans espaces : 20h, 13h12
    texte = re.sub(r"\b(\d{1,2})\s*h(?:\s*(\d{2}))?\b", r"\1h\2", texte)

    # Références bibliographiques et abréviations (vol., n°, p., et al., et)
    texte = re.sub(r"\bVol\.\s*", f"vol.{NBSP}", texte)
    texte = re.sub(r"\bN°\s*", f"n°{NBSP}", texte)
    texte = re.sub(r"\b(?:P\.|pp\.?)\s*(?=\d)", f"p.{NBSP}", texte)
    texte = re.sub(r"\b(vol\.|n°|p\.)\s*(\d+|[ivxlcdm]+\b)", rf"\1{NBSP}\2", texte, flags=re.IGNORECASE)
    texte = re.sub(r"\bet\s+al\.", f"et{NBSP}al.", texte, flags=re.IGNORECASE)
    # Remplacer "&" par "et" dans les citations entre parenthèses
    texte = re.sub(r"\(([^)]+?)\s+&\s+([^)]+?)\)", r"(\1 et \2)", texte)

    # Majuscules accentuées et conventions lexicales RCE
    texte = re.sub(r"(^\s*|[.!?»]\s+)A\s+(?!priori\b|posteriori\b|contrario\b|fortiori\b|minima\b)(?=[a-zàâéèêîôûç])", r"\1À ", texte)
    texte = re.sub(r"\bEtat(-providence)?\b", r"État\1", texte)
    texte = re.sub(r"\bInternet\b", "internet", texte)
    texte = re.sub(r"\bministère de l['’]Education nationale\b", "ministère de l’Éducation nationale", texte)
    texte = re.sub(r"\bministère de l['’]Enseignement Supérieur\b", "ministère de l’Enseignement supérieur", texte)
    texte = re.sub(r"\bplate-forme(s?)\b", r"plateforme\1", texte, flags=re.IGNORECASE)
    texte = re.sub(r"\bporte-feuille(s?)\b", r"portefeuille\1", texte, flags=re.IGNORECASE)
    texte = re.sub(r"\bnéo-classique(s?)\b", r"néoclassique\1", texte, flags=re.IGNORECASE)

    # Espace insécable entre Prénom et Nom (ex: Sarah Abdelnour, John Stuart Mill)
    mots_outils = {
        "Le", "La", "Les", "Un", "Une", "Des", "Du", "De", "En", "Dans", "Sur", "Sous",
        "Pour", "Par", "Avec", "Sans", "Mais", "Ou", "Et", "Donc", "Or", "Ni", "Car",
        "Ce", "Cette", "Ces", "Son", "Sa", "Ses", "Notre", "Votre", "Leur", "Au", "Aux",
        "État", "France", "Paris", "Europe", "Union", "Cour", "Nations", "Mai", "Cependant", "Pourtant", "Ainsi", "Selon",
        "Comme", "Depuis", "Après", "Avant", "Enfin", "Puis", "Chez", "Entre", "Si", "Quand",
    }
    # Le second mot n'est pas consommé, pour traiter les noms en trois parties
    mot = r"[A-ZÉÀÈÊÎÔÛÇ][a-zàâäéèêëïîôöùûüç-]+"

    def _lier_prenom_nom(m):
        if m.group(1) in mots_outils or m.group(3) in mots_outils:
            return m.group(0)
        return f"{m.group(1)}{NBSP}"

    if lier_noms and not _est_anglais(texte):
        texte = re.sub(rf"\b({mot})(\s+)(?=({mot})\b)", _lier_prenom_nom, texte)

    # Citations « Nom, Nom et Nom, année » : le groupe reste solidaire
    if lier_noms:
        nom = r"(?:La[\s\u00A0])?[A-ZÉ][a-zàâäéèêëïîôöùûüç-]+"
        texte = re.sub(
            rf"\b{nom}(?:(?:,\s+|\s+et\s+){nom})*(?:\s+et\s+al\.)?,\s+(?=(?:19|20)\d\d\b)",
            lambda m: re.sub(r"\s+", NBSP, m.group(0)),
            texte,
        )

    # Initiale + nom (R. Coase, D. L. Chen), sans lier une fin de phrase (« option A. Le »)
    texte = re.sub(
        r"(?<!\w)([A-ZÉ]\.)\s+(?!(?:Le|La|Les|Il|Elle|Ce|Cette|Ces|En|Dans|The|In|This)\b)(?=[A-ZÉ])",
        rf"\1{NBSP}",
        texte,
    )
    # Particules de noms en milieu de phrase (La Porta, Van Parijs) et villes en « New »
    if lier_noms:
        texte = re.sub(r"(?<=[\w,;(] )(La|Le|Van|Von)\s+(?=[A-ZÉ][a-zé])", rf"\1{NBSP}", texte)
    texte = re.sub(r"\bNew\s+(?=York|Haven|Delhi|Jersey)", f"New{NBSP}", texte)

    # Les titres anglais gardent leur ponctuation sans espace
    def _ponctuation_en(t: str) -> str:
        return re.sub(rf"{NBSP}([;:!?])", r"\1", t) if _est_anglais(t) else t

    texte = re.sub(r"«[^»]*»", lambda m: _ponctuation_en(m.group(0)), texte)
    texte = _ponctuation_en(texte)

    for i, u in enumerate(urls):
        u = re.sub(r"^\s+", NBSP, u)  # p.<espace insécable>1031
        texte = texte.replace(f"__URL_{i}__", u)

    return texte


def nettoyer_typographie_en(texte: str) -> str:
    """Règles anglaises (Abstract) : guillemets anglais “...”, pas d'espace avant ponctuation."""
    if not texte:
        return texte
    texte = texte.replace("\u00AD", "")
    texte = re.sub(r"[ \t]{2,}", " ", texte)
    texte = re.sub(r"(?<=\w)'", "’", texte)
    texte = re.sub(r"\s+([;:!?])", r"\1", texte)
    texte = re.sub(r'«\s*([^»]+?)\s*»', r"“\1”", texte)
    texte = re.sub(r'"([^"]+)"', r"“\1”", texte)
    return texte


def _apparier_guillemets(segments: List[SegmentTexte], ouvrant: str, fermant: str) -> None:
    """Convertit les guillemets droits même si la paire est répartie sur plusieurs segments."""
    total = sum(x.texte.count('"') for x in segments)
    if not total or total % 2:
        return  # paire incomplète : on ne devine pas
    rang = 0
    for seg in segments:
        morceaux = seg.texte.split('"')
        texte = morceaux[0]
        for morceau in morceaux[1:]:
            texte += (ouvrant if rang % 2 == 0 else fermant) + morceau
            rang += 1
        seg.texte = texte


def _lier_noms_entre_segments(segments: List[SegmentTexte]) -> None:
    """Espace insécable quand un nom est coupé par un changement de mise en forme."""
    for prec, suiv in zip(segments, segments[1:]):
        if prec.note_id or suiv.note_id or not prec.texte.endswith(" "):
            continue
        initiale = re.search(r"(?<![\w-])[A-ZÉ]\. $", prec.texte) and re.match(r"[A-ZÉ]", suiv.texte)
        # Prénom suivi d'un patronyme en petites majuscules
        prenom = suiv.petites_majuscules and re.search(r"\b[A-ZÉ][a-zàâéèêëîïôûç-]+ $", prec.texte)
        if initiale or prenom:
            prec.texte = prec.texte[:-1] + NBSP


def appliquer_enrichissements_segments(seg: SegmentTexte) -> List[SegmentTexte]:
    """
    Applique les enrichissements typographiques RCE :
    - Siècles en chiffres romains minuscules en petites majuscules + 'e'/'er' en exposant
    - 'et al.' en italique (sans déborder sur la virgule ou l'espace)
    """
    if seg.note_id or not seg.texte:
        return [seg]

    motif_siecle = re.compile(
        r"\b(xxi|xx|xix|xviii|xvii|xvi|xv|xiv|xiii|xii|xi|x|ix|viii|vii|vi|v|iv|iii|ii|i|21|20|1[0-9]|[1-9])(?:ème|eme|er|e)?\s+(siècles?)\b",
        flags=re.IGNORECASE,
    )
    romains = "i ii iii iv v vi vii viii ix x xi xii xiii xiv xv xvi xvii xviii xix xx xxi".split()
    conv_arabes = {str(n): r for n, r in enumerate(romains, start=1)}

    intermediaire: List[SegmentTexte] = []
    pos = 0
    for m in motif_siecle.finditer(seg.texte):
        if m.start() > pos:
            intermediaire.append(replace(seg, texte=seg.texte[pos : m.start()]))
        num_brut = m.group(1).lower()
        romain = conv_arabes.get(num_brut, num_brut)
        suffixe = "er" if romain == "i" else "e"
        mot_siecle = m.group(2)

        intermediaire.append(SegmentTexte(romain, seg.italique, seg.gras, petites_majuscules=True))
        intermediaire.append(SegmentTexte(suffixe, seg.italique, seg.gras, exposant=True))
        intermediaire.append(SegmentTexte(f"{NBSP}{mot_siecle}", seg.italique, seg.gras))
        pos = m.end()

    if pos < len(seg.texte):
        intermediaire.append(replace(seg, texte=seg.texte[pos:]))

    final: List[SegmentTexte] = []
    motif_italiques_auto = re.compile(
        rf"et{NBSP}al\.",
        flags=re.IGNORECASE,
    )
    for s in intermediaire:
        if s.petites_majuscules or s.exposant:
            final.append(s)
            continue
        p2 = 0
        for m in motif_italiques_auto.finditer(s.texte):
            if m.start() > p2:
                final.append(replace(s, texte=s.texte[p2 : m.start()]))
            expr = f"et{NBSP}al."
            final.append(replace(s, texte=expr, italique=True))
            p2 = m.end()
        if p2 < len(s.texte):
            final.append(replace(s, texte=s.texte[p2:]))

    return final


# 3. On essaye ici d'appliquer les règles pour la bibliographie même s'il y a peut d'espoir que l'automatisation fonctionne bien

def _formater_auteurs(partie: str) -> List[SegmentTexte]:
    """Met en petites majuscules les noms, pas les initiales, liaisons ni mentions (dir.)."""
    neutre = r"(\s*,\s*|\s*\bet\b\s*(?:al\.)?|\s*\((?:éds?|dirs?|réals?)\.\)|(?<![\w-])(?:[A-ZÉ]\.[\s-]*)+|\s+(?=[A-ZÉ]\.))"
    partie = re.sub(r"(?<=\.)[ \t]+(?=[A-ZÉ])", NBSP, partie)
    partie = re.sub(r"(?<=\w)(?<!\bet)[ \t]+(?=[A-ZÉ]\.)", NBSP, partie)
    partie = re.sub(r"\bLa Porta\b", f"La{NBSP}Porta", partie)
    return [
        SegmentTexte(m, petites_majuscules=not (re.fullmatch(neutre, m) or not m.strip()))
        for m in re.split(neutre, partie)
        if m
    ]


def formater_reference_biblio(segments: List[SegmentTexte], alertes: List[str]) -> List[SegmentTexte]:
    """
    Formate chaque entrée bibliographique selon les conventions RCE :
    - Noms, initiales et organismes en petites majuscules avec espaces insécables
    - 'et' et '(éds.)' / '(dir.)' / '(réals.)' en minuscules normales
    - 'in' en italique pour les chapitres d'ouvrages
    - Guillemets simples ‘...’ à l'intérieur d'un titre entre « ... »
    - Espace insécable avant les URLs (URL :\u00A0https://...)
    - Vérification d'inversion potentielle entre vol. et n°
    """
    texte_total = "".join(s.texte for s in segments)

    # Alerte si n° > vol. (inversion fréquente sur Cairn/revues anglo-saxonnes)
    m_vol_num = re.search(r"vol\.\s*(\d+)\s*,\s*n°\s*(\d+)", texte_total, flags=re.IGNORECASE)
    if m_vol_num:
        v_val, n_val = int(m_vol_num.group(1)), int(m_vol_num.group(2))
        if n_val > v_val and n_val > 12:
            alertes.append(
                f"Vérifier l'ordre vol./n° dans « {texte_total[:55]}... » : vol. {v_val}, n° {n_val} (inversion fréquente sur Cairn)."
            )

    match_split = re.search(r"(\s*\(\d{4}(?:,\s*\d{4})?\)\s*,|\s*,\s*«)", texte_total)
    if not match_split:
        return [
            replace(s, texte=nettoyer_typographie_fr(s.texte, lier_noms=False))
            for s in segments
        ]

    idx_coupure = match_split.start()
    partie_auteurs = texte_total[:idx_coupure]

    # Normaliser "&" ou ", et" entre auteurs en " et "
    partie_auteurs = re.sub(r"\s*&\s*", " et ", partie_auteurs)
    partie_auteurs = re.sub(r",\s+et\s+", " et ", partie_auteurs)

    resultats: List[SegmentTexte] = _formater_auteurs(partie_auteurs)

    pos_courante = 0
    for s in segments:
        fin_seg = pos_courante + len(s.texte)
        if s.note_id:
            resultats.append(s)
            continue
        if fin_seg > idx_coupure:
            debut_local = max(0, idx_coupure - pos_courante)
            morceau = nettoyer_typographie_fr(s.texte[debut_local:], lier_noms=False)
            morceau = re.sub(rf"URL{NBSP}:\s*", f"URL{NBSP}:{NBSP}", morceau)
            # Guillemets simples dans un titre, sans toucher aux apostrophes (l’État)
            morceau = re.sub(
                r"«[^»]*»",
                lambda m: re.sub(r"(?<!\w)['’](?=\w)(.+?)(?<=[\w.!?])['’](?!\w)", r"‘\1’", m.group(0)),
                morceau,
            )

            parts_in = re.split(r"((?<=,\s)in\s+)", morceau)
            for p_in in parts_in:
                if not p_in:
                    continue
                if re.fullmatch(r"in\s+", p_in):
                    resultats.append(SegmentTexte("in ", italique=True, gras=s.gras))
                    continue
                # Directeurs d'ouvrage cités après « in »
                m_dir = re.match(r"(.+?)(\s*\((?:éds?|dirs?)\.\).*)", p_in, flags=re.DOTALL)
                if m_dir and resultats and resultats[-1].texte == "in ":
                    resultats.extend(_formater_auteurs(m_dir.group(1)))
                    p_in = m_dir.group(2)
                resultats.append(replace(s, texte=p_in))
        pos_courante = fin_seg

    return resultats


# 4. Gestion des notes de bas de page même si là encore l'automatisation risque d'être compliquée notamment avec la détection

def _initialiser_footnotes_part(doc_rce: Document):
    main_part = doc_rce.part
    for rel in main_part.rels.values():
        if "footnotes" in rel.reltype:
            return rel.target_part

    xml_init = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<w:footnotes {nsdecls("w")}>'
        f'<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
        f'<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
        f"</w:footnotes>"
    ).encode("utf-8")

    part = Part(
        PackURI("/word/footnotes.xml"),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
        xml_init,
        main_part.package,
    )
    main_part.relate_to(
        part, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
    )
    return part


def _ajouter_note_bas_de_page(
    paragraphe_word,
    note: NoteBasDePage,
    nouvel_id: int,
    footnotes_part,
    style_note: str = "Notesdebasdepage",
):
    """
    Insère l'appel de note en exposant dans le corps du texte, et écrit la note
    en bas de page au style 'Notes de bas de page' (chiffre SANS exposant + espace simple + point final).
    """
    r_ref = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    vertAlign = OxmlElement("w:vertAlign")
    vertAlign.set(qn("w:val"), "superscript")
    rPr.append(vertAlign)
    r_ref.append(rPr)
    root = etree.fromstring(footnotes_part.blob)
    # Identifiant unique, même si le modèle contient déjà des notes
    id_xml = max([int(f.get(_w("id"))) for f in root.findall(_w("footnote"))] + [0]) + 1

    fn_ref = OxmlElement("w:footnoteReference")
    fn_ref.set(qn("w:id"), str(id_xml))
    r_ref.append(fn_ref)
    paragraphe_word._p.append(r_ref)

    fn_elem = etree.SubElement(root, f"{{{W_NS}}}footnote")
    fn_elem.set(f"{{{W_NS}}}id", str(id_xml))

    p_fn = etree.SubElement(fn_elem, f"{{{W_NS}}}p")
    pPr = etree.SubElement(p_fn, f"{{{W_NS}}}pPr")
    pStyle = etree.SubElement(pPr, f"{{{W_NS}}}pStyle")
    pStyle.set(f"{{{W_NS}}}val", style_note)

    # Chiffre de note NON en exposant + simple espace
    r_num = etree.SubElement(p_fn, f"{{{W_NS}}}r")
    t_num = etree.SubElement(r_num, f"{{{W_NS}}}t")
    t_num.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t_num.text = f"{nouvel_id} "

    segs_nettoyes: List[SegmentTexte] = []
    for s in note.segments:
        s_clean = replace(s, texte=nettoyer_typographie_fr(s.texte))
        segs_nettoyes.extend(appliquer_enrichissements_segments(s_clean))

    if segs_nettoyes:
        dernier_txt = segs_nettoyes[-1].texte.rstrip()
        if dernier_txt and not dernier_txt.endswith((".", "!", "?", "»")):
            segs_nettoyes[-1].texte = dernier_txt + "."

    for s in segs_nettoyes:
        r = etree.SubElement(p_fn, f"{{{W_NS}}}r")
        rPr = etree.SubElement(r, f"{{{W_NS}}}rPr")
        if s.italique:
            etree.SubElement(rPr, f"{{{W_NS}}}i")
        if s.gras:
            etree.SubElement(rPr, f"{{{W_NS}}}b")
        if s.petites_majuscules:
            etree.SubElement(rPr, f"{{{W_NS}}}smallCaps")
        if s.exposant:
            va = etree.SubElement(rPr, f"{{{W_NS}}}vertAlign")
            va.set(qn("w:val"), "superscript")
        t = etree.SubElement(r, f"{{{W_NS}}}t")
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = s.texte

    footnotes_part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _reordonner_appel_note_avant_ponctuation(segments: List[SegmentTexte]) -> List[SegmentTexte]:
    """Place l'appel de note avant l'éventuel signe de ponctuation ou guillemet fermant."""
    resultat = list(segments)
    i = 0
    while i + 1 < len(resultat):
        i += 1
        if resultat[i].note_id:
            prev_txt = resultat[i - 1].texte
            m = re.search(rf"({NBSP}?[».,;:!?]+)$", prev_txt)
            if m:
                ponct = m.group(1)
                # La ponctuation déplacée conserve sa mise en forme d'origine
                resultat.insert(i + 1, replace(resultat[i - 1], texte=ponct))
                resultat[i - 1] = replace(resultat[i - 1], texte=prev_txt[: -len(ponct)])
    return resultat


# 5. génération finale du document en style RCE et anonymisation du relecteur et contrôle de la correspondance en nombre de signes + contrôle des anomalies possibles

NOM_AUTEUR = r"(?:La[\s\u00A0])?[A-ZÉÀÈÊÎÔÛÇ][a-zàâäéèêëïîôöùûüç]+(?:-(?:de-)?[A-ZÉ][a-zàâäéèêëïîôöùûüç]+)*"


def _extraire_citations(texte: str) -> Set[Tuple[Tuple[str, ...], str]]:
    """Retourne les couples (noms cités, année)."""
    liaison = r"(?:\s*,\s*|\s+et\s+|\s*&\s*)"
    motif = rf"\b({NOM_AUTEUR}(?:{liaison}{NOM_AUTEUR})*)(?:\s+et\s+al\.)?[\s,(]+((?:19|20)\d{{2}})\b"
    exclus = {"en", "depuis", "mai", "janvier", "février", "mars", "avril", "juin", "juillet",
              "août", "septembre", "octobre", "novembre", "décembre"}
    citations = set()
    for m in re.finditer(motif, texte):
        noms = tuple(
            n.replace(NBSP, " ").lower()
            for n in re.findall(NOM_AUTEUR, m.group(1))
            if n.lower() not in exclus
        )
        if noms:
            citations.add((noms, m.group(2)))
    return citations


def generer_document_rce(
    flux_ou_chemin_entree,
    chemin_modele: str,
    flux_ou_chemin_sortie,
    extension: str,
    type_papier: str = "Article",
) -> Tuple[int, List[str]]:
    """
    Formate le document selon la feuille de style RCE ('Article', 'Encadré', 'Entretien'),
    anonymise les propriétés Word et retourne (total_signes, liste_alertes).
    """
    src = extraire_document(flux_ou_chemin_entree, extension)
    doc_rce = Document(chemin_modele)

    for p in list(doc_rce.paragraphs):
        p._element.getparent().remove(p._element)

    footnotes_part = _initialiser_footnotes_part(doc_rce) if src.notes else None
    styles_modele = {st.name.lower(): st for st in doc_rce.styles}
    st_note = styles_modele.get("notes de bas de page") or styles_modele.get("footnote text")
    id_style_note = st_note.style_id if st_note else "Notesdebasdepage"
    styles_absents: Set[str] = set()

    def _ajouter_paragraphe(texte: str = "", style: str = "Normal"):
        """Ajoute un paragraphe ; signale un style absent du modèle au lieu de planter."""
        # Test préalable : add_paragraph laisserait un doublon en échouant sur le style
        equivalents = {
            "Titre 1, Titre Article": "Heading 1",
            "Titre 2, Titre de partie": "Heading 2",
            "Titre 3, Titre de sous-partie": "Heading 3",
            "Paragraphe de liste": "List Paragraph",
            "Citation/extrait": "Quote",
            "Légendes": "Caption",
        }
        if style.lower() not in styles_modele:
            style = equivalents.get(style, style)
        if style.lower() not in styles_modele:
            styles_absents.add(style)
            return doc_rce.add_paragraph(texte)
        return doc_rce.add_paragraph(texte, style=style)
    compteur_note_rce = 1

    zone = "ENTETE"
    total_signes = src.nb_graphiques * 1000
    alertes = list(src.avertissements)

    a_titre_en = False
    a_resume_fr = False
    a_abstract_en = False
    a_biblio = False
    saut_intro_ajoute = False

    citations_texte: Set[Tuple[Tuple[str, ...], str]] = set()
    refs_biblio: Set[Tuple[str, str]] = set()

    if type_papier == "Encadré":
        a_resume_fr = True
        a_abstract_en = True

    for idx, p_brut in enumerate(src.paragraphes):
        txt = p_brut.texte_complet
        if not txt and not any(s.note_id for s in p_brut.segments):
            continue

        total_signes += len(txt)
        txt_lower = txt.lower()

        # Alerte Ndlr dans le plein texte
        if zone == "CORPS" and re.search(r"\bndlr\b", txt_lower):
            alertes.append("Mention « Ndlr » détectée dans le plein texte (à déplacer en note de bas de page).")

        # Transitions de section
        if txt_lower in ("résumé", "resume"):
            zone = "RESUME_FR"
            a_resume_fr = True
            _ajouter_paragraphe("Résumé", style="Bibliographie/Résumé/Abstract")
            continue
        elif txt_lower == "abstract":
            zone = "ABSTRACT_EN"
            a_abstract_en = True
            _ajouter_paragraphe("Abstract", style="Bibliographie/Résumé/Abstract")
            continue
        elif txt_lower in ("bibliographie", "références", "references", "sources"):
            zone = "BIBLIO"
            a_biblio = True
            _ajouter_paragraphe("Bibliographie", style="Bibliographie/Résumé/Abstract")
            continue

        style_cible = "Normal"
        alignement_droite = False

        # Sans ligne « Résumé », un long paragraphe marque la fin de l'en-tête
        if zone == "ENTETE" and len(doc_rce.paragraphs) >= 3 and len(txt) > 250:
            zone = "CORPS"

        if zone == "ENTETE":
            nb_existants = len(doc_rce.paragraphs)
            if nb_existants == 0:
                style_cible = "Titre 1, Titre Article"
            elif nb_existants == 1:
                style_cible = "Titre 1, Titre Article"
                a_titre_en = True
            elif nb_existants == 2:
                style_cible = "Nom auteur"
                if type_papier == "Encadré" and "(RCE)" not in txt:
                    p_brut.segments.append(SegmentTexte(f"{NBSP}(RCE)"))
                if type_papier == "Encadré":
                    zone = "CORPS"
            else:
                style_cible = "Normal"
                if p_brut.segments and p_brut.segments[-1].texte.endswith("."):
                    p_brut.segments[-1].texte = p_brut.segments[-1].texte.rstrip(".")
                if type_papier == "Entretien" and nb_existants >= 4:
                    zone = "CORPS"

        elif zone in ("RESUME_FR", "ABSTRACT_EN"):
            if txt_lower.startswith(("mots-clés", "mots clés", "keywords")):
                style_cible = "Normal"
                contenu_mc = txt.split(":", 1)[1] if ":" in txt else txt
                nb_mc = len([m for m in contenu_mc.split(";") if m.strip()])
                if nb_mc != 5:
                    alertes.append(f"Liste de mots-clés ({txt[:10]}...) : {nb_mc} mots-clés détectés (5 requis par la charte).")
                if txt_lower.startswith("keywords"):
                    zone = "CORPS"
            else:
                style_cible = "Normal"

        elif zone == "CORPS":
            # Collecter les citations (Auteur, année), y compris dans les notes
            textes = [txt] + [
                "".join(x.texte for x in src.notes[n.note_id].segments)
                for n in p_brut.segments if n.note_id in src.notes
            ]
            for t in textes:
                citations_texte |= _extraire_citations(t)

            if not saut_intro_ajoute:
                _ajouter_paragraphe("", style="Normal")
                saut_intro_ajoute = True
                if p_brut.est_citation or (txt.startswith("«") and txt.endswith("»")):
                    style_cible = "Exergue"
                elif txt_lower == "introduction":
                    alertes.append("Le titre « Introduction » a été supprimé (l'introduction commence directement sans titre).")
                    continue

            if style_cible != "Exergue":
                if (
                    type_papier == "Entretien"
                    and idx == len(src.paragraphes) - 1
                    and "propos recueillis" in txt_lower
                ):
                    style_cible = "Nom auteur"
                    alignement_droite = True
                elif type_papier == "Entretien" and (
                    txt.startswith(("RCE", "Question")) or (txt.endswith("?") and len(txt) < 280)
                ):
                    style_cible = "Question interview"
                elif p_brut.est_liste:
                    style_cible = "Paragraphe de liste"
                elif p_brut.est_citation or (len(txt) > 350 and txt.startswith("«")):
                    style_cible = "Citation/extrait"
                elif re.match(r"^(Figure|Graphique|Tableau|Schéma|Source)\s*\d*\s*:", txt, flags=re.IGNORECASE):
                    style_cible = "Légendes"
                elif p_brut.niveau_titre == 1 or re.match(r"^[1-9]\.\s+[A-ZÉÀÈ]", txt):
                    style_cible = "Titre 2, Titre de partie"
                elif p_brut.niveau_titre == 2 or re.match(r"^[1-9]\.[1-9]\s+", txt):
                    style_cible = "Titre 3, Titre de sous-partie"
                elif (
                    len(txt) <= 150
                    and not txt.endswith((".", ":", ";", ",", "»"))
                    and all(x.gras for x in p_brut.segments if x.texte.strip() and not x.note_id)
                ):
                    style_cible = "Titre 2, Titre de partie"
                else:
                    style_cible = "Normal"
                if style_cible.startswith("Titre"):
                    # Le style du titre suffit : le gras manuel est retiré
                    for x in p_brut.segments:
                        x.gras = False

        elif zone == "BIBLIO":
            style_cible = "Normal"
            m_bib = re.match(rf"^({NOM_AUTEUR}).*?\((\d{{4}})", txt)
            if m_bib:
                refs_biblio.add((m_bib.group(1).replace(NBSP, " ").lower(), m_bib.group(2)))

        # Langue : titre anglais (2e ligne), abstract et keywords ; les mots-clés restent français
        en_tete = zone == "ENTETE" or style_cible == "Nom auteur"
        est_en = (
            txt_lower.startswith("keywords")
            or (zone == "ABSTRACT_EN" and not txt_lower.startswith(("mots-clés", "mots clés")))
            or (style_cible == "Titre 1, Titre Article" and len(doc_rce.paragraphs) == 1)
        )

        _apparier_guillemets(p_brut.segments, *(("“", "”") if est_en else ("«", "»")))

        segments_finaux: List[SegmentTexte] = []
        if zone == "BIBLIO":
            segments_finaux = formater_reference_biblio(p_brut.segments, alertes)
        else:
            for seg in p_brut.segments:
                if seg.note_id:
                    segments_finaux.append(seg)
                    continue
                if est_en:
                    segments_finaux.append(replace(seg, texte=nettoyer_typographie_en(seg.texte)))
                else:
                    t_clean = nettoyer_typographie_fr(seg.texte, lier_noms=not (en_tete or seg.italique))
                    segments_finaux.extend(appliquer_enrichissements_segments(replace(seg, texte=t_clean)))

        # Signature de l'auteur : prénom et nom solidaires
        if style_cible == "Nom auteur":
            for x in segments_finaux:
                x.texte = re.sub(r"(?<=[\w.]) (?=[A-ZÉ])", NBSP, x.texte)
        _lier_noms_entre_segments(segments_finaux)
        segments_finaux = _reordonner_appel_note_avant_ponctuation(segments_finaux)

        p_out = _ajouter_paragraphe(style=style_cible)
        if alignement_droite:
            p_out.alignment = WD_ALIGN_PARAGRAPH.RIGHT

        for seg in segments_finaux:
            if seg.note_id and seg.note_id in src.notes and footnotes_part is not None:
                _ajouter_note_bas_de_page(
                    p_out, src.notes[seg.note_id], compteur_note_rce, footnotes_part, id_style_note
                )
                compteur_note_rce += 1
            else:
                run = p_out.add_run(seg.texte)
                run.italic = seg.italique
                run.bold = seg.gras
                run.font.small_caps = seg.petites_majuscules
                run.font.superscript = seg.exposant

    if zone in ("RESUME_FR", "ABSTRACT_EN"):
        alertes.append("Fin du résumé/abstract non détectée (ligne « Keywords » absente ?) : le corps du texte n'a pas été formaté.")

    # Contrôles structurels et correspondance citations <-> bibliographie
    if not a_titre_en and type_papier != "Encadré":
        alertes.append("Titre en anglais potentiellement manquant dans l'en-tête.")
    if not a_resume_fr or not a_abstract_en:
        alertes.append("Résumé en français ou Abstract en anglais manquant.")
    if not a_biblio and type_papier == "Article":
        alertes.append("Section « Bibliographie » non détectée.")

    if a_biblio and refs_biblio:
        non_cites = {
            (auteur, annee) for auteur, annee in refs_biblio
            if not any(annee == a and auteur in noms for noms, a in citations_texte)
        }
        absents_biblio = {
            (noms[-1], annee) for noms, annee in citations_texte
            if not any((n, annee) in refs_biblio for n in noms)
        }
        for auteur, annee in sorted(non_cites):
            alertes.append(f"Référence en bibliographie non repérée dans le texte : {auteur.title()} ({annee}).")
        for auteur, annee in sorted(absents_biblio):
            alertes.append(f"Citation dans le texte absente de la bibliographie : {auteur.title()} ({annee}).")

    for nom_style in sorted(styles_absents):
        alertes.append(f"Style « {nom_style} » absent du modèle : style par défaut utilisé.")
    alertes = list(dict.fromkeys(alertes))  # supprime les doublons

    # Anonymisation des métadonnées du fichier Word
    doc_rce.core_properties.author = "Relecture RCE"
    doc_rce.core_properties.last_modified_by = "Relecture RCE"
    doc_rce.core_properties.comments = ""
    doc_rce.core_properties.title = ""

    doc_rce.save(flux_ou_chemin_sortie)
    return total_signes, alertes
