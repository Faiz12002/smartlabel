
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
from difflib import SequenceMatcher
from copy import copy
import os
import re
import sys

# ========= ENTRÉES EXCEL =========
EXCEL_ENTREE = sys.argv[1] if len(sys.argv) > 1 else "excel2.xlsx"

# Colonnes attendues (similitude de chaîne pour les entêtes)
COLONNES_ATTENDUES = {
    "cote": ("cote", "id", "code"),
    "direction": ("direction", "structure"),
    "typedocumentaire": ("typedocumentaire", "typedocument", "type documentaire"),
    "service": ("service",),
    "conditionnement": ("conditionnement",),
}

LOGO_BAS = "logo_bas.png"
LOGO_HAUT = "logo_total.png"
# Tailles prédéfinies (mm) : image du haut / du bas, hauteur seule,
# le rapport largeur/hauteur est conservé (boîte large de 40 mm).
TAILLES_LOGO_HAUT = {"petit": 6.0, "moyen": 9.0, "grand": 12.0}
TAILLES_LOGO_BAS = {"petit": 10.0, "moyen": 14.0, "grand": 18.0}

# ========= UTILITAIRES =========
def normaliser(texte):
    texte = str(texte).strip().lower()
    for src, dst in (("é", "e"), ("è", "e"), ("ê", "e"), ("à", "a"), ("â", "a"),
                     ("î", "i"), ("ï", "i"), ("ô", "o"), ("ù", "u"), ("û", "u"),
                     ("ç", "c"), ("_", " "), ("-", " ")):
        texte = texte.replace(src, dst)
    return re.sub(r"\s+", " ", texte)


def similarite(a, b):
    return SequenceMatcher(None, normaliser(a), normaliser(b)).ratio()


def trouver_colonne(entete, cles, chemin, feuille, colonne_requise):
    meilleur_score, meilleure_col = 0.0, None
    for idx, valeur in enumerate(entete):
        if valeur is None or str(valeur).strip() == "":
            continue
        for cle in cles:
            score = similarite(valeur, cle)
            if score > meilleur_score:
                meilleur_score, meilleure_col = score, idx
    if meilleure_col is None or meilleur_score < 0.6:
        raise SystemExit(
            f"Colonne '{colonne_requise}' introuvable dans {chemin} / '{feuille}' "
            f"(entêtes trouvées : {', '.join(str(e) for e in entete if e)})"
        )
    return meilleure_col


def choisir_colonne_conditionnement(entete, lignes, chemin, feuille):
    # La colonne dont les valeurs ressemblent le plus à Boite/Chrono gagne
    # (tolère les feuilles où les données sont décalées d'une colonne)
    bonus_header = 0.3
    meilleurs = []
    for idx, valeur in enumerate(entete):
        valeurs = [
            l[idx] for l in lignes[1:]
            if idx < len(l) and l[idx] is not None and str(l[idx]).strip()
        ]
        if not valeurs:
            continue
        bons = sum(1 for v in valeurs if max(similarite(v, "boite"), similarite(v, "chrono")) >= 0.6)
        score = bons / len(valeurs)
        if valeur is not None and similarite(valeur, "conditionnement") >= 0.6:
            score += bonus_header
        meilleurs.append((score, idx))
    meilleurs.sort(reverse=True)
    if meilleurs and meilleurs[0][0] >= 0.5:
        return meilleurs[0][1]
    return None


def lire_etiquettes(chemin, feuille):
    """Retourne (etiquettes, non_rendus, manquants).

    Une seule étiquette par cote (cotes dupliqués unifiés) :
    - typedocumentaire : écrit uniquement s'il est identique pour toutes les lignes
      du même cote, sinon laissé vide ; s'il est absent partout -> pas d'étiquette.
    - direction : idem ; si elle diffère (ou manque) -> on tente la colonne Service ;
      si Service diffère aussi -> laissé vide ; si direction ET service absents
      partout -> pas d'étiquette.
    - rendu : pas d'étiquette si typedocumentaire est vide sur toutes les lignes,
      ou si direction ET service le sont aussi ; des valeurs différentes entre
      lignes laissent le champ vide mais l'étiquette est créée. Direction d'abord,
      sinon service.

    etiquette  = (cote, direction, type_document, destinations)
    non_rendus = [(ligne_excel, cote, motif)]  -> étiquettes non rendues
    manquants  = [(feuille, ligne_excel, cote, champ, colonne)] -> feuille de tracking
               (colonne = index 0-based de la cellule manquante dans la feuille source)
    colonnes_utiles = indices des colonnes dont dépend le rendu
               (cote, typedocumentaire, direction, service, conditionnement)
    infos_cotes = {cote: {"unique": bool, "rendue": bool}} -> unicité et rendu PDF"""
    if not os.path.isfile(chemin):
        raise SystemExit(f"Fichier introuvable : {chemin}")
    wb = load_workbook(chemin, data_only=True)
    if feuille not in wb.sheetnames:
        raise SystemExit(
            f"Feuille '{feuille}' introuvable dans {chemin} (trouvées : {', '.join(wb.sheetnames)})"
        )
    ws = wb[feuille]
    lignes = list(ws.iter_rows(min_row=1, values_only=True))
    if not lignes:
        raise SystemExit(f"Feuille '{feuille}' vide : {chemin}")
    entete = list(lignes[0])
    i_cote = trouver_colonne(entete, COLONNES_ATTENDUES["cote"], chemin, feuille, "cote")
    i_dir = trouver_colonne(entete, COLONNES_ATTENDUES["direction"], chemin, feuille, "direction")
    i_type = trouver_colonne(entete, COLONNES_ATTENDUES["typedocumentaire"], chemin, feuille, "typedocumentaire")
    try:
        i_service = trouver_colonne(entete, COLONNES_ATTENDUES["service"], chemin, feuille, "service")
    except SystemExit:
        i_service = None  # colonne service absente
    i_cond = choisir_colonne_conditionnement(entete, lignes, chemin, feuille)

    def cellule(ligne, idx):
        if idx is None or idx >= len(ligne):
            return ""
        val = ligne[idx]
        return str(val).strip() if val is not None else ""

    def destinations_de(cond):
        if cond is None or str(cond).strip() == "":
            return {"boite", "chrono"}
        score_boite = similarite(cond, "boite")
        score_chrono = similarite(cond, "chrono")
        if score_boite >= 0.6 and score_boite >= score_chrono:
            return {"boite"}
        if score_chrono >= 0.6:
            return {"chrono"}
        return {"boite", "chrono"}

    # Regroupement par cote (ordre de première apparition conservé)
    etiquettes = []
    groupes = {}
    non_rendus = []
    manquants = []
    for num, ligne in enumerate(lignes[1:], start=2):
        cote = cellule(ligne, i_cote)
        direction = cellule(ligne, i_dir)
        type_doc = cellule(ligne, i_type)
        service = cellule(ligne, i_service)
        cond = ligne[i_cond] if (i_cond is not None and i_cond < len(ligne)) else None
        if not cote and not direction and not type_doc and not service:
            continue
        if not cote:
            non_rendus.append((num, "sans cote", "'cote' vide"))
            manquants.append((feuille, num, "sans cote", "cote", i_cote))
            continue
        texte_cote = cote.zfill(4) if cote.isdigit() else cote
        groupes.setdefault(texte_cote, []).append({
            "num": num, "dir": direction, "type": type_doc,
            "service": service, "cond": cond,
        })

    # Par cote : unicité (une seule ligne Excel) et rendu effectif dans le PDF
    infos_cotes = {cote: {"unique": len(grp) == 1, "rendue": False}
                   for cote, grp in groupes.items()}

    for cote, grp in groupes.items():
        # ----- typedocumentaire -----
        types = [g["type"] for g in grp]
        if all(not t for t in types):
            type_eff, type_state = "", "missing"
            for g in grp:
                manquants.append((feuille, g["num"], cote, "typedocumentaire", i_type))
        elif len(set(types)) == 1:
            type_eff, type_state = types[0], "value"
        else:
            # valeurs différentes entre lignes du même cote -> laisser vide
            type_eff, type_state = "", "blank"
            for g in grp:
                if not g["type"]:
                    manquants.append((feuille, g["num"], cote, "typedocumentaire", i_type))

        # ----- direction / service -----
        dirs = [g["dir"] for g in grp]
        if len(set(dirs)) == 1 and dirs[0]:
            dir_eff, dir_state = dirs[0], "value"
        else:
            services = [g["service"] for g in grp]
            if len(set(services)) == 1 and services[0]:
                dir_eff, dir_state = services[0], "service"
            else:
                dir_eff = ""
                dir_state = ("missing"
                             if all(not d for d in dirs) and all(not s for s in services)
                             else "blank")
            for g in grp:
                if not g["dir"]:
                    manquants.append((feuille, g["num"], cote, "direction", i_dir))
                if not g["dir"] and not g["service"] and i_service is not None:
                    manquants.append((feuille, g["num"], cote, "service", i_service))

        # ----- rendu -----
        # Pas d'étiquette seulement si typedocumentaire est vide sur toutes les
        # lignes du cote, ou si direction ET service sont vides partout.
        # Valeurs différentes entre lignes -> on rend quand même, champ laissé vide.
        motifs = []
        parties = []
        if type_state == "missing":
            motifs.append("typedocumentaire vide")
            parties.append("typedocumentaire vide sur toutes les lignes du cote")
        if dir_state == "missing":
            motifs.append("direction et service vides")
            parties.append("direction et service vides sur toutes les lignes du cote")
        if motifs:
            infos_cotes[cote]["decision"] = "Non, car " + " et ".join(parties)
            for g in grp:
                non_rendus.append((g["num"], cote, " + ".join(motifs)))
            continue

        # Raison du rendu pour la colonne 'Étiquette rendue ?'
        if type_state == "value":
            partie_type = "typedocumentaire renseigné"
        else:
            partie_type = "typedocumentaire différent entre lignes, champ laissé vide"
        if dir_state == "value":
            partie_dir = "direction renseignée"
        elif dir_state == "service":
            partie_dir = "direction vide ou différente, service renseigné utilisé"
        else:
            partie_dir = "direction et service différents entre lignes, champ laissé vide"
        infos_cotes[cote]["decision"] = f"Oui, car {partie_type} et {partie_dir}"

        destinations = set()
        for g in grp:
            destinations.update(destinations_de(g["cond"]))
        etiquettes.append((cote, dir_eff, type_eff, tuple(sorted(destinations))))
        infos_cotes[cote]["rendue"] = True

    # Colonnes dont dépend le rendu de l'étiquette (pour le vert dans la feuille de tracking)
    colonnes_utiles = {i for i in (i_cote, i_type, i_dir, i_service, i_cond) if i is not None}
    return etiquettes, non_rendus, manquants, colonnes_utiles, infos_cotes


def ecrire_feuille_manquantes(chemin, manquants, colonnes_par_feuille, infos_par_feuille):
    """Ajoute/actualise la feuille 'Valeurs manquantes' dans le même fichier Excel.
    Copie les lignes sources exactes (entête comprise) :
    - rouge = valeur manquante
    - vert = valeur présente mais nécessaire au rendu
      (cote, typedocumentaire, direction, service, conditionnement)
    - les autres colonnes gardent leur style d'origine
    - colonne 'Cote unique ?' : Oui/Non selon le nombre de lignes du cote
    - colonne 'Étiquette rendue ?' : Oui/Non + raison du rendu ou du non-rendu"""
    if not manquants:
        return

    ROUGE = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
    VERT = PatternFill(start_color="FF00B050", end_color="FF00B050", fill_type="solid")

    # Regroupement par feuille source puis par ligne Excel
    # (cote + colonnes 0-based à colorer pour chaque ligne)
    par_feuille = {}
    for feuille, num, cote, champ, colonne in manquants:
        lignes = par_feuille.setdefault(feuille, {})
        entree = lignes.setdefault(num, {"cote": cote, "cols": set()})
        entree["cols"].add(colonne)

    # Valeurs lues à part pour ne pas écraser les formules à l'écriture
    wb_val = load_workbook(chemin, data_only=True)
    wb = load_workbook(chemin)
    nom = "Valeurs manquantes"
    if nom in wb.sheetnames:
        del wb[nom]
    ws = wb.create_sheet(nom)

    premier_bloc = True
    for feuille, lignes in par_feuille.items():
        if feuille not in wb_val.sheetnames or feuille not in wb.sheetnames:
            continue
        src = wb_val[feuille]      # valeurs (cache des formules)
        src_style = wb[feuille]    # styles / formats de la feuille source
        contenu = list(src.iter_rows(min_row=1, max_row=src.max_row, values_only=True))
        if not contenu:
            continue
        if not premier_bloc:
            ws.append([])  # séparation entre deux feuilles sources
        premier_bloc = False

        largeur_cols = max(len(l) for l in contenu)

        def copier_style(cellule_src, cellule_dst):
            if cellule_src is None:
                return
            cellule_dst.font = copy(cellule_src.font)
            cellule_dst.fill = copy(cellule_src.fill)
            cellule_dst.border = copy(cellule_src.border)
            cellule_dst.alignment = copy(cellule_src.alignment)
            cellule_dst.number_format = cellule_src.number_format
            cellule_dst.protection = copy(cellule_src.protection)

        # Entête : mêmes valeurs, mêmes styles, mêmes largeurs de colonnes
        ws.append(list(contenu[0]))
        ligne_dst = ws.max_row
        for col in range(1, largeur_cols + 1):
            src_cell = src_style.cell(row=1, column=col)
            dst_cell = ws.cell(row=ligne_dst, column=col)
            copier_style(src_cell, dst_cell)
            if src_cell.value is not None and src_cell.font and src_cell.font.bold:
                dst_cell.font = copy(src_cell.font)
        # Colonnes supplémentaires : unicité de la cote + rendu dans le PDF
        col_unique = largeur_cols + 1
        col_rendue = largeur_cols + 2
        entete_style = src_style.cell(row=1, column=largeur_cols)
        for col, texte in ((col_unique, "Cote unique ?"), (col_rendue, "Étiquette rendue ?")):
            cellule_entete = ws.cell(row=ligne_dst, column=col, value=texte)
            copier_style(entete_style, cellule_entete)
            cellule_entete.font = copy(entete_style.font)
            ws.column_dimensions[get_column_letter(col)].width = (14 if col == col_unique else 70)
        if src_style.row_dimensions[1].height:
            ws.row_dimensions[ligne_dst].height = src_style.row_dimensions[1].height
        for col in range(1, largeur_cols + 1):
            lettre = get_column_letter(col)
            largeur = src_style.column_dimensions[lettre].width
            if largeur:
                ws.column_dimensions[lettre].width = largeur

        # Lignes ayant des valeurs manquantes : même style/mise en forme que la source
        infos = infos_par_feuille.get(feuille, {})
        for num in sorted(lignes):
            if num - 1 >= len(contenu):
                continue
            valeurs = list(contenu[num - 1])
            ws.append(valeurs)
            ligne_dst = ws.max_row
            for col in range(1, largeur_cols + 1):
                copier_style(src_style.cell(row=num, column=col),
                             ws.cell(row=ligne_dst, column=col))
            if src_style.row_dimensions[num].height:
                ws.row_dimensions[ligne_dst].height = src_style.row_dimensions[num].height
            # Cellules : rouge si manquante, vert si présente et utile au rendu,
            # sinon style d'origine sans remplissage
            cols_manquantes = lignes[num]["cols"]
            utiles = colonnes_par_feuille.get(feuille, set())
            for col in range(1, largeur_cols + 1):
                cellule = ws.cell(row=ligne_dst, column=col)
                if (col - 1) in cols_manquantes:
                    cellule.fill = ROUGE
                elif (col - 1) in utiles:
                    cellule.fill = VERT
            # Colonnes 'Cote unique ?' et 'Étiquette rendue ?'
            cote_ligne = lignes[num]["cote"]
            info = infos.get(cote_ligne, {})
            ws.cell(row=ligne_dst, column=col_unique,
                    value="Oui" if info.get("unique") else "Non")
            ws.cell(row=ligne_dst, column=col_rendue,
                    value=info.get("decision") or "Non, car cote vide")

    wb.save(chemin)
    total_lignes = sum(len(v) for v in par_feuille.values())
    print(f"Feuille '{nom}' écrite dans {chemin} ({total_lignes} ligne(s) copiée(s), cellules manquantes en rouge)")


# ========= MÉCANISMES DE DESSIN =========
def decouper_lignes(texte, police, taille, largeur_max):
    lignes = []
    for paragraphe in texte.splitlines():
        mots = paragraphe.split()
        if not mots:
            continue
        ligne = mots[0]
        for mot in mots[1:]:
            essai = f"{ligne} {mot}"
            if stringWidth(essai, police, taille) <= largeur_max:
                ligne = essai
            else:
                lignes.append(ligne)
                ligne = mot
        while stringWidth(ligne, police, taille) > largeur_max and len(ligne) > 1:
            coupes = []
            deb = 0
            for i in range(1, len(ligne) + 1):
                if stringWidth(ligne[deb:i], police, taille) > largeur_max:
                    coupes.append(ligne[deb:i - 1])
                    deb = i - 1
            coupes.append(ligne[deb:])
            lignes.extend(coupes[:-1])
            ligne = coupes[-1]
        lignes.append(ligne)
    return lignes


def dessiner_textes(c, numero, direction, type_document, config):
    # Règle spécifique : PRECOMMISSIONING affiché sur deux lignes
    type_doc_affiche = re.sub(r"(?i)\bpre\s*commission+\w*\b", "PRE\nCOMMISSIONING", type_document)
    largeur_max = config["zone_w"] - 5 * mm

    # Numéro (réduit si trop large)
    taille_numero = config["taille_numero"]
    while taille_numero > 6 and stringWidth(str(numero), "Helvetica-Bold", taille_numero) > largeur_max:
        taille_numero -= 1
    c.setFont("Helvetica-Bold", taille_numero)
    c.drawCentredString(0, config["zone_h"] / 2 - 18 * mm - config["decalage"], str(numero))

    # Direction (réduite si trop large) — omise si vide
    if direction:
        texte_dir = direction.upper()
        taille_dir = config["taille_direction"]
        while taille_dir > 6 and stringWidth(texte_dir, "Helvetica-Bold", taille_dir) > largeur_max:
            taille_dir -= 0.5
        c.setFont("Helvetica-Bold", taille_dir)
        c.drawCentredString(0, config["zone_h"] / 2 - 30 * mm - config["decalage"], texte_dir)

    # Type documentaire : omis si vide, sinon polices réduites et coupées pour rester dans les bords
    if type_document:
        police_type = "Helvetica-Bold"
        taille_type = config["taille_type"]
        while taille_type > 5 and len(
            decouper_lignes(type_doc_affiche.upper(), police_type, taille_type, largeur_max)
        ) > 5:
            taille_type -= 0.5
        lignes_type = decouper_lignes(type_doc_affiche.upper(), police_type, taille_type, largeur_max)
        c.setFont(police_type, taille_type)
        hauteur_ligne = taille_type + 2
        if len(lignes_type) <= 1:
            y_type = config["zone_h"] / 2 - 30 * mm - config["espace_court"] - config["decalage"]
        else:
            y_type = config["zone_h"] / 2 - 30 * mm - config["decalage"] - (5 * mm + taille_type)
        for ligne_texte in lignes_type:
            c.drawCentredString(0, y_type, ligne_texte)
            y_type -= hauteur_ligne


def hauteur_logo_haut(config, hauteur_mm):
    """Hauteur (points) de l'image du haut.

    Plafonnée pour ne jamais chevaucher la cote : la boîte s'arrête
    1,2 mm sous le bord supérieur et doit laisser passer la baseline
    de la cote + l'ascender Helvetica-Bold + 1 mm de marge.
    """
    zone_h = config["etiq_w"]
    baseline = zone_h / 2 - 18 * mm - config["decalage"]
    ascent = 0.72 * config["taille_numero"]
    libre = (zone_h / 2 - 1.2 * mm) - (baseline + ascent + 1 * mm)
    return max(3 * mm, min(float(hauteur_mm) * mm, libre))


def hauteur_logo_bas(config, hauteur_mm):
    """Hauteur (points) de l'image du bas.

    Bornée pour rester sous la dernière ligne possible de type
    documentaire (5 lignes maximum, cas le plus défavorable) avec
    3 mm de marge de chaque côté ; non contraignant sur les
    étiquettes Chrono (texte plus petit et plus haut).
    """
    zone_h = config["etiq_w"]
    taille_type = config["taille_type"]
    y_derniere = (zone_h / 2 - 30 * mm - config["decalage"]
                  - (5 * mm + taille_type)
                  - 4 * (taille_type + 2)
                  - 0.3 * taille_type)
    libre = y_derniere - 3 * mm + zone_h / 2 - 3 * mm
    return max(3 * mm, min(float(hauteur_mm) * mm, libre))


def dessiner_etiquette(c, x, y, numero, direction, type_document, config,
                       options=None):
    # options : {"logo_haut": bool, "logo_haut_chemin": str,
    #            "logo_haut_h": mm, "logo_bas": bool,
    #            "logo_bas_chemin": str, "logo_bas_h": mm,
    #            "texte_traite_par": str}
    opts = {"logo_haut": False, "logo_bas": True,
            "logo_haut_chemin": LOGO_HAUT, "logo_haut_h": 9.0,
            "logo_bas_chemin": LOGO_BAS, "logo_bas_h": 14.0,
            "texte_traite_par": "Traité par"}
    if options:
        opts.update(options)

    # Bordure de l'étiquette
    # c.setLineWidth(0.3)
    # c.rect(x, y, config["etiq_w"], config["etiq_h"])

    c.saveState()
    c.translate(x + config["etiq_w"] / 2, y + config["etiq_h"] / 2)
    c.rotate(-90)

    config["zone_w"] = config["etiq_h"]
    config["zone_h"] = config["etiq_w"]

    dessiner_textes(c, numero, direction, type_document, config)

    # Image en haut de la cote (optionnelle)
    chemin_haut = opts.get("logo_haut_chemin") or LOGO_HAUT
    if opts["logo_haut"] and os.path.isfile(chemin_haut):
        haut_w = 40 * mm
        haut_h = hauteur_logo_haut(config, opts.get("logo_haut_h", 9.0))
        c.drawImage(
            ImageReader(chemin_haut),
            -haut_w / 2,
            config["zone_h"] / 2 - 1.2 * mm - haut_h,
            width=haut_w,
            height=haut_h,
            preserveAspectRatio=True,
            anchor="c",
            mask="auto"
        )

    # Logo inférieur : hauteur réelle calculée avant le libellé pour
    # placer le libellé juste au-dessus de l'image
    chemin_bas = opts.get("logo_bas_chemin") or LOGO_BAS
    bas_w = 40 * mm
    bas_h = hauteur_logo_bas(config, opts.get("logo_bas_h", 14.0))
    image_bas = bool(opts["logo_bas"] and os.path.isfile(chemin_bas))
    # Libellé : au-dessus de l'image dessinée ; sans image, position
    # historique (référence "moyen" 14 mm) conservée à l'identique
    h_libelle = bas_h if image_bas else 14 * mm

    # Mention avant le logo (vide = aucun libellé)
    texte_tp = str(opts.get("texte_traite_par") or "").strip()
    if texte_tp:
        c.setFont("Helvetica", 12)
        c.drawCentredString(
            0, -config["zone_h"] / 2 + h_libelle + config["espace_traite_par"],
            texte_tp
        )

    # Logo inférieur (optionnel)
    if opts["logo_bas"]:
        if image_bas:
            c.drawImage(
                ImageReader(chemin_bas),
                -bas_w / 2,
                -config["zone_h"] / 2 + 3 * mm,
                width=bas_w,
                height=bas_h,
                preserveAspectRatio=True,
                anchor="c",
                mask="auto"
            )
        else:
            print(f"Logo inférieur introuvable : {chemin_bas}")

    c.restoreState()


def dessiner_rapport(c, ignores, feuille, config):
    # Page séparée en fin de PDF : lignes non étiquetées
    marge = 20 * mm
    largeur = config["page_w"] - 2 * marge
    y = config["page_h"] - marge

    c.setFont("Helvetica-Bold", 16)
    c.drawString(marge, y, "Lignes non étiquetées")
    y -= 8 * mm
    c.setFont("Helvetica", 11)
    c.drawString(marge, y, f"Feuille : {feuille}")
    y -= 6 * mm
    c.setFont("Helvetica-Oblique", 10)
    c.drawString(marge, y, "Raison : typedocumentaire vide sur toute la ligne du cote, ou direction et service vides, ou cote vide")
    y -= 8 * mm

    c.setFont("Helvetica", 11)
    if not ignores:
        lignes_rapport = ["Aucune : toutes les lignes ont été étiquetées."]
    else:
        lignes_rapport = [
            f"Ligne Excel {num}  |  Cote {cote}  |  {motif}"
            for num, cote, motif in ignores
        ]

    for texte in lignes_rapport:
        for ligne in decouper_lignes(texte, "Helvetica", 11, largeur):
            if y < marge:
                c.showPage()
                y = config["page_h"] - marge
                c.setFont("Helvetica", 11)
            c.drawString(marge, y, ligne)
            y -= 6 * mm


def generer_pdf(etiquettes, ignores, config, chemin_sortie, feuille):
    c = canvas.Canvas(chemin_sortie, pagesize=A4)
    c.setTitle("Étiquettes de cotation")

    largeur_planche = config["colonnes"] * config["etiq_w"] + (config["colonnes"] - 1) * config["espace_x"]
    depart_x = (config["page_w"] - largeur_planche) / 2

    par_page = config["colonnes"] * config["lignes"]
    for i, (cote, direction, type_document) in enumerate(etiquettes):
        position = i % par_page
        if i > 0 and position == 0:
            c.showPage()
        colonne = position % config["colonnes"]
        ligne = position // config["colonnes"]
        x = depart_x + colonne * (config["etiq_w"] + config["espace_x"])
        y = config["page_h"] - config["marge_haut"] - config["etiq_h"] - ligne * (config["etiq_h"] + config["espace_y"])
        dessiner_etiquette(c, x, y, cote, direction, type_document, config)

    # Page finale : rapport des lignes non étiquetées
    c.showPage()
    dessiner_rapport(c, ignores, feuille, config)

    c.save()
    print(f"PDF créé : {chemin_sortie}")


# ========= CONFIGURATIONS =========
CONFIG_CHRONO = {
    "etiq_w": 105 * mm,
    "etiq_h": 41 * mm,
    "colonnes": 2,
    "lignes": 7,
    "marge_haut": 4.5 * mm,
    "espace_x": 0 * mm,
    "espace_y": 0 * mm,
    "decalage": 3 * mm,
    "taille_numero": 30,
    "taille_direction": 9,
    "taille_type": 9,
    "espace_court": 12 * mm,
    "espace_traite_par": 7 * mm,
    "suffixe": "Chrono",
}

CONFIG_BOITE = {
    "etiq_w": 97 * mm,
    "etiq_h": 67.7 * mm,
    "colonnes": 2,
    "lignes": 4,
    "marge_haut": 13.5 * mm,
    "espace_x": 0 * mm,
    "espace_y": 0 * mm,
    "decalage": 7 * mm,
    "taille_numero": 50,
    "taille_direction": 16,
    "taille_type": 16,
    "espace_court": 13 * mm,
    "espace_traite_par": 7 * mm,
    "suffixe": "Boite",
}

for cfg in (CONFIG_CHRONO, CONFIG_BOITE):
    cfg["page_w"], cfg["page_h"] = A4


# ========= GÉNÉRATION =========
DOSSIER_SORTIE = "output-pdfs"

def main():
    if not os.path.isfile(EXCEL_ENTREE):
        raise SystemExit(f"Fichier introuvable : {EXCEL_ENTREE}")
    wb = load_workbook(EXCEL_ENTREE, data_only=True)
    os.makedirs(DOSSIER_SORTIE, exist_ok=True)

    NOM_FEUILLE_MANQUANTES = "Valeurs manquantes"
    tous_manquants = []
    colonnes_par_feuille = {}
    infos_par_feuille = {}

    for feuille in wb.sheetnames:
        if feuille == NOM_FEUILLE_MANQUANTES:
            continue  # feuille générée, pas une source
        print(f"\n=== Feuille : {feuille} ===")
        try:
            etiquettes, non_rendus, manquants, colonnes_utiles, infos_cotes = lire_etiquettes(EXCEL_ENTREE, feuille)
        except SystemExit as err:
            print(f"[ERREUR] Feuille '{feuille}' ignorée : {err}")
            continue
        tous_manquants.extend(manquants)
        colonnes_par_feuille[feuille] = colonnes_utiles
        infos_par_feuille[feuille] = infos_cotes
        if not etiquettes and not non_rendus:
            print(f"[AVERTISSEMENT] Feuille '{feuille}' : aucune donnée, ignorée")
            continue

        if non_rendus:
            print(f"[INFO] Feuille '{feuille}' : {len(non_rendus)} ligne(s) non étiquetée(s) :")
            for num, cote, motif in non_rendus:
                print(f"   - ligne Excel {num} (cote {cote}) : {motif}")

        nom_feuille = re.sub(r'[\\/:*?"<>|]+', "_", feuille).strip() or "Feuille"

        par_dest = {"boite": [], "chrono": []}
        for cote, direction, type_doc, destinations in etiquettes:
            etiquette = (cote, direction, type_doc)
            for dest in destinations:
                par_dest[dest].append(etiquette)

        if par_dest["chrono"]:
            generer_pdf(par_dest["chrono"], non_rendus, CONFIG_CHRONO,
                        os.path.join(DOSSIER_SORTIE, f"{nom_feuille}-Chrono.pdf"), feuille)
        else:
            print(f"Feuille '{feuille}' : aucune étiquette Chrono.")
        if par_dest["boite"]:
            generer_pdf(par_dest["boite"], non_rendus, CONFIG_BOITE,
                        os.path.join(DOSSIER_SORTIE, f"{nom_feuille}-Boite.pdf"), feuille)
        else:
            print(f"Feuille '{feuille}' : aucune étiquette Boite.")

        # Aucune étiquette mais des lignes non rendues : PDF de rapport seul
        if not etiquettes and non_rendus:
            generer_pdf([], non_rendus, CONFIG_CHRONO,
                        os.path.join(DOSSIER_SORTIE, f"{nom_feuille}-Rapport.pdf"), feuille)

    # Feuille de tracking des valeurs manquantes dans le même Excel
    ecrire_feuille_manquantes(EXCEL_ENTREE, tous_manquants, colonnes_par_feuille, infos_par_feuille)


if __name__ == "__main__":
    main()
