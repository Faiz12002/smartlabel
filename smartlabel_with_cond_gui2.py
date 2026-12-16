#!/usr/bin/env python3
"""smartlabel_with_cond_gui.py : interface graphique PySide6 des étiquettes de cotation.

Fonctionnalités :
- ouverture d'un classeur Excel, choix de la feuille
- détection automatique des colonnes (Cote, Direction, Type documentaire,
  Service, Conditionnement) ; bouton « Modifier les colonnes » disponible
  après le chargement d'une feuille pour corriger ou remplacer les mappings
- sélection des lignes à rendre (ou toutes) via une table à cases à cocher
- options d'étiquette : image en haut de la cote et image en bas, chacune
  à activer ou non, avec chemin personnalisé (parcourir) et taille
  prédéfinie Petit / Moyen / Grand (hauteur seuls, ratio conservé,
  plafonnée pour ne pas chevaucher les textes ; taille par défaut Grand
  (18 mm) pour les deux images, cases décochées et chemins vides par défaut,
  libellé du bas vide par défaut)
- aperçu des planches : étiquettes rendues exactement comme dans le PDF,
  emplacements déjà imprimés grisés
- éditeur de mise en page : réglage global par disposition (Boite ou Chrono)
  ou personnalisation locale pour une cote choisie
- chaîne d'emplacements globale par disposition : Boite = 8/carte,
  Chrono = 14/carte. La position des emplacements est mémorisée dans les
  paramètres utilisateur de l'application, indépendamment du dossier PDF.

Dépendances : PySide6, openpyxl, reportlab
"""

from __future__ import annotations

import hashlib
import json
import math
import os
import re
import sys
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from itertools import product
from pathlib import Path

from openpyxl import Workbook, load_workbook
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas

# Travailler dans le dossier du script : logo_bas.png, output-pdfs/
os.chdir(Path(__file__).resolve().parent)


def _restore_vscode_snap_environment() -> None:
    """Annule la sanitisation d'environnement de VS Code en Snap (avant Qt).

    VS Code lancé en Snap sauvegarde les variables d'origine sous le suffixe
    _VSCODE_SNAP_ORIG et les remplace (notamment GSETTINGS_SCHEMA_DIR, pointé
    vers les schemas GLib du Snap). Qt/GTK lisent alors des schemas qui ne
    correspondent pas au systeme et GLib aborte sur la cle « antialiasing ».
    """
    marker = "_VSCODE_SNAP_ORIG"
    snap_keys = [key for key in os.environ if key.endswith(marker)]
    if not snap_keys:
        return
    for key in snap_keys:
        base = key[:-len(marker)]
        value = os.environ.get(key, "")
        if value:
            os.environ[base] = value
        else:
            os.environ.pop(base, None)
    schema_dir = os.environ.get("GSETTINGS_SCHEMA_DIR", "")
    if "/snap/" in schema_dir:
        os.environ.pop("GSETTINGS_SCHEMA_DIR", None)


_restore_vscode_snap_environment()

from PySide6.QtCore import (
    QEvent,
    QPointF,
    QRect,
    QRectF,
    QSettings,
    QStringListModel,
    Qt,
    QThread,
    QTimer,
    Signal,
)
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetrics,
    QKeySequence,
    QPalette,
    QPainter,
    QPen,
    QPixmap,
    QShortcut,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QCompleter,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressDialog,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QSpinBox,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

# ========= MOTEUR D'ÉTIQUETTES INTÉGRÉ =========
COLONNES_ATTENDUES = {
    "cote": ("cote", "id", "code"),
    "direction": ("direction", "structure"),
    "typedocumentaire": ("typedocumentaire", "typedocument", "type documentaire"),
    "service": ("service",),
    "conditionnement": ("conditionnement",),
}

TAILLES_LOGO_HAUT = {"petit": 10.0, "moyen": 14.0, "grand": 18.0}
TAILLES_LOGO_BAS = {"petit": 10.0, "moyen": 14.0, "grand": 18.0}


def normaliser(texte):
    texte = str(texte).strip().lower()
    for src, dst in (("é", "e"), ("è", "e"), ("ê", "e"), ("à", "a"),
                     ("â", "a"), ("î", "i"), ("ï", "i"), ("ô", "o"),
                     ("ù", "u"), ("û", "u"), ("ç", "c"), ("_", " "),
                     ("-", " ")):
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
            f"Colonne '{colonne_requise}' introuvable dans {chemin} / "
            f"'{feuille}' (entêtes trouvées : "
            f"{', '.join(str(e) for e in entete if e)})"
        )
    return meilleure_col


def choisir_colonne_conditionnement(entete, lignes, chemin, feuille):
    bonus_header = 0.3
    meilleurs = []
    for idx, valeur in enumerate(entete):
        valeurs = [
            ligne[idx] for ligne in lignes[1:]
            if idx < len(ligne) and ligne[idx] is not None
            and str(ligne[idx]).strip()
        ]
        if not valeurs:
            continue
        bons = sum(
            1 for valeur_ligne in valeurs
            if max(similarite(valeur_ligne, "boite"),
                   similarite(valeur_ligne, "chrono")) >= 0.6
        )
        score = bons / len(valeurs)
        if valeur is not None and similarite(valeur, "conditionnement") >= 0.6:
            score += bonus_header
        meilleurs.append((score, idx))
    meilleurs.sort(reverse=True)
    if meilleurs and meilleurs[0][0] >= 0.5:
        return meilleurs[0][1]
    return None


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


def calculer_layout_textes(numero, direction, type_document, config,
                           hauteur_logo_haut=0, limite_basse=None):
    largeur_max = config["zone_w"] - 5 * mm
    type_doc_affiche = re.sub(
        r"(?i)\bpre\s*commission+\w*", "PRE\nCOMMISSIONING",
        str(type_document))

    taille_numero = config["taille_numero"]
    while taille_numero > 6 and stringWidth(
            str(numero), "Helvetica-Bold", taille_numero) > largeur_max:
        taille_numero -= 1

    texte_dir = str(direction).upper() if direction else ""
    taille_dir = config["taille_direction"]
    if direction:
        while taille_dir > 6 and stringWidth(
                texte_dir, "Helvetica-Bold", taille_dir) > largeur_max:
            taille_dir -= 0.5

    police_type = "Helvetica-Bold"
    taille_type = config["taille_type"]
    lignes_type = []
    if type_document:
        while taille_type > 5 and len(decouper_lignes(
                type_doc_affiche.upper(), police_type, taille_type,
                largeur_max)) > 5:
            taille_type -= 0.5
        lignes_type = decouper_lignes(
            type_doc_affiche.upper(), police_type, taille_type, largeur_max)

    if not hauteur_logo_haut:
        layout = [
            (str(numero), taille_numero,
             config["zone_h"] / 2 - 18 * mm - config["decalage"])
        ]
        if direction:
            layout.append((
                texte_dir, taille_dir,
                config["zone_h"] / 2 - 30 * mm - config["decalage"]))
        if lignes_type:
            if len(lignes_type) <= 1:
                y_type = (config["zone_h"] / 2 - 30 * mm
                          - config["espace_court"] - config["decalage"])
            else:
                y_type = (config["zone_h"] / 2 - 30 * mm
                          - config["decalage"] - (5 * mm + taille_type))
            for ligne_texte in lignes_type:
                layout.append((ligne_texte, taille_type, y_type))
                y_type -= taille_type + 2
        return layout

    limite_basse = (limite_basse if limite_basse is not None
                    else -config["zone_h"] / 2 + 2 * mm)
    limite_haute = (config["zone_h"] / 2 - 1.2 * mm
                    - hauteur_logo_haut - 2 * mm)
    espace = 3 * mm

    def placer_bloc(taille_num, taille_direction, taille_document):
        layout = []
        y_num = limite_haute - 0.72 * taille_num
        layout.append((str(numero), taille_num, y_num))
        bas_texte = y_num - 0.22 * taille_num
        if direction:
            y_dir = bas_texte - espace - 0.72 * taille_direction
            layout.append((texte_dir, taille_direction, y_dir))
            bas_texte = y_dir - 0.22 * taille_direction
        if lignes_type:
            y_type = bas_texte - espace - 0.72 * taille_document
            for index, ligne_texte in enumerate(lignes_type):
                ligne_y = y_type - index * (taille_document + 2)
                layout.append((ligne_texte, taille_document, ligne_y))
            bas_texte = (y_type - (len(lignes_type) - 1)
                         * (taille_document + 2) - 0.22 * taille_document)
        return layout, bas_texte

    while True:
        layout, bas_texte = placer_bloc(
            taille_numero, taille_dir, taille_type)
        if bas_texte >= limite_basse:
            return layout
        if lignes_type and taille_type > 5:
            taille_type = max(5, taille_type - 0.5)
            lignes_type = decouper_lignes(
                type_doc_affiche.upper(), police_type, taille_type,
                largeur_max)
        elif direction and taille_dir > 6:
            taille_dir = max(6, taille_dir - 0.5)
        elif taille_numero > 6:
            taille_numero = max(6, taille_numero - 1)
        else:
            return layout


def dessiner_textes(c, numero, direction, type_document, config,
                    hauteur_logo_haut=0, limite_basse=None):
    layout = calculer_layout_textes(
        numero, direction, type_document, config,
        hauteur_logo_haut, limite_basse)
    for texte, taille, y in layout:
        c.setFont("Helvetica-Bold", taille)
        c.drawCentredString(0, y, texte)


def hauteur_logo_haut(hauteur_mm):
    return max(3 * mm, min(float(hauteur_mm) * mm, 18 * mm))


def hauteur_logo_bas(config, hauteur_mm):
    zone_h = config["etiq_w"]
    taille_type = config["taille_type"]
    y_derniere = (zone_h / 2 - 30 * mm - config["decalage"]
                  - (5 * mm + taille_type) - 4 * (taille_type + 2)
                  - 0.3 * taille_type)
    libre = y_derniere - 3 * mm + zone_h / 2 - config.get(
        "marge_logo_bas", 3 * mm)
    return max(3 * mm, min(float(hauteur_mm) * mm, libre))


def position_texte_traite_par(config, bas_h, image_bas):
    """Baseline du libellé « Traité par ».

    Avec un logo bas, le libellé est toujours placé au-dessus du bord
    supérieur de l'image (espace + descente de police), donc jamais en
    chevauchement, même si la marge du logo change.
    """
    marge_bas = config.get("marge_logo_bas", 3 * mm)
    espace = max(float(config.get("espace_traite_par", 7 * mm)), 0)
    if image_bas:
        haut_logo = -config["zone_h"] / 2 + marge_bas + bas_h
        return haut_logo + max(espace, 1.5 * mm) + 0.22 * 12
    return -config["zone_h"] / 2 + 14 * mm + espace



ELEMENTS_LAYOUT = (
    ("numero", "Cote"),
    ("direction", "Direction"),
    ("type", "Type documentaire"),
    ("traite_par", "Traité par"),
    ("logo_haut", "Logo haut"),
    ("logo_bas", "Logo bas"),
)


def _rect_local_vers_visuel(config, cx, cy, lw, lh):
    """Rectangle local (centre cx/cy, tailles lw/lh) -> rect visuel normalisé.

    Le rect visuel est orienté comme l'étiquette sur la feuille : x de gauche
    à droite, y de haut en bas.
    """
    etiq_w = config["etiq_w"]
    etiq_h = config["etiq_h"]
    x = (cy - lh / 2 + etiq_w / 2) / etiq_w
    y = (etiq_h / 2 - (cx + lw / 2)) / etiq_h
    w = lh / etiq_w
    h = lw / etiq_h
    return _normaliser_rect_layout({"x": x, "y": y, "w": w, "h": h})


LAYOUT_TAILLE_MIN = 0.02
LAYOUT_TAILLE_MAX = 5.0
LAYOUT_POURCENTAGE_MAX = LAYOUT_TAILLE_MAX * 100.0
LAYOUT_POLICE_MAX_NUMERO = 300
LAYOUT_POLICE_MAX_TEXTE = 240
LAYOUT_POLICE_MAX_TRAITE_PAR = 160
RAYONNAGE_POLICE_MAX = 300


def _borner_origine_layout(origine, taille):
    if taille <= 1.0:
        return max(0.0, min(1.0 - taille, origine))
    return max(1.0 - taille, min(0.0, origine))


def _borner_taille_layout(taille, origine):
    taille = max(LAYOUT_TAILLE_MIN, min(LAYOUT_TAILLE_MAX, taille))
    if taille <= 1.0:
        taille = min(taille, max(LAYOUT_TAILLE_MIN, 1.0 - origine))
    return taille


def _normaliser_rect_layout(rect):
    w = max(LAYOUT_TAILLE_MIN,
            min(LAYOUT_TAILLE_MAX, float(rect.get("w", 0.1))))
    h = max(LAYOUT_TAILLE_MIN,
            min(LAYOUT_TAILLE_MAX, float(rect.get("h", 0.1))))
    x = _borner_origine_layout(float(rect.get("x", 0.0)), w)
    y = _borner_origine_layout(float(rect.get("y", 0.0)), h)
    return {"x": x, "y": y, "w": w, "h": h}


def _bbox_texte(texte, taille, baseline, police="Helvetica-Bold"):
    largeur = stringWidth(str(texte), police, taille)
    hauteur = 0.94 * taille
    centre_y = baseline + 0.25 * taille
    return (0.0, centre_y, largeur, hauteur)


def _union_bbox(boxes):
    gauche = min(cx - lw / 2 for cx, _cy, lw, _lh in boxes)
    droite = max(cx + lw / 2 for cx, _cy, lw, _lh in boxes)
    bas = min(cy - lh / 2 for _cx, cy, _lw, lh in boxes)
    haut = max(cy + lh / 2 for _cx, cy, _lw, lh in boxes)
    return ((gauche + droite) / 2, (bas + haut) / 2,
            droite - gauche, haut - bas)


def _taille_image(chemin, largeur, hauteur):
    try:
        if chemin and os.path.isfile(chemin):
            iw, ih = ImageReader(chemin).getSize()
            if iw and ih:
                facteur = min(largeur / iw, hauteur / ih)
                return iw * facteur, ih * facteur
    except (OSError, ValueError, TypeError):
        pass
    return largeur, hauteur


def rects_par_defaut(config, numero, direction, type_document, options=None):
    """Rects visuels normalisés reproduisant la mise en page automatique."""
    opts = {
        "logo_haut": False, "logo_bas": False,
        "logo_haut_chemin": "", "logo_haut_h": 18.0,
        "logo_bas_chemin": "", "logo_bas_h": 18.0,
        "texte_traite_par": "",
    }
    if options:
        opts.update(options)
    cfg = dict(config)
    cfg["zone_w"] = config["etiq_h"]
    cfg["zone_h"] = config["etiq_w"]

    chemin_haut = opts.get("logo_haut_chemin") or ""
    image_haut = bool(opts["logo_haut"] and os.path.isfile(chemin_haut))
    haut_h = (hauteur_logo_haut(opts.get("logo_haut_h", 14.0))
              if image_haut else 0)
    chemin_bas = opts.get("logo_bas_chemin") or ""
    bas_h = hauteur_logo_bas(cfg, opts.get("logo_bas_h", 14.0))
    image_bas = bool(opts["logo_bas"] and os.path.isfile(chemin_bas))
    texte_tp = str(opts.get("texte_traite_par") or "").strip()

    limite_basse = -cfg["zone_h"] / 2 + 2 * mm
    haut_logo = None
    if image_bas:
        haut_logo = (-cfg["zone_h"] / 2
                     + cfg.get("marge_logo_bas", 3 * mm) + bas_h)
        limite_basse = max(limite_basse, haut_logo + 2 * mm)
    y_texte_tp = None
    if texte_tp:
        y_texte_tp = position_texte_traite_par(cfg, bas_h, image_bas)
        limite_basse = max(limite_basse, y_texte_tp + 0.72 * 12 + 2 * mm)

    layout = calculer_layout_textes(
        numero, direction, type_document, cfg, haut_h, limite_basse)
    rects = {}
    if layout:
        texte, taille, base = layout[0]
        rects["numero"] = _rect_local_vers_visuel(
            cfg, *_bbox_texte(texte, taille, base))
        index = 1
        if direction and len(layout) > index:
            texte, taille, base = layout[index]
            rects["direction"] = _rect_local_vers_visuel(
                cfg, *_bbox_texte(texte, taille, base))
            index += 1
        lignes = [_bbox_texte(texte, taille, base)
                  for texte, taille, base in layout[index:]]
        if lignes:
            rects["type"] = _rect_local_vers_visuel(
                cfg, *_union_bbox(lignes))

    if texte_tp:
        largeur = stringWidth(texte_tp, "Helvetica", 12)
        rects["traite_par"] = _rect_local_vers_visuel(
            cfg, 0.0, y_texte_tp, largeur, 0.94 * 12)

    if image_bas:
        largeur, hauteur = _taille_image(chemin_bas, 40 * mm, bas_h)
        rects["logo_bas"] = _rect_local_vers_visuel(
            cfg, 0.0, haut_logo - bas_h / 2, largeur, hauteur)
    if image_haut:
        largeur, hauteur = _taille_image(chemin_haut, 40 * mm, haut_h)
        rects["logo_haut"] = _rect_local_vers_visuel(
            cfg, 0.0, cfg["zone_h"] / 2 - 1.2 * mm - haut_h / 2,
            largeur, hauteur)
    return rects


def _placer_texte_rect(texte, police, largeur, hauteur, max_taille=80,
                       retour=True):
    """Choisit taille + lignes pour tenir dans un rectangle local."""
    texte = str(texte)
    if not texte:
        return 0, []
    taille = max(4.0, min(float(max_taille), hauteur / 1.2))
    while taille > 4:
        lignes = (decouper_lignes(texte, police, taille, max(1.0, largeur))
                  if retour else [texte])
        if not lignes:
            lignes = [texte]
        if (len(lignes) * 1.2 * taille <= hauteur
                and all(stringWidth(ligne, police, taille) <= largeur
                        for ligne in lignes)):
            return taille, lignes
        taille -= 0.5
    return taille, [texte]


def _dessiner_element_texte_layout(c, config, rect, texte, police,
                                   max_taille, retour=True):
    etiq_w = config["etiq_w"]
    etiq_h = config["etiq_h"]
    px = ((rect["x"] + rect["w"] / 2) * etiq_w)
    py = etiq_h - (rect["y"] + rect["h"] / 2) * etiq_h
    largeur = rect["h"] * etiq_h
    hauteur = rect["w"] * etiq_w
    c.saveState()
    c.translate(px, py)
    c.rotate(-90)
    taille, lignes = _placer_texte_rect(
        texte, police, largeur, hauteur, max_taille, retour)
    pas = 1.2 * taille
    haut = (len(lignes) - 1) * pas / 2
    c.setFillColorRGB(0, 0, 0)
    for index, ligne in enumerate(lignes):
        c.setFont(police, taille)
        c.drawCentredString(0, haut - index * pas - 0.35 * taille, ligne)
    c.restoreState()


def _dessiner_element_logo_layout(c, config, rect, chemin):
    if not chemin or not os.path.isfile(chemin):
        return
    etiq_w = config["etiq_w"]
    etiq_h = config["etiq_h"]
    px = ((rect["x"] + rect["w"] / 2) * etiq_w)
    py = etiq_h - (rect["y"] + rect["h"] / 2) * etiq_h
    largeur = rect["h"] * etiq_h
    hauteur = rect["w"] * etiq_w
    c.saveState()
    c.translate(px, py)
    c.rotate(-90)
    c.drawImage(ImageReader(chemin), 0, 0, width=largeur, height=hauteur,
                preserveAspectRatio=True, anchor="c", anchorAtXY=True,
                mask="auto")
    c.restoreState()


def layout_effectif(config, cote):
    """Retourne la mise en page locale de la cote, sinon la mise en page globale."""
    locaux = config.get("layouts_locaux") or {}
    local = locaux.get(str(cote))
    if local:
        return local
    return config.get("layout_personnalise") or {}


def dessiner_etiquette_personnalisee(c, x, y, numero, direction,
                                     type_document, config, opts):
    layout = layout_effectif(config, numero)
    if not layout:
        return
    cfg = dict(config)
    cfg["zone_w"] = config["etiq_h"]
    cfg["zone_h"] = config["etiq_w"]
    c.saveState()
    c.translate(x, y)
    if "numero" in layout:
        _dessiner_element_texte_layout(
            c, cfg, layout["numero"], str(numero), "Helvetica-Bold",
            LAYOUT_POLICE_MAX_NUMERO, retour=False)
    if direction and "direction" in layout:
        _dessiner_element_texte_layout(
            c, cfg, layout["direction"], str(direction).upper(),
            "Helvetica-Bold", LAYOUT_POLICE_MAX_TEXTE)
    if type_document and "type" in layout:
        texte = re.sub(
            r"(?i)\bpre\s*commission+\w*", "PRE\nCOMMISSIONING",
            str(type_document)).upper()
        _dessiner_element_texte_layout(
            c, cfg, layout["type"], texte, "Helvetica-Bold",
            LAYOUT_POLICE_MAX_TEXTE)
    texte_tp = str(opts.get("texte_traite_par") or "").strip()
    if texte_tp and "traite_par" in layout:
        _dessiner_element_texte_layout(
            c, cfg, layout["traite_par"], texte_tp, "Helvetica",
            LAYOUT_POLICE_MAX_TRAITE_PAR)
    chemin_haut = opts.get("logo_haut_chemin") or ""
    if (opts.get("logo_haut") and "logo_haut" in layout
            and chemin_haut):
        _dessiner_element_logo_layout(
            c, cfg, layout["logo_haut"], chemin_haut)
    chemin_bas = opts.get("logo_bas_chemin") or ""
    if (opts.get("logo_bas") and "logo_bas" in layout
            and chemin_bas):
        _dessiner_element_logo_layout(
            c, cfg, layout["logo_bas"], chemin_bas)
    c.restoreState()




def dessiner_etiquette(c, x, y, numero, direction, type_document, config,
                       options=None):
    opts = {
        "logo_haut": False, "logo_bas": False,
        "logo_haut_chemin": "", "logo_haut_h": 18.0,
        "logo_bas_chemin": "", "logo_bas_h": 18.0,
        "texte_traite_par": "",
    }
    if options:
        opts.update(options)

    if layout_effectif(config, numero):
        dessiner_etiquette_personnalisee(
            c, x, y, numero, direction, type_document, config, opts)
        return

    c.saveState()
    c.translate(x + config["etiq_w"] / 2, y + config["etiq_h"] / 2)
    c.rotate(-90)
    config["zone_w"] = config["etiq_h"]
    config["zone_h"] = config["etiq_w"]

    chemin_haut = opts.get("logo_haut_chemin") or ""
    image_haut = bool(opts["logo_haut"] and os.path.isfile(chemin_haut))
    haut_h = (hauteur_logo_haut(
        opts.get("logo_haut_h", 14.0)) if image_haut else 0)
    chemin_bas = opts.get("logo_bas_chemin") or ""
    bas_w = 40 * mm
    bas_h = hauteur_logo_bas(config, opts.get("logo_bas_h", 14.0))
    image_bas = bool(opts["logo_bas"] and os.path.isfile(chemin_bas))
    texte_tp = str(opts.get("texte_traite_par") or "").strip()
    limite_basse = -config["zone_h"] / 2 + 2 * mm
    if image_bas:
        haut_logo = (-config["zone_h"] / 2
                     + config.get("marge_logo_bas", 3 * mm) + bas_h)
        limite_basse = max(limite_basse, haut_logo + 2 * mm)
    y_texte_tp = None
    if texte_tp:
        y_texte_tp = position_texte_traite_par(config, bas_h, image_bas)
        limite_basse = max(
            limite_basse, y_texte_tp + 0.72 * 12 + 2 * mm)
    dessiner_textes(
        c, numero, direction, type_document, config, haut_h, limite_basse)

    if image_haut:
        haut_w = 40 * mm
        c.drawImage(
            ImageReader(chemin_haut), -haut_w / 2,
            config["zone_h"] / 2 - 1.2 * mm - haut_h,
            width=haut_w, height=haut_h, preserveAspectRatio=True,
            anchor="c", mask="auto")

    if texte_tp:
        c.setFont("Helvetica", 12)
        c.drawCentredString(0, y_texte_tp, texte_tp)

    if opts["logo_bas"] and image_bas:
        c.drawImage(
            ImageReader(chemin_bas), -bas_w / 2,
            -config["zone_h"] / 2 + config.get("marge_logo_bas", 3 * mm),
            width=bas_w, height=bas_h, preserveAspectRatio=True,
            anchor="c", mask="auto")
    elif opts["logo_bas"] and chemin_bas:
        print(f"Logo inférieur introuvable : {chemin_bas}")
    c.restoreState()


CONFIG_CHRONO = {
    "etiq_w": 105 * mm, "etiq_h": 41 * mm, "colonnes": 2, "lignes": 7,
    "marge_haut": 4.5 * mm, "espace_x": 0 * mm, "espace_y": 0 * mm,
    "decalage": 3 * mm, "taille_numero": 30, "taille_direction": 9,
    "taille_type": 9, "espace_court": 12 * mm,
    "espace_traite_par": 7 * mm, "suffixe": "Chrono",
    "marge_logo_bas": 3 * mm,
}

CONFIG_BOITE = {
    "etiq_w": 97 * mm, "etiq_h": 67.7 * mm, "colonnes": 2, "lignes": 4,
    "marge_haut": 13.5 * mm, "espace_x": 0 * mm, "espace_y": 0 * mm,
    "decalage": 7 * mm, "taille_numero": 50, "taille_direction": 16,
    "taille_type": 16, "espace_court": 13 * mm,
    "espace_traite_par": 7 * mm, "suffixe": "Boite",
    "marge_logo_bas": 3 * mm,
}

for cfg in (CONFIG_CHRONO, CONFIG_BOITE):
    cfg["page_w"], cfg["page_h"] = A4


# ========= CONFIG =========
DOSSIER_SORTIE = "output-pdfs"
FICHIER_ETATS_HISTORIQUE = os.path.join(DOSSIER_SORTIE, "slots_state.json")
NOM_FEUILLE_MANQUANTES = "Valeurs manquantes"

CHAMPS = [
    ("cote", "Cote", True),
    ("direction", "Direction", True),
    ("typedocumentaire", "Type documentaire", True),
    ("service", "Service", False),
    ("conditionnement", "Conditionnement", False),
]
CHAMPS_CONFIGURABLES = ("cote", "direction", "typedocumentaire")


def est_champ_obligatoire(champ, obligatoires=None):
    if isinstance(obligatoires, dict) and champ in obligatoires:
        return bool(obligatoires[champ])
    for cle, _label, requis in CHAMPS:
        if cle == champ:
            return bool(requis)
    return False


def _settings_bool(valeur, defaut=True):
    if valeur is None:
        return defaut
    if isinstance(valeur, bool):
        return valeur
    texte = str(valeur).strip().lower()
    if texte in ("1", "true", "oui", "yes", "on"):
        return True
    if texte in ("0", "false", "non", "no", "off"):
        return False
    return defaut

DISPOSITIONS = [
    ("boite", "Boite", CONFIG_BOITE),
    ("chrono", "Chrono", CONFIG_CHRONO),
]
CONFIGS = {cle: config for cle, _nom, config in DISPOSITIONS}

CHAMPS_DIMENSIONS = (
    ("etiq_w", "Largeur étiquette", 10.0, 210.0, 0.5),
    ("etiq_h", "Hauteur étiquette", 10.0, 297.0, 0.5),
    ("colonnes", "Colonnes", 1, 10, 1),
    ("lignes", "Lignes", 1, 20, 1),
    ("marge_haut", "Marge en haut", 0.0, 100.0, 0.5),
    ("espace_x", "Espace horizontal", 0.0, 50.0, 0.5),
    ("espace_y", "Espace vertical", 0.0, 50.0, 0.5),
    ("decalage", "Décalage du texte", 0.0, 40.0, 0.5),
    ("marge_logo_bas", "Marge image bas", 0.0, 40.0, 0.5),
    ("espace_traite_par", "Espace traité par / logo", 0.0, 50.0, 0.5),
)
CHAMPS_DIMENSIONS_MM = (
    "etiq_w", "etiq_h", "marge_haut", "espace_x", "espace_y",
    "decalage", "marge_logo_bas", "espace_traite_par")
DIMENSIONS_DEFAUT = {
    cle: {
        "etiq_w": round(config["etiq_w"] / mm, 1),
        "etiq_h": round(config["etiq_h"] / mm, 1),
        "colonnes": config["colonnes"],
        "lignes": config["lignes"],
        "marge_haut": round(config["marge_haut"] / mm, 1),
        "espace_x": round(config["espace_x"] / mm, 1),
        "espace_y": round(config["espace_y"] / mm, 1),
        "decalage": round(config["decalage"] / mm, 1),
        "marge_logo_bas": round(
            config.get("marge_logo_bas", 3 * mm) / mm, 1),
        "espace_traite_par": round(config["espace_traite_par"] / mm, 1),
    }
    for cle, _nom, config in DISPOSITIONS
}
DIMENSIONS_EMPREINTE = hashlib.sha256(
    json.dumps(DIMENSIONS_DEFAUT, sort_keys=True).encode("utf-8")
).hexdigest()[:16]


def appliquer_dimensions(dimensions):
    for cle, config in CONFIGS.items():
        valeurs = dimensions.get(cle) or {}
        defaut = DIMENSIONS_DEFAUT[cle]
        for nom in CHAMPS_DIMENSIONS_MM:
            try:
                valeur = float(valeurs.get(nom, defaut[nom]))
            except (TypeError, ValueError):
                valeur = float(defaut[nom])
            valeur = max(1.0 if nom in ("etiq_w", "etiq_h") else 0.0,
                         valeur)
            config[nom] = valeur * mm
        for nom in ("colonnes", "lignes"):
            try:
                valeur = int(valeurs.get(nom, defaut[nom]))
            except (TypeError, ValueError):
                valeur = int(defaut[nom])
            config[nom] = max(1, valeur)


# ========= PALETTE / QSS (inspiré de pruneapp_gui4) =========
LIGHT = {
    "bg": "#f6f8fb",
    "card": "#ffffff",
    "border": "#e3e7ee",
    "text": "#1f2430",
    "text2": "#68707f",
    "field_bg": "#fbfcfe",
    "blue": "#1a73e8",
    "primary": "#1a73e8",
    "primary_hover": "#1765cc",
    "blue_soft": "#e8f0fe",
    "red": "#d93025",
    "red_soft": "#fce8e6",
    "green": "#188038",
    "green_soft": "#e6f4ea",
    "amber": "#b06000",
    "amber_soft": "#fff3e0",
    "alt": "#fafbfd",
    "check_border": "#000000",
    "snack_bg": "#202124",
    "snack_fg": "#ffffff",
    "scroll": "#c9ced8",
}

DARK = {
    "bg": "#1b1c1f",
    "card": "#26272b",
    "border": "#3a3d44",
    "text": "#e8eaed",
    "text2": "#9aa0a6",
    "field_bg": "#1f2023",
    "blue": "#8ab4f8",
    "primary": "#2f6fdf",
    "primary_hover": "#3d7ef0",
    "blue_soft": "#26364d",
    "red": "#f28b82",
    "red_soft": "#3d2221",
    "green": "#81c995",
    "green_soft": "#1e3a2a",
    "amber": "#fdd663",
    "amber_soft": "#3b2f1d",
    "alt": "#232428",
    "check_border": "#9aa0a6",
    "snack_bg": "#3c4043",
    "snack_fg": "#e8eaed",
    "scroll": "#4b4f57",
}

QSS_TEMPLATE = """
QWidget { background-color: transparent; color: @text; font-size: 13px; }
QMainWindow, QDialog, QMessageBox, QFileDialog { background-color: @bg; }
QScrollArea { border: none; background-color: transparent; }
QScrollArea > QWidget > QWidget { background: transparent; }

QFrame[role="card"], QFrame[role="header"] {
    background-color: @card; border: 1px solid @border; border-radius: 14px;
}
QFrame[role="header"] { border-radius: 16px; }
QFrame[role="logoplate"] {
    background-color: #ffffff; border: 1px solid @border; border-radius: 10px;
}
QFrame[role="chip"] { background-color: @blue_soft; border: none; border-radius: 16px; }
QFrame[role="sheet"] {
    background-color: #ffffff; border: 1px solid @border; border-radius: 8px;
}
QFrame[role="slotprinted"] {
    background-color: @field_bg; border: 1px dashed @scroll; border-radius: 8px;
}
QFrame[role="slotempty"] {
    background-color: @bg; border: 1px dashed @border; border-radius: 8px;
}

QLabel[role="apptitle"] { font-size: 19px; font-weight: 700; color: @text; }
QLabel[role="hint"] { font-size: 12px; color: @text2; }
QLabel[role="fieldlabel"] { font-size: 10px; font-weight: 700; color: @text2; }
QLabel[role="filechip"] { font-size: 12px; color: @text; }
QLabel[role="pdfbadge"] {
    background-color: @card; color: @blue; border-radius: 8px;
    padding: 2px 6px; font-size: 10px; font-weight: 700;
}
QLabel[role="viewerTitle"] { font-size: 20px; font-weight: 700; color: @text; }
QLabel[role="pagetitle"] { font-size: 14px; font-weight: 700; color: @text; }
QLabel[role="countvalue"] { font-size: 22px; font-weight: 700; color: @blue; }
QLabel[role="countlabel"] { font-size: 11px; font-weight: 600; color: @text2; }
QLabel[role="statuspill"] {
    border-radius: 10px; padding: 3px 9px; font-size: 11px; font-weight: 700;
}
QLabel[role="statuspill"][tone="preserve"] { background-color: @blue_soft; color: @blue; }
QLabel[role="statuspill"][tone="remove"] { background-color: @red_soft; color: @red; }
QLabel[role="statuspill"][tone="review"] { background-color: @amber_soft; color: @amber; }
QLabel[role="slotmuted"] { font-size: 11px; font-style: italic; color: @text2; }

QLineEdit, QComboBox, QSpinBox, QPlainTextEdit {
    background-color: @field_bg; border: 1px solid @border; border-radius: 10px;
    padding: 5px 10px; min-height: 24px; color: @text;
    selection-background-color: @primary; selection-color: #ffffff;
}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QPlainTextEdit:focus {
    border: 2px solid @primary; padding: 4px 9px;
}
QLineEdit:disabled, QComboBox:disabled, QPlainTextEdit:disabled {
    color: @text2; background-color: @bg;
}
QComboBox::drop-down { border: none; width: 26px; }
QComboBox QAbstractItemView {
    background-color: @card; color: @text; border: 1px solid @border;
    border-radius: 8px; padding: 4px; outline: 0;
    selection-background-color: @blue_soft; selection-color: @text;
}
QComboBox QAbstractItemView::item { padding: 5px 8px; min-height: 22px; }

QListView {
    background-color: @card; color: @text; border: 1px solid @border;
    border-radius: 8px; padding: 4px; outline: 0;
    selection-background-color: @blue_soft; selection-color: @text;
}
QListView::item { padding: 5px 8px; min-height: 22px; border-radius: 6px; }
QListView::item:hover { background-color: @field_bg; }
QListView::item:selected { background-color: @blue_soft; color: @text; }
QTableWidget[role="listeditor"] {
    gridline-color: @scroll;
}
QTableWidget[role="listeditor"]::item { padding: 5px 8px; }
QLabel[role="success"] { color: @green; font-weight: 600; }

QCheckBox { spacing: 7px; font-weight: 600; }
QCheckBox:disabled { color: @text2; }
QCheckBox::indicator {
    width: 18px; height: 18px; border: 2px solid @check_border;
    border-radius: 4px; background-color: @card;
}
QCheckBox::indicator:hover { border-color: @primary; }
QCheckBox::indicator:checked {
    background-color: @primary; border: 2px solid @check_border;
}
QCheckBox::indicator:checked:disabled {
    background-color: @scroll; border-color: @check_border;
}

QPushButton, QToolButton {
    background-color: @field_bg; color: @text; border: 1px solid @border;
    border-radius: 10px; padding: 7px 14px; font-weight: 600;
}
QPushButton:hover, QToolButton:hover {
    background-color: @blue_soft; border-color: @primary; color: @text;
}
QPushButton:pressed, QToolButton:pressed { background-color: @border; }
QPushButton:disabled {
    background-color: @bg; color: @text2; border-color: @border;
}
QPushButton:focus { border: 2px solid @primary; }
QPushButton[role="primary"] {
    background-color: @primary; color: #ffffff; border: none;
    border-radius: 19px; padding: 9px 20px; font-weight: 700;
}
QPushButton[role="primary"]:hover { background-color: @primary_hover; }
QPushButton[role="primary"]:disabled { background-color: @border; color: @text2; }
QPushButton[role="ghost"] {
    background-color: transparent; color: @text2; border: 1px solid @border;
    border-radius: 18px; padding: 8px 16px; font-weight: 600;
}
QPushButton[role="ghost"]:hover { background-color: @blue_soft; color: @text; }
QPushButton[role="ghost"]:disabled { color: @border; }
QPushButton[role="positive"] {
    background-color: @green; color: #ffffff; border: none;
    border-radius: 18px; padding: 9px 18px; font-weight: 700;
}
QPushButton[role="positive"]:hover { background-color: #146c30; }
QPushButton[role="positive"]:disabled { background-color: @border; color: @text2; }

QTableWidget {
    background-color: @card; border: 1px solid @border; border-radius: 10px;
    gridline-color: @border; alternate-background-color: @alt;
    selection-background-color: @blue_soft; selection-color: @text;
}
QHeaderView::section {
    background-color: @field_bg; color: @text2; border: none;
    border-bottom: 1px solid @border; padding: 6px 8px; font-weight: 700;
}
QTableWidget::item { padding: 2px 4px; }

QTabWidget::pane {
    background-color: @card; border: 1px solid @border; border-radius: 14px;
    top: -1px;
}
QTabBar::tab {
    background: transparent; color: @text2; padding: 9px 18px;
    margin-right: 4px; border-radius: 16px; font-weight: 600;
}
QTabBar::tab:selected { background-color: @blue_soft; color: @blue; font-weight: 700; }
QTabBar::tab:hover:!selected { background-color: @field_bg; color: @text; }

QScrollBar:vertical { background: transparent; width: 10px; margin: 2px; }
QScrollBar::handle:vertical { background: @scroll; border-radius: 5px; min-height: 24px; }
QScrollBar::handle:vertical:hover { background: @text2; }
QScrollBar:horizontal { background: transparent; height: 10px; margin: 2px; }
QScrollBar::handle:horizontal { background: @scroll; border-radius: 5px; min-width: 24px; }
QScrollBar::add-line, QScrollBar::sub-line { height: 0; width: 0; border: none; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }

QToolTip {
    background-color: @snack_bg; color: @snack_fg; border: none;
    padding: 6px 8px; border-radius: 6px;
}
"""


def build_qss(palette: dict) -> str:
    qss = QSS_TEMPLATE
    for key in sorted(palette, key=len, reverse=True):
        qss = qss.replace("@" + key, palette[key])
    return qss


def apply_app_palette(colors: dict) -> None:
    app = QApplication.instance()
    if app is None:
        return
    palette = QPalette()
    palette.setColor(QPalette.Window, QColor(colors["bg"]))
    palette.setColor(QPalette.WindowText, QColor(colors["text"]))
    palette.setColor(QPalette.Base, QColor(colors["field_bg"]))
    palette.setColor(QPalette.AlternateBase, QColor(colors["alt"]))
    palette.setColor(QPalette.Text, QColor(colors["text"]))
    palette.setColor(QPalette.Button, QColor(colors["card"]))
    palette.setColor(QPalette.ButtonText, QColor(colors["text"]))
    palette.setColor(QPalette.ToolTipBase, QColor(colors["snack_bg"]))
    palette.setColor(QPalette.ToolTipText, QColor(colors["snack_fg"]))
    palette.setColor(QPalette.PlaceholderText, QColor(colors["text2"]))
    palette.setColor(QPalette.Highlight, QColor(colors["primary"]))
    palette.setColor(QPalette.HighlightedText, QColor("#ffffff"))
    palette.setColor(QPalette.Mid, QColor(colors["border"]))
    palette.setColor(QPalette.Dark, QColor(colors["border"]))
    palette.setColor(QPalette.Light, QColor(colors["card"]))
    app.setPalette(palette)
    app.setStyleSheet(build_qss(colors))


# ========= ÉTAT DES EMPLACEMENTS (chaîne globale par disposition) =========
# "start" = index global d'emplacements déjà imprimés (cumul des généractions).
# La génération démarre à cet index : les pages déjà complètes ne sont pas
# régénérées, et la page ouverte laisse vides les emplacements occupés.
def charger_etats() -> dict:
    settings = QSettings(
        QSettings.IniFormat, QSettings.UserScope, "SmartLabel", "SmartLabel")
    cle_migration = "migration/slotsStateJson"
    if not settings.value(cle_migration, False, type=bool):
        cles_manquantes = [
            cle for cle in ("boite", "chrono")
            if not settings.contains(f"slots/{cle}/start")
        ]
        if cles_manquantes and os.path.isfile(FICHIER_ETATS_HISTORIQUE):
            try:
                with open(FICHIER_ETATS_HISTORIQUE, encoding="utf-8") as fh:
                    historique = json.load(fh)
            except (OSError, ValueError, TypeError) as exc:
                raise ValueError(
                    f"Impossible de migrer l'ancien état des emplacements "
                    f"({FICHIER_ETATS_HISTORIQUE}) : {exc}") from exc
            if not isinstance(historique, dict):
                raise ValueError(
                    f"Ancien état des emplacements invalide : "
                    f"{FICHIER_ETATS_HISTORIQUE}")
            for cle in cles_manquantes:
                entree = historique.get(cle)
                if not isinstance(entree, dict):
                    continue
                try:
                    start = max(0, int(entree.get("start", 0)))
                except (TypeError, ValueError) as exc:
                    raise ValueError(
                        f"Position invalide pour « {cle} » dans "
                        f"{FICHIER_ETATS_HISTORIQUE}") from exc
                settings.setValue(f"slots/{cle}/start", start)
        settings.setValue(cle_migration, True)

    settings.sync()
    if settings.status() != QSettings.NoError:
        raise OSError("Impossible d'accéder aux paramètres de SmartLabel.")
    etats = {}
    for cle, _nom, config in DISPOSITIONS:
        valeur = settings.value(f"slots/{cle}/start", 0)
        try:
            valeur = max(0, int(valeur))
        except (TypeError, ValueError) as exc:
            raise ValueError(
                f"Position mémorisée invalide pour « {cle} ».") from exc
        cap = capacite(config)
        base = valeur - valeur % cap
        occ_brut = settings.value(f"slots/{cle}/occupied", None)
        if occ_brut is None:
            occ = set(range(valeur % cap))
        else:
            occ = _normaliser_occupes(str(occ_brut).split(","), cap)
        etats[cle] = {"start": base, "occupied": occ}
    return etats


def sauver_etats(etats: dict) -> None:
    settings = QSettings(
        QSettings.IniFormat, QSettings.UserScope, "SmartLabel", "SmartLabel")
    for cle, _nom, config in DISPOSITIONS:
        cap = capacite(config)
        base = max(0, int(etats[cle]["start"]))
        base -= base % cap
        occ = _normaliser_occupes(etats[cle].get("occupied"), cap)
        settings.setValue(f"slots/{cle}/start", base)
        settings.setValue(f"slots/{cle}/occupied",
                          ",".join(str(x) for x in sorted(occ)))
    settings.sync()
    if settings.status() != QSettings.NoError:
        raise OSError("Impossible d'enregistrer les paramètres de SmartLabel.")


# ========= DÉTECTION / LECTURE DES COLONNES =========
def detecter_colonnes(entete, lignes, chemin, feuille, obligatoires=None):
    """Retourne ({champ: index|None}, [champs obligatoires manquants])."""
    res = {}
    manquantes = []
    for champ, _label, _requis in CHAMPS:
        if champ == "conditionnement":
            res[champ] = choisir_colonne_conditionnement(
                entete, lignes, chemin, feuille)
            continue
        try:
            res[champ] = trouver_colonne(
                entete, COLONNES_ATTENDUES[champ], chemin, feuille, champ)
        except SystemExit:
            res[champ] = None
            if est_champ_obligatoire(champ, obligatoires):
                manquantes.append(champ)
    return res, manquantes


@dataclass
class LigneExcel:
    num: int
    cote: str
    direction: str
    type_doc: str
    service: str
    cond: object
    source: str = "excel"


def lire_lignes(chemin, feuille):
    """Retourne (entete, lignes_brutes), en-tête compris en ligne 1."""
    wb = load_workbook(chemin, data_only=True)
    if feuille not in wb.sheetnames:
        raise ValueError(f"Feuille '{feuille}' introuvable")
    ws = wb[feuille]
    brutes = list(ws.iter_rows(min_row=1, values_only=True))
    if not brutes:
        raise ValueError(f"Feuille '{feuille}' vide")
    entete = list(brutes[0])
    return entete, brutes


def formater_cote(cote, digits):
    """Complète une cote numérique par des zéros à gauche (`digits`)."""
    texte = ("" if cote is None else str(cote)).strip()
    if not digits or digits <= 0 or not texte.isdigit():
        return texte
    return str(int(texte)).zfill(int(digits))


def parser_liste(texte):
    """Transforme un texte multiligne en liste de valeurs uniques."""
    valeurs = []
    for ligne in str(texte or "").splitlines():
        valeur = ligne.strip()
        if valeur and valeur not in valeurs:
            valeurs.append(valeur)
    return valeurs


def joindre_liste(valeurs):
    return "\n".join(str(valeur) for valeur in (valeurs or []))


def detecter_largeur_cote(chemin, feuille, index_col):
    """Déduit la largeur des cotes numériques du fichier Excel.

    Tient compte du format d'affichage des cellules (ex. 0000) et retourne
    None si aucune cote numérique n'est trouvée.
    """
    if index_col is None:
        return None
    classeur = None
    largeur = 0
    try:
        classeur = load_workbook(chemin, data_only=False, read_only=True)
        if feuille not in classeur.sheetnames:
            return None
        feuille_obj = classeur[feuille]
        for (cellule,) in feuille_obj.iter_rows(
                min_row=2, min_col=index_col + 1, max_col=index_col + 1):
            valeur = cellule.value
            if valeur is None:
                continue
            if isinstance(valeur, float) and valeur.is_integer():
                valeur = int(valeur)
            texte = str(valeur).strip()
            if not texte.isdigit():
                continue
            taille = len(texte)
            nombre_format = str(cellule.number_format or "").strip()
            if nombre_format and set(nombre_format) == {"0"}:
                taille = max(taille, len(nombre_format))
            largeur = max(largeur, taille)
    except (OSError, ValueError, KeyError, TypeError):
        return None
    finally:
        if classeur is not None:
            classeur.close()
    return largeur or None


def construire_lignes(brutes, cols, source="excel", cote_digits=4,
                      rangs_ignores=None):
    """Construit la liste des LigneExcel à partir des index de colonnes."""
    lignes = []
    ignores = rangs_ignores or set()
    for num, ligne in enumerate(brutes[1:], start=2):
        if num in ignores:
            continue
        cote = formater_cote(txt_col(ligne, cols.get("cote")), cote_digits)
        direction = txt_col(ligne, cols.get("direction"))
        type_doc = txt_col(ligne, cols.get("typedocumentaire"))
        service = txt_col(ligne, cols.get("service"))
        cond = ligne[cols["conditionnement"]] if (
            cols.get("conditionnement") is not None
            and cols["conditionnement"] < len(ligne)) else None
        if not cote and not direction and not type_doc and not service:
            continue
        lignes.append(LigneExcel(num, cote, direction, type_doc, service,
                                 cond, source))
    return lignes


def txt_col(ligne, idx):
    if idx is None or idx >= len(ligne):
        return ""
    val = ligne[idx]
    return str(val).strip() if val is not None else ""


# ========= CONSTRUCTION DES ÉTIQUETTES (mêmes règles que le moteur) =========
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


@dataclass
class Resultat:
    etiquettes: list = field(default_factory=list)   # (cote, dir, type, dests)
    non_rendus: list = field(default_factory=list)   # (num, cote, motif)
    dests_par_cote: dict = field(default_factory=dict)
    statuts: dict = field(default_factory=dict)      # num -> texte statut


def construire_etiquettes(lignes_selectionnees, toutes_lignes,
                          priorite_direction_service="direction",
                          obligatoires=None) -> Resultat:
    """Applique les règles de rendu sur les lignes sélectionnées."""
    if priorite_direction_service not in ("direction", "service"):
        priorite_direction_service = "direction"
    cote_obligatoire = est_champ_obligatoire("cote", obligatoires)
    direction_obligatoire = est_champ_obligatoire("direction", obligatoires)
    type_obligatoire = est_champ_obligatoire(
        "typedocumentaire", obligatoires)
    res = Resultat()

    groupes = {}
    for ligne in lignes_selectionnees:
        if not ligne.cote and cote_obligatoire:
            res.non_rendus.append((ligne.num, "sans cote", "'cote' vide"))
            continue
        cle_groupe = ligne.cote if ligne.cote else f"__sans_cote_{ligne.num}"
        groupes.setdefault(cle_groupe, []).append(ligne)

    bloques = {}  # num -> motif
    dests_par_ligne = {}
    for _cle_groupe, grp in groupes.items():
        cote = grp[0].cote
        # ----- typedocumentaire -----
        types = [g.type_doc for g in grp]
        if all(not t for t in types):
            type_eff, type_state = "", "missing"
        elif len(set(types)) == 1:
            type_eff, type_state = types[0], "value"
        else:
            type_eff, type_state = "", "blank"

        # ----- direction / service -----
        dirs = [g.direction for g in grp]
        services = [g.service for g in grp]
        if priorite_direction_service == "direction":
            ordre = (("direction", dirs), ("service", services))
        else:
            ordre = (("service", services), ("direction", dirs))
        dir_eff, dir_state = "", "missing"
        for champ, valeurs in ordre:
            if len(set(valeurs)) == 1 and valeurs[0]:
                dir_eff = valeurs[0]
                dir_state = "service" if champ == "service" else "value"
                break
        else:
            dir_eff = ""
            dir_state = ("missing"
                         if all(not d for d in dirs) and all(not s for s in services)
                         else "blank")

        # ----- rendu -----
        motifs = []
        if type_obligatoire and type_state == "missing":
            motifs.append("typedocumentaire vide")
        if direction_obligatoire and dir_state == "missing":
            motifs.append("direction et service vides")
        if motifs:
            motif = " + ".join(motifs)
            for g in grp:
                res.non_rendus.append((g.num, cote, motif))
                bloques[g.num] = motif
            continue

        dests = set()
        for g in grp:
            dests.update(destinations_de(g.cond))
        dests_groupe = frozenset(dests)
        res.etiquettes.append((cote, dir_eff, type_eff, dests_groupe))
        if cote:
            res.dests_par_cote[cote] = dests_groupe
        for g in grp:
            dests_par_ligne[g.num] = dests_groupe

    # Statuts pour toutes les lignes de la feuille
    nums_selectionnes = {l.num for l in lignes_selectionnees}
    nums_non_rendus = {n for n, _c, _m in res.non_rendus}
    for ligne in toutes_lignes:
        if ligne.num in bloques:
            res.statuts[ligne.num] = f"Non rendue : {bloques[ligne.num]}"
        elif ligne.num in nums_non_rendus:
            res.statuts[ligne.num] = "Non rendue : cote vide"
        elif ligne.num not in nums_selectionnes:
            res.statuts[ligne.num] = "Exclue"
        else:
            dests = (dests_par_ligne.get(ligne.num)
                     or res.dests_par_cote.get(ligne.cote))
            res.statuts[ligne.num] = (
                f"Rendue : {libelle_dests(dests)}" if dests else "Non rendue")
    return res


def libelle_dests(dests):
    if not dests:
        return ""
    parts = []
    if "boite" in dests:
        parts.append("Boite")
    if "chrono" in dests:
        parts.append("Chrono")
    return " + ".join(parts)


# ========= PLAN DE PLANCHE / EMPLACEMENTS =========
def capacite(config):
    return config["colonnes"] * config["lignes"]


def _normaliser_occupes(occupied, cap):
    occ = set()
    for brut in (occupied or ()):
        try:
            slot = int(brut)
        except (TypeError, ValueError):
            continue
        if 0 <= slot < cap:
            occ.add(slot)
    return occ


def planifier(etiquettes, start, config, occupied=None):
    """Répartit les étiquettes sur les planches.

    `start` est l'index de début de la planche ouverte (multiple de la
    capacité) et `occupied` l'ensemble des emplacements déjà remplis de cette
    planche. Retourne (pages, new_start, new_occupied) :
    - pages : états ("printed", "new", "empty") par emplacement ;
    - new_start / new_occupied : état de la planche à reprendre ensuite.
    """
    cap = capacite(config)
    base = max(0, int(start))
    base -= base % cap
    occ = _normaliser_occupes(occupied, cap)
    n = len(etiquettes)
    if n == 0:
        return [], base, occ
    if len(occ) >= cap:
        base += cap
        occ = set()
    libres0 = [slot for slot in range(cap) if slot not in occ]
    if n <= len(libres0):
        pages = [[
            ("printed", None) if slot in occ
            else ("new", etiquettes[libres0.index(slot)])
            if slot in libres0[:n] else ("empty", None)
            for slot in range(cap)]]
        new_occ = occ | set(libres0[:n])
        return pages, base, new_occ
    pages = [[
        ("printed", None) if slot in occ
        else ("new", etiquettes[libres0.index(slot)])
        for slot in range(cap)]]
    restant = n - len(libres0)
    while restant > 0:
        pris = min(cap, restant)
        debut = n - restant
        pages.append([
            ("new", etiquettes[debut + slot]) if slot < pris
            else ("empty", None) for slot in range(cap)])
        restant -= pris
    derniere = len(pages) - 1
    occ_derniere = sum(1 for etat, _ in pages[derniere] if etat == "new")
    if occ_derniere == cap:
        return pages, base + len(pages) * cap, set()
    return pages, base + derniere * cap, set(range(occ_derniere))


def nb_pages_pdf(config, n, start, occupied=None):
    """Nombre de pages d'étiquettes du PDF."""
    if not n:
        return 0
    cap = capacite(config)
    occ = _normaliser_occupes(occupied, cap)
    if len(occ) >= cap:
        start = int(start) + cap
        occ = set()
    libres0 = cap - len(occ)
    if n <= libres0:
        return 1
    return 1 + math.ceil((n - libres0) / cap)


def _supprimer(path):
    try:
        os.remove(path)
    except OSError:
        pass


def generer_pdf_slots(etiquettes, config, chemin, start, options=None,
                      progression=None, annule=None, occupied=None):
    """Écrit le PDF des étiquettes.

    La planche ouverte (`start`) laisse vides les emplacements déjà remplis ;
    les étiquettes occupent les emplacements libres restants puis les
    planches suivantes.
    """
    cap = capacite(config)
    base = max(0, int(start))
    base -= base % cap
    occ = _normaliser_occupes(occupied, cap)
    if len(occ) >= cap:
        base += cap
        occ = set()
    libres0 = [slot for slot in range(cap) if slot not in occ]
    c = canvas.Canvas(chemin, pagesize=A4)
    c.setTitle("Étiquettes de cotation")

    largeur_planche = (config["colonnes"] * config["etiq_w"]
                       + (config["colonnes"] - 1) * config["espace_x"])
    depart_x = (config["page_w"] - largeur_planche) / 2

    total = nb_pages_pdf(config, len(etiquettes), base, occ)

    def arret():
        return bool(annule and annule())

    def dessine(etiq, slot):
        cote, direction, type_doc = etiq[:3]
        colonne = slot % config["colonnes"]
        ligne = slot // config["colonnes"]
        x = depart_x + colonne * (config["etiq_w"] + config["espace_x"])
        y = (config["page_h"] - config["marge_haut"] - config["etiq_h"]
             - ligne * (config["etiq_h"] + config["espace_y"]))
        dessiner_etiquette(c, x, y, cote, direction, type_doc, config,
                           options)

    for p in range(total):
        if p > 0:
            c.showPage()
        if p == 0:
            for position, slot in enumerate(libres0):
                if position >= len(etiquettes):
                    break
                dessine(etiquettes[position], slot)
        else:
            for slot in range(cap):
                index = len(libres0) + (p - 1) * cap + slot
                if index >= len(etiquettes):
                    break
                dessine(etiquettes[index], slot)
        if progression:
            progression(p + 1, f"page {p + 1}/{total}")
        if arret():
            c.save()
            _supprimer(chemin)
            return False

    c.save()
    return True


RAYONNAGE_TOKEN = "{num}"
RAYONNAGE_MAX_COMPTEURS = 2
RAYONNAGE_COLONNES = 4
RAYONNAGE_LIGNES = 10
RAYONNAGE_POLICE = "Helvetica-Bold"
RAYONNAGE_TAILLE_POLICE = 30
RAYONNAGE_APERCU_MAX = 200
RAYONNAGE_ZEROS_MAX = 1
RAYONNAGE_REPEAT_MAX = 999
RAYONNAGE_CAPACITE = RAYONNAGE_COLONNES * RAYONNAGE_LIGNES
RAYONNAGE_APERCU_PAGES = 1 + (
    RAYONNAGE_APERCU_MAX - 1) // RAYONNAGE_CAPACITE
CONFIG_RAYONNAGE_PLANCHE = {
    "colonnes": RAYONNAGE_COLONNES,
    "lignes": RAYONNAGE_LIGNES,
}
RAYONNAGE_LAYOUT_CODE = "code"
RAYONNAGE_LAYOUT_LIBELLE = "Texte du code"
RAYONNAGE_LAYOUT_KEY = "rayonnage/layout/code"

ADRESSES_TOKEN = "{num}"
ADRESSES_MAX_COMPTEURS = 2
ADRESSES_COLONNES = CONFIG_BOITE["colonnes"]
ADRESSES_LIGNES = CONFIG_BOITE["lignes"]
ADRESSES_POLICE = "Helvetica-Bold"
ADRESSES_APERCU_MAX = 200
ADRESSES_ZEROS_MAX = 1
ADRESSES_REPEAT_MAX = 999
ADRESSES_CAPACITE = ADRESSES_COLONNES * ADRESSES_LIGNES
ADRESSES_APERCU_PAGES = 1 + (
    ADRESSES_APERCU_MAX - 1) // ADRESSES_CAPACITE
CONFIG_ADRESSES_PLANCHE = {
    "colonnes": ADRESSES_COLONNES,
    "lignes": ADRESSES_LIGNES,
}
ADRESSES_LAYOUT_CODE = "code"
ADRESSES_LAYOUT_LIBELLE = "Texte de l'adresse"
ADRESSES_LAYOUT_KEY = "adresses/layout/code"

CONF_RAYONNAGE = {
    "cle": "rayonnage",
    "nom": "Rayonnage",
    "nom_motif": "de rayonnage",
    "de_layout": "de rayonnage",
    "token": RAYONNAGE_TOKEN,
    "max_compteurs": RAYONNAGE_MAX_COMPTEURS,
    "colonnes": RAYONNAGE_COLONNES,
    "lignes": RAYONNAGE_LIGNES,
    "capacite": RAYONNAGE_CAPACITE,
    "case_w": A4[0] / RAYONNAGE_COLONNES,
    "case_h": A4[1] / RAYONNAGE_LIGNES,
    "marge_haut": 0.0,
    "espace_x": 0.0,
    "espace_y": 0.0,
    "police": RAYONNAGE_POLICE,
    "police_max": RAYONNAGE_POLICE_MAX,
    "rotation": 0.0,
    "zeros_max": RAYONNAGE_ZEROS_MAX,
    "repeat_max": RAYONNAGE_REPEAT_MAX,
    "apercu_max": RAYONNAGE_APERCU_MAX,
    "apercu_pages": RAYONNAGE_APERCU_PAGES,
    "layout_code": RAYONNAGE_LAYOUT_CODE,
    "layout_libelle": RAYONNAGE_LAYOUT_LIBELLE,
    "layout_key": RAYONNAGE_LAYOUT_KEY,
    "layout_defaut_w": 130.0,
    "layout_defaut_h": 36.0,
    "slots_prefix": "slots/rayonnage",
    "canvas_largeur": 560,
    "apercu_largeur": 340.0,
    "layout_dialog_height": 580,
    "cellule_label": "Case de rayonnage",
    "titre_pdf": "Étiquettes de rayonnage",
    "nom_fichier": "rayonnage.pdf",
    "dialogue_pdf": "Enregistrer le PDF de rayonnage",
    "titre_invalide": "Motif de rayonnage invalide",
    "titre_impossible": "Génération du PDF impossible",
    "titre_genere": "PDF de rayonnage généré",
}

CONF_ADRESSES = {
    "cle": "adresses",
    "nom": "Adresses",
    "nom_motif": "d'adresses",
    "de_layout": "d'adresses",
    "token": ADRESSES_TOKEN,
    "max_compteurs": ADRESSES_MAX_COMPTEURS,
    "colonnes": ADRESSES_COLONNES,
    "lignes": ADRESSES_LIGNES,
    "capacite": ADRESSES_CAPACITE,
    "case_w": CONFIG_BOITE["etiq_w"],
    "case_h": CONFIG_BOITE["etiq_h"],
    "marge_haut": CONFIG_BOITE["marge_haut"],
    "espace_x": CONFIG_BOITE["espace_x"],
    "espace_y": CONFIG_BOITE["espace_y"],
    "police": ADRESSES_POLICE,
    "police_max": RAYONNAGE_POLICE_MAX,
    "rotation": -90.0,
    "zeros_max": ADRESSES_ZEROS_MAX,
    "repeat_max": ADRESSES_REPEAT_MAX,
    "apercu_max": ADRESSES_APERCU_MAX,
    "apercu_pages": ADRESSES_APERCU_PAGES,
    "layout_code": ADRESSES_LAYOUT_CODE,
    "layout_libelle": ADRESSES_LAYOUT_LIBELLE,
    "layout_key": ADRESSES_LAYOUT_KEY,
    "layout_defaut_w": 60.0,
    "layout_defaut_h": 170.0,
    "slots_prefix": "slots/adresses",
    "canvas_largeur": 480,
    "apercu_largeur": 340.0,
    "layout_dialog_height": 660,
    "cellule_label": "Étiquette d'adresse",
    "titre_pdf": "Étiquettes d'adresses",
    "nom_fichier": "adresses.pdf",
    "dialogue_pdf": "Enregistrer le PDF d'adresses",
    "titre_invalide": "Motif d'adresses invalide",
    "titre_impossible": "Génération du PDF impossible",
    "titre_genere": "PDF d'adresses généré",
}


def _index_vers_alpha(index):
    index = int(index)
    if index < 0:
        raise ValueError("L'index alphabétique doit être positif ou nul.")
    resultat = ""
    index += 1
    while index > 0:
        index, reste = divmod(index - 1, 26)
        resultat = chr(65 + reste) + resultat
    return resultat


def _alpha_vers_index(valeur):
    texte = str(valeur or "").strip().upper()
    if not texte or any(c < "A" or c > "Z" for c in texte):
        raise ValueError(
            "Les bornes alphabétiques ne doivent contenir que des lettres "
            "de A à Z.")
    index = 0
    for caractere in texte:
        index = index * 26 + (ord(caractere) - 64)
    return index - 1


def _mode_plage(plage):
    if isinstance(plage, dict):
        return str(plage.get("mode", "num")).strip().lower()
    if (isinstance(plage, (tuple, list)) and len(plage) == 3
            and str(plage[0]).lower() in (
                "num", "numerique", "nombre", "number",
                "alpha", "alphabetique", "alphabet")):
        return str(plage[0]).strip().lower()
    return "num"


def _bornes_plage(plage):
    if isinstance(plage, dict):
        return plage.get("debut", 0), plage.get("fin", 0)
    if isinstance(plage, (tuple, list)) and len(plage) == 3:
        return plage[1], plage[2]
    return plage[0], plage[1]


def _valider_repeat_serie(repeat, max_repeat=RAYONNAGE_REPEAT_MAX):
    try:
        repeat = int(repeat)
    except (TypeError, ValueError):
        raise ValueError(
            "Le facteur de répétition est invalide.") from None
    if repeat < 1 or repeat > max_repeat:
        raise ValueError(
            f"Le facteur de répétition doit être entre 1 et "
            f"{max_repeat}.")
    return repeat


def _valider_plage_compteur(index, plage):
    mode = _mode_plage(plage)
    if mode in ("alpha", "alphabetique", "alphabet"):
        debut, fin = _bornes_plage(plage)
        if (isinstance(debut, int) and not isinstance(debut, bool)
                and isinstance(fin, int) and not isinstance(fin, bool)):
            debut_index = debut
            fin_index = fin
        else:
            try:
                debut_index = _alpha_vers_index(debut)
                fin_index = _alpha_vers_index(fin)
            except ValueError as exc:
                raise ValueError(
                    f"Compteur {index} : {exc}") from None
        if debut_index < 0 or fin_index < 0:
            raise ValueError(
                f"Compteur {index} : les bornes alphabétiques sont "
                "invalides.")
        if debut_index > fin_index:
            raise ValueError(
                f"Compteur {index} : le début "
                f"({str(debut).strip().upper()}) doit être inférieur ou "
                f"égal à la fin ({str(fin).strip().upper()}).")
        return {
            "mode": "alpha",
            "debut": debut_index,
            "fin": fin_index,
        }
    if mode not in ("num", "numerique", "nombre", "number"):
        raise ValueError(f"Compteur {index} : le type de compteur est invalide.")
    try:
        debut, fin = _bornes_plage(plage)
        debut = int(debut)
        fin = int(fin)
    except (TypeError, ValueError):
        raise ValueError(
            f"Compteur {index} : la plage est invalide.") from None
    if debut < 0 or fin < 0:
        raise ValueError(
            f"Compteur {index} : les nombres doivent être positifs ou nuls.")
    if debut > fin:
        raise ValueError(
            f"Compteur {index} : le début ({debut}) doit être inférieur "
            f"ou égal à la fin ({fin}).")
    return (debut, fin)


def _valider_serie(motif, plages, nom_motif="de rayonnage",
                   max_compteurs=RAYONNAGE_MAX_COMPTEURS,
                   token=RAYONNAGE_TOKEN):
    motif = str(motif)
    if not motif.strip():
        raise ValueError(f"Saisissez un motif {nom_motif}.")
    nombre_compteurs = motif.count(token)
    if nombre_compteurs > max_compteurs:
        raise ValueError(
            f"Le motif peut contenir au maximum "
            f"{max_compteurs} occurrences de {token}.")
    plages = list(plages or [])
    if len(plages) != nombre_compteurs:
        raise ValueError(
            f"Ajoutez un compteur pour chaque {token} du motif.")
    validees = tuple(
        _valider_plage_compteur(index, plage)
        for index, plage in enumerate(plages, start=1))
    return motif, validees


def _valider_rayonnage(motif, plages):
    motif, plages = _valider_serie(
        motif, plages, "de rayonnage", RAYONNAGE_MAX_COMPTEURS,
        RAYONNAGE_TOKEN)
    if all(
            not isinstance(plage, dict) and len(plage) == 2
            for plage in plages):
        return motif, plages
    return motif, plages


def _valider_adresses(motif, plages):
    return _valider_serie(
        motif, plages, "d'adresses", ADRESSES_MAX_COMPTEURS,
        ADRESSES_TOKEN)


def _valider_repeat_rayonnage(repeat):
    return _valider_repeat_serie(repeat, RAYONNAGE_REPEAT_MAX)


def _total_codes_serie(plages, repeat=1, max_repeat=RAYONNAGE_REPEAT_MAX):
    repeat = _valider_repeat_serie(repeat, max_repeat)
    total = 1
    for plage in plages:
        debut, fin = _bornes_plage(plage)
        if isinstance(plage, dict):
            debut = int(plage["debut"]) if "mode" in plage else int(debut)
            fin = int(plage["fin"])
        else:
            debut = int(debut)
            fin = int(fin)
        total *= fin - debut + 1
    return total * repeat


def _total_codes_rayonnage(plages, repeat=1):
    return _total_codes_serie(plages, repeat, RAYONNAGE_REPEAT_MAX)


def _total_codes_adresses(plages, repeat=1):
    return _total_codes_serie(plages, repeat, ADRESSES_REPEAT_MAX)


def _settings_serie(_conf=None):
    return QSettings(
        QSettings.IniFormat, QSettings.UserScope, "SmartLabel", "SmartLabel")


def _settings_rayonnage():
    return _settings_serie(CONF_RAYONNAGE)


def _settings_adresses():
    return _settings_serie(CONF_ADRESSES)


def _dimensions_case_serie(conf):
    return conf["case_w"], conf["case_h"]


def _dimensions_case_rayonnage():
    return _dimensions_case_serie(CONF_RAYONNAGE)


def _dimensions_case_adresses():
    return _dimensions_case_serie(CONF_ADRESSES)


def _rect_code_serie_defaut(conf):
    case_w, case_h = _dimensions_case_serie(conf)
    w = conf["layout_defaut_w"] / case_w
    h = conf["layout_defaut_h"] / case_h
    return _normaliser_rect_layout({
        "x": (1.0 - w) / 2.0,
        "y": (1.0 - h) / 2.0,
        "w": w,
        "h": h,
    })


def _rect_code_rayonnage_defaut():
    return _rect_code_serie_defaut(CONF_RAYONNAGE)


def _rect_code_adresses_defaut():
    return _rect_code_serie_defaut(CONF_ADRESSES)


def _normaliser_layout_serie(layout, conf):
    code = conf["layout_code"]
    brut = None
    if isinstance(layout, dict):
        brut = layout.get(code)
        if not isinstance(brut, dict) and "x" in layout:
            brut = layout
    if not isinstance(brut, dict):
        return {code: _rect_code_serie_defaut(conf)}
    try:
        rect = _normaliser_rect_layout({
            "x": float(brut.get("x", 0.0)),
            "y": float(brut.get("y", 0.0)),
            "w": float(brut.get("w", 0.1)),
            "h": float(brut.get("h", 0.1)),
        })
    except (TypeError, ValueError):
        rect = _rect_code_serie_defaut(conf)
    return {code: rect}


def _normaliser_layout_rayonnage(layout):
    return _normaliser_layout_serie(layout, CONF_RAYONNAGE)


def _normaliser_layout_adresses(layout):
    return _normaliser_layout_serie(layout, CONF_ADRESSES)


def charger_layout_serie(conf):
    settings = _settings_serie(conf)
    settings.sync()
    if settings.status() != QSettings.NoError:
        raise OSError("Impossible d'accéder aux paramètres de SmartLabel.")
    brut = settings.value(conf["layout_key"])
    if not brut:
        return _normaliser_layout_serie(None, conf)
    try:
        donnees = json.loads(brut)
    except (TypeError, ValueError):
        return _normaliser_layout_serie(None, conf)
    return _normaliser_layout_serie(donnees, conf)


def sauver_layout_serie(layout, conf):
    normalise = _normaliser_layout_serie(layout, conf)
    settings = _settings_serie(conf)
    settings.setValue(
        conf["layout_key"], json.dumps(normalise[conf["layout_code"]]))
    settings.sync()
    if settings.status() != QSettings.NoError:
        raise OSError(
            "Impossible d'enregistrer les paramètres de SmartLabel.")
    return normalise


def charger_layout_rayonnage():
    return charger_layout_serie(CONF_RAYONNAGE)


def sauver_layout_rayonnage(layout):
    return sauver_layout_serie(layout, CONF_RAYONNAGE)


def charger_layout_adresses():
    return charger_layout_serie(CONF_ADRESSES)


def sauver_layout_adresses(layout):
    return sauver_layout_serie(layout, CONF_ADRESSES)


def charger_etat_serie(conf):
    settings = _settings_serie(conf)
    settings.sync()
    if settings.status() != QSettings.NoError:
        raise OSError("Impossible d'accéder aux paramètres de SmartLabel.")
    prefixe = conf["slots_prefix"]
    capacite_serie = conf["capacite"]
    valeur = settings.value(f"{prefixe}/start", 0)
    try:
        valeur = max(0, int(valeur))
    except (TypeError, ValueError) as exc:
        raise ValueError(
            f"Position mémorisée invalide pour « {conf['nom']} ».") from exc
    base = valeur - valeur % capacite_serie
    occ_brut = settings.value(f"{prefixe}/occupied", None)
    if occ_brut is None:
        occ = set(range(valeur % capacite_serie))
    else:
        occ = _normaliser_occupes(
            str(occ_brut).split(","), capacite_serie)
    mode = settings.value(f"{prefixe}/mode", "auto")
    if mode not in ("auto", "manuel"):
        mode = "auto"
    return {"start": base, "occupied": occ, "mode": mode}


def sauver_etat_serie(etat, conf, mode=None):
    settings = _settings_serie(conf)
    prefixe = conf["slots_prefix"]
    capacite_serie = conf["capacite"]
    try:
        base = max(0, int(etat["start"]))
    except (TypeError, ValueError, KeyError) as exc:
        raise ValueError(
            f"Position d'emplacements invalide pour « {conf['nom']} »."
        ) from exc
    base -= base % capacite_serie
    occ = _normaliser_occupes(etat.get("occupied"), capacite_serie)
    settings.setValue(f"{prefixe}/start", base)
    settings.setValue(
        f"{prefixe}/occupied",
        ",".join(str(x) for x in sorted(occ)))
    if mode in ("auto", "manuel"):
        settings.setValue(f"{prefixe}/mode", mode)
    settings.sync()
    if settings.status() != QSettings.NoError:
        raise OSError(
            "Impossible d'enregistrer les paramètres de SmartLabel.")


def charger_etat_rayonnage():
    return charger_etat_serie(CONF_RAYONNAGE)


def sauver_etat_rayonnage(etat, mode=None):
    return sauver_etat_serie(etat, CONF_RAYONNAGE, mode)


def charger_etat_adresses():
    return charger_etat_serie(CONF_ADRESSES)


def sauver_etat_adresses(etat, mode=None):
    return sauver_etat_serie(etat, CONF_ADRESSES, mode)


def _normaliser_planche_serie(start, occupied, conf):
    capacite_serie = conf["capacite"]
    base = max(0, int(start))
    base -= base % capacite_serie
    occ = _normaliser_occupes(occupied, capacite_serie)
    if len(occ) >= capacite_serie:
        base += capacite_serie
        occ = set()
    return base, occ


def _normaliser_planche_rayonnage(start, occupied):
    return _normaliser_planche_serie(start, occupied, CONF_RAYONNAGE)


def _normaliser_planche_adresses(start, occupied):
    return _normaliser_planche_serie(start, occupied, CONF_ADRESSES)


def nb_pages_serie(total, start, occupied, conf):
    if total <= 0:
        return 0
    capacite_serie = conf["capacite"]
    _base, occ = _normaliser_planche_serie(start, occupied, conf)
    libres = capacite_serie - len(occ)
    if total <= libres:
        return 1
    return 1 + math.ceil((total - libres) / capacite_serie)


def nb_pages_rayonnage(total, start=0, occupied=None):
    return nb_pages_serie(total, start, occupied, CONF_RAYONNAGE)


def nb_pages_adresses(total, start=0, occupied=None):
    return nb_pages_serie(total, start, occupied, CONF_ADRESSES)


def _etat_final_serie(total, start, occupied, conf):
    capacite_serie = conf["capacite"]
    base, occ = _normaliser_planche_serie(start, occupied, conf)
    if total <= 0:
        return base, occ
    libres = [
        slot for slot in range(capacite_serie) if slot not in occ]
    if total <= len(libres):
        nouvelle_occ = occ | set(libres[:total])
        if len(nouvelle_occ) >= capacite_serie:
            return base + capacite_serie, set()
        return base, nouvelle_occ
    restant = total - len(libres)
    pages_sup = math.ceil(restant / capacite_serie)
    dernier = restant - (pages_sup - 1) * capacite_serie
    if dernier == capacite_serie:
        return base + (1 + pages_sup) * capacite_serie, set()
    return base + pages_sup * capacite_serie, set(range(dernier))


def _etat_final_rayonnage(total, start=0, occupied=None):
    return _etat_final_serie(total, start, occupied, CONF_RAYONNAGE)


def _etat_final_adresses(total, start=0, occupied=None):
    return _etat_final_serie(total, start, occupied, CONF_ADRESSES)


def _pages_apercu_serie(codes, total, start, occupied, conf,
                        max_pages=None):
    capacite_serie = conf["capacite"]
    if max_pages is None:
        max_pages = conf["apercu_pages"]
    base, occ = _normaliser_planche_serie(start, occupied, conf)
    total_pages = nb_pages_serie(total, base, occ, conf)
    if total_pages == 0:
        return [], 0
    libres0 = [
        slot for slot in range(capacite_serie) if slot not in occ]
    nb_apercu = min(total_pages, max_pages)
    pages = []
    for p in range(nb_apercu):
        cellules = []
        for slot in range(capacite_serie):
            if p == 0:
                if slot in occ:
                    cellules.append(("printed", None))
                    continue
                index = libres0.index(slot)
                if index < total:
                    cellules.append(("new", codes[index]))
                else:
                    cellules.append(("empty", None))
            else:
                index = len(libres0) + (p - 1) * capacite_serie + slot
                if index < total:
                    cellules.append(("new", codes[index]))
                else:
                    cellules.append(("empty", None))
        pages.append(cellules)
    return pages, total_pages


def _pages_apercu_rayonnage(codes, total, start=0, occupied=None,
                            max_pages=RAYONNAGE_APERCU_PAGES):
    return _pages_apercu_serie(
        codes, total, start, occupied, CONF_RAYONNAGE, max_pages)


def _pages_apercu_adresses(codes, total, start=0, occupied=None,
                           max_pages=ADRESSES_APERCU_PAGES):
    return _pages_apercu_serie(
        codes, total, start, occupied, CONF_ADRESSES, max_pages)


def _valider_zeros_serie(zeros, max_zeros=RAYONNAGE_ZEROS_MAX):
    try:
        zeros = int(zeros)
    except (TypeError, ValueError):
        raise ValueError(
            "Le nombre de zéros ajoutés est invalide.") from None
    if zeros < 0 or zeros > max_zeros:
        raise ValueError(
            f"Le nombre de zéros ajoutés doit être entre 0 et "
            f"{max_zeros}.")
    return zeros


def _valider_zeros_rayonnage(zeros):
    return _valider_zeros_serie(zeros, RAYONNAGE_ZEROS_MAX)


def _valider_zeros_adresses(zeros):
    return _valider_zeros_serie(zeros, ADRESSES_ZEROS_MAX)


def _sequence_serie(motif, plages, zeros=0, repeat=1,
                    conf=CONF_RAYONNAGE):
    repeat = _valider_repeat_serie(repeat, conf["repeat_max"])
    if not plages:
        for _ in range(repeat):
            yield motif
        return
    largeur = zeros + 1
    morceaux = motif.split(conf["token"])
    plages_valeurs = []
    for plage in plages:
        if isinstance(plage, dict):
            debut = int(plage["debut"])
            fin = int(plage["fin"])
            plages_valeurs.append(
                [_index_vers_alpha(valeur)
                 for valeur in range(debut, fin + 1)])
        else:
            debut, fin = _bornes_plage(plage)
            debut = int(debut)
            fin = int(fin)
            plages_valeurs.append(
                [str(valeur).zfill(largeur)
                 for valeur in range(debut, fin + 1)])
    for _ in range(repeat):
        for valeurs in product(*plages_valeurs):
            code = [morceaux[0]]
            for index, valeur in enumerate(valeurs):
                code.append(valeur)
                code.append(morceaux[index + 1])
            yield "".join(code)


def _sequence_rayonnage(motif, plages, zeros=0, repeat=1):
    return _sequence_serie(motif, plages, zeros, repeat, CONF_RAYONNAGE)


def _sequence_adresses(motif, plages, zeros=0, repeat=1):
    return _sequence_serie(motif, plages, zeros, repeat, CONF_ADRESSES)


def codes_serie(motif, plages, conf, limite=None, zeros=0, repeat=1,
                valide=False):
    if not valide:
        motif, plages = _valider_serie(
            motif, plages, conf["nom_motif"], conf["max_compteurs"],
            conf["token"])
    zeros = _valider_zeros_serie(zeros, conf["zeros_max"])
    repeat = _valider_repeat_serie(repeat, conf["repeat_max"])
    resultat = []
    if limite is not None and limite <= 0:
        return resultat
    for code in _sequence_serie(motif, plages, zeros, repeat, conf):
        resultat.append(code)
        if limite is not None and len(resultat) >= limite:
            break
    return resultat


def codes_rayonnage(motif, plages, limite=None, zeros=0, repeat=1):
    return codes_serie(
        motif, plages, CONF_RAYONNAGE, limite, zeros, repeat)


def codes_adresses(motif, plages, limite=None, zeros=0, repeat=1):
    return codes_serie(
        motif, plages, CONF_ADRESSES, limite, zeros, repeat)


def _dessiner_code_serie(c, code, x1, y1, cell_width, cell_height, rect,
                         conf):
    rotation = float(conf.get("rotation", 0.0))
    tourne = abs(rotation % 180.0) > 1e-6
    if tourne:
        largeur = max(1.0, rect["h"] * cell_height)
        hauteur = max(1.0, rect["w"] * cell_width)
    else:
        largeur = max(1.0, rect["w"] * cell_width)
        hauteur = max(1.0, rect["h"] * cell_height)
    taille, lignes = _placer_texte_rect(
        str(code), conf["police"], largeur, hauteur,
        conf["police_max"], False)
    if not lignes:
        return
    if tourne:
        centre_x = x1 + (rect["x"] + rect["w"] / 2.0) * cell_width
        centre_y = y1 + (
            1.0 - rect["y"] - rect["h"] / 2.0) * cell_height
        c.saveState()
        c.translate(centre_x, centre_y)
        c.rotate(rotation)
        c.setFont(conf["police"], taille)
        c.drawCentredString(0, -0.2 * taille, lignes[0])
        c.restoreState()
        return
    c.setFont(conf["police"], taille)
    text_x = x1 + (rect["x"] + rect["w"] / 2.0) * cell_width
    rect_bottom = y1 + (1.0 - rect["y"] - rect["h"]) * cell_height
    text_y = rect_bottom + (hauteur - taille) / 2.0 + 0.3 * taille
    c.drawCentredString(text_x, text_y, lignes[0])


def _dessiner_code_rayonnage(c, code, x1, y1, cell_width, cell_height, rect):
    _dessiner_code_serie(
        c, code, x1, y1, cell_width, cell_height, rect, CONF_RAYONNAGE)


def _dessiner_code_adresses(c, code, x1, y1, cell_width, cell_height, rect):
    _dessiner_code_serie(
        c, code, x1, y1, cell_width, cell_height, rect, CONF_ADRESSES)


def generer_pdf_serie(motif, plages, chemin, conf, zeros=0, start=0,
                      occupied=None, repeat=1, layout=None):
    motif, plages = _valider_serie(
        motif, plages, conf["nom_motif"], conf["max_compteurs"],
        conf["token"])
    zeros = _valider_zeros_serie(zeros, conf["zeros_max"])
    repeat = _valider_repeat_serie(repeat, conf["repeat_max"])
    layout = _normaliser_layout_serie(layout, conf)
    rect_code = layout[conf["layout_code"]]
    total = _total_codes_serie(plages, repeat, conf["repeat_max"])
    capacite_serie = conf["capacite"]
    _base, occ = _normaliser_planche_serie(start, occupied, conf)
    libres0 = [
        slot for slot in range(capacite_serie) if slot not in occ]
    width, height = A4
    case_width = conf["case_w"]
    case_height = conf["case_h"]
    colonnes = conf["colonnes"]
    lignes = conf["lignes"]
    espace_x = conf["espace_x"]
    espace_y = conf["espace_y"]
    marge_haut = conf["marge_haut"]
    largeur_planche = colonnes * case_width + (colonnes - 1) * espace_x
    depart_x = (width - largeur_planche) / 2.0
    c = canvas.Canvas(chemin, pagesize=A4)
    c.setTitle(conf["titre_pdf"])
    page_courante = 0
    for index, code in enumerate(
            _sequence_serie(motif, plages, zeros, repeat, conf)):
        if index < len(libres0):
            page = 0
            slot = libres0[index]
        else:
            reste = index - len(libres0)
            page = 1 + reste // capacite_serie
            slot = reste % capacite_serie
        if page != page_courante:
            c.showPage()
            page_courante = page
        row = slot // colonnes
        col = slot % colonnes
        x1 = depart_x + col * (case_width + espace_x)
        y1 = (height - marge_haut - case_height
              - row * (case_height + espace_y))
        _dessiner_code_serie(
            c, code, x1, y1, case_width, case_height, rect_code, conf)
    c.save()
    return total


def generer_pdf_rayonnage(motif, plages, chemin, zeros=0, start=0,
                          occupied=None, repeat=1, layout=None):
    return generer_pdf_serie(
        motif, plages, chemin, CONF_RAYONNAGE, zeros, start, occupied,
        repeat, layout)


def generer_pdf_adresses(motif, plages, chemin, zeros=0, start=0,
                         occupied=None, repeat=1, layout=None):
    return generer_pdf_serie(
        motif, plages, chemin, CONF_ADRESSES, zeros, start, occupied,
        repeat, layout)


# ========= GÉNÉRATION HORS THREAD GUI =========
class GenererPdfThread(QThread):
    """Génère les PDF dans un thread secondaire : l'interface reste réactive,
    avec progression page par page et arrêt possible."""
    progression = Signal(int, str)
    termine = Signal(list, dict)
    annule = Signal(list, dict)
    echec = Signal(str, list, dict)

    def __init__(self, taches, options, etats_depart, parent=None):
        """taches : [{cle, suffixe, config, etiquettes, start, occupied,
        new_start, new_occupied, chemin}] ; etats_depart : {cle: {start,
        occupied}}."""
        super().__init__(parent)
        self.taches = taches
        self.options = options
        self.etats_depart = {
            cle: {"start": int(etat["start"]),
                  "occupied": set(etat.get("occupied") or ())}
            for cle, etat in etats_depart.items()}

    def run(self):
        chemins = []
        etats = {
            cle: {"start": int(etat["start"]),
                  "occupied": set(etat.get("occupied") or ())}
            for cle, etat in self.etats_depart.items()}
        courant = None
        try:
            base = 0
            for t in self.taches:
                if self.isInterruptionRequested():
                    self.annule.emit(chemins, etats)
                    return
                os.makedirs(os.path.dirname(t["chemin"]), exist_ok=True)
                nb = nb_pages_pdf(t["config"], len(t["etiquettes"]),
                                  t["start"], t.get("occupied"))
                total = nb
                suffixe = t["suffixe"]
                self.progression.emit(base, f"{suffixe} : préparation…")

                def cb(n, label, base=base, suffixe=suffixe):
                    self.progression.emit(base + n, f"{suffixe} : {label}")

                def arret():
                    return self.isInterruptionRequested()

                courant = t["chemin"]
                ok = generer_pdf_slots(
                    t["etiquettes"], t["config"], t["chemin"], t["start"],
                    self.options,
                    progression=cb, annule=arret,
                    occupied=t.get("occupied"))
                if not ok:
                    self.annule.emit(chemins, etats)
                    return
                courant = None
                chemins.append(t["chemin"])
                if t["cle"] is not None:
                    etats[t["cle"]] = {
                        "start": t["new_start"],
                        "occupied": set(t.get("new_occupied") or ())}
                base += total
            self.termine.emit(chemins, etats)
        except Exception as exc:  # noqa: BLE001
            if courant:
                _supprimer(courant)
            self.echec.emit(str(exc), chemins, etats)


class CalculerSelectionThread(QThread):
    resultat_pret = Signal(object)
    erreur = Signal(str)

    def __init__(self, selection, lignes, parent=None,
                 priorite_direction_service="direction",
                 obligatoires=None):
        super().__init__(parent)
        self.selection = selection
        self.lignes = lignes
        self.priorite_direction_service = priorite_direction_service
        self.obligatoires = dict(obligatoires or {})

    def run(self):
        try:
            self.resultat_pret.emit(
                construire_etiquettes(
                    self.selection, self.lignes,
                    self.priorite_direction_service,
                    obligatoires=self.obligatoires))
        except Exception as exc:
            self.erreur.emit(str(exc))


# ========= DIALOGUE : SÉLECTION MANUELLE DES COLONNES =========
class ColonnesDialog(QDialog):
    def __init__(self, parent, entete, cols_detectees, obligatoires=None):
        super().__init__(parent)
        self.setWindowTitle("Sélection des colonnes")
        self.setMinimumWidth(520)
        self.result_cols = dict(cols_detectees)
        self.obligatoires = dict(obligatoires or {})

        layout = QVBoxLayout(self)
        intro = QLabel(
            "Choisissez la colonne Excel correspondant à chaque champ. "
            "« Conditionnement » indique Boite ou Chrono. "
            "Les champs marqués d'un astérisque sont obligatoires.")
        intro.setProperty("role", "hint")
        intro.setWordWrap(True)
        layout.addWidget(intro)

        noms = ["(aucune)"] + [
            f"{chr(65 + i) if i < 26 else i + 1}: {v}"
            for i, v in enumerate(entete) if v is not None and str(v).strip()
        ]
        self.combos = {}
        for champ, label, _requis in CHAMPS:
            requis = est_champ_obligatoire(champ, self.obligatoires)
            row = QHBoxLayout()
            titre = QLabel(label + (" *" if requis else ""))
            titre.setFixedWidth(150)
            row.addWidget(titre)
            combo = QComboBox()
            combo.addItems(noms)
            detecte = cols_detectees.get(champ)
            if detecte is not None and detecte + 1 < len(noms):
                combo.setCurrentIndex(detecte + 1)
            else:
                combo.setCurrentIndex(0)
            row.addWidget(combo, 1)
            self.combos[champ] = combo
            layout.addLayout(row)

        note = QLabel("* champs obligatoires")
        note.setProperty("role", "hint")
        layout.addWidget(note)

        boutons = QHBoxLayout()
        boutons.addStretch(1)
        annuler = QPushButton("Annuler")
        annuler.setProperty("role", "ghost")
        annuler.clicked.connect(self.reject)
        boutons.addWidget(annuler)
        ok = QPushButton("Valider")
        ok.setProperty("role", "primary")
        ok.clicked.connect(self._valider)
        boutons.addWidget(ok)
        layout.addLayout(boutons)

    def _valider(self):
        cols = {}
        for champ, _label, _requis in CHAMPS:
            index = self.combos[champ].currentIndex()
            cols[champ] = None if index <= 0 else index - 1
            if (est_champ_obligatoire(champ, self.obligatoires)
                    and cols[champ] is None):
                QMessageBox.warning(
                    self, "Champ obligatoire",
                    f"La colonne « {champ} » est obligatoire.")
                return
        self.result_cols = cols
        self.accept()

    def values(self):
        return self.result_cols


# ========= RENDU D'ÉTIQUETTE COMME DANS LE PDF =========
_cache_pixmaps = {}


def _charger_pixmap(chemin):
    pix = _cache_pixmaps.get(chemin)
    if pix is None:
        pix = QPixmap(chemin)
        _cache_pixmaps[chemin] = pix
    return pix


class EtiquetteWidget(QWidget):
    """Dessine une étiquette comme dessiner_etiquette() du moteur PDF.

    Mêmes formules de position/taille (reportlab, points) mais rendu QPainter :
    la cellule est le cadre etiq_w × etiq_h et le contenu est tourné comme
    dans le PDF (cote en haut en orientation de lecture).
    """

    def __init__(self, etiq, config, options, largeur_px, hauteur_px,
                 parent=None):
        super().__init__(parent)
        self.etiq = etiq
        self.config = config
        self.options = {"logo_haut": False, "logo_bas": False,
                        "logo_haut_chemin": "",
                        "logo_haut_h": 18.0,
                        "logo_bas_chemin": "",
                        "logo_bas_h": 18.0,
                        "texte_traite_par": ""}
        if options:
            self.options.update(options)
        self.setFixedSize(largeur_px, hauteur_px)

    # --- repere moteur (origine au centre, y en haut) -> repere Qt (y en bas)
    def _ech(self):
        return self.width() / self.config["etiq_w"]

    def _pt(self, lx, ly):
        s = self._ech()
        return QPointF(self.width() / 2 + ly * s,
                       self.height() / 2 + lx * s)

    def _rect(self, lx, ly, lw, lh):
        s = self._ech()
        return QRectF(self.width() / 2 + ly * s,
                      self.height() / 2 + lx * s,
                      lh * s, lw * s)

    def _police(self, gras, taille_pt):
        font = QFont("Helvetica")
        font.setBold(gras)
        font.setPixelSize(max(1, round(taille_pt * self._ech())))
        return font

    def _texte_centre(self, p, ly, texte, font, lx=0):
        """Replica de c.drawCentredString(lx, ly, texte)."""
        p.save()
        p.setFont(font)
        p.translate(self._pt(lx, ly))
        p.rotate(90)  # meme orientation que rotate(-90) du moteur (y Qt inverse)
        metrics = QFontMetrics(font)
        p.drawText(QPointF(-metrics.horizontalAdvance(texte) / 2, 0), texte)
        p.restore()

    def _paint_layout(self, p):
        layout = layout_effectif(self.config, self.etiq[0])
        if not layout:
            return False
        cfg = dict(self.config)
        cfg["zone_w"] = cfg["etiq_h"]
        cfg["zone_h"] = cfg["etiq_w"]
        s = self._ech()
        zone_w = cfg["zone_w"]
        zone_h = cfg["zone_h"]

        def centre_rect(rect):
            px = (rect["x"] + rect["w"] / 2) * self.width()
            py = (rect["y"] + rect["h"] / 2) * self.height()
            lx = (py - self.height() / 2) / s
            ly = (px - self.width() / 2) / s
            largeur = rect["h"] * cfg["etiq_h"]
            hauteur = rect["w"] * cfg["etiq_w"]
            return lx, ly, largeur, hauteur

        def texte(nom, valeur, police, max_taille, retour=True):
            rect = layout.get(nom)
            if not rect or not valeur:
                return
            lx, ly, largeur, hauteur = centre_rect(rect)
            taille, lignes = _placer_texte_rect(
                valeur, police, largeur, hauteur, max_taille, retour)
            if not lignes:
                return
            font = self._police(police != "Helvetica", taille)
            pas = 1.2 * taille
            haut = (len(lignes) - 1) * pas / 2
            for index, ligne in enumerate(lignes):
                self._texte_centre(
                    p, ly + haut - index * pas - 0.35 * taille,
                    ligne, font, lx)

        def logo(nom, chemin):
            rect = layout.get(nom)
            if not rect or not chemin:
                return
            pix = _charger_pixmap(chemin)
            if pix.isNull():
                return
            lx, ly, largeur, hauteur = centre_rect(rect)
            cible = pix.scaled(max(1, round(largeur * s)),
                               max(1, round(hauteur * s)),
                               Qt.KeepAspectRatio, Qt.SmoothTransformation)
            p.save()
            p.translate(self._pt(lx, ly))
            p.rotate(90)
            p.drawPixmap(
                QPointF(-cible.width() / 2, -cible.height() / 2), cible)
            p.restore()

        cote, direction, type_doc = self.etiq[:3]
        texte("numero", str(cote), "Helvetica-Bold",
              LAYOUT_POLICE_MAX_NUMERO, False)
        texte("direction", str(direction).upper(), "Helvetica-Bold",
              LAYOUT_POLICE_MAX_TEXTE)
        if type_doc:
            texte("type", re.sub(
                r"(?i)\bpre\s*commission+\w*", "PRE\nCOMMISSIONING",
                str(type_doc)).upper(), "Helvetica-Bold",
                LAYOUT_POLICE_MAX_TEXTE)
        texte("traite_par",
              str(self.options.get("texte_traite_par") or "").strip(),
              "Helvetica", LAYOUT_POLICE_MAX_TRAITE_PAR)
        if self.options.get("logo_haut"):
            logo("logo_haut", self.options.get("logo_haut_chemin") or "")
        if self.options.get("logo_bas"):
            logo("logo_bas", self.options.get("logo_bas_chemin") or "")
        return True

    def _image(self, p, chemin, lx, ly, lw, lh):
        s = self._ech()
        # Même rotation que le texte (repère local du PDF) : l'image est
        # dessinée dans le repère tourné, comme dessiner_etiquette().
        pix = _charger_pixmap(chemin)
        if pix.isNull():
            return
        boite_w = max(1, round(lw * s))
        boite_h = max(1, round(lh * s))
        cible = pix.scaled(boite_w, boite_h, Qt.KeepAspectRatio,
                           Qt.SmoothTransformation)
        p.save()
        p.translate(self._pt(lx + lw / 2, ly + lh / 2))
        p.rotate(90)
        p.drawPixmap(QPointF(-cible.width() / 2, -cible.height() / 2), cible)
        p.restore()

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.TextAntialiasing, True)
        p.fillRect(self.rect(), QColor("#ffffff"))

        if layout_effectif(self.config, self.etiq[0]):
            self._paint_layout(p)
            p.setPen(QPen(QColor("#1a73e8"), 2))
            p.drawRect(self.rect().adjusted(1, 1, -2, -2))
            return

        config = self.config
        zone_w = config["etiq_h"]
        zone_h = config["etiq_w"]
        cote, direction, type_doc = self.etiq[:3]

        chemin_haut = self.options.get("logo_haut_chemin") or ""
        image_haut = bool(
            self.options.get("logo_haut")
            and chemin_haut
            and not _charger_pixmap(chemin_haut).isNull())
        haut_h = (hauteur_logo_haut(self.options.get("logo_haut_h", 14.0))
            if image_haut else 0)

        chemin_bas = self.options.get("logo_bas_chemin") or ""
        bas_w = 40 * mm
        bas_h = hauteur_logo_bas(
            config, self.options.get("logo_bas_h", 14.0))
        image_bas = bool(
            self.options.get("logo_bas", False)
            and chemin_bas
            and not _charger_pixmap(chemin_bas).isNull())
        texte_tp = str(self.options.get("texte_traite_par") or "").strip()
        config["zone_w"] = zone_w
        config["zone_h"] = zone_h
        limite_basse = -zone_h / 2 + 2 * mm
        if image_bas:
            haut_logo = (-zone_h / 2
                         + config.get("marge_logo_bas", 3 * mm) + bas_h)
            limite_basse = max(limite_basse, haut_logo + 2 * mm)
        y_texte_tp = None
        if texte_tp:
            y_texte_tp = position_texte_traite_par(
                config, bas_h, image_bas)
            limite_basse = max(
                limite_basse, y_texte_tp + 0.72 * 12 + 2 * mm)
        texte_layout = calculer_layout_textes(
            cote, direction, type_doc, config, haut_h, limite_basse)
        for texte, taille, y in texte_layout:
            self._texte_centre(p, y, texte, self._police(True, taille))

        if image_haut:
            haut_w = 40 * mm
            self._image(p, chemin_haut, -haut_w / 2,
                        zone_h / 2 - 1.2 * mm - haut_h, haut_w, haut_h)

        if texte_tp:
            self._texte_centre(
                p, y_texte_tp, texte_tp, self._police(False, 12))

        if image_bas:
            self._image(p, chemin_bas, -bas_w / 2,
                        -zone_h / 2 + config.get("marge_logo_bas", 3 * mm),
                        bas_w, bas_h)

        # ----- contour de l'emplacement -----
        p.setPen(QPen(QColor("#1a73e8"), 2))
        p.drawRect(self.rect().adjusted(1, 1, -2, -2))


class _SlotClickMixin:
    """Rend un widget cliquable pour cocher/décocher un emplacement."""

    def _init_slot_click(self, on_click):
        self._slot_click = on_click
        self.setCursor(Qt.PointingHandCursor)

    def mousePressEvent(self, event):
        if event.button() == Qt.LeftButton and self._slot_click:
            self._slot_click()
            event.accept()
            return
        super().mousePressEvent(event)


class SlotClickFrame(_SlotClickMixin, QFrame):
    def __init__(self, on_click=None, parent=None):
        super().__init__(parent)
        self._init_slot_click(on_click)


class SlotClickEtiquette(_SlotClickMixin, EtiquetteWidget):
    def __init__(self, *args, on_click=None, **kwargs):
        super().__init__(*args, **kwargs)
        self._init_slot_click(on_click)


class CorrectionNonRendusDialog(QDialog):
    def __init__(self, parent, non_rendus, lignes, colonnes):
        super().__init__(parent)
        self.setWindowTitle("Corriger les données non conformes")
        self.resize(900, 520)
        self.continuer_sans_restants = False
        lignes_par_num = {ligne.num: ligne for ligne in lignes}
        raisons = {}
        for numero, cote, motif in non_rendus:
            entree = raisons.setdefault(numero, {"cote": cote, "motifs": []})
            if motif not in entree["motifs"]:
                entree["motifs"].append(motif)
        numeros = list(raisons)

        layout = QVBoxLayout(self)
        intro = QLabel(
            f"{len(numeros)} ligne(s) ne satisfont pas les critères. "
            "Double-cliquez sur une cellule modifiable pour corriger les "
            "données. Les changements s'appliquent à cette session "
            "(aperçu et PDF) sans modifier le fichier Excel. Les lignes qui "
            "restent non conformes ne seront pas imprimées.")
        intro.setWordWrap(True)
        layout.addWidget(intro)

        table = QTableWidget(len(numeros), 6)
        table.setHorizontalHeaderLabels(
            ["Ligne Excel", "Cote", "Direction", "Type documentaire",
             "Service", "Raison"])
        table.setEditTriggers(
            QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed)
        table.setSelectionBehavior(QAbstractItemView.SelectRows)
        table.setSelectionMode(QAbstractItemView.SingleSelection)
        table.setWordWrap(True)
        table.setMaximumHeight(330)
        header = table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        for col in (1, 2, 3, 4):
            header.setSectionResizeMode(col, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.Stretch)

        self._row_numbers = numeros
        self._fields = (
            ("cote", "cote", 1),
            ("direction", "direction", 2),
            ("type_doc", "typedocumentaire", 3),
            ("service", "service", 4),
        )
        self._table = table
        for row, numero in enumerate(numeros):
            ligne = lignes_par_num.get(numero)
            table.setItem(row, 0, self._readonly_item(numero))
            for attribut, champ, col in self._fields:
                valeur = getattr(ligne, attribut, "") if ligne else ""
                item = QTableWidgetItem(str(valeur or ""))
                if colonnes.get(champ) is not None:
                    item.setFlags(
                        Qt.ItemIsEnabled | Qt.ItemIsSelectable
                        | Qt.ItemIsEditable)
                else:
                    item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                table.setItem(row, col, item)
            table.setItem(
                row, 5,
                self._readonly_item(" ; ".join(raisons[numero]["motifs"])))
        layout.addWidget(table, 1)

        boutons = QHBoxLayout()
        boutons.addStretch(1)
        annuler = QPushButton("Annuler")
        annuler.setProperty("role", "ghost")
        annuler.clicked.connect(self.reject)
        boutons.addWidget(annuler)
        verifier = QPushButton("Appliquer et vérifier")
        verifier.setProperty("role", "ghost")
        verifier.clicked.connect(self.accept)
        boutons.addWidget(verifier)
        continuer = QPushButton("Appliquer et continuer")
        continuer.setProperty("role", "primary")
        continuer.clicked.connect(self._continuer)
        boutons.addWidget(continuer)
        layout.addLayout(boutons)
        verifier.setDefault(True)

    @staticmethod
    def _readonly_item(value):
        item = QTableWidgetItem(str(value))
        item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        return item

    def corrections(self):
        changements = {}
        for row, numero in enumerate(self._row_numbers):
            valeurs = {}
            for attribut, _champ, col in self._fields:
                item = self._table.item(row, col)
                valeurs[attribut] = item.text().strip() if item else ""
            changements[numero] = valeurs
        return changements

    def _continuer(self):
        self.continuer_sans_restants = True
        self.accept()


# ========= ÉDITEUR VISUEL DE MISE EN PAGE =========


class ElementBox(QFrame):
    """Cadre déplaçable/redimensionnable d'un élément d'étiquette."""

    MARGE_POIGNEE = 18

    def __init__(self, canvas, nom, libelle, parent=None):
        super().__init__(parent)
        self.canvas = canvas
        self.nom = nom
        self._mode = None
        self._dernier = None
        self.setMouseTracking(True)
        self.setCursor(Qt.SizeAllCursor)
        self.setStyleSheet(
            "ElementBox { background: rgba(26, 115, 232, 28);"
            " border: 2px solid #1a73e8; border-radius: 3px; }")
        etiquette = QLabel(libelle, self)
        etiquette.setAttribute(Qt.WA_TransparentForMouseEvents, True)
        etiquette.setStyleSheet(
            "QLabel { background: transparent; color: #0b57d0;"
            " font-size: 10px; font-weight: 600; }")
        etiquette.move(4, 2)

    def paintEvent(self, event):
        super().paintEvent(event)
        p = QPainter(self)
        p.setPen(QPen(QColor("#0b57d0"), 2))
        cote_x = self.width() - 4
        cote_y = self.height() - 4
        for decalage in (0, 5, 10):
            p.drawLine(cote_x - decalage, cote_y, cote_x, cote_y - decalage)

    def _sur_poignee(self, pos):
        return QRect(
            self.width() - self.MARGE_POIGNEE,
            self.height() - self.MARGE_POIGNEE,
            self.MARGE_POIGNEE, self.MARGE_POIGNEE).contains(pos)

    def mousePressEvent(self, event):
        if event.button() != Qt.LeftButton:
            return super().mousePressEvent(event)
        self.canvas.selectionner(self.nom)
        pos = event.position().toPoint()
        self._mode = "resize" if self._sur_poignee(pos) else "move"
        self._dernier = event.globalPosition()
        event.accept()

    def mouseMoveEvent(self, event):
        if not self._mode:
            pos = event.position().toPoint()
            self.setCursor(
                Qt.SizeFDiagCursor if self._sur_poignee(pos)
                else Qt.SizeAllCursor)
            return super().mouseMoveEvent(event)
        courant = event.globalPosition()
        delta = courant - self._dernier
        self._dernier = courant
        if self._mode == "move":
            self.canvas.deplacer(self.nom, delta.x(), delta.y())
        else:
            self.canvas.redimensionner(self.nom, delta.x(), delta.y())
        event.accept()

    def mouseReleaseEvent(self, event):
        self._mode = None
        self._dernier = None
        event.accept()


class LayoutCanvas(QWidget):
    """Étiquette WYSIWYG avec cadres d'éléments déplaçables."""

    def __init__(self, config, etiquette, options, layout, parent=None,
                 on_change=None, on_select=None):
        super().__init__(parent)
        self.config = dict(config)
        self.config.pop("layouts_locaux", None)
        self.options = dict(options)
        self.layouts = {
            nom: dict(rect) for nom, rect in (layout or {}).items()}
        self.config["layout_personnalise"] = self.layouts
        self.modifie = False
        self.on_change = on_change
        self.on_select = on_select
        self.selection = None
        etiq_w = self.config["etiq_w"]
        etiq_h = self.config["etiq_h"]
        self.echelle = min(700.0 / etiq_w, 470.0 / etiq_h)
        largeur = max(120, round(etiq_w * self.echelle))
        hauteur = max(80, round(etiq_h * self.echelle))
        self.setFixedSize(largeur, hauteur)
        self.sticker = EtiquetteWidget(
            etiquette, self.config, self.options, largeur, hauteur, parent=self)
        self._cadres = {}
        self._construire_cadres()

    def _geometrie(self, rect):
        return QRect(
            round(rect["x"] * self.width()),
            round(rect["y"] * self.height()),
            max(12, round(rect["w"] * self.width())),
            max(10, round(rect["h"] * self.height())))

    def _construire_cadres(self):
        for cadre in self._cadres.values():
            cadre.deleteLater()
        self._cadres = {}
        for nom, rect in self.layouts.items():
            libelle = dict(ELEMENTS_LAYOUT).get(nom, nom)
            cadre = ElementBox(self, nom, libelle, self)
            cadre.setGeometry(self._geometrie(rect))
            cadre.show()
            cadre.raise_()
            self._cadres[nom] = cadre

    def selectionner(self, nom, notifier=True):
        if nom not in self.layouts:
            return
        self.selection = nom
        cadre = self._cadres.get(nom)
        if cadre is not None:
            cadre.raise_()
        if notifier and callable(self.on_select):
            self.on_select(nom)

    def definir_element(self, nom, rect):
        if nom not in self.layouts:
            return
        self.layouts[nom] = _normaliser_rect_layout(rect)
        self._maj(nom)

    def _signaler(self):
        self.modifie = True
        if callable(self.on_change):
            self.on_change()

    def _maj(self, nom):
        self.layouts[nom] = _normaliser_rect_layout(self.layouts[nom])
        cadre = self._cadres.get(nom)
        if cadre:
            cadre.setGeometry(self._geometrie(self.layouts[nom]))
        self.sticker.update()
        self._signaler()

    def deplacer(self, nom, dx, dy):
        rect = dict(self.layouts[nom])
        rect["x"] = _borner_origine_layout(
            rect["x"] + dx / self.width(), rect["w"])
        rect["y"] = _borner_origine_layout(
            rect["y"] + dy / self.height(), rect["h"])
        self.layouts[nom] = rect
        self._maj(nom)

    def redimensionner(self, nom, dx, dy):
        rect = dict(self.layouts[nom])
        rect["w"] = _borner_taille_layout(
            rect["w"] + dx / self.width(), rect["x"])
        rect["h"] = _borner_taille_layout(
            rect["h"] + dy / self.height(), rect["y"])
        self.layouts[nom] = rect
        self._maj(nom)

    def reinitialiser(self, layout):
        self.layouts = {
            nom: dict(rect) for nom, rect in (layout or {}).items()}
        self.config["layout_personnalise"] = self.layouts
        self.sticker.config["layout_personnalise"] = self.layouts
        self.sticker.update()
        self._construire_cadres()
        self._signaler()


def _rects_editeur(config, etiquette, options):
    rects = rects_par_defaut(
        config, etiquette[0], etiquette[1], etiquette[2], options)
    repli = {
        "numero": (0.22, 0.04, 0.56, 0.20),
        "direction": (0.28, 0.30, 0.44, 0.08),
        "type": (0.08, 0.42, 0.84, 0.20),
        "traite_par": (0.28, 0.82, 0.44, 0.08),
    }
    for nom, (x, y, w, h) in repli.items():
        if nom in rects:
            continue
        if nom == "traite_par":
            y = max(0.02, min(0.80, y))
            if "logo_bas" in rects:
                bas = rects["logo_bas"]
                y = max(0.02, bas["y"] - h - 0.01)
        rects[nom] = _normaliser_rect_layout(
            {"x": x, "y": y, "w": w, "h": h})
    for nom in ("logo_haut", "logo_bas"):
        if nom not in rects:
            continue
        actif = options.get(
            "logo_haut" if nom == "logo_haut" else "logo_bas")
        chemin = options.get(
            "logo_haut_chemin" if nom == "logo_haut" else "logo_bas_chemin")
        if not actif or not chemin or not os.path.isfile(chemin):
            rects.pop(nom, None)
    return rects


class LayoutEditorDialog(QDialog):
    """Éditeur visuel global ou local par étiquette."""

    @staticmethod
    def _copie_elements(elements):
        return {nom: dict(rect)
                for nom, rect in (elements or {}).items()}

    @staticmethod
    def _normaliser_elements(elements):
        resultat = {}
        for nom, _libelle in ELEMENTS_LAYOUT:
            rect = (elements or {}).get(nom)
            if rect:
                resultat[nom] = _normaliser_rect_layout(rect)
        return resultat

    @staticmethod
    def _libelle_modele(etiquette):
        cote = str(etiquette[0] or "Sans cote")
        direction = str(etiquette[1] or "—")
        type_doc = str(etiquette[2] or "—")
        return f"{cote} · {direction} · {type_doc}"

    @staticmethod
    def _infobulle_modele(etiquette):
        return (
            f"Cote : {etiquette[0] or '—'}\n"
            f"Direction : {etiquette[1] or '—'}\n"
            f"Type documentaire : {etiquette[2] or '—'}")

    def __init__(self, parent, layouts, options, modeles,
                 layouts_locaux=None):
        super().__init__(parent)
        self.setWindowTitle("Changer la position et la taille des éléments")
        self.resize(1040, 860)
        self._options = dict(options or {})
        self._modeles = {}
        for cle, _nom, _config in DISPOSITIONS:
            items = list((modeles or {}).get(cle) or [])
            items = [tuple(item) for item in items if len(item) >= 3]
            if not items:
                items = [("0001", "DIRECTION", "TYPE",
                          frozenset((cle,)))]
            self._modeles[cle] = items
        self.global_seulement = False
        self.defaut_global_cle = None
        self._global = {}
        self._locaux = {}
        self._defauts_globaux = {}
        for cle, _nom, _config in DISPOSITIONS:
            self._global[cle] = self._normaliser_elements(
                (layouts or {}).get(cle))
            self._defauts_globaux[cle] = (
                self._copie_elements(self._global[cle])
                if self._global[cle] else None)
            par_cote = {}
            for cote, elements in ((layouts_locaux or {}).get(cle) or {}).items():
                normalises = self._normaliser_elements(elements)
                if normalises:
                    par_cote[str(cote)] = normalises
            self._locaux[cle] = par_cote
        for cle, _nom, config in DISPOSITIONS:
            if not self._global[cle]:
                modele = self._modeles[cle][0]
                self._global[cle] = self._normaliser_elements(
                    _rects_editeur(config, modele, self._options))
        self._vues = {}
        self._synchro_valeurs = False

        layout = QVBoxLayout(self)
        aide = QLabel(
            "Choisissez une étiquette modèle, puis réglez sa position et sa "
            "taille. « Toutes les étiquettes » applique le réglage à toute la "
            "planche ; « Cette étiquette seulement » crée une personnalisation "
            "locale pour cette cote. Les onglets Boite et Chrono restent "
            "indépendants.")
        aide.setProperty("role", "hint")
        aide.setWordWrap(True)
        layout.addWidget(aide)

        self.tabs = QTabWidget()
        layout.addWidget(self.tabs, 1)
        for cle, nom, _config in DISPOSITIONS:
            conteneur = QWidget()
            vbox = QVBoxLayout(conteneur)
            vbox.setContentsMargins(8, 8, 8, 8)
            vbox.setSpacing(7)

            barre = QHBoxLayout()
            barre.setSpacing(7)
            label_modele = QLabel("Étiquette modèle")
            label_modele.setProperty("role", "fieldlabel")
            barre.addWidget(label_modele)
            combo_modele = QComboBox()
            combo_modele.setMinimumWidth(320)
            combo_modele.setSizeAdjustPolicy(
                QComboBox.AdjustToMinimumContentsLengthWithIcon)
            combo_modele.setMinimumContentsLength(30)
            combo_modele.setMaxVisibleItems(20)
            for etiquette in self._modeles[cle]:
                combo_modele.addItem(self._libelle_modele(etiquette))
                index = combo_modele.count() - 1
                combo_modele.setItemData(
                    index, self._infobulle_modele(etiquette), Qt.ToolTipRole)
            combo_modele.setToolTip(combo_modele.itemData(
                combo_modele.currentIndex(), Qt.ToolTipRole) or "")
            barre.addWidget(combo_modele, 1)

            label_portee = QLabel("Portée")
            label_portee.setProperty("role", "fieldlabel")
            barre.addWidget(label_portee)
            combo_portee = QComboBox()
            combo_portee.addItem("Toutes les étiquettes", "global")
            combo_portee.addItem("Cette étiquette seulement", "local")
            barre.addWidget(combo_portee)
            vbox.addLayout(barre)

            etat = QLabel()
            etat.setProperty("role", "hint")
            etat.setWordWrap(True)
            vbox.addWidget(etat)

            ligne_valeurs = QHBoxLayout()
            ligne_valeurs.setSpacing(8)
            label_element = QLabel("Élément")
            label_element.setProperty("role", "fieldlabel")
            ligne_valeurs.addWidget(label_element)
            combo_element = QComboBox()
            combo_element.setMinimumWidth(150)
            combo_element.setToolTip(
                "Élément dont les valeurs X, Y, Largeur et Hauteur sont "
                "modifiées.")
            ligne_valeurs.addWidget(combo_element)
            spins = {}
            for cle_rect, libelle, minimum, maximum in (
                    ("x", "X", -LAYOUT_POURCENTAGE_MAX, 100.0),
                    ("y", "Y", -LAYOUT_POURCENTAGE_MAX, 100.0),
                    ("w", "Largeur", 2.0, LAYOUT_POURCENTAGE_MAX),
                    ("h", "Hauteur", 2.0, LAYOUT_POURCENTAGE_MAX)):
                label = QLabel(libelle)
                label.setProperty("role", "fieldlabel")
                ligne_valeurs.addWidget(label)
                spin = QDoubleSpinBox()
                spin.setRange(minimum, maximum)
                spin.setDecimals(1)
                spin.setSingleStep(1.0)
                spin.setSuffix(" %")
                spin.setMinimumWidth(80)
                spin.setEnabled(False)
                complement = (
                    " (peut dépasser 100 %)" if cle_rect in ("w", "h")
                    else "")
                spin.setToolTip(
                    f"{libelle} de l'élément, en pourcentage de "
                    f"l'étiquette{complement}.")
                spin.valueChanged.connect(
                    lambda _valeur, c=cle: self._sur_valeurs_layout(c))
                ligne_valeurs.addWidget(spin)
                spins[cle_rect] = spin
            aide_valeurs = QLabel(
                "Valeurs en % de l'étiquette (plus de 100 % autorisé)")
            aide_valeurs.setProperty("role", "hint")
            ligne_valeurs.addWidget(aide_valeurs)
            ligne_valeurs.addStretch(1)
            vbox.addLayout(ligne_valeurs)

            host = QWidget()
            host_layout = QVBoxLayout(host)
            host_layout.setContentsMargins(0, 0, 0, 0)
            host_layout.setSpacing(0)
            vbox.addWidget(host, 0, Qt.AlignCenter)
            vbox.addStretch(1)
            self.tabs.addTab(conteneur, nom)

            self._vues[cle] = {
                "modele": combo_modele,
                "portee": combo_portee,
                "etat": etat,
                "element": combo_element,
                "spins": spins,
                "element_selectionne": None,
                "host": host,
                "host_layout": host_layout,
                "canvas": None,
                "cote": "",
            }
            self._recharger_vue(cle)
            combo_modele.currentIndexChanged.connect(
                lambda index, combo=combo_modele: combo.setToolTip(
                    combo.itemData(index, Qt.ToolTipRole) or ""))
            combo_modele.currentIndexChanged.connect(
                lambda _index, c=cle: self._changer_vue(c))
            combo_portee.currentIndexChanged.connect(
                lambda _index, c=cle: self._changer_vue(c))
            combo_element.currentIndexChanged.connect(
                lambda _index, c=cle: self._changer_element(c))
        self.tabs.currentChanged.connect(self._onglet_change)

        boutons = QHBoxLayout()
        self.reset = QPushButton("Réinitialiser")
        self.reset.setProperty("role", "ghost")
        self.reset.clicked.connect(self._reinitialiser)
        boutons.addWidget(self.reset)
        self.defaut_global = QPushButton("Définir comme défaut global")
        self.defaut_global.setProperty("role", "positive")
        self.defaut_global.setToolTip(
            "Enregistre uniquement le réglage global de cet onglet pour "
            "toutes les étiquettes. Les personnalisations « Cette étiquette "
            "seulement » sont conservées.")
        self.defaut_global.clicked.connect(
            self._enregistrer_defaut_global)
        boutons.addWidget(self.defaut_global)
        boutons.addStretch(1)
        annuler = QPushButton("Annuler")
        annuler.setProperty("role", "ghost")
        annuler.clicked.connect(self.reject)
        boutons.addWidget(annuler)
        enregistrer = QPushButton("Enregistrer")
        enregistrer.setProperty("role", "primary")
        enregistrer.clicked.connect(self._valider)
        boutons.addWidget(enregistrer)
        layout.addLayout(boutons)
        cle_initiale = self._cle_courante()
        if cle_initiale:
            self._maj_etat(cle_initiale)

    def _cle_courante(self):
        index = self.tabs.currentIndex()
        if index < 0:
            return None
        return DISPOSITIONS[index][0]

    def _onglet_change(self, _index):
        cle = self._cle_courante()
        if cle:
            self._maj_etat(cle)

    def _modele_courant(self, cle):
        vue = self._vues[cle]
        index = vue["modele"].currentIndex()
        items = self._modeles[cle]
        if not (0 <= index < len(items)):
            index = 0
        return items[index]

    def _sauver_vue(self, cle):
        vue = self._vues.get(cle) or {}
        canvas = vue.get("canvas")
        if canvas is None:
            return
        elements = self._copie_elements(canvas.layouts)
        if vue["portee"].currentData() == "global":
            self._global[cle] = elements
        elif canvas.modifie:
            self._locaux.setdefault(cle, {})[vue["cote"]] = elements

    def _installer_canvas(self, cle, etiquette, elements):
        vue = self._vues[cle]
        ancien = vue.get("canvas")
        if ancien is not None:
            vue["host_layout"].removeWidget(ancien)
            ancien.deleteLater()
        canvas = LayoutCanvas(
            CONFIGS[cle], etiquette, self._options, elements, vue["host"],
            on_change=lambda c=cle: self._sur_canvas_change(c),
            on_select=lambda nom, c=cle: self._selectionner_element(c, nom))
        vue["canvas"] = canvas
        vue["host_layout"].addWidget(canvas, 0, Qt.AlignCenter)
        canvas.show()

    def _recharger_vue(self, cle):
        vue = self._vues[cle]
        etiquette = self._modele_courant(cle)
        cote = str(etiquette[0] or "")
        portee = vue["portee"].currentData()
        vue["cote"] = cote
        if portee == "local":
            elements = self._locaux.get(cle, {}).get(cote)
            if not elements:
                elements = self._global.get(cle) or {}
        else:
            elements = self._global.get(cle) or {}
        self._installer_canvas(cle, etiquette, elements)
        self._maj_elements(cle)
        self._maj_etat(cle)

    def _sur_canvas_change(self, cle):
        self._maj_etat(cle)
        self._maj_valeurs_layout(cle)

    def _maj_elements(self, cle):
        vue = self._vues.get(cle) or {}
        canvas = vue.get("canvas")
        combo = vue.get("element")
        if canvas is None or combo is None:
            return
        noms = [nom for nom, _libelle in ELEMENTS_LAYOUT
                if nom in canvas.layouts]
        noms += [nom for nom in canvas.layouts if nom not in noms]
        precedent = vue.get("element_selectionne")
        selection = precedent if precedent in noms else (
            noms[0] if noms else None)
        combo.blockSignals(True)
        combo.clear()
        for nom in noms:
            combo.addItem(dict(ELEMENTS_LAYOUT).get(nom, nom), nom)
        index = combo.findData(selection)
        combo.setCurrentIndex(index if index >= 0 else -1)
        combo.blockSignals(False)
        combo.setEnabled(bool(noms))
        vue["element_selectionne"] = selection
        if selection:
            canvas.selectionner(selection, notifier=False)
        self._maj_valeurs_layout(cle)

    def _maj_valeurs_layout(self, cle):
        vue = self._vues.get(cle) or {}
        canvas = vue.get("canvas")
        nom = vue.get("element_selectionne")
        spins = vue.get("spins") or {}
        rect = (canvas.layouts.get(nom)
                if canvas is not None and nom else None)
        if not rect:
            for spin in spins.values():
                spin.setEnabled(False)
            return
        precedent = self._synchro_valeurs
        self._synchro_valeurs = True
        try:
            for spin in spins.values():
                spin.setEnabled(True)
            for cle_rect in ("x", "y", "w", "h"):
                spins[cle_rect].setValue(rect[cle_rect] * 100.0)
        finally:
            self._synchro_valeurs = precedent

    def _sur_valeurs_layout(self, cle):
        if self._synchro_valeurs:
            return
        vue = self._vues.get(cle) or {}
        canvas = vue.get("canvas")
        nom = vue.get("element_selectionne")
        spins = vue.get("spins") or {}
        if canvas is None or not nom or nom not in canvas.layouts:
            return
        if len(spins) != 4:
            return
        rect = {
            cle_rect: spins[cle_rect].value() / 100.0
            for cle_rect in ("x", "y", "w", "h")}
        ancien = canvas.layouts[nom]
        if abs(rect["w"] - ancien["w"]) > 1e-12:
            rect["x"] = (ancien["x"] + ancien["w"] / 2.0
                         - rect["w"] / 2.0)
        if abs(rect["h"] - ancien["h"]) > 1e-12:
            rect["y"] = (ancien["y"] + ancien["h"] / 2.0
                         - rect["h"] / 2.0)
        w = max(LAYOUT_TAILLE_MIN,
                min(LAYOUT_TAILLE_MAX, rect["w"]))
        h = max(LAYOUT_TAILLE_MIN,
                min(LAYOUT_TAILLE_MAX, rect["h"]))
        x = _borner_origine_layout(rect["x"], w)
        y = _borner_origine_layout(rect["y"], h)
        precedent = self._synchro_valeurs
        self._synchro_valeurs = True
        try:
            canvas.definir_element(nom, {
                "x": x, "y": y, "w": w, "h": h})
        finally:
            self._synchro_valeurs = precedent

    def _selectionner_element(self, cle, nom):
        vue = self._vues.get(cle) or {}
        canvas = vue.get("canvas")
        if canvas is None or nom not in canvas.layouts:
            return
        vue["element_selectionne"] = nom
        combo = vue.get("element")
        if combo is not None:
            index = combo.findData(nom)
            if index >= 0:
                combo.blockSignals(True)
                combo.setCurrentIndex(index)
                combo.blockSignals(False)
        self._maj_valeurs_layout(cle)

    def _changer_element(self, cle):
        vue = self._vues.get(cle) or {}
        combo = vue.get("element")
        nom = combo.currentData() if combo is not None else None
        if not nom:
            return
        canvas = vue.get("canvas")
        if canvas is not None and nom in canvas.layouts:
            canvas.selectionner(nom)
        else:
            vue["element_selectionne"] = nom
            self._maj_valeurs_layout(cle)

    def _changer_vue(self, cle):
        self._sauver_vue(cle)
        self._recharger_vue(cle)

    def _maj_etat(self, cle):
        vue = self._vues[cle]
        portee = vue["portee"].currentData()
        cote = vue["cote"] or "sans cote"
        if portee == "global":
            nom = next(n for c, n, _cfg in DISPOSITIONS if c == cle)
            vue["etat"].setText(
                f"Réglage commun à toutes les étiquettes {nom}.")
            if hasattr(self, "reset"):
                self.reset.setText("Réinitialiser au modèle par défaut")
            if hasattr(self, "defaut_global"):
                self.defaut_global.setEnabled(True)
                self.defaut_global.setToolTip(
                    "Enregistre uniquement le réglage global de cet onglet "
                    "pour toutes les étiquettes. Les personnalisations "
                    "« Cette étiquette seulement » sont conservées.")
            return
        existe = cote in self._locaux.get(cle, {})
        if existe:
            vue["etat"].setText(
                f"Personnalisation locale active pour la cote {cote}.")
        elif vue["canvas"] is not None and vue["canvas"].modifie:
            vue["etat"].setText(
                f"Nouvelle personnalisation pour la cote {cote} "
                "(à enregistrer).")
        else:
            vue["etat"].setText(
                f"Le réglage global est repris pour la cote {cote} ; "
                "déplacez ou redimensionnez un cadre pour le personnaliser.")
        if hasattr(self, "reset"):
            self.reset.setText("Revenir au réglage global")
        if hasattr(self, "defaut_global"):
            self.defaut_global.setEnabled(False)
            self.defaut_global.setToolTip(
                "Disponible uniquement avec la portée « Toutes les "
                "étiquettes ».")

    def _reinitialiser(self):
        cle = self._cle_courante()
        if not cle:
            return
        vue = self._vues[cle]
        if vue["portee"].currentData() == "local":
            self._locaux.get(cle, {}).pop(vue["cote"], None)
            self._recharger_vue(cle)
            return
        defauts = self._defauts_globaux.get(cle)
        if defauts:
            defauts = self._copie_elements(defauts)
        else:
            etiquette = self._modele_courant(cle)
            defauts = _rects_editeur(
                CONFIGS[cle], etiquette, self._options)
        vue["canvas"].reinitialiser(defauts)
        self._maj_etat(cle)

    def _preparer_resultat(self):
        for cle in self._vues:
            self._sauver_vue(cle)
        for cle in self._vues:
            global_layout = self._global.get(cle) or {}
            locaux = {}
            for cote, elements in (self._locaux.get(cle) or {}).items():
                if elements and elements != global_layout:
                    locaux[cote] = elements
            self._locaux[cle] = locaux

    def _valider(self):
        self._preparer_resultat()
        self.global_seulement = False
        self.defaut_global_cle = None
        super().accept()

    def _enregistrer_defaut_global(self):
        cle = self._cle_courante()
        if not cle:
            return
        if self._vues[cle]["portee"].currentData() != "global":
            return
        self._preparer_resultat()
        self._defauts_globaux[cle] = self._copie_elements(
            self._global.get(cle))
        self.global_seulement = True
        self.defaut_global_cle = cle
        super().accept()

    def layouts(self):
        return {
            cle: self._copie_elements(elements)
            for cle, elements in self._global.items()}

    def layouts_locaux(self):
        return {
            cle: {cote: self._copie_elements(elements)
                  for cote, elements in par_cote.items()}
            for cle, par_cote in self._locaux.items() if par_cote}


# ========= DIALOGUE : APERÇU DES PLANCHES =========
class PreviewDialog(QDialog):
    """Aperçu des planches : étiquettes rendues comme dans le PDF ;
    emplacements déjà imprimés grisés, emplacements libres en pointillés.

    En mode manuel, les emplacements de la première planche sont cliquables :
    un clic marque/démarque un emplacement comme déjà rempli et l'aperçu est
    recalculé immédiatement.
    """

    def __init__(self, parent, plans, non_rendus, options=None,
                 manuel=False, editeur=None):
        """plans : {"boite": {"pages", "start", "occupied", "etiquettes",
        "config", ...}, "chrono": {...}}"""
        super().__init__(parent)
        self.setWindowTitle("Aperçu avant impression")
        self.resize(940, 740)
        self.plans = {}
        for cle, data in plans.items():
            copie = dict(data)
            copie["pages"] = [list(page) for page in data.get("pages", [])]
            copie["occupied"] = set(data.get("occupied") or ())
            copie["new_occupied"] = set(data.get("new_occupied") or ())
            copie["start0"] = int(data.get("start", 0))
            copie.setdefault("config", CONFIGS[cle])
            self.plans[cle] = copie
        self.options = options or {}
        self.manuel = bool(manuel)
        self.editeur = editeur
        self._occupied = {
            cle: set(data.get("occupied") or ())
            for cle, data in self.plans.items()}
        self._onglets = {}

        layout = QVBoxLayout(self)

        if self.manuel:
            texte = ("Mode manuel : cliquez sur les emplacements déjà remplis "
                     "de la première planche. Ils resteront vides dans le PDF ; "
                     "les étiquettes occupent les emplacements libres.")
        else:
            texte = ("Les emplacements grisés « déjà imprimé » resteront vides "
                     "dans le PDF : imprimez la page pour remplir les "
                     "emplacements restants de votre dernière feuille.")
        info = QLabel(texte)
        info.setProperty("role", "hint")
        info.setWordWrap(True)
        layout.addWidget(info)

        self.tabs = QTabWidget()
        for cle, nom, _cfg in DISPOSITIONS:
            data = self.plans.get(cle)
            if not data:
                continue
            index = self.tabs.addTab(
                self._build_layout_tab(data, cle),
                f"{nom} ({len(data['pages'])} page(s))")
            self._onglets[cle] = index
        if self.tabs.count() == 0:
            vide = QLabel("Aucune étiquette à prévisualiser pour la sélection "
                          "courante.")
            vide.setProperty("role", "hint")
            vide.setAlignment(Qt.AlignCenter)
            layout.addWidget(vide, 1)
        else:
            layout.addWidget(self.tabs, 1)

        if non_rendus:
            avertissement = QLabel(
                f"{len(non_rendus)} ligne(s) ne satisfont pas les critères. "
                "Elles ne seront pas imprimées ; une confirmation apparaîtra "
                "avant la génération.")
            avertissement.setProperty("role", "hint")
            avertissement.setWordWrap(True)
            layout.addWidget(avertissement)

        boutons = QHBoxLayout()
        boutons.addStretch(1)
        if self.editeur:
            editer = QPushButton("Changer position et taille")
            editer.setProperty("role", "ghost")
            editer.clicked.connect(self._editer_layout)
            boutons.addWidget(editer)
        fermer = QPushButton("Fermer")
        fermer.setProperty("role", "ghost")
        fermer.clicked.connect(self.reject)
        boutons.addWidget(fermer)
        self.btn_generer = QPushButton("Générer les PDFs")
        self.btn_generer.setProperty("role", "primary")
        self.btn_generer.setEnabled(bool(self.plans or non_rendus))
        self.btn_generer.clicked.connect(self.accept)
        boutons.addWidget(self.btn_generer)
        layout.addLayout(boutons)

    def _editer_layout(self):
        if not self.editeur:
            return
        if not self.editeur():
            return
        for cle in list(self._onglets):
            data = self.plans.get(cle)
            if data:
                data["config"] = CONFIGS[cle]
                self._rafraichir_onglet(cle)

    # ---------- sélection manuelle ----------
    def _basculer(self, cle, slot):
        data = self.plans.get(cle)
        if not data:
            return
        cap = capacite(data["config"])
        occ = set(self._occupied.get(cle) or ())
        if slot in occ:
            occ.discard(slot)
        else:
            occ.add(slot)
        start = int(data.get("start", 0))
        if len(occ) >= cap:
            start += cap
            occ = set()
        self._recalculer(cle, start, occ)

    def _reinitialiser(self, cle):
        data = self.plans.get(cle)
        if not data:
            return
        self._recalculer(cle, int(data.get("start0", data.get("start", 0))),
                         set())

    def _recalculer(self, cle, start, occ):
        data = self.plans[cle]
        pages, new_start, new_occ = planifier(
            data["etiquettes"], start, data["config"], occ)
        data["pages"] = pages
        data["start"] = int(start)
        data["occupied"] = set(occ)
        data["new_start"] = new_start
        data["new_occupied"] = set(new_occ)
        self._occupied[cle] = set(occ)
        self._rafraichir_onglet(cle)

    def _rafraichir_onglet(self, cle):
        data = self.plans.get(cle)
        index = self._onglets.get(cle)
        if not data or index is None:
            return
        nom = next(n for c, n, _cfg in DISPOSITIONS if c == cle)
        titre = f"{nom} ({len(data['pages'])} page(s))"
        widget = self._build_layout_tab(data, cle)
        self.tabs.removeTab(index)
        self.tabs.insertTab(index, widget, titre)
        self.tabs.setCurrentIndex(index)

    def etats_finaux(self):
        return {
            cle: {"start": int(data.get("start", 0)),
                  "occupied": set(self._occupied.get(cle) or ())}
            for cle, data in self.plans.items()}

    # ---------- rendu ----------
    def _build_layout_tab(self, data, cle):
        config = data.get("config") or CONFIGS[cle]
        cols = config["colonnes"]
        cap = capacite(config)
        page_w = float(config["page_w"])
        page_h = float(config["page_h"])
        echelle = min(820.0 / page_w, 540.0 / page_h)
        cell_w = max(20, round(config["etiq_w"] * echelle))
        cell_h = max(12, round(config["etiq_h"] * echelle))
        planche_w = (cols * config["etiq_w"]
                     + (cols - 1) * config["espace_x"])
        depart_x = (page_w - planche_w) / 2
        page_px_w = max(1, round(page_w * echelle))
        page_px_h = max(1, round(page_h * echelle))

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        contenu = QWidget()
        vbox = QVBoxLayout(contenu)
        vbox.setContentsMargins(12, 12, 12, 12)
        vbox.setSpacing(14)

        if self.manuel:
            barre = QHBoxLayout()
            aide = QLabel(
                "Cliquez sur un emplacement pour le marquer « déjà rempli » "
                "ou le libérer.")
            aide.setProperty("role", "hint")
            aide.setWordWrap(True)
            barre.addWidget(aide, 1)
            reinit = QPushButton("Tout décocher")
            reinit.setProperty("role", "ghost")
            reinit.clicked.connect(
                lambda _checked=False, c=cle: self._reinitialiser(c))
            barre.addWidget(reinit)
            vbox.addLayout(barre)

        for p, cells in enumerate(data["pages"]):
            n_new = sum(1 for s, _ in cells if s == "new")
            n_printed = sum(1 for s, _ in cells if s == "printed")
            n_empty = sum(1 for s, _ in cells if s == "empty")
            planche = int(data.get("start", 0)) // cap + p + 1

            bloc = QFrame()
            bloc.setProperty("role", "sheet")
            bloc.setAttribute(Qt.WA_StyledBackground, True)
            bvl = QVBoxLayout(bloc)
            bvl.setContentsMargins(14, 10, 14, 12)
            bvl.setSpacing(8)

            modifiable = " · cliquez pour modifier" if self.manuel and p == 0 else ""
            titre = QLabel(
                f"Planche {planche} (page {p + 1}/{len(data['pages'])} du PDF)"
                f" : {n_new} nouvelle(s), {n_printed} déjà imprimée(s), "
                f"{n_empty} libre(s){modifiable}")
            titre.setProperty("role", "pagetitle")
            bvl.addWidget(titre)

            page = QWidget(bloc)
            page.setAttribute(Qt.WA_StyledBackground, True)
            page.setStyleSheet(
                "background-color:#ffffff; border:1px solid #c9ced6;")
            page.setFixedSize(page_px_w, page_px_h)
            for slot, (etat, etiq) in enumerate(cells):
                on_click = None
                if self.manuel and p == 0:
                    on_click = (lambda s=slot, c=cle: self._basculer(c, s))
                cellule = self._cellule(
                    etat, etiq, config, cell_w, cell_h, on_click)
                cellule.setParent(page)
                x = (depart_x + (slot % cols)
                     * (config["etiq_w"] + config["espace_x"]))
                y = (config["marge_haut"] + (slot // cols)
                     * (config["etiq_h"] + config["espace_y"]))
                cellule.move(round(x * echelle), round(y * echelle))
                cellule.show()
            bvl.addWidget(page, 0, Qt.AlignHCenter)
            vbox.addWidget(bloc)

        vbox.addStretch(1)
        scroll.setWidget(contenu)
        return scroll

    def _cellule(self, etat, etiq, config, w, h, on_click=None):
        if etat == "new":
            if on_click is not None:
                widget = SlotClickEtiquette(
                    etiq, config, self.options, w, h, on_click=on_click)
                widget.setToolTip(
                    "Cliquer pour marquer cet emplacement comme déjà rempli "
                    "(l'étiquette sera décalée).")
                return widget
            return EtiquetteWidget(etiq, config, self.options, w, h)
        frame = (SlotClickFrame(on_click) if on_click is not None
                 else QFrame())
        frame.setFixedSize(w, h)
        if etat == "printed":
            frame.setProperty("role", "slotprinted")
            texte = "Déjà\nimprimé"
            infobulle = "Cliquer pour libérer cet emplacement."
        else:
            frame.setProperty("role", "slotempty")
            texte = "libre"
            infobulle = "Cliquer pour marquer cet emplacement comme rempli."
        if on_click is not None:
            frame.setToolTip(infobulle)
        frame.setAttribute(Qt.WA_StyledBackground, True)
        lab = QLabel(texte)
        lab.setProperty("role", "slotmuted")
        lab.setAlignment(Qt.AlignCenter)
        v = QVBoxLayout(frame)
        v.setContentsMargins(6, 4, 6, 4)
        v.addWidget(lab, 1, Qt.AlignCenter)
        return frame


# ========= FENÊTRE PRINCIPALE =========
# ========= SAISIE MANUELLE (SANS EXCEL) =========
ENTETE_MANUELLE = ["cote", "direction", "typedocumentaire", "service",
                   "conditionnement"]
COND_MANUELLE = ["Boite", "Chrono"]


def ecrire_lignes_manuelles(chemin, lignes):
    """Écrit les lignes saisies dans un classeur Excel réutilisable."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Saisie manuelle"
    ws.append(ENTETE_MANUELLE)
    for ligne in lignes:
        ws.append([
            ligne.get("cote", ""),
            ligne.get("direction", ""),
            ligne.get("type_doc", ""),
            ligne.get("service", ""),
            ligne.get("cond", ""),
        ])
    for col, largeur in (("A", 14), ("B", 26), ("C", 24),
                         ("D", 22), ("E", 18)):
        ws.column_dimensions[col].width = largeur
    wb.save(chemin)


class SaisieManuelleDialog(QDialog):
    """Ajoute des lignes d'étiquettes sans fichier Excel."""

    def __init__(self, parent=None, lignes=None, listes=None,
                 cote_digits=0, on_ajout=None, obligatoires=None):
        super().__init__(parent)
        self.setWindowTitle("Saisie manuelle")
        self.resize(620, 420)
        self.lignes = [dict(ligne) for ligne in (lignes or [])]
        self.cote_digits = int(cote_digits or 0)
        self._on_ajout = on_ajout
        self.obligatoires = {
            cle: est_champ_obligatoire(cle, obligatoires)
            for cle in CHAMPS_CONFIGURABLES}
        self._listes = {
            "direction": list((listes or {}).get("direction") or []),
            "typedocumentaire": list(
                (listes or {}).get("typedocumentaire") or []),
            "service": list((listes or {}).get("service") or []),
        }
        self._modeles_completion = {}
        self._champs_completion = {}

        layout = QVBoxLayout(self)
        intro = QLabel(
            "Ajoutez des lignes sans fichier Excel. Renseignez la cote puis "
            "les autres champs, et cliquez sur « Ajouter la ligne » : elle "
            "apparaît immédiatement dans le tableau principal. La fenêtre "
            "reste ouverte et les champs se vident pour la ligne suivante. "
            "Fermez cette fenêtre lorsque vous avez terminé.")
        intro.setWordWrap(True)
        intro.setProperty("role", "hint")
        layout.addWidget(intro)

        form = QGridLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(6)
        self.champ_cote = QLineEdit()
        self.champ_cote.setPlaceholderText(
            "Obligatoire" if self.obligatoires["cote"] else "Facultatif")
        self.champ_direction = QLineEdit()
        self.champ_direction.setPlaceholderText("Direction")
        self.champ_type = QLineEdit()
        self.champ_type.setPlaceholderText("Type documentaire")
        self.champ_service = QLineEdit()
        self.champ_service.setPlaceholderText("Service")
        self.combo_cond = QComboBox()
        self.combo_cond.addItems(COND_MANUELLE)
        for champ, widget in (
                ("direction", self.champ_direction),
                ("typedocumentaire", self.champ_type),
                ("service", self.champ_service)):
            modele = QStringListModel(self._listes[champ], self)
            completer = QCompleter(modele, widget)
            completer.setCaseSensitivity(Qt.CaseInsensitive)
            completer.setFilterMode(Qt.MatchContains)
            completer.setCompletionMode(QCompleter.PopupCompletion)
            completer.setMaxVisibleItems(8)
            widget.setCompleter(completer)
            widget.installEventFilter(self)
            self._modeles_completion[champ] = modele
            self._champs_completion[champ] = widget
        champs = (
            ("Cote" + (" *" if self.obligatoires["cote"] else ""),
             self.champ_cote),
            ("Direction" + (" *" if self.obligatoires["direction"] else ""),
             self.champ_direction),
            ("Type documentaire"
             + (" *" if self.obligatoires["typedocumentaire"] else ""),
             self.champ_type),
            ("Service", self.champ_service),
            ("Conditionnement", self.combo_cond),
        )
        for r, (label, widget) in enumerate(champs):
            lab = QLabel(label)
            lab.setProperty("role", "fieldlabel")
            form.addWidget(lab, r, 0)
            form.addWidget(widget, r, 1)
        layout.addLayout(form)

        actions = QHBoxLayout()
        actions.addStretch(1)
        self.btn_ajouter = QPushButton("Ajouter la ligne")
        self.btn_ajouter.setProperty("role", "primary")
        self.btn_ajouter.clicked.connect(self._ajouter)
        actions.addWidget(self.btn_ajouter)
        layout.addLayout(actions)

        self.label_resume = QLabel(
            "Chaque ligne ajoutée apparaît immédiatement dans le tableau "
            "principal.")
        self.label_resume.setWordWrap(True)
        self.label_resume.setProperty("role", "hint")
        layout.addWidget(self.label_resume)
        layout.addStretch(1)

        self.champ_cote.returnPressed.connect(self._ajouter)
        self.champ_direction.returnPressed.connect(self._ajouter)
        self.champ_type.returnPressed.connect(self._ajouter)
        self.champ_service.returnPressed.connect(self._ajouter)

    def eventFilter(self, obj, event):
        if event.type() == QEvent.FocusIn:
            completer = getattr(obj, "completer", lambda: None)()
            if (completer is not None and obj in self._champs_completion.values()
                    and not obj.text().strip()):
                completer.setCompletionPrefix("")
                completer.complete()
        return super().eventFilter(obj, event)

    def _vider_formulaire(self):
        self.champ_cote.clear()
        self.champ_direction.clear()
        self.champ_type.clear()
        self.champ_service.clear()
        self.combo_cond.setCurrentIndex(0)

    def _ajouter(self):
        cote = formater_cote(self.champ_cote.text().strip(),
                             self.cote_digits)
        direction = self.champ_direction.text().strip()
        type_doc = self.champ_type.text().strip()
        service = self.champ_service.text().strip()
        if self.obligatoires["cote"] and not cote:
            QMessageBox.warning(self, "Cote obligatoire",
                                "Renseignez au moins la cote.")
            self.champ_cote.setFocus()
            return
        if (self.obligatoires["direction"]
                and not direction and not service):
            QMessageBox.warning(
                self, "Direction obligatoire",
                "Renseignez la direction ou le service.")
            self.champ_direction.setFocus()
            return
        if self.obligatoires["typedocumentaire"] and not type_doc:
            QMessageBox.warning(
                self, "Type documentaire obligatoire",
                "Renseignez le type documentaire.")
            self.champ_type.setFocus()
            return
        self.lignes.append({
            "cote": cote,
            "direction": direction,
            "type_doc": type_doc,
            "service": service,
            "cond": self.combo_cond.currentText(),
        })
        if self._on_ajout is not None:
            self._on_ajout([dict(ligne) for ligne in self.lignes])
        self._vider_formulaire()
        self.champ_cote.setFocus()
        libelle = f" « {cote} »" if cote else ""
        self.label_resume.setText(
            f"Ligne{libelle} ajoutée au tableau principal. "
            "Vous pouvez en ajouter une autre.")


class ModifierLigneDialog(QDialog):
    """Modifie une ligne du tableau pour la session courante."""

    def __init__(self, parent=None, ligne=None, listes=None, cote_digits=0,
                 conditionnable=True, obligatoires=None):
        super().__init__(parent)
        self.setWindowTitle("Modifier la ligne")
        self.resize(520, 360)
        self.cote_digits = int(cote_digits or 0)
        self.ligne = None
        source = dict(ligne or {})
        self.obligatoires = {
            cle: est_champ_obligatoire(cle, obligatoires)
            for cle in CHAMPS_CONFIGURABLES}
        self._champs_completion = []

        layout = QVBoxLayout(self)
        intro = QLabel(
            "Corrigez les champs de la ligne sélectionnée. Les changements "
            "restent dans l'application et ne modifient pas le fichier Excel.")
        intro.setWordWrap(True)
        intro.setProperty("role", "hint")
        layout.addWidget(intro)

        form = QGridLayout()
        form.setHorizontalSpacing(10)
        form.setVerticalSpacing(6)
        self.champ_cote = QLineEdit(source.get("cote", ""))
        self.champ_cote.setPlaceholderText(
            "Obligatoire" if self.obligatoires["cote"] else "Facultatif")
        self.champ_direction = QLineEdit(source.get("direction", ""))
        self.champ_direction.setPlaceholderText("Direction")
        self.champ_type = QLineEdit(source.get("type_doc", ""))
        self.champ_type.setPlaceholderText("Type documentaire")
        self.champ_service = QLineEdit(source.get("service", ""))
        self.champ_service.setPlaceholderText("Service")
        self.combo_cond = QComboBox()
        self.combo_cond.addItems(COND_MANUELLE)
        cond = "" if source.get("cond") is None else str(source.get("cond"))
        if cond and cond not in COND_MANUELLE:
            self.combo_cond.addItem(cond)
            self.combo_cond.setCurrentText(cond)
        elif not cond:
            self.combo_cond.insertItem(0, "")
            self.combo_cond.setCurrentIndex(0)
        else:
            self.combo_cond.setCurrentText(cond)
        self.combo_cond.setEnabled(bool(conditionnable))

        listes = listes or {}
        for champ, widget in (
                ("direction", self.champ_direction),
                ("typedocumentaire", self.champ_type),
                ("service", self.champ_service)):
            modele = QStringListModel(list(listes.get(champ) or []), self)
            completer = QCompleter(modele, widget)
            completer.setCaseSensitivity(Qt.CaseInsensitive)
            completer.setFilterMode(Qt.MatchContains)
            completer.setCompletionMode(QCompleter.PopupCompletion)
            completer.setMaxVisibleItems(8)
            widget.setCompleter(completer)
            widget.installEventFilter(self)
            self._champs_completion.append(widget)

        champs = (
            ("Cote" + (" *" if self.obligatoires["cote"] else ""),
             self.champ_cote),
            ("Direction" + (" *" if self.obligatoires["direction"] else ""),
             self.champ_direction),
            ("Type documentaire"
             + (" *" if self.obligatoires["typedocumentaire"] else ""),
             self.champ_type),
            ("Service", self.champ_service),
            ("Conditionnement", self.combo_cond),
        )
        for r, (label, widget) in enumerate(champs):
            lab = QLabel(label)
            lab.setProperty("role", "fieldlabel")
            form.addWidget(lab, r, 0)
            form.addWidget(widget, r, 1)
        layout.addLayout(form)
        layout.addStretch(1)

        boutons = QHBoxLayout()
        boutons.addStretch(1)
        annuler = QPushButton("Annuler")
        annuler.setProperty("role", "ghost")
        annuler.clicked.connect(self.reject)
        boutons.addWidget(annuler)
        enregistrer = QPushButton("Appliquer la modification")
        enregistrer.setProperty("role", "primary")
        enregistrer.clicked.connect(self._enregistrer)
        boutons.addWidget(enregistrer)
        layout.addLayout(boutons)
        self.champ_cote.setFocus()

    def eventFilter(self, obj, event):
        if event.type() == QEvent.FocusIn:
            completer = getattr(obj, "completer", lambda: None)()
            if (completer is not None and obj in self._champs_completion
                    and not obj.text().strip()):
                completer.setCompletionPrefix("")
                completer.complete()
        return super().eventFilter(obj, event)

    def _enregistrer(self):
        cote = formater_cote(self.champ_cote.text().strip(),
                             self.cote_digits)
        direction = self.champ_direction.text().strip()
        type_doc = self.champ_type.text().strip()
        service = self.champ_service.text().strip()
        if self.obligatoires["cote"] and not cote:
            QMessageBox.warning(self, "Cote obligatoire",
                                "Renseignez au moins la cote.")
            self.champ_cote.setFocus()
            return
        if (self.obligatoires["direction"]
                and not direction and not service):
            QMessageBox.warning(
                self, "Direction obligatoire",
                "Renseignez la direction ou le service.")
            self.champ_direction.setFocus()
            return
        if self.obligatoires["typedocumentaire"] and not type_doc:
            QMessageBox.warning(
                self, "Type documentaire obligatoire",
                "Renseignez le type documentaire.")
            self.champ_type.setFocus()
            return
        self.ligne = {
            "cote": cote,
            "direction": direction,
            "type_doc": type_doc,
            "service": service,
            "cond": self.combo_cond.currentText(),
        }
        self.accept()


class DimensionsPanel(QWidget):
    """Panneau réutilisable des dimensions et marges des étiquettes."""

    def __init__(self, parent=None, dimensions=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(8)
        titre_dim = QLabel("Dimensions et marges des étiquettes")
        titre_dim.setProperty("role", "pagetitle")
        layout.addWidget(titre_dim)
        hint_dim = QLabel(
            "Valeurs en millimètres pour une feuille A4 (210 × 297 mm). "
            "La planche est centrée horizontalement ; la marge du haut est "
            "la distance au bord supérieur de la page.")
        hint_dim.setWordWrap(True)
        hint_dim.setProperty("role", "hint")
        layout.addWidget(hint_dim)
        onglets_dim = QTabWidget()
        self.spins_dimensions = {}
        self.labels_planche = {}
        for cle, nom, _cfg in DISPOSITIONS:
            valeurs = dict((dimensions or {}).get(cle) or {})
            for nom_champ, _libelle, _mini, _maxi, _pas in CHAMPS_DIMENSIONS:
                valeurs.setdefault(nom_champ, DIMENSIONS_DEFAUT[cle][nom_champ])
            page_dim = QWidget()
            grille_dim = QGridLayout(page_dim)
            grille_dim.setHorizontalSpacing(12)
            grille_dim.setVerticalSpacing(6)
            spins = {}
            for ligne_champ, (nom_champ, libelle, mini, maxi, pas) in enumerate(
                    CHAMPS_DIMENSIONS):
                label = QLabel(libelle)
                label.setProperty("role", "fieldlabel")
                grille_dim.addWidget(label, ligne_champ, 0)
                if nom_champ in ("colonnes", "lignes"):
                    spin = QSpinBox()
                    spin.setRange(int(mini), int(maxi))
                    spin.setSingleStep(int(pas))
                else:
                    spin = QDoubleSpinBox()
                    spin.setRange(float(mini), float(maxi))
                    spin.setDecimals(1)
                    spin.setSingleStep(float(pas))
                    spin.setSuffix(" mm")
                try:
                    spin.setValue(
                        int(valeurs[nom_champ])
                        if nom_champ in ("colonnes", "lignes")
                        else float(valeurs[nom_champ]))
                except (TypeError, ValueError):
                    spin.setValue(DIMENSIONS_DEFAUT[cle][nom_champ])
                grille_dim.addWidget(spin, ligne_champ, 1)
                spins[nom_champ] = spin
            self.spins_dimensions[cle] = spins
            label_planche = QLabel()
            label_planche.setProperty("role", "hint")
            grille_dim.addWidget(
                label_planche, len(CHAMPS_DIMENSIONS), 0, 1, 2)
            self.labels_planche[cle] = label_planche
            for spin in spins.values():
                spin.valueChanged.connect(
                    lambda _valeur, c=cle: self._maj_planche(c))
            onglets_dim.addTab(page_dim, nom)
        layout.addWidget(onglets_dim)
        for cle in self.spins_dimensions:
            self._maj_planche(cle)

        ligne_reset = QHBoxLayout()
        reset = QPushButton("Réinitialiser aux valeurs du code")
        reset.setProperty("role", "ghost")
        reset.setToolTip(
            "Rétablit les dimensions du fichier smartlabel_with_cond_gui.py "
            "même si des valeurs ont été enregistrées.")
        reset.clicked.connect(self.reinitialiser)
        ligne_reset.addWidget(reset)
        ligne_reset.addStretch(1)
        layout.addLayout(ligne_reset)

    def dimensions(self):
        return {
            cle: {nom: spin.value() for nom, spin in spins.items()}
            for cle, spins in self.spins_dimensions.items()}

    def reinitialiser(self):
        for cle, spins in self.spins_dimensions.items():
            for nom, spin in spins.items():
                valeur = DIMENSIONS_DEFAUT[cle][nom]
                if nom in ("colonnes", "lignes"):
                    spin.setValue(int(valeur))
                else:
                    spin.setValue(float(valeur))

    def _maj_planche(self, cle):
        spins = self.spins_dimensions.get(cle)
        if not spins:
            return
        colonnes = spins["colonnes"].value()
        lignes = spins["lignes"].value()
        largeur = (colonnes * spins["etiq_w"].value()
                   + (colonnes - 1) * spins["espace_x"].value())
        hauteur = (spins["marge_haut"].value()
                   + lignes * spins["etiq_h"].value()
                   + (lignes - 1) * spins["espace_y"].value())
        alerte = "" if largeur <= 210.01 and hauteur <= 297.01 else (
            "  Attention : dépasse le format A4")
        self.labels_planche[cle].setText(
            f"Planche : {largeur:.1f} × {hauteur:.1f} mm{alerte}")


class DimensionsDialog(QDialog):
    """Fenêtre autonome des dimensions (compatibilité)."""

    def __init__(self, parent=None, dimensions=None):
        super().__init__(parent)
        self.setWindowTitle("Dimensions des étiquettes")
        self.resize(560, 640)
        layout = QVBoxLayout(self)
        self.panel = DimensionsPanel(self, dimensions)
        self.spins_dimensions = self.panel.spins_dimensions
        self.labels_planche = self.panel.labels_planche
        layout.addWidget(self.panel, 1)
        boutons = QHBoxLayout()
        boutons.addStretch(1)
        annuler = QPushButton("Annuler")
        annuler.setProperty("role", "ghost")
        annuler.clicked.connect(self.reject)
        boutons.addWidget(annuler)
        ok = QPushButton("Enregistrer")
        ok.setProperty("role", "primary")
        ok.clicked.connect(self.accept)
        ok.setDefault(True)
        boutons.addWidget(ok)
        layout.addLayout(boutons)

    def dimensions(self):
        return self.panel.dimensions()

    def _maj_planche(self, cle):
        self.panel._maj_planche(cle)


class ListeValeursWidget(QWidget):
    """Liste éditable avec une ligne visible par valeur ajoutée."""

    def __init__(self, valeurs=None, placeholder="Nouvelle valeur",
                 parent=None):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(5)

        ligne = QHBoxLayout()
        ligne.setSpacing(6)
        self.champ = QLineEdit()
        self.champ.setPlaceholderText(placeholder)
        self.champ.setClearButtonEnabled(True)
        ligne.addWidget(self.champ, 1)
        self.btn_ajouter = QPushButton("Ajouter")
        self.btn_ajouter.setProperty("role", "ghost")
        ligne.addWidget(self.btn_ajouter)
        layout.addLayout(ligne)

        self.liste = QTableWidget(0, 1)
        self.liste.setProperty("role", "listeditor")
        self.liste.horizontalHeader().setVisible(False)
        self.liste.verticalHeader().setVisible(False)
        self.liste.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.Stretch)
        self.liste.verticalHeader().setDefaultSectionSize(30)
        self.liste.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.liste.setSelectionMode(QAbstractItemView.SingleSelection)
        self.liste.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.liste.setTextElideMode(Qt.ElideRight)
        self.liste.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.liste.setAlternatingRowColors(True)
        self.liste.setShowGrid(True)
        self.liste.setFixedHeight(150)
        layout.addWidget(self.liste)

        pied = QHBoxLayout()
        pied.setSpacing(6)
        self.compteur = QLabel()
        self.compteur.setProperty("role", "hint")
        pied.addWidget(self.compteur)
        pied.addStretch(1)
        self.btn_retirer = QPushButton("Retirer")
        self.btn_retirer.setProperty("role", "ghost")
        self.btn_retirer.setEnabled(False)
        pied.addWidget(self.btn_retirer)
        layout.addLayout(pied)

        self.retour = QLabel(" ")
        self.retour.setProperty("role", "hint")
        self.retour.setWordWrap(False)
        self.retour.setSizePolicy(
            QSizePolicy.Ignored, QSizePolicy.Preferred)
        layout.addWidget(self.retour)

        self.champ.returnPressed.connect(self._ajouter)
        self.btn_ajouter.clicked.connect(self._ajouter)
        self.btn_retirer.clicked.connect(self._retirer)
        self.liste.itemSelectionChanged.connect(self._maj_bouton_retirer)
        for valeur in valeurs or []:
            self._ajouter_item(str(valeur))
        self._maj_compteur()

    def _ajouter_item(self, valeur):
        ligne = self.liste.rowCount()
        self.liste.insertRow(ligne)
        item = QTableWidgetItem(valeur)
        item.setToolTip(valeur)
        item.setFlags(item.flags() & ~Qt.ItemIsEditable)
        self.liste.setItem(ligne, 0, item)
        return item

    def _feedback(self, texte, succes):
        self.retour.setProperty("role", "success" if succes else "hint")
        self.retour.setText(texte)
        self.retour.setToolTip(texte)
        self.retour.style().unpolish(self.retour)
        self.retour.style().polish(self.retour)

    def _maj_compteur(self):
        n = self.liste.rowCount()
        self.compteur.setText(
            f"{n} valeur" if n == 1 else f"{n} valeurs")

    def _maj_bouton_retirer(self):
        self.btn_retirer.setEnabled(self.liste.currentItem() is not None)

    def _ajouter(self):
        valeur = self.champ.text().strip()
        if not valeur:
            self._feedback("Saisissez une valeur avant d'ajouter.", False)
            self.champ.setFocus()
            return
        for ligne in range(self.liste.rowCount()):
            if self.liste.item(ligne, 0).text() == valeur:
                item = self.liste.item(ligne, 0)
                self.liste.setCurrentItem(item)
                self.liste.scrollToItem(item)
                self.champ.clear()
                self._feedback(f"Déjà présent : {valeur}", False)
                self.champ.setFocus()
                return
        item = self._ajouter_item(valeur)
        self.liste.setCurrentItem(item)
        self.liste.scrollToItem(item)
        self.champ.clear()
        self._maj_compteur()
        self._feedback(f"Ajouté : {valeur}", True)
        self.champ.setFocus()

    def _retirer(self):
        item = self.liste.currentItem()
        if item is None:
            return
        valeur = item.text()
        self.liste.removeRow(self.liste.row(item))
        self._maj_compteur()
        self._maj_bouton_retirer()
        self._feedback(f"Retiré : {valeur}", False)

    def valeurs(self):
        if self.champ.text().strip():
            self._ajouter()
        return [self.liste.item(i, 0).text()
                for i in range(self.liste.rowCount())]


class PreferencesDialog(QDialog):
    """Réglages de l'application, présentés en cartes comme la fenêtre principale."""

    def __init__(self, parent=None, slots_mode="auto", cote_digits=4,
                 listes=None, priorite_direction_service="direction",
                 champs_obligatoires=None):
        super().__init__(parent)
        self.setWindowTitle("Préférences")
        self.resize(860, 780)
        self.setMinimumSize(680, 560)
        if priorite_direction_service not in ("direction", "service"):
            priorite_direction_service = "direction"
        self._priorite_direction_service = priorite_direction_service
        self._champs_obligatoires_initiaux = {
            cle: est_champ_obligatoire(cle, champs_obligatoires)
            for cle in CHAMPS_CONFIGURABLES}
        self._listes = {
            "direction": list((listes or {}).get("direction") or []),
            "typedocumentaire": list(
                (listes or {}).get("typedocumentaire") or []),
            "service": list((listes or {}).get("service") or []),
        }

        outer = QVBoxLayout(self)
        outer.setContentsMargins(16, 16, 16, 16)
        outer.setSpacing(12)
        outer.addWidget(self._build_header())

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        contenu = QWidget()
        sections = QVBoxLayout(contenu)
        sections.setContentsMargins(0, 0, 0, 0)
        sections.setSpacing(12)
        scroll.setWidget(contenu)
        outer.addWidget(scroll, 1)

        # ----- Fichier Excel -----
        carte, corps = self._section(
            "Fichier Excel",
            "Le fichier Excel d'origine n'est jamais modifié. Les "
            "corrections et suppressions restent valables pour cette session. "
            "Pour conserver une version corrigée, utilisez « Exporter en "
            "Excel… » dans le tableau principal.")
        sections.addWidget(carte)

        # ----- Format de la cote -----
        carte, corps = self._section(
            "Format de la cote",
            "Les cotes composées uniquement de chiffres sont complétées par "
            "des zéros à gauche. Quand un fichier Excel est chargé, la "
            "largeur détectée dans ce fichier est prioritaire, y compris pour "
            "la saisie manuelle.")
        ligne_cote = QHBoxLayout()
        ligne_cote.setSpacing(10)
        label_cote = QLabel("Nombre de chiffres")
        label_cote.setProperty("role", "fieldlabel")
        ligne_cote.addWidget(label_cote)
        self.spin_cote = QSpinBox()
        self.spin_cote.setRange(0, 12)
        self.spin_cote.setSpecialValueText("Aucun format")
        self.spin_cote.setSuffix(" chiffre(s)")
        try:
            digits = int(cote_digits)
        except (TypeError, ValueError):
            digits = 4
        self.spin_cote.setValue(max(0, min(digits, 12)))
        self.spin_cote.setToolTip(
            "Exemple avec 4 : 1 devient 0001, 45 devient 0045, 392 devient "
            "0392. « Aucun format » conserve la cote telle que saisie.")
        ligne_cote.addWidget(self.spin_cote)
        self.label_cote_exemple = QLabel()
        self.label_cote_exemple.setProperty("role", "hint")
        ligne_cote.addWidget(self.label_cote_exemple)
        ligne_cote.addStretch(1)
        corps.addLayout(ligne_cote)
        self.spin_cote.valueChanged.connect(self._maj_exemple_cote)
        sections.addWidget(carte)

        # ----- Champs obligatoires -----
        carte, corps = self._section(
            "Champs obligatoires",
            "Choisissez les champs qui doivent être renseignés pour charger "
            "un fichier Excel, saisir ou modifier une ligne et générer une "
            "étiquette. Un champ décoché peut rester vide.")
        grille_champs = QGridLayout()
        grille_champs.setHorizontalSpacing(24)
        grille_champs.setVerticalSpacing(6)
        self.toggles_champs = {}
        for index, (cle, libelle) in enumerate((
                ("cote", "Cote"),
                ("direction", "Direction"),
                ("typedocumentaire", "Type documentaire"))):
            toggle = ToggleSwitch(f"{libelle} obligatoire")
            toggle.setChecked(self._champs_obligatoires_initiaux[cle])
            toggle.setToolTip(
                "Coché : le champ doit être renseigné. Décoché : le champ "
                "peut rester vide.")
            grille_champs.addWidget(toggle, index // 2, index % 2)
            self.toggles_champs[cle] = toggle
        corps.addLayout(grille_champs)
        sections.addWidget(carte)

        # ----- Priorité Direction / Service -----
        carte, corps = self._section(
            "Priorité Direction / Service",
            "Quand une cote possède une direction et un service, le champ "
            "prioritaire est imprimé s'il est renseigné et identique pour "
            "toutes les lignes de la cote. Sinon, l'autre champ est utilisé.")
        ligne_priorite = QHBoxLayout()
        ligne_priorite.setSpacing(10)
        label_priorite = QLabel("Champ prioritaire")
        label_priorite.setProperty("role", "fieldlabel")
        ligne_priorite.addWidget(label_priorite)
        self.combo_priorite = QComboBox()
        self.combo_priorite.addItem(
            "Direction d'abord, puis Service", "direction")
        self.combo_priorite.addItem(
            "Service d'abord, puis Direction", "service")
        index_priorite = self.combo_priorite.findData(
            self._priorite_direction_service)
        self.combo_priorite.setCurrentIndex(max(0, index_priorite))
        self.combo_priorite.setToolTip(
            "Choisissez le champ affiché en priorité sur l'étiquette.")
        ligne_priorite.addWidget(self.combo_priorite, 1)
        corps.addLayout(ligne_priorite)
        sections.addWidget(carte)

        # ----- Emplacements des planches -----
        carte, corps = self._section(
            "Emplacements des planches",
            "Choisissez comment l'application choisit le premier emplacement "
            "libre de la planche en cours.")
        self.chk_slots_auto = QCheckBox(
            "Remplissage automatique des emplacements")
        self.chk_slots_auto.setChecked(slots_mode != "manuel")
        self.chk_slots_auto.setToolTip(
            "Coché : l'application reprend automatiquement après les "
            "emplacements déjà imprimés. Décoché : vous cliquez dans "
            "l'aperçu sur les emplacements déjà remplis de la planche.")
        corps.addWidget(self.chk_slots_auto)
        self.hint_slots_manuel = QLabel(
            "En mode manuel, après le chargement du classeur, cliquez dans "
            "l'aperçu sur les emplacements déjà remplis de la planche : le "
            "PDF n'imprime que les emplacements libres, puis la chaîne "
            "continue normalement.")
        self.hint_slots_manuel.setWordWrap(True)
        self.hint_slots_manuel.setProperty("role", "hint")
        self.hint_slots_manuel.setContentsMargins(25, 0, 0, 0)
        corps.addWidget(self.hint_slots_manuel)
        self.chk_slots_auto.toggled.connect(self._maj_etats_slots)
        sections.addWidget(carte)

        # ----- Listes prédéfinies -----
        carte, corps = self._section(
            "Listes prédéfinies",
            "Saisissez une valeur puis cliquez sur « Ajouter » : chaque "
            "valeur apparaît sur sa propre ligne. Ces listes proposent une "
            "autocomplétion dans la fenêtre « Saisie manuelle » pour la "
            "direction, le type documentaire et le service.")
        grille_listes = QGridLayout()
        grille_listes.setHorizontalSpacing(12)
        grille_listes.setVerticalSpacing(6)
        self.edit_listes = {}
        for colonne, (cle, libelle) in enumerate((
                ("direction", "Directions"),
                ("typedocumentaire", "Types documentaires"),
                ("service", "Services"))):
            label = QLabel(libelle)
            label.setProperty("role", "fieldlabel")
            grille_listes.addWidget(label, 0, colonne)
            edit = ListeValeursWidget(
                self._listes.get(cle, []), "Une valeur, puis Ajouter")
            grille_listes.addWidget(edit, 1, colonne)
            grille_listes.setColumnStretch(colonne, 1)
            self.edit_listes[cle] = edit
        corps.addLayout(grille_listes)
        sections.addWidget(carte)
        sections.addStretch(1)

        outer.addWidget(self._build_footer())

        self._maj_etats_slots()
        self._maj_exemple_cote()

    def _build_header(self):
        header = QFrame()
        header.setProperty("role", "header")
        header.setAttribute(Qt.WA_StyledBackground, True)
        ligne = QHBoxLayout(header)
        ligne.setContentsMargins(18, 14, 18, 14)
        ligne.setSpacing(12)

        plate = QFrame()
        plate.setProperty("role", "logoplate")
        plate.setAttribute(Qt.WA_StyledBackground, True)
        plate_layout = QHBoxLayout(plate)
        plate_layout.setContentsMargins(5, 3, 5, 3)
        logo = QLabel()
        logo.setPixmap(QPixmap("logo_bas.png").scaledToHeight(
            34, Qt.SmoothTransformation))
        plate_layout.addWidget(logo)
        ligne.addWidget(plate)

        titres = QWidget()
        tlay = QVBoxLayout(titres)
        tlay.setContentsMargins(0, 0, 0, 0)
        tlay.setSpacing(1)
        titre = QLabel("Préférences")
        titre.setProperty("role", "apptitle")
        tlay.addWidget(titre)
        sous_titre = QLabel(
            "Cotes, planches, listes de saisie et export Excel.")
        sous_titre.setProperty("role", "hint")
        tlay.addWidget(sous_titre)
        ligne.addWidget(titres)
        ligne.addStretch(1)
        return header

    def _section(self, titre, hint):
        carte = QFrame()
        carte.setProperty("role", "card")
        carte.setAttribute(Qt.WA_StyledBackground, True)
        corps = QVBoxLayout(carte)
        corps.setContentsMargins(18, 14, 18, 16)
        corps.setSpacing(9)
        label = QLabel(titre)
        label.setProperty("role", "pagetitle")
        corps.addWidget(label)
        if hint:
            aide = QLabel(hint)
            aide.setWordWrap(True)
            aide.setProperty("role", "hint")
            corps.addWidget(aide)
        return carte, corps

    def _build_footer(self):
        pied = QFrame()
        pied.setProperty("role", "card")
        pied.setAttribute(Qt.WA_StyledBackground, True)
        ligne = QHBoxLayout(pied)
        ligne.setContentsMargins(18, 10, 18, 10)
        ligne.setSpacing(8)
        note = QLabel("Les réglages sont mémorisés sur cet ordinateur.")
        note.setProperty("role", "hint")
        ligne.addWidget(note)
        ligne.addStretch(1)
        annuler = QPushButton("Annuler")
        annuler.setProperty("role", "ghost")
        annuler.clicked.connect(self.reject)
        ligne.addWidget(annuler)
        ok = QPushButton("Enregistrer")
        ok.setProperty("role", "primary")
        ok.clicked.connect(self.accept)
        ok.setDefault(True)
        ligne.addWidget(ok)
        return pied

    def _maj_etats_slots(self):
        self.hint_slots_manuel.setVisible(
            not self.chk_slots_auto.isChecked())

    def _maj_exemple_cote(self):
        chiffres = self.spin_cote.value()
        if chiffres:
            exemple = str(1).zfill(chiffres)
            self.label_cote_exemple.setText(
                f"Exemple : 1 devient {exemple}")
        else:
            self.label_cote_exemple.setText(
                "Les cotes sont conservées telles que saisies.")

    def mode_remplissage(self):
        return "auto" if self.chk_slots_auto.isChecked() else "manuel"

    def cote_digits(self):
        return self.spin_cote.value()

    def priorite_direction_service(self):
        return self.combo_priorite.currentData() or "direction"

    def champs_obligatoires(self):
        return {
            cle: toggle.isChecked()
            for cle, toggle in self.toggles_champs.items()}

    def listes_predefinies(self):
        return {
            cle: edit.valeurs()
            for cle, edit in self.edit_listes.items()}


class ToggleSwitch(QCheckBox):
    """Interrupteur à bascule dessiné nativement."""

    def __init__(self, text="", parent=None):
        super().__init__(text, parent)
        self.setCursor(Qt.PointingHandCursor)
        self.setMinimumHeight(28)

    def sizeHint(self):
        hint = super().sizeHint()
        hint.setWidth(38 + 8 + self.fontMetrics().horizontalAdvance(self.text()) + 4)
        hint.setHeight(max(hint.height(), 28))
        return hint

    def paintEvent(self, _event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing, True)
        palette = self.palette()
        enabled = self.isEnabled()
        actif = self.isChecked()
        if actif:
            couleur_piste = palette.color(QPalette.Highlight)
        else:
            couleur_piste = palette.color(QPalette.PlaceholderText)
        if not enabled:
            couleur_piste.setAlpha(110)
        piste = QRectF(1, (self.height() - 20) / 2, 38, 20)
        painter.setPen(Qt.NoPen)
        painter.setBrush(couleur_piste)
        painter.drawRoundedRect(piste, 10, 10)
        diametre = 16
        x_curseur = (piste.right() - diametre - 2 if actif
                     else piste.left() + 2)
        curseur = QRectF(
            x_curseur, piste.center().y() - diametre / 2, diametre, diametre)
        painter.setBrush(QColor("#ffffff"))
        painter.drawEllipse(curseur)
        couleur_texte = palette.color(
            QPalette.WindowText if enabled else QPalette.PlaceholderText)
        painter.setPen(couleur_texte)
        painter.setFont(self.font())
        zone_texte = QRectF(
            piste.right() + 8, 0, self.width() - piste.right() - 8,
            self.height())
        painter.drawText(
            zone_texte, Qt.AlignVCenter | Qt.AlignLeft, self.text())
        if self.hasFocus():
            painter.setBrush(Qt.NoBrush)
            painter.setPen(QPen(palette.color(QPalette.Highlight), 1))
            painter.drawRoundedRect(
                QRectF(0.5, 0.5, self.width() - 1, self.height() - 1), 6, 6)
        painter.end()


def _peindre_code_serie_qt(painter, largeur_px, hauteur_px, code, rect,
                           conf):
    if largeur_px <= 0 or hauteur_px <= 0:
        return
    case_w, case_h = _dimensions_case_serie(conf)
    rotation = float(conf.get("rotation", 0.0))
    tourne = abs(rotation % 180.0) > 1e-6
    if tourne:
        largeur = max(1.0, rect["h"] * case_h)
        hauteur = max(1.0, rect["w"] * case_w)
    else:
        largeur = max(1.0, rect["w"] * case_w)
        hauteur = max(1.0, rect["h"] * case_h)
    taille, lignes = _placer_texte_rect(
        str(code), conf["police"], largeur, hauteur,
        conf["police_max"], False)
    if not lignes:
        return
    echelle = min(largeur_px / case_w, hauteur_px / case_h)
    font = QFont("Helvetica")
    font.setBold(True)
    font.setPixelSize(max(1, round(taille * echelle)))
    painter.setFont(font)
    painter.setPen(QColor("#1f2430"))
    metrics = QFontMetrics(font)
    texte = lignes[0]
    if tourne:
        centre_x = (rect["x"] + rect["w"] / 2.0) * largeur_px
        centre_y = (rect["y"] + rect["h"] / 2.0) * hauteur_px
        painter.save()
        painter.translate(centre_x, centre_y)
        painter.rotate(-rotation)
        painter.drawText(
            QPointF(
                -metrics.horizontalAdvance(texte) / 2.0,
                -0.2 * font.pixelSize()),
            texte)
        painter.restore()
        return
    centre_x = (rect["x"] + rect["w"] / 2.0) * largeur_px
    rect_bottom = (rect["y"] + rect["h"]) * hauteur_px
    hauteur_rect_px = rect["h"] * hauteur_px
    baseline = (rect_bottom
                - (hauteur_rect_px - font.pixelSize()) / 2.0
                - 0.3 * font.pixelSize())
    painter.drawText(
        QPointF(centre_x - metrics.horizontalAdvance(texte) / 2.0, baseline),
        texte)


def _peindre_code_rayonnage_qt(painter, largeur_px, hauteur_px, code, rect):
    _peindre_code_serie_qt(
        painter, largeur_px, hauteur_px, code, rect, CONF_RAYONNAGE)


def _peindre_code_adresses_qt(painter, largeur_px, hauteur_px, code, rect):
    _peindre_code_serie_qt(
        painter, largeur_px, hauteur_px, code, rect, CONF_ADRESSES)


class SerieCellWidget(QWidget):
    """Case de série rendue comme dans le PDF."""

    serie = CONF_RAYONNAGE

    def __init__(self, code, layout, parent=None, bordure="#d4d9e2",
                 serie=None):
        super().__init__(parent)
        if serie is not None:
            self.serie = serie
        self.code = str(code)
        self.layout_rect = _normaliser_layout_serie(
            layout, self.serie)[self.serie["layout_code"]]
        self.bordure = bordure

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.TextAntialiasing, True)
        p.fillRect(self.rect(), QColor("#ffffff"))
        if self.bordure:
            p.setPen(QPen(QColor(self.bordure), 1))
            p.drawRect(QRectF(
                0.5, 0.5, max(0, self.width() - 1),
                max(0, self.height() - 1)))
        _peindre_code_serie_qt(
            p, self.width(), self.height(), self.code, self.layout_rect,
            self.serie)


class RayonnageCellWidget(SerieCellWidget):
    serie = CONF_RAYONNAGE


class AdressesCellWidget(SerieCellWidget):
    serie = CONF_ADRESSES


class SlotClickSerieCellule(_SlotClickMixin, SerieCellWidget):
    def __init__(self, code, layout, serie, on_click=None, parent=None,
                 bordure="#d4d9e2"):
        SerieCellWidget.__init__(self, code, layout, parent, bordure, serie)
        self._init_slot_click(on_click)


class SlotClickRayonnageCellule(_SlotClickMixin, RayonnageCellWidget):
    def __init__(self, code, layout, on_click=None, parent=None,
                 bordure="#d4d9e2"):
        RayonnageCellWidget.__init__(self, code, layout, parent, bordure)
        self._init_slot_click(on_click)


class SlotClickAdressesCellule(_SlotClickMixin, AdressesCellWidget):
    def __init__(self, code, layout, on_click=None, parent=None,
                 bordure="#d4d9e2"):
        AdressesCellWidget.__init__(self, code, layout, parent, bordure)
        self._init_slot_click(on_click)


class SerieLayoutCanvas(QWidget):
    """Case de série avec cadre déplaçable et redimensionnable."""

    serie = CONF_RAYONNAGE

    def __init__(self, code, layout, parent=None, on_change=None):
        super().__init__(parent)
        self._conf = self.serie
        self._layout_code = self._conf["layout_code"]
        self.code = str(code or "00-00")
        self.layouts = {
            self._layout_code: _normaliser_layout_serie(
                layout, self._conf)[self._layout_code]}
        self.modifie = False
        self.on_change = on_change
        case_w, case_h = _dimensions_case_serie(self._conf)
        self.echelle = float(self._conf["canvas_largeur"]) / case_w
        largeur = int(self._conf["canvas_largeur"])
        hauteur = max(80, round(case_h * self.echelle))
        self.setFixedSize(largeur, hauteur)
        self._cadre = ElementBox(
            self, self._layout_code, self._conf["layout_libelle"], self)
        self._cadre.setGeometry(self._geometrie(
            self.layouts[self._layout_code]))
        self._cadre.show()

    def _geometrie(self, rect):
        return QRect(
            round(rect["x"] * self.width()),
            round(rect["y"] * self.height()),
            max(12, round(rect["w"] * self.width())),
            max(10, round(rect["h"] * self.height())))

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing, True)
        p.setRenderHint(QPainter.TextAntialiasing, True)
        p.fillRect(self.rect(), QColor("#ffffff"))
        p.setPen(QPen(QColor("#c9ced6"), 1))
        p.drawRect(QRectF(
            0.5, 0.5, max(0, self.width() - 1),
            max(0, self.height() - 1)))
        _peindre_code_serie_qt(
            p, self.width(), self.height(), self.code,
            self.layouts[self._layout_code], self._conf)

    def _signaler(self):
        self.modifie = True
        if callable(self.on_change):
            self.on_change()

    def _maj(self):
        rect = self.layouts[self._layout_code]
        self.layouts[self._layout_code] = _normaliser_rect_layout(rect)
        self._cadre.setGeometry(self._geometrie(
            self.layouts[self._layout_code]))
        self.update()
        self._signaler()

    def deplacer(self, _nom, dx, dy):
        rect = dict(self.layouts[self._layout_code])
        rect["x"] = _borner_origine_layout(
            rect["x"] + dx / self.width(), rect["w"])
        rect["y"] = _borner_origine_layout(
            rect["y"] + dy / self.height(), rect["h"])
        self.layouts[self._layout_code] = rect
        self._maj()

    def redimensionner(self, _nom, dx, dy):
        rect = dict(self.layouts[self._layout_code])
        rect["w"] = _borner_taille_layout(
            rect["w"] + dx / self.width(), rect["x"])
        rect["h"] = _borner_taille_layout(
            rect["h"] + dy / self.height(), rect["y"])
        self.layouts[self._layout_code] = rect
        self._maj()

    def definir_layout(self, layout):
        self.layouts = {
            self._layout_code: _normaliser_layout_serie(
                layout, self._conf)[self._layout_code]}
        self._cadre.setGeometry(self._geometrie(
            self.layouts[self._layout_code]))
        self.update()
        self._signaler()

    def reinitialiser(self, layout):
        self.definir_layout(layout)


class RayonnageLayoutCanvas(SerieLayoutCanvas):
    serie = CONF_RAYONNAGE


class AdressesLayoutCanvas(SerieLayoutCanvas):
    serie = CONF_ADRESSES


class SerieLayoutDialog(QDialog):
    """Éditeur global (sans portée locale) du texte d'une série."""

    serie = CONF_RAYONNAGE
    canvas_cls = RayonnageLayoutCanvas

    def __init__(self, parent=None, layout=None, exemple="00-00"):
        super().__init__(parent)
        self._conf = self.serie
        self._layout_code = self._conf["layout_code"]
        self.setWindowTitle(
            f"Position et taille du texte {self._conf['de_layout']}")
        self.resize(760, int(self._conf["layout_dialog_height"]))
        self._layout_initial = _normaliser_layout_serie(layout, self._conf)
        self._exemple = str(exemple or "00-00")
        self._synchro = False
        self.spins = {}

        racine = QVBoxLayout(self)
        racine.setContentsMargins(16, 16, 16, 16)
        racine.setSpacing(12)
        titre = QLabel(
            f"Position et taille du texte {self._conf['de_layout']}")
        titre.setProperty("role", "pagetitle")
        racine.addWidget(titre)
        aide = QLabel(
            "Déplacez le cadre bleu ou tirez son coin inférieur droit pour "
            "redimensionner le texte. Ce réglage est global : il s'applique "
            f"à toutes les étiquettes {self._conf['de_layout']}, sans "
            "personnalisation locale.")
        aide.setWordWrap(True)
        aide.setProperty("role", "hint")
        racine.addWidget(aide)
        exemple_label = QLabel(f"Exemple de texte : {self._exemple}")
        exemple_label.setProperty("role", "hint")
        racine.addWidget(exemple_label)

        valeurs = QHBoxLayout()
        valeurs.setSpacing(10)
        for cle, libelle, minimum, maximum in (
                ("x", "X", -LAYOUT_POURCENTAGE_MAX, 100.0),
                ("y", "Y", -LAYOUT_POURCENTAGE_MAX, 100.0),
                ("w", "Largeur", 2.0, LAYOUT_POURCENTAGE_MAX),
                ("h", "Hauteur", 2.0, LAYOUT_POURCENTAGE_MAX)):
            label = QLabel(libelle)
            label.setProperty("role", "fieldlabel")
            valeurs.addWidget(label)
            spin = QDoubleSpinBox()
            spin.setRange(minimum, maximum)
            spin.setDecimals(1)
            spin.setSingleStep(1.0)
            spin.setSuffix(" %")
            spin.setMinimumWidth(88)
            complement = (
                " (peut dépasser 100 %)" if cle in ("w", "h") else "")
            spin.setToolTip(
                f"{libelle} du texte, en pourcentage de la case{complement}.")
            spin.valueChanged.connect(
                lambda _valeur, c=cle: self._sur_valeurs(c))
            valeurs.addWidget(spin)
            self.spins[cle] = spin
        aide_valeurs = QLabel(
            "Valeurs en % de la case (plus de 100 % autorisé)")
        aide_valeurs.setProperty("role", "hint")
        valeurs.addWidget(aide_valeurs)
        valeurs.addStretch(1)
        racine.addLayout(valeurs)

        carte = QFrame()
        carte.setProperty("role", "card")
        carte.setAttribute(Qt.WA_StyledBackground, True)
        corps = QVBoxLayout(carte)
        corps.setContentsMargins(18, 18, 18, 18)
        self.canvas = self.canvas_cls(
            self._exemple, self._layout_initial, self,
            on_change=self._sur_canvas_change)
        corps.addWidget(self.canvas, 0, Qt.AlignCenter)
        racine.addWidget(carte, 1)
        self._maj_valeurs()

        boutons = QHBoxLayout()
        reinitialiser = QPushButton("Réinitialiser")
        reinitialiser.setProperty("role", "ghost")
        reinitialiser.clicked.connect(self._reinitialiser)
        boutons.addWidget(reinitialiser)
        boutons.addStretch(1)
        annuler = QPushButton("Annuler")
        annuler.setProperty("role", "ghost")
        annuler.clicked.connect(self.reject)
        boutons.addWidget(annuler)
        enregistrer = QPushButton("Enregistrer")
        enregistrer.setProperty("role", "primary")
        enregistrer.clicked.connect(self._valider)
        boutons.addWidget(enregistrer)
        racine.addLayout(boutons)

    def _maj_valeurs(self):
        rect = self.canvas.layouts[self._layout_code]
        self._synchro = True
        try:
            for cle in ("x", "y", "w", "h"):
                self.spins[cle].setValue(rect[cle] * 100.0)
        finally:
            self._synchro = False

    def _sur_canvas_change(self):
        self._maj_valeurs()

    def _sur_valeurs(self, _cle):
        if self._synchro:
            return
        rect = {
            nom: self.spins[nom].value() / 100.0
            for nom in ("x", "y", "w", "h")}
        ancien = self.canvas.layouts[self._layout_code]
        if abs(rect["w"] - ancien["w"]) > 1e-12:
            rect["x"] = (ancien["x"] + ancien["w"] / 2.0
                         - rect["w"] / 2.0)
        if abs(rect["h"] - ancien["h"]) > 1e-12:
            rect["y"] = (ancien["y"] + ancien["h"] / 2.0
                         - rect["h"] / 2.0)
        w = max(LAYOUT_TAILLE_MIN,
                min(LAYOUT_TAILLE_MAX, rect["w"]))
        h = max(LAYOUT_TAILLE_MIN,
                min(LAYOUT_TAILLE_MAX, rect["h"]))
        x = _borner_origine_layout(rect["x"], w)
        y = _borner_origine_layout(rect["y"], h)
        self.canvas.definir_layout({
            self._layout_code: {
                "x": x, "y": y, "w": w, "h": h}})

    def _reinitialiser(self):
        self.canvas.reinitialiser({
            self._layout_code: _rect_code_serie_defaut(self._conf)})

    def _valider(self):
        super().accept()

    def layout_resultat(self):
        return {
            self._layout_code: dict(
                self.canvas.layouts[self._layout_code])}


class RayonnageLayoutDialog(SerieLayoutDialog):
    serie = CONF_RAYONNAGE
    canvas_cls = RayonnageLayoutCanvas

    def layout_rayonnage(self):
        return self.layout_resultat()


class AdressesLayoutDialog(SerieLayoutDialog):
    serie = CONF_ADRESSES
    canvas_cls = AdressesLayoutCanvas

    def layout_adresses(self):
        return self.layout_resultat()


class SerieDialog(QDialog):
    """Générateur autonome d'étiquettes d'une série."""

    serie = CONF_RAYONNAGE

    def __init__(self, parent=None):
        super().__init__(parent)
        self._conf = self.serie
        self._token = self._conf["token"]
        self._max_compteurs = int(self._conf["max_compteurs"])
        self._capacite = int(self._conf["capacite"])
        self.setWindowTitle(self._conf["nom"])
        self.resize(980, 860)
        self.setMinimumSize(760, 660)
        self.dernier_chemin = ""
        self._plages = [(1, 6), (1, 6)]
        self._synchro = False
        try:
            etat = charger_etat_serie(self._conf)
        except (OSError, ValueError):
            etat = {"start": 0, "occupied": set(), "mode": "auto"}
        self._mode_auto = etat.get("mode", "auto") != "manuel"
        self._etat_memorise = {
            "start": int(etat.get("start", 0)),
            "occupied": set(etat.get("occupied") or ()),
        }
        self._start = self._etat_memorise["start"]
        self._occupied = set(self._etat_memorise["occupied"])
        self._pages_apercu = []
        self._base_apercu = 0
        self._total_codes = 0
        self._total_pages = 0
        try:
            self._layout = charger_layout_serie(self._conf)
        except (OSError, ValueError):
            self._layout = _normaliser_layout_serie(None, self._conf)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(16, 16, 16, 16)
        layout.setSpacing(12)
        titre = QLabel(f"Étiquettes {self._conf['de_layout']}")
        titre.setProperty("role", "pagetitle")
        layout.addWidget(titre)
        intro = QLabel(
            f"Saisissez un motif, placez le curseur puis cliquez sur "
            f"« + Compteur » pour insérer {self._token}. Chaque "
            f"{self._token} correspond à un compteur "
            f"({self._max_compteurs} maximum), numérique ou alphabétique. "
            "Les bornes Début et Fin sont incluses. Vous pouvez ajouter "
            "un zéro devant les numéros ou répéter toute la séquence.")
        intro.setWordWrap(True)
        intro.setProperty("role", "hint")
        layout.addWidget(intro)

        carte = QFrame()
        carte.setProperty("role", "card")
        carte.setAttribute(Qt.WA_StyledBackground, True)
        corps = QVBoxLayout(carte)
        corps.setContentsMargins(18, 14, 18, 16)
        corps.setSpacing(9)
        ligne_motif = QHBoxLayout()
        ligne_motif.setSpacing(10)
        label_motif = QLabel("Motif")
        label_motif.setProperty("role", "fieldlabel")
        ligne_motif.addWidget(label_motif)
        self.motif_edit = QLineEdit(f"{self._token}-{self._token}")
        self.motif_edit.setPlaceholderText(
            f"Ex. {self._token}-{self._token}")
        self.motif_edit.setClearButtonEnabled(True)
        self.motif_edit.setToolTip(
            f"Texte des étiquettes. Chaque {self._token} est remplacé "
            "par un compteur.")
        ligne_motif.addWidget(self.motif_edit, 1)
        self.btn_compteur = QPushButton("+ Compteur")
        self.btn_compteur.setProperty("role", "ghost")
        self.btn_compteur.setToolTip(
            f"Insère {self._token} à la position du curseur "
            f"({self._max_compteurs} compteurs maximum).")
        ligne_motif.addWidget(self.btn_compteur)
        corps.addLayout(ligne_motif)

        ligne_zeros = QHBoxLayout()
        ligne_zeros.setSpacing(10)
        label_zeros = QLabel("Zéros ajoutés")
        label_zeros.setProperty("role", "fieldlabel")
        ligne_zeros.addWidget(label_zeros)
        self.zeros_toggle = ToggleSwitch("Ajouter un zéro")
        self.zeros_toggle.setChecked(False)
        self.zeros_toggle.setToolTip(
            "Pour les compteurs numériques. "
            "Désactivé : 1, 2, 3 · Activé : 01, 02, 03.")
        ligne_zeros.addWidget(self.zeros_toggle)
        aide_zeros = QLabel(
            "Compteurs numériques : 1, 2, 3 · avec zéro : 01, 02, 03")
        aide_zeros.setProperty("role", "hint")
        ligne_zeros.addWidget(aide_zeros)
        ligne_zeros.addStretch(1)
        corps.addLayout(ligne_zeros)

        ligne_repeat = QHBoxLayout()
        ligne_repeat.setSpacing(10)
        label_repeat = QLabel("Facteur de répétition")
        label_repeat.setProperty("role", "fieldlabel")
        ligne_repeat.addWidget(label_repeat)
        self.repeat_spin = QSpinBox()
        self.repeat_spin.setRange(1, int(self._conf["repeat_max"]))
        self.repeat_spin.setValue(1)
        self.repeat_spin.setSuffix(" fois")
        self.repeat_spin.setToolTip(
            "Répète toute la séquence à la suite. Ex. : 1, 2, 3, 4 × 3 "
            "→ 1, 2, 3, 4, 1, 2, 3, 4, 1, 2, 3, 4.")
        ligne_repeat.addWidget(self.repeat_spin)
        aide_repeat = QLabel(
            "Répète toute la séquence : 1, 2, 3, 4 × 3 → "
            "1, 2, 3, 4, 1, 2, 3, 4, 1, 2, 3, 4")
        aide_repeat.setProperty("role", "hint")
        ligne_repeat.addWidget(aide_repeat)
        ligne_repeat.addStretch(1)
        corps.addLayout(ligne_repeat)

        self.compteurs = []
        for index in range(self._max_compteurs):
            conteneur = QWidget()
            rangee = QHBoxLayout(conteneur)
            rangee.setContentsMargins(0, 0, 0, 0)
            rangee.setSpacing(10)
            label = QLabel(f"Compteur {index + 1}")
            label.setProperty("role", "fieldlabel")
            rangee.addWidget(label)
            label_type = QLabel("Type")
            label_type.setProperty("role", "hint")
            rangee.addWidget(label_type)
            mode = QComboBox()
            mode.addItem("Numérique", "num")
            mode.addItem("Alphabétique", "alpha")
            mode.setToolTip(
                "Numérique : 1, 2, 3… · Alphabétique : A, B, C…, Z, AA…")
            rangee.addWidget(mode)
            label_debut = QLabel("Début")
            label_debut.setProperty("role", "hint")
            rangee.addWidget(label_debut)
            debut = QSpinBox()
            debut.setRange(0, 9999)
            debut.setValue(1)
            rangee.addWidget(debut)
            debut_alpha = QLineEdit("A")
            debut_alpha.setMaxLength(8)
            debut_alpha.setFixedWidth(58)
            debut_alpha.setPlaceholderText("A")
            rangee.addWidget(debut_alpha)
            label_fin = QLabel("Fin")
            label_fin.setProperty("role", "hint")
            rangee.addWidget(label_fin)
            fin = QSpinBox()
            fin.setRange(0, 9999)
            fin.setValue(6)
            rangee.addWidget(fin)
            fin_alpha = QLineEdit("C")
            fin_alpha.setMaxLength(8)
            fin_alpha.setFixedWidth(58)
            fin_alpha.setPlaceholderText("C")
            rangee.addWidget(fin_alpha)
            inclusif = QLabel("bornes incluses")
            inclusif.setProperty("role", "hint")
            rangee.addWidget(inclusif)
            rangee.addStretch(1)
            corps.addWidget(conteneur)
            self.compteurs.append({
                "widget": conteneur,
                "mode": mode,
                "debut": debut,
                "fin": fin,
                "debut_alpha": debut_alpha,
                "fin_alpha": fin_alpha,
            })
        layout.addWidget(carte)

        slot_carte = QFrame()
        slot_carte.setProperty("role", "card")
        slot_carte.setAttribute(Qt.WA_StyledBackground, True)
        slot_layout = QVBoxLayout(slot_carte)
        slot_layout.setContentsMargins(18, 12, 18, 12)
        slot_layout.setSpacing(8)
        titre_slots = QHBoxLayout()
        lab_slots = QLabel("Emplacements mémorisés")
        lab_slots.setProperty("role", "pagetitle")
        titre_slots.addWidget(lab_slots)
        self.slot_mode_label = QLabel()
        self.slot_mode_label.setProperty("role", "hint")
        titre_slots.addWidget(self.slot_mode_label)
        titre_slots.addStretch(1)
        slot_layout.addLayout(titre_slots)
        ligne_etat = QHBoxLayout()
        ligne_etat.setSpacing(12)
        self.slot_label = QLabel()
        self.slot_label.setProperty("role", "countlabel")
        self.slot_label.setWordWrap(True)
        ligne_etat.addWidget(self.slot_label, 1)
        self.btn_reset_slots = QPushButton("Réinitialiser")
        self.btn_reset_slots.setProperty("role", "ghost")
        self.btn_reset_slots.setToolTip(
            "Démarre la prochaine génération sur une planche neuve.")
        self.btn_reset_slots.clicked.connect(self._reset_slots)
        ligne_etat.addWidget(self.btn_reset_slots)
        slot_layout.addLayout(ligne_etat)
        ligne_mode = QHBoxLayout()
        ligne_mode.setSpacing(12)
        self.mode_toggle = ToggleSwitch("Remplissage automatique")
        self.mode_toggle.setChecked(self._mode_auto)
        self.mode_toggle.setToolTip(
            "Activé : les emplacements libres de la planche ouverte sont "
            "remplis automatiquement. Désactivé : cliquez sur les "
            "emplacements de la première planche dans l'aperçu.")
        ligne_mode.addWidget(self.mode_toggle)
        self.mode_hint = QLabel()
        self.mode_hint.setProperty("role", "hint")
        self.mode_hint.setWordWrap(True)
        ligne_mode.addWidget(self.mode_hint, 1)
        slot_layout.addLayout(ligne_mode)
        layout.addWidget(slot_carte)

        apercu_carte = QFrame()
        apercu_carte.setProperty("role", "card")
        apercu_carte.setAttribute(Qt.WA_StyledBackground, True)
        apercu_layout = QVBoxLayout(apercu_carte)
        apercu_layout.setContentsMargins(18, 14, 18, 16)
        apercu_layout.setSpacing(8)
        titre_apercu = QLabel("Aperçu avant impression")
        titre_apercu.setProperty("role", "pagetitle")
        apercu_layout.addWidget(titre_apercu)
        self.apercu_info = QLabel()
        self.apercu_info.setProperty("role", "hint")
        self.apercu_info.setWordWrap(True)
        apercu_layout.addWidget(self.apercu_info)
        self.apercu_tabs = QTabWidget()
        self.apercu_scroll = QScrollArea()
        self.apercu_scroll.setWidgetResizable(True)
        self.apercu_scroll.setFrameShape(QFrame.NoFrame)
        self.apercu_scroll.setWidget(QWidget())
        self.apercu_tabs.addTab(self.apercu_scroll, "Planches")
        self.apercu_table = QTableWidget(0, 1)
        self.apercu_table.setProperty("role", "listeditor")
        self.apercu_table.horizontalHeader().setVisible(False)
        self.apercu_table.verticalHeader().setVisible(False)
        self.apercu_table.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.Stretch)
        self.apercu_table.verticalHeader().setDefaultSectionSize(28)
        self.apercu_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.apercu_table.setSelectionMode(QAbstractItemView.SingleSelection)
        self.apercu_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.apercu_table.setTextElideMode(Qt.ElideRight)
        self.apercu_table.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.apercu_table.setAlternatingRowColors(True)
        self.apercu_table.setShowGrid(True)
        self.apercu_table.setMinimumHeight(160)
        self.apercu_tabs.addTab(self.apercu_table, "Liste")
        apercu_layout.addWidget(self.apercu_tabs, 1)
        layout.addWidget(apercu_carte, 1)

        boutons = QHBoxLayout()
        self.btn_layout = QPushButton("Position et taille")
        self.btn_layout.setProperty("role", "ghost")
        self.btn_layout.setToolTip(
            "Déplacer et redimensionner le texte dans chaque case "
            "(réglage global, sans personnalisation locale).")
        self.btn_layout.clicked.connect(self.ouvrir_editeur_layout)
        boutons.addWidget(self.btn_layout)
        boutons.addStretch(1)
        fermer = QPushButton("Fermer")
        fermer.setProperty("role", "ghost")
        fermer.clicked.connect(self.reject)
        boutons.addWidget(fermer)
        self.btn_generer = QPushButton("Générer le PDF")
        self.btn_generer.setProperty("role", "primary")
        self.btn_generer.clicked.connect(self._generer)
        boutons.addWidget(self.btn_generer)
        layout.addLayout(boutons)

        self.motif_edit.textChanged.connect(self._sur_motif_change)
        self.btn_compteur.clicked.connect(self._inserer_compteur)
        self.zeros_toggle.toggled.connect(
            lambda _actif: self._maj_apercu())
        self.repeat_spin.valueChanged.connect(
            lambda _valeur: self._maj_apercu())
        self.mode_toggle.toggled.connect(self._sur_mode_change)
        for index, widgets in enumerate(self.compteurs):
            widgets["debut"].valueChanged.connect(
                lambda _valeur, i=index: self._sur_plage_change(i))
            widgets["fin"].valueChanged.connect(
                lambda _valeur, i=index: self._sur_plage_change(i))
            widgets["debut_alpha"].textChanged.connect(
                lambda _texte, i=index: self._sur_plage_change(i))
            widgets["fin_alpha"].textChanged.connect(
                lambda _texte, i=index: self._sur_plage_change(i))
            widgets["mode"].currentIndexChanged.connect(
                lambda _index, i=index: self._sur_mode_compteur(i))
        self._sur_motif_change()

    def _nombre_compteurs(self):
        return self.motif_edit.text().count(self._token)

    def _plages_actives(self):
        nombre = min(self._nombre_compteurs(), self._max_compteurs)
        return [self._plages[index] for index in range(nombre)]

    def _inserer_compteur(self):
        if self._nombre_compteurs() >= self._max_compteurs:
            return
        self.motif_edit.insert(self._token)
        self.motif_edit.setFocus()

    def _maj_visibilite_compteur(self, index):
        widgets = self.compteurs[index]
        alpha = widgets["mode"].currentData() == "alpha"
        widgets["debut"].setVisible(not alpha)
        widgets["fin"].setVisible(not alpha)
        widgets["debut_alpha"].setVisible(alpha)
        widgets["fin_alpha"].setVisible(alpha)

    def _afficher_compteur(self, index):
        widgets = self.compteurs[index]
        plage = self._plages[index]
        mode = _mode_plage(plage)
        alpha = mode in ("alpha", "alphabetique", "alphabet")
        widgets["mode"].blockSignals(True)
        widgets["mode"].setCurrentIndex(
            widgets["mode"].findData("alpha" if alpha else "num"))
        widgets["mode"].blockSignals(False)
        if alpha:
            if isinstance(plage, dict):
                debut = plage.get("debut", "A")
                fin = plage.get("fin", "C")
            else:
                debut, fin = _bornes_plage(plage)
            if isinstance(debut, int):
                debut = _index_vers_alpha(debut)
            if isinstance(fin, int):
                fin = _index_vers_alpha(fin)
            widgets["debut_alpha"].blockSignals(True)
            widgets["debut_alpha"].setText(str(debut).strip().upper())
            widgets["debut_alpha"].blockSignals(False)
            widgets["fin_alpha"].blockSignals(True)
            widgets["fin_alpha"].setText(str(fin).strip().upper())
            widgets["fin_alpha"].blockSignals(False)
        else:
            debut, fin = _bornes_plage(plage)
            try:
                debut = int(debut)
                fin = int(fin)
            except (TypeError, ValueError):
                debut, fin = 1, 6
            widgets["debut"].blockSignals(True)
            widgets["debut"].setValue(debut)
            widgets["debut"].blockSignals(False)
            widgets["fin"].blockSignals(True)
            widgets["fin"].setValue(fin)
            widgets["fin"].blockSignals(False)
        self._maj_visibilite_compteur(index)

    def _sur_motif_change(self, _texte=""):
        nombre = self._nombre_compteurs()
        visibles = min(nombre, self._max_compteurs)
        self._synchro = True
        for index, widgets in enumerate(self.compteurs):
            widgets["widget"].setVisible(index < visibles)
            if index < visibles:
                self._afficher_compteur(index)
        self._synchro = False
        self.btn_compteur.setEnabled(nombre < self._max_compteurs)
        self._maj_apercu()

    def _sur_mode_compteur(self, index):
        if self._synchro:
            return
        widgets = self.compteurs[index]
        if widgets["mode"].currentData() == "alpha":
            debut = widgets["debut_alpha"].text().strip().upper() or "A"
            fin = widgets["fin_alpha"].text().strip().upper() or "C"
            if not widgets["debut_alpha"].text().strip():
                widgets["debut_alpha"].blockSignals(True)
                widgets["debut_alpha"].setText(debut)
                widgets["debut_alpha"].blockSignals(False)
            if not widgets["fin_alpha"].text().strip():
                widgets["fin_alpha"].blockSignals(True)
                widgets["fin_alpha"].setText(fin)
                widgets["fin_alpha"].blockSignals(False)
            self._plages[index] = {
                "mode": "alpha", "debut": debut, "fin": fin}
        else:
            self._plages[index] = (
                widgets["debut"].value(), widgets["fin"].value())
        self._maj_visibilite_compteur(index)
        self._maj_apercu()

    def _sur_plage_change(self, index):
        if self._synchro:
            return
        widgets = self.compteurs[index]
        if widgets["mode"].currentData() == "alpha":
            self._plages[index] = {
                "mode": "alpha",
                "debut": widgets["debut_alpha"].text().strip().upper(),
                "fin": widgets["fin_alpha"].text().strip().upper(),
            }
        else:
            self._plages[index] = (
                widgets["debut"].value(), widgets["fin"].value())
        self._maj_apercu()

    def _maj_slots(self):
        base, occ = _normaliser_planche_serie(
            self._start, self._occupied, self._conf)
        libres = self._capacite - len(occ)
        if occ:
            etat = (
                f"{len(occ)}/{self._capacite} occupés · "
                f"{libres} libres (page ouverte, "
                f"page {base // self._capacite + 1})")
        else:
            etat = (
                f"0/{self._capacite} occupés · "
                f"{self._capacite} libres : planche neuve "
                f"(page {base // self._capacite + 1})")
        self.slot_label.setText(etat)
        self.slot_mode_label.setText(
            "· Mode automatique" if self._mode_auto else "· Mode manuel")
        if self._mode_auto:
            self.mode_hint.setText(
                "Les emplacements libres de la planche ouverte sont remplis "
                "en premier ; les cases déjà imprimées restent vides dans "
                "le PDF.")
        else:
            self.mode_hint.setText(
                "Cliquez sur un emplacement de la première planche pour le "
                "marquer « déjà rempli » ou le libérer.")

    def _sur_mode_change(self, actif):
        self._mode_auto = bool(actif)
        self._start = self._etat_memorise["start"]
        self._occupied = set(self._etat_memorise["occupied"])
        try:
            sauver_etat_serie(
                self._etat_memorise, self._conf,
                "auto" if self._mode_auto else "manuel")
        except OSError as exc:
            QMessageBox.warning(self, "Mode non enregistré", str(exc))
        self._maj_slots()
        self._maj_apercu()

    def _reset_slots(self, _checked=False):
        ancien_etat = {
            "start": self._etat_memorise["start"],
            "occupied": set(self._etat_memorise["occupied"]),
        }
        ancien_start = self._start
        ancien_occ = set(self._occupied)
        nouvel_etat = {"start": 0, "occupied": set()}
        try:
            sauver_etat_serie(
                nouvel_etat, self._conf,
                "auto" if self._mode_auto else "manuel")
        except OSError as exc:
            self._etat_memorise = ancien_etat
            self._start = ancien_start
            self._occupied = ancien_occ
            QMessageBox.critical(
                self, "Paramètres non enregistrés",
                f"Impossible de réinitialiser les emplacements : {exc}")
            return
        self._etat_memorise = nouvel_etat
        self._start = 0
        self._occupied = set()
        self._maj_slots()
        self._maj_apercu()

    def _basculer_slot(self, slot):
        if self._mode_auto:
            return
        slot = int(slot)
        if not 0 <= slot < self._capacite:
            return
        occ = set(self._occupied)
        if slot in occ:
            occ.discard(slot)
        else:
            occ.add(slot)
        start = self._start
        if len(occ) >= self._capacite:
            start += self._capacite
            occ = set()
        start = max(0, int(start))
        start -= start % self._capacite
        self._start = start
        self._occupied = occ
        self._maj_slots()
        self._maj_apercu()

    def _maj_apercu(self):
        try:
            motif, plages = _valider_serie(
                self.motif_edit.text(), self._plages_actives(),
                self._conf["nom_motif"], self._max_compteurs, self._token)
            repeat = _valider_repeat_serie(
                self.repeat_spin.value(), self._conf["repeat_max"])
            total = _total_codes_serie(
                plages, repeat, self._conf["repeat_max"])
            apercu = codes_serie(
                motif, plages, self._conf,
                limite=self._conf["apercu_max"],
                zeros=int(self.zeros_toggle.isChecked()), repeat=repeat,
                valide=True)
        except ValueError as exc:
            self._pages_apercu = []
            self._base_apercu = self._start
            self._total_codes = 0
            self._total_pages = 0
            self.apercu_info.setText(str(exc))
            self.apercu_table.setRowCount(0)
            self._afficher_apercu_planches([], 0, self._start)
            self._maj_slots()
            self.btn_generer.setEnabled(False)
            return
        base, occ = _normaliser_planche_serie(
            self._start, self._occupied, self._conf)
        pages, total_pages = _pages_apercu_serie(
            apercu, total, self._start, self._occupied, self._conf)
        self._pages_apercu = pages
        self._base_apercu = base
        self._total_codes = total
        self._total_pages = total_pages
        self._maj_slots()
        libres = self._capacite - len(occ)
        pluriel_etiquette = "s" if total > 1 else ""
        pluriel_page = "s" if total_pages > 1 else ""
        resume = (
            f"{total} étiquette{pluriel_etiquette} · "
            f"{total_pages} page{pluriel_page} · "
            f"{len(occ)}/{self._capacite} occupés · "
            f"{libres} libres (page {base // self._capacite + 1})")
        if repeat > 1:
            resume += f" · séquence répétée {repeat} fois"
        if total_pages > len(pages):
            resume += (
                f" · aperçu limité aux {len(pages)} premières planches")
        self.apercu_info.setText(resume)
        self.btn_generer.setEnabled(True)
        self._afficher_apercu_planches(pages, total_pages, base)
        self.apercu_table.setRowCount(len(apercu))
        for ligne, code in enumerate(apercu):
            item = QTableWidgetItem(code)
            item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
            item.setTextAlignment(Qt.AlignCenter)
            item.setToolTip(code)
            self.apercu_table.setItem(ligne, 0, item)

    def _afficher_apercu_planches(self, pages, total_pages, base):
        contenu = QWidget()
        vbox = QVBoxLayout(contenu)
        vbox.setContentsMargins(10, 10, 10, 10)
        vbox.setSpacing(14)
        if not pages:
            vide = QLabel("Aucune étiquette à afficher.")
            vide.setProperty("role", "hint")
            vide.setAlignment(Qt.AlignCenter)
            vbox.addWidget(vide, 1)
        else:
            echelle = float(self._conf["apercu_largeur"]) / float(A4[0])
            page_w_px = max(1, round(A4[0] * echelle))
            page_h_px = max(1, round(A4[1] * echelle))
            colonnes = int(self._conf["colonnes"])
            lignes = int(self._conf["lignes"])
            case_w = float(self._conf["case_w"])
            case_h = float(self._conf["case_h"])
            espace_x = float(self._conf["espace_x"])
            espace_y = float(self._conf["espace_y"])
            marge_haut = float(self._conf["marge_haut"])
            largeur_planche = (
                colonnes * case_w + (colonnes - 1) * espace_x)
            depart_x = (A4[0] - largeur_planche) / 2.0
            cell_w = case_w * echelle
            cell_h = case_h * echelle
            w_px = max(10, round(cell_w))
            h_px = max(10, round(cell_h))
            for p, cells in enumerate(pages):
                n_new = sum(1 for s, _ in cells if s == "new")
                n_printed = sum(1 for s, _ in cells if s == "printed")
                n_empty = sum(1 for s, _ in cells if s == "empty")
                planche = base // self._capacite + p + 1
                bloc = QFrame()
                bloc.setProperty("role", "sheet")
                bloc.setAttribute(Qt.WA_StyledBackground, True)
                bvl = QVBoxLayout(bloc)
                bvl.setContentsMargins(14, 10, 14, 12)
                bvl.setSpacing(8)
                modifiable = (
                    " · cliquez pour modifier"
                    if (not self._mode_auto and p == 0) else "")
                titre = QLabel(
                    f"Planche {planche} (page {p + 1}/{total_pages} du PDF)"
                    f" : {n_new} nouvelle(s), {n_printed} déjà imprimée(s), "
                    f"{n_empty} libre(s){modifiable}")
                titre.setProperty("role", "pagetitle")
                bvl.addWidget(titre)
                page = QWidget(bloc)
                page.setAttribute(Qt.WA_StyledBackground, True)
                page.setStyleSheet(
                    "background-color:#ffffff; border:1px solid #c9ced6;")
                page.setFixedSize(page_w_px, page_h_px)
                for slot, (etat, code) in enumerate(cells):
                    on_click = None
                    if not self._mode_auto and p == 0:
                        on_click = (lambda s=slot: self._basculer_slot(s))
                    cellule = self._cellule_planche(
                        etat, code, w_px, h_px, echelle, on_click)
                    cellule.setParent(page)
                    col = slot % colonnes
                    row = slot // colonnes
                    x_px = (depart_x + col * (case_w + espace_x)) * echelle
                    y_px = (marge_haut + row * (case_h + espace_y)) * echelle
                    cellule.move(round(x_px), round(y_px))
                    cellule.show()
                bvl.addWidget(page, 0, Qt.AlignHCenter)
                vbox.addWidget(bloc)
            vbox.addStretch(1)
        ancien = self.apercu_scroll.takeWidget()
        self.apercu_scroll.setWidget(contenu)
        if ancien is not None:
            ancien.deleteLater()

    def _exemple_code(self):
        try:
            motif, plages = _valider_serie(
                self.motif_edit.text(), self._plages_actives(),
                self._conf["nom_motif"], self._max_compteurs, self._token)
            codes = codes_serie(
                motif, plages, self._conf, limite=1,
                zeros=int(self.zeros_toggle.isChecked()), valide=True)
            if codes:
                return codes[0]
        except ValueError:
            pass
        return "00-00"

    def _creer_layout_dialog(self, exemple):
        raise NotImplementedError

    def _layout_dialog_resultat(self, dlg):
        return dlg.layout_resultat()

    def ouvrir_editeur_layout(self):
        dlg = self._creer_layout_dialog(self._exemple_code())
        if dlg.exec() != QDialog.Accepted:
            return False
        try:
            self._layout = sauver_layout_serie(
                self._layout_dialog_resultat(dlg), self._conf)
        except OSError as exc:
            QMessageBox.critical(
                self, "Disposition non enregistrée",
                f"Impossible d'enregistrer la disposition "
                f"{self._conf['de_layout']} : {exc}")
            return False
        self._maj_apercu()
        return True

    def _cellule_planche(self, etat, code, w, h, echelle, on_click=None):
        if etat == "new":
            if on_click is not None:
                cellule = self.cellule_click_cls(
                    str(code), self._layout, on_click=on_click)
            else:
                cellule = self.cellule_cls(
                    str(code), self._layout)
            cellule.setFixedSize(w, h)
            if on_click is not None:
                cellule.setToolTip(
                    "Cliquer pour marquer cet emplacement comme déjà rempli "
                    "(l'étiquette sera décalée).")
            else:
                cellule.setToolTip(str(code))
            return cellule
        frame = (SlotClickFrame(on_click) if on_click is not None
                 else QFrame())
        frame.setFixedSize(w, h)
        frame.setAttribute(Qt.WA_StyledBackground, True)
        if etat == "printed":
            frame.setProperty("role", "slotprinted")
            texte = "Déjà\nimprimé"
            infobulle = "Cliquer pour libérer cet emplacement."
        else:
            frame.setProperty("role", "slotempty")
            texte = "libre"
            infobulle = "Cliquer pour marquer cet emplacement comme rempli."
        if on_click is not None:
            frame.setToolTip(infobulle)
        lab = QLabel(texte)
        lab.setProperty("role", "slotmuted")
        lab.setAlignment(Qt.AlignCenter)
        v = QVBoxLayout(frame)
        v.setContentsMargins(6, 4, 6, 4)
        v.addWidget(lab, 1, Qt.AlignCenter)
        return frame

    def _generer_pdf_fichier(self, motif, plages, chemin, zeros, start,
                             occupied, repeat, layout):
        return generer_pdf_serie(
            motif, plages, chemin, self._conf, zeros=zeros, start=start,
            occupied=occupied, repeat=repeat, layout=layout)

    def _generer(self):
        try:
            plages_brutes = self._plages_actives()
            motif, plages = _valider_serie(
                self.motif_edit.text(), plages_brutes,
                self._conf["nom_motif"], self._max_compteurs, self._token)
            repeat = _valider_repeat_serie(
                self.repeat_spin.value(), self._conf["repeat_max"])
        except ValueError as exc:
            QMessageBox.warning(
                self, self._conf["titre_invalide"], str(exc))
            return
        chemin, _ = QFileDialog.getSaveFileName(
            self, self._conf["dialogue_pdf"],
            os.path.join(os.getcwd(), self._conf["nom_fichier"]),
            "PDF (*.pdf)")
        if not chemin:
            return
        if not chemin.lower().endswith(".pdf"):
            chemin += ".pdf"
        start_avant = self._start
        occ_avant = set(self._occupied)
        zeros = int(self.zeros_toggle.isChecked())
        total = _total_codes_serie(
            plages, repeat, self._conf["repeat_max"])
        pages = nb_pages_serie(
            total, start_avant, occ_avant, self._conf)
        try:
            total = self._generer_pdf_fichier(
                motif, plages_brutes, chemin, zeros, start_avant, occ_avant,
                repeat, self._layout)
        except (OSError, ValueError) as exc:
            QMessageBox.critical(
                self, self._conf["titre_impossible"], str(exc))
            return
        new_start, new_occ = _etat_final_serie(
            total, start_avant, occ_avant, self._conf)
        self._etat_memorise = {
            "start": new_start,
            "occupied": set(new_occ),
        }
        self._start = new_start
        self._occupied = set(new_occ)
        erreur_etat = None
        try:
            sauver_etat_serie(
                self._etat_memorise, self._conf,
                "auto" if self._mode_auto else "manuel")
        except OSError as exc:
            erreur_etat = str(exc)
        self.dernier_chemin = chemin
        self._maj_slots()
        self._maj_apercu()
        pluriel_etiquette = "s" if total > 1 else ""
        pluriel_page = "s" if pages > 1 else ""
        self.apercu_info.setText(
            f"PDF généré : {os.path.basename(chemin)} · "
            f"{total} étiquette{pluriel_etiquette} · "
            f"{pages} page{pluriel_page} · {self.apercu_info.text()}")
        message = (
            f"{total} étiquette{pluriel_etiquette} sur "
            f"{pages} page{pluriel_page}.\n\n{chemin}\n\n"
            "Les emplacements déjà imprimés restent vides dans le PDF.")
        if repeat > 1:
            message += (
                f"\n\nSéquence de base répétée {repeat} fois.")
        if self._occupied:
            message += (
                f"\n\nEmplacements mémorisés : "
                f"{len(self._occupied)}/{self._capacite} occupés "
                f"(page {self._start // self._capacite + 1}).")
        else:
            message += (
                f"\n\nEmplacements mémorisés : planche neuve "
                f"(page {self._start // self._capacite + 1}).")
        if erreur_etat:
            message += (
                "\n\nLa position d'impression n'a pas pu être mémorisée : "
                f"{erreur_etat}")
            QMessageBox.warning(
                self, self._conf["titre_genere"], message)
        else:
            QMessageBox.information(
                self, self._conf["titre_genere"], message)


class RayonnageDialog(SerieDialog):
    """Générateur autonome d'étiquettes de rayonnage."""

    serie = CONF_RAYONNAGE
    cellule_cls = RayonnageCellWidget
    cellule_click_cls = SlotClickRayonnageCellule

    def _creer_layout_dialog(self, exemple):
        return RayonnageLayoutDialog(self, self._layout, exemple)

    def _layout_dialog_resultat(self, dlg):
        return dlg.layout_rayonnage()

    def _exemple_code_rayonnage(self):
        return self._exemple_code()

    @property
    def _layout_rayonnage(self):
        return self._layout

    @_layout_rayonnage.setter
    def _layout_rayonnage(self, valeur):
        self._layout = valeur

    def _generer_pdf_fichier(self, motif, plages, chemin, zeros, start,
                             occupied, repeat, layout):
        return generer_pdf_rayonnage(
            motif, plages, chemin, zeros=zeros, start=start,
            occupied=occupied, repeat=repeat, layout=layout)


class AdressesDialog(SerieDialog):
    """Générateur autonome d'étiquettes d'adresses."""

    serie = CONF_ADRESSES
    cellule_cls = AdressesCellWidget
    cellule_click_cls = SlotClickAdressesCellule

    def _creer_layout_dialog(self, exemple):
        return AdressesLayoutDialog(self, self._layout, exemple)

    def _layout_dialog_resultat(self, dlg):
        return dlg.layout_adresses()

    def _exemple_code_adresses(self):
        return self._exemple_code()

    @property
    def _layout_adresses(self):
        return self._layout

    @_layout_adresses.setter
    def _layout_adresses(self, valeur):
        self._layout = valeur

    def _generer_pdf_fichier(self, motif, plages, chemin, zeros, start,
                             occupied, repeat, layout):
        return generer_pdf_adresses(
            motif, plages, chemin, zeros=zeros, start=start,
            occupied=occupied, repeat=repeat, layout=layout)


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("SmartLabel : Étiquettes de cotation")
        self.resize(1240, 800)
        self.setAcceptDrops(True)

        self.chemin_excel = ""
        self.feuille = ""
        self.mode_manuel = False
        self._manuel_lignes = []
        self._nums_excel = set()
        self._nums_manuelles = set()
        self._base_num_manuel = 0
        self.entete = []
        self.brutes = []
        self.cols = {}
        self.lignes = []
        self.resultat = Resultat()
        self.etats = charger_etats()
        self.sombre = False
        self.slots_mode = "auto"
        self.cote_digits = 4
        self.priorite_direction_service = "direction"
        self.champs_obligatoires = {
            cle: True for cle in CHAMPS_CONFIGURABLES}
        self.largeur_cote_excel = None
        self._rangs_excel_masques = set()
        self.listes_predefinies = {
            "direction": [], "typedocumentaire": [], "service": []}
        self._charger_preferences()

        self._timer_recalc = QTimer(self)
        self._timer_recalc.setSingleShot(True)
        self._timer_recalc.setInterval(180)
        self._timer_recalc.timeout.connect(self.recalculer)
        self._selection_timer = QTimer(self)
        self._selection_timer.setSingleShot(True)
        self._selection_timer.timeout.connect(self._cocher_tout_batch)
        self._statuts_timer = QTimer(self)
        self._statuts_timer.setSingleShot(True)
        self._statuts_timer.timeout.connect(self._maj_statuts_batch)
        self._selection_massive_active = False
        self._selection_massive_cible = None
        self._selection_massive_index = 0
        self._selection_massive = []
        self._selection_massive_resultat = None
        self._selection_massive_statut_index = 0
        self._selection_massive_widgets = []
        self._selection_worker = None

        self._preview_data = {}
        self._gen_thread = None
        self._gen_fini = True
        self._prog = None

        contenu = QWidget()
        root_layout = QVBoxLayout(contenu)
        root_layout.setContentsMargins(0, 0, 0, 0)
        root_layout.setSpacing(10)
        root_layout.addWidget(self._build_header())
        root_layout.addWidget(self._build_source_card())
        root_layout.addWidget(self._build_options_card())
        root_layout.addWidget(self._build_rows_card(), 1)
        root_layout.addWidget(self._build_slots_card())

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.NoFrame)
        scroll.setWidget(contenu)

        central = QWidget()
        central_layout = QVBoxLayout(central)
        central_layout.setContentsMargins(14, 12, 14, 12)
        central_layout.setSpacing(10)
        central_layout.addWidget(scroll, 1)
        self.status_label = QLabel("Ouvrez un fichier Excel pour commencer.")
        self.status_label.setProperty("role", "hint")
        central_layout.addWidget(self.status_label)
        self.setCentralWidget(central)

        self._maj_slots()

    # ---------- préférences ----------
    @staticmethod
    def _settings():
        return QSettings(
            QSettings.IniFormat, QSettings.UserScope,
            "SmartLabel", "SmartLabel")

    def _charger_preferences(self):
        settings = self._settings()
        mode = settings.value("slots/mode", "auto")
        self.slots_mode = mode if mode in ("auto", "manuel") else "auto"
        try:
            digits = int(settings.value("cote/digits", 4))
        except (TypeError, ValueError):
            digits = 4
        self.cote_digits = max(0, min(digits, 12))
        priorite = str(settings.value(
            "priorite/direction_service", "direction") or "direction").strip()
        if priorite not in ("direction", "service"):
            priorite = "direction"
        self.priorite_direction_service = priorite
        self.champs_obligatoires = {
            cle: _settings_bool(
                settings.value(f"champs/{cle}_obligatoire", True), True)
            for cle in CHAMPS_CONFIGURABLES}
        self.listes_predefinies = {
            "direction": parser_liste(
                settings.value("listes/directions", "")),
            "typedocumentaire": parser_liste(
                settings.value("listes/types", "")),
            "service": parser_liste(
                settings.value("listes/services", "")),
        }
        self.layouts = self._charger_layouts()
        self.layouts_locaux = self._charger_layouts_locaux()
        self._appliquer_layouts()

    def _charger_layouts(self):
        settings = self._settings()
        layouts = {}
        for cle, _nom, _config in DISPOSITIONS:
            elements = {}
            for nom, _libelle in ELEMENTS_LAYOUT:
                brut = settings.value(f"layout/{cle}/{nom}")
                if not brut:
                    continue
                try:
                    rect = json.loads(brut)
                    elements[nom] = _normaliser_rect_layout({
                        "x": float(rect["x"]),
                        "y": float(rect["y"]),
                        "w": float(rect["w"]),
                        "h": float(rect["h"]),
                    })
                except (TypeError, ValueError, KeyError):
                    continue
            if elements:
                layouts[cle] = elements
        return layouts

    def _charger_layouts_locaux(self):
        settings = self._settings()
        locaux = {}
        for cle, _nom, _config in DISPOSITIONS:
            brut = settings.value(f"layout_local/{cle}", "")
            if not brut:
                continue
            try:
                donnees = json.loads(brut)
            except (TypeError, ValueError):
                continue
            if not isinstance(donnees, dict):
                continue
            par_cote = {}
            for cote, elements in donnees.items():
                if not isinstance(elements, dict):
                    continue
                rects = {}
                for nom, _libelle in ELEMENTS_LAYOUT:
                    rect = elements.get(nom)
                    if not isinstance(rect, dict):
                        continue
                    try:
                        rects[nom] = _normaliser_rect_layout({
                            "x": float(rect["x"]),
                            "y": float(rect["y"]),
                            "w": float(rect["w"]),
                            "h": float(rect["h"]),
                        })
                    except (TypeError, ValueError, KeyError):
                        continue
                if rects:
                    par_cote[str(cote)] = rects
            if par_cote:
                locaux[cle] = par_cote
        return locaux

    def _appliquer_layouts(self):
        for cle, config in CONFIGS.items():
            config["layout_personnalise"] = self.layouts.get(cle) or None
            config["layouts_locaux"] = self.layouts_locaux.get(cle) or {}

    def _sauver_preferences(self):
        settings = self._settings()
        settings.setValue("slots/mode", self.slots_mode)
        settings.setValue("cote/digits", int(self.cote_digits))
        settings.setValue(
            "priorite/direction_service", self.priorite_direction_service)
        for cle in CHAMPS_CONFIGURABLES:
            settings.setValue(
                f"champs/{cle}_obligatoire",
                bool(self.champs_obligatoires.get(cle, True)))
        settings.setValue("listes/directions",
                          joindre_liste(self.listes_predefinies["direction"]))
        settings.setValue("listes/types",
                          joindre_liste(self.listes_predefinies["typedocumentaire"]))
        settings.setValue("listes/services",
                          joindre_liste(self.listes_predefinies["service"]))
        for cle, elements in self.layouts.items():
            for nom, rect in elements.items():
                settings.setValue(f"layout/{cle}/{nom}", json.dumps(rect))
        for cle, _nom, _config in DISPOSITIONS:
            settings.remove(f"layout_local/{cle}")
            par_cote = self.layouts_locaux.get(cle) or {}
            if par_cote:
                settings.setValue(
                    f"layout_local/{cle}",
                    json.dumps(par_cote, sort_keys=True))
        settings.sync()

    def ouvrir_preferences(self):
        dlg = PreferencesDialog(
            self, self.slots_mode, cote_digits=self.cote_digits,
            listes=self.listes_predefinies,
            priorite_direction_service=self.priorite_direction_service,
            champs_obligatoires=dict(self.champs_obligatoires))
        if dlg.exec() != QDialog.Accepted:
            return
        self._appliquer_preferences(dlg)

    def _appliquer_preferences(self, dlg):
        self.slots_mode = dlg.mode_remplissage()
        self.cote_digits = dlg.cote_digits()
        self.priorite_direction_service = dlg.priorite_direction_service()
        self.champs_obligatoires = dlg.champs_obligatoires()
        self.listes_predefinies = dlg.listes_predefinies()
        self._sauver_preferences()
        self._reconstruire_lignes()
        self._rafraichir_table()
        self._maj_bouton_suppression()
        self._maj_slots()
        self.status_label.setText("Préférences enregistrées.")

    def ouvrir_rayonnage(self):
        dlg = RayonnageDialog(self)
        dlg.exec()
        if dlg.dernier_chemin:
            self.status_label.setText(
                "PDF de rayonnage généré : "
                f"{os.path.basename(dlg.dernier_chemin)}.")

    def ouvrir_adresses(self):
        dlg = AdressesDialog(self)
        dlg.exec()
        if dlg.dernier_chemin:
            self.status_label.setText(
                "PDF d'adresses généré : "
                f"{os.path.basename(dlg.dernier_chemin)}.")

    # ---------- en-tête ----------
    def _build_header(self):
        header = QFrame()
        header.setProperty("role", "header")
        header.setAttribute(Qt.WA_StyledBackground, True)
        layout = QVBoxLayout(header)
        layout.setContentsMargins(14, 8, 14, 8)
        layout.setSpacing(6)
        top_layout = QHBoxLayout()
        top_layout.setSpacing(8)

        plate = QFrame()
        plate.setProperty("role", "logoplate")
        plate.setAttribute(Qt.WA_StyledBackground, True)
        plate_layout = QHBoxLayout(plate)
        plate_layout.setContentsMargins(4, 2, 4, 2)
        logo = QLabel()
        logo.setPixmap(QPixmap("logo_bas.png").scaledToHeight(
            40, Qt.SmoothTransformation))
        plate_layout.addWidget(logo)
        top_layout.addWidget(plate)

        titles = QWidget()
        tlay = QVBoxLayout(titles)
        tlay.setContentsMargins(0, 0, 0, 0)
        tlay.setSpacing(1)
        title = QLabel("SmartLabel")
        title.setProperty("role", "apptitle")
        tlay.addWidget(title)
        subtitle = QLabel("Étiquettes de cotation : aperçu et impression")
        subtitle.setProperty("role", "hint")
        tlay.addWidget(subtitle)
        top_layout.addWidget(titles)
        top_layout.addStretch(1)

        file_chip = QFrame()
        file_chip.setProperty("role", "chip")
        file_chip.setAttribute(Qt.WA_StyledBackground, True)
        chip_layout = QHBoxLayout(file_chip)
        chip_layout.setContentsMargins(8, 5, 10, 5)
        chip_layout.setSpacing(6)
        badge = QLabel("XLSX")
        badge.setProperty("role", "pdfbadge")
        chip_layout.addWidget(badge)
        self.file_label = QLabel("Aucun fichier")
        self.file_label.setProperty("role", "filechip")
        self.file_label.setMinimumWidth(140)
        self.file_label.setTextFormat(Qt.PlainText)
        chip_layout.addWidget(self.file_label)
        top_layout.addWidget(file_chip)
        layout.addLayout(top_layout)

        actions = QHBoxLayout()
        actions.setSpacing(8)

        self.prefs_btn = QPushButton("Préférences")
        self.prefs_btn.setProperty("role", "ghost")
        self.prefs_btn.setToolTip(
            "Choisir si les corrections et suppressions modifient le "
            "fichier Excel.")
        self.prefs_btn.clicked.connect(self.ouvrir_preferences)
        actions.addWidget(self.prefs_btn)

        self.manual_btn = QPushButton("Saisie manuelle")
        self.manual_btn.setProperty("role", "ghost")
        self.manual_btn.setToolTip(
            "Ajouter des lignes sans fichier Excel.")
        self.manual_btn.clicked.connect(self.ouvrir_saisie_manuelle)
        actions.addWidget(self.manual_btn)

        self.rayonnage_btn = QPushButton("Rayonnage…")
        self.rayonnage_btn.setProperty("role", "ghost")
        self.rayonnage_btn.setToolTip(
            "Générer des étiquettes de rayonnage à partir d'un motif "
            "et de compteurs.")
        self.rayonnage_btn.clicked.connect(self.ouvrir_rayonnage)
        actions.addWidget(self.rayonnage_btn)

        self.adresses_btn = QPushButton("Adresses…")
        self.adresses_btn.setProperty("role", "ghost")
        self.adresses_btn.setToolTip(
            "Générer des étiquettes d'adresses au format Boite à partir "
            "d'un motif et de compteurs.")
        self.adresses_btn.clicked.connect(self.ouvrir_adresses)
        actions.addWidget(self.adresses_btn)

        self.open_btn = QPushButton("Ouvrir un classeur")
        self.open_btn.setProperty("role", "ghost")
        self.open_btn.clicked.connect(self.ouvrir_classeur)
        actions.addWidget(self.open_btn)

        self.preview_btn = QPushButton("Aperçu avant impression")
        self.preview_btn.setProperty("role", "primary")
        self.preview_btn.setEnabled(False)
        self.preview_btn.clicked.connect(self.ouvrir_apercu)
        actions.addWidget(self.preview_btn)

        self.theme_btn = QPushButton("Sombre")
        self.theme_btn.setProperty("role", "ghost")
        self.theme_btn.clicked.connect(self._toggle_theme)
        actions.addWidget(self.theme_btn)
        actions.addStretch(1)
        layout.addLayout(actions)

        return header

    # ---------- carte source / colonnes ----------
    def _build_source_card(self):
        card = QFrame()
        card.setProperty("role", "card")
        card.setAttribute(Qt.WA_StyledBackground, True)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(18, 12, 18, 12)
        lay.setSpacing(8)

        top = QHBoxLayout()
        titre = QLabel("Source")
        titre.setProperty("role", "pagetitle")
        top.addWidget(titre)
        top.addStretch(1)

        top.addWidget(QLabel("Feuille :"))
        self.sheet_combo = QComboBox()
        self.sheet_combo.setMinimumWidth(220)
        self.sheet_combo.currentTextChanged.connect(self._on_sheet_changed)
        top.addWidget(self.sheet_combo)
        self.cols_btn = QPushButton("Modifier les colonnes")
        self.cols_btn.setProperty("role", "ghost")
        self.cols_btn.setEnabled(False)
        self.cols_btn.setVisible(False)
        self.cols_btn.clicked.connect(self._choisir_colonnes)
        top.addWidget(self.cols_btn)
        lay.addLayout(top)

        pills = QHBoxLayout()
        pills.setSpacing(8)
        self.col_pills = {}
        for champ, label, _requis in CHAMPS:
            pill = QLabel(label)
            pill.setProperty("role", "statuspill")
            pill.setProperty("tone", "review")
            pills.addWidget(pill)
            self.col_pills[champ] = pill
        pills.addStretch(1)
        lay.addLayout(pills)

        return card

    # ---------- carte options d'étiquette ----------
    def _build_options_card(self):
        card = QFrame()
        card.setProperty("role", "card")
        card.setAttribute(Qt.WA_StyledBackground, True)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(18, 12, 18, 12)
        lay.setSpacing(8)

        titre = QLabel("Options d'étiquette")
        titre.setProperty("role", "pagetitle")
        lay.addWidget(titre)

        grid = QGridLayout()
        grid.setHorizontalSpacing(10)
        grid.setVerticalSpacing(6)

        def champ_chemin(valeur):
            champ = QLineEdit(valeur)
            champ.setReadOnly(True)
            champ.setToolTip(valeur)
            return champ

        def champ_parcourir(cible):
            btn = QPushButton("Parcourir…")
            btn.clicked.connect(lambda: self._choisir_image(cible))
            return btn

        # Ligne 1 : image en haut
        self.opt_haut = QCheckBox("Image en haut de la cote")
        self.opt_haut.setChecked(False)
        self.opt_haut.setToolTip(
            "Affiche l'image sélectionnée au-dessus de la cote.")
        grid.addWidget(self.opt_haut, 0, 0, 1, 2)
        self.opt_haut_path = champ_chemin("")
        grid.addWidget(self.opt_haut_path, 0, 2, 1, 2)
        self.opt_haut_browse = champ_parcourir(self.opt_haut_path)
        grid.addWidget(self.opt_haut_browse, 0, 4)

        # Ligne 2 : image en bas
        self.opt_bas = QCheckBox("Image en bas")
        self.opt_bas.setChecked(False)
        self.opt_bas.setToolTip(
            "Affiche l'image sélectionnée en bas de l'étiquette.")
        grid.addWidget(self.opt_bas, 1, 0, 1, 2)
        self.opt_bas_path = champ_chemin("")
        grid.addWidget(self.opt_bas_path, 1, 2, 1, 2)
        self.opt_bas_browse = champ_parcourir(self.opt_bas_path)
        grid.addWidget(self.opt_bas_browse, 1, 4)

        # Ligne 3 : libellé au-dessus de l'image du bas
        txt_lab = self._libelle_champ(
            "Libellé au-dessus de l'image du bas :")
        grid.addWidget(txt_lab, 2, 0, 1, 2)
        self.opt_texte = QLineEdit()
        self.opt_texte.setPlaceholderText("(vide = aucun libellé)")
        self.opt_texte.setToolTip(
            "Texte affiché au-dessus de l'image du bas ; "
            "laisser vide pour ne rien afficher.")
        grid.addWidget(self.opt_texte, 2, 2, 1, 3)

        grid.setColumnStretch(2, 1)
        lay.addLayout(grid)
        hint_images = QLabel(
            "La taille et la position des images se règlent dans l'aperçu "
            "avec « Changer position et taille ».")
        hint_images.setWordWrap(True)
        hint_images.setProperty("role", "hint")
        lay.addWidget(hint_images)

        self.opt_haut.toggled.connect(self._maj_options_images)
        self.opt_bas.toggled.connect(self._maj_options_images)
        self._maj_options_images()
        return card

    def _libelle_champ(self, texte):
        lab = QLabel(texte)
        lab.setProperty("role", "fieldlabel")
        return lab

    def _choisir_image(self, champ):
        chemin, _ = QFileDialog.getOpenFileName(
            self, "Choisir une image", champ.text() or ".",
            "Images (*.png *.jpg *.jpeg *.bmp *.gif)")
        if chemin:
            champ.setText(chemin)

    def _maj_options_images(self):
        haut = self.opt_haut.isChecked()
        bas = self.opt_bas.isChecked()
        self.opt_haut_path.setEnabled(haut)
        self.opt_haut_browse.setEnabled(haut)
        self.opt_bas_path.setEnabled(bas)
        self.opt_bas_browse.setEnabled(bas)

    def _options(self):
        return {
            "logo_haut": self.opt_haut.isChecked(),
            "logo_haut_chemin": self.opt_haut_path.text().strip(),
            "logo_haut_h": TAILLES_LOGO_HAUT["grand"],
            "logo_bas": self.opt_bas.isChecked(),
            "logo_bas_chemin": self.opt_bas_path.text().strip(),
            "logo_bas_h": TAILLES_LOGO_BAS["grand"],
            "texte_traite_par": self.opt_texte.text(),
        }

    # ---------- carte lignes ----------
    def _build_rows_card(self):
        card = QFrame()
        card.setProperty("role", "card")
        card.setAttribute(Qt.WA_StyledBackground, True)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(18, 12, 18, 12)
        lay.setSpacing(8)

        top = QHBoxLayout()
        titre = QLabel("Lignes")
        titre.setProperty("role", "pagetitle")
        top.addWidget(titre)
        top.addStretch(1)

        self.filter_edit = QLineEdit()
        self.filter_edit.setPlaceholderText("Filtrer (cote, direction, type…)")
        self.filter_edit.setClearButtonEnabled(True)
        self.filter_edit.setMaximumWidth(260)
        self.filter_edit.textChanged.connect(self._appliquer_filtre)
        top.addWidget(self.filter_edit)

        self.btn_all = QPushButton("Tout sélectionner")
        self.btn_all.setProperty("role", "ghost")
        self.btn_all.clicked.connect(lambda: self._cocher_tout(True))
        top.addWidget(self.btn_all)

        self.btn_none = QPushButton("Tout désélectionner")
        self.btn_none.setProperty("role", "ghost")
        self.btn_none.clicked.connect(lambda: self._cocher_tout(False))
        top.addWidget(self.btn_none)

        self.btn_modifier_ligne = QPushButton("Modifier la ligne")
        self.btn_modifier_ligne.setProperty("role", "ghost")
        self.btn_modifier_ligne.setEnabled(False)
        self.btn_modifier_ligne.setToolTip(
            "Sélectionnez une ligne manuelle à corriger.")
        self.btn_modifier_ligne.clicked.connect(
            self._modifier_ligne_selectionnee)
        top.addWidget(self.btn_modifier_ligne)

        self.btn_supprimer_ligne = QPushButton("Supprimer la ligne")
        self.btn_supprimer_ligne.setProperty("role", "ghost")
        self.btn_supprimer_ligne.setEnabled(False)
        self.btn_supprimer_ligne.clicked.connect(
            self._supprimer_ligne_selectionnee)
        top.addWidget(self.btn_supprimer_ligne)

        self.btn_exporter_excel = QPushButton("Exporter en Excel…")
        self.btn_exporter_excel.setProperty("role", "ghost")
        self.btn_exporter_excel.setEnabled(False)
        self.btn_exporter_excel.setToolTip(
            "Enregistrer toutes les lignes du tableau dans un nouveau "
            "classeur Excel.")
        self.btn_exporter_excel.clicked.connect(self._exporter_excel)
        top.addWidget(self.btn_exporter_excel)

        lay.addLayout(top)

        stats = QHBoxLayout()
        stats.setSpacing(18)
        self.stat_boite = QLabel("Boite : 0")
        self.stat_boite.setProperty("role", "countvalue")
        self.stat_chrono = QLabel("Chrono : 0")
        self.stat_chrono.setProperty("role", "countvalue")
        self.stat_non = QLabel("Non rendues : 0")
        self.stat_non.setProperty("role", "countvalue")
        self.stat_sel = QLabel("Sélection : 0 / 0")
        self.stat_sel.setProperty("role", "countlabel")
        for w in (self.stat_boite, self.stat_chrono, self.stat_non,
                  self.stat_sel):
            stats.addWidget(w)
        stats.addStretch(1)
        lay.addLayout(stats)

        self.table = QTableWidget(0, 9)
        self.table.setHorizontalHeaderLabels([
            "Inclure", "Ligne", "Source", "Cote", "Direction",
            "Type documentaire", "Service", "Conditionnement", "Statut"])
        self.table.verticalHeader().setVisible(False)
        self.table.setAlternatingRowColors(True)
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.table.setSortingEnabled(False)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(4, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.Stretch)
        header.setSectionResizeMode(6, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(7, QHeaderView.ResizeToContents)
        header.setSectionResizeMode(8, QHeaderView.ResizeToContents)
        self.table.setMinimumHeight(260)
        self.table.itemChanged.connect(self._on_item_changed)
        self.table.itemSelectionChanged.connect(
            self._maj_bouton_suppression)
        self.table.setContextMenuPolicy(Qt.CustomContextMenu)
        self.table.customContextMenuRequested.connect(self._menu_lignes)
        self._raccourci_suppr = QShortcut(
            QKeySequence(Qt.Key_Delete), self.table)
        self._raccourci_suppr.setContext(Qt.WidgetShortcut)
        self._raccourci_suppr.activated.connect(
            self._supprimer_ligne_selectionnee)
        lay.addWidget(self.table, 1)

        return card

    # ---------- carte emplacements ----------
    def _build_slots_card(self):
        card = QFrame()
        card.setProperty("role", "card")
        card.setAttribute(Qt.WA_StyledBackground, True)
        lay = QVBoxLayout(card)
        lay.setContentsMargins(18, 12, 18, 12)
        lay.setSpacing(8)

        titre = QHBoxLayout()
        lab = QLabel("Emplacements mémorisés")
        lab.setProperty("role", "pagetitle")
        titre.addWidget(lab)
        self.slot_mode_label = QLabel()
        self.slot_mode_label.setProperty("role", "hint")
        titre.addWidget(self.slot_mode_label)
        titre.addStretch(1)
        lay.addLayout(titre)

        grid = QHBoxLayout()
        grid.setSpacing(24)
        self.slot_labels = {}
        self.slot_reset = {}
        for cle, nom, config in DISPOSITIONS:
            bloc = QHBoxLayout()
            nom_lab = QLabel(f"{nom} :")
            nom_lab.setProperty("role", "countlabel")
            bloc.addWidget(nom_lab)
            val = QLabel()
            val.setProperty("role", "countvalue")
            bloc.addWidget(val)
            reset = QPushButton("Réinitialiser")
            reset.setProperty("role", "ghost")
            reset.clicked.connect(lambda _=False, k=cle: self._reset_slots(k))
            bloc.addWidget(reset)
            bloc.addStretch(1)
            grid.addLayout(bloc, 1)
            self.slot_labels[cle] = val
            self.slot_reset[cle] = reset
        lay.addLayout(grid)

        aide = QLabel(
            "À la génération, les emplacements restants de la dernière page "
            "sont remplis en premier ; les cases déjà imprimées restent vides "
            "dans le PDF. « Réinitialiser » démarre une planche neuve.")
        aide.setProperty("role", "hint")
        aide.setWordWrap(True)
        lay.addWidget(aide)

        return card

    # ---------- actions fichier ----------
    def ouvrir_classeur(self):
        chemin, _ = QFileDialog.getOpenFileName(
            self, "Choisir un classeur Excel", "",
            "Classeurs Excel (*.xlsx *.xlsm)")
        if chemin:
            self.charger_classeur(chemin)

    def charger_classeur(self, chemin):
        try:
            wb = load_workbook(chemin, data_only=True, read_only=True)
        except Exception as exc:
            QMessageBox.critical(self, "Lecture impossible", str(exc))
            return
        feuilles = [n for n in wb.sheetnames if n != NOM_FEUILLE_MANQUANTES]
        wb.close()
        if not feuilles:
            QMessageBox.warning(self, "Aucune feuille",
                                "Aucune feuille source dans le classeur.")
            return

        self.mode_manuel = False
        self.chemin_excel = chemin
        self.file_label.setText(os.path.basename(chemin))
        self.status_label.setText(
            f"Classeur chargé : {os.path.basename(chemin)}")
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        self.sheet_combo.addItems(feuilles)
        self.sheet_combo.blockSignals(False)
        self.charger_feuille(feuilles[0])

    def _on_sheet_changed(self, nom):
        if nom and self.chemin_excel:
            self.charger_feuille(nom)

    def charger_feuille(self, feuille):
        if not self.chemin_excel:
            return
        self.feuille = feuille
        self._rangs_excel_masques = set()
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            entete, brutes = lire_lignes(self.chemin_excel, feuille)
        except Exception as exc:
            QApplication.restoreOverrideCursor()
            QMessageBox.critical(self, "Lecture impossible", str(exc))
            return

        cols, manquantes = detecter_colonnes(
            entete, brutes, self.chemin_excel, feuille,
            obligatoires=self.champs_obligatoires)
        if manquantes:
            dlg = ColonnesDialog(
                self, entete, cols,
                obligatoires=self.champs_obligatoires)
            QApplication.restoreOverrideCursor()
            if dlg.exec() != QDialog.Accepted:
                self.status_label.setText(
                    f"Feuille '{feuille}' : colonnes obligatoires non "
                    "définies, rien chargé.")
                self._vider_table()
                return
            cols = dlg.values()
            QApplication.setOverrideCursor(Qt.WaitCursor)

        self.entete = entete
        self.brutes = brutes
        self.cols = cols
        self.mode_manuel = False
        self.largeur_cote_excel = detecter_largeur_cote(
            self.chemin_excel, feuille, cols.get("cote"))
        self._reconstruire_lignes()
        QApplication.restoreOverrideCursor()

        # Allow manual remapping even when automatic detection succeeded.
        self._rafraichir_table()

    def _choisir_colonnes(self):
        if not self.chemin_excel or not self.brutes:
            return
        dlg = ColonnesDialog(
            self, self.entete, self.cols,
            obligatoires=self.champs_obligatoires)
        if dlg.exec() == QDialog.Accepted:
            self.cols = dlg.values()
            self.largeur_cote_excel = detecter_largeur_cote(
                self.chemin_excel, self.feuille, self.cols.get("cote"))
            self._reconstruire_lignes()
            self._rafraichir_table()

    # ---------- saisie manuelle ----------
    def ouvrir_saisie_manuelle(self):
        dlg = SaisieManuelleDialog(
            self, self._manuel_lignes, self.listes_predefinies,
            self.cote_digits_effectif(),
            on_ajout=self._ligne_manuelle_ajoutee,
            obligatoires=self.champs_obligatoires)
        dlg.exec()

    def _ligne_manuelle_ajoutee(self, lignes):
        self.charger_saisie_manuelle(lignes)
        self.status_label.setText(
            f"Ligne manuelle ajoutée ({len(lignes)} au total).")

    def charger_saisie_manuelle(self, lignes):
        self._manuel_lignes = [dict(ligne) for ligne in lignes]
        self.mode_manuel = not bool(self.chemin_excel)
        if not self.chemin_excel:
            self.feuille = "Saisie manuelle"
            self.entete = list(ENTETE_MANUELLE)
            self.cols = {nom: i for i, nom in enumerate(ENTETE_MANUELLE)}
            self.brutes = []
            self.file_label.setText("Saisie manuelle (sans Excel)")
            self.sheet_combo.blockSignals(True)
            self.sheet_combo.clear()
            self.sheet_combo.addItem("Saisie manuelle")
            self.sheet_combo.blockSignals(False)
        self._reconstruire_lignes()
        self._rafraichir_table()

    def cote_digits_effectif(self):
        if self.chemin_excel and self.largeur_cote_excel:
            return self.largeur_cote_excel
        return self.cote_digits

    def _reconstruire_lignes(self):
        """Fusionne les lignes Excel et les lignes saisies manuellement."""
        self.lignes = []
        self._nums_excel = set()
        self._nums_manuelles = set()
        digits = self.cote_digits_effectif()
        if self.chemin_excel and self.brutes and self.cols:
            self.lignes = construire_lignes(
                self.brutes, self.cols, source="excel",
                cote_digits=digits,
                rangs_ignores=self._rangs_excel_masques)
            self._nums_excel = {ligne.num for ligne in self.lignes}
        base = max(self._nums_excel, default=1)
        self._base_num_manuel = base
        if not self._manuel_lignes:
            return
        brutes = [list(ENTETE_MANUELLE)]
        for ligne in self._manuel_lignes:
            brutes.append([
                ligne.get("cote", ""),
                ligne.get("direction", ""),
                ligne.get("type_doc", ""),
                ligne.get("service", ""),
                ligne.get("cond", ""),
            ])
        cols = {nom: i for i, nom in enumerate(ENTETE_MANUELLE)}
        manuelles = construire_lignes(brutes, cols, source="manuel",
                                      cote_digits=digits)
        for i, ligne in enumerate(manuelles):
            ligne.num = base + 1 + i
        self.lignes.extend(manuelles)
        self._nums_manuelles = {ligne.num for ligne in manuelles}

    def _rafraichir_table(self):
        if not self.chemin_excel and not self._manuel_lignes:
            self.feuille = ""
            self.entete = []
            self.cols = {}
            self.mode_manuel = True
            self.file_label.setText("Aucun fichier")
            self.sheet_combo.blockSignals(True)
            self.sheet_combo.clear()
            self.sheet_combo.blockSignals(False)
        if self.chemin_excel:
            self.cols_btn.setEnabled(True)
            self.cols_btn.setVisible(True)
        else:
            self.cols_btn.setEnabled(False)
            self.cols_btn.setVisible(False)
        self._maj_pills()
        self._remplir_table()
        self.recalculer()
        parties = []
        if self._nums_excel:
            parties.append(f"{len(self._nums_excel)} ligne(s) Excel")
        if self._nums_manuelles:
            parties.append(f"{len(self._nums_manuelles)} ligne(s) manuelle(s)")
        if parties:
            self.status_label.setText("Chargé : " + " + ".join(parties) + ".")
        else:
            self.status_label.setText("Aucune ligne chargée.")
        self._maj_bouton_suppression()

    def _maj_pills(self):
        for champ, label, _requis in CHAMPS:
            requis = est_champ_obligatoire(champ, self.champs_obligatoires)
            titre = label + (" *" if requis else "")
            idx = self.cols.get(champ)
            pill = self.col_pills[champ]
            if idx is None:
                pill.setText(f"{titre} : absente")
                pill.setProperty("tone", "remove" if requis else "review")
            else:
                nom = (str(self.entete[idx]).strip()
                       if idx < len(self.entete) and self.entete[idx] is not None
                       else f"col. {idx + 1}")
                pill.setText(f"{titre} : {nom}")
                pill.setProperty("tone", "preserve")
            pill.style().unpolish(pill)
            pill.style().polish(pill)

    # ---------- table ----------
    def _vider_table(self):
        self.chemin_excel = ""
        self.feuille = ""
        self.entete = []
        self.brutes = []
        self.cols = {}
        self.largeur_cote_excel = None
        self._rangs_excel_masques = set()
        self.mode_manuel = True
        self.table.setRowCount(0)
        self.preview_btn.setEnabled(False)
        self.cols_btn.setEnabled(False)
        self.cols_btn.setVisible(False)
        self._reconstruire_lignes()
        self.resultat = Resultat()
        if self.lignes:
            self._remplir_table()
            self.recalculer()
        self._maj_bouton_suppression()
        for champ, label, _r in CHAMPS:
            requis = est_champ_obligatoire(champ, self.champs_obligatoires)
            pill = self.col_pills[champ]
            pill.setText(label + (" *" if requis else ""))
            pill.setProperty("tone", "review")
            pill.style().unpolish(pill)
            pill.style().polish(pill)

    def _remplir_table(self):
        self.table.blockSignals(True)
        self.table.setRowCount(0)
        self.table.setRowCount(len(self.lignes))
        for r, ligne in enumerate(self.lignes):
            manuel = getattr(ligne, "source", "excel") == "manuel"
            item = QTableWidgetItem()
            item.setFlags(Qt.ItemIsUserCheckable | Qt.ItemIsEnabled)
            item.setCheckState(Qt.Checked)
            item.setTextAlignment(Qt.AlignCenter)
            item.setToolTip(
                "Ligne saisie manuellement" if manuel
                else "Ligne du fichier Excel")
            self.table.setItem(r, 0, item)

            source = self._cell("Manuel" if manuel else "Excel")
            source.setToolTip(
                "Ligne manuelle : sélectionnez-la puis cliquez sur "
                "« Modifier la ligne »." if manuel else
                "Ligne Excel : modifiable et supprimable dans l'application "
                "pour cette session ; le fichier Excel reste inchangé.")
            source.setTextAlignment(Qt.AlignCenter)
            if manuel:
                source.setForeground(QColor("#b45309"))
                police = source.font()
                police.setBold(True)
                source.setFont(police)

            numero = (f"M{ligne.num - self._base_num_manuel}" if manuel
                      else str(ligne.num))
            self.table.setItem(r, 1, self._cell(numero))
            self.table.setItem(r, 2, source)
            self.table.setItem(r, 3, self._cell(ligne.cote))
            self.table.setItem(r, 4, self._cell(ligne.direction))
            self.table.setItem(r, 5, self._cell(ligne.type_doc))
            self.table.setItem(r, 6, self._cell(ligne.service))
            self.table.setItem(r, 7, self._cell(
                "" if ligne.cond is None else str(ligne.cond)))
            self.table.setItem(r, 8, self._cell(""))
            if manuel:
                fond = QColor(255, 191, 0, 36)
                for c in range(9):
                    cellule = self.table.item(r, c)
                    if cellule is not None:
                        cellule.setBackground(fond)
        self.table.blockSignals(False)
        self._appliquer_filtre(self.filter_edit.text())

    @staticmethod
    def _cell(texte):
        item = QTableWidgetItem(texte)
        item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
        return item

    def _on_item_changed(self, item):
        if item is not None and item.column() == 0:
            self._timer_recalc.start()

    # ---------- suppression des lignes ----------
    @staticmethod
    def _est_manuelle(ligne):
        return getattr(ligne, "source", "excel") == "manuel"

    def _rangs_selectionnes(self):
        modele = self.table.selectionModel()
        if modele is None:
            return []
        rangs = {index.row() for index in modele.selectedRows()}
        if not rangs:
            rangs = {index.row() for index in modele.selectedIndexes()}
        return sorted(r for r in rangs if 0 <= r < len(self.lignes))

    def _lignes_selectionnees(self):
        return [(r, self.lignes[r]) for r in self._rangs_selectionnes()]

    def _ligne_supprimable(self, r):
        return 0 <= r < len(self.lignes)

    def _selection_supprimable(self, lignes):
        return bool(lignes) and all(
            self._ligne_supprimable(r) for r, _ligne in lignes)

    def _maj_bouton_suppression(self):
        if not hasattr(self, "btn_supprimer_ligne"):
            return
        lignes = self._lignes_selectionnees()
        bouton_modifier = getattr(self, "btn_modifier_ligne", None)
        if bouton_modifier is not None:
            unique = len(lignes) == 1
            bouton_modifier.setEnabled(unique)
            bouton_modifier.setToolTip(
                "Modifier la ligne sélectionnée pour cette session."
                if unique else
                "Sélectionnez une seule ligne à modifier.")
        bouton_export = getattr(self, "btn_exporter_excel", None)
        if bouton_export is not None:
            bouton_export.setEnabled(bool(self.lignes))
        bouton = self.btn_supprimer_ligne
        n = len(lignes)
        bouton.setText("Supprimer la ligne" if n <= 1
                       else f"Supprimer les {n} lignes")
        bouton.setEnabled(self._selection_supprimable(lignes))
        if n == 0:
            bouton.setToolTip(
                "Sélectionnez une ou plusieurs lignes à retirer pour cette "
                "session (Maj+flèches, Ctrl+clic ou Maj+clic).")
            return
        manuelles = sum(1 for _r, ligne in lignes if self._est_manuelle(ligne))
        excel = n - manuelles
        if n == 1:
            if manuelles:
                numero = lignes[0][1].num - self._base_num_manuel
                bouton.setToolTip(
                    f"Retirer la ligne manuelle M{numero} du tableau.")
            else:
                bouton.setToolTip(
                    "Masquer cette ligne Excel pour cette session "
                    "(fichier Excel conservé).")
            return
        details = []
        if manuelles:
            details.append(f"{manuelles} manuelle(s)")
        if excel:
            details.append(f"{excel} Excel")
        bouton.setToolTip(
            "Retirer " + " et ".join(details) + " pour cette session "
            "(fichier Excel conservé).")

    def _appliquer_changements_session(self, ligne, valeurs):
        index = None
        for i, candidate in enumerate(self.lignes):
            if candidate is ligne:
                index = i
                break
        if index is None:
            return False

        source = None
        if (not self._est_manuelle(ligne)
                and 1 <= ligne.num <= len(self.brutes)):
            source = list(self.brutes[ligne.num - 1])
        champs_excel = {
            "cote": "cote",
            "direction": "direction",
            "type_doc": "typedocumentaire",
            "service": "service",
            "cond": "conditionnement",
        }
        colonnes_table = {
            "cote": 3,
            "direction": 4,
            "type_doc": 5,
            "service": 6,
            "cond": 7,
        }
        for attribut, valeur in valeurs.items():
            setattr(ligne, attribut, valeur)
            if source is not None:
                champ = champs_excel.get(attribut)
                colonne = self.cols.get(champ) if champ else None
                if colonne is not None:
                    if colonne >= len(source):
                        source.extend([None] * (colonne + 1 - len(source)))
                    source[colonne] = valeur or None
            cellule = self.table.item(index, colonnes_table[attribut])
            if cellule is not None:
                cellule.setText(str(valeur or ""))
        if source is not None:
            self.brutes[ligne.num - 1] = tuple(source)
        return True

    def _modifier_ligne_selectionnee(self):
        lignes = self._lignes_selectionnees()
        if len(lignes) != 1:
            return
        ligne = lignes[0][1]
        valeurs = {
            "cote": ligne.cote,
            "direction": ligne.direction,
            "type_doc": ligne.type_doc,
            "service": ligne.service,
            "cond": "" if ligne.cond is None else str(ligne.cond),
        }
        manuelle = self._est_manuelle(ligne)
        conditionnable = (manuelle
                          or self.cols.get("conditionnement") is not None)
        dlg = ModifierLigneDialog(
            self, valeurs, self.listes_predefinies,
            self.cote_digits_effectif(), conditionnable=conditionnable,
            obligatoires=self.champs_obligatoires)
        if dlg.exec() != QDialog.Accepted or dlg.ligne is None:
            return
        if manuelle:
            index = ligne.num - self._base_num_manuel - 1
            if not (0 <= index < len(self._manuel_lignes)):
                return
            self._manuel_lignes[index] = dlg.ligne
            self._reconstruire_lignes()
            self._rafraichir_table()
        else:
            valeurs_modifiees = dict(dlg.ligne)
            if not conditionnable:
                valeurs_modifiees.pop("cond", None)
            self._appliquer_changements_session(ligne, valeurs_modifiees)
            self.recalculer()
            self._maj_bouton_suppression()
        self.status_label.setText(
            f"Ligne modifiée pour cette session : cote "
            f"« {dlg.ligne['cote']} » (fichier Excel inchangé).")

    def _exporter_excel(self):
        if not self.lignes:
            return
        if self.chemin_excel:
            base = os.path.splitext(os.path.basename(self.chemin_excel))[0]
            defaut = f"{base}-export.xlsx"
        else:
            defaut = "saisie-manuelle.xlsx"
        chemin, _ = QFileDialog.getSaveFileName(
            self, "Exporter le tableau en Excel", defaut,
            "Classeur Excel (*.xlsx)")
        if not chemin:
            return
        if not chemin.lower().endswith(".xlsx"):
            chemin += ".xlsx"
        donnees = [{
            "cote": ligne.cote,
            "direction": ligne.direction,
            "type_doc": ligne.type_doc,
            "service": ligne.service,
            "cond": "" if ligne.cond is None else ligne.cond,
        } for ligne in self.lignes]
        try:
            ecrire_lignes_manuelles(chemin, donnees)
        except OSError as exc:
            QMessageBox.critical(self, "Export impossible", str(exc))
            return
        self.status_label.setText(
            f"Tableau exporté : {os.path.basename(chemin)}.")
        QMessageBox.information(
            self, "Export Excel terminé",
            f"Les {len(donnees)} ligne(s) du tableau ont été exportées "
            f"dans :\n{chemin}\n\nLe fichier Excel d'origine n'a pas été "
            "modifié.")

    def _supprimer_ligne_selectionnee(self):
        lignes = self._lignes_selectionnees()
        if not lignes:
            return
        manuelles = [ligne for _r, ligne in lignes
                     if self._est_manuelle(ligne)]
        excel = [ligne for _r, ligne in lignes
                 if not self._est_manuelle(ligne)]

        n = len(lignes)
        if n == 1:
            ligne = lignes[0][1]
            if manuelles:
                numero = ligne.num - self._base_num_manuel
                reponse = QMessageBox.question(
                    self, "Retirer la ligne manuelle",
                    f"Retirer la ligne M{numero} (cote « {ligne.cote} ») du "
                    "tableau ?\n\nLe fichier Excel n'est pas modifié.",
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            else:
                reponse = QMessageBox.question(
                    self, "Masquer la ligne Excel",
                    f"Masquer la ligne {ligne.num} (cote « {ligne.cote} ») "
                    "pour cette session ?\n\nLe fichier Excel n'est pas "
                    "modifié.",
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reponse != QMessageBox.Yes:
                return
        else:
            details = [f"• {len(manuelles)} ligne(s) manuelle(s) seront "
                       "retirées du tableau."]
            if excel:
                details.append(
                    f"• {len(excel)} ligne(s) Excel seront masquées pour "
                    "cette session (fichier Excel conservé).")
            reponse = QMessageBox.question(
                self, "Retirer les lignes sélectionnées",
                f"Retirer {n} ligne(s) sélectionnée(s) du tableau ?\n\n"
                + "\n".join(details),
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if reponse != QMessageBox.Yes:
                return

        index_manuels = sorted({
            ligne.num - self._base_num_manuel - 1 for ligne in manuelles},
            reverse=True)
        for index in index_manuels:
            if 0 <= index < len(self._manuel_lignes):
                del self._manuel_lignes[index]

        numeros = {ligne.num for ligne in excel}
        if numeros:
            self._rangs_excel_masques.update(numeros)
        self._reconstruire_lignes()
        self._rafraichir_table()

        details = []
        if manuelles:
            details.append(f"{len(manuelles)} manuelle(s)")
        if excel:
            details.append(f"{len(excel)} Excel")
        self.status_label.setText(
            f"{n} ligne(s) retirée(s) pour cette session : "
            + " + ".join(details) + ".")
        self._maj_bouton_suppression()

    def _menu_lignes(self, pos):
        r = self.table.rowAt(pos.y())
        if r < 0 or r >= len(self.lignes):
            return
        if r not in self._rangs_selectionnes():
            self.table.selectRow(r)
        lignes = self._lignes_selectionnees()
        if not lignes:
            return
        menu = QMenu(self)
        if len(lignes) == 1:
            texte = "Retirer la ligne du tableau"
        else:
            texte = f"Retirer les {len(lignes)} lignes du tableau"
        action = menu.addAction(texte)
        action.setEnabled(self._selection_supprimable(lignes))
        action.triggered.connect(self._supprimer_ligne_selectionnee)
        menu.exec(self.table.viewport().mapToGlobal(pos))

    def _cocher_tout(self, etat):
        if self._selection_massive_active or self._selection_worker is not None:
            return

        self._timer_recalc.stop()
        self._selection_massive_active = True
        self._selection_massive_cible = (
            Qt.Checked if etat else Qt.Unchecked)
        self._selection_massive_index = 0
        self._selection_massive = []
        self._selection_massive_resultat = None
        widgets = (
            self.table, self.filter_edit, self.btn_all, self.btn_none,
            self.open_btn, self.sheet_combo, self.cols_btn,
        )
        self._selection_massive_widgets = [
            (widget, widget.isEnabled()) for widget in widgets
        ]
        for widget, _was_enabled in self._selection_massive_widgets:
            widget.setEnabled(False)
        self.preview_btn.setEnabled(False)
        self.status_label.setText("Mise à jour de la sélection...")
        self._selection_timer.start(0)

    def _cocher_tout_batch(self):
        if not self._selection_massive_active:
            return

        total = min(self.table.rowCount(), len(self.lignes))
        debut = self._selection_massive_index
        fin = min(debut + 400, total)
        signaux_bloques = self.table.blockSignals(True)
        mises_a_jour_actives = self.table.updatesEnabled()
        self.table.setUpdatesEnabled(False)
        try:
            for row in range(debut, fin):
                item = self.table.item(row, 0)
                if item is None:
                    continue
                if not self.table.isRowHidden(row):
                    item.setCheckState(self._selection_massive_cible)
                if item.checkState() == Qt.Checked:
                    self._selection_massive.append(self.lignes[row])
        except Exception as exc:
            self._echec_selection_massive(str(exc))
            return
        finally:
            self.table.blockSignals(signaux_bloques)
            self.table.setUpdatesEnabled(mises_a_jour_actives)

        self._selection_massive_index = fin
        if fin < total:
            self.status_label.setText(
                f"Mise à jour de la sélection : {fin} / {total}")
            self._selection_timer.start(1)
            return

        worker = CalculerSelectionThread(
            list(self._selection_massive), list(self.lignes), self,
            self.priorite_direction_service,
            obligatoires=dict(self.champs_obligatoires))
        self._selection_worker = worker
        worker.resultat_pret.connect(self._selection_massive_calculee)
        worker.erreur.connect(self._echec_selection_massive)
        worker.finished.connect(self._selection_worker_termine)
        worker.finished.connect(worker.deleteLater)
        self.status_label.setText("Calcul des lignes sélectionnées...")
        worker.start()

    def _selection_massive_calculee(self, resultat):
        self._selection_massive_resultat = resultat
        self.resultat = resultat
        self._maj_compteurs(len(self._selection_massive))
        self.preview_btn.setEnabled(False)
        self._maj_slots()
        self._selection_massive_statut_index = 0
        self._maj_statuts_batch()

    def _maj_statuts_batch(self):
        if not self._selection_massive_active:
            return
        resultat = self._selection_massive_resultat
        if resultat is None:
            return

        total = min(self.table.rowCount(), len(self.lignes))
        debut = self._selection_massive_statut_index
        fin = min(debut + 400, total)
        signaux_bloques = self.table.blockSignals(True)
        mises_a_jour_actives = self.table.updatesEnabled()
        self.table.setUpdatesEnabled(False)
        try:
            for row in range(debut, fin):
                ligne = self.lignes[row]
                item = self.table.item(row, 8)
                statut = resultat.statuts.get(ligne.num, "")
                if item is not None and item.text() != statut:
                    item.setText(statut)
        except Exception as exc:
            self._echec_selection_massive(str(exc))
            return
        finally:
            self.table.blockSignals(signaux_bloques)
            self.table.setUpdatesEnabled(mises_a_jour_actives)

        self._selection_massive_statut_index = fin
        if fin < total:
            self.status_label.setText(
                f"Mise à jour des statuts : {fin} / {total}")
            self._statuts_timer.start(1)
            return

        nombre_selectionne = len(self._selection_massive)
        self._selection_massive_active = False
        self._selection_massive_cible = None
        self._selection_massive_resultat = None
        self._selection_massive = []
        for widget, was_enabled in self._selection_massive_widgets:
            widget.setEnabled(was_enabled)
        self._selection_massive_widgets = []
        self.preview_btn.setEnabled(bool(nombre_selectionne))
        self.status_label.setText(
            f"Sélection mise à jour : {nombre_selectionne} ligne(s).")

    def _maj_compteurs(self, nombre_selectionne):
        n_boite = sum(
            1 for etiquette in self.resultat.etiquettes
            if "boite" in etiquette[3])
        n_chrono = sum(
            1 for etiquette in self.resultat.etiquettes
            if "chrono" in etiquette[3])
        self.stat_boite.setText(f"Boite : {n_boite}")
        self.stat_chrono.setText(f"Chrono : {n_chrono}")
        self.stat_non.setText(
            f"Non rendues : {len(self.resultat.non_rendus)}")
        self.stat_sel.setText(
            f"Sélection : {nombre_selectionne} / {len(self.lignes)}")
        self.preview_btn.setEnabled(bool(nombre_selectionne))

    def _echec_selection_massive(self, message):
        self._selection_timer.stop()
        self._statuts_timer.stop()
        self._selection_massive_active = False
        self._selection_massive_cible = None
        self._selection_massive_resultat = None
        self._selection_massive = []
        for widget, was_enabled in self._selection_massive_widgets:
            widget.setEnabled(was_enabled)
        self._selection_massive_widgets = []
        self.preview_btn.setEnabled(False)
        self.status_label.setText("Échec de la mise à jour de la sélection.")
        QMessageBox.critical(
            self, "Mise à jour impossible",
            f"Impossible de recalculer la sélection : {message}")

    def _selection_worker_termine(self):
        self._selection_worker = None

    def _appliquer_filtre(self, texte):
        texte = normaliser(texte) if texte else ""
        for r in range(self.table.rowCount()):
            if not texte:
                self.table.setRowHidden(r, False)
                continue
            ligne = self.lignes[r]
            manuel = getattr(ligne, "source", "excel") == "manuel"
            numero = (f"m{ligne.num - self._base_num_manuel}" if manuel
                      else str(ligne.num))
            blob = normaliser(" ".join([
                numero, ligne.cote, ligne.direction, ligne.type_doc,
                ligne.service, "" if ligne.cond is None else str(ligne.cond),
                "manuel" if manuel else "excel"]))
            self.table.setRowHidden(r, texte not in blob)

    # ---------- recalcul des décisions ----------
    def recalculer(self):
        selection = []
        for r in range(self.table.rowCount()):
            item = self.table.item(r, 0)
            if item is not None and item.checkState() == Qt.Checked:
                selection.append(self.lignes[r])

        self.resultat = construire_etiquettes(
            selection, self.lignes, self.priorite_direction_service,
            obligatoires=self.champs_obligatoires)
        self._maj_compteurs(len(selection))

        # mises à jour du statut (cellules modifiées uniquement)
        self.table.blockSignals(True)
        for r, ligne in enumerate(self.lignes):
            statut = self.resultat.statuts.get(ligne.num, "")
            item = self.table.item(r, 8)
            if item is not None and item.text() != statut:
                item.setText(statut)
        self.table.blockSignals(False)

        self.preview_btn.setEnabled(bool(selection))
        self._maj_slots()

    # ---------- emplacements ----------
    def _maj_slots(self):
        if hasattr(self, "slot_mode_label"):
            self.slot_mode_label.setText(
                "· Mode automatique" if self.slots_mode == "auto"
                else "· Mode manuel")
        for cle, nom, config in DISPOSITIONS:
            cap = capacite(config)
            start = self.etats[cle]["start"]
            occ = len(self.etats[cle].get("occupied") or ())
            if occ:
                txt = (f"{occ}/{cap} occupés (page ouverte, "
                       f"page {start // cap + 1})")
            else:
                txt = f"0/{cap} : planche neuve (page {start // cap + 1})"
            self.slot_labels[cle].setText(txt)

    def _reset_slots(self, cle):
        ancien = {"start": self.etats[cle]["start"],
                  "occupied": set(self.etats[cle].get("occupied") or ())}
        self.etats[cle] = {"start": 0, "occupied": set()}
        try:
            sauver_etats(self.etats)
        except OSError as exc:
            self.etats[cle] = ancien
            QMessageBox.critical(
                self, "Paramètres non enregistrés",
                f"Impossible de réinitialiser la position : {exc}")
            return
        self._maj_slots()
        nom = "Boite" if cle == "boite" else "Chrono"
        self.status_label.setText(
            f"Chaîne {nom} réinitialisée : la prochaine génération démarre "
            "sur une planche neuve.")

    # ---------- aperçu / génération ----------
    def _construire_plans_apercu(self, occupations=None):
        plans = {}
        self._preview_data = {}
        for cle, nom, config in DISPOSITIONS:
            subset = [
                etiquette for etiquette in self.resultat.etiquettes
                if cle in etiquette[3]
            ]
            if not subset:
                continue
            start = self.etats[cle]["start"]
            occ = set(self.etats[cle].get("occupied") or ())
            if occupations is not None and cle in occupations:
                occ = set(occupations[cle])
            pages, new_start, new_occ = planifier(
                subset, start, config, occ)
            plans[cle] = {
                "pages": pages, "new_start": new_start,
                "start": start, "occupied": set(occ),
                "new_occupied": set(new_occ),
                "etiquettes": subset, "config": config,
                "suffixe": nom}
            self._preview_data[cle] = {
                "etiquettes": subset, "start": start,
                "occupied": set(occ), "new_start": new_start,
                "new_occupied": set(new_occ), "config": config,
                "suffixe": nom}
        return plans

    def _modeles_layout(self):
        modeles = {}
        resultat = getattr(self, "resultat", None)
        for cle, _nom, _config in DISPOSITIONS:
            modeles[cle] = [
                etiquette for etiquette in (resultat.etiquettes
                                            if resultat else [])
                if cle in etiquette[3]]
        return modeles

    def ouvrir_editeur_layout(self):
        self.recalculer()
        options = dict(self._options())
        if not str(options.get("texte_traite_par") or "").strip():
            options["texte_traite_par"] = "Service concerné"
        dlg = LayoutEditorDialog(
            self, self.layouts, options, self._modeles_layout(),
            self.layouts_locaux)
        if dlg.exec() != QDialog.Accepted:
            return False
        nouveaux = dlg.layouts()
        if getattr(dlg, "global_seulement", False):
            cle = getattr(dlg, "defaut_global_cle", None)
            if cle in nouveaux:
                globaux = dict(self.layouts)
                globaux[cle] = nouveaux[cle]
                self.layouts = globaux
        else:
            self.layouts = nouveaux
            self.layouts_locaux = dlg.layouts_locaux()
        self._appliquer_layouts()
        self._sauver_preferences()
        if getattr(dlg, "global_seulement", False):
            nom = next(
                (n for c, n, _cfg in DISPOSITIONS
                 if c == getattr(dlg, "defaut_global_cle", None)),
                "sélectionné")
            self.status_label.setText(
                f"Réglage global {nom} enregistré comme défaut pour toutes "
                "les étiquettes ; les personnalisations locales sont "
                "conservées.")
        else:
            self.status_label.setText(
                "Position et taille des éléments enregistrées "
                "(réglages globaux et personnalisations locales).")
        return True

    def ouvrir_apercu(self):
        if not self.lignes:
            return
        self.recalculer()
        resultat = self.resultat
        plans = self._construire_plans_apercu()

        if not plans and not resultat.non_rendus:
            QMessageBox.information(
                self, "Aperçu",
                "Aucune étiquette à rendre avec la sélection courante.")
            return

        dlg = PreviewDialog(
            self, plans, resultat.non_rendus, self._options(),
            manuel=self.slots_mode == "manuel",
            editeur=self.ouvrir_editeur_layout)
        if dlg.exec() == QDialog.Accepted:
            if self.slots_mode == "manuel":
                for cle, etat in dlg.etats_finaux().items():
                    if cle in self.etats:
                        self.etats[cle] = {
                            "start": int(etat["start"]),
                            "occupied": set(etat["occupied"])}
                try:
                    sauver_etats(self.etats)
                except OSError as exc:
                    QMessageBox.warning(
                        self, "Emplacements non enregistrés",
                        "La sélection sera utilisée pour cette génération, "
                        f"mais n'a pas pu être mémorisée : {exc}")
                self._maj_slots()
            self.generer_pdf()

    def _appliquer_corrections(self, corrections):
        colonnes_excel = {
            "cote": "cote",
            "direction": "direction",
            "type_doc": "typedocumentaire",
            "service": "service",
        }
        lignes_par_num = {ligne.num: ligne for ligne in self.lignes}
        changements = {}
        for numero, valeurs in corrections.items():
            if numero < 1 or numero > len(self.brutes):
                continue  # ligne manuelle : absente du classeur Excel
            ligne = lignes_par_num.get(numero)
            if ligne is None:
                QMessageBox.critical(
                    self, "Correction impossible",
                    f"La ligne Excel {numero} n'est plus chargée. "
                    "Rechargez le classeur.")
                return False
            for attribut, valeur in valeurs.items():
                champ = colonnes_excel[attribut]
                if self.cols.get(champ) is None:
                    continue
                valeur = str(valeur).strip()
                if attribut == "cote":
                    valeur = formater_cote(
                        valeur, self.cote_digits_effectif())
                actuelle = str(getattr(ligne, attribut) or "").strip()
                if valeur != actuelle:
                    changements.setdefault(numero, {})[attribut] = valeur

        for numero, valeurs in changements.items():
            ligne = lignes_par_num[numero]
            if not self._appliquer_changements_session(ligne, valeurs):
                return False
        return True

    def generer_pdf(self):
        if self._gen_thread is not None and self._gen_thread.isRunning():
            return

        if self._nums_excel:
            while True:
                non_rendus_excel = [
                    nr for nr in self.resultat.non_rendus
                    if nr[0] in self._nums_excel]
                if not non_rendus_excel:
                    break
                correction = CorrectionNonRendusDialog(
                    self, non_rendus_excel, self.lignes, self.cols)
                if correction.exec() != QDialog.Accepted:
                    self.status_label.setText(
                        "Génération annulée ; aucune correction "
                        "supplémentaire n'a été appliquée.")
                    return
                if not self._appliquer_corrections(
                        correction.corrections()):
                    return
                self.recalculer()
                if correction.continuer_sans_restants:
                    break

        non_rendus_manuels = [
            nr for nr in self.resultat.non_rendus
            if nr[0] in self._nums_manuelles]
        if non_rendus_manuels:
            reponse = QMessageBox.question(
                self, "Lignes manuelles non imprimées",
                f"{len(non_rendus_manuels)} ligne(s) saisie(s) "
                "manuellement ne satisfont pas les critères et ne seront "
                "pas imprimées.\n\nContinuer la génération ?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes)
            if reponse != QMessageBox.Yes:
                self.status_label.setText("Génération annulée.")
                return

        self._construire_plans_apercu()

        nom_feuille = (re.sub(r'[\\/:*?"<>|]+', "_", self.feuille).strip()
                       or "Feuille")

        taches = []
        for cle, data in self._preview_data.items():
            taches.append({
                "cle": cle,
                "suffixe": data["suffixe"],
                "config": data["config"],
                "etiquettes": data["etiquettes"],
                "start": data["start"],
                "occupied": set(data.get("occupied") or ()),
                "new_start": data["new_start"],
                "new_occupied": set(data.get("new_occupied") or ()),
                "nom_fichier": f"{nom_feuille}-{data['suffixe']}.pdf",
            })
        if not taches:
            QMessageBox.information(
                self, "Aucune étiquette",
                "Aucune ligne ne satisfait les critères d'impression. "
                "Aucun PDF n'a été créé.")
            self.status_label.setText(
                "Aucun PDF créé : aucune étiquette ne satisfait les critères.")
            return

        dossier = QFileDialog.getExistingDirectory(
            self, "Choisir le dossier des PDF",
            os.path.abspath(DOSSIER_SORTIE), QFileDialog.ShowDirsOnly)
        if not dossier:
            return
        for tache in taches:
            tache["chemin"] = os.path.join(dossier, tache.pop("nom_fichier"))

        total = sum(nb_pages_pdf(t["config"], len(t["etiquettes"]),
                                 t["start"], t.get("occupied"))
                    for t in taches)

        self._gen_fini = False
        self._gen_annulation = False
        prog = QProgressDialog("Génération des PDF…", "Annuler", 0, total,
                               self)
        prog.setWindowTitle("Export PDF")
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(0)
        prog.setAutoClose(False)
        prog.setAutoReset(False)
        prog.setValue(0)
        self._prog = prog

        etats_depart = {
            cle: {"start": self.etats[cle]["start"],
                  "occupied": set(self.etats[cle].get("occupied") or ())}
            for cle, _nom, _cfg in DISPOSITIONS}
        thread = GenererPdfThread(taches, self._options(), etats_depart, self)
        self._gen_thread = thread

        def on_progression(n, label):
            if self._gen_annulation:
                return
            prog.setLabelText(label)
            prog.setValue(n)

        thread.progression.connect(on_progression)
        thread.termine.connect(
            lambda chemins, etats: self._generation_terminee(
                chemins, etats, annulee=False))
        thread.annule.connect(
            lambda chemins, etats: self._generation_terminee(
                chemins, etats, annulee=True))
        thread.echec.connect(self._generation_echec)
        prog.canceled.connect(self._annuler_generation)
        thread.finished.connect(thread.deleteLater)
        self.status_label.setText("Génération des PDF en cours…")
        thread.start()

    def _annuler_generation(self):
        if self._gen_fini:
            return
        self._gen_annulation = True
        thread = self._gen_thread
        if thread is not None and thread.isRunning():
            thread.requestInterruption()
            if self._prog is not None:
                self._prog.setLabelText("Arrêt en cours…")
                self._prog.show()

    def _generation_terminee(self, chemins, etats, annulee=False):
        self._gen_fini = True
        if self._prog is not None:
            self._prog.close()
        for cle, etat in etats.items():
            if cle in self.etats:
                self.etats[cle] = {
                    "start": int(etat["start"]),
                    "occupied": set(etat.get("occupied") or ())}
        erreur_etats = None
        if chemins:
            try:
                sauver_etats(self.etats)
            except OSError as exc:
                erreur_etats = str(exc)
        self._maj_slots()
        self._gen_thread = None

        if annulee:
            self.status_label.setText(
                f"Génération annulée : {len(chemins)} PDF conservé(s).")
            if erreur_etats:
                QMessageBox.warning(
                    self, "Position non mémorisée",
                    "Les PDF ont été conservés, mais la position d'impression n'a "
                    f"pas pu être mémorisée : {erreur_etats}")
            return

        details = "\n".join(os.path.basename(p) for p in chemins)
        suites = []
        for cle, nom, config in DISPOSITIONS:
            if cle in self._preview_data:
                cap = capacite(config)
                start = self.etats[cle]["start"]
                occ = len(self.etats[cle].get("occupied") or ())
                suites.append(
                    f"{nom} : {occ}/{cap} emplacement(s) occupé(s) "
                    f"sur la page ouverte (page {start // cap + 1})")
        dossier = os.path.dirname(chemins[0]) if chemins else ""
        message = (
            f"{details}\n\nDossier : {dossier}\n\n" + "\n".join(suites) +
            "\n\nImprimez les pages ; les emplacements déjà imprimés restent "
            "vides dans le PDF.")
        if erreur_etats:
            message += (
                "\n\nLa position d'impression n'a pas pu être mémorisée : "
                f"{erreur_etats}")
            QMessageBox.warning(self, "PDF générés", message)
        else:
            QMessageBox.information(self, "PDF générés", message)
        self.status_label.setText(
            "PDF générés : " + ", ".join(os.path.basename(p) for p in chemins))

    def _generation_echec(self, message, chemins, etats):
        self._gen_fini = True
        if self._prog is not None:
            self._prog.close()
        for cle, etat in etats.items():
            if cle in self.etats:
                self.etats[cle] = {
                    "start": int(etat["start"]),
                    "occupied": set(etat.get("occupied") or ())}
        if chemins:
            try:
                sauver_etats(self.etats)
            except OSError as exc:
                message += (
                    "\n\nLa position d'impression n'a pas pu être "
                    f"mémorisée : {exc}")
        self._maj_slots()
        self._gen_thread = None
        QMessageBox.critical(self, "Échec de la génération", message)
        self.status_label.setText("Échec de la génération des PDF.")

    def closeEvent(self, event):
        if (self._selection_massive_active
                or (self._selection_worker is not None
                    and self._selection_worker.isRunning())):
            event.ignore()
            self.status_label.setText(
                "Mise à jour de la sélection en cours, patientez.")
            return
        thread = self._gen_thread
        if thread is not None and thread.isRunning():
            event.ignore()
            self.status_label.setText(
                "Génération en cours : patientez ou annulez l'export.")
            return
        super().closeEvent(event)

    # ---------- thème / glisser-déposer ----------
    def _toggle_theme(self):
        self.sombre = not self.sombre
        apply_app_palette(DARK if self.sombre else LIGHT)
        self.theme_btn.setText("Clair" if self.sombre else "Sombre")

    def dragEnterEvent(self, event):
        if self._selection_massive_active:
            event.ignore()
            return
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.toLocalFile().lower().endswith((".xlsx", ".xlsm")):
                    event.acceptProposedAction()
                    return

    def dropEvent(self, event):
        if self._selection_massive_active:
            event.ignore()
            return
        for url in event.mimeData().urls():
            path = url.toLocalFile()
            if path.lower().endswith((".xlsx", ".xlsm")):
                self.charger_classeur(path)
                event.acceptProposedAction()
                return


def main():
    app = QApplication(sys.argv)
    app.setApplicationName("SmartLabel")
    apply_app_palette(LIGHT)
    try:
        window = MainWindow()
    except (OSError, ValueError) as exc:
        QMessageBox.critical(None, "Paramètres de SmartLabel", str(exc))
        return
    window.showMaximized()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
