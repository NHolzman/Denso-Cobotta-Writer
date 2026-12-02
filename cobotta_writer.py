"""
Programme d'écriture sur papier avec le bras collaboratif DENSO COBOTTA
à partir d'un document Word (.docx).

NOTE POUR LES ÉTUDIANTS :
  Vous n'avez PAS à modifier l'ensemble du programme.
  Cherchez les sections marquées « ZONE À MODIFIER PAR L'ÉTUDIANT »
  (principalement la classe WriterConfig ci-dessous) pour ajuster les
  paramètres d'écriture, la police, la vitesse et la zone sur la feuille.
"""

import os
import sys
import json
import math
import time
import socket
import argparse
import unicodedata
from docx import Document

import bcapclient
import orinexception


def get_local_ip(target_ip="192.168.4.11"):
    """Détecte l'adresse IP locale du PC sur le sous-réseau du Cobotta."""
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect((target_ip, 5007))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "192.168.4.64"


def print_token_help(client_ip="192.168.4.64"):
    """Affiche la procédure pour transférer le jeton d'exécution sur Ethernet."""
    print("\n" + "!" * 72)
    print("  ERREUR 0x83501028 : Le jeton d'exécution n'est pas sur Ethernet !")
    print("  Le contrôleur Cobotta refuse le mouvement car la Teach Pendant détient le jeton.")
    print("\n  PROCÉDURE SUR LA TEACH PENDANT / TABLETTE DU COBOTTA :")
    print("    1. Si un mot de passe vous est demandé, entrez :")
    print("         • Code Programmeur : 5596045")
    print("         • Code Mainteneur  : 5596060")
    print("         • Code Opérateur   : 5593551")
    print("    2. Allez dans : [F6 Setting] -> [F5 Communication and Token] -> [F1 Executable Token]")
    print("    3. Changez la source du jeton (Executable Token) vers 'Ethernet' (ou 'Any')")
    print(f"    4. Entrez l'adresse IP de votre PC : {client_ip}")
    print("    5. Dans [F2 Network and Permission], réglez les permissions sur 'Read/Write'")
    print("!" * 72 + "\n")

try:
    import HersheyFonts
    HAS_HERSHEY = True
except ImportError:
    HAS_HERSHEY = False

_hershey_font_cache = {}

def _get_hershey_font(font_name='futural'):
    """Retourne une police Hershey mise en cache."""
    if font_name not in _hershey_font_cache:
        hf = HersheyFonts.HersheyFonts()
        hf.load_default_font(font_name)
        _hershey_font_cache[font_name] = hf
    return _hershey_font_cache[font_name]

try:
    import matplotlib.pyplot as plt
    import matplotlib.patches as patches
    HAS_MATPLOTLIB = True
except ImportError:
    HAS_MATPLOTLIB = False


# =============================================================================
# 1. CONFIGURATION DU ROBOT ET DE LA FEUILLE DE PAPIER
#    >>> ZONE À MODIFIER PAR L'ÉTUDIANT <<<
# =============================================================================

class WriterConfig:
    def __init__(self):
        # =====================================================================
        # >>> ZONE À MODIFIER PAR L'ÉTUDIANT : PARAMÈTRES D'EXPÉRIMENTATION <<<
        # Modifiez ces valeurs pour adapter l'écriture à votre montage et
        # réaliser les tests demandés dans le guide de laboratoire.
        # (Ces réglages sont aussi modifiables temporairement via le menu [6].)
        # =====================================================================

        # 1) Réseau : adresse IP affichée sur la tablette du Cobotta
        self.ROBOT_IP = "192.168.4.11"
        self.ROBOT_PORT = 5007
        self.TIMEOUT = 3000
        self.PROVIDER = "CaoProv.DENSO.VRC"

        # 2) Zone d'écriture sur la feuille (en mm, dans le repère de base Cobotta)
        #    Repère Cobotta : +X vers l'avant | +Y vers la gauche | +Z vers le haut
        #    Conseil : vérifiez toujours le rendu avec l'option [1] (Prévisualisation)
        #    après avoir déplacé la zone d'écriture.
        self.START_X = 265.0          # Position X du coin haut-gauche du texte (recommandé : 200 à 265 mm)
        self.START_Y = 130.0          # Position Y du coin haut-gauche du texte (recommandé : 80 à 140 mm)
        self.MAX_WIDTH_MM = 285.0     # Largeur maximale d'une ligne avant retour automatique (mm)
        self.CALIB_HEIGHT_MM = 155.0  # Hauteur maximale de la zone d'écriture sur la feuille (mm)
        self.MAX_LINES = None         # Mettre un entier (ex: 3) pour tester vite, ou None pour tout écrire

        # Orientation de l'écriture sur la feuille :
        #   "along_y" : gauche -> droite selon -Y, saut de ligne vers le robot (-X) [recommandé]
        #   "along_x" : gauche -> droite selon +X, saut de ligne vers la droite (-Y)
        self.LAYOUT_MODE = "along_y"
        self.CUSTOM_CORNERS = None    # Laisser None (ou définir 4 coins [(x,y), ...] personnalisés)

        # 3) Style de l'écriture (police et taille)
        #    Polices Hershey disponibles : "futural" (sans-serif), "rowmans" (serif), "cursive"
        #    Si le texte dépasse la zone, le programme réduira automatiquement la taille.
        self.FONT_NAME = "futural"
        self.CHAR_HEIGHT_MM = 14.0    # Hauteur visée des majuscules en mm (ex: 8.0 à 18.0 mm)
        self.LINE_SPACING_MM = 18.5   # Espacement entre deux lignes en mm (~1.3x CHAR_HEIGHT_MM)

        # 4) Vitesse du robot (en % de la vitesse maximale)
        #    Recommandé pour l'écriture réelle : 25 à 50 % (bon compromis vitesse / netteté).
        #    Augmenter vers 70-100 % permet d'observer l'effet des vibrations sur le tracé.
        self.SPEED_PERCENT = 100

        # 5) Hauteurs Z par défaut (en mm)
        #    IMPORTANT : Utilisez l'option [9] (Direct Teaching) pour calibrer automatiquement
        #    la vraie hauteur de votre stylo. Les valeurs calibrées dans 'cobotta_calib.json'
        #    écrasent automatiquement ces valeurs par défaut au démarrage.
        self.PEN_DOWN_Z = 227.0       # Contact stylo/papier (ajustable de ±0.5 mm pour la pression)
        self.PEN_UP_Z = 240.0         # Dégagement entre deux traits (~10 mm au-dessus du papier)
        self.SAFE_TRAVEL_Z = 250.0    # Hauteur sécuritaire d'approche au début et à la fin
        self.DRY_RUN_OFFSET = 30.0    # Surélévation en mode test à blanc [3] (+30 mm dans l'air)

        # =====================================================================
        # --- FIN DE LA ZONE ÉTUDIANT (NE PAS MODIFIER CI-DESSOUS) ---
        # =====================================================================

        # Orientation de l'outil (stylo vertical pointant vers le bas : Rx, Ry, Rz, Fig)
        self.TOOL_RX = 180.0
        self.TOOL_RY = 0.0
        self.TOOL_RZ = 180.0
        self.TOOL_FIG = 261

        # Codes d'accès de la Teach Pendant (affichés en cas d'erreur de jeton)
        self.CODE_PROGRAMMER = "5596045"
        self.CODE_OPERATOR = "5593551"
        self.CODE_MAINTAINER = "5596060"

        # Limites cinématiques de sécurité du Denso Cobotta CVR038A1 (portée physique ~342 mm)
        self.MAX_REACH_RADIUS_MM = 298.0
        self.MIN_X_SAFE_MM = 110.0
        self.CLAMP_TO_LIMITS = True

        self.CALIB_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cobotta_calib.json")
        self.Z_CALIBRATED = False
        self.load_calibration()

    def load_calibration(self):
        """Charge les hauteurs Z calibrées depuis cobotta_calib.json si disponible."""
        if os.path.exists(self.CALIB_FILE):
            try:
                with open(self.CALIB_FILE, "r", encoding="utf-8") as f:
                    data = json.load(f)
                if "PEN_DOWN_Z" in data:
                    self.PEN_DOWN_Z = float(data["PEN_DOWN_Z"])
                    self.PEN_UP_Z = float(data.get("PEN_UP_Z", self.PEN_DOWN_Z + 10.0))
                    self.SAFE_TRAVEL_Z = float(data.get("SAFE_TRAVEL_Z", self.PEN_UP_Z + 20.0))
                    if "DRY_RUN_OFFSET" in data:
                        self.DRY_RUN_OFFSET = float(data["DRY_RUN_OFFSET"])
                    self.Z_CALIBRATED = True
            except Exception as e:
                print(f"[-] Impossible de lire {self.CALIB_FILE} : {e}")

    def save_calibration(self):
        """Sauvegarde les hauteurs Z calibrées dans cobotta_calib.json."""
        data = {
            "PEN_DOWN_Z": round(self.PEN_DOWN_Z, 2),
            "PEN_UP_Z": round(self.PEN_UP_Z, 2),
            "SAFE_TRAVEL_Z": round(self.SAFE_TRAVEL_Z, 2),
            "DRY_RUN_OFFSET": round(self.DRY_RUN_OFFSET, 2),
        }
        try:
            with open(self.CALIB_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, indent=2)
            self.Z_CALIBRATED = True
            print(f"[+] Calibrage Z sauvegardé dans : {self.CALIB_FILE}")
        except Exception as e:
            print(f"[-] Impossible de sauvegarder le calibrage : {e}")


# =============================================================================
# 2. POLICE VECTORIELLE DE SECOURS (Moteur interne — ne pas modifier)
# =============================================================================

FALLBACK_STROKE_FONT = {
    'A': [[(0, 0), (0.5, 1), (1, 0)], [(0.2, 0.4), (0.8, 0.4)]],
    'B': [[(0, 0), (0, 1), (0.7, 0.9), (0.7, 0.55), (0, 0.5)], [(0, 0.5), (0.8, 0.45), (0.8, 0.1), (0, 0)]],
    'C': [[(1, 0.8), (0.6, 1), (0.3, 1), (0, 0.7), (0, 0.3), (0.3, 0), (0.7, 0), (1, 0.2)]],
    'D': [[(0, 0), (0, 1), (0.6, 1), (1, 0.6), (1, 0.4), (0.6, 0), (0, 0)]],
    'E': [[(1, 1), (0, 1), (0, 0), (1, 0)], [(0, 0.5), (0.7, 0.5)]],
    'F': [[(0, 0), (0, 1), (1, 1)], [(0, 0.5), (0.7, 0.5)]],
    'G': [[(1, 0.8), (0.6, 1), (0.3, 1), (0, 0.7), (0, 0.3), (0.3, 0), (0.7, 0), (1, 0.2), (1, 0.5), (0.5, 0.5)]],
    'H': [[(0, 0), (0, 1)], [(1, 0), (1, 1)], [(0, 0.5), (1, 0.5)]],
    'I': [[(0.2, 1), (0.8, 1)], [(0.5, 1), (0.5, 0)], [(0.2, 0), (0.8, 0)]],
    'J': [[(0.8, 1), (0.8, 0.2), (0.6, 0), (0.2, 0), (0, 0.3)]],
    'K': [[(0, 0), (0, 1)], [(1, 1), (0, 0.5), (1, 0)]],
    'L': [[(0, 1), (0, 0), (0.8, 0)]],
    'M': [[(0, 0), (0, 1), (0.5, 0.4), (1, 1), (1, 0)]],
    'N': [[(0, 0), (0, 1), (1, 0), (1, 1)]],
    'O': [[(0.5, 1), (0.1, 0.8), (0, 0.5), (0.1, 0.2), (0.5, 0), (0.9, 0.2), (1, 0.5), (0.9, 0.8), (0.5, 1)]],
    'P': [[(0, 0), (0, 1), (0.7, 1), (1, 0.8), (0.7, 0.5), (0, 0.5)]],
    'Q': [[(0.5, 1), (0.1, 0.8), (0, 0.5), (0.1, 0.2), (0.5, 0), (0.9, 0.2), (1, 0.5), (0.9, 0.8), (0.5, 1)], [(0.6, 0.3), (1, -0.1)]],
    'R': [[(0, 0), (0, 1), (0.7, 1), (1, 0.8), (0.7, 0.5), (0, 0.5)], [(0.5, 0.5), (1, 0)]],
    'S': [[(1, 0.8), (0.7, 1), (0.3, 1), (0, 0.8), (0.2, 0.6), (0.8, 0.4), (1, 0.2), (0.7, 0), (0.3, 0), (0, 0.2)]],
    'T': [[(0, 1), (1, 1)], [(0.5, 1), (0.5, 0)]],
    'U': [[(0, 1), (0, 0.2), (0.3, 0), (0.7, 0), (1, 0.2), (1, 1)]],
    'V': [[(0, 1), (0.5, 0), (1, 1)]],
    'W': [[(0, 1), (0.25, 0), (0.5, 0.6), (0.75, 0), (1, 1)]],
    'X': [[(0, 0), (1, 1)], [(0, 1), (1, 0)]],
    'Y': [[(0, 1), (0.5, 0.5), (1, 1)], [(0.5, 0.5), (0.5, 0)]],
    'Z': [[(0, 1), (1, 1), (0, 0), (1, 0)]],
    '0': [[(0.5, 1), (0.1, 0.8), (0, 0.5), (0.1, 0.2), (0.5, 0), (0.9, 0.2), (1, 0.5), (0.9, 0.8), (0.5, 1)], [(0.2, 0.2), (0.8, 0.8)]],
    '1': [[(0.2, 0.7), (0.5, 1), (0.5, 0)], [(0.2, 0), (0.8, 0)]],
    '2': [[(0, 0.8), (0.2, 1), (0.7, 1), (1, 0.7), (0, 0), (1, 0)]],
    '3': [[(0, 0.9), (0.8, 0.9), (0.4, 0.55), (0.8, 0.55), (0.8, 0.1), (0.1, 0.1)]],
    '4': [[(0.8, 0), (0.8, 1), (0.1, 0.35), (1, 0.35)]],
    '5': [[(0.9, 1), (0.1, 1), (0.1, 0.55), (0.7, 0.55), (0.9, 0.3), (0.7, 0), (0.1, 0)]],
    '6': [[(0.8, 0.9), (0.2, 0.7), (0.1, 0.3), (0.4, 0), (0.8, 0.1), (0.9, 0.4), (0.1, 0.4)]],
    '7': [[(0, 1), (1, 1), (0.4, 0)]],
    '8': [[(0.5, 0.5), (0.2, 0.7), (0.5, 1), (0.8, 0.7), (0.5, 0.5), (0.1, 0.2), (0.5, 0), (0.9, 0.2), (0.5, 0.5)]],
    '9': [[(0.9, 0.6), (0.1, 0.6), (0.2, 0.9), (0.6, 1), (0.9, 0.7), (0.8, 0.3), (0.2, 0.1)]],
    '.': [[(0.45, 0.0), (0.55, 0.0), (0.55, 0.1), (0.45, 0.1), (0.45, 0.0)]],
    ',': [[(0.5, 0.1), (0.5, 0.0), (0.3, -0.2)]],
    ':': [[(0.5, 0.2), (0.5, 0.25)], [(0.5, 0.7), (0.5, 0.75)]],
    ';': [[(0.5, 0.7), (0.5, 0.75)], [(0.5, 0.1), (0.5, 0.0), (0.3, -0.2)]],
    '-': [[(0.2, 0.5), (0.8, 0.5)]],
    '!': [[(0.5, 1), (0.5, 0.3)], [(0.5, 0.05), (0.5, 0.0)]],
    '?': [[(0.2, 0.8), (0.5, 1), (0.8, 0.8), (0.5, 0.5), (0.5, 0.3)], [(0.5, 0.05), (0.5, 0.0)]],
    '\'': [[(0.5, 1.0), (0.4, 0.7)]],
    '"': [[(0.35, 1.0), (0.3, 0.7)], [(0.65, 1.0), (0.6, 0.7)]],
    '(': [[(0.7, 1), (0.3, 0.5), (0.7, 0)]],
    ')': [[(0.3, 1), (0.7, 0.5), (0.3, 0)]],
    '/': [[(0.1, 0), (0.9, 1)]],
    ' ': []
}


# =============================================================================
# 3. EXTRACTION ET TRAITEMENT DU TEXTE DU DOCUMENT WORD
# =============================================================================

def clean_french_text(text):
    """
    Nettoie et normalise le texte français :
    - Remplace les apostrophes courbes, guillemets et tirets typographiques.
    - Décompose les ligatures (ex: 'œ' -> 'oe').
    - Supprime les accents diacritiques pour garantir un rendu parfait en traits ASCII.
    """
    replacements = {
        '’': "'", '‘': "'", '“': '"', '”': '"', '«': '"', '»': '"',
        '–': '-', '—': '-', 'œ': 'oe', 'Œ': 'OE', 'æ': 'ae', 'Æ': 'AE'
    }
    for orig, rep in replacements.items():
        text = text.replace(orig, rep)

    # Décomposition Unicode (NFD) pour séparer les lettres de leurs accents
    norm = ''.join(
        c for c in unicodedata.normalize('NFKD', text)
        if not unicodedata.combining(c)
    )
    return norm


def extract_docx_lines(file_path, max_lines=None):
    """
    Lit un document Word (.docx) et retourne une liste de lignes textuelles nettoyées.
    """
    if not os.path.exists(file_path):
        raise FileNotFoundError(f"Le fichier spécifié est introuvable : {file_path}")

    doc = Document(file_path)
    extracted_lines = []

    for paragraph in doc.paragraphs:
        cleaned = clean_french_text(paragraph.text).strip()
        if cleaned:
            extracted_lines.append(cleaned)
            if max_lines and len(extracted_lines) >= max_lines:
                break

    return extracted_lines


# =============================================================================
# 4. GÉNÉRATION DES TRAJECTOIRES VECTORIELLES D'ÉCRITURE
# =============================================================================

def get_line_strokes_hershey(text, font_name='futural', scale=1.0):
    """
    Génère les traits 2D (u, v) pour une ligne de texte avec HersheyFonts.
    """
    hf = _get_hershey_font(font_name)
    strokes_raw = list(hf.strokes_for_text(text))

    strokes_2d = []
    for stroke in strokes_raw:
        s2d = []
        for hx, hy in stroke:
            u = hx * scale
            # Inversion de hy pour orienter l'axe vertical vers le bas de la page
            v = (hy - (-12)) * scale
            s2d.append((u, v))
        strokes_2d.append(s2d)

    if strokes_raw:
        line_width = max(p[0] for s in strokes_raw for p in s) * scale
    else:
        line_width = 0.0

    return strokes_2d, line_width


def get_line_strokes_fallback(text, scale=1.0, char_spacing=1.3):
    """
    Générateur de secours utilisant FALLBACK_STROKE_FONT si HersheyFonts n'est pas installé.
    """
    strokes_2d = []
    cur_u = 0.0
    text_upper = text.upper()

    for ch in text_upper:
        if ch == ' ':
            cur_u += 0.8 * 21.0 * scale
            continue

        char_strokes = FALLBACK_STROKE_FONT.get(ch, FALLBACK_STROKE_FONT['I'])
        for stroke in char_strokes:
            s2d = []
            for rx, ry in stroke:
                u = cur_u + (rx * 14.0 * scale)
                v = (1.0 - ry) * 21.0 * scale
                s2d.append((u, v))
            strokes_2d.append(s2d)

        cur_u += char_spacing * 14.0 * scale

    return strokes_2d, cur_u


def wrap_text_line(line, config, scale):
    """
    Enveloppe une ligne de texte pour qu'elle respecte la largeur maximale autorisée.
    """
    words = line.split(' ')
    wrapped = []
    cur_words = []

    for w in words:
        test_str = " ".join(cur_words + [w])
        if HAS_HERSHEY:
            _, w_mm = get_line_strokes_hershey(test_str, config.FONT_NAME, scale)
        else:
            _, w_mm = get_line_strokes_fallback(test_str, scale)

        if w_mm > config.MAX_WIDTH_MM and cur_words:
            wrapped.append(" ".join(cur_words))
            cur_words = [w]
        else:
            cur_words.append(w)

    if cur_words:
        wrapped.append(" ".join(cur_words))

    return wrapped


def plan_writing_trajectory(lines, config, dry_run=False):
    """
    Transforme les lignes de texte en une séquence ordonnée de commandes de mouvement 3D.
    Garantit la stricte séquence Pen UP / Pen DOWN pour éviter tout tracé parasite.
    
    Retourne :
      - command_list : liste de dictionnaires décrivant chaque mouvement robot.
      - stroke_paths_3d : liste des traits dessinés sur le papier (pour la prévisualisation).
      - stats : statistiques (nombre de traits, longueur de traçage, portée max).
    """
    # Échelle de la police : en police Hershey, la hauteur d'une majuscule est de 21 unités
    effective_char_h = config.CHAR_HEIGHT_MM
    effective_line_spacing = config.LINE_SPACING_MM
    scale = effective_char_h / 21.0

    # --- Auto-fit : trouver la plus grande taille de police qui tient dans la portée réelle du Cobotta ---
    max_w = config.MAX_WIDTH_MM
    max_h = getattr(config, 'CALIB_HEIGHT_MM', 90.0)
    reach_limit = getattr(config, 'MAX_REACH_RADIUS_MM', 298.0)
    min_x_safe = getattr(config, 'MIN_X_SAFE_MM', 110.0)
    spacing_ratio = effective_line_spacing / effective_char_h if effective_char_h > 0 else 1.32

    def _fits_workspace(wrapped_lines, h_mm, spacing_mm, test_scale):
        tv = max(0, len(wrapped_lines) - 1) * spacing_mm + h_mm
        if tv > max_h:
            return False
        if config.LAYOUT_MODE != "along_x" and (config.START_X - tv) < min_x_safe:
            return False
        for i, fl in enumerate(wrapped_lines):
            if HAS_HERSHEY:
                _, w_mm = get_line_strokes_hershey(fl, config.FONT_NAME, test_scale)
            else:
                _, w_mm = get_line_strokes_fallback(fl, test_scale)
            if w_mm > max_w + 0.5:
                return False
            v_top = i * spacing_mm
            v_bot = v_top + h_mm
            if config.LAYOUT_MODE == "along_x":
                pts = [
                    (config.START_X, config.START_Y - v_top),
                    (config.START_X + w_mm, config.START_Y - v_top),
                    (config.START_X, config.START_Y - v_bot),
                    (config.START_X + w_mm, config.START_Y - v_bot),
                ]
            else:
                pts = [
                    (config.START_X - v_top, config.START_Y),
                    (config.START_X - v_top, config.START_Y - w_mm),
                    (config.START_X - v_bot, config.START_Y),
                    (config.START_X - v_bot, config.START_Y - w_mm),
                ]
            for px, py in pts:
                if math.hypot(px, py) > reach_limit:
                    return False
        return True

    test_formatted = []
    for raw_line in lines:
        test_formatted.extend(wrap_text_line(raw_line, config, scale))

    if not _fits_workspace(test_formatted, effective_char_h, effective_line_spacing, scale):
        best_h = effective_char_h
        best_spacing = effective_line_spacing
        for h_tenth in range(int(effective_char_h * 10), 14, -2):
            h = h_tenth / 10.0
            test_scale = h / 21.0
            spacing = h * spacing_ratio

            test_wrapped = []
            for raw_line in lines:
                test_wrapped.extend(wrap_text_line(raw_line, config, test_scale))

            if _fits_workspace(test_wrapped, h, spacing, test_scale):
                best_h = h
                best_spacing = spacing
                break

        if best_h < effective_char_h:
            print(f"[*] Auto-ajustement : taille {effective_char_h:.1f} -> {best_h:.1f} mm pour faire tenir {len(lines)} lignes dans la zone ({max_w:.0f}x{max_h:.0f} mm).")
            effective_char_h = best_h
            effective_line_spacing = best_spacing
            scale = best_h / 21.0

    effective_down_z = config.PEN_DOWN_Z + (config.DRY_RUN_OFFSET if dry_run else 0.0)
    effective_up_z = config.PEN_UP_Z + (config.DRY_RUN_OFFSET if dry_run else 0.0)
    effective_safe_z = max(config.SAFE_TRAVEL_Z + (config.DRY_RUN_OFFSET if dry_run else 0.0), effective_up_z + 15.0)

    formatted_lines = []
    for raw_line in lines:
        sub_lines = wrap_text_line(raw_line, config, scale)
        formatted_lines.extend(sub_lines)

    commands = []
    stroke_paths_3d = []
    air_paths_3d = []

    total_draw_length = 0.0
    total_air_length = 0.0
    max_radius = 0.0

    current_v_offset = 0.0
    last_robot_pos = None

    for line_text in formatted_lines:
        if HAS_HERSHEY:
            strokes_uv, _ = get_line_strokes_hershey(line_text, config.FONT_NAME, scale)
        else:
            strokes_uv, _ = get_line_strokes_fallback(line_text, scale)

        for stroke in strokes_uv:
            if not stroke:
                continue

            # Conversion des coordonnées papier (u, v) en coordonnées robot (X, Y)
            pts_xy = []
            clamp_radius = getattr(config, 'MAX_REACH_RADIUS_MM', 295.0)
            do_clamp = getattr(config, 'CLAMP_TO_LIMITS', True)
            for u, v in stroke:
                total_v = current_v_offset + v
                if config.LAYOUT_MODE == "along_x":
                    # Écriture le long de X, nouvelles lignes descendantes vers -Y
                    rx = config.START_X + u
                    ry = config.START_Y - total_v
                else:
                    # Écriture gauche->droite selon -Y (+Y -> -Y), lignes haut->bas selon -X (+X -> -X)
                    rx = config.START_X - total_v
                    ry = config.START_Y - u

                # Clampage dur : ramener le point sur le cercle de portée max
                if do_clamp:
                    r = math.hypot(rx, ry)
                    if r > clamp_radius and r > 0:
                        scale_r = clamp_radius / r
                        rx *= scale_r
                        ry *= scale_r

                pts_xy.append((rx, ry))
                radius = math.hypot(rx, ry)
                if radius > max_radius:
                    max_radius = radius

            p_start = pts_xy[0]
            p_end = pts_xy[-1]

            # Séquence de traçage : approche en l'air -> pose verticale -> tracé -> levée verticale
            if last_robot_pos is None:
                cmd_safe_approach = {
                    'type': 'SAFE_APPROACH',
                    'motion': 'P',
                    'blend': '@E',
                    'pose': [p_start[0], p_start[1], effective_safe_z, config.TOOL_RX, config.TOOL_RY, config.TOOL_RZ, config.TOOL_FIG],
                    'desc': 'Approche sécuritaire haute'
                }
                commands.append(cmd_safe_approach)

            cmd_air = {
                'type': 'AIR_TRANSIT',
                'motion': 'P',
                'blend': '@E',
                'pose': [p_start[0], p_start[1], effective_up_z, config.TOOL_RX, config.TOOL_RY, config.TOOL_RZ, config.TOOL_FIG],
                'desc': 'Approche en l\'air'
            }
            commands.append(cmd_air)

            if last_robot_pos is not None:
                total_air_length += math.hypot(p_start[0] - last_robot_pos[0], p_start[1] - last_robot_pos[1])
                air_paths_3d.append([(last_robot_pos[0], last_robot_pos[1]), (p_start[0], p_start[1])])

            cmd_plunge = {
                'type': 'PEN_DOWN',
                'motion': 'L',
                'blend': '@E',
                'pose': [p_start[0], p_start[1], effective_down_z, config.TOOL_RX, config.TOOL_RY, config.TOOL_RZ, config.TOOL_FIG],
                'desc': 'Pose du stylo'
            }
            commands.append(cmd_plunge)

            stroke_points_for_preview = [(p_start[0], p_start[1])]
            prev_pt = p_start

            for pt in pts_xy[1:]:
                total_draw_length += math.hypot(pt[0] - prev_pt[0], pt[1] - prev_pt[1])
                prev_pt = pt
                stroke_points_for_preview.append((pt[0], pt[1]))

                # >>> ZONE BONUS ÉTUDIANT : Lissage de trajectoire (blend) <<<
                # '@E' = arrêt exact à chaque sommet (lettres très nettes, plus lent)
                # '@P' = passage lissé sans arrêt (plus rapide/fluide, coins légèrement arrondis)
                cmd_draw = {
                    'type': 'DRAW',
                    'motion': 'L',
                    'blend': '@E',
                    'pose': [pt[0], pt[1], effective_down_z, config.TOOL_RX, config.TOOL_RY, config.TOOL_RZ, config.TOOL_FIG],
                    'desc': 'Tracé sur papier'
                }
                commands.append(cmd_draw)

            stroke_paths_3d.append(stroke_points_for_preview)

            cmd_lift = {
                'type': 'PEN_UP',
                'motion': 'L',
                'blend': '@E',
                'pose': [p_end[0], p_end[1], effective_up_z, config.TOOL_RX, config.TOOL_RY, config.TOOL_RZ, config.TOOL_FIG],
                'desc': 'Levée du stylo'
            }
            commands.append(cmd_lift)

            last_robot_pos = p_end

        current_v_offset += effective_line_spacing

    if last_robot_pos is not None:
        cmd_safe_park = {
            'type': 'SAFE_PARK',
            'motion': 'P',
            'blend': '@E',
            'pose': [config.START_X, config.START_Y, effective_safe_z, config.TOOL_RX, config.TOOL_RY, config.TOOL_RZ, config.TOOL_FIG],
            'desc': 'Position de repli sécuritaire'
        }
        commands.append(cmd_safe_park)

    stats = {
        'total_lines': len(formatted_lines),
        'total_strokes': len(stroke_paths_3d),
        'total_commands': len(commands),
        'total_draw_length_mm': total_draw_length,
        'total_air_length_mm': total_air_length,
        'max_reach_radius_mm': max_radius,
        'is_within_limits': (max_radius <= getattr(config, 'MAX_REACH_RADIUS_MM', 295.0)),
        'char_height_mm': effective_char_h,
        'formatted_lines': formatted_lines,
        'air_paths': air_paths_3d
    }

    return commands, stroke_paths_3d, stats


# =============================================================================
# 5. VISUALISATION GRAPHIQUE (MATPLOTLIB)
# =============================================================================

def preview_trajectory(stroke_paths, stats, config, save_path="preview_ecriture.png", show_window=False):
    """
    Génère une prévisualisation graphique détaillée à deux panneaux :
    - Panneau 1 : Rendu haute fidélité du texte écrit sur la feuille.
    - Panneau 2 : Vue de dessus de l'espace de travail du Cobotta (portée et base robot).
    """
    if not HAS_MATPLOTLIB:
        print("[!] Matplotlib n'est pas installé. Prévisualisation graphique ignorée.")
        return

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(15, 7))

    # --- Panneau 1 : Feuille de papier (vue lisible : +Y à gauche, -Y à droite, +X en haut, -X en bas) ---
    if config.LAYOUT_MODE == "along_y":
        for stroke in stroke_paths:
            xs = [p[0] for p in stroke]
            ys = [p[1] for p in stroke]
            ax1.plot(ys, xs, 'b-', lw=1.3)
        for air in stats.get('air_paths', [])[:80]:
            ax1.plot([air[0][1], air[1][1]], [air[0][0], air[1][0]], color='gray', linestyle=':', lw=0.6, alpha=0.5)
        ax1.invert_xaxis()
        ax1.set_xlabel("Axe Y Robot (mm) [Gauche (+Y) -> Droite (-Y)]")
        ax1.set_ylabel("Axe X Robot (mm) [Haut (+X) -> Bas (-X)]")
    else:
        for stroke in stroke_paths:
            xs = [p[0] for p in stroke]
            ys = [p[1] for p in stroke]
            ax1.plot(xs, ys, 'b-', lw=1.3)
        for air in stats.get('air_paths', [])[:80]:
            ax1.plot([air[0][0], air[1][0]], [air[0][1], air[1][1]], color='gray', linestyle=':', lw=0.6, alpha=0.5)
        ax1.set_xlabel("Axe X Robot (mm)")
        ax1.set_ylabel("Axe Y Robot (mm)")

    ax1.set_title(f"Feuille de papier ({stats['total_lines']} lignes, {stats['total_strokes']} traits)", fontsize=12)
    ax1.grid(True, linestyle=':', alpha=0.6)
    ax1.set_aspect('equal')

    # --- Panneau 2 : Espace de travail Denso Cobotta ---
    ax2.plot(0, 0, 'ko', markersize=10, label="Base Cobotta (0, 0)")

    circle_reach = plt.Circle((0, 0), 310, color='red', fill=False, linestyle='--', lw=1.5, label="Portée maximale (R=310 mm)")
    circle_safe = plt.Circle((0, 0), 270, color='green', fill=False, linestyle=':', lw=1.2, label="Zone nominale (R=270 mm)")
    circle_inner = plt.Circle((0, 0), 100, color='gray', fill=False, linestyle=':', lw=1.0, label="Zone centrale (R=100 mm)")

    ax2.add_patch(circle_reach)
    ax2.add_patch(circle_safe)
    ax2.add_patch(circle_inner)

    for stroke in stroke_paths:
        xs = [p[0] for p in stroke]
        ys = [p[1] for p in stroke]
        ax2.plot(xs, ys, 'b-', lw=0.9)

    ax2.set_xlim(-50, 360)
    ax2.set_ylim(-220, 220)
    ax2.set_aspect('equal')
    status_str = "OK (Dans les limites)" if stats['is_within_limits'] else "ATTENTION : Hors de portée !"
    ax2.set_title(f"Espace de travail Cobotta | Rayon max: {stats['max_reach_radius_mm']:.1f} mm ({status_str})", fontsize=11)
    ax2.set_xlabel("X (mm) [Vers l'avant]")
    ax2.set_ylabel("Y (mm) [Vers la gauche]")
    ax2.grid(True, linestyle=':', alpha=0.6)
    ax2.legend(loc="upper left", fontsize=8)

    plt.tight_layout()
    plt.savefig(save_path, dpi=150)
    print(f"[+] Prévisualisation enregistrée avec succès : {os.path.abspath(save_path)}")

    if show_window:
        plt.show()
    plt.close()


# =============================================================================
# 6. CONTRÔLE ET PILOTAGE DU BRAS ROBOTIQUE DENSO COBOTTA
#    (Moteur interne b-CAP — pas besoin de modifier pour le laboratoire)
# =============================================================================

class CobottaWriterController:
    """
    Gère la communication TCP/IP b-CAP et les mouvements sécurisés du Cobotta.
    """
    def __init__(self, config):
        self.config = config
        self.client = None
        self.h_ctrl = None
        self.h_robot = None
        self.is_connected = False
        self.has_arm = False
        self.cur_pos = None
        self.client_ip = get_local_ip(self.config.ROBOT_IP)

    def _apply_speed(self, speed_percent):
        """Applique la vitesse et l'accélération (ExtSpeed + vitesse interne robot)."""
        spd = max(1, min(100, int(speed_percent)))
        ext_ok = False
        try:
            self.client.robot_execute(self.h_robot, "ExtSpeed", [spd, spd, spd])
            ext_ok = True
        except Exception:
            try:
                self.client.robot_execute(self.h_robot, "ExtSpeed", spd)
                ext_ok = True
            except Exception as e:
                print(f"[-] Avertissement réglage vitesse (ExtSpeed): {e}")

        int_ok = False
        try:
            self.client.robot_speed(self.h_robot, -1, float(spd))
            self.client.robot_accelerate(self.h_robot, -1, float(spd), float(spd))
            int_ok = True
        except Exception as e:
            print(f"[-] Avertissement vitesse interne (robot_speed): {e}")

        if ext_ok or int_ok:
            print(f"[+] Vitesse configurée à {spd}% (ExtSpeed={'OK' if ext_ok else 'NON'}, Interne={'OK' if int_ok else 'NON'}).")

    def connect(self, read_only=False):
        """
        Établit la connexion b-CAP avec le contrôleur.
        Si read_only=True, lit uniquement la position sans allumer les moteurs ni prendre le bras.
        """
        print(f"\n[*] Connexion au Cobotta ({self.config.ROBOT_IP}:{self.config.ROBOT_PORT})...")
        self.client = bcapclient.BCAPClient(self.config.ROBOT_IP, self.config.ROBOT_PORT, self.config.TIMEOUT)
        self.client.service_start("")

        # Tentative avec le provider configuré, puis bascule automatique si besoin
        providers_to_try = [self.config.PROVIDER, "CaoProv.DENSO.VRC", "CaoProv.DENSO.RC8"]
        providers_to_try = list(dict.fromkeys(providers_to_try))

        last_err = None
        for prov in providers_to_try:
            try:
                print(f"[*] Connexion au contrôleur via {prov}...")
                self.h_ctrl = self.client.controller_connect("", prov, "localhost", "")
                self.config.PROVIDER = prov
                break
            except Exception as e:
                last_err = e
                continue

        if self.h_ctrl is None:
            raise last_err

        self.h_robot = self.client.controller_getrobot(self.h_ctrl, "Arm", "")

        # Lecture de la position courante et des repères actifs
        try:
            cur_pos = self.client.robot_execute(self.h_robot, "CurPos", None)
            if cur_pos and len(cur_pos) > 6:
                self.cur_pos = list(cur_pos)
                detected_fig = int(cur_pos[6])
                self.config.TOOL_FIG = detected_fig
                print(
                    f"[+] Position actuelle (CurPos) : "
                    f"X={cur_pos[0]:.1f}, Y={cur_pos[1]:.1f}, Z={cur_pos[2]:.1f} mm | "
                    f"Rx={cur_pos[3]:.1f}, Ry={cur_pos[4]:.1f}, Rz={cur_pos[5]:.1f} | Fig={detected_fig}"
                )
        except Exception as e:
            print(f"[-] Impossible de lire CurPos : {e}")

        for var_name in ("@CURRENT_TOOL", "@CURRENT_WORK"):
            try:
                hv = self.client.robot_getvariable(self.h_robot, var_name, "")
                val = self.client.variable_getvalue(hv)
                self.client.variable_release(hv)
                print(f"[+] {var_name} = {val}")
            except Exception:
                pass

        if read_only:
            self.is_connected = True
            self.has_arm = False
            print("[+] Connecté en mode lecture seule (moteurs inchangés).")
            return

        print("[*] Prise de contrôle du bras (TakeArm)...")
        try:
            self.client.robot_execute(self.h_robot, "TakeArm", [0, 1])
            self.has_arm = True
            print("[+] Autorisation bras acquise (TakeArm OK).")
        except orinexception.ORiNException as e:
            if (e.hresult & 0xFFFFFFFF) in [0x83501024, 0x83500042]:
                self.has_arm = True
                print("[*] L'autorisation bras (TakeArm) est déjà active.")
            elif (e.hresult & 0xFFFFFFFF) == 0x83501028:
                print_token_help(self.client_ip)
                raise
            else:
                raise

        # Vérification et effacement d'éventuelle erreur active sur le contrôleur
        def _read_ctrl_error():
            err_code, err_desc = 0, ""
            try:
                hv = self.client.controller_getvariable(self.h_ctrl, "@ERROR_CODE", "")
                err_code = int(self.client.variable_getvalue(hv))
                self.client.variable_release(hv)
            except Exception:
                pass
            try:
                hv = self.client.controller_getvariable(self.h_ctrl, "@ERROR_DESCRIPTION", "")
                err_desc = str(self.client.variable_getvalue(hv))
                self.client.variable_release(hv)
            except Exception:
                pass
            return err_code, err_desc

        err_code, err_desc = _read_ctrl_error()
        if err_code != 0:
            print(f"[!] Erreur active détectée sur le Cobotta : 0x{err_code & 0xFFFFFFFF:08X} ({err_desc})")
            print("[*] Tentative d'effacement automatique (ClearError)...")
            try:
                self.client.controller_execute(self.h_ctrl, "ClearError", None)
                time.sleep(0.3)
                err_code2, err_desc2 = _read_ctrl_error()
                if err_code2 == 0:
                    print("[+] Erreur contrôleur effacée avec succès !")
                else:
                    print(f"[!] L'erreur persiste après ClearError : 0x{err_code2 & 0xFFFFFFFF:08X} ({err_desc2})")
            except Exception as ce:
                print(f"[-] ClearError a échoué : {ce}")

        # Vérification et allumage des moteurs (Motor ON)
        try:
            hv = self.client.controller_getvariable(self.h_ctrl, "@SERVO_ON", "")
            is_servo_on = bool(self.client.variable_getvalue(hv))
            self.client.variable_release(hv)
        except Exception:
            is_servo_on = False

        if not is_servo_on:
            try:
                print("[*] Activation des servomoteurs (Motor ON)...")
                self.client.robot_execute(self.h_robot, "Motor", [1, 0])
                print("[+] Moteurs activés avec succès.")
            except orinexception.ORiNException as e:
                code = e.hresult & 0xFFFFFFFF
                if code == 0x83501028:
                    print_token_help(self.client_ip)
                elif code == 0x81501025:
                    ec, ed = _read_ctrl_error()
                    print("\n" + "!" * 72)
                    print("  ERREUR 0x81501025 : Le Cobotta a une erreur active qui bloque Motor ON !")
                    if ec != 0:
                        print(f"  Erreur active : 0x{ec & 0xFFFFFFFF:08X} — {ed}")
                    print("  SOLUTION :")
                    print("    1. Vérifiez que l'arrêt d'urgence (E-Stop) n'est pas enfoncé.")
                    print("    2. Si le bras a touché quelque chose ou si la LED est rouge/orange,")
                    print("       effacez l'erreur sur la tablette / Teach Pendant (bouton Reset/Clear)")
                    print("       ou appuyez sur le bouton de réarmement du Cobotta.")
                    print("    3. Relancez ensuite votre choix dans le menu.")
                    print("!" * 72 + "\n")
                raise
        else:
            print("[+] Moteurs déjà sous tension (@SERVO_ON = True).")

        self._apply_speed(self.config.SPEED_PERCENT)

        self.is_connected = True
        print("[+] Connecté et prêt à écrire !")

    def execute_commands(self, commands, dry_run=False):
        """
        Transmet séquentiellement chaque pose au Cobotta.
        """
        if not self.is_connected:
            raise RuntimeError("Le robot n'est pas connecté !")

        # --- VALIDATION PRÉ-VOL : vérifier toutes les positions AVANT de bouger ---
        print("\n[*] Validation pré-vol de la trajectoire...")
        max_safe = getattr(self.config, 'MAX_REACH_RADIUS_MM', 295.0)
        min_x_safe = getattr(self.config, 'MIN_X_SAFE_MM', 160.0)
        hors_limites = []
        for idx, cmd in enumerate(commands):
            p = cmd['pose']
            radius = math.hypot(p[0], p[1])
            if radius > max_safe:
                hors_limites.append((idx, cmd['desc'], p[0], p[1], p[2], radius))
            if p[0] < min_x_safe and p[2] < 10:
                hors_limites.append((idx, cmd['desc'], p[0], p[1], p[2], radius))

        if hors_limites:
            print(f"\n[!] AVERTISSEMENT : {len(hors_limites)} point(s) dépassaient la portée du Cobotta.")
            for i, (ci, desc, px, py, pz, r) in enumerate(hors_limites[:5]):
                print(f"      cmd #{ci:4d} | {desc:20s} | X={px:6.1f} Y={py:7.1f} Z={pz:5.1f} | R={r:.1f} mm")
            if len(hors_limites) > 5:
                print(f"      ... et {len(hors_limites) - 5} autres.")
            # Clampage automatique de sécurité — on ramène chaque point dans l'enveloppe sûre
            clamped = 0
            for cmd in commands:
                p = cmd['pose']
                r = math.hypot(p[0], p[1])
                if r > max_safe and r > 0:
                    s = max_safe / r
                    p[0] *= s
                    p[1] *= s
                    clamped += 1
                if p[0] < min_x_safe and p[2] < 10:
                    p[0] = min_x_safe
                    clamped += 1
            print(f"    [+] Clampage automatique appliqué à {clamped} commande(s) (rayon max = {max_safe} mm).")

        print(f"[+] Validation OK : toutes les {len(commands)} positions sont atteignables.")

        total_cmds = len(commands)
        z_min_traj = min(c['pose'][2] for c in commands) if commands else 0.0
        z_max_traj = max(c['pose'][2] for c in commands) if commands else 0.0
        mode_label = "TEST À BLANC (AIR-RUN)" if dry_run else "ÉCRITURE RÉELLE"

        print("\n" + "!" * 65)
        print(f"   VÉRIFICATION DE SÉCURITÉ AVANT MOUVEMENT ({mode_label})")
        print("!" * 65)
        if self.cur_pos is not None:
            print(f"   Z ACTUEL du robot     : {self.cur_pos[2]:.1f} mm")
            delta_z = z_min_traj - self.cur_pos[2]
            print(f"   Z CIBLE trajectoire   : min = {z_min_traj:.1f} mm | max = {z_max_traj:.1f} mm  (ΔZ = {delta_z:+.1f} mm)")
            if delta_z < -20.0:
                print(f"   [!!!] ATTENTION : Le bras va DESCENDRE de {abs(delta_z):.1f} mm par rapport à sa position actuelle !")
        else:
            print(f"   Z CIBLE trajectoire   : min = {z_min_traj:.1f} mm | max = {z_max_traj:.1f} mm")
        print(f"   Vitesse               : {self.config.SPEED_PERCENT} %")
        if not self.config.Z_CALIBRATED:
            print("   [!!!] HAUTEUR Z NON CALIBRÉE POUR CE STYLO !")
            print("         Conseil : annulez ('n') et utilisez l'option [9] (Direct Teaching) d'abord.")
        print("!" * 65)

        confirm = input("   Tapez 'o' pour LANCER le mouvement (ou Entrée pour ANNULER) : ").strip().lower()
        if confirm not in ['o', 'oui', 'y', 'yes']:
            print("[-] Mouvement annulé par sécurité. Aucun mouvement envoyé au robot.")
            return

        print(f"\n=======================================================")
        print(f"   DÉBUT DE L'EXÉCUTION : {mode_label}")
        print(f"   Total de commandes de mouvement : {total_cmds}")
        print(f"=======================================================")

        try:
            for idx, cmd in enumerate(commands):
                pose = list(cmd['pose'])
                pose[6] = self.config.TOOL_FIG
                motion_type = cmd['motion']  # "L" ou "P"
                motion_blend = cmd['blend']  # "@P" ou "@E"

                # b-CAP : Comp=1 -> PTP (MOVE P), Comp=2 -> CP Linéaire (MOVE L)
                comp = 2 if motion_type == "L" else 1
                move_arg = [pose, "P", motion_blend]

                self.client.robot_move(self.h_robot, comp, move_arg)

                if (idx + 1) % 15 == 0 or (idx + 1) == total_cmds:
                    pct = ((idx + 1) / total_cmds) * 100.0
                    print(f" -> Progression : {idx + 1}/{total_cmds} ({pct:.1f}%) | {cmd['desc']}")

            print("\n[+] Écriture terminée avec succès !")

        except KeyboardInterrupt:
            print("\n[!] Interruption manuelle demandée par l'utilisateur (Ctrl+C).")
        except Exception as e:
            if isinstance(e, orinexception.ORiNException) and (e.hresult & 0xFFFFFFFF) == 0x83501028:
                print_token_help(self.client_ip)
            else:
                print(f"\n[!] Erreur survenue pendant le mouvement (cmd #{idx}, {cmd['desc']}, pose={pose}) : {e}")
            raise

    def get_corners(self):
        """Calcule ou retourne les 4 coins de calibrage."""
        x0, y0 = self.config.START_X, self.config.START_Y
        w = self.config.MAX_WIDTH_MM
        h = getattr(self.config, 'CALIB_HEIGHT_MM', 70.0)
        z = self.config.PEN_UP_Z
        rx, ry, rz, fig = self.config.TOOL_RX, self.config.TOOL_RY, self.config.TOOL_RZ, self.config.TOOL_FIG

        if getattr(self.config, 'CUSTOM_CORNERS', None):
            names = ["Coin 1 (Haut-Gauche)", "Coin 2 (Haut-Droite)", "Coin 3 (Bas-Droite)", "Coin 4 (Bas-Gauche)"]
            corners = []
            for name, (cx, cy) in zip(names, self.config.CUSTOM_CORNERS):
                corners.append((name, [cx, cy, z, rx, ry, rz, fig]))
            return corners

        if self.config.LAYOUT_MODE == "along_x":
            corners = [
                ("Coin 1 (Haut-Gauche - Départ)", [x0, y0, z, rx, ry, rz, fig]),
                ("Coin 2 (Haut-Droite)", [x0 + w, y0, z, rx, ry, rz, fig]),
                ("Coin 3 (Bas-Droite)", [x0 + w, y0 - h, z, rx, ry, rz, fig]),
                ("Coin 4 (Bas-Gauche)", [x0, y0 - h, z, rx, ry, rz, fig]),
            ]
        else:
            # S'assurer que les 4 coins de calibrage restent dans le cercle de portée sûre
            r_lim = getattr(self.config, 'MAX_REACH_RADIUS_MM', 298.0)
            def _clamp_corner(cx, cy):
                r = math.hypot(cx, cy)
                if r > r_lim and r > 0:
                    s = r_lim / r
                    return cx * s, cy * s
                return cx, cy

            c1x, c1y = _clamp_corner(x0, y0)
            c2x, c2y = _clamp_corner(x0, y0 - w)
            c3x, c3y = _clamp_corner(x0 - h, y0 - w)
            c4x, c4y = _clamp_corner(x0 - h, y0)
            corners = [
                ("Coin 1 (Haut-Gauche - Départ)", [c1x, c1y, z, rx, ry, rz, fig]),
                ("Coin 2 (Haut-Droite)", [c2x, c2y, z, rx, ry, rz, fig]),
                ("Coin 3 (Bas-Droite)", [c3x, c3y, z, rx, ry, rz, fig]),
                ("Coin 4 (Bas-Gauche)", [c4x, c4y, z, rx, ry, rz, fig]),
            ]
        return corners

    def calibrate_corners(self):
        """
        Mode calibrage : déplace le robot successivement aux 4 coins du rectangle d'écriture
        à hauteur PEN_UP_Z pour vérifier l'alignement et la planéité du papier.
        """
        if not self.is_connected:
            raise RuntimeError("Le robot n'est pas connecté !")

        corners = self.get_corners()
        start_x, start_y = corners[0][1][0], corners[0][1][1]

        print("\n--- MODE CALIBRAGE DES 4 COINS DE LA FEUILLE ---")
        print("Coordonnées des 4 coins qui vont être visités :")
        for idx, (name, p) in enumerate(corners, 1):
            print(f"  [{idx}] {name:<30} -> X = {p[0]:6.1f} mm, Y = {p[1]:6.1f} mm, Z = {p[2]:4.1f} mm")
        print("\nAppuyez sur Entrée pour passer à chaque coin...")

        try:
            print("\n[*] Approche au-dessus de la zone à hauteur sécuritaire...")
            safe_start = [start_x, start_y, self.config.SAFE_TRAVEL_Z, self.config.TOOL_RX, self.config.TOOL_RY, self.config.TOOL_RZ, self.config.TOOL_FIG]
            self.client.robot_move(self.h_robot, 1, [safe_start, "P", "@E"])

            for name, pose in corners:
                input(f"\nAppuyez sur [Entrée] pour déplacer vers : {name}...")
                self.client.robot_move(self.h_robot, 1, [pose, "P", "@E"])
                print(f" -> En position à {name}. (Pose : X={pose[0]:.1f}, Y={pose[1]:.1f}, Z={pose[2]:.1f})")

            input("\nAppuyez sur [Entrée] pour revenir en position de repli sécuritaire...")
            safe_pose = [start_x, start_y, self.config.SAFE_TRAVEL_Z, self.config.TOOL_RX, self.config.TOOL_RY, self.config.TOOL_RZ, self.config.TOOL_FIG]
            self.client.robot_move(self.h_robot, 1, [safe_pose, "P", "@E"])
            print("[+] Calibrage terminé avec succès.")
        except Exception as e:
            if isinstance(e, orinexception.ORiNException) and (e.hresult & 0xFFFFFFFF) == 0x83501028:
                print_token_help(self.client_ip)
            else:
                print(f"\n[!] Erreur survenue pendant le calibrage : {e}")
            raise

    def probe_pen_height(self):
        """
        Mode sondage de hauteur du crayon : descend lentement le bras en Z par petits
        incréments de 0.5 mm pour trouver la hauteur d'écriture sans écraser le crayon.
        L'utilisateur appuie sur Entrée pour descendre d'un pas, ou tape 'ok' quand
        le crayon touche le papier. La hauteur trouvée est sauvegardée dans config.
        """
        if not self.is_connected:
            raise RuntimeError("Le robot n'est pas connecté !")

        STEP_MM = 0.5       # Pas de descente par défaut
        FINE_STEP_MM = 0.2  # Pas fin après le premier contact

        x0 = self.config.START_X
        y0 = self.config.START_Y
        z_start = self.config.SAFE_TRAVEL_Z
        z_min = 100.0  # Limite basse absolue de sécurité (mm) — ne jamais descendre en dessous
        rx = self.config.TOOL_RX
        ry = self.config.TOOL_RY
        rz = self.config.TOOL_RZ
        fig = self.config.TOOL_FIG

        print("\n" + "=" * 60)
        print("   MODE SONDAGE DE HAUTEUR DU CRAYON (PENCIL PROBE)")
        print("=" * 60)
        print(f"  Position de test  : X={x0:.1f} mm, Y={y0:.1f} mm")
        print(f"  Hauteur de départ : Z={z_start:.1f} mm")
        print(f"  Limite basse      : Z={z_min:.1f} mm")
        print(f"  Pas de descente   : {STEP_MM} mm (puis {FINE_STEP_MM} mm en mode fin)")
        print()
        print("  COMMANDES :")
        print("    [Entrée]     -> Descendre d'un pas")
        print("    'fin'        -> Passer en pas fin (0.2 mm)")
        print("    'ok'         -> Le crayon touche ! Enregistrer cette hauteur")
        print("    'remonter'   -> Remonter de 1 mm")
        print("    'stop'       -> Annuler et remonter en sécurité")
        print("=" * 60)

        self._apply_speed(10)

        print(f"\n[*] Déplacement vers la position de test (Z={z_start:.1f} mm)...")
        safe_pose = [x0, y0, z_start, rx, ry, rz, fig]
        self.client.robot_move(self.h_robot, 1, [safe_pose, "P", "@E"])
        print(f"[+] En position. Hauteur actuelle : Z = {z_start:.1f} mm")

        current_z = z_start
        step = STEP_MM
        found = False

        try:
            while current_z > z_min:
                cmd = input(f"\n  Z = {current_z:.1f} mm | Pas = {step} mm | [Entrée/fin/ok/remonter/stop] : ").strip().lower()

                if cmd == 'stop':
                    print("\n[!] Sondage annulé par l'utilisateur.")
                    break

                elif cmd == 'ok':
                    found = True
                    print(f"\n[+] CONTACT DÉTECTÉ à Z = {current_z:.1f} mm !")
                    break

                elif cmd == 'fin':
                    step = FINE_STEP_MM
                    print(f"  -> Pas fin activé : {step} mm")
                    continue

                elif cmd == 'remonter':
                    current_z = min(current_z + 1.0, z_start)
                    pose = [x0, y0, current_z, rx, ry, rz, fig]
                    self.client.robot_move(self.h_robot, 2, [pose, "P", "@E"])
                    print(f"  -> Remonté à Z = {current_z:.1f} mm")
                    continue

                else:
                    next_z = current_z - step
                    if next_z < z_min:
                        print(f"\n[!] LIMITE BASSE ATTEINTE (Z = {z_min:.1f} mm) — Arrêt de sécurité !")
                        print("    Le crayon ne semble pas toucher. Vérifiez le montage.")
                        break

                    current_z = next_z
                    pose = [x0, y0, current_z, rx, ry, rz, fig]
                    self.client.robot_move(self.h_robot, 2, [pose, "P", "@E"])
                    print(f"  -> Descendu à Z = {current_z:.1f} mm")

        except KeyboardInterrupt:
            print("\n[!] Interruption (Ctrl+C) — remontée de sécurité...")

        print(f"\n[*] Remontée en position sécuritaire (Z={z_start:.1f} mm)...")
        safe_pose = [x0, y0, z_start, rx, ry, rz, fig]
        self.client.robot_move(self.h_robot, 1, [safe_pose, "P", "@E"])

        self._apply_speed(self.config.SPEED_PERCENT)

        if found:
            pen_down_z = current_z
            pen_up_z = current_z + 10.0
            safe_z = max(self.config.SAFE_TRAVEL_Z, pen_up_z + 20.0)
            print(f"\n  RÉSULTAT DU SONDAGE :")
            print(f"    PEN_DOWN_Z    (contact)    = {pen_down_z:.1f} mm")
            print(f"    PEN_UP_Z      (dégagement) = {pen_up_z:.1f} mm  (+10 mm)")
            print(f"    SAFE_TRAVEL_Z (sécurité)   = {safe_z:.1f} mm")
            print(f"    (Anciennes valeurs : PEN_DOWN_Z={self.config.PEN_DOWN_Z:.1f}, PEN_UP_Z={self.config.PEN_UP_Z:.1f})")
            confirm = input("\n  Appliquer et sauvegarder ces nouvelles hauteurs ? (o/n) : ").strip().lower()
            if confirm in ['o', 'oui', 'y', 'yes']:
                self.config.PEN_DOWN_Z = pen_down_z
                self.config.PEN_UP_Z = pen_up_z
                self.config.SAFE_TRAVEL_Z = safe_z
                self.config.save_calibration()
                print(f"  [+] Hauteurs mises à jour : PEN_DOWN_Z={pen_down_z:.1f} mm, PEN_UP_Z={pen_up_z:.1f} mm, SAFE_TRAVEL_Z={safe_z:.1f} mm")
            else:
                print("  [-] Hauteurs inchangées.")
        else:
            print("\n  [-] Aucune hauteur enregistrée.")

    def calibrate_z_from_current_pos(self):
        """
        Lit la position Z actuelle du Cobotta SANS BOUGER le robot (mode lecture seule).
        L'utilisateur place manuellement le stylo sur la feuille (Direct Teaching),
        puis cette méthode enregistre automatiquement la hauteur Z exacte du papier.
        """
        if not self.is_connected:
            raise RuntimeError("Le robot n'est pas connecté !")

        if self.cur_pos is None:
            print("[!] Impossible de lire la position actuelle du robot (CurPos indisponible).")
            return

        cur_x, cur_y, cur_z = self.cur_pos[0], self.cur_pos[1], self.cur_pos[2]
        pen_down_z = round(cur_z, 1)
        pen_up_z = round(cur_z + 10.0, 1)
        safe_z = round(cur_z + 30.0, 1)

        print("\n" + "=" * 62)
        print("   CALIBRAGE Z SANS MOUVEMENT (DIRECT TEACHING / CurPos)")
        print("=" * 62)
        print(f"  Position lue du Cobotta : X={cur_x:.1f} mm, Y={cur_y:.1f} mm, Z={cur_z:.1f} mm")
        print(f"  Orientation lue         : Rx={self.cur_pos[3]:.1f}, Ry={self.cur_pos[4]:.1f}, Rz={self.cur_pos[5]:.1f}, Fig={int(self.cur_pos[6])}")
        print()
        print("  Si la pointe du stylo effleure actuellement la feuille :")
        print(f"    -> PEN_DOWN_Z    (contact papier) = {pen_down_z:.1f} mm")
        print(f"    -> PEN_UP_Z      (levé +10 mm)    = {pen_up_z:.1f} mm")
        print(f"    -> SAFE_TRAVEL_Z (approche +30mm) = {safe_z:.1f} mm")
        print(f"    -> Dry-run [3]   (+{self.config.DRY_RUN_OFFSET:.0f} mm)        = {pen_down_z + self.config.DRY_RUN_OFFSET:.1f} mm")
        print("=" * 62)

        confirm = input("\n  Enregistrer cette hauteur Z comme surface du papier ? (o/n) : ").strip().lower()
        if confirm in ['o', 'oui', 'y', 'yes']:
            self.config.PEN_DOWN_Z = pen_down_z
            self.config.PEN_UP_Z = pen_up_z
            self.config.SAFE_TRAVEL_Z = safe_z
            self.config.save_calibration()
            print(f"[+] Hauteur Z enregistrée ! Maintenant, remonte un peu le bras avant de lancer [3].")
        else:
            print("[-] Hauteurs inchangées.")

    def disconnect(self):
        """
        Déconnexion sécurisée : éteint les moteurs, libère le bras et ferme le socket b-CAP.
        """
        if not self.is_connected:
            return

        print("\n[*] Procédure de déconnexion sécurisée du Cobotta...")
        try:
            if self.h_robot is not None and self.has_arm:
                try:
                    self.client.robot_execute(self.h_robot, "Motor", [0, 0])
                except Exception:
                    pass
                try:
                    self.client.robot_execute(self.h_robot, "GiveArm", None)
                except Exception:
                    try:
                        self.client.robot_execute(self.h_robot, "GiveArm", [])
                    except Exception:
                        pass
            if self.h_ctrl is not None:
                try:
                    self.client.controller_disconnect(self.h_ctrl)
                except Exception:
                    pass
            if self.client is not None:
                try:
                    self.client.service_stop()
                except Exception:
                    pass
        except Exception as e:
            print(f"[-] Avertissement lors de la fermeture b-CAP : {e}")
        finally:
            self.is_connected = False
            print("[+] Cobotta déconnecté en toute sécurité.")


def export_pacscript_pcs(docx_path="Vroom.docx", max_lines=None, output_pcs=None, dest_folder=r"C:\Users\2474042\Documents\TestDenso\TestDenso\Source Files"):
    """
    Exporte la trajectoire complète au format PACScript (.pcs) pour WINCAPS III / VirtualTP.
    L'enregistre directement dans le dossier Source Files du projet WINCAPS III et met à jour PacAttri.lst.
    """
    if output_pcs is None:
        base_name = os.path.splitext(os.path.basename(docx_path))[0]
        output_pcs = f"{base_name}_writer.pcs"

    config = WriterConfig()
    config.MAX_LINES = max_lines
    lines = extract_docx_lines(docx_path, max_lines=max_lines)
    commands, _, stats = plan_writing_trajectory(lines, config)

    pcs_lines = []
    pcs_lines.append("Sub Main")
    pcs_lines.append("  ' =================================================================")
    pcs_lines.append("  ' Programme généré automatiquement par Denso Cobotta Word Writer")
    pcs_lines.append(f"  ' Source : {docx_path} ({stats['total_lines']} lignes, {stats['total_strokes']} traits)")
    pcs_lines.append("  ' =================================================================")
    pcs_lines.append("  TakeArm Keep = 0")
    pcs_lines.append(f"  ExtSpeed {config.SPEED_PERCENT}, {config.SPEED_PERCENT}, {config.SPEED_PERCENT}")
    pcs_lines.append("  Motor True")
    pcs_lines.append("")

    for cmd in commands:
        p = cmd['pose']
        m_type = cmd['motion']  # P or L
        m_blend = cmd['blend']  # @P or @E
        fig = int(p[6]) if len(p) > 6 else 261
        pcs_lines.append(f"  MOVE {m_type}, {m_blend} P({p[0]:.3f},{p[1]:.3f},{p[2]:.3f},{p[3]:.1f},{p[4]:.1f},{p[5]:.1f},{fig})")

    pcs_lines.append("")
    pcs_lines.append("  GiveArm")
    pcs_lines.append("End Sub")
    pcs_content = "\r\n".join(pcs_lines)

    with open(output_pcs, "w", encoding="utf-8") as f:
        f.write(pcs_content)
    print(f"\n[+] Fichier PACScript généré localement : {os.path.abspath(output_pcs)}")

    # Copie optionnelle dans le projet WINCAPS III / VirtualTP si présent sur le poste
    if os.path.exists(dest_folder):
        dest_path = os.path.join(dest_folder, output_pcs)
        with open(dest_path, "w", encoding="utf-8") as f:
            f.write(pcs_content)
        print(f"[+] Intégré automatiquement dans WINCAPS III : {dest_path}")

        pac_attri_path = os.path.join(dest_folder, "PacAttri.lst")
        if os.path.exists(pac_attri_path):
            with open(pac_attri_path, "r", encoding="utf-8") as f:
                content = f.read()
            if output_pcs not in content:
                with open(pac_attri_path, "a", encoding="utf-8") as f:
                    f.write(f"\n{output_pcs},131072,-2")
                print(f"[+] Enregistré dans PacAttri.lst pour VirtualTP !")

    print(f"[+] Prêt ! Vous pouvez ouvrir WINCAPS III ou VirtualTP et lancer '{output_pcs}'.\n")


# =============================================================================
# 7. MENU INTERACTIF ET POINT D'ENTRÉE PRINCIPAL
# =============================================================================

def interactive_menu(docx_path="Vroom.docx"):
    config = WriterConfig()

    print("=================================================================")
    print("   ROBOTIQUE DENSO COBOTTA - TRACEUR D'ÉCRITURE DOCUMENT WORD   ")
    print("=================================================================")

    if not os.path.exists(docx_path):
        user_file = input(f"Entrez le chemin du fichier Word .docx : ").strip()
        if os.path.exists(user_file):
            docx_path = user_file
        else:
            print(f"Erreur : Le fichier {user_file} est introuvable.")
            return

    try:
        lines = extract_docx_lines(docx_path)
    except Exception as e:
        print(f"Erreur lors de la lecture du document Word : {e}")
        return

    print(f"\nDocument chargé : {os.path.abspath(docx_path)}")
    print(f"Nombre total de paragraphes/lignes extraits : {len(lines)}")
    print("Aperçu des 2 premières lignes :")
    for l in lines[:2]:
        print(f"  • {l}")

    while True:
        calib_tag = "CALIBRÉ" if config.Z_CALIBRATED else "NON CALIBRÉ -> faire [9] d'abord !"
        print("\n" + "="*62)
        print(f"   MENU PRINCIPAL  |  Z papier={config.PEN_DOWN_Z:.1f} mm ({calib_tag})")
        print("="*62)
        print("  [1] Prévisualiser l'écriture (Générer l'image PNG)")
        print("  [2] Tester le calibrage (Déplacement aux 4 coins du papier)")
        print(f"  [3] Écriture à blanc dans l'air (Dry-run +{config.DRY_RUN_OFFSET:.0f} mm -> Z={config.PEN_DOWN_Z + config.DRY_RUN_OFFSET:.1f} mm)")
        print(f"  [4] Écriture réelle sur papier avec le Cobotta (Z={config.PEN_DOWN_Z:.1f} mm)")
        print("  [5] Limiter le nombre de lignes (Ex: tester 2-4 lignes)")
        print("  [6] Afficher / Modifier les réglages (IP, Hauteurs Z, etc.)")
        print("  [7] Exporter en PACScript (.pcs) pour VirtualTP / WINCAPS III")
        print("  [8] Sonder la hauteur du crayon (descente lente)")
        print("  [9] Lire Z actuel SANS BOUGER le robot (Direct Teaching -> calibrer papier)")
        print("  [0] Quitter")
        print("="*62)

        choice = input("Votre choix [0-9] : ").strip()

        if choice == '0':
            print("Au revoir !")
            break

        elif choice == '1':
            selected_lines = lines[:config.MAX_LINES] if config.MAX_LINES else lines
            commands, strokes, stats = plan_writing_trajectory(selected_lines, config)
            print(f"\n[+] Trajectoire générée : {stats['total_lines']} lignes, {stats['total_strokes']} traits, {stats['total_commands']} poses robot.")
            print(f"    Longueur tracée : {stats['total_draw_length_mm']:.1f} mm | Rayon max : {stats['max_reach_radius_mm']:.1f} mm (Limite: 310 mm)")
            if not stats['is_within_limits']:
                print("    [!] ATTENTION : Certains points dépassent la portée maximale du Cobotta !")
            preview_trajectory(strokes, stats, config, save_path="preview_ecriture.png", show_window=False)

        elif choice == '2':
            controller = CobottaWriterController(config)
            try:
                controller.connect()
                controller.calibrate_corners()
            finally:
                controller.disconnect()

        elif choice == '3':
            selected_lines = lines[:config.MAX_LINES] if config.MAX_LINES else lines
            commands, _, stats = plan_writing_trajectory(selected_lines, config, dry_run=True)
            print(f"\n[+] Trajectoire générée pour test à blanc (+{config.DRY_RUN_OFFSET:.1f} mm au-dessus du papier).")
            print(f"    Hauteurs dry-run : Z_bas = {config.PEN_DOWN_Z + config.DRY_RUN_OFFSET:.1f} mm | Z_haut = {config.PEN_UP_Z + config.DRY_RUN_OFFSET:.1f} mm | Vitesse = {config.SPEED_PERCENT}%")
            controller = CobottaWriterController(config)
            try:
                controller.connect()
                controller.execute_commands(commands, dry_run=True)
            finally:
                controller.disconnect()

        elif choice == '4':
            selected_lines = lines[:config.MAX_LINES] if config.MAX_LINES else lines
            commands, _, stats = plan_writing_trajectory(selected_lines, config, dry_run=False)
            print(f"\n[!] ATTENTION : Le robot va écrire réellement sur le papier !")
            confirm = input("Êtes-vous sûr(e) de vouloir démarrer ? (o/n) : ").strip().lower()
            if confirm in ['o', 'oui', 'y', 'yes']:
                controller = CobottaWriterController(config)
                try:
                    controller.connect()
                    controller.execute_commands(commands, dry_run=False)
                finally:
                    controller.disconnect()
            else:
                print("Écriture annulée.")

        elif choice == '5':
            print(f"\nNombre actuel de lignes max : {config.MAX_LINES or 'Tout le document'}")
            val = input("Entrez le nombre de lignes à écrire (ou Entrée pour tout écrire) : ").strip()
            if val.isdigit() and int(val) > 0:
                config.MAX_LINES = int(val)
                print(f"[+] Limité aux {config.MAX_LINES} premières lignes.")
            else:
                config.MAX_LINES = None
                print("[+] Mode document complet sélectionné.")

        elif choice == '6':
            print("\n--- PARAMÈTRES ACTUELS ---")
            print(f"  1. ROBOT_IP        : {config.ROBOT_IP}")
            print(f"  2. START_X         : {config.START_X} mm")
            print(f"  3. START_Y         : {config.START_Y} mm")
            print(f"  4. PEN_DOWN_Z      : {config.PEN_DOWN_Z} mm")
            print(f"  5. PEN_UP_Z        : {config.PEN_UP_Z} mm")
            print(f"  6. CHAR_HEIGHT_MM  : {config.CHAR_HEIGHT_MM} mm")
            print(f"  7. LINE_SPACING_MM : {config.LINE_SPACING_MM} mm")
            print(f"  8. MAX_WIDTH_MM    : {config.MAX_WIDTH_MM} mm")
            print(f"  9. SPEED_PERCENT   : {config.SPEED_PERCENT} %")
            print(f" 10. LAYOUT_MODE     : {config.LAYOUT_MODE}")
            print(f" 11. SAFE_TRAVEL_Z   : {config.SAFE_TRAVEL_Z} mm")
            print(f" 12. DRY_RUN_OFFSET  : {config.DRY_RUN_OFFSET} mm")
            print(f" 13. CALIB_HEIGHT_MM : {config.CALIB_HEIGHT_MM} mm")
            edit = input("\nEntrez le numéro du paramètre à modifier (ou Entrée pour revenir) : ").strip()
            if edit == '1':
                config.ROBOT_IP = input("Nouvelle adresse IP : ").strip() or config.ROBOT_IP
            elif edit == '2':
                config.START_X = float(input("Nouveau START_X (mm) : ") or config.START_X)
            elif edit == '3':
                config.START_Y = float(input("Nouveau START_Y (mm) : ") or config.START_Y)
            elif edit == '4':
                config.PEN_DOWN_Z = float(input("Nouveau PEN_DOWN_Z (mm) : ") or config.PEN_DOWN_Z)
            elif edit == '5':
                config.PEN_UP_Z = float(input("Nouveau PEN_UP_Z (mm) : ") or config.PEN_UP_Z)
            elif edit == '6':
                config.CHAR_HEIGHT_MM = float(input("Nouvelle hauteur caractères (mm) : ") or config.CHAR_HEIGHT_MM)
            elif edit == '7':
                config.LINE_SPACING_MM = float(input("Nouvel interligne (mm) : ") or config.LINE_SPACING_MM)
            elif edit == '8':
                config.MAX_WIDTH_MM = float(input("Nouvelle largeur max (mm) : ") or config.MAX_WIDTH_MM)
            elif edit == '9':
                config.SPEED_PERCENT = int(input("Nouvelle vitesse (%) : ") or config.SPEED_PERCENT)
            elif edit == '10':
                new_layout = input("Mode d'orientation ('along_x' ou 'along_y') : ").strip()
                if new_layout in ['along_x', 'along_y']:
                    config.LAYOUT_MODE = new_layout
            elif edit == '11':
                config.SAFE_TRAVEL_Z = float(input("Nouveau SAFE_TRAVEL_Z (mm) : ") or config.SAFE_TRAVEL_Z)
            elif edit == '12':
                config.DRY_RUN_OFFSET = float(input("Nouveau DRY_RUN_OFFSET (mm) : ") or config.DRY_RUN_OFFSET)
            elif edit == '13':
                config.CALIB_HEIGHT_MM = float(input("Nouvelle hauteur zone (mm) : ") or config.CALIB_HEIGHT_MM)

        elif choice == '7':
            export_pacscript_pcs(docx_path, max_lines=config.MAX_LINES)

        elif choice == '8':
            controller = CobottaWriterController(config)
            try:
                controller.connect()
                controller.probe_pen_height()
            finally:
                controller.disconnect()

        elif choice == '9':
            print("\n[*] Place manuellement la pointe du stylo sur la feuille avec le bouton")
            print("    Direct Teaching du Cobotta (sans forcer), puis appuie sur Entrée.")
            input("    Appuie sur [Entrée] quand le stylo effleure le papier...")
            controller = CobottaWriterController(config)
            try:
                controller.connect(read_only=True)
                controller.calibrate_z_from_current_pos()
            finally:
                controller.disconnect()


def main():
    parser = argparse.ArgumentParser(description="Écriture sur papier avec Denso Cobotta à partir d'un fichier Word")
    # >>> ZONE À MODIFIER PAR L'ÉTUDIANT (Optionnel) : nom du fichier Word par défaut <<<
    # Vous pouvez remplacer "Vroom.docx" par votre propre fichier .docx,
    # ou lancer en terminal : python cobotta_writer.py --file MonTexte.docx
    parser.add_argument("--file", default="Vroom.docx", help="Chemin du document Word (.docx)")
    parser.add_argument("--preview", action="store_true", help="Génère la prévisualisation graphique PNG")
    parser.add_argument("--calibrate", action="store_true", help="Lance le calibrage des 4 coins")
    parser.add_argument("--dry-run", action="store_true", help="Exécute l'écriture en l'air (test à blanc)")
    parser.add_argument("--write", action="store_true", help="Exécute l'écriture réelle sur le papier")
    parser.add_argument("--lines", type=int, default=None, help="Nombre maximal de lignes à écrire")
    parser.add_argument("--export-pcs", action="store_true", help="Exporte en PACScript .pcs pour VirtualTP / WINCAPS III")
    args = parser.parse_args()

    if not (args.preview or args.calibrate or args.dry_run or args.write or args.export_pcs):
        interactive_menu(args.file)
        return

    config = WriterConfig()
    if args.lines:
        config.MAX_LINES = args.lines

    lines = extract_docx_lines(args.file, max_lines=config.MAX_LINES)
    commands, strokes, stats = plan_writing_trajectory(lines, config, dry_run=args.dry_run)

    if args.export_pcs:
        export_pacscript_pcs(args.file, max_lines=args.lines)

    elif args.preview:
        print(f"Génération de la prévisualisation pour {args.file}...")
        preview_trajectory(strokes, stats, config, save_path="preview_ecriture.png")

    elif args.calibrate:
        controller = CobottaWriterController(config)
        try:
            controller.connect()
            controller.calibrate_corners()
        finally:
            controller.disconnect()

    elif args.dry_run:
        controller = CobottaWriterController(config)
        try:
            controller.connect()
            controller.execute_commands(commands, dry_run=True)
        finally:
            controller.disconnect()

    elif args.write:
        controller = CobottaWriterController(config)
        try:
            controller.connect()
            controller.execute_commands(commands, dry_run=False)
        finally:
            controller.disconnect()


if __name__ == "__main__":
    main()
