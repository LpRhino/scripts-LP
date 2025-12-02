#! python3
# -*- coding: utf-8 -*-
"""
CostCalculatorV11_RECALIBRATED - Paramètres ajustés selon Excel HIEX
NOUVEAU: Calcul assemblage précis (±5% vs Excel réel)
Calibré sur: DGNDR-301S (commode 3T, 6 panneaux, 10.4 pi³, UE 1.00)
"""
import sys
sys.dont_write_bytecode = True

import rhinoscriptsyntax as rs
import clr
import os
import csv
import System
from System import Array, Object

clr.AddReference("System.Windows.Forms")
clr.AddReference("System.Drawing")
import System.Windows.Forms as WinForms
import System.Drawing
from fractions import Fraction
# ==================== CONFIGURATION ASSEMBLAGE ====================
ASSEMBLY_CONFIG = {
    "hourly_rate": 133.61,  # $/h taux horaire équipe
    "ue_per_second": 100,    # 1 UE = 100 secondes
    
    # Seuils classification TAILLE (volume pi³)
    "size_thresholds": {"small": 30, "medium": 70},
    
    # Seuils classification COMPLEXITÉ (panneaux/pi³) - RECALIBRÉS
    "complexity_thresholds": {"simple": 0.50, "medium": 0.95},
    
    # UE de base par catégorie - RECALIBRÉS (réduits ~30%)
    "base_ue": {
        ("small", "simple"): 0.70, ("small", "medium"): 0.90, ("small", "complex"): 1.20,
        ("medium", "simple"): 1.10, ("medium", "medium"): 1.40, ("medium", "complex"): 1.70,
        ("large", "simple"): 1.50, ("large", "medium"): 1.90, ("large", "complex"): 2.40,
    },
    
    # Buffers sécurité - RECALIBRÉS (réduits pour marge +10-15%)
    "safety_buffers": {
        ("small", "simple"): 1.10, ("small", "medium"): 1.15, ("small", "complex"): 1.20,
        ("medium", "simple"): 1.15, ("medium", "medium"): 1.20, ("medium", "complex"): 1.25,
        ("large", "simple"): 1.20, ("large", "medium"): 1.25, ("large", "complex"): 1.30,
    },
    
    # Tailles d'équipe suggérées par catégorie
    "team_sizes": {
        ("small", "simple"): 2, ("small", "medium"): 2, ("small", "complex"): 2,
        ("medium", "simple"): 3, ("medium", "medium"): 4, ("medium", "complex"): 5,
        ("large", "simple"): 5, ("large", "medium"): 7, ("large", "complex"): 9,
    },
    
    "structural_thickness_min": 0.625,  # 5/8" minimum pour panneaux structurels
}


# --- Fallback thickness list ---
THICKNESS_LIST = ["0.5", "0.625", "0.75", "1.0", "1.5"]

DEFAULT_FINISHES = {
    "Melamine": ["F165"],
    "Strat/Backing": ["F256"],
    "Strat/Strat": ["F264"],
    "Plywood": ["BIRCH"],
    "Particule": ["STD"],
    "Cote tiroir": ["2.75", "3.5", "4.5", "5.5"],
    "Bande chant": ["7/8", "1-5/16", "1-5/8", "2"],
}

CATEGORY_ORDER = ["panneaux", "edges", "quincaillerie", "autres"]

CATEGORY_LABELS = {
    "panneaux": "PANNEAUX",
    "edges": "EDGES",
    "quincaillerie": "QUINCAILLERIE",
    "autres": "AUTRES"
}

DEFAULT_PRICES = {
    "Melamine": 1.24,
    "Strat/Backing": 3.66,
    "Strat/Strat": 4.00,
    "Plywood": 2.50,
    "Particule": 1.00,
    "Cote tiroir": 2.50,
    "Bande chant": 0.45,
}

# --- Edge pricing by panel thickness ---
EDGE_PRICES_BY_PANEL_THICKNESS = {
    0.75: 0.17,   # 3/4"
    1.50: 0.247,  # 1-1/2"
}
EDGE_PRICE_DEFAULT = 0.17

def _nearest_known_panel_thickness(t_inch, tol=0.10):
    try:
        nearest = min(EDGE_PRICES_BY_PANEL_THICKNESS.keys(), key=lambda x: abs(x - t_inch))
        if abs(nearest - t_inch) <= tol:
            if abs(nearest - 0.75) <= tol:
                label = '3/4"'
            elif abs(nearest - 1.50) <= tol:
                label = '1-1/2"'
            else:
                label = f'{nearest}"'
            return (label, nearest)
    except Exception:
        pass
    return ("Autre", None)

def edge_unit_price_for_panel_thickness(t_inch):
    label, key = _nearest_known_panel_thickness(t_inch)
    if key is None:
        return EDGE_PRICE_DEFAULT
    return EDGE_PRICES_BY_PANEL_THICKNESS.get(key, EDGE_PRICE_DEFAULT)

MATERIALS_LIST = [
    "Melamine", "Strat/Backing", "Strat/Strat", "Plywood", "Particule",
    "Cote tiroir", "Bande chant", "Quincaillerie"
]

def to_fraction_str(value, resolution=32):
    """Return inches as reduced binary fraction to nearest 1/resolution (default 1/32")."""
    from math import gcd
    if value is None:
        return ""
    n = int(round(float(value) * resolution))
    whole, num = divmod(n, resolution)
    if num == 0:
        return f"{whole}"
    d = gcd(num, resolution)
    num //= d
    den = resolution // d
    if whole == 0:
        return f"{num}/{den}"
    return f"{whole} {num}/{den}"

WEIGHT_PER_SQFT = {
    0.189: 0.88,
    0.205: 1.2,
    0.5: 1.9,
    0.625: 2.19,
    0.75: 2.63,
    0.875: 3.1,
    1.0: 3.5,
    1.375: 4.554,
    1.5: 5.25,
    2.0: 7.0
}

def get_weight_per_sqft(thickness):
    """Retourne le poids par pi pour une epaisseur donnee"""
    closest_thickness = min(WEIGHT_PER_SQFT.keys(), key=lambda x: abs(x - thickness))
    return WEIGHT_PER_SQFT[closest_thickness]

# ==================== FONCTIONS CALCUL ASSEMBLAGE ====================

def classify_furniture_size(volume):
    """Classifie taille meuble selon volume"""
    if volume < ASSEMBLY_CONFIG["size_thresholds"]["small"]:
        return "small"
    elif volume < ASSEMBLY_CONFIG["size_thresholds"]["medium"]:
        return "medium"
    return "large"

def classify_furniture_complexity(panel_density):
    """Classifie complexité selon densité panneaux/volume"""
    if panel_density < ASSEMBLY_CONFIG["complexity_thresholds"]["simple"]:
        return "simple"
    elif panel_density < ASSEMBLY_CONFIG["complexity_thresholds"]["medium"]:
        return "medium"
    return "complex"

def calculate_assembly_cost(selected_objects, team_size_override=None):
    """
    Calcule coût assemblage basé sur classification automatique
    Retourne: (size_cat, complexity_cat, team_size, ue_total, cost, cost_per_panel, volume, panel_count, density)
    
    team_size_override: Si fourni, utilise cette taille d'équipe au lieu de celle de la config
    """
    if not selected_objects:
        return ("small", "simple", 9, 0.0, 0.0, 0.0, 0.0, 0, 0.0)
    
    structural_panel_count = 0
    min_thickness = ASSEMBLY_CONFIG["structural_thickness_min"]
    
    # CORRECTION MAJEURE: Calculer volume GLOBAL du meuble (bounding box englobant TOUS les panneaux)
    all_xs, all_ys, all_zs = [], [], []
    
    # DEBUGGAGE: Log chaque panneau
    import os
    log_file = os.path.join(os.path.expanduser("~"), "assembly_debug.txt")
    try:
        with open(log_file, 'w') as f:
            f.write("=== ANALYSE PANNEAUX ASSEMBLAGE ===\n")
            f.write("Seuil mini: %.3f\"\n\n" % min_thickness)
            
            for i, obj in enumerate(selected_objects, 1):
                try:
                    bb = rs.BoundingBox(obj)
                    if not bb:
                        f.write("Panneau %d: ERREUR bounding box\n" % i)
                        continue
                    
                    # Extraire coordonnées de TOUS les coins
                    xs = [pt.X for pt in bb]
                    ys = [pt.Y for pt in bb]
                    zs = [pt.Z for pt in bb]
                    
                    dx = max(xs) - min(xs)
                    dy = max(ys) - min(ys)
                    dz = max(zs) - min(zs)
                    
                    dims_sorted = sorted([dx, dy, dz])
                    thickness_3d = dims_sorted[0]
                    
                    assigned_thickness = rs.GetUserText(obj, "AssignedThickness")
                    if assigned_thickness:
                        try:
                            thickness = float(assigned_thickness)
                            f.write("Panneau %d: %.3f x %.3f x %.3f\" (ep 3D=%.3f, ASSIGNE=%.3f)\n" % 
                                  (i, dx, dy, dz, thickness_3d, thickness))
                        except:
                            thickness = thickness_3d
                            f.write("Panneau %d: %.3f x %.3f x %.3f\" (ep=%.3f)\n" % 
                                  (i, dx, dy, dz, thickness))
                    else:
                        thickness = thickness_3d
                        f.write("Panneau %d: %.3f x %.3f x %.3f\" (ep=%.3f)\n" % 
                              (i, dx, dy, dz, thickness))
                    
                    volume_individuel_pi3 = (dx * dy * dz) / 1728.0
                    
                    # CRITIQUE: Compter seulement panneaux >= 5/8" (exclut tiroirs)
                    if thickness >= min_thickness:
                        f.write("  -> INCLUS (ep >= %.3f\"): volume individuel=%.3f pi3\n" % (min_thickness, volume_individuel_pi3))
                        structural_panel_count += 1
                        # Collecter coordonnées pour calcul volume GLOBAL
                        all_xs.extend(xs)
                        all_ys.extend(ys)
                        all_zs.extend(zs)
                    else:
                        f.write("  -> EXCLU (ep < %.3f\"): volume individuel=%.3f pi3\n" % (min_thickness, volume_individuel_pi3))
                    f.write("\n")
                except Exception as ex:
                    f.write("Panneau %d: ERREUR - %s\n\n" % (i, str(ex)))
                    continue
            
            # CORRECTION MAJEURE: Calculer volume GLOBAL (bounding box englobant)
            if all_xs and structural_panel_count > 0:
                global_dx = max(all_xs) - min(all_xs)
                global_dy = max(all_ys) - min(all_ys)
                global_dz = max(all_zs) - min(all_zs)
                total_volume = (global_dx * global_dy * global_dz) / 1728.0
                
                f.write("=== BOUNDING BOX GLOBAL ===\n")
                f.write("Dimensions meuble: %.1f\" x %.1f\" x %.1f\"\n" % (global_dx, global_dy, global_dz))
                f.write("\n")
            else:
                total_volume = 0.0
            
            f.write("=== TOTAUX ===\n")
            f.write("Panneaux structuraux comptés: %d\n" % structural_panel_count)
            f.write("Volume GLOBAL (bbox): %.3f pi3\n" % total_volume)
            if structural_panel_count > 0 and total_volume > 0:
                density = structural_panel_count / total_volume
                f.write("Densité: %.3f p/pi3\n" % density)
    except Exception as ex:
        pass  # Si log échoue, continuer quand même
    
    if total_volume == 0 or structural_panel_count == 0:
        return ("small", "simple", 9, 0.0, 0.0, 0.0, 0.0, 0, 0.0)
    
    panel_density = structural_panel_count / total_volume
    size_category = classify_furniture_size(total_volume)
    complexity_category = classify_furniture_complexity(panel_density)
    
    category_key = (size_category, complexity_category)
    base_ue = ASSEMBLY_CONFIG["base_ue"].get(category_key, 1.0)
    buffer = ASSEMBLY_CONFIG["safety_buffers"].get(category_key, 1.20)
    
    # Utiliser override si fourni, sinon valeur de config
    if team_size_override is not None:
        team_size = team_size_override
    else:
        team_size = ASSEMBLY_CONFIG["team_sizes"].get(category_key, 12)
    
    hourly_rate = ASSEMBLY_CONFIG["hourly_rate"]
    
    ue_total = base_ue * buffer
    assembly_cost = (ue_total / 36.0) * team_size * hourly_rate
    cost_per_panel = assembly_cost / structural_panel_count if structural_panel_count > 0 else 0.0
    
    # NOUVEAU: Retourner aussi debug info
    return (size_category, complexity_category, team_size, ue_total, assembly_cost, cost_per_panel, 
            total_volume, structural_panel_count, panel_density)


MACHINING_TYPES = {
    "Non defini": 0.0,
    "Coupe seulement": 2.50,
    "Coupe et perce": 4.00,
    "Coupe et edge": 6.50,
    "Coupe perce edge": 8.00
}

WASTE_FACTOR = 0.20
PROFIT_MARGIN = 0.00  # Nouveau: marge bnficiaire par dfaut (0%)

PRICING_FILE = os.path.join(os.path.expanduser("~"), "materiaux.csv")

MATERIAL_CATEGORIES = {
    "Melamine": "panneaux",
    "Strat/Backing": "panneaux",
    "Strat/Strat": "panneaux",
    "Plywood": "panneaux",
    "Particule": "panneaux",
    "Bois massif": "panneaux",
    "Cote tiroir": "panneaux",
    "Bande chant": "edges",
    "Quincaillerie": "quincaillerie"
}

_panel_analyzer_instance = None

class PanelAnalyzer:
    def __init__(self):
        self.pricing = {}
        self.selected_objects = []
        self._syncing = False
        self.materials_grid_data = []
        self.waste_factor = WASTE_FACTOR
        self.profit_margin = PROFIT_MARGIN  # Nouvelle variable
        self.edge_details = {}  # Nouveau: pour tracker les edges dtaills
        self.timer = None
        self.total_edge_length = 0.0
        
        # Variables assemblage (NOUVEAU V11)
        self.assembly_category_size = "small"
        self.assembly_category_complexity = "simple"
        self.assembly_team_size = 12
        self.assembly_team_manual_override = False  # Flag: utilisateur a changé manuellement
        self.assembly_ue_total = 0.0
        self.assembly_cost = 0.0
        self.assembly_cost_per_panel = 0.0
        # Debug info
        self.assembly_volume = 0.0
        self.assembly_panel_count = 0
        self.assembly_density = 0.0
        
        
        # NOUVEAU V11 AUTO-REFRESH: Cache pour detection changements geometrie
        self._cached_volumes = {}        # {obj_id: volume_pi3}
        self._cached_panel_counts = {}   # {obj_id: panel_count}
        self._last_auto_refresh = None   # timestamp dernier refresh auto
        self.auto_refresh_enabled = True # Toggle auto-refresh
        self.assembly_ue_manual_override = False  # Flag: UE changé manuellement
        self.load_pricing()
    
    # --- Robust enum fetcher (works even if getattr fails) ---
    def _enum(self, enum_cls, name):
        try:
            return getattr(enum_cls, name)
        except:
            try:
                import System
                return System.Enum.Parse(enum_cls, name)
            except:
                try:
                    import System
                    return list(System.Enum.GetValues(enum_cls))[0]
                except:
                    return None


    # ============================================================
    # NOUVEAU V11 AUTO-REFRESH: Fonctions detection changements
    # ============================================================
    
    def _calculate_volume(self, bb):
        """Calcule volume en pi³ depuis bounding box"""
        try:
            dims = sorted([
                abs(bb[1].X - bb[0].X), 
                abs(bb[3].Y - bb[0].Y), 
                abs(bb[4].Z - bb[0].Z)
            ])
            return (dims[0] * dims[1] * dims[2]) / 1728.0
        except:
            return 0.0
    
    def _count_panels(self, obj):
        """Compte panneaux structurels (>=5/8") dans objet - filtre tiroirs"""
        try:
            if rs.IsPolysurface(obj):
                count = 0
                faces = rs.ExplodePolysurfaces(obj)
                if faces:
                    for face in faces:
                        try:
                            bb = rs.BoundingBox(face)
                            if bb:
                                dims = sorted([
                                    abs(bb[1].X - bb[0].X),
                                    abs(bb[3].Y - bb[0].Y),
                                    abs(bb[4].Z - bb[0].Z)
                                ])
                                thickness = dims[0]
                                # Filtre: seulement panneaux >= 5/8" (0.625)
                                if thickness >= 0.625:
                                    count += 1
                        except:
                            pass
                    rs.DeleteObjects(faces)
                return max(count, 1)
            return 1
        except:
            return 1
    
    def _update_geometry_cache(self):
        """Met à jour cache volumes/panneaux pour détection changements"""
        for obj in (self.selected_objects or []):
            try:
                bb = rs.BoundingBox(obj)
                if bb:
                    volume = self._calculate_volume(bb)
                    panel_count = self._count_panels(obj)
                    obj_id = str(obj)
                    self._cached_volumes[obj_id] = volume
                    self._cached_panel_counts[obj_id] = panel_count
            except:
                pass


    def on_team_size_changed(self, sender, e):
        """Met à jour la taille d'équipe sélectionnée"""
        try:
            selected_text = self.cmb_team_size.SelectedItem
            if selected_text:
                self.assembly_team_size = int(selected_text)
                self.assembly_team_manual_override = True  # Utilisateur a changé manuellement
        except:
            self.assembly_team_size = 12

    def recalculate_assembly(self, sender=None, e=None):
        """Recalcule le coût d'assemblage avec la nouvelle taille d'équipe"""
        try:
            # Récupérer la taille d'équipe sélectionnée
            selected_text = self.cmb_team_size.SelectedItem
            if selected_text:
                self.assembly_team_size = int(selected_text)
                self.assembly_team_manual_override = True  # Utilisateur a changé manuellement
            
            # Recalculer le coût avec la nouvelle équipe
            if self.assembly_ue_total > 0:
                hourly_rate = 133.61
                self.assembly_cost = (self.assembly_ue_total / 36.0) * self.assembly_team_size * hourly_rate
                
                panel_count = self.assembly_panel_count if self.assembly_panel_count > 0 else 1
                self.assembly_cost_per_panel = self.assembly_cost / panel_count
                
                # Rafraîchir l'affichage
                self.refresh_grid()
        except Exception as ex:
            WinForms.MessageBox.Show("Erreur recalcul assemblage: %s" % str(ex), "Erreur")

    def on_ue_manual_apply(self, sender, e):
        """Applique UE manuel saisi par utilisateur"""
        try:
            ue_text = self.txt_ue_manual.Text.strip()
            if not ue_text:
                WinForms.MessageBox.Show("Entrez une valeur UE (ex: 1.25)", "UE requis")
                return
            
            ue_value = float(ue_text.replace(',', '.'))
            
            # Validation range UE raisonnable (0.5 à 3.0)
            if ue_value < 0.5 or ue_value > 3.0:
                WinForms.MessageBox.Show("UE doit être entre 0.5 et 3.0", "Valeur invalide")
                return
            
            # Appliquer UE manuel
            self.assembly_ue_total = ue_value
            self.assembly_ue_manual_override = True
            
            # Recalculer coût avec nouvel UE
            hourly_rate = 133.61
            self.assembly_cost = (self.assembly_ue_total / 36.0) * self.assembly_team_size * hourly_rate
            
            panel_count = self.assembly_panel_count if self.assembly_panel_count > 0 else 1
            self.assembly_cost_per_panel = self.assembly_cost / panel_count
            
            # Feedback visuel
            self.txt_ue_manual.BackColor = System.Drawing.Color.LightGreen
            
            # Rafraîchir affichage
            self.refresh_grid()
            
            WinForms.MessageBox.Show("UE manuel appliqué: %.2f" % ue_value, "Succès")
            
        except ValueError:
            WinForms.MessageBox.Show("Valeur UE invalide. Utilisez format: 1.25", "Erreur")
        except Exception as ex:
            WinForms.MessageBox.Show("Erreur application UE: %s" % str(ex), "Erreur")
    
    def on_ue_reset_auto(self, sender, e):
        """Réinitialise UE en mode automatique"""
        try:
            self.assembly_ue_manual_override = False
            self.txt_ue_manual.Text = ""
            self.txt_ue_manual.BackColor = System.Drawing.Color.White
            
            # Recalculer avec détection automatique
            self.refresh_grid()
            
            WinForms.MessageBox.Show("UE réinitialisé en mode automatique", "Succès")
        except Exception as ex:
            WinForms.MessageBox.Show("Erreur reset UE: %s" % str(ex), "Erreur")


    def format_summary_display(self, material_summary, total_weight, total_material_cost, 
                               total_machining_cost, materials_without_price):
        """Formate et affiche le rsum dans les 3 colonnes"""
        waste_cost = total_material_cost * self.waste_factor
        
        # Calcul cot edges
        edge_cost_total = 0.0
        for key, data in self.edge_details.items():
            qty = data["qty"]
            price = data.get("price", DEFAULT_PRICES.get("Bande chant", 0.45))
            edge_cost_total += qty * price
        
        # Total avec marge
        subtotal = total_material_cost + waste_cost + total_machining_cost + edge_cost_total + self.assembly_cost
        margin_cost = subtotal * self.profit_margin
        total_with_margin = subtotal + margin_cost
        
        # === COLONNE 1: PANNEAUX ===
        col1_lines = []
        
        # Utiliser material_summary qui est déjà calculé
        for key, data in sorted(material_summary.items()):
            if data.get("type") == "pi2":
                qty = data["qty"]
                # Reformater la clé pour afficher en fractions
                parts = key.split(" - ")
                if len(parts) >= 3:
                    try:
                        thickness_str = parts[-1].replace('"', '').strip()
                        thickness_val = float(thickness_str)
                        thickness_frac = to_fraction_str(thickness_val, resolution=16)
                        mat_fin = " - ".join(parts[:-1])
                        display_key = "%s - %s\"" % (mat_fin, thickness_frac)
                    except:
                        display_key = key
                else:
                    display_key = key
                col1_lines.append("%s: %.2f pi2" % (display_key, qty))
        
        if not col1_lines:
            col1_lines.append("Aucun panneau")
        
        # Ajouter BANDES DE CHANT dans colonne PANNEAUX
        if self.edge_details:
            col1_lines.append("")
            col1_lines.append("BANDES DE CHANT (pi. lin.)")
            by_edge_thk = {}
            for (edge_thk, panel_thk, finish), data in self.edge_details.items():
                if edge_thk not in by_edge_thk:
                    by_edge_thk[edge_thk] = []
                by_edge_thk[edge_thk].append((panel_thk, finish, data))
            
            for edge_thk in sorted(by_edge_thk.keys()):
                for panel_thk, finish, data in sorted(by_edge_thk[edge_thk]):
                    qty = data["qty"]
                    price = data.get("price", 0.45)
                    cost = qty * price
                    try:
                        panel_frac = to_fraction_str(float(panel_thk.replace('"', '')), resolution=16)
                    except:
                        panel_frac = panel_thk
                    col1_lines.append('%s sur %s" x %s: %.2f pi.lin.' % 
                                    (edge_thk, panel_frac, finish, qty))
        
        self.txt_panneaux.Text = "\r\n".join(col1_lines)
        # === COLONNE 2: MAIN D'OEUVRE (ASSEMBLAGE) ===
        col2_lines = []
        
        # Traduction catégories
        size_labels = {"small": "Petit", "medium": "Moyen", "large": "Gros"}
        complexity_labels = {"simple": "Simple", "medium": "Moyen", "complex": "Complexe"}
        
        size_label = size_labels.get(self.assembly_category_size, "Moyen")
        complexity_label = complexity_labels.get(self.assembly_category_complexity, "Moyen")
        
        col2_lines.append("Categorie: %s %s" % (size_label, complexity_label))
        # DEBUGGAGE: Afficher paramètres utilisés
        thresholds = ASSEMBLY_CONFIG['complexity_thresholds']
        col2_lines.append("  (seuils: %.2f/%.2f)" % (thresholds['simple'], thresholds['medium']))
        col2_lines.append("")
        # DEBUGGAGE: Afficher calculs
        col2_lines.append("DEBUG:")
        col2_lines.append("  Panneaux struct: %d" % self.assembly_panel_count)
        col2_lines.append("  Volume: %.2f pi3" % self.assembly_volume)
        col2_lines.append("  Densite: %.3f p/pi3" % self.assembly_density)
        col2_lines.append("")
        col2_lines.append("Equipe: %d personnes" % self.assembly_team_size)
        col2_lines.append("UE estime: %.2f" % self.assembly_ue_total)
        col2_lines.append("_____________________")
        col2_lines.append("Total assemblage: %.2f $" % self.assembly_cost)
        col2_lines.append("Par panneau: %.2f $" % self.assembly_cost_per_panel)
        col2_lines.append("")
        col2_lines.append("(Estimation R&D ±20%)")
        col2_lines.append("")
        import os
        log_path = os.path.join(os.path.expanduser("~"), "assembly_debug.txt")
        col2_lines.append("Log: %s" % log_path)
        
        self.txt_mainoeuvre.Text = "\r\n".join(col2_lines)
        
        # === COLONNE 3: COUTS ===
        col3_lines = []
        
        # Sous-total matériaux raw (panneaux + edges)
        subtotal_materiaux_raw = total_material_cost + edge_cost_total
        # Sous-total matériaux avec perte
        subtotal_materiaux_avec_perte = subtotal_materiaux_raw + waste_cost
        
        col3_lines.append("MATERIAUX (raw):")
        col3_lines.append("  Panneaux: %.2f $" % total_material_cost)
        if edge_cost_total > 0:
            col3_lines.append("  Bandes de chant: %.2f $" % edge_cost_total)
        col3_lines.append("  Sous-total raw: %.2f $" % subtotal_materiaux_raw)
        col3_lines.append("  Perte (%d%%): %.2f $" % (int(self.waste_factor * 100), waste_cost))
        col3_lines.append("  Sous-total materiaux: %.2f $" % subtotal_materiaux_avec_perte)
        col3_lines.append("")
        col3_lines.append("Usinage: %.2f $" % total_machining_cost)
        col3_lines.append("Assemblage: %.2f $" % self.assembly_cost)
        col3_lines.append("_____________________")
        col3_lines.append("SOUS-TOTAL: %.2f $" % subtotal)
        if self.profit_margin > 0:
            col3_lines.append("Marge (%d%%): %.2f $" % (int(self.profit_margin * 100), margin_cost))
            col3_lines.append("_____________________")
            col3_lines.append("TOTAL FINAL: %.2f $" % total_with_margin)
        else:
            col3_lines.append("TOTAL: %.2f $" % subtotal)
        
        if materials_without_price > 0:
            col3_lines.append("")
            col3_lines.append("! %d materiau(x) sans prix" % materials_without_price)
        
        self.txt_couts.Text = "\r\n".join(col3_lines)

    def setup_sorting(self):
        """Configure le tri personnalise pour les colonnes numeriques"""
        self.grid.SortCompare += self.on_sort_compare
        
    def on_sort_compare(self, sender, e):
        """Gestionnaire de tri personnalise pour les colonnes numeriques"""
        try:
            col_name = self.grid.Columns[e.Column].HeaderText
            
            if col_name in ["Epaisseur 3D", "Poids lb", "Cout Mat.$", "Cout Usin.$"]:
                val1_str = str(e.CellValue1 or "0")
                val2_str = str(e.CellValue2 or "0")
                
                if "(" in val1_str:
                    val1_str = val1_str.split("(")[0].strip()
                if "(" in val2_str:
                    val2_str = val2_str.split("(")[0].strip()
                
                try:
                    val1 = float(val1_str.replace(",", "."))
                    val2 = float(val2_str.replace(",", "."))
                    
                    if val1 < val2:
                        e.SortResult = -1
                    elif val1 > val2:
                        e.SortResult = 1
                    else:
                        e.SortResult = 0
                    e.Handled = True
                    return
                except:
                    pass
            
            elif col_name == "Quantite":
                val1_str = str(e.CellValue1 or "0")
                val2_str = str(e.CellValue2 or "0")
                
                try:
                    import re
                    match1 = re.search(r'(\d+\.?\d*)', val1_str)
                    match2 = re.search(r'(\d+\.?\d*)', val2_str)
                    
                    if match1 and match2:
                        val1 = float(match1.group(1))
                        val2 = float(match2.group(1))
                        
                        if val1 < val2:
                            e.SortResult = -1
                        elif val1 > val2:
                            e.SortResult = 1
                        else:
                            e.SortResult = 0
                        e.Handled = True
                        return
                except:
                    pass
            
            e.SortResult = System.String.Compare(
                str(e.CellValue1 or ""), 
                str(e.CellValue2 or "")
            )
            e.Handled = True
            
        except Exception:
            e.Handled = False
        
    def load_pricing(self):
        self.materials_grid_data = []
        self.pricing = {}
        if os.path.exists(PRICING_FILE):
            try:
                with open(PRICING_FILE, 'r') as f:
                    reader = csv.reader(f, delimiter=';')
                    for row in reader:
                        if len(row) >= 4:
                            mat, fin, ep, prix = row[0:4]
                            type_vente = row[4] if len(row) > 4 else "pi2"
                            poids_str = row[5] if len(row) > 5 else ""
                            cat = row[6] if len(row) > 6 else ""
                            try:
                                epf = float(ep)
                                prixf = float(prix)
                            except:
                                continue
                            try:
                                poidsf = float(poids_str) if poids_str not in (None, "") else 0.0
                            except:
                                poidsf = 0.0
                            self.pricing[(mat, fin, round(epf,3))] = (prixf, type_vente, poidsf)
                            self.materials_grid_data.append([mat, fin, ep, prix, type_vente, poids_str, cat])
            except Exception as ex:
                WinForms.MessageBox.Show("Erreur lors du chargement des prix :\n%s" % str(ex))
        
        if not self.pricing:
            for mat in DEFAULT_PRICES:
                for fin in DEFAULT_FINISHES.get(mat, ["STD"]):
                    if mat == "Melamine":
                        ep = 0.75
                    elif mat in ["Cote tiroir", "Bande chant"]:
                        ep = 0.5
                    elif mat == "Bois massif":
                        ep = 1.0
                    else:
                        ep = 1.0

                    prix = DEFAULT_PRICES[mat]
                    if mat in ["Cote tiroir", "Bande chant"]:
                        type_vente = "pied lin."
                    elif mat == "Bois massif":
                        type_vente = "pied-planche"
                    else:
                        type_vente = "pi2"

                    if type_vente == "pi2":
                        poids_unit = get_weight_per_sqft(ep)
                        poids_str = "%.2f" % poids_unit
                    elif type_vente == "pied-planche":
                        poids_unit = 34.0
                        poids_str = "%.2f" % poids_unit
                    else:
                        poids_unit = 0.0
                        poids_str = ""

                    self.pricing[(mat, fin, round(ep,3))] = (prix, type_vente, poids_unit)
                    cat_key = MATERIAL_CATEGORIES.get(mat, "autres")
                    cat_value = CATEGORY_LABELS.get(cat_key, cat_key).upper()
                    self.materials_grid_data.append([mat, fin, str(ep), str(prix), type_vente, poids_str, cat_value])

    def save_pricing(self):
        try:
            with open(PRICING_FILE, 'w') as f:
                writer = csv.writer(f, delimiter=';')
                for row in self.material_grid.Rows:
                    if getattr(row, 'Tag', None) == "header":
                        continue
                    if row.IsNewRow:
                        continue
                    try:
                        mat = row.Cells[0].Value or ""
                        fin = row.Cells[1].Value or ""
                        cat = row.Cells[2].Value or "AUTRES"
                        ep = row.Cells[3].Value or ""
                        prix = row.Cells[4].Value or ""
                        type_vente = row.Cells[5].Value or "pi2"
                        poids = row.Cells[6].Value or ""
                        if mat and fin and ep and prix:
                            writer.writerow([mat, fin, ep, prix, type_vente, poids, cat])
                    except Exception:
                        pass
        except Exception as ex:
            WinForms.MessageBox.Show("Erreur  l'enregistrement :\n%s" % str(ex))

    def create_form(self):
        form = WinForms.Form()
        # INDICATEUR VERSION - Afficher paramètres chargés
        thresholds = ASSEMBLY_CONFIG['complexity_thresholds']
        base_ue = ASSEMBLY_CONFIG['base_ue'][('small', 'medium')]
        form.Text = "Analyse du Meuble - V11_RECALIBRATED [Seuils: %.2f/%.2f | UE: %.2f]" % (
            thresholds['simple'], thresholds['medium'], base_ue
        )
        form.Width, form.Height = 1200, 750
        screen = WinForms.Screen.PrimaryScreen.WorkingArea
        form.StartPosition = WinForms.FormStartPosition.Manual
        form.Location = System.Drawing.Point(
            screen.Width - form.Width - 20,
            (screen.Height - form.Height) // 2
        )
        form.TopMost = True
        form.ShowInTaskbar = True
        form.MinimizeBox = True
        form.MaximizeBox = True
        form.FormClosed += self.on_form_closed

        tabs = WinForms.TabControl()
        tabs.Dock = WinForms.DockStyle.Fill
        self.tabs = tabs
        
        self.analyze_tab = self.create_analyze_tab()
        self.materials_tab = self.create_materials_tab()
        self.machining_tab = self.create_machining_tab()
        self.summary_tab = self.create_summary_tab()
        
        tabs.TabPages.Add(self.analyze_tab)
        tabs.TabPages.Add(self.materials_tab)
        tabs.TabPages.Add(self.machining_tab)
        tabs.TabPages.Add(self.summary_tab)
        
        form.Controls.Add(tabs)
        return form

    def on_form_closed(self, sender, e):
        global _panel_analyzer_instance
        if self.timer:
            self.timer.Stop()
            self.timer.Dispose()
        _panel_analyzer_instance = None# PARTIE 2/3 - A COLLER APRS LA PARTIE 1
    
    def create_analyze_tab(self):
        import System
        page = WinForms.TabPage()
        page.Text = "Analyse"

        main_container = WinForms.Panel()
        main_container.Dock = WinForms.DockStyle.Fill

        self.grid = WinForms.DataGridView()
        self.grid.DataError += self.on_grid_data_error
        self.grid.Dock = WinForms.DockStyle.Fill
        self.grid.AutoSizeColumnsMode = WinForms.DataGridViewAutoSizeColumnsMode.Fill
        self.grid.AllowUserToAddRows = False
        self.grid.RowHeadersVisible = True
        self.grid.BackgroundColor = System.Drawing.Color.White
        self.grid.SelectionMode = WinForms.DataGridViewSelectionMode.FullRowSelect
        self.grid.MultiSelect = True
        self.grid.ReadOnly = False
        self.grid.AlternatingRowsDefaultCellStyle.BackColor = System.Drawing.Color.FromArgb(245, 245, 245)
        self.grid.DefaultCellStyle.WrapMode = getattr(WinForms.DataGridViewTriState, "True")
        self.grid.AutoSizeRowsMode = WinForms.DataGridViewAutoSizeRowsMode.AllCells
        self.grid.RowTemplate.Height = 38

        columns = [
            ("Nom", 100),
            ("Epaisseur 3D", 80),
            ("Dimensions", 120),
            ("Quantite", 80),
            ("Poids lb", 65),
            ("Cout Mat.$", 75),
            ("Usinage", 120),
            ("Cout Usin.$", 75),
            ("Cout Edge.$", 75),
            ("Edge pi.lin.", 75),
            ("Materiau", 100),
            ("Finition", 80)
        ]
        
        for idx, (header, width) in enumerate(columns):
            col = WinForms.DataGridViewTextBoxColumn()
            col.HeaderText = header
            col.ReadOnly = True
            col.Width = width
            if header == "Dimensions":
                col.SortMode = WinForms.DataGridViewColumnSortMode.NotSortable
            else:
                col.SortMode = WinForms.DataGridViewColumnSortMode.Automatic
            if "Cout" in header or "Surface" in header or "Poids" in header:
                col.DefaultCellStyle.Alignment = WinForms.DataGridViewContentAlignment.MiddleRight
            self.grid.Columns.Add(col)

        id_col = WinForms.DataGridViewTextBoxColumn()
        id_col.Name = "RhinoObjectID"
        id_col.Visible = False
        self.grid.Columns.Add(id_col)

        for edge_header in ["W1", "W2", "L1", "L2"]:
            chk_col = WinForms.DataGridViewCheckBoxColumn()
            chk_col.HeaderText = edge_header
            chk_col.Width = 40
            chk_col.ReadOnly = False
            chk_col.ThreeState = False
            chk_col.SortMode = WinForms.DataGridViewColumnSortMode.NotSortable
            self.grid.Columns.Add(chk_col)
            
        ep_col = WinForms.DataGridViewComboBoxColumn()
        ep_col.HeaderText = "Ep. chant"
        ep_col.Items.AddRange(Array[Object](["--", "1 mm", "1.5 mm", "2.5 mm"]))
        ep_col.Width = 70
        ep_col.ReadOnly = False
        self.grid.Columns.Add(ep_col)
        ep_col.SortMode = WinForms.DataGridViewColumnSortMode.NotSortable

        self.setup_sorting()

        self.grid.CurrentCellDirtyStateChanged += self.on_grid_current_cell_dirty_state_changed
        self.grid.CellValueChanged += self.on_edge_checkbox_changed
        self.grid.SelectionChanged += self.select_rhino_object_from_grid
        main_container.Controls.Add(self.grid)

        ctrl_panel = WinForms.Panel()
        ctrl_panel.Height = 110
        ctrl_panel.Dock = WinForms.DockStyle.Bottom
        ctrl_panel.BackColor = System.Drawing.Color.FromArgb(240, 240, 240)

        assign_group = WinForms.GroupBox()
        assign_group.Text = "Assignation rapide (attributs seulement - ne modifie pas la geometrie 3D)"
        assign_group.Dock = WinForms.DockStyle.Fill
        assign_group.Padding = WinForms.Padding(5)

        flow = WinForms.FlowLayoutPanel()
        flow.Dock = WinForms.DockStyle.Fill
        flow.WrapContents = True

        lbl_ep = WinForms.Label()
        lbl_ep.Text = "Epaisseur\n(attribut):"
        lbl_ep.AutoSize = True
        lbl_ep.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        lbl_ep.Width = 65
        flow.Controls.Add(lbl_ep)
        
        self.cmb_thickness = WinForms.ComboBox()
        self.cmb_thickness.DropDownStyle = WinForms.ComboBoxStyle.DropDown
        self.cmb_thickness.Items.AddRange(Array[Object](THICKNESS_LIST))
        self.cmb_thickness.Items.Add("0.5")
        self.cmb_thickness.Items.Add("0.205")
        self.cmb_thickness.SelectedIndex = 1
        self.cmb_thickness.Width = 70
        flow.Controls.Add(self.cmb_thickness)

        lbl_mat = WinForms.Label()
        lbl_mat.Text = "Materiau:"
        lbl_mat.AutoSize = True
        lbl_mat.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        lbl_mat.Width = 60
        flow.Controls.Add(lbl_mat)
        
        self.cmb_material = WinForms.ComboBox()
        self.cmb_material.DropDownStyle = WinForms.ComboBoxStyle.DropDown
        self.cmb_material.AutoCompleteMode = WinForms.AutoCompleteMode.SuggestAppend
        self.cmb_material.AutoCompleteSource = WinForms.AutoCompleteSource.ListItems
        self.cmb_material.Items.AddRange(Array[Object](MATERIALS_LIST))
        self.cmb_material.Width = 120
        self.cmb_material.SelectedIndexChanged += self.on_material_changed
        self.cmb_material.TextChanged += self.on_material_changed
        flow.Controls.Add(self.cmb_material)

        lbl_fin = WinForms.Label()
        lbl_fin.Text = "Finition:"
        lbl_fin.AutoSize = True
        lbl_fin.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        lbl_fin.Width = 50
        flow.Controls.Add(lbl_fin)
        
        self.cmb_finish = WinForms.ComboBox()
        self.cmb_finish.DropDownStyle = WinForms.ComboBoxStyle.DropDown
        self.cmb_finish.AutoCompleteMode = WinForms.AutoCompleteMode.SuggestAppend
        self.cmb_finish.AutoCompleteSource = WinForms.AutoCompleteSource.ListItems
        self.cmb_finish.Width = 100
        flow.Controls.Add(self.cmb_finish)

        lbl_mach = WinForms.Label()
        lbl_mach.Text = "Usinage:"
        lbl_mach.AutoSize = True
        lbl_mach.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        lbl_mach.Width = 55
        flow.Controls.Add(lbl_mach)
        
        self.cmb_machining = WinForms.ComboBox()
        self.cmb_machining.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        self.cmb_machining.Items.AddRange(Array[Object](list(MACHINING_TYPES.keys())))
        self.cmb_machining.SelectedIndex = 0
        self.cmb_machining.Width = 140
        flow.Controls.Add(self.cmb_machining)

        btn_assign = WinForms.Button()
        btn_assign.Text = "Assigner attributs"
        btn_assign.Width = 120
        btn_assign.Height = 30
        btn_assign.BackColor = System.Drawing.Color.LightGreen
        btn_assign.Click += self.assign_all_to_selected
        flow.Controls.Add(btn_assign)

        lbl_edge_thick = WinForms.Label()
        lbl_edge_thick.Text = "Ep. chant:"
        lbl_edge_thick.AutoSize = True
        lbl_edge_thick.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        lbl_edge_thick.Width = 70
        flow.Controls.Add(lbl_edge_thick)

        self.cmb_edge_thickness = WinForms.ComboBox()
        self.cmb_edge_thickness.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        self.cmb_edge_thickness.Items.AddRange(Array[Object](["--", "1 mm", "1.5 mm", "2.5 mm"]))
        self.cmb_edge_thickness.SelectedIndex = 0
        self.cmb_edge_thickness.Width = 80
        flow.Controls.Add(self.cmb_edge_thickness)

        btn_assign_edge = WinForms.Button()
        btn_assign_edge.Text = "Assigner chant"
        btn_assign_edge.Width = 110
        btn_assign_edge.Height = 30
        btn_assign_edge.BackColor = System.Drawing.Color.LightGreen
        btn_assign_edge.Click += self.assign_edge_thickness
        flow.Controls.Add(btn_assign_edge)

        lbl_edges = WinForms.Label()
        lbl_edges.Text = "Chants:"
        lbl_edges.AutoSize = True
        lbl_edges.TextAlign = System.Drawing.ContentAlignment.MiddleRight
        lbl_edges.Width = 55
        flow.Controls.Add(lbl_edges)
        
        self.chk_w1_pattern = WinForms.CheckBox()
        self.chk_w1_pattern.Text = "W1"
        self.chk_w1_pattern.Checked = True
        flow.Controls.Add(self.chk_w1_pattern)

        self.chk_w2_pattern = WinForms.CheckBox()
        self.chk_w2_pattern.Text = "W2"
        self.chk_w2_pattern.Checked = True
        flow.Controls.Add(self.chk_w2_pattern)

        self.chk_l1_pattern = WinForms.CheckBox()
        self.chk_l1_pattern.Text = "L1"
        self.chk_l1_pattern.Checked = True
        flow.Controls.Add(self.chk_l1_pattern)

        self.chk_l2_pattern = WinForms.CheckBox()
        self.chk_l2_pattern.Text = "L2"
        self.chk_l2_pattern.Checked = True
        flow.Controls.Add(self.chk_l2_pattern)

        btn_assign_edges = WinForms.Button()
        btn_assign_edges.Text = "Assigner bords"
        btn_assign_edges.Width = 110
        btn_assign_edges.Height = 30
        btn_assign_edges.BackColor = System.Drawing.Color.LightGreen
        btn_assign_edges.Click += self.assign_edge_pattern
        flow.Controls.Add(btn_assign_edges)

        assign_group.Controls.Add(flow)
        ctrl_panel.Controls.Add(assign_group)

        btn_panel = WinForms.FlowLayoutPanel()
        btn_panel.Dock = WinForms.DockStyle.Bottom
        btn_panel.Height = 35
        btn_panel.BackColor = System.Drawing.Color.FromArgb(230, 230, 230)

        btn_sel_all = WinForms.Button()
        btn_sel_all.Text = "Tout selectionner"
        btn_sel_all.Width = 140
        btn_sel_all.Click += self.select_all
        btn_panel.Controls.Add(btn_sel_all)

        btn_unsel_all = WinForms.Button()
        btn_unsel_all.Text = "Tout deselectionner"
        btn_unsel_all.Width = 150
        btn_unsel_all.Click += self.unselect_all
        btn_panel.Controls.Add(btn_unsel_all)

        btn_sel_th = WinForms.Button()
        btn_sel_th.Text = "Selection par epaisseur"
        btn_sel_th.Width = 180
        btn_sel_th.Click += self.select_by_thickness
        btn_panel.Controls.Add(btn_sel_th)
        
        btn_sel_mat = WinForms.Button()
        btn_sel_mat.Text = "Selection par materiau"
        btn_sel_mat.Width = 180
        btn_sel_mat.Click += self.select_by_material
        btn_panel.Controls.Add(btn_sel_mat)

        btn_sel_finish = WinForms.Button()
        btn_sel_finish.Text = "Selection par finition"
        btn_sel_finish.Width = 180
        btn_sel_finish.Click += self.select_by_finish
        btn_panel.Controls.Add(btn_sel_finish)

        btn_sel_mach = WinForms.Button()
        btn_sel_mach.Text = "Selection par usinage"
        btn_sel_mach.Width = 180
        btn_sel_mach.Click += self.select_by_machining
        btn_panel.Controls.Add(btn_sel_mach)
        
        btns = WinForms.FlowLayoutPanel()
        btns.Dock = WinForms.DockStyle.Bottom
        btns.Height = 35
        btns.BackColor = System.Drawing.Color.FromArgb(220, 220, 220)
        
        self.btn_refresh = WinForms.Button()
        self.btn_refresh.Text = "Rafraichir"
        self.btn_refresh.Width = 100
        self.btn_refresh.Click += self.update_analysis
        btns.Controls.Add(self.btn_refresh)
        
        b_sel = WinForms.Button()
        b_sel.Text = "Nouvelle selection"
        b_sel.Width = 140
        b_sel.Click += self.new_selection
        btns.Controls.Add(b_sel)


        b_export = WinForms.Button()
        b_export.Text = "Exporter CSV"
        b_export.Width = 110
        b_export.Click += self.export_csv
        btns.Controls.Add(b_export)

        b_adjust_waste = WinForms.Button()
        b_adjust_waste.Text = "Ajuster % perte"
        b_adjust_waste.Width = 120
        b_adjust_waste.Click += self.adjust_waste_factor
        btns.Controls.Add(b_adjust_waste)

        # Contrle de marge bnficiaire directement dans le panneau
        lbl_margin = WinForms.Label()
        lbl_margin.Text = "Marge %:"
        lbl_margin.AutoSize = True
        lbl_margin.Padding = WinForms.Padding(10, 6, 0, 0)
        btns.Controls.Add(lbl_margin)

        self.txt_margin = WinForms.TextBox()
        self.txt_margin.Width = 40
        try:
            self.txt_margin.Text = str(int(self.profit_margin * 100.0))
        except:
            self.txt_margin.Text = "0"
        btns.Controls.Add(self.txt_margin)

        b_adjust_margin = WinForms.Button()
        b_adjust_margin.Text = "Appliquer marge"
        b_adjust_margin.Width = 120
        b_adjust_margin.Click += self.adjust_profit_margin
        btns.Controls.Add(b_adjust_margin)

        # ========== PANNEAU INFERIEUR - 3 COLONNES ==========
        bottom_panel = WinForms.Panel()
        bottom_panel.Dock = WinForms.DockStyle.Bottom
        bottom_panel.Height = 150
        bottom_panel.BackColor = System.Drawing.Color.FromArgb(200, 200, 200)


        # Colonne 1: PANNEAUX (pi)
        self.panel_col1 = WinForms.GroupBox()
        self.panel_col1.Text = "PANNEAUX (pi2)"
        self.panel_col1.Dock = WinForms.DockStyle.Left
        self.panel_col1.Width = 400
        self.panel_col1.Padding = WinForms.Padding(5)
        
        self.txt_panneaux = WinForms.TextBox()
        self.txt_panneaux.Multiline = True
        self.txt_panneaux.ReadOnly = True
        self.txt_panneaux.Dock = WinForms.DockStyle.Fill
        self.txt_panneaux.ScrollBars = WinForms.ScrollBars.Vertical
        self.txt_panneaux.Font = System.Drawing.Font("Consolas", 8)
        self.txt_panneaux.BackColor = System.Drawing.Color.White
        self.panel_col1.Controls.Add(self.txt_panneaux)
        
        # Colonne 2: MAIN D'ŒUVRE (assemblage)
        self.panel_col2 = WinForms.GroupBox()
        self.panel_col2.Text = "MAIN D'OEUVRE (assemblage)"
        self.panel_col2.Dock = WinForms.DockStyle.Left
        self.panel_col2.Width = 350
        self.panel_col2.Padding = WinForms.Padding(5)
        
        # Panel contrôle équipe en bas
        team_control_panel = WinForms.Panel()
        team_control_panel.Dock = WinForms.DockStyle.Bottom
        team_control_panel.Height = 60
        team_control_panel.BackColor = System.Drawing.Color.FromArgb(230, 240, 255)
        
        lbl_team = WinForms.Label()
        lbl_team.Text = "Taille équipe:"
        lbl_team.Location = System.Drawing.Point(10, 10)
        lbl_team.AutoSize = True
        team_control_panel.Controls.Add(lbl_team)
        
        self.cmb_team_size = WinForms.ComboBox()
        self.cmb_team_size.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        self.cmb_team_size.Items.AddRange(Array[Object](["9", "12", "15", "17"]))
        self.cmb_team_size.SelectedIndex = 1  # 12 par défaut
        self.cmb_team_size.Location = System.Drawing.Point(110, 8)
        self.cmb_team_size.Width = 60
        self.cmb_team_size.SelectedIndexChanged += self.on_team_size_changed
        team_control_panel.Controls.Add(self.cmb_team_size)
        
        lbl_pers = WinForms.Label()
        lbl_pers.Text = "personnes"
        lbl_pers.Location = System.Drawing.Point(180, 10)
        lbl_pers.AutoSize = True
        team_control_panel.Controls.Add(lbl_pers)
        
        # NOUVEAU: Contrôle UE manuel
        lbl_ue = WinForms.Label()
        lbl_ue.Text = "UE:"
        lbl_ue.Location = System.Drawing.Point(270, 10)
        lbl_ue.AutoSize = True
        team_control_panel.Controls.Add(lbl_ue)
        
        self.txt_ue_manual = WinForms.TextBox()
        self.txt_ue_manual.Location = System.Drawing.Point(310, 8)
        self.txt_ue_manual.Width = 60
        self.txt_ue_manual.TextAlign = WinForms.HorizontalAlignment.Center
        self.txt_ue_manual.Font = System.Drawing.Font("Arial", 9, System.Drawing.FontStyle.Bold)
        team_control_panel.Controls.Add(self.txt_ue_manual)
        
        btn_apply_ue = WinForms.Button()
        btn_apply_ue.Text = "Appliquer UE"
        btn_apply_ue.Location = System.Drawing.Point(380, 6)
        btn_apply_ue.Width = 100
        btn_apply_ue.Height = 23
        btn_apply_ue.Click += self.on_ue_manual_apply
        team_control_panel.Controls.Add(btn_apply_ue)
        
        btn_reset_ue = WinForms.Button()
        btn_reset_ue.Text = "Auto UE"
        btn_reset_ue.Location = System.Drawing.Point(490, 6)
        btn_reset_ue.Width = 70
        btn_reset_ue.Height = 23
        btn_reset_ue.Click += self.on_ue_reset_auto
        team_control_panel.Controls.Add(btn_reset_ue)
        
        btn_recalc = WinForms.Button()
        btn_recalc.Text = "Recalculer"
        btn_recalc.Location = System.Drawing.Point(10, 32)
        btn_recalc.Width = 100
        btn_recalc.Height = 23
        btn_recalc.Click += self.recalculate_assembly
        team_control_panel.Controls.Add(btn_recalc)
        
        self.panel_col2.Controls.Add(team_control_panel)
        
        # TextBox info au-dessus
        self.txt_mainoeuvre = WinForms.TextBox()
        self.txt_mainoeuvre.Multiline = True
        self.txt_mainoeuvre.ReadOnly = True
        self.txt_mainoeuvre.Dock = WinForms.DockStyle.Fill
        self.txt_mainoeuvre.ScrollBars = WinForms.ScrollBars.Vertical
        self.txt_mainoeuvre.Font = System.Drawing.Font("Consolas", 8)
        self.txt_mainoeuvre.BackColor = System.Drawing.Color.White
        self.panel_col2.Controls.Add(self.txt_mainoeuvre)
        
        # Colonne 3: INFORMATIONS + COTS
        self.panel_col3 = WinForms.GroupBox()
        self.panel_col3.Text = "COUTS"
        self.panel_col3.Dock = WinForms.DockStyle.Fill
        self.panel_col3.Padding = WinForms.Padding(5)
        
        self.txt_couts = WinForms.TextBox()
        self.txt_couts.Multiline = True
        self.txt_couts.ReadOnly = True
        self.txt_couts.Dock = WinForms.DockStyle.Fill
        self.txt_couts.ScrollBars = WinForms.ScrollBars.Vertical
        self.txt_couts.Font = System.Drawing.Font("Consolas", 9, System.Drawing.FontStyle.Bold)
        self.txt_couts.ForeColor = System.Drawing.Color.DarkBlue
        self.txt_couts.BackColor = System.Drawing.Color.FromArgb(240, 255, 240)
        self.panel_col3.Controls.Add(self.txt_couts)
        
        bottom_panel.Controls.Add(self.panel_col3)
        bottom_panel.Controls.Add(self.panel_col2)
        bottom_panel.Controls.Add(self.panel_col1)
        
        legend_label = WinForms.Label()
        legend_label.Text = "⚠ = Prix non trouve  ⚡ = Epaisseur assignee <> 3D"
        legend_label.Dock = WinForms.DockStyle.Bottom
        legend_label.Height = 18
        legend_label.Font = System.Drawing.Font("Arial", 8)
        legend_label.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        legend_label.Padding = WinForms.Padding(5, 0, 0, 0)
        bottom_panel.Controls.Add(legend_label)

        # Splitter pour rendre le panneau resizable
        splitter = WinForms.Splitter()
        splitter.Dock = WinForms.DockStyle.Bottom
        splitter.Height = 4
        splitter.BackColor = System.Drawing.Color.DarkGray
        splitter.Cursor = WinForms.Cursors.HSplit

        page.Controls.Add(main_container)
        page.Controls.Add(ctrl_panel)
        page.Controls.Add(btn_panel)
        page.Controls.Add(btns)
        page.Controls.Add(splitter)
        page.Controls.Add(bottom_panel)
        
        self.refresh_finish_and_materials()
        return page

    def on_grid_data_error(self, sender, e):
        try:
            e.ThrowException = False
        except:
            pass# PARTIE 3/3 - FINALE - A COLLER APRS LA PARTIE 2
    
    def create_materials_tab(self):
        page = WinForms.TabPage()
        page.Text = "Materiaux"

        self.material_grid = WinForms.DataGridView()
        self.material_grid.Dock = WinForms.DockStyle.Fill
        self.material_grid.AutoSizeColumnsMode = WinForms.DataGridViewAutoSizeColumnsMode.AllCells
        self.material_grid.AllowUserToAddRows = True
        self.material_grid.BackgroundColor = System.Drawing.Color.White
        self.material_grid.SelectionMode = WinForms.DataGridViewSelectionMode.FullRowSelect

        mat_col = WinForms.DataGridViewTextBoxColumn()
        mat_col.HeaderText = "Materiau"
        mat_col.Width = 150
        self.material_grid.Columns.Add(mat_col)

        fin_col = WinForms.DataGridViewTextBoxColumn()
        fin_col.HeaderText = "Finition"
        fin_col.Width = 120
        self.material_grid.Columns.Add(fin_col)

        cat_col = WinForms.DataGridViewComboBoxColumn()
        cat_col.HeaderText = "Categorie"
        cat_col.Width = 120
        cat_col.Items.AddRange(Array[Object](["PANNEAUX", "EDGES", "QUINCAILLERIE", "AUTRES"]))
        cat_col.ReadOnly = False
        self.material_grid.Columns.Add(cat_col)

        ep_col = WinForms.DataGridViewTextBoxColumn()
        ep_col.HeaderText = "Epaisseur"
        ep_col.Width = 90
        self.material_grid.Columns.Add(ep_col)

        price_col = WinForms.DataGridViewTextBoxColumn()
        price_col.HeaderText = "Prix unitaire"
        price_col.Width = 90
        price_col.DefaultCellStyle.Format = "F2"
        self.material_grid.Columns.Add(price_col)
        
        type_col = WinForms.DataGridViewComboBoxColumn()
        type_col.HeaderText = "Vendu au"
        type_col.Items.AddRange(Array[Object](["pi2", "pied lin.", "pied-planche", "unite"]))
        type_col.Width = 90
        self.material_grid.Columns.Add(type_col)

        wt_col = WinForms.DataGridViewTextBoxColumn()
        wt_col.HeaderText = "Poids/unit."
        wt_col.Width = 90
        wt_col.DefaultCellStyle.Format = "F2"
        self.material_grid.Columns.Add(wt_col)

        sheet_col = WinForms.DataGridViewTextBoxColumn()
        sheet_col.HeaderText = "Prix etendu"
        sheet_col.ReadOnly = True
        sheet_col.Width = 110
        sheet_col.DefaultCellStyle.Format = "F2"
        sheet_col.DefaultCellStyle.BackColor = System.Drawing.Color.LightGray
        self.material_grid.Columns.Add(sheet_col)

        cat_rows = {cat: [] for cat in CATEGORY_ORDER}
        cat_rows["autres"] = []
        for row_data in self.materials_grid_data:
            mat = row_data[0]
            fin = row_data[1]
            ep = row_data[2]
            prix = row_data[3]
            type_vente = row_data[4] if len(row_data) > 4 else "pi"
            poids = row_data[5] if len(row_data) > 5 else ""
            cat_label = row_data[6] if len(row_data) > 6 else ""

            try:
                prix_float = float(prix)
                if type_vente == "pi2":
                    prix_calc = prix_float * 32
                    prix_affiche = "%.2f" % prix_calc
                elif type_vente == "pied lin.":
                    prix_calc = prix_float * 8
                    prix_affiche = "%.2f $/8pi" % prix_calc
                elif type_vente == "pied-planche":
                    prix_affiche = "%.2f $/pi.pl." % prix_float
                else:
                    prix_affiche = "%.2f $/un" % prix_float
            except:
                prix_affiche = "0.00"

            display_cat = cat_label or CATEGORY_LABELS.get(MATERIAL_CATEGORIES.get(mat, "autres"), "AUTRES").upper()
            display_data = [mat, fin, display_cat, ep, prix, type_vente, poids, prix_affiche]
            cat_label_to_key = {v.upper(): k for k, v in CATEGORY_LABELS.items()}
            cat_key = cat_label_to_key.get(display_cat.upper(), "autres")
            if cat_key not in cat_rows:
                cat_rows[cat_key] = []
            cat_rows[cat_key].append(display_data)

        for cat in CATEGORY_ORDER:
            rows_in_cat = cat_rows.get(cat, [])
            if not rows_in_cat:
                continue
            header_idx = self.material_grid.Rows.Add()
            header_row = self.material_grid.Rows[header_idx]
            header_label = CATEGORY_LABELS.get(cat, cat).upper()
            header_row.Cells[0].Value = "---- %s ----" % header_label
            for c in range(self.material_grid.Columns.Count):
                header_row.Cells[c].Style.BackColor = System.Drawing.Color.FromArgb(220, 220, 220)
                header_row.Cells[c].Style.ForeColor = System.Drawing.Color.Black
                header_row.Cells[c].Style.Font = System.Drawing.Font("Arial", 9, System.Drawing.FontStyle.Bold)
            header_row.ReadOnly = True
            header_row.Tag = "header"
            for disp in rows_in_cat:
                self.material_grid.Rows.Add(Array[Object](disp))

        self.material_grid.DataError += lambda s, e: None
        self.material_grid.UserAddedRow += self.default_new_row
        self.material_grid.CellValueChanged += self.mat_changed
        self.material_grid.CurrentCellDirtyStateChanged += lambda s, e: (
            self.material_grid.CommitEdit(WinForms.DataGridViewDataErrorContexts.Commit)
            if self.material_grid.IsCurrentCellDirty else None)

        page.Controls.Add(self.material_grid)

        pnl = WinForms.FlowLayoutPanel()
        pnl.Dock = WinForms.DockStyle.Bottom
        pnl.Height = 45
        pnl.BackColor = System.Drawing.Color.FromArgb(240, 240, 240)
        
        btn_add = WinForms.Button()
        btn_add.Text = "Nouvelle matiere"
        btn_add.Width = 120
        btn_add.Height = 30
        btn_add.Click += self.add_new_material
        pnl.Controls.Add(btn_add)
        
        btn_dup = WinForms.Button()
        btn_dup.Text = "Dupliquer selection"
        btn_dup.Width = 130
        btn_dup.Height = 30
        btn_dup.Click += self.duplicate_material
        pnl.Controls.Add(btn_dup)
        
        btn_del = WinForms.Button()
        btn_del.Text = "Supprimer ligne"
        btn_del.Width = 110
        btn_del.Height = 30
        btn_del.Click += self.delete_material
        pnl.Controls.Add(btn_del)
        
        b_save = WinForms.Button()
        b_save.Text = "Enregistrer les prix"
        b_save.Width = 130
        b_save.Height = 30
        b_save.BackColor = System.Drawing.Color.LightGreen
        b_save.Font = System.Drawing.Font("Arial", 9, System.Drawing.FontStyle.Bold)
        b_save.Click += self.save_material_pricing
        pnl.Controls.Add(b_save)
        
        help_label = WinForms.Label()
        help_label.Text = (" Entrez des noms personnalises  Pour cotes de tiroir: utilisez 'pied lin.'  " +
                          "Pour bandes de chant: creez des materiaux avec type 'pied lin.'")
        help_label.AutoSize = True
        help_label.Padding = WinForms.Padding(10, 0, 0, 0)
        pnl.Controls.Add(help_label)
        
        page.Controls.Add(pnl)
        return page

    def create_machining_tab(self):
        page = WinForms.TabPage()
        page.Text = "Couts d'usinage"

        main_panel = WinForms.Panel()
        main_panel.Dock = WinForms.DockStyle.Fill

        title_label = WinForms.Label()
        title_label.Text = "Tarifs d'usinage par panneau"
        title_label.Dock = WinForms.DockStyle.Top
        title_label.Height = 35
        title_label.Font = System.Drawing.Font("Arial", 11, System.Drawing.FontStyle.Bold)
        title_label.TextAlign = System.Drawing.ContentAlignment.MiddleCenter
        title_label.BackColor = System.Drawing.Color.LightBlue
        title_label.ForeColor = System.Drawing.Color.DarkBlue
        main_panel.Controls.Add(title_label)
        
        grid_panel = WinForms.Panel()
        grid_panel.Dock = WinForms.DockStyle.Top
        grid_panel.Height = 200
        
        self.machining_grid = WinForms.DataGridView()
        self.machining_grid.Dock = WinForms.DockStyle.Fill
        self.machining_grid.AutoSizeColumnsMode = WinForms.DataGridViewAutoSizeColumnsMode.Fill
        self.machining_grid.AllowUserToAddRows = False
        self.machining_grid.AllowUserToDeleteRows = False
        self.machining_grid.BackgroundColor = System.Drawing.Color.White
        self.machining_grid.SelectionMode = WinForms.DataGridViewSelectionMode.FullRowSelect
        self.machining_grid.ReadOnly = True
        self.machining_grid.RowHeadersVisible = False
        self.machining_grid.AlternatingRowsDefaultCellStyle.BackColor = System.Drawing.Color.FromArgb(245, 245, 245)
        
        type_col = WinForms.DataGridViewTextBoxColumn()
        type_col.HeaderText = "Type d'usinage"
        type_col.ReadOnly = True
        type_col.FillWeight = 40
        self.machining_grid.Columns.Add(type_col)
        
        price_col = WinForms.DataGridViewTextBoxColumn()
        price_col.HeaderText = "Prix par panneau"
        price_col.ReadOnly = True
        price_col.DefaultCellStyle.Alignment = WinForms.DataGridViewContentAlignment.MiddleRight
        price_col.FillWeight = 20
        self.machining_grid.Columns.Add(price_col)
        
        desc_col = WinForms.DataGridViewTextBoxColumn()
        desc_col.HeaderText = "Description"
        desc_col.ReadOnly = True
        desc_col.FillWeight = 40
        self.machining_grid.Columns.Add(desc_col)
        
        descriptions = {
            "Non defini": "Aucun usinage defini",
            "Coupe seulement": "Decoupe simple aux dimensions",
            "Coupe et perce": "Decoupe + percages pour quincaillerie",
            "Coupe et edge": "Decoupe + bandes de chant",
            "Coupe perce edge": "Decoupe + percages + bandes de chant"
        }
        
        for mtype, price in MACHINING_TYPES.items():
            row_data = [mtype, "%.2f $" % price, descriptions.get(mtype, "")]
            idx = self.machining_grid.Rows.Add(Array[Object](row_data))
            if mtype == "Non defini":
                self.machining_grid.Rows[idx].DefaultCellStyle.BackColor = System.Drawing.Color.LightYellow
        
        grid_panel.Controls.Add(self.machining_grid)
        main_panel.Controls.Add(grid_panel)

        sep = WinForms.Label()
        sep.Dock = WinForms.DockStyle.Top
        sep.Height = 10
        sep.BackColor = System.Drawing.Color.FromArgb(220, 220, 220)
        main_panel.Controls.Add(sep)

        summary_title = WinForms.Label()
        summary_title.Text = "Resume des couts d'usinage du projet actuel"
        summary_title.Dock = WinForms.DockStyle.Top
        summary_title.Height = 30
        summary_title.Font = System.Drawing.Font("Arial", 10, System.Drawing.FontStyle.Bold)
        summary_title.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        summary_title.BackColor = System.Drawing.Color.LightGreen
        summary_title.Padding = WinForms.Padding(10, 0, 0, 0)
        main_panel.Controls.Add(summary_title)
        
        summary_panel = WinForms.Panel()
        summary_panel.Dock = WinForms.DockStyle.Fill
        summary_panel.Padding = WinForms.Padding(10)
        
        self.machining_summary = WinForms.TextBox()
        self.machining_summary.Multiline = True
        self.machining_summary.ReadOnly = True
        self.machining_summary.Dock = WinForms.DockStyle.Fill
        self.machining_summary.Font = System.Drawing.Font("Consolas", 10)
        self.machining_summary.ScrollBars = WinForms.ScrollBars.Vertical
        self.machining_summary.BackColor = System.Drawing.Color.White
        self.machining_summary.BorderStyle = WinForms.BorderStyle.FixedSingle
        summary_panel.Controls.Add(self.machining_summary)
        
        main_panel.Controls.Add(summary_panel)
        
        btn_panel = WinForms.Panel()
        btn_panel.Height = 45
        btn_panel.Dock = WinForms.DockStyle.Bottom
        btn_panel.BackColor = System.Drawing.Color.FromArgb(240, 240, 240)
        
        btn_refresh = WinForms.Button()
        btn_refresh.Text = "Actualiser le resume"
        btn_refresh.Width = 150
        btn_refresh.Height = 30
        btn_refresh.Location = System.Drawing.Point(10, 7)
        btn_refresh.Click += self.update_machining_summary
        btn_panel.Controls.Add(btn_refresh)
        
        main_panel.Controls.Add(btn_panel)
        
        note_label = WinForms.Label()
        note_label.Text = (" Astuce : Pour assigner un type d'usinage, utilisez le menu deroulant 'Usinage' " +
                          "dans l'onglet Analyse, puis cliquez sur 'Assigner attributs'.")
        note_label.Dock = WinForms.DockStyle.Bottom
        note_label.Height = 40
        note_label.BackColor = System.Drawing.Color.LightYellow
        note_label.Padding = WinForms.Padding(10, 0, 0, 0)
        note_label.TextAlign = System.Drawing.ContentAlignment.MiddleLeft
        main_panel.Controls.Add(note_label)
        
        page.Controls.Add(main_panel)
        return page

    def create_summary_tab(self):
        page = WinForms.TabPage()
        page.Text = "Resume"
        
        self.summary_text = WinForms.RichTextBox()
        self.summary_text.Dock = WinForms.DockStyle.Fill
        self.summary_text.ReadOnly = True
        self.summary_text.Font = System.Drawing.Font("Consolas", 10)
        self.summary_text.BackColor = System.Drawing.Color.White
        
        page.Controls.Add(self.summary_text)
        
        btn_panel = WinForms.FlowLayoutPanel()
        btn_panel.Dock = WinForms.DockStyle.Bottom
        btn_panel.Height = 45
        btn_panel.BackColor = System.Drawing.Color.FromArgb(240, 240, 240)
        
        btn_refresh = WinForms.Button()
        btn_refresh.Text = "Actualiser le resume"
        btn_refresh.Width = 150
        btn_refresh.Height = 30
        btn_refresh.Click += self.update_summary
        btn_panel.Controls.Add(btn_refresh)
        
        btn_copy = WinForms.Button()
        btn_copy.Text = "Copier au presse-papier"
        btn_copy.Width = 160
        btn_copy.Height = 30
        btn_copy.Click += self.copy_summary
        btn_panel.Controls.Add(btn_copy)
        
        btn_cut = WinForms.Button()
        btn_cut.Text = "Liste de coupe (tous)"
        btn_cut.Width = 160
        btn_cut.Height = 30
        btn_cut.Click += self.show_cutlist_all
        btn_panel.Controls.Add(btn_cut)
        
        btn_print = WinForms.Button()
        btn_print.Text = "Exporter HTML"
        btn_print.Width = 110
        btn_print.Height = 30
        btn_print.Click += self.export_html
        btn_panel.Controls.Add(btn_print)
        
        btn_group_txt = WinForms.Button()
        btn_group_txt.Text = "Exporter TXT (coupe groupee)"
        btn_group_txt.Width = 210
        btn_group_txt.Height = 30
        btn_group_txt.Click += self.export_grouped_txt
        btn_panel.Controls.Add(btn_group_txt)
        
        btn_group_pdf = WinForms.Button()
        btn_group_pdf.Text = "Exporter PDF (coupe groupee)"
        btn_group_pdf.Width = 210
        btn_group_pdf.Height = 30
        btn_group_pdf.Click += self.export_grouped_pdf
        btn_panel.Controls.Add(btn_group_pdf)
        
        page.Controls.Add(btn_panel)
        return page

    def show_cutlist_all(self, sender=None, e=None):
        self.summary_text.Clear()
        self.summary_text.AppendText("LISTE DE COUPE  TOUS LES PANNEAUX\n")
        self.summary_text.AppendText("-" * 45 + "\n\n")
        for i in range(self.grid.Rows.Count):
            row = self.grid.Rows[i]
            mat = row.Cells[10].Value or "Non specifie"
            nom = row.Cells[0].Value or ""
            dim_cell = str(row.Cells[2].Value or "")
            dim_lines = dim_cell.splitlines()
            dim_in = dim_lines[0] if len(dim_lines) > 0 else ""
            dim_mm = dim_lines[1] if len(dim_lines) > 1 else ""
            ep_in = str(row.Cells[1].Value or "")
            try:
                ep_mm = "%.1f" % (float(ep_in.replace(",", ".")) * 25.4)
            except:
                ep_mm = ""
            self.summary_text.AppendText("%s  %s : %s  %s\n" % (mat, nom, ep_in, dim_in))
            if dim_mm:
                self.summary_text.AppendText("           %s  %s\n\n" % (ep_mm, dim_mm))
            else:
                self.summary_text.AppendText("\n")

    def build_grouped_cutlist_text(self, ascii_safe=False):
        lines = []
        lines.append("LISTE DE COUPE  GROUPEE (par materiau/finition/dimensions)")
        lines.append("-" * 72)
        groups = {}
        meta = {}
        order_keys = []
        for i in range(self.grid.Rows.Count):
            row = self.grid.Rows[i]
            mat = str(row.Cells[10].Value or "Non specifie")
            fin = str(row.Cells[11].Value or "Sans fini")
            dim_cell = str(row.Cells[2].Value or "")
            dim_lines = dim_cell.splitlines()
            dim_in = dim_lines[0] if len(dim_lines) > 0 else ""
            dim_mm = dim_lines[1] if len(dim_lines) > 1 else ""
            ep_in_txt = str(row.Cells[1].Value or "0")
            try:
                ep_mm_int = int(round(float(ep_in_txt.replace(",", ".")) * 25.4))
            except:
                ep_mm_int = 0
            L_mm_int = W_mm_int = 0
            if dim_mm:
                try:
                    mm_part = dim_mm.replace(" mm", "").strip()
                    l_str, w_str = [s.strip() for s in mm_part.split("")]
                    L_mm_int = int(round(float(l_str.replace(",", "."))))
                    W_mm_int = int(round(float(w_str.replace(",", "."))))
                except:
                    pass
            key = (mat, fin, ep_mm_int, L_mm_int, W_mm_int)
            if key not in groups:
                groups[key] = 0
                meta[key] = (ep_in_txt, dim_in, L_mm_int, W_mm_int, ep_mm_int)
                order_keys.append(key)
            groups[key] += 1
        order_keys.sort(key=lambda k: (k[0], k[1], k[2], k[3], k[4]))
        current_mat = None
        for key in order_keys:
            mat, fin, ep_mm_int, L_mm_int, W_mm_int = key
            qty = groups[key]
            ep_in_txt, dim_in, Lm, Wm, Em = meta[key]
            if mat != current_mat:
                current_mat = mat
                lines.append("")
                lines.append(f"== {mat} ==")
            lines.append(f"{qty}  {fin}  {ep_in_txt}  {dim_in}")
            lines.append(f"           {Em}  {Lm}  {Wm} mm")
        txt = "\n".join(lines) + "\n"
        if ascii_safe:
            txt = txt.replace("", "x").replace("", "-")
        return txt

    def export_grouped_txt(self, sender=None, e=None):
        try:
            dlg = WinForms.SaveFileDialog()
            dlg.Filter = "Fichier texte (*.txt)|*.txt"
            dlg.FileName = "liste_coupe_groupee.txt"
            if dlg.ShowDialog() != WinForms.DialogResult.OK:
                return
            import codecs
            content = self.build_grouped_cutlist_text(ascii_safe=True)
            with codecs.open(dlg.FileName, "w", "utf-8-sig") as f:
                f.write(content)
        except:
            pass

    def export_grouped_pdf(self, sender=None, e=None):
        try:
            dlg = WinForms.SaveFileDialog()
            dlg.Filter = "PDF (*.pdf)|*.pdf"
            dlg.FileName = "liste_coupe_groupee.pdf"
            if dlg.ShowDialog() != WinForms.DialogResult.OK:
                return
            content = self.build_grouped_cutlist_text(ascii_safe=True)
            import System.Drawing as SD, System.Drawing.Printing as Printing
            pdf_printer = None
            for name in Printing.PrinterSettings.InstalledPrinters:
                if "Microsoft Print to PDF" in str(name):
                    pdf_printer = str(name)
                    break
            if not pdf_printer:
                return
            doc = Printing.PrintDocument()
            doc.PrinterSettings.PrinterName = pdf_printer
            doc.PrinterSettings.PrintToFile = True
            doc.PrinterSettings.PrintFileName = dlg.FileName
            lines = content.splitlines()
            idx={'i':0}
            def on_print(sender2, e2):
                font = SD.Font("Consolas", 9)
                left = e2.MarginBounds.Left
                top = e2.MarginBounds.Top
                h = font.GetHeight(e2.Graphics) + 2
                y = top
                while idx['i'] < len(lines):
                    e2.Graphics.DrawString(lines[idx['i']], font, SD.Brushes.Black, left, y)
                    y += h
                    idx['i'] += 1
                    if y > e2.MarginBounds.Bottom - h:
                        e2.HasMorePages = True
                        return
                e2.HasMorePages = False
            doc.PrintPage += on_print
            doc.Print()
        except:
            pass

    def on_material_changed(self, sender, e):
        mat = self.cmb_material.Text
        if mat:
            self.cmb_finish.Items.Clear()
            finishes = set()
            for (m, f, ep) in self.pricing.keys():
                if m == mat:
                    finishes.add(f)
            if not finishes:
                finishes = DEFAULT_FINISHES.get(mat, ["STD"])
            self.cmb_finish.Items.AddRange(Array[Object](sorted(list(finishes))))
            if self.cmb_finish.Items.Count > 0:
                self.cmb_finish.SelectedIndex = 0

    def add_new_material(self, sender, e):
        row_data = ["", "", "AUTRES", THICKNESS_LIST[1], "0.00", "pi2", "", "0.00"]
        self.material_grid.Rows.Add(Array[Object](row_data))

    def duplicate_material(self, sender, e):
        grid = self.material_grid
        if grid.SelectedRows.Count == 0 and grid.CurrentCell is not None:
            grid.Rows[grid.CurrentCell.RowIndex].Selected = True
        if grid.SelectedRows.Count > 0:
            for row in grid.SelectedRows:
                vals = [row.Cells[i].Value for i in range(grid.Columns.Count)]
                self.material_grid.Rows.Add(Array[Object](vals))
        else:
            WinForms.MessageBox.Show("Selectionnez une matiere  dupliquer.", "Info")

    def delete_material(self, sender, e):
        if self.material_grid.SelectedRows.Count > 0:
            for row in self.material_grid.SelectedRows:
                if not row.IsNewRow:
                    self.material_grid.Rows.Remove(row)

    def save_material_pricing(self, sender=None, e=None):
        self.pricing.clear()
        mats = set()
        fins = set()
        for row in self.material_grid.Rows:
            if getattr(row, 'Tag', None) == "header":
                continue
            if row.IsNewRow:
                continue
            try:
                mat = row.Cells[0].Value or ""
                fin = row.Cells[1].Value or ""
                cat_val = row.Cells[2].Value or "AUTRES"
                ep = float(row.Cells[3].Value)
                prix = float(row.Cells[4].Value)
                type_vente = row.Cells[5].Value or "pi2"
                poids_str = row.Cells[6].Value or ""
                try:
                    poids = float(poids_str) if poids_str not in (None, "") else 0.0
                except:
                    poids = 0.0
                if mat and fin:
                    self.pricing[(mat, fin, round(ep, 3))] = (prix, type_vente, poids)
                    mats.add(mat)
                    fins.add(fin)
            except:
                pass
        self.save_pricing()
        self.refresh_finish_and_materials()
        WinForms.MessageBox.Show("Base de donnees des prix mise  jour avec succes!", "Enregistrement reussi")
        self.refresh_grid()

    def refresh_finish_and_materials(self):
        mats, fins = set(), set()
        for (mat, fin, ep) in self.pricing.keys():
            mats.add(mat)
            fins.add(fin)
        
        all_materials = sorted(list(mats.union(set(MATERIALS_LIST))))
        
        self.cmb_material.Items.Clear()
        self.cmb_material.Items.AddRange(Array[Object](all_materials if all_materials else MATERIALS_LIST))
        self.cmb_material.SelectedIndex = 0 if self.cmb_material.Items.Count else -1
        
        self.cmb_finish.Items.Clear()
        self.cmb_finish.Items.AddRange(Array[Object](sorted(list(fins))))
        self.cmb_finish.SelectedIndex = 0 if self.cmb_finish.Items.Count else -1

    def assign_all_to_selected(self, sender, e):
        rows = self.grid.SelectedRows
        if not rows:
            return
        
        mat = self.cmb_material.Text
        fin = self.cmb_finish.Text
        machining_type = self.cmb_machining.Text
        thickness_text = self.cmb_thickness.Text

        if not mat or not fin:
            return

        rs.EnableRedraw(False)
        count = 0
        try:
            for row in rows:
                obj_id_str = str(row.Cells[12].Value)
                obj = None
                for o in self.selected_objects:
                    if str(o) == obj_id_str:
                        obj = o
                        break
                
                if obj is None:
                    continue
                
                if mat:
                    rs.SetUserText(obj, "Material", mat)
                if fin:
                    rs.SetUserText(obj, "Finish", fin)
                if machining_type:
                    rs.SetUserText(obj, "MachiningType", machining_type)
                if thickness_text:
                    rs.SetUserText(obj, "AssignedThickness", thickness_text)
                
                count += 1
                
        finally:
            rs.EnableRedraw(True)
        
        try:
            sel_ids = []
            for row in self.grid.SelectedRows:
                obj_id_str = str(row.Cells[12].Value)
                for o in self.selected_objects:
                    if str(o) == obj_id_str:
                        sel_ids.append(o)
                        break
            try:
                first_idx = self.grid.FirstDisplayedScrollingRowIndex
            except:
                first_idx = 0
        except:
            sel_ids = []
            first_idx = 0
        
        self.refresh_grid()
        
        try:
            self.grid.ClearSelection()
            for oid in sel_ids:
                oid_str = str(oid)
                for i in range(self.grid.Rows.Count):
                    if str(self.grid.Rows[i].Cells[12].Value) == oid_str:
                        self.grid.Rows[i].Selected = True
                        break
            try:
                self.grid.FirstDisplayedScrollingRowIndex = first_idx
            except:
                pass
        except:
            pass
        
        self.update_machining_summary()
        
        # Mise a jour terminee silencieusement

    def update_analysis(self, sender=None, e=None):
        if not self.selected_objects:
            self.selected_objects = rs.GetObjects("Selectionner les panneaux", rs.filter.polysurface)
            if not self.selected_objects:
                return
        self.refresh_grid()
        self.update_machining_summary()

    def refresh_grid(self):
        # Rinitialiser les dtails des edges
        self.edge_details = {}
        edge_state_map = {}
        try:
            for row_index in range(min(self.grid.Rows.Count, len(self.selected_objects))):
                obj_id = str(self.grid.Rows[row_index].Cells[12].Value)
                row = self.grid.Rows[row_index]
                try:
                    w1_state = bool(row.Cells[13].Value)
                    w2_state = bool(row.Cells[14].Value)
                    l1_state = bool(row.Cells[15].Value)
                    l2_state = bool(row.Cells[16].Value)
                    ep_val = row.Cells[17].Value or "1 mm"
                    edge_state_map[obj_id] = (w1_state, w2_state, l1_state, l2_state, ep_val)
                except Exception:
                    pass
        except Exception:
            pass

        self.grid.Rows.Clear()
        total_area = 0.0
        total_linear = 0.0
        total_boardfoot = 0.0
        total_units = 0
        total_weight = 0.0
        total_material_cost = 0.0
        total_machining_cost = 0.0
        total_edge_length = 0.0
        
        material_summary = {}
        
        for i, obj in enumerate(self.selected_objects, 1):
            bb = rs.BoundingBox(obj)
            # CORRECTION: Utiliser min/max sur TOUS les coins
            xs = [pt.X for pt in bb]
            ys = [pt.Y for pt in bb]
            zs = [pt.Z for pt in bb]
            dx = max(xs) - min(xs)
            dy = max(ys) - min(ys)
            dz = max(zs) - min(zs)
            
            dims_sorted = sorted([dx, dy, dz])
            thick, L, W = dims_sorted[0], dims_sorted[1], dims_sorted[2]
            area = (L * W) / 144.0

            t_dim, w_dim, l_dim = dims_sorted
            dz_len = dz  # Hauteur Z originale
            is_horizontal = (abs(t_dim - dz_len) < 0.001)
            
            obj_id_str = str(obj)
            if obj_id_str in edge_state_map:
                w1, w2, l1, l2, ep_value = edge_state_map[obj_id_str]
            else:
                if is_horizontal:
                    w1 = True; w2 = True; l1 = True; l2 = True
                else:
                    w1 = True; w2 = True; l1 = True; l2 = False
                ep_value = None
                
            row_edge_len = ((w1 + w2) * w_dim + (l1 + l2) * l_dim) / 12.0
            total_edge_length += row_edge_len
            
            # Calculer cout edge pour ce panneau
            try:
                t_dim_inch = float(thick)
            except:
                t_dim_inch = 0.0
            edge_price_unit = edge_unit_price_for_panel_thickness(t_dim_inch)
            row_edge_cost = row_edge_len * edge_price_unit

            
            mat = rs.GetUserText(obj, "Material") or "Non specifie"
            fin = rs.GetUserText(obj, "Finish") or "Sans fini"
            machining_type = rs.GetUserText(obj, "MachiningType") or "Non defini"
            assigned_thickness = rs.GetUserText(obj, "AssignedThickness")
            
            if assigned_thickness:
                try:
                    lookup_thickness = float(assigned_thickness)
                except:
                    lookup_thickness = thick
            else:
                lookup_thickness = thick
            
            key = (mat, fin, round(lookup_thickness, 3))
            pricing_info = self.pricing.get(key, (0.0, "pi2", None))
            
            if isinstance(pricing_info, tuple):
                if len(pricing_info) == 3:
                    price, type_vente, poids_unit = pricing_info
                elif len(pricing_info) == 2:
                    price, type_vente = pricing_info
                    poids_unit = None
                else:
                    price = pricing_info[0]
                    type_vente = "pi2"
                    poids_unit = None
            else:
                price = pricing_info
                type_vente = "pi2"
                poids_unit = None

            # Si pas de pricing trouvé, utiliser defaults et forcer pi2 pour panneaux
            if key not in self.pricing:
                if mat in DEFAULT_PRICES:
                    price = DEFAULT_PRICES.get(mat, 0.0)
                    if mat in ["Cote tiroir", "Bande chant"]:
                        type_vente = "pied lin."
                    elif mat == "Bois massif":
                        type_vente = "pied-planche"
                    else:
                        type_vente = "pi2"
                else:
                    # Materiau inconnu - assumer que c'est un panneau
                    type_vente = "pi2"
                    price = 0.0


            machining_cost = MACHINING_TYPES.get(machining_type, 0.0)

            nom = "Panneau %d" % i
            if key not in self.pricing and mat != "Non specifie":
                nom += " ⚠ "

            if assigned_thickness and abs(lookup_thickness - thick) > 0.001:
                thickness_display = "%.3f (%.3f)" % (thick, lookup_thickness)
                nom += " ⚡"
            else:
                thickness_display = "%.3f" % thick

            weight = 0.0
            
            # Forcer pi2 si type_vente n'est pas reconnu
            if type_vente not in ["pi2", "pied lin.", "pied-planche"]:
                type_vente = "pi2"
            
            if type_vente == "pi2":
                quantity_str = "%.2f pi2" % area
                material_cost = area * price if price else 0.0
                if poids_unit and poids_unit > 0:
                    weight = area * poids_unit
                else:
                    weight = area * get_weight_per_sqft(thick)
                total_area += area
            elif type_vente == "pied lin.":
                length_feet = max(L, W) / 12.0
                quantity_str = "%.2f pi.lin." % length_feet
                material_cost = length_feet * price if price else 0.0
                if poids_unit and poids_unit > 0:
                    weight = length_feet * poids_unit
                else:
                    volume = (thick * min(L, W) * max(L, W)) / 1728.0
                    weight = volume * 34.0
                total_linear += length_feet
            elif type_vente == "pied-planche":
                boardfoot = (thick * L * W) / 144.0
                quantity_str = "%.2f pi.pl." % boardfoot
                material_cost = boardfoot * price if price else 0.0
                if poids_unit and poids_unit > 0:
                    weight = boardfoot * poids_unit
                else:
                    weight = boardfoot * 34.0
                total_boardfoot += boardfoot
            else:
                quantity_str = "1 unite"
                material_cost = price if price else 0.0
                if poids_unit and poids_unit > 0:
                    weight = poids_unit
                else:
                    weight = 0.0
                total_units += 1

            total_weight += weight
            total_material_cost += material_cost
            total_machining_cost += machining_cost
            
            if type_vente == "pi2":
                summary_key = "%s - %s - %.3f\"" % (mat, fin, lookup_thickness)
            elif type_vente == "pied lin.":
                summary_key = "%s - %s (lin.)" % (mat, fin)
            elif type_vente == "pied-planche":
                summary_key = "%s - %.3f\" (pi.pl.)" % (mat, lookup_thickness)
            else:
                summary_key = "%s - %s (unite)" % (mat, fin)
            
            if summary_key not in material_summary:
                material_summary[summary_key] = {"qty": 0.0, "type": type_vente, "mat": mat}
            
            if type_vente == "pi2":
                material_summary[summary_key]["qty"] += area
            elif type_vente == "pied lin.":
                material_summary[summary_key]["qty"] += length_feet
            elif type_vente == "pied-planche":
                material_summary[summary_key]["qty"] += boardfoot
            else:
                material_summary[summary_key]["qty"] += 1

            try:
                default_ep = self.cmb_edge_thickness.Text
            except Exception:
                default_ep = "1 mm"
                
            any_edge = bool(w1 or w2 or l1 or l2)
            if not any_edge:
                ep_to_use = "--"
            else:
                ep_to_use = ep_value if (ep_value and str(ep_value).strip() != "--") else default_ep
                

            # NOUVEAU: Tracker les edges par (paisseur edge, paisseur panneau, finition)
            if row_edge_len > 0 and ep_to_use != "--":
                # Formater l'paisseur du panneau
                try:
                    if assigned_thickness:
                        panel_thickness_val = float(assigned_thickness)
                    else:
                        panel_thickness_val = thick
                    
                    # Arrondir aux valeurs standards
                    if abs(panel_thickness_val - 0.625) < 0.01:
                        panel_thk_str = '5/8"'
                    elif abs(panel_thickness_val - 0.75) < 0.01:
                        panel_thk_str = '3/4"'
                    elif abs(panel_thickness_val - 1.0) < 0.01:
                        panel_thk_str = '1"'
                    elif abs(panel_thickness_val - 1.5) < 0.01:
                        panel_thk_str = '1-1/2"'
                    else:
                        panel_thk_str = '%.3f"' % panel_thickness_val
                    
                    # Obtenir prix edge selon epaisseur panneau
                    edge_price = edge_unit_price_for_panel_thickness(panel_thickness_val)
                except:
                    panel_thk_str = 'Autre'
                    edge_price = EDGE_PRICE_DEFAULT
                
                # Cl unique: (paisseur edge, paisseur panneau, finition)
                edge_key = (ep_to_use, panel_thk_str, fin)
                
                if edge_key not in self.edge_details:
                    self.edge_details[edge_key] = {
                        "qty": 0.0,
                        "price": edge_price
                    }
                
                self.edge_details[edge_key]["qty"] += row_edge_len

            row_data = [
                nom,
                thickness_display,
                (to_fraction_str(L) + " x " + to_fraction_str(W) + " po" + "\n" + "%.1f x %.1f mm" % (L*25.4, W*25.4)),
                quantity_str,
                "%.1f" % weight,
                "%.2f" % material_cost,
                machining_type,
                "%.2f" % machining_cost,
                "%.2f" % row_edge_cost,
                "%.2f" % row_edge_len,
                mat,
                fin,
                str(obj),
                w1,
                w2,
                l1,
                l2,
                ep_to_use
            ]
            row_idx = self.grid.Rows.Add(Array[Object](row_data))
            
            try:
                self.grid.Rows[row_idx].Tag = (w_dim, l_dim)
            except Exception:
                pass

            if key not in self.pricing and mat != "Non specifie":
                self.grid.Rows[self.grid.Rows.Count-1].DefaultCellStyle.BackColor = System.Drawing.Color.LightYellow
            if machining_type == "Non defini":
                self.grid.Rows[self.grid.Rows.Count-1].Cells[6].Style.BackColor = System.Drawing.Color.LightPink
        
        materials_without_price = 0
        for i in range(self.grid.Rows.Count):
            try:
                mat_cost_val = float(self.grid.Rows[i].Cells[5].Value)
            except:
                mat_cost_val = 0.0
            mat = self.grid.Rows[i].Cells[10].Value
            if mat_cost_val == 0.0 and mat != "Non specifie":
                materials_without_price += 1

        self.format_summary_display(
            material_summary,
            total_weight,
            total_material_cost,
            total_machining_cost,
            materials_without_price
        )
        self.total_edge_length = total_edge_length

    def on_grid_current_cell_dirty_state_changed(self, sender, e):
        try:
            if self.grid.IsCurrentCellDirty:
                self.grid.CommitEdit(WinForms.DataGridViewDataErrorContexts.Commit)
        except Exception:
            pass# PARTIE 3B - A COLLER APRS LA PARTIE 3
    
    def on_edge_checkbox_changed(self, sender, e):
        try:
            col = e.ColumnIndex
            row_idx = e.RowIndex
        except AttributeError:
            self.recompute_edge_and_update_totals()
            return
        if row_idx < 0:
            self.recompute_edge_and_update_totals()
            return
        row = self.grid.Rows[row_idx]
        if col in (11,12,13,14):
            def b(i):
                try:
                    return bool(row.Cells[i].Value)
                except:
                    return False
            any_edge = b(11) or b(12) or b(13) or b(14)
            cur_ep = str(row.Cells[17].Value or '').strip()
            if not any_edge:
                row.Cells[17].Value = "--"
            else:
                if cur_ep in ('', '--'):
                    default_ep = self.cmb_edge_thickness.Text or '1 mm'
                    row.Cells[17].Value = default_ep
        elif col == 15:
            if str(row.Cells[17].Value or '').strip() == '--':
                for ci in (11,12,13,14):
                    try:
                        row.Cells[ci].Value = False
                    except:
                        pass
        self.recompute_edge_and_update_totals()

    def recompute_edge_and_update_totals(self):
        total_area = 0.0
        total_units = 0
        total_weight = 0.0
        total_material_cost = 0.0
        total_machining_cost = 0.0
        total_edge_length = 0.0
        total_edge_cost = 0.0
        materials_without_price = 0
        material_summary = {}
        
        for i in range(self.grid.Rows.Count):
            row = self.grid.Rows[i]
            q_str = row.Cells[3].Value
            
            mat = str(row.Cells[10].Value or "")
            fin = str(row.Cells[11].Value or "")
            ep_display = str(row.Cells[1].Value or "")
            if "(" in ep_display:
                ep_str = ep_display.split("(")[0].strip()
            else:
                ep_str = ep_display
            
            if q_str:
                if isinstance(q_str, str) and "pi2" in q_str:
                    try:
                        qty = float(q_str.replace(" pi", ""))
                        total_area += qty
                        summary_key = "%s - %s - %s\"" % (mat, fin, ep_str)
                        if summary_key not in material_summary:
                            material_summary[summary_key] = {"qty": 0.0, "type": "pi2"}
                        material_summary[summary_key]["qty"] += qty
                    except:
                        pass
                elif isinstance(q_str, str) and "pi.lin." in q_str:
                    try:
                        qty = float(q_str.replace(" pi.lin.", ""))
                        summary_key = "%s - %s (lin.)" % (mat, fin)
                        if summary_key not in material_summary:
                            material_summary[summary_key] = {"qty": 0.0, "type": "pied lin."}
                        material_summary[summary_key]["qty"] += qty
                    except:
                        pass
                elif isinstance(q_str, str) and "unite" in q_str:
                    total_units += 1
                    
            try:
                total_weight += float(row.Cells[4].Value)
            except:
                pass
            try:
                total_material_cost += float(row.Cells[5].Value)
            except:
                pass
            try:
                total_machining_cost += float(row.Cells[7].Value)
            except:
                pass
            try:
                mat_val = row.Cells[10].Value
                mat_cost_val = float(row.Cells[5].Value)
                if mat_cost_val == 0.0 and mat_val != "Non specifie":
                    materials_without_price += 1
            except:
                pass
                
            tag = row.Tag
            if tag:
                try:
                    w_dim, l_dim = tag
                except:
                    w_dim, l_dim = (0.0, 0.0)
                try:
                    w1 = bool(row.Cells[13].Value)
                except:
                    w1 = False
                try:
                    w2 = bool(row.Cells[14].Value)
                except:
                    w2 = False
                try:
                    l1 = bool(row.Cells[15].Value)
                except:
                    l1 = False
                try:
                    l2 = bool(row.Cells[16].Value)
                except:
                    l2 = False
                edge_len = ((w1 + w2) * w_dim + (l1 + l2) * l_dim) / 12.0
                total_edge_length += edge_len
                
                # Calculer cout edge pour ce panneau
                try:
                    panel_thick = float(ep_str.replace(',', '.'))
                except:
                    panel_thick = 0.75
                edge_price_unit = edge_unit_price_for_panel_thickness(panel_thick)
                row_edge_cost = edge_len * edge_price_unit
                total_edge_cost += row_edge_cost
                
                # Mettre a jour les colonnes Cout Edge.$ et Edge pi.lin.
                try:
                    row.Cells[8].Value = "%.2f" % row_edge_cost
                    row.Cells[9].Value = "%.2f" % edge_len
                except:
                    pass

        self.total_edge_length = total_edge_length
        
        self.format_summary_display(
            material_summary,
            total_weight,
            total_material_cost,
            total_machining_cost,
            materials_without_price,
            total_edge_cost
        )
        
        try:
            self.update_summary()
            self.update_machining_summary()
        except Exception:
            pass

    def assign_edge_thickness(self, sender, e):
        val = getattr(self, 'cmb_edge_thickness', None)
        if val is None:
            return
        selected_value = val.Text
        if not selected_value:
            return
        try:
            for row in self.grid.SelectedRows:
                try:
                    if selected_value.strip() == "--":
                        for ci in (11,12,13,14):
                            try:
                                row.Cells[ci].Value = False
                            except:
                                pass
                        row.Cells[17].Value = "--"
                    else:
                        row.Cells[17].Value = selected_value
                except:
                    pass
        except Exception:
            pass
        try:
            self.recompute_edge_and_update_totals()
        except Exception:
            pass

    def assign_edge_pattern(self, sender, e):
        """CORRIGÉ: Assigne pattern edges à TOUTES les lignes sélectionnées en un clic"""
        try:
            w1_state = bool(self.chk_w1_pattern.Checked)
            w2_state = bool(self.chk_w2_pattern.Checked)
            l1_state = bool(self.chk_l1_pattern.Checked)
            l2_state = bool(self.chk_l2_pattern.Checked)
        except Exception:
            return
        
        # Sauvegarder sélection actuelle
        selected_indices = []
        try:
            for row in self.grid.SelectedRows:
                selected_indices.append(row.Index)
        except:
            return
        
        if not selected_indices:
            return
        
        # Désactiver syncing et événements temporairement
        old_sync = self._syncing
        self._syncing = True
        
        try:
            # 1. Forcer fin édition cellule active
            try:
                self.grid.EndEdit()
                self.grid.CommitEdit(WinForms.DataGridViewDataErrorContexts.Commit)
            except:
                pass
            
            # 2. Désactiver événements temporairement
            try:
                self.grid.CellValueChanged -= self.on_edge_checkbox_changed
            except:
                pass
            
            # 3. Appliquer aux lignes sélectionnées
            modified_count = 0
            for idx in selected_indices:
                try:
                    row = self.grid.Rows[idx]
                    # CRITIQUE: Assigner directement les valeurs booléennes
                    row.Cells[13].Value = w1_state
                    row.Cells[14].Value = w2_state
                    row.Cells[15].Value = l1_state
                    row.Cells[16].Value = l2_state
                    modified_count += 1
                except Exception as ex:
                    pass
            
            # 4. Réactiver événements
            try:
                self.grid.CellValueChanged += self.on_edge_checkbox_changed
            except:
                pass
            
            # 5. Forcer refresh visuel
            try:
                self.grid.InvalidateColumn(13)
                self.grid.InvalidateColumn(14)
                self.grid.InvalidateColumn(15)
                self.grid.InvalidateColumn(16)
                self.grid.Refresh()
            except:
                pass
            
            # 6. Restaurer sélection
            try:
                self.grid.ClearSelection()
                for idx in selected_indices:
                    self.grid.Rows[idx].Selected = True
            except:
                pass
                
        finally:
            self._syncing = old_sync
        
        # 7. Recalculer totaux UNE SEULE FOIS
        try:
            self.recompute_edge_and_update_totals()
        except Exception:
            pass

    def update_machining_summary(self, sender=None, e=None):
        summary = "RESUME DES COTS D'USINAGE\n"
        summary += "=" * 50 + "\n\n"
        
        type_count = {}
        for i in range(self.grid.Rows.Count):
            machining_type = self.grid.Rows[i].Cells[6].Value
            if machining_type not in type_count:
                type_count[machining_type] = 0
            type_count[machining_type] += 1
        
        total_panels = len(self.selected_objects)
        total_cost = 0.0
        
        for mtype in MACHINING_TYPES.keys():
            count = type_count.get(mtype, 0)
            unit_cost = MACHINING_TYPES[mtype]
            type_cost = count * unit_cost
            total_cost += type_cost
            
            if count > 0 or mtype == "Non defini":
                summary += "%s :\n" % mtype
                summary += "  - Nombre de panneaux : %d\n" % count
                summary += "  - Cout unitaire : %.2f $\n" % unit_cost
                summary += "  - Cout total : %.2f $\n" % type_cost
                if count > 0:
                    summary += "  - Pourcentage : %.1f%%\n" % ((count * 100.0) / total_panels)
                summary += "\n"
        
        summary += "-" * 50 + "\n"
        summary += "TOTAL PANNEAUX : %d\n" % total_panels
        summary += "COT TOTAL USINAGE : %.2f $\n" % total_cost
        if total_panels > 0:
            summary += "COT MOYEN PAR PANNEAU : %.2f $\n" % (total_cost / total_panels)
        
        if "Non defini" in type_count and type_count["Non defini"] > 0:
            summary += "\n" + "!" * 50 + "\n"
            summary += " ATTENTION : %d panneau(x) sans type d'usinage defini !\n" % type_count["Non defini"]
            summary += "!" * 50 + "\n"
        
        self.machining_summary.Text = summary

    def update_summary(self, sender=None, e=None):
        self.summary_text.Clear()
        
        self.summary_text.AppendText("=" * 70 + "\n")
        self.summary_text.AppendText("RESUME COMPLET DU PROJET\n")
        self.summary_text.AppendText("=" * 70 + "\n\n")
        
        total_area = 0.0
        total_linear = 0.0
        total_units = 0
        total_weight = 0.0
        total_material_cost = 0.0
        total_machining_cost = 0.0
        
        for i in range(self.grid.Rows.Count):
            quantity_str = self.grid.Rows[i].Cells[3].Value
            try:
                weight_val = float(self.grid.Rows[i].Cells[4].Value)
            except:
                weight_val = 0.0
            try:
                mat_cost = float(self.grid.Rows[i].Cells[5].Value)
            except:
                mat_cost = 0.0
            try:
                mach_cost = float(self.grid.Rows[i].Cells[7].Value)
            except:
                mach_cost = 0.0

            if quantity_str:
                if "pi2" in quantity_str:
                    total_area += float(quantity_str.replace(" pi2", ""))
                elif "pi.lin." in quantity_str:
                    total_linear += float(quantity_str.replace(" pi.lin.", ""))
                elif "unite" in quantity_str:
                    total_units += 1
            total_weight += weight_val
            total_material_cost += mat_cost
            total_machining_cost += mach_cost
        
        waste_cost = total_material_cost * self.waste_factor
        total_cost = total_material_cost + waste_cost + total_machining_cost
        
        self.summary_text.AppendText("STATISTIQUES GENERALES\n")
        self.summary_text.AppendText("-" * 35 + "\n")
        self.summary_text.AppendText("Nombre de panneaux : %d\n" % len(self.selected_objects))
        
        if total_area > 0:
            self.summary_text.AppendText("Surface totale : %.2f pi\n" % total_area)
        if total_linear > 0:
            self.summary_text.AppendText("Longueur totale : %.2f pieds lineaires\n" % total_linear)
        if total_units > 0:
            self.summary_text.AppendText("Unites : %d\n" % total_units)
        
        self.summary_text.AppendText("\n")
        self.summary_text.AppendText("Cout materiaux : %.2f $\n" % total_material_cost)
        self.summary_text.AppendText("Perte (%d%%) : %.2f $\n" % (int(self.waste_factor * 100), waste_cost))
        self.summary_text.AppendText("Cout usinage : %.2f $\n" % total_machining_cost)
        if total_weight > 0:
            self.summary_text.AppendText("Poids total : %.2f lb\n" % total_weight)
        self.summary_text.AppendText("-" * 35 + "\n")
        self.summary_text.AppendText("COT TOTAL : %.2f $\n\n" % total_cost)
        
        mat_summary = {}
        for i in range(self.grid.Rows.Count):
            mat = self.grid.Rows[i].Cells[10].Value
            quantity_str = self.grid.Rows[i].Cells[3].Value
            try:
                cost = float(self.grid.Rows[i].Cells[5].Value)
            except:
                cost = 0.0
            try:
                weight_val = float(self.grid.Rows[i].Cells[4].Value)
            except:
                weight_val = 0.0

            if mat not in mat_summary:
                mat_summary[mat] = {"count": 0, "area": 0.0, "linear": 0.0, "units": 0, "weight": 0.0, "cost": 0.0}

            mat_summary[mat]["count"] += 1
            mat_summary[mat]["cost"] += cost
            mat_summary[mat]["weight"] += weight_val

            if quantity_str:
                if "pi2" in quantity_str:
                    mat_summary[mat]["area"] += float(quantity_str.replace(" pi2", ""))
                elif "pi.lin." in quantity_str:
                    mat_summary[mat]["linear"] += float(quantity_str.replace(" pi.lin.", ""))
                elif "unite" in quantity_str:
                    mat_summary[mat]["units"] += 1
        
        self.summary_text.AppendText("\nRESUME PAR MATERIAU\n")
        self.summary_text.AppendText("-" * 35 + "\n")
        
        for mat, data in sorted(mat_summary.items()):
            self.summary_text.AppendText("\n%s:\n" % mat)
            self.summary_text.AppendText("  - Panneaux : %d\n" % data["count"])

            if data["area"] > 0:
                self.summary_text.AppendText("  - Surface : %.2f pi\n" % data["area"])
            if data["linear"] > 0:
                self.summary_text.AppendText("  - Longueur : %.2f pieds lineaires\n" % data["linear"])
            if data["units"] > 0:
                self.summary_text.AppendText("  - Unites : %d\n" % data["units"])
            if data["weight"] > 0:
                self.summary_text.AppendText("  - Poids : %.2f lb\n" % data["weight"])

            self.summary_text.AppendText("  - Cout materiau : %.2f $\n" % data["cost"])
            self.summary_text.AppendText("  - Avec perte (%d%%) : %.2f $\n" % 
                                       (int(self.waste_factor * 100), 
                                        data["cost"] * (1 + self.waste_factor)))
        
        mach_summary = {}
        for i in range(self.grid.Rows.Count):
            mach_type = self.grid.Rows[i].Cells[6].Value
            if mach_type not in mach_summary:
                mach_summary[mach_type] = 0
            mach_summary[mach_type] += 1
        
        self.summary_text.AppendText("\n\nRESUME PAR TYPE D'USINAGE\n")
        self.summary_text.AppendText("-" * 35 + "\n")
        
        for mtype in MACHINING_TYPES.keys():
            count = mach_summary.get(mtype, 0)
            if count > 0:
                unit_cost = MACHINING_TYPES[mtype]
                self.summary_text.AppendText("\n%s :\n" % mtype)
                self.summary_text.AppendText("  - %d panneaux  %.2f $ = %.2f $\n" % 
                                           (count, unit_cost, count * unit_cost))
        
        self.summary_text.AppendText("\n\nLISTE DETAILLEE (10 premiers panneaux)\n")
        self.summary_text.AppendText("-" * 35 + "\n\n")
        
        for i in range(min(10, self.grid.Rows.Count)):
            row = self.grid.Rows[i]
            dims = str(row.Cells[2].Value).split('  ')
            self.summary_text.AppendText(
                "%s : %s  %s po (%s %s)\n" % (
                    row.Cells[0].Value,
                    row.Cells[1].Value,
                    '  '.join(dims[:2]) if len(dims) >= 2 else "",
                    row.Cells[10].Value,
                    row.Cells[11].Value
                )
            )
            try:
                cost_mat = float(row.Cells[5].Value)
            except:
                cost_mat = 0.0
            try:
                cost_usin = float(row.Cells[7].Value)
            except:
                cost_usin = 0.0
            self.summary_text.AppendText(
                "  Quantite: %s | Mat: %.2f $ | %s: %.2f $ | Total: %.2f $\n\n" % (
                    row.Cells[3].Value,
                    cost_mat,
                    row.Cells[6].Value,
                    cost_usin,
                    cost_mat + cost_usin
                )
            )
        
        if self.grid.Rows.Count > 10:
            self.summary_text.AppendText("... et %d autres panneaux\n" % (self.grid.Rows.Count - 10))
        
        self.summary_text.AppendText("\n" + "=" * 70 + "\n")
        import datetime
        self.summary_text.AppendText("Genere le : %s\n" % datetime.datetime.now().strftime("%Y-%m-%d %H:%M"))
        self.summary_text.AppendText("Facteur de perte applique : %d%% (utilisation de %d%% du materiau)\n" % 
                                    (int(self.waste_factor * 100), int((1 - self.waste_factor) * 100)))

    def copy_summary(self, sender, e):
        if self.summary_text.Text:
            WinForms.Clipboard.SetText(self.summary_text.Text)
            WinForms.MessageBox.Show("Resume copie dans le presse-papier!", "Succes")

    def export_csv(self, sender, e):
        dialog = WinForms.SaveFileDialog()
        dialog.Filter = "Fichiers CSV (*.csv)|*.csv|Tous les fichiers (*.*)|*.*"
        dialog.DefaultExt = "csv"
        dialog.FileName = "export_panneaux"
        
        if dialog.ShowDialog() == WinForms.DialogResult.OK:
            try:
                with open(dialog.FileName, 'w') as f:
                    writer = csv.writer(f, delimiter=';')
                    
                    headers = ["Nom", "Epaisseur 3D", "Dimensions", "Quantite", 
                              "Cout Mat.$", "Usinage", "Cout Usin.$", "Materiau", "Finition"]
                    writer.writerow(headers)
                    
                    total_mat_cost = 0.0
                    total_mach_cost = 0.0
                    
                    for i in range(self.grid.Rows.Count):
                        row = self.grid.Rows[i]
                        data = [row.Cells[j].Value for j in range(len(headers))]
                        writer.writerow(data)
                        
                        total_mat_cost += float(row.Cells[5].Value)
                        total_mach_cost += float(row.Cells[7].Value)
                    
                    waste_cost = total_mat_cost * self.waste_factor
                    total_with_waste = total_mat_cost + waste_cost + total_mach_cost
                    
                    writer.writerow([])
                    writer.writerow(["SOUS-TOTAUX", "", "", "", 
                                   "%.2f" % total_mat_cost, "", "%.2f" % total_mach_cost, "", ""])
                    writer.writerow(["PERTE (%d%%)" % (int(self.waste_factor * 100)), "", "", "", 
                                   "%.2f" % waste_cost, "", "", "", ""])
                    writer.writerow([])
                    writer.writerow(["TOTAL FINAL", "", "", "", "", "", "", 
                                   "", "%.2f $" % total_with_waste])
                
                WinForms.MessageBox.Show("Export CSV reussi!", "Succes")
                
            except Exception as ex:
                WinForms.MessageBox.Show("Erreur lors de l'export : %s" % str(ex), "Erreur")

    def export_html(self, sender, e):
        dialog = WinForms.SaveFileDialog()
        dialog.Filter = "Fichiers HTML (*.html)|*.html|Tous les fichiers (*.*)|*.*"
        dialog.DefaultExt = "html"
        dialog.FileName = "rapport_panneaux"
        
        if dialog.ShowDialog() == WinForms.DialogResult.OK:
            try:
                html_content = self.summary_text.Text.replace("\n", "<br>")
                html_content = html_content.replace(" ", "&nbsp;")
                
                html = """<!DOCTYPE html>
<html>
<head>
    <meta charset="utf-8">
    <title>Rapport de panneaux</title>
    <style>
        body { font-family: 'Courier New', monospace; margin: 20px; }
        pre { white-space: pre-wrap; }
    </style>
</head>
<body>
    <pre>%s</pre>
</body>
</html>""" % html_content
                
                with open(dialog.FileName, 'w') as f:
                    f.write(html)
                
                WinForms.MessageBox.Show("Export HTML reussi!", "Succes")
                
                import subprocess
                subprocess.Popen([dialog.FileName], shell=True)
                
            except Exception as ex:
                WinForms.MessageBox.Show("Erreur lors de l'export : %s" % str(ex), "Erreur")

    def adjust_waste_factor(self, sender, e):
        form = WinForms.Form()
        form.Text = "Ajuster le facteur de perte"
        form.Width, form.Height = 350, 200
        form.StartPosition = WinForms.FormStartPosition.CenterParent
        form.TopMost = True
        form.FormBorderStyle = WinForms.FormBorderStyle.FixedDialog
        form.MaximizeBox = False
        form.MinimizeBox = False
        
        lbl = WinForms.Label()
        lbl.Text = ("Le facteur de perte represente le pourcentage de materiau\n" +
                   "supplementaire necessaire pour compenser les chutes.\n" +
                   "Standard : 20% (utilisation de 80% du materiau)")
        lbl.Location = System.Drawing.Point(20, 20)
        lbl.AutoSize = True
        form.Controls.Add(lbl)
        
        lbl_input = WinForms.Label()
        lbl_input.Text = "Facteur de perte (%) :"
        lbl_input.Location = System.Drawing.Point(20, 80)
        lbl_input.AutoSize = True
        form.Controls.Add(lbl_input)
        
        txt_waste = WinForms.TextBox()
        txt_waste.Text = str(int(self.waste_factor * 100))
        txt_waste.Location = System.Drawing.Point(150, 78)
        txt_waste.Width = 60
        form.Controls.Add(txt_waste)
        
        lbl_percent = WinForms.Label()
        lbl_percent.Text = "%"
        lbl_percent.Location = System.Drawing.Point(215, 80)
        lbl_percent.AutoSize = True
        form.Controls.Add(lbl_percent)
        
        btn_ok = WinForms.Button()
        btn_ok.Text = "OK"
        btn_ok.Location = System.Drawing.Point(90, 120)
        btn_ok.Width = 75
        btn_ok.DialogResult = WinForms.DialogResult.OK
        form.Controls.Add(btn_ok)
        
        btn_cancel = WinForms.Button()
        btn_cancel.Text = "Annuler"
        btn_cancel.Location = System.Drawing.Point(175, 120)
        btn_cancel.Width = 75
        btn_cancel.DialogResult = WinForms.DialogResult.Cancel
        form.Controls.Add(btn_cancel)
        
        form.AcceptButton = btn_ok
        form.CancelButton = btn_cancel
        
        if form.ShowDialog() == WinForms.DialogResult.OK:
            try:
                new_factor = float(txt_waste.Text) / 100.0
                if 0 <= new_factor <= 1:
                    self.waste_factor = new_factor
                    self.refresh_grid()
                    WinForms.MessageBox.Show(
                        "Facteur de perte mis  jour : %d%%" % (self.waste_factor * 100),
                        "Succes"
                    )
                else:
                    WinForms.MessageBox.Show(
                        "Le facteur doit etre entre 0 et 100%",
                        "Erreur"
                    )
            except:
                WinForms.MessageBox.Show(
                    "Valeur invalide. Entrez un nombre entre 0 et 100.",
                    "Erreur"
                )




    def adjust_profit_margin(self, sender, e):
        """Applique la marge bnficiaire saisie dans le champ de texte."""
        try:
            if not hasattr(self, 'txt_margin') or self.txt_margin is None:
                return
            txt = self.txt_margin.Text.strip().replace(",", ".")
            if not txt:
                return
            value = float(txt)
        except:
            WinForms.MessageBox.Show(
                "Valeur invalide. Entrez un nombre entre 0 et 200.",
                "Erreur"
            )
            return

        if value < 0.0 or value > 200.0:
            WinForms.MessageBox.Show(
                "La marge doit etre entre 0 et 200%.",
                "Erreur"
            )
            return

        self.profit_margin = value / 100.0

        try:
            # Recalcul des totaux avec la nouvelle marge
            self.refresh_grid()
        except:
            pass


    def new_selection(self, sender, e):

        self.selected_objects = rs.GetObjects("Selectionner les nouveaux panneaux", rs.filter.polysurface)
        if self.selected_objects:
            self.refresh_grid()
            self.update_machining_summary()

    def select_all(self, sender, e):
        self._syncing = True
        try:
            self.grid.ClearSelection()
            for i in range(self.grid.Rows.Count):
                self.grid.Rows[i].Selected = True
            objs = [self.selected_objects[i] for i in range(len(self.selected_objects))]
            if objs:
                rs.UnselectAllObjects()
                rs.SelectObjects(objs)
        finally:
            self._syncing = False

    def unselect_all(self, sender, e):
        self._syncing = True
        try:
            self.grid.ClearSelection()
            rs.UnselectAllObjects()
        finally:
            self._syncing = False

    def select_by_thickness(self, sender, e):
        thick_dict = {}
        for i in range(self.grid.Rows.Count):
            thickness_str = self.grid.Rows[i].Cells[1].Value
            if "(" in thickness_str:
                thickness_val = float(thickness_str.split("(")[0].strip())
            else:
                thickness_val = float(thickness_str)
            
            thickness_rounded = round(thickness_val, 3)
            
            if thickness_rounded == 0.5:
                label = "1/2\" (%.3f)" % thickness_rounded
            elif thickness_rounded == 0.625:
                label = "5/8\" (%.3f)" % thickness_rounded
            elif thickness_rounded == 0.75:
                label = "3/4\" (%.3f)" % thickness_rounded
            elif thickness_rounded == 0.875:
                label = "7/8\" (%.3f)" % thickness_rounded
            elif thickness_rounded == 1.0:
                label = "1\" (%.3f)" % thickness_rounded
            elif thickness_rounded == 1.5:
                label = "1-1/2\" (%.3f)" % thickness_rounded
            else:
                label = "%.3f\"" % thickness_rounded
                
            if thickness_rounded not in thick_dict:
                thick_dict[thickness_rounded] = label
        
        if not thick_dict:
            return
        
        select_form = WinForms.Form()
        select_form.Text = "Selection par epaisseur"
        select_form.Width, select_form.Height = 350, 180
        select_form.StartPosition = WinForms.FormStartPosition.CenterParent
        select_form.TopMost = True
        select_form.FormBorderStyle = WinForms.FormBorderStyle.FixedDialog
        select_form.MaximizeBox = False
        select_form.MinimizeBox = False
        
        lbl = WinForms.Label()
        lbl.Text = "Selectionnez une epaisseur :"
        lbl.Location = System.Drawing.Point(20, 20)
        lbl.AutoSize = True
        select_form.Controls.Add(lbl)
        
        cmb = WinForms.ComboBox()
        sorted_items = sorted(thick_dict.items())
        for thickness, label in sorted_items:
            cmb.Items.Add(label)
            cmb.Tag = thick_dict
        cmb.SelectedIndex = 0
        cmb.Location = System.Drawing.Point(20, 50)
        cmb.Width = 250
        cmb.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        select_form.Controls.Add(cmb)
        
        btn_ok = WinForms.Button()
        btn_ok.Text = "OK"
        btn_ok.Location = System.Drawing.Point(90, 100)
        btn_ok.Width = 75
        btn_ok.Height = 25
        btn_ok.DialogResult = WinForms.DialogResult.OK
        select_form.Controls.Add(btn_ok)
        
        btn_cancel = WinForms.Button()
        btn_cancel.Text = "Annuler"
        btn_cancel.Location = System.Drawing.Point(185, 100)
        btn_cancel.Width = 75
        btn_cancel.Height = 25
        btn_cancel.DialogResult = WinForms.DialogResult.Cancel
        select_form.Controls.Add(btn_cancel)
        
        select_form.AcceptButton = btn_ok
        select_form.CancelButton = btn_cancel
        
        if select_form.ShowDialog() == WinForms.DialogResult.OK:
            selected_label = cmb.SelectedItem
            selected_thickness = None
            for thickness, label in thick_dict.items():
                if label == selected_label:
                    selected_thickness = thickness
                    break
            
            if selected_thickness is not None:
                self._syncing = True
                try:
                    self.grid.ClearSelection()
                    objs = []
                    for i in range(self.grid.Rows.Count):
                        thickness_str = self.grid.Rows[i].Cells[1].Value
                        if "(" in thickness_str:
                            thickness_val = float(thickness_str.split("(")[0].strip())
                        else:
                            thickness_val = float(thickness_str)
                        
                        if abs(thickness_val - selected_thickness) < 0.001:
                            self.grid.Rows[i].Selected = True
                            obj_id_str = str(self.grid.Rows[i].Cells[12].Value)
                            for o in self.selected_objects:
                                if str(o) == obj_id_str:
                                    objs.append(o)
                                    break
                    
                    rs.UnselectAllObjects()
                    if objs:
                        rs.SelectObjects(objs)
                finally:
                    self._syncing = False# PARTIE 3C - TOUTE FIN - A COLLER APRS LA PARTIE 3B
                    
    def select_by_material(self, sender, e):
        raw_vals = [self.grid.Rows[i].Cells[10].Value for i in range(self.grid.Rows.Count)]
        mat_set = sorted({(str(v).strip()) for v in raw_vals if v is not None and str(v).strip() != ""})
        if not mat_set:
            return

        select_form = WinForms.Form()
        select_form.Text = "Selection par materiau"
        select_form.Width, select_form.Height = 350, 180
        select_form.StartPosition = WinForms.FormStartPosition.CenterParent
        select_form.TopMost = True
        select_form.FormBorderStyle = WinForms.FormBorderStyle.FixedDialog
        select_form.MaximizeBox = False
        select_form.MinimizeBox = False

        lbl = WinForms.Label()
        lbl.Text = "Selectionnez un materiau :"
        lbl.Location = System.Drawing.Point(20, 20)
        lbl.AutoSize = True
        select_form.Controls.Add(lbl)

        cmb = WinForms.ComboBox()
        cmb.Items.AddRange(Array[Object](mat_set))
        cmb.SelectedIndex = 0
        cmb.Location = System.Drawing.Point(20, 50)
        cmb.Width = 250
        cmb.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        select_form.Controls.Add(cmb)

        btn_ok = WinForms.Button()
        btn_ok.Text = "OK"
        btn_ok.Location = System.Drawing.Point(90, 100)
        btn_ok.Width = 75
        btn_ok.Height = 25
        btn_ok.DialogResult = WinForms.DialogResult.OK
        select_form.Controls.Add(btn_ok)

        btn_cancel = WinForms.Button()
        btn_cancel.Text = "Annuler"
        btn_cancel.Location = System.Drawing.Point(185, 100)
        btn_cancel.Width = 75
        btn_cancel.Height = 25
        btn_cancel.DialogResult = WinForms.DialogResult.Cancel
        select_form.Controls.Add(btn_cancel)

        select_form.AcceptButton = btn_ok
        select_form.CancelButton = btn_cancel

        if select_form.ShowDialog() == WinForms.DialogResult.OK:
            selected = (cmb.SelectedItem or "").strip().lower()
            self._syncing = True
            try:
                self.grid.ClearSelection()
                objs = []
                for i in range(self.grid.Rows.Count):
                    cell_val = self.grid.Rows[i].Cells[10].Value
                    cell_norm = ("" if cell_val is None else str(cell_val)).strip().lower()
                    if cell_norm == selected:
                        self.grid.Rows[i].Selected = True
                        obj_id_str = str(self.grid.Rows[i].Cells[12].Value)
                        for o in self.selected_objects:
                            if str(o) == obj_id_str:
                                objs.append(o)
                                break
                rs.UnselectAllObjects()
                if objs:
                    rs.SelectObjects(objs)
            finally:
                self._syncing = False
                
    def select_by_finish(self, sender, e):
        raw_vals = [self.grid.Rows[i].Cells[11].Value for i in range(self.grid.Rows.Count)]
        val_set = sorted({(str(v).strip()) for v in raw_vals if v is not None and str(v).strip() != ""})
        if not val_set:
            return

        select_form = WinForms.Form()
        select_form.Text = "Selection par finition"
        select_form.Width, select_form.Height = 350, 180
        select_form.StartPosition = WinForms.FormStartPosition.CenterParent
        select_form.TopMost = True
        select_form.FormBorderStyle = WinForms.FormBorderStyle.FixedDialog
        select_form.MaximizeBox = False
        select_form.MinimizeBox = False

        lbl = WinForms.Label()
        lbl.Text = "Selectionnez une finition :"
        lbl.Location = System.Drawing.Point(20, 20)
        lbl.AutoSize = True
        select_form.Controls.Add(lbl)

        cmb = WinForms.ComboBox()
        cmb.Items.AddRange(Array[Object](val_set))
        cmb.SelectedIndex = 0
        cmb.Location = System.Drawing.Point(20, 50)
        cmb.Width = 250
        cmb.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        select_form.Controls.Add(cmb)

        btn_ok = WinForms.Button()
        btn_ok.Text = "OK"
        btn_ok.Location = System.Drawing.Point(90, 100)
        btn_ok.Width = 75
        btn_ok.Height = 25
        btn_ok.DialogResult = WinForms.DialogResult.OK
        select_form.Controls.Add(btn_ok)

        btn_cancel = WinForms.Button()
        btn_cancel.Text = "Annuler"
        btn_cancel.Location = System.Drawing.Point(185, 100)
        btn_cancel.Width = 75
        btn_cancel.Height = 25
        btn_cancel.DialogResult = WinForms.DialogResult.Cancel
        select_form.Controls.Add(btn_cancel)

        select_form.AcceptButton = btn_ok
        select_form.CancelButton = btn_cancel

        if select_form.ShowDialog() == WinForms.DialogResult.OK:
            selected = (cmb.SelectedItem or "").strip().lower()
            self._syncing = True
            try:
                self.grid.ClearSelection()
                objs = []
                for i in range(self.grid.Rows.Count):
                    cell_val = self.grid.Rows[i].Cells[11].Value
                    cell_norm = ("" if cell_val is None else str(cell_val)).strip().lower()
                    if cell_norm == selected:
                        self.grid.Rows[i].Selected = True
                        obj_id_str = str(self.grid.Rows[i].Cells[12].Value)
                        for o in self.selected_objects:
                            if str(o) == obj_id_str:
                                objs.append(o)
                                break
                rs.UnselectAllObjects()
                if objs:
                    rs.SelectObjects(objs)
            finally:
                self._syncing = False

    def select_by_machining(self, sender, e):
        raw_vals = [self.grid.Rows[i].Cells[6].Value for i in range(self.grid.Rows.Count)]
        val_set = sorted({(str(v).strip()) for v in raw_vals if v is not None and str(v).strip() != ""})
        if not val_set:
            return

        select_form = WinForms.Form()
        select_form.Text = "Selection par usinage"
        select_form.Width, select_form.Height = 350, 180
        select_form.StartPosition = WinForms.FormStartPosition.CenterParent
        select_form.TopMost = True
        select_form.FormBorderStyle = WinForms.FormBorderStyle.FixedDialog
        select_form.MaximizeBox = False
        select_form.MinimizeBox = False

        lbl = WinForms.Label()
        lbl.Text = "Selectionnez un usinage :"
        lbl.Location = System.Drawing.Point(20, 20)
        lbl.AutoSize = True
        select_form.Controls.Add(lbl)

        cmb = WinForms.ComboBox()
        cmb.Items.AddRange(Array[Object](val_set))
        cmb.SelectedIndex = 0
        cmb.Location = System.Drawing.Point(20, 50)
        cmb.Width = 250
        cmb.DropDownStyle = WinForms.ComboBoxStyle.DropDownList
        select_form.Controls.Add(cmb)

        btn_ok = WinForms.Button()
        btn_ok.Text = "OK"
        btn_ok.Location = System.Drawing.Point(90, 100)
        btn_ok.Width = 75
        btn_ok.Height = 25
        btn_ok.DialogResult = WinForms.DialogResult.OK
        select_form.Controls.Add(btn_ok)

        btn_cancel = WinForms.Button()
        btn_cancel.Text = "Annuler"
        btn_cancel.Location = System.Drawing.Point(185, 100)
        btn_cancel.Width = 75
        btn_cancel.Height = 25
        btn_cancel.DialogResult = WinForms.DialogResult.Cancel
        select_form.Controls.Add(btn_cancel)

        select_form.AcceptButton = btn_ok
        select_form.CancelButton = btn_cancel

        if select_form.ShowDialog() == WinForms.DialogResult.OK:
            selected = (cmb.SelectedItem or "").strip().lower()
            self._syncing = True
            try:
                self.grid.ClearSelection()
                objs = []
                for i in range(self.grid.Rows.Count):
                    cell_val = self.grid.Rows[i].Cells[6].Value
                    cell_norm = ("" if cell_val is None else str(cell_val)).strip().lower()
                    if cell_norm == selected:
                        self.grid.Rows[i].Selected = True
                        obj_id_str = str(self.grid.Rows[i].Cells[12].Value)
                        for o in self.selected_objects:
                            if str(o) == obj_id_str:
                                objs.append(o)
                                break
                rs.UnselectAllObjects()
                if objs:
                    rs.SelectObjects(objs)
            finally:
                self._syncing = False

    
    def     select_rhino_object_from_grid(self, sender, e):
            """Selectionne l'objet Rhino correspondant  la/aux ligne(s) selectionnee(s) dans le grid (Liste  3D)."""
            if self._syncing:
                return
            # Essaye de cibler la colonne par son nom, sinon utilise l'index 10 (structure historique)
            try:
                id_col_index = self.grid.Columns["RhinoObjectID"].Index
            except Exception:
                id_col_index = 10

            self._syncing = True
            try:
                selected_rows = self.grid.SelectedRows
                if selected_rows and selected_rows.Count > 0:
                    objs = []
                    for row in selected_rows:
                        try:
                            obj_id_str = str(row.Cells[id_col_index].Value)
                        except Exception:
                            obj_id_str = ""
                        if obj_id_str:
                            for o in (self.selected_objects or []):
                                if str(o) == obj_id_str:
                                    objs.append(o)
                                    break
                    try:
                        rs.UnselectAllObjects()
                    except Exception:
                        pass
                    if objs:
                        rs.SelectObjects(objs)
            finally:
                self._syncing = False

    def     sync_rhino_selection(self, sender, e):
            """Synchronise la selection 3D Rhino vers le grid (3D  Liste). Appelee par un Timer WinForms."""
            
            # ================================================================
            # NOUVEAU V11 AUTO-REFRESH: Détection automatique changements
            # OPTIMISÉ: Cooldown 3s + Seuil 5% pour éviter refresh agressif
            # ================================================================
            if self.auto_refresh_enabled and self.selected_objects:
                import time
                now = time.time()
                
                # CORRECTION: Cooldown 3 secondes (pas 1s) pour éviter vibrations visuelles
                if not self._last_auto_refresh or (now - self._last_auto_refresh) >= 3.0:
                    geometry_changed = False
                    
                    for obj in self.selected_objects:
                        try:
                            bb = rs.BoundingBox(obj)
                            if not bb:
                                continue
                                
                            current_volume = self._calculate_volume(bb)
                            obj_id = str(obj)
                            old_volume = self._cached_volumes.get(obj_id, 0)
                            
                            # CORRECTION: Seuil 5% (pas 1%) - changements mineurs ignorés
                            if old_volume > 0:
                                percent_change = abs(current_volume - old_volume) / old_volume
                                if percent_change > 0.05:  # 5% minimum
                                    geometry_changed = True
                                    break
                        except:
                            pass
                    
                    # Refresh si changements détectés
                    if geometry_changed:
                        self._last_auto_refresh = now
                        try:
                            # Feedback visuel sur bouton refresh
                            if hasattr(self, 'btn_refresh'):
                                self.btn_refresh.BackColor = System.Drawing.Color.LightGreen
                                self.btn_refresh.Text = "Rafraichir (auto)"
                        except:
                            pass
                        
                        # Lancer refresh grid
                        self.refresh_grid()
                        
                        # Reset couleur après 800ms (thread séparé)
                        import threading
                        def reset_button_color():
                            time.sleep(0.8)
                            try:
                                if hasattr(self, 'btn_refresh'):
                                    self.btn_refresh.BackColor = System.Drawing.Color.LightGray
                                    self.btn_refresh.Text = "Rafraichir"
                            except:
                                pass
                        threading.Thread(target=reset_button_color, daemon=True).start()
            
            if self._syncing:
                return
            # Selection Rhino actuelle
            try:
                selected_objs = set(str(o) for o in (rs.SelectedObjects() or []))
            except Exception:
                selected_objs = set()
            if not hasattr(self, "grid") or self.grid is None:
                return
            # Retrouver l'index de la colonne cachee par son nom
            try:
                id_col_index = self.grid.Columns["RhinoObjectID"].Index
            except Exception:
                id_col_index = 10  # fallback

            # Lignes actuellement selectionnees dans le grid
            try:
                grid_selected = set(row.Index for row in self.grid.SelectedRows)
            except Exception:
                grid_selected = set()
            # Lignes qui DEVRAIENT etre selectionnees selon la selection Rhino
            rhino_selected = set()
            try:
                for i in range(self.grid.Rows.Count):
                    try:
                        obj_id = str(self.grid.Rows[i].Cells[id_col_index].Value or "")
                    except Exception:
                        obj_id = ""
                    if obj_id and obj_id in selected_objs:
                        rhino_selected.add(i)
            except Exception:
                pass

            if grid_selected == rhino_selected:
                return

            # Appliquer la selection cote grid sans reboucler
            self._syncing = True
            try:
                self.grid.ClearSelection()
                for i in rhino_selected:
                    try:
                        self.grid.Rows[i].Selected = True
                    except Exception:
                        pass
            finally:
                self._syncing = False





    def default_new_row(self, sender, e):
            """Configure les valeurs par defaut pour une nouvelle ligne dans la grille des materiaux"""
            try:
                row = e.Row
                if row.Cells[2].Value is None or str(row.Cells[2].Value).strip() == "":
                    row.Cells[2].Value = "AUTRES"
                if row.Cells[5].Value is None or str(row.Cells[5].Value).strip() == "":
                    row.Cells[5].Value = "pi2"
            except:
                pass

    def mat_changed(self, sender, e):
            """Recalcule le prix etendu lorsqu'une cellule est modifiee"""
            try:
                if e.RowIndex < 0:
                    return

                row = self.material_grid.Rows[e.RowIndex]
                if getattr(row, 'Tag', None) == "header":
                    return

                try:
                    prix_val = float(row.Cells[4].Value or 0)
                    type_vente = row.Cells[5].Value or "pi2"

                    if type_vente == "pi2":
                        prix_calc = prix_val * 32
                        row.Cells[7].Value = "%.2f" % prix_calc
                    elif type_vente == "pied lin.":
                        prix_calc = prix_val * 8
                        row.Cells[7].Value = "%.2f $/8pi" % prix_calc
                    elif type_vente == "pied-planche":
                        row.Cells[7].Value = "%.2f $/pi.pl." % prix_val
                    else:
                        row.Cells[7].Value = "%.2f $/un" % prix_val
                except:
                    row.Cells[7].Value = "0.00"
            except:
                pass


# FIN DE LA CLASSE PanelAnalyzer
# Fonction principale pour lancer l'application

def run_panel_analyzer():
    """Lance ou affiche l'analyseur de panneaux"""
    global _panel_analyzer_instance
    
    if _panel_analyzer_instance is not None:
        try:
            if _panel_analyzer_instance.form and not _panel_analyzer_instance.form.IsDisposed:
                _panel_analyzer_instance.form.BringToFront()
                _panel_analyzer_instance.form.Activate()
                return
        except:
            _panel_analyzer_instance = None
    
    objs = rs.GetObjects("Selectionner les panneaux  analyser", rs.filter.polysurface)
    if not objs:
        return
    
    analyzer = PanelAnalyzer()
    analyzer.selected_objects = objs
    _panel_analyzer_instance = analyzer
    
    form = analyzer.create_form()
    analyzer.form = form
    
    analyzer.refresh_grid()
    analyzer.update_machining_summary()
    analyzer.update_summary()
    
    # Demarre un Timer pour synchroniser la selection Rhino  Grid
    try:
        analyzer.timer = WinForms.Timer()
        analyzer.timer.Interval = 1500  # ms - OPTIMISÉ: 1.5s pour éviter refresh agressif
        analyzer.timer.Tick += analyzer.sync_rhino_selection
        analyzer.timer.Start()
    except Exception as _ex:
        pass

    form.Show()


# Point d'entree du script
if __name__ == "__main__":
    run_panel_analyzer()