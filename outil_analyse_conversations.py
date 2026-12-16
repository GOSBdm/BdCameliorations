import argparse
import re
from collections import Counter, defaultdict

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

SHEET = "ACTIVITES_ou_CLUB"

COLOR_LABELS = {
    "FFFF0000": "Erreur",
    "FF00B050": "Bon échange",
    "FF1F497D": "Fin abrupte",
}

CATEGORIES = [
    ("CAT1", "Mauvaise compréhension d'un mot (ville, activité, public...)"),
    ("CAT2", "Mauvaise information : activité inexistante ou info erronée"),
    ("CAT3", "Répétition de demande par le robot"),
    ("CAT4", "Ville ou piscine non reconnue par le robot"),
    ("CAT5", "Activité non reconnue par le robot"),
    ("CAT6", "Boucle de clarification / quiproquo (donnée déjà fournie redemandée)"),
    ("CAT7", "Question de présence répétée ('Vous êtes toujours là ?')"),
    ("CAT8", "Transfert vers un conseiller (non résolu par le robot)"),
    ("CAT9", "Refus de service (lien, adresse, message non communicable)"),
    ("CAT10", "Insatisfaction ou abandon de l'usager (insulte, stop...)"),
    ("CAT11", "Demande non aboutie / conversation sans réponse utile"),
    ("CAT12", "Échange satisfaisant, sans erreur identifiée"),
]

PATTERNS = [
    ("CAT4", [r"pas trouvé de piscine", r"pas réussi à identifier la piscine", r"piscine nommée"]),
    ("CAT5", [r"pas trouvé d'activité", r"activité appelée", r"n'existe pas d'activité", r"aucune activité"]),
    ("CAT2", [r"il n'existe pas", r"n'existe pas de bon", r"activité qui n'existe pas"]),
    ("CAT3", [r"je vous la répète", r"je répète"]),
    ("CAT7", [r"vous êtes toujours la"]),
    ("CAT8", [r"vous transfère", r"transférer vers la piscine", r"parler à un conseiller"]),
    ("CAT9", [r"pas envoyer de message", r"ne peux pas envoyer", r"ne peux pas communiquer de lien"]),
    ("CAT10", [r"\bputain\b", r"\bstop\b", r"au revoir sans réponse"]),
    ("CAT6", [r"pouvez-vous me préciser pour quelle piscine", r"pour quelle piscine souhaitez-vous"]),
    ("CAT1", [r"pas bien compris votre demande", r"je n'ai pas bien compris"]),
]

INSATISFACTION = ["évaluer votre satisfaction"]


def fill_rgb(cell):
    f = cell.fill
    if not f or not f.patternType:
        return None
    fg = f.fgColor
    if fg.type == "rgb":
        return fg.rgb
    if fg.type == "theme":
        return {0: "FFFFFFFF", 3: "FF1F497D"}.get(fg.theme)
    return None


def label(color):
    if color is None:
        return "Non évalué"
    return COLOR_LABELS.get(color, "Non évalué" if color in ("FFFFFFFF", "FFEBF5FB") else f"Autre ({color})")


def cell_text(ws, r, c):
    v = ws.cell(row=r, column=c).value
    return str(v).strip() if v is not None else ""


def parse_conversations(ws):
    convs = []
    cur = None
    for r in range(2, ws.max_row + 1):
        a = ws.cell(row=r, column=1).value
        if a not in (None, ""):
            if cur:
                convs.append(cur)
            cur = {
                "id": len(convs) + 1,
                "start": r,
                "duree": str(a),
                "color": fill_rgb(ws.cell(row=r, column=1)),
                "ville": cell_text(ws, r, 4),
                "rows": [],
            }
        if cur is not None:
            cur["rows"].append(r)
    if cur:
        convs.append(cur)
    return convs


def build_turns(ws, conv):
    turns = []
    for r in conv["rows"]:
        b = cell_text(ws, r, 2)
        c = cell_text(ws, r, 3)
        if b:
            turns.append({"row": r, "speaker": "Robot", "text": b, "cell": f"{SHEET}!B{r}"})
        if c:
            turns.append({"row": r, "speaker": "Usager", "text": c, "cell": f"{SHEET}!C{r}"})
    return turns


def align(turns):
    last_robot = None
    for t in turns:
        if t["speaker"] == "Robot":
            last_robot = t
            t["reply_to"] = None
        else:
            t["reply_to"] = last_robot["cell"] if last_robot else None
    return turns


def detect_categories(turns, conv):
    text_all = " ".join(t["text"] for t in turns).lower()
    user_text = " ".join(t["text"] for t in turns if t["speaker"] == "Usager").lower()
    blob = text_all + " " + user_text
    hits = {}
    for cat, pats in PATTERNS:
        for p in pats:
            for t in turns:
                if re.search(p, t["text"].lower()):
                    hits.setdefault(cat, []).append(t["cell"])
                    break
    if conv["color"] == "FF00B050" and not hits:
        hits["CAT12"] = [f"{SHEET}!A{conv['start']}"]
    return hits


def detect_intent(turns):
    u = " ".join(t["text"] for t in turns if t["speaker"] == "Usager").lower()
    for kw, name in [
        ("bébé nageur", "Bébés nageurs / éveil aquatique"),
        ("éveil aquatique", "Bébés nageurs / éveil aquatique"),
        ("aquagym", "Aquagym"),
        ("aquabike", "Aquabike"),
        ("aquafight", "Aquafight"),
        ("natation", "Cours de natation"),
        ("tarif", "Tarif"),
        ("prix", "Tarif"),
        ("réserver", "Réservation"),
        ("adresse", "Adresse"),
        ("horaire", "Horaires"),
        ("horaires", "Horaires"),
    ]:
        if kw in u:
            return name
    return "Autre / non précisé"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("output")
    args = ap.parse_args()

    wb = openpyxl.load_workbook(args.input)
    ws = wb[SHEET]
    convs = parse_conversations(ws)

    out = openpyxl.Workbook()
    ws_al = out.active
    ws_al.title = "Échanges alignés"

    headers = [
        "Conv n°", "Ligne source", "Durée", "Évaluation (couleur)", "Ville",
        "Tour n°", "Locuteur", "Texte", "Réplique robot associée (usager)",
        "Cellule source", "Catégories détectées", "Catégorie validée",
        "Cellule illustrative", "Commentaire",
    ]
    ws_al.append(headers)
    hdr_fill = PatternFill("solid", fgColor="FF1F497D")
    for c in range(1, len(headers) + 1):
        cell = ws_al.cell(row=1, column=c)
        cell.font = Font(bold=True, color="FFFFFFFF")
        cell.fill = hdr_fill
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    cat_stats = Counter()
    eval_stats = Counter()
    ville_eval = defaultdict(Counter)
    intent_eval = defaultdict(Counter)
    cat_cells = defaultdict(list)
    conv_rows = []

    for conv in convs:
        turns = align(build_turns(ws, conv))
        hits = detect_categories(turns, conv)
        intent = detect_intent(turns)
        ev = label(conv["color"])
        eval_stats[ev] += 1
        ville_eval[conv["ville"] or "Non renseignée"][ev] += 1
        intent_eval[intent][ev] += 1
        for cat, cells in hits.items():
            cat_stats[cat] += 1
            for cl in cells:
                if cl not in cat_cells[cat]:
                    cat_cells[cat].append(cl)
        for i, t in enumerate(turns, 1):
            cats = ";".join(sorted(hits.keys())) if t["speaker"] == "Robot" and i == 1 else ""
            ws_al.append([
                conv["id"], t["row"], conv["duree"], ev, conv["ville"],
                i, t["speaker"], t["text"],
                t["reply_to"] or "", t["cell"], cats, "", "", "",
            ])
            conv_rows.append((conv, t, hits))

    widths = [8, 12, 9, 18, 22, 8, 9, 80, 22, 22, 22, 18, 22, 30]
    for i, w in enumerate(widths, 1):
        ws_al.column_dimensions[get_column_letter(i)].width = w
    ws_al.freeze_panes = "A2"

    cat_list = ";".join(c[0] for c in CATEGORIES)
    dv = DataValidation(type="list", formula1='"' + ",".join(c[0] for c in CATEGORIES) + '"', allow_blank=True)
    ws_al.add_data_validation(dv)
    dv.add(f"L2:L{ws_al.max_row}")

    ws_cat = out.create_sheet("Catégories d'amélioration")
    ws_cat.append(["Code", "Catégorie", "Définition / mode d'emploi", "Cellules illustratives détectées"])
    for c in range(1, 5):
        cell = ws_cat.cell(row=1, column=c)
        cell.font = Font(bold=True, color="FFFFFFFF")
        cell.fill = hdr_fill
    defs = {
        "CAT1": "Le robot comprend un mot de travers (ville, nom d'activité, public). Pointer la cellule C contenant le mot mal compris.",
        "CAT2": "Le robot affirme une information fausse ou une activité qui n'existe pas. Pointer la cellule B contenant l'info erronée.",
        "CAT3": "Le robot répète une question déjà posée. Pointer la cellule B de la répétition.",
        "CAT4": "Nom de ville/piscine non reconnu ('pas trouvé de piscine nommée...'). Pointer la cellule B du refus + la cellule C du nom mal saisi.",
        "CAT5": "Activité non reconnue ('pas trouvé d'activité...'). Pointer la cellule B + la cellule C du nom d'activité.",
        "CAT6": "Le robot redemande une info déjà donnée (boucle de clarification). Pointer la cellule B de la redemande.",
        "CAT7": "'Vous êtes toujours là ?' posé sans suite. Pointer la cellule B concernée.",
        "CAT8": "Transfert systématique vers un conseiller ou la piscine. Pointer la cellule B du transfert.",
        "CAT9": "Le robot refuse de donner un lien/adresse ou d'envoyer un message. Pointer la cellule B du refus.",
        "CAT10": "Usager mécontent ou interrompt (insulte, 'stop'). Pointer la cellule C concernée.",
        "CAT11": "La demande de l'usager n'obtient aucune réponse utile avant la fin. Pointer la dernière cellule B.",
        "CAT12": "Échange fluide et résolu (ex. conversation verte). Pointer la cellule A de la conversation.",
    }
    for code, name in CATEGORIES:
        ws_cat.append([code, name, defs[code], "; ".join(cat_cells.get(code, [])[:15])])
    for i, w in enumerate([8, 55, 70, 60], 1):
        ws_cat.column_dimensions[get_column_letter(i)].width = w

    ws_syn = out.create_sheet("Synthèse")
    r = 1
    ws_syn.cell(row=r, column=1, value="SYNTHÈSE DE L'ANALYSE").font = Font(bold=True, size=14)
    r += 2
    ws_syn.cell(row=r, column=1, value=f"Nombre de conversations: {len(convs)}").font = Font(bold=True)
    r += 2
    ws_syn.cell(row=r, column=1, value="Répartition par évaluation (couleur colonne A)").font = Font(bold=True)
    r += 1
    for ev, n in eval_stats.most_common():
        ws_syn.cell(row=r, column=1, value=ev)
        ws_syn.cell(row=r, column=2, value=n)
        r += 1
    r += 1
    ws_syn.cell(row=r, column=1, value="Catégories d'amélioration détectées (nb conversations concernées)").font = Font(bold=True)
    r += 1
    names = dict(CATEGORIES)
    for cat, n in cat_stats.most_common():
        ws_syn.cell(row=r, column=1, value=f"{cat} - {names[cat]}")
        ws_syn.cell(row=r, column=2, value=n)
        r += 1
    r += 1
    ws_syn.cell(row=r, column=1, value="Évaluation par ville").font = Font(bold=True)
    r += 1
    ws_syn.cell(row=r, column=1, value="Ville").font = Font(bold=True)
    evs = sorted(eval_stats.keys())
    for j, ev in enumerate(evs):
        ws_syn.cell(row=r, column=2 + j, value=ev).font = Font(bold=True)
    r += 1
    for ville, ctr in sorted(ville_eval.items(), key=lambda kv: -sum(kv[1].values())):
        ws_syn.cell(row=r, column=1, value=ville)
        for j, ev in enumerate(evs):
            ws_syn.cell(row=r, column=2 + j, value=ctr.get(ev, 0))
        r += 1
    r += 1
    ws_syn.cell(row=r, column=1, value="Natures d'échanges (intention usager) x évaluation").font = Font(bold=True)
    r += 1
    ws_syn.cell(row=r, column=1, value="Nature d'échange").font = Font(bold=True)
    for j, ev in enumerate(evs):
        ws_syn.cell(row=r, column=2 + j, value=ev).font = Font(bold=True)
    r += 1
    for intent, ctr in sorted(intent_eval.items(), key=lambda kv: -sum(kv[1].values())):
        ws_syn.cell(row=r, column=1, value=intent)
        for j, ev in enumerate(evs):
            ws_syn.cell(row=r, column=2 + j, value=ctr.get(ev, 0))
        r += 1
    r += 2
    ws_syn.cell(row=r, column=1, value="NATURES QUI SE PASSENT BIEN").font = Font(bold=True)
    r += 1
    for intent, ctr in sorted(intent_eval.items(), key=lambda kv: -(kv[1].get("Bon échange", 0) + kv[1].get("Non évalué", 0) * 0)):
        if ctr.get("Bon échange", 0) or ctr.get("Erreur", 0) == 0:
            ws_syn.cell(row=r, column=1, value=f"- {intent}: {dict(ctr)}")
            r += 1
    r += 1
    ws_syn.cell(row=r, column=1, value="NATURES RÉCURRENTEMENT NON SATISFAISANTES").font = Font(bold=True)
    r += 1
    for intent, ctr in sorted(intent_eval.items(), key=lambda kv: -kv[1].get("Erreur", 0)):
        if ctr.get("Erreur", 0) > 0:
            ws_syn.cell(row=r, column=1, value=f"- {intent}: {dict(ctr)}")
            r += 1
    ws_syn.column_dimensions["A"].width = 80
    for col in "BCDEF":
        ws_syn.column_dimensions[col].width = 16

    out.save(args.output)

    print(f"Conversations: {len(convs)}")
    print(f"Évaluations: {dict(eval_stats)}")
    print(f"Catégories: { {k: v for k, v in cat_stats.most_common()} }")
    print(f"Fichier généré: {args.output}")


if __name__ == "__main__":
    main()
