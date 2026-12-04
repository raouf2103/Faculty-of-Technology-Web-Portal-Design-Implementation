import os, json, random, shutil, html, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
R = "/home/claude/ft-portail"
shutil.rmtree(R, ignore_errors=True)
for d in ("css", "js", "fonts", "images", "downloads"): os.makedirs(f"{R}/{d}")
shutil.copy("static/style.css", f"{R}/css/style.css"); shutil.copy("static/main.js", f"{R}/js/main.js")
for f in os.listdir("static/fonts"): shutil.copy(f"static/fonts/{f}", f"{R}/fonts/{f}")
shutil.copy("static/logo.png", f"{R}/images/logo.png"); shutil.copy("static/favicon.png", f"{R}/images/favicon.png")
E = html.escape
def w(p, s):
    p = f"{R}/{p}"; os.makedirs(os.path.dirname(p), exist_ok=True); open(p, "w", encoding="utf-8").write(s)

D = json.load(open("data.json"))
LV = {"L2": "Licence 2", "L3": "Licence 3", "M1": "Master 1", "M2": "Master 2"}
DAYS = ["Samedi", "Dimanche", "Lundi", "Mardi", "Mercredi", "Jeudi"]
SL = [("08:00", "09:30"), ("09:40", "11:10"), ("11:20", "12:50"), ("13:00", "14:30"), ("14:40", "16:10"), ("16:20", "17:50")]
rng = random.Random(2026)

# ---------------- Données de démonstration ----------------
NOMS = ["Benali","Haddad","Mansouri","Cherif","Boukhalfa","Rahmani","Zerrouki","Amrani","Belkacem","Tebbal","Ouali","Slimani","Khelifi","Meziane","Saadi","Bensalem","Hamidi","Lounis","Bouzid","Messaoudi","Kaci","Hadjadj","Taleb","Merabet","Bouras","Djerbi","Atmani","Sebti","Guerfi","Yousfi"]
PRE = ["Karim","Yacine","Omar","Rachid","Samir","Mourad","Nabil","Walid","Samira","Nadia","Amina","Lamia","Sabrina","Houda","Meriem","Soraya","Sofiane","Anis","Lilia","Nawel","Farid","Ilyes","Rym","Yasmine"]
ROOMS = ["AP3", "AP4", "AP5", "B23", "B36", "B38", "B41", "C310-INFO", "RC9/A-INFO", "A25", "B04", "AT14"]
PAT = [["Cours","TD","TP","TP",None,None],["Cours","Cours",None,"TD","TP",None],["TD","Cours","Cours",None,"TP",None],
       ["Cours",None,"TD","Cours",None,None],["Cours","TD",None,"TP","Cours",None],["Cours",None,None,None,None,None]]
POOL = {
 "meca": {"Génie Mécanique": ["Thermodynamique","Mécanique des fluides","Fabrication mécanique","Résistance des matériaux","Conception assistée (CAO)","Vibrations mécaniques","Transfert thermique","Maintenance industrielle"],
          "Électromécanique": ["Machines électriques","Électronique de puissance","Automatique","Électrotechnique fondamentale","Commande des machines","Réseaux électriques","Capteurs et instrumentation","Énergies renouvelables"]},
 "procedes": {"Génie des Procédés": ["Opérations unitaires","Transfert de chaleur","Cinétique chimique","Thermodynamique chimique","Régulation de procédés","Génie de la réaction","Procédés pétrochimiques","Traitement des eaux"]},
 "civil": {"Génie Civil": ["Béton armé","Mécanique des sols","Résistance des matériaux","Hydraulique générale","Routes et ouvrages d'art","Topographie","Structures métalliques","Matériaux de construction"]}}
LEVELS = {"Électromécanique": ["L3", "M1", "M2"]}

def demo_dept(slug):
    people = rng.sample([(p, n) for p in PRE for n in NOMS], 14)
    T = [dict(name=f"{p} {n}", email=f"{p[0].lower()}.{n.lower()}@example.com", mods=set(), specs=set()) for p, n in people]
    secs = []
    for spec, mods in POOL[slug].items():
        for li, lvl in enumerate(LEVELS.get(spec, ["L2", "L3", "M1", "M2"])):
            cells, k = [], li * 2
            for d, row in enumerate(PAT):
                for s, kind in enumerate(row):
                    if not kind: continue
                    mi = k % len(mods); t = T[(mi + li * 3) % len(T)]; k += 1
                    t["mods"].add(f"{mods[mi]} ({LV[lvl]})"); t["specs"].add(spec)
                    cells.append([d, s, mods[mi], kind, "", ROOMS[(d * 3 + s) % len(ROOMS)], t["name"].split()[1], t["email"], 0])
            code = "".join(x[0] for x in spec.split() if x[0].isalpha()).upper() + "-" + lvl
            secs.append(dict(id=code, code=code, lvl=lvl, spec=spec, label=f"{LV[lvl]} – {spec}", cells=cells))
    for t in T: t["mods"] = sorted(t["mods"]); t["specs"] = sorted(t["specs"])
    return secs, T

DEPTS = [
 dict(slug="dise", ab="DISE", name="Ingénierie des Systèmes Électriques", color="#1459b8", demo=False,
      desc="Cinq spécialités, de la Licence 2 au Master 2 : Télécommunications, Automatique, Électronique, Électrotechnique et Biomédical.",
      sections=D["sections"], teachers=D["teachers"]),
 dict(slug="meca", ab="GM", name="Génie Mécanique", color="#b5470c", demo=True, desc="Deux spécialités : Génie Mécanique et Électromécanique. Conception, fabrication, énergétique et maintenance industrielle."),
 dict(slug="procedes", ab="GP", name="Génie des Procédés", color="#0b7a6e", demo=True, desc="Transformation de la matière, réaction chimique, régulation et traitement des eaux, du laboratoire à l'usine."),
 dict(slug="civil", ab="GC", name="Génie Civil", color="#8a5a14", demo=True, desc="Structures, géotechnique, hydraulique, routes et ouvrages d'art : former les ingénieurs qui construisent."),
]
for d in DEPTS:
    if d["demo"]: d["sections"], d["teachers"] = demo_dept(d["slug"])
    d["specs"] = list(dict.fromkeys(s["spec"] for s in d["sections"]))
NT = sum(len(d["teachers"]) for d in DEPTS); NS = sum(len(d["sections"]) for d in DEPTS)

# ---------------- Listes d'étudiants (XLSX) ----------------
HDR = ["Année du bac", "Matricule", "Nom", "Prénom", "Groupe"]
def xlsx(path, rows):
    wb = Workbook(); ws = wb.active; ws.title = "Liste"; ws.append(HDR)
    for r in rows: ws.append([int(r[0]) if str(r[0]).isdigit() else r[0], r[1], r[2], r[3], r[4]])
    for c in ws[1]: c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="1459B8"); c.alignment = Alignment(horizontal="center")
    for col, wd in zip("ABCDE", (14, 14, 24, 28, 14)): ws.column_dimensions[col].width = wd
    ws.freeze_panes = "A2"; ws.auto_filter.ref = f"A1:E{ws.max_row}"
    os.makedirs(os.path.dirname(path), exist_ok=True); wb.save(path)
BAC = {"L2": [2022, 2022, 2022, 2021], "L3": [2021, 2021, 2022, 2020], "M1": [2020, 2020, 2021, 2019], "M2": [2019, 2019, 2020, 2018]}
def fake_list(sec):
    n = rng.randint(24, 32); out = []; seen = set()
    while len(out) < n:
        nm, pr = rng.choice(NOMS).upper(), rng.choice(PRE).upper()
        mat = f"3{rng.choice([1,1,1,1,3])}{rng.randint(0,999999):06d}"
        if (nm, pr) in seen: continue
        seen.add((nm, pr)); out.append([rng.choice(BAC[sec["lvl"]]), mat, nm, pr, sec["id"].replace("-", "_")])
    return sorted(out, key=lambda r: r[2])
allst = sorted([r for g in D["real"].values() for r in g], key=lambda r: (r[2], r[3]))
cut = [0, 25, 49, 73, len(allst)]
REAL = {}
for si, sec in enumerate("AB"):
    rows = []
    for gi in (1, 2):
        ch = allst[cut[si * 2 + gi - 1]:cut[si * 2 + gi]]
        rows += [[r[0], r[1], r[2], r[3], f"M2RT_{sec}_G{gi}"] for r in ch]
    REAL["MRT25/" + sec] = rows
LISTS = {}
for d in DEPTS:
    L = []
    for sc in d["sections"]:
        fn = f"{d['slug']}/{sc['id']}.xlsx"; real = sc["code"] in REAL
        rows = REAL[sc["code"]] if real else fake_list(sc); xlsx(f"{R}/downloads/{fn}", rows)
        lab = sc["label"] + (", groupes 1 et 2" if real else "")
        L.append(dict(spec=sc["spec"], lvl=sc["lvl"], label=lab, n=len(rows), file=fn, real=real))
    LISTS[d["slug"]] = L
NL = sum(len(v) for v in LISTS.values())

# ---------------- Gabarits HTML ----------------
FAV = "images/favicon.png"
FT_MAIL = "contactft@univ-boumerdes.dz"; FT_TEL = "+213 (0) 24 24 14 99"; ADDR = "Cité Frantz Fanon, 35000 Boumerdès, Algérie"
MOODLE = "https://elearning.univ-boumerdes.dz"; SUPPORT = "support_moodle@univ-boumerdes.dz"
MONTHS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."]
NEWS = [
 ("2026-11-06", "Vie étudiante", "Réclamations : un formulaire par département", "Chaque département dispose d'un formulaire de réclamation en ligne. Votre demande reçoit un numéro de suivi à conserver.", ""),
 ("2026-11-06", "Conférences", "Conférences et journées scientifiques", "Les conférences, séminaires et journées d'étude organisés à la faculté seront publiés sur cette page. Pensez à la consulter régulièrement.", ""),
 ("2026-11-05", "Clubs", "Adhésion aux clubs scientifiques", "Les clubs scientifiques accueillent de nouveaux membres : électronique, informatique, robotique, entrepreneuriat. Rapprochez-vous du service des activités scientifiques et culturelles.", ""),
 ("2026-11-04", "Concours", "Concours de programmation et d'innovation", "Les étudiants intéressés par les compétitions de programmation, de robotique ou d'innovation peuvent constituer leur équipe auprès de leur département.", ""),
 ("2026-11-03", "Examens", "Calendrier des examens du semestre 1", "Le calendrier des examens sera publié ici dès sa validation par les départements. Les étudiants sont invités à le consulter régulièrement.", ""),
 ("2026-11-02", "Académique", "Moodle : connexion avec le matricule", "Les étudiants se connectent à la plateforme e-learning de l'université avec leur matricule. En cas de difficulté, écrire à support_moodle@univ-boumerdes.dz.", ""),
 ("2026-10-29", "Académique", "Emplois du temps du semestre 1 mis à jour", "Les emplois du temps de toutes les sections du département DISE ont été mis à jour le 29 octobre 2026. Consultez-les et téléchargez-les en PDF.", "DISE")]
CATS = ["Académique", "Examens", "Concours", "Clubs", "Conférences", "Vie étudiante"]
ROLES = [("Doyen de la faculté", "Pr. SAIDI Mohamed"), ("Vice-doyen chargé des études et des questions liées aux étudiants", ""),
         ("Vice-doyen chargé de la post-graduation, de la recherche scientifique et des relations extérieures", ""), ("Secrétaire général de la faculté", "")]
def sitemap(r):
    li = ""
    for d in DEPTS:
        sub = "".join(f'<li><a href="{r}{d["slug"]}/{u}">{t}</a></li>' for u, t in PAGES[1:])
        li += f'<li><a href="{r}{d["slug"]}/index.html">{E(d["name"])}</a><ul>{sub}</ul></li>'
    top = "".join(f'<li><a href="{r}{u}">{t}</a></li>' for u, t in [("annonces.html", "Annonces"), ("moodle.html", "Accès Moodle"), ("contact.html", "Contact"), ("apropos.html", "À propos de la faculté")])
    return f'<ul class="sitemap"><li><a href="{r}index.html">Accueil du portail</a><ul>{li}{top}</ul></li></ul>'
PAGES = [("index.html", "Accueil"), ("emplois.html", "Emplois du temps"), ("enseignants.html", "Enseignants"), ("listes.html", "Listes des étudiants"), ("reclamation.html", "Réclamation")]

def page(title, desc, body, r="", d=None, cur="", extra=""):
    if d:
        nav = f'<a href="{r}index.html">Portail</a>' + "".join(f'<a href="{u}"' + (' aria-current="page"' if u == cur else "") + f'>{t}</a>' for u, t in PAGES)
        style, bd = f' style="--accent:{d["color"]}"', f' data-dept="{d["slug"]}"'
    else:
        nav = "".join(f'<a href="{u}"' + (' aria-current="page"' if u == cur else "") + f'>{t}</a>' for u, t in [("index.html", "Accueil"), ("index.html#departements", "Départements"), ("annonces.html", "Annonces"), ("contact.html", "Contact")])
        style = bd = ""
    return f'''<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="{E(desc)}">
<meta name="keywords" content="Faculté de Technologie, UMBB, Boumerdès, départements, emplois du temps, enseignants, listes des étudiants, réclamation, Moodle">
<title>{E(title)} - Portail FT</title>
<link rel="icon" href="{r}{FAV}">
<link rel="stylesheet" href="{r}css/style.css">
<script>try{{if(localStorage.getItem("theme")==="dark")document.documentElement.setAttribute("data-theme","dark")}}catch(e){{}}</script>
<noscript><style>.ttb[hidden]{{display:block!important}}</style></noscript>
</head>
<body{bd}{style}>
<a class="skip" href="#main">Aller au contenu</a>
<header class="top"><div class="wrap bar">
<a class="brand" href="{r}index.html"><span class="badge-logo"><img src="{r}images/logo.png" alt="" width="46" height="33"></span><span>Portail FT<small>Faculté de Technologie, UMBB</small></span></a>
<button class="icon-btn burger" type="button" aria-label="Ouvrir le menu" aria-expanded="false">☰</button>
<nav class="nav" id="nav" aria-label="Navigation principale">{nav}</nav>
<a class="btn moodle-btn" href="{r}moodle.html">Moodle</a>
<button class="icon-btn theme" type="button" aria-label="Basculer entre thème clair et sombre">Thème</button>
</div></header>
<main id="main">
{body}
</main>
<footer class="foot"><div class="wrap"><div class="cols">
<div><span class="badge-logo"><img src="{r}images/logo.png" alt="Université M'Hamed Bougara de Boumerdès" width="46" height="33"></span><p style="margin-top:.8rem">Faculté de Technologie<br>Université M'Hamed Bougara de Boumerdès<br>{ADDR}</p></div>
<div><h2>Le portail</h2><ul><li><a href="{r}index.html#departements">Départements</a></li><li><a href="{r}annonces.html">Annonces</a></li><li><a href="{r}contact.html">Contact</a></li><li><a href="{r}apropos.html">À propos</a></li></ul></div>
<div><h2>Ressources</h2><ul><li><a href="{r}moodle.html">Moodle</a></li><li><a href="https://ft.univ-boumerdes.dz/">Site de la faculté</a></li><li><a href="https://www.univ-boumerdes.dz/">Site de l'université</a></li><li><a href="https://www.facebook.com/UMBB.FT.officiel">Page Facebook</a></li></ul></div>
<div><h2>Nous joindre</h2><ul><li><a href="mailto:{FT_MAIL}">{FT_MAIL}</a></li><li>{FT_TEL}</li><li><a href="{r}contact.html">Tous les contacts</a></li></ul></div>
<p class="copy">© 2026-2027 Faculté de Technologie, UMBB. Projet du module Technologies du Web, M2RT.</p></div></div></footer>
{extra}<script src="{r}js/main.js"></script>
</body>
</html>
'''

def head(d, title, lead, label):
    demo = '<span class="demo">Données de démonstration</span>' if d["demo"] else ""
    return f'''<section class="hero small solo"><div class="wrap"><div>
<nav class="crumb" aria-label="Fil d'Ariane"><a href="../index.html">Portail</a> / <a href="index.html">{E(d["ab"])}</a> / {label}</nav>
<h1>{title}</h1><p class="lead">{lead}</p>{demo}</div></div></section>'''

def hero_small(title, lead, label):
    return f'''<section class="hero small solo"><div class="wrap"><div><nav class="crumb" aria-label="Fil d'Ariane"><a href="index.html">Portail</a> / {label}</nav><h1>{title}</h1><p class="lead">{lead}</p></div></div></section>'''

def news_item(n):
    y, m, dd = n[0].split("-"); dep = f'<span class="cat">{n[4]}</span>' if n[4] else ""
    return (f'<article class="news-item" data-cat="{E(n[1])}"><div class="dateb"><b>{int(dd)}</b><span>{MONTHS[int(m) - 1]} {y}</span></div>'
            f'<div><h3>{E(n[2])}</h3><p>{E(n[3])}</p><span class="cat">{E(n[1])}</span>{dep}</div></article>')

# ----- Accueil du portail -----
rows = "".join(f'''<a class="row" style="--accent:{d["color"]}" href="{d["slug"]}/index.html"><span class="mono">{E(d["ab"])}</span><div><h3>{E(d["name"])}</h3><p class="muted">{E(d["desc"])}</p>
<ul class="chips">{"".join(f'<li class="chip">{E(x)}</li>' for x in d["specs"])}</ul></div><span class="btn">Ouvrir</span></a>''' for d in DEPTS)
w("index.html", page("Accueil", "Portail de la Faculté de Technologie de l'UMBB : emplois du temps, enseignants, listes d'étudiants, annonces et accès à Moodle pour chaque département.", f'''
<section class="hero"><div class="wrap"><div>
<h1>Faculté de Technologie<br>Université de Boumerdès</h1>
<p class="lead">Retrouvez les emplois du temps, les enseignants, les listes d'étudiants et les annonces de votre département, et accédez à vos cours sur Moodle.</p>
<div class="cta"><a class="btn" href="#departements">Choisir mon département</a><a class="btn ghost" href="moodle.html">Se connecter à Moodle</a></div>
<div class="qlinks"><a href="annonces.html">Annonces</a><a href="dise/emplois.html">Emploi du temps DISE</a><a href="dise/reclamation.html">Réclamation</a><a href="contact.html">Contact</a></div></div>
<div class="hero-art"><img src="images/logo.png" alt="Université M'Hamed Bougara de Boumerdès" width="240" height="174"><p>Université M'Hamed Bougara<br>de Boumerdès</p></div></div></section>
<section class="sec"><div class="wrap"><h2>À la une</h2><p class="lead">Les dernières annonces de la faculté.</p><div class="news">{"".join(news_item(n) for n in NEWS[:3])}</div>
<p style="margin-top:1.2rem"><a class="btn ghost" href="annonces.html">Toutes les annonces</a></p></div></section>
<section class="sec" id="departements"><div class="wrap"><h2>Les départements</h2><p class="lead">Choisissez le vôtre pour accéder à ses pages.</p><div class="rows">{rows}</div></div></section>
<section class="sec"><div class="wrap"><h2>Plan du site</h2><p class="lead">Toutes les pages du portail.</p><div class="card">{sitemap("")}</div></div></section>''', cur="index.html"))

# ----- Annonces -----
pills = '<button class="pill" type="button" data-cat="" aria-pressed="true">Toutes</button>' + "".join(f'<button class="pill" type="button" data-cat="{c}" aria-pressed="false">{c}</button>' for c in CATS)
w("annonces.html", page("Annonces", "Annonces de la Faculté de Technologie : examens, concours, clubs, conférences et vie étudiante.", hero_small("Annonces", "Examens, concours, clubs, conférences et vie étudiante.", "Annonces") + f'''
<section class="sec"><div class="wrap"><div class="pills" role="group" aria-label="Filtrer par catégorie">{pills}</div><h2 class="sr-only">Liste des annonces</h2><div class="news">{"".join(news_item(n) for n in NEWS)}</div></div></section>''', cur="annonces.html"))

# ----- Accès Moodle -----
w("moodle.html", page("Accès Moodle", "Accès à la plateforme e-learning Moodle de l'Université de Boumerdès avec votre matricule.", hero_small("Accès Moodle", "La plateforme e-learning de l'université : cours, TD, TP et ressources de chaque module.", "Moodle") + f'''
<section class="sec"><div class="wrap split"><div class="card"><h2>Se connecter</h2>
<form id="moodle" data-url="{MOODLE}/login/index.php" novalidate>
<div class="field"><label for="mat">Votre matricule (facultatif)</label><input id="mat" autocomplete="username" inputmode="text" placeholder="Ex. 31030077"><span class="err" id="e-mat"></span></div>
<p class="muted small">Votre matricule est copié pour que vous puissiez le coller dans le champ « Identifiant » de Moodle. Le mot de passe se saisit uniquement sur Moodle : ce portail ne le voit jamais.</p>
<p class="ok" id="matok" role="status" hidden>Matricule copié. Collez-le dans le champ Identifiant.</p>
<button class="btn" type="submit">Ouvrir Moodle</button></form></div>
<div><h2>Comment ça marche</h2><ol class="steps"><li><span>Cliquez sur « Ouvrir Moodle » : la plateforme de l'université s'ouvre dans un nouvel onglet.</span></li>
<li><span>Saisissez votre matricule dans le champ Identifiant, en minuscules s'il contient des lettres.</span></li>
<li><span>Saisissez votre mot de passe Moodle, puis choisissez votre cours : le cours, les TD et les TP sont dans la même page.</span></li></ol>
<p>Un problème de connexion ? Écrivez à <a href="mailto:{SUPPORT}">{SUPPORT}</a> ou consultez le <a href="https://www.univ-boumerdes.dz/GUIDEMoodle2024etudiants.pdf">guide de l'étudiant</a>.</p>
<p><a href="{MOODLE}">{MOODLE.replace("https://", "")}</a></p></div></div></section>''', cur="moodle.html"))

# ----- Contact -----
def mail_role(role):
    return f"mailto:{FT_MAIL}?subject=" + role.replace(" ", "%20").replace("'", "%27").replace(",", "%2C")
cards = ""
for role, name in ROLES:
    cards += f'<div class="ct"><h3>{E(role)}</h3>{"<p class=name>" + E(name) + "</p>" if name else ""}<a class="btn sm" href="{mail_role("À l’attention : " + role)}">Écrire</a></div>'
for d in DEPTS:
    nm = "Pr. MESSAFER Tahar" if d["slug"] == "civil" else ""
    cards += f'<div class="ct" id="chef-{d["slug"]}"><h3>Chef du département {E(d["name"])}</h3>{"<p class=name>" + nm + "</p>" if nm else ""}<a class="btn sm" href="{mail_role("À l’attention du chef du département " + d["name"])}">Écrire</a></div>'
dest = "".join(f'<option value="{FT_MAIL}">{E(x)}</option>' for x in ["Secrétariat de la faculté", "Doyen", "Vice-doyen des études", "Vice-doyen de la post-graduation"] + [f"Chef du département {d['ab']}" for d in DEPTS])
w("contact.html", page("Contact", "Contacter la Faculté de Technologie : secrétariat, doyen, vice-doyens, chefs de département, support Moodle.", hero_small("Contactez-nous", "Le secrétariat de la faculté, le décanat, les départements et le support Moodle.", "Contact") + f'''
<section class="sec"><div class="wrap"><h2>Faculté de Technologie</h2>
<div class="ctgrid"><div class="ct"><h3>Secrétariat de la faculté</h3><p><a href="mailto:{FT_MAIL}">{FT_MAIL}</a><br>{FT_TEL}</p><p class="muted small">{ADDR}</p></div>
<div class="ct"><h3>Support Moodle</h3><p><a href="mailto:{SUPPORT}">{SUPPORT}</a></p><p class="muted small">Problèmes de connexion ou de compte.</p></div>
<div class="ct"><h3>Réseaux sociaux</h3><p><a href="https://www.facebook.com/UMBB.FT.officiel">Page Facebook officielle</a></p><p class="muted small">Annonces et actualités de la faculté.</p></div></div></div></section>
<section class="sec"><div class="wrap"><h2>Décanat et départements</h2><p class="lead">Chaque bouton ouvre un message adressé au secrétariat de la faculté, avec le destinataire dans l'objet.</p><div class="ctgrid">{cards}</div></div></section>
<section class="sec"><div class="wrap split"><div class="card"><h2>Écrire un message</h2><p class="ok" id="csent" role="status" hidden>Votre messagerie s'ouvre avec le message prêt à envoyer.</p>
<form id="contactf" class="form" novalidate>
<div class="field full"><label for="cd">Destinataire</label><select id="cd">{dest}</select></div>
<div class="field"><label for="cn">Nom complet</label><input id="cn" autocomplete="name"><span class="err" id="e-cn"></span></div>
<div class="field"><label for="cm">Votre email</label><input id="cm" type="email" autocomplete="email"><span class="err" id="e-cm"></span></div>
<div class="field full"><label for="co">Objet</label><input id="co"><span class="err" id="e-co"></span></div>
<div class="field full"><label for="cx">Message</label><textarea id="cx" rows="5"></textarea><span class="err" id="e-cx"></span></div>
<div class="field full"><button class="btn" type="submit">Préparer le message</button></div></form></div>
<div><h2>Coordonnées</h2><p>Faculté de Technologie, campus ouest<br>Université M'Hamed Bougara de Boumerdès<br>{ADDR}</p><p><a class="btn ghost" href="https://www.openstreetmap.org/search?query=Facult%C3%A9%20de%20Technologie%20Boumerd%C3%A8s">Voir sur la carte</a></p>
<p class="muted small">Les noms du décanat sont tirés des documents officiels de la faculté. Pour joindre une personne précise, utilisez le secrétariat.</p></div></div></section>''', cur="contact.html"))

# ----- À propos -----
w("apropos.html", page("À propos", "Présentation de la Faculté de Technologie de l'UMBB, coordonnées et origine des données du portail.", hero_small("À propos de la faculté", "Une des facultés de l'Université M'Hamed Bougara de Boumerdès, installée sur le campus ouest.", "À propos") + f'''
<section class="sec"><div class="wrap split"><div><h2>La faculté</h2>
<p>La Faculté de Technologie a été créée en 2019 lors de la restructuration de l'université. Elle regroupe quatre départements : Ingénierie des Systèmes Électriques, Génie Mécanique, Génie Civil et Génie des Procédés.</p>
<p>Elle forme des licenciés, des masters et des doctorants dans les domaines de l'ingénierie et de la technologie.</p>
<div class="cta" style="margin-top:0"><a class="btn" href="https://ft.univ-boumerdes.dz/">Site officiel de la faculté</a><a class="btn ghost" href="contact.html">Nous contacter</a></div></div>
<div><h2>Les départements</h2><ul>{"".join(f'<li><a href="{d["slug"]}/index.html">{E(d["name"])}</a></li>' for d in DEPTS)}</ul></div></div></section>
<section class="sec"><div class="wrap"><h2>Origine des données de ce portail</h2>
<p>Ce portail est un projet pédagogique. Les données ne sont pas toutes de la même nature, voici la liste exacte :</p>
<ul><li><strong>Département DISE, emplois du temps :</strong> document officiel du semestre 1 de 2026/2027 (dernier changement le 29/10/2026).</li>
<li><strong>Département DISE, enseignants :</strong> liste d'adresses email 2026-2027.</li>
<li><strong>Listes d'étudiants :</strong> réelles pour le Master 2 Réseaux et Télécommunications (sections A et B), de démonstration pour toutes les autres.</li>
<li><strong>Génie Mécanique, Génie des Procédés, Génie Civil :</strong> données de démonstration, signalées sur chaque page.</li>
<li><strong>Annonces :</strong> exemples à remplacer par les annonces réelles de la faculté.</li></ul></div></section>''', cur="apropos.html"))

# ----- Pages de département -----
def tt_table(s):
    cells = {(c[0], c[1]): c for c in s["cells"]}
    th = "".join(f'<th scope="col" data-day="{i}">{n}</th>' for i, n in enumerate(DAYS))
    body = ""
    for si, (a, b) in enumerate(SL):
        tds = ""
        for di in range(6):
            c = cells.get((di, si))
            if not c: tds += '<td class="free"><span class="sr-only">Libre</span></td>'; continue
            _, _, mod, kind, g, room, ens, mail, onl = c
            k = {"Cours": "k-c", "TD": "k-d", "TP": "k-t"}[kind]
            e = f'<a href="mailto:{E(mail)}">{E(ens)}</a>' if mail else E(ens)
            tds += (f'<td class="{k}" data-d="{di}" data-from="{a}" data-to="{b}"><b>{E(mod)}{"<em class=ol>En ligne</em>" if onl else ""}</b>'
                    f'<span class="meta"><i>{kind}</i>{" groupe " + g if g else ""}, {E(room)}</span><span class="ens">{e}</span></td>')
        body += f'<tr><th scope="row">{a} - {b}</th>{tds}</tr>'
    table = f'<div class="tw"><table class="tt"><caption>{E(s["label"])}</caption><thead><tr><th scope="col">Horaire</th>{th}</tr></thead><tbody>{body}</tbody></table></div>'
    return table

def tt_block(s, slug):
    return (f'<section class="ttb" id="s-{s["id"]}" data-spec="{E(s["spec"])}" data-lvl="{s["lvl"]}" data-label="{E(s["label"])}" hidden>'
            f'<div class="dlbar"><a class="btn sm" href="../downloads/{slug}/emplois/{s["id"]}.pdf" download>Télécharger en PDF</a></div>{tt_table(s)}</section>')

for d in DEPTS:
    s_, r = d["slug"], "../"
    nl = len(LISTS[s_])
    demo = '<span class="demo">Données de démonstration</span>' if d["demo"] else ""
    quick = "".join(f'<dt><a href="{u}">{t}</a></dt><dd>{x}</dd>' for u, t, x in [
        ("emplois.html", "Emplois du temps", "Consultez et téléchargez l'emploi du temps de votre section, du samedi au jeudi."),
        ("enseignants.html", "Enseignants", "Retrouvez les enseignants, leurs modules et leur adresse email."),
        ("listes.html", "Listes des étudiants", "Téléchargez la liste de votre niveau au format Excel."),
        ("reclamation.html", "Réclamation", "Un formulaire contrôlé et un historique de vos dépôts.")])
    w(f"{s_}/data.js", "window.DEPT=" + json.dumps(dict(sections=[dict(id=s["id"], label=s["label"], spec=s["spec"], lvl=s["lvl"], cells=[c[:7] for c in s["cells"]]) for s in d["sections"]]), ensure_ascii=False, separators=(",", ":")) + ";")
    w(f"{s_}/index.html", page(d["ab"], f"{d['name']} : accueil, plan du site, emplois du temps, enseignants, listes des étudiants et réclamations.", f'''
<section class="hero"><div class="wrap"><div>
<nav class="crumb" aria-label="Fil d'Ariane"><a href="../index.html">Portail</a> / {E(d["ab"])}</nav>
<h1>{E(d["name"])}</h1><p class="lead">{E(d["desc"])}</p>
<ul class="chips">{"".join(f'<li class="chip">{E(x)}</li>' for x in d["specs"])}</ul>{demo}
<div class="cta"><a class="btn" href="emplois.html">Mon emploi du temps</a><a class="btn ghost" href="reclamation.html">Déposer une réclamation</a><a class="btn ghost" href="../contact.html#chef-{s_}">Contacter le département</a></div></div>
<aside class="today" aria-labelledby="th"><h2 id="th">Aujourd'hui, <span id="tday">…</span></h2>
<label for="tsec">Ma section</label><select id="tsec"></select><p id="tinfo" class="muted small" aria-live="polite">Activez JavaScript pour voir vos séances du jour.</p><ol class="tl" id="tlist"></ol></aside></div></section>
<section class="sec"><div class="wrap"><h2>Dans ce département</h2><dl class="dl">{quick}</dl></div></section>
<section class="sec" id="plan"><div class="wrap"><h2>Plan du site</h2><p class="lead">Les pages du département et du portail.</p><div class="card">{sitemap(r)}</div></div></section>''', r, d, "index.html", '<script src="data.js"></script>\n'))

    nof = '<noscript><style>.ttb[hidden]{display:block!important}</style></noscript>'
    stamp = "Document officiel, dernier changement le 29/10/2026 à 14:12." if not d["demo"] else "Emplois du temps de démonstration."
    w(f"{s_}/emplois.html", page("Emplois du temps", f"Emplois du temps du département {d['name']} : choisissez votre spécialité, votre niveau et votre section.", head(d, "Emplois du temps", "Choisissez votre section. Votre choix est mémorisé et la séance en cours est entourée.", "Emplois du temps") + f'''
<section class="sec"><div class="wrap"><div class="toolbar">
<label>Spécialité<select id="fspec"><option value="">Toutes</option></select></label>
<label>Niveau<select id="flvl"><option value="">Tous</option></select></label>
<label>Section<select id="fsec"></select></label>
<button class="btn ghost" id="print" type="button">Imprimer</button></div>
<p id="nosec" class="card" hidden>Aucune section ne correspond à ces filtres. Choisissez une autre spécialité ou un autre niveau.</p>
{"".join(tt_block(s, s_) for s in d["sections"])}
<div class="legend"><span>Cours</span><span class="k-d">TD</span><span class="k-t">TP</span><span class="small muted" style="background:none;box-shadow:none">{stamp}</span></div></div></section>''', r, d, "emplois.html"))

    rowsT = ""
    for t in d["teachers"]:
        mods = t["mods"]; chips = "".join(f'<li class="chip">{E(m)}</li>' for m in mods[:4])
        if len(mods) > 4: chips += f'<li class="chip" title="{E(", ".join(mods[4:]))}">+{len(mods) - 4} autres</li>'
        sp = "|".join(t["specs"]); q = f'{t["name"]} {t["email"]} {" ".join(mods)}'
        rowsT += (f'<article class="trow" data-q="{E(q)}" data-spec="{E(sp)}"><div><h3>{E(t["name"])}</h3><p class="muted small">{E(", ".join(t["specs"]) or "Pas de séance dans les emplois du temps")}</p></div>'
                  f'<ul class="chips">{chips}</ul><div class="mail"><a href="mailto:{E(t["email"])}">{E(t["email"])}</a><button class="btn sm ghost copy" type="button" data-mail="{E(t["email"])}">Copier</button></div></article>')
    opts = "".join(f"<option>{E(x)}</option>" for x in d["specs"]) + ('<option value="_none">Sans séance dans l\'emploi du temps</option>' if any(not t["specs"] for t in d["teachers"]) else "")
    w(f"{s_}/enseignants.html", page("Enseignants", f"Enseignants du département {d['name']} avec leurs modules et leurs adresses email.", head(d, "Enseignants", "Recherchez un enseignant par nom, par module ou par spécialité.", "Enseignants") + f'''
<section class="sec"><div class="wrap"><div class="toolbar"><label>Rechercher<input id="q" type="search" placeholder="Nom, module ou email"></label>
<label>Spécialité<select id="sp"><option value="">Toutes</option>{opts}</select></label><p class="muted small" style="margin:0"><b id="cnt">{len(d["teachers"])}</b> résultat(s)</p></div>
<h2 class="sr-only">Liste des enseignants</h2><div class="dir">{rowsT}</div><p id="none" class="card" hidden>Aucun enseignant ne correspond. Essayez un autre nom ou retirez le filtre de spécialité.</p></div></section>''', r, d, "enseignants.html"))

    acc = ""
    for sp in d["specs"]:
        trs = ""
        for L in sorted([x for x in LISTS[s_] if x["spec"] == sp], key=lambda x: (x["lvl"], x["label"])):
            src = '<span class="src">Liste réelle</span>' if L["real"] else '<span class="src d">Démonstration</span>'
            trs += f'<tr><td>{E(L["label"])}</td><td>{L["n"]} étudiants</td><td>{src}</td><td><a class="btn sm" href="../downloads/{L["file"]}" download>Télécharger</a></td></tr>'
        acc += f'<details class="acc" open><summary>{E(sp)}</summary><div class="tw"><table class="list"><thead><tr><th scope="col">Liste</th><th scope="col">Effectif</th><th scope="col">Source</th><th scope="col">Fichier Excel</th></tr></thead><tbody>{trs}</tbody></table></div></details>'
    w(f"{s_}/listes.html", page("Listes des étudiants", f"Téléchargement des listes d'étudiants du département {d['name']}.", head(d, "Listes des étudiants", "Téléchargez la liste de votre niveau ou de votre section au format Excel (.xlsx).", "Listes") + f'''
<section class="sec"><div class="wrap">{acc}<p class="muted small">Ces listes contiennent des données personnelles : utilisez-les uniquement dans le cadre pédagogique, sans les diffuser en dehors de l'université.</p></div></section>''', r, d, "listes.html"))

    sopt = "".join(f"<option>{E(x)}</option>" for x in d["specs"])
    nv = "".join(f'<option value="{k}">{v}</option>' for k, v in LV.items())
    w(f"{s_}/reclamation.html", page("Réclamation", f"Formulaire de réclamation du département {d['name']}.", head(d, "Réclamation", "Chaque champ est vérifié avant l'envoi. Votre réclamation reçoit un numéro de suivi.", "Réclamation") + f'''
<section class="sec"><div class="wrap split"><div class="card"><div class="ok" id="ok" role="status" hidden>Réclamation enregistrée. Votre numéro de suivi est <strong id="okref"></strong>.</div>
<form id="rec" class="form" novalidate>
<div class="field"><label for="nom">Nom</label><input id="nom" autocomplete="family-name"><span class="err" id="e-nom"></span></div>
<div class="field"><label for="prenom">Prénom</label><input id="prenom" autocomplete="given-name"><span class="err" id="e-prenom"></span></div>
<div class="field"><label for="matricule">Matricule</label><input id="matricule" maxlength="14"><span class="err" id="e-matricule"></span></div>
<div class="field"><label for="email">Email</label><input id="email" type="email" autocomplete="email"><span class="err" id="e-email"></span></div>
<div class="field"><label for="spec">Spécialité</label><select id="spec"><option value="">Choisir…</option>{sopt}</select><span class="err" id="e-spec"></span></div>
<div class="field"><label for="niveau">Niveau</label><select id="niveau"><option value="">Choisir…</option>{nv}</select><span class="err" id="e-niveau"></span></div>
<div class="field full"><label for="type">Type de réclamation</label><select id="type"><option value="">Choisir…</option><option value="note">Note d'un module</option><option value="edt">Emploi du temps</option><option value="ens">Enseignant</option><option value="autre">Autre</option></select><span class="err" id="e-type"></span></div>
<div class="field full" id="modw" hidden><label for="module">Module concerné</label><input id="module"><span class="err" id="e-module"></span></div>
<div class="field full"><label for="sujet">Sujet</label><input id="sujet" maxlength="80"><span class="err" id="e-sujet"></span></div>
<div class="field full"><label for="message">Message</label><textarea id="message" rows="5" maxlength="500"></textarea><span class="count" id="nc">0 / 500</span><span class="err" id="e-message"></span></div>
<div class="field full"><div class="field check"><input id="certif" type="checkbox"><label for="certif">Je certifie l'exactitude des informations</label></div><span class="err" id="e-certif"></span></div>
<div class="field full"><div class="cta" style="margin:0"><button class="btn" type="submit">Envoyer la réclamation</button><button class="btn ghost" type="reset">Effacer le formulaire</button></div></div></form></div>
<div><h2>Mes réclamations</h2><p class="muted small">Elles sont conservées uniquement dans ce navigateur.</p><p class="card" id="hnone">Vous n'avez encore déposé aucune réclamation.</p>
<div class="tw" id="hwrap" hidden><table class="list" id="hist"><thead><tr><th scope="col">Référence</th><th scope="col">Date</th><th scope="col">Type</th><th scope="col">Sujet</th><th scope="col">Action</th></tr></thead><tbody></tbody></table></div></div></div></section>''', r, d, "reclamation.html"))


# ---------------- PDF des emplois du temps ----------------
from playwright.sync_api import sync_playwright
os.makedirs(f"{R}/_tmp", exist_ok=True)
with sync_playwright() as pw:
    br = pw.chromium.launch(); pg = br.new_page()
    for d in DEPTS:
        for sc in d["sections"]:
            demo = "Données de démonstration. " if d["demo"] else ""
            h = (f'<!DOCTYPE html><html lang="fr"><head><meta charset="UTF-8"><link rel="stylesheet" href="../css/style.css"><style>body{{--accent:{d["color"]};background:#fff;color:#10243a;padding:0}}'
                 f'.ph{{display:flex;gap:14px;align-items:center;border-bottom:3px solid #e3a72f;padding-bottom:10px;margin-bottom:10px}}.ph img{{width:64px}}.ph h1{{font-size:20px;margin:0}}.ph p{{margin:2px 0 0;font-size:12px;color:#566a7f}}'
                 f'.tt{{min-width:0;width:100%;font-size:10px}}.tt td,.tt th{{font-size:9px;padding:4px 5px}}.tw{{border:0}}</style></head><body>'
                 f'<div class="ph"><img src="../images/logo.png" alt=""><div><h1>Emploi du temps, {E(sc["label"])}</h1><p>{E(d["name"])}, Faculté de Technologie, UMBB. Semestre 1, 2026/2027. {demo}</p></div></div>{tt_table(sc)}</body></html>')
            open(f"{R}/_tmp/t.html", "w", encoding="utf-8").write(h); pg.goto(f"file://{R}/_tmp/t.html"); pg.wait_for_timeout(120)
            os.makedirs(f"{R}/downloads/{d['slug']}/emplois", exist_ok=True)
            pg.pdf(path=f"{R}/downloads/{d['slug']}/emplois/{sc['id']}.pdf", format="A4", landscape=True, print_background=True, margin=dict(top="10mm", bottom="10mm", left="10mm", right="10mm"))
    br.close()
shutil.rmtree(f"{R}/_tmp")

print("pdf ok")
print("built", len(DEPTS), "départements,", NS, "sections,", NT, "enseignants,", NL, "listes")
