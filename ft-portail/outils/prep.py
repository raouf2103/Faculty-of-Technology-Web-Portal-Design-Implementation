import re, json, unicodedata, difflib, docx

def norm(s):
    s = unicodedata.normalize("NFD", s); s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"[^A-Z ]", " ", s.upper()).split()

# ---------- Enseignants (docx) ----------
T = []
for p in docx.Document("/mnt/user-data/uploads/Emails_Enseignants_2026-2027.docx").paragraphs:
    t = p.text.replace("\xa0", " ").strip()
    m = re.match(r"^(.*?)[:<]\s*<?\s*([\w.\-+]+@[\w.\-]+)>?", t) or re.match(r"^(.*?)\s*<?([\w.\-+]+@[\w.\-]+)", t)
    if not m: continue
    name = re.sub(r"\s+", " ", m.group(1).replace(",", " ").replace(":", " ")).strip()
    disp = " ".join(w.capitalize() if w.isupper() or w.islower() else w for w in name.split())
    T.append(dict(name=disp, email=m.group(2).lower(), tok=norm(name), mods=set(), specs=set()))
T.sort(key=lambda x: norm(x["name"]))

def find_teacher(raw):
    m = re.match(r"^(\S)\.\s*(.*)$", raw.strip())
    if not m or not m.group(2): return None
    mark, nm = m.group(1), m.group(2)
    parts = nm.split("-"); sur = norm(parts[0]); suf = parts[1].strip() if len(parts) > 1 else ""
    sur = [x for x in sur if len(x) > 1 and x not in ("ELEC", "ELECT", "ELCT", "TEL", "BIO", "GC", "INFO")]
    if not sur: return None
    cand = [t for t in T if all(any(difflib.SequenceMatcher(None, s, k).ratio() >= .85 for k in t["tok"]) for s in sur)]
    tk = norm(parts[0]); lastini = tk[-1] if len(tk) > 1 and len(tk[-1]) == 1 else ""
    ini = suf if len(suf) == 1 else (lastini or (mark if mark not in "*Vv" else ""))
    if ini and len(cand) > 1: cand = [t for t in cand if any(k.startswith(ini.upper()) for k in t["tok"])] or cand
    if len(cand) > 1:
        univ = [t for t in cand if t["email"].endswith("univ-boumerdes.dz")]
        oth = [t for t in cand if t not in univ]
        cand = (univ if mark == "*" else oth) or cand
    return cand[0] if len(cand) == 1 else None

PH = [(r"ELEC ?TECH FOND|ELECTROTECH FOND", "Électrotechnique fondamentale"), (r"ELECTRONIQUE FOND", "Électronique fondamentale"),
 (r"ELECTRNOIQUE|ELECTRNIQUE", "Électronique"), (r"ONDES? ET VIBR?", "Ondes et vibrations"), (r"PROBAT ET STAT|PROBAT STAT", "Probabilités et statistiques"),
 (r"PROGRAMAT AVANCE PYTH\w*|PROG AV EN PETHON", "Programmation avancée Python"), (r"PROG PYTH", "Programmation Python"),
 (r"TRAIT SIGNAL AV\w*|TRAIT AV SIGN|TRAIT SIGNAL AV", "Traitement avancé du signal"), (r"TRAIT SIGNAL|TRAIT DE SIGNAL", "Traitement du signal"),
 (r"SYST A MICROPROCESSEURS", "Systèmes à microprocesseurs"), (r"MICRO ?PO?R?OCESSEURS? ET MICRO ?CONTROL\w*|MICRO PROCESSEUR ET MICRO CONTROL", "Microprocesseurs et microcontrôleurs"),
 (r"ELECT PUISS|ELECTRONIQUE DE PUISSANCES?", "Électronique de puissance"), (r"ASSO CONV MACH", "Association convertisseurs-machines"),
 (r"SEYST ASSERVIS|SYST ASSERV(?! ?ISSEMENT)", "Systèmes asservis"), (r"ENERG RENOUV", "Énergies renouvelables"),
 (r"REVERS ENG|RESERV ENG", "Rétro-ingénierie"), (r"RECH ?DOC\w*( CONC\w*( MEM)?)?", "Recherche documentaire"),
 (r"ETAT DE L.ART DE G ELECT\w*", "État de l'art du génie électrique"), (r"RES COMM IND\w*", "Réseaux de communication industriels"),
 (r"SYS EMB|SYST EMBARQUES", "Systèmes embarqués"), (r"ELECTROTECH", "Électrotechnique"), (r"ANALYSE3", "Analyse 3"),
 (r"ENERGIE ET ENVIRONNEMENT", "Énergie et environnement"), (r"COMM SYST LINEAIRES?", "Commande des systèmes linéaires")]
def pretty(raw):
    online = "EN LIGNE" in raw.upper()
    s = re.sub(r"/\s*EN LIGNE", "", raw, flags=re.I).replace("/", " ")
    s = re.sub(r"^\[SP\]?|^\[SI\]", "", s).rstrip(". ")
    s = re.sub(r"\s+", " ", s.replace("-", " ")).strip().upper(); keep = []
    for pat, rep in PH:
        s = re.sub(pat, lambda m: keep.append(rep) or f"§{len(keep)-1}§", s)
    s = s.title()
    for a in ("Et", "De", "Des", "En", "Du"): s = re.sub(rf"\b{a}\b", a.lower(), s)
    s = re.sub(r"§(\d+)§", lambda m: keep[int(m.group(1))], s)
    return s[:1].upper() + s[1:], online

MAP = {'Anglais Tech': 'Anglais technique', 'Asser Cont Reg': 'Asservissement, contrôle et régulation', 'Asservissement Numeriques Avancee': 'Asservissements numériques avancés', 'Biomateriaux et Tech Prothese': 'Biomatériaux et technologie des prothèses', 'Calculateur Interf': 'Calculateur et interfaçage', 'Capteurs Mes Tele': 'Capteurs et mesures en télécommunications', 'Capteurs et Metrologie': 'Capteurs et métrologie', 'Circuit Cond': 'Circuits de conditionnement', 'Comm Analog': 'Communications analogiques', 'Comm Avancee': 'Commande avancée', 'Comm Intellg': 'Commande intelligente', 'Comm Num Av': 'Communications numériques avancées', 'Comm Num Avance': 'Communications numériques avancées', 'Comm Roboots Manip': 'Commande des robots manipulateurs', 'Comm Robot': 'Commande des robots', 'Command Mach Elect': 'Commande des machines électriques', 'Commandes Syst Lineaire': 'Commande des systèmes linéaires', 'Concep Assi Ord': 'Conception assistée par ordinateur', 'Concep Assi Ord Mach': 'Conception assistée par ordinateur des machines', 'Concept System A Microprocesseur': 'Conception de systèmes à microprocesseur', 'Conception des Syst Electronique': 'Conception des systèmes électroniques', 'Crypt Sec Reseau': 'Cryptographie et sécurité des réseaux', 'Crypt Sec Reseaux': 'Cryptographie et sécurité des réseaux', 'Ech Rep Mach Elec': 'Ech. Rép. Machines électriques', 'Elect Generale': 'Électricité générale', 'Electr Num Avancee Fpga': 'Électronique numérique avancée (FPGA)', 'Electro Puiss': 'Électronique de puissance', 'Electronique': 'Électronique', 'Etique et Deonteologie': 'Éthique et déontologie', 'Etude Real Proj': 'Étude et réalisation de projet', 'Fonc Princ Elect': "Fonctions principales de l'électronique", "Fonction D'Electronique": "Fonctions d'électronique", 'Fonction Electronique': "Fonctions d'électronique", 'Fpga Prog': 'Programmation FPGA', 'Fpga Prog Vhl': 'Programmation FPGA (VHDL)', 'Fpga Vhdl': 'FPGA et VHDL', 'Gest Projet Sys S': 'Gestion de projet des systèmes', 'Ident Mach Elct': 'Identification des machines électriques', 'Info Med': 'Informatique médicale', 'Inst Fonct': 'Instrumentation fonctionnelle', 'Inst Imag Med': 'Instrumentation et imagerie médicale', 'Intellig Artificielle': 'Intelligence artificielle', 'Logiciel de Simulation': 'Logiciels de simulation', 'Mach Elect': 'Machines électriques', 'Machines Elect': 'Machines électriques', 'Mach Elect Appro': 'Machines électriques approfondies', 'Machines Elect Special': 'Machines électriques spéciales', 'Maint Assist Ord': 'Maintenance assistée par ordinateur', 'Meth Num Appl Opt': "Méthodes numériques appliquées à l'optimisation", 'Mod Sys Biom': 'Modélisation des systèmes biomédicaux', 'Model et Identification des Syst': 'Modélisation et identification des systèmes', 'Ond App': 'Ondes et applications', 'Ond et Vib': 'Ondes et vibrations', 'Onde et Propag': 'Ondes et propagation', 'Progr Orient Obj': 'Programmation orientée objet', 'Programmation Avancee Python': 'Programmation avancée en Python', 'Programmation avancée Python': 'Programmation avancée en Python', 'Programmation en C++': 'Programmation C++', 'Programmation C++ Embarque': 'Programmation C++ embarquée', 'Propag Ant': 'Propagation et antennes', "Propagation D'Ondes": "Propagation d'ondes", 'R S F': 'Réseaux sans fil', 'Radibio et Radprot': 'Radiobiologie et radioprotection', 'Recherche Doc Conc': 'Recherche documentaire', 'Reg Trans Mach': 'Régimes transitoires des machines', 'Reg Tyran Mach': 'Régimes transitoires des machines', 'Res Trans Dis en Elect': "Réseaux de transport et de distribution d'énergie électrique", 'Resaux Informatiques': 'Réseaux informatiques', 'Reseaux Electrique': 'Réseaux électriques', 'Reseaux F Mob': 'Réseaux fixes et mobiles', 'Reseaux Lot': 'Réseaux IoT', 'Reseaux Sans File': 'Réseaux sans fil', 'Routage Ip': 'Routage IP', 'S L M V': 'Systèmes linéaires multivariables', 'Schemas et Apparillage': 'Schémas et appareillage', 'Super Ind': 'Supervision industrielle', 'Superv Indust': 'Supervision industrielle', 'Support Trans': 'Supports de transmission', 'Sys Asserv': 'Systèmes asservis', 'Sys Even Discrets': 'Systèmes à événements discrets', 'Systemes Even Discrets': 'Systèmes à événements discrets', 'Sys Linux Ead': 'Systèmes Linux', 'Systemes Temps Reel': 'Systèmes temps réel', 'Syst Asservissement Numeriques': 'Asservissements numériques', 'Syst Lineaires Multi': 'Systèmes linéaires multivariables', 'Syst Reseaux Tele': 'Systèmes et réseaux de télécommunications', 'System A Microcontroleur': 'Systèmes à microcontrôleur', 'Tech Composants Electrii': 'Technologie des composants électroniques', 'Tech Fab Circuit Integ': 'Technologie de fabrication des circuits intégrés', 'Techno Web': 'Technologies du Web', 'Term Norm Med': 'Terminologie et normes médicales', 'Theorie de Champ': 'Théorie des champs', 'Travaux Avant Projet': 'Travaux avant-projet', 'U Process et U Controleurs': 'Microprocesseurs et microcontrôleurs', 'Vehicule Electrique': 'Véhicule électrique', 'Vidio Audio Sur Ip': 'Audio et vidéo sur IP', 'Électronique de puissance Avac': 'Électronique de puissance avancée', 'Biomateriaux': 'Biomatériaux'}
SPEC = [("LAUT", "Automatique"), ("LMCIL", "Automatique"), ("MCIL", "Automatique"), ("MAI", "Automatique"),
        ("LBIO", "Biomédical"), ("MBIO", "Biomédical"), ("LELEC N", "Électronique"), ("LELN", "Électronique"),
        ("MESE", "Électronique"), ("LELECT", "Électrotechnique"), ("LELET", "Électrotechnique"), ("MME", "Électrotechnique"),
        ("LTEL", "Télécommunications"), ("MRT", "Télécommunications")]
LV = {"L2": "Licence 2", "L3": "Licence 3", "M1": "Master 1", "M2": "Master 2"}
raw = json.load(open("tt_raw.json"))
sections = []
for pg in raw:
    code = re.sub(r"\s*L\d/1\. sem\.", "", pg["code"]).strip()
    lvl = pg["lvl"] if pg["lvl"] in LV else re.search(r"L\d", pg["code"]).group(0)
    base, _, letter = code.partition("/")
    spec = next(s for k, s in SPEC if base.startswith(k))
    cells = []
    for d, s, t in pg["cells"]:
        m = re.match(r"^(?P<mod>.+?)-(?P<k>cours|TD|TP)(?:\s*-\s*gr\.\s*(?P<g>\d))?\s*@\s*(?P<room>\S+)\s*(?:\((?P<ens>.*?)\)?)?$", t)
        if not m: print("SKIP", code, t); continue
        mod, online = pretty(m.group("mod")); mod = MAP.get(mod, mod); ens = (m.group("ens") or "").strip()
        tr = find_teacher(ens) if ens else None
        sur = re.sub(r"^\S\.\s*", "", ens).split("-")[0].title() if ens else ""
        if tr:
            tr["mods"].add(f'{mod} ({lvl})'); tr["specs"].add(spec)
        cells.append([d, s, mod, "TP" if m.group("k") == "TP" else "TD" if m.group("k") == "TD" else "Cours",
                      m.group("g") or "", m.group("room"), sur, tr["email"] if tr else "", int(online)])
    label = f'{LV[lvl]} – {spec}' + (f' – Section {letter}' if letter else '') + f' ({base})'
    sections.append(dict(id=re.sub(r"[^A-Za-z0-9]+", "-", code).strip("-"), code=code, lvl=lvl, spec=spec, label=label, cells=cells))

for t in T: t["mods"] = sorted(t["mods"]); t["specs"] = sorted(t["specs"])
print(len(sections), "sections;", sum(len(s["cells"]) for s in sections), "cells;", len(T), "teachers;", sum(1 for t in T if t["mods"]), "matched to a timetable")

G1 = """2022 31639106 MOKRANI|ALI SEIF
2020 31060781 BOUMERDES|NEDJMA AYA
2022 31222813 BAKI|DOUAA
2022 31214501 ZAREB|FELLA HABIBA
2021 31032467 DJADI|CHEMS EDDINE
2021 31037862 AMRANI|HAMZA
2022 31236413 TALHI|MAROUA
2022 31499608 MERAD BOUDIA|MOHAMED ABOUBAKR
2022 31213408 BENZINE|AYMEN EL MAOUHOUB
2022 31269607 LONGUAR|ASMA
2022 31222410 DJOUDI|HADJER
2022 33156406 MOKNINE|LINA
2022 31292611 YOUSFI|CELINA
2022 31258804 SEFROUNE|ROUMAISSA
2022 31405114 BOUACHERINE|IMENE RANIA
2022 31229119 BOUKACEM|LINA
2022 31228115 GHARBI|INSAF
2022 31230513 ABARAR|ABDERRAHMANE
2022 31601911 MAOUEL|MALIK
2022 31485306 YDRI|MOHAMED CHAKIR ZIHAD
2022 31618420 SEGHIER|RAYANE
2022 31371904 CHEKIR|INES
2022 31372006 CHEKIR|MELISSA
2022 31248417 KHOUDI|LYNA BAYA
2021 31041269 ZEGGAR|FATHI
2021 31031065 HALOUANE|BOUCHRA
2022 31214810 ABED|MOHAMED ANIS
2022 31030465 MEDJKANE|WISSEM
2022 31442102 BELKHIR|DJIHAN NEILA
2022 31228119 HOUALAME|IMANE"""
G2 = """2021 31087091 KHELID|MOHAMED AYOUB
2022 31549520 BETOUCHE|NAILA LAMIA
2019 32059432 CHERFI|DJAMELEDDINE
2021 31059704 TOUAK|ZIN EDDINE
2022 8PSE11407 ATHAMNA|HATEM
2022 31288814 MERDAS|IMAD
2020 31047923 AMROUCHE|HICHEM
2022 31486305 MESSI|SIDAHMED
2022 31235312 BOULTOUAK|INESS
2022 31231220 HIDOUCHE|KAWTHAR
2022 31214504 DELLALI|KATIA
2021 31032400 ZAIDI|RACHA
2022 31221805 IFRI|HANAA
2022 31378112 MAZIGHI|SAID
2022 33269717 BOUKROUCHE|DJAMEL EDDINE
2022 31248314 TONKIN|KHADIDJA
2022 31265818 HABIEB|YASMINA
2022 31217407 AMRANI|IRAM
2022 31290007 ADDA|AHLAM
2022 31248404 TALAHOUBRI|SAMIA
2022 31230101 TIZI|SYRINE
2022 31261405 KEZADRI|AYA
2022 31641117 YAHIAOUI|IMAD
2022 31360402 BELABBAS|ALAA MERIEM
- 31067315 ARAB|LYNA
2022 31249118 -|IMENE
2022 31216308 AMMARKHODJA|NOURHANE
2022 31261604 BELABES|SABRINE
2022 31276917 KHELIFAOUI|MAYA
2021 31038491 BOUALOUACHE|SAMAR
2022 31248303 SAOU|IKRAM
2022 31258906 ADJAL|FARAH
2022 31364117 AMARI|YASMINE
2022 31411906 KARDACHE|MERIEM"""
G3 = """2020 31030077 BOUALEM|ABDERAOUF
2022 31259006 MERAH|MERIEM
2022 31389817 OUKIL|ATHMANE
2022 31217618 BOUZERKOUNE|MOHAMED ANAS
2022 31213519 MERAH|HANANE
2022 31214206 HALIL|SONIA
2022 31300020 KERMIA|LOUIZA DJAMILA
2022 31236804 CHERIFI|WIDAD
2022 31247505 MELLAH|SIRINE
2022 31215420 BOUNADJA|WAIL
2022 31215309 NAIT SAIDI|NOURHAN
2022 31641119 BENKANOUN|LINA
2021 31038661 SLIMANI|WAFA
2021 31035670 ACHOURI|NESRINE
2022 31230006 TAMOUTOUNOUR|AHLEM
2022 31228409 EL GADIR|KHALIDA
2022 31389903 TERZI|LYNA
2020 31029162 BESSAA|BILEL
2022 31293616 BOURAI|LOUNIS MOHAMMED EL FATAH
2022 31216204 HAMOU LHADJ|LYNA FARAH
2022 31215004 SENANI|MERIEM
2022 31394712 BOUSALEM|NIHAL KHEIRA
2022 31266408 RIAL|ISLAM
2022 31221808 BENABDERREZAK|WAHIBA
2021 31039077 AMITOUCHE|RANIA
2022 31485705 AKLI|RIAD
2022 31213612 BENKADA|KHAOULA
2022 31249110 LEMDANI|ISRA
2022 33156912 BOUSBA|YOUSRA
2022 31244007 TEFFAHA|AMIRA
2022 31249420 TADJER|NOURDDINE
2022 31237207 CHEBBINE|FELLA
2022 33156115 ZAMOUM|CHAIMA"""
def parse(txt, grp):
    out = []
    for ln in txt.splitlines():
        a, rest = ln.split(" ", 1); mat, nm = rest.split(" ", 1) if not rest.startswith("31") and not rest[0].isdigit() else rest.split(" ", 1)
        nom, pre = nm.split("|"); out.append([a if a != "-" else "", mat, nom if nom != "-" else "", pre, grp])
    return out
real = {"L2_TELE1": parse(G1, "L2_TELE1"), "L2_TELE2": parse(G2, "L2_TELE2"), "L2_TELE3": parse(G3, "L2_TELE3")}
print({k: len(v) for k, v in real.items()})
json.dump(dict(sections=sections, teachers=[{k: v for k, v in t.items() if k != "tok"} for t in T], real=real), open("data.json", "w"), ensure_ascii=False)
