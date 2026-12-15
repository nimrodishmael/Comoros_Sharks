#!/usr/bin/env python3
"""
Build data.json for the "Sharks and rays of the Comoros" story map
from the CORDIO Comoros Shark and Ray Database (xlsx).

    python build_data.py  <database.xlsx>  <out_folder>  [sites_gazetteer.csv]

Reads every sheet, handles both the template columns and the older
records kept in the unlabelled columns, skips the grey example rows,
applies the database's own rules (sensitive species blurred, no fisher
or contributor names published) and writes:
    data.json            everything the story map reads
    sites_gazetteer.csv  site names, island and coordinates (edit and
                         re-run to place more records on the map)
    data_issues.csv      things in the database worth fixing
"""
import sys, os, re, json, math, datetime as dt
import pandas as pd
import openpyxl

XLSX = sys.argv[1]
OUT = sys.argv[2] if len(sys.argv) > 2 else "."
GAZ_IN = sys.argv[3] if len(sys.argv) > 3 else os.path.join(OUT, "sites_gazetteer.csv")
os.makedirs(OUT, exist_ok=True)
issues = []

def issue(sheet, row, field, problem, action):
    issues.append(dict(sheet=sheet, excel_row=row, field=field, problem=problem, action=action))

def blank(v):
    return v is None or (isinstance(v, float) and math.isnan(v)) or (isinstance(v, str) and v.strip() == "")

def s(v):
    if blank(v):
        return None
    t = str(v).strip()
    return None if t.upper() in ("NA", "N/A", "-", "?") else t

def num(v):
    if blank(v):
        return None
    try:
        return float(v)
    except Exception:
        return None

def key(t):
    return re.sub(r"[^a-z]", "", (t or "").lower())

# ------------------------------------------------------------------ read
wb = openpyxl.load_workbook(XLSX, data_only=True)

def read_sheet(name):
    """Rows as dicts with Excel row numbers; grey italic example rows dropped."""
    ws = wb[name]
    hdr = [c.value for c in ws[1]]
    rows = []
    for r in range(2, ws.max_row + 1):
        cells = [ws.cell(row=r, column=c + 1) for c in range(len(hdr))]
        vals = [c.value for c in cells]
        if all(blank(v) for v in vals):
            continue
        styled = [c for c in cells if c.value is not None]
        if styled and all(c.font is not None and c.font.i for c in styled):
            continue  # template example row
        d = {"_row": r}
        for i, h in enumerate(hdr):
            d[h if h else f"col{i+1}"] = vals[i]
        rows.append(d)
    return rows, hdr

def parse_date(v):
    """Returns (iso string, year, precision)."""
    if blank(v):
        return None, None, None
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d"), v.year, "day"
    t = str(v).strip().split(".")[0]
    if re.fullmatch(r"\d{8}", t):
        return f"{t[:4]}-{t[4:6]}-{t[6:]}", int(t[:4]), "day"
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}.*", t):
        return t[:10], int(t[:4]), "day"
    if re.fullmatch(r"\d{4}", t):
        return t, int(t), "year"
    return None, None, None

# ------------------------------------------------------------------ species
sp_rows, _ = read_sheet("Species_List")
SPECIES = {}
for r in sp_rows:
    sci = s(r.get("scientific_name"))
    if not sci:
        continue
    SPECIES[sci] = dict(
        sci=sci, common=s(r.get("common_name")), family=s(r.get("family")),
        iucn=s(r.get("iucn_status")), group=s(r.get("group")),
        photo_confirmed=(s(r.get("photo_confirmation")) or "").lower() == "yes",
        local=s(r.get("local_name")), level="species")
    if sci == "Unidentified":
        issue("Species_List", r["_row"], "scientific_name",
              "'Unidentified' is listed with common name Numbfish / Narcinidae",
              "treated as an unidentified shark or ray, not a numbfish")

# French common names for the story map's French version. A `common_name_fr`
# column in Species_List, if added, takes priority. Left out where no published
# French name was found (the map then shows the scientific name).
FR_NAMES = {
    "Aetobatus ocellatus": "Raie léopard", "Alopias pelagicus": "Renard pélagique",
    "Alopias superciliosus": "Renard à gros yeux", "Alopias vulpinus": "Renard",
    "Carcharhinus albimarginatus": "Requin pointe blanche", "Carcharhinus amblyrhynchos": "Requin gris de récif",
    "Carcharhinus falciformis": "Requin soyeux", "Carcharhinus leucas": "Requin bouledogue",
    "Carcharhinus limbatus": "Requin bordé", "Carcharhinus longimanus": "Requin océanique",
    "Carcharhinus melanopterus": "Requin à pointes noires", "Carcharodon carcharias": "Grand requin blanc",
    "Centrophorus granulosus": "Squale-chagrin commun", "Cirrhigaleus asper": "Aiguillat râpe",
    "Galeocerdo cuvier": "Requin tigre", "Heptranchias perlo": "Requin perlon",
    "Hexanchus griseus": "Requin griset", "Himantura uarnak": "Pastenague indienne",
    "Isistius brasiliensis": "Squalelet féroce", "Isurus oxyrinchus": "Taupe bleue",
    "Isurus paucus": "Petite taupe", "Mobula alfredi": "Raie manta de récif",
    "Mobula birostris": "Raie manta océanique", "Mobula mobular": "Diable de mer méditerranéen",
    "Mobula tarapacana": "Mante chilienne", "Nebrius ferrugineus": "Requin nourrice fauve",
    "Negaprion acutidens": "Requin citron faucille", "Neotrygon caeruleopunctata": "Pastenague à points bleus",
    "Odontaspis ferox": "Requin féroce", "Pastinachus ater": "Pastenague plumetée",
    "Prionace glauca": "Requin bleu", "Pseudocarcharias kamoharai": "Requin crocodile",
    "Pteroplatytrygon violacea": "Pastenague violette", "Raja sp": "Raie (genre Raja)",
    "Rhina ancylostomus": "Raie-guitare à nez rond", "Rhincodon typus": "Requin-baleine",
    "Rhynchobatus djiddensis": "Grande raie-guitare", "Scoliodon laticaudus": "Requin épée",
    "Scyliorhinus comoriensis": "Roussette des Comores", "Sphyrna lewini": "Requin-marteau halicorne",
    "Sphyrna mokarran": "Grand requin-marteau", "Stegostoma tigrinum": "Requin zèbre",
    "Taeniurops meyeni": "Pastenague éventail", "Torpedo sinuspersici": "Torpille marbrée",
    "Triaenodon obesus": "Requin corail", "Urogymnus asperrimus": "Raie porc-épic",
    "Urogymnus granulatus": "Pastenague de mangrove",
    "Hexanchidae": "Requin à six ou sept fentes branchiales", "Dasyatidae": "Pastenague (espèce non confirmée)",
    "Sphyrna sp.": "Requin-marteau (espèce non confirmée)", "Unidentified": "Requin ou raie non identifié",
    "Pending ID": "Requin débarqué en attente d'identification",
}
for r in sp_rows:
    sci = s(r.get("scientific_name"))
    if sci in SPECIES:
        SPECIES[sci]["common_fr"] = s(r.get("common_name_fr")) or FR_NAMES.get(sci)

# names in records that are not species, or are spelled differently
ALIASES = {"rhinaancyclostoma": "Rhina ancylostomus", "rhinaancylostoma": "Rhina ancylostomus"}
HIGHER = {
    "Hexanchidae": dict(common="Sixgill or sevengill shark", family="Hexanchidae", group="shark"),
    "Dasyatidae": dict(common="Stingray (species not confirmed)", family="Dasyatidae", group="ray"),
    "Sphyrna sp.": dict(common="Hammerhead shark (species not confirmed)", family="Sphyrnidae", group="shark"),
    "Unidentified": dict(common="Unidentified shark or ray", family=None, group=None),
    "Pending ID": dict(common="Landed shark awaiting photo ID", family=None, group="shark"),
}
sp_keys = {key(k): k for k in SPECIES}

def canon_species(name, sheet, row):
    n = s(name)
    if not n:
        return None
    k = key(n)
    if k in ALIASES:
        issue(sheet, row, "scientific_name", f"spelling '{n}'", f"read as {ALIASES[k]}")
        return ALIASES[k]
    if n in HIGHER:
        return n
    if k in sp_keys and n != "Unidentified":
        return sp_keys[k]
    if n == "Unidentified":
        return "Unidentified"
    issue(sheet, row, "scientific_name", f"'{n}' not in Species_List", "kept as written")
    return n

SENSITIVE_FAMILIES = {"Rhinidae", "Glaucostegidae", "Rhinobatidae", "Pristidae"}

def sp_info(sci):
    if sci in SPECIES and sci not in HIGHER:
        return SPECIES[sci]
    h = HIGHER.get(sci, dict(common=sci, family=None, group=None))
    return dict(sci=sci, common=h["common"], common_fr=FR_NAMES.get(sci), family=h["family"], iucn=None,
                group=h["group"], photo_confirmed=False, local=None,
                level="higher" if sci in HIGHER else "species")

def is_sensitive(sci, flag=None):
    fam = sp_info(sci).get("family")
    return fam in SENSITIVE_FAMILIES or (s(flag) or "").lower() == "yes"

# ------------------------------------------------------------------ places
ISLAND = {"ngazidja": "Ngazidja", "mngazidja": "Ngazidja", "grandecomore": "Ngazidja",
          "mwali": "Mwali", "moheli": "Mwali", "ndzuani": "Ndzuani", "anjouan": "Ndzuani",
          "maore": "Maore", "mayotte": "Maore", "raya": "Raya bank", "rayabank": "Raya bank",
          "chindini": "Ngazidja"}
# site spellings that mean the same place
SITE_SYN = {"machaco": "mchaco", "ouenefoue": "wenefu", "wenefusouthterrace": "wenefu",
            "hautfondouenefoue": "wenefu", "rayabank": "raya", "magnouni": "magnougni",
            "magnoni": "magnougni", "magnogno": "magnougni", "magnogni": "magnougni",
            "lar": "lar", "zisiwani": "shisiwani", "moorni": "moroni",
            "djoiezingoudjoubweni": "ngoudjoubweni"}

def site_key(t):
    k = key(t)
    return SITE_SYN.get(k, k)

def canon_island(v):
    return ISLAND.get(key(v)) if s(v) else None

# ------------------------------------------------------------------ surveys
sv_rows, sv_hdr = read_sheet("Surveys")
code = {"Ngazidja": "NGZ", "Mwali": "MWA", "Ndzuani": "NDZ", "Maore": "MAO", "Raya bank": "RAY"}
bruvs, other_surveys = [], []
seq = {}
for r in sv_rows:
    d, y, _ = parse_date(r.get("date"))
    isl = canon_island(r.get("island"))
    site = s(r.get("site_name"))
    if isl is None or (s(r.get("island")) or "").lower() == "other":
        isl = canon_island(site) or "Other"
    lat, lon = num(r.get("latitude")), num(r.get("longitude"))
    if lat is not None and lat > 0:
        issue("Surveys", r["_row"], "latitude", f"positive latitude {lat}", f"read as {-lat}")
        lat = -lat
    sid = s(r.get("survey_id"))
    meth = s(r.get("method")) or ""
    if not sid:
        stem = f"{'BRUV' if meth == 'BRUVS' else meth.upper()[:4]}-{code.get(isl,'OTH')}-{(d or '').replace('-','')}"
        seq[stem] = seq.get(stem, 0) + 1
        sid = f"{stem}-{seq[stem]:02d}"
    hab = s(r.get("habitat")) or s(r.get("col23"))
    pa = s(r.get("col24"))
    rec = dict(id=sid, method=meth, date=d, year=y, time=s(r.get("start_time")), island=isl,
               site=site, lat=lat, lon=lon, depth=num(r.get("max_depth_m")) or num(r.get("depth_m")),
               effort=num(r.get("effort_minutes")), habitat=hab,
               protected=(s(r.get("protected_area")) or "").lower() == "yes", pa_name=pa,
               bait=s(r.get("bait_type")), flag=s(r.get("sightings_recorded")),
               note=s(r.get("notes")), species=[], _row=r["_row"])
    (bruvs if meth == "BRUVS" else other_surveys).append(rec)

# ------------------------------------------------------------------ gazetteer
gaz = {}
if os.path.exists(GAZ_IN):
    g = pd.read_csv(GAZ_IN)
    for _, row in g.iterrows():
        gaz[site_key(row["site"])] = dict(site=row["site"], island=s(row.get("island")),
                                         lat=num(row.get("lat")), lon=num(row.get("lon")),
                                         source=s(row.get("source")))
# survey sites: mean of drop positions
by_site = {}
for b in bruvs + other_surveys:
    if b["site"] and b["lat"] is not None:
        by_site.setdefault(site_key(b["site"]), []).append(b)
for k, lst in by_site.items():
    if k not in gaz or gaz[k]["lat"] is None:
        gaz[k] = dict(site=lst[0]["site"], island=lst[0]["island"],
                      lat=round(sum(x["lat"] for x in lst) / len(lst), 5),
                      lon=round(sum(x["lon"] for x in lst) / len(lst), 5),
                      source="mean of BRUVS drop positions")
for k, v in {"moroni": ("Moroni", "Ngazidja", -11.7022, 43.2551, "town centre, approximate"),
             "fomboni": ("Fomboni", "Mwali", -12.2800, 43.7425, "town centre, approximate")}.items():
    if k not in gaz:
        gaz[k] = dict(site=v[0], island=v[1], lat=v[2], lon=v[3], source=v[4])

def place(site, island):
    """island from the site if needed; coordinates from the gazetteer if known."""
    k = site_key(site) if site else None
    g = gaz.get(k) if k else None
    if island is None and g:
        island = g["island"]
    if island is None and site:
        island = canon_island(site)
    return island, g

# ------------------------------------------------------------------ records
records = []

def add_record(**kw):
    sci = kw["sp"]
    info = sp_info(sci)
    rec = dict(id=kw.get("id"), date=kw.get("date"), year=kw.get("year"), sp=sci,
               n=kw.get("n") or 1, source=kw["source"], kind=kw["kind"],
               island=kw.get("island") or "Unknown", site=kw.get("site"),
               lat=kw.get("lat"), lon=kw.get("lon"), prec=kw.get("prec"),
               length=kw.get("length"), sex=kw.get("sex"), depth=kw.get("depth"),
               note=kw.get("note"), survey=kw.get("survey"), channel=kw.get("channel"))
    if rec["site"]:
        g = gaz.get(site_key(rec["site"]))
        if g:
            rec["site"] = g["site"]
    if rec["prec"] is None:
        rec["prec"] = "point" if rec["lat"] is not None else "island"
    if is_sensitive(sci, kw.get("sensitive")):
        # database rule 9: no position, site, survey link or site-revealing note on public maps
        rec.update(lat=None, lon=None, prec="blurred", site=None, survey=None, note=None, depth=None)
    records.append(rec)
    return rec

def src_from(text_a, text_b=None, text_c=None):
    t = " ".join(x for x in [s(text_a), s(text_b), s(text_c)] if x).lower()
    if any(w in t for w in ["youtube", "facebook", "radio", "tv", "actualit", "news"]):
        return "Media and social media"
    if t.startswith("cit") or "citizen" in t:
        return "Citizen science"
    if "research" in t or "cordio" in t:
        return "CORDIO research"
    if "dahari" in t:
        return "Partner NGO"
    return None

# Sightings
sg_rows, _ = read_sheet("Sightings")
for r in sg_rows:
    row = r["_row"]
    d, y, dprec = parse_date(r.get("date"))
    raw_sp = r.get("scientific_name")
    sci = canon_species(raw_sp, "Sightings", row)
    media = s(r.get("media_files"))
    hint = None
    if sci is None:
        sci = "Unidentified"
        issue("Sightings", row, "scientific_name", f"blank species (media: {media})", "kept as unidentified")
        if media and "whipray" in media.lower():
            hint = "Photo file names it a whipray; species not entered"
    lat, lon = num(r.get("latitude")), num(r.get("longitude"))
    src_type, provider, isl_raw, site_raw, note_raw = (r.get("col21"), r.get("col22"),
                                                       r.get("col23"), r.get("col24"), r.get("col25"))
    survey = None
    sid = s(r.get("survey_id"))
    for b in bruvs:
        if (sid and b["id"] == sid) or (not sid and lat is not None and b["date"] == d
                                        and abs(b["lat"] - lat) < 1e-4 and abs(b["lon"] - lon) < 1e-4):
            survey = b
            break
    if survey:
        b = survey
        b.setdefault("_all", []).append(sci)
        if not is_sensitive(sci, r.get("sensitive_location")):
            b["species"].append(dict(sp=sci, n=int(num(r.get("maxN")) or num(r.get("count")) or 1)))
        add_record(id=s(r.get("sighting_id")) or f"{b['id']}-{len(b['species'])}", date=d, year=y,
                   sp=sci, n=int(num(r.get("maxN")) or num(r.get("count")) or 1), source="BRUVS",
                   kind="seen", island=b["island"], site=b["site"], lat=b["lat"], lon=b["lon"],
                   depth=b["depth"], survey=b["id"], sensitive=r.get("sensitive_location"),
                   note=("Protected area: " + b["pa_name"]) if b["pa_name"] else None)
        continue
    source = src_from(src_type, provider) or ("CORDIO research" if lat is not None else "Unspecified")
    island_txt = s(isl_raw)
    isl = canon_island(island_txt)
    site = s(site_raw)
    if isl is None and island_txt and not site:
        site = island_txt  # a site was typed in the island column (e.g. Chindini)
    if site and key(site) in ("uvc", "") :
        site = None
    isl, g = place(site, isl)
    note = s(note_raw) or s(r.get("notes"))
    kind = "caught" if note and "caught" in note.lower() else "seen"
    prec = "point" if lat is not None else None
    if lat is None and g and g["lat"] is not None:
        lat, lon, prec = g["lat"], g["lon"], "site"
    add_record(id=s(r.get("sighting_id")) or f"SGT-L{row:03d}", date=d, year=y, sp=sci,
               n=int(num(r.get("count")) or num(r.get("maxN")) or 1), source=source, kind=kind,
               island=isl, site=site, lat=lat, lon=lon, prec=prec,
               sensitive=r.get("sensitive_location"),
               note=hint or ("Caught in a net during CORDIO fieldwork" if kind == "caught" else
                     ("Seen from the boat" if note and "boat" in note.lower() else None)))

# Fishing trips
ft_rows, _ = read_sheet("Fishing_Trips")
GEAR = {"TRA": "Trolling (traîne)", "PAL": "Longline (palangre)", "PNL": "PNL (gear code to confirm)",
        "GILLNET": "Gillnet", "HANDLINE": "Handline", "LONGLINE": "Longline", "TROLLING": "Trolling"}
ground_island = {}
trips = []
for r in ft_rows:
    d, y, _ = parse_date(r.get("survey_id"))
    gear = s(r.get("gear_type")) or s(r.get("gear_details"))
    ground = s(r.get("notes"))
    isl = canon_island(r.get("col20")) if s(r.get("col20")) else None
    if ground:
        ground = re.sub(r",.*$", "", ground).strip()
    trips.append(dict(date=d, year=y, gear=(gear or "").upper() or None, ground=ground, island=isl,
                      _row=r["_row"]))
    if ground and isl:
        ground_island[site_key(ground)] = isl
STATIC_GROUND = {"raya": "Raya bank", "dcpikoni": "Ngazidja", "shisiwani": "Ndzuani",
                 "ngoudjoubweni": "Mwali", "magnougni": "Mwali", "lar": "Ndzuani",
                 "weni": "Mwali", "domoniweni": "Mwali"}
for t in trips:
    if t["island"] is None and t["ground"]:
        k = site_key(t["ground"])
        t["island"] = ground_island.get(k) or STATIC_GROUND.get(k)
    if t["gear"] is None:
        issue("Fishing_Trips", t["_row"], "gear_type", "blank gear", "left blank")
    t["gear_label"] = GEAR.get(t["gear"], t["gear"]) if t["gear"] else "Not recorded"
    if t["island"] is None:
        issue("Fishing_Trips", t["_row"], "island", "fishing ground and island not given", "island left unknown")

# Landings
ld_rows, _ = read_sheet("Landings")
landings = []
for r in ld_rows:
    row = r["_row"]
    d, y, _ = parse_date(r.get("survey_id"))
    sci = canon_species(r.get("scientific_name"), "Landings", row)
    note = s(r.get("notes"))
    c17, c18, c19, c20 = (s(r.get(k)) for k in ("col18", "col19", "col20", "col21"))
    monitoring = d is not None and d >= "2026-09-01"
    if monitoring:
        day_trips = [t for t in trips if t["date"] == d]
        isls = {t["island"] for t in day_trips}
        gears = {t["gear_label"] for t in day_trips}
        isl = isls.pop() if len(isls) == 1 and None not in isls else None
        gear = gears.pop() if len(gears) == 1 else None
        tentative = None
        if sci is None:
            if note and re.search(r"[A-Z][a-z]+ [a-z]+\?", note):
                tentative = note.strip()
            sci = "Pending ID"
        length = num(r.get("length_cm"))
        lnd = dict(date=d, sp=sci, length=length, sex=s(r.get("sex")),
                   weight=num(r.get("total_weight_kg")), price=num(r.get("price_kg_KMF")),
                   condition=s(r.get("condition_landed")), island=isl or "Unassigned",
                   gear=gear, tentative=tentative,
                   damaged=bool(note and "head chopped" in note.lower()))
        landings.append(lnd)
        add_record(id=s(r.get("landing_id")) or f"LND-M{row:03d}", date=d, year=y, sp=sci, n=1,
                   source="Fisheries monitoring", kind="landed", island=isl, length=length,
                   sex=s(r.get("sex")),
                   note=("Tentative ID: " + tentative) if tentative else None)
        continue
    # older landing reports: island / site / source kept in the unlabelled columns
    first = note
    isl = canon_island(first)
    site = c17 if isl else first
    extra = None if isl else c17
    if site and key(site) in ("",):
        site = None
    if site == "?":
        site = None
    source = src_from(c18, c19, c20) or "Landing report"
    if sci is None:
        sci = "Unidentified"
    isl, g = place(site, isl)
    lat = lon = None
    prec = None
    if g and g["lat"] is not None:
        lat, lon, prec = g["lat"], g["lon"], "site"
    rn = None
    if extra and "pregnant" in extra.lower():
        rn = "Female carrying about 40 pups"
    add_record(id=s(r.get("landing_id")) or f"LND-L{row:03d}", date=d, year=y, sp=sci,
               n=int(num(r.get("count")) or 1), source=source, kind="landed", island=isl,
               site=site, lat=lat, lon=lon, prec=prec, length=num(r.get("length_cm")),
               sex=s(r.get("sex")), note=rn, channel=c19 if source == "Media and social media" else None)

# second pass: a site whose island is given in one record gives it to the others
site_isl = {}
for r in records:
    if r["site"] and r["island"] not in ("Unknown", "Unassigned"):
        site_isl.setdefault(site_key(r["site"]), r["island"])
for r in records:
    if r["island"] == "Unknown":
        if r["site"] and site_key(r["site"]) in site_isl:
            r["island"] = site_isl[site_key(r["site"])]
        elif r["source"] != "Fisheries monitoring":
            issue("Landings" if r["kind"] == "landed" else "Sightings", None, "island",
                  f"{r['date']} {r['sp']}: no island (site '{r['site']}')", "shown without an island")

# ------------------------------------------------------------------ summaries
for b in bruvs:
    b["detected"] = len(b["species"]) > 0          # public: protected species not shown
    b["_any"] = len(b.get("_all", [])) > 0           # used for totals only
    if b["flag"] == "Yes" and not b["_any"]:
        issue("Surveys", b["_row"], "sightings_recorded", "Yes, but no matching sighting", "drop shown as no detection")

id_species = sorted({r["sp"] for r in records if sp_info(r["sp"])["level"] == "species"
                     and r["sp"] in SPECIES and r["sp"] != "Unidentified"})
used = sorted({r["sp"] for r in records})
species_out = []
for sci in sorted(set(SPECIES) | set(used)):
    info = dict(sp_info(sci))
    recs = [r for r in records if r["sp"] == sci]
    info.update(
        n_records=len(recs), n_individuals=int(sum(r["n"] for r in recs)),
        islands=sorted({r["island"] for r in recs if r["island"] not in ("Unknown", "Unassigned")}),
        sources=sorted({r["source"] for r in recs}),
        kinds=sorted({r["kind"] for r in recs}),
        years=sorted({r["year"] for r in recs if r["year"]}),
        sensitive=is_sensitive(sci), recorded=len(recs) > 0,
        max_length=max([r["length"] for r in recs if r["length"]], default=None))
    if sci == "Unidentified" and not recs:
        continue
    species_out.append(info)

threat = {"CR", "EN", "VU"}
m = [l for l in landings]
lengths = sorted(l["length"] for l in m if l["length"])
sexes = pd.Series([l["sex"] for l in m if l["sex"]]).value_counts().to_dict()
prices = [l["price"] for l in m if l["price"]]
summary = dict(
    n_records=len(records),
    n_individuals=int(sum(r["n"] for r in records)),
    n_species=len(id_species),
    n_species_sharks=sum(1 for x in id_species if SPECIES[x]["group"] == "shark"),
    n_species_rays=sum(1 for x in id_species if SPECIES[x]["group"] == "ray"),
    n_threatened=sum(1 for x in id_species if SPECIES[x]["iucn"] in threat),
    n_cr=sum(1 for x in id_species if SPECIES[x]["iucn"] == "CR"),
    n_reference=len([k for k in SPECIES if k != "Unidentified" and SPECIES[k]["group"]]),
    n_bruvs=len(bruvs), n_bruvs_detect=sum(b["_any"] for b in bruvs),
    bruvs_hours=round(sum(b["effort"] or 0 for b in bruvs) / 60, 1),
    bruvs_depth=[min(b["depth"] for b in bruvs if b["depth"]), max(b["depth"] for b in bruvs if b["depth"])],
    n_trips=len(trips), trip_dates=[min(t["date"] for t in trips if t["date"]), max(t["date"] for t in trips if t["date"])],
    n_landed=len(m), n_landed_id=sum(1 for l in m if l["sp"] != "Pending ID"),
    landed_len=[lengths[0], lengths[len(lengths) // 2] if len(lengths) % 2 else
                (lengths[len(lengths) // 2 - 1] + lengths[len(lengths) // 2]) / 2, lengths[-1]] if lengths else None,
    n_measured=len(lengths), landed_sex=sexes,
    price_median=sorted(prices)[len(prices) // 2] if prices else None,
    price_range=[min(prices), max(prices)] if prices else None,
    years=[min(r["year"] for r in records if r["year"]), max(r["year"] for r in records if r["year"])],
    by_source=pd.Series([r["source"] for r in records]).value_counts().to_dict(),
)
islands = {}
for isl in ["Ngazidja", "Mwali", "Ndzuani", "Maore", "Raya bank"]:
    rs = [r for r in records if r["island"] == isl]
    sp_here = sorted({r["sp"] for r in rs})
    islands[isl] = dict(
        n_records=len(rs), species=sp_here,
        n_species=sum(1 for x in sp_here if x in id_species),
        bruvs=sum(1 for b in bruvs if b["island"] == isl),
        bruvs_detect=sum(1 for b in bruvs if b["island"] == isl and b["_any"]),
        trips=sum(1 for t in trips if t["island"] == isl))

ver = re.search(r"v(\d+(?:\.\d+)*)", os.path.basename(XLSX))
meta = dict(title="Sharks and rays of the Comoros",
            database=os.path.basename(XLSX).split("-", 1)[-1] if re.match(r"^[0-9a-f]{8}-", os.path.basename(XLSX)) else os.path.basename(XLSX),
            version=ver.group(1) if ver else None,
            built=dt.date.today().isoformat(),
            species_list_updated=max((parse_date(r.get("updated_on"))[0] or "" for r in sp_rows if r.get("updated_on")), default=None))

for b in bruvs:
    for k in ("_row", "flag", "_all", "_any"):
        b.pop(k, None)
for t in trips:
    t.pop("_row", None)

data = dict(meta=meta, summary=summary, islands=islands, species=species_out,
            records=records, bruvs=bruvs, trips=trips, landings=landings)
with open(os.path.join(OUT, "data.json"), "w", encoding="utf-8") as f:
    json.dump(data, f, ensure_ascii=False, separators=(",", ":"))
pd.DataFrame(issues).to_csv(os.path.join(OUT, "data_issues.csv"), index=False)
gz = pd.DataFrame(gaz.values())
known_sites = {site_key(r["site"]) for r in records if r["site"]}
for k in known_sites - set(gaz):
    nm = next(r["site"] for r in records if r["site"] and site_key(r["site"]) == k)
    isl = next(r["island"] for r in records if r["site"] and site_key(r["site"]) == k)
    gz = pd.concat([gz, pd.DataFrame([dict(site=nm, island=isl, lat=None, lon=None, source="add coordinates")])])
gz.sort_values(["island", "site"]).to_csv(os.path.join(OUT, "sites_gazetteer.csv"), index=False)
print(json.dumps(summary, indent=1, default=str))
print("issues:", len(issues))
