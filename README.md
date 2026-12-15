# Sharks and rays of the Comoros

A scrolling story map of shark and ray records around Ngazidja, Mwali, Ndzuani and Maore, built from the CORDIO East Africa Comoros Shark and Ray Database. English and French, with a language switch.

The site is static: `index.html` reads `data.json` (the records) and `basemap.json` (islands and seafloor) from this folder. It is served with GitHub Pages from the root of the `main` branch.

## Files

| File | What it is |
|---|---|
| `index.html` | The story map page |
| `data.json` | Records, camera drops, landings and species, generated from the database |
| `basemap.json` | Island outlines and depth bands |
| `img/` | Photos used on the page |
| `tools/build_data.py` | Script that turns the database (.xlsx) into `data.json` |

## Updating the map with a new version of the database

1. Keep the database file outside this repository. It holds contributor names and exact positions of protected species, and this repository is public.
2. Run the build script on your own computer:

   ```
   python tools/build_data.py "path/to/Comoros_Shark_and_Ray_Database.xlsx" build_out
   ```

   It needs Python with `pandas` and `openpyxl`. To place more older records on the map, add a third argument pointing to your `sites_gazetteer.csv` with coordinates filled in (keep that file out of this repository too).
3. Copy `build_out/data.json` over `data.json` here, commit and push. The site updates within a minute or two.
4. Check `build_out/data_issues.csv` for things to fix in the database. Don't commit it.

Totals on the page (species, records, camera drops, landings) come from `data.json`, so they update by themselves. The chapter text describes specific records and needs editing only if those records change.

## Data rules applied

- Wedgefishes, guitarfishes and sawfishes are shown at island level only, with no site or camera drop (database rule 9).
- No fisher, enumerator or contributor names are published.
- IUCN status is as listed in the database reference list.

## Credits

- Data: CORDIO East Africa Comoros shark and ray programme, with citizen science, partner and media reports.
- Island outlines: geoBoundaries (CC BY 4.0). Seafloor: Natural Earth (public domain).
- Photos: Pexels, joakant and an uncredited paper-cut artist, via Pixabay (Pixabay Content License).
- Species illustrations drawn for this map.

Contact: Joshua Rambahiniarison, CORDIO East Africa, jrambahiniarison@cordioea.net
