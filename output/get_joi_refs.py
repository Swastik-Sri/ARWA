import requests

for doi in ("10.1016/j.joi.2018.04.004", "10.1016/j.jeconom.2021.03.014", "10.1257/aer.20181169"):
    w = requests.get(f"https://api.openalex.org/works/https://doi.org/{doi}", params={"api_key": "uiDDRkdordWhPdR5lKWJRm"}, timeout=10).json()
    print(w.get("doi"), "|", w.get("publication_year"), "|", (w.get("primary_location") or {}).get("source", {}).get("display_name"), "|", w.get("biblio"), "|", [a["author"]["display_name"] for a in w.get("authorships", [])], "|", w.get("title"))

r = requests.get("https://api.openalex.org/works", params={"search": "Poisson citation regression", "filter": "primary_location.source.id:S205292342,publication_year:2018-2025", "per-page": 3, "api_key": "uiDDRkdordWhPdR5lKWJRm"}, timeout=10).json()
for w in r.get("results", []):
    print("JOI:", w.get("doi"), "|", w.get("publication_year"), "|", w.get("biblio"), "|", [a["author"]["display_name"] for a in w.get("authorships", [])], "|", w.get("title"))
