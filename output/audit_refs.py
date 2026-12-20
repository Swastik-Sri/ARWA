import requests

queries = [
    ("Azoulay2015", "Retractions Azoulay Furman Krieger Murray", "publication_year:2015"),
    ("Azoulay2017", "The career effects of scandal Evidence from scientific retractions", "publication_year:2017"),
    ("BarIlan2017", "Post-retraction citations among manuscripts Bar-Ilan Halevi", "publication_year:2017-2019"),
    ("BarIlan2018", "Bar-Ilan Halevi Scientometrics retraction", "publication_year:2017-2020"),
    ("Abadie2022", "Robust Post-Matching Inference Abadie Spiess", "publication_year:2021-2023"),
    ("Cabanac2021", "Tortured phrases Cabanac Labbe", "publication_year:2021-2022"),
    ("Else2021", "Paper mills fake science Else Van Noorden", "publication_year:2021"),
    ("vanNoorden2023", "More than 10000 research papers were retracted in 2023", "publication_year:2023"),
]

for lbl, q, flt in queries:
    try:
        r = requests.get(
            "https://api.openalex.org/works",
            params={"search": q, "filter": flt, "per-page": 2, "api_key": "uiDDRkdordWhPdR5lKWJRm"},
            timeout=15,
        ).json()
        print(f"=== {lbl} ===")
        for w in r.get("results", []):
            src = ((w.get("primary_location") or {}).get("source") or {}).get("display_name")
            auths = [a["author"]["display_name"] for a in w.get("authorships", [])]
            print(f"  DOI: {w.get('doi')} | Year: {w.get('publication_year')} | Journal: {src} | Biblio: {w.get('biblio')} | Authors: {auths} | Title: {w.get('title')}")
    except Exception as e:
        print(f"=== {lbl} ERROR: {e} ===")
