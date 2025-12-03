import pickle, requests, json, os

API_BASE = 'https://api.prd.mcal.codistica.xyz'
LOCALE   = 'es-ES'

# ——— 0) Path for your persistent ID map ———
id_map_file = 'elevator_ids.json'
if os.path.exists(id_map_file):
    with open(id_map_file, 'r', encoding='utf-8') as f:
        id_map = json.load(f)
else:
    id_map = {}  # entityId -> integer

# ——— 1) Load login cookies ———
with open('cookies.pkl', 'rb') as f:
    cookies = pickle.load(f)
session = requests.Session()
session.cookies = cookies

# ——— 2) Load your service‐company list ———
with open('service_company.txt', 'r', encoding='utf-8') as f:
    companies = json.load(f)

output = {}

for comp in companies:
    comp_id   = comp['servicecompanyId']
    comp_name = comp['name']
    print(f"→ Processing {comp_name}…")

    # ——— 3) Fetch all sites with pagination ———
    page = 0
    sites = []
    while True:
        # Make the request with pagination parameters
        r = session.get(f"{API_BASE}/sites", params={'locale': LOCALE, 'serviceCompanyId': comp_id, 'page': page})
        print(f"   • Fetching sites, page {page}…")
        r.raise_for_status()

        # Get the response data
        response = r.json()

        # Extract sites and append to list
        current_sites = response.get('data', {}).get('sites', [])
        sites.extend(current_sites)

        # Check if there are more pages
        pagination = response.get('data', {}).get('pagination', {})
        if pagination.get('hasMore', False):
            page += 1  # Go to the next page
        else:
            break  # No more pages

    print(f"   • Found {len(sites)} sites.")

    entries = []
    for site in sites:
        if isinstance(site, dict) and site.get('registeredElevators', 0) >= 1:
            site_id   = site['entityId']
            site_name = site.get('name', '')

            # Fetch elevators for that site
            r2 = session.get(f"{API_BASE}/elevators", params={
                'locale': LOCALE,
                'scope':  'mcal-entity-site',
                'target': site_id
            })
            r2.raise_for_status()
            elevators = r2.json().get('data', [])

            for elev in elevators:
                eid = elev.get('entityId')
                if not eid:
                    continue

                # ——— Assign persistent number if new ———
                if eid not in id_map:
                    id_map[eid] = len(id_map) + 1

                number = id_map[eid]
                url    = f"https://app.prd.mcal.codistica.xyz/site/{site_id}/elevators/{eid}"

                entries.append({
                    'number':    number,
                    'siteName':  site_name,
                    'url':       url
                })

    output[comp_name] = entries
    print(f"   • Found {len(entries)} elevators.")

# ——— 6) Write final JSON and ID map ———
with open('service_company_elevators.txt', 'w', encoding='utf-8') as f:
    json.dump(output, f, ensure_ascii=False, indent=2)
with open(id_map_file, 'w', encoding='utf-8') as f:
    json.dump(id_map, f, ensure_ascii=False, indent=2)

print(f"\n✓ Done. Output → {os.path.abspath('service_company_elevators.txt')}")
print(f"✓ ID map → {os.path.abspath(id_map_file)}")
