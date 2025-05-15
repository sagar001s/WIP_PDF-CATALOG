import requests

API_BASE_URL = "https://api.psrestful.com"
API_KEY = "da55c79ebde751af67fcd65c2fd504f2"  # Replace with your actual API key
SUPPLIER_ID = "SanMar"  # Replace with your actual supplier ID

# Sample product IDs as multiline string (replace with your input)
PRODUCT_IDS = """
TM1MU411
TM1MU412
TM1MU425
TM1MW452
TM1MW453
TM1WW001
TM1WW002
TM1WW003
TM1MY391
TM1MY394
TM1MY404
TM1WX002
TM1LD002
TM1LD003
TM1LD004
TM1MZ334
TM1MZ335
TM1MZ342
TM1MZ344
TM1LD005
TM1MAA369
TM1MAA370
TMB100
TMB106
TMB200
TMB205
TMB300
TMB400
TMB401
TMB402
TM1LF071
TMA41461
TMB109
TMB301
TMB500
""".strip().splitlines()

HEADERS = {
    "Authorization": f"Bearer {API_KEY}",
    "Accept": "application/json"
}

def get_product_urls(supplier_id, product_id):
    url = f"https://api.psrestful.com/v2.0.0/suppliers/{supplier_id}/products/{product_id}"
    try:
        response = requests.get(url, headers=HEADERS)
        response.raise_for_status()
        data = response.json()
        urls = data.get("productUrls", [])
        return [entry.get("url") for entry in urls if "url" in entry]
    except requests.exceptions.RequestException as e:
        print(f"Error fetching product {product_id}: {e}")
        return []

def main():
    for product_id in PRODUCT_IDS:
        urls = get_product_urls(SUPPLIER_ID, product_id.strip())
        for url in urls:
            print(url)

if __name__ == "__main__":
    main()
