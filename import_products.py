import json
from supabase_handler import SupabaseHandler
from datetime import datetime

def import_products(json_path: str):
    handler = SupabaseHandler()
    success_count = 0
    fail_count = 0

    with open(json_path, 'r', encoding='utf-8') as f:
        try:
            products = json.load(f)
        except Exception as e:
            print(f"Failed to load JSON: {e}")
            return

    if isinstance(products, list):
        product_list = products
    elif isinstance(products, dict):
        # Convert dict of {id: product_data} to list of product_data dicts
        product_list = []
        for pid, pdata in products.items():
            if isinstance(pdata, dict):
                # Inject id if missing
                if 'id' not in pdata or not pdata['id']:
                    pdata['id'] = pid
                product_list.append(pdata)
    else:
        print("JSON root is neither a list nor a dict of products.")
        return

    for idx, product in enumerate(product_list, 1):
        # Map image_url to images for Supabase
        if 'image_url' in product and product['image_url']:
            product['images'] = product['image_url']
        else:
            product['images'] = []

        # Construct product link
        product_id = product.get('id') or ''
        product['link'] = f"https://espweb.asicentral.com/Default.aspx?appCode=WESP&appVersion=4.1.0&page=ProductDetails&referrerPage=ProductResults&refPgId=128755&referrerModule=PRDRES&refModSufx=Generic&PCUrl=1&productID={product_id}&autoLaunchVS=0&tab=TopSellerlist"

        # Ensure last_updated is set if missing
        if 'last_updated' not in product or product['last_updated'] is None:
            from datetime import datetime
            product['last_updated'] = datetime.utcnow().isoformat()

        created = handler.create_product(product)
        if created:
            success_count += 1
            #print(f"[{idx}] Imported product ID: {created.id}")
        else:
            fail_count += 1
            print(f"[{idx}] Failed to import product: {product.get('id', 'unknown')}")

    print(f"Import complete. Success: {success_count}, Failed: {fail_count}")

if __name__ == "__main__":
    import_products("Test/all_products_20250410_0117.json")
