import requests
import re
import csv
import os
import argparse
from datetime import datetime
import time, random
from brands import BRAND_URLS

BASE_URL = "https://www.standvirtual.com/api/v1/search/"
USER_AGENTS = [
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36",
    "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/119 Safari/537.36",
    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/118 Safari/537.36"
]

# canonical output field order used for CSV and XLSX export
FIELDNAMES = [
    "brand", "id", "title", "price_eur", "year", "mileage_km", "model", "submodel", "version", "fuel", "engine_cc", "power_cv", "doors", "transmission", "color", "co2_g_km", "fixed_price", "features", "ad_features", "city", "url", "scraped_at"
]

# optional dependency for XLSX export
try:
    from openpyxl import Workbook, load_workbook
    HAVE_OPENPYXL = True
except Exception:
    HAVE_OPENPYXL = False

# optional dependency for DB export (SQLAlchemy + psycopg2)
try:
    from sqlalchemy import create_engine, text
    HAVE_SQLALCHEMY = True
except Exception:
    HAVE_SQLALCHEMY = False


def fetch_page(page=1, make=None):
    headers = {"User-Agent": random.choice(USER_AGENTS)}
    params = {
        "app_iphone": "1",
        "json": "1",
        "page": str(page),
    }
    if make:
        params["search[filter_enum_make]"] = make

    r = requests.get(BASE_URL, headers=headers, params=params, timeout=15)
    r.raise_for_status()
    return r.json()


def parse_price(price_str):
    if not price_str:
        return None
    # remove non-digit characters and parse
    nums = re.findall(r"\d+", str(price_str))
    return float("".join(nums)) if nums else None


def save_record(record, output_path):
    """Save a single record to CSV or XLSX depending on output_path extension."""
    fieldnames = FIELDNAMES
    if str(output_path).lower().endswith(".xlsx"):
        if not HAVE_OPENPYXL:
            raise RuntimeError("openpyxl is required for XLSX export. Install it with: pip install openpyxl")
        # create new workbook with header if it doesn't exist, otherwise append
        
        if not os.path.exists(output_path):
            wb = Workbook()
            ws = wb.active
            ws.append(fieldnames)
            ws.append([record.get(fn) for fn in fieldnames])
            wb.save(output_path)
        else:
            wb = load_workbook(output_path)
            ws = wb.active
            # ensure header exists (simple heuristic)
            if ws.max_row == 0:
                ws.append(fieldnames)
            ws.append([record.get(fn) for fn in fieldnames])
            wb.save(output_path)
    else:
        file_exists = os.path.isfile(output_path)
        with open(output_path, "a", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            if not file_exists:
                writer.writeheader()
            writer.writerow(record)


def save_record_to_db(record, db_url):
    """Upsert car and insert price into Postgres via SQLAlchemy."""
    if not HAVE_SQLALCHEMY:
        raise RuntimeError("SQLAlchemy and psycopg2 are required for DB export. Install with: pip install sqlalchemy psycopg2-binary")
    engine = create_engine(db_url)
    with engine.begin() as conn:
        # create tables if necessary (idempotent)
        conn.execute(text("""
        CREATE TABLE IF NOT EXISTS cars (
            id text primary key,
            title text,
            model text,
            year int,
            fuel text,
            engine text,
            source text,
            country text,
            city text,
            url text,
            first_seen timestamp default now(),
            last_seen timestamp default now()
        );
        """))
        conn.execute(text("""
        CREATE TABLE IF NOT EXISTS car_prices (
            price_id serial primary key,
            car_id text references cars(id),
            price_eur numeric,
            scraped_at timestamp default now()
        );
        """))

        # upsert car record
        conn.execute(text("""
        INSERT INTO cars (id, title, model, year, fuel, engine, source, country, city, url, first_seen, last_seen)
        VALUES (:id, :title, :model, :year, :fuel, :engine, :source, :country, :city, :url, now(), now())
        ON CONFLICT (id) DO UPDATE SET
            title = EXCLUDED.title,
            model = EXCLUDED.model,
            year = EXCLUDED.year,
            fuel = EXCLUDED.fuel,
            engine = EXCLUDED.engine,
            source = EXCLUDED.source,
            country = EXCLUDED.country,
            city = EXCLUDED.city,
            url = EXCLUDED.url,
            last_seen = now();
        """), {
            'id': record.get('id'),
            'title': record.get('title'),
            'model': record.get('model'),
            'year': record.get('year'),
            'fuel': record.get('fuel'),
            'engine': (str(record.get('engine_cc')) + ' cc') if record.get('engine_cc') else None,
            'source': 'standvirtual',
            'country': None,
            'city': record.get('city'),
            'url': record.get('url')
        })

        # insert price snapshot
        conn.execute(text("INSERT INTO car_prices (car_id, price_eur, scraped_at) VALUES (:car_id, :price_eur, :scraped_at)"), {
            'car_id': record.get('id'),
            'price_eur': record.get('price_eur'),
            'scraped_at': record.get('scraped_at')
        })


def main():
    parser = argparse.ArgumentParser(description="Scrape standvirtual by brand and save results to CSV, XLSX or a Postgres DB")
    parser.add_argument("--brands", default="all", help="Comma-separated brand slugs or 'all' (default: all)")
    parser.add_argument("--max-pages", type=int, default=5, help="Max pages per brand to fetch (default: 5)")
    parser.add_argument("--output", default="scraped_cars.xlsx", help="CSV or XLSX output file (default: scraped_cars.xlsx)")
    parser.add_argument("--db-url", default=None, help="SQLAlchemy DB URL for saving records (optional)")
    parser.add_argument("--skip-file", action="store_true", help="If set, do not write CSV/XLSX output file and only save to DB when --db-url is provided")
    args = parser.parse_args()

    if args.brands == "all":
        brand_list = [(name, slug) for name, slug in BRAND_URLS.items()]
    else:
        requested = [b.strip().lower() for b in args.brands.split(",")]
        brand_list = [(name, slug) for name, slug in BRAND_URLS.items() if slug in requested or name.lower() in requested]
        if not brand_list:
            print("No matching brands found for:", args.brands)
            return

    for name, slug in brand_list:
        print(f"Scraping brand: {name} ({slug})")
        try:
            first_page = fetch_page(1, make=slug)
        except Exception as e:
            print("Failed to fetch first page for", slug, e)
            continue

        total_pages = first_page.get("search_result", {}).get("total_pages", 0)
        pages_to_fetch = min(total_pages, args.max_pages) if total_pages else args.max_pages

        for page in range(1, pages_to_fetch + 1):
            try:
                data = fetch_page(page, make=slug)
            except Exception as e:
                print("Failed to fetch page", page, "for", slug, e)
                break

            ads = data.get("search_result", {}).get("ads", [])

            time.sleep(random.uniform(2, 6))  # polite pause

            for car in ads:
                raw_price = car.get("gross_price")
                price = parse_price(raw_price)

                year = next((p[1] for p in car.get("params", []) if p[0] == "Ano"), None)
                year = int(re.findall(r"\d{4}", str(year))[0]) if year and re.findall(r"\d{4}", str(year)) else None

                mileage = next((p[1] for p in car.get("params", []) if p[0] == "Quilómetros"), None)
                mileage = parse_price(mileage)

                # parse params into a dict for easier extraction of additional fields
                params = car.get("params", [])
                params_dict = {k: v for k, v in params}
                def get_param(*keys):
                    for k in keys:
                        if k in params_dict:
                            return params_dict[k]
                    return None

                model = get_param("Modelo", "Modelo ")
                submodel = get_param("Sub-modelo", "Sub-modelo ")
                version = get_param("Versão", "Versão ")
                fuel = get_param("Combustível", "Combustivel")

                engine_cc_raw = get_param("Cilindrada")
                engine_cc = int(parse_price(engine_cc_raw)) if engine_cc_raw and parse_price(engine_cc_raw) else None

                power_raw = get_param("Potência", "Potencia")
                power_cv = int(parse_price(power_raw)) if power_raw and parse_price(power_raw) else None

                doors_raw = get_param("Nº de portas", "N\u00ba de portas", "N de portas")
                doors = int(parse_price(doors_raw)) if doors_raw and parse_price(doors_raw) else None

                transmission = get_param("Tipo de Caixa")
                color = get_param("Cor")

                co2_raw = get_param("Emiss\u00f5es CO2", "Emissões CO2", "Emiss\u0000es CO2")
                co2_g_km = int(parse_price(co2_raw)) if co2_raw and parse_price(co2_raw) else None

                fixed_price_raw = get_param("Valor Fixo ", "Valor Fixo")
                fixed_price = True if fixed_price_raw and str(fixed_price_raw).strip().lower().startswith("sim") else False

                # aggregate feature-like fields into a single semicolon-separated string
                features_keys = ["\u00c1udio e Multim\u00e9dia", "Áudio e Multimédia", "Conforto e Outros Equipamentos", "Electr\u00f3nica e Assist\u00eancia \u00e0 Condu\u00e7\u00e3o", "Electrónica e Assistência à Condução", "Performance e Tuning", "Segurança"]
                features_list = [params_dict[k] for k in features_keys if k in params_dict]
                features = "; ".join(features_list) if features_list else None

                ad_features = car.get("ad_features") or []
                ad_features_str = ";".join(ad_features) if isinstance(ad_features, list) else (ad_features or None)

                record = {
                    "brand": slug,
                    "id": car.get("id"),
                    "title": car.get("title"),
                    "price_eur": price,
                    "year": year,
                    "mileage_km": mileage,
                    "model": model,
                    "submodel": submodel,
                    "version": version,
                    "fuel": fuel,
                    "engine_cc": engine_cc,
                    "power_cv": power_cv,
                    "doors": doors,
                    "transmission": transmission,
                    "color": color,
                    "co2_g_km": co2_g_km,
                    "fixed_price": fixed_price,
                    "features": features,
                    "ad_features": ad_features_str,
                    "city": car.get("city_label"),
                    "url": car.get("url"),
                    "scraped_at": datetime.utcnow().isoformat()
                }

                if args.db_url:
                    try:
                        save_record_to_db(record, args.db_url)
                    except Exception as e:
                        print("Failed saving to DB for", record.get('id'), e)
                if not getattr(args, 'skip_file', False):
                    save_record(record, args.output)

        # polite pause between brands
        time.sleep(random.uniform(3, 7))


if __name__ == "__main__":
    main()
