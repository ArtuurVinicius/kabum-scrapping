import requests
from openpyxl import Workbook
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from utils.utils import normalize_title_to_link
from time import sleep
import re
from io import BytesIO
import base64
from flask import Flask, jsonify
from pprint import pprint
from pathlib import Path

def fetch_hardware(page):
    url = f"https://servicespub.prod.api.aws.grupokabum.com.br/catalog/v2/products-by-category/hardware?page_number={page}&page_size=100&facet_filters=&sort=most_searched&is_prime=false&payload_data=products_category_filters&include=gift"
    try:
        response = requests.get(url)
        response.raise_for_status()
    except requests.exceptions.HTTPError as err:
        print(
            f"Erro ao fazer a requisição: url{url}, status_code: {response.status_code}"
        )
        raise err

    l_products = [
        {
            "id": x["id"],
            "name": x["attributes"]["title"],
            "price": x["attributes"]["price"],
            "price_with_discount": x["attributes"]["price_with_discount"],
            "quantity_available": (x["attributes"].get("offer") or {}).get("quantity_available", 0),
            "score_of_ratings": x["attributes"]["score_of_ratings"],
            "number_of_ratings": x["attributes"]["number_of_ratings"],
            "photos-g": str((x["attributes"].get("photos") or {}).get("g")),
            "warranty": x["attributes"]["warranty"],
            "url": f'https://www.kabum.com.br/produto/{x["id"]}/{normalize_title_to_link(x["attributes"]["title"])}',
        }
        for x in response.json()["data"]
    ]

    return l_products


def filter_ram_sodimm_32(products):
    pattern = re.compile(r"\b32\s*gb\b", re.IGNORECASE)
    filtered = []
    for item in products:
        name = item["name"].lower()
        if "sodimm" in name and "ddr5" in name and pattern.search(name):
            filtered.append(item)
    return filtered


def hardware_data(category):
    url = "https://servicespub.prod.api.aws.grupokabum.com.br/catalog/v2/products-by-category/hardware?page_number=1&page_size=100&facet_filters=&sort=most_searched&is_prime=false&payload_data=products_category_filters&include=gift"
    response = requests.get(url)
    total_pages = response.json()["meta"]["total_pages_count"]
    total_products = []

    start = datetime.now()

    with ThreadPoolExecutor(
        max_workers=5
    ) as executor:
        futures = [
            executor.submit(fetch_hardware, page) for page in range(1, total_pages + 1)
        ]
        for i, future in enumerate(futures, 1):
            print(f"Processando página {i} de {total_pages}...")
            total_products.extend(future.result())

    print(f"total time para as reqs -> {datetime.now() - start}")
    return total_products


def to_excel(data, file_name):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Hardware Products"

    # Adiciona o cabeçalho
    headers = [
        "ID",
        "Name",
        "Price",
        "Price with Discount",
        "Quantity Available",
        "Score of Ratings",
        "Number of Ratings",
        "Photos (g)",
        "Warranty",
        "URL"
    ]
    sheet.append(headers)

    for item in data:
        sheet.append(list(item.values()))

    workbook.save(file_name)
    print(f"Arquivo Excel salvo como '{file_name}'")


def to_excel_bytes(data):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Hardware Products"
    headers = [
        "ID",
        "Name",
        "Price",
        "Price with Discount",
        "Quantity Available",
        "Score of Ratings",
        "Number of Ratings",
        "Photos (g)",
        "Warranty",
        "URL",
    ]
    sheet.append(headers)
    for item in data:
        sheet.append(list(item.values()))
    buf = BytesIO()
    workbook.save(buf)
    buf.seek(0)
    return buf.getvalue()


app = Flask(__name__)

DOWNLOADS_DIR = Path.home() / "Downloads"
DOWNLOADS_DIR.mkdir(exist_ok=True)

@app.route("/kabum", methods=["GET"])
def kabum_endpoint():
    hardware_inicial_data = hardware_data("hardware")
    ram_sodimm_32 = filter_ram_sodimm_32(hardware_inicial_data)
    file_path = DOWNLOADS_DIR / "hardware_products.xlsx"
    to_excel(ram_sodimm_32, file_name=file_path)
    return jsonify(
        {
            "message": "Arquivo salvo com sucesso.",
            "saved_to": str(file_path),
            "records": len(ram_sodimm_32),
        }
    )

def main():
    hardware_inicial_data = hardware_data("hardware")
    ram_sodimm_32 = filter_ram_sodimm_32(hardware_inicial_data)
    print(f"quantidade de produtos filtrados = {len(ram_sodimm_32)}")
    print("percorrendo produtos filtrados\n")
    sleep(2)
    for item in ram_sodimm_32:
        sleep(0.05)
        print(item["url"])

    file_path = DOWNLOADS_DIR / "hardware_products.xlsx"
    to_excel(ram_sodimm_32, file_name=file_path)
    print(f"Arquivo salvo em: {file_path}")

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8000)
