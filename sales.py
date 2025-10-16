import os
import requests
from datetime import datetime
import FreeSimpleGUI as sg
from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill, Alignment, Border, Side, Font
import win32com.client
from openpyxl.utils import get_column_letter
from math import ceil
import pymysql
from pymysql.connections import Connection
from pymysql.cursors import DictCursor
from datetime import datetime
import logging
import json

# Настройка логирования
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

asset_path = os.path.abspath("./assets")
with open(os.path.join(asset_path, "config.json"), 'r') as file:
    app_config = json.load(file)

# Настройка подключения с использованием pymysql
db_config = {
    "host": "192.168.100.170",
    "user": "root",
    "password": "root",
    "database": "bestserver",
}



def get_token_from_db(id, company_name, category):
    """Получение токена из базы данных."""
    logger.info(f"Попытка получить токен из базы данных для ID={id}, Company={company_name}, Category={category}")
    try:
        # Подключение к базе данных
        conn = pymysql.connect(**db_config, cursorclass=DictCursor)
        with conn.cursor() as cursor:
            query = """
                SELECT token, expiration_date
                FROM api_data
                WHERE id = %s AND company_name = %s AND category = %s
            """
            cursor.execute(query, (id, company_name, category))
            result = cursor.fetchone()

        if result:
            token = result.get("token")
            return token
        else:
            logger.warning("Токен не найден.")
        return None
    except pymysql.MySQLError as e:
        logger.error(f"Ошибка базы данных: {e}")
        return None
    
if app_config["custom"]:
    pass
else:
    if "bestshoes_key" in app_config.keys():
        keyBestShoes = app_config["bestshoes_key"]
    else:
        keyBestShoes = get_token_from_db(7, "Bestshoes", "WB")
    
    if "armbest_key" in app_config.keys():
        keyArmbest = app_config["armbest_key"]
    else:
        keyArmbest = get_token_from_db(4, "Armbest", "WB")
    
    if "best26_key" in app_config.keys():
        keyBest26 = app_config["best26_key"]
    else:
        keyBest26 = get_token_from_db(10, "Best26", "WB")
    
    if "arm2_key" in app_config.keys():
        keyArm2 = app_config["arm2_key"]
    else:
        keyArm2 = get_token_from_db(16, "Arm2", "WB")


headers_wb = {
    "cookie": "_wbauid=649055571673273678; ___wbu=0dcb985f-9bbc-4e09-aac8-5b34faeaaba7.1673273692; x-supplier-id-external=72ec9444-ef67-44a7-9e28-5802dd286959; BasketUID=dd5cd1ea-3421-433b-98cf-67507042c30a; __wba_s=1; _wbSes=CfDJ8AWWMWjqGi1JjkSMZ0BmMOamvwU2phKCi0SJKrcPvL244bEFASsLseNm6ufcLVQTallS74jfn0gv5Ij3J9ygNeMggOu6Ujtk8ViHcGtCXyX67n3of+4If24j/yU66URuw2/tZXhQa+IhQrzq5VJO7YarDuWjMN1RdsAHuAPlFGg1; WILDAUTHNEW_V3=7DE04A0E148BCF4AB60B446E27DAFCF5DC5510E92005DAAF02C11ADC1A76C94411155D40C2D09183C1511BAB4182581FEB367D714CCBE1D70782EF96E5F25F5C94749B23E90FD1D0A2633C70CD3F39F15806B0570657DFA6CC48A862A9278B775E4C55942EF2EE17D5E5E829BFDE36CCF6F8FEA64B2E8314091026660F5357D0DB19A854AC9B8CFC932F13ADE4B5A9098ED46470B3F93713CF9336EE346A95D12E36D4640C13C96C45C7D8F1F94251895CA5046414BEDEA14CEF8D9F2BEEB6DFF25BBC552FC002CE1E74340D2DC26B4577865AD7F856DF3DD0686C575282CFACB4951D05C7061FBB64F30FBA1B311BC9217ACE95EDCFFF50E5B35DEF9AE41597F54CA80547295D735C33402DCD11C5EA4B5CC7E3115A23A44F7C3ABF3C333EB0EAA359D0845E0DB8745303619AAD7A51B1282758; um=uid=w7TDssOkw7PCu8KwwrHCtcKwwrTCucK1wrLCsg%3d%3d:proc=100:ehash=d41d8cd98f00b204e9800998ecf8427e; ncache=117986_1733_117501_507_3158_204939_120762_159402_2737_130744_686_1193_206968_206348_205228_172430_117442_117866;80_38_4_64_83_33_68_70_69_30_86_40_1_66_110_22_31_48_114;-1075831_-79374_-367666_-2133464; __bsa=basket-ru-44; ___wbs=9e65fb57-3780-4d07-b784-8f4e779c7568.1687339021"
}

ewb = load_workbook(
    os.path.join(asset_path, "categories.xlsx"), data_only=True, read_only=False
)
ews = ewb.active
expenses = dict(
    [
        ("summer", ews["K2"].value),
        ("winter_high", ews["K3"].value),
        ("galoshes", ews["K4"].value),
        ("winter_low", ews["K5"].value),
        ("galoshes_children", ews["K6"].value),
        ("stuffers", ews["K7"].value),
        ("jibbs6", ews["K8"].value),
        ("jibbs10", ews["K9"].value),
        ("jibbs20", ews["K10"].value),
        ("jibbs50", ews["K11"].value),
        ("jibbs100", ews["K12"].value),
        ("winter_children", ews["K13"].value),
    ]
)
bold_border = Side(border_style="medium", color="FF000000")
thin_border = Side(border_style="thin", color="FF000000")
bold_red_border = Side(border_style="medium", color="ff0000")


def make_shard_url(num):
    n3 = num // 1000
    n5 = num // 100000

    def host(t):
        if t >= 0 and t <= 143:
            return "basket-01.wb.ru"
        elif t >= 144 and t <= 287:
            return "basket-02.wb.ru"
        elif t >= 288 and t <= 431:
            return "basket-03.wb.ru"
        elif t >= 432 and t <= 719:
            return "basket-04.wb.ru"
        elif t >= 720 and t <= 1007:
            return "basket-05.wb.ru"
        elif t >= 1008 and t <= 1061:
            return "basket-06.wb.ru"
        elif t >= 1062 and t <= 1115:
            return "basket-07.wb.ru"
        elif t >= 1116 and t <= 1169:
            return "basket-08.wb.ru"
        elif t >= 1170 and t <= 1313:
            return "basket-09.wb.ru"
        elif t >= 1314 and t <= 1601:
            return "basket-10.wb.ru"
        elif t >= 1602 and t <= 1655:
            return "basket-11.wb.ru"
        elif t >= 1656 and t <= 1919:
            return "basket-12.wb.ru"
        elif t >= 1920 and t <= 2045:
            return "basket-13.wb.ru"
        elif t >= 2046 and t <= 2189:
            return "basket-14.wb.ru"
        elif t >= 2190 and t <= 2405:
            return "basket-15.wb.ru"
        elif t >= 2406 and t <= 2621:
            return "basket-16.wb.ru"
        elif t >= 2622 and t <= 2837:
            return "basket-17.wb.ru"
        elif t >= 2838 and t <= 3053:
            return "basket-18.wb.ru"
        elif t >= 3054 and t <= 3269:
            return "basket-19.wb.ru"
        elif t >= 3270 and t <= 3485:
            return "basket-20.wb.ru"
        else:
            return "basket-21.wb.ru"

    return f"https://{host(n5)}/vol{n5}/part{n3}/{num}"


def get_price_diff(nm):
    if not app_config["price_history"]:
        return -99999
    url = make_shard_url(nm) + "/info/price-history.json"
    try:
        return int(
            str(
                round(
                    requests.get(url, headers=headers_wb).json().pop()["price"]["RUB"],
                    -2,
                )
            )[:-2]
        )
    except Exception as e:
        return -99999


def connect_to_wb(key):
    headers = {"Authorization": key, "content-type": "application/json"}
    PRICES = requests.get(
        "https://discounts-prices-api.wildberries.ru/api/v2/list/goods/filter?limit=1000",
        headers=headers,
    ).json()["data"]["listGoods"]
    LEFTOVERS = requests.get(
        "https://statistics-api.wildberries.ru/api/v1/supplier/stocks?dateFrom=2022-07-07",
        headers={"Authorization": key, "content-type": "application/json"},
    ).json()

    return PRICES, LEFTOVERS


def c2i(cell):  # клетку ексель преобразовать в число
    return int(cell.value)


def get_leftovers(nmId, leftowers):
    sums = dict()
    for size in leftowers:
        if size["nmId"] == nmId:
            if size["techSize"] not in sums:
                sums[size["techSize"]] = [size["quantity"], size["inWayToClient"]]
            else:
                sums[size["techSize"]][0] += size["quantity"]
                sums[size["techSize"]][1] += size["inWayToClient"]
    return sums


def create_general_excel_file(first_paths, second_paths, percents, save_folder, best26):
    error_msg = ""
    brand = ""
    wb = load_workbook(
        os.path.join(asset_path, "template.xlsm"), read_only=False, keep_vba=True
    )
    ws = wb.active

    if first_paths[0]:
        nawb = load_workbook(first_paths[0], read_only=False, data_only=True)
        naws = nawb.active
   
    with open(os.path.join(asset_path, "columns.txt"), "r") as f:
        f = f.readlines()
        brand_col = f[1].strip()
        art_col = f[3].strip()
        nm_col = f[5].strip()
        price_col = f[7].strip()
    
    if app_config["custom"]:
        PRICES, LEFTOVERS = connect_to_wb(app_config["key"])
        ws["P1"].value = app_config["name"]
        PROMOS = get_promos(app_config["name"])
    elif best26:
        PRICES, LEFTOVERS = connect_to_wb(keyBest26)
        ws["P1"].value = "BEST26"
        PROMOS = get_promos("BEST26")
    else:
        for i in range(2, 10):
            if first_paths[0]:
                if naws[f"{brand_col}{i}"].value == "Best Shoes":
                    PRICES, LEFTOVERS = connect_to_wb(keyBestShoes)
                    ws["P1"].value = "BEST SHOES"
                    PROMOS = get_promos("BEST SHOES")
                    break
                if naws[f"{brand_col}{i}"].value == "ARMBEST":
                    PRICES, LEFTOVERS = connect_to_wb(keyArmbest)
                    ws["P1"].value = "ARMBEST"
                    PROMOS = get_promos("ARMBEST")
                    break
                if naws[f"{brand_col}{i}"].value == "Best26":
                    PRICES, LEFTOVERS = connect_to_wb(keyBest26)
                    ws["P1"].value = "BEST26"
                    PROMOS = get_promos("BEST26")
                    break
                if naws[f"{brand_col}{i}"].value == "ARMBEST2":
                    PRICES, LEFTOVERS = connect_to_wb(keyArm2)
                    ws["P1"].value = "ARM2"
                    PROMOS = get_promos("ARM2")
                    brand = "ARM2"
                    break
    ws["P1"].fill = PatternFill(
        start_color="92D050",
        end_color="92D050",
        fill_type="solid",
    )
    ws["P1"].alignment = Alignment(horizontal="center", vertical="center")

    ri = 2  # Индекс строки
    if percents[1] != "":
        percents[1] = c2i(ews["Q3"]) - int(percents[1]) # без комиссии вб
        ws[f"G{ri-1}"] = f"Расх. {percents[1] + c2i(ews['Q2'])}%"
        if second_paths[0]:
            nawb2 = load_workbook(second_paths[0], data_only=True)
            naws2 = nawb2.active
    else:
        ws.column_dimensions["F"].hidden = True
        ws.column_dimensions["G"].hidden = True
        ws.column_dimensions["H"].hidden = True

    percents[0] = c2i(ews["Q3"]) - int(percents[0]) # без комиссии вб
    ws[f"D{ri-1}"] = f"Расх. {(percents[0] + c2i(ews['Q2']))}%"
    ws.sheet_properties.outlinePr.summaryBelow = False

    if first_paths[0]:  # первая акция
        for row in range(2, naws.max_row + 1):
            # print(f"{row}/{naws.max_row}")
            vendor_code = naws[f"{art_col}{row}"].value
            auto_action = naws[f"P{row}"].value
            nm = naws[f"{nm_col}{row}"].value

            for price in PRICES:
                if price["nmID"] == nm:
                    this_price = price["sizes"][0]["price"]
                    for size_price in price["sizes"]:
                        if size_price["price"] != this_price:
                            error_msg += (
                                "ОТЛИЧАЕТСЯ ЦЕНА НА РАЗМЕРАХ " + vendor_code + "\n"
                            )
                    for erow in range(2, ews.max_row + 1):
                        if ews[f"A{erow}"].value == vendor_code:
                            this_spp = get_spp(nm, PROMOS, price)
                            this_percent = percents[0] + c2i(ews[f"H{erow}"])
                            ws[f"A{ri}"] = vendor_code
                            if auto_action == '':
                                ws[f"A{ri}"].fill = PatternFill(start_color="4682B4", end_color="4682B4", fill_type="solid")
                                
                            ws[f"A{ri}"].hyperlink = (
                                f"https://www.wildberries.ru/catalog/{nm}/detail.aspx?targetUrl=GP"
                            )

                            if naws[f"A{row}"].value == "Да":
                                for ci in ["A", "B", "C", "E"]:
                                    ws[f"{ci}{ri}"].fill = PatternFill(
                                        start_color="9BC2E6",
                                        end_color="9BC2E6",
                                        fill_type="solid",
                                    )
                                ws[f"U{ri}"].value = -1
                            if c2i(
                                ews[f"E{erow}"]
                            ):  # модели, от которых мы избавляемся
                                ws[f"A{ri}"].fill = PatternFill(
                                    start_color="92D050",
                                    end_color="92D050",
                                    fill_type="solid",
                                )  # 5898bf
                            ws[f"B{ri}"] = naws[f"{price_col}{row}"].value
                            # ws[f"E{ri}"].value = (
                            #     c2i(naws[f"K{row}"])  # цена для акции
                            #     * ((100 - this_percent) / 100)  # - процент вб, - налог
                            #     - c2i(ews[f"F{erow}"])  # - себестоимость
                            #     - c2i(ews[f"C{erow}"])  # - расход
                            # )
                            if(brand == "ARM2"):
                                ws[f"E{ri}"].value = (
                                    f'=(B{ri}*{(100 - this_percent) / 100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])})'
                                )
                            else:
                                ws[f"E{ri}"].value = (
                                    f'=(B{ri}*{(100 - this_percent) / 100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])})'
                                )
                            ws[f"E{ri}"].number_format = "# ##0 ₽;[Red]-# ##0 ₽"
                            ws[f"I{ri}"] = (
                                this_price / 100 * (100 - price["discount"])
                            ) // 1
                            ws[f"L{ri}"].value = this_spp / 100
                            ws[f"L{ri}"].number_format = "0%"
                            ws[f"M{ri}"].value = "=O{0}-X{0}".format(ri)
                            ws[f"M{ri}"].number_format = (
                                "# ##[Red]0 ₽;[Color10]-# ##0 ₽"
                            )
                            if(brand == "ARM2"):
                                ws[f"K{ri}"].value = (
                                    f'=IF(J{ri}="", (I{ri}*{(100-this_percent)/100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])}), (J{ri}*{(100-this_percent)/100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])}))'
                                )
                            else:
                                ws[f"K{ri}"].value = (
                                    f'=IF(J{ri}="", (I{ri}*{(100-this_percent)/100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])}), (J{ri}*{(100-this_percent)/100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])}))'
                                )
                            ws[f"K{ri}"].number_format = "# ##0 ₽;[Red]-# ##0 ₽"

                            ws[f"N{ri}"] = vendor_code

                            ws[f"O{ri}"] = (
                                "=ROUNDDOWN(IF(ISBLANK(J{0}), IF(ISBLANK(D{0}), IF(ISBLANK(G{0}), I{0}*(1-L{0}), F{0}*(1-L{0})), B{0}*(1-L{0})), J{0}*(1-L{0})), 0)".format(
                                    ri
                                )
                            )

                            ws[f"R{ri}"].value = price["nmID"]  # нм
                            ws[f"S{ri}"].value = naws[
                                f"L{row}"
                            ].value  # тек. цена из файла
                            ws[f"T{ri}"].value = naws[
                                f"M{row}"
                            ].value  # тек. скидка из файла
                            ws[f"W{ri}"] = c2i(ews[f"D{erow}"]) # базовая скидка
                            ws[f"X{ri}"] = get_price_diff(price["nmID"])
                            ws[f"Z{ri}"] = c2i(ews[f"I{erow}"]) # минимум цены

                            ri += 1
                            leftovers = get_leftovers(nm, LEFTOVERS)
                            start_of_leftovers = ri
                            for size in sorted(leftovers):
                                ws[f"A{ri}"] = f"{vendor_code} ({size})"
                                ws[f"A{ri}"].number_format = "@"
                                ws[f"B{ri}"] = leftovers[size][1]
                                ws[f"C{ri}"] = leftovers[size][0]
                                ri += 1
                            ws.row_dimensions.group(
                                start_of_leftovers, ri - 1, hidden=True
                            )
                            break
                    else:
                        pass
                        print("Нет данных в таблице categories", vendor_code)
                        error_msg += (
                            "Нет данных в таблице categories " + vendor_code + "\n"
                        )
                        # ws.cell(ri, 2).value = vendor_code
                        # ws.cell(ri, 1).value = ".Нет данных в таблице categories"
                        # ri += 1
                    break

    if second_paths[0]:  # вторая акция
        for row2 in range(2, naws2.max_row + 1):
            vendor_code = naws2[f"{art_col}{row2}"].value
            nm = naws2[f"{nm_col}{row2}"].value
            for erow in range(2, ews.max_row + 1):
                if ews[f"A{erow}"].value == vendor_code:
                    this_percent = percents[1] + c2i(ews[f"H{erow}"])
                    this_spp = get_spp(nm, PROMOS, price)
                    for row in range(2, ws.max_row + 1):
                        if ws[f"A{row}"].value == vendor_code:
                            ws[f"F{row}"].value = naws2[f"{price_col}{row2}"].value
                            # ws[f"H{row}"].value = (
                            #     c2i(naws2[f"K{row2}"])  # цена для акции
                            #     * ((100 - this_percent) / 100)  # - процент вб, - налог
                            #     - c2i(ews[f"F{erow}"])  # - себестоимость
                            #     - c2i(ews[f"C{erow}"])  # - расход
                            # )
                            if naws2[f"A{row2}"].value == "Да":
                                for ci in ["F", "H"]:
                                    ws[f"{ci}{row}"].fill = PatternFill(
                                        start_color="9BC2E6",
                                        end_color="9BC2E6",
                                        fill_type="solid",
                                    )
                                ws[f"V{row}"].value = -1
                            
                            ws[f"H{row}"].value = (
                                f'=(F{row}*{(100 - this_percent) / 100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])})'
                            )
                            ws[f"H{row}"].number_format = "# ##0 ₽;[Red]-# ##0 ₽"

                            ws[f"V{row}"].value = naws2[f"N{row2}"].value

                            break
                    else:
                        for price in PRICES:
                            if price["nmID"] == nm:
                                this_price = price["sizes"][0]["price"]
                                for size_price in price["sizes"]:
                                    if size_price["price"] != this_price:
                                        error_msg += (
                                            "ОТЛИЧАЕТСЯ ЦЕНА НА РАЗМЕРАХ " + vendor_code + "\n"
                                        )
                                ws[f"A{ri}"] = vendor_code
                                ws[f"A{ri}"].hyperlink = (
                                    f"https://www.wildberries.ru/catalog/{nm}/detail.aspx?targetUrl=GP"
                                )

                                ws[f"F{ri}"].value = naws2[f"{price_col}{row2}"].value
                                # ws[f"H{ri}"].value = (
                                #     c2i(naws2[f"K{row2}"])  # цена для акции
                                #     * (
                                #         (100 - this_percent) / 100
                                #     )  # - процент вб, - налог
                                #     - c2i(ews[f"F{erow}"])  # - себестоимость
                                #     - c2i(ews[f"C{erow}"])  # - расход
                                # )
                                if(brand == "ARM2"):
                                    ws[f"H{ri}"].value = (
                                        f'=(F{ri}*{(100 - this_percent) / 100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])})'
                                    )
                                else:                                    
                                    ws[f"H{ri}"].value = (
                                        f'=(F{ri}*{(100 - this_percent) / 100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])})'
                                    )
                                ws[f"H{ri}"].number_format = "# ##0 ₽;[Red]-# ##0 ₽"

                                if c2i(
                                    ews[f"E{erow}"]
                                ):  # модели, от которых мы избавляемся
                                    ws[f"A{ri}"].fill = PatternFill(
                                        start_color="92D050",
                                        end_color="92D050",
                                        fill_type="solid",
                                    )
                                if naws2[f"A{row2}"].value == "Да":
                                    for ci in ["F", "H"]:
                                        ws[f"{ci}{ri}"].fill = PatternFill(
                                            start_color="9BC2E6",
                                            end_color="9BC2E6",
                                            fill_type="solid",
                                        )
                                    ws[f"V{ri}"].value = -1

                                ws[f"M{ri}"].value = "=O{0}-X{0}".format(ri)

                                ws[f"M{ri}"].number_format = (
                                    "# ##[Red]0 ₽;[Color10]-# ##0 ₽"
                                )
                                if(brand == "ARM2"):
                                    ws[f"K{ri}"].value = (
                                        f'=IF(J{ri}="", (I{ri}*{(100-this_percent)/100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])}), (J{ri}*{(100-this_percent)/100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])}))'
                                    )
                                else:
                                    ws[f"K{ri}"].value = (
                                        f'=IF(J{ri}="", (I{ri}*{(100-this_percent)/100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])}), (J{ri}*{(100-this_percent)/100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])}))'
                                    )
                                ws[f"K{ri}"].number_format = "# ##0 ₽;[Red]-# ##0 ₽"

                                ws[f"I{ri}"] = (
                                    this_price / 100 * (100 - price["discount"])
                                ) // 1
                                ws[f"L{ri}"].value = this_spp / 100
                                ws[f"L{ri}"].number_format = "0%"

                                ws[f"N{ri}"] = vendor_code

                                ws[f"O{ri}"] = (
                                    "=ROUNDDOWN(IF(ISBLANK(J{0}), IF(ISBLANK(D{0}), IF(ISBLANK(G{0}), I{0}*(1-L{0}), F{0}*(1-L{0})), B{0}*(1-L{0})), J{0}*(1-L{0})), 0)".format(
                                        ri
                                    )
                                )

                                ws[f"R{ri}"].value = price["nmID"]  # нм
                                ws[f"S{ri}"].value = naws2[
                                    f"L{row2}"
                                ].value  # тек. цена из файла
                                ws[f"T{ri}"].value = naws2[
                                    f"M{row2}"
                                ].value  # тек. скидка из файла

                                ws[f"W{ri}"] = c2i(ews[f"D{erow}"]) # базовая скидка
                                ws[f"X{ri}"] = get_price_diff(price["nmID"])
                                ws[f"Z{ri}"] = c2i(ews[f"I{erow}"]) # минимум цены

                                ri += 1

                                leftovers = get_leftovers(
                                    naws2[f"E{row2}"].value, LEFTOVERS
                                )
                                start_of_leftovers = ri
                                for size in sorted(leftovers):
                                    ws[f"A{ri}"] = f"{vendor_code} ({size})"
                                    ws[f"A{ri}"].number_format = "@"
                                    ws[f"B{ri}"] = leftovers[size][1]
                                    ws[f"C{ri}"] = leftovers[size][0]
                                    ri += 1
                                ws.row_dimensions.group(
                                    start_of_leftovers, ri - 1, hidden=True
                                )
                                break
                    break
            else:
                pass
                print("Нет данных в таблице categories", vendor_code)
                error_msg += "Нет данных в таблице categories " + vendor_code + "\n"
                # ws.cell(ri, 2).value = vendor_code
                # ws.cell(ri, 1).value = ".Нет данных в таблице categories"
                # ri += 1


    wb.save(os.path.join(asset_path, "output.xlsm"))
    wb.close()
    if first_paths[0]:
        nawb.close()
    if second_paths[0]:
        nawb2.close()

    excel = win32com.client.Dispatch("Excel.Application")
    wb = excel.Workbooks.Open(os.path.join(asset_path, "output.xlsm"))

    ws = wb.Worksheets(1)
    ws.Range(f"A2:Z{ri-1}").Sort(Key1=ws.Range("A1"), Order1=1, Orientation=1)
    wb.Save()
    excel.Application.Quit()

    wb = load_workbook(
        os.path.join(asset_path, "output.xlsm"), read_only=False, keep_vba=True
    )
    ws = wb.active
    for row in range(2, ws.max_row + 1):
        if ws[f"I{row}"].value:
            ws.merge_cells(f"B{row}:C{row}")
            for col in range(1, 16):
                ws[f"{get_column_letter(col)}{row}"].border = Border(
                    left=thin_border,
                    bottom=thin_border,
                    right=thin_border,
                    top=thin_border,
                )
            ws[f"A{row}"].number_format = "@"
            ws[f"N{row}"].number_format = "@"
            ws[f"D{row}"].font = Font(name="Wingdings 2", size=12)
            ws[f"D{row}"].alignment = Alignment(horizontal="center", vertical="center")
            ws[f"G{row}"].font = Font(name="Wingdings 2", size=12)
            ws[f"G{row}"].alignment = Alignment(horizontal="center", vertical="center")

        else:
            for col in range(1, 4):
                ws[f"{get_column_letter(col)}{row}"].border = Border(
                    left=thin_border,
                    bottom=thin_border,
                    right=thin_border,
                    top=thin_border,
                )
                ws[f"{get_column_letter(col)}{row}"].fill = PatternFill(
                    start_color="F6FE50",
                    end_color="F6FE50",
                    fill_type="solid",
                )
            ws[f"C{row}"].border = Border(
                left=thin_border, bottom=thin_border, top=thin_border, right=bold_border
            )
            ws.merge_cells(f"D{row}:E{row}")
            ws.merge_cells(f"G{row}:H{row}")
        
        # print(f"{row}/{ws.max_row}")

    if not app_config["custom"]:
        for i in range(2, 10):
            ws[f"B{row+i}"].alignment = Alignment(horizontal="right")
        ws[f"B{row+2}"] = "Расходы на летнюю продукцию:"
        ws[f"C{row+2}"] = expenses["summer"]
        ws[f"B{row+3}"] = "Расходы на аляски высокие:"
        ws[f"C{row+3}"] = expenses["winter_high"]
        ws[f"B{row+4}"] = "Расходы на сабо галоши:"
        ws[f"C{row+4}"] = expenses["galoshes"]
        ws[f"B{row+5}"] = "Расходы на аляски:"
        ws[f"C{row+5}"] = expenses["winter_low"]
        ws[f"B{row+6}"] = "Расходы на галоши детские:"
        ws[f"C{row+6}"] = expenses["galoshes_children"]
        ws[f"B{row+7}"] = "Расходы на вкладыши:"
        ws[f"C{row+7}"] = expenses["stuffers"]
        ws[f"B{row+8}"] = "Расходы на джиббитсы:"
        ws[f"C{row+8}"] = "{}, {}, {}, {}, {}".format(
            expenses["jibbs6"],
            expenses["jibbs10"],
            expenses["jibbs20"],
            expenses["jibbs50"],
            expenses["jibbs100"],
        )
        ws[f"B{row+9}"] = "Расходы на аляски детские:"
        ws[f"C{row+9}"] = expenses["winter_children"]

    current_datetime = datetime.now().strftime("%m_%d_%H.%M")
    wb.save(
        os.path.join(
            save_folder, f"Файл для редактирования акций {current_datetime}.xlsm"
        )
    )
    return error_msg


def get_sales_file(file_path, save_path):
    wb = load_workbook(file_path)
    ws = wb.active
    awb1 = Workbook()
    aws1 = awb1.active
    awb2 = Workbook()
    aws2 = awb2.active

    # aws1[
    #     "A1"
    # ] = """Артикул
    # поставщика"""
    # aws1["B1"] = "Номенклатура (код 1С)"
    # aws1["C1"] = "Текущая розничная цена"
    # aws1["D1"] = "Плановая цена для акции"
    # aws1["E1"] = "Текущая скидка на сайте, %"
    # aws1["F1"] = "Загружаемая скидка для участия в акции"

    # aws2[
    #     "A1"
    # ] = """Артикул
    # поставщика"""
    # aws2["B1"] = "Номенклатура (код 1С)"
    # aws2["C1"] = "Текущая розничная цена"
    # aws2["D1"] = "Плановая цена для акции"
    # aws2["E1"] = "Текущая скидка на сайте, %"
    # aws2["F1"] = "Загружаемая скидка для участия в акции"

    aws1["A1"] = "Бренд"
    aws1["B1"] = "Категория"
    aws1["C1"] = "Артикул WB"
    aws1["D1"] = "Артикул продавца"
    aws1["E1"] = "Последний баркод"
    aws1["F1"] = "Остатки WB"
    aws1["G1"] = "Остатки продавца"
    aws1["H1"] = "Оборачиваемость"
    aws1["I1"] = "Текущая цена"
    aws1["J1"] = "Новая цена"
    aws1["K1"] = "Текущая скидка"
    aws1["L1"] = "Новая скидка"

    aws2["A1"] = "Бренд"
    aws2["B1"] = "Категория"
    aws2["C1"] = "Артикул WB"
    aws2["D1"] = "Артикул продавца"
    aws2["E1"] = "Последний баркод"
    aws2["F1"] = "Остатки WB"
    aws2["G1"] = "Остатки продавца"
    aws2["H1"] = "Оборачиваемость"
    aws2["I1"] = "Текущая цена"
    aws2["J1"] = "Новая цена"
    aws2["K1"] = "Текущая скидка"
    aws2["L1"] = "Новая скидка"

    row1 = 2
    row2 = 2
    for row in range(2, ws.max_row + 1):
        if not ws[f"I{row}"].value:
            continue
        if ws[f"J{row}"].value:
            continue
        if ws[f"D{row}"].value and ws[f"U{row}"].value == -1:
            continue
        if ws[f"G{row}"].value and ws[f"V{row}"].value == -1:
            continue
        action_chooser = True  # True - первая акция, False - вторая акция
        if ws[f"D{row}"].value and ws[f"G{row}"].value:
            if not ws[f"B{row}"].value or not ws[f"F{row}"].value:
                raise Exception(
                    "Неправильно заполнен эксель файл: галочка стоит на пустой акции"
                )
            if c2i(ws[f"F{row}"]) < c2i(ws[f"B{row}"]):
                action_chooser = False
        elif ws[f"D{row}"].value:
            if not ws[f"B{row}"].value:
                raise Exception(
                    "Неправильно заполнен эксель файл: галочка стоит на пустой акции"
                )
        elif ws[f"G{row}"].value:
            if not ws[f"F{row}"].value:
                raise Exception(
                    "Неправильно заполнен эксель файл: галочка стоит на пустой акции"
                )
            action_chooser = False
        else:
            continue

        if action_chooser:
            aws1[f"D{row1}"] = ws[f"A{row}"].value
            aws1[f"C{row1}"] = ws[f"R{row}"].value
            aws1[f"J{row1}"] = ceil(
                c2i(ws[f"B{row}"]) / (100 - c2i(ws[f"W{row}"])) * 100
            )
            aws1[f"L{row1}"] = c2i(ws[f"W{row}"])
            if c2i(ws[f"B{row}"]) < c2i(ws[f"Z{row}"]):
                art = ws[f"A{row}"].value
                awb1.close()
                awb2.close()
                wb.close()
                raise Exception(f"Неправильно заполнен эксель файл: цена на артикуле {art} слишком низкая!")
            row1 += 1
        else:
            aws2[f"D{row2}"] = ws[f"A{row}"].value
            aws2[f"C{row2}"] = ws[f"R{row}"].value
            aws2[f"J{row2}"] = ceil(
                c2i(ws[f"F{row}"]) / (100 - c2i(ws[f"W{row}"])) * 100
            )
            aws2[f"L{row2}"] = c2i(ws[f"W{row}"])

            
            if c2i(ws[f"F{row}"]) < c2i(ws[f"Z{row}"]):
                art = ws[f"A{row}"].value
                awb1.close()
                awb2.close()
                wb.close()
                raise Exception(f"Неправильно заполнен эксель файл: цена на артикуле {art} слишком низкая!")

            row2 += 1

    current_datetime = datetime.now().strftime("%m_%d_%H.%M")
    if aws1.max_row != 1:
        awb1.save(
            os.path.join(
                save_path,
                f"Загружаемый файл акций 1 {ws['D1'].value} {current_datetime}.xlsx",
            )
        )
    if aws2.max_row != 1:
        awb2.save(
            os.path.join(
                save_path,
                f"Загружаемый файл акций 2 {ws['G1'].value} {current_datetime}.xlsx",
            )
        )

    awb1.close()
    awb2.close()
    wb.close()


def get_auto_file(file_path, save_path):
    wb = load_workbook(file_path)
    ws = wb.active
    pwb = Workbook()
    pws = pwb.active
    # pws["A1"] = "Артикул продавца"
    # pws["B1"] = "Артикул WB"
    # pws["C1"] = "Текущая цена"
    # pws["D1"] = "Новая цена"
    # pws["E1"] = "Текущая скидка"
    # pws["F1"] = "Новая скидка"

    pws["A1"] = "Бренд"
    pws["B1"] = "Категория"
    pws["C1"] = "Артикул WB"
    pws["D1"] = "Артикул продавца"
    pws["E1"] = "Последний баркод"
    pws["F1"] = "Остатки WB"
    pws["G1"] = "Остатки продавца"
    pws["H1"] = "Оборачиваемость"
    pws["I1"] = "Текущая цена"
    pws["J1"] = "Новая цена"
    pws["K1"] = "Текущая скидка"
    pws["L1"] = "Новая скидка"

    # dws["A1"] = "Артикул продавца"
    # dws["B1"] = "Артикул WB"
    # dws["C1"] = "Текущая скидка"
    # dws["D1"] = "Новая скидка"

    prow = 2  # строка листов с ценами и акциями
    for row in range(2, ws.max_row + 1):
        if not ws[f"G{row}"].value and not ws[f"D{row}"].value:
            continue
        if not ws[f"I{row}"].value:
            continue
        if ws[f"J{row}"].value:
            continue
        if ws[f"U{row}"].value != -1 and ws[f"V{row}"].value != -1:
            continue
        if ws[f"U{row}"].value == -1 and ws[f"V{row}"].value == -1:
            if ws[f"D{row}"].value and not ws[f"G{row}"].value:
                price = c2i(ws[f"B{row}"])
            if ws[f"G{row}"].value and not ws[f"D{row}"].value:
                price = c2i(ws[f"F{row}"])
            else:
                price = min(c2i(ws[f"B{row}"]), c2i(ws[f"F{row}"]))
        elif ws[f"U{row}"].value == -1:
            price = c2i(ws[f"B{row}"])
        elif ws[f"V{row}"].value == -1:
            price = c2i(ws[f"F{row}"])
        else:
            continue

        pws[f"D{prow}"] = ws[f"A{row}"].value
        pws[f"C{prow}"] = ws[f"R{row}"].value
        pws[f"J{prow}"] = ceil(price / (100 - c2i(ws[f"W{row}"])) * 100)
        pws[f"L{prow}"] = c2i(ws[f"W{row}"])

        if price < c2i(ws[f"Z{row}"]):
            art = ws[f"A{row}"].value
            wb.close()
            pwb.close()
            raise Exception(f"Неправильно заполнен эксель файл: цена на артикуле {art} слишком низкая!")

        prow += 1
    wb.close()
    current_datetime = datetime.now().strftime("%m_%d_%H.%M")
    pwb.save(os.path.join(save_path, f"Автоматы {current_datetime}.xlsx"))
    pwb.close()


def get_price_discount_file(file_path, save_path):
    wb = load_workbook(file_path)
    ws = wb.active
    pwb = Workbook()
    pws = pwb.active
    # pws["C1"] = "Текущая розн. цена (до скидки)"
    # pws["D1"] = "Новая розн. цена (до скидки)"

    # dws["A1"] = "Артикул продавца"
    # dws["B1"] = "Артикул WB"
    # dws["C1"] = "Текущая скидка на сайте, %"
    # dws["D1"] = "Согласованная скидка, %"

    pws["A1"] = "Бренд"
    pws["B1"] = "Категория"
    pws["C1"] = "Артикул WB"
    pws["D1"] = "Артикул продавца"
    pws["E1"] = "Последний баркод"
    pws["F1"] = "Остатки WB"
    pws["G1"] = "Остатки продавца"
    pws["H1"] = "Оборачиваемость"
    pws["I1"] = "Текущая цена"
    pws["J1"] = "Новая цена"
    pws["K1"] = "Текущая скидка"
    pws["L1"] = "Новая скидка"

    prow = 2  # строка листов с ценами и акциями
    for row in range(2, ws.max_row + 1):
        if not ws[f"I{row}"].value:
            continue
        if not ws[f"J{row}"].value:
            continue

        pws[f"D{prow}"] = ws[f"A{row}"].value
        pws[f"C{prow}"] = ws[f"R{row}"].value
        pws[f"J{prow}"] = ceil(c2i(ws[f"J{row}"]) / (100 - c2i(ws[f"W{row}"])) * 100)
        pws[f"L{prow}"] = c2i(ws[f"W{row}"])
        
        if c2i(ws[f"J{row}"]) < c2i(ws[f"Z{row}"]):
            art = ws[f"A{row}"].value
            wb.close()
            pwb.close()
            raise Exception(f"Неправильно заполнен эксель файл: цена на артикуле {art} слишком низкая!")

        prow += 1

    wb.close()
    current_datetime = datetime.now().strftime("%m_%d_%H.%M")
    pwb.save(os.path.join(save_path, f"Цены и Скидки {current_datetime}.xlsx"))
    pwb.close()


def get_all_nm(key):
    NM = []
    total = 100
    cursor = {"limit": 100}
    loop_count = 1
    while total == 100:
        NM_loop = requests.post(
            "https://content-api.wildberries.ru/content/v2/get/cards/list",
            headers={"Authorization": key, "content-type": "application/json"},
            json={
                "settings": {
                    "cursor": cursor,
                    "filter": {"withPhoto": -1},
                    "sort": {"ascending": False},
                }
            },
        ).json()
        total = NM_loop["cursor"]["total"]
        if loop_count == 5:
            print(total, NM_loop)
        if total == 0:
            break

        NM += NM_loop["cards"]


        cursor = {
            "limit": 100,
            "updatedAt": NM_loop["cursor"]["updatedAt"],
            "nmID": NM_loop["cursor"]["nmID"]
            }
        
        loop_count += 1
        
    d = dict()
    for card in NM:
        d[card["vendorCode"]] = card
    return d


def get_promos(brand):
    if app_config["custom"]:
        brand = app_config["brand_id"]
    elif brand == "ARMBEST":
        brand = 814873
    elif brand == "BEST SHOES":
        brand = 190135
    elif brand == "BEST26":
        brand = 1359939
    elif brand == "ARM2":
        brand = 4526485
    headers = {
        "accept": "*/*",
        "accept-language": "ru,en;q=0.9",
        "cache-control": "no-cache",
        "pragma": "no-cache",
        "sec-ch-ua": '"Not.A/Brand";v="8", "Chromium";v="114", "YaBrowser";v="23"',
        "sec-ch-ua-mobile": "?0",
        "sec-ch-ua-platform": '"Windows"',
        "sec-fetch-dest": "empty",
        "sec-fetch-mode": "cors",
        "sec-fetch-site": "cross-site",
        "Referer": f"https://www.wildberries.ru/seller/{brand}",
        "Referrer-Policy": "no-referrer-when-downgrade",
    }
    products = []
    for page_num in range(1, 6):
        products += requests.get(
            f"https://catalog.wb.ru/sellers/v4/catalog?appType=1&curr=rub&dest=-1257786&page={page_num}&sort=popular&spp=99&supplier={brand}",
            headers=headers,
        ).json()["products"]

    return products


def get_spp(nm, promos, price):
    try:
        for card in promos:
            if card["id"] == nm:
                spp = round(
                    (
                        1
                        - (card["sizes"][0]["price"]["product"] / 100)
                        / ((price["sizes"][0]["price"] / 100 * (100 - price["discount"])) // 1)
                    )
                    * 100
                )
                return spp
    except Exception:
        return 0
    return 0


def check_if_in_promo(nm, promos):
    for card in promos:
        if card["id"] == nm:
            if (
                "promoTextCard" in card
                or "promoTextCat" in card
                or "panelPromoId" in card
            ):
                return True
            else:
                return False


def get_price_changer_file(save_folder, brand):
    error_msg = ""
    wb = load_workbook(os.path.join(asset_path, "price_changer_template.xlsx"))
    ws = wb.active
    if app_config["custom"]:
        key = app_config["key"]
        # priceKey = app_config["price_key"]
    elif brand == "ARMBEST":
        key = keyArmbest
    elif brand == "BEST SHOES":
        key = keyBestShoes
    elif brand == "BEST26":
        key = keyBest26
    elif brand == "ARM2":
        key = keyArm2

    ws["J1"].value = brand
    ws["J1"].fill = PatternFill(
        start_color="92D050",
        end_color="92D050",
        fill_type="solid",
    )
    ws["J1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.sheet_properties.outlinePr.summaryBelow = False

    PRICES, LEFTOVERS = connect_to_wb(key)
    PROMOS = get_promos(brand)
    NM = get_all_nm(key)

    ri = 2

    last_first_three = ""

    for article in sorted(NM):
        card = NM[article]
        nm = card["nmID"]
        for price in PRICES:
            if price["nmID"] == nm:
                this_price = price["sizes"][0]["price"]
                for size_price in price["sizes"]:
                    if size_price["price"] != this_price:
                        error_msg += (
                            "ОТЛИЧАЕТСЯ ЦЕНА НА РАЗМЕРАХ " + article + "\n"
                        )
                for erow in range(2, ews.max_row + 1):
                    if ews[f"A{erow}"].value == article:
                        this_percent = c2i(ews[f"H{erow}"]) + c2i(ews["Q3"])
                        this_spp = get_spp(nm, PROMOS, price)

                        ws[f"A{ri}"].value = article
                        ws[f"A{ri}"].hyperlink = (
                            f"https://www.wildberries.ru/catalog/{nm}/detail.aspx?targetUrl=GP"
                        )
                        ws.merge_cells(f"B{ri}:C{ri}")
                        ws[f"B{ri}"].value = (
                            this_price / 100 * (100 - price["discount"])
                        ) // 1
                        if(brand == "ARM2"):
                            ws[f"E{ri}"].value = (
                                f'=IF(D{ri}="", (B{ri}*{(100-this_percent)/100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])}), (D{ri}*{(100-this_percent)/100}-{c2i(ews[f"G{erow}"])}-{c2i(ews[f"C{erow}"])}))'
                            )
                        else:
                            ws[f"E{ri}"].value = (
                                f'=IF(D{ri}="", (B{ri}*{(100-this_percent)/100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])}), (D{ri}*{(100-this_percent)/100}-{c2i(ews[f"F{erow}"])}-{c2i(ews[f"C{erow}"])}))'
                            )
                        ws[f"E{ri}"].number_format = "# ##0 ₽;[Red]-# ##0 ₽"
                        ws[f"F{ri}"].value = this_spp / 100
                        ws[f"F{ri}"].number_format = "0%"
                        ws[f"G{ri}"].value = "=I{0} - N{0}".format(ri)
                        ws[f"G{ri}"].number_format = "# ##[Red]0 ₽;[Color10]-# ##0 ₽"
                        ws[f"H{ri}"].value = article
                        if c2i(ews[f"E{erow}"]):  # модели, от которых мы избавляемся
                            ws[f"A{ri}"].fill = PatternFill(
                                start_color="92D050",
                                end_color="92D050",
                                fill_type="solid",
                            )
                        if check_if_in_promo(nm, PROMOS):
                            ws[f"B{ri}"].fill = PatternFill(
                                start_color="ff8c01",
                                end_color="ff8c01",
                                fill_type="solid",
                            )
                            ws[f"C{ri}"].fill = PatternFill(
                                start_color="ff8c01",
                                end_color="ff8c01",
                                fill_type="solid",
                            )

                        ws[f"I{ri}"].value = (
                            "=ROUNDDOWN(IF(ISBLANK(D{0}), B{0}*(1-F{0}), D{0}*(1-F{0})), 0)".format(
                                ri
                            )
                        )

                        # Скрытые поля
                        ws[f"L{ri}"].value = nm
                        ws[f"M{ri}"].value = ews[f"D{erow}"].value
                        ws[f"N{ri}"].value = get_price_diff(nm)
                        ws[f"O{ri}"].value = price["discount"]
                        ws[f"P{ri}"].value = ews[f"I{erow}"].value

                        this_first_three = (article + "---")[:3]

                        if this_first_three == last_first_three or not last_first_three:
                            for col in range(1, 10):
                                ws[f"{get_column_letter(col)}{ri}"].border = Border(
                                    left=thin_border,
                                    bottom=thin_border,
                                    right=thin_border,
                                    top=thin_border,
                                )
                        else:
                            for col in range(1, 10):
                                ws[f"{get_column_letter(col)}{ri}"].border = Border(
                                    left=thin_border,
                                    bottom=thin_border,
                                    right=thin_border,
                                    top=bold_red_border,
                                )
                        last_first_three = this_first_three

                        ri += 1

                        leftovers = get_leftovers(nm, LEFTOVERS)

                        start_of_leftovers = ri
                        for size in sorted(leftovers):
                            ws[f"A{ri}"] = f"{article} ({size})"
                            ws[f"A{ri}"].number_format = "@"
                            ws[f"B{ri}"] = leftovers[size][1]
                            ws[f"C{ri}"] = leftovers[size][0]
                            for col in range(1, 4):
                                ws[f"{get_column_letter(col)}{ri}"].border = Border(
                                    left=thin_border,
                                    bottom=thin_border,
                                    right=thin_border,
                                    top=thin_border,
                                )
                                ws[f"{get_column_letter(col)}{ri}"].fill = PatternFill(
                                    start_color="F6FE50",
                                    end_color="F6FE50",
                                    fill_type="solid",
                                )
                            ws[f"C{ri}"].border = Border(
                                left=thin_border,
                                bottom=thin_border,
                                top=thin_border,
                                right=bold_border,
                            )
                            ri += 1
                        ws.row_dimensions.group(start_of_leftovers, ri - 1, hidden=True)
                        break
                else:
                    print("Нет артикула в бд:", article)
                    error_msg += "Нет артикула в бд: " + article + "\n"
                break
    current_datetime = datetime.now().strftime("%m_%d_%H.%M")
    wb.save(os.path.join(save_folder, f"Редактирование цен {current_datetime}.xlsx"))
    wb.close()
    return error_msg


def get_price_changer_ready_files(save_folder, file_path):
    wb = load_workbook(file_path)
    ws = wb.active
    pwb = Workbook()
    pws = pwb.active

    pws["A1"] = "Бренд"
    pws["B1"] = "Категория"
    pws["C1"] = "Артикул WB"
    pws["D1"] = "Артикул продавца"
    pws["E1"] = "Последний баркод"
    pws["F1"] = "Остатки WB"
    pws["G1"] = "Остатки продавца"
    pws["H1"] = "Оборачиваемость"
    pws["I1"] = "Текущая цена"
    pws["J1"] = "Новая цена"
    pws["K1"] = "Текущая скидка"
    pws["L1"] = "Новая скидка"

    prow = 2
    for row in range(2, ws.max_row + 1):
        if not ws[f"H{row}"].value:
            continue
        if not ws[f"D{row}"].value:
            continue
        
        if c2i(ws[f"D{row}"]) < c2i(ws[f"P{row}"]): # Если указанная цена ниже минимума
            art = ws[f"A{row}"].value
            wb.close()
            pwb.close()
            raise Exception(f"Ошибка: указана слишком низкая цена на артикуле: {art}. Повысьте цену!")

        pws[f"C{prow}"] = ws[f"L{row}"].value
        pws[f"D{prow}"] = ws[f"A{row}"].value
        pws[f"J{prow}"] = ceil(c2i(ws[f"D{row}"]) / (100 - c2i(ws[f"M{row}"])) * 100)
        pws[f"L{prow}"] = c2i(ws[f"M{row}"])

        prow += 1
    wb.close()
    current_datetime = datetime.now().strftime("%m_%d_%H.%M")
    pwb.save(os.path.join(save_folder, f"Цены и Скидки {current_datetime}.xlsx"))
    pwb.close()

if __name__ == "__main__":
    # get_price_changer_file("D:/Desktop", "BEST SHOES")
    logo = os.path.join(asset_path, "logo.ico")
    sg.theme("LightBlue")
    if app_config["custom"]:
        layout = [
            [
                sg.Text(
                    "                                                                            -"
                ),
                sg.Input("0", size=(2, None), pad=(0, 0)),
                sg.Text("%"),
                sg.Text(
                    "                                                                                              -"
                ),
                sg.Input("", size=(2, None), pad=(0, 0)),
                sg.Text("%   (Оставить пустым при ненадобности)"),
            ],
        ]
    else:
        layout = [
            [
                sg.Text(
                    "                                                                            -"
                ),
                sg.Input("0", size=(2, None), pad=(0, 0)),
                sg.Text("%"),
                sg.Checkbox("Best26", key="best26"),
                sg.Text(
                    "                                                                             -"
                ),
                sg.Input("", size=(2, None), pad=(0, 0)),
                sg.Text("%   (Оставить пустым при ненадобности)"),
            ]
        ]
    layout += [
        [
            sg.Text("Не попадают под акцию:             "),
            sg.FileBrowse(
                "Выбрать файл",
                target=(sg.ThisRow, 2),
                file_types=(("Лист Microsoft Excel", "*.xlsx"),),
            ),
            sg.Input(),
            sg.FileBrowse(
                "Выбрать файл",
                target=(sg.ThisRow, 4),
                file_types=(("Лист Microsoft Excel", "*.xlsx"),),
            ),
            sg.Input(),
        ],
        [
            sg.Text("Куда выгружать эксель файл:     "),
            sg.FolderBrowse("Выбрать папку", target=(sg.ThisRow, 2)),
            sg.Input(size=(45, None)),
        ],
        [
            sg.Button("ОК"),
            sg.Button(
                "Регулировка цен", pad=((740, 0), (0, 0)), button_color="white on black"
            ),
            sg.Button(
                "Получить файлы загрузки",
                pad=((20, 0), (0, 0)),
                button_color="black on #FADA5E",
            ),
        ],
    ]

    window = sg.Window(
        "Акции",
        layout,
        icon=logo,
        grab_anywhere=False,
    )
    while True:
        event, values = window.read()
        if event == sg.WIN_CLOSED:  # if user closes window
            break
        if event == "ОК":
            if not values[0]:
                sg.popup("Не выбран процент", icon=logo)
            elif not values[2]:
                sg.popup(
                    "Не загружен ни один excel файл",
                    icon=logo,
                )
            elif not values[4]:
                sg.popup(
                    "Не выбрана папка сохранения excel файла",
                    icon=logo,
                )
            elif values[1] and not values[3]:
                sg.popup(
                    "Не загружены эксель файлы, хотя указан второй процент",
                    icon=logo,
                )
            else:
                try:
                    if app_config["custom"]:
                        error = create_general_excel_file(
                            [values[2]],
                            [values[3]],
                            [values[0], values[1]],
                            values[4],
                            False,
                        )
                    else:
                        error = create_general_excel_file(
                            [values[2]],
                            [values[3]],
                            [values[0], values[1]],
                            values[4],
                            values["best26"],
                        )

                except Exception as e:
                    sg.popup("Ошибка!: {}".format(e), icon=logo)
                else:
                    sg.popup("Успешно!\n" + error, icon=logo)

        if event == "Регулировка цен":
            window.close()
            layout = [
                [
                    sg.Text("Куда выгружать файлы: "),
                    sg.FolderBrowse("Выбрать папку", target=(sg.ThisRow, 2)),
                    sg.Input(size=(45, None)),
                ],
                [
                    sg.Text("Выбрать заполненный файл: "),
                    sg.FileBrowse("Выбрать", target=(sg.ThisRow, 2)),
                    sg.Input(size=(45, None)),
                ]
            ]
            if app_config["custom"]:
                layout.append(
                    [
                        sg.Button(app_config["name"]),
                        sg.Button("Получить файлы загрузки"),
                    ]
                )
            else:
                layout.append(
                    [
                        sg.Button("BEST SHOES"),
                        sg.Button("ARMBEST"),
                        sg.Button("BEST26"),
                        sg.Button("ARM2"),
                        sg.Button("Получить файлы загрузки"),
                    ]
                )
        
            window = sg.Window(
                "Регулировка цен",
                layout,
                icon=logo,
                grab_anywhere=False,
                element_justification="c",
            )
            while True:
                event, values = window.read()
                if event == sg.WIN_CLOSED:
                    break
                if event:
                    if not values[0]:
                        sg.popup("Не выбрана папка сохранения файлов")
                    else:
                        if event in ["ARMBEST", "BEST SHOES", "BEST26", "ARM2", app_config["name"]]:
                            try:
                                error = get_price_changer_file(values[0], event)
                            except Exception as e:
                                sg.popup("Ошибка!!: {}".format(e), icon=logo)
                            else:
                                sg.popup("Успешно!\n" + error, icon=logo)
                        if event == "Получить файлы загрузки":
                            if not values[1]:
                                sg.popup("Не выбран отредактированный файл")
                            else:
                                try:
                                    get_price_changer_ready_files(values[0], values[1])
                                except Exception as e:
                                    sg.popup("Ошибка!!: {}".format(e), icon=logo)
                                else:
                                    sg.popup("Успешно!\n", icon=logo)
                                    
        if event == "Получить файлы загрузки":
            window.close()
            layout = [
                [
                    sg.Text("Выберите отредактированный файл с акциями:"),
                    sg.FileBrowse(
                        "Выбрать файл",
                        target=(sg.ThisRow, 2),
                        file_types=(
                            ("Лист Microsoft Excel с поддержкой макросов", "*.xlsm"),
                        ),
                    ),
                    sg.Input(),
                ],
                [
                    sg.Text("                               Папка сохранения файлов:"),
                    sg.FolderBrowse("Выбрать папку", target=(sg.ThisRow, 2)),
                    sg.Input(),
                ],
                [
                    sg.Button("АКЦИИ"),
                    sg.Button("ЦЕНЫ И СКИДКИ"),
                    sg.Button("АВТОМАТЫ"),
                ],
            ]
            window = sg.Window(
                "Акции",
                layout,
                icon=logo,
                grab_anywhere=False,
                element_justification="c",
            )
            while True:
                event, values = window.read()
                if event == sg.WIN_CLOSED:  # if user closes window
                    break
                if event:
                    if not values[0]:
                        sg.popup("Не выбран файл!", icon=logo)
                    elif not values[1]:
                        sg.popup("Не выбрана папка!", icon=logo)
                    else:
                        if event == "АКЦИИ":
                            try:
                                get_sales_file(values[0], values[1])
                            except Exception as e:
                                sg.popup("Ошибка!!!: {}".format(e), icon=logo)
                            else:
                                sg.popup("Успешно!", icon=logo)

                        if event == "АВТОМАТЫ":
                            try:
                                get_auto_file(values[0], values[1])
                            except Exception as e:
                                sg.popup("Ошибка!!!: {}".format(e), icon=logo)
                            else:
                                sg.popup("Успешно!", icon=logo)

                        if event == "ЦЕНЫ И СКИДКИ":
                            try:
                                get_price_discount_file(values[0], values[1])
                            except Exception as e:
                                sg.popup("Ошибка!!!!: {}".format(e), icon=logo)
                            else:
                                sg.popup("Успешно!", icon=logo)
