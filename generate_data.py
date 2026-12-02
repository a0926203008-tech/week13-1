import random
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

random.seed(42)

def style_header(ws, fill_hex="1F4E78"):
    fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
    font = Font(name="Microsoft JhengHei", size=11, bold=True, color="FFFFFF")
    for cell in ws[1]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            val = str(cell.value or "")
            # Approximate width for CJK characters
            width = sum(2 if ord(c) > 127 else 1 for c in val)
            if width > max_len:
                max_len = width
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

def create_demo_xlsx(path="demo.xlsx"):
    wb = openpyxl.Workbook()

    # 1. 船舶基本資料
    ws_vessels = wb.active
    ws_vessels.title = "船舶基本資料"
    ws_vessels.append(["船舶編號", "船名", "船型", "載運量_TEU", "船齡_年", "所屬航商"])
    vessels = [
        ("V001", "長風輪", "巴拿馬極限型", 4800, 6, "長風海運"),
        ("V002", "海安輪", "支線型貨櫃船", 1800, 11, "長風海運"),
        ("V003", "台港一號", "超大型貨櫃船", 14000, 3, "遠東航運"),
        ("V004", "太平洋之星", "巴拿馬極限型", 5200, 8, "遠東航運"),
        ("V005", "寶島快航", "支線型貨櫃船", 2200, 5, "寶島貨櫃"),
        ("V006", "高雄明珠", "新巴拿馬型", 8500, 4, "長風海運"),
        ("V007", "基隆先鋒", "支線型貨櫃船", 1600, 14, "寶島貨櫃"),
        ("V008", "亞洲榮耀", "新巴拿馬型", 9200, 7, "遠東航運"),
    ]
    for v in vessels:
        ws_vessels.append(list(v))
    style_header(ws_vessels)

    # 2. 港口與航線
    ws_routes = wb.create_sheet("港口與航線")
    ws_routes.append(["航線編號", "起運港", "目的港", "航線區域", "標準航程_天", "基本運價_USD_TEU"])
    routes = [
        ("R001", "高雄港", "新加坡港", "東南亞線", 5, 680),
        ("R002", "高雄港", "香港", "兩岸及港澳線", 2, 380),
        ("R003", "台中港", "上海港", "兩岸及港澳線", 2, 420),
        ("R004", "基隆港", "釜山港", "東北亞線", 3, 520),
        ("R005", "基隆港", "東京港", "東北亞線", 4, 590),
        ("R006", "高雄港", "洛杉磯港", "美西線", 14, 2850),
        ("R007", "台中港", "胡志明市港", "東南亞線", 4, 610),
        ("R008", "高雄港", "鹿特丹港", "歐洲線", 26, 3400),
    ]
    for r in routes:
        ws_routes.append(list(r))
    style_header(ws_routes)

    # 3. 航次作業紀錄
    ws_voyages = wb.create_sheet("航次作業紀錄")
    ws_voyages.append([
        "航次編號", "船舶編號", "航線編號", "開航日期",
        "裝載櫃量_TEU", "實際航程_天", "延誤天數", "延誤原因",
        "燃油消耗_公噸", "營收_USD", "作業狀態"
    ])
    start_date = datetime(2026, 1, 5)
    delay_reasons = ["天候海象", "港口擁擠", "機件檢修", "海關查驗"]
    voyage_ids = []
    for i in range(1, 81):
        v = random.choice(vessels)
        r = random.choice(routes)
        voy_id = f"VOY-2026-{i:03d}"
        voyage_ids.append((voy_id, r[1], r[2]))
        dep_date = (start_date + timedelta(days=random.randint(0, 170))).strftime("%Y-%m-%d")
        load_factor = random.uniform(0.62, 0.96)
        teu = int(v[3] * load_factor)
        is_delayed = random.random() < 0.32
        delay_days = random.randint(1, 5) if is_delayed else 0
        reason = random.choice(delay_reasons) if is_delayed else "無延誤"
        actual_days = r[4] + delay_days
        fuel = round(actual_days * (v[3] * 0.012 + random.uniform(10, 25)), 1)
        revenue = round(teu * r[5] * random.uniform(0.95, 1.12), 0)
        status = "準點完成" if delay_days == 0 else ("異常警示" if delay_days >= 3 else "延誤完成")
        ws_voyages.append([
            voy_id, v[0], r[0], dep_date, teu, actual_days,
            delay_days, reason, fuel, int(revenue), status
        ])
    style_header(ws_voyages)

    # 4. 貨櫃延滯費紀錄
    ws_dem = wb.create_sheet("貨櫃延滯費紀錄")
    ws_dem.append([
        "紀錄編號", "航次編號", "港口名稱", "貨櫃類型",
        "免費天數", "實際滯留天數", "延滯費_USD"
    ])
    container_types = [("20呎標準櫃", 65), ("40呎標準櫃", 110), ("40呎冷凍櫃", 180)]
    for j in range(1, 41):
        voy_id, orig, dest = random.choice(voyage_ids)
        port = random.choice([orig, dest])
        ctype, rate = random.choice(container_types)
        free_days = 5 if "標準" in ctype else 3
        stay_days = free_days + random.randint(1, 8)
        fee = (stay_days - free_days) * rate
        ws_dem.append([f"DEM-{j:03d}", voy_id, port, ctype, free_days, stay_days, fee])
    style_header(ws_dem)

    wb.save(path)
    print(f"Saved {path}")

def create_ex_xlsx(path="ex.xlsx"):
    wb = openpyxl.Workbook()

    # 1. 貨主與客戶
    ws_cust = wb.active
    ws_cust.title = "貨主與客戶"
    ws_cust.append(["客戶編號", "客戶名稱", "產業別", "合約等級"])
    customers = [
        ("C001", "台灣精密電子", "半導體與電子", "VIP"),
        ("C002", "鮮活農產運銷", "生鮮冷鏈", "標準"),
        ("C003", "中鋼貿易物流", "鋼鐵原物料", "VIP"),
        ("C004", "太平洋醫藥", "醫藥冷鏈", "白金"),
        ("C005", "寶島紡織集團", "紡織成衣", "標準"),
        ("C006", "南亞化工原料", "石化原料", "VIP"),
    ]
    for c in customers:
        ws_cust.append(list(c))
    style_header(ws_cust, "2E75B6")

    # 2. 港口碼頭資料
    ws_term = wb.create_sheet("港口碼頭資料")
    ws_term.append(["碼頭編號", "港口名稱", "作業類型", "每小時裝卸效率_TEU"])
    terminals = [
        ("T01", "高雄港第六貨櫃中心", "自動化貨櫃碼頭", 42),
        ("T02", "台中港散雜貨碼頭", "散裝與冷凍專用", 24),
        ("T03", "基隆港東岸碼頭", "傳統貨櫃碼頭", 28),
        ("T04", "台北港北碼頭", "自動化貨櫃碼頭", 38),
    ]
    for t in terminals:
        ws_term.append(list(t))
    style_header(ws_term, "2E75B6")

    # 3. 冷鏈與散裝託運單
    ws_orders = wb.create_sheet("冷鏈與散裝託運單")
    ws_orders.append([
        "託運單號", "客戶編號", "碼頭編號", "託運日期",
        "貨物類別", "貨櫃數量_TEU", "艙溫異常次數", "通關耗時_小時",
        "運費收入_NTD", "準時交付"
    ])
    start_date = datetime(2026, 1, 1)
    cargo_types = ["精密儀器", "生鮮蔬果", "冷凍水產", "工業原料", "醫藥疫苗"]
    for i in range(1, 61):
        c = random.choice(customers)
        t = random.choice(terminals)
        order_date = (start_date + timedelta(days=random.randint(0, 150))).strftime("%Y-%m-%d")
        cargo = random.choice(cargo_types)
        qty = random.randint(5, 120)
        temp_alert = random.randint(0, 3) if cargo in ["生鮮蔬果", "冷凍水產", "醫藥疫苗"] else 0
        customs_hrs = round(random.uniform(2.5, 18.0), 1)
        rev_ntd = qty * random.randint(12000, 28000)
        on_time = "是" if (customs_hrs < 12.0 and temp_alert == 0) else "否"
        ws_orders.append([
            f"ORD-2026-{i:03d}", c[0], t[0], order_date,
            cargo, qty, temp_alert, customs_hrs, rev_ntd, on_time
        ])
    style_header(ws_orders, "2E75B6")

    wb.save(path)
    print(f"Saved {path}")

if __name__ == "__main__":
    create_demo_xlsx()
    create_ex_xlsx()
