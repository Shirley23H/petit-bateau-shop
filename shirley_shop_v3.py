import ast
import json
import re
import shutil
import urllib.parse
import urllib.request
from pathlib import Path

import openpyxl

# ===== SETTINGS =====
EUR_TO_TWD = 35
FEE_MULTIPLIER = 1.20  # +20% proxy fee

BASE_DIR = Path(__file__).parent
IMAGES_DIR = BASE_DIR / "images"
XLSX_FILE = BASE_DIR / "products_with_dropdown-v3_5.xlsx"
SHEET_NAME = "Products"
DATA_FILE = BASE_DIR / "products.json"
HTML_FILE = BASE_DIR / "index.html"

IMAGES_DIR.mkdir(exist_ok=True)


def extract_sku(url: str) -> str:
    match = re.search(r"/([A-Z0-9]{5,10})\.html", url or "", re.IGNORECASE)
    return match.group(1).upper() if match else ""


def infer_category(raw_cat: str, url: str) -> str:
    val = (raw_cat or "").strip().lower()
    if val in ("girls", "girl", "fille", "女童", "女孩"):
        return "girls"
    if val in ("boys", "boy", "garcon", "garçon", "男童", "男孩"):
        return "boys"
    if val in ("baby", "bebe", "bébé", "嬰兒"):
        return "baby"
    if val in ("unisex", "中性"):
        return "unisex"
    url_l = (url or "").lower()
    if "/garcon/" in url_l or "/garcon-" in url_l or "boy" in url_l:
        return "boys"
    if "/fille/" in url_l or "/fille-" in url_l or "girl" in url_l:
        return "girls"
    if "/bebe-" in url_l or "/bebe/" in url_l:
        return "baby"
    return "unisex"


def extract_french_title_from_url(url: str) -> str:
    if not url:
        return ""
    path = urllib.parse.urlparse(url).path
    parts = [p for p in path.split("/") if p]
    if len(parts) >= 2:
        slug = re.sub(r"-variante-\d+$", "", parts[-2], flags=re.IGNORECASE)
        return urllib.parse.unquote(slug).replace("-", " ").strip()
    return ""


def translate_fr_to_zh_tw(text: str) -> str:
    if not text:
        return ""
    query = urllib.parse.urlencode({"q": text, "langpair": "fr|zh-TW"})
    api_url = f"https://api.mymemory.translated.net/get?{query}"
    try:
        req = urllib.request.Request(api_url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=8) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            translated = data.get("responseData", {}).get("translatedText", "").strip()
            if translated and "MYMEMORY WARNING" not in translated.upper():
                return translated
    except Exception:
        pass
    return text


def clean_text(val) -> str:
    if val is None:
        return ""
    return re.sub(r"[\r\n]+", " ", str(val)).strip()


def parse_sizes(raw_sizes) -> list[str]:
    if not raw_sizes:
        return []
    text = clean_text(raw_sizes)
    if text in ("3Y-12Y (全尺寸)", "3Y-12Y", "3A-12A (全尺寸)", "3A-12A"):
        return ["3Y (95 cm)", "4Y (104 cm)", "5Y (110 cm)", "6Y (116 cm)", "8Y (128 cm)", "10Y (140 cm)", "12Y (152 cm)"]
    if text in ("3M-36M (全尺寸)", "3M-36M"):
        return ["3M (60 cm)", "6M (67 cm)", "12M (74 cm)", "18M (81 cm)", "24M (86 cm)", "36M (95 cm)"]
    text = re.sub(r"\b(\d+)A\b", r"\1Y", text)
    return [p.strip() for p in re.split(r"[|,;]+", text) if p.strip()]


def resolve_image_path(sku: str, raw_image, row_num: int) -> str:
    if raw_image:
        cleaned = clean_text(raw_image).strip('"').strip("'").replace("\\", "/")
        src = Path(cleaned)
        if src.is_absolute() and src.exists():
            dest_name = f"{sku}_r{row_num}{src.suffix.lower()}"
            dest_path = IMAGES_DIR / dest_name
            if src.resolve() != dest_path.resolve():
                shutil.copy2(src, dest_path)
            return f"images/{dest_name}"
        if cleaned.startswith("images/images/"):
            cleaned = "images/" + cleaned[len("images/images/"):]
        candidate = BASE_DIR / cleaned
        if candidate.exists():
            return candidate.relative_to(BASE_DIR).as_posix()
        for ext in (".jpg", ".jpeg", ".png", ".webp"):
            fallback = IMAGES_DIR / f"{sku}{ext}"
            if fallback.exists():
                return f"images/{sku}{ext}"
        return cleaned
    for ext in (".jpg", ".jpeg", ".png", ".webp"):
        if (IMAGES_DIR / f"{sku}{ext}").exists():
            return f"images/{sku}{ext}"
    return f"images/{sku}.jpg"


def load_products_from_xlsx(xlsx_path: Path = XLSX_FILE) -> list[dict]:
    if not xlsx_path.exists():
        raise FileNotFoundError(f"找不到 Excel 檔案：{xlsx_path}")
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[SHEET_NAME] if SHEET_NAME in wb.sheetnames else wb.active
    headers = [clean_text(cell.value) for cell in ws[1]]

    def col_idx(prefixes: tuple[str, ...], fallback: int | None) -> int | None:
        for idx, h in enumerate(headers):
            hl = h.lower()
            if any(hl.startswith(p) for p in prefixes):
                return idx
        return fallback

    i_sku = col_idx(("sku",), 0)
    i_cat = col_idx(("category", "gender", "section"), None)
    i_url = col_idx(("url",), 2 if i_cat is not None else 1)
    i_name = col_idx(("name",), 3 if i_cat is not None else 2)
    i_eur = col_idx(("price_eur",), 4 if i_cat is not None else 3)
    i_twd = col_idx(("price_twd",), 5 if i_cat is not None else 4)
    i_sizes = col_idx(("sizes",), 6 if i_cat is not None else 5)
    i_img = col_idx(("image",), 7 if i_cat is not None else 6)

    products: list[dict] = []
    for row_num, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not any(row):
            continue
        url = clean_text(row[i_url]) if i_url is not None and i_url < len(row) else ""
        sku_raw = clean_text(row[i_sku]).upper() if i_sku is not None and i_sku < len(row) else ""
        sku = sku_raw or extract_sku(url)
        if not sku:
            continue
        cat_raw = clean_text(row[i_cat]) if i_cat is not None and i_cat < len(row) else ""
        category = infer_category(cat_raw, url)
        name_fr = extract_french_title_from_url(url)
        name_raw = clean_text(row[i_name]) if i_name is not None and i_name < len(row) else ""
        name = urllib.parse.unquote(name_raw) if name_raw else (translate_fr_to_zh_tw(name_fr) or sku if name_fr else sku)
        eur_val = row[i_eur] if i_eur is not None and i_eur < len(row) else None
        twd_val = row[i_twd] if i_twd is not None and i_twd < len(row) else None
        if eur_val not in (None, ""):
            try:
                price_twd = round(float(str(eur_val).replace(",", ".")) * EUR_TO_TWD * FEE_MULTIPLIER)
            except ValueError:
                price_twd = 0
        elif isinstance(twd_val, (int, float)):
            price_twd = round(float(twd_val))
        else:
            price_twd = 0
        sizes_raw = row[i_sizes] if i_sizes is not None and i_sizes < len(row) else ""
        sizes = parse_sizes(sizes_raw) or ["單一尺寸"]
        img_raw = row[i_img] if i_img is not None and i_img < len(row) else ""
        image = resolve_image_path(sku, img_raw, row_num)
        products.append({
            "id": f"{sku}-row{row_num}",
            "sku": sku,
            "category": category,
            "name": name,
            "nameFr": name_fr,
            "url": url,
            "priceTwd": price_twd,
            "sizes": sizes,
            "image": image,
        })
    return products


def save_products_json(products: list[dict]):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(products, f, ensure_ascii=False, indent=2)


HTML_TEMPLATE = r'''<!DOCTYPE html>
<html lang="zh-Hant">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Petit Bateau 法國代購精選</title>
  <style>
    :root { --bg: #FAF9F6; --navy: #1D3557; --red: #E63946; --card: #FFFFFF; --border: #E5E7EB; --muted: #6B7280; }
    * { box-sizing: border-box; }
    body { margin: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang TC", "Noto Sans TC", sans-serif; background: var(--bg); color: var(--navy); padding-bottom: 96px; }
    header { background: #fff; border-bottom: 1px solid var(--border); padding: 16px 20px; position: sticky; top: 0; z-index: 10; }
    .brand h1 { margin: 0; font-size: 18px; }
    .brand p { margin: 2px 0 0; font-size: 12px; color: var(--muted); }
    .tabs { max-width: 1100px; margin: 18px auto 0; padding: 0 16px; display: flex; gap: 8px; flex-wrap: wrap; }
    .tab-btn { border: 1px solid var(--border); background: #fff; color: var(--navy); padding: 8px 16px; border-radius: 999px; font-size: 14px; font-weight: 600; cursor: pointer; }
    .tab-btn.active { background: var(--navy); color: #fff; border-color: var(--navy); }
    .section-block { max-width: 1100px; margin: 20px auto 0; padding: 0 16px; }
    .section-title { margin: 0 0 14px; font-size: 17px; font-weight: 800; border-left: 4px solid var(--navy); padding-left: 10px; }
    .grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(290px, 1fr)); gap: 20px; }
    .card { background: var(--card); border: 1px solid var(--border); border-radius: 14px; overflow: hidden; display: flex; flex-direction: column; }
    .card img { width: 100%; aspect-ratio: 1 / 1; object-fit: cover; background: #F3F4F6; }
    .card-body { padding: 16px; display: flex; flex-direction: column; gap: 10px; flex: 1; }
    .sku { font-size: 12px; color: var(--muted); }
    .title { font-size: 16px; font-weight: 700; margin: 0; }
    .subtitle { font-size: 12px; color: var(--muted); margin-top: -6px; }
    .price { font-size: 20px; font-weight: 800; color: var(--red); }
    .sizes { display: flex; flex-wrap: wrap; gap: 6px; }
    .size-btn { border: 1px solid var(--border); background: #fff; color: var(--navy); padding: 6px 10px; border-radius: 8px; font-size: 12px; cursor: pointer; }
    .size-btn.active { background: var(--navy); color: #fff; border-color: var(--navy); }
    .add-btn { margin-top: auto; background: var(--navy); color: #fff; border: none; padding: 12px; border-radius: 10px; font-size: 14px; font-weight: 600; cursor: pointer; }
    .cart-bar { position: fixed; bottom: 16px; right: 16px; background: var(--navy); color: #fff; border: none; padding: 12px 18px; border-radius: 999px; box-shadow: 0 8px 20px rgba(0,0,0,0.2); cursor: pointer; font-size: 14px; font-weight: 600; z-index: 20; }
    .drawer-backdrop { position: fixed; inset: 0; background: rgba(0,0,0,0.45); display: none; justify-content: flex-end; z-index: 40; }
    .drawer-backdrop.open { display: flex; }
    .drawer { width: min(420px, 100%); height: 100%; background: #fff; display: flex; flex-direction: column; padding: 20px; box-shadow: -8px 0 24px rgba(0,0,0,0.15); }
    .drawer-header { display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid var(--border); padding-bottom: 12px; }
    .drawer-header h2 { margin: 0; font-size: 18px; }
    .close-btn { border: none; background: #F3F4F6; color: var(--navy); width: 34px; height: 34px; border-radius: 999px; font-size: 18px; cursor: pointer; }
    .cart-items { flex: 1; overflow-y: auto; padding: 12px 0; display: flex; flex-direction: column; gap: 10px; }
    .cart-empty { color: var(--muted); text-align: center; margin-top: 40px; font-size: 14px; }
    .cart-item { border: 1px solid var(--border); border-radius: 12px; padding: 12px; display: flex; justify-content: space-between; gap: 10px; align-items: center; }
    .cart-item-title { font-size: 14px; font-weight: 700; }
    .cart-item-meta { font-size: 12px; color: var(--muted); margin-top: 2px; }
    .cart-item-price { font-size: 14px; font-weight: 700; color: var(--red); margin-top: 4px; }
    .cart-actions { display: flex; align-items: center; gap: 6px; }
    .qty-btn { width: 26px; height: 26px; border: 1px solid var(--border); background: #fff; border-radius: 6px; cursor: pointer; font-weight: 700; }
    .remove-btn { border: none; background: #FEE2E2; color: #B91C1C; padding: 6px 10px; border-radius: 8px; font-size: 12px; font-weight: 600; cursor: pointer; }
    .drawer-footer { border-top: 1px solid var(--border); padding-top: 14px; display: flex; flex-direction: column; gap: 10px; }
    .total-row { display: flex; justify-content: space-between; font-size: 16px; font-weight: 800; }
    .footer-btns { display: flex; gap: 8px; }
    .clear-btn { border: 1px solid var(--border); background: #fff; color: var(--muted); padding: 12px; border-radius: 10px; font-size: 14px; cursor: pointer; }
    .copy-btn { flex: 1; border: none; background: var(--navy); color: #fff; padding: 12px; border-radius: 10px; font-size: 14px; font-weight: 700; cursor: pointer; }
  </style>
</head>
<body>
  <header>
    <div class="brand">
      <h1>Petit Bateau 法國代購精選</h1>
      <p>可依男童／女童／嬰兒分類瀏覽，點擊尺寸加入代購清單並可修改或移除</p>
    </div>
  </header>
  <nav class="tabs" id="tabs">
    <button class="tab-btn active" data-cat="all" onclick="setCategory('all')">全部商品</button>
    <button class="tab-btn" data-cat="girls" onclick="setCategory('girls')">女童 (Girls)</button>
    <button class="tab-btn" data-cat="boys" onclick="setCategory('boys')">男童 (Boys)</button>
    <button class="tab-btn" data-cat="baby" onclick="setCategory('baby')">嬰兒 (Baby)</button>
    <button class="tab-btn" data-cat="unisex" onclick="setCategory('unisex')">中性款</button>
  </nav>
  <main id="catalog"></main>
  <button class="cart-bar" id="openCartBtn" onclick="openDrawer()">代購清單 (0) · NT$ 0</button>
  <div class="drawer-backdrop" id="drawerBackdrop" onclick="handleBackdropClick(event)">
    <aside class="drawer" aria-label="代購清單">
      <div class="drawer-header"><h2>代購清單</h2><button class="close-btn" onclick="closeDrawer()" aria-label="關閉">×</button></div>
      <div class="cart-items" id="cartItems"></div>
      <div class="drawer-footer">
        <div class="total-row"><span>總計</span><span id="drawerTotal">NT$ 0</span></div>
        <div class="footer-btns">
          <button class="clear-btn" onclick="clearCart()">清空</button>
          <button class="copy-btn" onclick="copyOrderText()">一鍵複製訂購文字</button>
        </div>
      </div>
    </aside>
  </div>
  <script type="application/json" id="products-data">__PRODUCTS_JSON__</script>
  <script>
    let PRODUCTS = [];
    try {
      PRODUCTS = JSON.parse(document.getElementById("products-data")?.textContent || "[]");
    } catch (err) {
      console.error("Failed to parse products-data JSON:", err);
      PRODUCTS = [];
    }
    const CATEGORY_LABELS = { girls: "女童 (Girls)", boys: "男童 (Boys)", baby: "嬰兒 (Baby)", unisex: "中性款" };
    let activeCategory = "all";
    const selectedSize = {};
    const cart = [];
    function escapeAttr(val) {
      return String(val ?? "").replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/'/g, "&#39;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    }
    function setCategory(cat) {
      activeCategory = cat;
      document.querySelectorAll(".tab-btn").forEach(btn => btn.classList.toggle("active", btn.dataset.cat === cat));
      render();
    }
    function cardHtml(p) {
      const idx = PRODUCTS.findIndex(item => item.id === p.id);
      const sizes = Array.isArray(p.sizes) && p.sizes.length ? p.sizes : ["單一尺寸"];
      const currentSize = selectedSize[p.id] || sizes[0];
      return `
        <div class="card">
          <img src="${escapeAttr(p.image)}" alt="${escapeAttr(p.name)}" onerror="this.style.opacity=0.35" />
          <div class="card-body">
            <div class="sku">貨號：${escapeAttr(p.sku)} · ${CATEGORY_LABELS[p.category] || "中性款"}</div>
            <h2 class="title">${escapeAttr(p.name)}</h2>
            ${p.nameFr ? `<div class="subtitle">${escapeAttr(p.nameFr)}</div>` : ""}
            <div class="price">NT$ ${Number(p.priceTwd || 0).toLocaleString()}</div>
            <div class="sizes">${sizes.map(s => `<button class="size-btn ${s === currentSize ? 'active' : ''}" data-id="${escapeAttr(p.id)}" data-size="${escapeAttr(s)}" onclick="selectSize(this.dataset.id, this.dataset.size)">${escapeAttr(s)}</button>`).join("")}</div>
            <button class="add-btn" onclick="addToCart(${idx})">+ 加入代購清單</button>
          </div>
        </div>`;
    }
    function render() {
      const container = document.getElementById("catalog");
      if (activeCategory !== "all") {
        const list = PRODUCTS.filter(p => (p.category || "unisex") === activeCategory);
        container.innerHTML = `<section class="section-block"><h2 class="section-title">${CATEGORY_LABELS[activeCategory] || activeCategory} (${list.length})</h2><div class="grid">${list.length ? list.map(cardHtml).join("") : "<p>此分類目前尚無商品。</p>"}</div></section>`;
        return;
      }
      const sections = ["girls", "boys", "baby", "unisex"].map(cat => {
        const list = PRODUCTS.filter(p => (p.category || "unisex") === cat);
        if (!list.length) return "";
        return `<section class="section-block"><h2 class="section-title">${CATEGORY_LABELS[cat]} (${list.length})</h2><div class="grid">${list.map(cardHtml).join("")}</div></section>`;
      }).join("");
      container.innerHTML = sections || "<p style='padding:20px'>尚無商品資料。</p>";
    }
    function selectSize(id, size) { selectedSize[id] = size; render(); }
    function addToCart(idx) {
      const p = PRODUCTS[idx]; if (!p) return;
      const sizes = Array.isArray(p.sizes) && p.sizes.length ? p.sizes : ["單一尺寸"];
      const size = selectedSize[p.id] || sizes[0];
      const existing = cart.find(item => item.id === p.id && item.size === size);
      if (existing) existing.qty += 1;
      else cart.push({ id: p.id, sku: p.sku, image: p.image, name: p.name, size, priceTwd: p.priceTwd, qty: 1 });
      updateCartUI();
    }
    function changeQty(index, delta) {
      if (!cart[index]) return;
      cart[index].qty += delta;
      if (cart[index].qty <= 0) cart.splice(index, 1);
      updateCartUI();
    }
    function removeItem(index) { cart.splice(index, 1); updateCartUI(); }
    function clearCart() { cart.length = 0; updateCartUI(); }
    function openDrawer() { document.getElementById("drawerBackdrop").classList.add("open"); }
    function closeDrawer() { document.getElementById("drawerBackdrop").classList.remove("open"); }
    function handleBackdropClick(event) { if (event.target.id === "drawerBackdrop") closeDrawer(); }
    function updateCartUI() {
      const totalQty = cart.reduce((sum, item) => sum + item.qty, 0);
      const totalPrice = cart.reduce((sum, item) => sum + item.priceTwd * item.qty, 0);
      document.getElementById("openCartBtn").textContent = `代購清單 (${totalQty}) · NT$ ${totalPrice.toLocaleString()}`;
      document.getElementById("drawerTotal").textContent = `NT$ ${totalPrice.toLocaleString()}`;
      const listEl = document.getElementById("cartItems");
      if (cart.length === 0) { listEl.innerHTML = `<div class="cart-empty">目前還沒有加入任何商品</div>`; return; }
      listEl.innerHTML = cart.map((item, idx) => `
        <div class="cart-item">
          <div>
            <div class="cart-item-title">${escapeAttr(item.name)}</div>
            <div class="cart-item-meta">貨號：${escapeAttr(item.sku)} · 尺寸：${escapeAttr(item.size)}</div>
            <div class="cart-item-price">NT$ ${(item.priceTwd * item.qty).toLocaleString()}</div>
          </div>
          <div class="cart-actions">
            <button class="qty-btn" onclick="changeQty(${idx}, -1)" aria-label="減少數量">−</button>
            <span>${item.qty}</span>
            <button class="qty-btn" onclick="changeQty(${idx}, 1)" aria-label="增加數量">+</button>
            <button class="remove-btn" onclick="removeItem(${idx})">移除</button>
          </div>
        </div>`).join("");
    }
    function copyOrderText() {
      if (cart.length === 0) return alert("代購清單目前是空的！");
      const totalPrice = cart.reduce((sum, item) => sum + item.priceTwd * item.qty, 0);
      const lines = cart.map((i, n) => `${n + 1}. ${i.name} [${i.sku}] (${i.image}) - 尺寸: ${i.size} x${i.qty} - NT$ ${(i.priceTwd * i.qty).toLocaleString()}`);
      const text = `【Petit Bateau 代購訂單】\n${lines.join("\n")}\n\n總計：NT$ ${totalPrice.toLocaleString()}`;
      navigator.clipboard.writeText(text).then(() => alert("已複製訂購文字！可以直接貼上私訊傳送。"));
    }
    render();
    updateCartUI();
  </script>
</body>
</html>'''


def build_html(products: list[dict]) -> str:
    safe_json = (
        json.dumps(products, ensure_ascii=False)
        .replace("</", "<\\/")
        .replace("\u2028", "\\u2028")
        .replace("\u2029", "\\u2029")
    )
    return HTML_TEMPLATE.replace("__PRODUCTS_JSON__", safe_json)


def generate_html(products: list[dict]):
    with open(HTML_FILE, "w", encoding="utf-8") as f:
        f.write(build_html(products))


def main():
    print("=== Petit Bateau XLSX Sync (Clean Raw Template) ===")
    products = load_products_from_xlsx(XLSX_FILE)
    save_products_json(products)
    generate_html(products)
    print(f"已從 {XLSX_FILE.name} 同步 {len(products)} 筆商品至 products.json 與 index.html。")


if __name__ == "__main__":
    main()