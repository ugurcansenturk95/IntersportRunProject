from nicegui import ui, app
import os, io, re, pandas as pd, requests
from pathlib import Path

# =========================
# CONFIG
# =========================
DATA_URL  = os.getenv("DATA_URL", "").strip()
DATA_FILE = os.getenv("DATA_FILE", "").strip()

# Sonuçta gösterilecek sütun harfleri (görselden sonra)
OUTPUT_LETTERS = ["C","E","I","K","L","M","N","O","P"]

# Tema
PRIMARY_BG  = '#F2F0EF'
TEXT_COLOR  = '#585f69'
ACTIVE_COLOR= '#E90000'

BASE_DIR    = Path(__file__).parent
ASSETS_DIR  = BASE_DIR / 'assets'
PRODUCTS_DIR= ASSETS_DIR / 'products'
PRODUCTS_DIR.mkdir(parents=True, exist_ok=True)
app.add_static_files('/assets', str(ASSETS_DIR))
LOGO_FILE   = ASSETS_DIR / 'intersport_logo.png'

# =========================
# HELPERS
# =========================
def strip_accents(s: str) -> str:
    import unicodedata
    s = str(s)
    return ''.join(c for c in unicodedata.normalize('NFKD', s) if not unicodedata.combining(c))

def norm_token(s: str) -> str:
    s = strip_accents(str(s)).lower().strip()
    s = re.sub(r'\s+', ' ', s)
    return s

def excel_letter_to_name(cols, letter: str) -> str:
    alpha = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    val = 0
    for ch in letter:
        val = val * 26 + (alpha.index(ch.upper()) + 1)
    idx = val - 1
    if idx < 0 or idx >= len(cols):
        raise IndexError(f"Column letter {letter} out of range")
    return str(cols[idx])

def resolve_output_columns(df: pd.DataFrame):
    names = []
    for L in OUTPUT_LETTERS:
        try:
            name = excel_letter_to_name(df.columns, L)
            if name in df.columns:
                names.append(name)
        except Exception:
            pass
    return names

def load_xlsx() -> pd.DataFrame:
    if DATA_URL:
        url = fix_cloud_link(DATA_URL)
        r = requests.get(url, timeout=60); r.raise_for_status()
        bio = io.BytesIO(r.content)
        for sn in ("Data","DATA"):
            try:
                return pd.read_excel(bio, sheet_name=sn)
            except Exception: bio.seek(0)
    if DATA_FILE and os.path.exists(DATA_FILE):
        for sn in ("Data","DATA"):
            try:
                return pd.read_excel(DATA_FILE, sheet_name=sn)
            except Exception: pass
    for name in ["AllRunDataImg.xlsx","AllRunData.xlsx","data.xlsx"]:
        p = BASE_DIR / name
        if p.exists():
            for sn in ("Data","DATA"):
                try:
                    return pd.read_excel(p, sheet_name=sn)
                except Exception: pass
    raise FileNotFoundError("Excel bulunamadı. Dosyayı klasöre koy veya DATA_URL/DATA_FILE ayarla.")

def fix_cloud_link(url: str) -> str:
    m = re.search(r"drive\.google\.com/file/d/([^/]+)/", url)
    if m: return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    m = re.search(r"drive\.google\.com/open\?id=([^&]+)", url)
    if m: return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    if "dropbox.com" in url and "raw=1" not in url:
        url = url.replace("dl=0","raw=1") if "dl=0" in url else url + ("&" if "?" in url else "?") + "raw=1"
    if "1drv.ms" in url or "onedrive.live.com" in url:
        if "download=1" not in url: url = url + ("&" if "?" in url else "?") + "download=1"
    return url

def find_key_column(df: pd.DataFrame):
    for c in df.columns:
        if norm_token(c) == 'key':
            return c
    return df.columns[0]

def has_token(cell, *targets) -> bool:
    if cell is None: return False
    t = norm_token(cell)
    # Genel işaretlemeler: 1/x/✓/true/evet/uygun/yes
    if t in {'1','x','✓','true','evet','uygun','yes'}:
        return any(tok in {'evet','yes','uygun','1','x','✓','true'} for tok in targets)
    return any(tok in t for tok in [norm_token(x) for x in targets])

def split_multi(cell):
    if cell is None: return []
    t = norm_token(cell)
    parts = re.split(r'[;,/|]+', t)
    return [p.strip() for p in parts if p.strip()]

def find_image_by_key(key: str):
    if key is None or str(key).strip() == '': return None
    key = str(key).strip()
    for folder in [PRODUCTS_DIR, ASSETS_DIR / 'images', ASSETS_DIR]:
        for ext in ['.png','.jpg','.jpeg','.webp']:
            p = folder / f'{key}{ext}'
            if p.exists():
                rel = p.relative_to(ASSETS_DIR).as_posix()
                return f'/assets/{rel}'
    return None

# =========================
# LOAD + KOLON KONTROL
# =========================
DF      = load_xlsx()
KEY_COL = find_key_column(DF)
OUT_COLS= resolve_output_columns(DF)  # C,E,I,K,L,M,N,O,P güvenli çözüm

REQUIRED_Q_COLS = {
    'q1_gender': '1A',
    'q2_surface': '2B',
    'q3_goal': '3C',
    'q5_dist': '5E',
    'q6_injury': '6F',
    'q7_pronation': '7G',
}
missing = [v for v in REQUIRED_Q_COLS.values() if v not in DF.columns]
if missing:
    raise RuntimeError(f"Excel'de bu başlık(lar) yok: {missing}. Lütfen Data sayfasında tam bu adları kullan: {list(REQUIRED_Q_COLS.values())}")

# =========================
# THEME / LAYOUT
# =========================
ui.page_title('Intersport Running Footwear')
ui.add_head_html('<meta name="viewport" content="width=device-width, initial-scale=1, maximum-scale=1, viewport-fit=cover, user-scalable=no">')
ui.dark_mode().disable()
ui.add_head_html(f"""
<style>
  :root {{
    --brand-bg: {PRIMARY_BG};
    --brand-text: {TEXT_COLOR};
    --brand-active: {ACTIVE_COLOR};
    --radius-lg: 16px;
  }}
  html, body {{ height: 100dvh; margin: 0; }}
  body, .q-layout, .q-page-container, .q-page {{ background: var(--brand-bg) !important; color: var(--brand-text) !important; }}
  .q-header {{ background: var(--brand-bg) !important; color: var(--brand-text) !important; }}
  .app-card {{ width: 100%; max-width: 980px; margin: clamp(8px, 4vh, 32px) auto 0; text-align: center; }}
  .q-card {{ background: transparent !important; border: 1px solid rgba(0,0,0,.06); border-radius: var(--radius-lg); }}
  .q-separator {{ background: rgba(0,0,0,.08) !important; }}
  .q-btn {{ color: var(--brand-text); }}
  .q-btn-toggle .q-btn.q-btn--active, .q-btn.q-btn--active {{
    background: var(--brand-active) !important;
    color: #fff !important;
  }}
  .btn-primary {{ background: var(--brand-active) !important; color: #fff !important; border-radius: var(--radius-lg); }}
  .product-card {{ background: #fff !important; border: 1px solid rgba(0,0,0,.06); border-radius: var(--radius-lg); text-align: left; }}
  .kv {{ display: grid; grid-template-columns: 160px 1fr; gap: 8px 16px; }}
  .kv .k {{ font-weight: 600; opacity: .85; }}
  .kv .v {{ opacity: .95; }}
  @media (max-width: 640px) {{
    .kv {{ grid-template-columns: 120px 1fr; }}
    .fixed-cta {{ position: fixed; left: 16px; right: 16px; bottom: 16px; z-index: 1000; }}
    .cta-spacer {{ height: 64px; }}
  }}
</style>
""")

with ui.header().classes('justify-center'):
    if LOGO_FILE.exists():
        ui.image('/assets/intersport_logo.png').props('fit=contain').style('height:48px')
    else:
        ui.label('INTERSPORT').classes('text-lg md:text-xl font-semibold')

with ui.card().classes('app-card'):
    ui.label('Soru 1/7 — Lütfen cinsiyetinizi seçiniz.').classes('text-base font-medium')
    q1 = ui.toggle(['Erkek','Kadın']).props('dense'); q1.value = 'Erkek'

    ui.separator().classes('my-2')
    ui.label('Soru 2/7 — Koşu planladığınız zemin türünü seçiniz.').classes('text-base font-medium')
    q2 = ui.toggle(['Yol','Patika']).props('dense'); q2.value = 'Yol'

    ui.separator().classes('my-2')
    ui.label('Soru 3/7 — Koşu hedefinizi seçiniz.').classes('text-base font-medium')
    q3 = ui.toggle(['Yarış','Antrenman']).props('dense'); q3.value = 'Yarış'

    ui.separator().classes('my-2')
    ui.label('Soru 4/7 — Haftanın kaç günü koşuyorsunuz?').classes('text-base font-medium')
    q4 = ui.toggle(['2 ve daha az','3 ve daha fazla']).props('dense'); q4.value = '2 ve daha az'  # filtrede YOK

    ui.separator().classes('my-2')
    ui.label('Soru 5/7 — Haftada kaç km koşuyorsunuz?').classes('text-base font-medium')
    q5 = ui.toggle(['0-10 km','10 km ve üzeri']).props('dense'); q5.value = '0-10 km'

    ui.separator().classes('my-2')
    ui.label('Soru 6/7 — Daha önce diz/kalça sakatlığı geçirmiş miydiniz?').classes('text-base font-medium')
    q6 = ui.toggle(['Evet','Hayır']).props('dense'); q6.value = 'Hayır'

    ui.separator().classes('my-2')
    ui.label('Soru 7/7 — Koşu esnasında içe basma eğiliminiz var mı?').classes('text-base font-medium')
    q7 = ui.toggle(['Evet','Hayır']).props('dense'); q7.value = 'Hayır'

    results_open = {'value': False}
    results_area = ui.column().classes('mt-4')
    results_area.style('display:none')

    # === FİLTRE ===
    def filter_dataframe():
        f = DF.copy()

        # 1) 1A: Erkek/Kadın
        if q1.value == 'Erkek':
            f = f[f['1A'].apply(lambda v: has_token(v, 'erkek','male'))]
        else:  # Kadın
            f = f[f['1A'].apply(lambda v: has_token(v, 'kadin','kadın','female'))]

        # 2) 2B: Yol/Patika
        if q2.value == 'Yol':
            f = f[f['2B'].apply(lambda v: has_token(v, 'yol','road','asfalt'))]
        else:
            f = f[f['2B'].apply(lambda v: has_token(v, 'patika','trail','arazi'))]

        # 3) 3C: Yarış/Antrenman
        if q3.value == 'Yarış':
            f = f[f['3C'].apply(lambda v: has_token(v, 'yarış','yaris','race'))]
        else:
            f = f[f['3C'].apply(lambda v: has_token(v, 'antrenman','training'))]

        # 4) Q4 bilgi amaçlı (filtre yok)

        # 5) 5E: Mesafe grubu
        if q5.value == '0-10 km':
            f = f[f['5E'].apply(lambda v: any(t in split_multi(v) for t in ['kisa mesafe','kısa mesafe','orta mesafe','medium']))]
        else:
            f = f[f['5E'].apply(lambda v: any(t in split_multi(v) for t in ['orta mesafe','uzun mesafe','long','medium']))]

        # 6) 6F: Sakatlık (Evet → filtrele)
        if q6.value == 'Evet':
            f = f[f['6F'].apply(lambda v: has_token(v, 'evet','uygun','yes','1','true','x','✓'))]

        # 7) 7G: Pronasyon (Evet → filtrele)
        if q7.value == 'Evet':
            f = f[f['7G'].apply(lambda v: has_token(v, 'evet','yes','1','true','x','✓'))]

        return f

    def render_results():
        try:
            f = filter_dataframe()
            with results_area:
                results_area.clear()
                ui.label(f'Toplam sonuç: {len(f)}').classes('text-sm opacity-90')
                if len(f) == 0:
                    ui.label('Sonuç bulunamadı. Seçimleri değiştirip tekrar deneyin.').classes('text-red-5')
                    return

                data_cols = OUT_COLS
                if not data_cols:
                    data_cols = [c for c in [excel_letter_to_name(DF.columns, L) for L in OUTPUT_LETTERS if L] if c in DF.columns]

                grid = ui.grid(columns=1).classes('gap-4')
                if len(f) >= 2: grid.classes('md:grid-cols-2')
                if len(f) >= 4: grid.classes('lg:grid-cols-3')

                for _, row in f.iterrows():
                    key_val = row.get(KEY_COL, None)
                    img_src = find_image_by_key(key_val)

                    with ui.card().classes('product-card p-3'):
                        if img_src:
                            ui.image(img_src).props('fit=contain').style('width:100%;max-height:220px;object-fit:contain;')
                        else:
                            ui.label('(Görsel bulunamadı)').classes('text-xs')

                        # Bilgi alanı: C, E, I, K, L, M, N, O, P
                        with ui.element('div').classes('kv mt-3'):
                            for col_name in data_cols:
                                # burada .text() YOK; ui.html veya ui.label kullanıyoruz
                                ui.html(f'<div class="k">{col_name}</div>')
                                ui.html(f'<div class="v">{row.get(col_name, "")}</div>')

        except Exception as e:
            with results_area:
                results_area.clear()
                ui.label(f'Hata: {e}').classes('text-red-6')

    def toggle_results():
        if not results_open['value']:
            render_results()
            results_area.style('display:block')
            results_open['value'] = True
            cta_button.text = 'Önerileri Gizle'
        else:
            results_area.style('display:none')
            results_open['value'] = False
            cta_button.text = 'Önerileri Göster'

    cta_button = ui.button('Önerileri Göster', on_click=toggle_results).classes('w-full btn-primary')
    ui.element('div').classes('cta-spacer')

ui.run(host='0.0.0.0', port=int(os.getenv("PORT", "8080")), reload=False)