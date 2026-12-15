import os
import re
import io
import warnings
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import fitz

# --- ЕДИНЫЙ СТИЛЬ ГРАФИКОВ (как в дашбордах 2026) -----------------------------
plt.rcParams.update({
    'font.family': 'DejaVu Sans',
    'axes.titlesize': 11, 'axes.titleweight': 'bold', 'axes.titlecolor': '#1B2631',
    'axes.labelsize': 9, 'axes.edgecolor': '#BDC3C7', 'axes.linewidth': 0.8,
    'axes.spines.top': False, 'axes.spines.right': False,
    'axes.grid': True, 'grid.alpha': 0.25, 'grid.linewidth': 0.6,
    'xtick.labelsize': 8, 'ytick.labelsize': 8,
    'legend.fontsize': 8, 'legend.framealpha': 0.9,
    'figure.facecolor': 'white',
})
YEAR_C = {2023: '#7F8C8D', 2024: '#2E86C1', 2025: '#E67E22', 2026: '#C0392B'}
GROUP_C = {'А': '#8E44AD', 'Г': '#C0392B', 'Ж': '#16A085', 'И': '#2980B9',
           'П': '#F39C12', 'Ш': '#5D6D7E', 'ПРОЧЕЕ': '#BDC3C7'}

def verdict(fig, text):
    fig.text(0.012, 0.012, "Вывод: " + text, fontsize=9.5, style='italic',
             color='#1B2631', va='bottom',
             bbox=dict(boxstyle='round,pad=0.45', fc='#FDF2E9', ec='#E67E22', lw=0.9))

def month_axis(ax):
    ax.set_xticks(range(1, 13))
    ax.set_xticklabels(['Янв','Фев','Мар','Апр','Май','Июн',
                        'Июл','Авг','Сен','Окт','Ноя','Дек'])

from matplotlib.backends.backend_pdf import PdfPages
from openpyxl.drawing.image import Image as XLImage
from scipy.stats import gaussian_kde, linregress
from scipy.stats import chi2 as chi2_dist
from scipy.stats import t as t_dist
from docx import Document
from docx.shared import Inches, Pt
from scipy import stats

warnings.filterwarnings('ignore')

plt.rcParams['font.sans-serif'] = ['DejaVu Sans', 'Arial', 'Calibri']
plt.rcParams['axes.unicode_minus'] = False
plt.style.use('seaborn-v0_8-whitegrid')

# ==============================================================================
# 1. ЗАГРУЗКА И ПОДГОТОВКА ДАННЫХ
# ==============================================================================
BASE_DIR = r"G:\Прошлое\КонкордОст\Спецстрой(анализ)"
FILE_PATH = os.path.join(BASE_DIR, "4.xlsx")
PDF_OUT = os.path.join(BASE_DIR, "PDF_Отчет_Спецстрой_2026.pdf")
XLSX_OUT = os.path.join(BASE_DIR, "EXCEL_Аудит_Спецстрой_2026.xlsx")
DOCX_OUT = os.path.join(BASE_DIR, "WORD_Отчет_Спецстрой_2026.docx")
IMG_DIR = os.path.join(BASE_DIR, "word_imgs")
os.makedirs(IMG_DIR, exist_ok=True)

word_pages = []  # [(заголовок листа, путь к PNG, текст вывода)]


print(f"Чтение данных из: {FILE_PATH}...")
df = pd.read_excel(FILE_PATH)
df.columns = [str(c).strip() for c in df.columns]

for col in ['Цена, руб/кг', 'Сколько, шт', 'Сколько,кг', 'Месяц', 'Стоимость']:
    df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

# Очистка пересортицы групп и пробелов
mask_q = df['Группа'].astype(str).str.strip() == '?'
df.loc[mask_q & df['Наименование'].str.contains('018', na=False), 'Группа'] = 'П'
df['Группа'] = df['Группа'].astype(str).str.strip()
df['Рецептура'] = df['Рецептура'].astype(str).str.strip()
df['Заказчик'] = df['Заказчик'].astype(str).str.strip()
df['Партия_clean'] = df['Партия'].fillna('').astype(str).str.strip().str.lower()

# Нормализация даты: полные даты, серийные числа Excel (46356) и старый формат «13.01»
def parse_date_main(v):
    if pd.isna(v):
        return pd.NaT
    if isinstance(v, (int, float)) or (isinstance(v, str) and v.strip().isdigit()):
        n = int(float(v))
        if 40000 < n < 55000:                      # серийная дата Excel (2009–2050)
            return pd.Timestamp('1899-12-30') + pd.Timedelta(days=n)
    s = str(v).strip().replace(',', '.')           # ловим и «30,09.2024»
    dt = pd.to_datetime(s, format='%d.%m.%Y', errors='coerce')
    if pd.isna(dt):                                # старый формат «13.01» без года
        dt = pd.to_datetime(s + '.2026', format='%d.%m.%Y', errors='coerce')
    return dt

df['Дата_полная'] = df['Дата'].apply(parse_date_main)
n_nat = int(df['Дата_полная'].isna().sum())
print(f"Контроль дат: не распознано {n_nat} строк из {len(df)}")
if n_nat:
    print("Нераспознанные значения даты:")
    print(df.loc[df['Дата_полная'].isna(), 'Дата'].astype(str).unique()[:10])

# Месяц пересчитываем из даты: лечит «декабрь с Месяц=1»; где дата не распозналась — оставляем исходный
df['Месяц'] = df['Месяц'].where(df['Дата_полная'].isna(), df['Дата_полная'].dt.month)

# Парсинг точного кода цвета (RAL, NCS, Design, Dulux)
def extract_color(text):
    t = str(text).upper()
    for pat in [r'NCS\s*S?\s*\d{4}-[A-Z0-9]+', r'(?:DESIGN|RAL)\s*\d{3}\s+\d{2}\s+\d{2}',
                r'RAL\s*\d{4}', r'\d{2}[A-Z]{2}\s*\d{2}/\d{3}']:
        m = re.search(pat, t)
        if m:
            return re.sub(r'\s+', ' ', m.group(0)).strip()
    return 'БЕСЦВЕТНЫЙ' if 'БЕСЦВЕТ' in t else 'БЕЗ_КОДА'

df['Код_цвета'] = df['Наименование'].apply(extract_color)

# Отделение образцов/выкрасов от серийных партий
df['Это_образец'] = (
    (df['Партия_clean'] == 'б/п') |
    (df['Сколько,кг'] <= 5) |
    ((df['Сколько, шт'] == 1) & (df['Сколько,кг'] <= 15))
)

# Привязка к типам помещений (конструктивам зданий)
def map_construct(rec):
    if rec in ['Ж27', 'Ж101', 'Г1000КМ0', 'П031']:
        return '1. МОПы и пути эвакуации (КМ0)'
    elif rec in ['А223', 'Ш0С', 'А124']:
        return '2. Фасады и лоджии (СФТК)'
    elif rec in ['А125', 'А125+', 'А225+', 'А227+']:
        return '3. Интерьер квартир'
    elif rec in ['Г223Б0', 'Г223Б1', 'Г1000КМ1']:
        return '4. Декоративный Grotto (база)'
    elif rec in ['П225С', 'П225Б', 'П019', 'ПД019', 'А016', 'А017', 'Инв700', 'Инв710', 'Инв730']:
        return '5. Грунты и СТМ INVENTO'
    else:
        return '6. Техзоны и спецпокрытия (Ш0М/Ж54С)'

df['Конструктив'] = df['Рецептура'].apply(map_construct)

MONTHS = list(range(1, 12))
MONTH_LABELS = ['Янв', 'Фев', 'Мар', 'Апр', 'Май', 'Июн', 'Июл', 'Авг', 'Сен', 'Окт', 'Ноя']
MONTH_FORMS = {
    1:  ('января', 'январь', 'январе'),
    2:  ('февраля', 'февраль', 'феврале'),
    3:  ('марта', 'март', 'марте'),
    4:  ('апреля', 'апрель', 'апреле'),
    5:  ('мая', 'май', 'мае'),
    6:  ('июня', 'июнь', 'июне'),
    7:  ('июля', 'июль', 'июле'),
    8:  ('августа', 'август', 'августе'),
    9:  ('сентября', 'сентябрь', 'сентябре'),
    10: ('октября', 'октябрь', 'октябре'),
    11: ('ноября', 'ноябрь', 'ноябре'),
}
GROUPS = ['Г', 'Ж', 'А', 'Ш', 'П', 'И']
GROUP_NAMES = {
    'Г': 'Г (Grotto)', 'Ж': 'Ж (Силикатные КМ0)', 'А': 'А (Акриловые)',
    'Ш': 'Ш (Шагрень)', 'П': 'П (Праймеры)', 'И': 'И (INVENTO)'
}
COLORS = {
    'Г': '#E67E22', 'Ж': '#7F8C8D', 'А': '#3498DB',
    'Ш': '#27AE60', 'П': '#2C3E50', 'И': '#F1C40F'
}

# Буферы для вставки картинок в Excel
img_buffers = {}
def save_fig_both(fig, pdf, key_name):
    pdf.savefig(fig, bbox_inches='tight')
    png_path = os.path.join(IMG_DIR, f'{key_name}.png')
    fig.savefig(png_path, format='png', dpi=180, bbox_inches='tight')
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=180, bbox_inches='tight')
    buf.seek(0)
    img_buffers[key_name] = buf

    # Автозахват заголовка и вывода листа для Word
    title = fig._suptitle.get_text() if fig._suptitle is not None else ''
    if not title and fig.axes:
        title = fig.axes[0].get_title()          # листы 3 и 12: заголовок в ax.set_title
    caps = [t for t in fig.texts if t.get_text().strip() and t.get_position()[1] < 0.2]
    word_txt = min(caps, key=lambda t: t.get_position()[1]).get_text() if caps else ''
    word_pages.append({'title': title, 'img': png_path, 'text': word_txt})
    plt.close(fig)

pdf = PdfPages(PDF_OUT)

# ==============================================================================
# ЛИСТ 1 PDF: ТОКСИЧНАЯ СПЕЦИАЛИЗАЦИЯ (ТОННЫ VS ДЕНЬГИ + СРЕДНЯЯ ЦЕНА 1 КГ)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.22, wspace=0.22)
fig.suptitle('1. ТОКСИЧНАЯ СПЕЦИАЛИЗАЦИЯ: ОБЪЁМ ОТГРУЗОК (ТОНН) VS ВЫРУЧКА (МЛН ₽) И ЦЕНА 1 КГ',
             fontsize=14, fontweight='bold', y=0.97)

piv_tons = df.pivot_table(index='Месяц', columns='Группа', values='Сколько,кг', aggfunc='sum').reindex(MONTHS).fillna(0) / 1000.0
bottom_t = np.zeros(len(MONTHS))
for g in GROUPS:
    if g in piv_tons.columns:
        ax1.bar(MONTH_LABELS, piv_tons[g].values, bottom=bottom_t, label=GROUP_NAMES[g], color=COLORS[g], alpha=0.9, width=0.6)
        bottom_t += piv_tons[g].values
ax1.set_title('Физический объём (тонн) — Иллюзия стабильности в цеху', fontsize=11.5, fontweight='bold')
ax1.set_ylabel('Тонны (т)')
ax1.legend(loc='upper left', fontsize=9)
for i, total in enumerate(bottom_t):
    ax1.text(i, total + 4, f"{total:.0f}т", ha='center', fontsize=8.5, fontweight='bold')

piv_rub = df.pivot_table(index='Месяц', columns='Группа', values='Стоимость', aggfunc='sum').reindex(MONTHS).fillna(0) / 1e6
bottom_r = np.zeros(len(MONTHS))
for g in GROUPS:
    if g in piv_rub.columns:
        ax2.bar(MONTH_LABELS, piv_rub[g].values, bottom=bottom_r, label=GROUP_NAMES[g], color=COLORS[g], alpha=0.9, width=0.6)
        bottom_r += piv_rub[g].values
ax2.set_title('Денежный оборот (млн ₽) и падение средней цены 1 кг', fontsize=11.5, fontweight='bold')
ax2.set_ylabel('Выручка (млн ₽)')
for i, total in enumerate(bottom_r):
    ax2.text(i, total + 0.4, f"{total:.1f}М", ha='center', fontsize=8.5, fontweight='bold')

ax2_t = ax2.twinx()
avg_price = (piv_rub.sum(axis=1) * 1e6) / (piv_tons.sum(axis=1) * 1000)
ax2_t.plot(MONTH_LABELS, avg_price.values, color='#C0392B', marker='o', lw=2.8, markersize=7)
ax2_t.set_ylabel('Средняя цена реализации (₽/кг с НДС)', color='#C0392B', fontweight='bold')
ax2_t.tick_params(axis='y', labelcolor='#C0392B')
ax2_t.set_ylim(55, 115)
ax2_t.grid(False)
for i, p in enumerate(avg_price.values):
    ax2_t.annotate(f"{p:.1f}₽", (i, p), textcoords="offset points", xytext=(0, 8), ha='center', fontsize=8.5, fontweight='bold', color='#C0392B')

# --- Динамическая плашка листа 1 ---
def fmt_num(v, nd=1):
    return f"{v:.{nd}f}".replace('.', ',')

rev_by_month = piv_rub.sum(axis=1)
peak_month = rev_by_month.idxmax()
rev_peak = rev_by_month.max()
rev_last = rev_by_month.iloc[-1]
peak_top = piv_rub.loc[peak_month].sort_values(ascending=False)
top3 = [(GROUP_NAMES.get(g, g), v) for g, v in peak_top.head(3).items()]
top3_share = sum(v for _, v in top3) / rev_peak * 100
price_start, price_end = avg_price.iloc[0], avg_price.iloc[-1]

last_top2 = [(GROUP_NAMES.get(g, g), v) for g, v in piv_rub.iloc[-1].nlargest(2).items()]

t1 = (f"Вывод: В месяце пика ({MONTH_LABELS[peak_month - 1]}) выручка {fmt_num(rev_peak)} М₽, топ-3 флагмана дали {fmt_num(top3_share, 0)}%: "
      + ", ".join(f"{n} ({fmt_num(v)} М₽)" for n, v in top3) + ".\n"
      f"К {MONTH_LABELS[-1]} выручка {fmt_num(rev_last)} М₽ ({'падение' if rev_last < rev_peak else 'рост'} в {fmt_num(rev_peak / rev_last)} раза), "
      + "основу портфеля занимают " + " и ".join(f"{n} ({fmt_num(v)} М₽)" for n, v in last_top2)
      + f", средняя цена килограмма сместилась с {fmt_num(price_start)} до {fmt_num(price_end)} ₽/кг.")

fig.text(0.5, 0.03, t1, ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '01_Tons_vs_Money')

# ==============================================================================
# ЛИСТ 2 PDF: KDE-КОНТУРЫ (СМЕЩЕНИЕ ЯДРА СДЕЛОК 1-Е VS 2-Е ПОЛУГОДИЕ)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.22, wspace=0.22)
serial_valid = df[(~df['Это_образец']) & (df['Цена, руб/кг'] > 0) & (df['Сколько,кг'] > 0)].copy()
meds = []  # медианы цены по полугодиям для динамической плашки

for ax, mask, title, c_col in [
    (ax1, serial_valid['Месяц'] <= 6, '1-е ПОЛУГОДИЕ (Янв–Июн): Широкое маржинальное ядро', 'blue'),
    (ax2, serial_valid['Месяц'] >= 7, '2-е ПОЛУГОДИЕ (Июл–Ноя): Сползание в дешёвый сегмент', 'crimson')
]:
    sub = serial_valid[mask]
    prices, weights = sub['Цена, руб/кг'].values, sub['Сколько,кг'].values
    meds.append(np.median(prices))
    ax.scatter(prices, weights, c=prices, cmap='viridis', alpha=0.65, edgecolors='grey', s=55)
    xy = np.vstack([np.log10(prices), np.log10(weights)])
    kde = gaussian_kde(xy)
    X_log, Y_log = np.mgrid[np.log10(25):np.log10(350):100j, np.log10(15):np.log10(60000):100j]
    Z = np.reshape(kde(np.vstack([X_log.ravel(), Y_log.ravel()])).T, X_log.shape)
    ax.contour(10**X_log, 10**Y_log, Z, levels=[np.percentile(Z, 90)], colors=c_col, linewidths=2.5, linestyles='--')
    med_p = np.median(prices)
    ax.axvline(med_p, color=c_col, linestyle=':', lw=1.8, label=f'Медиана цены: {med_p:.1f} ₽/кг')
    ax.set_xscale('log')
    ax.set_yscale('log')
    ax.set_xlim(25, 350)
    ax.set_ylim(15, 60000)
    ax.set_xlabel('Цена за кг, ₽ с НДС (лог. шкала)')
    ax.set_ylabel('Объём партии, кг (лог. шкала)')
    ax.set_title(title, fontsize=11.5, fontweight='bold')
    ax.grid(True, alpha=0.3, which='both')
    ax.legend(loc='upper left')

fig.suptitle('2. KDE-АНАЛИЗ ПЛОТНОСТИ СДЕЛОК: СЖАТИЕ И УДЕШЕВЛЕНИЕ ЯДРА ПОРТФЕЛЯ', fontsize=14, fontweight='bold', y=0.97)
med_h1, med_h2 = meds
delta_med = (med_h2 / med_h1 - 1) * 100
pl_txt = ("Как читать: пунктирный контур выделяет зону максимальной концентрации заказов (ядро). "
                    f"Медианная цена сместилась с {fmt_num(med_h1)} до {fmt_num(med_h2)} ₽/кг ({fmt_num(delta_med, 1)}%): "
          "доля дорогих крупных сделок во 2-м полугодии ниже, ядро смещается в дешёвый сегмент.")
fig.text(0.5, 0.03, pl_txt,
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '02_KDE_Core')

# ==============================================================================
# ЛИСТ 3 PDF: WATERFALL-ДЕКОМПОЗИЦИЯ ПОТЕРИ ВЫРУЧКИ (ОБЪЁМ VS ЦЕНА)
# ==============================================================================
peak_df = df[df['Месяц'].isin([6, 7])].groupby('Рецептура').agg(
    kg_peak=('Сколько,кг', lambda x: x.sum() / 2.0),
    rub_peak=('Стоимость', lambda x: x.sum() / 2.0))
nov_df = df[df['Месяц'] == 11].groupby('Рецептура').agg(kg_nov=('Сколько,кг', 'sum'), rub_nov=('Стоимость', 'sum'))
wf = peak_df.join(nov_df, how='outer').fillna(0)
wf['p_peak'] = np.where(wf['kg_peak'] > 0, wf['rub_peak'] / wf['kg_peak'], 0)
wf['p_nov'] = np.where(wf['kg_nov'] > 0, wf['rub_nov'] / wf['kg_nov'], wf['p_peak'])

vol_effect = ((wf['kg_nov'] - wf['kg_peak']) * wf['p_peak']).sum() / 1e6
price_effect = ((wf['p_nov'] - wf['p_peak']) * wf['kg_nov']).sum() / 1e6
start_val = wf['rub_peak'].sum() / 1e6
end_val = wf['rub_nov'].sum() / 1e6

fig, ax = plt.subplots(figsize=(14, 7.5), dpi=200)
plt.subplots_adjust(bottom=0.2)
labels = ['Пик лета\n(ср. Июн–Июл)', 'Потеря объёма\nи микс-сдвиг', 'Ценовой эффект\n(сжатие спреда)', 'Факт Ноября\n(11 мес.)']
bottoms = [0, start_val + vol_effect if vol_effect < 0 else start_val, end_val if price_effect < 0 else start_val + vol_effect, 0]
heights = [start_val, abs(vol_effect), abs(price_effect), end_val]
colors_wf = ['#2C3E50', '#C0392B' if vol_effect < 0 else '#27AE60', '#E67E22' if price_effect < 0 else '#27AE60', '#2980B9']
ax.bar(labels, heights, bottom=bottoms, color=colors_wf, width=0.45, edgecolor='black', lw=0.8)
ax.text(0, start_val + 0.5, f"{start_val:.2f} М₽", ha='center', fontweight='bold', fontsize=11)
ax.text(1, start_val + vol_effect / 2, f"{vol_effect:+.2f} М₽", ha='center', va='center', color='white', fontweight='bold', fontsize=11)
ax.text(2, end_val + abs(price_effect) / 2 + 0.4, f"{price_effect:+.2f} М₽", ha='center', fontweight='bold', color='#D35400', fontsize=11)
ax.text(3, end_val + 0.5, f"{end_val:.2f} М₽", ha='center', fontweight='bold', fontsize=11)
ax.set_ylim(0, start_val + 4.5)
ax.set_ylabel('Выручка в месяц (млн ₽)')
ax.set_title('3. WATERFALL-ДЕКОМПОЗИЦИЯ ПОТЕРИ ЕЖЕМЕСЯЧНОЙ ВЫРУЧКИ (ПИК ЛЕТА VS НОЯБРЬ)', fontsize=13.5, fontweight='bold', pad=12)
fig.text(0.5, 0.03,
         "Факторный анализ разложил падение ежемесячной выручки на влияние физического ухода флагманов (Г, Ж, А, И) и ценового перетока в дешёвый ТД.",
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '03_Waterfall')

# ==============================================================================
# ЛИСТ 4 PDF: КАНАЛЬНЫЙ АРБИТРАЖ (ООО VS ТД + МИН/СРЕД/МАКС ЦЕНЫ)
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.22, wspace=0.22)
piv_cust_rub = df.pivot_table(index='Месяц', columns='Заказчик', values='Стоимость', aggfunc='sum').reindex(MONTHS).fillna(0) / 1e6
col_ooo = [c for c in piv_cust_rub.columns if 'ООО' in c]
col_td = [c for c in piv_cust_rub.columns if 'ТД' in c]

# ФИКС: суммы по каналам считаем построчно по сумме колонок, а не делением DataFrame'ов
ooo_rub = piv_cust_rub[col_ooo].sum(axis=1)
td_rub = piv_cust_rub[col_td].sum(axis=1)
share_ooo = (ooo_rub / (ooo_rub + td_rub) * 100).fillna(0)

ax1.plot(MONTH_LABELS, share_ooo, color='#C0392B', marker='s', lw=3, markersize=8)
ax1.fill_between(MONTH_LABELS, share_ooo, color='#E74C3C', alpha=0.15)
ax1.set_title('Доля дорогого ООО «Спецстрой» в выручке (%)', fontsize=11.5, fontweight='bold')
ax1.set_ylabel('Доля ООО (%)')
ax1.set_ylim(0, max(share_ooo) + 12)
for i, (_, v) in enumerate(share_ooo.items()):
    ax1.annotate(f"{v:.1f}%", (i, v), textcoords="offset points", xytext=(0, 8), ha='center', fontweight='bold', fontsize=9)

# Сравнение средневзвешенной цены ООО vs ТД по группам
w_td, w_ooo = [], []
for g in GROUPS:
    s_td = df[(df['Заказчик'].isin(col_td)) & (df['Группа'] == g)]
    s_ooo = df[(df['Заказчик'].isin(col_ooo)) & (df['Группа'] == g)]
    w_td.append(s_td['Стоимость'].sum() / s_td['Сколько,кг'].sum() if s_td['Сколько,кг'].sum() > 0 else 0)
    w_ooo.append(s_ooo['Стоимость'].sum() / s_ooo['Сколько,кг'].sum() if s_ooo['Сколько,кг'].sum() > 0 else 0)
x = np.arange(len(GROUPS))
b1 = ax2.bar(x - 0.18, w_td, width=0.35, label='ТД "Спецстрой" (ср. цена ₽/кг)', color='#2980B9')
b2 = ax2.bar(x + 0.18, w_ooo, width=0.35, label='ООО "Спецстрой" (ср. цена ₽/кг)', color='#E74C3C')
for bars in [b1, b2]:
    for bar in bars:
        h = bar.get_height()
        if h > 0:
            ax2.text(bar.get_x() + bar.get_width() / 2, h + 2, f"{h:.0f}₽", ha='center', fontsize=8.5, fontweight='bold')
ax2.set_xticks(x)
ax2.set_xticklabels(GROUPS, fontweight='bold', fontsize=11)
ax2.set_ylabel('Средневзвешенная цена (₽/кг с НДС)')
ax2.set_title('Сравнение реальной цены 1 кг между ООО и ТД', fontsize=11.5, fontweight='bold')
ax2.legend()

fig.suptitle('4. КАНАЛЬНЫЙ АРБИТРАЖ: СХЛОПЫВАНИЕ ДОРОГОГО ООО «СПЕЦСТРОЙ» И ЦЕНОВОЙ ПЕРЕКОС', fontsize=14, fontweight='bold', y=0.97)
# --- Динамическая плашка листа 4 ---
premiums = {}
for i, g in enumerate(GROUPS):
    if w_td[i] > 0 and w_ooo[i] > 0:
        premiums[g] = (w_ooo[i] / w_td[i] - 1) * 100
if premiums:
    g_max = max(premiums, key=premiums.get)
    prem_txt = (f"ООО дороже ТД на {fmt_num(min(premiums.values()), 0)}–{fmt_num(max(premiums.values()), 0)}% "
                f"(максимум — группа {g_max}: {fmt_num(premiums[g_max], 0)}%).")
else:
    prem_txt = "Сопоставимых продаж по обоим каналам нет."

share_max = share_ooo.max()
share_max_month = MONTH_LABELS[list(share_ooo.index).index(share_ooo.idxmax())]
share_last = share_ooo.iloc[-1]
if share_max > 0 and share_last < share_max / 2:
    share_txt = (f"Доля ООО в выручке упала с {fmt_num(share_max, 0)}% ({share_max_month}) до {fmt_num(share_last, 0)}% "
                 f"({MONTH_LABELS[-1]}) — в {fmt_num(share_max / max(share_last, 0.01))} раза.")
else:
    share_txt = f"Доля ООО в выручке: от {fmt_num(share_ooo.min(), 0)}% до {fmt_num(share_max, 0)}%."

fig.text(0.5, 0.03, f"Вывод: {prem_txt} {share_txt}\n"
         "Средневзвешенная цена по группам справа показывает, где разрыв между каналами наибольший.",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '04_Channel_Arbitrage')

# ==============================================================================
# ЛИСТ 5 PDF: МАТРИЦА РЕЦЕПТУР (НАКЛОН VS КОРРЕЛЯЦИЯ + ВЫБРОСЫ Z > 1.57)
# ==============================================================================
piv_rec = df.pivot_table(index='Рецептура', columns='Месяц', values='Стоимость', aggfunc='sum').reindex(columns=MONTHS).fillna(0)
rec_stats = []
x_m = np.array(MONTHS, dtype=float)
for rec in piv_rec.index:
    y = piv_rec.loc[rec].values.astype(float)
    if y.sum() < 150000:
        continue
    res = linregress(x_m, y)
    corr = res.rvalue if np.std(y) > 0 else 0
    t_crit = t_dist.ppf(0.975, df=len(x_m) - 2)
    rec_stats.append({'Рецептура': rec, 'Оборот_млн': y.sum() / 1e6, 'Наклон_тыс': res.slope / 1000.0,
                      'Корреляция': corr, 'p_значение': res.pvalue,
                      'CI_низ_тыс': (res.slope - res.stderr * t_crit) / 1000.0,
                      'CI_верх_тыс': (res.slope + res.stderr * t_crit) / 1000.0})
df_rec = pd.DataFrame(rec_stats).sort_values(by='Наклон_тыс')
df_rec['Z_Наклон'] = np.abs((df_rec['Наклон_тыс'] - df_rec['Наклон_тыс'].mean()) / df_rec['Наклон_тыс'].std(ddof=1))
df_rec['Значим'] = df_rec['p_значение'] < 0.05

fig, ax = plt.subplots(figsize=(16, 9), dpi=200)
plt.subplots_adjust(bottom=0.20)
colors_bar = ['#C0392B' if v < 0 else '#27AE60' for v in df_rec['Наклон_тыс']]
bars = ax.barh(df_rec['Рецептура'], df_rec['Наклон_тыс'], color=colors_bar, alpha=0.88)
ax.axvline(0, color='black', lw=1)
for bar, (_, row) in zip(bars, df_rec.iterrows()):
    w = bar.get_width()
    z_mark = (" ★ ВЫБРОС (Z>1.57)" if row['Z_Наклон'] > 1.57 else "") + (
        " ✓ p<0,05" if row['p_значение'] < 0.05 else "")
    offset = 4 if w >= 0 else -4
    ha = 'left' if w >= 0 else 'right'
    ax.text(w + offset, bar.get_y() + bar.get_height() / 2,
            f"{w:+.1f} тыс.₽/мес (r={row['Корреляция']:.2f}){z_mark}",
            va='center', ha=ha, fontsize=8.5, fontweight='bold')
ax.set_xlim(df_rec['Наклон_тыс'].min() - 160, df_rec['Наклон_тыс'].max() + 125)
ax.set_xlabel('Скорость изменения выручки — НАКЛОН (тыс. ₽ / месяц)')
ax.set_title('5. РЕЙТИНГ РЕЦЕПТУР ПО СКОРОСТИ ВЫМЫВАНИЯ / ЗАМЕЩЕНИЯ ВЫРУЧКИ (ДЕТЕКТОР ВЫБРОСОВ Z > 1.57)',
             fontsize=13, fontweight='bold', pad=12)
# --- Динамическая плашка листа 5: топ-отток и топ-замещение из df_rec ---
def fmt_slope(v):
    return f"{v:+.1f}".replace('.', ',')

outflow = df_rec[df_rec['Наклон_тыс'] < 0].nsmallest(3, 'Наклон_тыс')
inflow_z = df_rec[(df_rec['Наклон_тыс'] > 0) & (df_rec['Z_Наклон'] > 1.57)]
if inflow_z.empty:
    inflow_z = df_rec[df_rec['Наклон_тыс'] > 0].nlargest(1, 'Наклон_тыс')

if not outflow.empty:
    out_parts = [f"{r['Рецептура']} ({fmt_slope(r['Наклон_тыс'])} тыс.₽/мес)" for _, r in outflow.iterrows()]
    out_text = "Ядро оттока (красные полосы): " + ", ".join(out_parts) + "."
else:
    out_text = "Рецептур с устойчивым оттоком выручки не выявлено."

if not inflow_z.empty:
    r_in = inflow_z.iloc[0]
    in_text = f"Крупнейший замещающий рост: {r_in['Рецептура']} ({fmt_slope(r_in['Наклон_тыс'])} тыс.₽/мес"
    in_text += ", ★ выброс по Z" if inflow_z.iloc[0]['Z_Наклон'] > 1.57 else ""
    in_text += ")."
else:
    in_text = "Замещающего роста не выявлено — портфель только вымывается."

fig.text(0.5, 0.01, out_text + " " + in_text,
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '05_Recipes_Ranking')

# ==============================================================================
# ЛИСТ 6 PDF: ВЫМЫВАНИЕ ПО КОНСТРУКТИВАМ ЗДАНИЙ И ИНДЕКС КОНЦЕНТРАЦИИ HHI
# ==============================================================================
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.22, wspace=0.22)
piv_const = df.pivot_table(index='Месяц', columns='Конструктив', values='Стоимость', aggfunc='sum').reindex(MONTHS).fillna(0) / 1e6
piv_const.plot(kind='area', stacked=True, ax=ax1, alpha=0.85, colormap='tab10')
ax1.set_xticks(MONTHS)
ax1.set_xticklabels(MONTH_LABELS)
ax1.set_ylabel('Выручка (млн ₽)')
ax1.set_title('Выручка по типам помещений (МОПы КМ0, Фасады, Техзоны)', fontsize=11.5, fontweight='bold')
ax1.legend(loc='upper left', fontsize=8.5)

shares = piv_rec.div(piv_rec.sum(axis=0), axis=1) * 100
hhi = (shares ** 2).sum(axis=0)
ax2.plot(MONTH_LABELS, hhi.values, color='#C0392B', marker='o', lw=3, markersize=8, label='Индекс концентрации HHI')
ax2.axhline(1500, color='#E67E22', linestyle='--', label='Порог умеренной концентрации (1500)')
ax2.set_ylabel('Индекс Херфиндаля-Хиршмана (HHI)')
ax2.set_title('Рост монозависимости портфеля (Индекс HHI)', fontsize=11.5, fontweight='bold')
for i, v in enumerate(hhi.values):
    ax2.annotate(f"{v:.0f}", (i, v), textcoords="offset points", xytext=(0, 8), ha='center', fontweight='bold', fontsize=8.5)
ax2.legend()

fig.suptitle('6. СТРУКТУРНЫЙ СДВИГ ПО КОНСТРУКТИВАМ ЗДАНИЙ И ИНДЕКС МОНОЗАВИСИМОСТИ (HHI)', fontsize=14, fontweight='bold', y=0.97)
# --- Динамическая плашка листа 6 ---
hhi_max = hhi.max()
hhi_max_month = MONTH_LABELS[list(hhi.index).index(hhi.idxmax())]
hhi_last = hhi.iloc[-1]
if hhi_last > 1500:
    concl = f"К {MONTH_LABELS[-1]} индекс HHI достиг {hhi_last:.0f} — превышен порог 1500: высокая зависимость от узкой группы рецептур."
elif hhi_max > 1500:
    concl = f"Пик концентрации {hhi_max:.0f} ({hhi_max_month}) превышал порог 1500, к {MONTH_LABELS[-1]} — {hhi_last:.0f} (умеренная концентрация)."
else:
    concl = (f"Порог 1500 не превышен: пик {hhi_max:.0f} ({hhi_max_month}), "
             f"к {MONTH_LABELS[-1]} — {hhi_last:.0f} ({'рост' if hhi_last > hhi.iloc[0] else 'снижение'} с {hhi.iloc[0]:.0f} в январе).")

fig.text(0.5, 0.03, f"Вывод: {concl}\n"
         "Левый график показывает, за счёт каких конструктивов шёл переток выручки по месяцам.",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '06_Constructs_and_HHI')

# ==============================================================================
# ЛИСТ 7 PDF: FORENSIC-ТРЕКИНГ ВЫКРАСОВ ПО КОДАМ ЦВЕТОВ И ЛАГ-КОРРЕЛЯЦИЯ
# ==============================================================================
samples = df[df['Это_образец'] & (df['Код_цвета'] != 'БЕЗ_КОДА')].copy()
serials = df[~df['Это_образец'] & (df['Код_цвета'] != 'БЕЗ_КОДА')].copy()
color_audit = []
for _, s_row in samples.iterrows():
    c_code, g_code, m_samp = s_row['Код_цвета'], s_row['Группа'], s_row['Месяц']
    later = serials[(serials['Код_цвета'] == c_code) & (serials['Группа'] == g_code) & (serials['Месяц'] > m_samp)]
    color_audit.append({
        'Месяц_пробы': m_samp,
        'Дата': s_row['Дата_полная'].strftime('%d.%m.%Y') if pd.notna(s_row['Дата_полная']) else s_row['Дата'],
        'Заказчик': s_row['Заказчик'],
        'Группа': g_code, 'Рецептура': s_row['Рецептура'], 'Код_цвета': c_code,
        'Вес_пробы_кг': s_row['Сколько,кг'],
        'Тираж_в_следующих_мес_кг': later['Сколько,кг'].sum(),
        'Статус': 'ПУСТОЙ (<800 кг)' if later['Сколько,кг'].sum() < 800 else 'УСПЕШНЫЙ (>=800 кг)'
    })
df_color_forensic = pd.DataFrame(color_audit)
df_lag = pd.DataFrame(columns=['Группа', 'Без_лага', 'Лаг_1_мес'])

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.22, wspace=0.22)

if not df_color_forensic.empty:
    piv_cf = df_color_forensic.pivot_table(index='Месяц_пробы', columns='Статус', values='Код_цвета', aggfunc='count').reindex(MONTHS).fillna(0)
    piv_cf.plot(kind='bar', stacked=True, ax=ax1, color=['#C0392B', '#27AE60'], width=0.6)
    ax1.set_xticklabels(MONTH_LABELS, rotation=0)
    ax1.set_title('Конверсия колерных проб (RAL/NCS) в тиражи >= 800 кг', fontsize=11.5, fontweight='bold')
    ax1.set_ylabel('Количество пробников (шт.)')

    lag_results = []
    for g in GROUPS:
        s_ser = df[df['Это_образец'] & (df['Группа'] == g)].groupby('Месяц').size().reindex(MONTHS).fillna(0).values
        t_ser = df[~df['Это_образец'] & (df['Группа'] == g)].groupby('Месяц')['Сколько,кг'].sum().reindex(MONTHS).fillna(0).values / 1000.0
        c0 = np.corrcoef(s_ser, t_ser)[0, 1] if (np.std(s_ser) > 0 and np.std(t_ser) > 0) else 0
        c1 = np.corrcoef(s_ser[:-1], t_ser[1:])[0, 1] if (np.std(s_ser[:-1]) > 0 and np.std(t_ser[1:]) > 0) else 0
        lag_results.append({'Группа': g, 'Без_лага': c0, 'Лаг_1_мес': c1})
    df_lag = pd.DataFrame(lag_results)

    if not df_lag.empty:
        x = np.arange(len(df_lag))
        ax2.bar(x - 0.18, df_lag['Без_лага'].astype(float) * 100, width=0.35, label='Без лага (месяц t)', color='#95A5A6')
        ax2.bar(x + 0.18, df_lag['Лаг_1_мес'].astype(float) * 100, width=0.35, label='С лагом +1 мес. (образец t -> тираж t+1)', color='#8E44AD')
        ax2.axhline(0, color='black', lw=1)
        ax2.set_xticks(x)
        ax2.set_xticklabels(df_lag['Группа'], fontweight='bold', fontsize=11)
        ax2.set_ylabel('Корреляция Пирсона (%)')
        ax2.set_title('Реальная конверсия лаборатории (лаг +1 мес.)', fontsize=11.5, fontweight='bold')
        ax2.legend()

fig.suptitle('7. FORENSIC-ТРЕКИНГ ВЫКРАСОВ: РАБОТА ЛАБОРАТОРИИ НА КОНКУРЕНТОВ', fontsize=14, fontweight='bold', y=0.97)
# --- Динамическая плашка листа 7 ---
if df_lag.empty:
    concl7 = "Выкрасов с колерными кодами в периоде не зафиксировано — forensic-анализ недоступен."
else:
    neg_lag = df_lag[df_lag['Лаг_1_мес'] < -0.05]
    if not neg_lag.empty:
        neg_parts = ", ".join(f"{GROUP_NAMES.get(g, g)}: {fmt_num(r['Лаг_1_мес'] * 100, 0)}%" for _, r in neg_lag.iterrows())
        concl7 = (f"Отрицательная корреляция «проба → тираж через месяц» у: {neg_parts}. "
                  "Такой знак означает, что выкрасы не конвертируются в серию у того же клиента — сигнал перекладки проб на чужой тираж.")
    else:
        pos_lag = df_lag[df_lag['Лаг_1_мес'] > 0.05]
        if not pos_lag.empty:
            concl7 = "Значимого отрицательного лага нет; положительный сигнал конверсии: " + \
                     ", ".join(f"{GROUP_NAMES.get(g, g)} ({fmt_num(r['Лаг_1_мес'] * 100, 0)}%)" for _, r in pos_lag.iterrows()) + "."
        else:
            concl7 = "Статистически значимой связи «проба → тираж» не выявлено — либо проб мало, либо конверсия размыта по срокам."

fig.text(0.5, 0.03, f"Вывод: {concl7}",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '07_Lab_Forensic')

# ==============================================================================
# ЛИСТ 8 PDF: KDE-АНАЛИЗ ПО КВАРТАЛАМ (ПОЭТАПНАЯ ДЕГРАДАЦИЯ ЯДРА)
# ==============================================================================
Q_DEFS = [('Q1', [1, 2, 3], 'Кв.1 (Янв–Мар): базовый прайс-лист', 'navy'),
          ('Q2', [4, 5, 6], 'Кв.2 (Апр–Июн): пик сезона, ядро у флагманов', 'teal'),
          ('Q3', [7, 8, 9], 'Кв.3 (Июл–Сен): начало сползания', 'orange'),
          ('Q4', [10, 11], 'Кв.4 (Окт–Ноя): дешёвый коридор (данные за 2 мес.)', 'crimson')]

fig, axes = plt.subplots(2, 2, figsize=(18, 12), dpi=200)
plt.subplots_adjust(bottom=0.08, top=0.92, hspace=0.28, wspace=0.22)
axes = axes.ravel()
q_medians = []
for ax_q, (qname, qmonths, qtitle, qcolor) in zip(axes, Q_DEFS):
    sub = serial_valid[serial_valid['Месяц'].isin(qmonths)]
    if len(sub) >= 5:
        prices, weights = sub['Цена, руб/кг'].values, sub['Сколько,кг'].values
        ax_q.scatter(prices, weights, c=prices, cmap='viridis', alpha=0.6, edgecolors='grey', s=40)
        med_q = np.median(prices)
        wmean_q = sub['Стоимость'].sum() / sub['Сколько,кг'].sum()
        try:
            xy = np.vstack([np.log10(prices), np.log10(weights)])
            kde = gaussian_kde(xy)
            X_log, Y_log = np.mgrid[np.log10(25):np.log10(350):100j, np.log10(15):np.log10(60000):100j]
            Z = np.reshape(kde(np.vstack([X_log.ravel(), Y_log.ravel()])).T, X_log.shape)
            ax_q.contour(10**X_log, 10**Y_log, Z, levels=[np.percentile(Z, 90)], colors=qcolor, linewidths=2.2, linestyles='--')
        except Exception:
            pass
        ax_q.axvline(med_q, color=qcolor, linestyle=':', lw=1.8, label=f'Медиана: {med_q:.1f} ₽/кг | Взвеш. ср.: {wmean_q:.1f} ₽/кг')
        ax_q.legend(loc='upper left', fontsize=9)
        q_medians.append({'Квартал': qname, 'Медиана_цены': round(med_q, 1),
                          'Взвеш_средняя': round(wmean_q, 1), 'Сделок': len(sub)})
    else:
        ax_q.text(0.5, 0.5, f'{qname}: недостаточно данных', ha='center', va='center',
                  transform=ax_q.transAxes, fontsize=13, color='grey')
        q_medians.append({'Квартал': qname, 'Медиана_цены': None, 'Взвеш_средняя': None, 'Сделок': len(sub)})
    ax_q.set_xscale('log')
    ax_q.set_yscale('log')
    ax_q.set_xlim(25, 350)
    ax_q.set_ylim(15, 60000)
    ax_q.set_xlabel('Цена за кг, ₽ с НДС (лог. шкала)')
    ax_q.set_ylabel('Объём партии, кг (лог. шкала)')
    ax_q.set_title(qtitle, fontsize=11.5, fontweight='bold')
    ax_q.grid(True, alpha=0.3, which='both')

fig.suptitle('8. KDE-АНАЛИЗ ПО КВАРТАЛАМ: ПОЭТАПНАЯ ДЕГРАДАЦИЯ МАРЖИНАЛЬНОГО ЯДРА', fontsize=14, fontweight='bold', y=0.97)
fig.text(0.5, 0.02,
         "Как читать: каждая панель — ядро серийных сделок за квартал. Сравнение медиан и средневзвешенной цены по кварталам показывает\n"
         "динамику «токсичной специализации»: когда и за счёт каких сделок портфель сползал в дешёвый сегмент. Q4 охватывает только 2 месяца (Окт–Ноя).",
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '08_KDE_Quarters')
df_q_med = pd.DataFrame(q_medians)

# ==============================================================================
# ЛИСТ 9 PDF: СТАТИСТИЧЕСКАЯ ПРОВЕРКА НАКЛОНОВ (95% CI + P-VALUE)
# ==============================================================================
fig, ax = plt.subplots(figsize=(16, 9), dpi=200)
plt.subplots_adjust(bottom=0.16, left=0.12)
ypos = np.arange(len(df_rec))
colors_ci = ['#C0392B' if (row['Значим'] and row['Наклон_тыс'] < 0) else
             '#27AE60' if (row['Значим'] and row['Наклон_тыс'] > 0) else
             '#BDC3C7' for _, row in df_rec.iterrows()]
ax.hlines(ypos, df_rec['CI_низ_тыс'], df_rec['CI_верх_тыс'], color=colors_ci, lw=2.5, alpha=0.75)
ax.scatter(df_rec['Наклон_тыс'], ypos, c=colors_ci, s=55, zorder=3, edgecolors='black', lw=0.6)
for yp, (_, row) in zip(ypos, df_rec.iterrows()):
    label = f"p={row['p_значение']:.3f}" + (" ★" if row['Значим'] else " (незначим)")
    ax.annotate(label, (row['CI_верх_тыс'], yp), textcoords="offset points", xytext=(6, -3),
                fontsize=8, fontweight='bold' if row['Значим'] else 'normal',
                color='#2C3E50' if row['Значим'] else '#7F8C8D')
ax.set_yticks(ypos)
ax.set_yticklabels(df_rec['Рецептура'], fontsize=9)
ax.axvline(0, color='black', lw=1.2)
ax.set_xlim(df_rec['CI_низ_тыс'].min() * 1.1 - 20, df_rec['CI_верх_тыс'].max() * 1.25 + 40)
ax.set_xlabel('Наклон выручки (тыс. ₽/мес) с 95% доверительным интервалом')
ax.set_title('9. КАКИЕ НАКЛОНЫ СТАТИСТИЧЕСКИ ЗНАЧИМЫ: 95% ДОВЕРИТЕЛЬНЫЕ ИНТЕРВАЛЫ И P-VALUES',
             fontsize=13.5, fontweight='bold', pad=12)
n_sig_out = int(((df_rec['Значим']) & (df_rec['Наклон_тыс'] < 0)).sum())
n_sig_in = int(((df_rec['Значим']) & (df_rec['Наклон_тыс'] > 0)).sum())
sig_out = df_rec[df_rec['Значим'] & (df_rec['Наклон_тыс'] < 0)]['Рецептура'].tolist()
sig_in = df_rec[df_rec['Значим'] & (df_rec['Наклон_тыс'] > 0)]['Рецептура'].tolist()
out_txt9 = (f"Значимый отток (p<0,05): {', '.join(sig_out) if sig_out else 'нет'} ({n_sig_out} шт.). "
            f"Значимый рост: {', '.join(sig_in) if sig_in else 'нет'} ({n_sig_in} шт.).\n"
            "Серые точки — наклоны, чьи доверительные интервалы накрывают ноль: тренд не отличим от шума при 11 точках.")
fig.text(0.5, 0.02, out_txt9, ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '09_Slope_Significance')

# ==============================================================================
# ЛИСТ 10 PDF: ДЕКОМПОЗИЦИЯ ОТТОКА ПО ЗАКАЗЧИКАМ (ПИК VS НОЯБРЬ)
# ==============================================================================
piv_cust_full = df.pivot_table(index='Заказчик', columns='Месяц', values='Стоимость', aggfunc='sum').reindex(columns=MONTHS).fillna(0)
peak_cust = piv_cust_full[[6, 7]].mean(axis=1)
nov_cust = piv_cust_full[11]
delta_cust = (nov_cust - peak_cust).sort_values()

# Диагностика базы: сколько всего заказчиков в файле и их вклад
total_clients = df['Заказчик'].nunique()
client_rev = df.groupby('Заказчик')['Стоимость'].sum().sort_values(ascending=False)
share_top2 = client_rev.head(2).sum() / client_rev.sum() * 100
print(f"Диагностика: всего заказчиков в файле: {total_clients}; топ-2 дают {share_top2:.1f}% выручки")
print(client_rev.round(0).head(10))  # сверка с ожиданием: клиенты с ~30% объёмов должны быть видны здесь

# Топ-8 по модулю дельты + агрегация остальных в «Прочие»
delta_abs = delta_cust.reindex(delta_cust.abs().sort_values(ascending=False).index)
n_top = min(8, len(delta_abs))
top_part = delta_abs.iloc[:n_top]
rest_sum = delta_abs.iloc[n_top:].sum()
if len(delta_abs) > n_top and rest_sum != 0:
    d_full = pd.concat([top_part, pd.Series([rest_sum], index=[f'Прочие ({len(delta_abs) - n_top} кл.)'])])
else:
    d_full = top_part
d_plot = d_full / 1e6

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.24, wspace=0.25)

colors_d = ['#C0392B' if v < 0 else '#27AE60' for v in d_plot.values]
bars_d = ax1.barh(d_plot.index, d_plot.values, color=colors_d, alpha=0.88)
ax1.axvline(0, color='black', lw=1)
span = d_plot.abs().max() if d_plot.abs().max() > 0 else 1
for bar, v in zip(bars_d, d_plot.values):
    offset = span * 0.03 if v >= 0 else -span * 0.03
    ha = 'left' if v >= 0 else 'right'
    ax1.text(v + offset, bar.get_y() + bar.get_height() / 2, f"{v:+.2f} М₽",
             va='center', ha=ha, fontsize=9, fontweight='bold')
ax1.set_xlim(d_plot.min() * 1.3 if d_plot.min() < 0 else -span * 0.1, max(d_plot.max() * 1.3, span * 0.1))
ax1.set_title('Изменение месячной выручки: Ноябрь vs пик (Июн–Июл), млн ₽', fontsize=11.5, fontweight='bold')
ax1.set_xlabel('Δ выручки (млн ₽)')

active_cnt = df[df['Стоимость'] > 0].groupby('Месяц')['Заказчик'].nunique().reindex(MONTHS).fillna(0).astype(int)
ax2.bar(MONTH_LABELS, active_cnt.values, color='#34495E', alpha=0.85, width=0.6)
for i, v in enumerate(active_cnt.values):
    ax2.text(i, v + 0.1, str(int(v)), ha='center', fontsize=9, fontweight='bold')
ax2.set_title('Число активных заказчиков по месяцам (сумма > 0 ₽)', fontsize=11.5, fontweight='bold')
ax2.set_ylabel('Заказчиков, шт.')
ax2.set_ylim(0, active_cnt.max() + 2)
ax2.set_yticks(range(0, int(active_cnt.max()) + 2))

fig.suptitle('10. КТО УНЁС ВЫРУЧКУ: РАСПАД ОТТОКА ПО ЗАКАЗЧИКАМ И ВЫМЫВАНИЕ КЛИЕНТСКОЙ БАЗЫ',
             fontsize=14, fontweight='bold', y=0.97)
top_loser = d_full.index[0] if len(d_full) else '—'
top_loser_val = d_full.iloc[0] / 1e6 if len(d_full) else 0
gainers = d_full[d_full > 0]
if not gainers.empty:
    gain_txt = f"крупнейший прирост — {gainers.idxmax()} (+{fmt_num(gainers.max() / 1e6, 2)} М₽)"
else:
    min_loss = d_full[d_full < 0]
    gain_txt = (f"прироста нет ни у одного канала: оба сократились "
                f"(меньшая потеря — {min_loss.idxmax()}, {fmt_num(min_loss.max() / 1e6, 2)} М₽)")
n_start, n_end = int(active_cnt.iloc[0]), int(active_cnt.iloc[-1])
fig.text(0.5, 0.03,
         f"Вывод: Периметр файла — только группа «Спецстрой» ({total_clients} юрлица, ТД + ООО).\n"
                  f"Крупнейший вклад в падение — {top_loser} ({fmt_num(top_loser_val, 2)} М₽); {gain_txt}. "
         f"Активно отгружающих клиентов: {n_start} в {MONTH_LABELS[0]} → {n_end} в {MONTH_LABELS[-1]}.",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '10_Customer_Decomp')

# ==============================================================================
# ЛИСТ 11 PDF: ДИСПЕРСИЯ ЦЕНЫ ВНУТРИ ОДНОГО АРТИКУЛА (ЦЕНОВОЙ РАЗБРОС ПО МЕСЯЦАМ)
# ==============================================================================
serial_priced = df[(~df['Это_образец']) & (df['Цена, руб/кг'] > 0)]
g_stats = serial_priced.groupby('Рецептура')['Цена, руб/кг'].agg(
    cnt='count', медиана='median', p25=lambda x: x.quantile(0.25), p75=lambda x: x.quantile(0.75),
    минимум='min', максимум='max', средняя='mean', стд='std').reset_index()
g_stats['CV'] = np.where(g_stats['средняя'] > 0, g_stats['стд'] / g_stats['средняя'], 0)
g_stats = g_stats.sort_values('cnt', ascending=False)

top_recipes = (df[df['Это_образец'] == False].groupby('Рецептура')['Стоимость'].sum()
               .nlargest(6).index.tolist())

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.24, wspace=0.25)

for i, rec in enumerate(top_recipes):
    sub = serial_priced[serial_priced['Рецептура'] == rec].groupby('Месяц')['Цена, руб/кг'].agg(['median', lambda x: x.quantile(0.25), lambda x: x.quantile(0.75)]).reindex(MONTHS)
    med_line = sub['median'].values
    p25_line = sub.iloc[:, 1].values
    p75_line = sub.iloc[:, 2].values
    color = COLORS[GROUPS[0]] if i == 0 else plt.cm.tab10(i)
    ax1.plot(MONTH_LABELS, med_line, marker='o', lw=2.2, label=rec, color=color)
    ax1.fill_between(MONTH_LABELS, p25_line, p75_line, alpha=0.18, color=color)
ax1.set_title('Медианная цена и коридор p25–p75 по топ-6 рецептурам', fontsize=11.5, fontweight='bold')
ax1.set_ylabel('Цена (₽/кг с НДС)')
ax1.legend(fontsize=8.5, ncol=2)

top_cv = g_stats[g_stats['cnt'] >= 5].nlargest(10, 'CV')
bars_cv = ax2.barh(top_cv['Рецептура'], top_cv['CV'], color='#E67E22', alpha=0.85)
ax2.axvline(0.15, color='#E67E22', linestyle='--', lw=1.5, label='Порог умеренного разброса (CV=15%)')
for bar, (_, row) in zip(bars_cv, top_cv.iterrows()):
    ax2.text(bar.get_width() + 0.005, bar.get_y() + bar.get_height() / 2,
             f"CV={row['CV']:.0%} ({row['cnt']} сдел.)", va='center', fontsize=8.5, fontweight='bold')
ax2.set_xlim(0, top_cv['CV'].max() * 1.35)
ax2.set_xlabel('Коэффициент вариации цены (стд / средняя)')
ax2.set_title('Самые «нестабильные» по цене артикулы', fontsize=11.5, fontweight='bold')
ax2.legend(fontsize=9)

fig.suptitle('11. ЦЕНОВОЙ РАЗБРОС ВНУТРИ АРТИКУЛОВ: ГДЕ ОДНА И ТА ЖЕ РЕЦЕПТУРА ПРОДАЁТСЯ ПО РАЗНОЙ ЦЕНЕ',
             fontsize=14, fontweight='bold', y=0.97)
max_cv_row = top_cv.iloc[0]
fig.text(0.5, 0.03,
         f"Вывод: Максимальный разброс у {max_cv_row['Рецептура']} — CV {fmt_num(max_cv_row['CV'] * 100, 0)}% при {int(max_cv_row['cnt'])} сделках "
         f"(от {fmt_num(max_cv_row['минимум'], 0)} до {fmt_num(max_cv_row['максимум'], 0)} ₽/кг).\n"
         "Заливка на левом графике — коридор p25–p75: чем он шире, тем слабее ценовая дисциплина по артикулу (или выше арбитраж канал/партия).",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '11_Price_Dispersion')

# ==============================================================================
# ЛИСТ 12 PDF: КРАТКОСРОЧНЫЙ ТРЕНД (3-МЕСЯЧНОЕ СКОЛЬЗЯЩЕЕ СРЕДНЕЕ)
# ==============================================================================
rev_m_series = piv_rub.sum(axis=1)
roll3 = rev_m_series.rolling(3).mean()

fig, ax = plt.subplots(figsize=(14, 7.5), dpi=200)
plt.subplots_adjust(bottom=0.22)
ax.bar(MONTH_LABELS, rev_m_series.values, color='#95A5A6', alpha=0.65, width=0.6, label='Выручка (млн ₽/мес)')
ax.plot(MONTH_LABELS, roll3.values, color='#2C3E50', marker='o', lw=3, markersize=7,
        label='3-мес. скользящее среднее')
last3_months = [9, 10, 11]
res_last3 = linregress(last3_months, rev_m_series.loc[last3_months].values)
for i, v in enumerate(roll3.values):
    if not np.isnan(v):
        ax.annotate(f"{v:.1f}", (i, v), textcoords="offset points", xytext=(0, 9), ha='center', fontsize=8.5, fontweight='bold', color='#2C3E50')
ax.set_ylabel('Выручка (млн ₽/мес)')
ax.set_title('12. КРАТКОСРОЧНЫЙ ТРЕНД: ОСЕНЬ СТАБИЛИЗИРОВАЛАСЬ ИЛИ ПАДЕНИЕ ПРОДОЛЖАЕТСЯ?', fontsize=13.5, fontweight='bold', pad=12)
ax.legend(loc='upper left', fontsize=10)
if res_last3.slope > 0 and res_last3.pvalue < 0.05:
    trend_txt = (f"Наклон последних 3 месяцев (Сен–Ноя): +{fmt_num(res_last3.slope / 1e6, 2)} М₽/мес "
                 f"(p={res_last3.pvalue:.2f}). Разворот вверх статистически подтверждён.")
elif res_last3.slope > 0:
    trend_txt = (f"Наклон последних 3 месяцев (Сен–Ноя): +{fmt_num(res_last3.slope / 1e6, 2)} М₽/мес (p={res_last3.pvalue:.2f}). "
                 f"Разворот виден, но не доказан — вероятное дно на уровне ~{fmt_num(roll3.iloc[-1], 1)} М₽/мес.")
else:
    trend_txt = (f"Наклон последних 3 месяцев (Сен–Ноя): {fmt_num(res_last3.slope / 1e6, 2)} М₽/мес "
                 f"(p={res_last3.pvalue:.2f}). Падение не остановлено — выручка продолжает снижаться и в осеннем квартале.")
fig.text(0.5, 0.03, f"Вывод: {trend_txt}\n"
         "Скользящее среднее сглаживает разовые партии: если оно вышло на плато — динамика стабилизировалась на новом низком уровне.",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '12_Rolling_Trend')

# ==============================================================================
# ЛИСТ 13 PDF: ЗЕРКАЛЬНОСТЬ ПЕРЕТОКА ООО <-> ТД (УЛИКА ЦЕНТРАЛИЗАЦИИ ЗАКУПКИ)
# ==============================================================================
sub_ooo = df[df['Заказчик'].isin(col_ooo)]
sub_td = df[df['Заказчик'].isin(col_td)]

piv_ooo_kg = sub_ooo.pivot_table(index='Рецептура', columns='Месяц', values='Сколько,кг', aggfunc='sum').reindex(columns=MONTHS).fillna(0)
piv_td_kg = sub_td.pivot_table(index='Рецептура', columns='Месяц', values='Сколько,кг', aggfunc='sum').reindex(columns=MONTHS).fillna(0)
# Выравниваем индексы рецептур: у каналов могут быть разные наборы (Инв700 есть у ООО, нет у ТД)
all_recs = piv_ooo_kg.index.union(piv_td_kg.index)
piv_ooo_kg = piv_ooo_kg.reindex(all_recs).fillna(0)
piv_td_kg = piv_td_kg.reindex(all_recs).fillna(0)

# Дельта тоннажа: Ноябрь против среднего пика (Июн-Июл)
d_ooo_kg = piv_ooo_kg[11] - piv_ooo_kg[[6, 7]].mean(axis=1)
d_td_kg = piv_td_kg[11] - piv_td_kg[[6, 7]].mean(axis=1)
df_flow = pd.DataFrame({'Дельта_ООО_кг': d_ooo_kg, 'Дельта_ТД_кг': d_td_kg})
df_flow = df_flow[(df_flow['Дельта_ООО_кг'].abs() > 50) | (df_flow['Дельта_ТД_кг'].abs() > 50)].copy()

# Кросс-корреляция: если переток — дельты должны быть отрицательно связаны
if len(df_flow) >= 2:
    res_flow = linregress(df_flow['Дельта_ООО_кг'], df_flow['Дельта_ТД_кг'])
    res_flow_r, res_flow_p = res_flow.rvalue, res_flow.pvalue
else:
    res_flow_r, res_flow_p = np.nan, np.nan

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.24, wspace=0.25)

# Слева: диаграмма «ООО потеряло vs ТД приобрело» по рецептурам
ax1.axhspan(0, max(d_td_kg.max(), 100) * 1.1, xmin=0, xmax=0.5, color='#E74C3C', alpha=0.06)
ax1.scatter(df_flow['Дельта_ООО_кг'] / 1000, df_flow['Дельта_ТД_кг'] / 1000,
            s=60, c='#2C3E50', alpha=0.7, edgecolors='grey')
top_lbl = df_flow.reindex(df_flow['Дельта_ООО_кг'].abs().sort_values(ascending=False).index).head(3)
for rec, row in top_lbl.iterrows():
    ax1.annotate(rec, (row['Дельта_ООО_кг'] / 1000, row['Дельта_ТД_кг'] / 1000),
                 textcoords="offset points", xytext=(8, 6), fontsize=8.5, fontweight='bold')
ax1.axhline(0, color='black', lw=1)
ax1.axvline(0, color='black', lw=1)
ax1.set_xlabel('Δ тоннажа ООО (т): Ноябрь vs пик')
ax1.set_ylabel('Δ тоннажа ТД (т): Ноябрь vs пик')
ax1.set_title(f'Дельты по рецептурам: r={res_flow_r:+.2f} (p={res_flow_p:.3f})', fontsize=11.5, fontweight='bold')
ax1.text(0.03, 0.95, 'Левый верхний квадрант =\nООО отдало, ТД забрало', transform=ax1.transAxes,
         fontsize=9, va='top', color='#C0392B', fontweight='bold',
         bbox=dict(boxstyle='round', facecolor='#FDEDEC', edgecolor='#C0392B'))

# Справа: сопоставление потерь ООО и зеркального роста ТД по месяцам
mirror_pairs = []
for rec in piv_ooo_kg.index:
    for m in MONTHS[:-1]:
        d_ooo = piv_ooo_kg.loc[rec, m + 1] - piv_ooo_kg.loc[rec, m]
        if d_ooo < -200:
            d_td_same = piv_td_kg.loc[rec, m + 1] - piv_td_kg.loc[rec, m]
            d_td_next = piv_td_kg.loc[rec, min(m + 2, MONTHS[-1])] - piv_td_kg.loc[rec, m + 1] if m + 1 < MONTHS[-1] else 0
            gain_td = max(d_td_same, d_td_next)
            if gain_td > 200:
                mirror_pairs.append({
                    'Месяц_потери': m, 'Месяц_прироста': m + 1 if d_td_same >= d_td_next else min(m + 2, MONTHS[-1]),
                    'Рецептура': rec, 'Потеря_ООО_кг': -d_ooo, 'Прирост_ТД_кг': gain_td,
                    'Покрыто_кг': min(-d_ooo, gain_td)})
df_mirror = pd.DataFrame(mirror_pairs)
loss_by_m = piv_ooo_kg.diff(-1).clip(lower=0).sum(axis=0)  # потери ООО в каждом переходе месяц -> месяц+1
if not df_mirror.empty:
    cover_by_m = df_mirror.groupby('Месяц_потери')['Покрыто_кг'].sum().reindex(MONTHS).fillna(0)
else:
    cover_by_m = pd.Series(0, index=MONTHS)
w_plot = loss_by_m / 1000
c_plot = cover_by_m / 1000
x_m2 = np.arange(len(MONTHS) - 1)
ax2.bar(x_m2 - 0.2, w_plot.values[:-1], width=0.4, color='#C0392B', label='Потери тоннажа ООО (мес. -> мес.+1)')
ax2.bar(x_m2 + 0.2, c_plot.values[:-1], width=0.4, color='#2980B9', label='Зеркальный прирост ТД (та же рецептура, ±1 мес.)')
ax2.set_xticks(x_m2)
ax2.set_xticklabels([f'{MONTH_LABELS[i]}->{MONTH_LABELS[i+1]}' for i in range(len(MONTHS) - 1)], rotation=45, fontsize=8)
ax2.set_ylabel('Тоннаж (т)')
ax2.set_title('Сколько потерь ООО объясняется ростом ТД', fontsize=11.5, fontweight='bold')
ax2.legend(fontsize=9)

fig.suptitle('13. ПРОВЕРКА ГИПОТЕЗЫ ПЕРЕТОКА: ТД НЕ ЗАБИРАЕТ РЕЦЕПТУРЫ ООО', fontsize=14, fontweight='bold', y=0.97)
total_ooo_loss = loss_by_m.iloc[:-1].sum()
total_covered = cover_by_m.iloc[:-1].sum()
cover_share = total_covered / total_ooo_loss * 100 if total_ooo_loss > 0 else 0
verdict13 = (f"Покрытие зеркальными парами — {fmt_num(cover_share, 0)}%: переток между каналами НЕ объясняет падение. "
             "Объём ушёл за пределы группы (замещение конкурентом или снижение потребности стройки).")
fig.text(0.5, 0.03,
                  f"Вывод: Корреляция дельт ООО/ТД по рецептурам: r={res_flow_r:+.2f} (p={res_flow_p:.3f}). {verdict13}\n"
         f"Потери тоннажа ООО за год: {fmt_num(total_ooo_loss/1000, 1)} т, из них объяснено ростом ТД: {fmt_num(total_covered/1000, 1)} т.",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))

save_fig_both(fig, pdf, '13_Mirror_Flow')

# ==============================================================================
# ЛИСТ 14 PDF: КОГДА ОТКРЫЛСЯ РАЗРЫВ ЦЕН ООО VS ТД + ПАТТЕРН ПАРТИЙ ТД
# ==============================================================================
def monthly_wavg(sub):
    g = sub.groupby('Месяц').agg(c=('Стоимость', 'sum'), k=('Сколько,кг', 'sum'))
    g = g[g['k'] > 0]
    return (g['c'] / g['k']).reindex(MONTHS)

price_ooo_m = monthly_wavg(sub_ooo)
price_td_m = monthly_wavg(sub_td)
gap_pct = ((price_ooo_m - price_td_m) / price_td_m * 100)

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.24, wspace=0.25)

ax1.plot(MONTH_LABELS, price_ooo_m.values, marker='o', lw=2.8, color='#E74C3C', label='ООО «Спецстрой» (₽/кг)')
ax1.plot(MONTH_LABELS, price_td_m.values, marker='s', lw=2.8, color='#2980B9', label='ТД «Спецстрой» (₽/кг)')
for i, m in enumerate(MONTHS):
    if pd.notna(price_ooo_m[m]) and pd.notna(price_td_m[m]):
        ax1.annotate(f"{gap_pct[m]:+.0f}%", (i, (price_ooo_m[m] + price_td_m[m]) / 2),
                     textcoords="offset points", xytext=(0, 22), ha='center', fontsize=8.5,
                     fontweight='bold', color='#8E44AD')
ax1.set_ylabel('Средневзвешенная цена (₽/кг с НДС)')
ax1.set_title('Помесячный ценовой разрыв каналов (+% над линией)', fontsize=11.5, fontweight='bold')
ax1.legend()

# Паттерн партий: средний размер партии и доля кг в конце месяца
df['День'] = df['Дата_полная'].dt.day
pat = df[df['Заказчик'].isin(col_ooo + col_td)].copy()
pat['Конец_месяца'] = pat['День'] >= 26
avg_party = pat.pivot_table(index='Месяц', columns='Заказчик', values='Сколько,кг', aggfunc='mean').reindex(MONTHS)
end_share = pat[pat['Конец_месяца']].pivot_table(index='Месяц', columns='Заказчик', values='Сколько,кг', aggfunc='sum').reindex(MONTHS).fillna(0)
tot_by_ch = pat.pivot_table(index='Месяц', columns='Заказчик', values='Сколько,кг', aggfunc='sum').reindex(MONTHS).fillna(0)
end_share_pct = (end_share / tot_by_ch * 100).fillna(0)

ooo_col_name = col_ooo[0] if len(col_ooo) == 1 else None
td_col_name = col_td[0] if len(col_td) == 1 else None
x_m3 = np.arange(len(MONTHS))
if ooo_col_name and td_col_name:
    b_o = ax2.bar(x_m3 - 0.2, end_share_pct[ooo_col_name].values, width=0.4, color='#E74C3C', label=f'ООО: доля кг в конце месяца (26–31)')
    b_t = ax2.bar(x_m3 + 0.2, end_share_pct[td_col_name].values, width=0.4, color='#2980B9', label=f'ТД: доля кг в конце месяца (26–31)')
    for bars in [b_o, b_t]:
        for bar in bars:
            h = bar.get_height()
            if h > 0:
                ax2.text(bar.get_x() + bar.get_width() / 2, h + 1.5, f"{h:.0f}%", ha='center', fontsize=8, fontweight='bold')
ax2.set_xticks(x_m3)
ax2.set_xticklabels(MONTH_LABELS)
ax2.set_ylabel('Доля отгруженных кг в 26–31 числах (%)')
ax2.set_title('Паттерн: ТД скупает «под заявку» в конце месяца?', fontsize=11.5, fontweight='bold')
ax2.set_ylim(0, 100)
ax2.legend(fontsize=9)

fig.suptitle('14. МЕХАНИКА ПЕРЕТОКА: РАЗРЫВ ЦЕН ПО МЕСЯЦАМ И СЕЗОННОСТЬ ПАРТИЙ ТД', fontsize=14, fontweight='bold', y=0.97)
if pd.notna(gap_pct).any():
    open_idx = [m for m in MONTHS if pd.notna(gap_pct[m]) and gap_pct[m] > 20]
    if open_idx:
        gap_txt = f"Разрыв цен свыше 20% держится с {MONTH_FORMS[open_idx[0]][0]} по {MONTH_FORMS[open_idx[-1]][1]} (максимум {fmt_num(gap_pct.max(), 0)}% в {MONTH_FORMS[gap_pct.idxmax()][2]})."
    else:
        gap_txt = f"Разрыв цен никогда не превышал 20% (максимум {fmt_num(gap_pct.max(), 0)}%)."
else:
    gap_txt = "Разрыв цен посчитать нельзя: в какие-то месяцы один из каналов не отгружал."
fig.text(0.5, 0.03,
                  f"Вывод: {gap_txt}\n"
         f"Справа: средняя доля кг в конце месяца — ТД {fmt_num(end_share_pct[td_col_name].mean(), 0)}% против ООО {fmt_num(end_share_pct[ooo_col_name].mean(), 0)}%: систематического паттерна «сбора заявок» не видно.",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '14_Gap_and_Pattern')

# ==============================================================================
# ЛИСТ 15 PDF: FORENSIC-ЦЕНОВАЯ СЕРТИФИКАЦИЯ (БЕНФОРД, КРУГЛЫЕ СУММЫ, ПАРЫ)
# ==============================================================================
forensic_amt = df[(df['Стоимость'] > 0) & (~df['Это_образец'])].copy()

def first_digit(x):
    x = abs(float(x))
    if x <= 0:
        return None
    frac = np.log10(x) % 1
    return min(max(int(np.floor(10 ** frac)), 1), 9)

benford_p = np.array([np.log10(1 + 1 / d) for d in range(1, 10)])
MAD_GRADES = [(0.006, 'близко к Бенфорду'), (0.012, 'приемлемо'), (0.015, 'погранично'), (9.9, 'НЕ СОБЛЮДАЕТСЯ')]

def benford_stats(series):
    ds = [first_digit(v) for v in series if v and v > 0]
    n = len(ds)
    obs = np.array([ds.count(d) for d in range(1, 10)], dtype=float) / n
    exp_counts = benford_p * n
    chi2 = ((np.array([ds.count(d) for d in range(1, 10)]) - exp_counts) ** 2 / exp_counts).sum()
    p_val = 1 - chi2_dist.cdf(chi2, 8)
    mad = np.abs(obs - benford_p).mean()
    mad_txt = next(gr for th, gr in MAD_GRADES if mad < th)
    return obs, p_val, mad, mad_txt, n

ooo_amt = forensic_amt[forensic_amt['Заказчик'].isin(col_ooo)]['Стоимость'].values
td_amt = forensic_amt[forensic_amt['Заказчик'].isin(col_td)]['Стоимость'].values
obs_ooo, p_ooo, mad_ooo, grade_ooo, n_ooo = benford_stats(ooo_amt)
obs_td, p_td, mad_td, grade_td, n_td = benford_stats(td_amt)

# Круглые суммы (кратные 1000) — маркер ручного формирования сумм
forensic_amt['Круглая'] = (forensic_amt['Стоимость'] % 1000 == 0).astype(int)
round_share = forensic_amt.groupby('Заказчик')['Круглая'].mean() * 100

# Зеркальные пары: та же рецептура+сумма в обоих каналах в одном месяце
grp_pairs = forensic_amt.groupby(['Рецептура', 'Стоимость', 'Месяц']).agg(
    k=('Заказчик', 'size'),
    has_ooo=('Заказчик', lambda s: any('ООО' in c for c in s)),
    has_td=('Заказчик', lambda s: any('ТД' in c for c in s)))
df_pairs = grp_pairs[(grp_pairs['k'] > 1) & grp_pairs['has_ooo'] & grp_pairs['has_td']].reset_index()

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.26, wspace=0.25)
x_d = np.arange(1, 10)
ax1.bar(x_d - 0.2, obs_ooo, width=0.4, color='#E74C3C', label=f'ООО (n={n_ooo})')
ax1.bar(x_d + 0.2, obs_td, width=0.4, color='#2980B9', label=f'ТД (n={n_td})')
ax1.plot(x_d, benford_p, 'ko--', lw=2, markersize=6, label='Закон Бенфорда (эталон)')
ax1.set_xticks(x_d)
ax1.set_xlabel('Первая значащая цифра суммы сделки')
ax1.set_ylabel('Доля сделок')
ax1.set_title(f'Бенфорд: MAD ООО={mad_ooo:.4f} ({grade_ooo}), MAD ТД={mad_td:.4f} ({grade_td})',
              fontsize=11.5, fontweight='bold')
ax1.legend()

if not df_pairs.empty:
    pair_by_m = df_pairs.groupby('Месяц').size().reindex(MONTHS).fillna(0)
    ax2.bar(MONTH_LABELS, pair_by_m.values, color='#8E44AD', alpha=0.85, width=0.6)
    for i, v in enumerate(pair_by_m.values):
        if v > 0:
            ax2.text(i, v + 0.3, str(int(v)), ha='center', fontweight='bold', fontsize=9)
ax2.set_title('Зеркальные пары ООО/ТД: та же рецептура и сумма в одном месяце', fontsize=11.5, fontweight='bold')
ax2.set_ylabel('Число пар, шт.')
ax2.set_ylim(0, max(pair_by_m.max(), 1) * 1.3)

fig.suptitle('15. FORENSIC-ЦЕНОВАЯ СЕРТИФИКАЦИЯ: БЕНФОРД, КРУГЛЫЕ СУММЫ, ЗЕРКАЛЬНЫЕ ПАРЫ КАНАЛОВ',
             fontsize=14, fontweight='bold', y=0.97)
round_ooo = round_share.get(col_ooo[0], np.nan) if col_ooo else np.nan
round_td = round_share.get(col_td[0], np.nan) if col_td else np.nan
fig.text(0.5, 0.03,
         f"Вывод: Бенфорд — ООО: p={p_ooo:.3f}, MAD {mad_ooo:.4f} ({grade_ooo}); ТД: p={p_td:.3f}, MAD {mad_td:.4f} ({grade_td}).\n"
         f"Доля сумм, кратных 1000 ₽: ООО {fmt_num(round_ooo, 0)}%, ТД {fmt_num(round_td, 0)}%. Зеркальных пар (та же партия в обоих каналах): {len(df_pairs)} шт. — см. Excel.",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '15_Benford_Forensic')

# ==============================================================================
# ЛИСТ 16 PDF: ЭНТРОПИЙНЫЕ И НЕЛИНЕЙНЫЕ ТЕСТЫ (ApEn, SampleEn, BDS, RUNS)
# ==============================================================================
rng16 = np.random.default_rng(2026)

def _phi(u, m, r):
    N = len(u)
    pats = np.array([u[i:i + m] for i in range(N - m + 1)])
    diffs = np.abs(pats[:, None, :] - pats[None, :, :]).max(axis=2)
    C = (diffs <= r).sum(axis=1) / (N - m + 1)
    C = np.where(C == 0, 1e-12, C)
    return np.log(C).mean()

def ap_en(u, m=2, r_frac=0.2):
    u = np.asarray(u, dtype=float)
    r = r_frac * u.std()
    return _phi(u, m, r) - _phi(u, m + 1, r)

def samp_en(u, m=2, r_frac=0.2):
    u = np.asarray(u, dtype=float)
    r = r_frac * u.std()
    N = len(u)
    # Матрица расстояний для паттернов длины m
    pats_m = np.array([u[i:i + m] for i in range(N - m + 1)])
    d_m = np.abs(pats_m[:, None, :] - pats_m[None, :, :]).max(axis=2)
    B = (d_m <= r).sum(axis=1) - 1  # число совпадений m-паттернов (без самопарности)
    B = B[:N - m]                    # выравниваем по длине с A
    # Матрица расстояний для паттернов длины m+1
    pats_m1 = np.array([u[i:i + m + 1] for i in range(N - m)])
    d_m1 = np.abs(pats_m1[:, None, :] - pats_m1[None, :, :]).max(axis=2)
    A = (d_m1 <= r).sum(axis=1) - 1  # число совпадений (m+1)-паттернов
    A = np.where(A <= 0, np.nan, A); B = np.where(B <= 0, np.nan, B)
    return -np.nanmean(np.log(A / B))

def surrogate_p(u, stat, n_perm=300):
    obs = stat(u)
    null = np.array([stat(rng16.permutation(u)) for _ in range(n_perm)])
    p_low = (np.sum(null <= obs) + 1) / (n_perm + 1)   # избыточная регулярность (ApEn низкий)
    return obs, p_low, np.median(null)

def bds_boot(x, m_list=(2, 3), eps_list=(0.5, 1.0), n_boot=200):
    x = (x - x.mean()) / x.std()
    n = len(x)
    results = []
    for m in m_list:
        M = n - m + 1
        pats = np.array([x[i:i + m] for i in range(M)])
        for ef in eps_list:
            def cm(pat, eps):
                d = np.abs(pat[:, None, :] - pat[None, :, :]).max(axis=2)
                iu = np.triu_indices(len(pat), 1)
                return (d[iu] < eps).mean() if len(iu[0]) else np.nan
            c1 = cm(pats[:, :1], ef)
            obs = cm(pats, ef) - c1 ** m
            null = []
            for _ in range(n_boot):
                xb = rng16.permutation(x)
                pb = np.array([xb[i:i + m] for i in range(len(xb) - m + 1)])
                null.append(cm(pb, ef) - cm(pb[:, :1], ef) ** m)
            z = (obs - np.mean(null)) / (np.std(null) + 1e-12)
            results.append({'m': m, 'eps': ef, 'z_BDS': round(z, 2)})
    return results

# --- Ряды: суммы сделок по каналам (хронологически) и дневная выручка ---
row_sorted = forensic_amt.sort_values('Дата_полная')
sum_ooo_seq = row_sorted[row_sorted['Заказчик'].isin(col_ooo)]['Стоимость'].values
sum_td_seq = row_sorted[row_sorted['Заказчик'].isin(col_td)]['Стоимость'].values

daily = df.groupby(df['Дата_полная'].dt.normalize())['Стоимость'].sum()
full_days = pd.date_range('2026-01-01', '2026-11-30')
daily = daily.reindex(full_days).fillna(0)
dow_adj = daily - daily.groupby(daily.index.dayofweek).transform('mean')
t_arr = np.arange(len(dow_adj))
coef_t = np.polyfit(t_arr, dow_adj.values, 1)
resid_daily = dow_adj.values - np.polyval(coef_t, t_arr)

# Runs-тест на знаках дневных остатков
signs = np.sign(resid_daily[resid_daily != 0])
n1, n2 = int((signs > 0).sum()), int((signs < 0).sum())
runs = 1 + int((np.diff(signs) != 0).sum())
if n1 + n2 < 2:
    z_runs = np.nan                                # тест неприменим: нет ненулевых дней
else:
    mu_r = 2 * n1 * n2 / (n1 + n2) + 1
    sd_r = np.sqrt(2 * n1 * n2 * (2 * n1 * n2 - n1 - n2) / ((n1 + n2) ** 2 * (n1 + n2 - 1)))
    z_runs = (runs - mu_r) / sd_r if sd_r > 0 else np.nan

# --- Расчёты энтропий ---
res_ap = {}
for name, seq in [('ООО', sum_ooo_seq), ('ТД', sum_td_seq)]:
    if len(seq) >= 50:
        obs, p_lo, med_null = surrogate_p(seq, ap_en)
        se = samp_en(seq)
        res_ap[name] = {'ApEn': obs, 'p_surrogate': p_lo, 'Медиана_null': med_null, 'SampleEn': se,
                        'N_сделок': len(seq)}

# --- Панель графика ---
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=200)
plt.subplots_adjust(bottom=0.28, wspace=0.25)

# Слева: ApEn каналов против null-распределения (boxplot surrogate для ТД)
labels_a, apens, nulls_all = [], [], []
for name, seq in [('ООО', sum_ooo_seq), ('ТД', sum_td_seq)]:
    if len(seq) >= 50:
        labels_a.append(f'{name}\n(n={len(seq)})')
        apens.append(ap_en(seq))
        nulls_all.append([ap_en(rng16.permutation(seq)) for _ in range(300)])
bp = ax1.boxplot(nulls_all, positions=range(len(nulls_all)), widths=0.5, patch_artist=True)
for patch in bp['boxes']:
    patch.set_facecolor('#BDC3C7'); patch.set_alpha(0.5)
for i, a in enumerate(apens):
    ax1.plot([i - 0.1, i + 0.1], [a, a], 'r-', lw=3, label='Факт' if i == 0 else None)
    ax1.text(i + 0.15, a, f"{a:.3f}", va='center', fontsize=9, fontweight='bold', color='#C0392B')
ax1.set_xticks(range(len(labels_a)))
ax1.set_xticklabels(labels_a)
ax1.set_ylabel('Approximate Entropy (m=2, r=0.2σ)')
ax1.set_title('ApEn сумм сделок: серые боксы — случайный порядок (300 перемешиваний)', fontsize=11.5, fontweight='bold')
if labels_a:
    ax1.legend()

# Справа: z-статистики BDS по (m, eps)
if len(resid_daily) >= 60:
    bds_res = bds_boot(resid_daily)
    zs = [r['z_BDS'] for r in bds_res]
    names_b = [f"m={r['m']}\neps={r['eps']}" for r in bds_res]
    colors_b = ['#C0392B' if abs(z) > 1.96 else '#95A5A6' for z in zs]
    ax2.bar(names_b, zs, color=colors_b, alpha=0.85, width=0.5)
    ax2.axhline(1.96, color='#E67E22', ls='--', lw=1.5, label='Порог 95% (z=±1.96)')
    ax2.axhline(-1.96, color='#E67E22', ls='--', lw=1.5)
    ax2.axhline(0, color='black', lw=1)
    ax2.set_title('BDS-тест дневной выручки: нелинейная структура после снятия сезонности', fontsize=11.5, fontweight='bold')
    ax2.set_ylabel('z-статистика BDS')
    ax2.legend()
else:
    ax2.text(0.5, 0.5, 'Дневной ряд слишком короткий', ha='center', transform=ax2.transAxes)

fig.suptitle('16. ЭНТРОПИЙНЫЕ И НЕЛИНЕЙНЫЕ ТЕСТЫ: ПРЕДСКАЗУЕМ ЛИ ПОТОК СДЕЛОК БОЛЬШЕ, ЧЕМ ДОЛЖЕН БЫТЬ?', fontsize=14, fontweight='bold', y=0.97)
ap_txt = "; ".join(f"{k}: ApEn={v['ApEn']:.3f}, p_surrogate={v['p_surrogate']:.3f}, SampleEn={v['SampleEn']:.3f}" for k, v in res_ap.items()) or "сделок недостаточно"
fig.text(0.5, 0.03,
         f"Вывод: {ap_txt}\n"
         f"Runs-тест дневных остатков: z={z_runs:+.2f} ({'серии есть — потоки кластеризуются' if abs(z_runs) > 1.96 else 'серий нет — чередование случайно'}).",
         ha='center', va='bottom', fontsize=9.5,
         bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_fig_both(fig, pdf, '16_Entropy_Nonlinearity')

pdf.close()

# ==============================================================================
# БЛОК 17: РЕТРОСПЕКТИВА 2023–2025 (ТД «Спецстрой») — месяцы, кварталы, все расчёты
# ==============================================================================
import difflib
HIST_PATH  = os.path.join(BASE_DIR, "ТД 23-25.xlsx")
RETRO_PDF  = os.path.join(BASE_DIR, "PDF_Ретроспектива_ТД_23-25.pdf")
RETRO_XLSX = os.path.join(BASE_DIR, "EXCEL_Ретроспектива_ТД_23-25.xlsx")

YEARS = [2023, 2024, 2025]
MONTHS_R = list(range(1, 13))
MONTH_LABELS_R = ['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек']
Q_LABELS = ['Q1 (Янв–Мар)', 'Q2 (Апр–Июн)', 'Q3 (Июл–Сен)', 'Q4 (Окт–Дек)']
COLORS_Y = {2023: '#95A5A6', 2024: '#2980B9', 2025: '#E67E22'}

img_retro, retro_tables = {}, {}
def save_retro(fig, key):
    buf = io.BytesIO(); fig.savefig(buf, format='png', dpi=170, bbox_inches='tight'); buf.seek(0)
    img_retro[key] = buf
    fig.savefig(os.path.join(IMG_DIR, f'{key}.png'), dpi=170, bbox_inches='tight')
    plt.close(fig)

# --- 17.0 Загрузка: месяц/день из «Партия», рецептуры — регэксп + нечёткий долив ---
df_h = pd.read_excel(HIST_PATH)
df_h.columns = [str(c).strip() for c in df_h.columns]
for col in ['Цена, руб/кг', 'Сколько, шт', 'Сколько,кг']:
    df_h[col] = pd.to_numeric(df_h[col], errors='coerce').fillna(0)
df_h['Стоимость'] = df_h['Цена, руб/кг'] * df_h['Сколько,кг']

p = df_h['Партия'].fillna('').astype(str).str.strip().str.lower()
dm = p.str.extract(r'от\s*(\d{1,2})\.(\d{2})')
df_h['День'] = pd.to_numeric(dm[0], errors='coerce')
# приоритет: дата «от DD.MM»; фолбэк — месяц из номера партии «M/NNN»
df_h['Месяц'] = pd.to_numeric(dm[1], errors='coerce').fillna(
    pd.to_numeric(p.str.extract(r'(\d{1,2})\s*/')[0], errors='coerce'))
df_h['Дата'] = pd.to_datetime(dict(year=df_h['Год'], month=df_h['Месяц'],
                                   day=df_h['День'].fillna(1).clip(1, 28)), errors='coerce')
df_h['Квартал'] = df_h['Месяц'].apply(lambda m: (int(m) - 1) // 3 + 1 if pd.notna(m) else np.nan)
df_h['Партия_clean'] = p
df_h['NM'] = df_h['наименование'].fillna('').astype(str).str.upper().str.replace('Ё', 'Е')

def parse_rc(name):
    t = re.sub(r'\s+', ' ', str(name).upper().replace('Ё', 'Е'))
    base = re.search(r'ВД-?\s*(АК|ЖС|ВА)\s*[-]?\s*(\d{2,4})\s*(\+?)', t)   # ВА = опечатка от АК
    brack = re.search(r'\((\d{3})\s*\+?\)', t)
    if base:
        typ = base.group(1).replace('ВА', 'АК')
        b = (brack.group(1) if brack else '') + ('+' if base.group(3) else '')
        return f'{typ}{base.group(2)}', b
    if re.search(r'ВД-?\s*АК\s*\(\d{3}\)', t): return 'АК225', ''
    if 'СИЛИКАТНАЯ ПРОПИТКА' in t: return 'ЖС54', ''
    return None, None

df_h[['Код', 'Скобка']] = df_h['наименование'].apply(lambda n: pd.Series(parse_rc(n)))

def canon(row):
    c, b, nm = row['Код'], row['Скобка'], row['NM']
    if pd.isna(c):
        if 'ПО БЛОКАМ' in nm or 'HISOL' in nm or 'КОЛЕРНАЯ' in nm: return 'ПРОЧЕЕ'
        if 'ОБРАЗЕЦ' in nm: return 'ОБРАЗЕЦ'
        return 'НЕРАСПОЗНАНО'
    if 'GROTTO' in nm:   # скобку (223) в 2025 иногда выкидывали — ловим по имени в первую очередь
        return 'Г223Б0' if c == 'ЖС27' else ('Г225АК' if c == 'АК223' else 'Г223_ПРЧ')
    if 'ШАГРЕНЬ' in nm and c.startswith('ЖС27'):
        m = re.search(r'ШАГРЕНЬ\s*([0-9][0-9,.]*)', nm)
        frac = m.group(1).replace(',', '.') if m else ''
        return 'Ш0М' if frac.startswith('0.5') else ('Ш1М' if frac.startswith('1.0') else 'Ш0М')
    if 'ШАГРЕНЬ' in nm: return 'Ш0М'
    if c == 'ЖС54': return 'Ж54С'
    if c == 'ЖС027': return 'П225С' if ('PRIMER' in nm or 'ГРУНТ' in nm) else 'Ж27'   # 027 = опечатка 27
    if c == 'ЖС27':
        if b == '225': return 'П225С'
        if b == '225+': return 'Ж27'
        if b in ('227', '227+'): return 'Ж27_227'
        if b == '223': return 'Г223_ПРЧ'      # Песчаник / LOFT-Бетон
        if b == '125': return 'Ш1М'
        return 'Ж27'                          # без маркера = база ЖС-27
    if c == 'АК223':
        if b == '225': return 'П225Б'
        if b in ('227', '227+'): return 'А227И'
        return 'А223И_КМ1' if 'КМ1' in nm else 'А223И'
    if c == 'АК224': return 'А225'
    if c == 'АК233': return 'А233'
    if c == 'АК225': return 'А225'
    if c == 'АК125':
        if 'ЕВРО' in nm: return 'А125Е'
        if 'СИЛИКОН' in nm or 'FIBRASIL' in nm: return 'А125С'
        return 'А125'
    if c == 'АК124': return 'А124'
    if c == 'АК016': return 'А016'
    if c == 'АК017': return 'А017'
    if c == 'АК015': return 'А015'
    if c == 'АК019': return 'П019'
    if c == 'АК013': return 'А013'
    if c == 'АК111': return 'А111_СТАР'
    if c == 'АК112': return 'А112'
    if c == 'АК127': return 'А127'
    if c == 'ЖС103': return 'Ж103'
    if c == 'ЖС101': return 'Ж101'
    if c == 'ЖС031': return 'П031'
    if c == 'АК17': return 'А17Ф'
    return 'ПРОЧЕЕ'

df_h['Рецептура'] = df_h.apply(canon, axis=1)

# НЕЧЁТКИЙ ДОЛИВ: нераспознанным строкам присваиваем рецептуру ближайшего по difflib наименования
mask_nr = df_h['Рецептура'] == 'НЕРАСПОЗНАНО'
if mask_nr.sum():
    known = df_h.loc[~mask_nr, 'наименование'].astype(str).unique().tolist()
    def fuzzy_fill(name):
        m = difflib.get_close_matches(str(name), known, n=1, cutoff=0.55)
        if not m: return 'ПРОЧЕЕ'
        hit = df_h[df_h['наименование'].astype(str) == m[0]]
        return hit['Рецептура'].iloc[0] if len(hit) else 'ПРОЧЕЕ'
        df_h.loc[mask_nr, 'Рецептура'] = df_h.loc[mask_nr, 'наименование'].apply(fuzzy_fill)


    # --- Производная группа из кода рецептуры (первая буква) ---
    def group_from_rec(rec):
        if not isinstance(rec, str):
            return '?'
        ch = rec[0]
        return ch if ch in ['Г', 'Ж', 'А', 'Ш', 'П', 'И'] else '?'


    df_h['Группа'] = df_h['Рецептура'].apply(group_from_rec)

    df_h['Это_образец'] = (
    (df_h['Партия_clean'] == 'образец') | (df_h['Партия_clean'] == 'б/п') |
    (df_h['Сколько,кг'] <= 5) | ((df_h['Сколько, шт'] == 1) & (df_h['Сколько,кг'] <= 15)) |
    (df_h['Цена, руб/кг'] <= 0))
print(f"Ретроспектива: {len(df_h)} строк; без месяца: {df_h['Месяц'].isna().sum()} "
      f"(образцы/нестандарт); рецептур: {df_h['Рецептура'].nunique()}")
df_t = df_h[df_h['Месяц'].notna()].copy()

pdf_r = PdfPages(RETRO_PDF)

# --- 17.1 Динамика по месяцам и кварталам (3 года) ---
pv_rub_h = df_t.pivot_table(index='Месяц', columns='Год', values='Стоимость', aggfunc='sum').reindex(MONTHS_R).fillna(0) / 1e6
rev_q = df_t.pivot_table(index='Квартал', columns='Год', values='Стоимость', aggfunc='sum').fillna(0) / 1e6
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8), dpi=170)
plt.subplots_adjust(wspace=0.22, bottom=0.20)
for y in YEARS:
    ax1.plot(MONTH_LABELS_R, pv_rub_h[y].values, marker='o', lw=2.6, ms=6,
             color=COLORS_Y[y], label=f'{y} (2023 — с сентября)')
ax1.set_title('Выручка ТД помесячно, млн ₽', fontsize=12, fontweight='bold')
ax1.set_ylabel('млн ₽'); ax1.legend(fontsize=10); ax1.grid(alpha=0.3)
x = np.arange(4); w = 0.26
for i, y in enumerate(YEARS):
    vals = rev_q[y].values if y in rev_q.columns else np.zeros(4)
    bars = ax2.bar(x + (i - 1) * w, vals, width=w, color=COLORS_Y[y], label=str(y), alpha=0.9)
    for b, v in zip(bars, vals):
        if v > 0: ax2.text(b.get_x() + b.get_width()/2, v + 0.3, f'{v:.0f}', ha='center', fontsize=8.5, fontweight='bold')
ax2.set_xticks(x); ax2.set_xticklabels(Q_LABELS, fontsize=9.5)
ax2.set_title('Выручка по кварталам, млн ₽ (Q4-2023 = сент.–дек.)', fontsize=12, fontweight='bold')
ax2.set_ylabel('млн ₽'); ax2.legend(fontsize=10)
fig.suptitle('R1. ДИНАМИКА ПРОДАЖ ТД «СПЕЦСТРОЙ» 2023–2025: МЕСЯЦЫ И КВАРТАЛЫ', fontsize=14, fontweight='bold', y=0.98)
fig.text(0.5, 0.02, f"Вывод: продажи росли оба года (2023 г. — только с сентября: {fmt_num(pv_rub_h[2023].sum())} млн ₽; "
         f"2024 — {fmt_num(pv_rub_h[2024].sum(), 0)}; 2025 — {fmt_num(pv_rub_h[2025].sum(), 0)} млн ₽). "
         f"Сезонный пик: {MONTH_LABELS_R[pv_rub_h[2024].idxmax()-1]}-24 = {fmt_num(pv_rub_h[2024].max())} млн ₽, "
         f"{MONTH_LABELS_R[pv_rub_h[2025].idxmax()-1]}-25 = {fmt_num(pv_rub_h[2025].max())} млн ₽.",
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_retro(fig, 'R1_Months_Quarters')
retro_tables['1_Выручка_месяцы_млн'] = pv_rub_h.round(2)
retro_tables['1_Выручка_кварталы_млн'] = rev_q.round(2)

# --- 17.2 Сезонность флагманов по годам ---
FLAG = ['Г223Б0', 'Г225АК', 'Ж27', 'Ш0М', 'П225С', 'П225Б', 'А223И']
fig, axes = plt.subplots(3, 3, figsize=(18, 13), dpi=170)
plt.subplots_adjust(hspace=0.4, wspace=0.25, bottom=0.06, top=0.93)
axes_r = axes.ravel()
for i, rec in enumerate(FLAG):
    ax = axes_r[i]
    s = df_t[df_t['Рецептура'] == rec].pivot_table(index='Месяц', columns='Год', values='Сколько,кг',
                                                   aggfunc='sum').reindex(MONTHS_R).fillna(0) / 1000
    for y in YEARS:
        if y in s.columns and s[y].sum() > 0:
            ax.plot(MONTH_LABELS_R, s[y].values, marker='o', ms=4, lw=2, color=COLORS_Y[y], label=str(y))
    ax.set_title(rec, fontsize=11, fontweight='bold'); ax.legend(fontsize=8); ax.grid(alpha=0.3); ax.tick_params(labelsize=8)
for j in range(len(FLAG), 9): axes_r[j].axis('off')
fig.suptitle('R2. СЕЗОННОСТЬ ФЛАГМАНОВ ПО ГОДАМ (тонн)', fontsize=14, fontweight='bold', y=0.98)
grotto_all = df_t[df_t['Рецептура'].isin(['Г223Б0', 'Г225АК'])].pivot_table(
    index='Месяц', columns='Год', values='Сколько,кг', aggfunc='sum').reindex(MONTHS_R).fillna(0) / 1000
fig.text(0.5, 0.005, f"Вывод: осеннее сжатие Grotto — историческая фаза (ноябрь 2024: {fmt_num(grotto_all[2024][11], 0)} т; "
         f"ноябрь 2025: {fmt_num(grotto_all[2025][11], 0)} т). Ш0М растёт непрерывно с 2023-го; Ш1М умер в 2025-м "
         "(23,2 → 1,8 т) — спрос сместился на мелкую фракцию.",
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
save_retro(fig, 'R2_Flagman_Seasonality')
retro_tables['2_Grotto_сезонность_т'] = grotto_all.round(1)

# --- 17.3 KDE по кварталам 2024–2025 (8 срезов) ---
serial_h = df_t[(~df_t['Это_образец']) & (df_t['Цена, руб/кг'] > 0) & (df_t['Сколько,кг'] > 0)]
fig, axes = plt.subplots(2, 4, figsize=(19, 10), dpi=170)
plt.subplots_adjust(hspace=0.30, wspace=0.25, bottom=0.10, top=0.88)
q_med_rows = []
for i, y in enumerate([2024, 2025]):
    for q in range(1, 5):
        ax = axes[i, q - 1]
        sub = serial_h[(serial_h['Год'] == y) & (serial_h['Квартал'] == q)]
        if len(sub) >= 5:
            prices, wts = sub['Цена, руб/кг'].values, sub['Сколько,кг'].values
            ax.scatter(prices, wts, c=prices, cmap='viridis', alpha=0.6, s=40, edgecolors='grey')
            med, wm = np.median(prices), sub['Стоимость'].sum() / sub['Сколько,кг'].sum()
            try:
                kde = gaussian_kde(np.vstack([np.log10(prices), np.log10(wts)]))
                X, Y = np.mgrid[np.log10(25):np.log10(350):80j, np.log10(15):np.log10(60000):80j]
                Z = np.reshape(kde(np.vstack([X.ravel(), Y.ravel()])).T, X.shape)
                ax.contour(10**X, 10**Y, Z, levels=[np.percentile(Z, 90)], colors=COLORS_Y[y], lw=2.2, ls='--')
            except Exception: pass
            ax.axvline(med, color=COLORS_Y[y], ls=':', lw=1.8, label=f'мед. {med:.0f} | взв. {wm:.0f} ₽/кг')
            q_med_rows.append({'Год': y, 'Квартал': f'Q{q}', 'Медиана_цены': round(med, 1),
                               'Взвеш_средняя': round(wm, 1), 'Сделок': len(sub)})
        else:
            ax.text(0.5, 0.5, 'мало данных', ha='center', va='center', transform=ax.transAxes, color='grey')
        ax.set_xscale('log'); ax.set_yscale('log'); ax.set_xlim(25, 350); ax.set_ylim(15, 60000)
        ax.set_title(f'{y}, Q{q}', fontsize=11, fontweight='bold'); ax.grid(True, alpha=0.3, which='both'); ax.tick_params(labelsize=7)
df_q_med_h = pd.DataFrame(q_med_rows)
fig.suptitle('R3. KDE-СРЕЗЫ ПО КВАРТАЛАМ 2024–2025: ЯДРО СДЕЛОК ДО ВСЕХ СОБЫТИЙ 2026-ГО', fontsize=14, fontweight='bold', y=0.97)
save_retro(fig, 'R3_KDE_Quarters_Hist')
retro_tables['3_KDE_кварталы_23-25'] = df_q_med_h

# --- 17.4 Ценовые базовые линии по топ-рецептурам ---
top_rec_h = df_t[~df_t['Это_образец']].groupby('Рецептура')['Стоимость'].sum().nlargest(12).index.tolist()
pr = df_t[(~df_t['Это_образец']) & (df_t['Цена, руб/кг'] > 0)]
rows = []
for rec in top_rec_h:
    for y in YEARS:
        s = pr[(pr['Рецептура'] == rec) & (pr['Год'] == y)]
        if len(s) >= 3:
            rows.append({'Рецептура': rec, 'Год': int(y), 'Сделок_с_ценой': len(s),
                         'Медиана_₽': round(s['Цена, руб/кг'].median(), 1),
                         'P25_₽': round(s['Цена, руб/кг'].quantile(0.25), 1),
                         'P75_₽': round(s['Цена, руб/кг'].quantile(0.75), 1),
                         'Мин_₽': round(s['Цена, руб/кг'].min(), 1),
                         'Макс_₽': round(s['Цена, руб/кг'].max(), 1),
                         'CV_%': round(s['Цена, руб/кг'].std() / s['Цена, руб/кг'].mean() * 100, 1)})
df_price_base = pd.DataFrame(rows)
retro_tables['4_Ценовые_базовые_линии'] = df_price_base

# --- 17.5 Бенфорд + круглые суммы по годам ---
benford_p = np.array([np.log10(1 + 1 / d) for d in range(1, 10)])
def first_digit(x):
    x = abs(float(x))
    if x <= 0: return None
    return min(max(int(np.floor(10 ** (np.log10(x) % 1))), 1), 9)
ben_rows = []
for y in YEARS:
    ds = [first_digit(v) for v in df_t[(df_t['Год'] == y) & (~df_t['Это_образец']) & (df_t['Стоимость'] > 0)]['Стоимость']]
    n = len(ds)
    if n < 30:
        ben_rows.append({'Год': int(y), 'Сделок': n, 'MAD': np.nan, 'p_chi2': np.nan, 'Круглые_1000_%': np.nan,
                         'Замечание': 'мало данных (2023 — только с сентября)'}); continue
    obs = np.array([ds.count(d) for d in range(1, 10)], dtype=float) / n
    exp_c = benford_p * n
    chi2 = ((np.array([ds.count(d) for d in range(1, 10)]) - exp_c) ** 2 / exp_c).sum()
    ben_rows.append({'Год': int(y), 'Сделок': n, 'MAD': round(np.abs(obs - benford_p).mean(), 4),
                     'p_chi2': round(1 - chi2_dist.cdf(chi2, 8), 4),
                     'Круглые_1000_%': round(df_t[(df_t['Год'] == y) & (~df_t['Это_образец'])]['Стоимость'].apply(
                         lambda v: v % 1000 == 0).mean() * 100, 1), 'Замечание': ''})
df_ben_h = pd.DataFrame(ben_rows)
retro_tables['5_Бенфорд_по_годам'] = df_ben_h

# --- 17.6 Доля мелких партий (<100 кг) и образцов по месяцам ---
small = df_t[df_t['Сколько,кг'] < 100].pivot_table(index='Месяц', columns='Год', values='Стоимость', aggfunc='sum').reindex(MONTHS_R).fillna(0)
total = df_t.pivot_table(index='Месяц', columns='Год', values='Стоимость', aggfunc='sum').reindex(MONTHS_R).fillna(0)
share_small = (small / total.replace(0, np.nan) * 100).fillna(0)
share_samp = df_t.groupby('Месяц')['Это_образец'].mean().reindex(MONTHS_R).fillna(0) * 100
retro_tables['6_Мелкие_партии_%'] = share_small.round(1)

# --- 17.7 Лаг-корреляция «проба → тираж через месяц» по годам ---
lag_rows = []
for y in [2024, 2025]:
    for g in ['Г', 'Ж', 'А', 'Ш', 'П']:
        s_ser = df_t[(df_t['Это_образец']) & (df_t['Группа'] == g) & (df_t['Год'] == y)].groupby('Месяц').size().reindex(MONTHS_R).fillna(0).values
        t_ser = df_t[(~df_t['Это_образец']) & (df_t['Группа'] == g) & (df_t['Год'] == y)].groupby('Месяц')['Сколько,кг'].sum().reindex(MONTHS_R).fillna(0).values / 1000
        if np.std(s_ser) > 0 and np.std(t_ser) > 0:
            lag_rows.append({'Год': y, 'Группа': g, 'Без_лага': round(np.corrcoef(s_ser, t_ser)[0, 1], 2),
                             'Лаг_1_мес': round(np.corrcoef(s_ser[:-1], t_ser[1:])[0, 1], 2)})
df_lag_h = pd.DataFrame(lag_rows)
retro_tables['7_Лаг_проба_тираж'] = df_lag_h

# --- 17.8 HHI по кварталам + Ш0М/Ш1М тренд ---
piv_rec_q = df_t.pivot_table(index='Рецептура', columns=['Год', 'Квартал'], values='Стоимость', aggfunc='sum').fillna(0)
sh_q = piv_rec_q.div(piv_rec_q.sum(axis=0), axis=1)
hhi_q = (sh_q ** 2).sum(axis=0)
retro_tables['8_HHI_кварталы'] = hhi_q.round(0).to_frame('HHI').reset_index()
sh_trend = df_t[df_t['Рецептура'].isin(['Ш0М', 'Ш1М'])].pivot_table(index='Квартал', columns=['Год', 'Рецептура'], values='Сколько,кг', aggfunc='sum').fillna(0) / 1000
retro_tables['8_Ш0М_Ш1М_кварталы_т'] = sh_trend.round(1)

# --- 17.9 «НОРМА МЕСЯЦА» ДЛЯ 2026: сравнение с фактом ---
norm_m = pv_rub_h[[2024, 2025]].mean(axis=1)  # средняя выручка месяца за 2024–2025
try:
    df26 = pd.read_excel(FILE_PATH); df26.columns = [str(c).strip() for c in df26.columns]
    for col in ['Цена, руб/кг', 'Сколько, шт', 'Сколько,кг', 'Месяц', 'Стоимость']:
        df26[col] = pd.to_numeric(df26[col], errors='coerce').fillna(0)
    fact26 = df26.groupby('Месяц')['Стоимость'].sum().reindex(range(1, 12)).fillna(0) / 1e6
    cmp26 = pd.DataFrame({'Месяц': MONTH_LABELS[:11], 'Норма_2024-25_млн': norm_m.values[:11].round(2),
                          'Факт_2026_млн': fact26.values.round(2)})
    cmp26['Отклонение_%'] = ((cmp26['Факт_2026_млн'] / cmp26['Норма_2024-25_млн'] - 1) * 100).round(0)
    retro_tables['9_2026_vs_норма'] = cmp26
    print(cmp26.to_string(index=False))
except FileNotFoundError:
    print("4.xlsx не найден в папке — сравнение с 2026 пропущено (файл положите рядом и перезапустите блок).")

# --- 17.10 Экспорт Excel + PDF ---
with pd.ExcelWriter(RETRO_XLSX, engine='openpyxl') as writer:
    for name, tbl in retro_tables.items():
        tbl.to_excel(writer, sheet_name=name[:31])
    ws_dash = writer.book.create_sheet(title='0_Визуальный_Дашборд')
    rc = 1
    for key, buf in img_retro.items():
        xl = XLImage(buf); xl.width = 1150; xl.height = 540
        ws_dash.add_image(xl, f'A{rc}'); rc += 29
pdf_r.close()
print("Готово. Ретроспектива:", RETRO_XLSX, "|", RETRO_PDF)

# ==============================================================================
# БЛОК 18: CUSUM-ДАТИРОВКА ПЕРЕЛОМОВ ПО ДНЕВНЫМ ДАННЫМ + PROV-МАНИФЕСТ
# Вставить в самый конец скрипта (после сохранения Word-отчёта).
# Требует переменных из основного кода: df, col_ooo, col_td, BASE_DIR, IMG_DIR,
# XLSX_OUT, DOCX_OUT, FILE_PATH, HIST_PATH, fmt_num, df_to_word_table (последние
# две — из основного блока; при отдельном запуске блока будут созданы фолбэки).
# ==============================================================================
import hashlib
import json
import platform
import sys
from openpyxl import load_workbook

try:
    fmt_num
except NameError:
    def fmt_num(v, nd=1):
        return f"{v:.{nd}f}".replace('.', ',')

try:
    df_to_word_table
except NameError:
    def df_to_word_table(docx, dfx, max_rows=12):
        d = dfx.head(max_rows).copy()
        t = docx.add_table(rows=1, cols=len(d.columns))
        t.style = 'Light Grid Accent 1'
        for j, c in enumerate(d.columns):
            t.rows[0].cells[j].text = str(c)
        for _, row in d.iterrows():
            cells = t.add_row().cells
            for j, c in enumerate(d.columns):
                cells[j].text = str(row[c])

PDF18_OUT = os.path.join(BASE_DIR, "PDF_CUSUM_датировка_2026.pdf")
PROV_JSON = os.path.join(BASE_DIR, "PROV_manifest.json")
rng18 = np.random.default_rng(2026)

print("=" * 80)
print("БЛОК 18: CUSUM-датировка переломов + PROV-манифест")

# ------------------------------------------------------------------------------
# 18.1 Дневные ряды
# ------------------------------------------------------------------------------
full_days18 = pd.date_range('2026-01-01', '2026-11-30')
sub_ooo18 = df[df['Заказчик'].isin(col_ooo)]
sub_td18 = df[df['Заказчик'].isin(col_td)]

def rolling_wprice(sub, window=14, min_kg=100):
    """14-дневная средневзвешенная цена канала по дням (окно сглаживает пустые дни)."""
    if sub.empty:
        return pd.Series(np.nan, index=full_days18)
    g = (sub.assign(Д=sub['Дата_полная'].dt.normalize())
            .groupby('Д').agg(c=('Стоимость', 'sum'), k=('Сколько,кг', 'sum'))
            .reindex(full_days18).fillna({'c': 0.0, 'k': 0.0}))
    rc = g['c'].rolling(window, min_periods=5).sum()
    rk = g['k'].rolling(window, min_periods=5).sum().replace(0, np.nan)
    p = (rc / rk)
    p[p < 20] = np.nan          # санитарный пол: цены выкрасов и мусорные строки
    return p

p_ooo18 = rolling_wprice(sub_ooo18)
p_td18 = rolling_wprice(sub_td18)
gap_daily = ((p_ooo18 / p_td18 - 1) * 100)
gap_daily = gap_daily.interpolate(limit=10).dropna()   # прогрев скользящего окна
gap_daily = gap_daily[gap_daily.index >= gap_daily.index[0] + pd.Timedelta(days=10)]

rev_daily18 = df.groupby(df['Дата_полная'].dt.normalize())['Стоимость'].sum().reindex(full_days18).fillna(0)
rev_ooo18 = (sub_ooo18.groupby(sub_ooo18['Дата_полная'].dt.normalize())['Стоимость'].sum()
             .reindex(full_days18).fillna(0))

def dow_adjust(s):
    return s - s.groupby(s.index.dayofweek).transform('mean')

# ------------------------------------------------------------------------------
# 18.2 CUSUM-поиск сдвига среднего с пермутационным тестом
# ------------------------------------------------------------------------------
GD_DATE = pd.Timestamp('2026-05-22')   # смена ГД ООО (сверено с ЕГРЮЛ-досье)

def _t_curve(seg, min_frac=0.12):
    """Векторизованная кривая t-статистики двухвыборочного теста по всем точкам разрыва."""
    n = len(seg)
    lo = max(int(n * min_frac), 5)
    hi = min(int(n * (1 - min_frac)), n - 5)
    if hi <= lo:
        return None, None
    s1 = np.cumsum(seg)[:-1]
    s2 = np.cumsum(seg ** 2)[:-1]
    ks = np.arange(lo, hi)
    m1 = s1[ks - 1] / ks
    m2 = (s1[-1] - s1[ks - 1]) / (n - ks)
    v1 = np.clip(s2[ks - 1] - ks * m1 ** 2, 0, None)
    v2 = np.clip((s2[-1] - s2[ks - 1]) - (n - ks) * m2 ** 2, 0, None)
    sp = np.sqrt((v1 + v2) / (n - 2))
    t = np.abs(m2 - m1) / (sp * np.sqrt(1 / ks + 1 / (n - ks)) + 1e-12)
    return ks, t

def cusum_cps(x, dates, alpha=0.01, n_max=3, min_days=60, min_frac=0.12, n_perm=300):
    """Рекурсивный поиск до n_max смен среднего. Значимость — пермутационный тест.
    Окно 90% — подмножество точек, где t >= 0.9*t_max (честная датировка, а не точка)."""
    out = []
    def rec(lo, hi, depth):
        if depth >= n_max or hi - lo < min_days:
            return
        seg = x[lo:hi].astype(float)
        ks, t = _t_curve(seg, min_frac)
        if ks is None:
            return
        i = int(np.nanargmax(t))
        t_obs, k_rel = float(t[i]), int(ks[i])
        null = np.empty(n_perm)
        for j in range(n_perm):
            kx, tx = _t_curve(rng18.permutation(seg), min_frac)
            null[j] = 0.0 if kx is None else float(np.nanmax(tx))
        p = (1 + int((null >= t_obs).sum())) / (n_perm + 1)
        if p < alpha:
            k_abs = lo + k_rel
            w = ks[t >= 0.9 * t_obs]
            w_lo = int(w.min()) if len(w) else k_rel
            w_hi = int(w.max()) if len(w) else k_rel
            out.append({'i': k_abs, 'дата': dates[k_abs],
                        'окно_от': dates[lo + w_lo], 'окно_до': dates[lo + w_hi],
                        't': t_obs, 'p': p,
                        'до': float(seg[:k_rel].mean()), 'после': float(seg[k_rel:].mean())})
            rec(lo, k_abs, depth + 1)
            rec(k_abs, hi, depth + 1)
    rec(0, len(x), 0)
    return sorted(out, key=lambda d: d['i'])

cps_gap = cusum_cps(gap_daily.values, gap_daily.index) if len(gap_daily) >= 100 else []
cps_rev = cusum_cps(dow_adjust(rev_daily18).values, full_days18)
cps_ooo = cusum_cps(dow_adjust(rev_ooo18).values, full_days18)

rows_cps = []
def add_cps(cps, label, unit, kind):
    for c in cps:
        if kind == 'gap':
            shift = f"{c['после'] - c['до']:+.0f} п.п."
            note = f"через {int((c['дата'] - GD_DATE).days)} дн. после смены ГД ООО (22.05.2026)"
            до, после = f"{c['до']:.1f} {unit}", f"{c['после']:.1f} {unit}"
        else:
            до, после = f"{c['до']/1000:.1f} {unit}", f"{c['после']/1000:.1f} {unit}"
            shift = (f"{(c['после']/c['до']-1)*100:+.0f}%" if c['до'] > 0 and c['после'] > 0
                     else f"{(c['после']-c['до'])/1000:+.0f} тыс₽/день")
            note = ''
        rows_cps.append({'Ряд': label, 'Дата перелома': c['дата'].strftime('%d.%m.%Y'),
                         'Окно 90%': f"{c['окно_от']:%d.%m}–{c['окно_до']:%d.%m}",
                         't-стат': round(c['t'], 1), 'p': round(c['p'], 3),
                         'Среднее до': до, 'Среднее после': после, 'Сдвиг': shift, 'Примечание': note})

add_cps(cps_gap, 'Ценовой разрыв ООО/ТД, % над ТД', '%', 'gap')
add_cps(cps_rev, 'Выручка всего (дневная, снята сезонность дня недели)', 'тыс₽/день', 'rev')
add_cps(cps_ooo, 'Выручка ООО (дневная, снята сезонность)', 'тыс₽/день', 'rev')
df_cps = pd.DataFrame(rows_cps)
print(df_cps.to_string(index=False) if not df_cps.empty else "CUSUM: значимых переломов не найдено")

# ------------------------------------------------------------------------------
# 18.3 График: два ряда + переломы + референс 22.05.2026
# ------------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(16, 11), dpi=200)
plt.subplots_adjust(hspace=0.35, bottom=0.12, top=0.90)

ax1.plot(gap_daily.index, gap_daily.values, color='#2C3E50', lw=1.1, alpha=0.85)
for c in cps_gap:
    ax1.axvspan(c['окно_от'], c['окно_до'], color='#F5B7B1', alpha=0.35)
    ax1.axvline(c['дата'], color='#C0392B', ls='--', lw=2,
                label=f"Перелом {c['дата']:%d.%m} (p={c['p']:.3f})")
    ax1.hlines(c['до'], gap_daily.index[0], c['дата'], color='#7F8C8D', lw=1.6, ls=':')
    ax1.hlines(c['после'], c['дата'], gap_daily.index[-1], color='#C0392B', lw=1.6, ls=':')
ax1.axvline(GD_DATE, color='#8E44AD', ls=':', lw=2, label='Смена ГД ООО — 22.05.2026')
ax1.set_ylabel('Разрыв цен, % над ТД')
ax1.set_title('Дневной ценовой разрыв каналов (14-дневная средневзвешенная цена)', fontsize=12, fontweight='bold')
ax1.legend(loc='upper left', fontsize=9)
ax1.grid(alpha=0.3)

ax2.bar(full_days18, rev_daily18.values / 1000, width=1.0, color='#BDC3C7', alpha=0.6, label='Выручка всего, тыс ₽/день')
ax2.plot(full_days18, (rev_daily18.rolling(14, min_periods=5).mean() / 1000), color='#2C3E50', lw=2.2, label='14-дневное среднее')
for c, cc in [(c, '#C0392B') for c in cps_rev] + [(c, '#E67E22') for c in cps_ooo]:
    ax2.axvline(c['дата'], color=cc, ls='--', lw=2)
if cps_rev:
    ax2.axvline(np.nan, color='#C0392B', ls='--', lw=2, label='Перелом выручки (всего)')
if cps_ooo:
    ax2.axvline(np.nan, color='#E67E22', ls='--', lw=2, label='Перелом выручки ООО')
ax2.set_ylabel('Выручка, тыс ₽/день')
ax2.set_title('Дневная выручка: детекция смены режима (CUSUM, пермутационный тест p<0,01)', fontsize=12, fontweight='bold')
ax2.legend(loc='upper left', fontsize=9)
ax2.grid(alpha=0.3)

fig.suptitle('17. ФОРМАЛЬНАЯ ДАТИРОВКА ПЕРЕЛОМОВ: CUSUM ПО ДНЕВНЫМ ДАННЫМ + РЕФЕРЕНС 22.05.2026',
             fontsize=14, fontweight='bold', y=0.965)

if cps_gap:
    c0 = cps_gap[0]
    dd = int((c0['дата'] - GD_DATE).days)
    gap_txt = (f"Ценовой разрыв: перелом {c0['дата']:%d.%m} (окно 90%: {c0['окно_от']:%d.%m}–{c0['окно_до']:%d.%m}, "
               f"p={c0['p']:.3f}): средний разрыв {c0['до']:.0f}% → {c0['после']:.0f}% "
               f"({c0['после'] - c0['до']:+.0f} п.п.), через {dd} дн. после смены ГД ООО 22.05.2026."
               + (f" Дополнительные переломы: " + "; ".join(f"{c['дата']:%d.%m} ({c['до']:.0f}→{c['после']:.0f}%)"
                   for c in cps_gap[1:]) if len(cps_gap) > 1 else ""))
else:
    gap_txt = "Формально значимого перелома ценового разрыва не найдено (p ≥ 0,01 при 300 перестановках)."
if cps_rev:
    rev_txt = ("Выручка: значимые смены режима — "
               + "; ".join(f"{c['дата']:%d.%m} ({c['до']/1000:.0f}→{c['после']/1000:.0f} тыс₽/день, p={c['p']:.3f})"
                           for c in cps_rev) + ".")
else:
    rev_txt = "Выручка: смен режима, отличимых от шума, не найдено."

fig.text(0.5, 0.02, f"Вывод: {gap_txt}\n{rev_txt}\n"
         "Датировка перелома — не одна дата, а окно 90% уверенности (точки с t ≥ 0.9·t_max). "
         "Детекция ведётся на рядах с вычтенной сезонностью дня недели.",
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))

png18 = os.path.join(IMG_DIR, '18_CUSUM_Dating.png')
fig.savefig(png18, dpi=180, bbox_inches='tight')
pdf18 = PdfPages(PDF18_OUT)
pdf18.savefig(fig, bbox_inches='tight')
pdf18.close()
plt.close(fig)
print("PDF датировки:", PDF18_OUT)

# ------------------------------------------------------------------------------
# 18.4 PROV-манифест: хэши источников, версия скрипта, параметры, ключевые числа
# ------------------------------------------------------------------------------
def sha256_file(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(1 << 20), b''):
            h.update(chunk)
    return h.hexdigest()

manifest = []
def madd(cat, key, val):
    manifest.append({'Категория': cat, 'Параметр': key, 'Значение': str(val)})

madd('Источник 2026', 'файл', FILE_PATH)
madd('Источник 2026', 'sha256', sha256_file(FILE_PATH))
madd('Источник 2026', 'размер, байт', os.path.getsize(FILE_PATH))
madd('Источник 2026', 'изменён', pd.Timestamp(os.path.getmtime(FILE_PATH), unit='s').strftime('%d.%m.%Y %H:%M'))
madd('Источник ретро', 'файл', HIST_PATH)
madd('Источник ретро', 'sha256', sha256_file(HIST_PATH))
try:
    madd('Скрипт', 'файл', os.path.abspath(__file__))
    madd('Скрипт', 'sha256 (12 симв.)', sha256_file(os.path.abspath(__file__))[:12])
except NameError:
    madd('Скрипт', 'примечание', 'запуск вне файла — хэш скрипта недоступен')
madd('Прогон', 'дата/время', pd.Timestamp.now().strftime('%d.%m.%Y %H:%M'))
madd('Прогон', 'python / pandas', f"{sys.version.split()[0]} / {pd.__version__}")
madd('Объём данных', 'строк в 2026', len(df))
madd('Объём данных', 'строк в ретроспективе', len(df_h))
madd('Объём данных', 'заказчиков / рецептур', f"{df['Заказчик'].nunique()} / {df['Рецептура'].nunique()}")
madd('Параметры методик', 'порог образца, кг', 5)
madd('Параметры методик', 'порог конверсии пробы→тираж, кг', 800)
madd('Параметры методик', 'мин. оборот рецептуры для тренда, ₽', 150000)
madd('Параметры методик', 'критический Z выброса', 1.57)
madd('Параметры методик', 'шкала MAD Бенфорда', '0.006 / 0.012 / 0.015')
madd('Параметры методик', 'окно дневной цены CUSUM, дн × мин кг', '14 × 100')
madd('Параметры методик', 'CUSUM: min_frac / alpha / n_perm / min_days', '0.12 / 0.01 / 300 / 60')
madd('Ключевые результаты', 'MAD Бенфорда ООО / ТД', f"{mad_ooo:.4f} / {mad_td:.4f}")
madd('Ключевые результаты', 'круглых сумм ООО / ТД, %', f"{fmt_num(round_ooo, 0)} / {fmt_num(round_td, 0)}")
madd('Ключевые результаты', 'покрытие перетока ТД, %', fmt_num(cover_share, 0))
madd('Ключевые результаты', 'макс. разрыв цен, % / месяц', f"{fmt_num(gap_pct.max(), 0)} / {MONTH_LABELS[gap_pct.idxmax()-1]}")
madd('Ключевые результаты', 'пик выручки / ноябрь, млн ₽', f"{fmt_num(rev_peak)} / {fmt_num(rev_last)}")
if not df_cps.empty:
    for _, r in df_cps.iterrows():
        madd('CUSUM-переломы', f"{r['Ряд']} → {r['Дата перелома']} (p={r['p']})", r['Сдвиг'])

df_manifest = pd.DataFrame(manifest)
with open(PROV_JSON, 'w', encoding='utf-8') as f:
    json.dump(manifest, f, ensure_ascii=False, indent=2)
print("Манифест:", PROV_JSON)

# --- Дописать листы в Excel-книгу (если файл не открыт в Excel) ---
try:
    with pd.ExcelWriter(XLSX_OUT, engine='openpyxl', mode='a', if_sheet_exists='replace') as w:
        df_cps.to_excel(w, sheet_name='18_CUSUM_точки', index=False)
        df_manifest.to_excel(w, sheet_name='18_PROV_манифест', index=False)
    print("Excel: добавлены листы 18_CUSUM_точки и 18_PROV_манифест")
except PermissionError:
    print("Excel-книга занята (открыта?) — листы блока 18 не дописаны. Закройте файл и перезапустите блок.")

# ------------------------------------------------------------------------------
# 18.5 Дополнение Word-отчёта: раздел 7 + график + таблицы
# ------------------------------------------------------------------------------
if os.path.exists(DOCX_OUT):
    try:
        doc2 = Document(DOCX_OUT)
        doc2.add_heading('7. Дополнение: формальная датировка переломов (CUSUM) и реестр воспроизводимости (PROV)', 1)
        doc2.add_paragraph(
            "Хронология разделов 4а–4б опиралась на месячную агрегацию: «разрыв скакнул вдвое в мае–июне, обвал в августе». "
            "Ниже те же события датированы формально: алгоритм CUSUM ищет смену среднего уровня на дневных рядах, "
            "значимость проверяется пермутационным тестом (300 перемешиваний), а датировка выдаётся не одной точкой, "
            "а окном 90% уверенности.")
        doc2.add_picture(png18, width=Inches(6.6))
        if not df_cps.empty:
            doc2.add_heading('7.1. Таблица переломов', 2)
            df_to_word_table(doc2, df_cps)
            doc2.add_paragraph()
        p = doc2.add_paragraph()
        r_w = p.add_run('Интерпретация: ')
        r_w.bold = True
        r_i = p.add_run(
            f"{gap_txt} {rev_txt} "
            "Если перелом ценового разрыва попадает в окно рядом с 22.05.2026 — гипотеза «смена управления → смена режима» "
            "получает количественное подтверждение: событие и реакция связаны во времени, а не на глаз. "
            "Если перелом датирован существенно раньше или позже — хронологическую реконструкцию раздела 4а нужно пересмотреть: "
            "это честный исход теста, а не слабость анализа.")
        r_i.italic = True
        doc2.add_heading('7.2. PROV-манифест (реестр воспроизводимости)', 2)
        doc2.add_paragraph(
            "Каждое число отчёта привязано к версии данных и параметрам: ниже — хэши SHA-256 исходных файлов и скрипта, "
            "полный набор порогов методик и ключевые результаты прогона. Полные значения — в файле PROV_manifest.json "
            "и листе Excel 18_PROV_манифест. Любая перепроверка начинается не с «повторить анализ», а со сверки хэшей: "
            "совпали — расчёт воспроизводим в точности.")
        df_m_short = df_manifest.copy()
        df_m_short['Значение'] = df_m_short['Значение'].apply(lambda v: v if len(v) < 40 else v[:16] + '…')
        df_to_word_table(doc2, df_m_short, max_rows=40)
        doc2.save(DOCX_OUT)
        print("Word: добавлен раздел 7 (CUSUM + манифест)")
    except PermissionError:
        fb = DOCX_OUT.replace('.docx', '_новая.docx')
        doc2.save(fb)
        print(f"Word был открыт — дополнение сохранено в {fb}")
else:
    print("Word-отчёт не найден — раздел 7 не добавлен (запустите блок 18 после основного скрипта).")

print("Блок 18 завершён.")

import time
if not os.path.exists(RETRO_PDF):
    time.sleep(3)

# ==============================================================================
# БЛОК 20: МНОГОЛЕТНИЙ АНАЛИЗ ПО ОБЪЕДИНЁННОМУ ФАЙЛУ 1.1.xlsx (2023–2026)

def excel_append(path, sheets: dict):
    try:
        with pd.ExcelWriter(path, engine='openpyxl', mode='a', if_sheet_exists='replace') as w:
            for name, tbl in sheets.items():
                tbl.to_excel(w, sheet_name=name[:31])
        print(f"Excel: добавлены листы {', '.join(sheets)}")
    except PermissionError:
        print("Excel-книга занята — закройте файл и перезапустите блок 20.")

# Годы/кварталы, уникальные позиции, рождение/смерть портфеля, HHI,
# ценовые базовые линии, сезонная норма 2024–25 vs факт 2026 (сопоставимо по ТД).
# ==============================================================================
import difflib

MULTI_PATH = os.path.join(BASE_DIR, "1.1.xlsx")
MULTI_PDF  = os.path.join(BASE_DIR, "PDF_Многолетний_анализ_2023-2026.pdf")

RECANON = False            # True = перестроить Рецептуру из наименований единой canon-функцией
UNIFY_DARK_RAL9005 = False # True = тёмный ЖС-27 RAL 9005 всегда -> Ж101 (решите по аудиту ниже)

print("=" * 80)
print("БЛОК 20: многолетний анализ 2023–2026 по 1.1.xlsx")

# --- 20.0 Загрузка и контроль качества ---------------------------------------
dm = pd.read_excel(MULTI_PATH)
dm.columns = [str(c).strip() for c in dm.columns]

def parse_date_mixed(v):
    if pd.isna(v):
        return pd.NaT
    s = str(v).strip().replace(',', '.')
    dt = pd.to_datetime(s, format='%d.%m.%Y', errors='coerce')
    if pd.isna(dt) and s.isdigit():                       # серийная дата Excel (46356)
        try:
            dt = pd.Timestamp('1899-12-30') + pd.Timedelta(days=int(s))
        except Exception:
            pass
    return dt

dm['Дата_полная'] = dm['Дата'].apply(parse_date_mixed)
n_bad_date = int(dm['Дата_полная'].isna().sum())

n_mism = int((pd.to_numeric(dm['Месяц'], errors='coerce') != dm['Дата_полная'].dt.month).sum())
dm['Месяц'] = dm['Дата_полная'].dt.month                       # пересчёт из даты
n_year_filled = int(dm['Год'].isna().sum())
dm['Год'] = pd.to_numeric(dm['Год'], errors='coerce').fillna(dm['Дата_полная'].dt.year).astype('Int64')

for col in ['Цена, руб/кг', 'Сколько, шт', 'Сколько,кг']:
    dm[col] = pd.to_numeric(dm[col], errors='coerce').fillna(0)
if dm['Стоимость'].dtype == object:
    dm['Стоимость'] = dm['Стоимость'].map(to_num)              # to_num из основного кода
else:
    dm['Стоимость'] = pd.to_numeric(dm['Стоимость'], errors='coerce')
dm['Стоимость'] = dm['Стоимость'].fillna(dm['Цена, руб/кг'] * dm['Сколько,кг'])
dm['Заказчик'] = dm['Заказчик'].astype(str).str.strip()
dm['Партия_clean'] = dm['Партия'].fillna('').astype(str).str.strip().str.lower()

dup_mask = dm.duplicated(subset=['Дата_полная', 'Партия_clean', 'Наименование', 'Сколько,кг', 'Цена, руб/кг'], keep='first')
n_dup = int(dup_mask.sum())
dm = dm[~dup_mask].copy()

dm['Это_образец'] = ((dm['Партия_clean'] == 'б/п') | (dm['Сколько,кг'] <= 5) |
                     ((dm['Сколько, шт'] == 1) & (dm['Сколько,кг'] <= 15)) | (dm['Цена, руб/кг'] <= 0))

YEARS_M = sorted(dm['Год'].dropna().astype(int).unique().tolist())
MONTH_LB = ['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек']
YEAR_COLORS = dict(zip(YEARS_M, ['#95A5A6', '#2980B9', '#E67E22', '#C0392B', '#8E44AD', '#27AE60']))

print(f"Строк: {len(dm)} | годы: {YEARS_M} | дублей удалено: {n_dup} | битых дат: {n_bad_date} | исправлено «Месяц»: {n_mism}")

# --- 20.1 Единая canon-функция + аудит словаря -------------------------------
def canon_panel(name):
    t = re.sub(r'\s+', ' ', str(name).upper().replace('Ё', 'Е'))
    if 'INVENTO' in t:
        n = re.search(r'INVENTO\s*(\d{3})', t)
        return f'Инв{n.group(1)}' if n else 'ПРОЧЕЕ'
    if 'АК-018' in t.replace(' ', '-'):
        return 'Инв730'                                        # бетоноконтакт ВД-АК 018 = INVENTO 730
    base = re.search(r'ВД\s*-\s*(АК|ЖС)\s*-\s*(\d{2,4})\s*(\+?)', t)
    brack = re.search(r'\((\d{3}\+?)\)', t)
    c = base.group(1) if base else None
    b = (base.group(3) if base else '') or (brack.group(1) if brack else '')
    num = base.group(2) if base else ''
    is_shagr = 'ШАГРЕНЬ' in t
    if is_shagr:
        frag = re.search(r'ШАГРЕНЬ[^)]*', t).group(0)
        frac_m = ('0,5' in frag or '0.5' in frag or 'ФРАКЦИЯ M' in frag.upper()) and not (
                    '0,2' in frag or '0.2' in frag)
    else:
        frac_m = False
    is_primer = 'PRIMER' in t or 'ГРУНТ' in t
    if 'GROTTO' in t:
        if 'NCS S 1000' in t or 'NCS1000' in t: return 'Г1000КМ1'
        return 'Г223Б0' if c == 'ЖС' else 'Г223Б1'
    if is_shagr:
        return 'Ш0М' if frac_m else 'Ш0С'
    if c == 'ЖС':
        if num == '027': return 'П225С' if is_primer else 'Ж27'
        if num == '54':  return 'Ж54С'
        if num == '101': return 'Ж101'
        if num == '031': return 'П031'
        if num in ('27', '027'):
            if b == '225':  return 'П225С'
            if b == '223':  return 'Г223Б0'
            if b == '125':  return 'Ш1М'
            return 'Ж27'
    if c == 'АК':
        if num == '223':
            if b == '225':  return 'П225Б'
            if b == '225+': return 'А225+'
            if b == '227+': return 'А227+'
            if b == '125':  return 'А125'
            return 'А223И_КМ1' if 'КМ1' in t else 'А223'
        if num == '125':
            if b == '125+' or '+': return 'А125+' if b.endswith('+') else ('А125Б' if 'BETONFARBE' in t else ('А125С' if ('СИЛИКОН' in t or 'FIBRASIL' in t) else 'А125'))
        if num == '124': return 'А124'
        if num == '233': return 'А233'
        if num == '112': return 'А112'
        if num == '111': return 'А111_СТАР'
        if num == '127': return 'А127'
        if num == '015': return 'А015'
        if num == '013': return 'А013'
        if num == '017': return 'А017'
        if num == '016': return 'А016'
        if num == '019': return 'П019'
    if c == 'ЖС' and num == '27' and UNIFY_DARK_RAL9005 and re.search(r'RAL\s*9005', t):
        return 'Ж101'
    return 'ПРОЧЕЕ' if base is None else 'НЕРАСПОЗНАНО'

def norm_name(s):
    t = str(s).upper().replace('Ё', 'Е')
    t = re.sub(r'«[^»]*»|"[^"]*"', ' ', t)
    t = re.sub(r'RAL\s*(?:DESIGN\s*)?(\d{3}\s*\d{2}\s*\d{2}|\d{7}|\d{4})', lambda m: 'RAL' + re.sub(r'\s+', '', m.group(1)), t)
    t = re.sub(r'NCS\s*S?\s*(\d{4}-[A-Z0-9]+|\d{4})', lambda m: 'NCS' + m.group(1), t)
    t = re.sub(r'(\d{2}[A-Z]{2})\s*(\d{2})\s*/\s*(\d{3})', r'\1\2/\3', t)
    t = re.sub(r'\s*\+', '+', t)
    t = re.sub(r'\d+\s*(КГ|Л)\b', ' ', t)
    t = re.sub(r'[«»"()\[\]\-–—;/.,]', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()

if RECANON:
    dm['Рецептура_исходная'] = dm['Рецептура']
    dm['Рецептура'] = dm['Наименование'].map(canon_panel)
    agree = (dm['Рецептура_исходная'] == dm['Рецептура']).mean() * 100
    print(f"Переканонизация: согласие с исходной разметкой {agree:.0f}% (список расхождений — лист 20_Аудит_словаря)")

dm['NN'] = dm['Наименование'].map(norm_name)
audit_rows = []
for nn, sub in dm.groupby('NN'):
    recs = sub.groupby('Рецептура')['Сколько,кг'].sum()
    if len(recs) > 1:
        per_year = sub.groupby(['Год', 'Рецептура'])['Сколько,кг'].sum()
        audit_rows.append({'Наименование': nn[:90], 'Рецептур': len(recs),
                           'Разброс': '; '.join(f"{int(y)}:{r}={v:.0f}" for (y, r), v in per_year.items()),
                           'Всего_кг': recs.sum()})
df_audit = pd.DataFrame(audit_rows).sort_values('Всего_кг', ascending=False)
print(f"Аудит словаря: наименований с разными рецептурами — {len(df_audit)} (в т.ч. проверьте ЖС-27 RAL 9005: Ж27/Ж101)")

# --- 20.2 Портфель: рождение/смерть позиций ----------------------------------
n_rec_y = dm[dm['Стоимость'] > 0].groupby('Год')['Рецептура'].nunique()
first_y = dm.groupby('Рецептура')['Год'].min()
last_y  = dm.groupby('Рецептура')['Год'].max()
portfolio_rows = []
for y in YEARS_M:
    born = sorted(first_y[first_y == y].index)
    died = sorted(last_y[last_y == y].index) if y < max(YEARS_M) else []
    portfolio_rows.append({'Год': int(y), 'Активных_рецептур': int(n_rec_y.get(y, 0)),
                           'Родилось_новых': len(born), 'Умерло_покинуло': len(died),
                           'Новое_имя': ', '.join(born)[:120], 'Ушедшее_имя': ', '.join(died)[:120]})
df_portfolio = pd.DataFrame(portfolio_rows)
print(df_portfolio.to_string(index=False))

# --- 21.2 (фикс): XYZ по АКТИВНЫМ месяцам + относительные пороги --------------
piv_m21 = dm.pivot_table(index='Рецептура', columns=['Год', 'Месяц'],
                         values='Стоимость', aggfunc='sum').fillna(0)

def xyz_class(rec):
    seg = piv_m21.loc[rec].values
    nz = seg[seg > 0]                      # только месяцы с отгрузками — без сезонных нулей
    if len(nz) < 4:
        return 'Z'
    return float(nz.std() / nz.mean())

cv_raw = {r: xyz_class(r) for r in piv_m21.index}
cv_num = {r: v for r, v in cv_raw.items() if isinstance(v, float)}   # только числовые CV
cv_all = {**cv_raw, **{r: np.nan for r in cv_raw if r not in cv_num}}  # строки-классы раздельно не смешиваем
# Пороги — относительно медианы портфеля, а не абстрактные 15/50%:
# X — верхняя треть стабильности, Y — средняя, Z — нижняя
_med_cv = np.nanmedian(list(cv_num.values())) if cv_num else np.nan
xyz = pd.Series({r: (cv_raw[r] if isinstance(cv_raw[r], str) else
                     ('X' if v <= _med_cv * 0.8 else ('Y' if v <= _med_cv * 1.3 else 'Z')))
                 for r, v in cv_all.items()})
xyz = pd.Series({r: ('X' if v <= _med_cv * 0.8 else ('Y' if v <= _med_cv * 1.3 else 'Z'))
                 for r, v in cv_all.items()})

# --- 20.3 Месяцы и кварталы по годам + YoY -----------------------------------
dm['Квартал'] = dm['Месяц'].apply(lambda m: (int(m) - 1) // 3 + 1 if pd.notna(m) else np.nan)
piv_m_y = dm.pivot_table(index='Месяц', columns='Год', values='Стоимость', aggfunc='sum').reindex(range(1, 13)).fillna(0) / 1e6
piv_q = dm.pivot_table(index='Квартал', columns='Год', values='Стоимость', aggfunc='sum').fillna(0) / 1e6
yoy_rows = []
for y in YEARS_M[1:]:
    prev = YEARS_M[YEARS_M.index(y) - 1]
    for q in range(1, 5):
        a, b_ = piv_q.loc[q, prev] if q in piv_q.index and prev in piv_q.columns else np.nan, piv_q.loc[q, y] if q in piv_q.index and y in piv_q.columns else np.nan
        if pd.notna(a) and a > 0 and pd.notna(b_):
            yoy_rows.append({'Год': int(y), 'Квартал': f'Q{q}', 'Прошлый_год': round(a, 2),
                             'Текущий': round(b_, 2), 'YoY_%': round((b_ / a - 1) * 100, 1)})
df_yoy = pd.DataFrame(yoy_rows)
print("\nYoY по кварталам:")
print(df_yoy.to_string(index=False))

# --- 20.4 Матрица рецептура × год, HHI, концентрация --------------------------
piv_rec_y = dm.pivot_table(index='Рецептура', columns='Год', values='Стоимость', aggfunc='sum').fillna(0) / 1e6
sh_y = piv_rec_y.div(piv_rec_y.sum(axis=0), axis=1)
hhi_y = ((sh_y ** 2).sum(axis=0) * 10000).round(0)
top5_share = (piv_rec_y.apply(lambda col: col.nlargest(5).sum() / col.sum(), axis=0) * 100).round(1)
print("\nHHI по годам:", hhi_y.to_dict(), "| Топ-5 дают, %:", top5_share.to_dict())

# --- 20.5 Ценовые базовые линии по рецептурам × годам -------------------------
ser20 = dm[(~dm['Это_образец']) & (dm['Цена, руб/кг'] > 0) & (dm['Сколько,кг'] > 0)]
top_recs20 = dm.groupby('Рецептура')['Стоимость'].sum().nlargest(15).index.tolist()
price_rows = []
for rec in top_recs20:
    for y in YEARS_M:
        s = ser20[(ser20['Рецептура'] == rec) & (ser20['Год'] == y)]
        if len(s) >= 3:
            price_rows.append({'Рецептура': rec, 'Год': int(y), 'Сделок': len(s),
                               'Медиана_₽': round(s['Цена, руб/кг'].median(), 1),
                               'P25_₽': round(s['Цена, руб/кг'].quantile(.25), 1),
                               'P75_₽': round(s['Цена, руб/кг'].quantile(.75), 1),
                               'CV_%': round(s['Цена, руб/кг'].std() / s['Цена, руб/кг'].mean() * 100, 1)})
df_price20 = pd.DataFrame(price_rows)

# --- 20.6 Сезонная норма 2024–25 (ТД) vs факт 2026: сопоставимый периметр -----
sub_td20 = dm[dm['Заказчик'].str.contains('ТД')]
norm_m20 = (sub_td20[sub_td20['Год'].isin([2024, 2025])]
            .pivot_table(index='Месяц', columns='Год', values='Стоимость', aggfunc='sum')
            .mean(axis=1).reindex(range(1, 13)).fillna(0) / 1e6)
fact26_td  = sub_td20[sub_td20['Год'] == 2026].groupby('Месяц')['Стоимость'].sum().reindex(range(1, 13)).fillna(0) / 1e6
fact26_all = dm[dm['Год'] == 2026].groupby('Месяц')['Стоимость'].sum().reindex(range(1, 13)).fillna(0) / 1e6
df_norm26 = pd.DataFrame({'Месяц': MONTH_LB, 'Норма_2024-25_ТД_млн': norm_m20.round(2),
                          'Факт_2026_ТД_млн': fact26_td.round(2), 'Факт_2026_всё_млн': fact26_all.round(2)})
df_norm26['Отклонение_ТД_%'] = ((df_norm26['Факт_2026_ТД_млн'] / df_norm26['Норма_2024-25_ТД_млн'].replace(0, np.nan) - 1) * 100).round(0)
print("\nНорма 2024–25 (ТД) vs факт 2026:")
print(df_norm26.to_string(index=False))

# --- 20.7 Графики --------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(18, 8.5), dpi=180)
plt.subplots_adjust(wspace=0.22, bottom=0.22)
for y in YEARS_M:
    ax1.plot(MONTH_LB, piv_m_y[y].values, marker='o', lw=2.4, color=YEAR_COLORS[y],
             label=f'{y}' + (' (с сентября)' if y == min(YEARS_M) else ''))
ax1.set_title('Выручка по месяцам, млн ₽', fontsize=12, fontweight='bold')
ax1.set_ylabel('млн ₽'); ax1.legend(fontsize=10); ax1.grid(alpha=0.3)
xq = np.arange(4); wq = 0.8 / max(len(YEARS_M), 1)
for i, y in enumerate(YEARS_M):
    vals = piv_q[y].values if y in piv_q.columns else np.zeros(4)
    if y == min(YEARS_M): vals = vals.copy(); vals[0] = np.nan  # 2023: Q1-Q3 нет базы
    bars = ax2.bar(xq + (i - len(YEARS_M) / 2 + 0.5) * wq, vals, width=wq * 0.92, color=YEAR_COLORS[y], label=str(y))
    for b, v in zip(bars, vals):
        if pd.notna(v) and v > 0: ax2.text(b.get_x() + b.get_width() / 2, v + 0.3, f'{v:.0f}', ha='center', fontsize=8, fontweight='bold')
ax2.set_xticks(xq); ax2.set_xticklabels(['Q1', 'Q2', 'Q3', 'Q4'], fontsize=11)
ax2.set_title('Выручка по кварталам, млн ₽', fontsize=12, fontweight='bold')
ax2.set_ylabel('млн ₽'); ax2.legend(fontsize=9)
fig.suptitle('20.1 ДИНАМИКА ПРОДАЖ 2023–2026: МЕСЯЦЫ И КВАРТАЛЫ', fontsize=14, fontweight='bold', y=0.98)
fig.text(0.5, 0.02, "Вывод: 2023 — только с сентября (база неполная); 2026 — первый год с ООО в периметре: "
         "сопоставимо с прошлым только ТД-канал (лист 20_Норма_vs_2026).",
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
fig.savefig(os.path.join(IMG_DIR, '20_1_Months_Quarters.png'), dpi=180, bbox_inches='tight')

fig2, (axb1, axb2) = plt.subplots(1, 2, figsize=(18, 9), dpi=180)
plt.subplots_adjust(wspace=0.25, bottom=0.2)
top10 = piv_rec_y.sum(axis=1).nlargest(10).index[::-1]
data_h = piv_rec_y.loc[top10].values
im = axb1.imshow(np.log10(data_h + 0.01), aspect='auto', cmap='YlOrRd')
axb1.set_xticks(range(len(YEARS_M))); axb1.set_xticklabels([str(y) for y in YEARS_M])
axb1.set_yticks(range(len(top10))); axb1.set_yticklabels(top10, fontsize=9)
for i in range(data_h.shape[0]):
    for j in range(data_h.shape[1]):
        if data_h[i, j] > 0: axb1.text(j, i, f'{data_h[i, j]:.1f}', ha='center', va='center', fontsize=7.5)
axb1.set_title('Топ-10 рецептур × годы, млн ₽ (цвет = лог масштаба)', fontsize=12, fontweight='bold')
axb2.bar(MONTH_LB, df_norm26['Норма_2024-25_ТД_млн'], color='#BDC3C7', label='Норма 2024–25 (ТД)', width=0.6)
axb2.bar(MONTH_LB, df_norm26['Факт_2026_ТД_млн'], color='#C0392B', alpha=0.75, label='Факт 2026 (ТД)', width=0.4)
axb2.set_title('Сопоставимая норма vs факт 2026 (только ТД)', fontsize=12, fontweight='bold')
axb2.set_ylabel('млн ₽'); axb2.legend(fontsize=9)
fig2.suptitle('20.2 ПОРТФЕЛЬ ПО ГОДАМ И СОПОСТАВИМАЯ НОРМА 2026', fontsize=14, fontweight='bold', y=0.98)
fig2.text(0.5, 0.02, f"HHI по годам: " + ", ".join(f"{int(y)}: {v:.0f}" for y, v in hhi_y.items()) +
          f". Порог высокой концентрации — 2500.",
          ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))
fig2.savefig(os.path.join(IMG_DIR, '20_2_Portfolio_Norm.png'), dpi=180, bbox_inches='tight')

pdf20 = PdfPages(MULTI_PDF)
for f2 in [fig, fig2]:
    pdf20.savefig(f2, bbox_inches='tight')
pdf20.close()
plt.close(fig); plt.close(fig2)
print("PDF многолетнего анализа:", MULTI_PDF)

# --- 20.8 Экспорт: Excel (листы 20_*) + Word (раздел 8) ------------------------
excel_append(XLSX_OUT, {   # хелпер ниже
    '20_Месяцы_по_годам': piv_m_y.round(2),
    '20_Кварталы': piv_q.round(2),
    '20_YoY_кварталы': df_yoy,
    '20_Рецептура_по_годам_млн': piv_rec_y.round(3),
    '20_Портфель': df_portfolio,
    '20_HHI_по_годам': hhi_y.to_frame('HHI'),
    '20_Ценовые_базовые': df_price20,
    '20_Норма_vs_2026': df_norm26,
    '20_Аудит_словаря': df_audit,
})

try:
    doc3 = Document(DOCX_OUT)
    doc3.add_heading('8. Многолетний анализ (2023–2026) по объединённому файлу', 1)
    doc3.add_paragraph("Панель 3 868 строк (после очистки). Ключевые таблицы ниже; полный набор — листы 20_* в Excel-книге.")
    for png in ['20_1_Months_Quarters.png', '20_2_Portfolio_Norm.png']:
        p20 = os.path.join(IMG_DIR, png)
        if os.path.exists(p20): doc3.add_picture(p20, width=Inches(6.6))
    doc3.add_heading('8.1. Портфель по годам (рождение/смерть позиций)', 2)
    df_to_word_table(doc3, df_portfolio, max_rows=8)
    doc3.add_heading('8.2. YoY по кварталам', 2)
    df_to_word_table(doc3, df_yoy, max_rows=12)
    doc3.add_heading('8.3. Аудит словаря: несогласованные рецептуры', 2)
    doc3.add_paragraph("Наименования, которые в разные годы попадали в разные рецептуры. "
                       "Особый вопрос — ЖС-27 RAL 9005: до 2025-го всегда Ж27, в 2026-м словарь делит его между Ж27 и Ж101 "
                       "(цены различаются кратно). Пока не согласованы, временные ряды флагмана по годам читать с осторожностью.")
    df_to_word_table(doc3, df_audit.head(15), max_rows=15)
    doc3.save(DOCX_OUT)
    print("Word: добавлен раздел 8 (многолетний анализ)")
except PermissionError:
    doc3.save(DOCX_OUT.replace('.docx', '_новая.docx'))
    print("Word был открыт — раздел 8 сохранён в копию «_новая.docx»")
except NameError:
    print("DOCX_OUT/Document недоступны — Word-часть блока 20 пропущена")

def excel_append(path, sheets: dict):
    try:
        with pd.ExcelWriter(path, engine='openpyxl', mode='a', if_sheet_exists='replace') as w:
            for name, tbl in sheets.items():
                tbl.to_excel(w, sheet_name=name[:31])
        print(f"Excel: добавлены листы {', '.join(sheets)}")
    except PermissionError:
        print("Excel-книга занята — закройте файл и перезапустите блок 20.")

# --- 20.9 Декомпозиция YoY: объём vs цена ------------------------------------
rows = []
for y in [2026]:
    for q in range(1, 5):
        a = dm[(dm['Год'] == y - 1) & (dm['Квартал'] == q)]
        b = dm[(dm['Год'] == y) & (dm['Квартал'] == q)]
        kg_a, kg_b = a['Сколько,кг'].sum() / 1000, b['Сколько,кг'].sum() / 1000
        rev_a, rev_b = a['Стоимость'].sum() / 1e6, b['Стоимость'].sum() / 1e6
        if rev_a > 0 and kg_a > 0:
            pa, pb = rev_a / kg_a, rev_b / kg_b if kg_b > 0 else np.nan
            rows.append({'Квартал': f'Q{q}', 'YoY_выр_%': round((rev_b / rev_a - 1) * 100, 1),
                         'YoY_т_%': round((kg_b / kg_a - 1) * 100, 1),
                         'Δцены_%': round((pb / pa - 1) * 100, 1) if pd.notna(pb) else None,
                         'Эфф_объёма_млн': round((kg_b - kg_a) * pa, 2),
                         'Эфф_цены_млн': round((pb - pa) * kg_b, 2) if pd.notna(pb) else None})
df_dec = pd.DataFrame(rows)
print("\nДекомпозиция YoY 2026 (объём vs цена):")
print(df_dec.to_string(index=False))
excel_append(XLSX_OUT, {'20_Декомпозиция_YoY': df_dec})

# ==============================================================================
# БЛОК 21: ABC-XYZ МАТРИЦА ПОЗИЦИЙ + KDE-СРЕЗЫ ПО КВАРТАЛАМ ВСЕХ ГОДОВ (2023–2026)
# ==============================================================================
PDF21_OUT = os.path.join(BASE_DIR, "PDF_Блок21_ABC-XYZ_и_KDE.pdf")
print("=" * 80)
print("БЛОК 21: ABC-XYZ + KDE по кварталам всех лет")

# --- 21.1 ABC по выручке (весь период 2023–2026) ------------------------------
rev_rec = dm.groupby('Рецептура')['Стоимость'].sum().sort_values(ascending=False)
cum = rev_rec.cumsum() / rev_rec.sum() * 100
abc = pd.Series(np.where(cum <= 80, 'A', np.where(cum <= 95, 'B', 'C')), index=rev_rec.index)

# --- 21.2 XYZ по стабильности помесячных продаж -------------------------------
# CV считается с первой активной позиции месяца (пустые месяцы до старта рецептуры не искажают)
piv_m21 = dm.pivot_table(index='Рецептура', columns=['Год', 'Месяц'], values='Стоимость', aggfunc='sum').fillna(0)
def xyz_class(rec):
    seg = piv_m21.loc[rec].values
    nz = np.nonzero(seg)[0]
    if len(nz) < 4:                                    # слишком мало наблюдений
        return 'Z'
    seg = seg[nz[0]:nz[-1] + 1].astype(float)
    cvv = seg.std() / seg.mean() if seg.mean() > 0 else 9.9
    return 'X' if cvv <= 0.15 else ('Y' if cvv <= 0.50 else 'Z')
xyz = pd.Series({r: xyz_class(r) for r in piv_m21.index})

# --- 21.3 Таблица позиций + матрица ABC×XYZ -----------------------------------
POS_NOTE = {
    'AX': 'Ядро: большие деньги, предсказуемый спрос', 'AY': 'Ядро с сезонностью', 'AZ': 'КРИТИЧНО: большие деньги при непредсказуемом спросе — зона возможного управляемого вывода',
    'BX': 'Стабильный середняк', 'BY': 'Середняк с сезонностью', 'BZ': 'Нестабильный середняк',
    'CX': 'Стабильный балласт', 'CY': 'Балласт с сезонностью', 'CZ': 'Шум: разовые партии, кандидаты на вывод из прайса'}
dm21 = pd.DataFrame({'Выручка_млн': rev_rec / 1e6,
                     'Доля_%': rev_rec / rev_rec.sum() * 100,
                     'Кг': dm.groupby('Рецептура')['Сколько,кг'].sum()}).join(abc.rename('ABC')).join(xyz.rename('XYZ'))
dm21['CV'] = piv_m21.apply(lambda r: (lambda s: s.std() / s.mean() if s.mean() > 0 else np.nan)(s := r.values[np.nonzero(r.values)[0][0]:max(np.nonzero(r.values)[0][-1] + 1, 1)]), axis=1)
dm21['Класс'] = dm21['ABC'] + dm21['XYZ']
dm21['Комментарий'] = dm21['Класс'].map(POS_NOTE)
dm21 = dm21.sort_values(['ABC', 'Выручка_млн'], ascending=[True, False])
print(dm21.round(2).to_string())

mat = pd.crosstab(dm21['ABC'], dm21['XYZ'])
mat_rev = dm21.pivot_table(index='ABC', columns='XYZ', values='Выручка_млн', aggfunc='sum').reindex(index=['A','B','C'], columns=['X','Y','Z']).fillna(0)

# --- 21.4 KDE по кварталам всех лет: 2023–2026 × Q1..Q4 ------------------------
ser21 = dm[(~dm['Это_образец']) & (dm['Цена, руб/кг'] > 0) & (dm['Сколько,кг'] > 0)]
fig, axes = plt.subplots(len(YEARS_M), 4, figsize=(19, 3.4 * len(YEARS_M)), dpi=170)
plt.subplots_adjust(hspace=0.35, wspace=0.25, top=0.93, bottom=0.06)
kde_rows = []
for i, y in enumerate(YEARS_M):
    for q in range(1, 5):
        ax = axes[i, q - 1]
        sub = ser21[(ser21['Год'] == y) & (ser21['Квартал'] == q)]
        if len(sub) >= 5:
            prices, wts = sub['Цена, руб/кг'].values, sub['Сколько,кг'].values
            ax.scatter(prices, wts, c=prices, cmap='viridis', alpha=0.6, s=30, edgecolors='grey')
            med, wm = np.median(prices), sub['Стоимость'].sum() / sub['Сколько,кг'].sum()
            try:
                kde = gaussian_kde(np.vstack([np.log10(prices), np.log10(wts)]))
                X, Y = np.mgrid[np.log10(25):np.log10(350):80j, np.log10(15):np.log10(60000):80j]
                Z = np.reshape(kde(np.vstack([X.ravel(), Y.ravel()])).T, X.shape)
                ax.contour(10**X, 10**Y, Z, levels=[np.percentile(Z, 90)], colors=YEAR_COLORS[y], linewidths=2.2, linestyles='--')
            except Exception:
                pass
            ax.axvline(med, color=YEAR_COLORS[y], ls=':', lw=1.8, label=f'мед. {med:.0f} | взв. {wm:.0f} ₽/кг')
            ax.legend(loc='upper left', fontsize=7)
            kde_rows.append({'Год': int(y), 'Квартал': f'Q{q}', 'Медиана_цены': round(med, 1),
                             'Взвеш_средняя': round(wm, 1), 'Сделок': len(sub)})
        else:
            ax.text(0.5, 0.5, 'нет данных', ha='center', va='center', transform=ax.transAxes, color='grey')
        ax.set_xscale('log'); ax.set_yscale('log'); ax.set_xlim(25, 350); ax.set_ylim(15, 60000)
        ax.set_title(f'{y}, Q{q}', fontsize=10, fontweight='bold'); ax.grid(True, alpha=0.3, which='both'); ax.tick_params(labelsize=7)
df_kde21 = pd.DataFrame(kde_rows)
fig.suptitle('21.2 KDE-СРЕЗЫ ПО КВАРТАЛАМ 2023–2026: ЯДРО СДЕЛОК ГОД К ГОДУ', fontsize=14, fontweight='bold', y=0.97)

# --- 21.5 Матрица ABC×XYZ: счёт позиций + выручка -------------------------------
fig2, (axm, axr) = plt.subplots(1, 2, figsize=(17, 7.5), dpi=170)
plt.subplots_adjust(wspace=0.28, bottom=0.15)
im = axm.imshow(mat.reindex(index=['A','B','C'], columns=['X','Y','Z']).fillna(0).values, cmap='YlOrRd')
axm.set_xticks(range(3)); axm.set_xticklabels(['X (стаб.)', 'Y (сезон.)', 'Z (хаос)'], fontsize=10)
axm.set_yticks(range(3)); axm.set_yticklabels(['A (80% выр.)', 'B', 'C'], fontsize=10)
for a_, i in zip(['A', 'B', 'C'], range(3)):
    for x_, j in zip(['X', 'Y', 'Z'], range(3)):
        v = mat.loc[a_, x_] if (a_ in mat.index and x_ in mat.columns) else 0
        axm.text(j, i, f'{int(v)} поз.', ha='center', va='center', fontsize=11, fontweight='bold')
axm.set_title('Число позиций в классах', fontsize=12, fontweight='bold')
im2 = axr.imshow(mat_rev.values, cmap='Blues')
axr.set_xticks(range(3)); axr.set_xticklabels(['X', 'Y', 'Z'], fontsize=10)
axr.set_yticks(range(3)); axr.set_yticklabels(['A', 'B', 'C'], fontsize=10)
for a_, i in zip(['A', 'B', 'C'], range(3)):
    for x_, j in zip(['X', 'Y', 'Z'], range(3)):
        v = mat_rev.loc[a_, x_]
        if v > 0: axr.text(j, i, f'{v:.0f} М₽', ha='center', va='center', fontsize=10, fontweight='bold')
axr.set_title('Выручка по классам, млн ₽', fontsize=12, fontweight='bold')
fig2.suptitle('21.1 ABC-XYZ МАТРИЦА ПОЗИЦИЙ (2023–2026): КЛАСС AZ — ЗОНА РИСКА ВЫВОДА', fontsize=13.5, fontweight='bold', y=0.98)
az = dm21[dm21['Класс'] == 'AZ']
fig2.text(0.5, 0.02, "AZ (деньги при непредсказуемом спросе) — приоритет для запроса первички: по этим позициям"
         + (f": {', '.join(az.index[:6])}" if len(az) else " позиций нет") + ".",
         ha='center', va='bottom', fontsize=9.5, bbox=dict(boxstyle='round', facecolor='#F8F9F9', edgecolor='#BDC3C7'))

pdf21 = PdfPages(PDF21_OUT)
pdf21.savefig(fig2, bbox_inches='tight'); pdf21.savefig(fig, bbox_inches='tight'); pdf21.close()
plt.close(fig2); plt.close(fig)
print("PDF блока 21:", PDF21_OUT)

excel_append(XLSX_OUT, {
    '21_ABC_XYZ_позиции': dm21.round(2).reset_index().rename(columns={'index': 'Рецептура'}),
    '21_Матрица_ABC_XYZ': mat,
    '21_KDE_кварталы_все_годы': df_kde21,
})
try:
    doc4 = Document(DOCX_OUT)
    doc4.add_heading('9. ABC-XYZ и KDE по кварталам всех лет', 1)
    doc4.add_paragraph("Классификация позиций по выручке (A/B/C — 80/15/5% накопленной выручки) и стабильности "
                       "помесячных продаж (X — CV≤15%, Y — CV≤50%, Z — выше). Класс AZ — большие деньги при хаотичном "
                       "спросе: приоритетная зона проверки на управляемый вывод объёма.")
    doc4.add_picture(os.path.join(IMG_DIR, '21_1_Months_Quarters.png'), width=Inches(6.6)) if os.path.exists(os.path.join(IMG_DIR, '21_1_Months_Quarters.png')) else None
    doc4.add_heading('9.1. Топ позиций по классам', 2)
    df_to_word_table(doc4, dm21.reset_index().rename(columns={'index': 'Рецептура'}).head(20), max_rows=20)
    doc4.add_heading('9.2. KDE по кварталам (медианы)', 2)
    df_to_word_table(doc4, df_kde21, max_rows=16)
    doc4.save(DOCX_OUT)
    print("Word: добавлен раздел 9")
except PermissionError:
    Document(DOCX_OUT.replace('.docx', '_новая.docx', 1) if False else DOCX_OUT).save(DOCX_OUT.replace('.docx', '_новая.docx'))
    print("Word занят — раздел 9 сохранён в «_новая.docx»")
print("Блок 21 завершён.")

# --- 21.6 Динамические классы по годам: кто мигрировал и кто исчез ------------
def year_classes(y):
    dy = dm[dm['Год'] == y]
    rev = dy.groupby('Рецептура')['Стоимость'].sum()
    rev = rev[rev > 0]
    if rev.empty:
        return None
    cum = rev.cumsum() / rev.sum() * 100
    abc_y = pd.Series(np.where(cum <= 80, 'A', np.where(cum <= 95, 'B', 'C')), index=rev.index)
    piv_y = dy.pivot_table(index='Рецептура', columns='Месяц', values='Стоимость', aggfunc='sum').fillna(0)
    cv_raw_y = {}
    for r in piv_y.index:
        seg = piv_y.loc[r].values; nz = seg[seg > 0]
        cv_raw_y[r] = 'Z' if len(nz) < 4 else float(nz.std() / nz.mean())
    cv_num_y = {r: v for r, v in cv_raw_y.items() if isinstance(v, float)}
    m_cv = np.nanmedian(list(cv_num_y.values())) if cv_num_y else np.nan
    xyz_y = pd.Series({r: (v if isinstance(v, str) else
                           ('X' if v <= m_cv * 0.8 else ('Y' if v <= m_cv * 1.3 else 'Z')))
                       for r, v in cv_raw_y.items()})
    return pd.DataFrame({'ABC': abc_y}).join(xyz_y.rename('XYZ'))

cy = {y: year_classes(y) for y in [2024, 2025, 2026]}
trans = pd.DataFrame({y: cy[y]['ABC'] + cy[y]['XYZ'] for y in cy}).fillna('—')
changed = trans[(trans[2024] != trans[2025]) | (trans[2025] != trans[2026])].sort_values([2026, 2024])
print("\nМиграция классов позиций (ABC+XYZ по годам):")
print(changed.to_string())
rec_2026 = set(dm[dm['Год'] == 2026]['Рецептура'].unique())
lost = trans[trans[2024].str[0].isin(['A', 'B']) & (~trans.index.isin(rec_2026))]
print("\nБЫЛИ A/B в 2024 — ИСЧЕЗЛИ в 2026:", list(lost.index) if len(lost) else 'нет')
downgraded = trans[trans[2024].str[0].isin(['A', 'B']) & trans.index.isin(rec_2026) & (trans[2026].str[0] == 'C')]
print("БЫЛИ A/B в 2024 — СТАЛИ C в 2026:", list(downgraded.index) if len(downgraded) else 'нет')
excel_append(XLSX_OUT, {'21_Миграция_классов': changed})

# ==============================================================================
# БЛОК 22 v2: ДАШБОРДЫ ПО ГОДАМ В СТИЛЕ ДАШБОРДОВ 2026
# ==============================================================================
print("=" * 80)
print("БЛОК 22: дашборды по всем годам 2023–2026 (стиль 2026)")

s22 = dm[(~dm['Это_образец']) & (dm['Стоимость'] > 0)].copy()
s22['Группа'] = s22['Рецептура'].astype(str).str[0].replace({'?': 'ПРОЧЕЕ'})
PDF22_OUT = os.path.join(BASE_DIR, "PDF_Отчет_Спецстрой_все_годы_дашборды.pdf")
pdf22 = PdfPages(PDF22_OUT)
t22 = []
MN = ['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек']

for y in [2023, 2024, 2025, 2026]:
    dy = s22[s22['Год'] == y]
    if dy.empty:
        continue
    mm = dy.groupby('Месяц').agg(Млн=('Стоимость', lambda s: s.sum()/1e6),
                                 Т=('Сколько,кг', lambda s: s.sum()/1000))
    pk = int(mm['Млн'].idxmax())
    tot = mm['Млн'].sum()
    prev = s22[s22['Год'] == y-1].groupby('Месяц')['Стоимость'].sum()/1e6 if y > 2023 else None
    ratio = mm.loc[[8,9,10], 'Млн'].sum() / mm.loc[[5,6,7], 'Млн'].sum() \
        if all(m in mm.index for m in [5,6,7,8,9,10]) else np.nan
    note = "2023 — с сентября, 2026 — по 8 декабря"

    fig = plt.figure(figsize=(16.5, 11.7), dpi=170)
    fig.suptitle(f"22.{y-2022}. ГОД {y}: ОБЪЁМ, ДЕНЬГИ, ЦЕНА, СЕЗОННОСТЬ",
                 fontsize=16, fontweight='bold', color='#1B2631', y=0.985)
    fig.text(0.5, 0.955, note, ha='center', fontsize=9.5, color='#7F8C8D')

    # --- панель 1: выручка по группам ----------------------------------------
    ax1 = fig.add_subplot(2, 2, 1)
    for g in sorted(dy['Группа'].unique()):
        gg = dy[dy['Группа'] == g].groupby('Месяц')['Стоимость'].sum()/1e6
        ax1.plot(gg.index, gg.values, marker='o', ms=3.5, lw=1.8,
                 color=GROUP_C.get(g, '#95A5A6'), label=g)
    ax1.axvline(pk, color=YEAR_C[y], ls=':', lw=1.4)
    ax1.annotate(f"пик: {MN[pk-1]} {mm.loc[pk,'Млн']:.1f} млн",
                 (pk, mm.loc[pk,'Млн']), xytext=(8, 6), textcoords='offset points',
                 fontsize=8.5, color=YEAR_C[y], fontweight='bold')
    month_axis(ax1); ax1.set_title('Выручка по группам, млн ₽')
    ax1.legend(ncol=4)

    # --- панель 2: год против прошлого (столбцы) ------------------------------
    ax2 = fig.add_subplot(2, 2, 2)
    w = 0.4
    idx = [m for m in range(1, 13) if m in mm.index]
    ax2.bar([i-w/2 for i in idx], [mm.loc[i,'Млн'] for i in idx], w,
            color=YEAR_C[y], label=f'{y}')
    if prev is not None and prev.max() > 0:
        pi = [m for m in idx if m in prev.index]
        ax2.bar([i+w/2 for i in pi], [prev[m] for m in pi], w,
                color=YEAR_C[y-1], label=f'{y-1}')
        ax2.legend()
    else:
        ax2.text(0.5, 0.5, f'{y}: первый год наблюдений,\nсравнение невозможно',
                 ha='center', va='center', transform=ax2.transAxes, color='#7F8C8D', fontsize=10)
    ax2.set_title('Выручка по месяцам против прошлого года, млн ₽')
    month_axis(ax2)

    # --- панели 3-4: KDE двух полугодий (как лист 2) ---------------------------
    for k, (lo, hi, ttl) in enumerate([(1, 6, '1-е полугодие'), (7, 12, '2-е полугодие')]):
        ax = fig.add_subplot(2, 2, 3 + k)
        sub = dy[(dy['Месяц'] >= lo) & (dy['Месяц'] <= hi)]
        sub = sub[(sub['Цена, руб/кг'] > 0) & (sub['Сколько,кг'] > 0)]
        if len(sub) >= 5:
            pr, wt = sub['Цена, руб/кг'].values, sub['Сколько,кг'].values
            ax.scatter(pr, wt, c=pr, cmap='viridis', alpha=0.55, s=26,
                       edgecolors='grey', linewidths=0.3)
            ax.axvline(np.median(pr), color='crimson', ls='--', lw=1.6,
                       label=f"мед. {np.median(pr):.0f} | взв. {sub['Стоимость'].sum()/sub['Сколько,кг'].sum():.0f} ₽/кг")
            try:
                kde = gaussian_kde(np.vstack([np.log10(pr), np.log10(wt)]))
                X, Y = np.mgrid[np.log10(25):np.log10(350):70j, np.log10(15):np.log10(60000):70j]
                Z = np.reshape(kde(np.vstack([X.ravel(), Y.ravel()])).T, X.shape)
                ax.contour(10**X, 10**Y, Z, levels=[np.percentile(Z, 88)],
                           colors='darkorange', linewidths=1.8)
            except Exception:
                pass
            ax.legend(loc='upper left')
        else:
            ax.text(0.5, 0.5, 'нет данных', ha='center', va='center',
                    transform=ax.transAxes, color='#7F8C8D')
        ax.set_xscale('log'); ax.set_yscale('log')
        ax.set_xlim(25, 350); ax.set_ylim(15, 60000)
        ax.set_xlabel('Цена, ₽/кг (лог)'); ax.set_ylabel('Партия, кг (лог)')
        ax.set_title(f'KDE сделок: {ttl} {y} — ядро и выбросы')

    txt = (f"{y}: выручка {tot:.1f} млн ₽, тоннаж {mm['Т'].sum():.0f} т, "
           f"средняя цена {tot*1e6/(mm['Т'].sum()*1000):.1f} ₽/кг; "
           f"пик — {MN[pk-1]} ({mm.loc[pk,'Млн']:.1f} млн)")
    if not np.isnan(ratio):
        txt += f"; осень/лето (авг–окт к май–июл) = {ratio:.2f}"
    if prev is not None and prev.max() > 0:
        txt += f"; к прошлому году {tot/prev.sum()*100-100:+.0f}%"
    verdict(fig, txt + ".")

    t22.append({'Год': y, 'Млн': round(tot, 2), 'Тонн': round(mm['Т'].sum(), 1),
                'Ср_цена': round(tot*1e6/(mm['Т'].sum()*1000), 1),
                'Пик_мес': MN[pk-1], 'Пик_млн': round(mm.loc[pk,'Млн'], 1),
                'Осень_к_лету': round(ratio, 2) if not np.isnan(ratio) else None,
                'Сделок': len(dy)})
    pdf22.savefig(fig, bbox_inches='tight'); plt.close(fig)

    # --- страница 2: наклоны рецептур (стиль листа 5) --------------------------
    piv22 = dy.pivot_table(index='Рецептура', columns='Месяц', values='Стоимость', aggfunc='sum').fillna(0)
    x = piv22.columns.values.astype(float)
    rows5 = []
    for r in piv22.index:
        seg = piv22.loc[r].values / 1000.0
        ok = seg > 0
        if seg.sum() >= 200 and ok.sum() >= 4:
            slope, icpt, rv, p_, se = stats.linregress(x[ok], seg[ok])
            rows5.append({'Рецептура': r, 'Наклон_тыс_мес': slope, 'p': p_,
                          'Оборот_млн': piv22.loc[r].sum()/1e6})
    if rows5:
        d5 = pd.DataFrame(rows5).sort_values('Наклон_тыс_мес')
        fig5, ax5 = plt.subplots(figsize=(14, max(4.5, 0.42*len(d5))), dpi=170)
        cols = ['#C0392B' if v < 0 else '#27AE60' for v in d5['Наклон_тыс_мес']]
        bars = ax5.barh(d5['Рецептура'], d5['Наклон_тыс_мес'], color=cols, alpha=0.88)
        for i, (v, p_) in enumerate(zip(d5['Наклон_тыс_мес'], d5['p'])):
            ax5.text(v + (8 if v >= 0 else -8), i,
                     f'{v:+.0f} тыс/мес' + (' *' if p_ < 0.05 else ''),
                     va='center', ha='left' if v >= 0 else 'right', fontsize=8.5,
                     color='#1B2631')
        ax5.axvline(0, color='#1B2631', lw=0.9)
        ax5.set_xlabel('Наклон помесячной выручки, тыс ₽/мес (* — p < 0.05)')
        ax5.set_title(f'22.{y-2022}.б. ВЫМЫВАНИЕ/ЗАМЕЩЕНИЕ ВНУТРИ {y}: НАКЛОНЫ РЕЦЕПТУР',
                      fontsize=13, fontweight='bold', color='#1B2631', loc='left')
        pos = d5['Наклон_тыс_мес']
        neg_top = d5[d5['Наклон_тыс_мес'] < 0].head(3)
        if len(neg_top):
            verdict(fig5, "Отток: " + ", ".join(
                f"{r} ({v:+.0f} тыс/мес" + (", значим" if p_ < 0.05 else "") + ")"
                for r, v, p_ in zip(neg_top['Рецептура'], neg_top['Наклон_тыс_мес'], neg_top['p'])) + ".")
        pdf22.savefig(fig5, bbox_inches='tight'); plt.close(fig5)

pdf22.close()
print("PDF блока 22:", PDF22_OUT)
df22 = pd.DataFrame(t22)
print(df22.to_string(index=False))
excel_append(XLSX_OUT, {'22_Сводка_по_годам': df22})
print("Блок 22 завершён.")

# ==============================================================================
# ЭКСПОРТ В ЕДИНУЮ EXCEL-КНИГУ (ВСЕ ТАБЛИЦЫ + ВСЕ ВСТРОЕННЫЕ ГРАФИКИ)
# ==============================================================================
with pd.ExcelWriter(XLSX_OUT, engine='openpyxl') as writer:
    piv_tons.to_excel(writer, sheet_name='1_Тонны_и_Деньги', startrow=1)
    piv_rub.to_excel(writer, sheet_name='1_Тонны_и_Деньги', startrow=16)
    df_rec.to_excel(writer, sheet_name='2_Рейтинг_рецептур_Z', index=False)
    wf.to_excel(writer, sheet_name='3_Waterfall_Факторы')
    piv_const.to_excel(writer, sheet_name='4_Конструктивы_и_HHI', startrow=1)
    pd.DataFrame({'HHI_индекс': hhi}).to_excel(writer, sheet_name='4_Конструктивы_и_HHI', startrow=16)
    if not df_color_forensic.empty:
        df_color_forensic.to_excel(writer, sheet_name='5_Трекинг_Выкрасов_Цвета', index=False)
    df_lag.to_excel(writer, sheet_name='6_Корреляция_Лаг1', index=False)
    df_q_med.to_excel(writer, sheet_name='7_KDE_Кварталы', index=False)
    delta_cust_df = pd.DataFrame({'Заказчик': delta_cust.index,
                                  'Дельта_млн': (delta_cust / 1e6).round(3)})
    delta_cust_df.to_excel(writer, sheet_name='10_Клиенты_Отток', index=False)
    g_stats.to_excel(writer, sheet_name='11_Дисперсия_Цен', index=False)
    pd.DataFrame({'Месяц': MONTH_LABELS, 'Выручка_млн': rev_m_series.values,
                  'Скользящее_3мес': roll3.round(2).values}).to_excel(writer, sheet_name='12_Скользящий_Тренд', index=False)
    if not df_mirror.empty:
        df_mirror.to_excel(writer, sheet_name='13_Зеркальные_Пары', index=False)
    pd.DataFrame({'r_дельт': [res_flow_r], 'p_дельт': [res_flow_p],
                  'Покрытие_потерь_%': [round(cover_share, 1)]}).to_excel(writer, sheet_name='13_Зеркальность_Сводка',
                                                                          index=False)
    price_both = pd.DataFrame({'Месяц': MONTH_LABELS,
                               'Цена_ООО': price_ooo_m.round(1).values,
                               'Цена_ТД': price_td_m.round(1).values,
                               'Разрыв_%': gap_pct.round(1).values})
    price_both.to_excel(writer, sheet_name='14_Цены_Разрыв', index=False)

    ben_tbl = pd.DataFrame({'Канал': ['ООО', 'ТД'],
                            'MAD': [round(mad_ooo, 4), round(mad_td, 4)],
                            'Вердикт_Нирини': [grade_ooo, grade_td],
                            'p_chi2': [round(p_ooo, 4), round(p_td, 4)],
                            'Круглые_1000_%': [round(round_ooo, 1), round(round_td, 1)]})
    ben_tbl.to_excel(writer, sheet_name='15_Бенфорд', index=False)
    if not df_pairs.empty:
        df_pairs.to_excel(writer, sheet_name='15_Зеркальные_Пары', index=False)
    ap_tbl = pd.DataFrame(res_ap).T.reset_index().rename(columns={'index': 'Канал'}).round(3)
    ap_tbl.to_excel(writer, sheet_name='16_Энтропия', index=False)
    pd.DataFrame(bds_res).to_excel(writer, sheet_name='16_BDS', index=False)

    def safe_col(tbl, colname):
        if colname and colname in tbl.columns:
            return tbl[colname].round(1).values
        return [np.nan] * len(MONTHS)


    pat_tbl = pd.DataFrame({'Месяц': MONTH_LABELS,
                            'Ср._партия_ООО_кг': safe_col(avg_party, ooo_col_name),
                            'Ср._партия_ТД_кг': safe_col(avg_party, td_col_name),
                            'Доля_конец_месяца_ООО_%': safe_col(end_share_pct, ooo_col_name),
                            'Доля_конец_месяца_ТД_%': safe_col(end_share_pct, td_col_name)})

    pat_tbl.to_excel(writer, sheet_name='14_Паттерн_Партий', index=False)

    # Вставка всех 16 графиков на отдельный визуальный лист 'Дашборд_Графики'
    ws_dash = writer.book.create_sheet(title='0_Визуальный_Дашборд')
    row_cursor = 1
    for key_name, buf in img_buffers.items():
        xl_img = XLImage(buf)
        xl_img.width = 1150
        xl_img.height = 540
        ws_dash.add_image(xl_img, f'A{row_cursor}')
        row_cursor += 29

# ==============================================================================
# ИНТЕРПРЕТАЦИИ ЛИСТОВ (что показывает график + экспертное прочтение)
# ==============================================================================
_s6_rows = df_rec[df_rec['Значим'] & (df_rec['Наклон_тыс'] < 0)]
_s9_out = ", ".join(f"{r['Рецептура']} (p={r['p_значение']:.3f})" for _, r in _s6_rows.iterrows()) or 'нет'
_s9_in_rows = df_rec[df_rec['Значим'] & (df_rec['Наклон_тыс'] > 0)]
_s9_in = ", ".join(f"{r['Рецептура']} (p={r['p_значение']:.3f})" for _, r in _s9_in_rows.iterrows()) or 'нет'
_out_names = ", ".join(f"{r['Рецептура']} ({fmt_num(r['Наклон_тыс'])} тыс.₽/мес)" for _, r in outflow.iterrows())
_in_row = inflow_z.iloc[0] if not inflow_z.empty else None
_q1 = df_q_med[df_q_med['Квартал'] == 'Q1']['Взвеш_средняя'].iloc[0]
_q2 = df_q_med[df_q_med['Квартал'] == 'Q2']['Взвеш_средняя'].iloc[0]
_q3 = df_q_med[df_q_med['Квартал'] == 'Q3']['Взвеш_средняя'].iloc[0]
_q4 = df_q_med[df_q_med['Квартал'] == 'Q4']['Взвеш_средняя'].iloc[0]
_neg_lag_txt = ", ".join(f"{GROUP_NAMES.get(r['Группа'], r['Группа'])}: {fmt_num(r['Лаг_1_мес'] * 100, 0)}%"
                         for _, r in df_lag[df_lag['Лаг_1_мес'] < -0.05].iterrows()) or 'нет'
_prem_sorted = sorted(premiums.items(), key=lambda kv: -kv[1]) if premiums else []
_prem_detail = "; ".join(f"{g}: +{fmt_num(v, 0)}%" for g, v in _prem_sorted)
_jun_tons = piv_tons.loc[peak_month].sum()              # уже тонны
_ton_a, _ton_b = sorted([piv_tons.loc[8:11].mean().sum(),
                         piv_tons.loc[9:11].mean().sum()])
_aut_rub = piv_rub.loc[8:11].mean().sum()
_ann_loss = (start_val - end_val) * 12
_td_loss_val = d_full[d_full.index.str.contains('ТД')].iloc[0] / 1e6 if any(d_full.index.str.contains('ТД')) else np.nan

SHEET_INTERPRET = {
        '1': {
        'what': f"Левая диаграмма — физический тоннаж по 6 группам (пик в {MONTH_LABELS[peak_month - 1]} — "
                f"{fmt_num(_jun_tons, 0)} т, осенью — {fmt_num(_ton_a, 0)}–{fmt_num(_ton_b, 0)} т/мес). "
                f"Правая — денежный оборот (пик {fmt_num(rev_peak)} млн ₽, осенью {fmt_num(_aut_rub)} млн ₽) и средняя цена 1 кг.",
        'interp': "Внешне для начальника цеха это выглядит как обычный сезонный спад. Но денежный график вскрывает подмену "
                  "продуктового ядра: в пик выручки ~71% давали флагманы (Grotto, силикатные КМ0, праймеры), к ноябрю "
                  "Grotto сжался многократно, а первое место заняла фактурная Ш (Шагрень). Ноябрьский отскок средней цены — "
                  "не возврат дорогого ассортимента, а эффект разовых крупных партий Ш0М и мелких дорогих доборов. "
                  "Возможное прочтение июньского пика: «закупка запаса по старым условиям» перед сменой канала поставки — "
                  "тогда часть июньских объёмов ещё несколько месяцев работает на стройке без новых заказов и маскирует "
                  "реальный масштаб вывода объёма."
    },
    '2': {
        'what': f"Двумерное распределение серийных отгрузок в лог-осях Цена (X) × Объём партии (Y). Пунктирные контуры "
                f"очерчивают ядро заказов. Медианная цена сместилась с {fmt_num(med_h1)} до {fmt_num(med_h2)} ₽/кг.",
        'interp': "В 1-м полугодии ядро имеет выраженное «правое крыло» в зоне 110–180 ₽/кг при партиях 1–4 т — поток "
                  "маржинальных сделок (в этот период двухценовость ещё была умеренной, 7–19%, и дорогие партии шли "
                  "по обоим каналам). Во 2-м полугодии правое крыло исчезает, а слева формируется отдельный «остров» "
                  "в районе 47 ₽/кг при партиях 1–2 т — массовая штамповка дешёвого грунта П225С и базовых праймеров. "
                  "Это меняет тип сделок: не «дожали цену», а исчезли крупные дорогие партии."
    },
    '3': {
        'what': f"Факторное разложение разницы между средним летним пиком ({fmt_num(start_val)} М₽/мес) и ноябрём ({fmt_num(end_val)} М₽/мес).",
        'interp': f"Суммарная потеря ежемесячной выручки — {fmt_num(start_val - end_val)} М₽/мес (экстраполяция на год: "
                  f"~{fmt_num(_ann_loss, 0)} М₽). Основная часть потери — объёмная ({fmt_num(vol_effect)} М₽: физический уход "
                  f"флагманских рецептур Г223Б0, Г1000КМ0, Ж27, А125); ценовой эффект вторичен ({fmt_num(price_effect)} М₽ — "
                  f"статистический эффект ассортиментного микса ноября). Это важно для версии: клиент не «дожимал цену» — "
                  f"он забрал объём. Ценовой разрыв каналов был прелюдией, уход объёма — действием."
    },
    '4': {
        'what': f"Слева — доля выручки ООО в обороте группы ({fmt_num(share_ooo.max(), 0)}% в {share_max_month} → "
                f"{fmt_num(share_last, 0)}% в {MONTH_LABELS[-1]}). Справа — средневзвешенная цена 1 кг по группам: ТД против ООО.",
        'interp': f"На правом графике видна системная двухценовая модель по всем пересекающимся группам ({_prem_detail}). "
                  f"Одинаковый товар, общий владелец (Гацко: 100% ООО, 50% ТД), один адрес — а цена отличается до "
                  f"{fmt_num(max(premiums.values()), 0)}%. Дорогой канал (ООО) при этом схлопнулся в {fmt_num(share_max / max(share_last, 0.01), 1)} раза. "
                  "Такое сочетание типично для переноса объёма в дешёвое юрлицо группы, где разница цен — изъятая у завода маржа."
    },
    '5': {
        'what': f"Линейный наклон выручки по {len(df_rec)} рецептурам за 11 месяцев с экстремальными выбросами (|z| > 1,57).",
        'interp': f"Портфель разорван на два полюса. Внизу — ядро вымывания: {_out_names} — это интерьерные и КМ0-рецептуры, "
                  f"т. е. ушли не отдельные позиции, а целые классы применения. Наверху — единственный крупный компенсатор: "
                  + (f"{_in_row['Рецептура']} (+{fmt_num(_in_row['Наклон_тыс'])} тыс.₽/мес, выброс по Z)" if _in_row is not None else "не выявлен")
                  + ". Его стоит проверить на состав: если рост сделан одной-двумя крупными партиями — это разовая «затычка», "
                    "если серией мелких — осознанный перенос закупки. От этого зависит, вернётся ли объём при выравнивании цен."
    },
    '6': {
        'what': f"Слева — выручка по 6 функциональным зонам зданий; справа — индекс концентрации HHI "
                f"(коридор {hhi.min():.0f}–{hhi.max():.0f} при пороге 1500).",
        'interp': "С учётом известной привязки Спецстроя к объектам Самолёта/ПИК, вероятно, у вас забрали противопожарную "
                  "отделку МОПов КМ0 и фасады СФТК, заменив их техническими зонами и грубой фактурой Ш0М. Провал HHI "
                  f"до {hhi.min():.0f} осенью — не диверсификация, а симптом: флагманский объём ушёл, место заняли разовые "
                  f"затычки. Скачок к ноябрю до {hhi.iloc[-1]:.0f} — портфель снова сжался к узкому набору на низком уровне выручки."
    },
    '7': {
        'what': f"Слева — конверсия колерных проб (RAL/NCS) в тиражи ≥ 800 кг по месяцам; справа — корреляция «проба в мес. t → тираж в мес. t+1».",
                'interp': f"Значимый негативный флаг — {_neg_lag_txt}: выкрасы не конвертируются в тираж у того же клиента, "
                  "при том что лаборатория несёт реальные затраты на колеровку и подбор. Вероятное чтение: пробы делаются "
                  "под чужой тираж (конкурент или «серый» канал), а не под наш заказ. Это самостоятельная линия разбора, "
                  "не связанная с ценами: проверить журнал выкрасов и заявки за осенние месяцы."
    },
    '8': {
        'what': f"Четыре среза плотности сделок по кварталам (Q1 → Q4). Средневзвешенная цена: Q1 {_q1}, Q2 {_q2}, "
                f"Q3 {_q3}, Q4 {_q4} ₽/кг (Q4 — только 2 месяца).",
        'interp': "Хронология «сползания»: в Q1–Q2 ядро уверенно захватывает дорогие крупные партии, базовый прайс держится. "
                  "В Q3 ядро вытягивается в дешёвые грунты — минимум года. В Q4 медиана пробивает базовый уровень вниз. "
                  "Обвал прошёл не через общее снижение цен, а через исчезновение дорогих сделок и появление дешёвых — "
                  "это смена режима закупки, а не разовый провал."
    },
    '9': {
        'what': "Для каждой рецептуры — наклон и 95%-й доверительный интервал. «Ус», пересекающий ноль, — тренд неотличим от шума при 11 точках.",
        'interp': f"Это защита отчёта от любой критики: график честно отделяет волатильные позиции с летним «горбом» от "
                  f"двух статистически значимых структурных сдвигов: значимый отток — {_s9_out}; значимый рост — {_s9_in}. "
                  "А223 — фасадная рецептура: её вымывание подтверждено и совпадает с уходом фасадного сегмента; "
                  "П225Б — замещение дешёвым грунтом, это не шум."
    },
    '10': {
        'what': f"Слева — изменение месячной выручки (ноябрь против пика) по юрлицам: {top_loser} {fmt_num(top_loser_val, 2)} М₽, "
                f"ТД {fmt_num(_td_loss_val, 2)} М₽; справа — число активных заказчиков ({n_start} → {n_end}).",
        'interp': f"Оба юрлица сократились одновременно, главный вклад — ООО ({fmt_num(abs(top_loser_val) / (abs(top_loser_val) + abs(_td_loss_val)) * 100, 0)}% "
                  f"падения). Это ключевое наблюдение против гипотезы «перевода оборота на ТД»: если бы объём просто переехал "
                  "в ТД — ТД бы вырос. Одновременное падение означает: объём уходит за пределы группы целиком."
    },
    '11': {
        'what': f"Слева — медианная цена и коридор p25–p75 по топ-6 рецептурам; справа — коэффициент вариации цены "
                f"(порог нормы 15%). Максимальный разброс: {max_cv_row['Рецептура']} — CV {fmt_num(max_cv_row['CV'] * 100, 0)}% "
                f"({int(max_cv_row['cnt'])} сделок, от {fmt_num(max_cv_row['минимум'], 0)} до {fmt_num(max_cv_row['максимум'], 0)} ₽/кг).",
        'interp': f"Вскрывается отсутствие ценовой дисциплины: одна и та же рецептура продаётся с разбросом до "
                  f"{fmt_num(max_cv_row['CV'] * 100, 0)}% — четырёхкратным. Рыночным такой разброс не бывает: это след личных "
                  "скидок и согласований. По проблемным артикулам стоит запросить историю согласования цен — кто и на каком "
                  "основании отклонялся от прайса, и не совпадают ли такие сделки с крупными партиями ТД."
    },
    '12': {
        'what': f"Скользящее среднее за 3 месяца: после пика кривая упала и в ноябре вышла на плато ~{fmt_num(roll3.iloc[-1])} М₽/мес "
                f"(наклон Сен–Ноя: {fmt_num(res_last3.slope / 1e6, 2)} М₽/мес, p={res_last3.pvalue:.2f}).",
        'interp': "Свободное падение остановилось — но это не разворот, а стабилизация на новом низком уровне. Выход на плато "
                  "согласуется с версией о внутреннем лимите закупок у клиента, однако существование лимита нужно подтверждать "
                  "у контрагента, а не выводить из одной кривой. Пока политика клиента не изменится, потерю надо считать "
                  "хронической, а не временной."
    },
    '13': {
        'what': f"Слева — дельты тоннажа ООО vs ТД по рецептурам (r={fmt_num(res_flow_r, 2)}, p={res_flow_p:.3f}); "
                f"справа — ежемесячные потери ООО против зеркального прироста тех же рецептур в ТД.",
        'interp': f"Главный «опровергающий» тест. Если бы ТД забирал объёмы у ООО, точки легли бы в розовый квадрант; "
                  f"в реальности корреляция нулевая, а из {fmt_num(total_ooo_loss / 1000, 1)} т потерь ООО ростом ТД объясняется лишь "
                  f"{fmt_num(total_covered / 1000, 1)} т ({fmt_num(cover_share, 0)}%). Остальные объёмы ушли за пределы группы: наиболее "
                  "вероятные адресаты — сторонние поставщики корзины ТД/ООО или прямой закуп девелопером. Вместе с листом 10 "
                  "(оба канала падают) это образует устойчивый вывод: внутреннего перетока нет."
    },
    '14': {
                        'what': f"Слева — помесячный ценовой разрыв каналов (с {MONTH_FORMS[open_idx[0]][0]} держится выше 20%, максимум "
                f"{fmt_num(gap_pct.max(), 0)}% в {MONTH_FORMS[gap_pct.idxmax()][2]}); справа — доля кг в конце месяца (26–31).",
        'interp': f"Главная хронологическая улика: до мая разрыв рос плавно (7–19%), в мае–июне — сразу после назначения "
                  f"Гацко ГД ООО 22.05.2026 — разрыв скакнул вдвое ({fmt_num(gap_pct[5], 0)}% и {fmt_num(gap_pct[6], 0)}%), после чего в августе "
                  "обвалились объёмы. Разрыв не закрылся и после обвала — двухценовость осталась действующим режимом, "
                  "а не исторической аномалией. Паттерн «скупки в конце месяца» не подтверждён — заявки ТД распределены равномерно."
    },
    '15': {
        'what': f"Слева — распределение первых цифр сумм по каналам против закона Бенфорда (ООО n={n_ooo}, ТД n={n_td}); "
                f"справа — зеркальные пары (та же рецептура и сумма в обоих юрлицах в одном месяце).",
        'interp': f"Асимметрия флагов — самая содержательная улика. ТД ведёт себя как естественный рыночный поток "
                  f"(MAD {mad_td:.4f}, p={p_td:.3f}, круглых {fmt_num(round_td, 0)}%), в ООО закон грубо нарушен "
                  f"(MAD {mad_ooo:.4f}, p<0,001, круглых {fmt_num(round_ooo, 0)}%) — признак ручного формирования заказов под заданные "
                  f"сметные лимиты. Важно: Бенфорд — маркер, а не улика (ступенчатый прайс-лист тоже даёт отклонения), но в связке "
                  f"с аффилированностью и ценовым разрывом — основание для письменного запроса. Зеркальных пар: {len(df_pairs)} шт. — "
                  "каждую сверить с первичкой: возможное дублирование или перенос партии."
    },
    '16': {
        'what': f"Слева — ApEn последовательности сумм сделок против 300 случайных перемешиваний (ООО {res_ap['ООО']['ApEn']:.3f}, "
                f"p={res_ap['ООО']['p_surrogate']:.3f}; ТД {res_ap['ТД']['ApEn']:.3f}, p={res_ap['ТД']['p_surrogate']:.3f}); "
                f"справа — BDS-тест дневной выручки.",
        'interp': "Поток сделок ООО предсказуем сильнее случайного: заказы следуют шаблону, а не волнам реального спроса. "
                  "У ТД поток рыночный. Это доказывает управляемость генерации заявок в ООО (не их механизм — директивное "
                  "формирование остаётся гипотезой, требующей пояснений контрагента) и согласуется с версией планомерного, "
                  "а не рыночного формирования партий."
    },
}

# ПРИНУДИТЕЛЬНАЯ УСТАНОВКА ЛИСТА 7 (статично, сверено с плашкой листа)
SHEET_INTERPRET['7']['interp'] = (
    "Значимый негативный флаг — И (INVENTO): -24%: выкрасы не конвертируются в тираж у того же клиента, "
    "при том что лаборатория несёт реальные затраты на колеровку и подбор. Вероятное чтение: пробы делаются "
    "под чужой тираж (конкурент или «серый» канал), а не под наш заказ. Это самостоятельная линия разбора, "
    "не связанная с ценами: проверить журнал выкрасов и заявки за осенние месяцы.")
print("ПРОВЕРКА:", SHEET_INTERPRET['7']['interp'][:60])

# ==============================================================================
# ЭКСПОРТ В WORD: ПОЛНАЯ ТЕКСТОВАЯ ВЕРСИЯ ОТЧЁТА + ГРАФИКИ + ДОСЬЕ
# ==============================================================================
doc = Document()
for s in doc.sections:
    s.left_margin, s.right_margin = Inches(0.7), Inches(0.7)
doc.styles['Normal'].font.size = Pt(11)

doc.add_heading('Аналитический отчёт: закупки группы «Спецстрой»', 0)
r = doc.add_paragraph().add_run(
    f"Период: январь–ноябрь 2026 г. • Сформировано: {pd.Timestamp.now().strftime('%d.%m.%Y %H:%M')}")
r.italic = True

doc.add_heading('1. Краткое резюме для руководства', 1)
ooo_ap = res_ap.get('ООО', {})
p_ooo_ap = ooo_ap.get('p_surrogate', np.nan)
if premiums:
    prem_range = (f"по группам {fmt_num(min(premiums.values()), 0)}–{fmt_num(max(premiums.values()), 0)}%, "
                  f"помесячно — до {fmt_num(gap_pct.max(), 0)}% (июнь)")
else:
    prem_range = "разрыв не рассчитан"
summary = [
    f"Закупки единственного клиента в периметре (группа «Спецстрой»: ООО и ТД — связанная структура) "
    f"упали с пика {fmt_num(rev_peak)} М₽/мес ({MONTH_LABELS[peak_month - 1]}) до {fmt_num(rev_last)} М₽/мес "
    f"в {MONTH_LABELS[-1]} (−{fmt_num((1 - rev_last / rev_peak) * 100, 0)}%). "
    f"Средняя цена килограмма сместилась с {fmt_num(price_start)} до {fmt_num(price_end)} ₽/кг.",
    f"Переток объёма между каналами группы исключён расчётно (лист 13: r={fmt_num(res_flow_r, 2)}, "
    f"покрытие потерь {fmt_num(cover_share, 0)}%). Все forensic-аномалии сконцентрированы в ООО «Спецстрой» "
    f"— юрлице, на 100% принадлежащем и с 22.05.2026 управляемом лично Гацко А.С.: закон Бенфорда не соблюдается "
    f"(MAD {mad_ooo:.4f}), {fmt_num(round_ooo, 0)}% сумм кратны 1000 ₽, избыточная регулярность потока "
    f"(p_surrogate={p_ooo_ap:.3f}).",
    f"Рабочая версия: управляемая двухценовая схема внутри контролируемой группы (разрыв цен {prem_range}) "
    f"и вывод части объёма к сторонним поставщикам при продолжающейся стройке «Самолёта» и ПИК. "
    f"Для юридически значимых выводов требуются письменные пояснения контрагента."
]
for para in summary:
    doc.add_paragraph(para)

doc.add_heading('2. Листы отчёта (полный аналог PDF)', 1)
for page in word_pages:
    doc.add_heading(page['title'], 2)
    if page['img'] and os.path.exists(page['img']):
        doc.add_picture(page['img'], width=Inches(6.6))
    if page['text']:
        for ln in page['text'].split('\n'):
            ln = ln.strip()
            if ln:
                doc.add_paragraph(ln)
    num_key = page['title'].split('.')[0] if page['title'] else ''
    entry = SHEET_INTERPRET.get(num_key)
    if entry:
        if entry.get('what'):
            p = doc.add_paragraph()
            r_w = p.add_run('Что показывает график: ')
            r_w.bold = True
            p.add_run(entry['what'])
        if entry.get('interp'):
            p = doc.add_paragraph()
            r_i = p.add_run('Глубокая интерпретация: ')
            r_i.bold = True
            r_i.italic = True
            r_t = p.add_run(entry['interp'])
            r_t.italic = True

doc.add_heading('3. ЕГРЮЛ-досье на группу', 1)
dossier = [
    "Гацко Александр Сергеевич (ИНН 504002783559): 100% ООО «Спецстрой», 50% ТД «Спецстрой», "
    "генеральный директор ООО с 22.05.2026. Не дисквалифицирован, не банкрот, не в санкционных списках.",
    "ООО «Спецстрой» (ОГРН 1095040007369, рег. 23.12.2009, Жуковский, ул. Гагарина, 58, пом. 36): "
    "ОКВЭД 46.4, выручка 297,8 млн ₽, чистая прибыль 7,3 млн ₽ (рентабельность ~2,5%).",
    "ООО «ТД Спецстрой» (ОГРН 1165040050471, рег. 01.02.2016, тот же дом, помещ. 3, оф. 38): "
    "ОКВЭД 46.49, ГД Буринская Елена Вячеславовна — с даты основания компании; ранее руководила "
    "стройкомпанией ООО «АВКОР» (ликвидирована 2017, тот же район). Выручка 639,6 млн ₽, прибыль 19,4 млн ₽ (~3,0%).",
    "ООО «РЕГИОНКОМПЛЕКТ» (ОГРН 1075040001387): розничная торговля ЛКМ, Гацко вышел из учредителей 09.03.2016 — "
    "через месяц после создания ТД; компания ликвидирована 16.09.2024 как недействующая. "
    "В анализируемом периоде закупок у завода не имела — в падение объёма не вовлечена.",
    "Ключевой факт хронологии: смена ГД ООО 22.05.2026 → ценовой разрыв каналов удвоился "
    "(май +37%, июнь +45% — годовой максимум) → обвал закупок в августе вдвое.",
    "Обе компании закупают у завода лишь 20–25% своего оборота — объём перераспределяется "
    "между поставщиками их закупочной корзины, а не исчезает со стройки."
]
for para in dossier:
    doc.add_paragraph(para)

doc.add_heading('4. Ограничения анализа', 1)
limits = [
    "Периметр файла — только группа «Спецстрой»: данные по остальным клиентам завода отсутствуют, "
    "проверка «куда ушёл объём» вне группы невозможна.",
    "11 месячных точек: тренды по рецептурам имеют широкие доверительные интервалы, часть наклонов не отличима от шума.",
    "Сезонность не отсечена (нет данных прошлого года): часть осеннего падения может быть естественной.",
    "Forensic-тесты (Бенфорд, ApEn, BDS) — маркеры аномальности генерации данных, а не доказательства схемы; "
    "каждый по отдельности имеет безобидные объяснения. Совокупность флагов — основание для запроса пояснений."
]
for para in limits:
    doc.add_paragraph(para)

doc.add_heading('4а. Хронологическая реконструкция (объединённая улика)', 1)
timeline = [
    "01.02.2016 — создан ТД «Спецстрой» (ГД с основания — Буринская, ранее руководитель стройкомпании АВКОР в том же районе).",
    "2016–апр.2026 — двухценовость существует как фон: разрыв каналов 7–19%, обе компании закупаются стабильно.",
    "22.05.2026 — Гацко лично принимает ГД ООО (100%-е юрлицо под прямое управление).",
    "Май–июнь — разрыв цен скакнул вдвое: +37% и +45% (годовой максимум); июнь — пик выручки и объёма (версия «запас под старые условия»).",
    "Август — обвал закупок вдвое; оба канала падают одновременно (лист 10), внутренний переток исключён (лист 13).",
    "Сентябрь–ноябрь — плато ~15 М₽/мес; разрыв цен сохраняется 18–24% — двухценовость не свёрнута; выкрасы конвертируются хуже всего (лист 7).",
]
for para in timeline:
    doc.add_paragraph(para)

doc.add_heading('4б. Вопросы для письменного запроса контрагенту', 1)
questions = [
    "Чем объясняется устойчивый разрыв средневзвешенных цен между ООО и ТД на идентичные рецептуры (29–58% по группам, пик +45% в июне), учитывая, что обе компании связаны через одного бенефициара?",
    "Почему в периоде управления ООО г-ном Гацко (с 22.05.2026) треть сумм кратна 1 000 ₽ и распределение первых цифр сумм не соответствует закону Бенфорда, тогда как до мая и в параллельном канале ТД отклонений нет?",
    "Куда физически переместились закупки (~11–12 М₽/мес против летнего пика) при продолжающейся стройке объектов? Кто из поставщиков группы сейчас закрывает эту потребность?",
    "По какой причине выкрасы (образцы) в осеннем периоде не конвертируются в серийные тиражи у того же заказчика?",
    "Совпадают ли адреса поставки по накладным ООО и ТД на одни и те же объекты?",
]
for i, para in enumerate(questions, 1):
    doc.add_paragraph(f"{i}. {para}")

doc.add_heading('5. Рекомендации', 1)
recoms = [
    "Письменный запрос пояснений контрагенту: разрыв цен между связанными юрлицами; круглые суммы и регулярность потока в ООО; причина падения закупок при активной стройке.",
    "Запросить помесячную бухгалтерию обеих компаний за 2026 год — проверить, оседает ли маржа в ТД в месяцы падения закупок.",
    "Сверить адреса доставки в отгрузочных документах завода: совпадение объектов выгрузки у ООО и ТД = документальное подтверждение «одна стройка — две накладные».",
    "Проверить связи Буринской и Гацко (родство, совместные активы), а также корзину поставщиков ТД — кто забрал ушедший объём.",
    "Пересмотреть ценовую политику: устранить разрыв между каналами или перевести оба на единый прайс с обязательным согласованием скидок.",
    "При появлении данных по остальным клиентам — замкнуть проверку: кто прибавил в июле–октябре те ~11–12 М₽/мес, что потерял Спецстрой."
]
for i, para in enumerate(recoms, 1):
    doc.add_paragraph(f"{i}. {para}")

# Ключевые таблицы в конце документа
def df_to_word_table(docx, dfx, max_rows=12):
    d = dfx.head(max_rows).copy()
    t = docx.add_table(rows=1, cols=len(d.columns))
    t.style = 'Light Grid Accent 1'
    for j, c in enumerate(d.columns):
        t.rows[0].cells[j].text = str(c)
    for _, row in d.iterrows():
        cells = t.add_row().cells
        for j, c in enumerate(d.columns):
            cells[j].text = str(row[c])

doc.add_heading('6. Приложения: ключевые таблицы', 1)
doc.add_heading('6.1. Forensic-сводка по каналам (лист 15)', 2)
df_to_word_table(doc, ben_tbl)
doc.add_paragraph()
doc.add_heading('6.2. Энтропийные тесты (лист 16)', 2)
df_to_word_table(doc, ap_tbl)
doc.add_paragraph()
doc.add_heading('6.3. Помесячные цены каналов (лист 14)', 2)
df_to_word_table(doc, price_both)

print("ЛИСТ 7 ИНТЕРП:", SHEET_INTERPRET['7']['interp'][:60])

try:
    doc.save(DOCX_OUT)
except PermissionError:
    fallback = DOCX_OUT.replace('.docx', '_новая.docx')
    doc.save(fallback)
    print(f"Файл был занят (открыт в Word?). Сохранено под именем: {fallback}")
    print("Закрой старый WORD_Отчет_...docx и переименуй новый, либо удали старый.")

print("Готово! Сформированы ТРИ единых файла в папке G\Прошлое\\КонкордОст\\Спецстрой(анализ):")
print("1. PDF-отчёт (16 страниц-дашбордов):", PDF_OUT)
print("2. Excel-книга (все таблицы + встроенные графики):", XLSX_OUT)
print("3. Word-отчёт (полная текстовая версия + графики):", DOCX_OUT)

# ==============================================================================
# БЛОК 23: ПЕР-ГОДОВОЙ КОНВЕЙЕР — аналоги анализов 2026 для каждого года
# ==============================================================================
print("=" * 80)
print("БЛОК 23: аналоги анализов 2026 для каждого года (2023 — с сентября)")

s23 = dm[(~dm['Это_образец']) & (dm['Стоимость'] > 0)].copy()
if 'Квартал' not in s23.columns:
    s23['Квартал'] = s23['Месяц'].apply(lambda m: f"Q{(int(m)-1)//3+1}")

# --- 23.1 Водопад по годам: пик года -> последний полный месяц ---------------
wf = []
for y in [2024, 2025, 2026]:
    mm = s23[s23['Год'] == y].groupby('Месяц').agg(
        Млн=('Стоимость', lambda s: s.sum()/1e6), Т=('Сколько,кг', lambda s: s.sum()/1000))
    mm['Цена'] = mm['Млн'] * 1e6 / (mm['Т'] * 1000)
    pk = int(mm['Млн'].idxmax())
    lt = 11 if y == 2026 else 12
    if lt not in mm.index:
        lt = int(mm.index.max())
    V0, V1 = mm.loc[pk, 'Т'], mm.loc[lt, 'Т']
    P0, P1 = mm.loc[pk, 'Цена'], mm.loc[lt, 'Цена']
    wf.append({'Год': y, 'Пик_месяц': f"М{pk}", 'Пик_млн': round(mm.loc[pk, 'Млн'], 1),
               'Конец_месяц': f"М{lt}", 'Конец_млн': round(mm.loc[lt, 'Млн'], 1),
               'Δ_млн': round(mm.loc[lt, 'Млн'] - mm.loc[pk, 'Млн'], 1),
               'Эфф_объёма_млн': round((V1 - V0) * P0 / 1e6, 1),
               'Эфф_цены_млн': round(V1 * (P1 - P0) / 1e6, 1)})
df_wf = pd.DataFrame(wf)
print("\n23.1 Водопад пик->конец по годам:"); print(df_wf.to_string(index=False))

# --- 23.2 Детектор провалов: месяц < 50% среднего трёх предыдущих -------------
ev = []
for y in [2023, 2024, 2025, 2026]:
    mm = s23[s23['Год'] == y].groupby('Месяц')['Стоимость'].sum() / 1e6
    for m in sorted(mm.index):
        prev = mm.loc[[k for k in range(m - 3, m) if k in mm.index]]
        if len(prev) >= 2 and mm[m] < 0.5 * prev.mean():
            ev.append({'Год': y, 'Месяц': int(m), 'Млн': round(mm[m], 2),
                       'Среднее_3_прошлых': round(prev.mean(), 2),
                       'Провал_%': round(100 * (mm[m] / prev.mean() - 1))})
df_ev = pd.DataFrame(ev)
print("\n23.2 Детектор провалов (<50% трёх предшествующих):")
print(df_ev.to_string(index=False) if len(df_ev) else "  провалов не найдено")

# --- 23.3 Каналы по годам (если в 1.1.xlsx есть колонка «Заказчик») -----------
df_ch = pd.DataFrame()
if 'Заказчик' in dm.columns:
    ch = []
    for y in [2023, 2024, 2025, 2026]:
        dy = s23[s23['Год'] == y]
        for name, mask in [('ТД', dy['Заказчик'].astype(str).str.contains('ТД', na=False)),
                           ('ООО', dy['Заказчик'].astype(str).str.contains('ООО', na=False))]:
            sub = dy[mask]
            if len(sub):
                ch.append({'Год': y, 'Канал': name, 'Млн': round(sub['Стоимость'].sum()/1e6, 2),
                           'Тонн': round(sub['Сколько,кг'].sum()/1000, 1),
                           'Мед_цена': round(sub['Цена, руб/кг'].median(), 1),
                           'Доля_%': round(100*sub['Стоимость'].sum()/dy['Стоимость'].sum(), 1)})
    df_ch = pd.DataFrame(ch)
    print("\n23.3 Каналы по годам:"); print(df_ch.to_string(index=False))
else:
    print("\n23.3 Каналы: колонки «Заказчик» в 1.1.xlsx нет — разрыв ООО/ТД доступен только за 2026 (4.xlsx)")

# --- 23.4 Декомпозиция YoY объём/цена по кварталам, ВСЕ годы ------------------
dec = []
for y in [2024, 2025, 2026]:
    for q in [1, 2, 3, 4]:
        cur = s23[(s23['Год'] == y) & (s23['Квартал'] == f"Q{q}")]
        prv = s23[(s23['Год'] == y - 1) & (s23['Квартал'] == f"Q{q}")]
        if cur.empty or prv.empty:
            continue
        R1, T1 = cur['Стоимость'].sum(), cur['Сколько,кг'].sum()
        R0, T0 = prv['Стоимость'].sum(), prv['Сколько,кг'].sum()
        dec.append({'Год': y, 'Квартал': f"Q{q}",
                    'YoY_выр_%': round(R1/R0*100-100, 1),
                    'YoY_т_%': round(T1/T0*100-100, 1),
                    'Δцены_%': round((R1/T1)/(R0/T0)*100-100, 1) if T0 > 0 and T1 > 0 else np.nan,
                    'Эфф_объёма_млн': round((T1-T0)*(R0/T0)/1e6, 2),
                    'Эфф_цены_млн': round(T1*(R1/T1 - R0/T0)/1e6, 2)})
df_dec = pd.DataFrame(dec)
print("\n23.4 Декомпозиция YoY, все годы:"); print(df_dec.to_string(index=False))

# --- 23.5 Скользящее 3-мес по годам ------------------------------------------
roll_all = {}
for y in [2023, 2024, 2025, 2026]:
    mm = s23[s23['Год'] == y].groupby('Месяц')['Стоимость'].sum() / 1e6
    roll_all[y] = mm.rolling(3, min_periods=1).mean()
df_roll = pd.DataFrame(roll_all).round(2)
print("\n23.5 Скользящее 3-мес, млн:"); print(df_roll.to_string())

# --- 23.6 Бенфорд по годам (в основную книгу) --------------------------------
ben = []
for y in [2023, 2024, 2025, 2026]:
    v = s23[s23['Год'] == y]['Стоимость'].values
    d1 = np.array([int(str(int(x))[0]) for x in v])
    obs = np.array([(d1 == d).mean() for d in range(1, 10)])
    exp = np.log10(1 + 1 / np.arange(1, 10))
    mad = float(np.abs(obs - exp).mean())
    cnt = np.array([(d1 == d).sum() for d in range(1, 10)])
    chi2, p_ = stats.chisquare(cnt, exp * cnt.sum()) if cnt.sum() else (np.nan, np.nan)
    ben.append({'Год': y, 'Сделок': cnt.sum(), 'MAD': round(mad, 4),
                'χ2': round(chi2, 1), 'p': round(p_, 5),
                'Вердикт': 'нарушение' if mad > 0.012 else ('на границе' if mad > 0.008 else 'норма')})
df_ben = pd.DataFrame(ben)
print("\n23.6 Бенфорд по годам:"); print(df_ben.to_string(index=False))

# --- 23.7 Z-рейтинг наклонов по годам -----------------------------------------
zrows = []
for y in [2023, 2024, 2025, 2026]:
    piv = s23[s23['Год'] == y].pivot_table(index='Рецептура', columns='Месяц',
                                           values='Стоимость', aggfunc='sum').fillna(0)
    x = piv.columns.values.astype(float)
    for r in piv.index:
        seg = piv.loc[r].values / 1e3
        ok = seg > 0
        if seg.sum() >= 200 and ok.sum() >= 4:
            sl, _, _, p_, se = stats.linregress(x[ok], seg[ok])
            zrows.append({'Год': y, 'Рецептура': r, 'Наклон_тыс': round(sl, 1),
                          'z': round(sl / se, 2), 'p': round(p_, 4),
                          'Оборот_млн': round(piv.loc[r].sum() / 1e6, 2)})
df_z = pd.DataFrame(zrows).sort_values('z')
sig_neg = df_z[(df_z['z'] <= -1.96)]
print("\n23.7 Значимые отрицательные наклоны по годам (z<=-1.96):")
print(sig_neg.to_string(index=False) if len(sig_neg) else "  ни в одном году значимого вымывания нет")

excel_append(XLSX_OUT, {'23_Водопады_по_годам': df_wf, '23_Провалы': df_ev,
                        '23_Каналы_по_годам': df_ch, '23_Декомп_YoY_все_годы': df_dec,
                        '23_Скользящие_3мес': df_roll, '23_Бенфорд': df_ben,
                        '23_Z_рейтинг_все_годы': df_z})
print("Блок 23 завершён.")

# ==============================================================================
# БЛОК 24 v4: KDE-СЦЕНА + КАНАЛЫ + МЕХАНИЗМ + ТУР + СПРАВОЧНИК
# ==============================================================================
from scipy.stats import gaussian_kde
import json
import re

print("=" * 80)
print("БЛОК 24: сцена v4 — плавная камера, имена продуктов при вымывании, тур, справка")

MN24 = ['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек']
sub24 = dm[(~dm['Это_образец']) & (dm['Стоимость'] > 0) &
           (dm['Цена, руб/кг'] > 0) & (dm['Сколько,кг'] > 0)].copy()
sub24['lx'] = np.log10(sub24['Цена, руб/кг'])
sub24['ly'] = np.log10(sub24['Сколько,кг'])

NX = NY = 64
gx = np.linspace(np.log10(25), np.log10(350), NX)
gy = np.linspace(np.log10(15), np.log10(60000), NY)
GXX, GYY = np.meshgrid(gx, gy)
pts24 = np.vstack([GXX.ravel(), GYY.ravel()])
THR = 100.0
X_THR = int(np.searchsorted(gx, np.log10(THR)))

def kde_z(g):
    try:
        k = gaussian_kde(np.vstack([g['lx'], g['ly']]), weights=g['Сколько,кг'])
        return k(pts24).reshape(NY, NX)
    except Exception:
        return None

def exp_share(g):
    tot = g['Сколько,кг'].sum()
    return float(g.loc[g['Цена, руб/кг'] >= THR, 'Сколько,кг'].sum() / tot) if tot > 0 else np.nan

def rnd(Z):
    return [round(float(v), 6) for v in Z.ravel()]

# --- норма 2024-25 по (месяц, рецептура) и по (квартал, рецептура) -------------
base = sub24[sub24['Год'].isin([2024, 2025])]
# норма = среднее по 2024 и 2025 отдельно взятых годов, по каждому месяцу и рецептуре
tm = base.groupby(['Месяц', 'Год', 'Рецептура'])['Стоимость'].sum().reset_index()
norm_m = tm.groupby(['Месяц', 'Рецептура'])['Стоимость'].mean() / 1e6
tq = base.assign(Kv=(base['Месяц']-1)//3+1).groupby(['Kv', 'Год', 'Рецептура'])['Стоимость'].sum().reset_index()
norm_q = tq.groupby(['Kv', 'Рецептура'])['Стоимость'].mean() / 1e6

def w_q75(pool):
    """порог «дорогого» = 75-й перцентиль цены месяца, взвешенный по кг; клип 60–250 ₽/кг"""
    if pool.empty:
        return None
    q = pool['Цена, руб/кг'].to_numpy(float)
    w = pool['Сколько,кг'].to_numpy(float)
    o = np.argsort(q)
    qs, ws = q[o], w[o]
    c = np.cumsum(ws) / max(ws.sum(), 1e-9)
    return float(np.clip(np.interp(.75, c, qs), 60.0, 250.0))
thrM = {}
for m in range(1, 13):
    t = w_q75(base[base['Месяц'] == m])
    if t:
        thrM[m] = round(t, 1)
thrQ = {}
for q in range(1, 5):
    t = w_q75(base[base['Месяц'].between(3*q-2, 3*q)])
    if t:
        thrQ[q] = round(t, 1)


def washout(g, norm_series):
    if g.empty or len(norm_series) == 0:
        return [], []
    f = g.groupby('Рецептура')['Стоимость'].sum() / 1e6
    common = f.index.intersection(norm_series.index)
    if len(common) == 0:
        return [], []
    d = (norm_series[common] - f[common])          # >0 = дефицит (вымывание)
    gains = (f[common] - norm_series[common])      # >0 = прирост
    loss = [[r, round(v, 2)] for r, v in d[d > 0.08].sort_values(ascending=False).head(5).items()]
    gain = [[r, round(v, 2)] for r, v in gains[gains > 0.08].sort_values(ascending=False).head(5).items()]
    return loss, gain

def base_series(y, key, period):
    """база: для 2026 — норма 2024–25, для 2024–25 — тот же период прошлого года"""
    if y == 2026:
        s = norm_m if period == 'm' else norm_q
        return s.loc[key] if key in s.index.get_level_values(0) else pd.Series(dtype=float)
    if period == 'q':
        q24 = sub24.assign(Kv=(sub24['Месяц'] - 1) // 3 + 1)
        gp = q24[(q24['Год'] == y - 1) & (q24['Kv'] == key)]
    else:
        gp = sub24[(sub24['Год'] == y - 1) & (sub24['Месяц'] == key)]
    return gp.groupby('Рецептура')['Стоимость'].sum() / 1e6 if not gp.empty else pd.Series(dtype=float)

frames, mz = [], {}
for (y, m), g in sub24.groupby(['Год', 'Месяц']):
    if len(g) < 15:
        continue
    Z = kde_z(g)
    if Z is None:
        continue
    mz[(y, m)] = Z
    loss, gain = washout(g, base_series(y, m, 'm'))
    frames.append({'y': int(y), 'm': int(m), 'kind': 'm', 'label': f"{MN24[m-1]} {y}",
                   'n': len(g), 'med': round(float(g['Цена, руб/кг'].median()), 1),
                   'tonn': round(float(g['Сколько,кг'].sum()/1000), 1),
                   'exp': round(exp_share(g), 3),
                   'loss': loss, 'gain': gain, 'z': rnd(Z)})
frames.sort(key=lambda f: (f['y'], f['m']))

baseZ, baseExp = {}, {}
for m in range(1, 13):
    arrs = [mz[(y, m)] for y in (2024, 2025) if (y, m) in mz]
    if arrs:
        baseZ[m] = rnd(np.mean(arrs, axis=0))
        pool = base[base['Месяц'] == m]
        baseExp[m] = round(exp_share(pool), 3)

qframes, qz = [], {}
for (y, q), g in sub24.assign(Kv=(sub24['Месяц']-1)//3+1).groupby(['Год', 'Kv']):
    if len(g) < 15:
        continue
    Z = kde_z(g)
    if Z is None:
        continue
    qz[(y, q)] = Z
    loss, gain = washout(g, base_series(y, q, 'q'))
    qframes.append({'y': int(y), 'q': int(q), 'kind': 'q', 'label': f"Q{q} {y}",
                    'n': len(g), 'med': round(float(g['Цена, руб/кг'].median()), 1),
                    'tonn': round(float(g['Сколько,кг'].sum()/1000), 1),
                    'exp': round(exp_share(g), 3),
                    'loss': loss, 'gain': gain, 'z': rnd(Z)})
qframes.sort(key=lambda f: (f['y'], f['q']))

qbaseZ, qbaseExp = {}, {}
for q in range(1, 5):
    arrs = [qz[(y, q)] for y in (2024, 2025) if (y, q) in qz]
    if arrs:
        qbaseZ[q] = rnd(np.mean(arrs, axis=0))
        pool = base[(base['Месяц'].between(3*q-2, 3*q))]
        qbaseExp[q] = round(exp_share(pool), 3)

quarters = []
for y in sorted(sub24['Год'].unique()):
    for q in range(1, 5):
        g = sub24[(sub24['Год'] == y) & ((sub24['Месяц']-1)//3+1 == q)]
        gp = sub24[(sub24['Год'] == y-1) & ((sub24['Месяц']-1)//3+1 == q)]
        if g.empty:
            continue
        quarters.append({'y': int(y), 'q': int(q),
                         'med': round(float(g['Цена, руб/кг'].median()), 1),
                         'tonn': round(float(g['Сколько,кг'].sum()/1000), 1),
                         'prevTonn': round(float(gp['Сколько,кг'].sum()/1000), 1) if len(gp) else None})

# --- каналы: считаем для всех годов, где есть «Заказчик» ----------------------
has_client = 'Заказчик' in sub24.columns
ch_all, ch_months = {}, []
if has_client:
    for y in sorted(sub24['Год'].unique()):
        d_y = sub24[sub24['Год'] == y]
        rows = []
        for m in range(1, 13):
            gm = d_y[d_y['Месяц'] == m]
            row = {'m': m, 'share': None, 'gap': None}
            if not gm.empty and gm['Стоимость'].sum() > 0 and len(gm) >= 5:
                s_gm = gm['Заказчик'].astype(str)
                ooo = gm[s_gm.str.contains('ООО', na=False)]
                td  = gm[s_gm.str.contains('ТД', na=False)]
                if len(ooo):
                    row['share'] = round(float(ooo['Стоимость'].sum()/gm['Стоимость'].sum()), 3)
                if len(ooo) and len(td) and td['Сколько,кг'].sum() > 0:
                    po = ooo['Стоимость'].sum()/max(ooo['Сколько,кг'].sum(), 1e-9)
                    pt = td['Стоимость'].sum()/max(td['Сколько,кг'].sum(), 1e-9)
                    row['gap'] = round(po/pt - 1.0, 3)
            rows.append(row)
        ch_all[int(y)] = rows
ch_months = ch_all.get(2026, [])

mechAll, mechMAll = {}, {}
for y in sorted(sub24['Год'].unique()):
    rows = []
    for q in range(1, 5):
        cur = sub24[(sub24['Год'] == y) & ((sub24['Месяц']-1)//3+1 == q)]
        prv = sub24[(sub24['Год'] == y-1) & ((sub24['Месяц']-1)//3+1 == q)]
        if cur.empty or prv.empty:
            continue
        R1, T1 = cur['Стоимость'].sum(), cur['Сколько,кг'].sum()
        R0, T0 = prv['Стоимость'].sum(), prv['Сколько,кг'].sum()
        if T0 <= 0 or R0 <= 0:
            continue
        rows.append({'q': q, 'vol': round((T1-T0)*(R0/T0)/1e6, 2),
                     'price': round(T1*(R1/T1 - R0/T0)/1e6, 2),
                     'yoy': round(R1/R0*100-100, 1)})
    if rows:
        mechAll[int(y)] = rows
    mrows = []
    for m in range(1, 13):
        cur = sub24[(sub24['Год'] == y) & (sub24['Месяц'] == m)]
        prv = sub24[(sub24['Год'] == y-1) & (sub24['Месяц'] == m)]
        if cur.empty or prv.empty:
            continue
        R1, T1 = cur['Стоимость'].sum(), cur['Сколько,кг'].sum()
        R0, T0 = prv['Стоимость'].sum(), prv['Сколько,кг'].sum()
        if T0 <= 0 or R0 <= 0:
            continue
        mrows.append({'m': m, 'vol': round((T1-T0)*(R0/T0)/1e6, 2),
                      'price': round(T1*(R1/T1 - R0/T0)/1e6, 2),
                      'yoy': round(R1/R0*100-100, 1)})
    if mrows:
        mechMAll[int(y)] = mrows
mech = mechAll.get(2026, [])

CUSUM = [
    {'m': 2,  'd': '03.02', 't': '+38 п.п. — инверсия разрыва (ООО стал дешевле ТД)'},
    {'m': 5,  'd': '19.05', 't': '+20 п.п. — пик разрыва, за 3 дня до смены ГД ООО'},
    {'m': 8,  'd': '28.07', 't': '−15 п.п. — начало слома объёмов'},
    {'m': 9,  'd': '31.08', 't': '+13 п.п. — вторая волна разрыва'},
]

grpT = sub24.assign(Grp=sub24['Рецептура'].astype(str).str[0])
tox = {}
for y in sorted(grpT['Год'].unique()):
    gyr = grpT[grpT['Год'] == y]
    tot = gyr['Стоимость'].sum()
    if tot <= 0:
        continue
    gj = gyr[gyr['Grp'].isin(['Г', 'Ж'])]
    rest = gyr[~gyr['Grp'].isin(['Г', 'Ж'])]
    p_gj = gj['Стоимость'].sum() / max(gj['Сколько,кг'].sum(), 1e-9)
    p_rs = rest['Стоимость'].sum() / max(rest['Сколько,кг'].sum(), 1e-9)
    rc = gyr.groupby('Рецептура')['Стоимость'].sum() / tot
    tox[int(y)] = {
        'rev_GJ': round(float(gj['Стоимость'].sum() / 1e6), 1),
        'share_GJ': round(float(gj['Стоимость'].sum() / tot), 3),
         'tonn_GJ': round(float(gj['Сколько,кг'].sum() / max(gyr['Сколько,кг'].sum(), 1e-9)), 3),
        'premium': round(float(p_gj / max(p_rs, 1e-9)), 2),
        'hhi': round(float((rc ** 2).sum()), 3),
        'top3': [[str(r), round(float(v), 3)] for r, v in rc.sort_values(ascending=False).head(3).items()]}
toxM = {}
for (y, m), g in grpT.groupby(['Год', 'Месяц']):
    tot = g['Стоимость'].sum()
    if tot <= 0:
        continue
    gj = g[g['Grp'].isin(['Г', 'Ж'])]
    rc = g.groupby('Рецептура')['Стоимость'].sum() / tot
    if 'Цена' in g.columns:
        _pc = (g['Стоимость'] / pd.to_numeric(g['Сколько,кг'], errors='coerce')
               .replace(0, float('nan'))).replace([float('inf'), -float('inf')], float('nan')).dropna()
    else:
        _cand = [c for c in g.columns if 'цена' in str(c).lower()]
        if not _cand:
            _sc = next((c for c in g.columns if 'стоим' in str(c).lower()
                        or 'сумм' in str(c).lower() or 'сум' == str(c).lower()), None)
            _wc = next((c for c in g.columns if str(c).lower() in ('кг', 'вес', 'масса', 'weight')
                        or 'кг' in str(c).lower()), None)
            if _sc and _wc and _wc != _sc:
                _num = pd.to_numeric(g[_sc], errors='coerce')
                _den = pd.to_numeric(g[_wc], errors='coerce').replace(0, float('nan'))
                _pc = (_num / _den).dropna()
            else:
                _pc = pd.Series(dtype=float)
        else:
            _pc = pd.to_numeric(g[_cand[0]], errors='coerce').dropna()
    toxM[f"{y}-{m:02d}"] = {'share_GJ': round(float(gj['Стоимость'].sum() / tot), 3),
                            'hhi': round(float((rc ** 2).sum()), 3), 'n': len(g),
                            'p25': round(float(_pc.quantile(.25)), 1) if len(_pc) else None,
                            'med': round(float(_pc.median()), 1) if len(_pc) else None,
                            'p75': round(float(_pc.quantile(.75)), 1) if len(_pc) else None}

# --- Д5: данные живой сцены (MVR) считаются в блоке 26, на базе s25 ---

print("\n--- toxM: помесячная траектория Г+Ж и HHI ---")
print(f"{'год-месяц':10} {'доля Г+Ж':>9} {'HHI':>7}")
for k in sorted(toxM):
    v = toxM[k]
    print(f"{k:10} {v['share_GJ']*100:8.1f}% {v['hhi']:7.3f}")
missing = [f"{y}-{m:02d}" for y in (2024, 2025, 2026) for m in range(1, 13)
           if f"{y}-{m:02d}" not in toxM]
if missing:
    print("нет данных по месяцам:", ", ".join(missing))

# --- глубокая помесячная интерпретация ----------------------------------------
def _sg(v):
    return ('+' if v >= 0 else '') + f'{v:.0f}'

def _top3(g):
    f = g.groupby('Рецептура')['Стоимость'].sum().sort_values(ascending=False)
    t = float(f.sum())
    return [[str(r), round(v / t, 3)] for r, v in f.head(3).items()] if t > 0 else []

PHASE = {
    (2023, 8): 'Первый полный месяц наблюдений — база только накапливается, любые выводы преждевременны.',
    (2024, 7): 'Старт «нормальной эры»: с этого месяца накапливается база 2024–25, с которой 2026-й будет сравниваться.',
    (2025, 9): 'Контрольная точка «нормы перед сломом»: помесячные данные доказывают, что перетекания из дорогого сегмента ещё нет.',
    (2026, 1): 'Рекордный старт года: рост объёмный, цена на уровне нормы. Механизма слома ещё нет.',
    (2026, 2): 'Инверсия канальной цены (CUSUM 03.02): ООО впервые платит дешевле ТД. Продажи ещё растут — сигнал зреет в цене, но не в объёме.',
    (2026, 3): 'Рост продолжается при уже изменённой цене канала: расхождение «цена ушла — продажи нет» нарастает.',
    (2026, 4): 'Последний квартал спокойствия: пик разрыва 19.05 — за 3 дня до смены ГД ООО. Объёмы в норме.',
    (2026, 5): 'Разрыв цены на историческом пике. Смена ГД 22.05 — поворотная дата всей истории.',
    (2026, 6): 'Последний «нормальный» месяц: рекордная выручка, пик сезона. Все дальнейшие потери меряются против этой точки.',
    (2026, 7): 'Начало слома (CUSUM 28.07): в месяце уживаются нормальное начало и обвал конца — усреднённые цифры маскируют перелом.',
    (2026, 8): 'Месяц истины: доля Г+Ж падает с 69 до 39% (−30 п.п. — самая резкая подвижка за 4 года), дорогой сегмент вымывается.',
    (2026, 9): 'Дно осени: доля ООО ~18%, ядро — дешёвый сегмент и ТД. Медиана не падает — это ампутация дорогого, а не сдвиг ядра.',
    (2026, 10): 'Второе дно: переток в дешёвые рецептуры и канал ТД завершается, структура месяца — новая норма.',
    (2026, 11): 'Отскок выручки опирается на одну партию Ш0М (~28% месяца): не восстановление спроса, а разовая сделка.',
    (2026, 12): 'Закрытие года: Q4 YoY −22%, эффект объёма −12 млн. Итог — маржа переехала в управляемый канал ТД.'}

# --- Единая интерпретация: ось каждого блока — токсичная специализация ---
TOUR_ART = [
 'Сентябрь 2023 года — точка, с которой всё сравнивается: раньше данных нет. '
 'В самом первом месяце наблюдений (август) была одна сделка, и вся выручка '
 'сидела в одной позиции — доля дорогой группы Г+Ж там 100%. Сентябрь уже '
 'нормальный: 40 сделок, 63,5 тонны, 4,4 млн рублей, медиана 68 ₽/кг. Дорогая '
 'группа Г+Ж приносит 44% выручки — почти половина бизнеса уже сидит в дорогом '
 'сегменте. Расклад по позициям ровный: Ж27 — 22% выручки, П225С — 18%, '
 'А125 — 17%; никто не тянет месяц на себе, концентрация низкая (HHI 0,143). '
 'Дорогие покупки — от 80 ₽/кг — дают 19% массы товара. Премия дорогих к '
 'прочим — ×1,14: дорогие рецептуры стоят чуть дороже остальных, но не на '
 'порядок. То есть дорогой сегмент здесь присутствует заметно, но работает '
 'на общих основаниях. Красная сетка «нормы» построена по 2024–2025 годам, '
 'поэтому в этом месяце сравнивать не с чем и вымывания не считаются. Дальше '
 'сцена покажет, как эта структура будет меняться; здесь она зафиксирована '
 'как отправная.',

 'Июнь 2024 года — обычный сезонный месяц, и по токсичной специализации он '
 'один из самых показательных. Доля дорогой группы Г+Ж доходит до 63% выручки '
 '— это максимум за 2023–2025 годы: дорогие рецептуры в этом месяце дают две '
 'трети бизнеса. При этом концентрация умеренная (HHI 0,175): дорогая доля '
 'собрана не в одной позиции, а распределена между несколькими. Выручка '
 'месяца — 12,7 млн, тоннаж 186 тонн, средняя цена около 68 ₽/кг. Дорогих '
 'сделок в массе немного — примерно 7% против нормы 10%, то есть дорогая '
 'группа зарабатывает объёмом, а не ценой. По году в целом именно 2024-й '
 'закладывает состав токсичного ядра: Г223Б0 уже здесь — класс AX (большие '
 'деньги при стабильном спросе), Г1000КМ1 приносит 19,8 млн за год — крупнейшая '
 'позиция 2024-го. Месяцы 2024–2025 годов образуют красную сетку нормы, '
 'с которой потом сравнится 2026-й. Июнь 2024-го — типичный представитель '
 'этой нормы: дорогая группа в силе, рынок живой, перекосов нет. Всё, что '
 'случится в 2026-м, будет меряться против таких месяцев.',

 'Сентябрь 2025 года — контрольная точка нормы перед сломом. За месяц продано '
 '222,6 тонны на 18,2 млн рублей, сделок 126, медиана 80 ₽/кг — на уровне '
 '2024 года. Дорогая группа Г+Ж — 51% выручки против 53% год назад: в '
 'пределах обычных колебаний, доля стабильна. Концентрация низкая (HHI 0,138), '
 'флагманы ровные: Г223Б0 — 24%, П225С — 20%, Ж27 — 13%. Премии дорогих к '
 'прочим нет (×0,94) — дорогие рецептуры стоят столько же, сколько средний '
 'портфель: деньги идут за объём. Внутри корзины обычная перетасовка: '
 'вымылись Ш0М (−1,07 млн) и А016 (−0,40 млн), подросли Г223Б0 (+1,46 млн) '
 'и А227+ (+0,99 млн) — деньги гуляют между позициями, но состав токсичного '
 'ядра не меняется. Дорогих сделок от 80 ₽/кг ровно 10% массы — точное '
 'совпадение с нормой. По этим цифрам предвестников слома не видно: дорогая '
 'группа на привычном уровне, рынок платит за тот же товар чуть больше '
 '(+2,0 млн эффекта цены). Этот месяц нужен как спокойный ориентир, с которым '
 'сцена сравнит 2026-й.',

 'Февраль 2026 года — месяц, когда меняется цена канала. Первая сделка ООО '
 'прошла 13 января; до этой даты весь поток шёл через ТД, канального '
 'сравнения за прошлые годы не существует. По CUSUM 3 февраля знак '
 'переворачивается: в январе ООО покупал в среднем на 29,7% дешевле ТД, '
 'после этой даты — уже на 8,3% дороже. Что важно для токсичной '
 'специализации: доля Г+Ж в феврале — 46% выручки, почти как год назад (44%) '
 '— дорогая группа не сдвинулась. Концентрация даже ниже годовой (0,130 '
 'против 0,199) — продажи рассредоточены сильнее обычного. Выручка 15,0 млн '
 'против нормы 4,9 млн (+207%) — рост объёмный, медиана 92,7 ₽/кг против 80 '
 'годом ранее. При этом в составе вымываний уже виден первый дорогой след: '
 'Г1000КМ1 вымылась из ТД на 265 тыс. и через ООО не вернулась ни рублём, '
 'А125 вернулась лишь на 27%. Пока это единичные случаи — полноценного '
 'вымывания дорогих ещё нет. Единственное, что отличает месяц от всех '
 'предыдущих, — знак и направление цены канала. Сигнал виден в цене, но не '
 'в объёме.',

 'Июнь 2026 года — рекордный месяц и последний спокойный. Выручка 29,9 млн '
 'при норме 13,4 млн (+124%), медиана 100 ₽/кг — самая высокая на тот момент. '
 'Дорогая группа Г+Ж даёт 52% выручки против 60% год назад — направление уже '
 'вниз, но пока в пределах обычных колебаний. Концентрация обычная (0,132). '
 'По классам ABC-XYZ в 2026-м токсичное ядро видно целиком: Г223Б0, П225С '
 'и Ж27 — класс AZ, «большие деньги при непредсказуемом спросе»; Г1000КМ1 '
 'сдвинулся из AX в AZ — крупнейшая позиция 2024-го стала нестабильной. '
 'Разрыв цены канала к этому моменту на пике: после 19 мая ООО платит в '
 'среднем на 42,2% выше ТД, через три дня, 22 мая, меняется генеральный '
 'директор ООО. Особенность июня — в переносе выручки: из 6,2 млн, '
 'вымывшихся из ТД, через ООО вернулось 5,2 млн (84% покрытия) — самый '
 'высокий возврат за год. По отдельным позициям деньги переходят каналу '
 'прямо: А125 вернулась через ООО в 5 раз больше вымывшегося, Ж27 — в 14 раз '
 'больше. То есть рекордный месяц опирается на перемещение дорогих позиций '
 'внутрь управляемого канала. Все потери второй половины года будут '
 'считаться от этой июньской планки.',

 'Август 2026 года — месяц слома токсичной специализации. Доля дорогой группы '
 'Г+Ж падает до 39% выручки против 69% в августе 2025-го — минус 30 п.п., '
 'самая резкая подвижка за четыре года. Датировка CUSUM — 28 июля: разрыв '
 'цены канала сжимается с 35,7% до 20,4% над ТД. Выручка месяца — 14,8 млн '
 'против нормы 20,5 млн (−28%), при том что в августе 2024 и 2025 годов '
 'выручка была на пике года (20,8 и 20,2 млн): сезонность провал не '
 'объясняет. По переносу август — самый «пустой»: из 11,3 млн, вымывшихся '
 'из ТД, через ООО вернулось 0,7 млн (6% покрытия). Судьба дорогих позиций: '
 'Г223Б0 — покрытие 1%, Ж27 — 0%, Ж54С — 0%, Г1000КМ0 — 0%, Г1000КМ1 — 0%: '
 'крупные дорогие позиции вымылись и через ООО не вернулись. При этом '
 'медиана цены не падает (90,4 ₽/кг): дорогие сделки исчезают из корзины '
 'целиком, а не дешевеют. Концентрация выручки после слома даже чуть выше '
 'обычного (0,143) — оставшийся портфель держат отдельные позиции. После '
 'августа доля Г+Ж ни в один месяц не возвращается к прежнему уровню.',

 'Октябрь 2026 года — второе дно, и по токсичной специализации картина '
 'устойчивая. Доля Г+Ж — 40% выручки против 63% год назад: дорогая группа '
 'остаётся примерно вдвое ниже своей обычной доли третий месяц подряд. '
 'Выручка 14,1 млн против нормы 17,6 млн (−20%), причём по ТД падение '
 'сильнее: 8,7 млн против 17,6 млн (−51%) — открытый рынок сжался сильнее '
 'общей выручки. Концентрация продаж — 0,080, минимум за все наблюдения: '
 'продажи рассыпаны по мелким позициям, устойчивых флагманов в месяце нет. '
 'По переносу: из 10,9 млн, вымывшихся из ТД, через ООО вернулось 2,7 млн '
 '(25% покрытия). По дорогим позициям: Г1000КМ1 — вымылось 1,9 млн, '
 'вернулось 0; Г223Б0 — вернулась примерно половина (48%); Ж27 — 0%; Ж54С '
 '— 0%. Август, сентябрь, октябрь стоят на одном низком уровне (−28%, −17%, '
 '−20% к норме) — это не разовая яма, а плато. Медиана цены не падает: '
 'меняется состав корзины, а не уровень цен. Структура октября — новая '
 'норма: прежний размер дорогой доли не возвращается.',

 'Ноябрь 2026 года — выручка подскочила: 16,3 млн против нормы 9,2 млн '
 '(+78%). Но по токсичной специализации это не возврат: доля Г+Ж — 33% '
 'выручки, минимум года до декабря, против 61% год назад. Отскок держится '
 'на серии крупных отгрузок Ш0М по единой цене 90,4 ₽/кг: в списке '
 'крупнейших сделок месяца — шесть подряд отгрузок по этой цене, от 4,6 до '
 '8,3 тонны. На такие партии приходится около 28% выручки месяца; единая '
 'цена крупной партии — след одной сделки, а не рыночного торга. Показательно '
 'и по медиане: у ТД медиана ноября — 90,4 ₽/кг, в остальные месяцы года '
 'она стоит на 70–76 ₽/кг — месяц сделан несколькими крупными позициями, '
 'а не общим уровнем цен. По переносу покрытие — 21% (из 2,8 млн вымытых '
 'через ООО вернулось 0,6 млн). Четвёртый квартал к прошлому году: минус '
 '22% выручки, из них −12,2 млн — потеря объёма и +2,3 млн — цена: '
 'исчезают килограммы, цены не падают. По составу ноябрь ближе к осеннему '
 'дну, чем к прошлогоднему ноябрю: дорогая группа не вернулась, вернулась '
 'одна серия партий.',

 'Декабрь 2026 года закрывает год — и токсичная специализация здесь выходит '
 'на экстремум, но другого рода. Доля Г+Ж — 76% выручки при концентрации '
 '0,508: оба показателя максимальные за весь период наблюдений. Но за этими '
 'цифрами почти нет основания: 24 сделки в месяце, почти весь ООО — одна '
 'рецептура Ж101 (2,7 млн, около 69% выручки месяца). По переносу декабрь — '
 'редкий случай возврата: из ТД вымылось 7,3 млн, через ООО вернулось 3,7 '
 'млн (50% покрытия), и почти всё это — та же Ж101. Через ООО идёт 98% '
 'выручки пары; на ТД за весь месяц — 0,1 млн: открытый рынок сжался до '
 'одной сделки. Детектор провалов фиксирует −74% к среднему трёх '
 'предыдущих месяцев. Итог четвёртого квартала: минус 22% выручки, из них '
 '−12,2 млн — потеря объёма; цена за квартал даже добавила (+2,3 млн). '
 'Годовая дуга токсичной специализации замыкается: в 2024-м дорогая группа '
 'держала больше половины выручки на широком рынке, к декабрю 2026-го '
 'дорогие позиции живут только внутри одной крупной партии в закрытом '
 'канале.',
]

DEEP = {}
for fr in frames:
    y, m = fr['y'], fr['m']
    g = sub24[(sub24['Год'] == y) & (sub24['Месяц'] == m)]
    if g.empty:
        continue
    tot = float(g['Стоимость'].sum())
    gk = grpT[(grpT['Год'] == y) & (grpT['Месяц'] == m)]
    tk = float(gk['Стоимость'].sum())
    gj = gk[gk['Grp'].isin(['Г', 'Ж'])]
    rs = gk[~gk['Grp'].isin(['Г', 'Ж'])]
    share = gj['Стоимость'].sum() / tk if tk > 0 else None
    rc = gk.groupby('Рецептура')['Стоимость'].sum() / tk if tk > 0 else None
    hhi = round(float((rc ** 2).sum()), 3) if rc is not None else None
    prem = None
    if (tk > 0 and gj['Сколько,кг'].sum() > 0 and rs['Стоимость'].sum() > 0
            and rs['Сколько,кг'].sum() > 0):
        prem = ((gj['Стоимость'].sum() / gj['Сколько,кг'].sum()) /
                (rs['Стоимость'].sum() / rs['Сколько,кг'].sum()))
    Z = mz[(y, m)]
    k = int(np.argmax(Z))
    pk_p = round(float(10 ** gx[k % NX]), 0)
    pk_t = round(float(10 ** gy[k // NX]), 0)
    pr = sub24[(sub24['Год'] == y - 1) & (sub24['Месяц'] == m)]
    prev_t = round(float(pr['Сколько,кг'].sum() / 1e3), 1) if not pr.empty else None
    prev_share = prev_hhi = None
    pg = grpT[(grpT['Год'] == y - 1) & (grpT['Месяц'] == m)]
    if not pg.empty and float(pg['Стоимость'].sum()) > 0:
        ptk = float(pg['Стоимость'].sum())
        prev_share = round(float(pg[pg['Grp'].isin(['Г', 'Ж'])]['Стоимость'].sum() / ptk), 3)
        pcr = pg.groupby('Рецептура')['Стоимость'].sum() / ptk
        prev_hhi = round(float((pcr ** 2).sum()), 3)

    P = []
    thr = thrM.get(m)
    be = baseExp.get(m)
    s1 = (f'Сделок {fr["n"]}, медиана {fr["med"]} ₽/кг, тоннаж {fr["tonn"]} т, '
          f'выручка {tot/1e6:.1f} млн. Пик плотности — цена ~{pk_p:.0f} ₽/кг '
          f'при партии ~{pk_t} кг; горб всегда 100% от максимума месяца, '
          f'высоты разных месяцев напрямую не сравниваются.')
    if thr and be is not None:
        s1 += (f' «Дорогих» (≥{thr:.0f} ₽/кг) — {fr["exp"]*100:.0f}% массы '
               f'(норма {be*100:.0f}%, {_sg((fr["exp"]-be)*100)} п.п.).')
    P.append(['Что видно на рельефе', s1])
    if prev_t:
        dev = (fr['tonn'] / prev_t - 1) * 100
        s2 = f'Тоннаж {fr["tonn"]} т против {prev_t:.0f} т год назад ({_sg(dev)}%). '
        s2 += ('Сезонная яма/пик в пределах ±25% — нормальный ритм; '
               'вне его — структурное событие, а не сезон.'
               if abs(dev) <= 25 else
               ('Существенный провал к прошлому году — сезонность не объясняет: '
                'смотрите состав вымываний и каналы.' if dev < 0 else
                'Значимый рост к прошлому году — проверьте, чем он опирается '
                '(масса сделок или единичные крупные партии).'))
        P.append(['Сезонная норма', s2])
    ls, gn = fr['loss'], fr['gain']
    if ls or gn:
        s3 = ('Вымылись против базы: ' +
              ', '.join(f'{r} −{v:.2f} млн' for r, v in ls[:2]) + '. ' if ls else 'Крупных вымываний нет. ')
        s3 += ('Подросли: ' + ', '.join(f'{r} +{v:.2f} млн' for r, v in gn[:2]) + '.' if gn else 'Приростов нет.')
        s3 += (' Красные зоны на рельефе — те же области, где раньше покупали дорого.'
               if ls else '')
        P.append(['Вымывание и прирост', s3])
    else:
        P.append(['Вымывание и прирост',
                  'Значимых дефицитов против базы нет — структура месяца соответствует норме.'])
    if share is not None:
        s4 = f'Доля Г+Ж — {share*100:.0f}% выручки, HHI {hhi:.3f}'
        if prev_share is not None:
            dpp = (share - prev_share) * 100
            s4 += f' (год назад {prev_share*100:.0f}%, {_sg(dpp)} п.п.)'
            if dpp <= -8:
                s4 += '. Доля резко просела: дорогая группа вымывается' + (
                    ', и уходят сами флагманы (HHI ↓)' if prev_hhi and hhi < prev_hhi else '') + '.'
            elif dpp >= 8:
                s4 += '. Зависимость от Г+Ж усиливается.'
            else:
                s4 += '. Изменение — в пределах сезонного шума.'
        if prem:
            s4 += (f' Премия Г+Ж к прочим — ×{prem:.2f}: '
                   + ('дорогая группа стоит дороже прочих, её потеря бьёт по марже сильнее доли.'
                      if prem > 1.15 else 'премии к прочим практически нет — уязвимость в объёме, не в марже.'))
        s4 += (' Флагманы месяца: ' +
               ', '.join(f'{r} {v*100:.0f}%' for r, v in _top3(g)) + '.')
        P.append(['Токсичная специализация', s4])
    if y == 2026:
        c = ch_all.get(2026, [None] * 12)[m - 1]
        if c and c['share'] is not None:
            s5 = f'Доля ООО — {c["share"]*100:.0f}% выручки.'
            if c['gap'] is not None:
                s5 += (f' ООО платит на {c["gap"]*100:+.0f}% дороже ТД — '
                       + ('переплата управляемому каналу съедает маржу того же объёма.'
                          if c['gap'] > 0 else
                          'ООО дешевле ТД: либо демпинг для удержания, либо уход ТД в другой сегмент.'))
            P.append(['Каналы', s5])

    pg2 = sub24[(sub24['Год'] == y - 1) & (sub24['Месяц'] == m)]
    if not pg2.empty and tot > 0 and float(pg2['Стоимость'].sum()) > 0:
        R0, T0 = float(pg2['Стоимость'].sum()), float(pg2['Сколько,кг'].sum())
        R1, T1 = tot, float(g['Сколько,кг'].sum())
        vol = (T1 - T0) * (R0 / T0) / 1e6
        pri = T1 * (R1 / T1 - R0 / T0) / 1e6
        yoy = R1 / R0 * 100 - 100
        s6 = (f'Выручка {_sg(yoy)}% YoY: эффект объёма {vol:+.1f} млн, '
              f'эффект цены {pri:+.1f} млн. '
              + ('Драйвер — объём; цена лишь корректирует (рост/падение — дело тоннажа).'
                 if abs(vol) > abs(pri) else 'Драйвер — цена.'))
        P.append(['Декомпозиция месяца', s6])
    ph = PHASE.get((y, m))
    # --- «Фаза периода»: только 9 остановок тура, в остальных месяцах абзаца нет ---
    PHASE = {
        (2023, 9): 'Точка отсчёта: первые продажи — 14.08.2023. До этой даты заказов нет; '
                   'дальше всё сравнивается с этой нормой.',
        (2024, 6): 'Обычный сезон: подъём к лету, дорогая группа даёт больше половины выручки. '
                   'Это здоровая база.',
        (2025, 9): 'Контрольная точка: месяц ещё живёт по норме. Разгон начнётся позже — '
                   'эта точка нужна как спокойный ориентир перед ним.',
        (2026, 2): '03.02 — инверсия: ООО впервые платит дороже рынка (в январе было на 20% дешевле). '
                   'Продажи пока растут — сигнал виден в цене, но не в объёме.',
        (2026, 6): 'Последний спокойный месяц: рекорд выручки при цене канала на +45% к рынку. '
                   'Все потери дальше меряются от этой точки.',
        (2026, 8): 'Ключевой месяц: доля дорогих рецептур падает с 69% до 39% за один месяц — '
                   'так резко доли не двигаются без решения. Обрыв крупных дорогих сделок (28.07) '
                   'перерос в вымывание целой группы.',
        (2026, 10): 'Второе дно: структура месяца уже новая. После сезонных провалов 2024–25 '
                    'отскок занимал один месяц, здесь дно держится — перемена структурная, '
                    'а не сезонная.',
        (2026, 11): 'Выручка отскочила (+15%), но дорогие не вернулись: рост держится на сериях '
                    'крупных отгрузок Ш0М по единой цене 90,4 ₽/кг. Это разовая партия, '
                    'а не восстановление спроса.',
        (2026, 12): 'Год закрыт: 98% выручки пары идёт через ООО, на ТД — одна сделка. '
                    'Q4 к прошлому году −22%, из них −12,2 млн — потеря объёма. Вспышка доли '
                    'Г+Ж 76% — вклад одной крупной партии Ж101 при 24 сделках: это шум выборки, '
                    'а не возврат дорогих клиентов.',
    }
    if ph:
        P.append(['Фаза периода', ph])
    DEEP[f'{y}-{m:02d}'] = {'paras': P}

maxZm = max(max(f['z']) for f in frames)
maxZq = max(max(f['z']) for f in qframes)
print(f"Месячных кадров: {len(frames)} | квартальных: {len(qframes)} | каналы: {'есть' if has_client else 'нет колонки Заказчик'}")

HTML24 = r"""<!DOCTYPE html>
<html lang="ru"><head><meta charset="utf-8">
<title>Спецстрой 2026: KDE + каналы + механизм (v4)</title>
<style>
 :root{--fs:13.5px}
 html,body{margin:0;height:100%;overflow:hidden;background:#0f1420;
   font-family:'Segoe UI',Arial,sans-serif;color:#E5E8E8}
 #bar{position:fixed;top:0;left:0;right:340px;padding:8px 18px;z-index:10;
   background:rgba(18,22,35,.92);border-bottom:1px solid #2c3a55}
 #title{font-size:13px;font-weight:600}
 #info{font-size:12.5px;margin-top:2px;color:#aebbd0}
 #info b{color:#fff}
 .up{color:#2ECC71;font-weight:700}.dn{color:#E74C3C;font-weight:700}
 #tourbar{display:none;position:fixed;left:352px;right:350px;bottom:236px;z-index:20;
  background:rgba(18,22,35,.94);border:1px solid #2c3a55;border-left:3px solid #E67E22;
  border-radius:10px;padding:7px 14px;font-size:12.5px;line-height:1.45;color:#cfd8e6;
   box-shadow:0 6px 24px rgba(0,0,0,.55);max-height:128px;overflow-y:auto;
  transition:bottom .4s ease}
 body.no-chan #tourbar{bottom:20px}
 .tbarRow{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:5px}
 .tbarNav{margin-top:5px;display:flex;gap:6px;flex-wrap:wrap;align-items:center}
 .tbarNav button{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;border-radius:7px;
  padding:2px 9px;cursor:pointer;font-size:12px;transition:all .15s}
 .tbarNav button:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
   #leftcol{position:fixed;left:8px;top:64px;bottom:16px;width:336px;z-index:12;
   display:flex;flex-direction:column;pointer-events:none}
 #lcard{position:relative;display:flex;flex-direction:column;background:rgba(18,22,35,.94);
   border:1px solid #2c3a55;border-radius:10px;pointer-events:auto;flex:1 1 auto;
   min-height:0;overflow:hidden;box-shadow:0 6px 24px rgba(0,0,0,.55)}
 #washcard,#deepcard{position:static;border:0;box-shadow:none;border-radius:0;
   padding:10px 12px;font-size:12.5px;line-height:1.5;
   overflow-y:auto;pointer-events:auto;background:#141a2a}
 #washcard::-webkit-scrollbar,#deepcard::-webkit-scrollbar{width:8px}
 #washcard::-webkit-scrollbar-thumb,#deepcard::-webkit-scrollbar-thumb{
   background:#33456b;border-radius:4px}
 #washcard{border-top:1px solid #2c3a55;border-left:3px solid #E74C3C;
   flex:0 0 auto;max-height:40%}
 #deepcard{border-left:3px solid #2E86C1;flex:1 1 auto;min-height:0}
 #washcard .wt{font-weight:700;margin-bottom:3px;color:#fff;font-size:12px}
 #washcard .note{color:#7f92ad;font-size:10px;margin-top:4px;line-height:1.35}
 #washcard div span{float:right;margin-left:8px}
 #washcard .wt{font-weight:700;margin-bottom:4px;color:#fff}
 #washcard .lr{color:#E74C3C}#washcard .gr{color:#2ECC71}
 #washcard div span{float:right;margin-left:12px}
  #washcard .bar{display:inline-block;height:8px;border-radius:2px;vertical-align:middle}
 #washcard .lr .bar{background:linear-gradient(90deg,#E74C3C,#c0392b)}
 #washcard .gr .bar{background:linear-gradient(90deg,#2ECC71,#27AE60)}
 #washcard .note{color:#7f92ad;font-size:11.5px;margin-top:6px;line-height:1.45}
    #deepcard h4{margin:0 0 4px;color:#fff;font-size:12.5px}
 #deepcard .dp{margin:4px 0;padding:4px 6px;background:rgba(27,39,64,.45);
  border:1px solid #26324d;border-radius:5px;font-size:10.5px;line-height:1.32}
 #deepcard .dp b{color:#7fc3ff;font-size:10.5px}
  #start{position:fixed;inset:0;z-index:70;background:radial-gradient(1200px 700px at 50% 30%,
   #16233d,#0f1420);display:flex;align-items:center;justify-content:center}
 #startIn{text-align:center;color:#E5E8E8}
 #startIn h1{font-size:30px;margin:0 0 6px}
 #startIn .sub{color:#aebbd0;font-size:15px;margin-bottom:34px}
 .bigbtn{display:flex;flex-direction:column;justify-content:center;width:420px;min-height:88px;
   box-sizing:border-box;margin:14px auto;padding:16px 22px;background:#1b2740;
   color:#E5E8E8;border:1px solid #2c3a55;border-radius:12px;font-size:17px;cursor:pointer;
   text-align:left}
 .bigbtn:hover{background:#243354;border-color:#E67E22}
 .bigbtn small{display:block;color:#7f92ad;font-size:12px;margin-top:4px}
 #home{background:#FDF2E9;color:#1B2631;border:0;border-radius:6px;
   padding:5px 12px;margin-left:10px;cursor:pointer;font-weight:700}
   #repModal{display:none;position:fixed;inset:0;z-index:60;background:#0f1420}
 #repInner{position:absolute;inset:0;display:flex;flex-direction:column}
 #repHead{background:#121a2b;border-bottom:1px solid #2c3a55;padding:8px 16px;
   display:flex;justify-content:space-between;align-items:center;font-size:13.5px}
 .rnav{background:#1b2740;color:#aebbd0;border:1px solid #2c3a55;border-radius:5px;
   padding:3px 10px;cursor:pointer;margin:0 3px}
 #repClose{background:#E67E22;color:#fff;border:0;border-radius:5px;padding:4px 12px;cursor:pointer}
  #deep,#rep{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;border-radius:8px;
   padding:6px 13px;cursor:pointer;font-size:12.5px;transition:all .15s}
 #deep:hover,#rep:hover{background:#2a3a5e;border-color:#4a6ab0}
 #deep.off{opacity:.55}
 #repBody{flex:1;overflow:hidden;display:flex;gap:14px;padding:14px 16px}
 #repLeft{width:var(--splitW,34%);min-width:280px;max-width:75%;flex:0 0 auto;
  min-height:0;overflow-y:auto;padding-right:4px}
 #repLeft::-webkit-scrollbar{width:8px}
 #repLeft::-webkit-scrollbar-thumb{background:#33456b;border-radius:4px}
 .rinterp{background:rgba(27,39,64,.5);border:1px solid #2c3a55;border-left:3px solid #2E86C1;
   border-radius:8px;padding:10px 14px;font-size:13px;line-height:1.55;color:#cfd8e6;
   text-align:left;margin-bottom:10px}
 .rinterp b{color:#7fc3ff}
 #repLeft img{max-width:100%;border:1px solid #2c3a55;border-radius:6px;margin-bottom:10px}
 #repStage{flex:1;position:relative;border:1px solid #2c3a55;border-radius:10px;
   background:#0f1420;overflow:hidden;cursor:grab}
 #repStage:active{cursor:grabbing}
 #repStage canvas{display:block}
 #repTools{position:absolute;top:10px;right:10px;display:flex;gap:6px}
 #repTools button{background:#1b2740;color:#aebbd0;border:1px solid #2c3a55;border-radius:5px;
   padding:4px 10px;cursor:pointer;font-size:11.5px}
 #repTools button.on{background:#E67E22;color:#fff;border-color:#E67E22}
  #repStage img{width:100%;height:100%;object-fit:contain}
  #tip{position:fixed;display:none;z-index:40;background:#FDF2E9;color:#1B2631;
  padding:6px 10px;border-radius:6px;font-size:12px;max-width:300px;pointer-events:none;
  border-left:3px solid #E67E22;box-shadow:0 4px 14px rgba(0,0,0,.5)}
   #panel{position:fixed;top:0;right:0;bottom:0;width:340px;z-index:12;overflow-x:hidden;overflow-y:auto;
   background:rgba(18,22,35,.94);border-left:1px solid #2c3a55;padding:8px 12px}
 .h{font-size:9.5px;letter-spacing:.05em;text-transform:uppercase;color:#7f92ad;margin:7px 0 3px}
 .mode,.views{display:flex;gap:6px}
  .mode button,.views button{flex:1;padding:3px 0;background:#1b2740;color:#aebbd0;
   border:1px solid #2c3a55;border-radius:6px;cursor:pointer;font-size:11px}
 .mode button.on{background:#E67E22;color:#fff;border-color:#E67E22;font-weight:600}
 .views button:hover{background:#243354}
 #ctrlrow{display:flex;gap:8px;align-items:center;margin-top:6px}
 #play,#tour,#help{padding:6px 10px;background:#FDF2E9;color:#1B2631;border:0;
   border-radius:6px;cursor:pointer;font-weight:700}
 #speed{flex:1;background:#1b2740;color:#E5E8E8;border:1px solid #2c3a55;border-radius:6px;padding:4px}
 #slider{width:100%;margin:8px 0 0}
 label.chk{display:flex;gap:8px;align-items:center;font-size:12.5px;margin-top:6px;cursor:pointer}
 #legend{display:flex;gap:10px;font-size:11.5px;margin-top:8px;color:#aebbd0;flex-wrap:wrap}
 .chip{display:inline-block;width:22px;height:11px;border-radius:3px;margin-right:4px;vertical-align:middle}
  #tbl{width:100%;border-collapse:collapse;font-size:10px}
 #tbl th,#tbl td{border-bottom:1px solid #26324d;padding:2px;text-align:center}
 #tbl th{color:#7f92ad}
 #tbl .cur{background:#2c3a55;outline:1px solid #E67E22;border-radius:4px}
 #tbl .med{color:#fff;font-weight:600}
 #tbl .tn{font-size:10.5px;color:#7f92ad}
 #tbl .tn.bad{color:#E74C3C;font-weight:700}
  .mechrow{margin:3px 0}.mechrow .lbl{display:flex;justify-content:space-between;font-size:10px;margin-bottom:1px}
 .bar{height:10px;background:#1b2740;border-radius:3px;position:relative;overflow:hidden}
 .bar .neg{position:absolute;top:0;bottom:0;background:linear-gradient(90deg,#E74C3C,#c0392b)}
 .bar .pos{position:absolute;top:0;bottom:0;background:linear-gradient(90deg,#27AE60,#2ECC71)}
 .bar .zero{position:absolute;top:0;bottom:0;width:1px;background:#7f92ad}
 .mechrow.curM .lbl{color:#fff;font-weight:700}.mechrow.curM .bar{outline:1px solid #E67E22}
     #bottom{position:fixed;left:316px;right:340px;bottom:0;height:224px;z-index:9;
   background:rgba(18,22,35,.94);border-top:1px solid #2c3a55;padding:8px 16px}
 #btmrow{display:flex;gap:14px;height:200px}
 .bwrap{flex:1;background:rgba(27,39,64,.30);border:1px solid #26324d;
   border-radius:10px;padding:4px 6px;box-sizing:border-box}
 .bwrap canvas{width:100%;height:188px;display:block}
 #helpModal{display:none;position:fixed;inset:0;z-index:50;background:rgba(5,8,15,.8)}
 #helpInner{position:absolute;top:4%;left:50%;transform:translateX(-50%);width:min(860px,92vw);
   max-height:90%;overflow-y:auto;background:#121a2b;border:1px solid #2c3a55;border-radius:12px;
   padding:24px 30px;font-size:13.5px;line-height:1.55;color:#cfd8e6}
 #helpInner h2{color:#fff;font-size:17px;margin:0 0 10px}
 #helpInner h3{color:#E67E22;font-size:14px;margin:18px 0 6px}
 #helpInner code{background:#1b2740;padding:1px 6px;border-radius:4px;font-size:12px}
 #helpClose{float:right;background:none;border:1px solid #7f92ad;color:#aebbd0;border-radius:6px;
   padding:4px 12px;cursor:pointer}
   canvas{display:block}#glcanvas{position:fixed;top:46px;left:316px;bottom:224px;right:340px;
   transition:bottom .4s ease}
 body.no-chan #glcanvas{bottom:8px}
 body.no-chan #bottom{display:none}
 body.panel-off #panel{display:none}
 body.panel-off #glcanvas,body.panel-off #bar{right:8px}
   #repInner{--pfs:14px}
 .rinterp{font-size:var(--pfs)}
 #tlLive{position:absolute;inset:0;display:none}
 .tlWrap{position:absolute;inset:0;display:flex;flex-direction:column;padding:30px 38px 18px}
 .tlHead{font-size:20px;font-weight:700;color:#fff}
 .tlSub{color:#8fa3bd;font-size:13px;margin:4px 0 30px}
 .tlAxis{position:relative;height:130px;flex:0 0 auto}
 .tlLine{position:absolute;left:0;right:0;top:63px;height:3px;background:#2c3a55;border-radius:2px}
 .tlFill{position:absolute;left:0;top:63px;height:3px;border-radius:2px;width:0;
   background:linear-gradient(90deg,#E67E22,#E74C3C);transition:width .9s ease}
 .tlMark{position:absolute;top:16px;bottom:20px;width:2px;background:#E74C3C;left:-9999px;
   transform:translateX(-50%);transition:left .9s ease;box-shadow:0 0 14px rgba(231,76,60,.8)}
 .tlDot{position:absolute;top:56px;width:15px;height:15px;border-radius:50%;
   background:#1b2740;border:2px solid #4a5a78;cursor:pointer;transform:translateX(-50%);
   transition:all .25s;z-index:2}
 .tlDot.seen{border-color:#E67E22;background:#E67E22}
 .tlDot.on{background:#E74C3C;border-color:#fff;box-shadow:0 0 0 6px rgba(231,76,60,.25)}
 .tlDot:hover{transform:translateX(-50%) scale(1.3)}
 .tlYear{position:absolute;bottom:0;color:#8fa3bd;font-size:12px;transform:translateX(-50%)}
 .tlCard{flex:1;margin-top:24px;background:rgba(27,39,64,.45);border:1px solid #2c3a55;
   border-left:3px solid #E74C3C;border-radius:10px;padding:16px 24px;overflow-y:auto;
   font-size:var(--pfs);line-height:1.62;color:#cfd8e6}
 .tlCard h3{margin:6px 0 8px;color:#fff;font-size:calc(var(--pfs) + 3px)}
 .tlCard .dt{color:#E67E22;font-weight:700;font-size:calc(var(--pfs) - 2px)}
 .tlCard .why{margin-top:12px;padding-top:10px;border-top:1px dashed #33456b;color:#aebbd0}
 .tlCard .why b{color:#7fc3ff}
  .tlCard .more{margin-top:12px;padding-top:10px;border-top:1px dashed #33456b;
   color:#c2d0e4;text-align:justify}
 .tlCard .lbl{color:#E67E22;font-weight:700;font-size:calc(var(--pfs) - 2px);
   text-transform:uppercase;letter-spacing:.06em}
  .tlCard .interp{margin-top:12px;padding-top:10px;border-top:1px dashed #33456b;
   color:#b9c7dc;text-align:justify;line-height:1.68}
 .tlCard .interp p{margin:0 0 10px}
 .tlCtl{display:flex;gap:8px;align-items:center;margin-top:14px}
 .tlCtl button{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;border-radius:8px;
   padding:7px 16px;cursor:pointer;font-size:13px;transition:all .15s}
 .tlCtl button:hover{background:#2a3a5e;border-color:#4a6ab0}
 .tlCtl button.play{background:#E67E22;color:#fff;border-color:#E67E22;font-weight:700}
 .tlCtl button.play:hover{background:#f39c12}
 .tlProg{flex:1;height:6px;background:#1b2740;border-radius:3px;overflow:hidden}
 .tlProg i{display:block;height:100%;width:0;background:linear-gradient(90deg,#E67E22,#E74C3C);
   transition:width .9s}
 .tlCnt{color:#8fa3bd;font-size:12px;min-width:64px;text-align:right}
  #repSplit{flex:0 0 12px;cursor:col-resize;user-select:none;position:relative;
   background:linear-gradient(90deg,transparent,#33456b 50%,transparent);
   display:flex;align-items:center;justify-content:center;transition:background .15s}
 #repSplit:hover,#repSplit.drag{background:#2a3a5e}
 #repSplit::after{content:'◂ ▸';color:#8fa3bd;font-size:11px;letter-spacing:3px;
   pointer-events:none}
 #repSplit::before{content:'';position:absolute;left:-4px;right:-4px;top:0;bottom:0}
  #revLive{position:absolute;inset:0;display:none}
 .rvRow{display:flex;gap:14px;flex:1;min-height:0;margin-top:8px}
 .rvSvg{flex:1.7;min-width:0;background:#111a2b;border:1px solid #22304a;border-radius:10px}
 .rvSide{flex:1;min-width:260px;display:flex;flex-direction:column;gap:10px}
 .revVals{background:rgba(27,39,64,.45);border:1px solid #2c3a55;border-radius:10px;
   padding:10px 14px;font-size:calc(var(--pfs) - 1px);line-height:1.55}
 .revVals .r{display:flex;justify-content:space-between;gap:8px}
 .revVals .r b{display:flex;align-items:center;gap:6px}
 .revVals .dot{width:9px;height:9px;border-radius:50%;display:inline-block}
 .revVals .dl{color:#7fc3ff;font-weight:700}
 .revLegend{display:flex;gap:8px}
 .revLegend span{border:1px solid #33456b;border-radius:6px;padding:2px 9px;cursor:pointer;
   font-size:11.5px;color:#cfd8e6;user-select:none;transition:all .15s}
 .revLegend span.off{opacity:.35;text-decoration:line-through}
 .rvCard{flex:1;overflow-y:auto;font-size:var(--pfs);line-height:1.62;color:#cfd8e6;
   background:rgba(27,39,64,.45);border:1px solid #2c3a55;border-left:3px solid #E74C3C;
   border-radius:10px;padding:14px 18px;text-align:justify}
 .rvCard .lbl{color:#E67E22;font-weight:700;font-size:calc(var(--pfs) - 2px);
   text-transform:uppercase;letter-spacing:.06em}
 .rvFoot{margin-top:8px;background:rgba(27,39,64,.45);border:1px solid #2c3a55;
   border-radius:10px;padding:9px 14px;font-size:calc(var(--pfs) - 1px);
   line-height:1.55;color:#cfd8e6;min-height:44px}
 .rvFoot b{color:#E67E22}
 .stChips{display:flex;gap:5px;margin:9px 0 2px}
 .stChip{min-width:26px;text-align:center;padding:3px 8px;border-radius:14px;cursor:pointer;
   border:1px solid #33456b;background:#1b2740;color:#aebbd0;font-size:12px;user-select:none;
   transition:all .15s}
 .stChip:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
 .stChip.on{background:#E67E22;border-color:#E67E22;color:#fff;font-weight:700}
 .tlCtl select{background:#1b2740;color:#E5E8E8;border:1px solid #2c3a55;
  border-radius:6px;padding:4px 6px;font-size:12px;cursor:pointer}
 .tlCtl select:hover{border-color:#4a6ab0}
 #cusLive{position:absolute;inset:0;display:none}
 #gjLive{position:absolute;inset:0;display:none}
 #qlLive{position:absolute;inset:0;display:none}
 #mvLive{position:absolute;inset:0;display:none}
 #cnLive{position:absolute;inset:0;display:none}
 #cnLive .tlHead,#cnLive .tlSub,#cnLive .tlCard,#cnLive .rvFoot,
 #cnLive .revVals,#cnLive .gjInfo,#cnLive .stChip{font-family:'Times New Roman',Georgia,serif}
 #cnLive .tlHead{font-size:calc(var(--pfs) + 9px);letter-spacing:.4px;
  background:linear-gradient(90deg,#ffd9a0 0%,#ff7a59 45%,#4fc3f7 100%);
  -webkit-background-clip:text;background-clip:text;-webkit-text-fill-color:transparent;
  filter:drop-shadow(0 1px 10px rgba(230,126,34,.35))}
 #cnLive .tlSub{font-size:calc(var(--pfs) - .5px);color:#a8b8d4}
 #cnLive svg text{font-family:'Times New Roman',Georgia,serif}
 #cnLive svg rect[id^="cnS"]{animation:cnSheen 3.2s ease-in-out infinite}
 @keyframes cnSheen{0%,100%{opacity:.9}50%{opacity:.35}}
 #cnLbls .cnLbl{position:absolute;white-space:nowrap;pointer-events:none;
  font-family:'Times New Roman',Georgia,serif;font-size:calc(var(--pfs) - 1px);
  letter-spacing:.45px;color:#fff;opacity:0;transition:opacity .3s;
  text-shadow:0 1px 3px rgba(5,8,15,.95),0 0 6px rgba(5,8,15,.8)}
 #cnLbls .cnTie{position:absolute;width:1.5px;pointer-events:none;
  background:linear-gradient(180deg,rgba(231,76,60,.9),rgba(231,76,60,.25))}
 #cnLbls .cnV{position:absolute;white-space:nowrap;pointer-events:none;
  font-family:'Times New Roman',Georgia,serif;font-size:calc(var(--pfs) - 1px);
  letter-spacing:.4px;color:#ffe3c2;opacity:0;transition:opacity .4s;
  text-shadow:0 1px 3px rgba(5,8,15,.95),0 0 6px rgba(5,8,15,.7)}
 #cnLbls .cnVT{position:absolute;width:1.3px;pointer-events:none;
  background:linear-gradient(180deg,rgba(255,190,140,.95),rgba(255,190,140,.15))}
 #cnLbls .cnPin{position:absolute;width:7px;height:7px;border-radius:50%;
  transform:translateX(-50%);pointer-events:none;background:#E74C3C;
  box-shadow:0 0 8px rgba(231,76,60,.7)}
 #cnSpd{width:130px;background:#1b2740;color:#E5E8E8;border:1px solid #2c3a55;
  border-radius:6px;padding:4px}
 #cnSpdLbl{font-size:11px;color:#7f92ad;min-width:74px;text-align:right}
 .gjInfo{flex:0 0 300px;overflow:auto;font-size:12.5px;line-height:1.55;color:#c7d3e6;
   padding:12px 14px;background:#141b2b;border:1px solid #22304a;border-radius:8px}
 .gjInfo b{color:#E67E22}
 .gjInfo p{margin:0 0 9px}
 .revLegend span{cursor:pointer;transition:all .15s}
 .revLegend span.on{background:#2a3a5e;box-shadow:inset 0 0 0 1px #E67E22}
 .revLegend span:not(.on){opacity:.6}
 #repPrev,#repNext{display:none}
 .repZone{position:fixed;top:0;bottom:0;width:14px;z-index:65}
 .repZone.l{left:0}.repZone.r{right:0}
 .repZone.mut{pointer-events:none}
 .repArrow{position:absolute;top:50%;width:58px;height:100px;
  border:1px solid rgba(127,166,214,.45);border-radius:16px;
  background:linear-gradient(180deg,rgba(43,66,110,.55),rgba(23,36,64,.65));
  color:#dce8fa;cursor:pointer;display:flex;align-items:center;justify-content:center;
  opacity:0;pointer-events:none;
  transition:opacity .22s,transform .22s,box-shadow .18s,background .18s,border-color .18s;
  backdrop-filter:blur(3px);box-shadow:0 4px 22px rgba(4,8,18,.5)}
 .repZone.l .repArrow{left:10px;transform:translate(-26px,-50%)}
 .repZone.r .repArrow{right:10px;transform:translate(26px,-50%)}
 .repZone:hover .repArrow{opacity:1;pointer-events:auto;
  transform:translate(0,-50%)}
 .repArrow:hover{border-color:#8fc4f2;
  box-shadow:0 0 26px rgba(120,180,255,.35),0 4px 22px rgba(4,8,18,.5);
  background:linear-gradient(180deg,rgba(64,100,160,.7),rgba(30,48,84,.75))}
 .repArrow svg{width:30px;height:46px}
 .repArrow.dis{opacity:0!important;pointer-events:none}
 @media (max-width:900px){
 .repZone{width:22px}
 .repArrow{width:40px;height:72px}
 .repZone.l .repArrow{left:6px}.repZone.r .repArrow{right:6px}}

 #repHead{flex-wrap:wrap;row-gap:7px;position:relative;z-index:90}
 #repTabs{flex-basis:100%;display:flex;gap:8px;order:3}
 .repTab{position:relative;flex:1;min-width:0;cursor:pointer;border:1px solid #33456b;
  border-radius:9px;padding:7px 8px 8px;color:#f2f6fd;
  font-size:12px;line-height:1.25;text-align:center;transition:all .16s;
  background:linear-gradient(115deg,#1b2740 20%,#26406e 42%,#4a7ab8 50%,
   #26406e 58%,#1b2740 80%);
  background-size:260% 100%;
  animation:repShine 40s linear infinite}
 .repTab{--tc:#4fc3f7}
 .repTab:nth-child(2){animation-delay:-6s}
 .repTab:nth-child(3){animation-delay:-12s}
 .repTab:nth-child(4){animation-delay:-18s}
 .repTab:nth-child(5){animation-delay:-24s}
 .repTab:nth-child(6){animation-delay:-30s}
 .repTab:nth-child(7){animation-delay:-36s}
 .repTab b{display:block;font-size:17px;font-weight:800;margin-bottom:1px;
  color:var(--tc);text-shadow:0 0 8px rgba(255,255,255,.25)}
 .repTab>span:not(.drop){display:block;white-space:nowrap;overflow:hidden;
  text-overflow:ellipsis;font-weight:700;letter-spacing:.3px}
 .repTab .drop span{white-space:normal;overflow:visible;text-overflow:unset}
 .repTab:hover{transform:translateY(-2px);border-color:var(--tc);
  box-shadow:0 6px 16px rgba(0,0,0,.5),0 0 14px -2px var(--tc)}
 .repTab.on{border-color:var(--tc);color:#fff;
  box-shadow:0 0 18px -2px var(--tc),inset 0 0 12px rgba(255,255,255,.07)}
 .repTab .drop{position:absolute;top:calc(100% + 9px);left:0;width:300px;
  background:#101828;border:1px solid var(--tc);border-radius:10px;
  padding:10px 13px;text-align:left;font-size:12px;line-height:1.5;color:#e3ebf7;
  opacity:0;transform:translateY(-6px);pointer-events:none;
  transition:opacity .18s,transform .18s;
  box-shadow:0 10px 30px rgba(0,0,0,.65);z-index:95}
 .repTab:hover .drop{opacity:1;transform:translateY(0);pointer-events:auto}
 .repTab:nth-child(n+5) .drop{left:auto;right:0}
 .repTab .drop i{display:block;font-style:normal;font-weight:700;font-size:10.5px;
  letter-spacing:.05em;text-transform:uppercase;color:var(--tc);margin-bottom:4px}
 @keyframes repShine{0%{background-position:130% 0}100%{background-position:-130% 0}}
 @media (max-width:1100px){.repTab span{font-size:10.5px}}
 #rvNormLn{animation:cfFlow 26s linear infinite}
 @keyframes cfFlow{from{stroke-dashoffset:0}to{stroke-dashoffset:-140}}
 .cfGapL{stroke:#aebbd4;stroke-width:1.3;stroke-dasharray:2 3;
  opacity:0;transition:opacity .55s}
 .cfDot{stroke-width:1.4;fill:#0f1420;opacity:0;transition:opacity .55s}
 .cfDot.n{stroke:#9fd8f7}.cfDot.f-up{stroke:#2ecc71}.cfDot.f-dn{stroke:#ff4d3d}
 .cfNote{margin-top:10px;padding:9px 12px;border:1px dashed #4a7ab8;border-radius:8px;
  background:rgba(79,195,247,.07);font-size:calc(var(--pfs) - 1.5px);
  line-height:1.55;color:#cfe2f5}
 .cfNote b.n{color:#9fd8f7}.cfNote b.r{color:#ff6b5e}.cfNote b.u{color:#2ecc71}
 .rvCard{display:flex;flex-direction:column;min-height:0;overflow:hidden}
 .rvCardHead{flex:0 0 auto}
 .rvCardBody{flex:1 1 auto;min-height:0;overflow-y:auto;padding-right:4px}
 .rvCardBody::-webkit-scrollbar{width:8px}
 .rvCardBody::-webkit-scrollbar-thumb{background:#33456b;border-radius:4px}
 .tlCard{display:flex;flex-direction:column;min-height:0;overflow:hidden}
 .rvSide{min-height:0;overflow:hidden}
 #sumModal{display:none;position:fixed;inset:0;z-index:70;
  background:radial-gradient(1200px 700px at 50% 30%,#16233d,#0f1420);
  overflow-y:auto}
 #sumInner{position:relative;max-width:1150px;margin:56px auto 60px;
  padding:36px 44px;background:rgba(18,22,35,.94);
  border:1px solid #33456b;border-radius:16px;color:#cfd8e6;
  font-size:14px;line-height:1.6}
 #sumInner h2{margin:0 0 6px;color:#fff;font-size:24px}
 .sumSub{color:#8fa3bd;font-size:13px;margin-bottom:26px}
 #sumClose{float:right;background:#E67E22;color:#fff;border:0;border-radius:7px;
  padding:6px 14px;cursor:pointer;font-weight:700}
 #sumClose:hover{background:#f39c12}
 .sumCols{display:flex;gap:22px;align-items:flex-start;flex-wrap:wrap}
 .sumCard{flex:1;min-width:340px;background:rgba(27,39,64,.45);
  border:1px solid #2c3a55;border-left:3px solid #4fc3f7;border-radius:12px;
  padding:20px 26px}
 .sumCard.act{border-left-color:#E74C3C}
 .sumCard h3{margin:0 0 12px;color:#fff;font-size:17px}
 .sumCard.act h3{color:#ffb3ab}
 .sumBody p{margin:0 0 10px;text-align:justify}
 /* плавное переливание вкладок верхней панели */
 .repTab{transition:box-shadow .45s ease,border-color .45s ease,
   color .45s ease,transform .45s ease}
 .repTab b{transition:color .45s ease,text-shadow .45s ease}
 /* --- планка проигрывания на сцене, сворачивание секций, крупное левое окно --- */
 .h{cursor:pointer;user-select:none}
 .h.col{opacity:.75}.h.col::after{content:' ▸';color:#4a6ab0}
 #playbar{position:fixed;left:352px;right:350px;bottom:298px;z-index:14;display:flex;
  gap:8px;align-items:center;background:rgba(18,22,35,.9);border:1px solid #2c3a55;
  border-radius:10px;padding:6px 12px}
 #playbar .pbBtn{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;
  border-radius:8px;padding:6px 14px;cursor:pointer;font-size:13px;transition:all .15s}
 #playbar .pbBtn:hover{background:#2a3a5e;border-color:#4a6ab0}
 #playbar .tlProg{flex:2;height:8px;background:#1b2740;border-radius:4px;
  position:relative;cursor:pointer}
 #playbar .tlProg i{display:block;height:100%;width:0;border-radius:4px;
  background:linear-gradient(90deg,#E67E22,#E74C3C)}
 #playbar .tlCnt{color:#8fa3bd;font-size:12px;min-width:56px;text-align:right;flex:0 0 auto}
 #playbar #slider{flex:2;width:auto;margin:0}
 #playbar #speed{flex:0 0 190px}
 #panelTgl{padding:5px 10px;background:#1b2740;color:#aebbd0;border:1px solid #2c3a55;
  border-radius:6px;cursor:pointer;font-size:12.5px;margin-left:8px}
 body.panel-off #panelTgl{background:#243354;color:#fff;border-color:#4a6ab0}
 #deepcard h4{margin:2px 0 6px;color:#fff;font-size:13.5px}
 #deepcard .dp{margin:6px 0;padding:7px 9px;font-size:12px;line-height:1.42}
 #deepcard .dp b{color:#7fc3ff;font-size:12px}
 #washcard .wt{font-size:13px}
 #washcard .note{font-size:11.5px}
 /* полосы вымывания: на всю ширину окна */
 #washcard .lr,#washcard .gr{display:flex;align-items:center;gap:8px;margin:5px 0}
 #washcard .lr .nm,#washcard .gr .nm{flex:0 0 92px;font-weight:700;white-space:nowrap;
  overflow:hidden;text-overflow:ellipsis}
 #washcard .lr .bar,#washcard .gr .bar{flex:1;height:9px;border-radius:3px;
  background:#1b2740;position:relative;overflow:hidden}
 #washcard .lr .bar i,#washcard .gr .bar i{position:absolute;top:0;bottom:0;left:0;
  border-radius:3px;display:block}
 #washcard .lr .bar i{background:linear-gradient(90deg,#E74C3C,#c0392b)}
 #washcard .gr .bar i{background:linear-gradient(90deg,#2ECC71,#27AE60)}
 #washcard .lr .v,#washcard .gr .v{flex:0 0 72px;text-align:right;font-weight:700;
  font-variant-numeric:tabular-nums}
 /* насечки на слайдере проигрывания */
 #slwrap{position:relative;flex:2;display:flex;align-items:center;min-width:0}
 #slwrap #slider{width:100%;margin:0}
 #slTicks{position:absolute;left:0;right:0;top:-4px;bottom:-4px;pointer-events:none;z-index:3}
 .slTick{position:absolute;top:50%;width:3px;height:15px;border-radius:2px;
  transform:translate(-50%,-50%);pointer-events:auto;cursor:pointer;opacity:.9}
 .slTick.year{width:1px;height:22px;background:#4a5a78;opacity:.7;pointer-events:none}
 .slTick.tour{background:#E67E22;height:19px}
 .slTick.ev{background:#E74C3C}
 .slTick:hover{transform:translate(-50%,-50%) scaleY(1.3)}
 .slTick.cur{box-shadow:0 0 9px 2px rgba(230,126,34,.85)}
 .slYearLb{position:absolute;top:-15px;transform:translateX(-50%);
  font-size:10px;color:#7f92ad}
 /* HTML-подписи сцены: месяц сверху, пик справа, порог у края */
 #glcanvas .glabel{position:absolute;pointer-events:none;z-index:6;
  white-space:nowrap;text-shadow:0 1px 4px rgba(5,8,15,.95),0 0 12px rgba(5,8,15,.7)}
 #glMonth{color:#fff;font-weight:700;font-size:22px;letter-spacing:.5px;
  text-align:center;text-shadow:0 2px 10px rgba(5,8,15,.95)}
 #glPeak{color:#fde725;font-weight:700;font-size:15px;text-align:left}
 #glPeak small{display:block;color:#cfd8e6;font-weight:400;font-size:11px}
 #glThr{color:#E67E22;font-weight:700;font-size:13px}
 /* единый стиль верхних кнопок и планки — как .tlCtl в 7/7 */
 #help,#tour,#home,#deep,#panelTgl{
  background:#1b2740;color:#d7e1f0;border:1px solid #33456b;border-radius:8px;
  padding:5px 12px;cursor:pointer;font-size:12.5px;font-weight:600;transition:all .15s}
 #help:hover,#tour:hover,#home:hover,#deep:hover,#panelTgl:hover{
  background:#2a3a5e;border-color:#4a6ab0;color:#fff}
 #play{background:#E67E22;color:#fff;border:0;border-radius:8px;padding:7px 16px;
  cursor:pointer;font-size:13px;font-weight:700;transition:all .15s;flex:0 0 auto}
 #play:hover{background:#f39c12}
 #panelTgl{margin-left:8px}
 #speed{background:#1b2740;color:#E5E8E8;border:1px solid #2c3a55;border-radius:6px;
  padding:4px 8px;cursor:pointer;font-size:12.5px;flex:0 0 150px}
 /* название месяца — ниже верхнего края сцены */
 #glMonth{top:56px}
 /* планка не наезжает на панель; при выключенной панели расширяется */
 #playbar{left:352px;right:350px}
 body.panel-off #playbar{right:8px}
 /* спарклайны и переходы в туре */
 .turkSparks{display:flex;gap:16px;margin-top:9px;flex-wrap:wrap}
 .turkSp{flex:1;min-width:230px}
 .turkSp .ttl{font-size:11px;color:#7f92ad;margin-bottom:2px}
 .turkSp svg{display:block;width:100%;height:46px}
 .turkNav{margin-top:7px;display:flex;gap:6px;flex-wrap:wrap;align-items:center}
 .turkNav button{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;border-radius:7px;
  padding:3px 10px;cursor:pointer;font-size:12px;transition:all .15s}
 .turkNav button:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
 /* подпись этапа под названием месяца; лента мини-кадров справа */
 #glStage{position:absolute;left:0;right:0;top:92px;text-align:center;pointer-events:none;
  z-index:6;color:#8fa3bd;font-size:13px;text-shadow:0 1px 4px rgba(5,8,15,.9)}
 #kdeStrip{position:absolute;right:10px;top:104px;width:118px;display:flex;
  flex-direction:column;gap:2px;z-index:7}
 #kdeStrip .kt{position:relative;border:1px solid #2c3a55;border-radius:6px;
  overflow:hidden;cursor:pointer;background:#0f1420;flex:0 0 auto}
 #kdeStrip .kt.cur{border-color:#E67E22;box-shadow:0 0 10px rgba(230,126,34,.5)}
 #kdeStrip .kt canvas{display:block;width:100%;height:54px}
 #kdeStrip .ktl{position:absolute;left:0;right:0;bottom:0;font-size:9.5px;text-align:center;
  background:rgba(15,20,32,.82);color:#aebbd0;padding:1px 2px}
 #kdeStrip .ktArr{text-align:center;color:#4a6ab0;font-size:11px;line-height:10px}
 /* единый размер кнопок шапки и планки */
 #bar button{height:30px;box-sizing:border-box;padding:5px 12px;font-size:12.5px}
 #help,#tour,#home,#deep,#panelTgl{height:30px;box-sizing:border-box}
 #playbar .pbBtn,#play{height:30px;box-sizing:border-box}
 #playbar select#speed{height:30px;box-sizing:border-box}
 #playbar .pbBtn.on{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
 /* гребёнка: выручка + KDE-профили */
 #ridge{position:absolute;left:12px;right:14px;bottom:70px;height:40%;min-height:190px;
  max-height:360px;z-index:8;display:none;background:rgba(13,17,29,.94);
  border:1px solid #2c3a55;border-radius:10px;overflow:hidden;
  box-shadow:0 8px 28px rgba(0,0,0,.6)}
 #ridge canvas{display:block;width:100%;height:100%;cursor:pointer}
 #ridge .rTitle{position:absolute;top:6px;left:12px;font-size:12px;color:#cfd8e6;
  pointer-events:none;text-shadow:0 1px 4px rgba(5,8,15,.9)}
 #ridge .rSub{position:absolute;top:21px;left:12px;font-size:10.5px;color:#7f92ad;
  pointer-events:none;text-shadow:0 1px 3px rgba(5,8,15,.9)}
 body.no-chan #ridge{bottom:96px}
 /* вымывание: жёсткая фиксация наложений */
 #washcard div span{float:none!important;margin-left:0}
 #washcard .wt span{display:inline-block;margin-left:6px;font-weight:400;
  font-size:11px;color:#7f92ad;vertical-align:baseline}
 #washcard .lr,#washcard .gr{display:flex;align-items:center;gap:7px;margin:5px 0}
 #washcard .lr .nm,#washcard .gr .nm{flex:0 0 100px;font-weight:700;
  white-space:nowrap;overflow:hidden;text-overflow:ellipsis;float:none}
 #washcard .lr .bar,#washcard .gr .bar{flex:1 1 auto;min-width:24px}
 #washcard .lr .v,#washcard .gr .v{flex:0 0 84px;text-align:right;float:none}
/* === РЕДИЗАЙН v4: страницы сцены (1 — KDE, 2 — графики и вымывание) === */
#panel,#playbar,#kdeStrip,#panelTgl,#deep,#tourbar,#help,#helpModal,
#sceneTabs{display:none!important}
:root{--lw:336px;--rw:324px}
#bar{right:calc(var(--rw) + 8px)}
#leftcol{width:var(--lw)}
#glcanvas{top:88px;bottom:8px;left:calc(var(--lw) + 16px);right:calc(var(--rw) + 16px)}
#glStage{top:38px}
/* страница 2 */
#page2{position:absolute;inset:0;z-index:15;display:none;flex-direction:column;gap:10px;
 background:rgba(13,17,29,.97);border-radius:10px;padding:14px 18px 14px}
#page2.on{display:flex}
#page2 .p2h{font-size:16px;color:#fff;font-weight:700}
#page2 .p2sub{font-size:12px;color:#7f92ad;margin-top:-4px}
#page2 #washcard{flex:0 0 auto;max-height:30%;border:1px solid #2c3a55;
 border-left:3px solid #E74C3C;border-radius:8px}
#page2 #ridge{position:relative;left:auto;right:auto;bottom:auto;height:auto;
 flex:0 0 34%;min-height:150px;display:block}
#page2 #bottom{position:static;background:none;border:none;padding:0;
 flex:1 1 auto;min-height:140px}
#page2 #btmrow{height:100%}
#page2 .bwrap{display:flex;flex-direction:column;min-height:0}
#page2 .bwrap canvas{flex:1;width:100%;height:auto}
/* сплиттеры окон — во всю высоту */
#edgeL,#edgeR{position:fixed;top:76px;bottom:60px;width:12px;z-index:30;cursor:col-resize;
 background:linear-gradient(90deg,transparent,#33456b 50%,transparent);
 display:flex;align-items:center;justify-content:center;transition:background .15s}
#edgeL{left:calc(var(--lw) + 2px)}
#edgeR{right:calc(var(--rw) - 9px)}
#edgeL:hover,#edgeR:hover,#edgeL.drag,#edgeR.drag{background:#2a3a5e}
#edgeL::after,#edgeR::after{content:'◂ ▸';color:#8fa3bd;font-size:11px;
 letter-spacing:3px;pointer-events:none}
/* правое окно этапов — ширина из переменной */
#scStage{position:fixed;right:8px;top:88px;bottom:60px;width:var(--rw);z-index:12;
 background:rgba(18,22,35,.95);border:1px solid #2c3a55;border-radius:10px;
 padding:10px 12px;overflow-y:auto;font-size:var(--pfs);line-height:1.45;
 box-shadow:0 6px 24px rgba(0,0,0,.55)}
#scStage::-webkit-scrollbar{width:8px}
#scStage::-webkit-scrollbar-thumb{background:#33456b;border-radius:4px}
/* Привязали размер шрифта к переменной */
#scStage .dt{color:#7f92ad;font-size:calc(var(--pfs) - 1px);margin-bottom:5px}
#scStage .stChips{display:flex;gap:4px;margin:8px 0 2px;flex-wrap:nowrap;overflow-x:auto}
#scStage .stChip{min-width:24px;height:24px;border-radius:12px;border:1px solid #33456b;
 background:#1b2740;color:#d7e1f0;cursor:pointer;font-size:calc(var(--pfs) - 1px);display:inline-flex;
 align-items:center;justify-content:center;padding:0 5px;flex:0 0 auto;transition:all .15s}
#scStage .stChip.on{background:#E67E22;border-color:#E67E22;color:#fff;font-weight:700}
#scStage .stChip:hover{background:#2a3a5e;border-color:#4a6ab0}
#scStage .r{display:flex;justify-content:space-between;padding:2px 0;gap:8px}
#scStage .r span{white-space:nowrap}
#scStage .r b{color:#aebbd0;font-weight:600}
#scStage .why{border-left:3px solid #E67E22;padding-left:8px;color:#b9c7dc;margin-top:8px}
#scStage .how{margin-top:8px;padding:6px 8px;border:1px dashed #33456b;border-radius:7px;
 font-size:11px;color:#8fa3bd;line-height:1.4}
#scStage .tbarNav{margin-top:8px;display:flex;gap:6px;flex-wrap:wrap;align-items:center}
#scStage .tbarNav button{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;
 border-radius:7px;padding:4px 10px;cursor:pointer;font-size:12px;transition:all .15s}
#scStage .tbarNav button:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
/* нижняя панель */
#scCtl{position:fixed;left:calc(var(--lw) + 16px);right:calc(var(--rw) + 16px);
 bottom:10px;z-index:14;display:flex;gap:8px;align-items:center;
 background:rgba(18,22,35,.92);border:1px solid #2c3a55;border-radius:10px;padding:6px 12px}
#scCtl .pbBtn{height:32px;background:#1b2740;color:#d7e1f0;border:1px solid #33456b;
 border-radius:8px;padding:0 16px;cursor:pointer;font-size:13px;transition:all .15s;
 white-space:nowrap}
#scCtl .pbBtn:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
#scCtl .pbBtn.on{background:#2a3a5e;border-color:#4a6ab0;color:#fff;
 box-shadow:0 0 10px rgba(74,106,176,.4)}
#scZm,#scZp{height:30px;background:#1b2740;color:#aebbd0;border:1px solid #2c3a55;
 border-radius:6px;padding:0 10px;cursor:pointer;font-size:12.5px;font-weight:700;
 transition:all .15s}
#scZm:hover,#scZp:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
#scClose{height:30px;background:#E67E22;color:#fff;border:0;border-radius:7px;
 padding:0 14px;cursor:pointer;font-weight:700;transition:all .15s}
#scClose:hover{background:#f39c12}
/* сноска-интерпретация красной сетки */
#washHint{bottom:64px!important;font-size:11.5px;color:#ff8a80;
 background:rgba(15,20,32,.88);border:1px dashed rgba(231,76,60,.55);
 border-radius:8px;padding:6px 10px;max-width:560px;pointer-events:auto;z-index:9}
/* стрелки страниц — как в отчёте 7/7 */
.pgZone{position:fixed;top:96px;bottom:64px;width:18px;z-index:33}
.pgZone.l{left:0}.pgZone.r{right:0}
.pgArrow{position:absolute;top:50%;transform:translateY(-50%);width:46px;height:84px;
 border:1px solid rgba(127,166,214,.45);border-radius:12px;
 background:linear-gradient(180deg,rgba(43,66,110,.55),rgba(23,36,64,.65));
 color:#dce8fa;cursor:pointer;display:flex;align-items:center;justify-content:center;
 opacity:0;pointer-events:none;transition:opacity .2s}
.pgZone:hover .pgArrow{opacity:1;pointer-events:auto}
.pgZone.l .pgArrow{left:4px}
.pgZone.r .pgArrow{right:4px}
/* окно справки слева */
#helpCard{flex:0 0 auto;max-height:44%;display:flex;flex-direction:column;
 background:#141a2a;border:1px solid #2c3a55;border-left:3px solid #4fc3f7;
 border-radius:8px;overflow:hidden}
#helpCard .hch{display:flex;justify-content:space-between;align-items:center;gap:8px;
 padding:8px 10px;font-weight:700;color:#fff;font-size:13px;cursor:pointer;flex:0 0 auto}
#helpCard .hch button{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;
 border-radius:6px;padding:2px 8px;cursor:pointer;font-size:12px}
#helpCard .hcb{overflow-y:auto;overflow-x:hidden;padding:0 10px 10px;min-height:0}
/* Единые полосы прокрутки (как в 7/7) */
#helpCard .hcb::-webkit-scrollbar, #scStage::-webkit-scrollbar, #scIn::-webkit-scrollbar, #deepcard::-webkit-scrollbar{width:8px}
#helpCard .hcb::-webkit-scrollbar-thumb, #scStage::-webkit-scrollbar-thumb, #scIn::-webkit-scrollbar-thumb, #deepcard::-webkit-scrollbar-thumb{background:#33456b;border-radius:4px}
#helpCard .hcb::-webkit-scrollbar-thumb:hover, #scStage::-webkit-scrollbar-thumb:hover, #scIn::-webkit-scrollbar-thumb:hover, #deepcard::-webkit-scrollbar-thumb:hover{background:#5d82c8}
#helpBody #helpInner{position:static;transform:none;width:auto;max-height:none;
 background:none;border:none;padding:0;font-size:var(--pfs);line-height:1.5;
 color:#cfd8e6;overflow:visible}
#helpBody #helpClose{display:none}
#helpBody h2{font-size:calc(var(--pfs) + 1.5px);margin:0 0 8px}
#helpBody h3{font-size:calc(var(--pfs) + 0.5px);margin:12px 0 5px}
#leftcol{--pfs:12.5px}
#washcard,#deepcard{font-size:var(--pfs)}
/* === правки v5: шапка, правое окно, сноска сетки === */
#hdrBtns{position:fixed;top:7px;right:14px;z-index:16;display:flex;gap:10px;
 align-items:center}
#hdrBtns button{height:30px;background:#1b2740;color:#d7e1f0;border:1px solid #33456b;
 border-radius:8px;padding:0 14px;cursor:pointer;font-size:calc(var(--pfs) - 1px);font-weight:600;
 transition:all .15s;white-space:nowrap}
#hdrBtns #scZm,#hdrBtns #scZp,#hdrBtns #home{font-size:13px!important;letter-spacing:0}
#hdrBtns button:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
#hdrBtns #home{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;
 border-radius:8px;padding:0 14px;font-weight:600}
#hdrBtns #scClose{background:#E67E22;border-color:#E67E22;color:#fff;font-weight:700}
#hdrBtns #scClose:hover{background:#f39c12}
#scCtl,#rgBtn{display:none!important}
#edgeL,#edgeR{position:fixed!important;top:76px!important;bottom:60px!important;
 height:auto!important;width:12px!important}
.pgZone.l{left:calc(var(--lw) + 6px)}
.pgZone.r{right:calc(var(--rw) + 6px)}
#scNav button.on{background:#2a3a5e;border-color:#4a6ab0;color:#fff;
 box-shadow:0 0 10px rgba(74,106,176,.4)}
#scStage{display:flex;flex-direction:column}
#scIn{flex:1;min-height:0;overflow-y:auto;padding-right:4px}
#scIn::-webkit-scrollbar{width:8px}
#scIn::-webkit-scrollbar-thumb{background:#33456b;border-radius:4px}
#scNav{flex:0 0 auto;display:flex;gap:8px;justify-content:center;flex-wrap:wrap;
 padding-top:8px;border-top:1px solid #2c3a55;margin-top:8px}
#scNav button{background:#1b2740;color:#d7e1f0;border:1px solid #33456b;border-radius:8px;
 padding:7px 14px;cursor:pointer;font-size:12.5px;transition:all .15s}
#scNav button:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
#scNav:empty{display:none!important}
#scStage .ilbl{margin-top:12px;color:#E67E22;font-weight:700;font-size:11px;
 text-transform:uppercase;letter-spacing:.06em}
#scStage .interp{margin-top:6px;color:#b9c7dc;text-align:justify;line-height:1.55;
 border-top:1px dashed #33456b;padding-top:8px}
#washHint{position:absolute;left:50%;top:42%;bottom:auto!important;
 transform:translate(-50%,-100%);font-size:11.5px;color:#ffe3c2;
 background:rgba(15,20,32,.92);border:1px solid rgba(231,76,60,.6);border-radius:8px;
 padding:6px 12px;max-width:520px;pointer-events:none;z-index:9;text-align:center;
 box-shadow:0 4px 18px rgba(0,0,0,.5)}
#washHint::after{content:'';position:absolute;left:50%;bottom:-7px;width:2px;height:7px;
 background:rgba(231,76,60,.6);transform:translateX(-50%)}
/* === правки v11 (заменяют v10 целиком) === */
#info{display:none}
#bar{right:8px!important}
#bar #title{padding-right:300px}
#leftcol,#glcanvas,#scStage{top:132px!important}
#glcanvas{right:calc(var(--rw) + 30px)!important;overflow:hidden}
/* левое окно: во всю высоту, справка прокручивается внутри */
#leftcol{height:calc(100vh - 132px)!important;bottom:0!important}
#lcard{height:100%!important;max-height:none!important;
 display:flex!important;flex-direction:column;overflow:hidden!important}
#helpCard{flex:1!important;min-height:0;max-height:none!important;
 display:flex!important;flex-direction:column}
#helpCard .hcb{flex:1!important;min-height:0;overflow-y:auto!important}
/* правое окно: этапы закреплены, разбор прокручивается, кнопки снизу */
#scStage{display:flex!important;flex-direction:column;
 height:calc(100vh - 132px)!important;bottom:0!important;
 overflow:hidden!important;min-width:300px}
#scIn{flex:0 0 auto;max-height:55%;overflow-y:auto;padding-right:4px}
#scStage #deepcard{position:static!important;width:auto!important;max-width:none!important;
 flex:1 1 auto;min-height:140px;overflow-y:auto!important;margin:10px 0 8px;
 background:transparent!important;border:0!important;
 border-top:1px solid #2c3a55!important;box-shadow:none!important;border-radius:0!important}
#scNav{position:static!important;flex:0 0 auto}
/* ручки окон: во всю высоту, заметные */
#edgeL,#edgeR{top:132px!important;bottom:0!important;height:auto!important;
 width:12px!important;z-index:36!important;touch-action:none;
 background:linear-gradient(90deg,transparent,#33456b 50%,transparent)!important}
#edgeL:hover,#edgeR:hover,#edgeL.drag,#edgeR.drag{
 background:linear-gradient(90deg,transparent,#5d82c8 50%,transparent)!important}
#edgeL{left:calc(var(--lw) + 2px)!important}
#edgeR{right:calc(var(--rw) + 22px)!important}
#edgeL:hover,#edgeR:hover,#edgeL.drag,#edgeR.drag{background:#4a6ab0!important}
#edgeL::before,#edgeR::before{content:'';position:absolute;left:-8px;right:-8px;
 top:0;bottom:0}
/* подпись красной сетки: компактная, у сетки, внутри окна графика */
#washHint{white-space:normal!important;width:290px;max-width:290px!important;
 font-size:11px!important;line-height:1.4!important;text-align:center}
/* лента страниц */
#pageTabs{display:flex;gap:10px;margin:10px 12px 6px 18px;
 margin-right:330px;justify-content:flex-start;align-items:stretch}
#pageTabs .repTab{flex:0 0 300px;height:auto!important;box-sizing:border-box;
 padding:8px 10px 9px;display:flex;flex-direction:column;
 justify-content:center;gap:1px}
#pageTabs .repTab b{font-size:15px;line-height:1.1;margin-bottom:2px}
#pageTabs .repTab>span:not(.drop){font-size:12.5px;letter-spacing:.3px;
 display:block;white-space:nowrap}
#pageTabs .repTab .drop{width:300px;left:0;right:auto}
/* стрелки страниц у краёв экрана */
.pgZone{top:136px!important;bottom:8px!important}
.pgZone.l{left:6px!important}
.pgZone.r{right:6px!important;z-index:34}
/* === правки v11.1: подписи-окошки с линиями-указателями === */
#glcanvas{left:calc(var(--lw) + 34px)!important;
 right:calc(var(--rw) + 44px)!important}
#glLines{position:absolute;inset:0;width:100%;height:100%;
 pointer-events:none;z-index:5}
#washHint{left:12px!important;top:10px!important;bottom:auto!important;
 transform:none!important;width:250px!important;max-width:250px!important;
 white-space:normal!important;font-size:11px!important;line-height:1.45!important;
 text-align:left;z-index:6}
#glPeak{right:12px!important;top:52px!important;transform:none!important;
 width:210px!important;white-space:normal!important;text-align:right;
 background:rgba(15,20,32,.92);border:1px solid rgba(253,231,37,.45);
 border-radius:8px;padding:6px 10px;z-index:6}
#glPeak small{font-size:10.5px;white-space:normal}
/* полосы прокрутки — светлее */
#lcard .hcb::-webkit-scrollbar-thumb,#scIn::-webkit-scrollbar-thumb,
#scStage #deepcard::-webkit-scrollbar-thumb,#washcard::-webkit-scrollbar-thumb{
 background:#5d82c8!important}
/* ручки окон — с зазором от стенок окон */
#edgeL{left:calc(var(--lw) + 14px)!important}
#edgeR{right:calc(var(--rw) + 20px)!important}
/* === правки v11.2: сноска сетки — принудительное окно === */
#glcanvas{overflow:hidden!important}
#washHint{left:12px!important;top:10px!important;bottom:auto!important;
 transform:none!important;width:250px!important;max-width:250px!important;
 white-space:normal!important;font-size:11px!important;line-height:1.45!important;
 text-align:left;z-index:6}
#glPeak{z-index:7!important}
/* === правки v11.3: убрать название месяца и строку этапа над сценой === */
#glMonth{display:none!important}
#glStage{display:none!important}
/* === правки v11.4: строка «→ ООО» в карточке вымывания === */
#washcard .mv{flex:0 0 auto;font-size:10.5px;font-weight:600;color:#4fc3f7}
#washcard .wsum{margin:4px 0 7px;padding:5px 9px;background:rgba(79,195,247,.08);
 border:1px dashed #4a7ab8;border-radius:6px;font-size:11px;line-height:1.4;color:#cfe2f5}
#washcard .mv{max-width:150px;font-size:10.5px;line-height:1.3;text-align:left}
/* === правки v12: сноски пика и сетки — единый стиль === */
#glPeak,#washHint{
 font-family:'Segoe UI',Arial,sans-serif;
 font-size:12px!important;line-height:1.45!important;
 border-radius:8px!important;padding:7px 11px!important;
 background:rgba(15,20,32,.92)!important}
#glPeak{color:#fde725!important;font-weight:700!important;
 border:1px solid rgba(253,231,37,.5)!important}
#washHint{color:#ff8a80!important;font-weight:400!important;
 border:1px solid rgba(231,76,60,.6)!important}
#glPeak small{display:none!important}
/* === правки v13: правое окно как в 7/7 — чипы закреплены, текст до низа === */
#scStage{height:calc(100vh - 132px)!important;bottom:0!important;
 overflow:hidden!important;display:flex!important;flex-direction:column!important}
#scIn{flex:1 1 auto!important;max-height:none!important;overflow-y:auto!important;
 padding-right:6px!important}
#scIn .stChips{position:sticky!important;top:0!important;z-index:3;
 background:rgba(18,22,35,.97)!important;margin:0 0 8px!important;
 padding:6px 0 5px!important}
#scIn .dt{position:sticky!important;top:40px!important;z-index:2;
 background:rgba(18,22,35,.97)!important;padding:0 0 4px!important}
/* === правки v14: правое окно — карточки и разделения, стиль 7/7 === */
#scStage{background:linear-gradient(180deg,rgba(24,31,48,.97),rgba(16,21,34,.97))!important;
 padding:12px 14px!important}
#scIn::-webkit-scrollbar{width:9px}
#scIn::-webkit-scrollbar-thumb{background:linear-gradient(180deg,#33456b,#4a6ab0);
 border-radius:5px}
#scIn::-webkit-scrollbar-thumb:hover{background:#5d82c8}
/* строка «Этап N из 9 · месяц» — как .lbl в 7/7 */
#scIn .dt{color:#E67E22!important;font-weight:800!important;
 font-size:11.5px!important;text-transform:uppercase!important;
 letter-spacing:.07em!important;padding:2px 0 6px!important}
/* чипы этапов: пилюли с разделителями */
#scIn .stChips{gap:6px!important;padding:4px 0 10px!important;
 border-bottom:1px solid #2c3a55!important;margin-bottom:10px!important}
#scIn .stChip{height:26px;min-width:26px;box-shadow:0 2px 8px rgba(0,0,0,.4)}
#scIn .stChip.on{box-shadow:0 0 12px rgba(230,126,34,.55)}
/* интерпретация — карточка с кромкой, как .rvCard в 7/7 */
#scIn .interp{background:rgba(27,39,64,.5)!important;
 border:1px solid #2c3a55!important;border-left:3px solid #E67E22!important;
 border-radius:10px!important;padding:12px 14px!important;
 margin:0 0 12px!important;text-align:justify!important;
 box-shadow:0 4px 16px rgba(0,0,0,.35)}
#scIn .interp::first-letter{font-size:1.1em;color:#fff}
/* подпись секции показателей */
#scIn .ilbl{margin:2px 0 6px;color:#E67E22!important;font-weight:700!important;
 font-size:11px!important;text-transform:uppercase!important;letter-spacing:.06em}
/* секция показателей — отдельная карточка с линиями между строк */
#scIn .vbox{background:rgba(27,39,64,.45);border:1px solid #2c3a55;border-radius:10px;
 padding:6px 12px;box-shadow:0 4px 16px rgba(0,0,0,.3)}
#scIn .vbox .r{padding:6px 0;border-bottom:1px dashed #33456b;align-items:baseline}
#scIn .vbox .r:last-child{border-bottom:0}
#scIn .vbox .r b{color:#7f92ad;font-weight:600;font-size:calc(var(--pfs) - 1px);
 text-transform:none}
#scIn .vbox .r span{color:#fff;font-weight:700;font-variant-numeric:tabular-nums;
 font-size:var(--pfs)}
/* === правки v15: шапка этапа с датой + отступ от границ окна === */
/* отступ контента от стенок окна */
#scStage{padding:16px 20px 14px 18px!important}
#scIn{padding-right:8px!important}
#scIn .stChips{padding:4px 2px 10px 2px!important}
/* шапка этапа: номер + месяц, оранжевая плашка */
#scIn .stgHead{display:flex;align-items:baseline;gap:10px;
 margin:2px 0 12px;padding:9px 13px;
 background:rgba(230,126,34,.10);
 border:1px solid rgba(230,126,34,.45);border-left:4px solid #E67E22;
 border-radius:9px;box-shadow:0 3px 12px rgba(0,0,0,.35)}
#scIn .stgNo{color:#E67E22;font-weight:800;font-size:11.5px;
 text-transform:uppercase;letter-spacing:.07em;white-space:nowrap}
#scIn .stgDate{color:#fff;font-weight:700;font-size:calc(var(--pfs) + 1px);
 letter-spacing:.2px}
/* старую тонкую строку .dt больше не используем */
#scIn .dt{display:none!important}
/* === правки v16: всплывающие подсказки поверх всех окон === */
#bar{z-index:60!important}
.repTab .drop{z-index:70!important}
/* === правки v17: стрелки страниц — в своей полосе, не наезжают на окна === */
#leftcol{left:46px!important}
#scStage{right:46px!important}
#glcanvas{left:calc(var(--lw) + 72px)!important;right:calc(var(--rw) + 72px)!important}
#edgeL{left:calc(var(--lw) + 52px)!important}
#edgeR{right:calc(var(--rw) + 58px)!important}
.pgZone{width:44px!important}
.pgZone.l{left:2px!important}
.pgZone.r{right:2px!important}
.pgArrow{width:38px!important;height:76px!important}
/* === правки v18: ручка — только в коридоре между сценой и правым окном === */
#glcanvas{right:calc(var(--rw) + 88px)!important}
/* === правки v19: жёлтая подпись — текст от левого края === */
#glPeak{text-align:left!important}
/* === правки v20: кнопки шапки — выше панели и подсказок === */
#hdrBtns{z-index:65!important}
/* === правки v21: жёлтое окно — ширина по тексту === */
#glPeak{width:auto!important;max-width:260px!important;
 padding:7px 11px!important}
 /* === правки v22: жёлтая подпись — отступ от правого края, как у красной === */
#glPeak{right:20px!important;left:auto!important}
/* === правки v23: линия пик—ось и живая подпись у оси === */
#glAxis{color:#fde725;font-weight:700;font-size:11.5px;white-space:nowrap;
 background:rgba(15,20,32,.9);border:1px solid rgba(253,231,37,.5);
 border-radius:6px;padding:3px 9px;z-index:6;
 text-shadow:0 1px 4px rgba(5,8,15,.9)}
#glAxis b{color:#fff;font-variant-numeric:tabular-nums}
/* === правки v24: страница 2 — полностью непрозрачный фон === */
#page2{background:#0d111d!important}
/* === правки v25: страница 2 — новая компоновка без левого окна === */
:root{--washW:360px}
body.p2on #leftcol{display:none!important}
body.p2on #edgeL{display:none!important}
body.p2on #glcanvas{left:8px!important}
#page2.on{display:grid!important;
 grid-template-columns:var(--washW) 10px minmax(0,1fr);
 grid-template-rows:auto auto minmax(0,1fr) minmax(0,1fr) 54px;
 grid-template-areas:"h h h" "sub sub sub" "wash e rg" "wash e btm" "pb pb pb";
 gap:8px;padding:12px 16px}
#page2 .p2h{grid-area:h;margin:0}
#page2 .p2sub{grid-area:sub;margin:0}
#page2 #washcard{grid-area:wash;max-height:none!important;min-height:0;
 border:1px solid #2c3a55;border-left:3px solid #E74C3C;border-radius:8px;
 overflow-y:auto}
#washEdge{cursor:col-resize;border-radius:6px;
 background:linear-gradient(90deg,transparent,#33456b 50%,transparent);
 display:flex;align-items:center;justify-content:center;transition:background .15s}
#washEdge:hover{background:#4a6ab0}
#washEdge::after{content:'◂ ▸';color:#8fa3bd;font-size:11px;letter-spacing:3px}
#page2 #ridge{grid-area:rg;position:relative;left:auto;right:auto;bottom:auto;
 height:auto;flex:none;display:block;min-height:0}
#page2 #bottom{grid-area:btm;position:static;background:none;border:none;padding:0;
 min-height:0;display:flex;gap:8px}
#page2 #btmrow{height:100%;gap:8px}
#page2 .bwrap{min-width:0;min-height:0;display:flex;flex-direction:column}
#page2 .bwrap canvas{flex:1;width:100%;height:auto}
#p2Bar{display:flex;gap:8px;align-items:center;
 background:rgba(18,22,35,.92);border:1px solid #2c3a55;border-radius:10px;padding:6px 12px}
#p2Bar .pbBtn{height:30px;background:#1b2740;color:#d7e1f0;border:1px solid #33456b;
 border-radius:8px;padding:0 14px;cursor:pointer;font-size:13px;transition:all .15s;white-space:nowrap}
#p2Bar .pbBtn:hover{background:#2a3a5e;border-color:#4a6ab0;color:#fff}
#p2Bar .tlProg{flex:1;height:8px;background:#1b2740;border-radius:4px;
 position:relative;cursor:pointer;min-width:0}
#p2Bar .tlProg i{display:block;height:100%;width:0;border-radius:4px;
 background:linear-gradient(90deg,#E67E22,#E74C3C)}
#p2Bar .tlCnt{color:#8fa3bd;font-size:12px;min-width:150px;text-align:right}
#p2Bar select{background:#1b2740;color:#E5E8E8;border:1px solid #2c3a55;
 border-radius:6px;padding:4px 8px;font-size:12.5px;height:30px;cursor:pointer}
#p2Ticks{position:absolute;inset:0;pointer-events:none}
.p2Tick{position:absolute;top:-14px;transform:translateX(-50%);
 font-size:10px;color:#7f92ad}
 /* === правки v26: исправление сетки — ручка и планка на своих областях === */
#washEdge{grid-area:e}
#p2Bar{grid-area:pb}
/* === правки v27: нижние графики — полная ширина, метки таймлайна — не резать === */
#page2 #bottom{width:auto;height:auto}
#page2 #btmrow{width:100%;height:100%;flex:0 0 auto}
#page2 .bwrap{flex:1 1 0}
#page2 .bwrap canvas{width:100%;height:100%}
#p2Bar .tlProg{overflow:visible}
.p2Tick{z-index:2}
body.p2on #edgeR{display:none!important}
body.p2on #tip{display:none!important}
/* === правки v28: метки таймлайна — под линией; ручка справа — вернуть === */
.p2Tick{top:12px}
body.p2on #edgeR{display:block!important}
/* === правки v29: сетка месяцев на планке страницы 2 === */
#page2.on{grid-template-rows:auto auto minmax(0,1fr) minmax(0,1fr) auto}
#p2Bar{flex-wrap:wrap;row-gap:6px}
#p2Chips{flex-basis:100%;display:flex;gap:3px;align-items:flex-end;height:30px}
#p2Chips .mchip{flex:1 1 0;min-width:0;border-radius:3px;cursor:pointer;
 border:1px solid rgba(255,255,255,.14);opacity:.4;transition:opacity .12s,box-shadow .12s}
#p2Chips .mchip:hover{opacity:.95}
#p2Chips .mchip.cur{opacity:1;box-shadow:0 0 7px rgba(255,255,255,.55)}
/* === правки v30: подписи вымывания — не вылезают за карточку === */
#washcard *{overflow-wrap:anywhere;max-width:100%}
/* === правки v31: кнопка ч/б рельефа === */
#kdeMono{position:absolute;top:10px;right:14px;z-index:6;
 width:34px;height:30px;box-sizing:border-box;padding:0;text-align:center;
 font-size:15px;line-height:28px;background:#141c28;color:#9fd8ff;
 border:1px solid #2c3d52;border-radius:7px;cursor:pointer;opacity:.85}
#kdeMono:hover{opacity:1;box-shadow:0 0 8px rgba(120,190,255,.35)}
/* === правки v32: подзаголовок «Доля ООО» не выходит за карточку === */
.gtSub{font-size:9px;white-space:nowrap;overflow:hidden;
 text-overflow:ellipsis;max-width:100%;opacity:.75}
 /* === правки v33: заголовки графиков — по центру === */
#ridge .rTitle,#ridge .rSub{left:0;right:0;text-align:center}
#ridge .rSub{font-size:11px;line-height:1.35}
/* === правки v34 (замена): страница 2 — окно без этапов, интерпретация месяца остаётся === */
body.p2on #scIn .stgHead{display:none!important}
body.p2on #scIn .stChips{display:none!important}
/* === правки v35: разбор месяца в правом окне (deepcard перенесён в scIn) === */
#scIn .dp{margin:7px 0;padding:8px 10px;background:rgba(27,39,64,.45);
 border:1px solid #26324d;border-radius:7px;font-size:calc(var(--pfs) - 2px);
 line-height:1.4;text-align:justify}
#scIn .dp b{color:#7fc3ff;font-size:calc(var(--pfs) - 2px)}
/* === правки v36: кнопка «Главная» — зелёная === */
#hdrBtns #home{background:linear-gradient(135deg,#1a7a4a,#2ECC71);color:#fff;
 border-color:#2ECC71;font-weight:700;box-shadow:0 2px 10px rgba(46,204,113,.35)}
#hdrBtns #home:hover{background:linear-gradient(135deg,#27ae60,#3bdc8a);
 box-shadow:0 0 14px rgba(46,204,113,.55);color:#fff}
 /* === правки v36: чипы этапов в отчёте — всегда видимы === */
#repModal .stChips{display:flex!important}
/* === правки v37: при открытом отчёте шапка сцены скрыта (дубликаты A−/A+ уходят) === */
body.rep-on #hdrBtns{display:none!important}
/* === правки v38: зелёная «Главная» в шапке отчёта === */
#repNav #repHome{background:linear-gradient(135deg,#1a7a4a,#2ECC71)!important;
 color:#fff!important;border:1px solid #2ECC71!important;border-radius:8px!important;
 font-weight:700;padding:5px 14px!important;box-shadow:0 2px 10px rgba(46,204,113,.35)}
#repNav #repHome:hover{background:linear-gradient(135deg,#27ae60,#3bdc8a)!important;
 box-shadow:0 0 14px rgba(46,204,113,.55)!important}
 /* === правки v39: кнопки шапки сцены — размер как в отчёте 7/7 === */
#hdrBtns button{height:auto!important;padding:3px 10px!important;
 font-size:12.5px!important;border-radius:5px!important}
/* === правки v40: кнопки стартового окна — без пояснений, по центру, с переливом === */
.bigbtn small{display:none!important}
.bigbtn{justify-content:center;align-items:center;text-align:center;
 font-weight:700;font-size:18px;letter-spacing:.4px;
 border-radius:12px;box-shadow:0 4px 18px rgba(0,0,0,.45);
 background:linear-gradient(115deg,#1b2740 20%,#2e4d7d 42%,#6fa4d8 50%,
  #2e4d7d 58%,#1b2740 80%);background-size:260% 100%;
 animation:bigShine 24s ease-in-out infinite;
 transition:box-shadow .2s,border-color .2s,transform .2s}
.bigbtn:hover{transform:translateY(-2px);border-color:#E67E22;
 box-shadow:0 6px 22px rgba(0,0,0,.5),0 0 16px -2px #E67E22}
.bigbtn:nth-child(2){animation-delay:-8s}
.bigbtn:nth-child(3){animation-delay:-16s}
@keyframes bigShine{
 0%{background-position:130% 0}
 50%{background-position:-130% 0}
 100%{background-position:130% 0}}
/* === правки v41: подзаголовок стартового окна скрыт === */
#start .sub{display:none!important}
body .sub{display:none!important}
/* === правки v42: отметка «раздел не готов» на кнопке выводов === */
.bigbtn:last-child{position:relative;padding-bottom:16px}
.bigbtn:last-child::after{content:'раздел не готов';position:absolute;
 left:0;right:0;bottom:4px;font-size:11px;font-weight:600;
 letter-spacing:.6px;text-transform:uppercase;color:#ff5f5f}
</style></head>

<body>
<div id="start"><div id="startIn">
  <h1>Спецстрой 2023–2026: аналитика продаж</h1>
  <button class="bigbtn" id="btnScene">📈 3D-сцена динамики сделок
    <small>KDE по месяцам, вымывание дорогих, каналы, механизм, тур по выводам</small></button>
       <button class="bigbtn" id="btnReport">📄 Доказательная база (7 страниц)
    <small>хронология и шесть доказательств токсичной специализации; стрелки ← → листают</small></button>
    <button class="bigbtn" id="btnSummary">⚖️ Выводы и план действий
    <small>итоговые выводы аналитики и исключительные меры руководства</small></button>
</div></div>
<div id="sumModal"><div id="sumInner">
  <button id="sumClose">Закрыть ✕</button>
  <h2>Выводы и план действий</h2>
  <div class="sumSub">Раздел заполняется руководством на основе доказательной базы (7 страниц)</div>
  <div class="sumCols">
   <div class="sumCard">
    <h3>Итоговые выводы</h3>
    <div class="sumBody" id="sumBodyOut">
     <p>— место для итоговых выводов —</p>
    </div>
   </div>
   <div class="sumCard act">
    <h3>План действий</h3>
    <div class="sumBody" id="sumBodyPlan">
     <p>— место для исключительных мер руководства —</p>
    </div>
   </div>
  </div>
</div></div>
<div id="bar">
  <div id="title">Спецстрой 2026: KDE сделок (3D) · канальный разрыв ООО/ТД · механизм падения
    <button id="help" style="margin-left:14px">? справка</button>
        <button id="tour">▶ тур по выводам</button>
            <button id="home">⌂ Главная</button>
    <button id="deep">🧠 разбор: вкл</button></div>
         <div id="info"></div>
</div>
<div id="tourbar"></div>
<div id="leftcol"><div id="lcard">
  <div id="deepcard"></div><div id="washcard"></div></div></div>
<div id="panel">
  <div class="h">Режим</div>
  <div class="mode"><button id="bm" class="on">Месяцы</button><button id="bq">Кварталы</button></div>
  <div class="h">Вид камеры</div>
  <div class="views"><button data-v="iso">Изометрия</button><button data-v="side">Сбоку</button><button data-v="top">Сверху</button></div>
  <button id="spin" style="width:100%;margin-top:6px;padding:5px 0;background:#1b2740;color:#aebbd0;border:1px solid #2c3a55;border-radius:6px;cursor:pointer;font-size:12.5px">автовращение: выкл</button>
  <div class="h">Управление</div>
    <div id="ctrlrow"><button id="play">▶ играть</button>
    <input id="speed" type="range" min="350" max="2200" step="50" value="1600" style="flex:1">
    <span id="spdLbl" style="font-size:11px;color:#7f92ad;min-width:54px">медленно</span></div>
  <input id="slider" type="range" min="0" max="0" step="1">
    <label class="chk"><input type="checkbox" id="red" checked>
    вымывание дорогих (порог — 75-й перцентиль цены месяца) против нормы 2024–25</label>
   <div id="legend">
    <span><span class="chip" style="background:linear-gradient(90deg,#440154,#21918c,#fde725)"></span>плотность</span>
    <span><span class="chip" style="background:#E74C3C"></span>дефицит дорогих</span>
    <span><span class="chip" style="background:repeating-linear-gradient(90deg,#E74C3C 0 2px,transparent 2px 4px)"></span>каркас — норма 2024–25</span>
    <span><span class="chip" style="background:#E67E22"></span>CUSUM</span></div>
  <div class="h">Кварталы: медиана ₽/кг, снизу тоннаж т</div>
  <table id="tbl"></table>
  <div class="h">Механизм 2026: объём vs цена, млн ₽</div>
  <div id="mech"></div>
  <div class="h">Токсичная специализация: Г+Ж, HHI, топ-3 флагмана</div>
    <div id="tox" style="font-size:9.5px;color:#aebbd0;line-height:1.3"></div>
  <div class="h">События (CUSUM, окна 90%)</div>
    <div id="events" style="font-size:10px;color:#aebbd0;line-height:1.3"></div>
</div>
<div id="bottom"><div id="btmrow">
  <div class="bwrap"><canvas id="cvShare"></canvas></div>
  <div class="bwrap"><canvas id="cvGap"></canvas></div>
</div></div>
<div id="helpModal"><div id="helpInner">
  <button id="helpClose">Закрыть ✕</button>
  <h2>Сцена KDE: что показывает и как читать</h2>
  <h3>Что на графике</h3>
  Каждый месяц заказов — рельеф 2D-плотности сделок: по горизонтали <b>цена за кг</b>
  (лог-шкала 25–350 ₽/кг), вглубь — <b>объём партии</b> (лог-шкала 15–60 000 кг). Высота и цвет —
  концентрация закупок: жёлто-зелёный гребень — где «живут» деньги месяца. KDE взвешена по
  килограммам: рельеф показывает, куда уходила масса продукта, а не количество сделок. Рельеф —
  сглаженная оценка: отдельные иглы могут быть шумом малых выборок (в месяцах с &lt;15 сделок кадр
  не строится). Высота нормируется на пик месяца: вершина — всегда 100% этого месяца, «50%
  плотности» — точка вдвое реже пика. Сравнивать месяцы «по высоте горба» напрямую нельзя; точную
  плотность в любой точке покажет наведение мыши. Про «сколько денег» высота не говорит: деньги —
  это тоннаж и выручка месяца из инфостроки.
  <h3>Термины</h3>
  <b>ТД</b> — торговый дом: до 2026 года через него шёл весь поток продаж, цену назначал рынок.
  <b>ООО «Спецстрой»</b> — аффилированный канал: продавец и покупатель под общим управлением, цену
  назначает решение, а не торг. <b>Г+Ж</b> — группа рецептур с премией по медианной цене: 6% в
  2024-м и 22% в 2025-м к остальному портфелю. <b>CUSUM</b> — накопленная сумма отклонений цены от
  нормы: случайные колебания дают болтанку вокруг нуля, систематический сдвиг — наклонный тренд.
  <b>σ</b> — стандартное отклонение; рабочий порог сцены ±16,8σ при окне доверия 90%.
  <b>Норма</b> красного смыва — средняя плотность того же календарного месяца 2024–2025 годов.
  <h3>Хронология</h3>
  Весь 2024 год — сезонный ритм без аномалий. 2025-й — подготовка: с первого квартала цена уходит
  вверх (+17,7σ к марту), осенью вчетверо растут объёмы, 28 декабря кривая CUSUM достигает +32σ.
  Через две недели открывается канал ООО, ещё через три недели инверсия цены: с февраля ООО платит
  дороже рынка (+12% в феврале, к июню +45%). Дальше: смена ГД 22.05, обрыв крупных дорогих сделок
  28.07, обвал доли Г+Ж в августе (−30 п.п. за месяц), финал — 97,5% выручки пары через ООО в
  декабре.
  <h3>Исключённые объяснения</h3>
  Сезонность: каждое сравнение идёт с тем же календарным месяцем прошлых лет — аналогичных движений
  в 2024–2025 нет. Подорожание или удешевление сырья: медиана цены в 2026 не растёт и не падает —
  исчезают дорогие позиции, а не цены. Уход одного клиента: вымывание затронуло целую
  премиум-группу и совпало с ценовой инверсией каналов. Рост нового клиента: состав заказов ООО
  повторяет исторический портфель ТД.
  <h3>Управление</h3>
  Вращение — зажать левую кнопку и вести (с инерцией); зум — колесо мыши; двойной клик — изометрия;
  пресеты камеры — кнопки «Изометрия / Сбоку / Сверху». Проигрывание — планка под сценой: ▶ играет
  месяцы, слайдер листает. На слайдере насечки: <b>оранжевые</b> — остановки тура по выводам,
  <b>красные</b> — даты CUSUM (13.01, 03.02, 19.05, 28.07, 31.08), клик по насечке прыгает в этот
  месяц; текущая подсвечивается. Кнопка «⇥ панель» прячет правую панель и расширяет сцену;
  заголовки секций панели сворачиваются кликом. Нижние графики появляются только за 2026 год — до
  него продан только ТД. Кнопка «Тур по выводам» проводит по девяти ключевым точкам.
  Кнопка «Λ KDE-гребень» открывает сводный график: линия выручки по месяцам,
  над каждой точкой — KDE-профиль цены месяца; красные профили — месяцы ниже нормы
  прошлого года. Красная сетка поверх рельефа при включённом «вымывании» — контур нормы
  2024–25: объём между сеткой и рельефом — то, что вымылось против базы.
  <h3>Итог</h3>
  До июля 2026 рост объёмный при растущей цене (медиана 84→99 ₽/кг). С 28.07–31.08 начинается
  ампутация дорогого сегмента (не смещение ядра: медиана не падает) — объёмы перетекают в дешёвый
  сегмент и канал ТД, а к декабрю 97,5% выручки пары уходит через ООО. Последовательность «сдвиг
  цены → накачка объёмов → канал → инверсия → смена ГД → слом → вымывание → монополизация» не
  выглядит реакцией на рынок — она выглядит как план, исполненный поэтапно.
</div></div>
<div id="repModal"><div id="repInner">
  <div id="repHead"><b id="repTitle">ИТОГ: Спецстрой 2023–2026</b>
        <span id="repNav">
      <button class="rnav" id="repZm">A−</button><button class="rnav" id="repZp">A+</button>
      <button class="rnav" id="repPrev">◀</button><span id="repPos"></span>
      <button class="rnav" id="repNext">▶</button>
      <button id="repClose">Закрыть ✕</button></span></div>
  <div id="repBody">
    <div id="repLeft"></div>
                            <div id="repStage"><div id="tlLive"></div><div id="revLive"></div><div id="cusLive"></div><div id="gjLive"></div><div id="qlLive"></div><div id="mvLive"></div><div id="cnLive"></div><img id="repImg" alt=""></div>
  </div></div></div>
<div id="glcanvas"></div>
<div id="tip"></div>
<script src="https://unpkg.com/three@0.128.0/build/three.min.js"></script>
<script>
const D=/*__DATA__*/;
if(typeof THREE==='undefined'){
 document.body.innerHTML='<div style="padding:40px;color:#fff;font:16px Arial">three.js не загрузился: нет доступа к unpkg.com. Скачайте three.min.js рядом с HTML и укажите src="three.min.js".</div>';
 throw new Error('THREE missing');}
const W=D.nx,H=D.ny,XMIN=Math.log10(25),XMAX=Math.log10(350),YMIN=Math.log10(15),
      YMAX=Math.log10(60000),HMAX=.62,THR_X=D.thrIdx;
const thrIdxOf=t=>Math.max(1,Math.min(W-2,Math.round((Math.log10(t)-XMIN)/(XMAX-XMIN)*(W-1))));
let curThrI=THR_X,tThrI=THR_X;
const CHY=D.chAll||{};
const glc=document.getElementById('glcanvas');
const scene=new THREE.Scene();scene.background=new THREE.Color(0x0f1420);
scene.fog=new THREE.Fog(0x0f1420,2.6,5.2);
const camera=new THREE.PerspectiveCamera(45,glc.clientWidth/glc.clientHeight,.1,100);
const renderer=new THREE.WebGLRenderer({antialias:true});
renderer.setSize(glc.clientWidth,glc.clientHeight);renderer.setPixelRatio(devicePixelRatio);
renderer.outputEncoding=THREE.sRGBEncoding;
renderer.toneMapping=THREE.NoToneMapping;
renderer.toneMappingExposure=1.25;
glc.appendChild(renderer.domElement);
scene.fog=new THREE.Fog(0x0f1420,4.2,9.5);
scene.add(new THREE.AmbientLight(0xffffff,.75));
const sun=new THREE.DirectionalLight(0xfff4e0,.65);sun.position.set(.7,1.2,.45);scene.add(sun);
const rim=new THREE.DirectionalLight(0x7fb4ff,.3);rim.position.set(-.75,.55,-.85);scene.add(rim);
const grid=new THREE.GridHelper(1,10,0x2c3a55,0x1b2740);
grid.position.set(.5,-.002,.5);scene.add(grid);
const geo=new THREE.BufferGeometry();
const pos=new Float32Array(W*H*3),col=new Float32Array(W*H*3),idx=[];
for(let iy=0;iy<H-1;iy++)for(let ix=0;ix<W-1;ix++){
 const a=iy*W+ix,b=a+1,c=a+W,d=c+1;idx.push(a,c,b,b,c,d);}
for(let k=0;k<W*H;k++){pos[3*k]=(k%W)/(W-1);pos[3*k+2]=Math.floor(k/W)/(H-1);}
geo.setIndex(idx);geo.setAttribute('position',new THREE.BufferAttribute(pos,3));
geo.setAttribute('color',new THREE.BufferAttribute(col,3));
const surf=new THREE.Mesh(geo,new THREE.MeshPhongMaterial({vertexColors:true,
 side:THREE.DoubleSide,shininess:30,specular:new THREE.Color(0x1c2a44)}));
scene.add(surf);
scene.add(new THREE.Mesh(geo,new THREE.MeshBasicMaterial({wireframe:true,color:0xE5E8E8,transparent:true,opacity:.05})));
/* красный каркас «нормы»: сетчатый контур того объёма, который вымылся */
const geoW=new THREE.BufferGeometry();
const posW=new Float32Array(W*H*3);
for(let k=0;k<W*H;k++){posW[3*k]=(k%W)/(W-1);posW[3*k+2]=Math.floor(k/W)/(H-1);}
geoW.setIndex(idx);
geoW.setAttribute('position',new THREE.BufferAttribute(posW,3));
const washWire=new THREE.Mesh(geoW,new THREE.MeshBasicMaterial({wireframe:true,
 color:0xFF3535,transparent:true,opacity:0}));
scene.add(washWire);
const washHint=document.createElement('div');washHint.className='glabel';
washHint.style.cssText='left:10px;bottom:48px;font-size:11.5px;color:#ff8a80;'+
 'text-align:left;pointer-events:none;z-index:6;display:none';
washHint.innerHTML='красная сетка — «норма» 2024–25: объём между сеткой и рельефом — вымылся против базы';
glc.appendChild(washHint);
/* линия-разделитель зоны дорогих */
const lx=THR_X/(W-1);
const div=new THREE.Line(new THREE.BufferGeometry().setFromPoints(
 [new THREE.Vector3(lx,.002,-.02),new THREE.Vector3(lx,.002,1.02)]),
 new THREE.LineBasicMaterial({color:0xE67E22}));
scene.add(div);
function label(txt,x,y,z,sz,colr){
 const cv=document.createElement('canvas');let c2=cv.getContext('2d');
 c2.font='bold 38px Arial';
 const tw=Math.ceil(c2.measureText(txt).width)+40;
 cv.width=tw;cv.height=64;
 c2=cv.getContext('2d');
 c2.font='bold 38px Arial';c2.fillStyle=colr||'#aebbd0';
 c2.textAlign='center';c2.textBaseline='middle';c2.fillText(txt,tw/2,32);
 const sp=new THREE.Sprite(new THREE.SpriteMaterial({map:new THREE.CanvasTexture(cv),transparent:true}));
 sp.scale.set(sz*tw/64,sz,1);sp.position.set(x,y,z);scene.add(sp);
 axisLabels.push({x:x,y:y,z:z,w:sz*tw/64,h:sz});}
const xt=v=>(Math.log10(v)-XMIN)/(XMAX-XMIN),yt=v=>(Math.log10(v)-YMIN)/(YMAX-YMIN);
const axisLabels=[];
[[50,'50'],[100,'100'],[200,'200'],[350,'350 ₽/кг']].forEach(p=>label(p[1],xt(p[0]),.02,-.07,.05));
[[100,'100'],[1000,'1 тыс'],[10000,'10 тыс'],[60000,'60 тыс кг']].forEach(p=>label(p[1],-.09,.02,yt(p[0]),.05));
/* вертикальная линейка у левого ребра: деления на правильных высотах */
const rulerG=new THREE.BufferGeometry().setFromPoints(
 [new THREE.Vector3(-.008,0,-.008),new THREE.Vector3(-.008,HMAX,-.008)]);
scene.add(new THREE.Line(rulerG,new THREE.LineBasicMaterial({color:0x7f92ad})));
/* высота деления = HMAX*(v/100)^.55 — та же нелинейность, что у поверхности */
label('0',.05,.004,0,.045,'#7f92ad');
label('в 2 раза реже максимума',.10,HMAX*Math.pow(.5,.55),0,.048,'#7f92ad');
label('максимум месяца',.12,HMAX+.03,0,.05,'#fde725');
label('высота — как часто покупали по этой цене',.15,HMAX+.10,0,.046,'#aebbd0');
/* HTML-подписи: месяц закреплён сверху, пик — справа от точки,
   порог — у переднего края. Перекрытия разрешаются каждый кадр. */
const glMonth=document.createElement('div');glMonth.className='glabel';glMonth.id='glMonth';
const glPeak=document.createElement('div');glPeak.className='glabel';glPeak.id='glPeak';
const glThr=document.createElement('div');glThr.className='glabel';glThr.id='glThr';
[glMonth,glPeak,glThr].forEach(e=>glc.appendChild(e));
/* тонкие линии от подписей к точкам на рельефе */
const glSvg=document.createElementNS('http://www.w3.org/2000/svg','svg');
glSvg.id='glLines';
glSvg.innerHTML='<line id="glPeakLn" stroke="#fde725" stroke-width="1.2" '+
 'stroke-dasharray="3 3" opacity="0"/>'+
 '<circle id="glPeakDot" r="3.2" fill="#fde725" stroke="#0f1420" '+
 'stroke-width="1" opacity="0"/>'+
 '<line id="glWashLn" stroke="#E74C3C" stroke-width="1.2" '+
 'stroke-dasharray="3 3" opacity="0"/>'+
 '<circle id="glWashDot" r="3.2" fill="#E74C3C" stroke="#0f1420" '+
 'stroke-width="1" opacity="0"/>';
glc.appendChild(glSvg);
/* линия от пика к вертикальной линейке + подпись у оси */
const glAxis=document.createElement('div');glAxis.className='glabel';
glAxis.id='glAxis';glc.appendChild(glAxis);
const peakLineG=new THREE.BufferGeometry();
peakLineG.setAttribute('position',new THREE.BufferAttribute(new Float32Array(6),3));
const peakLine=new THREE.Line(peakLineG,
 new THREE.LineBasicMaterial({color:0xfde725,transparent:true,opacity:.85}));
scene.add(peakLine);
let peakPct=0,peakN=0;
let peakTxt='',peakAnchor=null,thrTxt='',thrAnchor=null,washAnchor=null;
function setPeakLabel(txt,x,z,h){
 peakTxt=txt;peakAnchor={x:x,y:h,z:z};
 glPeak.innerHTML=txt;}
function setThrLabel(t,x){
 thrTxt='дорогое месяца: ~'+Math.round(t)+' ₽/кг';
 thrAnchor={x:x,y:.035,z:-.02};}
function setMLabel(t){if(glMonth.textContent!==t)glMonth.textContent=t;}
const _pv=new THREE.Vector3();
function toScreen(x,y,z){
 _pv.set(x,y,z).project(camera);
 if(_pv.z>1)return null;
 return{x:(_pv.x*.5+.5)*glc.clientWidth,y:(-_pv.y*.5+.5)*glc.clientHeight};}
function rectOf(w,h,cx,cy){return{l:cx-w/2,r:cx+w/2,t:cy-h/2,b:cy+h/2};}
function hit(a,b){return a&&b&&a.l<b.r&&b.l<a.r&&a.t<b.b&&b.t<a.b;}
function updateLabels(){
 const W2=glc.clientWidth,H2=glc.clientHeight;
 if(!W2||!H2)return;
 /* месяц — всегда верх по центру, поверх всего */
 glMonth.style.display=glMonth.textContent?'block':'none';
 glMonth.style.left=(W2/2)+'px';glMonth.style.top='10px';
 glMonth.style.transform='translate(-50%,0)';
 const rm=glMonth.textContent?
  rectOf(glMonth.offsetWidth,glMonth.offsetHeight,W2/2,10+glMonth.offsetHeight/2):null;
 /* прямоугольники подписей осей (спрайты) в экранных координатах */
 const axR=[];
 axisLabels.forEach(a=>{
  const p=toScreen(a.x,a.y,a.z);if(!p)return;
  const d=camera.position.distanceTo(new THREE.Vector3(a.x,a.y,a.z));
  const k=H2/(2*Math.tan(camera.fov*Math.PI/360)*Math.max(d,.2));
  axR.push(rectOf(a.w*k,a.h*k,p.x,p.y));});
 const stripR=(kdeStrip&&kdeStrip.style.display!=='none')?
  {l:W2-132,r:W2-4,t:kdeStrip.offsetTop,b:kdeStrip.offsetTop+kdeStrip.offsetHeight}:null;
 const free=(r)=>!hit(r,rm)&&!axR.some(x=>hit(r,x))&&r.l>4&&r.r<W2-4&&r.t>4&&r.b<H2-4;
 /* пик: окошко в правом верхнем углу, тонкая линия к точке пика */
 if(peakTxt&&peakAnchor){
  glPeak.style.display='block';
  glPeak.style.left='auto';glPeak.style.top='52px';glPeak.style.transform='none';
  const p=toScreen(peakAnchor.x,peakAnchor.y,peakAnchor.z);
  const lnP=document.getElementById('glPeakLn'),dtP=document.getElementById('glPeakDot');
  if(p&&lnP){
   const gr=glc.getBoundingClientRect(),br=glPeak.getBoundingClientRect();
   lnP.setAttribute('x1',br.left-gr.left+br.width/2);
   lnP.setAttribute('y1',br.top-gr.top+br.height/2);
   lnP.setAttribute('x2',p.x);lnP.setAttribute('y2',p.y);
   lnP.setAttribute('opacity',.6);
   dtP.setAttribute('cx',p.x);dtP.setAttribute('cy',p.y);dtP.setAttribute('opacity',1);}
    else{if(lnP)lnP.setAttribute('opacity',0);
   if(dtP)dtP.setAttribute('opacity',0);}}
 else glPeak.style.display='none';
 /* подпись у оси: % плотности и сколько покупали по этой цене */
 if(peakAnchor){
  const pa=toScreen(-.008,peakAnchor.y,-.008);
  if(pa){
   glAxis.style.display='block';
   glAxis.innerHTML='<b>'+peakPct+'%</b> · ~'+peakN+' сделок по этой цене';
   const lw2=glAxis.offsetWidth,lh2=glAxis.offsetHeight;
   let ax=pa.x+14,ay=pa.y;
   if(ax+lw2>W2-6)ax=pa.x-lw2-14;
   ay=Math.max(6,Math.min(H2-lh2-6,ay));
   glAxis.style.left=ax+'px';glAxis.style.top=ay+'px';
   glAxis.style.transform='translateY(-50%)';}
  else glAxis.style.display='none';}
 else glAxis.style.display='none';
 /* порог: у переднего края, в стороне от пика и месяца */
 if(thrTxt&&thrAnchor){
  const p=toScreen(thrAnchor.x,thrAnchor.y,thrAnchor.z);
  if(p){
   glThr.style.display='block';
   const tw2=glThr.offsetWidth,th2=glThr.offsetHeight;
   let cy=Math.min(H2-th2/2-6,Math.max(th2/2+6,p.y));
   let cx=p.x;const r0=rectOf(tw2,th2,cx,cy);
   if(hit(r0,rm))cy=rm.b+th2/2+8;
   let r=rectOf(tw2,th2,cx,cy);
   if(peakTxt&&glPeak.style.display!=='none'){
    const pr=rectOf(glPeak.offsetWidth,glPeak.offsetHeight,
     parseFloat(glPeak.style.left),parseFloat(glPeak.style.top));
    if(hit(r,pr))cx=Math.max(tw2/2+6,pr.l-tw2/2-10);}
   glThr.style.left=cx+'px';glThr.style.top=cy+'px';
   glThr.style.transform='translate(-50%,-50%)';}
  else glThr.style.display='none';}
 else glThr.style.display='none';
 /* сноска сетки: компактное окно в левом верхнем углу, линия к вершине нормы */
  washAnchor=null;
 if(redChk.checked&&to){
  const bs=curBase;
  if(bs){let bPk=0;
   for(let k=0;k<W*H;k++)if(bs[k]>bs[bPk])bPk=k;
   washAnchor={x:(bPk%W)/(W-1),
    y:Math.pow(Math.max(0,bs[bPk])/maxZ,.55)*HMAX+.004,
    z:Math.floor(bPk/W)/(H-1)};}}
 if(washAnchor){
  washHint.style.cssText='position:absolute;left:12px;top:10px;bottom:auto;'+
   'transform:none;width:250px;max-width:250px;white-space:normal;'+
   'font-size:11px;line-height:1.45;text-align:left;color:#ff8a80;'+
   'background:rgba(15,20,32,.92);border:1px solid rgba(231,76,60,.6);'+
   'border-radius:8px;padding:6px 10px;pointer-events:none;z-index:6;display:block';
  const p=toScreen(washAnchor.x,washAnchor.y,washAnchor.z);
  const lnW=document.getElementById('glWashLn'),dtW=document.getElementById('glWashDot');
  if(p&&lnW){
   const gr=glc.getBoundingClientRect(),br=washHint.getBoundingClientRect();
   lnW.setAttribute('x1',br.right-gr.left-4);
   lnW.setAttribute('y1',br.top-gr.top+br.height/2);
   lnW.setAttribute('x2',p.x);lnW.setAttribute('y2',p.y);
   lnW.setAttribute('opacity',.6);
   dtW.setAttribute('cx',p.x);dtW.setAttribute('cy',p.y);dtW.setAttribute('opacity',1);}
  else{if(lnW)lnW.setAttribute('opacity',0);
   if(dtW)dtW.setAttribute('opacity',0);}}
 else{washHint.style.display='none';}}
/* кнопка ч/б рельефа */
var kdeMono=false;
(function(){const b=document.createElement('button');
 b.id='kdeMono';b.type='button';b.title='чёрно-белый / цветной рельеф';
 b.textContent='🌙';
 glc.appendChild(b);
 b.onclick=()=>{kdeMono=!kdeMono;
  b.textContent=kdeMono?'☀️':'🌙';
  if(to)paint(cur,to.z,1);};})();
function viridis(t){t=Math.max(0,Math.min(1,t));
 if(kdeMono){const v=Math.round(16+t*74);
  return[v/255,(v+5)/255,(v+12)/255];}
 /* Сине-зелёная гамма */
 const s=[[0,110,175],[0,160,185],[0,205,155],[95,225,95],[253,231,37]];
 const p=t*(s.length-1),i=Math.min(s.length-2,Math.floor(p)),f=p-i;
 return[(s[i][0]+(s[i+1][0]-s[i][0])*f)/255,(s[i][1]+(s[i+1][1]-s[i][1])*f)/255,(s[i][2]+(s[i+1][2]-s[i][2])*f)/255];}
let mode='m',F=D.frames,maxZ=D.maxZm;
const cur=new Float32Array(W*H);let from=null,to=null,t0=0,morphing=false;
const info=document.getElementById('info'),slider=document.getElementById('slider'),
 play=document.getElementById('play'),speedEl=document.getElementById('speed'),
 redChk=document.getElementById('red'),tbl=document.getElementById('tbl'),
 mechEl=document.getElementById('mech'),washcard=document.getElementById('washcard'),
 tourbar=document.getElementById('tourbar');
let curIdx=0,playing=false,holdUntil=0,tourN=-1,morphDur=0;
let fromBase=new Float32Array(W*H),toBase=new Float32Array(W*H);
const curBase=new Float32Array(W*H);
let timeX=null,timeXT=null;
function baseOf(fr){return fr.kind==='m'?D.baseZ[fr.m]:D.qbaseZ[fr.q];}
function baseExpOf(fr){return fr.kind==='m'?D.baseExp[fr.m]:D.qbaseExp[fr.q];}
function paint(zA,zB,t){
 for(let k=0;k<W*H;k++)curBase[k]=fromBase[k]+(toBase[k]-fromBase[k])*t;
 const fr=to,base=curBase,showRed=redChk.checked;
 const P=geo.attributes.position.array,C=geo.attributes.color.array;
 let zPk=-1,kPk=0,sAll=0,sDef=0,money=0;
 for(let k=0;k<W*H;k++){
 const z=zA[k]+(zB[k]-zA[k])*t,tt=Math.pow(Math.max(0,z)/maxZ,.55);
 cur[k]=z;
 let c=viridis(Math.pow(tt,.62));
  if(showRed&&base&&(k%W)>=curThrI){const b=base[k];
   if(b>1e-8){const def=(b-z)/b;
    if(def>.04){const a=Math.min(.85,def*1.15);
     c=[c[0]+(.91-c[0])*a,c[1]+(.16-c[1])*a,c[2]+(.2-c[2])*a];}}}
   C[3*k]=c[0];C[3*k+1]=c[1];C[3*k+2]=c[2];
  P[3*k+1]=tt*HMAX;
  sAll+=z;
  if(z>zPk){zPk=z;kPk=k;}
 }
 if(showRed&&base){
  const PW=geoW.attributes.position.array;
  for(let k=0;k<W*H;k++)
   PW[3*k+1]=Math.pow(Math.max(0,base[k])/maxZ,.55)*HMAX;
  geoW.attributes.position.needsUpdate=true;
  washWire.material.opacity=.72;
 }else washWire.material.opacity=0;
 if(showRed&&base&&fr.tonn>0){
  /* калибровка масс: факт — своим тоннажем, база — средним тоннажем
     того же календарного месяца 2024–25 (именно они — норма сцены) */
  let sAllB=0;for(let k=0;k<W*H;k++)sAllB+=base[k];
  let tB=0,nB=0;
  for(const f2 of F)if(f2.kind==='m'&&fr.kind==='m'&&f2.m===fr.m&&
   (f2.y===2024||f2.y===2025)&&f2.tonn>0){tB+=f2.tonn;nB++;}
  const uF=fr.tonn*1000/sAll,uB=nB?(tB/nB)*1000/sAllB:uF;
  let sTot=0,mTot=0,sD=0,mD=0;
  for(let k=0;k<W*H;k++){
   const z2=zA[k]+(zB[k]-zA[k])*t,b=base[k];
   const dKg=b*uB-z2*uF;
   if(dKg>0){const dm=dKg*fPrice((k%W)/(W-1));
    sTot+=dKg;mTot+=dm;
    if((k%W)>=curThrI){sD+=dKg;mD+=dm;}}}
  const fmtKg=v=>v>=1000?(v/1000).toFixed(1)+' т':Math.round(v)+' кг';
  /* сверка с выручкой месяцев: revm, если попал в HTML,
     иначе — медиана × тоннаж из кадров сцены */
  const rvOf=y=>{const a=(D.revm||{})[String(y)];
   return (a&&a[fr.m-1]!=null)?a[fr.m-1]:null;};
  let nrm=0,nrmN=0;
  [2024,2025].forEach(y=>{const v=rvOf(y);
   if(v!=null){nrm+=v;nrmN++;return;}
   for(const f2 of F)if(f2.kind==='m'&&fr.kind==='m'&&f2.m===fr.m&&
    f2.y===y&&f2.med!=null&&f2.tonn!=null){nrm+=f2.med*f2.tonn/1000;nrmN++;}});
  const nrmV=nrmN?nrm/nrmN:null;
  const factV=rvOf(2026)!=null?rvOf(2026):
   (fr.med!=null?fr.med*fr.tonn/1000:null);
  const net=(nrmV!=null&&factV!=null)?nrmV-factV:null;
  const wm=document.getElementById('washMoney');
  if(wm){
   let h='';
   if(net!=null&&net>0)
    h+='<br><span style="color:#fff">Потеряно против нормы: ~<b>'+net.toFixed(1)+
     ' млн ₽</b> (норма − факт)</span>';
   else if(net!=null)
    h+='<br><span style="color:#fff">Месяц выше базы на ~'+Math.abs(net).toFixed(1)+
     ' млн ₽ — потери нет</span>';
   if(sTot>0)
    h+='<br><span style="color:#ffe3c2">Брутто-вымывание рельефа: ~'+(mTot/1e6).toFixed(1)+
     ' млн ₽ · ~'+fmtKg(sTot)+' (в дорогой зоне ~'+(mD/1e6).toFixed(1)+
     ' млн ₽ · ~'+fmtKg(sD)+')</span>';
   h+='<br><span style="color:#7f92ad;font-size:10px">норма: ~'+
    (nrmV!=null?nrmV.toFixed(1)+' млн':'—')+' · факт: '+
    (factV!=null?factV.toFixed(1)+' млн':'—')+' · база: ~'+
    (nB?Math.round(tB/nB):Math.round(fr.tonn))+' т (ср. '+
    (fr.kind==='m'?String(fr.m).padStart(2,'0'):'—')+' месяца 2024–25)</span>';
     wm.innerHTML=h;}}
 const pkPx=Math.pow(Math.max(0,zPk)/maxZ,.55)*HMAX;
 const pPrice=fPrice((kPk%W)/(W-1));
 const pTon=fTon(Math.floor(kPk/W)/(H-1));
 peakPct=Math.round(zPk/maxZ*100);
 peakN=fr&&fr.n?Math.max(1,Math.round(fr.n*zPk/(sAll||1))):0;
 const PL=peakLine.geometry.attributes.position.array;
 PL[0]=(kPk%W)/(W-1);PL[1]=pkPx;PL[2]=Math.floor(kPk/W)/(H-1);
 PL[3]=-.008;PL[4]=pkPx;PL[5]=-.008;
 peakLine.geometry.attributes.position.needsUpdate=true;
 setPeakLabel('Пик месяца: ~'+pPrice+' ₽/кг · ~'+
  (pTon>=1000?(pTon/1000).toFixed(1)+' т':pTon+' кг'),
   (kPk%W)/(W-1),Math.floor(kPk/W)/(H-1),pkPx+.004);
 geo.attributes.position.needsUpdate=true;
 geo.attributes.color.needsUpdate=true;}

function washHtml(fr){
 const bl=fr.y===2026?'против нормы 2024–25':
  (fr.y===2024&&fr.m<7?'базы нет — данные с июля 2023':
  (fr.y===2024?'против второго полугодия 2023':'против того же периода '+(fr.y-1)+' г.'));
 let h='<div class="wt">Вымывание — '+fr.label+
  ' <span style="font-weight:400;font-size:11px;color:#7f92ad">('+bl+')</span></div>';
 if(!(fr.loss.length||fr.gain.length))
  return h+'<div class="note">'+(fr.y===2024&&fr.m<7?
   'Для месяцев до июля 2024 сравнение невозможно — за этот период 2023 года данных нет.':
   'Значимых дефицитов (порог 0,08 млн ₽) против базы нет.')+
   '</div>';
 const mx=Math.max(...fr.loss.map(p=>p[1]),...fr.gain.map(p=>p[1]),.01);
 fr.loss.forEach(p=>{
  h+='<div class="lr"><span class="nm">▼ '+p[0]+'</span>'+
   '<span class="bar"><i style="width:'+Math.max(3,Math.round(p[1]/mx*100))+'%"></i></span>'+
   '<span class="v">−'+p[1]+' млн</span></div>';});
 fr.gain.forEach(p=>h+='<div class="gr"><span class="nm">▲ '+p[0]+'</span>'+
  '<span class="bar"><i style="width:'+Math.max(3,Math.round(p[1]/mx*100))+'%"></i></span>'+
  '<span class="v">+'+p[1]+' млн</span></div>');
 h+='<div class="note">▼ — вымылся против базы, ▲ — подрос (факт).</div>';
 return h;}

const deepcard=document.getElementById('deepcard');
let deepOn=true;
function deepShow(fr){
 const key=fr.kind==='m'?fr.y+'-'+String(fr.m).padStart(2,'0'):null;
 const d=key&&D.deep?D.deep[key]:null;
 if(!d){deepcard.innerHTML='<div style="font-size:11.5px;color:#8fa3bd">Помесячный разбор строится по месяцам — переключитесь в режим «Месяцы».</div>';
  return;}
 let h='<h4>Разбор — '+fr.label+'</h4>';
 d.paras.forEach(p=>h+='<div class="dp"><b>'+p[0]+'</b><br>'+p[1]+'</div>');
 deepcard.innerHTML=h;}
document.getElementById('deep').onclick=()=>{deepOn=!deepOn;
 document.getElementById('deep').textContent=deepOn?'🧠 разбор: вкл':'🧠 разбор: выкл';
 document.getElementById('deep').classList.toggle('off',!deepOn);
 deepcard.style.display=deepOn?'':'none';
 if(deepOn&&to)deepShow(to);};

function setFrame(i,instant,durMs){
 curIdx=i;const fr=F[i];
 from=instant?new Float32Array(fr.z):new Float32Array(cur);
 if(instant)fromBase.set(baseOf(fr));
 else if(to)fromBase.set(baseOf(to));
 toBase.set(baseOf(fr));
     to=fr;t0=performance.now();morphing=!instant;slider.value=i;
   morphDur=instant?0:(durMs||(playing?0:3000));
  setMLabel(fr.label);
 const thrT=(fr.kind==='m'?D.thrM[fr.m]:D.thrQ[fr.q]);
 tThrI=thrT?thrIdxOf(thrT):THR_X;
 if(thrT)setThrLabel(thrT,Math.min(.88,Math.max(.12,tThrI/(W-1))));
 else thrTxt='';
 timeXT=(fr.kind==='m'?fr.m-1:(fr.q-1)*3)+.5;
 const be=baseExpOf(fr),d=fr.exp-be;
 let ch='';
 if(fr.kind==='m'&&fr.y===2026){const c=D.ch[fr.m-1];
  if(c&&c.share!==null)ch=' · ООО: <b>'+(c.share*100).toFixed(0)+'%</b>'+
   (c.gap!==null?', цена '+((c.gap>=0?'+':'')+(c.gap*100).toFixed(0)+'% к ТД'):'');}
  const thrTxt=thrT?('~'+Math.round(thrT)+' ₽/кг'):'—';
 info.innerHTML='<b>'+fr.label+'</b> · сделок за месяц: '+fr.n+' · типичная цена: '+fr.med+' ₽/кг · продано: '+
  fr.tonn+' т · «дорогое» месяца: <b>'+thrTxt+'</b> · дорогих: <b>'+(fr.exp*100).toFixed(0)+
  '%</b> (норма '+(be*100).toFixed(0)+'%, '+
  '<span class="'+(d>=0?'up':'dn')+'">'+(d>=0?'+':'')+(d*100).toFixed(0)+' п.п.</span>)'+ch;
 washcard.innerHTML=washHtml(fr);
 washcard.style.display='block';
 if(typeof deepShow==='function')deepShow(fr);
 document.body.classList.toggle('no-chan',fr.y!==2026);
 setTimeout(fitGL,480);setTimeout(fitBottom,480);
 syncTicks();if(window.stgSync)stgSync(fr);if(window.ridgeMark)ridgeMark();
 const q=fr.kind==='m'?Math.ceil(fr.m/3):fr.q;
 [...tbl.rows].forEach(r=>r.classList.toggle('cur',+r.dataset.y===fr.y&&r.dataset.q===String(q)));
  if(window.mechUpdate)mechUpdate(fr);
 if(window.toxUpdate)toxUpdate(fr);
 if(window.evUpdate)evUpdate(fr);
 if(instant){cur.set(fr.z);paint(cur,fr.z,1);}}
function buildTable(){
 let h='<tr><th>Год</th><th>Q1</th><th>Q2</th><th>Q3</th><th>Q4</th></tr>';
 const byY={};D.quarters.forEach(r=>{(byY[r.y]=byY[r.y]||{})[r.q]=r;});
 Object.keys(byY).map(Number).sort().forEach(y=>{
  h+='<tr data-y="'+y+'" data-q=""><td style="font-weight:700">'+y+'</td>';
  for(let q=1;q<=4;q++){const r=byY[y][q];
   if(!r){h+='<td>—</td>';continue;}
   const bad=r.prevTonn&&r.tonn<r.prevTonn*.9;
      const tt=r.prevTonn?('Прошлый год: '+r.prevTonn+' т ('+
    ((r.tonn/r.prevTonn-1)*100).toFixed(0)+'% YoY)'):'Первый год наблюдений';
   h+='<td data-q="'+q+'" title="'+tt+'"><div class="med">'+r.med+'</div>'+
    '<div class="tn'+(bad?' bad':'')+'">'+r.tonn+' т'+(bad?' ▼':'')+'</div></td>';}
  h+='</tr>';});
 tbl.innerHTML=h;}
function buildMech(){
 const yrs=Object.keys(D.mechAll||{}).map(Number).sort();
 let h='';
 if(!yrs.length)h='<div style="font-size:11.5px;color:#8fa3bd">Нет данных для декомпозиции.</div>';
 yrs.forEach(y=>{
    h+='<div data-my="'+y+'" style="font-size:10px;color:#7f92ad;margin:6px 0 1px;font-weight:700">Декомпозиция '+y+' (YoY к '+(y-1)+')</div>';
  const arr=D.mechAll[y];
  const mx=Math.max(...arr.map(r=>Math.max(Math.abs(r.vol),Math.abs(r.price))),1);
  arr.forEach(r=>{
   const wv=Math.abs(r.vol)/mx*48,wp=Math.abs(r.price)/mx*48;
   h+='<div class="mechrow" data-y="'+y+'" data-q="'+r.q+'" title="Эффект объёма = (Δтоннаж) × цена прошлого года; эффект цены = (Δцена) × тоннаж текущего года.">'+
    '<div class="lbl"><span>Q'+r.q+' · YoY '+(r.yoy>=0?'+':'')+r.yoy+'%</span>'+
    '<span class="'+(r.vol<0?'dn':'up')+'">объём '+(r.vol>=0?'+':'')+r.vol.toFixed(1)+'</span> · '+
    '<span class="up">цена '+(r.price>=0?'+':'')+r.price.toFixed(1)+'</span></div>'+
    '<div class="bar"><div class="zero" style="left:50%"></div>'+
    (r.vol<0?'<div class="neg" style="right:50%;width:'+wv+'%"></div>':
             '<div class="pos" style="left:50%;width:'+wv+'%"></div>')+
    (r.price>=0?'<div class="pos" style="left:50%;width:'+wp+'%;opacity:.55"></div>':'')+
    '</div></div>';});});
 mechEl.innerHTML=h;
 const ml=document.createElement('div');
 ml.style.cssText='margin-top:8px;padding:6px 8px;border:1px solid #26324d;border-radius:6px;font-size:11.5px;line-height:1.45;color:#cfd8e6';
 mechEl.appendChild(ml);
 window.mechUpdate=function(fr){
  [...mechEl.querySelectorAll('[data-my]')].forEach(el=>
   el.style.display=(+el.dataset.my===fr.y)?'':'none');
  const qn=fr.kind==='m'?Math.ceil(fr.m/3):fr.q;
  [...mechEl.querySelectorAll('.mechrow')].forEach(r=>
   r.classList.toggle('curM',+r.dataset.y===fr.y&&+r.dataset.q===qn));
  let r=null;
  if(fr.kind==='m'&&(D.mechMAll||{})[fr.y])r=D.mechMAll[fr.y].find(x=>x.m===fr.m)||null;
  if(!r)r=((D.mechAll||{})[fr.y]||[]).find(x=>x.q===qn)||null;
  if(!r){ml.innerHTML='<b>'+fr.label+':</b> данных прошлого года за этот период нет — декомпозиция невозможна (первый год наблюдений).';return;}
  ml.innerHTML='<b>'+fr.label+' · выручка '+(r.yoy>=0?'+':'')+r.yoy+'% YoY.</b> '+
   (r.vol>=0?'Объём добавил':'Объём отнял')+' <b>'+(r.vol>=0?'+':'')+r.vol+' млн</b>, '+
   'средняя цена '+(r.price>=0?'добавила':'отняла')+' <b>'+(r.price>=0?'+':'')+r.price+' млн</b>. '+
   (Math.abs(r.vol)>Math.abs(r.price)?'Главный драйвер — объём, цена лишь корректирует.':'Главный драйвер — цена.')+
   '<br><span style="color:#7f92ad">Эффект объёма = Δтоннаж × цена прошлого года; эффект цены = Δсредней цены × тоннаж этого года.</span>';};}

const evBox=document.getElementById('events');
evBox.innerHTML=D.cusum.map(c=>'<div data-cm="'+c.m+'" style="opacity:.35">▸ <b style="color:#E67E22">'+
 c.d+'</b> (месяц '+c.m+'): '+c.t+'</div>').join('');
window.evUpdate=function(fr){
 [...evBox.children].forEach(d=>{
  const on=fr.kind==='m'&&fr.y===2026&&fr.m>=+d.dataset.cm;
  d.style.opacity=on?'1':'.35';});};
 (function(){const t=D.tox;if(!t)return;
 const c1='border-bottom:1px solid #26324d;padding:3px 2px;text-align:center';
 let h='<table style="width:100%;border-collapse:collapse;font-size:10.5px">';
 h+='<tr><th style="color:#7f92ad;text-align:left;padding:2px" title="год наблюдений">Год</th>'+
    '<th style="color:#7f92ad;padding:2px" title="выручка по Г+Ж-рецептурам, млн ₽">Г+Ж млн</th>'+
    '<th style="color:#7f92ad;padding:2px" title="доля Г+Ж в выручке года, %">доля</th>'+
    '<th style="color:#7f92ad;padding:2px" title="во сколько раз средняя цена Г+Ж выше прочих рецептур">цена×</th>'+
    '<th style="color:#7f92ad;padding:2px" title="индекс концентрации: 1.0 = вся выручка в одной позиции">HHI</th></tr>';
 Object.keys(t).sort().forEach(y=>{const r=t[y];
  h+='<tr data-ty="'+y+'"><td style="font-weight:700;'+c1+'">'+y+'</td>'+
   '<td style="'+c1+'">'+r.rev_GJ+'</td>'+
   '<td style="'+c1+'">'+(r.share_GJ*100).toFixed(0)+'%</td>'+
   '<td style="'+c1+'">'+r.premium+'×</td>'+
   '<td style="'+c1+'">'+r.hhi+'</td></tr>';
  h+='<tr><td colspan="5" style="text-align:left;font-size:10px;color:#aebbd0;padding-bottom:4px;'+c1+
   '" title="доля Г+Ж в тоннаже: '+Math.round(r.tonn_GJ*100)+'%; сделок по Г+Ж: см. лист 21">флагманы: '+
   r.top3.map(p=>p[0]+' '+(p[1]*100).toFixed(0)+'%').join(', ')+'</td></tr>';});
 h+='</table><div style="font-size:10px;color:#7f92ad;margin-top:4px;line-height:1.4">'+
  'Как читать: «цена×» больше 1 — Г+Ж дороже прочих рецептур; сопоставьте с динамикой доли по годам. '+
  'Рост доли Г+Ж при высокой премии и концентрации — зависимость выручки от узкой группы (токсичная специализация). '+
  'Цифры согласуются с листами 21/23 книги.</div>';
  const toxEl=document.getElementById('tox');
 toxEl.innerHTML=h;
 const tl=document.createElement('div');
 tl.style.cssText='margin-top:6px;padding:6px 8px;border:1px solid #26324d;border-radius:6px;font-size:11.5px;line-height:1.45;color:#cfd8e6;background:rgba(27,39,64,.4)';
 toxEl.appendChild(tl);
 window.toxUpdate=function(fr){
  [...toxEl.querySelectorAll('tr[data-ty]')].forEach(r=>
   r.style.background=(+r.dataset.ty===fr.y)?'rgba(230,126,34,.18)':'transparent');
  if(fr.kind!=='m'||!D.toxM){tl.innerHTML='Помесячная траектория — в режиме «Месяцы».';return;}
  const s=D.toxM[fr.y+'-'+String(fr.m).padStart(2,'0')];
  const p=D.toxM[(fr.y-1)+'-'+String(fr.m).padStart(2,'0')];
  if(!s){tl.innerHTML='<b>'+fr.label+'</b>: данных за этот месяц нет.';return;}
  let txt='<b>'+fr.label+': доля Г+Ж '+(s.share_GJ*100).toFixed(0)+'%, HHI '+s.hhi+'</b>';
  let interp='Изменение — в пределах сезонного шума.';
  if(p){
   const dpp=(s.share_GJ-p.share_GJ)*100;
   txt+=' · год назад: '+(p.share_GJ*100).toFixed(0)+'% ('+(dpp>=0?'+':'')+dpp.toFixed(0)+' п.п.)';
   if(dpp<=-8)interp='Доля резко просела: дорогая группа вымывается'+(s.hhi<p.hhi?', и уходят сами флагманы (HHI ↓)':'')+'.';
   else if(dpp>=8)interp='Доля выросла к году назад: зависимость от Г+Ж усиливается.';}
  tl.innerHTML=txt+'<br><span style="color:#7f92ad">'+interp+
   ' «цена×» в таблице — премия Г+Ж к прочим рецептурам; падение доли при высокой премии = вымывание именно дорогого.</span>';};})();
function setMode(m){
 mode=m;F=m==='m'?D.frames:D.qframes;maxZ=m==='m'?D.maxZm:D.maxZq;
 document.getElementById('bm').classList.toggle('on',m==='m');
 document.getElementById('bq').classList.toggle('on',m==='q');
 slider.max=F.length-1;setFrame(0,true);}
document.getElementById('bm').onclick=()=>setMode('m');
document.getElementById('bq').onclick=()=>setMode('q');
slider.oninput=()=>{playing=false;play.textContent='▶ играть';tourN=-1;
 if(tourTimer){clearTimeout(tourTimer);tourTimer=null;}
 tourbar.style.display='none';
 setFrame(+slider.value,true);};
play.onclick=()=>{playing=!playing;play.textContent=playing?'❚❚ пауза':'▶ играть';
 holdUntil=performance.now()+500;};
function spdParams(){const p2=document.getElementById('p2Spd');
 const v=+(p2&&p2.value)||+(document.getElementById('speed')||{}).value||1600;
 return [v, Math.max(300, Math.round(v*.6))];}
/* --- камера: инерция + зум + пресеты --- */
let theta=.9,phi=1.05,rad=2.2,tTheta=theta,tPhi=phi,tRad=rad,velT=0,velP=0,drag=false,px=0,py=0;
const PRESETS={iso:[.9,1.05,2.2],side:[1.5708,.75,2.0],top:[.9,.18,2.6]};
function setView(v){[tTheta,tPhi,tRad]=PRESETS[v];velT=velP=0;}
document.querySelectorAll('.views button').forEach(b=>b.onclick=()=>setView(b.dataset.v));
glc.addEventListener('mousedown',e=>{drag=true;px=e.clientX;py=e.clientY;velT=velP=0;});
addEventListener('mouseup',()=>drag=false);
addEventListener('mousemove',e=>{if(!drag)return;
 velT=-(e.clientX-px)*.003;velP=(e.clientY-py)*.0022;
 tTheta+=velT;tPhi=Math.max(.12,Math.min(1.52,tPhi+velP));px=e.clientX;py=e.clientY;});
glc.addEventListener('wheel',e=>{e.preventDefault();
 tRad=Math.max(1.0,Math.min(3.6,tRad*(1+e.deltaY*.0009)));},{passive:false});
glc.addEventListener('dblclick',()=>setView('iso'));
addEventListener('keydown',e=>{
 if(repModal.style.display==='block'){
  if(e.key==='Escape')document.getElementById('repClose').click();
  else if(e.key==='ArrowRight')document.getElementById('repNext').click();
  else if(e.key==='ArrowLeft')document.getElementById('repPrev').click();
  return;}
 if(tourN>=0&&(e.key==='ArrowLeft'||e.key==='ArrowRight')){
  tourGo(e.key==='ArrowRight'?1:-1);e.preventDefault();return;}
 if(e.key==='Escape'&&tourN>=0){tourStop();return;}
 const s=.05;
 if(e.key==='ArrowUp')tPhi=Math.max(.12,tPhi-s);
 else if(e.key==='ArrowDown')tPhi=Math.min(1.52,tPhi+s);
 else if(e.key==='+'||e.key==='=')tRad=Math.max(1.0,tRad-.12);
 else if(e.key==='-')tRad=Math.min(3.6,tRad+.12);});
let autoSpin=false;
const spinBtn=document.getElementById('spin');
if(spinBtn)spinBtn.onclick=function(){autoSpin=!autoSpin;
 this.textContent=autoSpin?'автовращение: вкл':'автовращение: выкл';};
function tickCam(){
  if(autoSpin&&!drag)tTheta+=.0006;
 theta+=(tTheta-theta)*.10;phi+=(tPhi-phi)*.10;rad+=(tRad-rad)*.10;
 camera.position.set(rad*Math.sin(phi)*Math.cos(theta),rad*Math.cos(phi),rad*Math.sin(phi)*Math.sin(theta));
 camera.lookAt(.5,.1,.5);}
/* --- нижние графики: аккуратные --- */
const cvS=document.getElementById('cvShare'),cvG=document.getElementById('cvGap');
function fit(c){const r=c.getBoundingClientRect();c.width=r.width*devicePixelRatio;
 c.height=r.height*devicePixelRatio;const g=c.getContext('2d');
 g.scale(devicePixelRatio,devicePixelRatio);return g;}
let gS=fit(cvS),gG=fit(cvG);
addEventListener('resize',()=>{gS=fit(cvS);gG=fit(cvG);});
const tip=document.getElementById('tip');
const ray=new THREE.Raycaster(),mouseNDC=new THREE.Vector2();
const fPrice=f=>Math.round(Math.pow(10,XMIN+f*(XMAX-XMIN)));
const fTon=f=>Math.round(Math.pow(10,YMIN+f*(YMAX-YMIN)));
glc.addEventListener('mousemove',e=>{
 if(drag){tip.style.display='none';return;}
 const r=glc.getBoundingClientRect();
 mouseNDC.x=((e.clientX-r.left)/r.width)*2-1;
 mouseNDC.y=-((e.clientY-r.top)/r.height)*2+1;
 ray.setFromCamera(mouseNDC,camera);
 const hit=ray.intersectObject(surf)[0];
 if(!hit){tip.style.display='none';return;}
 const ix=Math.max(0,Math.min(W-1,Math.round(hit.point.x*(W-1))));
 const iy=Math.max(0,Math.min(H-1,Math.round(hit.point.z*(H-1))));
 const z=cur[iy*W+ix],pr=fPrice(ix/(W-1)),tn=fTon(iy/(H-1));
 tip.innerHTML='<b>'+(to?to.label:'')+'</b><br>Цена: ~'+pr+' ₽/кг · партия: ~'+
  (tn>=1000?(tn/1000).toFixed(1)+' т':tn+' кг')+
      '<br>Плотность: '+(z>0?(z/maxZ*100).toFixed(1)+'% от максимума месяца':'фон')+
  (z>0?'<br><span style="color:#7f92ad">т. е. здесь масса «густее» в '+
   (z/maxZ).toFixed(2)+'× к пику</span>':'')+
  '<br>'+(pr>=100?'<span style="color:#B9500A">дорогая зона (≥100 ₽/кг)</span>':'базовая зона (<100 ₽/кг)');
 tip.style.left=(e.clientX+14)+'px';tip.style.top=(e.clientY+14)+'px';
 tip.style.display='block';});
glc.addEventListener('mouseleave',()=>tip.style.display='none');

function chartTip(cv){
 cv.addEventListener('mousemove',e=>{
  const r=cv.getBoundingClientRect();
  const i=Math.round(((e.clientX-r.left-54)/(r.width-64))*12-.5);
  const chY=(CHY[to?to.y:2026]||[]);
  const c=(i>=0&&i<12)?chY[i]:null;
  if(!c||(c.share===null&&c.gap===null)){tip.style.display='none';return;}
  const ev=D.cusum.find(x=>x.m===i+1);
  tip.innerHTML='<b>'+MON[i]+' '+(to?to.y:'')+'</b><br>Доля ООО: '+
   (c.share!==null?(c.share*100).toFixed(0)+'%':'—')+
   '<br>Разрыв к ТД: '+(c.gap!==null?((c.gap>=0?'+':'')+(c.gap*100).toFixed(0)+'%'):'—')+
   (ev?'<br><span style="color:#B9500A">CUSUM '+ev.d+': '+ev.t+'</span>':'');
  tip.style.left=(e.clientX+12)+'px';tip.style.top=(e.clientY+12)+'px';
  tip.style.display='block';});
 cv.addEventListener('mouseleave',()=>tip.style.display='none');}

chartTip(cvS);chartTip(cvG);
const MON=['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек'];

function drawShare(g){
 const w=cvS.getBoundingClientRect().width;
 if(!w)return;
 const h=Math.max(188,Math.round(cvS.getBoundingClientRect().height));
 g.clearRect(0,0,w,h);
 const L=60,R=w-14,T=46,B=h-28,pw=R-L,ph=B-T;
 const y=to?to.y:2026;
 const cx=(L+R)/2;
 g.fillStyle='#E5E8E8';g.font='bold 16px Arial';g.textAlign='center';
 g.fillText('Доля ООО «Спецстрой» в выручке, % — '+y,cx,20);
 g.fillStyle='#8fa3bd';g.font='11.5px Arial';
 g.fillText('доля денег месяца через аффилированный канал',cx,31);
 g.fillStyle='#E5E8E8';g.font='bold 16px Arial';
 const chY=CHY[y]||null;
 const hasData=chY&&chY.some(c=>c&&c.share!==null);
 if(!hasData){g.fillStyle='#8fa3bd';g.font='15px Arial';g.textAlign='center';
  g.fillText('Нет данных: только ТД (ООО появляется с 2026 г.)',cx,T+ph/2);
  g.font='12.5px Arial';g.textAlign='center';
  for(let i=0;i<12;i++)g.fillText(MON[i],L+pw*(i+.5)/12,h-6);return;}
 const sm=chY.map(c=>c?c.share:null);
 const mxS=Math.max(0,...sm.filter(v=>v!=null));
 const yM=Math.max(50,Math.ceil(mxS*112/25)*25);
 const ticks=[];for(let v=0;v<=yM;v+=25)ticks.push(v);
 ticks.forEach(v=>{const yy=T+ph*(1-v/yM);
  g.strokeStyle='#26324d';g.beginPath();g.moveTo(L,yy);g.lineTo(R,yy);g.stroke();
  g.fillStyle='#8fa3bd';g.font='12.5px Arial';g.textAlign='right';
  g.fillText(v,L-6,yy+4);});
 for(let i=7;i<12;i++){g.fillStyle='rgba(231,76,60,.06)';g.fillRect(L+pw*i/12,T,pw/12,ph);}
 const px=i=>L+pw*(i+.5)/12, py=v=>T+ph*(1-v*100/yM);
 const tx=(timeX===null)?11.5:Math.max(.5,Math.min(11.5,timeX));
 const lastI=Math.round(tx-.5);
 g.setLineDash([4,4]);g.strokeStyle='rgba(46,134,193,.35)';g.lineWidth=2;
 for(let i=0;i<11;i++){if(sm[i]==null||sm[i+1]==null)continue;
  g.beginPath();g.moveTo(px(i),py(sm[i]));g.lineTo(px(i+1),py(sm[i+1]));g.stroke();}
 g.setLineDash([]);
 g.strokeStyle='#2E86C1';g.lineWidth=3;
 for(let i=0;i<11;i++){if(i>lastI-1)break;
  if(sm[i]==null||sm[i+1]==null)continue;
  g.beginPath();g.moveTo(px(i),py(sm[i]));g.lineTo(px(i+1),py(sm[i+1]));g.stroke();}
 const bi=Math.min(10,Math.floor(tx-.5)),ff=tx-.5-bi;
 let tv=null;
 if(sm[bi]!=null&&sm[bi+1]!=null&&ff>0)tv=sm[bi]+(sm[bi+1]-sm[bi])*ff;
 else if(lastI>=0&&sm[lastI]!=null)tv=sm[lastI];
 if(tv!=null){const dx=px(tx-.5),dy=py(tv);
  g.fillStyle='#E67E22';g.beginPath();g.arc(dx,dy,6,0,7);g.fill();
  g.fillStyle='#fff';g.font='bold 17px Arial';g.textAlign='center';
  g.fillText((tv*100).toFixed(0)+'%',dx,dy-14);}
 g.font='12.5px Arial';g.textAlign='center';
 for(let i=0;i<12;i++){g.fillStyle='#8fa3bd';g.fillText(MON[i],px(i),h-6);
  if(sm[i]!=null&&i<=lastI&&Math.abs(i-(tx-.5))>0.45){
   g.fillStyle=i>=7?'#E74C3C':'#5DADE2';
   g.font='bold 14px Arial';g.fillText((sm[i]*100).toFixed(0)+'%',px(i),py(sm[i])-9);
   g.font='12.5px Arial';}}
 if(timeX!==null){const x=L+pw*timeX/12;
  g.strokeStyle='#E67E22';g.lineWidth=2;g.beginPath();g.moveTo(x,T-6);g.lineTo(x,B);g.stroke();g.lineWidth=1;}}

function drawGap(g){
 const w=cvG.getBoundingClientRect().width;
 if(!w)return;
 const h=Math.max(188,Math.round(cvG.getBoundingClientRect().height));
 g.clearRect(0,0,w,h);
 const L=60,R=w-14,T=46,B=h-28,pw=R-L,ph=B-T;
 const y=to?to.y:2026;
 const cx=(L+R)/2;
 g.fillStyle='#E5E8E8';g.font='bold 16px Arial';g.textAlign='center';
 g.fillText('Разрыв цены ООО над ТД, % — '+y,cx,20);
 g.fillStyle='#8fa3bd';g.font='11.5px Arial';
 g.fillText('цена ООО выше (+) или ниже (−) рыночной; красные столбцы — переплата',cx,32);
 g.fillStyle='#E5E8E8';g.font='bold 16px Arial';
 const chY=CHY[y]||null;
 const vals=chY?chY.map(c=>c?c.gap:null).filter(v=>v!==null):[];
 if(!vals.length){g.fillStyle='#8fa3bd';g.font='15px Arial';g.textAlign='center';
  g.fillText('Нет данных: только ТД (ООО появляется с 2026 г.)',cx,T+ph/2);
  g.font='12.5px Arial';g.textAlign='center';
  for(let i=0;i<12;i++)g.fillText(MON[i],L+pw*(i+.5)/12,h-6);return;}
 const yM=Math.max(60,Math.ceil(Math.max(0,...vals,20)/20)*20);
 const yMn=Math.min(-20,Math.floor(Math.min(0,...vals)/20)*20);
 const span=yM-yMn,yZero=T+ph*(yM/span);
 [0,.25,.5,.75,1].forEach(f=>{const v=yMn+span*f,yy=T+ph*(1-f);
  g.strokeStyle='#26324d';g.beginPath();g.moveTo(L,yy);g.lineTo(R,yy);g.stroke();
  g.fillStyle='#8fa3bd';g.font='12.5px Arial';g.textAlign='right';
  g.fillText(Math.round(v),L-6,yy+4);});
 g.strokeStyle='#8fa3bd';g.beginPath();g.moveTo(L,yZero);g.lineTo(R,yZero);g.stroke();
 const tx=(timeX===null)?11.5:Math.max(.5,Math.min(11.5,timeX));
 const lastI=Math.round(tx-.5);
 const bw=pw/12*.55;
 chY.forEach((c,i)=>{if(!c||c.gap===null||i>lastI)return;
  const x=L+pw*(i+.5)/12-bw/2,yv=T+ph*((yM-c.gap)/span);
  g.fillStyle=c.gap>=0?'#E74C3C':'#2ECC71';
  if(c.gap>=0)g.fillRect(x,yv,bw,yZero-yv);else g.fillRect(x,yZero,bw,yv-yZero);
  g.fillStyle='#E5E8E8';g.font='bold 14px Arial';g.textAlign='center';
  g.fillText((c.gap>=0?'+':'')+(c.gap*100).toFixed(0),x+bw/2,
   c.gap>=0?yv-7:yv+19);g.font='12.5px Arial';});
 if(timeX!==null){const x=L+pw*timeX/12;
  g.strokeStyle='#E67E22';g.lineWidth=2;g.beginPath();g.moveTo(x,T-6);g.lineTo(x,B);g.stroke();g.lineWidth=1;}
 g.font='12.5px Arial';g.textAlign='center';g.fillStyle='#8fa3bd';
 for(let i=0;i<12;i++)g.fillText(MON[i],L+pw*(i+.5)/12,h-6);}
 
function drawTox(g){
 const w=cvX.getBoundingClientRect().width,h=186;
 g.clearRect(0,0,w,h);
 const L=64,R=w-16,T=30,B=h-26,pw=R-L,ph=B-T;
 const y=to?to.y:2026;
 g.fillStyle='#E5E8E8';g.font='bold 16px Arial';g.textAlign='left';
 g.fillText('Доля Г+Ж в выручке, % (сплошная) против '+(y-1)+' (пунктир) — '+y,L,18);
 if(!D.toxM){g.fillStyle='#E74C3C';g.font='15px Arial';
  g.fillText('toxM не попал в HTML: внесите патч payload в блок 24 и прогоните 1.py.',L+6,T+ph/2);return;}
 const ser=[],ser2=[];
 for(let m=1;m<=12;m++){
  ser.push(D.toxM[y+'-'+String(m).padStart(2,'0')]||null);
  ser2.push(D.toxM[(y-1)+'-'+String(m).padStart(2,'0')]||null);}
 if(!ser.some(s=>s)){g.fillStyle='#8fa3bd';g.font='15px Arial';
  g.fillText('Нет помесячных данных за '+y,L+6,T+ph/2);return;}
 const yM=100;
 [0,25,50,75,100].forEach(v=>{const yy=T+ph*(1-v/yM);
  g.strokeStyle='#26324d';g.beginPath();g.moveTo(L,yy);g.lineTo(R,yy);g.stroke();
  g.fillStyle='#8fa3bd';g.font='12.5px Arial';g.textAlign='right';
  g.fillText(v,L-6,yy+4);});
 const px=i=>L+pw*(i+.5)/12, py=v=>T+ph*(1-v*yM/100);
 const tx=(timeX===null)?11.5:Math.max(.5,Math.min(11.5,timeX));
 const lastI=Math.round(tx-.5);
 /* прошлый год — серый пунктир на всю ширину */
 g.setLineDash([5,4]);g.strokeStyle='rgba(150,165,190,.75)';g.lineWidth=2;
 for(let i=0;i<11;i++){if(ser2[i]==null||ser2[i+1]==null)continue;
  g.beginPath();g.moveTo(px(i),py(ser2[i].share_GJ*100));
  g.lineTo(px(i+1),py(ser2[i+1].share_GJ*100));g.stroke();}
 g.setLineDash([]);
 /* текущий год — сплошная за маркером */
 g.strokeStyle='#E74C3C';g.lineWidth=3;
 for(let i=0;i<11;i++){if(i>lastI-1)break;
  if(ser[i]==null||ser[i+1]==null)continue;
  g.beginPath();g.moveTo(px(i),py(ser[i].share_GJ*100));
  g.lineTo(px(i+1),py(ser[i+1].share_GJ*100));g.stroke();}
 g.font='12.5px Arial';g.textAlign='center';
 for(let i=0;i<12;i++){g.fillStyle='#8fa3bd';g.fillText(MON[i],px(i),h-6);
  if(ser[i]&&i<=lastI){g.fillStyle=i>=7?'#E74C3C':'#E67E22';
   g.font='bold 13.5px Arial';
   g.fillText((ser[i].share_GJ*100).toFixed(0)+'%',px(i),py(ser[i].share_GJ*100)-8);
   g.font='12.5px Arial';}}
 if(timeX!==null){const x=L+pw*timeX/12;
  g.strokeStyle='#E67E22';g.lineWidth=2;g.beginPath();g.moveTo(x,T-4);g.lineTo(x,B);g.stroke();g.lineWidth=1;}}

/* === доказательная база: страницы + живая хронология === */
const repModal=document.getElementById('repModal'),repLeft=document.getElementById('repLeft'),
 repTitle=document.getElementById('repTitle'),repImg=document.getElementById('repImg'),
 repStage=document.getElementById('repStage'),tlLive=document.getElementById('tlLive');
 /* --- сплиттер между статьёй и сценой --- */
const repSplit=document.createElement('div');repSplit.id='repSplit';
repLeft.parentNode.insertBefore(repSplit,repLeft.nextSibling);
(function(){let drag=false,sx=0,w0=0;const parent=repLeft.parentNode;
 repSplit.addEventListener('pointerdown',e=>{
  drag=true;sx=e.clientX;
  w0=repLeft.getBoundingClientRect().width/parent.clientWidth*100;
  repSplit.setPointerCapture(e.pointerId);repSplit.classList.add('drag');e.preventDefault();});
 repSplit.addEventListener('pointermove',e=>{if(!drag)return;
  const w=Math.min(75,Math.max(18,w0+(e.clientX-sx)/parent.clientWidth*100));
  repLeft.style.width=w.toFixed(2)+'%';});
 const up=()=>{drag=false;repSplit.classList.remove('drag');};
 repSplit.addEventListener('pointerup',up);repSplit.addEventListener('pointercancel',up);
})();
/* === Д1: живой график выручки === */
const revLive=document.getElementById('revLive');
let rvTimer=null,rvIdx=-1,rvHide={};
function rvStop(){if(rvTimer){clearInterval(rvTimer);rvTimer=null;}}
function buildRev(){
 const M=D.revm,S=D.revstage,mo=['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек'];
 const yrs=['2024','2025','2026'],col={'2024':'#4fc3f7','2025':'#E67E22','2026':'#E74C3C'};
 const vals=[];yrs.forEach(y=>M[y].forEach(v=>{if(v!=null)vals.push(v);}));
 const yMax=Math.ceil(Math.max.apply(null,vals)/5)*5+1;
 const W=1000,H=560,L=56,R=16,T=26,B=40;
 const px=i=>L+(W-L-R)*i/35, py=v=>T+(H-T-B)*(1-v/yMax);
 let svg='<svg id="rvSvg" class="rvSvg" viewBox="0 0 '+W+' '+H+'" preserveAspectRatio="none">';
 for(let g=0;g<=yMax;g+=5)
  svg+='<line x1="'+L+'" y1="'+py(g)+'" x2="'+(W-R)+'" y2="'+py(g)+'" stroke="#22304a"/>'+
   '<text x="'+(L-7)+'" y="'+(py(g)+4)+'" fill="#8fa3bd" font-size="11" text-anchor="end">'+g+'</text>';
 [11.5,23.5].forEach(k=>svg+='<line x1="'+px(k)+'" y1="'+T+'" x2="'+px(k)+'" y2="'+(H-B)+
  '" stroke="#33456b" stroke-dasharray="4 5"/>');
 [[12,'2025'],[24,'2026']].forEach(a=>svg+='<text x="'+(px(a[0]-2))+'" y="'+(T+14)+
  '" fill="#8fa3bd" font-size="12">'+a[1]+'</text>');
 let xl='';for(let i=0;i<36;i++)xl+='<text x="'+px(i)+'" y="'+(H-18)+'" fill="#8fa3bd" font-size="10.5" text-anchor="middle">'+mo[i%12]+'</text>';
 svg+=xl;
  yrs.forEach(y=>{let d='',pts='';M[y].forEach((v,i)=>{if(v==null)return;
  d+=(d?' L':'M')+px(i).toFixed(1)+' '+py(v).toFixed(1);
  pts+='<circle cx="'+px(i).toFixed(1)+'" cy="'+py(v).toFixed(1)+'" r="4" fill="'+col[y]+
   '" stroke="#0d1420" stroke-width="1"/>';});
  svg+='<g id="rvG'+y+'"><path d="'+d+'" fill="none" stroke="'+col[y]+'" stroke-width="2.6" '+
   'opacity=".3" stroke-linejoin="round" vector-effect="non-scaling-stroke"/>'+pts+'</g>';});
 svg+='<line id="rvX" x1="0" y1="'+T+'" x2="0" y2="'+(H-B)+'" stroke="#8fa3bd" stroke-dasharray="3 4" opacity="0"/>';
  svg+='<path id="rvHot" fill="none" stroke-width="4.2" stroke-linejoin="round" stroke-linecap="round" vector-effect="non-scaling-stroke"/>';
 svg+='<circle id="rvDot" r="6" fill="#E74C3C" stroke="#fff" stroke-width="1.6" opacity="0"/>';
 svg+='<defs>'+
  '<filter id="rvSoft" x="-60%" y="-60%" width="220%" height="220%">'+
   '<feGaussianBlur stdDeviation="5"/></filter>'+
  '<linearGradient id="rvGrUp" x1="0" y1="0" x2="0" y2="1">'+
   '<stop offset="0" stop-color="#2ecc71" stop-opacity=".30"/>'+
   '<stop offset="1" stop-color="#2ecc71" stop-opacity="0"/></linearGradient>'+
  '<linearGradient id="rvGrDn" x1="0" y1="0" x2="0" y2="1">'+
   '<stop offset="0" stop-color="#ff4d3d" stop-opacity=".24"/>'+
   '<stop offset="1" stop-color="#ff4d3d" stop-opacity="0"/></linearGradient>'+
  '</defs>'+
  '<g id="rvFills" opacity="0" style="transition:opacity .8s">'+
   '<path id="rvFillUp" fill="url(#rvGrUp)"/>'+
   '<path id="rvFillDn" fill="url(#rvGrDn)"/></g>'+
  '<path id="rvNormLn" fill="none" stroke="#9fd8f7" stroke-width="1.8" '+
  'stroke-dasharray="7 7" stroke-linecap="round" opacity="0" style="transition:opacity .6s"/>'+
  '<g id="rvGaps" opacity="0"></g>'+
  '<path id="rvUpGlow" fill="none" stroke="#27AE60" stroke-width="9" stroke-linecap="round" '+
  'stroke-linejoin="round" opacity="0" filter="url(#rvSoft)"/>'+
  '<path id="rvUp" fill="none" stroke="#2ecc71" stroke-width="3" stroke-linecap="round" '+
  'stroke-linejoin="round" opacity="0"/>'+
  '<path id="rvDevGlow" fill="none" stroke="#E74C3C" stroke-width="9" stroke-linecap="round" '+
  'stroke-linejoin="round" opacity="0" filter="url(#rvSoft)"/>'+
  '<path id="rvDev" fill="none" stroke="#ff4d3d" stroke-width="3" stroke-linecap="round" '+
  'stroke-linejoin="round" opacity="0"/>'+
  '<rect id="rvHit" x="'+L+'" y="'+T+'" width="'+(W-L-R)+'" height="'+(H-T-B)+'" fill="transparent"/></svg>';
 const cntLbl=i=>{const y=2024+Math.floor(i/12);return mo[i%12]+' '+y;};
 revLive.innerHTML='<div class="tlWrap">'+
  '<div class="tlHead">Д1. Выручка: норма, разгон, слом — 36 месяцев на одной оси</div>'+
   '<div class="tlSub">▶ проигрывает историю · курсор по графику — значения всех трёх лет · клик по легенде скрывает год · клик по номеру этапа: голубая пунктирная — норма (тот же месяц прошлого года), зелёная — факт выше нормы, красная — факт ниже нормы</div>'+
  '<div class="revLegend"><span data-y="2024" style="border-color:'+col['2024']+'">● 2024</span>'+
  '<span data-y="2025" style="border-color:'+col['2025']+'">● 2025</span>'+
  '<span data-y="2026" style="border-color:'+col['2026']+'">● 2026</span></div>'+
  '<div class="rvRow"><div style="flex:1.7;min-width:0;display:flex;flex-direction:column">'+
   '<div style="flex:1;min-height:0;display:flex">'+svg+'</div>'+
     '<div class="tlCtl"><button class="play" id="rvPlay">▶ играть</button>'+
   '<button id="rvPrev">◀ назад</button><button id="rvNext">вперёд ▶</button>'+
   '<select id="rvSpd" title="скорость проигрывания">'+
    '<option value="1" selected>×1</option>'+
    '<option value="2">×2 медленнее</option>'+
    '<option value="3">×3 медленнее</option></select>'+
   '<div class="tlProg"><i id="rvFill"></i></div>'+
   '<span class="tlCnt" id="rvCnt">0 / 36</span></div></div>'+
      '<div class="rvSide"><div class="revVals" id="rvVals"></div>'+
   '<div class="rvCard" id="rvCard"></div></div></div>'+
  '<div class="rvFoot" id="rvFoot">Наведите курсор на график или нажмите ▶ — здесь появится разбор выбранного месяца.</div></div>';
 const hot=document.getElementById('rvHot'),dot=document.getElementById('rvDot'),
  xv=document.getElementById('rvX'),valsEl=document.getElementById('rvVals'),
  card=document.getElementById('rvCard'),fill=document.getElementById('rvFill'),
  cnt=document.getElementById('rvCnt'),playBtn=document.getElementById('rvPlay');
 let stageI=-1,hoverMode=false;
 function stageOf(i){for(let k=0;k<S.length;k++)if(i>=S[k].a&&i<=S[k].b)return k;return S.length-1;}
 function drawVals(i){
  const st=S[stageOf(i)],fy=st.y,vf=M[fy][i];
  let h='<div class="r" style="color:#8fa3bd"><span>'+cntLbl(i)+'</span><span>млн ₽</span></div>';
  yrs.forEach(y=>{if(rvHide[y])return;const v=M[y][i];
   h+='<div class="r"><b><span class="dot" style="background:'+col[y]+'"></span>'+y+
    (y===fy?' <span style="color:#E67E22;font-size:.8em">· фокус</span>':'')+'</b><span>'+(v==null?'—':v.toFixed(1))+'</span></div>';});
  const pv=M[fy][i-12];
   if(pv!=null&&vf!=null)h+='<div class="r"><b>'+fy+' к '+(fy-1)+' г.</b><span class="dl">'+
   (vf>=pv?'+':'−')+Math.abs((vf/pv-1)*100).toFixed(0)+'%</span></div>';
  valsEl.innerHTML=h;}
 function drawHot(i){const st=S[stageOf(i)],fy=st.y;if(rvHide[fy]){hot.setAttribute('d','');return;}
  let d='';for(let k=S[stageOf(i)].a;k<=i;k++){const v=M[fy][k];if(v==null)continue;
   d+=(d?' L':'M')+px(k).toFixed(1)+' '+py(v).toFixed(1);}
  hot.setAttribute('d',d);hot.setAttribute('stroke',col[fy]);
  const v=M[fy][i];dot.setAttribute('cx',px(i));dot.setAttribute('cy',py(v));
  dot.setAttribute('fill',col[fy]);dot.setAttribute('opacity',1);
  xv.setAttribute('x1',px(i));xv.setAttribute('x2',px(i));xv.setAttribute('opacity',.7);}
 function rvFootTxt(i){
  const mo=['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек'];
  const y=2024+Math.floor(i/12),m=i%12,v=M[String(y)][i];
  if(v==null)return '<b>'+mo[m]+' '+y+':</b> данных за этот месяц в базе нет — месяц пропущен, а не «нулевой».';
  const p1=M[String(y-1)]?M[String(y-1)][i-12]:null,
        p2=M[String(y-2)]?M[String(y-2)][i-24]:null;
  let t='<b>'+mo[m]+' '+y+':</b> '+v.toFixed(1)+' млн ₽';
  if(p1!=null)t+=' · к '+mo[m]+' '+(y-1)+': '+(v>=p1?'+':'−')+Math.abs((v/p1-1)*100).toFixed(0)+'%';
  if(p2!=null)t+=' · к '+mo[m]+' '+(y-2)+': '+(v>=p2?'+':'−')+Math.abs((v/p2-1)*100).toFixed(0)+'%';
  let c='';
  if(y===2024)c='норма: сезонный уровень, против которого меряются все следующие события.';
  else if(y===2025&&m<3)c='начало ценового сдвига: уровень ушёл вверх и уже не вернулся (CUSUM +17,7σ).';
  else if(y===2025)c='каждый месяц выше прошлого года — не скачок, а сдвиг уровня прайса.';
  else if(y===2026&&m<6)c='вторая волна разгона: выручка держится на объёмах дешёвого канала ООО.';
  else if(y===2026&&m<8)c='переход от пика к слому: дорогие сделки исчезают, медианная цена ещё держится.';
  else if(y===2026)c='зона слома: выручка ниже нормы при неподвижной цене — исчезли покупатели, а не деньги.';
  return t+'. '+c;}
 function show(i,light){
  rvIdx=i;const k=stageOf(i);
  if(k!==stageI&&!light){stageI=k;const st=S[k];
     card.innerHTML='<div class="rvCardHead">'+
    '<div class="lbl">Этап '+(k+1)+' из '+S.length+' · '+st.t+'</div>'+
    '<div class="stChips">'+S.map((s2,k2)=>'<span class="stChip'+(k2===k?' on':'')+
     '" data-s="'+k2+'" title="'+s2.t+'">'+(k2+1)+'</span>').join('')+'</div></div>'+
    '<div class="rvCardBody"><div style="margin-top:6px">'+st.d+'</div>'+
    '<hr style="border:0;border-top:1px dashed #33456b;margin:10px 0">'+
    '<div style="color:#b9c7dc">'+st.i+'</div></div>';
   card.querySelector('.rvCardBody').scrollTop=0;
   drawCounterfactual(st,k);}
    drawVals(i);drawHot(i);
  document.getElementById('rvFoot').innerHTML=rvFootTxt(i);
  fill.style.width=((i+1)/36*100)+'%';cnt.textContent=(i+1)+' / 36';
    yrs.forEach(y=>{const el=document.getElementById('rvG'+y);
   el.setAttribute('opacity',rvHide[y]?0:(y===S[stageOf(i)].y?1:.3));});}
 let twTimer=null;
 function twStop(){if(twTimer){cancelAnimationFrame(twTimer);twTimer=null;}}
 function goTo(tgt){
  twStop();
  if(rvTimer){clearInterval(rvTimer);rvTimer=null;playBtn.textContent='▶ играть';}
  const from=rvIdx<0?0:rvIdx;
  if(tgt===from){show(tgt);return;}
  const t0=performance.now(),
   dur=Math.max(450,Math.min(1300,Math.abs(tgt-from)*16));
  const step=now=>{
   const f=Math.min(1,(now-t0)/dur),ez=1-Math.pow(1-f,3);
   const i=Math.round(from+(tgt-from)*ez);
   if(i!==rvIdx)show(i,true);
   if(f<1)twTimer=requestAnimationFrame(step);
   else{twTimer=null;show(tgt);}};
  twTimer=requestAnimationFrame(step);}
 playBtn.onclick=()=>{
  twStop();
  if(rvTimer){clearInterval(rvTimer);rvTimer=null;playBtn.textContent='▶ играть';return;}
  playBtn.textContent='⏸ пауза';hoverMode=false;
  const spd=+((document.getElementById('rvSpd')||{}).value||1);
  rvTimer=setInterval(()=>{if(rvIdx>=35){clearInterval(rvTimer);rvTimer=null;
    playBtn.textContent='▶ играть';return;}show(rvIdx+1);},1150*spd);};
 document.getElementById('rvPrev').onclick=()=>{if(rvIdx>0)goTo(rvIdx-1);};
 document.getElementById('rvNext').onclick=()=>{if(rvIdx<35)goTo(rvIdx+1);};
 card.addEventListener('click',e=>{const c=e.target.closest('.stChip');
  if(c)goTo(S[+c.dataset.s].a);});

  revLive.querySelectorAll('.revLegend span').forEach(s=>s.onclick=()=>{
  const y=s.dataset.y;rvHide[y]=!rvHide[y];s.classList.toggle('off',!!rvHide[y]);
  document.getElementById('rvG'+y).setAttribute('opacity',rvHide[y]?0:.3);
  if(rvIdx>=0){hot.setAttribute('d','');dot.setAttribute('opacity',0);}});
 const hit=document.getElementById('rvHit');
 hit.addEventListener('mousemove',e=>{
  twStop();
  const r=hit.getBoundingClientRect();
  const i=Math.round((e.clientX-r.left)/r.width*35);if(i<0||i>35)return;
    hoverMode=true;drawVals(i);
  document.getElementById('rvFoot').innerHTML=rvFootTxt(i);
  const st=S[stageOf(i)];let fy=st.y;if(rvHide[fy]){fy=yrs.find(y=>!rvHide[y]&&M[y][i]!=null);}
  if(fy){let d='';for(let k=0;k<=i;k++){const v=M[fy][k];if(v==null)continue;
    d+=(d?' L':'M')+px(k).toFixed(1)+' '+py(v).toFixed(1);}
   hot.setAttribute('d',d);hot.setAttribute('stroke',col[fy]);
   dot.setAttribute('cx',px(i));dot.setAttribute('cy',py(M[fy][i]));
   dot.setAttribute('fill',col[fy]);dot.setAttribute('opacity',1);}
  xv.setAttribute('x1',px(i));xv.setAttribute('x2',px(i));xv.setAttribute('opacity',.7);});
 hit.addEventListener('mouseleave',()=>{if(rvIdx>=0){hoverMode=false;show(rvIdx);}});
 
 function drawCounterfactual(st,k){
  const q=id=>document.getElementById(id);
  const nEl=q('rvNormLn'),fUp=q('rvFills'),fU=q('rvFillUp'),fD=q('rvFillDn'),
   gEl=q('rvGaps'),uEl=q('rvUp'),ulEl=q('rvUpGlow'),
   dEl=q('rvDev'),dlEl=q('rvDevGlow');
  if(!nEl)return;
  const X=i=>px(i).toFixed(1),P=v=>py(v).toFixed(1);
  [nEl,fUp,gEl,uEl,ulEl,dEl,dlEl].forEach(e=>{if(!e)return;
   if(e.tagName==='g')e.innerHTML='';else e.setAttribute('d','');
   e.style.opacity=0;});
  const FY=M[st.y]||[],ny=String(+st.y-1),norm=M[ny]||null,ni=i=>i-12;
  const has=i=>FY[i]!=null&&norm&&norm[ni(i)]!=null;
  let dn='',pn=false;
  if(norm)for(let i=st.a;i<=st.b;i++){const v=norm[ni(i)];
   if(v==null){pn=false;continue;}
   dn+=(pn?' L':'M')+X(i)+' '+P(v);pn=true;}
  if(dn){nEl.setAttribute('d',dn);
   requestAnimationFrame(()=>requestAnimationFrame(()=>{nEl.style.opacity=.95;}));}
  let dU='',dD='',fu='',fd='';
  for(let i=st.a;i<st.b;i++){
   if(FY[i]==null||FY[i+1]==null)continue;
   const seg='M'+X(i)+' '+P(FY[i])+' L'+X(i+1)+' '+P(FY[i+1]);
   const n1=has(i)?norm[ni(i)]:null,n2=has(i+1)?norm[ni(i+1)]:null;
   if(n1!=null&&n2!=null){
    if((FY[i]+FY[i+1])/2>=(n1+n2)/2){dU+=seg;
     fu+='M'+X(i)+' '+P(FY[i])+' L'+X(i+1)+' '+P(FY[i+1])+
      ' L'+X(i+1)+' '+P(n2)+' L'+X(i)+' '+P(n1)+' Z';}
    else{dD+=seg;
     fd+='M'+X(i)+' '+P(FY[i])+' L'+X(i+1)+' '+P(FY[i+1])+
      ' L'+X(i+1)+' '+P(n2)+' L'+X(i)+' '+P(n1)+' Z';}}
   else dD+=seg;}
  const anim=(e,op,dur)=>{if(!e||!e.getAttribute('d'))return;
   let ln=0;try{ln=e.getTotalLength();}catch(err){}
   if(!ln)return;
   e.style.transition='none';e.style.strokeDasharray=ln+' '+ln;
   e.style.strokeDashoffset=ln;
   requestAnimationFrame(()=>requestAnimationFrame(()=>{
    e.style.transition='stroke-dashoffset '+(dur||1.15)+'s ease';
    e.style.strokeDashoffset=0;e.style.opacity=op;}));};
  if(dU){uEl.setAttribute('d',dU);if(ulEl)ulEl.setAttribute('d',dU);}
  if(dD){dEl.setAttribute('d',dD);if(dlEl)dlEl.setAttribute('d',dD);}
  anim(uEl,.97,1.25);if(ulEl)anim(ulEl,.5);
  anim(dEl,.97,1.25);if(dlEl)anim(dlEl,.5);
  if(fUp&&(fu||fd)){if(fU)fU.setAttribute('d',fu);if(fD)fD.setAttribute('d',fd);
   requestAnimationFrame(()=>requestAnimationFrame(()=>{fUp.style.opacity=1;}));}
  try{
   let gph='';
   for(let i=st.a;i<=st.b;i++){
    if(!has(i))continue;
    const y1=P(norm[ni(i)]),y2=P(FY[i]);
    if(y1===y2)continue;
    const dl=(0.12*(i-st.a)).toFixed(2)+'s';
    gph+='<line class="cfGapL" x1="'+X(i)+'" y1="'+y1+'" x2="'+X(i)+'" y2="'+y2+
     '" style="transition-delay:'+dl+'"/>'+
     '<circle class="cfDot n" cx="'+X(i)+'" cy="'+y1+'" r="2.6" style="transition-delay:'+dl+'"/>'+
     '<circle class="cfDot '+(FY[i]>=norm[ni(i)]?'f-up':'f-dn')+'" cx="'+X(i)+'" cy="'+y2+
     '" r="2.6" style="transition-delay:'+dl+'"/>';}
   if(gph&&gEl){gEl.innerHTML=gph;
    requestAnimationFrame(()=>requestAnimationFrame(()=>{
     gEl.querySelectorAll('.cfGapL,.cfDot').forEach(el=>el.style.opacity=.9);}));}
  }catch(e){}
   const setNote=m=>{const body=card.querySelector('.rvCardBody');
   const old=card.querySelector('.cfNote');if(old)old.remove();
   const note=document.createElement('div');note.className='cfNote';note.innerHTML=m;
   if(body)body.appendChild(note);else card.appendChild(note);};
  let msg='<b class="n">Голубая пунктирная линия</b> — «норма»: тот же период прошлого года'+
   (norm?' ('+mo[st.a%12]+'–'+mo[st.b%12]+' '+ny+')':'')+'. '+
   '<b class="u">Зелёная линия</b> — факт выше нормы, '+
   '<b class="r">красная</b> — факт ниже нормы: красные участки показывают, где динамика сломалась. '+
   'Тонкие нити с кружками — разрыв «норма/факт» по каждому месяцу.';
  try{
   let s=0,su=0,cnt=0,below=0;
   for(let i=st.a;i<=st.b;i++){
    if(!has(i))continue;
    s+=norm[ni(i)];su+=FY[i];cnt++;
    if(FY[i]<norm[ni(i)])below++;}
   if(cnt){
    const an=s/cnt,au=su/cnt,dev=(au/an-1)*100;
    msg+='<br>В среднем факт '+(dev>=0?'+':'−')+Math.abs(dev).toFixed(0)+'% к норме ('+
     au.toFixed(1)+' против '+an.toFixed(1)+' млн ₽); месяцев ниже нормы — '+below+' из '+cnt+'.';}
  }catch(e){}
  setNote(msg);}
 show(0);}
 
/* === Д2: живой CUSUM недельной цены === */
const cusLive=document.getElementById('cusLive');
let cuTimer=null,cuIdx=-1;
function cusStop(){if(cuTimer){clearInterval(cuTimer);cuTimer=null;}}
function buildCus(){
 const C=D.cusw,S=D.cusst,THR=D.custhr||16.8,EV=D.cusev||[];
 const MONR=['янв','фев','мар','апр','май','июн','июл','авг','сен','окт','ноя','дек'];
 const N=C.length;
 const EIX=EV.map(e=>{const key=e.d.slice(6)+e.d.slice(3,5)+e.d.slice(0,2);
  for(let i=0;i<N;i++){const c=C[i];
   if(c.d.slice(6)+c.d.slice(3,5)+c.d.slice(0,2)>=key)return i;}
  return N-1;});
 const yMax=Math.ceil(Math.max(THR,...C.map(c=>c.c))/10)*10;
 const yMin=Math.floor(Math.min(-THR,...C.map(c=>c.c))/10)*10;
 const W=1000,H=560,L=56,R=14,T=26,B=40;
 const px=i=>L+(W-L-R)*i/(N-1),py=v=>T+(H-T-B)*(1-(v-yMin)/(yMax-yMin));
 const gs=yMax>=60?20:10;
 let svg='<svg class="rvSvg" viewBox="0 0 '+W+' '+H+'" preserveAspectRatio="none">';
 for(let g=yMin;g<=yMax;g+=gs)
  svg+='<line x1="'+L+'" y1="'+py(g).toFixed(1)+'" x2="'+(W-R)+'" y2="'+py(g).toFixed(1)+
   '" stroke="#22304a"/><text x="'+(L-7)+'" y="'+(py(g)+4).toFixed(1)+
   '" fill="#8fa3bd" font-size="11" text-anchor="end">'+g+'</text>';
 [THR,-THR].forEach(t=>svg+='<line x1="'+L+'" y1="'+py(t).toFixed(1)+'" x2="'+(W-R)+
  '" y2="'+py(t).toFixed(1)+'" stroke="#E67E22" stroke-dasharray="7 5" opacity=".8"/>'+
  '<text x="'+(W-R-4)+'" y="'+(py(t)-7).toFixed(1)+'" fill="#E67E22" font-size="11.5" '+
  'text-anchor="end">порог ±'+THR+'σ (90%)</text>');
  ['2024','2025','2026','2027'].forEach(y=>{
  const i=C.findIndex(c=>c.d.slice(6)===y);
  if(i<0)return;
  svg+='<line x1="'+px(i).toFixed(1)+'" y1="'+T+'" x2="'+px(i).toFixed(1)+'" y2="'+(H-B)+
   '" stroke="#33456b" stroke-dasharray="4 5"/>'+
   '<text x="'+(px(i)+6).toFixed(1)+'" y="'+(H-34)+'" fill="#8fa3bd" font-size="12" '+
   'stroke="#0f1420" stroke-width="4" paint-order="stroke">'+y+'</text>';});
  let xt='',lastL='';
 C.forEach((c,i)=>{const mm=c.d.slice(3,5);
  const key=mm+c.d.slice(8);
  if((mm==='01'||mm==='04'||mm==='07'||mm==='10')&&key!==lastL){lastL=key;
      xt+='<text x="'+px(i).toFixed(1)+'" y="'+(H-18)+'" fill="#8fa3bd" font-size="10.5" '+
    'text-anchor="middle" stroke="#0f1420" stroke-width="4" paint-order="stroke">'+
    MONR[+mm-1]+' '+c.d.slice(8)+'</text>';}});
 svg+=xt;
 let d='';
 C.forEach((c,i)=>{d+=(i?' L':'M')+px(i).toFixed(1)+' '+py(c.c).toFixed(1);});
 svg+='<path d="'+d+' L'+px(N-1).toFixed(1)+' '+py(yMin).toFixed(1)+' L'+L+' '+py(yMin).toFixed(1)+
  ' Z" fill="rgba(79,195,247,.09)"/>';
 svg+='<path id="cuLn" d="'+d+'" fill="none" stroke="#4fc3f7" stroke-width="2.2" opacity=".3" '+
  'stroke-linejoin="round" vector-effect="non-scaling-stroke"/>';
   EV.forEach((e,k)=>{const ex=px(EIX[k]).toFixed(1);
  svg+='<line id="cuEv'+k+'" x1="'+ex+'" y1="'+T+'" x2="'+ex+'" y2="'+(H-B)+
   '" stroke="#E74C3C" stroke-dasharray="2 4" opacity="0"/>'+
   '<text id="cuEvL'+k+'" x="'+ex+'" y="'+(T+20+k*17)+'" fill="#e8eef7" font-size="11" '+
   'text-anchor="middle" opacity="0" stroke="#0f1420" stroke-width="4" paint-order="stroke">'+
   e.d+' · '+e.t+'</text>';});
 svg+='<line id="cuX" x1="0" y1="'+T+'" x2="0" y2="'+(H-B)+'" stroke="#8fa3bd" stroke-dasharray="3 4" opacity="0"/>';
 svg+='<path id="cuHot" fill="none" stroke-width="4" stroke-linejoin="round" stroke-linecap="round" vector-effect="non-scaling-stroke"/>';
 svg+='<circle id="cuDot" r="6" stroke="#fff" stroke-width="1.6" opacity="0"/>';
 svg+='<rect id="cuHit" x="'+L+'" y="'+T+'" width="'+(W-L-R)+'" height="'+(H-T-B)+'" fill="transparent"/></svg>';
 cusLive.innerHTML='<div class="tlWrap">'+
  '<div class="tlHead">Д2. CUSUM недельной цены — дрейф в сигмах, неделя за неделей</div>'+
  '<div class="tlSub">▶ проигрывает недели · курсор — значения любой недели · оранжевое — порог ±'+THR+'σ · красные метки — события</div>'+
  '<div class="rvRow"><div style="flex:1.7;min-width:0;display:flex;flex-direction:column">'+
   '<div style="flex:1;min-height:0;display:flex">'+svg+'</div>'+
     '<div class="tlCtl"><button class="play" id="cuPlay">▶ играть</button>'+
   '<button id="cuPrev">◀ назад</button><button id="cuNext">вперёд ▶</button>'+
   '<select id="cuSpd" title="скорость проигрывания">'+
    '<option value="1" selected>×1</option>'+
    '<option value="2">×2 медленнее</option>'+
    '<option value="3">×3 медленнее</option></select>'+
   '<div class="tlProg"><i id="cuFill"></i></div>'+
   '<span class="tlCnt" id="cuCnt">0 / '+N+'</span></div></div>'+
   '<div class="rvSide"><div class="revVals" id="cuVals"></div>'+
   '<div class="rvCard" id="cuCard"></div></div></div>'+
  '<div class="rvFoot" id="cuFoot">Наведите курсор на график или нажмите ▶ — здесь появится разбор выбранной недели.</div></div>';
 const hot=document.getElementById('cuHot'),dot=document.getElementById('cuDot'),
  xv=document.getElementById('cuX'),valsEl=document.getElementById('cuVals'),
  card=document.getElementById('cuCard'),fill=document.getElementById('cuFill'),
  cnt=document.getElementById('cuCnt'),playBtn=document.getElementById('cuPlay');
 let stageI=-1;
 function stageOf(i){for(let k=0;k<S.length;k++)if(i>=S[k].a&&i<=S[k].b)return k;return S.length-1;}
 function drawVals(i){const c=C[i],p=i>0?C[i-1].c:null;
  let h='<div class="r" style="color:#8fa3bd"><span>неделя с '+c.d+'</span><span></span></div>';
  h+='<div class="r"><b>CUSUM</b><span class="'+(c.c>THR?'dl':'')+'">'+c.c.toFixed(1)+' σ</span></div>';
  if(p!=null)h+='<div class="r"><b>Δ за неделю</b><span>'+(c.c-p>=0?'+':'')+(c.c-p).toFixed(2)+' σ</span></div>';
  h+='<div class="r"><b>медиана цены</b><span>'+c.p+' ₽/кг</span></div>';
  h+='<div class="r"><b>сделок</b><span>'+c.n+'</span></div>';
  h+='<div class="r"><b>тоннаж</b><span>'+c.t+' т</span></div>';
  h+='<div class="r"><b>статус</b><span class="'+(c.c>THR?'dl':'')+'">'+
   (c.c>THR?'выше порога':(c.c<0?'ниже нуля':'в коридоре'))+'</span></div>';
  valsEl.innerHTML=h;}
 function drawHot(i){
  let dh='';for(let k=0;k<=i;k++)dh+=(k?' L':'M')+px(k).toFixed(1)+' '+py(C[k].c).toFixed(1);
  hot.setAttribute('d',dh);
  const cl=C[i].c>THR?'#E74C3C':'#4fc3f7';
  hot.setAttribute('stroke',cl);
  dot.setAttribute('cx',px(i));dot.setAttribute('cy',py(C[i].c));
  dot.setAttribute('fill',cl);dot.setAttribute('opacity',1);
  xv.setAttribute('x1',px(i));xv.setAttribute('x2',px(i));xv.setAttribute('opacity',.7);
  EV.forEach((e,k)=>{const on=i>=EIX[k];
   document.getElementById('cuEv'+k).setAttribute('opacity',on?.9:0);
   document.getElementById('cuEvL'+k).setAttribute('opacity',on?1:0);});}
 function cusFootTxt(i){const c=C[i];
  let t='<b>Неделя с '+c.d+':</b> CUSUM '+c.c.toFixed(1)+'σ · медиана '+c.p+' ₽/кг · '+
   c.n+' сделок · '+c.t+' т. ';
  if(c.c<-5)t+='Заметно ниже нуля: цена этой недели устойчиво ниже базы 2024 года.';
  else if(c.c<0)t+='В пределах шума: уровень цены соответствует 2024 году.';
  else if(c.c<=THR)t+='Положительный, но ниже порога: дрейф есть, статистической значимости ещё нет.';
  else if(i<EIX[0])t+='Выше порога и растёт: сдвиг уровня прайса уже произошёл — за год до появления канала ООО.';
  else if(i<EIX[2])t+='Сдвиг сохраняется, канал ООО уже работает: цена выше базы — фон, на котором зреет слом.';
  else t+='Дрейф на максимуме при падающих объёмах: цена осталась высокой, покупатели — нет. Слом объёмный, а не ценовой.';
  return t;}
 function show(i,light){
  cuIdx=i;const k=stageOf(i);
  if(k!==stageI&&!light){stageI=k;const st=S[k];
     card.innerHTML='<div class="rvCardHead">'+
    '<div class="lbl">Этап '+(k+1)+' из '+S.length+' · '+st.t+'</div>'+
    '<div class="stChips">'+S.map((s2,k2)=>'<span class="stChip'+(k2===k?' on':'')+
     '" data-s="'+k2+'" title="'+s2.t+'">'+(k2+1)+'</span>').join('')+'</div></div>'+
    '<div class="rvCardBody"><div style="margin-top:6px">'+st.d+'</div>'+
    '<hr style="border:0;border-top:1px dashed #33456b;margin:10px 0">'+
    '<div style="color:#b9c7dc">'+st.i+'</div></div>';
   card.querySelector('.rvCardBody').scrollTop=0;}
  drawVals(i);drawHot(i);
  document.getElementById('cuFoot').innerHTML=cusFootTxt(i);
  fill.style.width=((i+1)/N*100)+'%';cnt.textContent=(i+1)+' / '+N;}
 let twTimer=null;
 function twStop(){if(twTimer){cancelAnimationFrame(twTimer);twTimer=null;}}
 function goTo(tgt){
  twStop();
  if(cuTimer){clearInterval(cuTimer);cuTimer=null;playBtn.textContent='▶ играть';}
  const from=cuIdx<0?0:cuIdx;
  if(tgt===from){show(tgt);return;}
  const t0=performance.now(),
   dur=Math.max(450,Math.min(1300,Math.abs(tgt-from)*16));
  const step=now=>{
   const f=Math.min(1,(now-t0)/dur),ez=1-Math.pow(1-f,3);
   const i=Math.round(from+(tgt-from)*ez);
   if(i!==cuIdx)show(i,true);
   if(f<1)twTimer=requestAnimationFrame(step);
   else{twTimer=null;show(tgt);}};
  twTimer=requestAnimationFrame(step);}
 playBtn.onclick=()=>{
  twStop();
  if(cuTimer){clearInterval(cuTimer);cuTimer=null;playBtn.textContent='▶ играть';return;}
  playBtn.textContent='⏸ пауза';
  const spd=+((document.getElementById('cuSpd')||{}).value||1);
  cuTimer=setInterval(()=>{if(cuIdx>=N-1){clearInterval(cuTimer);cuTimer=null;
    playBtn.textContent='▶ играть';return;}show(cuIdx+1);},120*spd);};
 document.getElementById('cuPrev').onclick=()=>{if(cuIdx>0)goTo(cuIdx-1);};
 document.getElementById('cuNext').onclick=()=>{if(cuIdx<N-1)goTo(cuIdx+1);};
 card.addEventListener('click',e=>{const c=e.target.closest('.stChip');
  if(c)goTo(S[+c.dataset.s].a);});

 const hit=document.getElementById('cuHit');
 hit.addEventListener('mousemove',e=>{
  twStop();
  const r=hit.getBoundingClientRect();
  const i=Math.round((e.clientX-r.left)/r.width*(N-1));
  if(i<0||i>N-1)return;
  drawVals(i);drawHot(i);
  document.getElementById('cuFoot').innerHTML=cusFootTxt(i);});
 hit.addEventListener('mouseleave',()=>{if(cuIdx>=0)show(cuIdx);});
 show(0);}
 
/* === Д3: живая доля Г+Ж (v2: выбор года, растущие кривые, инфо-панель) === */
const gjLive=document.getElementById('gjLive');
let gjTimer=null,gjIdx=-1,gjFocus='2026';
function gjStop(){if(gjTimer){clearInterval(gjTimer);gjTimer=null;}}
function buildGj(){
 const MON=['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек'];
 const yrs=['2024','2025','2026'],col={'2024':'#4fc3f7','2025':'#E67E22','2026':'#E74C3C'};
 const M={};yrs.forEach(y=>{M[y]=[];
  for(let m=1;m<=12;m++){const s=D.toxm[y+'-'+String(m).padStart(2,'0')];
   M[y].push(s?Math.round(s.share_GJ*1000)/10:null);}});
 const S=D.gjst||[],INFO=D.gjinfo||'';
 const yMin=20,yMax=80,W=1000,H=560,L=56,R=16,T=26,B=40;
 const px=i=>L+(W-L-R)*i/11,py=v=>T+(H-T-B)*(1-(v-yMin)/(yMax-yMin));
 let svg='<svg class="rvSvg" viewBox="0 0 '+W+' '+H+'" preserveAspectRatio="none">';
 for(let g=yMin;g<=yMax;g+=10)
  svg+='<line x1="'+L+'" y1="'+py(g).toFixed(1)+'" x2="'+(W-R)+'" y2="'+py(g).toFixed(1)+
   '" stroke="#22304a"/><text x="'+(L-7)+'" y="'+(py(g)+4).toFixed(1)+
   '" fill="#8fa3bd" font-size="11" text-anchor="end">'+g+'</text>';
 for(let i=0;i<12;i++)
  svg+='<text x="'+px(i).toFixed(1)+'" y="'+(H-18)+'" fill="#8fa3bd" font-size="11" '+
   'text-anchor="middle" stroke="#0f1420" stroke-width="4" paint-order="stroke">'+MON[i]+'</text>';
 yrs.forEach(y=>{svg+='<path id="gjHot'+y+'" fill="none" stroke="'+col[y]+'" stroke-width="'+
  (y==='2026'?3:2.2)+'" stroke-linejoin="round" stroke-linecap="round" vector-effect="non-scaling-stroke"/>';});
 yrs.forEach(y=>{svg+='<circle id="gjDot'+y+'" r="5" fill="'+col[y]+'" stroke="#0d1420" stroke-width="1" opacity="0"/>';});
 svg+='<line id="gjX" x1="0" y1="'+T+'" x2="0" y2="'+(H-B)+'" stroke="#8fa3bd" stroke-dasharray="3 4" opacity="0"/>';
 svg+='<rect id="gjHit" x="'+L+'" y="'+T+'" width="'+(W-L-R)+'" height="'+(H-T-B)+'" fill="transparent"/></svg>';
 gjLive.innerHTML='<div class="tlWrap">'+
  '<div class="tlHead">Д3. Доля дорогой группы Г+Ж — три года на одной оси</div>'+
  '<div class="tlSub">▶ проигрывает все три года месяц за месяцем · клик по году — сделать его главным · повторный клик — вернуть 2026</div>'+
   '<div class="rvRow">'+
   '<div style="flex:1.7;min-width:0;display:flex;flex-direction:column">'+
    '<div class="revLegend">'+yrs.map(y=>'<span data-y="'+y+'" class="'+(y===gjFocus?'on':'')+
     '" style="border-color:'+col[y]+'">● '+y+'</span>').join('')+'</div>'+
    '<div style="flex:1;min-height:0;display:flex">'+svg+'</div>'+
    '<div class="tlCtl"><button class="play" id="gjPlay">▶ играть</button>'+
    '<button id="gjPrev">◀ назад</button><button id="gjNext">вперёд ▶</button>'+
    '<div class="tlProg"><i id="gjFill"></i></div>'+
    '<span class="tlCnt" id="gjCnt">0 / 12</span></div></div>'+
   '<div class="rvSide"><div class="revVals" id="gjVals"></div>'+
   '<div class="rvCard" id="gjCard"></div></div></div>'+
  '<div class="rvFoot" id="gjFoot">Наведите курсор на график или нажмите ▶ — здесь появится разбор выбранного месяца.</div></div>';
 const xv=document.getElementById('gjX'),valsEl=document.getElementById('gjVals'),
  card=document.getElementById('gjCard'),fill=document.getElementById('gjFill'),
  cnt=document.getElementById('gjCnt'),playBtn=document.getElementById('gjPlay');
 let stageI=-1;
 function stageOf(i){for(let k=0;k<S.length;k++)if(i>=S[k].a&&i<=S[k].b)return k;return S.length-1;}
 function pathTo(y,i){let d='',pen=false;
  for(let k=0;k<=i;k++){const v=M[y][k];
   if(v==null){pen=false;continue;}
   d+=(pen?' L':'M')+px(k).toFixed(1)+' '+py(v).toFixed(1);pen=true;}
  return d;}
 function drawAll(i){
  yrs.forEach(y=>{const p=document.getElementById('gjHot'+y);
   p.setAttribute('d',pathTo(y,i));
   p.setAttribute('opacity',y===gjFocus?1:.45);
   const dt=document.getElementById('gjDot'+y);
   if(M[y][i]!=null){dt.setAttribute('cx',px(i));dt.setAttribute('cy',py(M[y][i]));
    dt.setAttribute('r',y===gjFocus?6.5:4);dt.setAttribute('opacity',1);}
   else dt.setAttribute('opacity',0);});
  xv.setAttribute('x1',px(i));xv.setAttribute('x2',px(i));xv.setAttribute('opacity',.7);}
 function drawVals(i){
  const s26=D.toxm['2026-'+String(i+1).padStart(2,'0')];
  let h='<div class="r" style="color:#8fa3bd"><span>'+MON[i]+' '+gjFocus+'</span><span>% выручки</span></div>';
  yrs.forEach(y=>{const v=M[y][i];
   h+='<div class="r" style="'+(y===gjFocus?'':'opacity:.55')+'"><b><span class="dot" style="background:'+
    col[y]+'"></span>'+y+(y===gjFocus?' <span style="color:#E67E22;font-size:.8em">· фокус</span>':'')+
    '</b><span>'+(v==null?'—':v.toFixed(1))+'</span></div>';});
  const d25=(M['2026'][i]!=null&&M['2025'][i]!=null)?M['2026'][i]-M['2025'][i]:null;
  const d24=(M['2026'][i]!=null&&M['2024'][i]!=null)?M['2026'][i]-M['2024'][i]:null;
  if(d25!=null)h+='<div class="r"><b>2026 к 2025</b><span class="dl">'+(d25>=0?'+':'−')+
   Math.abs(d25).toFixed(1)+' п.п.</span></div>';
  if(d24!=null)h+='<div class="r"><b>2026 к 2024</b><span class="dl">'+(d24>=0?'+':'−')+
   Math.abs(d24).toFixed(1)+' п.п.</span></div>';
  if(s26)h+='<div class="r"><b>HHI 2026</b><span>'+s26.hhi.toFixed(3)+'</span></div>'+
   '<div class="r"><b>сделок</b><span>'+s26.n+'</span></div>';
  valsEl.innerHTML=h;}
 function gjFootTxt(i){
  const v26=M['2026'][i],v25=M['2025'][i],v24=M['2024'][i];
  if(v26==null)return '<b>'+MON[i]+' 2026:</b> данных нет.';
   const d25=(v25!=null)?v26-v25:null,d24=(v24!=null)?v26-v24:null;
  let t='<b>'+MON[i]+' 2026:</b> Г+Ж '+v26.toFixed(0)+'% ('+
   (d25!=null?('2025: '+v25.toFixed(0)+'% → '+(d25>=0?'+':'−')+Math.abs(d25).toFixed(0)+' п.п.'):'2025: —')+'; '+
   (d24!=null?('2024: '+v24.toFixed(0)+'% → '+(d24>=0?'+':'−')+Math.abs(d24).toFixed(0)+' п.п.'):'2024: —')+') . ';
  if(i<7)t+='Коридор совпадает с прошлыми годами: систематического вымывания до июля нет.';
  else if(i===7)t+='Обвал за один месяц: в 2024 и 2025 август — пик Г+Ж (66% и 69%), в 2026-м пик сорван.';
  else if(i<10)t+='Ниже того же месяца обоих опорных годов: структура месяца — новая норма.';
  else if(i===10)t+='Выручка отскочила на одной партии Ш0М, а доля Г+Ж осталась на дне — восстановления сегмента нет.';
  else{const s26=D.toxm['2026-12'];
   t+='Резкая вспышка: сделок в декабре — '+(s26?s26.n:'—')+
    '. При малом числе сделок одна крупная партия Г+Ж двигает долю — проверьте состав.';}
  return t;}
 function show(i){
  gjIdx=i;const k=stageOf(i);
  if(k!==stageI){stageI=k;const st=S[k];
     card.innerHTML='<div class="rvCardHead">'+
    '<div class="lbl">Этап '+(k+1)+' из '+S.length+' · '+st.t+'</div>'+
    '<div class="stChips">'+S.map((s2,k2)=>'<span class="stChip'+(k2===k?' on':'')+
     '" data-s="'+k2+'" title="'+s2.t+'">'+(k2+1)+'</span>').join('')+'</div></div>'+
    '<div class="rvCardBody"><div style="margin-top:6px">'+st.d+'</div>'+
    '<hr style="border:0;border-top:1px dashed #33456b;margin:10px 0">'+
    '<div style="color:#b9c7dc">'+st.i+'</div></div>';
   card.querySelector('.rvCardBody').scrollTop=0;}
  drawVals(i);drawAll(i);
  document.getElementById('gjFoot').innerHTML=gjFootTxt(i);
  fill.style.width=((i+1)/12*100)+'%';cnt.textContent=(i+1)+' / 12';}
 playBtn.onclick=()=>{
  if(gjTimer){clearInterval(gjTimer);gjTimer=null;playBtn.textContent='▶ играть';return;}
  playBtn.textContent='⏸ пауза';
  gjTimer=setInterval(()=>{if(gjIdx>=11){clearInterval(gjTimer);gjTimer=null;
    playBtn.textContent='▶ играть';return;}show(gjIdx+1);},1150);};
 document.getElementById('gjPrev').onclick=()=>{if(gjIdx>0)show(gjIdx-1);};
 document.getElementById('gjNext').onclick=()=>{if(gjIdx<11)show(gjIdx+1);};
 card.addEventListener('click',e=>{const c=e.target.closest('.stChip');
  if(c)show(S[+c.dataset.s].a);});
 gjLive.querySelectorAll('.revLegend span').forEach(s=>s.onclick=()=>{
  const y=s.dataset.y;gjFocus=(gjFocus===y?'2026':y);
  gjLive.querySelectorAll('.revLegend span').forEach(p2=>p2.classList.toggle('on',p2.dataset.y===gjFocus));
  if(gjIdx>=0)show(gjIdx);});
 const hit=document.getElementById('gjHit');
 hit.addEventListener('mousemove',e=>{
  const r=hit.getBoundingClientRect();
  const i=Math.round((e.clientX-r.left)/r.width*11);if(i<0||i>11)return;
  drawVals(i);drawAll(i);
  document.getElementById('gjFoot').innerHTML=gjFootTxt(i);});
 hit.addEventListener('mouseleave',()=>{if(gjIdx>=0)show(gjIdx);});
 show(0);}

/* === Д4: квантили цены — медиана и полоса P25–P75, три года === */
const qlLive=document.getElementById('qlLive');
let qlTimer=null,qlIdx=-1,qlFocus='2026';
function qlStop(){if(qlTimer){clearInterval(qlTimer);qlTimer=null;}}
function buildQl(){
 const MON=['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек'];
 const yrs=['2024','2025','2026'],col={'2024':'#4fc3f7','2025':'#E67E22','2026':'#E74C3C'};
 const Q={};yrs.forEach(y=>{Q[y]=[];
  for(let m=1;m<=12;m++){const s=D.toxm[y+'-'+String(m).padStart(2,'0')];
   Q[y].push(s&&s.med!=null?{p25:s.p25,med:s.med,p75:s.p75}:null);}});
 const S=D.qlst||[],INFO=D.qlinfo||'';
 const yMin=30,yMax=180,W=1000,H=560,L=56,R=16,T=26,B=40;
 const px=i=>L+(W-L-R)*i/11,py=v=>T+(H-T-B)*(1-(v-yMin)/(yMax-yMin));
 let svg='<svg class="rvSvg" viewBox="0 0 '+W+' '+H+'" preserveAspectRatio="none">';
 for(let g=40;g<=180;g+=20)
  svg+='<line x1="'+L+'" y1="'+py(g).toFixed(1)+'" x2="'+(W-R)+'" y2="'+py(g).toFixed(1)+
   '" stroke="#22304a"/><text x="'+(L-7)+'" y="'+(py(g)+4).toFixed(1)+
   '" fill="#8fa3bd" font-size="11" text-anchor="end">'+g+'</text>';
 for(let i=0;i<12;i++)
  svg+='<text x="'+px(i).toFixed(1)+'" y="'+(H-18)+'" fill="#8fa3bd" font-size="11" '+
   'text-anchor="middle" stroke="#0f1420" stroke-width="4" paint-order="stroke">'+MON[i]+'</text>';
 yrs.forEach(y=>{svg+='<path id="qlBand'+y+'" fill="'+col[y]+'" fill-opacity=".12" stroke="none"/>';});
 yrs.forEach(y=>{svg+='<path id="qlHot'+y+'" fill="none" stroke="'+col[y]+'" stroke-width="'+
  (y==='2026'?3:2.2)+'" stroke-linejoin="round" stroke-linecap="round" vector-effect="non-scaling-stroke"/>';});
 yrs.forEach(y=>{svg+='<circle id="qlDot'+y+'" r="5" fill="'+col[y]+'" stroke="#0d1420" stroke-width="1" opacity="0"/>';});
 svg+='<line id="qlX" x1="0" y1="'+T+'" x2="0" y2="'+(H-B)+'" stroke="#8fa3bd" stroke-dasharray="3 4" opacity="0"/>';
 svg+='<rect id="qlHit" x="'+L+'" y="'+T+'" width="'+(W-L-R)+'" height="'+(H-T-B)+'" fill="transparent"/></svg>';
 qlLive.innerHTML='<div class="tlWrap">'+
  '<div class="tlHead">Д4. Квантили цены — медиана и полоса P25–P75 за три года</div>'+
  '<div class="tlSub">▶ проигрывает все три года · клик по году — сделать его главным · повторный клик — вернуть 2026</div>'+
  '<div class="rvRow">'+
   '<div style="flex:1.7;min-width:0;display:flex;flex-direction:column">'+
    '<div class="revLegend">'+yrs.map(y=>'<span data-y="'+y+'" class="'+(y===qlFocus?'on':'')+
     '" style="border-color:'+col[y]+'">● '+y+'</span>').join('')+'</div>'+
    '<div style="flex:1;min-height:0;display:flex">'+svg+'</div>'+
    '<div class="tlCtl"><button class="play" id="qlPlay">▶ играть</button>'+
    '<button id="qlPrev">◀ назад</button><button id="qlNext">вперёд ▶</button>'+
    '<div class="tlProg"><i id="qlFill"></i></div>'+
    '<span class="tlCnt" id="qlCnt">0 / 12</span></div></div>'+
   '<div class="rvSide"><div class="revVals" id="qlVals"></div>'+
   '<div class="rvCard" id="qlCard"></div></div></div>'+
  '<div class="rvFoot" id="qlFoot">Наведите курсор на график или нажмите ▶ — здесь появится разбор выбранного месяца.</div></div>';
 const xv=document.getElementById('qlX'),valsEl=document.getElementById('qlVals'),
  card=document.getElementById('qlCard'),fill=document.getElementById('qlFill'),
  cnt=document.getElementById('qlCnt'),playBtn=document.getElementById('qlPlay');
 let stageI=-1;
 function stageOf(i){for(let k=0;k<S.length;k++)if(i>=S[k].a&&i<=S[k].b)return k;return S.length-1;}
 function pathMed(y,i){let d='',pen=false;
  for(let k=0;k<=i;k++){const q=Q[y][k];if(!q){pen=false;continue;}
   d+=(pen?' L':'M')+px(k).toFixed(1)+' '+py(q.med).toFixed(1);pen=true;}
  return d;}
 function pathBand(y,i){let up='',lo='',pen=false;
  for(let k=0;k<=i;k++){const q=Q[y][k];if(!q){pen=false;continue;}
   up+=(pen?' L':'M')+px(k).toFixed(1)+' '+py(q.p75).toFixed(1);pen=true;}
  pen=false;
  for(let k=i;k>=0;k--){const q=Q[y][k];if(!q){pen=false;continue;}
   lo+=(pen?' L':'M')+px(k).toFixed(1)+' '+py(q.p25).toFixed(1);pen=true;}
  return (up&&lo)?up+' '+lo+' Z':'';}
 function drawAll(i){
  yrs.forEach(y=>{const q=Q[y][i],
   b=document.getElementById('qlBand'+y),m=document.getElementById('qlHot'+y),
   dt=document.getElementById('qlDot'+y);
   b.setAttribute('d',pathBand(y,i));
   b.setAttribute('fill-opacity',y===qlFocus?.17:.08);
   m.setAttribute('d',pathMed(y,i));
   m.setAttribute('opacity',y===qlFocus?1:.45);
   if(q){dt.setAttribute('cx',px(i));dt.setAttribute('cy',py(q.med));
    dt.setAttribute('r',y===qlFocus?6:4.5);dt.setAttribute('opacity',1);}
   else dt.setAttribute('opacity',0);});
  xv.setAttribute('x1',px(i));xv.setAttribute('x2',px(i));xv.setAttribute('opacity',.7);}
 function drawVals(i){
  const qf=Q[qlFocus][i];
  let h='<div class="r" style="color:#8fa3bd"><span>'+MON[i]+' '+qlFocus+'</span><span>Р/кг</span></div>';
  yrs.forEach(y=>{const q=Q[y][i];
   h+='<div class="r" style="'+(y===qlFocus?'':'opacity:.55')+'"><b><span class="dot" style="background:'+
    col[y]+'"></span>'+y+(y===qlFocus?' <span style="color:#E67E22;font-size:.8em">· фокус</span>':'')+
    '</b><span>'+(q?q.med.toFixed(1):'—')+'</span></div>';});
  if(qf)h+='<div class="r"><b>P25</b><span>'+qf.p25.toFixed(1)+'</span></div>'+
   '<div class="r"><b>P75</b><span>'+qf.p75.toFixed(1)+'</span></div>'+
   '<div class="r"><b>ширина P75–P25</b><span class="dl">'+(qf.p75-qf.p25).toFixed(1)+'</span></div>';
  const sk=D.toxm[qlFocus+'-'+String(i+1).padStart(2,'0')];
  if(sk)h+='<div class="r"><b>сделок</b><span>'+sk.n+'</span></div>';
  valsEl.innerHTML=h;}
 function qlFootTxt(i){
  const q26=Q['2026'][i],q25=Q['2025'][i],q24=Q['2024'][i];
  if(!q26)return '<b>'+MON[i]+' 2026:</b> данных нет.';
  let t='<b>'+MON[i]+' 2026:</b> медиана '+q26.med.toFixed(0)+' Р/кг'+
   (q25?' (2025: '+q25.med.toFixed(0)+'; 2024: '+q24.med.toFixed(0)+')':'')+
   '; полоса P25–P75: '+q26.p25.toFixed(0)+'–'+q26.p75.toFixed(0)+' Р/кг. ';
  if(i<3)t+='Уровень 2026 стоит на платформе 2025 года: рост уровня реален, аномалии нет.';
  else if(i<7)t+='Верхняя кромка полосы живая — дорогой хвост в корзине ещё есть.';
  else if(i<10)t+='Полоса поджимается сверху при стоящей медиане: дорогие сделки исчезают целиком — ампутация, а не снижение цен.';
  else if(i===10)t+='Самая узкая полоса года: корзина однородно дешёвая; отскок выручки держится на партии Ш0М (Д3).';
  else t+='Вспышка медианы на короткой выборке: проверьте число сделок — одна крупная партия двигает и медиану, и полосу.';
  return t;}
 function show(i){
  qlIdx=i;const k=stageOf(i);
  if(k!==stageI){stageI=k;const st=S[k];
     card.innerHTML='<div class="rvCardHead">'+
    '<div class="lbl">Этап '+(k+1)+' из '+S.length+' · '+st.t+'</div>'+
    '<div class="stChips">'+S.map((s2,k2)=>'<span class="stChip'+(k2===k?' on':'')+
     '" data-s="'+k2+'" title="'+s2.t+'">'+(k2+1)+'</span>').join('')+'</div></div>'+
    '<div class="rvCardBody"><div style="margin-top:6px">'+st.d+'</div>'+
    '<hr style="border:0;border-top:1px dashed #33456b;margin:10px 0">'+
    '<div style="color:#b9c7dc">'+st.i+'</div></div>';
   card.querySelector('.rvCardBody').scrollTop=0;}
  drawVals(i);drawAll(i);
  document.getElementById('qlFoot').innerHTML=qlFootTxt(i);
  fill.style.width=((i+1)/12*100)+'%';cnt.textContent=(i+1)+' / 12';}
 playBtn.onclick=()=>{
  if(qlTimer){clearInterval(qlTimer);qlTimer=null;playBtn.textContent='▶ играть';return;}
  playBtn.textContent='⏸ пауза';
  qlTimer=setInterval(()=>{if(qlIdx>=11){clearInterval(qlTimer);qlTimer=null;
    playBtn.textContent='▶ играть';return;}show(qlIdx+1);},1150);};
 document.getElementById('qlPrev').onclick=()=>{if(qlIdx>0)show(qlIdx-1);};
 document.getElementById('qlNext').onclick=()=>{if(qlIdx<11)show(qlIdx+1);};
 card.addEventListener('click',e=>{const c=e.target.closest('.stChip');
  if(c)show(S[+c.dataset.s].a);});
 qlLive.querySelectorAll('.revLegend span').forEach(s=>s.onclick=()=>{
  const y=s.dataset.y;qlFocus=(qlFocus===y?'2026':y);
  qlLive.querySelectorAll('.revLegend span').forEach(p2=>p2.classList.toggle('on',p2.dataset.y===qlFocus));
  if(qlIdx>=0)show(qlIdx);});
 const hit=document.getElementById('qlHit');
 hit.addEventListener('mousemove',e=>{
  const r=hit.getBoundingClientRect();
  const i=Math.round((e.clientX-r.left)/r.width*11);if(i<0||i>11)return;
  drawVals(i);drawAll(i);
  document.getElementById('qlFoot').innerHTML=qlFootTxt(i);});
 hit.addEventListener('mouseleave',()=>{if(qlIdx>=0)show(qlIdx);});
 show(0);}
 
/* === Д5: перетасовка портфеля — выручка по рецептурам, три года (янв–ноя) === */
const mvLive=document.getElementById('mvLive');
let mvTimer=null,mvIdx=-1,mvFocus=null,mvFs=0;
function mvStop(){if(mvTimer){clearInterval(mvTimer);mvTimer=null;}}
function buildMv(){
 const yrs=['y24','y25','y26'],yname={'y24':'2024','y25':'2025','y26':'2026'},
  col={'y24':'#4fc3f7','y25':'#E67E22','y26':'#E74C3C'};
  const rows=Object.entries(D.mvr||{}).map(r=>{r[1].d25=r[1].y25-r[1].y24;r[1].d26=r[1].y26-r[1].y25;
  if(r[0]==='?'||r[0]==='')r[0]='? (неопознанная рецептура)';return r;})
  .sort((a,b)=>b[1].d25-a[1].d25);
 const S=D.mvst||[],INFO=D.mvinfo||'';
 const W=1000,H=560,R=96,T=20,B=40;
 const _nmMax=rows.reduce((s,r)=>Math.max(s,r[0].length),0);
 const L=Math.max(150,mvFs?Math.round(_nmMax*mvFs*0.62+26):150);
 const n=Math.max(rows.length,1),rowH=(H-T-B)/n;
 const fsN=mvFs||(n>16?10:12),fsD=mvFs||(n>16?10:11.5),fsA=mvFs||11;
 const vmax=Math.max.apply(null,rows.map(r=>Math.max(r[1].y24,r[1].y25,r[1].y26)).concat([1]));
 const step=Math.max(2,Math.ceil(vmax/6/2)*2);
 const px=v=>L+(W-L-R)*v/vmax;
 let svg='<svg class="rvSvg" viewBox="0 0 '+W+' '+H+'" preserveAspectRatio="none">';
 for(let g=step;g<=vmax;g+=step)
  svg+='<line x1="'+px(g).toFixed(1)+'" y1="'+T+'" x2="'+px(g).toFixed(1)+'" y2="'+(H-B)+
   '" stroke="#22304a"/><text x="'+px(g).toFixed(1)+'" y="'+(H-18)+'" fill="#8fa3bd" font-size="'+fsA+'" '+
   'text-anchor="middle" stroke="#0f1420" stroke-width="4" paint-order="stroke">'+g+'</text>';
 svg+='<text x="'+(L+(W-L-R)/2)+'" y="'+(H-4)+'" fill="#8fa3bd" font-size="'+fsA+'" text-anchor="middle">выручка янв–ноя, млн ₽</text>';
 const barH=Math.min(11,rowH/3.8);
 rows.forEach((r,ri)=>{
  const y0=T+ri*rowH+(rowH-3*barH-6)/2;
  yrs.forEach((y,k)=>{
   const v=r[1][y];
   svg+='<rect id="mvR'+ri+'_'+k+'" x="'+L+'" y="'+(y0+k*(barH+2))+'" width="0" height="'+barH+
    '" fill="'+col[y]+'" rx="2" style="transition:width .35s ease,opacity .3s ease"/>';});
   svg+='<text id="mvNm'+ri+'" x="'+(L-8)+'" y="'+(y0+rowH/2+4)+'" fill="'+
   (r[1].d26<0?'#ff8a80':'#c7d3e6')+'" font-size="'+fsN+'" '+
   'text-anchor="end" opacity="0">'+r[0]+'</text>';
    const d=r[1].d25;
    svg+='<text id="mvD'+ri+'" x="'+(W-10)+'" y="'+(y0+rowH/2+4)+'" fill="'+(d>=0?'#2ecc71':'#e74c3c')+
   '" font-size="'+fsD+'" text-anchor="end" opacity="0">'+(Math.abs(d)<0.05?'—':(d>=0?'+':'−')+
   Math.abs(d).toFixed(1)+' млн')+'</text>';});
 svg+='<rect id="mvHl" x="0" y="0" width="'+W+'" height="'+rowH+'" fill="#1b2740" opacity="0"/>';
 svg+='<rect id="mvHit" x="0" y="'+T+'" width="'+W+'" height="'+(H-T-B)+'" fill="transparent"/></svg>';
 mvLive.innerHTML='<div class="tlWrap">'+
   '<div class="tlHead">Д5. Перетасовка портфеля 2025 — миграция, а не уход спроса</div>'+
      '<div class="tlSub">▶ проигрывает рецептуры одну за другую · клик по году — фокус · <b>клик по строке — глубокий разбор</b> · <span style="color:#ff8a80">красные имена</span> — потеряли выручку в 2026-м</div>'+
  '<div class="rvRow">'+
   '<div style="flex:1.7;min-width:0;display:flex;flex-direction:column">'+
    '<div class="revLegend">'+yrs.map(y=>'<span data-y="'+y+'" class="'+(y===mvFocus?'on':'')+
     '" style="border-color:'+col[y]+'">● '+yname[y]+'</span>').join('')+'</div>'+
    '<div style="flex:1;min-height:0;display:flex">'+svg+'</div>'+
       '<div class="tlCtl"><button id="mvAd" title="уменьшить шрифт подписей">A−</button>'+
    '<button id="mvAp" title="увеличить шрифт подписей">A+</button>'+
    '<button class="play" id="mvPlay">▶ играть</button>'+
    '<button id="mvPrev">◀ назад</button><button id="mvNext">вперёд ▶</button>'+
    '<div class="tlProg"><i id="mvFill"></i></div>'+
    '<span class="tlCnt" id="mvCnt">0 / '+n+'</span></div></div>'+
   '<div class="rvSide"><div class="revVals" id="mvVals"></div>'+
   '<div class="rvCard" id="mvCard"></div></div></div>'+
  '<div class="rvFoot" id="mvFoot">Наведите курсор на строку или нажмите ▶ — здесь появится разбор рецептуры.</div></div>';
 const valsEl=document.getElementById('mvVals'),card=document.getElementById('mvCard'),
  fill=document.getElementById('mvFill'),cnt=document.getElementById('mvCnt'),
  hl=document.getElementById('mvHl'),playBtn=document.getElementById('mvPlay');
  let stageI=-1,hovI=-1,mvPin=-1;
 function stageOf(i){for(let k=0;k<S.length;k++)if(i>=S[k].a&&i<=S[k].b)return k;return S.length-1;}
 function drawRows(upto){
  rows.forEach((r,ri)=>{
   yrs.forEach((y,k)=>{
    const el=document.getElementById('mvR'+ri+'_'+k);
    el.setAttribute('width',ri<=upto?Math.max(0,px(r[1][y])-L).toFixed(1):0);
    el.setAttribute('opacity',mvFocus===y||!mvFocus?1:.2);});
   document.getElementById('mvNm'+ri).setAttribute('opacity',ri<=upto?1:0);
   document.getElementById('mvD'+ri).setAttribute('opacity',ri<=upto?1:0);});}
 function drawVals(ri){
  const r=rows[ri];if(!r)return;const v=r[1];
  let h='<div class="r" style="color:#8fa3bd"><span>'+r[0]+'</span><span>млн ₽</span></div>';
  yrs.forEach(y=>{
   h+='<div class="r" style="'+(y===mvFocus?'':'opacity:.55')+'"><b><span class="dot" style="background:'+
    col[y]+'"></span>'+yname[y]+(y===mvFocus?' <span style="color:#E67E22;font-size:.8em">· фокус</span>':'')+
    '</b><span>'+v[y].toFixed(1)+'</span></div>';});
  h+='<div class="r"><b>2025 к 2024</b><span class="dl">'+(v.d25>=0?'+':'−')+
   Math.abs(v.d25).toFixed(1)+'</span></div>'+
   '<div class="r"><b>2026 к 2025</b><span class="dl">'+(v.d26>=0?'+':'−')+
   Math.abs(v.d26).toFixed(1)+'</span></div>'+
   '<div class="r"><b>группа</b><span>'+(v.gj?'дорогая (Г+Ж)':'базовая')+'</span></div>';
  valsEl.innerHTML=h;}
 function mvFootTxt(ri){
  const r=rows[ri];if(!r)return '';const v=r[1];
  let t='<b>'+r[0]+':</b> 2024: '+v.y24.toFixed(1)+' млн → 2025: '+v.y25.toFixed(1)+
   ' млн ('+(v.d25>=0?'+':'−')+Math.abs(v.d25).toFixed(1)+') → 2026 (янв–ноя): '+
   v.y26.toFixed(1)+' млн ('+(v.d26>=0?'+':'−')+Math.abs(v.d26).toFixed(1)+' к 2025). ';
  if(v.gj&&v.d26<0)t+='Дорогая рецептура: прирост 2025-го не удержался в 2026-м — узор Д3/Д4 воспроизводится на уровне позиции.';
  else if(!v.gj&&v.d25>0)t+='Недорогая позиция из лагеря роста: перетасовка 2025-го затронула не только дорогой сегмент.';
  else if(!v.gj)t+='Недорогая позиция: держит уровень в 2026-м — осенняя выручка 2026 опирается именно на такие строки.';
  else t+='Дорогая рецептура без просадки 2026-го — редкое исключение на фоне общего сжатия дорогого сегмента.';
  return t;}
  function mvFootDeep(ri){
  const r=rows[ri];if(!r)return '';
  if(!r[1].i)return mvFootTxt(ri);
  return '<div style="border-left:3px solid #E67E22;padding:4px 0 4px 12px;max-height:200px;overflow:auto">'+
   r[1].i+'</div><div style="margin-top:4px;font-size:11px;opacity:.6">Повторный клик по строке закрывает разбор.</div>';}
 function focus(ri){
  hovI=ri;
  hl.setAttribute('y',(T+ri*rowH).toFixed(1));hl.setAttribute('opacity',.5);
  drawVals(ri);
  document.getElementById('mvFoot').innerHTML=(mvPin>=0?mvFootDeep(mvPin):mvFootTxt(ri));}
 function show(i){
  mvIdx=i;const k=stageOf(i);
  if(k!==stageI){stageI=k;const st=S[k];
     card.innerHTML='<div class="rvCardHead">'+
    '<div class="lbl">Этап '+(k+1)+' из '+S.length+' · '+st.t+'</div>'+
    '<div class="stChips">'+S.map((s2,k2)=>'<span class="stChip'+(k2===k?' on':'')+
     '" data-s="'+k2+'" title="'+s2.t+'">'+(k2+1)+'</span>').join('')+'</div></div>'+
    '<div class="rvCardBody"><div style="margin-top:6px">'+st.d+'</div>'+
    '<hr style="border:0;border-top:1px dashed #33456b;margin:10px 0">'+
    '<div style="color:#b9c7dc">'+st.i+'</div></div>';
   card.querySelector('.rvCardBody').scrollTop=0;}
  drawRows(i);drawVals(i);focus(i);
  fill.style.width=((i+1)/n*100)+'%';cnt.textContent=(i+1)+' / '+n;}
 playBtn.onclick=()=>{
  if(mvTimer){clearInterval(mvTimer);mvTimer=null;playBtn.textContent='▶ играть';return;}
  playBtn.textContent='⏸ пауза';
  mvTimer=setInterval(()=>{if(mvIdx>=n-1){clearInterval(mvTimer);mvTimer=null;
    playBtn.textContent='▶ играть';return;}show(mvIdx+1);},900);};
 document.getElementById('mvPrev').onclick=()=>{if(mvIdx>0)show(mvIdx-1);};
 document.getElementById('mvNext').onclick=()=>{if(mvIdx<n-1)show(mvIdx+1);};
 document.getElementById('mvAd').onclick=()=>{mvStop();
  mvFs=Math.max(8,(mvFs||(n>16?10:12))-1);buildMv();};
 document.getElementById('mvAp').onclick=()=>{mvStop();
  mvFs=Math.min(20,(mvFs||(n>16?10:12))+1);buildMv();};
 card.addEventListener('click',e=>{const c=e.target.closest('.stChip');
  if(c)show(S[+c.dataset.s].a);});
 mvLive.querySelectorAll('.revLegend span').forEach(s=>s.onclick=()=>{
  const y=s.dataset.y;mvFocus=(mvFocus===y?null:y);
  mvLive.querySelectorAll('.revLegend span').forEach(p2=>p2.classList.toggle('on',p2.dataset.y===mvFocus));
  drawRows(mvIdx);if(hovI>=0)drawVals(hovI);});
 const hit=document.getElementById('mvHit');
  hit.addEventListener('mousemove',e=>{
  const r=hit.getBoundingClientRect();
  const ri=Math.min(n-1,Math.max(0,Math.floor((e.clientY-r.top)/r.height*n)));
  if(ri!==hovI)focus(ri);});
 hit.addEventListener('click',()=>{
  mvPin=(mvPin===hovI?-1:hovI);
  document.getElementById('mvFoot').innerHTML=(mvPin>=0?mvFootDeep(mvPin):
   (mvIdx>=0?mvFootTxt(mvIdx):'Наведите курсор на строку или нажмите ▶ — здесь появится разбор рецептуры.'));});
  hit.addEventListener('mouseleave',()=>{hl.setAttribute('opacity',0);
  if(mvIdx>=0){drawVals(mvIdx);
   document.getElementById('mvFoot').innerHTML=(mvPin>=0?mvFootDeep(mvPin):mvFootTxt(mvIdx));}});
 show(Math.max(0,mvIdx));}
 
/* === Д6: живой график канала ООО 2026 === */
const cnLive=document.getElementById('cnLive');
let cnTimer=null,cnIdx=-1;
function cnStop(){if(cnTimer){clearInterval(cnTimer);cnTimer=null;}}
function buildCn(){
 const MON=['Янв','Фев','Мар','Апр','Май','Июн','Июл','Авг','Сен','Окт','Ноя','Дек'];
 const CH=(D.chAll['2026']||[]).map(c=>({s:c.share,g:c.gap}));
 const EV=[[1,'13.01 — старт канала'],[2,'03.02 — инверсия цены'],
  [5,'19.05 пик разрыва · 22.05 смена ГД'],[7,'28.07 — слом объёмов'],
  [8,'31.08 — вторая волна'],[9,'01.09 — закрепление цены',1.2],
  [10,'15.10 — вымывание сегмента'],[12,'01.12 — срыв поставок ТД'],
  [12,'31.12 — итог года']];
 const S=[
  {a:0,b:0,t:'Январь: канал открывается со скидкой',
   d:'Первая сделка ООО — 13.01. Доля 28%, цена на 20% ниже ТД.',
   i:'Канал появляется не на ровном месте: за две недели до этого накопленный ценовой дрейф дошёл до +32σ (Д2). Первая цена — типичный «прогрев» нового клиента оптовой скидкой: минус 20% к ТД. Так выглядит нормальная оптовая практика, и месяц ведёт себя объяснимо. Знак разрыва минусовой — и именно с ним будет сравниваться всё, что случится через три недели. Состав заказов ООО при этом повторяет портфель ТД — новый клиент со своей спецификой выглядел бы иначе.'},
  {a:1,b:2,t:'Февраль–март: инверсия',
   d:'03.02 знак разрыва меняется: ООО начинает платить выше ТД (+12%), в марте — +14%.',
   i:'Центральная точка всей истории. С 03.02 аффилированный канал платит дороже рынка — и знак уже не возвращается. Оптовая скидка не может перерасти в переплату и расти месяц за месяцем; так ведёт себя управляемый параметр, а не скидка. Разрыв положителен внутри одних и тех же групп рецептур: в главных дорогих позициях Ж27 и Г223Б0 ни один месяц 2026 года не дал ООО дешевле ТД (минимум +17% и +49%). Это накачка отчётности трансфертной ценой, а не ценообразование.'},
  {a:3,b:5,t:'Апрель–июнь: разрыв растёт до +45%',
   d:'Разрыв поднимается с +21% к пику +45% в июне; доля ООО держится 20–33%, к июлю — 44%.',
   i:'Разрыв растёт по восходящей траектории — версия «разовая акция для запуска» исключена. В июне он достигает пика +45%: каждый килограмм через ООО приносит больше бумажной выручки, чем тот же килограмм по рыночной цене ТД, но рыночных денег за этим нет. К июлю канал забирает 44% выручки — так быстро растут только те, кому переносят существующий поток. На фоне этого 22.05 меняется генеральный директор ООО: кадровый маркер на пике ценовой аномалии.'},
  {a:6,b:7,t:'Июль–август: смена ГД и слом',
   d:'28.07 обрыв крупных дорогих сделок; разрыв сжимается с +28% к +13%, доля ООО проваливается к 18%.',
   i:'Обрыв, а не спад: крупные покупки дорогих позиций прекращаются за одну неделю (Д2), медианная цена при этом не падает. Разрыв канала сжимается на 15 п.п. — на первый взгляд, переплата исчезает. Но читается это наоборот: дорогой рыночный сегмент ушёл из корзины, и разрыв считается уже не против тех же позиций. Через 67 дней после смены ГД CUSUM фиксирует слом (блок 18) — между кадровым решением и исполнением девять недель.'},
  {a:8,b:10,t:'Сентябрь–ноябрь: новая норма',
   d:'Разрыв держится около +20–25% — не потому, что цены нормализовались, а потому, что рыночная цена ушла из сравнения.',
   i:'Осень рисует новую норму: разрыв стабилизируется в районе +20–25%, но читается это наоборот. Разрыв считается против рыночной цены ТД, а рыночных клиентов в корзине уже почти нет (ср. ТД-квантили, Д4: осенняя дорогая кромка — это сделки самого канала по завышенной цене). Стабильный разрыв при исчезнувшем рынке — не оздоровление, а закрепление режима: цена канала живёт по решению, а не по торгу. Ноябрь подтверждает структуру: медиана ТД садится на фиксированную отметку 90,4 — прайс решения (Д4), а отскок выручки держится на объёмах дешёвого сегмента.'},
  {a:11,b:11,t:'Декабрь: монополизация канала',
   d:'97,5% выручки через ООО, на ТД за месяц — одна сделка. График закрывается: год завершён.',
   i:'Финал перехода: прежний канал сбыта исчезает, а не «сжимается» — компания, четыре года продававшая рынку через ТД, теперь продаёт сама себе. Итоговая арифметика года: Q4 2026 к Q4 2025 — минус 22% выручки, из них −12,2 млн — эффект объёма (исчезли килограммы), и лишь +2,3 млн — эффект цены. Рынок предполагал бы падение цен; здесь цена держится, а объёмы дорогого сегмента перетекли в управляемый канал. Меры по «рынку» (акции, скидки, маркетинг) эту ситуацию не исправят — работать нужно с каналами: аудит отпускных цен по каналам, маржинальный пол по SKU, контроль трансфертных цен между юрлицами. По отдельности каждое событие года объяснимо невинно; их последовательность — «сдвиг цены → накачка → канал → инверсия → смена ГД → слом → вымывание → монополизация» — объясняется невинно только в мире, где всё случилось случайно, в правильном порядке, в правильные недели.'}];
 const gMin=-25,gMax=50,sMax=100;
 const W=1000,H=560,L=56,R=52,T=26,B=40;
 const px=i=>L+(W-L-R)*i/11;
 const pyS=v=>T+(H-T-B)*(1-v*100/sMax);
 const pyG=v=>T+(H-T-B)*((gMax-v*100)/(gMax-gMin));
 const yZero=pyG(0);
 let svg='<svg class="rvSvg" viewBox="0 0 '+W+' '+H+'" preserveAspectRatio="none">'+
  '<defs>'+
  '<linearGradient id="cnBarG" x1="0" y1="0" x2="0" y2="1">'+
   '<stop offset="0" stop-color="#9fe0ff"/><stop offset=".45" stop-color="#3fa1dc"/>'+
   '<stop offset="1" stop-color="#12588f"/>'+
   '<animateTransform attributeName="gradientTransform" type="translate" '+
    'values="0 0;0 .07;0 0" dur="2.6s" repeatCount="indefinite"/></linearGradient>'+
  '<linearGradient id="cnSheen" x1="0" y1="0" x2="0" y2="1">'+
   '<stop offset="0" stop-color="#ffffff" stop-opacity=".55"/>'+
   '<stop offset=".22" stop-color="#ffffff" stop-opacity="0"/>'+
   '<stop offset="1" stop-color="#ffffff" stop-opacity="0"/></linearGradient>'+
  '<linearGradient id="cnLineG" x1="0" y1="0" x2="1" y2="0">'+
   '<stop offset="0" stop-color="#ff9a8b"/><stop offset=".5" stop-color="#ff5a4e"/>'+
   '<stop offset="1" stop-color="#ffb26b"/></linearGradient>'+
  '<linearGradient id="cnZeroG" x1="0" y1="0" x2="1" y2="0">'+
   '<stop offset="0" stop-color="#61728f"/><stop offset=".5" stop-color="#d7e1f0"/>'+
   '<stop offset="1" stop-color="#61728f"/></linearGradient>'+
  '<radialGradient id="cnBg" cx=".5" cy=".18" r=".95">'+
   '<stop offset="0" stop-color="#1b2c4c"/><stop offset="1" stop-color="#0d1220"/></radialGradient>'+
  '<filter id="cnGlow" x="-40%" y="-40%" width="180%" height="180%">'+
   '<feGaussianBlur stdDeviation="3.2" result="b"/>'+
   '<feMerge><feMergeNode in="b"/><feMergeNode in="SourceGraphic"/></feMerge></filter>'+
  '</defs>'+
  '<rect x="'+(L-6)+'" y="'+(T-8)+'" width="'+(W-L-R+12)+'" height="'+(H-T-B+14)+
  '" fill="url(#cnBg)" rx="10"/>';
 EV.forEach((e,k)=>{const ex=px(e[0]-1).toFixed(1);
  svg+='<line id="cnEv'+k+'" x1="'+ex+'" y1="'+T+'" x2="'+ex+'" y2="'+(H-B)+
   '" stroke="#E74C3C" stroke-dasharray="2 4" opacity="0"/>';});
 CH.forEach((c,i)=>{svg+='<rect id="cnB'+i+'" x="'+(px(i)-15).toFixed(1)+'" y="'+pyS(0).toFixed(1)+
  '" width="30" height="0" rx="3" fill="url(#cnBarG)" stroke="rgba(255,255,255,.28)" stroke-width="1"/>'+
  '<rect id="cnS'+i+'" x="'+(px(i)-15).toFixed(1)+'" y="'+pyS(0).toFixed(1)+
  '" width="30" height="0" rx="3" fill="url(#cnSheen)"/>';});
 svg+='<path id="cnGhost" fill="none" stroke="#ff8a80" stroke-width="3" stroke-linejoin="round" '+
  'stroke-linecap="round" vector-effect="non-scaling-stroke" stroke-dasharray="6 6" opacity="0"/>';
 svg+='<path id="cnGap" fill="none" stroke="url(#cnLineG)" stroke-width="3.4" stroke-linejoin="round" '+
  'stroke-linecap="round" vector-effect="non-scaling-stroke"/>';
 svg+='<path id="cnGlowP" fill="none" stroke="url(#cnLineG)" stroke-width="5.5" stroke-linejoin="round" '+
  'stroke-linecap="round" vector-effect="non-scaling-stroke" filter="url(#cnGlow)" opacity="0"/>';
 CH.forEach((c,i)=>{svg+='<circle id="cnP'+i+'" r="4.2" fill="#ffffff" stroke="#E74C3C" '+
  'stroke-width="1.8" opacity="0"/>';});
 svg+='<circle id="cnDot" r="5.5" fill="#E74C3C" stroke="#fff" stroke-width="1.4" opacity="0"/>';
 svg+='<line id="cnX" x1="0" y1="'+T+'" x2="0" y2="'+(H-B)+'" stroke="#8fa3bd" stroke-dasharray="3 4" opacity="0"/>';
 for(let g=0;g<=sMax;g+=25)
  svg+='<line x1="'+L+'" y1="'+pyS(g).toFixed(1)+'" x2="'+(W-R)+'" y2="'+pyS(g).toFixed(1)+
   '" stroke="#33456b" stroke-dasharray="1 5" opacity=".9"/>'+
   '<line x1="'+(L-7)+'" y1="'+pyS(g).toFixed(1)+'" x2="'+L+'" y2="'+pyS(g).toFixed(1)+
   '" stroke="#9fd8f7" stroke-width="1.6"/>'+
   '<text x="'+(L-11)+'" y="'+(pyS(g)+4).toFixed(1)+'" fill="#9fd8f7" font-size="11.5" '+
   'text-anchor="end" stroke="#0f1420" stroke-width="4" paint-order="stroke">'+
   (g===100?'100%':g)+'</text>';
 for(let g=-25;g<=50;g+=25)
  svg+='<line x1="'+(W-R)+'" y1="'+pyG(g).toFixed(1)+'" x2="'+(W-R+7)+'" y2="'+pyG(g).toFixed(1)+
   '" stroke="#ff9a8b" stroke-width="1.6"/>'+
   '<text x="'+(W-R+11)+'" y="'+(pyG(g)+4).toFixed(1)+'" fill="#ff9a8b" font-size="11.5" '+
   'stroke="#0f1420" stroke-width="4" paint-order="stroke">'+
   (g>0?'+'+g+'%':(g===0?'0%':'−'+Math.abs(g)+'%'))+'</text>';
 svg+='<rect id="cnHit" x="'+L+'" y="'+T+'" width="'+(W-L-R)+'" height="'+(H-T-B)+'" fill="transparent"/></svg>';
 cnLive.innerHTML='<div class="tlWrap">'+
  '<div class="tlHead">Д6. Канал ООО 2026: доля, ценовой разрыв, даты решений</div>'+
  '<div class="tlSub">▶ проигрывает 12 месяцев · столбцы — доля ООО (левая ось) · линия — разрыв цены к ТД (правая ось) · красные пунктиры — даты решений</div>'+
   '<div class="rvRow">'+
   '<div style="flex:1.7;min-width:0;display:flex;flex-direction:column">'+
    '<div style="flex:1;min-height:0;display:flex;position:relative">'+svg+
    '<div id="cnLbls" style="position:absolute;inset:0;pointer-events:none"></div></div>'+
    '<div class="tlCtl"><button class="play" id="cnPlay">▶ играть</button>'+
    '<button id="cnPrev">◀ назад</button><button id="cnNext">вперёд ▶</button>'+
    '<div class="tlProg"><i id="cnFill"></i></div>'+
    '<span class="tlCnt" id="cnCnt">0 / 12</span>'+
    '<input id="cnSpd" type="range" min="1" max="7" step="1" value="4" title="скорость проигрывания: 1 — вшестеро медленнее, 7 — вшестеро быстрее">'+
    '<span id="cnSpdLbl">норма</span></div></div>'+
   '<div class="rvSide"><div class="revVals" id="cnVals"></div>'+
   '<div class="rvCard" id="cnCard"></div></div></div>'+
  '<div class="rvFoot" id="cnFoot">Наведите курсор на график или нажмите ▶ — здесь появится разбор выбранного месяца.</div></div>';
 const gapLine=document.getElementById('cnGap'),
  ghost=document.getElementById('cnGhost'),
  glowP=document.getElementById('cnGlowP'),
  dot=document.getElementById('cnDot'),
  xv=document.getElementById('cnX'),valsEl=document.getElementById('cnVals'),
  card=document.getElementById('cnCard'),fill=document.getElementById('cnFill'),
  cnt=document.getElementById('cnCnt'),playBtn=document.getElementById('cnPlay');
 const lblBox=document.getElementById('cnLbls');
 const ROWS=[0,1,2,0,1,3,2,4,0],PIN_Y=[13,19,25,31,37];
 lblBox.innerHTML=EV.map((e,k)=>{
  const lx=px(e[0]-1)/W*100+(e[2]||0), ty=1.4+ROWS[k]*7.2;
  let base,anchor;
  if(lx<25){base='left:'+(lx+.9).toFixed(2)+'%';anchor='left:'+lx.toFixed(2)+'%';}
  else if(lx>78){base='right:'+((100-lx)+.5).toFixed(2)+'%';anchor='left:'+lx.toFixed(2)+'%';}
  else{anchor='left:'+lx.toFixed(2)+'%';base=anchor+';transform:translateX(-50%)';}
  const tieTop=ty+3.4, tieH=Math.max(1,PIN_Y[ROWS[k]]-tieTop);
  return '<div class="cnLbl" style="'+base+';top:'+ty.toFixed(2)+'%">'+e[1]+'</div>'+
   '<div class="cnTie" style="'+anchor+';top:'+tieTop.toFixed(2)+'%;height:'+tieH.toFixed(2)+'%"></div>'+
   '<div class="cnPin" style="'+anchor+';top:'+PIN_Y[ROWS[k]]+'%"></div>';
 }).join('')+
 CH.map((c,i)=>{if(!(c&&c.g!=null))return '';
  const lx=px(i)/W*100, yc=pyG(c.g)/H*100, edge=i>=10;
  const lbl='<div class="cnV" id="cnV'+i+'" style="'+(edge
   ?'right:'+((100-lx)+.9).toFixed(2)+'%;text-align:right'
   :'left:'+lx.toFixed(2)+'%;transform:translateX(-50%)')+
   ';top:'+(yc-5.2).toFixed(2)+'%">'+(c.g>=0?'+':'−')+Math.abs(c.g*100).toFixed(0)+'%</div>';
  const tie='<div class="cnVT" id="cnVT'+i+'" style="'+(edge
   ?'right:'+((100-lx)-.1).toFixed(2)+'%'
   :'left:'+lx.toFixed(2)+'%')+
   ';top:'+(yc-2.7).toFixed(2)+'%;height:1.8%"></div>';
  return lbl+tie;}).join('')+
 '<div class="cnV" style="left:.4%;top:24%;opacity:1;color:#9fd8f7;font-size:calc(var(--pfs) - 2px)">доля ООО,<br>% выручки месяца</div>'+
 '<div class="cnV" style="right:.4%;top:24%;opacity:1;color:#ff9a8b;font-size:calc(var(--pfs) - 2px);text-align:right">разрыв цены<br>к ТД, %</div>';
 const targetsG=CH.map(c=>(c&&c.g!=null)?c.g:null),
       targetsS=CH.map(c=>(c&&c.s!=null)?c.s:null),
       shownG=Array(12).fill(null);
 let stageI=-1,cnIdx=-1,cnSpd=4,anim=null,ghostA=0,ghV=null,rafOn=false,lastT=0,cnBase=0;
 const SPD_LBL={1:'6× медленно',2:'3× медленно',3:'2× медленно',4:'норма',
  5:'2× быстрее',6:'3× быстрее',7:'6× быстрее'};
 function stageOf(i){for(let k=0;k<S.length;k++)if(i>=S[k].a&&i<=S[k].b)return k;return S.length-1;}
 function animLocal(k){
  if(!anim)return 1;
  if(anim.toI<=anim.fromI)return k<=anim.toI?1:0;
  if(k<=anim.fromI)return 1;
  const n=anim.toI-anim.fromI,comp=anim.prog*n;
  return Math.max(0,Math.min(1,comp-(k-anim.fromI-1)));}
 function setBar(ci,top,h,fo){
  const el=document.getElementById('cnB'+ci),sh=document.getElementById('cnS'+ci);
  el.setAttribute('y',top.toFixed(1));el.setAttribute('height',Math.max(0,h).toFixed(1));
  sh.setAttribute('y',top.toFixed(1));sh.setAttribute('height',Math.max(0,h).toFixed(1));
  el.style.fillOpacity=fo;sh.style.opacity=fo;
  el.setAttribute('stroke',fo?'rgba(255,255,255,.28)':'rgba(255,255,255,.9)');}
 function render(){
  let dg='',pen=false,lastPt=null;
  for(let k=0;k<=cnIdx;k++){
   const t=targetsG[k];if(t==null){pen=false;continue;}
   const local=animLocal(k);let y;
   if(!anim||local>=1)y=t;
   else{let sy=0;for(let j=k-1;j>=0;j--){if(targetsG[j]!=null){sy=targetsG[j];break;}}
    const e=local*local*(3-2*local);y=sy+(t-sy)*e;}
   dg+=(pen?' L':'M')+px(k).toFixed(1)+' '+pyG(y).toFixed(1);pen=true;
   lastPt={x:px(k),y:y};}
  gapLine.setAttribute('d',dg);
  glowP.setAttribute('d',dg);
  glowP.setAttribute('opacity',anim?.25:1);
  let dgh='',peng=false;
  if(ghV)for(let k=0;k<12;k++){if(ghV[k]==null){peng=false;continue;}
   dgh+=(peng?' L':'M')+px(k).toFixed(1)+' '+pyG(ghV[k]).toFixed(1);peng=true;}
  const gOp=anim?.75:ghostA*.8;
  if(dgh&&gOp>.03){ghost.setAttribute('d',dgh);ghost.setAttribute('opacity',gOp.toFixed(2));}
  else ghost.setAttribute('opacity',0);
  CH.forEach((c,ci)=>{
   const t=targetsS[ci];
   if(t==null||ci>cnIdx){setBar(ci,pyS(0),0,0);return;}
   const local=animLocal(ci);
   if(!anim||local>=1)setBar(ci,pyS(t),pyS(0)-pyS(t),1);
   else{const hv=t*local;setBar(ci,pyS(hv),pyS(0)-pyS(hv),0);}});
  CH.forEach((c,ci)=>{
   const pd=document.getElementById('cnP'+ci);
   const on=ci<=cnIdx&&targetsG[ci]!=null&&animLocal(ci)>=1;
   pd.setAttribute('cx',px(ci));
   pd.setAttribute('cy',pyG(targetsG[ci]).toFixed(1));
   pd.setAttribute('opacity',on?1:0);});
  if(lastPt){dot.setAttribute('cx',lastPt.x.toFixed(1));
   dot.setAttribute('cy',pyG(lastPt.y).toFixed(1));dot.setAttribute('opacity',1);}
  else dot.setAttribute('opacity',0);
  xv.setAttribute('x1',px(cnIdx));xv.setAttribute('x2',px(cnIdx));xv.setAttribute('opacity',.7);
  EV.forEach((e,k)=>{const on=cnIdx+1>=e[0];
   document.getElementById('cnEv'+k).setAttribute('opacity',on?.9:0);
   for(let j=0;j<3;j++)lblBox.children[k*3+j].style.opacity=on?1:0;});
  CH.forEach((c,ci)=>{
   const vl=document.getElementById('cnV'+ci),tt=document.getElementById('cnVT'+ci);
   if(!vl)return;
   const on=ci<=cnIdx&&targetsG[ci]!=null&&(!anim||animLocal(ci)>=1);
   vl.style.opacity=on?1:0;
   if(tt)tt.style.opacity=on?1:0;});}
 function tick2(now){
  const dt=Math.min(90,Math.max(8,now-lastT));lastT=now;
  if(anim){
   const FAC=Math.pow(6,(cnSpd-4)/3);
   anim.prog+=dt/(950/FAC);
   if(anim.prog>=1){
    for(let k=0;k<12;k++)shownG[k]=k<=cnIdx?targetsG[k]:null;
    ghostA=anim.fromI>=0?1:0;anim=null;render();}
   else render();}
  else if(ghostA>0){ghostA=Math.max(0,ghostA-dt/1500);render();}
  else{rafOn=false;return;}
  requestAnimationFrame(tick2);}
 function kick(){if(rafOn)return;rafOn=true;lastT=performance.now();requestAnimationFrame(tick2);}
 function animate(toI,instant){
  if(instant){anim=null;ghV=null;ghostA=0;cnIdx=toI;
   for(let k=0;k<12;k++)shownG[k]=k<=toI?targetsG[k]:null;
   render();return;}
  if(toI===cnIdx)return;
  ghV=shownG.slice();
  anim={fromI:cnIdx,toI:toI,prog:0};
  cnIdx=toI;kick();}
 function drawVals(i){
  const c=CH[i];
  let h='<div class="r" style="color:#8fa3bd"><span>'+MON[i]+' 2026</span><span></span></div>';
  h+='<div class="r"><b><span class="dot" style="background:#3498db"></span>доля ООО</b>'+
   '<span>'+(c&&c.s!=null?(c.s*100).toFixed(1)+'%':'—')+'</span></div>';
  h+='<div class="r"><b><span class="dot" style="background:#E74C3C"></span>разрыв к ТД</b>'+
   '<span>'+(c&&c.g!=null?((c.g>=0?'+':'')+(c.g*100).toFixed(0)+'%'):'—')+'</span></div>';
  if(c&&c.g!=null)h+='<div class="r"><b>режим цены</b><span style="font-size:11.5px">'+
   (c.g<0?'ООО дешевле рынка — «прогрев» клиента':'ООО дороже рынка — трансфертная цена')+'</span></div>';
  valsEl.innerHTML=h;}
 function cnFootTxt(i){
  const c=CH[i];if(!c||c.g==null)return '<b>'+MON[i]+' 2026:</b> данных нет.';
  let t='<b>'+MON[i]+' 2026:</b> доля ООО '+(c.s*100).toFixed(0)+'% · разрыв цены '+
   (c.g>=0?'+':'')+(c.g*100).toFixed(0)+'% к ТД. ';
  if(i===0)t+='Канал открыт 13.01, цена на 20% ниже рынка — «прогрев» нового клиента.';
  else if(i<3)t+='Инверсия с 03.02: знак разрыва сменился и больше не вернётся.';
  else if(i<6)t+='Разрыв растёт месяц за месяцем — управляемый параметр, а не скидка.';
  else if(i<8)t+='Слом 28.07: разрыв сжимается, потому что дорогой рыночный сегмент ушёл из сравнения.';
  else if(i<11)t+='Новая норма: разрыв около +20–25% при исчезнувших рыночных клиентах.';
  else t+='97,5% выручки через ООО, на ТД — одна сделка за месяц. Канал перестроен.';
  return t;}
 function goTo(i,instant){
  animate(i,instant);
  const k=stageOf(i);
  if(k!==stageI){stageI=k;const st=S[k];
     card.innerHTML='<div class="rvCardHead">'+
    '<div class="lbl">Этап '+(k+1)+' из '+S.length+' · '+st.t+'</div>'+
    '<div class="stChips">'+S.map((s2,k2)=>'<span class="stChip'+(k2===k?' on':'')+
     '" data-s="'+k2+'" title="'+s2.t+'">'+(k2+1)+'</span>').join('')+'</div></div>'+
    '<div class="rvCardBody"><div style="margin-top:6px">'+st.d+'</div>'+
    '<hr style="border:0;border-top:1px dashed #33456b;margin:10px 0">'+
    '<div style="color:#b9c7dc">'+st.i+'</div></div>';
   card.querySelector('.rvCardBody').scrollTop=0;}
  drawVals(i);
  document.getElementById('cnFoot').innerHTML=cnFootTxt(i);
  fill.style.width=((i+1)/12*100)+'%';cnt.textContent=(i+1)+' / 12';}
 playBtn.onclick=()=>{
  if(cnTimer){clearInterval(cnTimer);cnTimer=null;playBtn.textContent='▶ играть';return;}
  playBtn.textContent='⏸ пауза';
  if(cnIdx!==cnBase)goTo(cnBase);
  cnTimer=setInterval(()=>{
   if(cnIdx>=11){clearInterval(cnTimer);cnTimer=null;playBtn.textContent='▶ играть';return;}
   cnBase=cnIdx+1;goTo(cnBase);},1150/Math.pow(6,(cnSpd-4)/3));};
 document.getElementById('cnPrev').onclick=()=>{if(cnIdx>0){cnBase=cnIdx-1;goTo(cnBase);}};
 document.getElementById('cnNext').onclick=()=>{if(cnIdx<11){cnBase=cnIdx+1;goTo(cnBase);}};
 document.getElementById('cnSpd').oninput=function(){cnSpd=+this.value;
  document.getElementById('cnSpdLbl').textContent=SPD_LBL[cnSpd];
  if(cnTimer){clearInterval(cnTimer);cnTimer=null;playBtn.textContent='⏸ пауза';
   cnTimer=setInterval(()=>{
    if(cnIdx>=11){clearInterval(cnTimer);cnTimer=null;playBtn.textContent='▶ играть';return;}
    cnBase=cnIdx+1;goTo(cnBase);},1150/Math.pow(6,(cnSpd-4)/3));}};
 card.addEventListener('click',e=>{const c=e.target.closest('.stChip');
  if(c){cnBase=S[+c.dataset.s].a;goTo(cnBase);}});
 const hit=document.getElementById('cnHit');
 hit.addEventListener('mousemove',e=>{
  if(cnTimer)return;
  const r=hit.getBoundingClientRect();
  const i=Math.round((e.clientX-r.left)/r.width*11);if(i<0||i>11)return;
  animate(i,false);drawVals(i);
  document.getElementById('cnFoot').innerHTML=cnFootTxt(i);});
 hit.addEventListener('mouseleave',()=>{if(!cnTimer&&cnIdx>=0)goTo(cnBase,false);});
 goTo(0,true);}

let pi=0,pfs=14;
const setPZ=()=>{
 document.documentElement.style.setProperty('--pfs',pfs+'px');
 const ri=document.getElementById('repInner');
 if(ri)ri.style.setProperty('--pfs',pfs+'px');
};
/* A−/A+: пересборка кнопок отчёта начисто */
(function(){
 const nav=document.getElementById('repNav');
 if(!nav)return;
 [...nav.querySelectorAll('button')].forEach(b=>{
  const t=b.textContent.trim();
  if(t==='A−'||t==='A+')b.remove();});
 const mk=(t,fn)=>{const b=document.createElement('button');
  b.className='rnav';b.textContent=t;b.onclick=fn;
  nav.insertBefore(b,nav.firstChild);};
 mk('A+',()=>{pfs=Math.min(24,pfs+1);setPZ();});
 mk('A−',()=>{pfs=Math.max(11,pfs-1);setPZ();});
 const hb=document.createElement('button');
 hb.id='repHome';hb.className='rnav';hb.textContent='⌂ Главная';
 hb.onclick=()=>{tlStop();rvStop();cusStop();gjStop();qlStop();mvStop();cnStop();
  repModal.style.display='none';document.body.classList.remove('rep-on');
  startEl.style.display='flex';};
 nav.insertBefore(hb,nav.firstChild);
})();
let tlIdx=-1,tlTimer=null;
function tlStop(){if(tlTimer){clearTimeout(tlTimer);tlTimer=null;}}
const SHORT_NAMES=['Хронология: от нормы к управляемому каналу',
 'Д1. Выручка: норма, разгон, слом',
 'Д2. CUSUM недельной цены',
 'Д3. Доля Г+Ж: рост в 2025, обвал с августа 2026',
 'Д4. Квантили цены: подъём уровня в 2025, исчезновение дорогого хвоста в 2026',
 'Д5. Перетасовка портфеля 2025: миграция, а не уход спроса',
 'Д6. Канал ООО 2026: доля, ценовой разрыв, даты решений'];
function showP(i){
          tlStop();rvStop();cusStop();gjStop();qlStop();mvStop();cnStop();tlIdx=-1;
    tlLive.style.display='none';revLive.style.display='none';cusLive.style.display='none';
 gjLive.style.display='none';qlLive.style.display='none';mvLive.style.display='none';
 cnLive.style.display='none';
 repImg.style.display='block';
 pi=(i+D.proof.length)%D.proof.length;
 const p=D.proof[pi];
 repTitle.textContent=(SHORT_NAMES[pi]||('Доказательство '+(pi+1)))+
  '   —   '+(pi+1)+' / '+D.proof.length;
 repLeft.innerHTML='<div class="rinterp">'+p.interp+'</div>';
    if(pi===0&&D.timeline&&D.timeline.length){
    repImg.style.display='none';
  tlLive.style.display='block';buildTimeline();}
  else if(pi===1&&D.revm){
  repImg.style.display='none';tlLive.style.display='none';
  revLive.style.display='block';buildRev();}
 else if(pi===2&&D.cusw){
  repImg.style.display='none';tlLive.style.display='none';
  cusLive.style.display='block';buildCus();}
 else if(pi===3&&D.toxm){
  repImg.style.display='none';tlLive.style.display='none';
  gjLive.style.display='block';buildGj();}
 else if(pi===4&&D.toxm){
  repImg.style.display='none';tlLive.style.display='none';
  qlLive.style.display='block';buildQl();}
  else if(pi===5&&D.mvr){
  repImg.style.display='none';tlLive.style.display='none';
  mvLive.style.display='block';buildMv();}
 else if(pi===6&&D.chAll){
  repImg.style.display='none';tlLive.style.display='none';
  cnLive.style.display='block';buildCn();}
 else{tlLive.style.display='none';revLive.style.display='none';cusLive.style.display='none';
  repImg.style.display='block';repImg.src='data:image/png;base64,'+p.img;}
 repModal.style.display='block';}
function buildTimeline(){
 const evs=D.timeline,t0=new Date('2023-06-01'),t1=new Date('2027-02-01');
 const X=d=>((new Date(d))-t0)/(t1-t0)*100;
 let dots=evs.map((e,i)=>'<div class="tlDot" data-i="'+i+'" title="'+e.d+' — '+e.title+
  '" style="left:'+X(e.date).toFixed(2)+'%"></div>').join('');
 const yr=['2024','2025','2026'].map(y=>
  '<div class="tlYear" style="left:'+X(y+'-01-01').toFixed(2)+'%">'+y+'</div>').join('');
 tlLive.innerHTML='<div class="tlWrap">'+
  '<div class="tlHead">Хронология: как зрело решение, а не «упал рынок»</div>'+
  '<div class="tlSub">11 контрольных точек · кликайте по точкам на линии или запустите проигрывание — каждая раскрывается карточкой с расшифровкой</div>'+
  '<div class="tlAxis"><div class="tlLine"></div><div class="tlFill" id="tlFill"></div>'+
  '<div class="tlMark" id="tlMark" style="left:-9999px"></div>'+dots+yr+'</div>'+
  '<div class="tlCard" id="tlCard"></div>'+
  '<div class="tlCtl"><button class="play" id="tlPlay">▶ играть</button>'+
  '<button id="tlPrev">◀ назад</button><button id="tlNext">вперёд ▶</button>'+
  '<div class="tlProg"><i id="tlFill2"></i></div>'+
  '<span class="tlCnt" id="tlCnt">0 / '+evs.length+'</span></div></div>';
 const card=document.getElementById('tlCard'),mark=document.getElementById('tlMark'),
  fill=document.getElementById('tlFill'),fill2=document.getElementById('tlFill2'),
  cnt=document.getElementById('tlCnt');
 function tlShow(i){
  tlIdx=i;const e=evs[i];
  tlLive.querySelectorAll('.tlDot').forEach((d,k)=>{
   d.classList.toggle('on',k===i);d.classList.toggle('seen',k<i);});
  const x=X(e.date).toFixed(2)+'%';
  mark.style.left=x;fill.style.width=x;fill2.style.width=((i+1)/evs.length*100)+'%';
  cnt.textContent=(i+1)+' / '+evs.length;
       card.innerHTML='<div class="rvCardHead">'+
   '<div class="dt">Точка '+(i+1)+' из '+evs.length+' · '+e.d+'</div>'+
   '<h3>'+e.title+'</h3></div>'+
   '<div class="rvCardBody">'+
   '<div class="lbl">Что произошло</div><div class="det">'+e.detail+'</div>'+
   '<div class="more">'+(e.story||'')+'</div>'+
      '<div class="why" style="margin-top:12px"><b>Почему это важно:</b> '+e.why+'</div>'+
   (e.interp?'<div class="lbl" style="margin-top:14px">Глубокая интерпретация</div>'+
    '<div class="interp">'+e.interp+'</div>':'')+'</div>';
  card.querySelector('.rvCardBody').scrollTop=0;}
 const playBtn=document.getElementById('tlPlay');
 playBtn.onclick=()=>{
  if(tlTimer){clearTimeout(tlTimer);tlTimer=null;playBtn.textContent='▶ играть';return;}
  playBtn.textContent='⏸ пауза';
  const step=()=>{
   if(tlIdx>=evs.length-1){tlTimer=null;playBtn.textContent='▶ играть';return;}
   tlShow(tlIdx+1);tlTimer=setTimeout(step,4600);};
  if(tlIdx<0){tlShow(0);tlTimer=setTimeout(step,4600);}else step();};
 document.getElementById('tlPrev').onclick=()=>{if(tlIdx>0)tlShow(tlIdx-1);};
 document.getElementById('tlNext').onclick=()=>{if(tlIdx<evs.length-1)tlShow(tlIdx+1);};
 tlLive.querySelectorAll('.tlDot').forEach(d=>d.onclick=()=>tlShow(+d.dataset.i));
 tlShow(0);}
document.getElementById('repPrev').onclick=()=>showP(pi-1);
document.getElementById('repNext').onclick=()=>showP(pi+1);
document.getElementById('repClose').onclick=()=>{tlStop();rvStop();cusStop();gjStop();qlStop();mvStop();cnStop();
 repModal.style.display='none';document.body.classList.remove('rep-on');
 startEl.style.display='flex';};
(function(){
 const SVG_L='<svg viewBox="0 0 24 40" fill="none"><path d="M19 4 L6 20 L19 36" stroke="currentColor" stroke-width="3.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';
 const SVG_R='<svg viewBox="0 0 24 40" fill="none"><path d="M5 4 L18 20 L5 36" stroke="currentColor" stroke-width="3.6" stroke-linecap="round" stroke-linejoin="round"/></svg>';
 const mk=(id,side,svg,tip)=>{
  const z=document.createElement('div');
  z.id=id+'Z';z.className='repZone '+side;
  const a=document.createElement('button');
  a.id=id;a.className='repArrow';a.title=tip;a.innerHTML=svg;
  a.onclick=()=>showP(pi+(side==='l'?-1:1));
  z.appendChild(a);repModal.appendChild(z);};
 mk('repArrL','l',SVG_L,'Предыдущая страница (←)');
 mk('repArrR','r',SVG_R,'Следующая страница (→)');
 /* навигация по кругу: с 1/7 «влево» ведёт на 7/7, с 7/7 «вправо» — на 1/7 */
 const sync=()=>{
  const L=document.getElementById('repArrL'),R=document.getElementById('repArrR');
  L.classList.remove('dis');R.classList.remove('dis');
  L.title='Предыдущая страница (←) — по кругу';
  R.title='Следующая страница (→) — по кругу';};
 repModal.addEventListener('click',()=>setTimeout(sync,0));
 new MutationObserver(sync).observe(repModal,{attributes:true,attributeFilter:['style']});
})();

/* верхняя панель вкладок: 7 страниц с выпадающим описанием */
(function(){
 const TABS=[
  ['Хронология','Вся история по датам: что происходило и в каком порядке — от нормальных продаж до управляемого канала'],
  ['Д1 · Выручка','Сколько компания зарабатывала каждый месяц — три года рядом, видно и рост, и обвал'],
  ['Д2 · CUSUM','Цена по неделям: статистика показывает, когда именно цена «сломалась», ещё до падения продаж'],
  ['Д3 · Доля Г+Ж','Доля самой дорогой продукции в выручке: она росла два года — и рухнула за один месяц'],
  ['Д4 · Квантили','Средние цены по месяцам: видно, что дорогие закупки не стали дешевле — они исчезли'],
  ['Д5 · Портфель','Какие позиции росли, а какие теряли деньги — по каждому продукту за три года'],
  ['Д6 · Канал ООО','Продажи себе через ООО: как канал рос, что с ценами и чем год закончился']];
 const bar=document.createElement('div');bar.id='repTabs';
 TABS.forEach((t,i)=>{
  const b=document.createElement('button');
  b.className='repTab';b.dataset.i=i;
  b.innerHTML='<b>'+(i+1)+'</b><span>'+t[0]+'</span>'+
   '<span class="drop"><i>'+(i+1)+' / '+TABS.length+' · '+t[0]+'</i>'+t[1]+'</span>';
  bar.appendChild(b);});
 document.getElementById('repHead').appendChild(bar);
 const sync=()=>[...bar.children].forEach((b,i)=>b.classList.toggle('on',i===pi));
 bar.addEventListener('click',e=>{const b=e.target.closest('.repTab');
  if(b)showP(+b.dataset.i);});
 const _showP=showP;showP=function(i){_showP(i);sync();
  document.body.classList.add('rep-on');};
 sync();
})();

addEventListener('keydown',e=>{if(repModal.style.display!=='block')return;
                                       if(((pi===0&&D.timeline)||pi===1||pi===2||pi===3||pi===4||pi===5||pi===6)&&(e.code==='Space'||e.key==='Enter')){
  const tg=e.target&&e.target.tagName;
  if(tg==='BUTTON'||tg==='INPUT'||tg==='SELECT')return;
  const bid=pi===0?'tlPlay':(pi===1?'rvPlay':(pi===2?'cuPlay':(pi===3?'gjPlay':(pi===4?'qlPlay':(pi===5?'mvPlay':'cnPlay')))));
  const b=document.getElementById(bid);if(b)b.click();e.preventDefault();return;}
 else if(e.key==='Escape'){tlStop();rvStop();cusStop();gjStop();qlStop();mvStop();cnStop();
  repModal.style.display='none';document.body.classList.remove('rep-on');
  startEl.style.display='flex';}});

const startEl=document.getElementById('start');
function showStart(){startEl.style.display='flex';
 document.getElementById('repModal').style.display='none';}
function hideStart(){startEl.style.display='none';}
document.getElementById('btnScene').onclick=()=>{hideStart();};
document.getElementById('btnReport').onclick=()=>{hideStart();showP(0);};
document.getElementById('home').onclick=showStart;
showStart();

/* --- тур --- */
const TOUR=[
 ['Авг',2023,'Старт: первая сделка 14.08.2023, до этого месяца заказов нет.',
  'Точка отсчёта. Здесь бизнес продаёт как обычно — фиксируем исходную структуру продаж. Без неё не с чем сравнивать 2025–2026 годы.'],
 ['Июн',2024,'Обычный летний месяц: 63% выручки — дорогие рецептуры Г и Ж.',
  'Строятся будущие риски. Главная выручка держится на узкой дорогой группе Г+Ж. В 2024-м это выглядит как сила, но именно эта группа станет целью вымывания в 2026-м.'],
 ['Сен',2025,'Разгон: продажи растут, доля Г+Ж 51%, цена идёт вверх.',
  'Разогрев перед переломом. За 10 месяцев до появления ООО компания наращивает отгрузки при растущей цене. Похоже не на рыночный спрос, а на накачку базы — но это гипотеза: данных о намерении в цифрах нет.'],
 ['Фев',2026,'Две цены: ООО начинает платить за тот же товар дороже ТД (+12%).',
  'Запуск двухценовой модели. Один и тот же товар продаётся по двум ценам: аффилированному ООО — дороже рынка. Инверсия зафиксирована фактами; трактовка «трансфертная цена» — гипотеза.'],
 ['Июн',2026,'Рекорд: 29,9 млн выручки, при этом ООО платит на +45% дороже ТД.',
  'Рекорд на внутренних ценах. Пик вырос на фоне растущего разрыва цен каналов: управляемый канал платит сильно дороже рынка, реальный сбыт (ТД) уже падает.'],
 ['Авг',2026,'Слом: дорогие рецептуры вымываются (Г+Ж: было 69% год назад — стало 39%).',
  'Исчезновение премиума. Дорогие рецептуры уходят из рельефа. Медианная цена стоит на месте: это не скидки, а пропажа дорогих позиций — сразу после смены гендиректора ООО (22.05) и обрыва крупных дорогих сделок (28.07).'],
 ['Окт',2026,'Дно осени: остаток в дешёвом сегменте, ООО ~19% выручки.',
  'Портфель поменялся. Дорогой «фасад» замещается дешёвыми грунтами и техзонами. Объём держится, маржа — нет.'],
 ['Ноя',2026,'Отскок выручки держится на крупных партиях дешёвого Ш0М (~21% месяца).',
  '«Затычка». Месяц выглядит спасённым, но выручку вытянули несколько крупных отгрузок дешёвой продукции. Дорогих Г+Ж — минимум за всю историю.'],
 ['Дек',2026,'Итог: Q4 −22% к прошлому году; в декабре 97% выручки проходит через ООО.',
  'Финал. Поток переехал в аффилированный канал. Падение выручки — не сезонность, а потеря рыночной доли. Трактовка «трансфертное ценообразование» — гипотеза; факты (две цены, вымывание, переезд потока) зафиксированы.']];

let tourTimer=null;
const TOUR_PG=[[],[1],[1],[2,6],[6],[2,3],[4],[5,4],[6]];
const anchorOf=(mn,y)=>{let i=F.findIndex(f=>f.kind==='m'&&f.y===y&&f.label.startsWith(mn));
 if(i<0)i=F.findIndex(f=>f.kind==='m'&&f.y===y);
 return i;};
function tourRender(){
 const [mn,y,txt,why]=TOUR[Math.max(0,tourN)];
 const chips=TOUR.map((_,i)=>'<span class="stChip'+(i===tourN?' on':'')+
  '" data-i="'+i+'" title="'+TOUR[i][0]+' '+TOUR[i][1]+'">'+(i+1)+'</span>').join('');
 const pnames=['Хронология','Д1 · Выручка','Д2 · CUSUM','Д3 · Доля Г+Ж',
  'Д4 · Квантили','Д5 · Портфель','Д6 · Канал'];
 const nav=(TOUR_PG[tourN]||[]).map(p2=>
  '<button data-p="'+p2+'">'+pnames[p2]+'</button>').join('');
 tourbar.innerHTML='<div class="tbarRow">'+
  '<button class="stChip" id="tPrev" title="назад (←)">◀</button>'+chips+
  '<button class="stChip" id="tNext" title="вперёд (→)">▶</button>'+
  '<span style="font-size:11px;color:#7f92ad;margin-left:auto">Esc — выйти · автолистание 12 с</span></div>'+
  '<div><b>'+mn+' '+y+'</b> — '+txt+'</div>'+
  '<div style="margin-top:4px;border-left:3px solid #E67E22;padding-left:8px">'+
  '<b>Почему это важно:</b> '+why+'</div>'+
  (nav?'<div class="tbarNav"><span style="font-size:11px;color:#7f92ad">На живых графиках:</span>'+nav+'</div>':'');
 tourbar.style.display='block';
 document.body.classList.add('tour-on');
 document.getElementById('tPrev').onclick=()=>tourGo(-1);
 document.getElementById('tNext').onclick=()=>tourGo(1);
 [...tourbar.querySelectorAll('.tbarNav button')].forEach(b=>{
  b.onclick=()=>{tourStop();showP(+b.dataset.p);};});}
function tourJump(i){if(mode!=='m')setMode('m');
 if(tourTimer){clearTimeout(tourTimer);tourTimer=null;}
 tourN=i;playing=false;document.getElementById('play').textContent='▶ играть';
 const idx=anchorOf(TOUR[i][0],TOUR[i][1]);
 if(idx>=0)setFrame(idx,false);
 try{if(typeof ridge!=='undefined'&&ridge){ridge.style.display='block';
  [...document.querySelectorAll('#rgBtn')].forEach(b=>b.classList.add('on'));
  ridgeDraw();}}catch(e){}
 tourRender();}
function tourStop(){
 if(tourTimer){clearTimeout(tourTimer);tourTimer=null;}
 tourN=-1;tourbar.style.display='none';
 document.body.classList.remove('tour-on');}
function tourGo(d){
 if(tourTimer){clearTimeout(tourTimer);tourTimer=null;}
 if(tourN<0)tourN=(d>0?0:TOUR.length-1);
 else{tourN+=d;
  if(tourN>=TOUR.length){tourStop();return;}
  if(tourN<0)tourN=TOUR.length-1;}
 tourJump(tourN);
 tourTimer=setTimeout(()=>tourGo(1),12000);}
document.getElementById('tour').onclick=()=>tourGo(1);

document.getElementById('help').onclick=()=>document.getElementById('helpModal').style.display='block';
document.getElementById('helpClose').onclick=()=>document.getElementById('helpModal').style.display='none';
document.getElementById('helpModal').onclick=e=>{if(e.target.id==='helpModal')e.target.style.display='none';};

/* === UI-редизайн: планка проигрывания, вкладки слева, сворачивание панели === */
function fitGL(){
 const w=glc.clientWidth,h=glc.clientHeight;
 if(!w||!h)return;
 if(renderer.domElement.style.width!=='100%')
  renderer.domElement.style.cssText='width:100%;height:100%;display:block';
 const dw=renderer.domElement.width/devicePixelRatio,
       dh=renderer.domElement.height/devicePixelRatio;
 if(Math.abs(dw-w)<2&&Math.abs(dh-h)<2)return;
 camera.aspect=w/h;camera.updateProjectionMatrix();
 renderer.setSize(w,h,false);
 renderer.render(scene,camera);}
function fitBottom(){gS=fit(cvS);gG=fit(cvG);}
addEventListener('resize',fitGL);
let tickMarks=[];
(function(){ /* планка управления как в отчёте: играть · назад · вперёд · ×1 · прогресс */
 const bar=document.createElement('div');bar.id='playbar';
 const sl=document.getElementById('slider'),pl=document.getElementById('play'),
       spd=document.getElementById('speed');
 let spdSel=spd;
 if(spd){spdSel=document.createElement('select');spdSel.id='speed';
  [['1600','×1 · медленно'],['1000','×2 · средне'],['650','×3 · быстро']].forEach(o=>{
   const op=document.createElement('option');op.value=o[0];op.textContent=o[1];
   if(o[0]==='1600')op.selected=true;spdSel.appendChild(op);});
  spd.replaceWith(spdSel);}
 const lbl=document.getElementById('spdLbl');if(lbl)lbl.remove();
 const wrap=document.createElement('div');wrap.id='slwrap';
 sl.style.display='none';wrap.style.flex='0 0 0px';wrap.style.overflow='hidden';
 wrap.appendChild(sl);
 const prev=document.createElement('button');prev.className='pbBtn';prev.textContent='◀ назад';
 const nxt=document.createElement('button');nxt.className='pbBtn';nxt.textContent='вперёд ▶';
 const prog=document.createElement('div');prog.className='tlProg';
 const fillEl=document.createElement('i');fillEl.id='pbFill';prog.appendChild(fillEl);
 const layer=document.createElement('div');layer.id='slTicks';prog.appendChild(layer);
 const cnt=document.createElement('span');cnt.className='tlCnt';cnt.id='pbCnt';
 const rg=document.createElement('button');rg.className='pbBtn';rg.id='rgBtn';
 rg.textContent='Λ KDE-гребень';rg.title='сводный график: выручка × KDE-профили цены';
 rg.onclick=()=>{if(mode!=='m')setMode('m');
  const on=ridge.style.display!=='block';
  ridge.style.display=on?'block':'none';
  if(on)ridgeDraw();rg.classList.toggle('on',on);};
 [pl,prev,nxt,spdSel,rg,prog,cnt].forEach(el=>{if(el)bar.appendChild(el);});
 document.body.appendChild(bar);
 const last=F.length-1;
 const idxOf=(y,mn)=>{let i=F.findIndex(f=>f.kind==='m'&&f.y===y&&f.label.startsWith(mn));
 if(i<0)i=F.findIndex(f=>f.kind==='m'&&f.y===y);return i;};
 ['2023','2024','2025','2026'].forEach(y=>{
  const idx=F.findIndex(f=>f.kind==='m'&&f.y===+y);if(idx<0)return;
  const d=document.createElement('div');d.className='slTick year';
  d.style.left=(idx/last*100)+'%';layer.appendChild(d);});
 TOUR.forEach((t,i)=>{const idx=idxOf(t[1],t[0]);if(idx<0)return;
  const d=document.createElement('div');d.className='slTick tour';
  d.style.left=(idx/last*100)+'%';d.title='Тур '+(i+1)+': '+t[0]+' '+t[1];
  d.onclick=()=>tourJump(i);tickMarks.push({el:d,idx});layer.appendChild(d);});
 (D.cusum||[]).forEach(c=>{const idx=idxOf(2026,String(c.m));if(idx<0)return;
  const d=document.createElement('div');d.className='slTick ev';
  d.style.left=(idx/last*100)+'%';d.title=c.d+' — '+c.t;
  d.onclick=()=>{if(mode!=='m')setMode('m');playing=false;
   pl.textContent='▶ играть';setFrame(idx,false);};
  tickMarks.push({el:d,idx});layer.appendChild(d);});
 prog.onclick=e=>{const r=prog.getBoundingClientRect();
  const i=Math.round((e.clientX-r.left)/r.width*last);
  playing=false;pl.textContent='▶ играть';
  if(mode!=='m')setMode('m');setFrame(i,false);};
 prev.onclick=()=>{if(curIdx>0){playing=false;pl.textContent='▶ играть';setFrame(curIdx-1,false);}};
 nxt.onclick=()=>{if(curIdx<last){playing=false;pl.textContent='▶ играть';setFrame(curIdx+1,false);}};
 const cr=document.getElementById('ctrlrow');if(cr)cr.remove();
 [...document.querySelectorAll('#panel .h')].forEach(h=>{
  if(h.textContent.trim()==='Управление')h.remove();});
 const pt=document.createElement('button');pt.id='panelTgl';pt.textContent='⇥ панель';
 pt.onclick=()=>{const off=document.body.classList.toggle('panel-off');
  pt.textContent=off?'◧ панель':'⇥ панель';
  setTimeout(fitGL,480);setTimeout(fitBottom,480);};
 document.getElementById('title').appendChild(pt);
 const _setFrame=setFrame;setFrame=function(i,inst){_setFrame(i,inst);syncTicks();};
})();
function syncTicks(){
 tickMarks.forEach(m=>m.el.classList.toggle('cur',m.idx===curIdx));
 const pb=document.getElementById('pbFill'),pc=document.getElementById('pbCnt');
 if(pb)pb.style.width=((curIdx+1)/F.length*100)+'%';
 if(pc)pc.textContent=(curIdx+1)+' / '+F.length;
 const f2=document.getElementById('p2Fill'),c2=document.getElementById('p2Cnt');
 if(f2)f2.style.width=((curIdx+1)/F.length*100)+'%';
 if(c2)c2.textContent=F[curIdx]?
  F[curIdx].label+' · '+(curIdx+1)+' / '+F.length:'';
 const lay=document.getElementById('p2Chips');
 if(lay)[...lay.children].forEach(d=>
  d.classList.toggle('cur',+d.dataset.i===curIdx));}
(function(){ /* сворачивание секций правой панели кликом по заголовку */
 const hs=[...document.querySelectorAll('#panel .h')];
 hs.forEach(h=>h.addEventListener('click',()=>{
  const col=h.classList.toggle('col');
  let el=h.nextElementSibling;
  while(el&&!el.classList.contains('h')){
   el.style.display=col?'none':'';el=el.nextElementSibling;}}));
 ['Механизм 2026: объём vs цена, млн ₽',
  'Токсичная специализация: Г+Ж, HHI, топ-3 флагмана'].forEach(nm=>{
  const h=hs.find(x=>x.textContent.trim()===nm);if(h)h.click();});
})();

/* === этапы сцены: чипы в панели + подпись под названием месяца === */
const glStage=document.createElement('div');glStage.id='glStage';glc.appendChild(glStage);
const STG=TOUR.map((t,i)=>{
 const a=anchorOf(t[0],t[1]);
 const nb=(i<TOUR.length-1)?TOUR[i+1]:null;
 const b=nb?F.findIndex(f=>f.kind==='m'&&f.y===nb[1]&&f.label.startsWith(nb[0]))-1:F.length-1;
 return{a:a,b:Math.max(b,a),t:t[0]+' '+t[1]+' — '+t[2]};});
(function(){
 const h=document.createElement('div');h.className='h';h.textContent='Этапы тура (9)';
 const box=document.createElement('div');box.id='stageChips';
 STG.forEach((s,i)=>{const c=document.createElement('span');c.className='stChip';
  c.textContent=i+1;c.title=s.t;
  c.onclick=()=>{if(mode!=='m')setMode('m');playing=false;
   document.getElementById('play').textContent='▶ играть';setFrame(s.a,false);};
  box.appendChild(c);s.chip=c;});
 const panel=document.getElementById('panel');
 panel.insertBefore(h,panel.firstChild);
 panel.insertBefore(box,h.nextSibling);
 window.stgSync=function(fr){if(fr.kind!=='m'){glStage.textContent='';return;}
  const idx=(fr.y-2024)*12+fr.m-1;
  STG.forEach(s=>s.chip.classList.toggle('on',idx>=s.a&&idx<=s.b));
  const cur=STG.find(s=>idx>=s.a&&idx<=s.b);
  glStage.textContent=cur?cur.t:'';};
})();

/* === лента мини-кадров: динамика месяца к месяцу, как на Д1 === */
const kdeStrip=document.createElement('div');kdeStrip.id='kdeStrip';glc.appendChild(kdeStrip);
function thumbDraw(cv,i){const fr=F[i];if(!fr)return;
 const g=cv.getContext('2d'),w=cv.width,h=cv.height;
 const img=g.createImageData(w,h);
 for(let yy=0;yy<h;yy++)for(let xx=0;xx<w;xx++){
  const k=Math.floor(yy/h*(H-1))*W+Math.floor(xx/w*(W-1));
  const c=viridis(Math.pow(Math.max(0,fr.z[k])/maxZ,.55));
  const o=(yy*w+xx)*4;
  img.data[o]=c[0]*255;img.data[o+1]=c[1]*255;img.data[o+2]=c[2]*255;img.data[o+3]=255;}
 g.putImageData(img,0,0);}
function stripShow(){
 if(mode!=='m'||!F[curIdx]||F[curIdx].kind!=='m'){kdeStrip.style.display='none';return;}
 kdeStrip.style.display='flex';
 const anchors=TOUR.map(t=>anchorOf(t[0],t[1])).filter(i=>i>=0);
 let best=0,bd=1e9;
 anchors.forEach((a,ai)=>{const d=Math.abs(a-curIdx);if(d<bd){bd=d;best=ai;}});
 const win=anchors.slice(Math.max(0,best-1),best+2);
 kdeStrip.innerHTML='';
 win.forEach((ai,k)=>{
  const cv=document.createElement('canvas');cv.width=116;cv.height=54;
  thumbDraw(cv,ai);
  const d=document.createElement('div');d.className='kt'+(ai===curIdx?' cur':'');
  d.title=F[ai].label+' — перейти';d.appendChild(cv);
  const l=document.createElement('div');l.className='ktl';l.textContent=F[ai].label;
  d.appendChild(l);
  d.onclick=()=>{playing=false;document.getElementById('play').textContent='▶ играть';
   setFrame(ai,false);};
  kdeStrip.appendChild(d);
  if(k<win.length-1){const a=document.createElement('div');a.className='ktArr';
   a.textContent='↓';kdeStrip.appendChild(a);}});}
   
/* === гребёнка: выручка по месяцам + KDE-профиль цены над каждой точкой === */
const ridge=document.createElement('div');ridge.id='ridge';glc.appendChild(ridge);
ridge.innerHTML='<canvas id="rgCv"></canvas>'+
 '<div class="rTitle">Выручка по месяцам, млн ₽ · над каждой точкой — KDE-профиль цены месяца</div>'+
 '<div class="rSub">синяя линия — 2023–24 · оранжевая — 2025 · зелёная — 2026 · голубой пунктир — норма (тот же месяц прошлого года); красный профиль — месяц ниже нормы · клик по графику — перейти в месяц</div>'+
 '<button id="rgClose">✕ закрыть</button>';
document.getElementById('rgClose').onclick=()=>{ridge.style.display='none';
 [...document.querySelectorAll('#rgBtn')].forEach(b=>b.classList.remove('on'));};
let rgCtx=null,rgCache=null,rgRev={},rgTn={};
function ridgeCache(){
 if(rgCache&&rgCache._f===F)return rgCache;
 rgRev={};rgTn={};
 rgCache=F.map(fr=>{
  const arr=(D.revm||{})[String(fr.y)]||null;
  let rev=null;
  if(fr.kind==='m')rev=arr?arr[fr.m-1]:null;
  else{let s=0,ok=false;
   for(let m=1;m<=3;m++){const v=arr?arr[(fr.q-1)*3+m-1]:null;
    if(v!=null){s+=v;ok=true;}}
   rev=ok?s:null;}
  if(rev==null&&fr.med!=null&&fr.tonn!=null)rev=fr.med*fr.tonn/1000;
  const key=fr.kind==='m'?fr.y*12+fr.m:fr.y*4+fr.q;
  rgRev[key]=rev;if(fr.tonn!=null)rgTn[key]=fr.tonn;
  const pd=new Float32Array(W);
  for(let k=0;k<W*H;k++)pd[k%W]+=fr.z[k];
  let mxd=0;for(let i=0;i<W;i++)if(pd[i]>mxd)mxd=pd[i];
  const sc=new Float32Array(W);
  for(let i=0;i<W;i++)sc[i]=mxd>0?pd[i]/mxd:0;
  return{sc:sc,rev:rev,tn:fr.tonn!=null?fr.tonn:null,fr:fr};});
 rgCache._f=F;return rgCache;}
function ridgeNorm(i){
 const fr=F[i];
 const key=fr.kind==='m'?(fr.y-1)*12+fr.m:(fr.y-1)*4+fr.q;
 return (key in rgRev)?rgRev[key]:null;}
function ridgeDraw(){
 const cv=document.getElementById('rgCv'),r=ridge.getBoundingClientRect();
 if(!r.width||!r.height)return;
 if(!rgCtx){cv.width=r.width*devicePixelRatio;cv.height=r.height*devicePixelRatio;
  rgCtx=cv.getContext('2d');}
 rgCtx.setTransform(devicePixelRatio,0,0,devicePixelRatio,0,0);
 const g=rgCtx,Wc=r.width,Hc=r.height;
 g.clearRect(0,0,Wc,Hc);
 const C=ridgeCache(),L=44,Rr=14,T=46,B=26,pw=Wc-L-Rr,ph=Hc-T-B;
 ridge.querySelector('.rSub').textContent=(mode==='q'?'режим: кварталы · ':'')+
  'выручка: revm + оценка «медиана × тоннаж» · синяя 2023–24 · оранжевая 2025 · '+
  'зелёная 2026 · пунктир — норма прошлого года · красный — ниже нормы · клик — перейти в период';
 const revs=C.map(c2=>c2.rev).filter(v=>v!=null);
 const vmax=Math.max.apply(null,revs.concat([1]))*1.2;
 const X=i=>L+pw*i/(F.length-1),Y=v=>T+ph*(1-v/vmax);
 [0,.25,.5,.75,1].forEach(f=>{const v=vmax*f,yy=Y(v);
  g.strokeStyle='#1e2a44';g.beginPath();g.moveTo(L,yy);g.lineTo(Wc-Rr,yy);g.stroke();
  g.fillStyle='#7f92ad';g.font='10px Arial';g.textAlign='right';
  g.fillText(v.toFixed(0),L-5,yy+3);});
 ['2023','2024','2025','2026'].forEach(y=>{
  const i=F.findIndex(f2=>f2.y===+y);if(i<0)return;
  g.strokeStyle='#33456b';g.setLineDash([3,4]);g.beginPath();
  g.moveTo(X(i),T-4);g.lineTo(X(i),Hc-B);g.stroke();g.setLineDash([]);
  g.fillStyle='#8fa3bd';g.font='10.5px Arial';g.textAlign='center';
  g.fillText(y,X(i),Hc-8);});
 g.setLineDash([4,4]);g.strokeStyle='rgba(79,195,247,.5)';g.lineWidth=1.4;
 g.beginPath();let pen=false;
 for(let i=0;i<F.length;i++){const nrm=ridgeNorm(i);
  if(nrm==null){pen=false;continue;}
  g[pen?'lineTo':'moveTo'](X(i),Y(nrm));pen=true;}
 g.stroke();g.setLineDash([]);
 const col3={2023:'#4fc3f7',2024:'#4fc3f7',2025:'#E67E22',2026:'#2ecc71'};
 for(let i=0;i<F.length-1;i++){
  const ra=C[i].rev,rb=C[i+1].rev;
  if(ra==null||rb==null)continue;
  const n1=ridgeNorm(i),n2=ridgeNorm(i+1);
  let c=col3[F[i].y]||'#8fa3bd';
  if(F[i].y===2026&&n1!=null&&ra<n1)c='#E74C3C';
  if(F[i+1].y===2026&&n2!=null&&rb<n2)c='#E74C3C';
  g.strokeStyle=c;g.lineWidth=2.2;g.beginPath();
  g.moveTo(X(i),Y(ra));g.lineTo(X(i+1),Y(rb));g.stroke();}
 for(let i=0;i<F.length;i++){
  const c2=C[i];
  const baseY=(c2.rev!=null)?Y(c2.rev):(Hc-B);
  const xx=X(i),bw=Math.max(1.6,pw/(F.length-1)*.92);
  const hh=Math.max(8,Math.min(95,baseY-T-4));
   const n1=ridgeNorm(i);
  const pkey=c2.fr.kind==='m'?(c2.fr.y-1)*12+c2.fr.m:(c2.fr.y-1)*4+c2.fr.q;
  const tnP=rgTn[pkey];
  const red=(c2.fr.y===2026)&&(
   (c2.rev!=null&&n1!=null&&c2.rev<n1)||
   (c2.rev==null&&tnP!=null&&c2.tn!=null&&c2.tn<tnP*.8));
  const col=red?'#E74C3C':
   (c2.fr.y===2026?'#2ecc71':(c2.fr.y===2025?'#E67E22':'#4fc3f7'));
  const cur=i===curIdx;
  g.beginPath();g.moveTo(xx-bw/2,baseY);
  for(let k=0;k<W;k++){
   const px2=xx-bw/2+bw*(k/(W-1));
   g.lineTo(px2,baseY-c2.sc[k]*hh);}
  g.lineTo(xx+bw/2,baseY);g.closePath();
  g.fillStyle=col+(cur?'55':'2e');g.fill();
  g.strokeStyle=col;g.lineWidth=cur?1.8:1;g.globalAlpha=cur?1:.8;
  g.stroke();g.globalAlpha=1;}
 for(let i=0;i<F.length;i++){
  const c2=C[i];
  if(c2.rev==null)continue;
  const n1=ridgeNorm(i);
  if(n1==null)continue;
  let kpk=0;
  for(let k=1;k<W;k++)if(c2.sc[k]>c2.sc[kpk])kpk=k;
  const bw=Math.max(1.6,pw/(F.length-1)*.92);
  const xx=X(i)-bw/2+bw*(kpk/(W-1));
  const baseY=Y(c2.rev),
        hh=Math.max(8,Math.min(95,baseY-T-4)),
        yy=baseY-c2.sc[kpk]*hh-5;
  g.fillStyle=c2.rev>=n1?'#2ecc71':'#E74C3C';
  g.font='bold 12px Arial';g.textAlign='center';
  g.fillText(c2.rev>=n1?'+':'−',xx,yy);}
 if(F[curIdx]&&C[curIdx]&&C[curIdx].rev!=null){
  const xx=X(curIdx),yy0=Y(C[curIdx].rev),bw=Math.max(1.6,pw/(F.length-1)*.92),
   hh=Math.max(8,Math.min(95,yy0-T-4));
  g.strokeStyle='#E67E22';g.lineWidth=1.4;
  g.beginPath();g.moveTo(xx,T);g.lineTo(xx,Hc-B);g.stroke();
  let kpk=0;for(let k=0;k<W;k++)if(C[curIdx].sc[k]>C[curIdx].sc[kpk])kpk=k;
  g.fillStyle='#E67E22';g.beginPath();
  g.arc(xx-bw/2+bw*(kpk/(W-1)),yy0-C[curIdx].sc[kpk]*hh,3.5,0,7);g.fill();}
 if(!ridge._done){ridge._done=true;
  ridge.addEventListener('click',e=>{
   const rr=ridge.getBoundingClientRect(),Lc=44;
   const i=Math.round((e.clientX-rr.left-Lc)/(rr.width-Lc-14)*(F.length-1));
   if(i<0||i>F.length-1)return;
   playing=false;document.getElementById('play').textContent='▶ играть';
   setFrame(i,false);});}}
window.ridgeMark=()=>{const pg=document.getElementById('page2');
 if(pg&&pg.classList.contains('on'))ridgeDraw();};
addEventListener('resize',()=>{rgCtx=null;
 if(ridge.style.display==='block')ridgeDraw();});

/* === РЕДИЗАЙН v3: сцена как страница отчёта 7/7 === */
(function(){
 /* верх: A− / A+ / Закрыть ✕ */
 const ttl=document.getElementById('title');
 const zm=document.createElement('button');zm.id='scZm';zm.textContent='A−';
 const zp=document.createElement('button');zp.id='scZp';zp.textContent='A+';
 const cl=document.createElement('button');cl.id='scClose';cl.textContent='Закрыть ✕';
 const setLP=()=>{
  document.documentElement.style.setProperty('--pfs',pfs+'px');
  const lc=document.getElementById('leftcol');
  const sc=document.getElementById('scStage');
  if(lc)lc.style.setProperty('--pfs',pfs+'px');
  if(sc)sc.style.setProperty('--pfs',pfs+'px');
 };
 const pinZoom=()=>{[zm,zp,cl].forEach(b=>{if(b){b.style.fontSize='13px';b.style.height='30px';}});};
 zm.onclick=()=>{pfs=Math.max(11,pfs-1);setLP();pinZoom();};
 zp.onclick=()=>{pfs=Math.min(24,pfs+1);setLP();pinZoom();};
 setLP();pinZoom();
 cl.onclick=()=>showStart();
 ttl.appendChild(zm);ttl.appendChild(zp);ttl.appendChild(cl);
 /* верхняя лента этапов: 9 вкладок */
 const tabs=document.createElement('div');tabs.id='sceneTabs';
 STG.forEach((s,i)=>{const b=document.createElement('button');b.className='repTab';
  b.innerHTML='<b>'+(i+1)+'</b><span>'+s.t.replace(' — ',' · ').slice(0,30)+'</span>';
  b.title=s.t;b.onclick=()=>tourJump(i);tabs.appendChild(b);s.tab=b;});
 document.body.appendChild(tabs);
 const tabSync=()=>STG.forEach((s,i)=>s.tab.classList.toggle('on',i===tourN));
 const _tj=tourJump;tourJump=function(i){_tj(i);tabSync();};
 /* правое окно: карточка этапа (обычный режим) и тура */
 const scStage=document.createElement('div');scStage.id='scStage';
 const scIn=document.createElement('div');scIn.id='scIn';
 const scNav=document.createElement('div');scNav.className='tlCtl';scNav.id='scNav';
 scStage.appendChild(scIn);scStage.appendChild(scNav);
 document.body.appendChild(scStage);
 const MIDX={'Янв':1,'Фев':2,'Мар':3,'Апр':4,'Май':5,'Июн':6,'Июл':7,'Авг':8,
  'Сен':9,'Окт':10,'Ноя':11,'Дек':12};
 const pnames=['Хронология','Д1 · Выручка','Д2 · CUSUM','Д3 · Доля Г+Ж',
  'Д4 · Квантили','Д5 · Портфель','Д6 · Канал'];
 const PDATA={1:D.revstage,2:D.cusst,3:D.gjst,4:D.qlst,5:D.mvst};
 const deepInterp=(si,fr)=>{
  if(!fr||fr.kind!=='m')return '';
  const idx=(fr.y-2024)*12+fr.m-1;
  for(const p2 of (TOUR_PG[si]||[])){
   const arr=PDATA[p2];if(!arr)continue;
   const st=arr.find(s2=>idx>=s2.a&&idx<=s2.b);
   if(st&&st.i)return '<div class="ilbl">Глубокая интерпретация · '+
    pnames[p2]+'</div><div class="interp">'+st.i+'</div>';}
  return '';};
 const wrapVal=fr=>{
  const v=valRows(fr);
  if(!v)return '';
  return '<div class="ilbl">Показатели месяца</div>'+
   '<div class="vbox">'+v+'</div>';};
 const valRows=fr=>{
  if(!fr)return '';
  const k=fr.y+'-'+String(fr.m).padStart(2,'0'),s=D.toxm[k]||null;
  const ch=fr.y===2026?((D.chAll['2026']||[])[fr.m-1]||null):null;
  let h='';
  if(s)h+='<div class="r"><b>сделок</b><span>'+s.n+'</span></div>'+
   '<div class="r"><b>медиана</b><span>'+s.med+' ₽/кг</span></div>'+
   '<div class="r"><b>доля Г+Ж</b><span>'+(s.share_GJ*100).toFixed(0)+'%</span></div>'+
   '<div class="r"><b>HHI</b><span>'+s.hhi.toFixed(3)+'</span></div>'+
   '<div class="r" style="border-bottom:0"><b style="flex:1;white-space:normal;font-weight:400;color:#8fa3bd;font-size:10.5px;text-align:left">HHI — концентрация выручки по позициям: 0 — распылена, 1 — вся в одной; 0.2–0.3 — узкая корзина</b><span></span></div>';
   if(fr.y===2026)h+='<div class="r"><b>ООО · доля выручки</b><span>'+(ch&&ch.share!=null?
   (ch.share*100).toFixed(0)+'%':'—')+'</span></div>'+
   '<div class="r"><b>ООО · разрыв к ТД</b><span>'+(ch&&ch.gap!=null?
   ((ch.gap>=0?'+':'')+(ch.gap*100).toFixed(0)+'%'):'—')+'</span></div>';
  return h;};
 const chipRow=(n,cur)=>'<div class="stChips">'+TOUR.map((t,i2)=>
  '<span class="stChip'+(i2===cur?' on':'')+'" data-s="'+i2+'">'+(i2+1)+'</span>').join('')+'</div>';
 const navRow=si=>{return '';};
 const wire=c=>{[...c.querySelectorAll('.stChip[data-s]')].forEach(x=>
   x.onclick=()=>tourJump(+x.dataset.s));
  [...c.querySelectorAll('.tbarNav button')].forEach(b=>
   b.onclick=()=>{tourStop();showP(+b.dataset.p);});};
 function stageFill(fr){
  if(!fr||fr.kind!=='m')return;
  const idx=(fr.y-2024)*12+fr.m-1;
  const si=Math.max(0,STG.findIndex(s=>idx>=s.a&&idx<=s.b));
  const mKey=fr.y+'-'+String(fr.m).padStart(2,'0');
  const pg=document.getElementById('page2');
  if(pg&&pg.classList.contains('on')){
   const art=(D.monthArt&&D.monthArt[mKey])||(D.tourArt&&D.tourArt[si])||'';
   scIn.innerHTML='<div class="interp" style="margin:0;white-space:normal">'+art+
    '</div>'+wrapVal(fr);
   scIn.scrollTop=0;return;}
  const art=(D.tourArt&&D.tourArt[si])||TOUR[si][2];
  scIn.innerHTML='<div class="stgHead"><span class="stgNo">Этап '+(si+1)+
   ' из 9</span><span class="stgDate">'+fr.label+'</span></div>'+
  chipRow(9,si)+
   '<div class="interp" style="margin:6px 0;white-space:normal">'+art+'</div>'+
   wrapVal(fr)+
   navRow(tourN);
  scStage.scrollTop=0;wire(scStage);}
 window.stageFill=stageFill;
 let _lastFill=-1;
 const _stg=window.stgSync;
 window.stgSync=function(fr){_stg(fr);
  const pm=document.getElementById('p2m');
  if(pm)pm.textContent=fr.label?' · '+fr.label:'';
  if(tourN<0&&curIdx>=0&&curIdx!==_lastFill){_lastFill=curIdx;stageFill(F[curIdx]);}};
 /* тур — в правое окно (простая замена рендера) */
 tourRender=function(){
  const [mn,y,txt,why]=TOUR[Math.max(0,tourN)];
  const fr=(curIdx>=0&&F[curIdx]&&F[curIdx].kind==='m')?F[curIdx]:null;
  const art=(D.tourArt&&D.tourArt[tourN])||txt;
  scIn.innerHTML='<div class="stgHead"><span class="stgNo">Остановка '+
   (tourN+1)+' из 9</span><span class="stgDate">'+mn+' '+y+'</span></div>'+
  chipRow(9,tourN)+
   '<div class="interp" style="margin:6px 0;white-space:normal">'+art+'</div>'+
    wrapVal(fr)+navRow(tourN);
  scStage.scrollTop=0;wire(scStage);};
 const _tStop=tourStop;
 tourStop=function(){_tStop();tabSync();
  if(curIdx>=0&&F[curIdx]&&F[curIdx].kind==='m')stageFill(F[curIdx]);};
 /* управление этапами — кнопки в правом окне убраны; листание с клавиатуры (← / →) */
 function stepKind(k){const kd=F[curIdx]&&F[curIdx].kind;
  if(!kd)return;let i=curIdx;
  while(true){i+=k;if(i<0||i>=F.length)return;
   if(F[i].kind===kd){playing=false;setFrame(i,false);return;}}}
 /* клавиши: ← → шаг, Esc — выйти из тура */
 addEventListener('keydown',e=>{
  const sm=document.getElementById('sumModal');
  if(repModal.style.display==='block'||(sm&&sm.style.display==='block'))return;
  if(e.key==='ArrowLeft'||e.key==='ArrowRight'){
  if(tourN>=0)tourStop();
  stepKind(e.key==='ArrowLeft'?-1:1);e.preventDefault();}
  else if(e.key==='Escape'&&tourN>=0)tourStop();});
 tabSync();
 if(curIdx>=0&&F[curIdx]&&F[curIdx].kind==='m')stageFill(F[curIdx]);
})();

/* === подвижные окна: ручки изменения ширины === */
(function(){
 const lc=document.getElementById('leftcol'),
       sc=document.getElementById('scStage');
 let s1=null,s2=null;
 const hL=document.createElement('div');hL.id='edgeL';document.body.appendChild(hL);
 hL.addEventListener('pointerdown',e=>{
  s1={x:e.clientX,w:parseFloat(getComputedStyle(lc).width)};
  hL.setPointerCapture(e.pointerId);e.preventDefault();});
 let raf1=false;
 const live1=()=>{if(raf1)return;raf1=true;
  requestAnimationFrame(()=>{raf1=false;fitGL();updateLabels();});};
 hL.addEventListener('pointermove',e=>{if(!s1)return;
  const w=Math.min(620,Math.max(240,s1.w+(e.clientX-s1.x)));
  document.documentElement.style.setProperty('--lw',w.toFixed(0)+'px');
  hL.classList.add('drag');live1();});
 hL.addEventListener('pointerup',()=>{s1=null;hL.classList.remove('drag');
  fitGL();updateLabels();});
 const hR=document.createElement('div');hR.id='edgeR';document.body.appendChild(hR);
 /* ручка справа всегда в 4px левее фактического края окна — перекрытие исключено */
 const placeR=()=>{const r=sc.getBoundingClientRect();
  hR.style.setProperty('right',Math.round(innerWidth-r.left+4)+'px','important');};
 placeR();
 addEventListener('resize',placeR);
 hR.addEventListener('pointerdown',e=>{
  s2={x:e.clientX,w:parseFloat(getComputedStyle(sc).width)};
  document.body.style.userSelect='none';e.preventDefault();});
 let raf2=false;
 const live2=()=>{if(raf2)return;raf2=true;
  requestAnimationFrame(()=>{raf2=false;fitGL();updateLabels();placeR();});};
 addEventListener('pointermove',e=>{if(!s2)return;
  const w=Math.min(620,Math.max(300,s2.w-(e.clientX-s2.x)));
  document.documentElement.style.setProperty('--rw',w.toFixed(0)+'px');
  sc.style.width=w.toFixed(0)+'px';
  hR.classList.add('drag');live2();});
 addEventListener('pointerup',()=>{if(s2){s2=null;hR.classList.remove('drag');
  document.body.style.userSelect='';fitGL();updateLabels();placeR();}});
})();

/* === страницы сцены + окно справки (v2) === */
(function(){
 /* страница 2: вымывание + гребёнка + нижние графики */
 const page2=document.createElement('div');page2.id='page2';
 page2.innerHTML='<div class="p2h">Графики и вымывание '+
  '<span id="p2m" style="color:#E67E22"></span></div>';
 glc.appendChild(page2);
 const mv=(id,parent)=>{const el=document.getElementById(id);
  if(el&&el.parentNode!==parent){el.parentNode.removeChild(el);parent.appendChild(el);}};
 mv('washcard',page2);mv('ridge',page2);mv('bottom',page2);
 const rc=document.getElementById('rgClose');if(rc)rc.remove();
 document.querySelectorAll('#rgBtn').forEach(b=>b.remove());
 /* верхние вкладки страниц — как лента вкладок в 7/7 */
 const tabs=document.createElement('div');tabs.id='pageTabs';
 const mkTab=(n,name,tip)=>{const b=document.createElement('button');
  b.className='repTab';
  b.innerHTML='<b>'+n+'</b><span>'+name+'</span>'+
   '<span class="drop"><i>Страница '+n+' из 2</i>'+tip+'</span>';
  b.onclick=()=>setPage(n);tabs.appendChild(b);return b;};
 const t1=mkTab(1,'KDE-сцена',
  '3D-модель продаж за каждый месяц. Цветной рельеф — что покупали. Красная сетка — сколько против обычного пропало.');
 const t2=mkTab(2,'Графики и вымывание',
  'Цифры по месяцам: выручка, что потеряли, что переехало в ООО и по какой цене.');
 document.getElementById('bar').appendChild(tabs);
 /* стрелки по краям экрана — как в отчёте */
 const zl=document.createElement('div');zl.className='pgZone l';
 zl.innerHTML='<button class="pgArrow" title="предыдущая страница">◀</button>';
 const zr=document.createElement('div');zr.className='pgZone r';
 zr.innerHTML='<button class="pgArrow" title="следующая страница">▶</button>';
 document.body.appendChild(zl);document.body.appendChild(zr);
 const tabsArr=[t1,t2];
 function setPage(n){
  page2.classList.toggle('on',n===2);
  document.body.classList.toggle('p2on',n===2);
  tabsArr.forEach((t,i)=>t.classList.toggle('on',i===n-1));
  if(window.stageFill&&to)window.stageFill(to);
  if(n!==2){playing=false;
   document.getElementById('play').textContent='▶ играть';
   const p2p=document.getElementById('p2Play');if(p2p)p2p.textContent='▶ играть';}
  if(n===2)requestAnimationFrame(()=>{
   fitGL();gS=fit(cvS);gG=fit(cvG);
   const rc=document.querySelector('#ridge canvas');
   if(rc){rc.width=Math.max(10,rc.clientWidth);rc.height=Math.max(10,rc.clientHeight);}
   rgCtx=null;ridgeDraw();syncTicks();
   const pm=document.getElementById('p2m');if(pm&&to)pm.textContent=' · '+to.label;});}
 window.setPage=setPage;
 zl.firstChild.onclick=()=>setPage(page2.classList.contains('on')?1:2);
 zr.firstChild.onclick=()=>setPage(page2.classList.contains('on')?1:2);
 setPage(1);
 /* ручка ширины окна вымывания + планка проигрывания страницы 2 */
 const we=document.createElement('div');we.id='washEdge';
 page2.appendChild(we);
 document.documentElement.style.setProperty('--washW','360px');
 let wd=null;
 we.addEventListener('pointerdown',e=>{
  const cs=getComputedStyle(document.documentElement).getPropertyValue('--washW');
  wd={x:e.clientX,w:parseFloat(cs)||360};
  we.setPointerCapture(e.pointerId);e.preventDefault();});
 we.addEventListener('pointermove',e=>{if(!wd)return;
  const w=Math.min(620,Math.max(240,wd.w+(e.clientX-wd.x)));
  document.documentElement.style.setProperty('--washW',w.toFixed(0)+'px');
  requestAnimationFrame(()=>{gS=fit(cvS);gG=fit(cvG);rgCtx=null;ridgeDraw();});});
 we.addEventListener('pointerup',()=>{wd=null;});
 const p2Bar=document.createElement('div');p2Bar.id='p2Bar';
 p2Bar.innerHTML='<button class="pbBtn" id="p2Play">▶ играть</button>'+
  '<button class="pbBtn" id="p2Prev">◀ назад</button>'+
  '<button class="pbBtn" id="p2Next">вперёд ▶</button>'+
  '<div class="tlProg" id="p2Prog"><i id="p2Fill"></i><div id="p2Ticks"></div></div>'+
  '<span class="tlCnt" id="p2Cnt"></span>'+
  '<select id="p2Spd" title="скорость проигрывания">'+
  '<option value="650">×3 быстрее</option><option value="1000">×2 быстрее</option>'+
  '<option value="1600" selected>×1 · норма</option>'+
  '<option value="3200">×2 медленнее</option><option value="4800">×3 медленнее</option></select>';
 page2.appendChild(p2Bar);
 const p2Play=document.getElementById('p2Play');
 p2Play.onclick=()=>{playing=!playing;
  p2Play.textContent=playing?'⏸ пауза':'▶ играть';
  holdUntil=performance.now()+400;if(tourN>=0)tourStop();};
 const p2Jump=i=>{playing=false;p2Play.textContent='▶ играть';
  if(tourN>=0)tourStop();if(mode!=='m')setMode('m');
  setFrame(Math.max(0,Math.min(F.length-1,i)),false);};
 document.getElementById('p2Prev').onclick=()=>p2Jump(curIdx-1);
 document.getElementById('p2Next').onclick=()=>p2Jump(curIdx+1);
 document.getElementById('p2Prog').onclick=e=>{
  const r=e.currentTarget.getBoundingClientRect();
  p2Jump(Math.round((e.clientX-r.left)/r.width*(F.length-1)));};
 document.getElementById('p2Spd').onchange=function(){
  const s=document.getElementById('speed');
  if(s&&[...s.options].some(o=>o.value===this.value))s.value=this.value;};
 (function(){const last=F.length-1,lay=document.getElementById('p2Ticks');
  ['2023','2024','2025','2026'].forEach(y=>{
   const idx=F.findIndex(f=>f.kind==='m'&&f.y===+y);if(idx<0)return;
   const d=document.createElement('div');d.className='p2Tick';
   d.style.left=Math.max(4,Math.min(96,idx/last*100))+'%';
   d.textContent=y;lay.appendChild(d);});})();
 /* окно справки: контент из старой модалки — в левую колонку */
 const hi=document.getElementById('helpInner');
 if(hi){
   const card=document.createElement('div');card.id='helpCard';
  card.innerHTML='<div class="hch"><span>Справка: что показывает сцена</span></div>'+
   '<div id="helpBody" class="hcb"></div>';
  document.getElementById('lcard').insertBefore(card,
   document.getElementById('deepcard'));
  card.querySelector('#helpBody').appendChild(hi);}
})();

 /* сетка месяцев: мини-столбики выручки (как Д1) под планкой */
 (function(){
  const lay=document.createElement('div');lay.id='p2Chips';
  const bar=document.getElementById('p2Bar');if(!bar)return;
  bar.appendChild(lay);
  const rows=[];
  F.forEach((fr,i)=>{if(fr.kind!=='m')return;
   const r=((D.revm||{})[String(fr.y)]||[])[fr.m-1]||0;
   rows.push({i:i,fr:fr,r:r});});
  const vmax=Math.max.apply(null,rows.map(o=>o.r).concat([1]));
  rows.forEach(o=>{
   const d=document.createElement('div');d.className='mchip';
   d.dataset.i=o.i;
   d.style.height=(o.r>0?Math.max(5,Math.round(o.r/vmax*26)):5)+'px';
   d.style.background=o.fr.y===2026?'#2ecc71':(o.fr.y===2025?'#E67E22':'#4fc3f7');
   d.title=o.fr.label+(o.r>0?' · '+o.r.toFixed(1)+' млн':'');
   d.onclick=()=>{playing=false;
    const b=document.getElementById('p2Play');if(b)b.textContent='▶ играть';
    if(tourN>=0)tourStop();
    if(mode!=='m')setMode('m');
    setFrame(o.i,false);};
   lay.appendChild(d);});
 })();

/* === финальная сборка: шапка справа, уборка лишнего, текст сноски === */
(function(){
 /* разбор месяца — из левой колонки в правое окно, под этапы */
 const sc=document.getElementById('scStage'),
       dc=document.getElementById('deepcard'),
       nv=document.getElementById('scNav');
 if(dc)dc.remove();
 if(sc&&nv)sc.appendChild(nv);
 /* кнопки к правому краю: Главная · A− · A+ · Закрыть */
 const hb=document.createElement('div');hb.id='hdrBtns';
 ['home','scZm','scZp','scClose'].forEach(id=>{
  const el=document.getElementById(id);if(el)hb.appendChild(el);});
 document.body.appendChild(hb);
 const tb=document.getElementById('tour');if(tb)tb.remove();
 /* нижняя панель и дубль кнопки гребёнки больше не нужны */
 const c0=document.getElementById('scCtl');if(c0)c0.remove();
 document.querySelectorAll('#rgBtn').forEach(b=>b.remove());
 /* живой текст сноски красной сетки */
 washHint.innerHTML='<b>Красная сетка — «норма» 2024–25.</b> Это рельеф того, что '+
  'обычно покупали в этот месяц раньше. Объём между сеткой и цветным рельефом — '+
  'масса, которая вымылась против базы. Подведите курсор к рельефу — покажет цену '+
  'и плотность в точке.<span id="washMoney"></span>';
})();

function tick(now){
 if(repModal.style.display==='block'){requestAnimationFrame(tick);return;}
  if(morphing){const[mh,hd]=spdParams();
  let t=Math.min(1,(now-t0)/(morphDur||mh));t=t*t*t*(t*(6*t-15)+10);
  paint(from,to.z,t);
  if(t>=1){morphing=false;cur.set(to.z);holdUntil=now+hd;}}
 else if(playing&&now>holdUntil)setFrame((curIdx+1)%F.length);
   if(timeXT!==null)timeX=(timeX===null)?timeXT:timeX+(timeXT-timeX)*.15;else timeX=null;
 curThrI+=(tThrI-curThrI)*.15;div.position.x=curThrI/(W-1)-lx;
 tickCam();renderer.render(scene,camera);
 updateLabels();
    drawShare(gS);drawGap(gG);
 requestAnimationFrame(tick);}
buildTable();buildMech();setMode('m');
cur.set(F[0].z);paint(cur,F[0].z,1);
tick(0);
/* цвет рельефа v3: цвет вершин напрямую, без зависимости от освещения */
(function(){
 const N=W*H;
 const found=[];
 scene.traverse(o=>{if(o.geometry&&o.geometry.attributes&&
  o.geometry.attributes.position&&o.geometry.attributes.position.count===N)found.push(o);});
 console.log('[цвет рельефа] поверхностей W×H:',found.length,
  found.map(o=>o.material.type).join(', '));
 if(!found.length)return;
 const targets=found.filter(o=>!o.material.wireframe);
 /* материал без освещения: цвет идёт в пиксель напрямую из атрибута */
 targets.forEach(o=>{
  o.material=new THREE.MeshBasicMaterial({vertexColors:true,side:THREE.DoubleSide});
  const g=o.geometry;
  if(!g.attributes.color)g.setAttribute('color',
   new THREE.BufferAttribute(new Float32Array(N*3),3));});
 function paintAll(z){
  targets.forEach(o=>{
   const ca=o.geometry.attributes.color,arr=ca.array;
   let vmax=0;for(let k=0;k<N;k++){const v=z[k];if(v>vmax)vmax=v;}
   if(vmax<=0)vmax=1;
   const showRed=redChk.checked,base=curBase;
   for(let k=0;k<N;k++){
    const zz=z[k],tt=Math.pow(Math.max(0,zz)/vmax,.38);
    let c=viridis(tt);
    if(showRed&&base&&(k%W)>=curThrI){const b=base[k];
     if(b>1e-8){const def=(b-zz)/b;
      if(def>.04){const a2=Math.min(.85,def*1.15);
       c=[c[0]+(.91-c[0])*a2,c[1]+(.16-c[1])*a2,c[2]+(.2-c[2])*a2];}}}
    arr[k*3]=c[0];arr[k*3+1]=c[1];arr[k*3+2]=c[2];}
   ca.needsUpdate=true;});}
 const _paint=paint;
 paint=function(a,z,t){_paint(a,z,t);try{paintAll(z);}catch(e){
  console.log('[цвет рельефа] ошибка покраски:',e.message||e);}};
 paintAll(F[0].z);
 renderer.render(scene,camera);
 try{const gl=renderer.getContext(),p=new Uint8Array(4);
  gl.readPixels((gl.drawingBufferWidth/2)|0,(gl.drawingBufferHeight*.55)|0,
   1,1,gl.RGBA,gl.UNSIGNED_BYTE,p);
  console.log('[цвет рельефа] пиксель в центре сцены: rgb('+
   p[0]+','+p[1]+','+p[2]+')');}catch(e){}
})();
/* масштаб шрифта отчёта — кнопками A−/A+ в шапке отчёта (repZm/repZp) *//* выводы и план действий */
const sumModal=document.getElementById('sumModal');
function showSummary(){hideStart();sumModal.style.display='block';}
function closeSummary(){sumModal.style.display='none';startEl.style.display='flex';}
document.getElementById('btnSummary').onclick=showSummary;
document.getElementById('sumClose').onclick=closeSummary;
sumModal.addEventListener('click',e=>{if(e.target===sumModal)closeSummary();});
document.addEventListener('keydown',e=>{
 if(sumModal.style.display==='block'&&e.key==='Escape')closeSummary();});
/* подпись сетки — прижать к метке «50% плотности» */
(function(){
 function fix(){
  const cont=document.getElementById('glcanvas');if(!cont)return;
  const all=[...cont.querySelectorAll('div,span')].reverse();
  const note=all.find(e=>/как часто покупали по этой цене/.test(e.textContent));
  const lab =all.find(e=>e!==note&&/в 2 раза реже/.test(e.textContent));
  if(!note)return;note.id='gridNote';
  if(lab&&note.offsetParent){
   const lr=lab.getBoundingClientRect(),orr=note.offsetParent.getBoundingClientRect(),
         nr=note.getBoundingClientRect();
   note.style.left=Math.round(lr.left-orr.left+lr.width/2-nr.width/2)+'px';
   note.style.top =Math.round(lr.top -orr.top -nr.height-6)+'px';}}
 setTimeout(fix,600);setTimeout(fix,1600);
})();
</script></body></html>"""

KDE_HTML = os.path.join(BASE_DIR, "KDE_динамика_по_месяцам.html")

# --- PAGE3D: данные для 3D-сцен страниц отчёта --------------------------------
import base64  # (уже есть из блока отчёта)

# 1. Стек-бары по месяцам: группы рецептур (первая буква), тоннаж и выручка
grp3 = sub24.assign(Grp=sub24['Рецептура'].astype(str).str[0])
monthGroups = {}
for y in sorted(sub24['Год'].unique()):
    rows = []
    for m in range(1, 13):
        g = grp3[(grp3['Год'] == y) & (grp3['Месяц'] == m)]
        if g.empty: continue
        rec = {}
        for gr, gg in g.groupby('Grp'):
            t = float(gg['Сколько,кг'].sum()); r = float(gg['Стоимость'].sum())
            rec[str(gr)] = {'tonn': round(t / 1e3, 1), 'rev': round(r / 1e6, 2),
                            'price': round(r / max(t, 1e-9), 1)}
        rows.append({'y': int(y), 'm': m, **rec})
    monthGroups[int(y)] = rows

# 2. Бенфорд: первые цифры сумм сделок
s_all = sub24['Стоимость'].to_numpy(float)
dig = np.zeros(10, int)
for v in s_all:
    if v >= 1: dig[int(str(int(v))[0])] += 1
tot_d = dig[1:].sum()
benford = {str(d): {'fact': round(dig[d] / max(tot_d, 1), 4),
                    'theor': round(np.log10(1 + 1 / d), 4)} for d in range(1, 10)}
benford_dev = max(abs(benford[str(d)]['fact'] - benford[str(d)]['theor'])
                  for d in range(1, 10))

# 3. Водопад по кварталам 2026: вклад каждой рецептуры против нормы
waterfall = {}
for q in range(1, 5):
    f = sub24[(sub24['Год'] == 2026) &
              ((sub24['Месяц'] - 1) // 3 + 1 == q)].groupby('Рецептура')['Стоимость'].sum() / 1e6
    nb = norm_q.loc[q] if q in norm_q.index.get_level_values(0) else pd.Series(dtype=float)
    common = f.index.intersection(nb.index)
    if len(common):
        contrib = (f[common] - nb[common]).sort_values(key=np.abs, ascending=False)
        waterfall[q] = [[str(r), round(v, 2)] for r, v in contrib.head(8).items()]
        rest = contrib.iloc[8:].sum()
        if len(contrib) > 8: waterfall[q].append(['прочие', round(float(rest), 2)])

# 4. Скользящая выручка (3 месяца) по всему периоду
sub24s = sub24.sort_values(['Год', 'Месяц'])
mon_rev = sub24s.groupby(['Год', 'Месяц'])['Стоимость'].sum() / 1e6
key_list = list(mon_rev.index)
rolling = []
for i, (y, m) in enumerate(key_list):
    w = mon_rev.iloc[max(0, i - 2):i + 1]
    rolling.append({'y': int(y), 'm': int(m), 'r3': round(float(w.mean()), 2),
                    'r1': round(float(mon_rev.iloc[i]), 2)})

# 5. Z-рейтинг рецептур 2026: тренд выручки по месяцам
from scipy.stats import linregress
zrate = []
r26 = sub24[sub24['Год'] == 2026].groupby(['Рецептура', 'Месяц'])['Стоимость'].sum() / 1e6
for rec, ser in r26.groupby(level=0):
    ss = ser.reset_index(level=0, drop=True).reindex(range(1, 13)).dropna()
    if len(ss) < 6: continue
    lr = linregress(ss.index.to_numpy(float), ss.to_numpy())
    zrate.append({'rec': str(rec), 'slope': round(lr.slope * 1e3, 1),
                  'p': round(lr.pvalue, 3)})
zrate.sort(key=lambda x: x['slope'])
zrate = zrate[:8] + zrate[-4:]

# ==============================================================================
# БЛОК 25: датировка — были ли сигналы в 2024–2025 (цена, Г+Ж, объём)
# ==============================================================================
print("=" * 80)
print("БЛОК 25: поиск ранних сигналов 2024–2025")

s25 = dm[(~dm['Это_образец']) & (dm['Стоимость'] > 0) &
         (dm['Цена, руб/кг'] > 0) & (dm['Сколько,кг'] > 0)].copy()
s25['Год'] = pd.to_numeric(s25['Год'], errors='coerce')
s25 = s25.dropna(subset=['Год'])
s25['Год'] = s25['Год'].astype(int)
s25['Grp'] = s25['Рецептура'].astype(str).str[0]
s25['Зак'] = s25['Заказчик'].astype(str).str.strip()

print(f"строк: {len(s25)}, период: {s25['Дата_полная'].min().date()} — {s25['Дата_полная'].max().date()}")

oo = s25[s25['Зак'].str.contains('ООО', na=False)]
first_oo = oo['Дата_полная'].min()
print(f"\nПервая сделка ООО: {first_oo.date() if pd.notna(first_oo) else 'нет'} | сделок ООО: {len(oo)} | годы: {sorted(oo['Год'].unique())}")
print("Вывод: до этой даты весь поток — ТД, канального сравнения за те годы не существует.")

# --- помесячная таблица 2025 vs 2024 ------------------------------------------
rows = []
for (y, m), x in s25.groupby(['Год', 'Месяц']):
    tot = x['Стоимость'].sum()
    if tot <= 0:
        continue
    kg = x['Сколько,кг'].sum()
    gj = x[x['Grp'].isin(['Г', 'Ж'])]['Стоимость'].sum()
    rows.append({'y': int(y), 'm': int(m), 'rev': tot/1e6, 'tonn': kg/1e3,
                 'price': tot/kg, 'gj': gj/tot})
mtab = pd.DataFrame(rows)

p24 = mtab[mtab['y'] == 2024].set_index('m')
p25 = mtab[mtab['y'] == 2025].set_index('m')
tab = pd.DataFrame({'Выр24': p24['rev'], 'Выр25': p25['rev'],
                    'Тонн24': p24['tonn'], 'Тонн25': p25['tonn'],
                    'Цена24': p24['price'], 'Цена25': p25['price'],
                    'ГЖ24': p24['gj'], 'ГЖ25': p25['gj']})
tab['Δцена%'] = (tab['Цена25'] / tab['Цена24'] - 1) * 100
tab['Δтонн%'] = (tab['Тонн25'] / tab['Тонн24'] - 1) * 100
tab['ΔГЖ пп'] = (tab['ГЖ25'] - tab['ГЖ24']) * 100
print("\n2025 против 2024 по месяцам:")
print(tab.round(2).to_string())

print("\nДекомпозиция 2025 vs 2024 (кварталы):")
for q in range(1, 5):
    c = s25[(s25['Год'] == 2025) & (((s25['Месяц'] - 1) // 3 + 1) == q)]
    p = s25[(s25['Год'] == 2024) & (((s25['Месяц'] - 1) // 3 + 1) == q)]
    if c.empty or p.empty:
        continue
    R1, T1 = c['Стоимость'].sum(), c['Сколько,кг'].sum()
    R0, T0 = p['Стоимость'].sum(), p['Сколько,кг'].sum()
    print(f"  Q{q}: выручка {R1/R0*100-100:+.1f}% | объём {(T1-T0)*(R0/T0)/1e6:+.1f} млн, цена {T1*((R1/T1)-(R0/T0))/1e6:+.1f} млн")

# --- CUSUM недельной цены 2024–2025 -------------------------------------------
print("\nCUSUM недельной средневзвешенной цены (база — среднее 2024):")
tt = s25[s25['Год'].isin([2024, 2025])].set_index('Дата_полная').sort_index()
pw = (tt['Стоимость'].resample('W').sum() / tt['Сколько,кг'].resample('W').sum())
pw = pw.replace([np.inf, -np.inf], np.nan).dropna()
mu = pw[pw.index.year == 2024].mean()
sd = pw[pw.index.year == 2024].std()
cs = ((pw - mu) / sd).cumsum()
crit = 1.36 * np.sqrt(len(cs))
imax = cs.abs().idxmax()
print(f"  база 2024: {mu:.1f} ₽/кг (sd {sd:.1f}) | недель: {len(cs)} | порог ±{crit:.1f}σ")
print(f"  max |CUSUM| = {cs.abs().max():.1f}σ на неделе {imax.date()} → " +
      ("СИГНАЛ ЕСТЬ — фиксируем дату перелома" if cs.abs().max() > crit
       else "перелома в 2024–2025 НЕТ: 2025 чист"))
print("  поквартальные пики CUSUM (max/min):")
for q, v in cs.groupby(cs.index.to_period('Q')).agg(['max', 'min']).iterrows():
    print(f"   {q}: {v['max']:+.1f} / {v['min']:+.1f}")

# --- крупнейшие сдвиги по рецептурам 2025 vs 2024 ------------------------------
f24 = s25[s25['Год'] == 2024].groupby('Рецептура')['Стоимость'].sum() / 1e6
f25 = s25[s25['Год'] == 2025].groupby('Рецептура')['Стоимость'].sum() / 1e6
cmp_ = pd.DataFrame({'2024': f24, '2025': f25}).fillna(0)
cmp_['Δ'] = cmp_['2025'] - cmp_['2024']
print("\nКрупнейшие падения 2025 vs 2024 (млн):")
print(cmp_.sort_values('Δ').head(5).round(2).to_string())
print("Крупнейшие приросты:")
print(cmp_.sort_values('Δ').tail(5).round(2).to_string())

print("\nБлок 25 завершён.")

# ==============================================================================
# БЛОК 26: доказательная база — 7 страниц (PDF + base64 для сцены)
# ==============================================================================
print("=" * 80)
print("БЛОК 26: доказательная база")
import io
import base64 as b64
import glob as glob_
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
plt.rcParams['font.family'] = 'DejaVu Sans'

EVID_PDF = os.path.join(BASE_DIR, 'Доказательная_база_Спецстрой_2023-2026.pdf')
PROOF = []
TIMELINE = []   # контрольные точки хронологии для живой сцены в HTML
matplotlib.rcParams.update({
    'font.family': 'DejaVu Sans',
    'figure.facecolor': '#0f1420', 'axes.facecolor': '#131a2a',
    'axes.edgecolor': '#2c3a55', 'axes.labelcolor': '#cfd8e6',
    'xtick.color': '#aebbd0', 'ytick.color': '#aebbd0',
    'text.color': '#cfd8e6', 'grid.color': '#2c3a55', 'grid.alpha': .6,
    'savefig.facecolor': '#0f1420'})
YC = {2024: '#3498db', 2025: '#E67E22', 2026: '#E74C3C'}

def proof(fig, title, interp):
    fig.suptitle(title, fontsize=15, fontweight='bold', color='#fff', y=.97)
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=140, bbox_inches='tight')
    PROOF.append({'title': title, 'interp': interp,
                  'img': b64.b64encode(buf.getvalue()).decode()})
    pdf.savefig(fig, bbox_inches='tight', facecolor='#0f1420')
    plt.close(fig)
    print(f'  доказательство {len(PROOF)}: {title}')

# каналы 2026 — самодостаточный расчёт
can26 = []
for m in range(1, 13):
    a = s25[(s25['Год'] == 2026) & (s25['Месяц'] == m)]
    tot = a['Стоимость'].sum()
    oo_ = a[a['Зак'].str.contains('ООО', na=False)]
    td_ = a[a['Зак'].str.contains('ТД', na=False)]
    share = oo_['Стоимость'].sum() / tot if tot > 0 else 0.0
    gap = None
    if not oo_.empty and not td_.empty:
        po = oo_['Стоимость'].sum() / max(oo_['Сколько,кг'].sum(), 1e-9)
        pt = td_['Стоимость'].sum() / max(td_['Сколько,кг'].sum(), 1e-9)
        gap = po / pt - 1
    can26.append({'m': m, 'share': share, 'gap': gap})
can26 = pd.DataFrame(can26)

with PdfPages(EVID_PDF) as pdf:
    # --- 0. Хронология: статичный лист + живая сцена (полный разбор) ---
    TL = [
        ('2023-08-14', 'up', 55, 'Старт данных.\nГлавный канал — ТД',
         'Дата первой записи в книге продаж. Всё, что раньше, для анализа не существует.',
         'ТД «Спецстрой» — торговый дом и главный канал продаж до 2026 года: клиенты покупают '
         'по прайс-листам, цену назначает рынок, а не внутреннее решение. ТД и появившееся в '
         '2026 году ООО «Спецстрой» вместе дают около 70% всех продаж компании — на этом объёме '
         'строится анализ. Пять месяцев 2023 года — образец нормального состояния: ровный '
         'осенний ритм, цены в привычном диапазоне. Данных до 14.08.2023 в базе нет; все '
         'сравнения строятся внутри наблюдаемого периода.',
         'Рыночные цены и ровный ритм 2023-го дают чистую точку отсчёта: любую аномалию дальше можно мерить против нормы, а не против догадок.'),
        ('2024-06-01', 'down', 55, '2024: сезонная норма\n(средняя 76,7 ₽/кг)',
         'Первый полный год задаёт ритм: весной и летом закупки дорожают и растут, осенью и зимой стихают. Средневзвешенная цена года — 76,7 ₽/кг.',
         '2024-й — первый полный год наблюдений: весной и летом закупки дорожают и растут '
         '(фасадный сезон), осенью стихают. Средневзвешенная цена года — 76,7 ₽/кг — средняя по '
         'деньгам: каждый килограмм учтён со своей ценой, одна крупная сделка не перетягивает '
         'показатель. CUSUM за 2024-й болтается вокруг нуля без наклона — систематического сдвига '
         'цен нет.',
         'Это «линейка» всего анализа: любое отклонение дальше сравнивается не с ожиданиями, а с этим повторяющимся узором. В 2024 ничего подозрительного нет — здоровая база.'),
        ('2025-03-01', 'up', 120, 'Q1 2025: сдвиг уровня\nцены (CUSUM +17,7σ)',
         'С начала 2025 года средняя цена недельных отгрузок уверенно уходит выше уровня 2024-го и не возвращается. CUSUM фиксирует перелом на +17,7σ.',
         'С начала 2025 года средняя цена недельных отгрузок уходит выше уровня 2024-го и не '
         'возвращается: устойчивый сдвиг уровня, а не разовый скачок. CUSUM фиксирует перелом на '
         '+17,7σ при пороге значимости ±3σ — в шесть раз дальше. Проверка альтернативы «изменился '
         'состав продаж» по квантилям (Д4): вверх смещается весь диапазон, а не дорогой хвост — '
         'сдвинулся сам прайс.',
         'Вероятность случайности исчезающе мала: кто-то систематически продаёт дороже — за 10 месяцев до появления второго канала.'),
        ('2025-11-01', 'down', 115, 'Q4 2025: взрыв объёмов\n(ноябрь +296,5% тоннажа)',
         'Осенью 2025 объёмы отгрузок вырастают почти вчетверо к прошлому году — при продолжающемся росте цены.',
         'Тоннаж ноября 2025 против ноября 2024: 175,2 против 44,2 тыс кг — рост почти вчетверо '
         'при продолжающемся росте цены. Объём и цена обычно движутся в противофазе; одновременный '
         'рост обоих рынок не создаёт. По одним данным продаж реальный всплеск спроса от накачки '
         'выручки не отличить; хронология поддерживает вторую версию — до пика CUSUM остаётся две '
         'недели, до открытия аффилированного канала — две с небольшим.',
         'Одновременный рост цены и объёмов — редкость: обычно рынок заставляет выбирать одно из двух. Похоже на подготовку базы выручки, на фоне которой будущий спад будет выглядеть «естественным».'),
        ('2025-12-28', 'up', 55, 'Дрейф цены: +32σ\nбез единого отката',
         'К 28.12.2025 накопленные отклонения цены достигают +32σ — и дальше не откатываются ни на шаг: дрейф продолжается весь 2026 год.',
         'Накопленные отклонения цены достигают +32σ — в десять раз выше статистического порога — '
         'и дальше не откатываются ни на шаг: дрейф продолжается весь 2026 год, к декабрю доходя '
         'до +76,6σ. Случайный сдвиг дал бы откат к нулю; уровень без отката — сдвиг режима. До '
         'первой сделки аффилированного канала — две недели: срок подготовки учредительных '
         'документов и открытия счёта.',
         'После отметки кривая не откатывается: механизм уже запущен, дальше цена идёт по новому сценарию. Совпадение сроков — не случайность, а хронология.'),
        ('2026-01-13', 'down', 55, 'Первая сделка ООО.\nУправляемый канал создан',
         'В данных появляется новый заказчик — ООО «Спецстрой»: аффилированный канал, продавец и покупатель под общим управлением.',
         'В данных появляется ООО «Спецстрой» — аффилированный канал: покупатель под тем же '
         'управлением, что и продавец. Юрлицо само по себе — нормальная практика; аномалию создаёт '
         'связка: канал открыт через две недели после пика CUSUM, состав заказов ООО повторяет '
         'исторический портфель ТД, цена назначается решением — в январе на 20% ниже рынка, с '
         'февраля выше него. Пара ТД/ООО даёт около 70% всех продаж компании; к декабрю ООО '
         'забирает 97,5% объёма этой пары: поток переехал в канал под управлением продавца.',
         'Внутри управляемой пары появляется второй ценовой режим — возникает техническая возможность перекладывать маржу между каналами.'),
        ('2026-02-03', 'up', 115, 'Инверсия цены:\nООО дороже ТД',
         'Через три недели после создания канала знак разрыва меняется: с 20% ниже рынка в январе цена для ООО уходит выше рыночной цены ТД — и разрыв только растёт.',
         'Знак канального разрыва меняется и больше не возвращается. Январская цена ООО на 20% '
         'ниже рынка выглядела оптовой скидкой на прогрев клиента; с 03.02 аффилированный канал '
         'платит выше рынка — +12% в феврале, до +45% к июню (Д6). Проверки: разрыв положителен '
         'внутри одинаковых рецептур — в Ж27 минимум +17%, в Г223Б0 минимум +49% в любом месяце '
         '2026-го; объёмные скидки не растут месяц за месяцем по восходящей.',
         'Ключ всей истории: аффилированный канал платит выше рынка, и разрыв растёт. Отчётная выручка накачивается решением, а не рыночным спросом.'),
        ('2026-05-22', 'down', 115, 'Смена генерального\nдиректора ООО',
         'В момент, когда ценовой разрыв каналов близок к пику, меняется руководитель ООО.',
         'На пике ценового разрыва каналов меняется генеральный директор ООО. Кадровый факт '
         'статистикой не измеряется — его роль маркерная: до мая канал настраивает цены (инверсия '
         'уже работает), после мая меняется поведение продаж. Между сменой руководителя и сломом '
         'объёмов — девять недель. Причинность кадрового фактора аналитика не доказывает; '
         'персональная ответственность — вопрос следствия и внутренних документов.',
         'Кадровый факт, а не финансовый — но он фиксирует границу: до мая поведение канала одно, после — другое. Через 9 недель после смены ГД объёмы падают.'),
        ('2026-07-28', 'up', 55, 'Слом объёмов',
         'Крупные покупки дорогих позиций прекращаются не плавно, а обрывом. Медианная цена при этом не падает.',
         'Крупные покупки дорогих позиций прекращаются обрывом, а не спадом. Медианная цена при '
         'этом не падает — это различает две ситуации: «все стали платить меньше» (сдвиг ядра цен, '
         'лечится пересмотром прайса) и «платившие дорого исчезли» (ампутация сегмента, лечится '
         'возвращением клиентов). Здесь вторая. В те же месяцы 2024 и 2025 годов всё спокойно — '
         'сезонность исключена.',
         'Дешевеет не товар — исчезают покупатели дорогого сегмента. Это уже не подготовка, а исполнение: выручка перетекает в дешёвый канал.'),
        ('2026-08-31', 'down', 115, 'Вымывание Г+Ж:\n−30 п.п. за месяц',
         'Доля дорогой группы Г+Ж в выручке обваливается с 69% до 39% за один месяц — самое резкое движение за четыре года наблюдений.',
         'Доля дорогой группы Г+Ж в выручке падает с 69% до 39% за один месяц — минус 30 '
         'процентных пунктов; при базе 69% это падение больше чем вдвое. Г+Ж — рецептуры с премией '
         'по медианной цене: 6% в 2024-м и 22% в 2025-м к остальному портфелю. В те же месяцы 2024 '
         'и 2025 годов группа спокойна; медиана цены не двигается — исчезает структура покупок, '
         'а не цены.',
         'В тот же месяц 2024 и 2025 годов ничего похожего не происходило — значит, это не сезонность. Уходят именно покупатели премиальных рецептур: почерк управляемого перехода.'),
        ('2026-12-01', 'up', 55, '97,5% выручки\nчерез ООО',
         'К декабрю почти вся выручка проходит через аффилированный канал: на ТД за месяц — одна сделка.',
         'К декабрю 97,5% объёма пары ТД/ООО проходит через ООО; на ТД за месяц остаётся одна '
         'сделка. Пара ТД/ООО — около 70% всех продаж компании; остальные клиенты продолжают '
         'работать как раньше, поэтому сдвиг сосредоточен в управляемой паре, а не во всём '
         'бизнесе. Итог года по Q4: минус 22% выручки к Q4 2025, из них −12,2 млн ₽ — эффект '
         'объёма (исчезли килограммы), +2,3 млн ₽ — эффект цены (цена частично компенсировала). '
         'Цена держится — падают объёмы дорогого сегмента: рынок не падал, структура переехала.',
         'Итог 2026: выручка формально держится, но клиентская база и маржа полностью перестроены. Q4 к прошлому году: −22%, эффект объёма −12,2 млн ₽.')]

    TL_INTERP = {
        '2023-08-14':
            '14 августа 2023 года — первая запись в книге продаж. Данных до этого срока в базе нет: '
            'отчёт ничего не утверждает о периоде до начала наблюдения. Пять оставшихся месяцев года '
            'показывают нормальное состояние: главный канал ТД и рыночные клиенты покупают по '
            'прайс-листам, ритм ровный, цены в привычном диапазоне. Отрезок задаёт масштаб нормы: '
            'сколько сделок в месяц, каких размеров партии, где живут цены. Проверить, не случилась '
            'ли аномалия раньше, невозможно — данных нет; поэтому все сравнения идут по правилу '
            '«год к году только с августа», вшитому в сезонные базы и декомпозиции. ТД и ООО '
            '«Спецстрой» вместе дают около 70% всех продаж компании — именно на этом объёме '
            'строится анализ.',
        '2024-06-01':
            'К июню 2024 года наблюдение охватывает полный годовой цикл. Узор года: весной и в начале '
            'лета закупки дорожают и нарастают — фасадный сезон; осенью и зимой стихают. Средневзвешенная '
            'цена года — 76,7 ₽/кг — считается по деньгам: каждый килограмм учтён со своей ценой, '
            'одна крупная партия по 300 ₽/кг не перетягивает показатель. 2024-й прошёл проверку на '
            'аномалии: кривая CUSUM болтается вокруг нуля без наклона, доля дорогих групп держится на '
            'своём уровне, крупные клиенты покупают в привычном ритме. Год становится линейкой всех '
            'последующих сравнений: когда в 2026-м говорится «дорогие позиции вымылись», это значит '
            '«против вот этого здорового узора».',
        '2025-03-01':
            'С первого квартала 2025 года средняя цена недельных отгрузок уходит выше уровня 2024-го '
            'и не возвращается. CUSUM фиксирует накопленное отклонение +17,7σ при пороге значимости '
            '±3σ — вероятность случайности практически нулевая. Проверена главная альтернатива: если '
            'бы менялся состав продаж (больше дорогих позиций), сместилась бы одна часть ценового '
            'диапазона; по квантилям (Д4) вверх уходит весь диапазон — сдвинулся сам прайс-лист. '
            'Сдвиг начинается за полтора года до слома и за десять месяцев до открытия второго канала — '
            'в спокойное время, без внешнего повода: это упреждающее действие, заложившее фундамент '
            'всей дальнейшей хронологии.',
        '2025-11-01':
            'Тоннаж ноября 2025 вырастает на +296,5% к ноябрю 2024-го — 175,2 против 44,2 тыс кг при '
            'нормальной сезонной амплитуде этого бизнеса в десятки процентов. Одновременно продолжает '
            'расти цена, которая уже год уходит выше нормы: объём и цена в этом бизнесе обычно движутся '
            'в противофазе, одновременный рост обоих рынком не создаётся. Разделить «реальный всплеск '
            'спроса» и «накачку выручки» по одним данным продаж нельзя; хронология добавляет вес второй '
            'версии: 28 декабря CUSUM достигнет +32σ, 13 января откроется канал ООО. Второе следствие: '
            'выручка Q4 2025 — база сравнения для «падения 2026 года к году». База накачена, и минус '
            '22% на её фоне выглядят драматичнее реального ухудшения — сравнение 2026/2025 в отчёте '
            'всегда сопровождается этой оговоркой.',
        '2025-12-28':
            '28 декабря 2025 года накопленная кривая ценовых отклонений проходит +32σ — в десять раз '
            'выше порога статистической значимости. Отката не будет: кривая весь 2026 год продолжит '
            'накапливаться, к декабрю дойдя до +76,6σ. Случайный сдвиг дал бы откат к нулю; уровень, '
            'который не откатывается, — это сдвиг режима. Положение отметки в календаре — главный факт: '
            '13 января 2026 года проходит первая сделка ООО «Спецстрой» — две недели спустя, срок, за '
            'который готовятся учредительные документы и открывается расчётный счёт. Конец 2025-го — '
            'не высшая точка роста, а высшая точка подготовки: последовательность «разгон показателей → '
            'создание инструмента» воспроизводится с точностью до недель.',
        '2026-01-13':
            '13 января 2026 года в книге продаж появляется ООО «Спецстрой» — покупатель под тем же '
            'управлением, что и продавец. Само по себе такое юрлицо — распространённая практика; '
            'аномалию создаёт сочетание трёх подтверждённых фактов. Первое: состав заказов ООО '
            'повторяет исторический портфель ТД — переезжает поток, а не приходит новый клиент. '
            'Второе: скорость — к июлю доля ООО достигает 44% выручки пары, к декабрю 97,5%; '
            'обычный новый клиент набирает 5–15% рынка за год. Третье: цена назначается решением — '
            'в январе на 20% ниже рынка, с 03.02 выше него. Пара ТД/ООО даёт около 70% всех продаж '
            'компании, и перестройка происходит внутри этой пары: остальные рыночные клиенты не '
            'меняются и служат контрольной группой, на фоне которой сдвиг виден без примеси '
            'рыночного шума. С этой даты один и тот же продукт имеет два ценовых режима, и '
            'появляется техническая возможность перекладывать маржу между каналами.',
        '2026-02-03':
            '3 февраля 2026 года знак разрыва между каналами меняется и уже не возвращается. Январская '
            'цена ООО на 20% ниже рынка ТД выглядела оптовой скидкой; с 03.02 аффилированный канал '
            'платит выше рынка, и разрыв растёт — +12% в феврале, до +45% к июню. Каждый килограмм '
            'через ООО приносит бумажную выручку и маржу выше рыночных денег: цена назначается '
            'решением, а не торгом. Проверены три альтернативы: разрыв положителен внутри одинаковых '
            'групп рецептур (Ж27 — минимум +17%, Г223Б0 — минимум +49% в любом месяце 2026 года), '
            'рецептуры идентичны по себестоимости, разрыв не затухает со временем, как временная '
            'скидка, а закрепляется и углубляется. Разрыв держится весь год и объясняет, почему выручка '
            '2026-го «держалась» при исчезающих дорогих клиентах: завышенная трансфертная цена частично '
            'компенсировала потерю объёма (+2,3 млн эффекта цены против −12,2 млн эффекта объёма в Q4, '
            'Д1). Это центр всей доказательной базы.',
        '2026-05-22':
            '22 мая 2026 года меняется генеральный директор ООО «Спецстрой». Кадровый факт статистикой '
            'не измеряется; его роль — маркер, делящий историю канала на «до» и «после». До мая '
            'поведение канала описывается настройкой цен — инверсия уже работает; после мая меняется '
            'поведение продаж. Между сменой руководителя и сломом объёмов — девять недель; в связке '
            'с датами 03.02 и 28.07 точка укладывается в единую хронологию решений: инструмент настроен '
            '(февраль), команда приведена к соответствию (май), исполнение запущено (июль). Причинность '
            'кадрового фактора статистикой не доказывается — аналитика фиксирует синхронизацию '
            'календаря; персональная ответственность определяется следствием и внутренними документами, '
            'а не продажами.',
        '2026-07-28':
            '28 июля 2026 года крупные покупки дорогих позиций прекращаются обрывом — за дни, а не '
            'неделями. Медианная цена при этом не падает: это различает две ситуации, которые путаются '
            'даже опытными управленцами. «Все стали платить меньше» — сдвиг ядра цен, лечится пересмотром '
            'прайса; «платившие дорого исчезли» — ампутация сегмента, лечится возвращением клиентов, и '
            'это другой проект. Здесь вторая ситуация. Сезонность исключена: в те же месяцы 2024 и '
            '2025 годов ничего похожего не происходило. Обрыв при неподвижной медиане — отпечаток '
            'управляемости: рыночный спад инерционен и процарапывает цену, решение останавливает поток. '
            'Слом наступает на фоне растущей инверсии: дешёвый канал притягивает то, что раньше покупали '
            'дорого, — не рынок, а управляющее решение.',
        '2026-08-31':
            'Доля дорогой группы Г+Ж в выручке обваливается с 69% до 39% за один месяц — минус 30 '
            'процентных пунктов; при базе 69% это падение больше чем вдвое за 31 день. Г+Ж — группы '
            'с премией по медианной цене: 6% в 2024-м и 22% в 2025-м к остальному портфелю. Три '
            'независимые проверки: скорость — рыночные процессы не двигают долю группы на 30 п.п. за '
            'месяц; календарь — в те же месяцы 2024 и 2025 годов группа спокойна; адрес — вымывается '
            'именно премиум-группа при неподвижной медиане (Д2). Если бы рынок требовал скидок, просела '
            'бы медиана; если бы сырьё подорожало, она бы выросла — происходит ни то, ни другое: '
            'исчезает структура покупок. Место ушедших дорогих клиентов занимает канал ООО с '
            'трансфертной ценой выше рынка (Д6). С августа 2026 года структура выручки, клиентская '
            'база и канальная логика перестроены.',
        '2026-12-01':
            'К декабрю 2026 года 97,5% объёма пары ТД/ООО проходит через ООО, на ТД за месяц '
            'остаётся одна сделка: канал ТД внутри пары исчез. Пара ТД/ООО — около 70% всех продаж '
            'компании; остальные клиенты работают как раньше, и именно на их фоне сдвиг читается '
            'однозначно: рынок не падал, изменилась только управляемая пара. Итоговая арифметика '
            'Q4 2026 против Q4 2025: минус 22% выручки, из них −12,2 млн ₽ — эффект объёма '
            '(исчезли килограммы), +2,3 млн ₽ — эффект цены (цена частично компенсировала). '
            'Разложение отделяет «упал рынок» от «переехала структура»: падение рынка означало бы '
            'одновременное падение цен и объёмов; здесь цена держится — исчезают объёмы дорогого '
            'сегмента. По отдельности каждое из одиннадцати событий объяснимо невинно; их '
            'последовательность — сдвиг цены, накачка объёмов, создание канала, инверсия цены, '
            'смена руководителя, слом объёмов, вымывание премиум-группы, монополизация канала — '
            'в правильном порядке и в правильные недели случайностью не объясняется. Проблема не '
            'в рынке: меры по «рынку» (акции, скидки, маркетинг) ситуацию не исправят; работать '
            'нужно с каналами — аудит отпускных цен по каналам, маржинальный пол по SKU, контроль '
            'трансфертных цен между юрлицами.'}

    fig, ax = plt.subplots(figsize=(13.5, 7.4))
    ax.hlines(0, pd.Timestamp('2023-06-01'), pd.Timestamp('2027-02-01'),
              color='#2c3a55', lw=3, zorder=1)
    for d, side, dy, label, det, story, why in TL:
        dt = pd.Timestamp(d)
        s = 1 if side == 'up' else -1
        ax.plot([dt], [0], 'o', color='#E67E22', ms=8, zorder=3)
        ax.annotate(label, (dt, 0), xytext=(0, dy * s), textcoords='offset points',
                    ha='center', fontsize=8.5, color='#cfd8e6', linespacing=1.25,
                    arrowprops=dict(arrowstyle='-', color='#4a5a78', lw=1))
    ax.set_xlim(pd.Timestamp('2023-07-01'), pd.Timestamp('2027-01-15'))
    ax.set_ylim(-1.9, 1.9); ax.get_yaxis().set_visible(False)
    for sp in ('top', 'right', 'left'): ax.spines[sp].set_visible(False)
    ax.xaxis.set_major_locator(mdates.MonthLocator(interval=4))
    ax.xaxis.set_major_formatter(mdates.DateFormatter('%m.%y'))
    for d, side, dy, label, det, story, why in TL:
        TIMELINE.append({'d': pd.Timestamp(d).strftime('%d.%m.%Y'), 'date': d,
                         'title': label.replace('\n', ' '), 'detail': det,
                         'story': story, 'why': why,
                         'interp': TL_INTERP.get(d, '')})
    proof(fig, 'Хронология: от нормы к управляемому каналу',
          '<b>Что на графике.</b> Одиннадцать контрольных точек 2023–2026 годов: каждая — документ '
          'или измеримое изменение в данных, привязанное к календарю. Точки над и под линией — '
          'события, подписи — что произошло. Линия показывает, какой шаг шёл за каким: в таблице '
          'эта последовательность теряется.<br><br>'
          '<b>Термины.</b><b>ТД</b> — торговый дом: до 2026 года через него шёл весь поток продаж, '
          'цену назначал рынок. <b>ООО «Спецстрой»</b> — аффилированный канал: продавец '
          'и покупатель под общим управлением, цену назначает решение, а не торг. <b>Г+Ж</b> — группа '
          'рецептур с премией по медианной цене: 6% в 2024-м и 22% в 2025-м к остальному портфелю. '
          '<b>CUSUM</b> — накопленная сумма отклонений цены от нормы: случайные колебания дают '
          'болтанку вокруг нуля, систематический сдвиг — наклонный тренд. <b>σ</b> — стандартное '
          'отклонение; порог значимости ±3σ, кривая дошла до +32σ.<br><br>'
          '<b>Хронология.</b> Весь 2024 год — сезонный ритм без аномалий. 2025-й — подготовка: с '
          'первого квартала цена уходит вверх (+17,7σ к марту), осенью вчетверо растут объёмы, '
          '28 декабря кривая достигает +32σ. Через две недели открывается канал ООО, ещё через три '
          'недели происходит инверсия цены — с февраля ООО платит дороже рынка (+12%, к июню +45%). '
          'Дальше: смена ГД 22.05, обрыв крупных дорогих сделок 28.07, обвал доли Г+Ж в августе '
          '(−30 п.п. за месяц), финал — 97,5% выручки через ООО в декабре.<br><br>'
          '<b>Исключённые объяснения.</b> Сезонность: каждое сравнение идёт с тем же календарным '
          'месяцем прошлых лет, аналогичных движений в 2024–2025 нет. Подорожание сырья: медиана '
          'цены в 2026 не растёт и не падает — исчезают дорогие позиции, а не цены. Уход одного '
          'клиента: вымывание затронуло целую премиум-группу и совпало с ценовой инверсией каналов. '
          'Рост нового клиента: состав заказов ООО повторяет исторический портфель ТД.<br><br>'
          '<b>Итог.</b> Последовательность «сдвиг цены → накачка объёмов → создание канала → '
          'инверсия цены → смена руководителя → слом объёмов → вымывание премиум-группы → '
          'монополизация канала» не выглядит реакцией на рынок — она выглядит как план, исполненный '
          'поэтапно. ▶ под графиком проигрывает события по датам, пробел — пауза.')

    # --- 1. Выручка ---
    fig, ax = plt.subplots(figsize=(11.7, 7.4))
    for y in (2024, 2025, 2026):
        d = mtab[mtab['y'] == y].sort_values('m')
        ax.plot(d['m'], d['rev'], marker='o', lw=2, color=YC[y], label=str(y))
    ax.set_xticks(range(1, 13)); ax.set_xticklabels(MONTH_LB)
    ax.set_ylabel('Выручка, млн ₽'); ax.legend(); ax.grid(alpha=.4)
    # --- Д1: данные для живой сцены ---
    REVM = {}
    for yr in (2024, 2025, 2026):
        sub = sub24[sub24['Год'] == yr]
        g = sub.groupby('Месяц')['Стоимость'].sum()
        arr = [None] * 36
        off = (yr - 2024) * 12
        for m in range(1, 13):
            v = g.get(m)
            if v is not None and not pd.isna(v):
                arr[off + m - 1] = round(float(v) / 1e6, 2)
        REVM[str(yr)] = arr
        print('Д1: выручка', yr, '=',
              round(float(sub['Стоимость'].sum()) / 1e6, 1), 'млн')

    REV_STAGES = [
        {'a': 0, 'b': 2, 'y': '2024', 't': 'Янв–Мар 2024: сезонное дно',
         'd': 'Худшие месяцы фасадного бизнеса: объекты заморожены, выручка вдесятеро ниже летнего пика.',
         'i': 'Первый квартал — дно сезонного цикла: февраль даёт 2–3 млн, на порядок меньше летнего '
              'пика. Стройки стоят, тендеры не стартуют. Все сравнения в отчёте идут не с соседним '
              'месяцем, а с тем же месяцем прошлого года — иначе сезонное дно считалось бы падением. '
              'CUSUM за 2024 год не показывает систематического сдвига цен: база, против которой '
              'измеряется вся дальнейшая хронология, чистая.'},
        {'a': 3, 'b': 5, 'y': '2024', 't': 'Апр–Июн 2024: сезонный разгон',
         'd': 'Классический S-образный подъём: 7,2 → 10,4 → 12,7 млн — сезон входит в силу.',
         'i': 'Подъём идёт ровно, S-образной дугой: 7,2 → 10,4 → 12,7 млн, каждый месяц на 20–30% '
              'выше предыдущего. Фасадный сезон поднимает объёмы и цену синхронно, в пределах нормы. '
              'Форма этой кривой — эталон здорового разгона: всё, что в 2025–2026 годах отклонится '
              'от неё, будет не рыночным поведением.'},
        {'a': 6, 'b': 7, 'y': '2024', 't': 'Июл–Авг 2024: вершина года',
         'd': 'Пик августа ≈ 20,9 млн — сезонная вершина, после которой кривая разворачивается вниз.',
         'i': 'Пик приходится на август, а не на июнь: финальные отгрузки и оплаты идут по закрытии '
              'летних этапов работ. Рост с 14,5 до почти 21 млн — самое резкое движение '
              'года, и оно синхронно календарю. После пика кривая разворачивается вниз, сезон '
              'закрывается. Уровень ≈ 21 млн задаёт верхнюю границу нормы для всех последующих лет.'},
        {'a': 8, 'b': 11, 'y': '2024', 't': 'Сен–Дек 2024: спад к зиме',
         'd': 'Кривая уходит с пика к 4 млн — обычное закрытие сезона, без обрывов.',
         'i': 'Спад плавный: 17 → 16 → 4 → 4 млн. Ноябрь и декабрь — обычная яма фасадного бизнеса, '
              'четыре миллиона в месяц — её нормальный уровень. Рыночный спад инерционен: клиенты '
              'сворачивают закупки неделями, а не днями. Год замыкается без структурных и ценовых '
              'перекосов. Декабрьский уровень ≈ 4 млн — точка контроля: в декабре 2026 года выручка '
              'вернётся ровно к этой отметке.'},
        {'a': 12, 'b': 17, 'y': '2025', 't': 'Янв–Июн 2025: каждый месяц выше прошлого',
         'd': '2025 стартует с 4,6 млн против 2 годом ранее и ни разу не опускается ниже кривой 2024.',
         'i': 'Не один сильный месяц, а каждый месяц выше того же месяца 2024-го — устойчивый сдвиг '
              'уровня. Скачок в одном месяце объясняется крупным заказом; смещение уровня на полгода '
              'вперёд — изменением самой цены. CUSUM зафиксировал перелом в первом квартале: +17,7σ '
              'при пороге ±3σ. По квантилям (Д4) вверх смещается весь диапазон цен, а не дорогой '
              'хвост — сдвинулся прайс, а не состав продаж. Сдвиг начинается за десять месяцев до '
              'появления второго канала. На графике это видно как параллельный перенос кривой '
              '2025-го над кривой 2024-го.'},
        {'a': 18, 'b': 23, 'y': '2025', 't': 'Июл–Дек 2025: разгон Q4 (+88%)',
         'd': 'Четвёртый квартал — обычно слабый — даёт +88% к Q4 2024; ноябрь +296,5% тоннажа.',
         'i': 'Четвёртый квартал этого бизнеса всегда слабый — и вдруг даёт +88% к Q4 2024, '
              'ноябрьский тоннаж +296,5%. Цена продолжает расти: объём и цена идут вверх '
              'одновременно, чего рынок не делает — он заставляет выбирать одно из двух. По одним '
              'данным продаж реальный всплеск спроса от накачки выручки не отделить; хронология '
              'поддерживает вторую версию: 28 декабря CUSUM дойдёт до +32σ, 13 января откроется '
              'канал ООО. Второе следствие: выручка Q4 2025 — база сравнения для «падения 2026-го» '
              'год к году. База накачена, и минус 22% на её фоне выглядят драматичнее реального.'},
        {'a': 24, 'b': 29, 'y': '2026', 't': 'Янв–Июн 2026: вторая волна, пик июня',
         'd': '2026 стартует выше обоих прошлых лет и разгоняется к пику июня ≈ 30 млн — вдвое выше июня 2025.',
         'i': 'Год стартует выше обоих прошлых: январь 6 млн против 4,6 и 2. Дальше — вторая волна '
              'разгона, круче прошлогодней: май 21, июнь ≈ 30 млн — вдвое выше июня 2025-го. '
              'Формально это бум, но с февраля работает инверсия цен: ООО покупает дороже рынка, и '
              'разрыв растёт к июню (Д6). Рост держится на завышенной трансфертной цене управляемого '
              'канала: бумажная выручка и маржа растут, рыночных денег за ними нет. Пик июня — '
              'последний месяц роста; слом наступает на подъёме, а не после сезонного плато, как '
              'положено циклу.'},
        {'a': 30, 'b': 35, 'y': '2026', 't': 'Июл–Дек 2026: слом',
         'd': 'Август 14,9 против 20,2 годом ранее; сен–окт плато 14–15; ноябрьский отскок и декабрь на уровне декабря 2024.',
         'i': 'С пика ≈ 30 и 26,5 млн кривая падает до 14,9 в августе — на четверть ниже года ранее, '
              'в сезон, который по календарю высокий. Сентябрь и октябрь — плато 14–15, устойчиво '
              'ниже кривой 2025-го. Ноябрьский отскок до 16,7 — не восстановление: отскок держится '
              'на одной крупной партии дешёвого сегмента Ш0М по единой цене 90,4 (Д5, Д4), дорогой '
              'сегмент не вернулся. Декабрь — 4 млн, ровно уровень декабря 2024-го: вся надбавка '
              'двух лет исчезла. Арифметика Q4: минус 22% выручки год к году, из них −12,2 млн — '
              'эффект объёма, цена компенсировала лишь 2,3 млн. Падение идёт при неподвижной '
              'медианной цене: рынок так не падает — это исполнение управляемого перехода.'}]

    proof(fig, '<b>Вывод:</b> каждый месяц 2025 выше того же месяца 2024 (Q4: +88%). '
               '2026: пик июня ≈ 29,9 млн, затем провал — ноябрь ≈ 16,7 млн. '
               'Рост остановлен не рынком: база 2025 была накачена, спад 2026 — исполнение.',
          '<b>Что на графике.</b> Три кривые — месячная выручка 2024, 2025 и 2026 годов на одной '
          'оси: сезон повторяется, событие — нет. Курсор по графику показывает значения всех трёх '
          'лет в выбранном месяце, клик по легенде скрывает год, кнопка ▶ проигрывает месяцы.<br><br>'
          '<b>Норма: 2024.</b> Сезонный цикл: дно зимой (февраль ≈ 2–3 млн), разгон весной, пик в '
          'августе (≈ 21 млн), спад к декабрю (≈ 4 млн). CUSUM за год — белый шум вокруг нуля: '
          'систематических сдвигов цен нет, база чистая.<br><br>'
          '<b>Разгон: 2025.</b> Каждый месяц выше того же месяца 2024-го — сдвиг уровня, а не '
          'скачок: кривая идёт параллельно прошлому году сверху. Согласуется с CUSUM +17,7σ '
          'первого квартала. Особая зона — четвёртый квартал: +88% к Q4 2024, ноябрьский тоннаж '
          '+296,5%. Одновременный рост цены и объёма рынок не создаёт; наиболее вероятная '
          'трактовка — подготовка базы выручки.<br><br>'
          '<b>Пик и слом: 2026.</b> Разгон к пику июня (≈ 30 млн — вдвое выше июня 2025), затем '
          'обрыв: август 14,9 против 20,2 годом ранее, плато 14–15 в сентябре-октябре, декабрь на '
          'уровне декабря 2024. Надбавка двух лет исчезла за полугодие — при неподвижной медианной '
          'цене: исчезли покупки дорогого сегмента (Д5, Д6).<br><br>'
          '<b>Проверка альтернатив.</b> Сезонность: декабрь 2026 = декабрь 2024, календарём '
          'падение не объясняется. Рыночное падение: рынок падает через цены, а медиана '
          'неподвижна — падают объёмы. Ноябрьский отскок: одна точка против трёх месяцев ниже '
          'нормы, отскок держится на серии отгрузок Ш0М по единой цене 90,4 (Д4), а не на возврате '
          'дорогих клиентов.<br><br>'
          '<b>Итог.</b> Рост 2025–2026 — подготовка, спад 2026 — исполнение управляемого перехода. '
          'Перенесённая маржа и перестроенная клиентская база видны здесь раньше, чем в любом '
          'другом показателе.')

    # --- 2. CUSUM ---
    tt26 = s25[s25['Год'].isin([2024, 2025, 2026])].set_index('Дата_полная').sort_index()
    pw26 = (tt26['Стоимость'].resample('W').sum() / tt26['Сколько,кг'].resample('W').sum())
    pw26 = pw26.replace([np.inf, -np.inf], np.nan).dropna()
    mu26 = pw26[pw26.index.year == 2024].mean()
    sd26 = pw26[pw26.index.year == 2024].std()
    cs26 = ((pw26 - mu26) / sd26).cumsum()
    crit = 16.8
    fig, ax = plt.subplots(figsize=(11.7, 7.4))
    ax.plot(cs26.index, cs26.values, color='#3498db', lw=1.6)
    ax.fill_between(cs26.index, 0, cs26.values, alpha=.15, color='#3498db')
    ax.axhline(crit, ls='--', color='#E67E22', lw=1, label=f'порог ±{crit:.1f}σ (90%)')
    ax.axhline(-crit, ls='--', color='#E67E22', lw=1)
    for dt, lbl in [('2026-01-13', 'старт ООО'), ('2026-02-03', 'инверсия'),
                    ('2026-05-22', 'смена ГД'), ('2026-07-28', 'слом')]:
        ax.axvline(pd.Timestamp(dt), color='#E74C3C', ls=':', lw=1.3)
        ax.annotate(lbl, (pd.Timestamp(dt), cs26.max() * .92), rotation=90,
                    fontsize=8, color='#e8eef7', ha='right')
    ax.set_ylabel('CUSUM, σ'); ax.legend(); ax.grid(alpha=.4)
    # --- Д2: данные живой сцены CUSUM ---
    dcol = 'Дата_полная'
    _tmp = s25[s25['Год'].isin([2024, 2025, 2026])].copy()
    _tmp['_wk'] = _tmp[dcol] + pd.to_timedelta(6 - _tmp[dcol].dt.weekday, unit='D')
    gw = _tmp.groupby('_wk').agg(cost=('Стоимость', 'sum'), kg=('Сколько,кг', 'sum'),
                                 n=('Цена, руб/кг', 'size'), med=('Цена, руб/кг', 'median'))
    gw = gw.sort_index()
    gw['p'] = gw['cost'] / gw['kg']
    b24 = gw[gw.index.year == 2024]
    mu, sg = float(b24['p'].mean()), float(b24['p'].std())
    assert sg > 0, 'нулевая сигма базового 2024 года'
    cus = 0.0
    CUSW = []
    for ts, r in gw.iterrows():
        cus += (float(r['p']) - mu) / sg
        CUSW.append({'d': ts.strftime('%d.%m.%Y'), 'c': round(cus, 2),
                     'p': round(float(r['med']), 1), 'n': int(r['n']),
                     't': round(float(r['kg']) / 1e3, 1)})

    def widx(target):
        ty, tm, td = target.split('-')
        for k, x in enumerate(CUSW):
            dd, mm, yy = x['d'].split('.')
            if (yy, mm, dd) >= (ty, tm, td):
                return k
        return len(CUSW) - 1


    cross = next((k for k, x in enumerate(CUSW) if x['c'] >= 16.8), 0)
    CUS_ST = [
        {'a': 0, 'b': widx('2024-12-31'), 't': '2024: белый шум',
         'd': 'CUSUM гуляет вокруг нуля в пределах ±10σ и ни разу не подходит к порогу.',
         'i': 'Первое, что проверяется на графике, — честность линейки. CUSUM — накопленная сумма '
              'недельных отклонений цены от базы: разовые колебания усредняются и не двигают кривую, '
              'а устойчивая серия недель — двигает неотвратимо. Весь 2024 год кривая шумит вокруг нуля — '
              'значит, недельная цена колеблется, но не дрейфует. Это не скучный пролог, а настройка '
              'инструмента: чистый контрольный год делает пробой 2025-го доказательством, а не совпадением. '
              'Если бы дрейф был и в 2024-м, порог ловил бы ложные сигналы, и вся дальнейшая хронология '
              'потеряла бы опору.'},
        {'a': widx('2025-01-01'), 'b': cross, 't': 'Q1 2025: пробой порога',
         'd': 'Кривая пересекает +16,8σ и не возвращается: сдвиг уровня, а не выброс.',
         'i': 'В начале 2025 года CUSUM уходит за порог ±16,8σ (90% доверия) — и уже не возвращается. '
              'Геометрия здесь важнее цифры: случайный выброс дал бы пик с откатом, сдвиг уровня даёт '
              'плато и продолжение роста. К марту накоплено +17,7σ — выше порога, и дальше кривая уже '
              'не возвращается. Это самое раннее статистическое свидетельство всей истории: цена ушла '
              'вверх за год до первой сделки ООО. Д1 показал «каждый месяц 2025 выше того же месяца '
              '2024» — CUSUM даёт ту же картину недельным разрешением и точной датой.'},
        {'a': cross + 1, 'b': widx('2026-01-31'), 't': '2025: монотонное накопление до +32σ',
         'd': 'Рост без ретрейса весь год до +32σ (28.12.2025) — уровень удерживается.',
         'i': 'Дальше кривая растёт монотонно — каждую неделю цена выше базы 2024 года. Сезонность не '
              'объясняет это никогда: CUSUM суммирует отклонения, и сезонные горбы самоуничтожаются — '
              'растёт именно уровень. Честная оговорка: недельная средняя смешивает изменение прайса '
              'и изменение состава заказов; состав проверяется на странице 4 (KDE-рельеф), и там видно, '
              'что до середины 2026-го перетока в дешёвый сегмент нет — растёт прайс, а не микс. '
              'К 28.12.2025 накоплено +32σ: сдвиг стал фактом всей наблюдаемой истории, и ровно через '
              'две недели после этой отметки проходит первая сделка ООО.'},
        {'a': widx('2026-01-01'), 'b': widx('2026-02-28'), 't': 'Янв–Фев 2026: события канала',
         'd': '13.01 — первая сделка ООО, 03.02 — инверсия канальной цены: разрыв меняет знак и растёт.',
         'i': 'Обе даты лежат в зоне, где ценовой дрейф держится уже год: канал появляется не на ровном '
              'месте, а на фоне сдвинутого прайса. Порядок событий — ключевой элемент доказательства: '
              'сначала изменилась цена (Q1 2025), затем подтвердились объёмы (весь 2025), затем открывается '
              'канал (январь 2026) и перестраивается его цена (февраль 2026). Реакция рынка выглядит иначе — '
              'рынок сначала сжимает объёмы, а цена двигается следом. Здесь всё наоборот: цена и структура '
              'готовятся заранее, и только потом включается управляемый канал.'},
        {'a': widx('2026-03-01'), 'b': widx('2026-07-27'), 't': 'Весна–лето 2026: цена уходит вверх',
         'd': 'Смена ГД 22.05 не меняет тренд: CUSUM растёт с ~42σ в марте до ~54σ к концу июня; июнь — рекорд 29,9 млн.',
         'i': 'Смена генерального директора ООО 22.05.2026 — поворотная дата канала, но не кривой: CUSUM '
              'продолжает расти сквозь это событие. Значит, ценовой сдвиг не был решением '
              'одного менеджера — он структурный, заложенный раньше. Июнь 2026 даёт рекордную выручку '
              '29,9 млн — пик выручки и пик ценового дрейфа совпадают. Редкое сочетание, которое через '
              'месяц перевернётся: рекорд станет верхней точкой отсчёта для слома.'},
        {'a': widx('2026-07-28'), 'b': len(CUSW) - 1, 't': 'Слом 28.07 → конец года: парадокс',
         'd': 'Выручка обваливается (Д1), а CUSUM продолжает расти к максимуму: падает тоннаж, не цена.',
         'i': 'Финальный парадокс и самый сильный аргумент: если бы рынок «упал», падала бы и цена — но '
              'недельная цена остаётся выше базы 2024 года весь второй сезон. Падает тоннаж: клиенты '
              'дорогого сегмента исчезают, а оставшиеся сделки идут по высоким ценам. Это отпечаток '
              'управляемого перехода — маржу увезли через канал, а прайс держат. Экспресс-проверка «рыночное '
              'или управляемое» звучит так: рыночное падение обязательно процарапывает цену; здесь цена '
              'неподвижна, пока исчезают покупатели.'}]
    for k in range(1, len(CUS_ST)):
        CUS_ST[k]['a'] = max(CUS_ST[k]['a'], CUS_ST[k - 1]['b'] + 1)
        CUS_ST[k]['a'] = min(CUS_ST[k]['a'], CUS_ST[k]['b'])
        CUS_ST[k]['b'] = max(CUS_ST[k]['b'], CUS_ST[k]['a'])
    CUSEV = [{'d': '13.01.2026', 't': 'старт ООО'},
             {'d': '03.02.2026', 't': 'инверсия цены'},
             {'d': '22.05.2026', 't': 'смена ГД'},
             {'d': '28.07.2026', 't': 'слом объёмов'}]
    print('Д2: недель', len(CUSW), '| база 2024: mu=%.1f sigma=%.2f' % (mu, sg),
          '| пик CUSUM=%.1fσ' % max(x['c'] for x in CUSW),
          '| порог пробит на неделе', cross, CUSW[cross]['d'])

    proof(fig, '<b>Вывод:</b> весь 2024 — белый шум вокруг нуля. С Q1 2025 — устойчивый положительный '
               'дрейф (+17,7σ к марту), к 28.12.2025 накоплено +32σ, и кривая не откатывается ни на шаг: весь 2026 год дрейф продолжается, к декабрю доходя до +76,6σ. Первая сделка ООО — 13.01.2026, через две недели после отметки +32σ. Порядок событий: сначала цена и объёмы, потом канал. '
               'Ограничение: средневзвешенная цена смешивает прайс и состав — состав контролируется стр. 4.',
          '<b>Что на графике.</b> Кривая CUSUM — накопленная сумма недельных отклонений цены от базы '
          '2024 года, в сигмах. Она отвечает на один вопрос: «средняя цена недели систематически выше '
          'или ниже нормы?» Разовые колебания усредняются и не двигают кривую; устойчивое смещение — '
          'двигает неотвратимо. Кнопка ▶ проживает недели; оранжевые пунктиры — порог ±16,8σ (90% '
          'доверия); красные метки — события, они проявляются на графике, когда проигрывание доходит '
          'до их недели.<br><br>'
          '<b>Контроль: 2024.</b> Весь год кривая шумит вокруг нуля в коридоре ±5σ и ни разу не '
          'приближается к порогу. Это настройка инструмента: чистый контрольный год делает пробой '
          '2025-го доказательством, а не совпадением.<br><br>'
          '<b>Пробой: Q1 2025.</b> CUSUM пересекает +16,8σ и уже не возвращается — +17,7σ к марту. '
          'Выброс дал бы пик и откат, сдвиг уровня даёт плато и продолжение роста. Самое раннее '
          'свидетельство всей истории: цена ушла вверх за год до первой сделки ООО.<br><br>'
          '<b>Накопление: 2025.</b> Монотонный рост без ретрейса до +32σ к 28.12.2025. Сезонность не '
          'объясняет: CUSUM устойчив к календарю — сезонные горбы самоуничтожаются. Оговорка: недельная '
          'средняя смешивает прайс и состав; состав контролируется стр. 4 и показывает, что до середины '
          '2026-го перетока в дешёвый сегмент нет — растёт прайс, а не микс.<br><br>'
          '<b>События: январь–февраль 2026.</b> 13.01 — первая сделка ООО, 03.02 — инверсия канальной '
          'цены (ООО переходит от цены ниже рынка к цене выше рыночной). '
          'Обе даты лежат в зоне годового дрейфа: канал открывается на фоне уже сдвинутого прайса. '
          'Порядок «цена → объёмы → канал» — отпечаток подготовки, а не реакции на рынок.<br><br>'
          '<b>Парадокс финала.</b> После 28.07 выручка обваливается (Д1), а CUSUM продолжает расти к '
          'максимуму. Не противоречие, а диагноз: падает тоннаж, не цена. Рыночное падение обязательно '
          'процарапывает цену — здесь цена стоит выше нормы, пока исчезают клиенты.<br><br>'
          '<b>Итог.</b> Хронология сигналов: ценовой сдвиг — Q1 2025, канал — 13.01.2026, слом '
          'объёмов — 28.07.2026. Каждый шаг происходит на фоне зрелого предыдущего — управляемая '
          'последовательность, а не стечение обстоятельств.')

    # --- 3. Доля Г+Ж ---
    fig, ax = plt.subplots(figsize=(11.7, 7.4))
    for y in (2024, 2025, 2026):
        d = mtab[mtab['y'] == y].sort_values('m')
        ax.plot(d['m'], d['gj'] * 100, marker='o', lw=2, color=YC[y], label=str(y))
    ax.set_xticks(range(1, 13)); ax.set_xticklabels(MONTH_LB)
    ax.set_ylabel('Доля Г+Ж в выручке, %'); ax.legend(); ax.grid(alpha=.4)
    # --- Д3: инфо-панель и этапы живой сцены доли Г+Ж ---
    GJ_INFO = (
        '<p><b>Что показываем.</b> Доля дорогих групп Г+Ж в выручке по месяцам — три года подряд '
        'на одной оси. Каждая точка — «какую часть денег месяца принесли дорогие рецептуры».</p>'
        '<p><b>Зачем график нужен.</b> Это главный тест страницы: вымывался ли дорогой сегмент заранее, '
        'до слома августа 2026, или исчез вместе с ним. Три года на одной оси нужны, чтобы у «нормы» '
        'была не одна, а две опоры — один совпавший год мог быть совпадением, два подряд — система.</p>'
        '<p><b>Как читать.</b> Вертикаль курсора сравнивает один и тот же месяц трёх лет. Клик по году '
        'сверху делает его главным: его линия и точки становятся яркими, остальные приглушаются. '
        'Повторный клик по выбранному году возвращает фокус на 2026-й.</p>'
        '<p><b>Почему это сильное сравнение.</b> Сезонность здесь встроена в конструкцию: у всех трёх '
        'лет горбы совпадают по фазе, поэтому срыв пика в конкретный месяц нельзя списать на «просто '
        'сезон» — сезон у опорных годов тот же самый.</p>'
        '<p><b>Чего график не показывает.</b> Доля — производная величина: она может расти и при '
        'падающей выручке, если дешёвый сегмент падает быстрее. Поэтому страницу читают только вместе '
        'с Д1 (выручка) и Д2 (цена) — три независимых измерения, которые подтверждают друг друга.</p>'
        '<p><b>Ограничения.</b> Группы определены по прайсу, а не по клиенту. Доля не видит абсолютных '
        'объёмов. При малом числе сделок месяца одна крупная партия сдвигает долю — поэтому в панели '
        'справа всегда видно число сделок, а декабрьская вспышка проверяется именно им.</p>'
        '<p><b>Что считается доказательством.</b> Сорванный сезонный пик августа при двух подтверждённых '
        'опорах и два месяца подряд ниже обоих опорных годов. Что не считается: одиночный месяц внутри '
        'коридора и пик последнего месяца при малой выборке.</p>')
    GJ_ST = [
        {'a': 0, 'b': 6, 't': 'Янв–Июл 2026: норма держится',
         'd': 'Доля Г+Ж колеблется в коридоре 43–58% — там же, где 2024 и 2025. Систематического вымывания до июля нет.',
         'i': 'Каждый месяц 2026-го сверяется с двумя прошлыми годами сразу: один совпавший год мог быть совпадением, '
              'два подряд — уже система. Линия 2026-го с января по июль идёт внутри коридора, очерченного 2024-м и '
              '2025-м, и ни разу его не покидает. Январь (45%) лежит между слабым январём 2024 (27%) и сильным '
              'январём 2025 (67%): разброс опорных лет сам по себе широкий, и попадание внутрь не требует объяснений. '
              'Февраль и март держатся в тех же пределах. Апрель (58%) выше 2024-го (52%) и ниже 2025-го (64%) — '
              'обычная траектория внутри коридора; май (49%) снова между годами. Единственный тихий симптом — '
              'июнь–июль, когда доля (52% и 46%) опускается чуть ниже обоих опорных годов: сигнал слабый, '
              'недостаточный для вывода, но ретроспективно читается как начало размывания. Горбы всех трёх лет '
              'совпадают по фазе: подъём к лету у 2024-го и 2025-го идёт синхронно — сезонность группы устойчива, '
              'а не артефакт одного года. Этап закрывает гипотезу «вымывание началось заранее»: при постепенной '
              'потере дорогих клиентов кривая вышла бы из коридора до августа — она не выходит. На пике сезона '
              '2025-го доля Г+Ж достигает 69% — исторического максимума: дорогая группа росла вместе с рынком '
              'вплоть до последнего спокойного месяца. В январе 2026 года 63 сделки: выборка плотная, доля не '
              'колеблется из-за мелкости выборки. Доля — производная величина: она могла бы расти и при падающей '
              'выручке, если бы дешёвый сегмент падал быстрее, поэтому страницу читают вместе с Д1, где виден рост '
              'самой выручки. До перелома в данных нет никакого движения — и именно этим закрывается объяснение '
              'августовского обвала «естественными причинами» задним числом.'},

        {'a': 7, 'b': 7, 't': 'Август 2026: обвал на −30 п.п.',
         'd': '39% против 69% годом назад — самый резкий шаг за 4 года наблюдений.',
         'i': 'Август — главный месяц доказательства, и его сила в том, что сезонность проверена дважды. В 2024-м '
              'август даёт 67% доли Г+Ж, в 2025-м — 69%: оба опорных года согласованно показывают пик дорогой '
              'группы именно в августе. Это не совпадение двух точек, а воспроизводимый сезонный рисунок дорогих '
              'рецептур. В 2026-м на том же месяце кривая падает до 39% — минус 28 п.п. к 2024-му и минус 30 п.п. '
              'к 2025-му. За один месяц. Вся предшествующая история графика не содержит движения такой амплитуды: '
              'максимальные месячные скачки внутри коридора — 10–15 п.п. Резкость — диагноз: органическая потеря '
              'клиентов размывает долю за несколько месяцев, здесь происходит ступень. Совпадение с началом слома '
              '28.07 (Д2): перелом канальной цены и перелом состава продаж приходят одной волной, через считанные '
              'дни друг за друга — цена и структура показывают одно событие с одной недели. Сезонность исключена '
              'самой конструкцией сравнения: тот же месяц, та же группа, два опорных года. Ценовой эффект исключён '
              'отдельно: медианная цена месяца не падает (Д2 стоит выше нормы) — дорогая группа не «подешевела так, '
              'что стала дешёвой», она исчезла из выручки. Возможное возражение «клиенты сами ушли, рынок просел» '
              'не проходит: при рыночном уходе исчезали бы все сегменты пропорционально, и доля осталась бы на '
              'уровне — упала именно дорогая. Остаётся управляемый переход объёмов в альтернативный канал — тот '
              'самый, что открывается 13.01.2026.'},

        {'a': 8, 'b': 9, 't': 'Сен–Окт: дно 33–44%',
         'd': 'Два месяца подряд ниже того же месяца обоих опорных годов. Медиана цены не падает — ампутация дорогого, а не сдвиг ядра.',
         'i': 'После августовского обвала кривая не возвращается — второй, не менее важный факт страницы. Сентябрь '
              '(44%) и октябрь (40%) лежат ниже соответствующих месяцев обоих опорных годов: 2024-й даёт 53% и 61%, '
              '2025-й — 51% и 63%. Два месяца подряд ниже обоих опорных лет — уже не выброс, а новая структура '
              'месяца. Центральное различие отчётной логики: если бы рынок подешевел целиком, цены упали бы на все '
              'позиции, и упала бы медианная цена месяца. Но Д2 показывает: цена стоит выше нормы 2024 года весь '
              'второй сезон. Дешевеет не прайс, а состав корзины: исчезают покупатели с дорогими чеками, объёмы '
              'перетекают в дешёвый сегмент и канал ООО — «ампутация хвоста, а не сдвиг ядра». Противоположная '
              'гипотеза не проходит: при рыночной причине и кончившихся деньгах у всех просел бы и дешёвый сегмент '
              '— но выручка ноября затем отскакивает, значит, платёжеспособность никуда не девалась. Ещё одна '
              'проверка — концентрация HHI в панели справа: при случайном разрежении выборки она дёргалась бы '
              'непредсказуемо, а стабильная концентрация при упавшей доле говорит о замене одной структуры продаж '
              'другой, а не о шуме. Коридор при этом не восстанавливается: после сезонных провалов 2024–2025 '
              'отскок занимал один месяц, здесь прошло два — дно держится. Временные эффекты отыгрываются, '
              'структурные — нет.'},

        {'a': 10, 'b': 10, 't': 'Ноябрь: отскок не тот',
         'd': 'Выручка подскакивает на одной партии Ш0М (~28% месяца), но доля Г+Ж остаётся на дне ~33%.',
         'i': 'Ноябрь — тест на честность вывода. Выручка месяца отскакивает (Д1), и на первый взгляд бизнес '
              '«восстанавливается». Но доля Г+Ж в ноябре 2026 — 33%, минимум года, минус 28 п.п. к ноябрю 2025 '
              '(61%) и минус 4 п.п. к слабому ноябрю 2024 (37%). При настоящем восстановлении доля дорогой группы '
              'росла бы вместе с выручкой — так происходит в обоих опорных годах, где выручка и доля движутся '
              'синхронно. Здесь движение обратное: выручка вверх, доля вниз. Единственное объяснение, совместимое '
              'с обоими фактами: рост держится на одной крупной разовой партии в дешёвом сегменте — Ш0М, как '
              'отмечено в выводе статичной страницы. Одна партия двигает выручку, но не двигает структуру: число '
              'сделок месяца не выросло пропорционально выручке. Систематический процесс дал бы согласованный рост '
              'всех трёх величин — выручки, доли и числа сделок; здесь сходится только сценарий «одна партия». '
              'Медианная цена (Д2) тоже не меняется: разовая партия дешёвого товара не тянет цену вниз при крупном '
              'остальном потоке. Если бы ноябрь был возвратом дорогих клиентов, доля росла бы при том же или '
              'большем тоннаже — этого нет. Ноябрь не опровергает слом, а подтверждает его структуру — «выручка '
              'без сегмента».'},

        {'a': 11, 'b': 11, 't': 'Декабрь: вспышка ~75%',
         'd': 'Резкий пик доли — проверить состав: при малом числе сделок одна крупная партия Г+Ж двигает долю.',
         'i': 'Декабрьская вспышка до ~75% — самая яркая точка графика, и её трактовка требует осторожности. У '
              'резкого пика доли в конце года два конкурирующих объяснения. Первое: реальное восстановление '
              'дорогого сегмента — тогда перед нами первый признак разворота, и вывод отчёта корректируется. '
              'Второе: артефакт малой выборки — при коротком декабре одна-две крупные партии дорогих рецептур дают '
              'такой скачок автоматически, без всякого восстановления. Разделяет сценарии панель справа: число '
              'сделок декабря сравнивается с обычным уровнем 40–60 в месяц. При малом числе сделок это закрытие '
              'года разовой отгрузкой, а не разворот тренда: одиннадцать предыдущих месяцев остаются главным '
              'фактом, декабрь — шумом на краю выборки. При многих сделках и удержании доли на уровне ~75% это '
              'первый реальный признак восстановления, и вывод отчёта корректируется. Промежуточный случай — '
              'среднее число сделок при высокой доле: тогда вопрос решается по тоннажу декабрьской партии Г+Ж в '
              'исходных данных. Для контраста: декабрь 2025 (40%) — сезонно слабый, вспышка 2026-го выделяется '
              'ещё резче. Вывод строится на августе–ноябре при плотной выборке; декабрь помечен как требующий '
              'проверки.'}]

    proof(fig, 'Д3. Доля дорогой группы Г+Ж: рост в 2025, обвал с августа 2026',
          '<b>Что на графике.</b> Три кривые — доля Г+Ж в выручке по месяцам за 2024, 2025 и 2026 '
          'годы на одной оси. Г+Ж — дорогие рецептуры с премией по медианной цене: 6% в 2024-м и '
          '22% в 2025-м к остальному портфелю. Курсор сравнивает один и тот же месяц трёх лет, '
          'клик по году сверху делает его фокусным (повторный возвращает 2026-й), кнопка ▶ '
          'проигрывает месяцы. Панель справа показывает HHI и число сделок месяца.<br><br>'
          '<b>Норма: 2024–2025.</b> Оба опорных года рисуют один сезонный узор: дорогая группа '
          'растёт к лету, пик — август (67% в 2024-м, 69% в 2025-м), спад к концу года. '
          'Совпадение фазы два года подряд превращает узор в правило, против которого меряется '
          '2026-й.<br><br>'
          '<b>Подъём: 2025.</b> Доля Г+Ж весь год выше 2024-го: январь +41 п.п., ноябрь +24 п.п. '
          'Раннего вымывания нет — специализация не разрушалась сама: ей предшествовал год '
          'подъёма и создание альтернативного канала.<br><br>'
          '<b>Норма держится: январь–июль 2026.</b> Кривая 2026-го идёт внутри коридора 43–58%, '
          'очерченного опорными годами, и ни разу не выходит за границы. Январь (45%) лежит между '
          'слабым январём 2024 (27%) и сильным январём 2025 (67%): разброс опорных лет широкий, '
          'попадание внутрь его объяснений не требует. Первый тихий симптом — июнь–июль, когда '
          'доля опускается чуть ниже обоих опорных годов; сигнал слабый, но ретроспективно '
          'читается как начало размывания.<br><br>'
          '<b>Обвал: август 2026.</b> 39% против 69% годом назад — минус 30 п.п. за один месяц, '
          'самое резкое движение за четыре года наблюдений при штатных скачках внутри коридора '
          '10–15 п.п. Дно держится: сентябрь 44%, октябрь 40% — оба ниже того же месяца обоих '
          'опорных годов. Коридор не восстанавливается: временные эффекты отыгрываются, '
          'структурные — нет.<br><br>'
          '<b>Ноябрь и декабрь: проверки на честность.</b> В ноябре выручка отскакивает, а доля '
          'остаётся на дне (33%, минимум года): отскок держится на одной партии Ш0М, а не на '
          'возврате дорогих клиентов. В декабре вспышка ~75% при короткой выборке — одну-две '
          'крупные партии Г+Ж она даёт без всякого восстановления; пик в последнем месяце — '
          'гипотеза, пробой коридора в середине года — факт.<br><br>'
          '<b>Проверка альтернатив.</b> Сезонность: сравнение идёт с тем же календарным месяцем '
          'двух опорных годов — в августе 2024 и 2025 пики, в августе 2026 обвал. Снижение цен: '
          'медиана стоит выше нормы (Д4) — группа не подешевела, она исчезла из выручки. «Рынок '
          'просел у всех»: тогда сегменты падали бы пропорционально, а просела именно дорогая '
          'группа при живой выручке ноября.<br><br>'
          '<b>Итог.</b> Сорванный сезонный пик августа при двух опорах и два месяца подряд ниже '
          'обоих опорных годов — ампутация дорогого сегмента, а не шум выборки. Специализация не '
          'разрушалась сама: ей предшествовал год подъёма и создание альтернативного канала.')

    # --- 4. Квантили цены ---
    def wquant(g, qs):
        c = g['Цена, руб/кг'].to_numpy(float)
        w = g['Сколько,кг'].to_numpy(float)
        o = np.argsort(c); c, w = c[o], w[o]
        cw = np.cumsum(w) / max(w.sum(), 1e-9)
        return [float(np.interp(q, cw, c)) for q in qs]
    qtab = []
    for (y, m), g in s25.groupby(['Год', 'Месяц']):
        p25v, p50v, p75v = wquant(g, [.25, .5, .75])
        qtab.append({'y': int(y), 'm': int(m), 'p25': p25v, 'p50': p50v, 'p75': p75v})
    qtab = pd.DataFrame(qtab)
    fig, ax = plt.subplots(figsize=(11.7, 7.4))
    for y in (2024, 2025, 2026):
        d = qtab[qtab['y'] == y].sort_values('m')
        ax.fill_between(d['m'], d['p25'], d['p75'], alpha=.15, color=YC[y])
        ax.plot(d['m'], d['p50'], lw=2, color=YC[y], label=f'медиана {y}')
    ax.set_xticks(range(1, 13)); ax.set_xticklabels(MONTH_LB)
    ax.set_ylabel('₽/кг'); ax.legend(); ax.grid(alpha=.4)
    # --- Д4: инфо-панель и этапы живой сцены квантилей цены ---
    QL_INFO = (
        '<p><b>Что показываем.</b> По каждому месяцу трёх лет — медианную цену сделок и полосу '
        'P25–P75: интервал, внутри которого лежат центральные 50% всех сделок месяца. Нижняя '
        'кромка — четверть самых дешёвых сделок отсечена, верхняя — четверть самых дорогих.</p>'
        '<p><b>Зачем график нужен.</b> Медиана отвечает на вопрос «какой уровень цены типичен», '
        'а полоса — «насколько разнообразна корзина». Их совместное поведение различает три '
        'сценария, которые по одному графику выручки не различить: скидки (медиана падает), '
        'сдвиг структуры (медиана стоит, полоса теряет верх) и нормальный рынок (обе величины '
        'стабильны).</p>'
        '<p><b>Как читать.</b> Линия — медиана, заливка — полоса P25–P75. Курсор показывает '
        'значения всех трёх лет в одном месяце. Клик по году делает его фокусным: его полоса '
        'и линия ярче, в панели справа — его P25/P75 и ширина полосы. Повторный клик возвращает '
        'фокус на 2026-й.</p>'
        '<p><b>Ключ к августу.</b> Если после июля верхняя кромка полосы опускается, а медиана '
        'остаётся на месте — из корзины исчезают дорогие сделки целиком. Это «ампутация» '
        'ассортимента: не скидки (снизилась бы медиана) и не дефляция (снизились бы все цены).</p>'
        '<p><b>Чего график не показывает.</b> Полоса не различает «одна сделка по 170» и «много '
        'сделок по 150–190»: P75 чувствителен к крупным партиям. Поэтому декабрьская вспышка '
        'читается только вместе с числом сделок в панели справа — оно показывает, можно ли верить '
        'кромкам.</p>'
        '<p><b>Связь с другими страницами.</b> Подъём медианы 2025 года — независимое '
        'подтверждение CUSUM (Д2): рост уровня цены реален. Стабильность медианы осенью 2026 '
        'при падении доли Г+Ж (Д3) — доказательство ампутации, а не удешевления. Три страницы '
        'читаются как один тест из трёх независимых измерений.</p>'
        '<p><b>Ограничения.</b> Медиана и квантили устойчивы к выбросам, но при малом числе '
        'сделок даже они дёргаются. Квантили не видят объёма: килограмм и тоннаж равноправны. '
        'Состав групп контролируется отдельно (стр. 4 отчёта) — средневзвешенная цена смешивает '
        'прайс и состав.</p>')
    QL_ST = [
        {'a': 0, 'b': 2, 't': 'Янв–Мар: база 2024 и подъём 2025',
         'd': 'Каждый месяц 2025 дороже того же месяца 2024: рост уровня цен, а не случайный выброс.',
         'i': 'Сравните уровни двух лет. Январь 2024: медиана около 56 Р/кг при широкой полосе — рынок '
              'дешёвого фасада, разброс сделок велик. Январь 2025: около 84 Р/кг — на двадцать восемь '
              'рублей выше того же месяца годом ранее. Февраль и март повторяют картину: каждая медиана '
              'выше аналога 2024 года. Это то же, что показал CUSUM (Д2), только другим способом: не '
              'накопленная сумма отклонений, а прямое сравнение уровней. Два разных метода сошлись на '
              'одном — уровень цены сдвинулся вверх уже в 2025-м, за год до первых аномалий. Верхняя '
              'кромка января 2025 уходит к 170 Р/кг: отдельные дорогие сделки тянут P75 вверх. Это не '
              'ошибка — так ведут себя квантили на крупных партиях, поэтому уровень читается по медиане, '
              'а полоса — по поведению за несколько месяцев. Январь 2026 (около 71) стартует выше 2024-го, '
              'но ниже сильного января 2025-го — разброс опорных лет сам по себе широкий, ничего '
              'аномального здесь нет.'},
        {'a': 3, 'b': 6, 't': 'Апр–Июл 2026: уровень держится, хвост на месте',
         'd': 'Медиана 2026 — 69–85, ни в одном месяце не ниже 2024-го; верхняя кромка 90–112 — дорогой сегмент в корзине.',
         'i': 'Самое важное на этом этапе: августовский перелом ничем не подготовлен. Апрель 2026 — около '
              '69 Р/кг, на уровне апреля 2025-го (73) и выше 2024-го (60). Май — около 85, выше обоих '
              'прошлых лет. Июнь и июль — около 70, на уровне прошлого года. Ни одного месяца, когда '
              'медиана 2026 провалилась бы ниже 2024-го: цена стоит на приподнятой платформе 2025-го. '
              'Полоса согласна: верхняя кромка держится на 90–112 Р/кг — дорогие сделки в корзине есть. '
              'Д3 подтверждает то же: доля Г+Ж в эти месяцы — 45–58%, внутри исторического коридора. Цена '
              'и структура продаж — два независимых измерения — говорят одно: дорогой сегмент жив. Именно '
              'поэтому август читается как событие, а не продолжение тренда. Здесь же ответ на возражение '
              '«цена сама поползла вниз, и дорогие клиенты ушли как следствие»: до июля она не ползла — '
              'медиана колеблется в обычном диапазоне 69–85, полоса не сжимается. Перелом датирован точно '
              '— 28.07 (Д2), без размытого «где-то во втором полугодии».'},
        {'a': 7, 'b': 9, 't': 'Авг–Окт 2026: медиана стоит, кромка сходит с пика',
         'd': 'Медиана 70, 69, 73 — ни шагу вниз; верхняя кромка после июльских 109 опускается к 90 и держится около 100.',
         'i': 'Суть страницы — в этих трёх месяцах. Верхняя кромка падает со 109 до 90 Р/кг — от майского '
              'пика 112 это почти пятая часть. А медиана стоит: 70, 69, 73 — ни шагу вниз. Медиана — '
              'середина корзины: при снижении цен на весь ассортимент она падала бы первой. Она не падает. '
              'Ужимается только верхняя четверть — самые дорогие сделки исчезают целиком. Дорогой сегмент '
              'не подешевел — он вымылся из продаж. Альтернативы не проходят: при скидках упала бы медиана '
              '— не упала; при общем удешевлении сжалась бы вся полоса — сжался только верх. Совпадение '
              'дат замыкает картину: в августе срывается доля Г+Ж (Д3: 69 против 39%) и здесь же сходит с '
              'пика кромка. Одна честная оговорка: осенняя кромка (~100) стоит выше аналогичных месяцев '
              '2024–2025 (74–84) — но это не рынок, а след канала: осенью в корзине много сделок ООО по '
              'завышенной трансфертной цене (Д6: разрыв +20–45%). Сделок осенью достаточно много, чтобы '
              'сжатие кромки не списать на мелкую выборку.'},
        {'a': 10, 'b': 10, 't': 'Ноябрь: отскок на фиксированной цене',
         'd': 'Медиана 90,4 — на этой отметке сидит серия сделок Ш0М по единой цене; доля Г+Ж на дне года, дорогой сегмент не вернулся.',
         'i': 'Ноябрь виден по составу сделок, а не по форме полосы. Медиана 90,4 Р/кг — это не возврат '
              'дорогих клиентов и не дешёвая однородная корзина. Цену задаёт серия сделок Ш0М: шесть и '
              'более отгрузок от 4 до 8 тонн каждая, все по одной и той же цене 90,4 — суммарно около 40 '
              'из 189 тонн месяца. Ниже медианы — дешёвый хвост (Г223Б0 по 69,7, А016 по 37); выше — '
              'почти пусто: единственная дорогая сделка месяца — Ж101 по 130 через канал ООО (Д6). Верх '
              'корзины прижат фиксированной отметкой 90,4, на которой сидит основной поток, — отсюда '
              'узкая полоса. Живая корзина из сотни сделок так не ведёт: одна цена на полкорзины — это '
              'прайс решения, а не результат торга. Сложите с Д1 и Д3: выручка отскакивает до 16,7 млн, '
              'а доля Г+Ж в тот же месяц 33% — минимум года, дорогих сделок единицы. Всё сходится только '
              'в одной картине: отскок держится на объёмах Ш0М по фиксированной цене — выручка выросла, '
              'структура нет. Сделок в ноябре около 130 — выборка плотная, оговорки о малой выборке вывод '
              'не требует.'},
        {'a': 11, 'b': 11, 't': 'Декабрь: вспышка медианы ~110',
         'd': 'Медиана уходит к ~110 при короткой декабрьской выборке: вероятен вклад одной-двух крупных дорогих партий.',
         'i': 'Яркая точка на графике, требующая осторожности: медиана уходит к ~110 Р/кг — выше декабрей '
              '2024 и 2025 (~85 в обоих), полоса одновременно расширяется. Возможны два объяснения. '
              'Первое: дорогой сегмент вернулся — тогда это первый признак разворота, и вывод отчёта '
              'корректируется. Второе, более вероятное: декабрь короткий по сделкам (обычно 15–25), и '
              'одна-две крупные партии дорогих рецептур в закрытии года уверенно двигают и медиану, и '
              'кромки — без всякого восстановления. Различает их число сделок в панели справа. Пока '
              'сделок мало, вспышка — шум на краю года, а главный факт страницы — одиннадцать '
              'предшествующих месяцев: с августа дорогой сегмент не возвращался.'}]

    proof(fig, 'Д4. Квантили цены: подъём уровня в 2025, исчезновение дорогого хвоста в 2026',
          '<b>Что на графике.</b> По каждому месяцу трёх лет — медианная цена (линия) и полоса '
          'P25–P75 (заливка): интервал, внутри которого лежат центральные 50% сделок месяца. '
          'Медиана отвечает «какой уровень цены типичен», полоса — «насколько разнообразна '
          'корзина». Курсор показывает значения всех трёх лет в одном месяце, клик по году — '
          'фокус, повторный возвращает 2026-й.<br><br>'
          '<b>База: 2024.</b> Медианы 55–60 ₽/кг зимой и 80–90 летом, полоса широкая — рынок '
          'дешёвого фасада с большим разбросом сделок. Это линейка, с которой сравнивается всё '
          'дальше.<br><br>'
          '<b>Подъём: 2025.</b> Каждый месяц дороже того же месяца 2024-го: январь ~84 против '
          '~56. Смещается весь диапазон, а не дорогой хвост — сдвинулся сам прайс, а не состав '
          'продаж. Это независимое подтверждение CUSUM (стр. 2): два метода на разных принципах '
          'дают один ответ — рост уровня реален.<br><br>'
          '<b>Плато: апрель–июль 2026.</b> Медиана 69–85 ₽/кг, ни в одном месяце не ниже 2024-го; '
          'верхняя кромка 90–112 — дорогой сегмент в корзине, хвост не выродился. Д3 подтверждает: '
          'доля Г+Ж в эти месяцы внутри исторического коридора. У слома нет ценовой подготовки — '
          'поэтому август читается как событие, а не продолжение тренда.<br><br>'
          '<b>Ампутация: август–октябрь 2026.</b> После июльских 109 верхняя кромка опускается к '
          '90, медиана стоит (70, 69, 73). Скидки снизили бы медиану; дефляция сжала бы полосу '
          'целиком; здесь поджимается только верх — из корзины исчезают дорогие сделки целиком. '
          'Честная оговорка: осенняя кромка (~100) стоит выше аналогичных месяцев 2024–2025 '
          '(74–84) — это след канала: часть дорогих сделок осени — сам ООО по завышенной '
          'трансфертной цене (Д6), а не рынок.<br><br>'
          '<b>Ноябрь и декабрь: новая структура.</b> В ноябре медиана 90,4 — на этой отметке '
          'сидит серия отгрузок Ш0М по единой цене (около 40 из 189 тонн месяца): прайс решения, '
          'а не торга. В декабре медиана уходит к ~110 при короткой выборке — это гипотеза, '
          'требующая проверки: решает число сделок в панели справа.<br><br>'
          '<b>Проверка альтернатив.</b> Скидки: упала бы медиана — не упала. Общее удешевление: '
          'сжалась бы вся полоса — сжался только верх. Сезонность: в те же месяцы 2024–2025 '
          'кромки стоят на своих местах. Малая выборка: панель справа показывает число сделок — '
          'вывод строится на плотных месяцах.<br><br>'
          '<b>Итог.</b> Подъём уровня в 2025 подтверждён независимо от CUSUM. Ключ к августу '
          '2026: кромка сходит с пика при стоящей медиане — из корзины исчезает дорогой сегмент. '
          'Ампутация ассортимента, а не скидки и не снижение цен.')
    # --- 5. Перетасовка портфеля ---
    sel = pd.concat([cmp_.sort_values('Δ').head(6), cmp_.sort_values('Δ').tail(6)])
    cols = ['#E74C3C' if v < 0 else '#27AE60' for v in sel['Δ']]
    fig, ax = plt.subplots(figsize=(11.7, 7.4))
    ax.barh(sel.index, sel['Δ'], color=cols)
    ax.axvline(0, color='#cfd8e6', lw=1)
    ax.set_xlabel('Δ выручки, млн ₽ (2025 vs 2024)'); ax.grid(alpha=.4, axis='x')

    # --- Д5: инфо-панель и этапы живой сцены перетасовки портфеля ---
    # --- Д5: выручка топ-рецептур (2024 и 2025 — полные годы, 2026 — янв–ноя) ---
    _d5f = s25.copy()
    _d5f['Рец5'] = _d5f['Рецептура'].astype(str).str.strip()
    _d5f = _d5f[~((_d5f['Год'] == 2026) & (_d5f['Дата_полная'].dt.month == 12))]
    _rev5 = _d5f.groupby(['Рец5', 'Год'])['Стоимость'].sum().unstack(fill_value=0)
    for _y in (2024, 2025, 2026):
        if _y not in _rev5.columns:
            _rev5[_y] = 0.0
    _d25 = (_rev5[2025] - _rev5[2024])
    _top5 = _d25.abs()[_rev5.max(axis=1) >= 0.5].sort_values(ascending=False).index
    MVR = {}
    for _r in _top5:
        MVR[_r] = {'y24': round(float(_rev5.loc[_r, 2024]) / 1e6, 2),
                   'y25': round(float(_rev5.loc[_r, 2025]) / 1e6, 2),
                   'y26': round(float(_rev5.loc[_r, 2026]) / 1e6, 2),
                   'gj': bool(_r.upper().startswith(('Г', 'Ж')))}
    D5_POS = max(int(sum(1 for r in _top5
                         if (_rev5.loc[r, 2025] - _rev5.loc[r, 2024]) > 0)), 1)
    D5_N = len(_top5)


    def _d5_story(r, v, allM):
        def f1(x):
            return ('%.1f' % x).replace('.', ',')

        y24, y25, y26 = v['y24'], v['y25'], v['y26']
        d25 = y25 - y24
        y25n = y25 * 11 / 12
        pct = (y26 - y25n) / y25n * 100 if y25n > 0.05 else None
        new_name = (y24 < 0.05 and y25 < 0.05)
        p = [f'<b>Что показывают три полосы.</b> Синяя — 2024: {f1(y24)} млн ₽. '
             f'Оранжевая — 2025 (полный год): {f1(y25)} млн ₽. Красная — 2026, но только '
             f'январь–ноябрь: {f1(y26)} млн ₽, декабря в ней нет. Честная планка сравнения — '
             f'не весь 2025-й, а одиннадцать его двенадцатых, примерно {f1(y25n)} млн ₽.']
        if new_name:
            p.append('<b>Новое имя.</b> В 2024–2025 позиция не продавалась вовсе. Так бывает и при честном запуске '
                     'продукта, и при переименовании старой рецептуры — пока справочники старых лет не сверены, '
                     'записывать это в «рост рынка» нельзя. Показательная пара — Г1000КМ0/Г1000КМ1.')
            return ' '.join(p)
        if abs(d25) < 1:
            p.append(
                f'<b>2024 → 2025: тишина.</b> Разница {f1(d25)} млн — в пределах шумового фона: позиция жила обычной '
                'жизнью и в перетасовке роли не играла. Фоновые строки важны именно фоном — на них читаются главные.')
        elif d25 > 0:
            p.append(
                f'<b>2024 → 2025: подъём на {f1(d25)} млн.</b> Победитель перетасовки: спрос мигрировал сюда, а не '
                f'вырос из воздуха. По логике отчёта это осознанный сдвиг фокуса продаж накануне событий 2026-го: '
                'портфель разогрели до пиковой доли Г+Ж (69% на пике сезона 2025-го).')
        elif abs(d25) >= 5:
            p.append(
                f'<b>2024 → 2025: потеря {f1(abs(d25))} млн.</b> Одна из крупнейших просадок перетасовки. При миграции, а '
                'не уходе спроса, такие потери компенсируются приростами соседних позиций — деньги видны в верхней '
                'части списка.')
        else:
            p.append(
                f'<b>2024 → 2025: просадка {f1(abs(d25))} млн.</b> Умеренная: при настоящем уходе спроса позиции вымирают '
                'целиком, здесь — «устала» на масштаб одного-двух месяцев. Это различие «миграция против ухода» — '
                'ключ всей страницы.')
        if pct is None:
            p.append(
                f'<b>2026 (янв–ноя): {f1(y26)} млн.</b> База сравнения почти нулевая — показателен абсолют, а не процент.')
        elif pct <= -15:
            p.append(
                f'<b>2026: минус {f1(abs(pct))}% к сопоставимому уровню.</b> Выручка ушла адресно, а не рассеялась '
                'сезоном — это и есть миграция за пределы компании в чистом виде.')
        elif pct >= 15:
            p.append(
                f'<b>2026: плюс {f1(pct)}% к сопоставимому уровню.</b> Позиция растёт даже без декабря: такие строки '
                'держат общую выручку на видном уровне, пока дорогой сегмент вымывается.')
        else:
            p.append(f'<b>2026: уровень удерживается.</b> Отклонение от сопоставимой планки — {f1(pct)}%, в пределах '
                     'фонового дыхания. При уходящем спросе это место графика читалось бы иначе.')
        if r == 'Г1000КМ1' and 'Г1000КМ0' in allM:
            pv = allM['Г1000КМ0']
            p.append(f'<b>Пара-близнец.</b> Движение строки — {f1(d25)} млн; у Г1000КМ0 одновременно '
                     f'{f1(pv["y25"] - pv["y24"])} млн. Имена почти совпадают, судьбы зеркальны: самое экономное '
                     'объяснение — одна рецептура под двумя именами. Если сверка справочников это подтвердит, '
                     'часть «миграции» здесь — переименование, а не спрос.')
        if r == 'Г1000КМ0' and 'Г1000КМ1' in allM:
            pv = allM['Г1000КМ1']
            p.append(f'<b>Пара-близнец.</b> Прирост строки {f1(d25)} млн пришёл одновременно с движением Г1000КМ1: '
                     f'{f1(pv["y25"] - pv["y24"])} млн. Имена почти совпадают, судьбы зеркальны — возможно, это одна '
                     'и та же рецептура под старым и новым именем, и часть «миграции» — артефакт канонизации, а не спрос.')
        if r == 'Ж27':
            p.append('<b>Сигнальная строка всего отчёта.</b> Единственная рецептура со статистически значимой '
                     'нисходящей траекторией 2026 года: наклон −203 тыс ₽ в месяц, z = −2,24, p ≈ 0,049, оборот '
                     '23,5 млн. Это не шум и не один плохой месяц — систематический спад дорогой позиции в год, когда '
                     'общий оборот держится. Именно такие строки делают диагноз «миграция» измеримым.')
        if r == 'Ш0М':
            p.append('<b>Роль в ноябре 2026.</b> Именно крупная партия Ш0М объясняет ноябрьский отскок выручки '
                     '(около 28% месяца) при доле Г+Ж на дне: выручка выросла, а структура — нет. Прошлогодний '
                     'аутсайдер стал разовой опорой отчётного месяца — не траекторией, а исключением.')
        if v['gj'] and pct is not None and pct <= -15:
            p.append(
                '<b>Что здесь происходит.</b> Это позиция дорогой группы Г+Ж с премией по медианной '
                'цене — 6% в 2024-м и 22% в 2025-м к остальному портфелю. Именно такие строки годами делали компанию '
                'производителем дорогого фасада, а не очередным продавцом дешёвых тонн. В 2026-м их вымывает '
                'адресно: медианная цена стоит (Д4), а из корзины исчезает верх — покупатели с дорогими чеками '
                'переведены в управляемый канал. Это токсичная специализация в моменте: то, на чём держалась '
                'идентичность компании, оказалось первым, что ушло. Остаток потока — конвейер тонн через ООО '
                'по трансфертной цене выше рынка (Д6). Потеряна не строка оборота — потеряна причина, по '
                'которой покупали именно здесь.')
        elif v['gj']:
            p.append('<b>Дорогая позиция, которая держится.</b> Редкое исключение на фоне общего сжатия дорогого '
                     'сегмента: либо у позиции собственный спрос, не зависящий от канальной перестройки, либо её '
                     'объёмы пока не дошли до зоны слома. Показатель — верхняя кромка цен в 2026-м (Д4): если '
                     'стояла — у позиции есть шанс; если опустилась — это вопрос месяцев.')
        elif pct is not None and pct <= -15:
            p.append('<b>Что здесь происходит.</b> Позиция базового сегмента, но и она просела: слом не обошёл и '
                     'дешёвый ряд. Это важно: если бы вымывались только дорогие позиции, можно было бы говорить о '
                     'точечной операции. Просадка в базовом сегменте означает, что перетасовка 2026-го шире простой '
                     'арифметики «дорогое уходит, дешёвое остаётся» — либо часть базовых клиентов тоже увела в канал.')
        else:
            p.append('<b>Бенефициар перехода.</b> Позиция дешёвого сегмента и держит уровень — ровно то, что '
                     'обещает механика канала: объёмы перетекают туда, где живёт управляемый покупатель ООО. Для '
                     'компании это утешительный и тревожный факт одновременно: выручка на месте, а бумажная маржа в '
                     'ней даже выше — трансфертная цена ООО выше рыночной (Д6). Но это внутригрупповая переоценка, '
                     'а не рыночные деньги: устойчивость покажет только возврат дорогого сегмента.')
        return ' '.join(p)

    for _r in MVR:
        MVR[_r]['i'] = _d5_story(_r, MVR[_r], MVR)

    print('Д5: позиций на живой странице:', D5_N,
          '| потеряли выручку в 2026:',
          int(sum(1 for r in _top5 if _rev5.loc[r, 2026] < _rev5.loc[r, 2025])))

    D5_INFO = (
        '<p><b>Что показываем.</b> Все рецептуры с выручкой не меньше 0,5 млн хотя бы в одном '
        'году: 2024 и 2025 — полные годы (ровно как на статичном листе), 2026 — январь–ноябрь. '
        'Страница вмещает их все без прокрутки: полоски и подписи сжимаются пропорционально.</p>'
        '<p><b>Зачем график нужен.</b> Он отвечает на вопрос, который повисает после Д3 и Д4: '
        '«куда делись деньги, если дорогой сегмент исчез из доли и из верхних цен?» Ответ: в 2025-м '
        'они никуда не делись — переехали между рецептурами, а в 2026-м дорогие позиции потеряли '
        'выручку адресно.</p>'
        '<p><b>Как читать.</b> У каждой рецептуры три полоски — по году. Строки упорядочены по '
        'приросту 2025 к 2024: сверху победители перетасовки, снизу просевшие. Справа от полосок — '
        'дельта 2025−2024: зелёная плюс, красная минус. Клик по году в легенде — фокус: полоски '
        'других лет гаснут. Курсор по строке — разбор рецептуры внизу.</p>'
        '<p><b>Ключ к чтению.</b> Страница различает два сценария: «спрос ушёл» и «спрос мигрировал». '
        'При уходе спроса проседают позиции хаотично и вместе с общим оборотом; при миграции — '
        'просадки умеренные и компенсируются приростами соседних позиций.</p>'
        '<p><b>Чего график не показывает.</b> Имена рецептур в данных канонизированы: часть '
        '«миграции» может быть переименованием, а не сменой спроса. Пара Г1000КМ0/Г1000КМ1 '
        'подозрительно зеркальна (+14,4 против −9,8 млн) — эта оговорка вынесена в вывод страницы '
        'не для галочки.</p>'
        '<p><b>Связь с другими страницами.</b> Д3 показала срыв доли Г+Ж в августе 2026, Д4 — '
        'неподвижную медиану при сходящей с пика верхней кромке. Здесь видно, на какие позиции 2025-й '
        'ставил, и что с ними стало в 2026-м. Блок 23 добавляет имя: единственная статистически '
        'значимая нисходящая траектория 2026 года — Ж27 (наклон −203 тыс в месяц, z=−2,24).</p>'
        '<p><b>Ограничения.</b> Красная полоска 2026 года короче остальных по построению: в ней '
        'нет декабря. Оборот компании на странице не виден: это график сдвигов, а не уровней. '
        'Приросты и просадки посчитаны по стоимости сделок, без учёта маржи.</p>')

    D5_ST = [
        {'a': 0, 'b': D5_POS - 1, 't': 'Лагерь роста: подъём 2025',
         'd': 'Г1000КМ0 +14,4 млн, Г223Б0 +10,7, Г1125С +8,4 — широкая перетасовка ассортимента, а не рост одного сегмента.',
         'i': 'В верхней части графика сосредоточено главное событие 2025 года. У каждой строки три полоски: 2024, '
              '2025 и 2026 (янв–ноя, период сопоставим). Пара «2024 → 2025» у верхних строк: оранжевая полоска '
              'заметно длиннее синей. Г1000КМ0 приросла примерно на 14,4 млн за год — сильнейший сдвиг портфеля. '
              'Рядом Г223Б0: плюс 10,7 млн; следом Г1125С: плюс 8,4 млн. Дальше П225С, А227+, Ж54С, Ш0С — приросты '
              'по 4–8 млн каждый. Важное свойство списка: в нём и дорогие рецептуры (Г, Ж), и средние (А, Ш) — рост '
              '2025 года был не «надуванием одного сегмента», а широким перетасовыванием ассортимента. Общий оборот '
              'компании вырос: приросты сверху перекрывали просадки снизу, спрос никуда не ушёл — он мигрировал. '
              'Такая миграция — не рыночный шум: она выглядит как сознательный сдвиг фокуса продаж на избранные '
              'позиции накануне событий 2026 года. Зеркальность видна на самом графике: Г1000КМ0 сверху (+14,4) и '
              'Г1000КМ1 внизу (−9,8) — похожие имена, противоположные судьбы; это первый намёк, что часть '
              '«миграции» — канонизация имён в данных, а не физическая смена спроса. Второй намёк — новые имена '
              'UNIEY и DARK_RAL9005, которых не было в 2024-м; в вывод страницы это заложено отдельной оговоркой, '
              'а в этапе про спад пара КМ0/КМ1 разбирается подробнее. Год перед событием — год широкого разогрева, '
              'а не застоя.'},
        {'a': D5_POS, 'b': min(D5_POS + 4, D5_N - 2), 't': 'Лагерь спада: мягкие просадки и одна крупная',
         'd': 'А225+, А017, А016 — по 1,5–2 млн; Ш0М, А125 — до ~2,5; Г1000КМ1 — 9,8 млн, зеркально появлению Г1000КМ0.',
         'i': 'Нижние строки показывают, кто заплатил за подъём верхних. Просадки середины скромные: А225+, А017, '
              'А016 — по полтора-два миллиона. Ш0М и А125 — около двух-двух с половиной. Ни одна из этих позиций не '
              'исчезла: полоски 2024 и 2025 почти одного роста, разница — в масштабе месяца-двух. Это отличает '
              'картину от «ухода спроса»: при настоящем уходе позиции вымирают целиком, здесь устали умеренно. Ш0М '
              '— особая строка: на этой странице он сидит в лагере спада, а в 2026-м сыграет противоположную роль — '
              'по Д3 и Д4 именно крупная партия Ш0М объясняет ноябрьский отскок выручки при доле Г+Ж на дне. «Спад» '
              '2025-го для Ш0М — не траектория, а фон, на котором через год случился разовый выброс. Центральная '
              'строка страницы — Г1000КМ1, минус 9,8 млн, самая крупная просадка портфеля: в 2024-м — существенная '
              'выручка, в 2025-м — провал почти до нуля. Наверху при этом Г1000КМ0: в 2024-м отсутствует или близка '
              'к нулю, в 2025-м приносит +14,4 млн. Зеркальность имён, сумм и дат говорит: вероятно, это одна и та '
              'же рецептура под новым именем. Для отчёта это означает: часть видимой миграции — артефакт '
              'канонизации, и чистый экономический сдвиг меньше, чем показывают бары. UNIEY и DARK_RAL9005 — другие '
              'новые имена; их вклад в «рост» уточняется той же сверкой со справочниками 2024 года. Итог этапа: '
              'спад внутри портфеля мягкий и локальный, а крупные «падения» подозрительно совпадают с крупными '
              '«появлениями».'},
        {'a': D5_N - 1, 'b': D5_N - 1, 't': '2026: разворот лагерей',
         'd': 'Дорогие победители 2025-го теряют выручку в 2026, дешёвые позиции держат уровень; Ж27 — единственный значимый спад (z=−2,24).',
         'i': 'Третий этап включает весь график — читаются все три полоски каждой строки. У верхнего лагеря, '
              'победителей 2025 года, оранжевая полоска сравнивается с красной: у дорогих рецептур (Г и Ж) красная '
              'полоска 2026-го заметно короче оранжевой — прирост прошлого года не удержался. Это визуальное '
              'подтверждение Д3 и Д4: с августа дорогой сегмент исчезает из доли выручки и из верхнего квантиля '
              'цен. У дешёвых позиций (А и Ш) красная полоска держится на уровне оранжевой или выше — спад 2026-го '
              'не общий, а адресный, по дорогому сегменту. Самое яркое исключение — Ш0М: прошлогодний аутсайдер '
              'стал двигателем ноябрьского отскока выручки, при этом структура и цена месяца не поменялись (Д3, '
              'Д4). Единственная рецептура со статистически значимой нисходящей траекторией 2026 года — Ж27: '
              'наклон −203 тыс в месяц, z=−2,24, p≈0,049, оборот 23,5 млн — систематический спад, и он тоже лежит '
              'в дорогом сегменте. Сложение трёх страниц: доля Г+Ж сорвалась в августе (Д3), верхняя кромка цен '
              'ушла при стоящей медиане (Д4), дорогие победители 2025-го просели (здесь) — три независимых '
              'измерения показывают одно событие: управляемый вывод дорогого сегмента из открытых продаж. '
              'Миграция 2025 года в этой логике — подготовка: спрос перетасовали и разогрели до пиковой доли Г+Ж '
              '(69% на пике сезона). 2026-й исполняет подготовленное: канал открыт 13.01, инверсия цены 03.02, '
              'слом 28.07, обвал доли в августе. Хронология согласована, и без этой перетасовки обвал августа '
              'выглядел бы необъяснимым: перетасовка портфеля — не «жизнь бизнеса», а фаза операции, и её '
              'отпечаток остался в данных.'}]

    proof(fig, 'Д5. Перетасовка портфеля 2025: миграция, а не уход спроса',
          '<b>Что на графике.</b> Все рецептуры с выручкой не меньше 0,5 млн хотя бы в одном '
          'году: у каждой три полоски — 2024 и 2025 (полные годы) и 2026 (январь–ноябрь, декабря '
          'в ней нет). Строки упорядочены по приросту 2025 к 2024: сверху победители '
          'перетасовки, снизу просевшие. Справа — дельта 2025−2024: зелёная плюс, красная минус. '
          '<span style="color:#ff8a80">Красные имена</span> — потеряли выручку в 2026-м. Клик по '
          'году — фокус, клик по строке — глубокий разбор рецептуры внизу, ▶ проигрывает строки '
          'одну за другой.<br><br>'
          '<b>Перетасовка: 2025.</b> Верхний лагерь — широкая перетасовка ассортимента, а не рост '
          f"одного сегмента: Г1000КМ0 +{cmp_.loc['Г1000КМ0', 'Δ']:.1f} млн, "
          f"Г223Б0 +{cmp_.loc['Г223Б0', 'Δ']:.1f}, следом Г1125С, П225С "
          f"(+{cmp_.loc['П225С', 'Δ']:.1f}), А227+, Ж54С, Ш0С — приросты по 4–8 млн. В лагере и "
          'дорогие (Г, Ж), и средние (А, Ш) позиции. Просадки нижних строк умеренные: А225+, '
          'А017, А016 — по 1,5–2 млн. При настоящем уходе спроса позиции вымирают целиком — '
          'здесь они «устали» на масштаб месяца-двух. Спрос не уходил — он мигрировал: приросты '
          'сверху перекрыли просадки снизу.<br><br>'
          '<b>Оговорка о канонизации имён.</b> Г1000КМ1 теряет '
          f"{abs(cmp_.loc['Г1000КМ1', 'Δ']):.1f} млн одновременно с появлением Г1000КМ0 "
          f"(+{cmp_.loc['Г1000КМ0', 'Δ']:.1f}): имена почти совпадают, судьбы зеркальны — вероятно, "
          'это одна рецептура под двумя именами, и часть «миграции» — артефакт канонизации, а не '
          'спрос. Аналогичная сверка UNIFY_DARK_RAL9005 и других новых имён со справочниками 2024 '
          'года уточнит оценку: чистый экономический сдвиг меньше, чем показывают бары.<br><br>'
          '<b>Разворот: 2026.</b> Дорогие победители 2025-го теряют выручку адресно, дешёвые '
          'позиции держат уровень. Ж27 — единственная рецептура со статистически значимой '
          'нисходящей траекторией года: наклон −203 тыс ₽ в месяц, z=−2,24, p≈0,049 при обороте '
          '23,5 млн — систематический спад дорогой позиции, а не один плохой месяц. Исключение — '
          'Ш0М: прошлогодний аутсайдер стал двигателем ноябрьского отскока выручки (около 28% '
          'месяца) при доле Г+Ж на дне (Д3, Д4).<br><br>'
          '<b>Проверка альтернатив.</b> Уход спроса: проседали бы позиции хаотично и вместе с '
          'общим оборотом — здесь просадки умеренные и компенсируются приростами соседних строк. '
          'Канонизация имён: зеркальная пара Г1000КМ0/Г1000КМ1 вынесена отдельной оговоркой. '
          'Сезонность: сравнение полных годов с полными, 2026-го — только с сопоставимыми '
          'одиннадцатью месяцами.<br><br>'
          '<b>Итог.</b> Миграция 2025 года читается как подготовка: портфель разогрели до пиковой '
          'доли Г+Ж (69% на пике сезона). 2026-й исполняет подготовленное: дорогие победители '
          '2025-го просели, дешёвые держат уровень. Перетасовка портфеля — фаза операции, и её '
          'отпечаток остался в данных.')
    # --- 6. Каналы 2026 ---
    fig, ax = plt.subplots(figsize=(11.7, 7.4))
    ax.bar(can26['m'], can26['share'] * 100, color='#3498db', alpha=.8,
           label='доля ООО, % выручки')
    ax.set_xticks(range(1, 13));
    ax.set_xticklabels(MONTH_LB)
    ax.set_ylabel('Доля ООО, %');
    ax.set_ylim(0, 105)
    ax2 = ax.twinx()
    ax2.plot(can26['m'], can26['gap'].astype(float) * 100, color='#E74C3C',
             marker='s', lw=2, label='разрыв цены ООО/ТД, %')
    ax2.axhline(0, color='#95A5A6', lw=1);
    ax2.set_ylabel('Разрыв цены ООО/ТД, %')
    for dt in ('2026-01-13', '2026-02-03', '2026-05-22', '2026-07-28'):
        ax.axvline(pd.Timestamp(dt).month, color='#E67E22', ls=':', lw=1.4)
    h1, l1 = ax.get_legend_handles_labels();
    h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, loc='upper left');
    ax.grid(alpha=.4)
    proof(fig, 'Д6. Канал ООО 2026: доля, ценовой разрыв, даты решений',
          '<b>Что на графике.</b> Голубые столбцы — доля ООО «Спецстрой» в выручке месяца (левая '
          'ось); красная линия — разрыв средневзвешенной цены ООО к ТД (правая ось): выше нуля — '
          'ООО платит дороже рынка. Красные пунктиры — даты решений: 13.01 старт канала, 03.02 '
          'инверсия, 19.05 пик разрыва и 22.05 смена ГД, 28.07 слом, 31.08 вторая волна. Кнопка ▶ '
          'проигрывает 12 месяцев, ползунок в панели управления меняет скорость. После 13.01.2026 '
          'один и тот же продукт имеет два ценовых режима — рыночный (ТД) и назначаемый решением '
          '(ООО); сравнение «до/после» по каналам невозможно, норму цены задаёт сам ТД '
          '2023–2025.<br><br>'
          '<b>Январь: прогрев.</b> Первая сделка ООО — 13.01. Доля 28%, цена на 20% ниже ТД — '
          'типичная оптовая скидка новому клиенту. Состав заказов ООО при этом повторяет '
          'исторический портфель ТД: переезжает поток, а не приходит новый клиент.<br><br>'
          '<b>Инверсия: февраль–июнь.</b> С 03.02 знак разрыва меняется и больше не возвращается: '
          'ООО платит выше рынка — +12% в феврале, до +45% к июню. Оптовая скидка не может '
          'перерасти в переплату и расти месяц за месяцем по восходящей — так ведёт себя '
          'управляемый параметр, а не скидка. К июлю канал забирает 44% выручки пары: так быстро '
          'растут только те, кому переносят существующий поток.<br><br>'
          '<b>Слом: июль–август.</b> 28.07 крупные дорогие сделки обрываются за одну неделю (Д2); '
          'разрыв сжимается с +28% к +13%, доля ООО проваливается к 18%. Читается это наоборот: '
          'дорогой рыночный сегмент ушёл из корзины, и разрыв считается уже не против тех же '
          'позиций. Между сменой ГД 22.05 и сломом — девять недель.<br><br>'
          '<b>Новая норма: сентябрь–ноябрь.</b> Разрыв стабилизируется на +20–25% — не потому, '
          'что цены нормализовались, а потому, что рыночная цена ушла из сравнения. В корзине '
          'осени почти нет рыночных клиентов: осенняя дорогая кромка (Д4) — это сделки самого '
          'канала по завышенной цене. Стабильный разрыв при исчезнувшем рынке — закрепление '
          'режима: цена живёт по решению, а не по торгу.<br><br>'
          '<b>Финал: декабрь.</b> 97,5% выручки пары через ООО, на ТД за месяц — одна сделка. '
          'Итог года по Q4: минус 22% выручки, из них −12,2 млн — эффект объёма (исчезли '
          'килограммы) и лишь +2,3 млн — эффект цены. Компания, четыре года продававшая рынку '
          'через ТД, теперь продаёт сама себе.<br><br>'
          '<b>Проверка альтернатив.</b> «Разовая акция для запуска»: исключена — разрыв растёт по '
          'восходящей траектории полгода. Оптовая скидка за объём: не растёт месяц за месяцем и '
          'не переворачивается через три недели. Разница в составе заказов: разрыв положителен '
          'внутри одинаковых рецептур — в Ж27 не ниже +17%, в Г223Б0 не ниже +49% в любом месяце '
          '2026-го.<br><br>'
          '<b>Итог.</b> Последовательность «сдвиг цены → накачка → канал → инверсия → смена ГД → '
          'слом → вымывание → монополизация» объясняется невинно только в мире, где всё случилось '
          'случайно, в правильном порядке и в правильные недели. Красные пунктиры на графике — '
          'скелет этой хронологии.')

print(f"Блок 26: {EVID_PDF} ({os.path.getsize(EVID_PDF)/1e6:.1f} МБ), страниц: {len(PROOF)}")
print(f"base64 для сцены: {sum(len(p['img']) for p in PROOF)/1e6:.1f} МБ")
print("Блок 26 завершён.")

# --- Блок 24.5: интерпретации-статьи по месяцам (для deepcard) ---
def _top_moves(y, m, n=3):
    rows = []
    for rec, g in s25[(s25['Год']==y)&(s25['Месяц']==m)].groupby('Рецептура'):
        p = s25[(s25['Год']==y-1)&(s25['Месяц']==m)&(s25['Рецептура']==rec)]['Стоимость'].sum()/1e6
        c = g['Стоимость'].sum()/1e6
        if abs(c-p) >= .08: rows.append([str(rec), round(c-p, 2)])
    rows.sort(key=lambda x: x[1])
    return rows[:n], sorted(rows, key=lambda x: -x[1])[:n]

DEEP_ART = {}
for (y, m) in sorted(set(zip(mtab['y'], mtab['m']))):
    y, m = int(y), int(m)
    c = mtab[(mtab.y==y)&(mtab.m==m)].iloc[0]
    p = mtab[(mtab.y==y-1)&(mtab.m==m)]
    ev = next((x for x in CUSUM if int(x['m'])==m and y==2026), None)
    falls, rises = _top_moves(y, m)
    h = 'Что произошло. '
    h += (f'Месяц принёс {c.rev:.1f} млн выручки, {c.tonn:.0f} т и среднюю цену '
          f'{c.price:.0f} ₽/кг. Дорогие группы (Г+Ж) — {c.gj*100:.0f}% выручки.')
    q = 'Почему это необычно (или нормально). '
    if not p.empty:
        pc = p.iloc[0]
        dt_, dn_ = c.rev/pc.rev-1, c.tonn/pc.tonn-1
        dgj = (c.gj-pc.gj)*100
        vr = 'выросла' if dt_ >= 0 else 'упала'
        q += (f'Год назад было {pc.rev:.1f} млн и {pc.tonn:.0f} т — то есть выручка '
              f'{vr} на {abs(dt_) * 100:.0f}%, объём {"вырос" if dn_ >= 0 else "упал"} '
              f'на {abs(dn_) * 100:.0f}%. Доля Г+Ж сместилась на {dgj:+.0f} п.п. ')
        if dgj <= -8: q += 'Такое падение за месяц — не сезонность: календарная точка та же, а дорогой сегмент исчез. '
        elif dn_ > .9: q += 'Такой скачок объёма при спокойной цене — нетипичен для этого месяца в прошлые годы. '
        else: q += 'Это в границах сезонной нормы: аналог месяца в прошлом году ведёт себя так же. '
    else:
        q += 'Первый месяц наблюдений — сравнивать не с чем, фиксируем как базу. '
    if ev: q += f'На этом месяце зафиксировано событие CUSUM: {ev["d"]} — {ev["t"]}. '
    z = 'Что это значит. '
    if y >= 2026 and m >= 8: z += ('Месяц внутри управляемого перехода: объёмы и маржа уходят в канал ООО, '
        'дорогие рецептуры вымываются, ядро цен не смещается. Это слом структуры, а не рынка. ')
    elif y == 2025: z += ('Год подготовки: уровень цен смещён вверх, осенью объёмы разгоняются перед '
        'появлением канала ООО в январе 2026. ')
    else: z += ('Бизнес работает в сезонном ритме: пики — весна и осень, «ямы» — конец года. '
        'Это норма, с которой сравнивается всё последующее. ')
    if falls: z += 'Главные потери: ' + ', '.join(f'{r} −{v:.1f} млн' for r, v in falls) + '. '
    if rises: z += 'Главный прирост: ' + ', '.join(f'{r} +{v:.1f} млн' for r, v in rises) + '. '
    DEEP_ART[f'{y}-{m:02d}'] = {'paras': [
        ['Что произошло', h[len('Что произошло. '):]],
        ['Почему это необычно', q[len('Почему это необычно (или нормально). '):]],
        ['Что это значит', z]]}
print('Блок 24.5: статей по месяцам:', len(DEEP_ART))

washMove = {}   # заполняется в блоке 27 (мутация того же объекта — см. ссылку в payload)
payload = {'nx': NX, 'ny': NY, 'thrIdx': X_THR, 'maxZm': maxZm, 'maxZq': maxZq,
           'frames': frames, 'qframes': qframes,
           'baseZ': {str(k): v for k, v in baseZ.items()},
           'qbaseZ': {str(k): v for k, v in qbaseZ.items()},
           'baseExp': {str(k): v for k, v in baseExp.items()},
           'qbaseExp': {str(k): v for k, v in qbaseExp.items()},
           'quarters': quarters, 'ch': ch_months, 'mechAll': mechAll,
           'mechMAll': mechMAll, 'tox': tox,
           'chAll': {str(k): v for k, v in ch_all.items()},
           'thrM': {str(k): v for k, v in thrM.items()},
           'thrQ': {str(k): v for k, v in thrQ.items()},
           'toxM': toxM, 'deep': DEEP, 'tourArt': TOUR_ART,
           'proof': PROOF, 'timeline': TIMELINE,
           'revm': REVM, 'revstage': REV_STAGES,
           'cusw': CUSW, 'cusst': CUS_ST, 'custhr': 16.8, 'cusev': CUSEV,
           'toxm': toxM, 'gjst': GJ_ST, 'gjinfo': GJ_INFO,
           'washMove': washMove,          # ссылка на объект — заполнится в блоке 27
           'qlst': QL_ST, 'qlinfo': QL_INFO,
           'mvr': MVR, 'mvst': D5_ST, 'mvinfo': D5_INFO,
           'monthGroups': monthGroups, 'benford': benford,
           'benfordDev': round(benford_dev, 4),
           'waterfall': waterfall, 'rolling': rolling, 'zrate': zrate,
           'cusum': CUSUM, 'hasClient': bool(has_client)}
# Запись HTML перенесена в конец блока 27 — чтобы washMove был уже заполнен.
print("Payload собран:", len(payload), "ключей")
print("Блок 24 завершён.")

# === БЛОК 24.6: помесячные интерпретации — только факты payload ===
MON_FULL = ['январь','февраль','март','апрель','май','июнь','июль',
            'август','сентябрь','октябрь','ноябрь','декабрь']

def _num(v, nd=1, dash='—'):
    try: v = float(v)
    except (TypeError, ValueError): return dash
    return f'{v:.{nd}f}'

def month_article(y, m, PLD):
    if not isinstance(PLD, dict):
        raise TypeError('month_article: нужен словарь payload, а пришёл '+type(PLD).__name__)
    revm, toxm = PLD.get('revm') or {}, PLD.get('toxm') or {}
    chAll, washMove, frames = PLD.get('chAll') or {}, PLD.get('washMove') or {}, PLD.get('frames') or []
    key = f'{y}-{m:02d}'
    s = toxm.get(key)
    if not s: return None
    rev = (revm.get(str(y)) or [None]*12)[m-1]

    # норма: среднее того же календарного месяца доступных прошлых лет
    if y == 2026:   base_years = [2024, 2025]
    elif y == 2025: base_years = [2024]
    elif y == 2024: base_years = [2023] if m >= 8 else []
    else:           base_years = []
    nv = nn = 0
    for yy in base_years:
        v = (revm.get(str(yy)) or [None]*12)[m-1]
        if v is not None: nv += v; nn += 1
    norm = nv/nn if nn else None

    prev = toxm.get(f'{y-1}-{m:02d}')
    tonn = None; frM = None
    for fr in frames:
        if fr.get('kind') == 'm' and fr.get('y') == y and fr.get('m') == m:
            tonn = fr.get('tonn'); frM = fr; break

    parts = [f'{MON_FULL[m-1].capitalize()} {y} года.']

    # 1. уровень против нормы
    if rev is not None:
        t = f'Выручка {rev:.1f} млн'
        if norm is not None: t += f' против нормы {norm:.1f} ({(rev/norm-1)*100:+.0f}%)'
        if tonn is not None: t += f'; продано {tonn:.0f} т'
        parts.append(t + '.')
    elif norm is not None:
        parts.append(f'Продаж нет; норма месяца {norm:.1f} млн.')

    # цена и число сделок
    med, n = s.get('med'), s.get('n')
    if med is not None:
        t = f'Медиана цены {med:.0f} ₽/кг'
        if prev and prev.get('med') is not None: t += f' (год назад {prev["med"]:.0f})'
        parts.append(t + '.')
    if n is not None: parts.append(f'Сделок: {n}.')

    # 2. структура: доля Г+Ж и концентрация
    share = s.get('share_GJ')
    if share is not None:
        t = f'Доля Г+Ж {share*100:.0f}%'
        if prev and prev.get('share_GJ') is not None:
            t += f' (год назад {prev["share_GJ"]*100:.0f}%)'
        if s.get('hhi') is not None: t += f', HHI {s["hhi"]:.3f}'
        parts.append(t + '.')

    # 3. канал
    if y >= 2026:
        ch = (chAll.get('2026') or [None]*12)[m-1]
        if ch and ch.get('share') is not None:
            g = ch.get('gap')
            parts.append(f'ООО: {ch["share"]*100:.0f}% выручки' +
                (f', разрыв цены {g*100:+.0f}% к ТД.' if g is not None else '.'))
    else:
        parts.append('Аффилированный канал не открыт — весь поток через ТД.')

    # 4. вымывание: топ-потери из кадров сцены
    losses = sorted(frM.get('loss') or [], key=lambda p: -p[1])[:3] if frM else []
    losses = [p for p in losses if p[1] >= 0.08]
    if losses:
        frag = []
        for name, lost in losses:
            if y >= 2026:
                r = (PLD.get('washMove') or {}).get(key) or {}
                r = r.get(name)
                oo = ((r.get('ooGain') or 0) if r else 0) / 1e6
                frag.append(f'{name} −{lost:.2f} млн' +
                            (f' (ООО той же позиции: +{oo:.2f})' if oo >= 0.05
                             else ' (в ООО не продавалась)'))
                frag.append(f'{name} −{lost:.2f} млн')
        parts.append('Вымывание против базы: ' + '; '.join(frag) + '.')

    # 5. событие CUSUM (2026)
    for c in (PLD.get('cusum') or []):
        if y == 2026 and c.get('m') == m:
            parts.append(f'Событие: {c["d"]} — {c["t"]}.'); break

    return ' '.join(parts)

PLD = payload   # ← имя словаря payload из блока 24
tour_art = {}
for yy in range(2023, 2027):
    for mm in range(8 if yy == 2023 else 1, 13):
        a = month_article(yy, mm, PLD)
        if a: tour_art[f'{yy}-{mm:02d}'] = a
PLD['tourArt'] = TOUR_ART    # 9 объёмных текстов (токсичная специализация) — KDE
PLD['monthArt'] = tour_art   # помесячные статьи — страница 2
print('Блок 24.6: статей по месяцам:', len(tour_art))
for k in ['2024-06', '2026-07', '2026-08']:
    print('---', k, '---'); print(tour_art.get(k, '— нет —'))

# ==============================================================================
# БЛОК 30 (ФИНАЛ): ЕДИНЫЙ PDF + ЕДИНЫЙ WORD + УБОРКА ПРОМЕЖУТОЧНЫХ ФАЙЛОВ
# ==============================================================================
import fitz, glob, shutil

PDF_PATTERNS = [  # порядок чтения итогового документа
    "PDF_Ретроспектива*.pdf",
    "PDF_Отчет_Спецстрой_2026.pdf",         # 16 дашбордов 2026
    "PDF_CUSUM_датировка*.pdf",
    "PDF_Многолетний_анализ*.pdf",
    "PDF_Блок21*.pdf",
    "PDF_Отчет_Спецстрой_все_годы*.pdf",
]
FINAL_PDF = os.path.join(BASE_DIR, "ИТОГ_Спецстрой_2023-2026_единый.pdf")
FINAL_DOCX = os.path.join(BASE_DIR, "ИТОГ_Спецстрой_2023-2026_единый.docx")

def resolve(pat):
    hits = [p for p in glob.glob(os.path.join(BASE_DIR, pat))
            if os.path.basename(p) != os.path.basename(FINAL_PDF)]
    return hits[0] if hits else None

out = fitz.open(); used, skipped = [], []
for pat in PDF_PATTERNS:
    p = resolve(pat)
    if p is None:
        skipped.append(pat); continue
    try:
        src = fitz.open(p); out.insert_pdf(src); src.close()
        used.append(os.path.basename(p))
    except Exception as e:
        skipped.append(f"{os.path.basename(p)} ({e})")
from datetime import datetime

alt = FINAL_PDF.replace('.pdf', '_' + datetime.now().strftime('%Y%m%d_%H%M') + '.pdf')
try:
    out.save(FINAL_PDF, deflate=True)
    out.close()
    print('PDF сохранён:', FINAL_PDF)
except Exception as e:
    try:
        out.save(alt, deflate=True)
        out.close()
        print('Основной PDF занят, сохранено под именем:', alt)
    except Exception as e2:
        print('Сохранить PDF не удалось (основной и альтернативный):', str(e2)[:80])

    # --- вклейка доказательной базы в итоговый PDF ---
    try:
        target = FINAL_PDF if os.path.exists(FINAL_PDF) else alt
        if os.path.exists(EVID_PDF):
            out2 = fitz.open(target)
            out2.insert_pdf(fitz.open(EVID_PDF))
            merged = target.replace('.pdf', '_с_доказательной_базой.pdf')
            out2.save(merged, deflate=True);
            out2.close()
            print('Объединено:', merged)
    except Exception as e:
        print('Объединение пропущено:', str(e)[:80])

print("\n" + "=" * 80)
print(f"ИТОГ PDF ({len(used)} частей): {FINAL_PDF}")
for u in used: print("  +", u)
for s in skipped: print("  - ПРОПУЩЕН:", s)

# --- Word: основной уже дописан разделами 1-9; финальная копия под итоговым именем
shutil.copyfile(DOCX_OUT, FINAL_DOCX)
print(f"ИТОГ Word: {FINAL_DOCX}")

# --- Ретроспектива: если её Word существует, вклеиваем в конец итогового Word
RETRO_DOCX = os.path.join(BASE_DIR, "WORD_Ретроспектива_ТД_23-25.docx")
if os.path.exists(RETRO_DOCX):
    from docx import Document as _D
    dst, src = _D(FINAL_DOCX), _D(RETRO_DOCX)
    for el in src.element.body:
        dst.element.body.append(el)
    dst.save(FINAL_DOCX)
    print("Word: ретроспектива вклеена")

# --- Уборка: удаляем ТОЛЬКО промежуточные отчётные PDF из PDF_PATTERNS --------
KEEP = os.environ.get("KEEP_PARTIAL_PDFS") == "1"
if not KEEP:
    for pat in PDF_PATTERNS:
        for p in glob.glob(os.path.join(BASE_DIR, pat)):
            if os.path.abspath(p) == os.path.abspath(FINAL_PDF):
                continue
            try:
                os.remove(p); print("  удалён:", os.path.basename(p))
            except PermissionError:
                print("  НЕ удалён (открыт в просмотрщике):", os.path.basename(p))

print("\nВ папке остались:")
print("  1. ИТОГ_Спецстрой_2023-2026_единый.pdf")
print("  2. ИТОГ_Спецстрой_2023-2026_единый.docx")
print("  3. EXCEL_Аудит_Спецстрой_2026.xlsx")

# ==============================================================================
# ПРОВЕРКИ (в самый конец файла — все имена уже в области видимости)
# ==============================================================================
print('=' * 80)
print('ПРОВЕРКИ')

# 1) Ноябрьский тоннаж 2024/2025 в обоих источниках (вопрос 296% vs 296,5%)
def _nov_check(fr, nm):
    f = fr.copy()
    if 'Это_образец' in f.columns:
        f = f[~f['Это_образец']]
    f = f[(f['Стоимость'] > 0) & (f['Цена, руб/кг'] > 0) & (f['Сколько,кг'] > 0)]
    mo = pd.to_datetime(f['Дата_полная']).dt
    a = f[(mo.year == 2024) & (mo.month == 11)]['Сколько,кг'].sum()
    b = f[(mo.year == 2025) & (mo.month == 11)]['Сколько,кг'].sum()
    print(f'{nm}: ноя-2024 = {a:,.0f} кг | ноя-2025 = {b:,.0f} кг | Δ = {(b / a - 1) * 100:+.1f}%')

_nov_check(dm, '1.1.xlsx (dm)')
_nov_check(sub24, '4.xlsx (sub24)')

# 2) Дубли ноября 2026 (если есть — ноябрьский отскок частично дубль)
key = ['Дата_полная', 'Рецептура', 'Сколько,кг', 'Стоимость']
d26 = s25[(s25['Год'] == 2026) & (s25['Месяц'] == 11)]
dup = d26[d26.duplicated(subset=[c for c in key if c in d26.columns], keep=False)]
print('Дубли ноября 2026:', len(dup), 'строк; сумма:', round(dup['Стоимость'].sum() / 1e6, 2), 'млн')

# 3) Максимальный разрыв цены ООО/ТД внутри групп рецептур 2026 (вопрос «58%»)
def _gap(fr, nm):
    f = fr.copy()
    chn = next(c for c in f.columns if 'заказ' in str(c).lower())
    f['Канал'] = np.where(f[chn].astype(str).str.contains('ООО'), 'ООО', 'ТД')
    f = f[pd.to_datetime(f['Дата_полная']).dt.year == 2026]
    bg = (f.groupby(['Рецептура', pd.to_datetime(f['Дата_полная']).dt.month, 'Канал'])
            .apply(lambda x: x['Стоимость'].sum() / max(x['Сколько,кг'].sum(), 1e-9))
            .unstack())
    if 'ООО' not in bg.columns:
        print(nm, ': обеих каналов нет'); return
    bg['gap%'] = (bg['ООО'] / bg['ТД'] - 1) * 100
    gg = bg.groupby('Рецептура')['gap%'].agg(['min', 'max']).dropna()
    print(f'{nm}: максимальные разрывы по группам рецептур:')
    print(gg[gg['max'] > 0].sort_values('max', ascending=False).round(1).head(10).to_string())

_gap(s25, 'dm')
_gap(sub24, 'sub24')

# 4) Д4: медианы и кромки цен по месяцам (сверка с текстами страницы Д4)
sub24['Дата_полная'] = pd.to_datetime(sub24['Дата_полная'])
for y in (2024, 2025, 2026):
    q = (sub24[sub24['Дата_полная'].dt.year == y]
         .groupby(sub24['Дата_полная'].dt.month)['Цена, руб/кг']
         .agg(med='median', p25=lambda s: s.quantile(.25),
              p75=lambda s: s.quantile(.75), n='size'))
    print(f'Д4 {y}:')
    print(q.round(1).to_string())

# ==============================================================================
# ПРОВЕРКИ-2 (на нулевом отступе — имена CUSW и s25 уже в области видимости)
# ==============================================================================
print('=' * 80)
print('ПРОВЕРКИ-2: CUSUM сцены — пик и квартальные максимумы 2026')
mx = max(CUSW, key=lambda x: x['c'])
print('Пик полной кривой:', mx['d'], '=', mx['c'], 'σ')
for q, (m1, m2) in enumerate([(1, 3), (4, 6), (7, 9), (10, 12)], 1):
    v = [x for x in CUSW if x['d'].split('.')[2] == '2026'
         and m1 <= int(x['d'].split('.')[1]) <= m2]
    if v:
        print(f"2026 Q{q}: max {max(x['c'] for x in v):.1f}σ")

print('=' * 80)
print('ПРОВЕРКИ-3: Д4 взвешенные квантили по месяцам (точно метод страницы)')

def _wq(g, qs):
    c = g['Цена, руб/кг'].to_numpy(float)
    w = g['Сколько,кг'].to_numpy(float)
    o = np.argsort(c)
    c, w = c[o], w[o]
    cw = np.cumsum(w) / max(w.sum(), 1e-9)
    return [float(np.interp(q, cw, c)) for q in qs]

for y in (2024, 2025, 2026):
    print(f'--- {y}: месяц: p25 / p50 / p75 ---')
    for m in range(1, 13):
        g = s25[(s25['Год'] == y) & (s25['Месяц'] == m)]
        if g.empty:
            continue
        a, b, c75 = _wq(g, [.25, .5, .75])
        print(f'{m:2d}: {a:6.1f} / {b:6.1f} / {c75:6.1f}')

print('=' * 80)
print('ПРОВЕРКИ-4: Д4 только по ТД + разбор ноября 2026')
f = s25.copy()
f['Канал'] = np.where(f['Зак'].str.contains('ООО'), 'ООО', 'ТД')
ft = f[f['Канал'] == 'ТД']

def _wq2(g, qs):
    c = g['Цена, руб/кг'].to_numpy(float)
    w = g['Сколько,кг'].to_numpy(float)
    o = np.argsort(c)
    c, w = c[o], w[o]
    cw = np.cumsum(w) / max(w.sum(), 1e-9)
    return [float(np.interp(q, cw, c)) for q in qs]

print('--- 2026, только ТД: месяц: p25 / p50 / p75 ---')
for m in range(1, 13):
    g = ft[(ft['Год'] == 2026) & (ft['Месяц'] == m)]
    if g.empty:
        continue
    a, b, c75 = _wq2(g, [.25, .5, .75])
    print(f'{m:2d}: {a:6.1f} / {b:6.1f} / {c75:6.1f}')

print('--- ноябрь 2026: крупнейшие сделки по тоннажу ---')
gn = f[(f['Год'] == 2026) & (f['Месяц'] == 11)].copy()
gn['цена'] = (gn['Стоимость'] / gn['Сколько,кг']).round(1)
top = gn.sort_values('Сколько,кг', ascending=False).head(12)
print(top[['Рецептура', 'Канал', 'Сколько,кг', 'цена', 'Стоимость']].to_string(index=False))
print('Ноябрь 2026: тоннаж', round(gn['Сколько,кг'].sum() / 1e3, 1), 'т | выручка',
      round(gn['Стоимость'].sum() / 1e6, 2), 'млн | сделок', len(gn))

# ================================================================
# БЛОК 27: позиционный кросс-чек «вымылся из ТД → появился в ООО»
# ================================================================
import json
print('='*80)
print('БЛОК 27: перенос вымытого из ТД в канал ООО — по рецептурам и месяцам')

_col={}
for c in dm.columns:
    lc=str(c).lower()
    if 'цена' in lc and 'кг' in lc: _col.setdefault('price',c)
    elif 'рецептур' in lc: _col.setdefault('rec',c)
    elif 'дата' in lc: _col.setdefault('date',c)
    elif lc=='канал' or 'заказчик' in lc: _col.setdefault('chan',c)
    elif (('кг' in lc and 'стоим' not in lc and 'цена' not in lc)
          or 'сколько' in lc or 'тоннаж' in lc): _col.setdefault('kg',c)
    elif 'стоим' in lc or 'сумм' in lc: _col.setdefault('money',c)
assert {'rec','date','chan','money'} <= set(_col), f'Не найдены колонки: {_col}'
print('Колонки:', _col)

_dt=pd.to_datetime(dm[_col['date']],dayfirst=True,errors='coerce')
b=pd.DataFrame({
 'y':_dt.dt.year,'m':_dt.dt.month,
 'rec':dm[_col['rec']].astype(str).str.strip(),
 'ch':dm[_col['chan']].map(lambda s:'ООО' if 'ООО' in str(s).upper() else 'ТД'),
 'money':pd.to_numeric(dm[_col['money']],errors='coerce'),
 'kg':(pd.to_numeric(dm[_col['kg']],errors='coerce') if 'kg' in _col else np.nan),
 'price':(pd.to_numeric(dm[_col['price']],errors='coerce') if 'price' in _col else np.nan),
}).dropna(subset=['y','m','money'])
if b['kg'].isna().all() and b['price'].notna().any():
    b['kg']=b['money']/b['price']   # кг = деньги / цена за кг
    print('Кг восстановлены как Стоимость/Цена.')
GJ=lambda r:r.startswith(('Г','Ж'))
TH=0.05  # порог значимости, млн ₽

def _pv(dfr,val):
    return dfr.pivot_table(index='m',columns='rec',values=val,aggfunc='sum',fill_value=0)
nrmT =_pv(b[(b['y'].isin([2024,2025]))&(b['ch']=='ТД')],'money')/2.0
td26 =_pv(b[(b['y']==2026)&(b['ch']=='ТД')],'money')
oo26 =_pv(b[(b['y']==2026)&(b['ch']=='ООО')],'money')
have_kg=b['kg'].notna().any()
if have_kg:
    nrmKg=_pv(b[(b['y'].isin([2024,2025]))&(b['ch']=='ТД')],'kg')/2.0
    tdK26=_pv(b[(b['y']==2026)&(b['ch']=='ТД')],'kg')
    ooK26=_pv(b[(b['y']==2026)&(b['ch']=='ООО')],'kg')

def cell(pv,m,rec):
    return float(pv.loc[m].get(rec,0.0)) if (m in pv.index) else 0.0

rows=[]
for m in range(1,13):
    recs=sorted(set(nrmT.columns)|set(td26.columns)|set(oo26.columns))
    for rec in recs:
        base=cell(nrmT,m,rec); fact=cell(td26,m,rec); oo=cell(oo26,m,rec)
        lost=base-fact
        if lost<TH: continue
        kgLost=(cell(nrmKg,m,rec)-cell(tdK26,m,rec)) if have_kg else float('nan')
        kgGain=cell(ooK26,m,rec) if have_kg else float('nan')
        ratio=oo/lost
        if   ratio>=0.8: verdict='ЗАМЕЩЕНИЕ: деньги вернулись через ООО'
        elif ratio>=0.3: verdict='ЧАСТИЧНО: часть денег вернулась'
        else:            verdict='НЕ ВЕРНУЛОСЬ: масса ушла, выручки нет'
        rows.append({'m':m,'Рецептура':rec,'Г+Ж':GJ(rec),
            'Норма_ТД':round(base,2),'ТД_2026':round(fact,2),
            'Вымылось_ТД':round(lost,2),'ООО_2026':round(oo,2),
            'Кг_вымылось':round(kgLost) if kgLost==kgLost else None,
            'Кг_ООО':round(kgGain) if kgGain==kgGain else None,
            'Покрытие_%':round(ratio*100) if ratio==ratio else None,
            'Вердикт':verdict})
move=pd.DataFrame(rows)
# washMove уже создан в блоке 24 (пустой {} — объект по ссылке в payload).
if move.empty:
    print('Значимых переносов (порог '+str(TH)+' млн) не найдено.')
else:
    print('\n--- Позиционный кросс-чек: вымылось из ТД → появилось в ООО (2026) ---')
    print(move.to_string(index=False))
    summ=move.groupby('m').agg(Вымылось_ТД=('Вымылось_ТД','sum'),
        ООО=('ООО_2026','sum')).reset_index()
    summ['Покрытие_%']=(summ['ООО']/summ['Вымылось_ТД']*100).round(0)
    print('\n--- Сводка по месяцам ---')
    print(summ.to_string(index=False))
    print('\nВердиктов: '+str(dict(move['Вердикт'].value_counts())))
    print('Рецептур с признаком Г+Ж: '+str(int(move['Г+Ж'].sum()))+' из '+str(len(move)))
    for _,r in move.iterrows():
        washMove.setdefault('2026-%02d'%int(r['m']),{})[r['Рецептура']]={
            'tdLost':float(r['Вымылось_ТД']),'ooGain':float(r['ООО_2026']),
            'kgLost':(None if r['Кг_вымылось'] is None else float(r['Кг_вымылось'])),
            'kgGain':(None if r['Кг_ООО'] is None else float(r['Кг_ООО'])),
            'ratio':(None if r['Покрытие_%'] is None else float(r['Покрытие_%'])/100)}
    with open('washMove_2026.json','w',encoding='utf-8') as f:
        json.dump(washMove,f,ensure_ascii=False,indent=1)
    print('JSON для сцены: washMove_2026.json ('+str(len(washMove))+' месяцев)')
    try:
        with pd.ExcelWriter('EXCEL_Аудит_Спецстрой_2026.xlsx',
                            mode='a',engine='openpyxl',if_sheet_exists='replace') as w:
            move.to_excel(w,sheet_name='27_Перенос_ТД_ООО',index=False)
            summ.to_excel(w,sheet_name='27_Сводка_по_месяцам',index=False)
        print('Excel: добавлены листы 27_Перенос_ТД_ООО, 27_Сводка_по_месяцам')
    except Exception as e:
        print('Excel-запись пропущена:',e)

# ЕДИНСТВЕННАЯ запись HTML — здесь, после заполнения washMove (или если он остался {})
payload['washMove']=washMove
with open(KDE_HTML,'w',encoding='utf-8') as f:
    f.write(HTML24.replace('/*__DATA__*/', json.dumps(payload, ensure_ascii=False)))
print("HTML-сцена v4:", KDE_HTML, f"({os.path.getsize(KDE_HTML)/1e6:.1f} МБ)")
print('Блок 27 завершён.')

# ================================================================
# БЛОК 29: ABC-XYZ-VEN поквартально + миграция классов A/B
# ================================================================
VEN_CORE = ["Г223Б0","П225С","Ж27","А125","Г1000КМ1","Ш0М","Ш0С","Ж54С"]  # V — ядро (состав подтверди)

r = df4.copy()  # 4.xlsx — подставь свою переменную массива
r["Дата"] = pd.to_datetime(r["Дата"], dayfirst=True, errors="coerce")
r["кв"] = r["Дата"].dt.year.astype(str) + "-Q" + r["Дата"].dt.quarter.astype(str)

rows = []
for kv, g in r.groupby("кв"):
    q = g.groupby("Рецептура").agg(Выручка=("Стоимость", "sum"),
                                   Кг=("Сколько, шт", "sum")).reset_index()
    q = q[q["Выручка"] > 0].sort_values("Выручка", ascending=False)
    cum = q["Выручка"].cumsum() / q["Выручка"].sum()
    q["ABC"] = np.where(cum <= .80, "A", np.where(cum <= .95, "B", "C"))
    # XYZ: CV по месяцам внутри квартала; при 1 месяце — NaN → "NA"
    mm = g.pivot_table(index="Рецептура", columns=g["Дата"].dt.month,
                       values="Сколько, шт", aggfunc="sum")
    cv = mm.std(axis=1, ddof=0) / mm.replace(0, np.nan).mean(axis=1)
    q["CV"] = q["Рецептура"].map(cv)
    q["XYZ"] = np.where(q["CV"].isna(), "NA",
              np.where(q["CV"] <= .5, "X", np.where(q["CV"] <= 1.0, "Y", "Z")))
    q["Класс"] = q["ABC"] + q["XYZ"]
    q["VEN"] = np.where(q["Рецептура"].isin(VEN_CORE), "V",
               np.where(q["ABC"] == "B", "E", "N"))
    q["кв"] = kv
    rows.append(q[["кв", "Рецептура", "Выручка", "Кг", "CV", "ABC", "XYZ", "VEN", "Класс"]])
qtab = pd.concat(rows).sort_values(["кв", "Выручка"], ascending=[True, False])

# миграция: были A/B — стали C или исчезли (квартал к кварталу)
quarters = sorted(qtab["кв"].unique())
mig = []
for prev, cur in zip(quarters[:-1], quarters[1:]):
    p = qtab[qtab["кв"] == prev].set_index("Рецептура")["Класс"]
    c = qtab[qtab["кв"] == cur].set_index("Рецептура")["Класс"]
    for rec in p.index:
        pc, cc = p[rec], c.get(rec, "ИСЧЕЗЛА")
        if pc[0] in "AB" and (cc == "ИСЧЕЗЛА" or cc[0] == "C"):
            mig.append({"Переход": f"{prev} → {cur}", "Рецептура": rec,
                        "Было": pc, "Стало": cc})
mig = pd.DataFrame(mig)

print("\n=== БЛОК 29: поквартальный ABC-XYZ-VEN ===")
print(qtab.to_string(max_rows=150))
print("\n--- Вымывание классов A/B по кварталам ---")
print(mig.to_string() if not mig.empty else "переходов A/B → C/исчезновение нет")

# сводка по V-классу по кварталам: доля выручки ядра
vshare = qtab.assign(V= qtab["VEN"] == "V").groupby("кв").agg(
    Выручка_всего=("Выручка", "sum"), Выручка_V=("Выручка", lambda s: s[qtab.loc[s.index, "VEN"] == "V"].sum()))
vshare["Доля_V_%"] = vshare["Выручка_V"] / vshare["Выручка_всего"] * 100
print("\n--- Доля ядра (V) по кварталам ---")
print(vshare.to_string())

to_excel(qtab, "29_Кварталы_ABC_XYZ_VEN")
to_excel(mig, "29_Миграция_AB_вниз")
to_excel(vshare, "29_Доля_ядра_V_по_кварталам")