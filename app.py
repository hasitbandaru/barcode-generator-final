from flask import Flask, render_template, request, send_file, jsonify
import os
import csv
import io
import re
import zipfile
from PIL import Image, ImageDraw, ImageFont
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max

# ── Code128 encoding ──────────────────────────────────────────────────────────
CODE128_B = {
    ' ': 0, '!': 1, '"': 2, '#': 3, '$': 4, '%': 5, '&': 6, "'": 7,
    '(': 8, ')': 9, '*': 10, '+': 11, ',': 12, '-': 13, '.': 14, '/': 15,
    '0': 16, '1': 17, '2': 18, '3': 19, '4': 20, '5': 21, '6': 22, '7': 23,
    '8': 24, '9': 25, ':': 26, ';': 27, '<': 28, '=': 29, '>': 30, '?': 31,
    '@': 32, 'A': 33, 'B': 34, 'C': 35, 'D': 36, 'E': 37, 'F': 38, 'G': 39,
    'H': 40, 'I': 41, 'J': 42, 'K': 43, 'L': 44, 'M': 45, 'N': 46, 'O': 47,
    'P': 48, 'Q': 49, 'R': 50, 'S': 51, 'T': 52, 'U': 53, 'V': 54, 'W': 55,
    'X': 56, 'Y': 57, 'Z': 58, '[': 59, '\\': 60, ']': 61, '^': 62, '_': 63,
    '`': 64, 'a': 65, 'b': 66, 'c': 67, 'd': 68, 'e': 69, 'f': 70, 'g': 71,
    'h': 72, 'i': 73, 'j': 74, 'k': 75, 'l': 76, 'm': 77, 'n': 78, 'o': 79,
    'p': 80, 'q': 81, 'r': 82, 's': 83, 't': 84, 'u': 85, 'v': 86, 'w': 87,
    'x': 88, 'y': 89, 'z': 90, '{': 91, '|': 92, '}': 93, '~': 94,
}

CODE128_PATTERNS = [
    "11011001100","11001101100","11001100110","10010011000","10010001100",
    "10001001100","10011001000","10011000100","10001100100","11001001000",
    "11001000100","11000100100","10110011100","10011011100","10011001110",
    "10111001100","10011101100","10011100110","11001110010","11001011100",
    "11001001110","11011100100","11001110100","11101101110","11101001100",
    "11100101100","11100100110","11101100100","11100110100","11100110010",
    "11011011000","11011000110","11000110110","10100011000","10001011000",
    "10001000110","10110001000","10001101000","10001100010","11010001000",
    "11000101000","11000100010","10110111000","10110001110","10001101110",
    "10111011000","10111000110","10001110110","11101110110","11010001110",
    "11000101110","11011101000","11011100010","11011101110","11101011000",
    "11101000110","11100010110","11101101000","11101100010","11100011010",
    "11101111010","11001000010","11110001010","10100110000","10100001100",
    "10010110000","10010000110","10000101100","10000100110","10110010000",
    "10110000100","10011010000","10011000010","10000110100","10000110010",
    "11000010010","11001010000","11110111010","11000010100","10001111010",
    "10100111100","10010111100","10010011110","10111100100","10011110100",
    "10011110010","11110100100","11110010100","11110010010","11011011110",
    "11011110110","11110110110","10101111000","10100011110","10001011110",
    "10111101000","10111100010","11110101000","11110100010","10111011110",
    "10111101110","11101011110","11110101110","11010000100","11010010000",
    "11010011100","1100011101011"
]

START_B = 104
STOP    = 106

def encode_code128(data):
    values   = [START_B]
    checksum = START_B
    for i, ch in enumerate(str(data)):
        if ch in CODE128_B:
            v = CODE128_B[ch]
            values.append(v)
            checksum += v * (i + 1)
    values.append(checksum % 103)
    values.append(STOP)
    return ''.join(CODE128_PATTERNS[v] for v in values)

# ── Product-type detection ────────────────────────────────────────────────────
CLOTHING_KEYWORDS = [
    'tee', 't-shirt', 'shirt', 'hoodie', 'sweatshirt', 'sweater',
    'jacket', 'shorts', 'pants', 'leggings', 'tank top', 'tank',
    'polo', 'jersey', 'long sleeve', 'pullover', 'zip',
    'cap', 'hat', 'beanie', 'visor',
    'apparel', 'wear', 'dri fit', 'drifit', 'dryfit',
    'gildan', 'bella', 'canvas', 'next level', 'rawlings',
    'district', 'c2 sport',
]

FOOD_KEYWORDS = [
    'pizza', 'donut', 'chip', 'chips', 'cracker', 'goldfish', 'pop-tart',
    'poptart', 'water', 'drink', 'sparkling', 'juice', 'soda', 'coke',
    'cookie', 'brownie', 'cake', 'candy', 'snack', 'pretzel', 'popcorn',
    'sunchips', 'granola', 'fruit', 'sandwich', 'wrap', 'burger',
    'hot dog', 'nachos', 'ice cream', 'yogurt', 'milk', 'lemonade',
    'gatorade', 'powerade', 'coffee', 'tea', 'kettle cooked',
]

SIZE_PATTERNS = [
    r'\b(adult|youth)\s+(xs|s|m|l|xl|2xl|3xl|4xl|xxl|xxxl)\b',
    r'\b(xs|s|m|l|xl|2xl|3xl|4xl|xxl|xxxl)\s*\d{3,4}\b',
    r'\b(xs|s|m|l|xl|2xl|3xl|4xl)\b(?!\s*oz)',
]

def detect_product_type(item_name: str, subcategory: str = '') -> str:
    """Returns 'clothing', 'merch', or 'food'."""
    text = (item_name + ' ' + subcategory).lower()

    if any(kw in text for kw in FOOD_KEYWORDS):
        return 'food'
    if any(kw in text for kw in CLOTHING_KEYWORDS):
        return 'clothing'
    if 'merchandise' in text or 'merch' in text:
        return 'merch'
    return 'food'

def extract_size(item_name: str) -> str:
    """Pull size string out of the item name."""
    for pat in SIZE_PATTERNS:
        m = re.search(pat, item_name, re.IGNORECASE)
        if m:
            return m.group(0).strip()
    m = re.search(r'\b(XS|S|M|L|XL|2XL|3XL|4XL|XXL|XXXL)\b(?:\s+\d+)?$', item_name, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    return ''

def clean_item_name(item_name: str) -> str:
    """Strip trailing inventory code (4-digit number) from display name."""
    return re.sub(r'\s+\d{4}$', '', item_name).strip()

# ── Font helper ───────────────────────────────────────────────────────────────
def _get_font(size=12, bold=False):
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf" if bold else
        "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
        "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf" if bold else
        "/usr/share/fonts/truetype/freefont/FreeSans.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                pass
    return ImageFont.load_default()

def _wrap_text(text, font, max_width, draw):
    words = text.split()
    lines, current = [], ''
    for word in words:
        test = (current + ' ' + word).strip()
        if draw.textbbox((0, 0), test, font=font)[2] <= max_width:
            current = test
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    return lines

def _draw_barcode(draw, upc, x_start, y_start, available_w, strip_h):
    pattern = encode_code128(str(upc))
    bar_w   = max(1, available_w // len(pattern))
    strip_w = bar_w * len(pattern)
    x0      = x_start + (available_w - strip_w) // 2
    x       = x0
    for bit in pattern:
        if bit == '1':
            draw.rectangle([x, y_start, x + bar_w - 1, y_start + strip_h], fill='black')
        x += bar_w
    return strip_w

# ── Label renderers ───────────────────────────────────────────────────────────
def _strip_size_from_name(name: str, size: str) -> str:
    """Remove size tokens and trailing inventory codes from display name."""
    name = re.sub(r'\s+\d{4}$', '', name).strip()
    name = re.sub(r'\b(Adult|Youth)\s+(XS|S|M|L|XL|2XL|3XL|4XL|XXL|XXXL)\b', '', name, flags=re.IGNORECASE)
    name = re.sub(r'\b(Adult|Youth)\b', '', name, flags=re.IGNORECASE)
    name = re.sub(r'\b(XS|S|M|L|XL|2XL|3XL|4XL|XXL|XXXL)\b', '', name, flags=re.IGNORECASE)
    if size:
        name = re.sub(re.escape(size), '', name, flags=re.IGNORECASE)
    return ' '.join(name.split()).strip()


def create_clothing_tag(item_name: str, upc: str, price: str, size: str) -> Image.Image:
    """
    Hang-tag matching the reference exactly. Canvas height is dynamic —
    calculated from content so there is never dead space at the bottom.
    """
    W      = 320
    BORDER = 2
    CUT    = 28
    pad    = 22
    strip_h = 70
    BOTTOM_PAD = 18

    # Fonts
    f_size_label = _get_font(13)
    f_size_val   = _get_font(72, bold=True)
    f_name       = _get_font(16, bold=True)
    f_price      = _get_font(34, bold=True)
    f_upc        = _get_font(11)

    # Abbreviate size to single token e.g. "Adult S" → "S"
    display_size = size.upper() if size else 'OS'
    m = re.search(r'\b(XS|S|M|L|XL|2XL|3XL|4XL|XXL|XXXL)\b', display_size)
    display_size = m.group(1) if m else display_size

    # Strip size from name, ALL CAPS
    display_name = _strip_size_from_name(clean_item_name(item_name), size).upper()
    price_txt    = price if price.startswith('$') else f'${price}'

    # Pre-calculate on scratch to get true content height
    scratch = Image.new('RGB', (W, 1400), 'white')
    sd      = ImageDraw.Draw(scratch)

    y = 68
    bb = sd.textbbox((0,0), 'SIZE', font=f_size_label);  y += (bb[3]-bb[1]) + 2
    bb = sd.textbbox((0,0), display_size, font=f_size_val); y += (bb[3]-bb[1]) + 14
    name_lines = _wrap_text(display_name, f_name, W - pad*2, sd)
    for line in name_lines:
        bb = sd.textbbox((0,0), line, font=f_name); y += (bb[3]-bb[1]) + 2
    y += 14          # gap before dots
    y += 14          # dots + gap
    bb = sd.textbbox((0,0), price_txt, font=f_price); y += (bb[3]-bb[1]) + 16
    y += strip_h + 3
    bb = sd.textbbox((0,0), str(upc), font=f_upc);   y += (bb[3]-bb[1])
    H  = y + BOTTOM_PAD + BORDER

    img  = Image.new('RGB', (W, H), 'white')
    draw = ImageDraw.Draw(img)

    # Outline: straight sides, top two corners cut diagonally
    outline = [
        (CUT,        BORDER),
        (W - CUT,    BORDER),
        (W - BORDER, CUT),
        (W - BORDER, H - BORDER),
        (BORDER,     H - BORDER),
        (BORDER,     CUT),
        (CUT,        BORDER),
    ]
    draw.polygon(outline, outline='black', fill='white')
    draw.line(outline, fill='black', width=BORDER)

    # Hole
    cx, cy, hr = W // 2, 36, 13
    draw.ellipse([cx-hr, cy-hr, cx+hr, cy+hr], outline='black', width=2, fill='white')

    y = 68

    # SIZE label
    bb = draw.textbbox((0, 0), 'SIZE', font=f_size_label)
    draw.text(((W - (bb[2]-bb[0])) // 2, y), 'SIZE', fill='#888888', font=f_size_label)
    y += (bb[3]-bb[1]) + 2

    # Size abbreviation
    bb = draw.textbbox((0, 0), display_size, font=f_size_val)
    draw.text(((W - (bb[2]-bb[0])) // 2, y), display_size, fill='black', font=f_size_val)
    y += (bb[3]-bb[1]) + 14

    # Item name (size stripped, ALL CAPS, wrapped)
    for line in name_lines:
        bb = draw.textbbox((0, 0), line, font=f_name)
        draw.text(((W - (bb[2]-bb[0])) // 2, y), line, fill='black', font=f_name)
        y += (bb[3]-bb[1]) + 2
    y += 14

    # Dotted separator
    for xd in range(pad, W - pad, 7):
        draw.ellipse([xd, y, xd + 3, y + 3], fill='#aaaaaa')
    y += 14

    # Price
    bb = draw.textbbox((0, 0), price_txt, font=f_price)
    draw.text(((W - (bb[2]-bb[0])) // 2, y), price_txt, fill='black', font=f_price)
    y += (bb[3]-bb[1]) + 16

    # Barcode
    pattern = encode_code128(str(upc))
    avail_w = W - pad * 2
    bar_w   = max(1, avail_w // len(pattern))
    strip_w = bar_w * len(pattern)
    x0      = (W - strip_w) // 2
    x       = x0
    for bit in pattern:
        if bit == '1':
            draw.rectangle([x, y, x + bar_w - 1, y + strip_h], fill='black')
        x += bar_w
    y += strip_h + 3

    # UPC digits
    upc_str = str(upc)
    bb = draw.textbbox((0, 0), upc_str, font=f_upc)
    draw.text(((W - (bb[2]-bb[0])) // 2, y), upc_str, fill='black', font=f_upc)

    return img


def create_rect_label(item_name: str, upc: str, price: str, label_type='merch') -> Image.Image:
    """Rectangle label for non-clothing merch and food."""
    W, H = 420, 230
    bg   = '#FFFDF5' if label_type == 'food' else 'white'
    img  = Image.new('RGB', (W, H), bg)
    draw = ImageDraw.Draw(img)

    draw.rounded_rectangle([2, 2, W-3, H-3], radius=10, outline='black', width=2)

    f_name  = _get_font(16, bold=True)
    f_price = _get_font(22, bold=True)
    f_upc   = _get_font(11)

    pad = 18
    y   = 14

    # Item name
    lines = _wrap_text(clean_item_name(item_name), f_name, W - pad*2, draw)
    for line in lines:
        bb = draw.textbbox((0,0), line, font=f_name)
        draw.text(((W-(bb[2]-bb[0]))//2, y), line, fill='black', font=f_name)
        y += (bb[3]-bb[1]) + 3
    y += 6

    # Price
    price_txt = price if price.startswith('$') else f'${price}'
    bb = draw.textbbox((0,0), price_txt, font=f_price)
    draw.text(((W-(bb[2]-bb[0]))//2, y), price_txt, fill='black', font=f_price)
    y += (bb[3]-bb[1]) + 10

    # Barcode
    strip_h = 58
    _draw_barcode(draw, upc, pad, y, W - pad*2, strip_h)
    y += strip_h + 4

    # UPC text
    bb = draw.textbbox((0,0), str(upc), font=f_upc)
    draw.text(((W-(bb[2]-bb[0]))//2, y), str(upc), fill='black', font=f_upc)

    return img


def create_label(item_name: str, upc: str, price: str, subcategory: str = '') -> Image.Image:
    ptype = detect_product_type(item_name, subcategory)
    if ptype == 'clothing':
        size = extract_size(item_name)
        return create_clothing_tag(item_name, upc, price, size)
    return create_rect_label(item_name, upc, price, label_type=ptype)

# ── Helpers ───────────────────────────────────────────────────────────────────
def sanitize_filename(name: str) -> str:
    for ch in '<>:"/\\|?*':
        name = name.replace(ch, '_')
    return (' '.join(name.split())[:100].strip() or 'unnamed')

# ── Routes ────────────────────────────────────────────────────────────────────
@app.route('/')
def index():
    return render_template('index.html')

@app.route('/api/health')
def health():
    return jsonify({'status': 'ok'})

@app.route('/generate', methods=['POST'])
def generate():
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400

    file = request.files['file']
    if not file.filename:
        return jsonify({'error': 'No file selected'}), 400
    if not file.filename.lower().endswith('.csv'):
        return jsonify({'error': 'File must be a CSV'}), 400

    upc_col   = request.form.get('upc_column',  'UPC')
    item_col  = request.form.get('item_column',  'Item')
    price_col = request.form.get('price_column', 'Price')

    try:
        csv_text   = file.read().decode('utf-8-sig')
        reader     = csv.DictReader(io.StringIO(csv_text))
        fieldnames = reader.fieldnames or []
        fn_lower   = {f.lower(): f for f in fieldnames}

        # Auto-detect columns
        if upc_col not in fieldnames:
            upc_col = fn_lower.get('upc', fn_lower.get('system id', upc_col))
        if item_col not in fieldnames:
            item_col = fn_lower.get('item', item_col)
        if price_col not in fieldnames:
            price_col = fn_lower.get('price', price_col)

        subcat_cols = [f for f in fieldnames if 'subcategory' in f.lower() or 'category' in f.lower()]

        items_data = []
        for row in reader:
            raw_upc   = row.get(upc_col, '').strip()
            item_name = row.get(item_col, '').strip()
            price     = row.get(price_col, '').strip()

            if not item_name:
                continue
            if not raw_upc:
                raw_upc = row.get('System ID', '').strip()
            if not raw_upc:
                continue

            subcat = ' '.join(row.get(c, '') for c in subcat_cols).strip()
            items_data.append({'item': item_name, 'upc': raw_upc,
                               'price': price, 'subcat': subcat})

        if not items_data:
            return jsonify({'error': 'No valid items found in CSV.'}), 400

        zip_buffer = io.BytesIO()
        with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:
            wb = Workbook()
            ws = wb.active
            ws.title = 'Labels'

            for col, hdr in [('A1','Item'),('B1','Label'),('C1','UPC'),('D1','Price'),('E1','Type')]:
                ws[col] = hdr
                ws[col].font = ws[col].font.copy(bold=True)

            ws.column_dimensions['A'].width = 50
            ws.column_dimensions['B'].width = 40
            ws.column_dimensions['C'].width = 20
            ws.column_dimensions['D'].width = 12
            ws.column_dimensions['E'].width = 12

            row_num = 2
            for item in items_data:
                ptype = detect_product_type(item['item'], item['subcat'])
                img   = create_label(item['item'], item['upc'], item['price'], item['subcat'])

                ws[f'A{row_num}'] = item['item']
                ws[f'C{row_num}'] = item['upc']
                ws[f'D{row_num}'] = item['price']
                ws[f'E{row_num}'] = ptype

                img_buf = io.BytesIO()
                img.save(img_buf, format='PNG')
                img_buf.seek(0)

                xl_img        = XLImage(img_buf)
                xl_img.width  = 240
                xl_img.height = 100
                ws.add_image(xl_img, f'B{row_num}')
                ws.row_dimensions[row_num].height = 75

                png_buf = io.BytesIO()
                img.save(png_buf, format='PNG')
                png_buf.seek(0)
                zf.writestr(f'labels/{sanitize_filename(item["item"])}.png', png_buf.getvalue())

                row_num += 1

            excel_buf = io.BytesIO()
            wb.save(excel_buf)
            excel_buf.seek(0)
            zf.writestr('labels_spreadsheet.xlsx', excel_buf.getvalue())

        zip_buffer.seek(0)
        return send_file(zip_buffer, mimetype='application/zip',
                         as_attachment=True, download_name='labels.zip')

    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    app.run(debug=True)
