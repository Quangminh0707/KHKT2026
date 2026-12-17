import base64
from datetime import datetime
import json
import os
import re
import unicodedata
import warnings
from docx import Document
from dotenv import load_dotenv
from flask import Flask, jsonify, request, send_from_directory
from flask_cors import CORS
import google.generativeai as genai
import pandas as pd
from pypdf import PdfReader
import requests 
import openpyxl
import xlrd

# 1. ẨN CẢNH BÁO PACKAGE CŨ
warnings.filterwarnings('ignore', category=FutureWarning)

# NẠP CẤU HÌNH BIẾN MÔI TRƯỜNG (.env)
load_dotenv()

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, 'data.json')
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'tailieu')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# KHỞI TẠO FLASK APP
app = Flask(__name__, template_folder=BASE_DIR, static_folder=BASE_DIR)
CORS(app)

# CẤU HÌNH GEMINI & MẬT MÃ QUẢN TRỊ
GEMINI_API_KEY = os.getenv('GEMINI_API_KEY')
if GEMINI_API_KEY:
  genai.configure(api_key=GEMINI_API_KEY)
else:
  print('⚠️ CẢNH BÁO: Chưa tìm thấy GEMINI_API_KEY trong biến môi trường!')

ADMIN_SECRET_KEY = os.getenv('ADMIN_KEY', 'thptabc@2026')

GITHUB_TOKEN = os.getenv('GITHUB_TOKEN')
GITHUB_REPO = os.getenv('GITHUB_REPO')
GITHUB_BRANCH = os.getenv('GITHUB_BRANCH', 'main')

# QUY TẮC ĐỒNG BỘ THỨ (BỔ SUNG CÁC TỪ VIẾT TẮT TRONG PDF: HAI:, BA:, TƯ:, NĂM:, SÁU:, BẢY:)
DAY_PATTERNS = [
    (r'thứ\s*hai|\bthứ\s*2\b|\bt2\b|\bhai:\s*', 'Thứ 2 / Thứ Hai'),
    (r'thứ\s*ba|\bthứ\s*3\b|\bt3\b|\bba:\s*', 'Thứ 3 / Thứ Ba'),
    (r'thứ\s*tư|\bthứ\s*bốn|\bthứ\s*4\b|\bt4\b|\btư:\s*', 'Thứ 4 / Thứ Tư'),
    (r'thứ\s*năm|\bthứ\s*5\b|\bt5\b|\bnăm:\s*', 'Thứ 5 / Thứ Năm'),
    (r'thứ\s*sáu|\bthứ\s*6\b|\bt6\b|\bsáu:\s*', 'Thứ 6 / Thứ Sáu'),
    (r'thứ\s*bảy|\bthứ\s*7\b|\bt7\b|\bbảy:\s*', 'Thứ 7 / Thứ Bảy'),
    (r'chủ\s*nhật|\bcn\b', 'Chủ Nhật'),
]


def load_data():
  """Đọc dữ liệu từ file data.json an toàn"""
  if not os.path.exists(DATA_FILE):
    return []
  try:
    with open(DATA_FILE, 'r', encoding='utf-8') as f:
      data = json.load(f)
      return data if isinstance(data, list) else []
  except Exception as e:
    print(f'Lỗi khi đọc {DATA_FILE}: {e}')
    return []


def save_data(data):
  """Ghi dữ liệu vào file data.json"""
  try:
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
      json.dump(data, f, ensure_ascii=False, indent=2)
    return True
  except Exception as e:
    print(f'Lỗi khi ghi {DATA_FILE}: {e}')
    return False


def push_to_github(file_path_in_repo, content_bytes, commit_message):
  """Tự động đồng bộ file lên GitHub"""
  if not GITHUB_TOKEN or not GITHUB_REPO:
    return False

  url = f'https://api.github.com/repos/{GITHUB_REPO}/contents/{file_path_in_repo}'
  headers = {
      'Authorization': f'Bearer {GITHUB_TOKEN}',
      'Accept': 'application/vnd.github.v3+json',
  }

  try:
    sha = None
    res_check = requests.get(url, headers=headers, timeout=10)
    if res_check.status_code == 200:
      sha = res_check.json().get('sha')

    payload = {
        'message': commit_message,
        'content': base64.b64encode(content_bytes).decode('utf-8'),
        'branch': GITHUB_BRANCH,
    }
    if sha:
      payload['sha'] = sha

    res_put = requests.put(url, headers=headers, json=payload, timeout=15)
    return res_put.status_code in (200, 201)
  except Exception as e:
    print(f'Lỗi GitHub API: {e}')
    return False


def parse_pdf_safely(file_path):
  """Đọc PDF: Giữ nguyên cấu trúc ma trận Bảng (Phòng + Thứ + Môn/GV trên 1 dòng)"""
  extracted_lines = []
  filename = os.path.basename(file_path)
  extracted_lines.append(f'THÔNG TIN TỆP VĂN BẢN: {filename}')

  try:
    import pdfplumber

    with pdfplumber.open(file_path) as pdf:
      for page in pdf.pages:
        # 1. Trích xuất văn bản tiêu đề đầu trang
        page_text = page.extract_text()
        if page_text:
          header_lines = [
              line.strip()
              for line in page_text.split('\n')
              if line.strip() and not line.startswith('PHÒNG')
          ]
          if header_lines:
            extracted_lines.append('\n'.join(header_lines[:5]))

        # 2. Trích xuất Bảng biểu ghép chuẩn ô (Cell-by-Cell Alignment)
        tables = page.extract_tables()
        if tables:
          for table in tables:
            if not table or len(table) < 2:
              continue

            raw_headers = table[0]
            headers = [
                str(h).strip().replace('\n', ' ') if h else f'Cột {i+1}'
                for i, h in enumerate(raw_headers)
            ]

            for row in table[1:]:
              if not row:
                continue

              room_name = (
                  str(row[0]).strip().replace('\n', ' ') if row[0] else ''
              )
              if not room_name or room_name.lower() in [
                  'none',
                  'null',
                  'nan',
                  '',
              ]:
                room_name = 'Phòng chung'

              for col_idx in range(1, len(row)):
                cell_val = row[col_idx]
                if not cell_val:
                  continue

                cell_str = str(cell_val).strip().replace('\n', ' ')
                if cell_str and cell_str.lower() not in [
                    'none',
                    'null',
                    'nan',
                    '',
                    'trống',
                ]:
                  day_name = (
                      headers[col_idx]
                      if col_idx < len(headers)
                      else f'Cột {col_idx+1}'
                  )
                  extracted_lines.append(
                      f'[{room_name}] | [Thứ: {day_name}] -> {cell_str}'
                  )

  except Exception as e:
    print(f'Lỗi đọc pdfplumber: {e}')

  if len(extracted_lines) <= 1:
    try:
      reader = PdfReader(file_path)
      pdf_text = [
          p.extract_text().strip() for p in reader.pages if p.extract_text()
      ]
      if pdf_text:
        extracted_lines.extend(pdf_text)
    except Exception as err:
      print(f'Lỗi đọc pypdf: {err}')

  raw_result = '\n'.join(extracted_lines)
  return unicodedata.normalize('NFC', raw_result)


def _grid_to_markdown(sheet_name, grid):
    if not grid:
        return ""
    # Chuẩn hóa giá trị từng ô thành chuỗi trên 1 dòng
    clean_grid = []
    for row in grid:
        cleaned_row = []
        for val in row:
            if val is None:
                cleaned_row.append("")
            else:
                if isinstance(val, float) and val.is_integer():
                    val = int(val)
                s = str(val).strip().replace("\n", " ").replace("|", "/")
                cleaned_row.append(s)
        if any(cell != "" for cell in cleaned_row):
            clean_grid.append(cleaned_row)

    if not clean_grid:
        return ""

    # Loại bỏ các cột hoàn toàn trống
    num_cols = max(len(r) for r in clean_grid)
    for r in clean_grid:
        while len(r) < num_cols:
            r.append("")

    non_empty_cols = [
        c for c in range(num_cols)
        if any(r[c] != "" for r in clean_grid)
    ]
    if not non_empty_cols:
        return ""

    lines = [f"### Sheet: {sheet_name}"]
    for idx, r in enumerate(clean_grid):
        row_cells = [r[c] for c in non_empty_cols]
        lines.append("| " + " | ".join(row_cells) + " |")
        if idx == 0:
            lines.append("| " + " | ".join(["---"] * len(row_cells)) + " |")
    return "\n".join(lines)


def parse_excel_safely(file_path):
    results = []
    lower_path = file_path.lower()

    if lower_path.endswith(".xlsx"):
        wb = openpyxl.load_workbook(file_path, data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            max_r, max_c = ws.max_row or 0, ws.max_column or 0
            if max_r == 0 or max_c == 0:
                continue
            grid = [
                [ws.cell(row=r, column=c).value for c in range(1, max_c + 1)]
                for r in range(1, max_r + 1)
            ]
            # Điền giá trị cho toàn bộ vùng ô gộp
            for m_range in ws.merged_cells.ranges:
                top_val = grid[m_range.min_row - 1][m_range.min_col - 1]
                for r in range(m_range.min_row - 1, m_range.max_row):
                    for c in range(m_range.min_col - 1, m_range.max_col):
                        if r < len(grid) and c < len(grid[r]):
                            grid[r][c] = top_val

            md = _grid_to_markdown(sheet_name, grid)
            if md:
                results.append(md)

    elif lower_path.endswith(".xls"):
        try:
            wb = xlrd.open_workbook(file_path, formatting_info=True)
        except Exception:
            wb = xlrd.open_workbook(file_path)

        for sheet in wb.sheets():
            grid = [
                [sheet.cell_value(r, c) for c in range(sheet.ncols)]
                for r in range(sheet.nrows)
            ]
            # Điền giá trị cho toàn bộ vùng ô gộp trong .xls
            for rlo, rhi, clo, chi in getattr(sheet, "merged_cells", []):
                top_val = grid[rlo][clo]
                for r in range(rlo, rhi):
                    for c in range(clo, chi):
                        if r < len(grid) and c < len(grid[r]):
                            grid[r][c] = top_val

            md = _grid_to_markdown(sheet.name, grid)
            if md:
                results.append(md)

    return "\n\n".join(results)

def chunk_text(text, max_chars=2000):
  paragraphs = [p.strip() for p in text.split('\n') if p.strip()]
  chunks = []
  current_chunk = ''

  for p in paragraphs:
    if len(current_chunk) + len(p) <= max_chars:
      current_chunk += '\n' + p if current_chunk else p
    else:
      if current_chunk:
        chunks.append(current_chunk.strip())
      current_chunk = p
  if current_chunk:
    chunks.append(current_chunk.strip())

  if not chunks and text:
    for i in range(0, len(text), max_chars):
      chunks.append(text[i : i + max_chars].strip())

  return chunks


def search_top_chunks(query, db, top_k=4):
  """Hàm tìm kiếm tài liệu chuẩn xác dựa trên câu hỏi"""
  q_low = query.lower()

  active_day_patterns = []
  for pat, label in DAY_PATTERNS:
    if re.search(pat, q_low):
      active_day_patterns.append(pat)

  stop_words = {
      'là',
      'của',
      'và',
      'có',
      'cho',
      'trong',
      'được',
      'với',
      'các',
      'những',
      'này',
      'đó',
      'về',
      'thì',
      'mà',
      'ở',
      'như',
      'tôi',
      'bạn',
      'mình',
      'khi',
      'nào',
      'gì',
      'sao',
      'hỏi',
      'xem',
      'biết',
      'giúp',
      'mới nhất',
      'mới',
      'nhất',
  }
  raw_words = [w.lower() for w in re.findall(r'\w+', query) if len(w) > 1]
  words = [w for w in raw_words if w not in stop_words]

  if not words and not active_day_patterns:
    return []

  schedule_keywords = [
      'thời khóa biểu',
      'tkb',
      'lịch học',
      'lịch thi',
      'tiết',
      'thứ',
      'phụ đạo',
      'thể dục',
      'gdqp',
      'quốc phòng',
      'thi học kỳ',
      'thi thử',
      'môn',
      'ôn thi',
      'ôn tập',
      'tốt nghiệp',
      'tnthpt',
      'tuần',
      'lịch ôn',
  ]
  is_schedule_query = (
      any(k in q_low for k in schedule_keywords) or len(active_day_patterns) > 0
  )

  class_match = re.search(r'\b(1[a-z0-9]+)\b', q_low)
  target_class = class_match.group(1) if class_match else None

  scored_chunks = []
  cat_labels = {
      'chinh_khoa': 'TKB CHÍNH KHÓA',
      'phu_dao': 'LỊCH ÔN THI TNTHPT',
      'on_thi_tnthpt': 'LỊCH ÔN THI TNTHPT',
      'the_duc_gdqp': 'LỊCH THỂ DỤC - GDQP',
      'lich_thi': 'LỊCH THI',
      'ke_hoach': 'KẾ HOẠCH CHUNG',
  }

  for doc in db:
    doc_cat = doc.get('loai_tai_lieu', 'ke_hoach')
    title = doc.get('tieu_de', '')
    filename = doc.get('ten_file_goc', '')
    time_info = doc.get('thoi_gian', 'Đang cập nhật')
    file_path = doc.get('duong_dan_file', '')
    content = doc.get('noi_dung', '')

    title_lower = (title + ' ' + filename).lower()
    title_score = sum(10 for w in words if w in title_lower)

    category_boost = 0
    if is_schedule_query:
      if any(
          k in q_low
          for k in ['ôn thi', 'tnthpt', 'tốt nghiệp', 'phụ đạo', 'tuần']
      ) and doc_cat in ['phu_dao', 'on_thi_tnthpt']:
        category_boost = 10
      elif any(k in q_low for k in ['chính khóa', 'lớp']) and doc_cat == 'chinh_khoa':
        category_boost = 10
      elif any(
          k in q_low for k in ['thể dục', 'gdqp', 'quốc phòng']
      ) and doc_cat == 'the_duc_gdqp':
        category_boost = 10

    chunks = chunk_text(content)
    for chunk in chunks:
      chunk_lower = chunk.lower()
      body_score = sum(2 for w in words if w in chunk_lower)

      day_score = 0
      for pat in active_day_patterns:
        if re.search(pat, chunk_lower):
          day_score += 20

      if target_class and target_class in chunk_lower:
        body_score += 15

      total_score = title_score + category_boost + body_score + day_score

      if body_score > 0 or day_score > 0 or title_score > 0:
        cat_tag = cat_labels.get(doc_cat, 'TÀI LIỆU')
        display_name = filename if filename else title
        scored_chunks.append({
            'score': total_score,
            'title': f'[{cat_tag}] {display_name}',
            'time': time_info,
            'file_path': file_path,
            'text': chunk,
        })

  scored_chunks.sort(key=lambda x: x['score'], reverse=True)

  if scored_chunks:
    max_score = scored_chunks[0]['score']
    filtered_chunks = [
        c for c in scored_chunks if c['score'] >= max_score * 0.3
    ]
    return filtered_chunks[:top_k]

  return []


@app.route('/')
def home():
  return send_from_directory(BASE_DIR, 'index.html')


@app.route('/admin')
def admin_page():
  return send_from_directory(BASE_DIR, 'admin.html')


@app.route('/tailieu/<path:filename>', methods=['GET'])
def serve_file(filename):
  safe_filename = filename.replace('\\', '/').split('/')[-1]
  return send_from_directory(UPLOAD_FOLDER, safe_filename, as_attachment=False)


@app.route('/api/verify-admin', methods=['POST'])
def verify_admin():
  req = request.get_json(silent=True) or {}
  password = req.get('password', '').strip()
  if password == ADMIN_SECRET_KEY:
    return jsonify({'success': True})
  return jsonify({'success': False, 'message': 'Mật khẩu không chính xác!'}), 403


@app.route('/upload', methods=['POST'])
def upload_file():
  admin_key = request.headers.get('X-Admin-Key') or request.form.get(
      'admin_key', ''
  )
  if admin_key.strip() != ADMIN_SECRET_KEY:
    return jsonify({'success': False, 'message': 'Sai mật mã quản trị!'}), 403

  if 'file' not in request.files:
    return (
        jsonify({'success': False, 'message': 'Không tìm thấy tệp đính kèm!'}),
        400,
    )

  file = request.files['file']
  filename = file.filename
  category = request.form.get('category', 'ke_hoach')
  if not filename:
    return (
        jsonify({'success': False, 'message': 'Tên tệp không hợp lệ!'}),
        400,
    )

  save_path = os.path.join(UPLOAD_FOLDER, filename)
  file.save(save_path)

  doc_text = ''

  if filename.lower().endswith('.docx'):
    try:
      doc = Document(save_path)
      paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
      if paragraphs:
        doc_text = ' '.join(paragraphs)
    except Exception as e:
      return (
          jsonify({'success': False, 'message': f'Lỗi đọc file Word: {e}'}),
          500,
      )

  elif filename.lower().endswith('.pdf'):
    try:
      doc_text = parse_pdf_safely(save_path)
    except Exception as e:
      return (
          jsonify({'success': False, 'message': f'Lỗi đọc file PDF: {e}'}),
          500,
      )

  elif filename.lower().endswith(('.xlsx', '.xls')):
    try:
      doc_text = parse_excel_safely(save_path)
    except Exception as e:
      return (
          jsonify({'success': False, 'message': f'Lỗi đọc file Excel: {e}'}),
          500,
      )
  else:
    return (
        jsonify({
            'success': False,
            'message': 'Chỉ hỗ trợ tệp .docx, .pdf, .xlsx, .xls!',
        }),
        400,
    )

  if not doc_text:
    return (
        jsonify({
            'success': False,
            'message': 'Tệp trống hoặc không chứa nội dung chữ!',
        }),
        400,
    )

  now_str = datetime.now().strftime('%d/%m/%Y %H:%M')
  time_match = re.search(
      r'(ngày\s+\d{1,2}\s+tháng\s+\d{1,2}(?:\s+năm\s+\d{4})?|từ\s+ngày.*?đến\s+ngày.*?\d{4}|tháng\s+\d{1,2}\s+năm\s+\d{4})',
      doc_text,
      re.IGNORECASE,
  )
  time_info = time_match.group(0) if time_match else f'Nạp ngày {now_str}'

  db = load_data()
  rel_file_path = f'tailieu/{filename}'.replace('\\', '/')

  existing_index = next(
      (
          i
          for i, item in enumerate(db)
          if item.get('duong_dan_file') == rel_file_path
      ),
      -1,
  )

  new_entry = {
      'ten_file_goc': filename,
      'tieu_de': filename,
      'noi_dung': doc_text,
      'thoi_gian': time_info,
      'duong_dan_file': rel_file_path,
      'loai_tai_lieu': category,
  }

  if existing_index >= 0:
    db[existing_index] = new_entry
  else:
    db.append(new_entry)

  save_data(db)

  try:
    with open(save_path, 'rb') as f:
      push_to_github(
          f'tailieu/{filename}',
          f.read(),
          f'Giao vien nap tai lieu: {filename}',
      )
    with open(DATA_FILE, 'rb') as f:
      push_to_github('data.json', f.read(), f'Cap nhat data.json: {filename}')
  except Exception as e:
    print(f'Lỗi đồng bộ GitHub: {e}')

  return jsonify({
      'success': True,
      'message': 'Nạp tài liệu thành công!',
      'title': filename,
      'time_info': time_info,
  })


@app.route('/ask', methods=['POST'])
def ask():
  req = request.get_json(silent=True) or {}
  question = req.get('question', '').strip()
  history = req.get('history', [])

  if not question:
    return jsonify({
        'answer': 'Bạn hãy nhập câu hỏi để mình hỗ trợ nhé!',
        'source': None,
        'file_url': None,
    })

  db = load_data()
  if not db:
    return jsonify({
        'answer': (
            'Hiện tại hệ thống chưa có dữ liệu nào. Thầy cô vui lòng vào Cổng'
            ' Giáo Viên để nạp tài liệu nhé!'
        ),
        'source': None,
        'file_url': None,
    })

  history_context = ''
  if history:
    history_str_list = []
    for item in history[-6:]:
      role_name = 'Học sinh' if item.get('role') == 'user' else 'Trợ lý AI'
      text_clean = (
          re.sub(r'<[^>]+>', '', item.get('text', ''))
          .replace('\n', ' ')
          .strip()[:200]
      )
      history_str_list.append(f'{role_name}: {text_clean}')
    if history_str_list:
      history_context = (
          '=== LỊCH SỬ HỘI THOẠI VỪA DIỄN RA ===\n'
          + '\n'.join(history_str_list)
          + '\n==================================='
      )

  # ⚡ TÌM KIẾM TRỰC TIẾP THEO CÂU HỎI MỚI (TRÁNH LÀM LOÃNG TỪ KHÓA BỞI LỊCH SỬ)
  top_chunks = search_top_chunks(question, db, top_k=4)

  if not top_chunks:
    return jsonify({
        'answer': (
            'Xin lỗi bạn, mình chưa tìm thấy thông tin này trong các văn bản,'
            ' thời khóa biểu hay kế hoạch hiện có của nhà trường.'
        ),
        'source': None,
        'file_url': None,
    })

  context_blocks = []
  unique_sources = []
  unique_files = []

  for i, item in enumerate(top_chunks, 1):
    context_blocks.append(
        f"--- DỮ LIỆU {i}: {item['title']} (Thời gian: {item['time']}) ---\n{item['text']}"
    )
    if item['title'] not in unique_sources:
      unique_sources.append(item['title'])
    if item['file_path']:
      clean_p = item['file_path'].replace('\\', '/').lstrip('/')
      full_url = f'/{clean_p}'
      if full_url not in unique_files:
        unique_files.append(full_url)

  combined_context = '\n\n'.join(context_blocks)
  primary_source = ' | '.join(unique_sources)
  primary_file_url = unique_files if unique_files else None

  # ⚡ PROMPT GIÚP GEMINI ĐỌC VÀ ĐỐI SOÁT CHÍNH XÁC Ô BẢNG TKB
  prompt = f"""Bạn là Trợ lý AI học đường thân thiện, chính xác của trường THPT.
Nhiệm vụ của bạn là giải đáp thắc mắc cho học sinh dựa trên dữ liệu văn bản chính thức và LỊCH SỬ HỘI THOẠI bên dưới.

{history_context if history_context else ""}

=== DỮ LIỆU THAM KHẢO ===
{combined_context}
========================

Câu hỏi mới nhất của học sinh: "{question}"

Yêu cầu bắt buộc khi trả lời:
1. Xưng hô thân thiện ('mình' và 'bạn').
2. NÓI NỐI TIẾP VÀ HIỂU TỪ THAY THẾ:
   - Nếu học sinh dùng các từ chỉ định như "lớp đó", "thứ đó", "nó", "thầy đó", "môn đó", hãy đối soát với LỊCH SỬ HỘI THOẠI để xác định chính xác đối tượng được hỏi.
3. ĐỐI SOÁT CHÍNH XÁC TỪNG CẶP [PHÒNG] VÀ [THỨ] TRONG DỮ LIỆU TKB:
   - Dữ liệu dạng: "[Phòng P.7] | [Thứ: BA] -> Toán 12A3 (tiết 2,3) Cô Hương" nghĩa là: Phòng P.7 vào Thứ Ba học môn Toán 12A3 (tiết 2,3) do Cô Hương dạy.
   - Các từ viết tắt "HAI:", "BA:", "TƯ:", "NĂM:", "SÁU:", "BẢY:" tương ứng là Thứ 2, Thứ 3, Thứ 4, Thứ 5, Thứ 6, Thứ 7.
   - Học sinh hỏi "Thứ 5" hay "Thứ năm" thì tìm đúng dòng chứa "[Thứ: NĂM:]" hoặc "[Thứ: Thứ 5]".
4. Không đoán mò hay tự ghép thông tin giữa các phòng khác nhau. Chỉ trích xuất đúng dòng thông tin có trong dữ liệu. Trình bày bằng gạch đầu dòng rõ ràng, mạch lạc.
"""

  try:
    model = genai.GenerativeModel('gemini-3.5-flash-lite')
    response = model.generate_content(prompt)
    ai_reply = response.text.strip()
  except Exception as e:
    print(f'⚠️ Lỗi Gemini API: {e}')
    first_chunk = top_chunks[0]
    snippet = (
        first_chunk['text'][:300] + '...'
        if len(first_chunk['text']) > 300
        else first_chunk['text']
    )
    ai_reply = (
        f"**Thông tin trích xuất từ '{first_chunk['title']}':**\n- **Thời"
        f" gian:** {first_chunk['time']}\n- **Nội dung tóm tắt:** {snippet}\n\n*("
        "Bạn có thể bấm vào '📄 Xem văn bản gốc' bên dưới để đối soát chi tiết"
        ' nhé!)*'
    )

  return jsonify({
      'answer': ai_reply,
      'source': primary_source,
      'file_url': primary_file_url,
  })


@app.route('/api/documents', methods=['GET'])
def get_documents():
  db = load_data()
  cat_names = {
      'ke_hoach': '📋 Kế hoạch chung',
      'chinh_khoa': '📘 TKB Chính khóa',
      'phu_dao': '🎓 Lịch ôn thi TNTHPT',
      'on_thi_tnthpt': '🎓 Lịch ôn thi TNTHPT',
      'the_duc_gdqp': '⚽ Thể dục & GDQP',
      'lich_thi': '📝 Lịch thi',
  }
  docs_summary = []
  for idx, item in enumerate(db):
    cat_key = item.get('loai_tai_lieu', 'ke_hoach')
    file_name = (
        item.get('ten_file_goc')
        or item.get('duong_dan_file', '').split('/')[-1]
        or 'Văn bản'
    )
    docs_summary.append({
        'id': idx,
        'ten_file': file_name,
        'tieu_de': item.get('tieu_de', file_name),
        'thoi_gian': item.get('thoi_gian', 'Đang cập nhật'),
        'loai_tai_lieu': cat_names.get(cat_key, '📋 Kế hoạch chung'),
        'duong_dan_file': item.get('duong_dan_file', ''),
    })
  return jsonify({
      'success': True,
      'documents': docs_summary,
      'total': len(docs_summary),
  })


@app.route('/api/delete-doc', methods=['POST'])
def delete_document():
  admin_key = request.headers.get('X-Admin-Key') or request.json.get(
      'admin_key', ''
  )
  if admin_key.strip() != ADMIN_SECRET_KEY:
    return jsonify({'success': False, 'message': 'Sai mật mã!'}), 403

  req = request.get_json(silent=True) or {}
  doc_id = req.get('doc_id')
  db = load_data()

  if doc_id is None or not (0 <= doc_id < len(db)):
    return (
        jsonify({'success': False, 'message': 'Văn bản không tồn tại!'}),
        400,
    )

  removed_doc = db.pop(doc_id)
  save_data(db)

  rel_path = removed_doc.get('duong_dan_file', '')
  if rel_path:
    filename = rel_path.replace('\\', '/').split('/')[-1]
    file_sys_path = os.path.join(UPLOAD_FOLDER, filename)
    if os.path.exists(file_sys_path):
      try:
        os.remove(file_sys_path)
      except Exception as e:
        print(f'Lỗi xóa file: {e}')

  try:
    with open(DATA_FILE, 'rb') as f:
      push_to_github(
          'data.json',
          f.read(),
          f"Xoa van ban: {removed_doc.get('tieu_de')}",
      )
  except Exception as e:
    print(f'Lỗi đồng bộ xóa GitHub: {e}')

  return jsonify({'success': True, 'message': 'Đã xóa văn bản thành công!'})


if __name__ == '__main__':
  port = int(os.environ.get('PORT', 5000))
  app.run(host='0.0.0.0', port=port, debug=False)