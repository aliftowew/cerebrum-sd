#!/usr/bin/env python3
"""
Cerebrum-SD Converter — Membaca spreadsheet dan menghasilkan HTML interaktif.

Cara pakai:
    python convert.py

Input:  MateKu_Master_Konten.xlsx  (di folder yang sama)
Output: CerebrumSD.html            (di folder yang sama)

Edit konten di spreadsheet, lalu jalankan script ini untuk update web.
"""

import json, os, sys
from openpyxl import load_workbook

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_FILE = os.path.join(SCRIPT_DIR, 'MateKu_Master_Konten.xlsx')
OUTPUT_FILE = os.path.join(SCRIPT_DIR, 'index.html')

def read_sheet(wb, sheet_name, header_row):
    ws = wb[sheet_name]
    headers = []
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=header_row, column=col).value
        if val:
            headers.append(str(val).strip())
        else:
            headers.append(f'col_{col}')
    rows = []
    for row in range(header_row + 1, ws.max_row + 1):
        data = {}
        all_empty = True
        for i, h in enumerate(headers):
            val = ws.cell(row=row, column=i + 1).value
            if val is not None:
                all_empty = False
            data[h] = val if val is not None else ''
        if not all_empty and data.get(headers[0], ''):
            rows.append(data)
    return rows

def parse_reveals(text):
    if not text: return []
    items = []
    for part in str(text).split(';;'):
        part = part.strip()
        if '|' in part:
            pieces = part.split('|')
            if len(pieces) >= 5:
                items.append({'icon': pieces[0].strip(), 'label': pieces[1].strip(), 'result': pieces[2].strip(), 'example': pieces[3].strip(), 'color': pieces[4].strip()})
    return items

def parse_numbers(text):
    if not text: return []
    return [float(x.strip()) if '.' in str(x).strip() else int(x.strip()) for x in str(text).split(',') if x.strip()]

def main():
    if not os.path.exists(INPUT_FILE):
        print(f'ERROR: File tidak ditemukan: {INPUT_FILE}')
        sys.exit(1)

    print(f'Membaca {INPUT_FILE}...')
    wb = load_workbook(INPUT_FILE, data_only=True)

    # Read topics
    topik_rows = read_sheet(wb, 'Topik', 3)
    topics = []
    for t in topik_rows:
        topics.append({
            'id': str(t['topic_id']).strip(),
            'emoji': str(t['emoji']).strip(),
            'name': str(t['nama_topik']).strip(),
            'desc': str(t['deskripsi']).strip(),
            'fase': str(t.get('fase', 'C')).strip(),
            'order': int(t.get('urutan', 0) or 0),
        })
    topics.sort(key=lambda x: x['order'])

    # Read materi
    materi_rows = read_sheet(wb, 'Materi', 4)
    steps_by_topic = {}
    for m in materi_rows:
        tid = str(m['topic_id']).strip()
        step = {
            'type': str(m['tipe']).strip(),
            'badge': str(m.get('badge', 'konsep')).strip(),
            'title': str(m['judul']).strip(),
            'text': str(m.get('teks', '')).strip(),
            'visual': str(m.get('visual', 'none')).strip(),
        }
        # Pick challenge
        if step['type'] == 'pick-challenge':
            opts = [str(m.get(f'opsi_{c}', '')).strip() for c in 'abcd']
            opts = [o for o in opts if o]
            step['options'] = opts
            step['correct'] = int(m.get('jawaban_benar', 0) or 0)
            step['explanation'] = str(m.get('penjelasan', '')).strip()
            step['xp'] = int(m.get('xp', 10) or 10)
        # Slider challenge
        elif step['type'] == 'slider-challenge':
            step['min'] = int(m.get('slider_min', 0) or 0)
            step['max'] = int(m.get('slider_max', 100) or 100)
            step['correct'] = int(m.get('slider_correct', 0) or 0)
            step['unit'] = str(m.get('slider_unit', '')).strip()
            step['explanation'] = str(m.get('penjelasan', '')).strip()
            step['xp'] = int(m.get('xp', 15) or 15)
        # Sort challenge
        elif step['type'] == 'sort-challenge':
            step['numbers'] = parse_numbers(m.get('sort_numbers', ''))
            step['correctOrder'] = parse_numbers(m.get('sort_correct', ''))
            step['xp'] = int(m.get('xp', 15) or 15)
        # Reveal steps
        elif step['type'] == 'reveal-steps':
            step['reveals'] = parse_reveals(m.get('reveal_items', ''))
            step['summary'] = str(m.get('reveal_summary', '')).strip()
        # Visual intro / interactive-explore — no extra fields needed

        if tid not in steps_by_topic:
            steps_by_topic[tid] = []
        steps_by_topic[tid].append((int(m.get('urutan', 0) or 0), step))

    # Sort steps by order
    for tid in steps_by_topic:
        steps_by_topic[tid].sort(key=lambda x: x[0])
        steps_by_topic[tid] = [s for _, s in steps_by_topic[tid]]

    # Build final data
    app_data = []
    for t in topics:
        t['steps'] = steps_by_topic.get(t['id'], [])
        app_data.append(t)

    data_json = json.dumps(app_data, ensure_ascii=False, indent=None)

    print(f'Topik: {len(app_data)}')
    for t in app_data:
        challenges = sum(1 for s in t["steps"] if s["type"] in ("pick-challenge","slider-challenge","sort-challenge"))
        print(f'  {t["emoji"]} {t["name"]}: {len(t["steps"])} step ({challenges} tantangan)')

    # Generate HTML
    html = generate_html(data_json)

    with open(OUTPUT_FILE, 'w', encoding='utf-8') as f:
        f.write(html)

    print(f'\n✅ Berhasil! Output: {OUTPUT_FILE}')
    print(f'   Buka file tersebut di browser untuk melihat hasilnya.')

def generate_html(data_json):
    return f'''<!DOCTYPE html>
<html lang="id">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Cerebrum-SD - Bimbel Matematika SD Gratis</title>
<style>
@import url('https://fonts.googleapis.com/css2?family=Nunito:wght@400;600;700;800;900&display=swap');
*{{margin:0;padding:0;box-sizing:border-box}}
:root{{--primary:#6C63FF;--primary-dark:#5A52D5;--success:#4CAF50;--success-light:#E8F5E9;--error:#FF5252;--error-light:#FFEBEE;--warning:#FF9800;--bg:#F0F2FF;--text:#2D3436;--text-light:#636E72;--xp-bar:#FFD700;--streak:#FF6B6B}}
body{{font-family:'Nunito',sans-serif;background:var(--bg);color:var(--text);min-height:100vh}}
.navbar{{background:#fff;padding:12px 24px;display:flex;align-items:center;justify-content:space-between;box-shadow:0 2px 12px rgba(0,0,0,.06);position:sticky;top:0;z-index:100}}
.logo{{font-size:24px;font-weight:900;color:var(--primary);display:flex;align-items:center;gap:8px}}
.nav-stats{{display:flex;align-items:center;gap:20px}}
.stat-item{{display:flex;align-items:center;gap:6px;font-weight:700;font-size:15px}}
.xp-color{{color:var(--xp-bar)}}.streak-color{{color:var(--streak)}}.level-color{{color:var(--primary)}}
.container{{max-width:720px;margin:0 auto;padding:24px 16px}}
.screen{{display:none}}.screen.active{{display:block}}
.welcome-banner{{background:linear-gradient(135deg,#6C63FF,#a29bfe);border-radius:20px;padding:32px;color:#fff;margin-bottom:28px;position:relative;overflow:hidden}}
.welcome-banner::after{{content:'📐✏️🔢';position:absolute;right:20px;top:50%;transform:translateY(-50%);font-size:48px;opacity:.3}}
.welcome-banner h1{{font-size:26px;font-weight:800;margin-bottom:8px}}.welcome-banner p{{font-size:15px;opacity:.9}}
.xp-progress{{background:rgba(255,255,255,.2);border-radius:10px;height:12px;margin-top:16px;overflow:hidden}}
.xp-fill{{background:var(--xp-bar);height:100%;border-radius:10px;transition:width .5s}}
.xp-label{{font-size:13px;margin-top:6px;opacity:.85}}
.section-title{{font-size:20px;font-weight:800;margin-bottom:16px}}
.topic-grid{{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:16px;margin-bottom:32px}}
.topic-card{{background:#fff;border-radius:16px;padding:20px;cursor:pointer;transition:all .2s;border:2px solid transparent;position:relative;overflow:hidden}}
.topic-card:hover{{transform:translateY(-3px);box-shadow:0 8px 24px rgba(108,99,255,.15);border-color:var(--primary)}}
.topic-emoji{{font-size:36px;margin-bottom:10px}}.topic-name{{font-size:16px;font-weight:800;margin-bottom:4px}}
.topic-desc{{font-size:13px;color:var(--text-light);margin-bottom:12px}}
.topic-progress-bar{{background:#E8E8E8;border-radius:6px;height:8px;overflow:hidden}}
.topic-progress-fill{{background:linear-gradient(90deg,var(--primary),#a29bfe);height:100%;border-radius:6px}}
.topic-meta{{display:flex;justify-content:space-between;margin-top:8px;font-size:12px;color:var(--text-light)}}
.topic-badge{{position:absolute;top:12px;right:12px;font-size:11px;padding:3px 8px;border-radius:20px;font-weight:700}}
.badge-new{{background:#E8F5E9;color:#2E7D32}}.badge-progress{{background:#FFF3E0;color:#E65100}}
.donate-banner{{background:linear-gradient(135deg,#FF6B6B,#FF8E53);border-radius:16px;padding:24px;color:#fff;text-align:center;margin-top:20px}}
.donate-banner h3{{font-size:18px;font-weight:800;margin-bottom:6px}}.donate-banner p{{font-size:13px;opacity:.9;margin-bottom:14px}}
.donate-btn{{background:#fff;color:#FF6B6B;border:none;padding:10px 24px;border-radius:10px;font-weight:800;font-size:14px;cursor:pointer}}
.lesson-top-bar{{display:flex;align-items:center;gap:16px;margin-bottom:20px}}
.back-btn{{background:#fff;border:2px solid #E8E8E8;border-radius:12px;padding:10px 16px;cursor:pointer;font-size:16px;font-weight:700;color:var(--text);transition:all .2s}}
.back-btn:hover{{border-color:var(--primary);color:var(--primary)}}
.lesson-progress-bar{{flex:1;height:10px;background:#E0E0E0;border-radius:8px;overflow:hidden}}
.lesson-progress-fill{{height:100%;background:linear-gradient(90deg,var(--primary),#a29bfe);border-radius:8px;transition:width .4s}}
.lesson-step-count{{font-weight:700;font-size:14px;white-space:nowrap;color:var(--text-light)}}
.step-card{{background:#fff;border-radius:20px;box-shadow:0 4px 20px rgba(0,0,0,.06);margin-bottom:20px;overflow:hidden;animation:fadeUp .35s ease}}
@keyframes fadeUp{{from{{opacity:0;transform:translateY(16px)}}to{{opacity:1;transform:translateY(0)}}}}
.step-visual{{width:100%;min-height:180px;display:flex;align-items:center;justify-content:center;background:linear-gradient(135deg,#f8f9ff,#eef0ff);position:relative;overflow:hidden}}
.numberline-wrap{{width:100%;padding:30px 24px}}.numberline{{position:relative;height:60px;display:flex;align-items:center;justify-content:center}}
.nl-line{{position:absolute;top:29px;left:5%;right:5%;height:3px;background:#ccc;border-radius:2px}}
.nl-ticks{{display:flex;justify-content:space-between;width:90%;position:relative;z-index:1}}
.nl-tick{{display:flex;flex-direction:column;align-items:center;gap:6px;font-size:14px;font-weight:700;color:var(--text-light);transition:all .3s;cursor:pointer}}
.nl-tick .dot{{width:14px;height:14px;border-radius:50%;background:#ccc;transition:all .3s}}
.nl-tick.highlight .dot{{background:var(--primary);transform:scale(1.5);box-shadow:0 0 12px rgba(108,99,255,.4)}}
.nl-tick.highlight{{color:var(--primary);font-size:16px}}
.step-body{{padding:28px 28px 24px}}
.step-badge{{display:inline-block;padding:4px 12px;border-radius:20px;font-size:12px;font-weight:700;margin-bottom:14px}}
.badge-konsep{{background:#EDE7F6;color:#5E35B1}}.badge-tantangan{{background:#FFF3E0;color:#E65100}}
.badge-eksplorasi{{background:#E3F2FD;color:#1565C0}}.badge-latihan{{background:#E8F5E9;color:#2E7D32}}
.step-title{{font-size:20px;font-weight:800;margin-bottom:12px;line-height:1.3}}
.step-text{{font-size:15px;line-height:1.75;margin-bottom:16px;color:#444}}
.step-text strong{{color:var(--text)}}
.highlight-box{{background:#F3F0FF;border-radius:12px;padding:16px 20px;margin:16px 0;border-left:4px solid var(--primary)}}
.highlight-box p{{margin:0;font-size:15px;line-height:1.6}}
.ic-options{{display:flex;flex-wrap:wrap;gap:10px}}
.ic-opt{{padding:12px 22px;border:2px solid #E0E0E0;border-radius:12px;background:#fff;cursor:pointer;font-size:15px;font-weight:600;transition:all .2s;min-width:80px;text-align:center}}
.ic-opt:hover:not(.ic-disabled){{border-color:var(--primary);background:#F0F0FF}}
.ic-opt.ic-correct{{border-color:var(--success);background:var(--success-light);color:#2E7D32;pointer-events:none}}
.ic-opt.ic-wrong{{border-color:var(--error);background:var(--error-light);color:#C62828;pointer-events:none;animation:shake .35s}}
.ic-opt.ic-disabled{{opacity:.5;pointer-events:none}}
@keyframes shake{{0%,100%{{transform:translateX(0)}}25%{{transform:translateX(-5px)}}75%{{transform:translateX(5px)}}}}
.ic-feedback{{margin-top:14px;padding:12px 16px;border-radius:10px;font-size:14px;line-height:1.6;display:none}}
.ic-feedback.show{{display:block;animation:fadeUp .3s ease}}
.ic-feedback.correct{{background:var(--success-light);border:1px solid var(--success)}}
.ic-feedback.wrong{{background:var(--error-light);border:1px solid var(--error)}}
.interactive-input{{display:flex;align-items:center;gap:16px;margin:16px 0;flex-wrap:wrap}}
.ii-slider{{-webkit-appearance:none;width:200px;height:8px;border-radius:4px;background:#E0E0E0;outline:none}}
.ii-slider::-webkit-slider-thumb{{-webkit-appearance:none;width:24px;height:24px;border-radius:50%;background:var(--primary);cursor:pointer;box-shadow:0 2px 8px rgba(108,99,255,.3)}}
.ii-value{{font-size:24px;font-weight:900;color:var(--primary);min-width:60px;text-align:center}}
.drag-zone{{display:flex;gap:8px;flex-wrap:wrap;margin:12px 0;min-height:52px;padding:10px;border:2px dashed #ccc;border-radius:12px;align-items:center}}
.drag-item{{padding:10px 18px;border-radius:10px;font-weight:700;font-size:15px;cursor:pointer;transition:all .2s;user-select:none}}
.drag-item.source{{background:#F0F0FF;border:2px solid #D0D0FF;color:var(--primary)}}
.drag-item.source:hover{{background:#E0E0FF;transform:scale(1.05)}}
.drag-item.placed{{background:var(--primary);color:#fff;border:none}}
.drag-item.correct-place{{background:var(--success)}}.drag-item.wrong-place{{background:var(--error);animation:shake .35s}}
.continue-btn{{background:var(--primary);color:#fff;border:none;border-radius:14px;padding:16px 0;font-size:16px;font-weight:800;cursor:pointer;width:100%;transition:all .2s;margin-top:8px}}
.continue-btn:hover{{background:var(--primary-dark)}}.continue-btn:disabled{{background:#ccc;cursor:not-allowed}}
.results-card{{background:#fff;border-radius:20px;padding:40px;text-align:center;box-shadow:0 4px 20px rgba(0,0,0,.06)}}
.results-emoji{{font-size:72px;margin-bottom:16px}}.results-title{{font-size:28px;font-weight:900;margin-bottom:8px}}
.results-subtitle{{font-size:16px;color:var(--text-light);margin-bottom:28px}}
.results-stats{{display:flex;justify-content:center;gap:32px;margin-bottom:28px}}
.result-stat-num{{font-size:32px;font-weight:900;color:var(--primary)}}.result-stat-label{{font-size:13px;color:var(--text-light)}}
.results-xp{{background:linear-gradient(135deg,#FFD700,#FFA000);color:#fff;padding:14px 28px;border-radius:14px;font-size:20px;font-weight:800;display:inline-block;margin-bottom:24px}}
.results-btns{{display:flex;gap:12px;justify-content:center;flex-wrap:wrap}}
.result-btn{{padding:14px 28px;border-radius:14px;font-size:15px;font-weight:700;cursor:pointer;border:2px solid transparent;transition:all .2s}}
.result-btn.primary{{background:var(--primary);color:#fff}}.result-btn.primary:hover{{background:var(--primary-dark)}}
.result-btn.secondary{{background:#fff;border-color:#E8E8E8;color:var(--text)}}
.xp-popup{{position:fixed;top:80px;right:20px;background:linear-gradient(135deg,#FFD700,#FFA000);color:#fff;padding:12px 24px;border-radius:12px;font-weight:800;font-size:18px;z-index:200;animation:slideInRight .3s ease,fadeOut .5s ease 1.5s forwards;box-shadow:0 4px 16px rgba(255,215,0,.4)}}
@keyframes slideInRight{{from{{transform:translateX(100px);opacity:0}}to{{transform:translateX(0);opacity:1}}}}
@keyframes fadeOut{{to{{opacity:0;transform:translateY(-20px)}}}}
@media(max-width:600px){{.container{{padding:16px 10px}}.step-body{{padding:20px 18px 18px}}.ic-options{{flex-direction:column}}.nav-stats{{gap:10px}}.stat-item{{font-size:13px}}}}
</style>
</head>
<body>
<nav class="navbar">
  <div class="logo"><span>🧠</span><span>Cerebrum-SD</span></div>
  <div class="nav-stats">
    <div class="stat-item xp-color"><span>⭐</span><span id="nav-xp">0 XP</span></div>
    <div class="stat-item streak-color"><span>🔥</span><span id="nav-streak">1 hari</span></div>
    <div class="stat-item level-color"><span>🏆</span><span id="nav-level">Level 1</span></div>
  </div>
</nav>
<div class="container">
  <div id="home-screen" class="screen active">
    <div class="welcome-banner">
      <h1>Halo, Pejuang Matematika! 👋</h1>
      <p>Belajar interaktif hari ini dan raih streak-mu!</p>
      <div class="xp-progress"><div class="xp-fill" id="home-xp-fill" style="width:0%"></div></div>
      <div class="xp-label"><span id="home-xp-text">0</span> / 200 XP untuk Level 2</div>
    </div>
    <div class="section-title">📚 Pilih Topik — Kelas 5-6</div>
    <div class="topic-grid" id="topic-grid"></div>
    <div class="donate-banner">
      <h3>❤️ Suka Cerebrum-SD? Bantu Kami Berkembang!</h3>
      <p>Cerebrum-SD 100% gratis. Donasimu membantu membuat lebih banyak konten berkualitas.</p>
      <button class="donate-btn" onclick="alert('Terima kasih! Fitur donasi segera hadir. 🙏')">Donasi Sekarang</button>
    </div>
  </div>
  <div id="lesson-screen" class="screen">
    <div class="lesson-top-bar">
      <button class="back-btn" onclick="confirmExit()">✕</button>
      <div class="lesson-progress-bar"><div class="lesson-progress-fill" id="lesson-prog-fill"></div></div>
      <div class="lesson-step-count" id="lesson-step-count"></div>
    </div>
    <div id="step-container"></div>
    <button class="continue-btn" id="continue-btn" onclick="nextStep()" disabled>Lanjut →</button>
  </div>
  <div id="results-screen" class="screen"><div class="results-card" id="results-card"></div></div>
</div>
<script>
// ===== DATA FROM SPREADSHEET =====
const topics = {data_json};

// ===== STATE =====
const S = {{xp:0,streak:1,level:1,xpNext:200,topicProg:{{}},curTopic:null,curStep:0,stepXP:0,totalChallenges:0,correctChallenges:0}};

// ===== VISUALS =====
const VISUALS = {{
  'numberline': () => {{
    let h = '<div class="numberline-wrap"><div class="numberline"><div class="nl-line"></div><div class="nl-ticks">';
    for(let i=-5;i<=5;i++) h+=`<div class="nl-tick" id="nlt-${{i}}" onclick="highlightTick(${{i}})" style="cursor:pointer"><div class="dot"></div>${{i}}</div>`;
    return h+'</div></div><div id="nl-info" style="text-align:center;margin-top:14px;font-size:15px;font-weight:700;min-height:24px;color:var(--primary)"></div></div>';
  }},
  'numberline-interactive': () => VISUALS['numberline'](),
  'thermometer': () => '<div style="text-align:center;padding:24px"><div style="font-size:64px;margin-bottom:8px">🌡️</div><div style="font-size:48px;font-weight:900;color:#1565C0">-5°C</div><div style="font-size:13px;color:var(--text-light);margin-top:4px">Puncak Gunung</div></div>',
  'fraction-pie': () => '<div style="text-align:center;padding:24px"><svg width="180" height="180" viewBox="0 0 100 100"><circle cx="50" cy="50" r="45" fill="#E8E8E8" stroke="#ccc" stroke-width="1"/><path d="M50,50 L50,5 A45,45 0 1,1 18.18,81.82 Z" fill="#6C63FF" opacity="0.85"/></svg><div style="font-size:28px;font-weight:900;margin-top:12px;color:var(--primary)">3/4 pizza</div></div>',
  'percent-grid': () => {{
    const tricks=[{{p:'50%',t:'÷ 2',c:'#6C63FF'}},{{p:'25%',t:'÷ 4',c:'#FF9800'}},{{p:'10%',t:'÷ 10',c:'#4CAF50'}},{{p:'5%',t:'÷ 20',c:'#E91E63'}},{{p:'1%',t:'÷ 100',c:'#9C27B0'}},{{p:'75%',t:'÷4 × 3',c:'#00BCD4'}}];
    let h='<div style="padding:24px;text-align:center"><div style="display:inline-grid;grid-template-columns:repeat(3,1fr);gap:12px">';
    tricks.forEach(t=>h+=`<div style="background:${{t.c}}15;border:2px solid ${{t.c}}40;border-radius:12px;padding:14px 10px;min-width:90px"><div style="font-size:22px;font-weight:900;color:${{t.c}}">${{t.p}}</div><div style="font-size:13px;color:#666;margin-top:2px">${{t.t}}</div></div>`);
    return h+'</div></div>';
  }},
  'ratio-blocks': () => '<div style="padding:24px;text-align:center"><div style="display:flex;align-items:end;gap:24px;justify-content:center"><div><div style="display:flex;gap:4px">'+('<div style="width:32px;height:32px;background:#FF6B6B;border-radius:6px"></div>').repeat(3)+'</div><div style="font-weight:800;margin-top:6px;color:#FF6B6B">3 Apel</div></div><div style="font-size:28px;font-weight:900;color:#999">:</div><div><div style="display:flex;gap:4px">'+('<div style="width:32px;height:32px;background:#FFA726;border-radius:6px"></div>').repeat(4)+'</div><div style="font-weight:800;margin-top:6px;color:#FFA726">4 Jeruk</div></div></div><div style="margin-top:16px;font-size:24px;font-weight:900;color:var(--primary)">Rasio = 3 : 4</div></div>',
  'area-grid': () => {{
    let h='<div style="padding:24px;text-align:center"><div style="display:inline-grid;grid-template-columns:repeat(4,36px);gap:3px">';
    for(let i=1;i<=12;i++) h+=`<div style="width:36px;height:36px;background:#6C63FFcc;border-radius:4px;display:flex;align-items:center;justify-content:center;color:#fff;font-weight:700;font-size:11px">${{i}}</div>`;
    return h+'</div><div style="margin-top:12px;font-size:18px;font-weight:900;color:var(--primary)">4 × 3 = 12 cm²</div></div>';
  }},
  'variable-box': () => '<div style="padding:30px;text-align:center"><div style="display:flex;align-items:center;justify-content:center;gap:12px;font-size:36px;font-weight:900"><div style="width:60px;height:60px;background:linear-gradient(135deg,#6C63FF,#a29bfe);border-radius:14px;display:flex;align-items:center;justify-content:center;color:#fff;box-shadow:0 4px 12px rgba(108,99,255,.3)">x</div><span>+ 7 = 15</span></div><div style="margin-top:16px;font-size:16px;color:var(--text-light);font-weight:600">Apa isi kotak misteri?</div></div>',
  'coord-grid': () => '<div style="padding:20px;text-align:center"><svg width="200" height="200" viewBox="-10 -10 220 220"><line x1="0" y1="200" x2="200" y2="200" stroke="#ccc" stroke-width="2"/><line x1="0" y1="0" x2="0" y2="200" stroke="#ccc" stroke-width="2"/>'+[1,2,3,4,5].map(i=>`<line x1="${{i*40}}" y1="0" x2="${{i*40}}" y2="200" stroke="#eee"/><line x1="0" y1="${{200-i*40}}" x2="200" y2="${{200-i*40}}" stroke="#eee"/><text x="${{i*40}}" y="218" text-anchor="middle" font-size="12" fill="#999">${{i}}</text><text x="-8" y="${{204-i*40}}" text-anchor="end" font-size="12" fill="#999">${{i}}</text>`).join('')+'<circle cx="120" cy="40" r="8" fill="#6C63FF"/><text x="130" y="36" font-size="14" font-weight="800" fill="#6C63FF">(3, 4)</text><line x1="0" y1="200" x2="120" y2="200" stroke="#6C63FF" stroke-width="2" stroke-dasharray="6"/><line x1="120" y1="200" x2="120" y2="40" stroke="#6C63FF" stroke-width="2" stroke-dasharray="6"/><text x="100" y="180" font-size="20">🏴‍☠️</text></svg></div>',
}};

function renderVisualHTML(key){{
  if(!key||key==='none') return '';
  const fn=VISUALS[key];
  return fn ? '<div class="step-visual">'+fn()+'</div>' : '';
}}

function highlightTick(n){{
  document.querySelectorAll('.nl-tick').forEach(t=>t.classList.remove('highlight'));
  const el=document.getElementById('nlt-'+n);
  if(el) el.classList.add('highlight');
  const info=n<0?`${{n}} adalah bilangan <strong>negatif</strong> — ${{Math.abs(n)}} satuan di kiri nol`:n>0?`${{n}} adalah bilangan <strong>positif</strong> — ${{n}} satuan di kanan nol`:'0 adalah titik tengah — batas positif dan negatif';
  const el2=document.getElementById('nl-info');
  if(el2) el2.innerHTML=info;
}}

// ===== RENDER =====
function renderHome(){{
  const g=document.getElementById('topic-grid');g.innerHTML='';
  topics.forEach((t,i)=>{{
    const p=S.topicProg[t.id]||0;const ch=t.steps.filter(s=>['pick-challenge','slider-challenge','sort-challenge'].includes(s.type)).length;
    g.innerHTML+=`<div class="topic-card" style="animation:fadeUp .3s ease ${{i*.05}}s both" onclick="openTopic('${{t.id}}')">
      <span class="topic-badge ${{p>0?'badge-progress':'badge-new'}}">${{p>0?'Lanjutkan':'Baru'}}</span>
      <div class="topic-emoji">${{t.emoji}}</div><div class="topic-name">${{t.name}}</div><div class="topic-desc">${{t.desc}}</div>
      <div class="topic-progress-bar"><div class="topic-progress-fill" style="width:${{p}}%"></div></div>
      <div class="topic-meta"><span>${{t.steps.length}} langkah · ${{ch}} tantangan</span><span>${{p}}%</span></div></div>`;
  }});
  updateNav();
}}

function openTopic(id){{
  S.curTopic=topics.find(t=>t.id===id);S.curStep=0;S.stepXP=0;S.totalChallenges=0;S.correctChallenges=0;
  showScreen('lesson');renderStep();
}}

function renderStep(){{
  const t=S.curTopic,step=t.steps[S.curStep],total=t.steps.length;
  document.getElementById('lesson-prog-fill').style.width=`${{(S.curStep/total)*100}}%`;
  document.getElementById('lesson-step-count').textContent=`${{S.curStep+1}} / ${{total}}`;
  const btn=document.getElementById('continue-btn');btn.disabled=true;
  btn.textContent=S.curStep<total-1?'Lanjut →':'Lihat Hasil 🎉';
  const c=document.getElementById('step-container');
  const badgeMap={{konsep:'💡 Konsep',tantangan:'🎯 Tantangan',eksplorasi:'🔍 Eksplorasi',latihan:'✏️ Latihan'}};
  let html='<div class="step-card">'+renderVisualHTML(step.visual)+'<div class="step-body">';
  html+=`<span class="step-badge badge-${{step.badge}}">${{badgeMap[step.badge]||step.badge}}</span>`;
  html+=`<div class="step-title">${{step.title}}</div>`;
  if(step.text) html+=`<div class="step-text">${{step.text}}</div>`;

  if(step.type==='visual-intro'||step.type==='interactive-explore'){{
    html+='</div></div>';c.innerHTML=html;btn.disabled=false;
  }}
  else if(step.type==='sort-challenge'){{
    html+='<div class="drag-zone" id="answer-zone"><em style="color:#aaa;font-weight:400">Klik angka sesuai urutan...</em></div>';
    html+='<div style="display:flex;gap:8px;flex-wrap:wrap" id="source-zone">';
    const shuf=[...step.numbers].sort(()=>Math.random()-.5);
    shuf.forEach(n=>html+=`<div class="drag-item source" onclick="pickSort(this,${{n}})">${{n}}</div>`);
    html+='</div><div class="ic-feedback" id="sort-feedback"></div></div></div>';
    c.innerHTML=html;c._sortPicked=[];c._sortCorrect=step.correctOrder;c._sortXP=step.xp||15;S.totalChallenges++;
  }}
  else if(step.type==='slider-challenge'){{
    html+=`<div class="interactive-input"><input type="range" class="ii-slider" id="slider-input" min="${{step.min}}" max="${{step.max}}" value="${{step.min}}" oninput="updateSlider()"><div class="ii-value" id="slider-val">${{step.min}}${{step.unit}}</div></div>`;
    html+=`<button class="continue-btn" style="background:#FF9800;margin-top:12px" onclick="checkSlider()" id="check-slider-btn">Cek Jawaban!</button>`;
    html+='<div class="ic-feedback" id="slider-feedback"></div></div></div>';
    c.innerHTML=html;c._sliderCorrect=step.correct;c._sliderUnit=step.unit||'';c._sliderExp=step.explanation||'';c._sliderXP=step.xp||15;S.totalChallenges++;
  }}
  else if(step.type==='reveal-steps'){{
    html+='<div id="reveals-container">';
    (step.reveals||[]).forEach((r,i)=>{{
      html+=`<div id="reveal-${{i}}" style="display:${{i===0?'block':'none'}};margin-bottom:12px;animation:fadeUp .3s ease"><div style="background:${{r.color}}11;border-left:4px solid ${{r.color}};border-radius:10px;padding:16px 20px;display:flex;align-items:center;gap:16px"><span style="font-size:32px">${{r.icon}}</span><div><div style="font-weight:800;font-size:15px;color:${{r.color}}">${{r.label}} ${{r.result}}</div><div style="font-size:14px;color:#666;margin-top:4px">${{r.example}}</div></div></div></div>`;
    }});
    html+='</div>';
    if((step.reveals||[]).length>1) html+='<button class="continue-btn" style="background:#FF9800;margin-top:8px" id="reveal-more-btn" onclick="revealNext()">Selanjutnya ▼</button>';
    html+=`<div id="reveal-summary" style="display:${{(step.reveals||[]).length<=1?'block':'none'}};margin-top:16px"><div class="highlight-box"><p>${{step.summary||''}}</p></div></div></div></div>`;
    c.innerHTML=html;c._revealIdx=0;c._revealTotal=(step.reveals||[]).length;
    if((step.reveals||[]).length<=1) btn.disabled=false;
  }}
  else if(step.type==='pick-challenge'){{
    const letters=['A','B','C','D'];
    html+='<div class="ic-options" id="pick-options">';
    (step.options||[]).forEach((o,i)=>html+=`<div class="ic-opt" onclick="pickAnswer(${{i}})">${{letters[i]}}. ${{o}}</div>`);
    html+='</div><div class="ic-feedback" id="pick-feedback"></div></div></div>';
    c.innerHTML=html;c._pickCorrect=step.correct||0;c._pickExp=step.explanation||'';c._pickXP=step.xp||10;S.totalChallenges++;
  }}
}}

// ===== INTERACTIONS =====
function pickSort(el,n){{
  const c=document.getElementById('step-container');c._sortPicked.push(n);
  el.classList.add('placed');el.style.pointerEvents='none';
  const zone=document.getElementById('answer-zone');
  if(c._sortPicked.length===1) zone.innerHTML='';
  const item=document.createElement('div');item.className='drag-item placed';item.textContent=n;zone.appendChild(item);
  if(c._sortPicked.length===c._sortCorrect.length){{
    const ok=c._sortPicked.every((v,i)=>v===c._sortCorrect[i]);
    const fb=document.getElementById('sort-feedback');
    if(ok){{fb.className='ic-feedback correct show';fb.innerHTML=`✅ <strong>Benar!</strong> +${{c._sortXP}} XP`;S.stepXP+=c._sortXP;S.correctChallenges++;zone.querySelectorAll('.drag-item').forEach(d=>d.classList.add('correct-place'));showXP(c._sortXP);}}
    else{{fb.className='ic-feedback wrong show';fb.innerHTML=`❌ Urutan benar: <strong>${{c._sortCorrect.join(', ')}}</strong>`;zone.querySelectorAll('.drag-item').forEach(d=>d.classList.add('wrong-place'));}}
    document.getElementById('continue-btn').disabled=false;
  }}
}}
function updateSlider(){{const c=document.getElementById('step-container');document.getElementById('slider-val').textContent=document.getElementById('slider-input').value+c._sliderUnit;}}
function checkSlider(){{
  const c=document.getElementById('step-container'),v=parseInt(document.getElementById('slider-input').value),fb=document.getElementById('slider-feedback');
  document.getElementById('check-slider-btn').style.display='none';
  if(v===c._sliderCorrect){{fb.className='ic-feedback correct show';fb.innerHTML=`✅ <strong>Tepat!</strong> +${{c._sliderXP}} XP<br>${{c._sliderExp}}`;S.stepXP+=c._sliderXP;S.correctChallenges++;showXP(c._sliderXP);}}
  else{{fb.className='ic-feedback wrong show';fb.innerHTML=`❌ Jawaban benar: <strong>${{c._sliderCorrect}}${{c._sliderUnit}}</strong><br>${{c._sliderExp}}`;}}
  document.getElementById('slider-input').disabled=true;document.getElementById('continue-btn').disabled=false;
}}
function revealNext(){{
  const c=document.getElementById('step-container');c._revealIdx++;
  if(c._revealIdx<c._revealTotal){{document.getElementById('reveal-'+c._revealIdx).style.display='block';
    if(c._revealIdx>=c._revealTotal-1){{document.getElementById('reveal-more-btn').style.display='none';document.getElementById('reveal-summary').style.display='block';document.getElementById('continue-btn').disabled=false;}}
  }}
}}
function pickAnswer(idx){{
  const c=document.getElementById('step-container'),opts=document.querySelectorAll('#pick-options .ic-opt'),fb=document.getElementById('pick-feedback');
  opts.forEach(o=>o.classList.add('ic-disabled'));
  if(idx===c._pickCorrect){{opts[idx].classList.add('ic-correct');fb.className='ic-feedback correct show';fb.innerHTML=`✅ <strong>Benar!</strong> +${{c._pickXP}} XP<br>${{c._pickExp}}`;S.stepXP+=c._pickXP;S.correctChallenges++;showXP(c._pickXP);}}
  else{{opts[idx].classList.add('ic-wrong');opts[c._pickCorrect].classList.add('ic-correct');fb.className='ic-feedback wrong show';fb.innerHTML=`❌ <strong>Belum tepat.</strong><br>${{c._pickExp}}`;}}
  document.getElementById('continue-btn').disabled=false;
}}

// ===== NAV =====
function nextStep(){{S.curStep++;if(S.curStep>=S.curTopic.steps.length)showResults();else{{renderStep();window.scrollTo({{top:0,behavior:'smooth'}});}}}}
function showResults(){{
  S.xp+=S.stepXP;if(S.xp>=S.xpNext){{S.level++;S.xp-=S.xpNext;S.xpNext=Math.round(S.xpNext*1.5);}}
  const pct=S.totalChallenges>0?Math.round((S.correctChallenges/S.totalChallenges)*100):100;
  S.topicProg[S.curTopic.id]=Math.min(100,(S.topicProg[S.curTopic.id]||0)+Math.max(pct,20));
  let emoji,title,sub;
  if(pct===100){{emoji='🏆';title='Sempurna!';sub='Semua tantangan dijawab benar!';}}
  else if(pct>=70){{emoji='🌟';title='Hebat!';sub='Pemahaman yang sangat baik!';}}
  else if(pct>=40){{emoji='💪';title='Bagus!';sub='Terus berlatih ya!';}}
  else{{emoji='📖';title='Ayo Coba Lagi!';sub='Pelajari materinya sekali lagi.';}}
  document.getElementById('results-card').innerHTML=`<div class="results-emoji">${{emoji}}</div><div class="results-title">${{title}}</div><div class="results-subtitle">${{sub}}</div><div class="results-stats"><div><div class="result-stat-num">${{S.correctChallenges}}/${{S.totalChallenges}}</div><div class="result-stat-label">Tantangan Benar</div></div><div><div class="result-stat-num">${{pct}}%</div><div class="result-stat-label">Akurasi</div></div></div><div class="results-xp">⭐ +${{S.stepXP}} XP</div><div class="results-btns"><button class="result-btn primary" onclick="openTopic('${{S.curTopic.id}}')">🔄 Ulangi</button><button class="result-btn secondary" onclick="showScreen('home')">🏠 Beranda</button></div>`;
  showScreen('results');updateNav();
}}
function showScreen(name){{document.querySelectorAll('.screen').forEach(s=>s.classList.remove('active'));document.getElementById(name+'-screen').classList.add('active');if(name==='home')renderHome();window.scrollTo(0,0);}}
function confirmExit(){{if(confirm('Yakin keluar? Progres lesson ini akan hilang.'))showScreen('home');}}
function updateNav(){{document.getElementById('nav-xp').textContent=S.xp+' XP';document.getElementById('nav-streak').textContent=S.streak+' hari';document.getElementById('nav-level').textContent='Level '+S.level;const p=Math.round((S.xp/S.xpNext)*100);const f=document.getElementById('home-xp-fill');const t=document.getElementById('home-xp-text');if(f)f.style.width=p+'%';if(t)t.textContent=S.xp;}}
function showXP(xp){{const p=document.createElement('div');p.className='xp-popup';p.textContent='⭐ +'+xp+' XP';document.body.appendChild(p);setTimeout(()=>p.remove(),2200);}}
renderHome();
</script>
</body>
</html>'''

if __name__ == '__main__':
    main()
