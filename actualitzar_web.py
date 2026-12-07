import zipfile
import xml.etree.ElementTree as ET
import json
import os
import datetime

EXCEL_FILE = 'Campionat Alevins.xlsx'
HTML_FILE = 'Torneig_FCB_Directe.html'

def col_letter(ref):
    return ''.join([c for c in ref if c.isalpha()])

def parse_xlsx(fname):
    with zipfile.ZipFile(fname) as z:
        ss = []
        if 'xl/sharedStrings.xml' in z.namelist():
            ss_xml = ET.fromstring(z.read('xl/sharedStrings.xml'))
            ss = [''.join(si.itertext()) for si in ss_xml.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si')]
        wb_xml = ET.fromstring(z.read('xl/workbook.xml'))
        rels_xml = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rels = {r.attrib['Id']: r.attrib['Target'] for r in rels_xml}
        out = {}
        for s in wb_xml.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}sheet'):
            name = s.attrib.get('name').strip()
            rid = s.attrib.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id')
            target = 'xl/' + rels[rid]
            sheet_xml = ET.fromstring(z.read(target))
            rows = {}
            for row in sheet_xml.findall('.//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}row'):
                r_num = int(row.attrib.get('r'))
                r_dict = {}
                for c in row.findall('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}c'):
                    ref = c.attrib.get('r')
                    col = col_letter(ref)
                    t = c.attrib.get('t')
                    v = c.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v')
                    val = v.text if v is not None else None
                    if t == 's' and val is not None:
                        val = ss[int(val)]
                    if val is not None:
                        r_dict[col] = val.strip() if isinstance(val, str) else val
                if r_dict:
                    rows[r_num] = r_dict
            out[name] = rows
        return out

def extract_tournament_data(raw):
    group_sheets = [
        ('Grup A – DIKA MEM', 'Grup A · Dika Mem', '08:45h - 10:45h · Ciutat Esportiva (Pistes Handbol, Bàsquet, Futsal)', '#FF7043'),
        ('GRUP B - BLAŽ JANC', 'Grup B · Blaž Janc', '09:00h - 11:00h · Ciutat Esportiva (Pistes Handbol, Bàsquet, Futsal)', '#66BB6A'),
        ('GRUP C - EMIL NIELSEN', 'Grup C · Emil Nielsen', '11:15h - 13:15h · Ciutat Esportiva (Pistes Handbol, Bàsquet, Futsal)', '#42A5F5'),
        ('GRUP D - LUIS FRADE', 'Grup D · Luis Frade', '11:30h - 13:30h · Ciutat Esportiva (Pistes Handbol, Bàsquet, Futsal)', '#AB47BC'),
        ('GRUP E - N’GUESSAN', 'Grup E · N’Guessan', '11:15h - 14:15h · Pavelló del Mig (St. Joan Despí) i Ciutat Esportiva', '#78909C')
    ]

    # Horaris i pistes de la fase de grups (segons ordre dels 15 partits de cada grup)
    # En un grup de 6 equips, hi ha 5 jornades de 3 partits (Pista Handbol, Pista Bàsquet, Pista Futsal)
    pistes_ce = ['Pista Handbol', 'Pista Bàsquet', 'Pista Futsal']
    horaris_grup = {
        'Grup A': ['08:45', '09:15', '09:45', '10:15', '10:45'],
        'Grup B': ['09:00', '09:30', '10:00', '10:30', '11:00'],
        'Grup C': ['11:15', '11:45', '12:15', '12:45', '13:15'],
        'Grup D': ['11:30', '12:00', '12:30', '13:00', '13:30'],
        'Grup E': ['11:15', '12:00', '13:45', '14:00', '14:15']
    }

    groups = []
    all_teams = set()

    for idx_g, (sheet_key, display_name, schedule_info, color) in enumerate(group_sheets):
        sheet = None
        for k in raw:
            if k.strip() == sheet_key.strip() or k[:6] == sheet_key[:6]:
                sheet = raw[k]
                break
        if not sheet:
            continue

        g_short = f"Grup {chr(65+idx_g)}"
        matches = []
        for r in range(3, 18):
            if r in sheet and 'B' in sheet[r] and 'E' in sheet[r]:
                m_idx = r - 3
                m_num = sheet[r].get('A', str(r-2))
                home = sheet[r].get('B', '')
                away = sheet[r].get('E', '')
                gh = sheet[r].get('C', '')
                ga = sheet[r].get('D', '')
                all_teams.add(home)
                all_teams.add(away)
                round_idx = m_idx // 3
                court_idx = m_idx % 3
                hora = horaris_grup.get(g_short, ['--:--']*5)[min(round_idx, 4)]
                if g_short == 'Grup E' and m_idx < 6:
                    pista = 'Pavelló St. Joan Despí'
                    hora_e = ['11:15', '11:30', '11:45', '12:00', '12:15', '12:30'][m_idx]
                    hora = hora_e
                else:
                    pista = pistes_ce[court_idx]

                matches.append({
                    'num': int(float(m_num)) if m_num.replace('.','',1).isdigit() else m_num,
                    'home': home,
                    'away': away,
                    'gh': int(float(gh)) if gh != '' else None,
                    'ga': int(float(ga)) if ga != '' else None,
                    'group': display_name,
                    'group_short': g_short,
                    'time': hora,
                    'court': pista
                })

        standings = []
        for r in range(21, 27):
            if r in sheet and 'A' in sheet[r]:
                team = sheet[r].get('A', '')
                all_teams.add(team)
                standings.append({
                    'pos': int(float(sheet[r].get('J', r-20))),
                    'team': team,
                    'pj': int(float(sheet[r].get('B', 0))),
                    'pg': int(float(sheet[r].get('C', 0))),
                    'pe': int(float(sheet[r].get('D', 0))),
                    'pp': int(float(sheet[r].get('E', 0))),
                    'gf': int(float(sheet[r].get('F', 0))),
                    'gc': int(float(sheet[r].get('G', 0))),
                    'dg': int(float(sheet[r].get('H', 0))),
                    'pts': int(float(sheet[r].get('I', 0)))
                })
        standings.sort(key=lambda x: x['pos'])
        groups.append({
            'id': g_short,
            'name': display_name,
            'info': schedule_info,
            'color': color,
            'matches': matches,
            'standings': standings
        })

    def parse_cup(sheet_prefix, cup_name):
        sheet = None
        for k in raw:
            if k.startswith(sheet_prefix):
                sheet = raw[k]
                break
        if not sheet:
            return []
        cup_matches = []
        for r in sorted(sheet.keys()):
            if r < 3:
                continue
            row = sheet[r]
            if 'A' in row and 'C' in row and 'D' in row:
                gh = row.get('E', '')
                ga = row.get('F', '')
                cup_matches.append({
                    'cup': cup_name,
                    'round': row.get('A', ''),
                    'code': row.get('B', ''),
                    'home': row.get('C', ''),
                    'away': row.get('D', ''),
                    'gh': int(float(gh)) if gh != '' else None,
                    'ga': int(float(ga)) if ga != '' else None,
                    'winner': row.get('G', '')
                })
        return cup_matches

    copa_ludovic = parse_cup('COPA LUDOVIC', 'Copa Ludovic Fabregas')
    copa_dika = parse_cup('COPA DIKA MEM', 'Copa Dika Mem')

    # Check which teams qualified for which cup
    ludovic_teams = set()
    for m in copa_ludovic:
        ludovic_teams.add(m['home'])
        ludovic_teams.add(m['away'])

    for g in groups:
        for s in g['standings']:
            s['cup'] = 'Copa Ludovic Fabregas' if s['team'] in ludovic_teams else 'Copa Dika Mem'

    return {
        'updated_at': datetime.datetime.now().strftime('%d/%m/%Y a les %H:%M:%S'),
        'excel_source': EXCEL_FILE,
        'groups': groups,
        'copa_ludovic': copa_ludovic,
        'copa_dika': copa_dika,
        'teams': sorted(list(all_teams))
    }

HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="ca">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Torneig de Nadal Handbol Aleví 2025 · FC Barcelona</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap" rel="stylesheet">
  <style>
    :root {
      --fcb-blue: #004D98;
      --fcb-navy: #0a0e27;
      --fcb-dark: #111633;
      --fcb-card: #181f42;
      --fcb-card-hover: #1f2854;
      --fcb-red: #A50044;
      --fcb-gold: #EDBB00;
      --fcb-yellow: #ffde00;
      --text-main: #f8fafc;
      --text-muted: #94a3b8;
      --border: rgba(255, 255, 255, 0.1);
      --green: #10b981;
      --blue-badge: #3b82f6;
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
    }

    body {
      font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif;
      background-color: var(--fcb-navy);
      background-image: 
        radial-gradient(circle at 10% 0%, rgba(165, 0, 68, 0.28) 0%, transparent 45%),
        radial-gradient(circle at 90% 0%, rgba(0, 77, 152, 0.35) 0%, transparent 50%);
      color: var(--text-main);
      min-height: 100vh;
      padding-bottom: 60px;
    }

    /* Barra superior blaugrana */
    .stripes {
      height: 6px;
      background: repeating-linear-gradient(
        90deg,
        var(--fcb-blue) 0px,
        var(--fcb-blue) 40px,
        var(--fcb-red) 40px,
        var(--fcb-red) 80px
      );
      position: sticky;
      top: 0;
      z-index: 100;
    }

    header {
      background: linear-gradient(135deg, rgba(17, 22, 51, 0.95) 0%, rgba(10, 14, 39, 0.95) 100%);
      border-bottom: 1px solid var(--border);
      padding: 18px 20px;
      position: sticky;
      top: 6px;
      z-index: 90;
      backdrop-filter: blur(12px);
    }

    .header-inner {
      max-width: 1200px;
      margin: 0 auto;
      display: flex;
      flex-wrap: wrap;
      align-items: center;
      justify-content: space-between;
      gap: 14px;
    }

    .brand {
      display: flex;
      align-items: center;
      gap: 14px;
    }

    .crest {
      width: 48px;
      height: 48px;
      border-radius: 12px;
      background: linear-gradient(135deg, var(--fcb-blue) 50%, var(--fcb-red) 50%);
      border: 2px solid var(--fcb-gold);
      display: flex;
      align-items: center;
      justify-content: center;
      font-weight: 900;
      font-size: 15px;
      color: var(--fcb-gold);
      letter-spacing: -0.5px;
      box-shadow: 0 4px 15px rgba(237, 187, 0, 0.25);
      flex-shrink: 0;
    }

    .brand-title h1 {
      font-size: 1.25rem;
      font-weight: 900;
      letter-spacing: -0.02em;
      text-transform: uppercase;
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }

    .brand-title h1 span.gold {
      color: var(--fcb-gold);
    }

    .brand-subtitle {
      font-size: 0.8rem;
      color: var(--text-muted);
      margin-top: 2px;
      display: flex;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }

    .live-pill {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: rgba(16, 185, 129, 0.15);
      border: 1px solid rgba(16, 185, 129, 0.4);
      color: #34d399;
      padding: 3px 10px;
      border-radius: 999px;
      font-size: 0.72rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.04em;
    }

    .live-dot {
      width: 7px;
      height: 7px;
      background: #10b981;
      border-radius: 50%;
      animation: pulse 1.8s infinite;
    }

    @keyframes pulse {
      0% { transform: scale(0.95); opacity: 1; }
      50% { transform: scale(1.35); opacity: 0.5; }
      100% { transform: scale(0.95); opacity: 1; }
    }

    .header-actions {
      display: flex;
      align-items: center;
      gap: 10px;
      flex-wrap: wrap;
    }

    .team-selector-wrap {
      position: relative;
      min-width: 240px;
    }

    .team-selector {
      width: 100%;
      background: var(--fcb-card);
      color: var(--text-main);
      border: 1.5px solid var(--fcb-gold);
      padding: 9px 14px;
      border-radius: 10px;
      font-size: 0.88rem;
      font-weight: 600;
      cursor: pointer;
      outline: none;
      box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25);
    }

    .team-selector option {
      background: var(--fcb-dark);
      color: var(--text-main);
    }

    .btn-action {
      background: rgba(255, 255, 255, 0.08);
      border: 1px solid var(--border);
      color: var(--text-main);
      padding: 9px 13px;
      border-radius: 10px;
      font-size: 0.82rem;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      transition: all 0.2s;
    }

    .btn-action:hover {
      background: rgba(237, 187, 0, 0.15);
      border-color: var(--fcb-gold);
      color: var(--fcb-gold);
    }

    .btn-action.active {
      background: var(--fcb-gold);
      color: var(--fcb-navy);
      border-color: var(--fcb-gold);
    }

    /* Navegació de pestanyes */
    .nav-tabs {
      max-width: 1200px;
      margin: 16px auto 0;
      padding: 0 16px;
      display: flex;
      gap: 8px;
      overflow-x: auto;
      scrollbar-width: none;
    }

    .nav-tabs::-webkit-scrollbar {
      display: none;
    }

    .tab-btn {
      background: var(--fcb-card);
      border: 1px solid var(--border);
      color: var(--text-muted);
      padding: 11px 18px;
      border-radius: 12px;
      font-size: 0.88rem;
      font-weight: 700;
      cursor: pointer;
      white-space: nowrap;
      transition: all 0.2s;
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .tab-btn:hover {
      color: var(--text-main);
      background: var(--fcb-card-hover);
    }

    .tab-btn.active {
      background: linear-gradient(135deg, var(--fcb-blue), var(--fcb-red));
      color: #fff;
      border-color: rgba(237, 187, 0, 0.6);
      box-shadow: 0 4px 16px rgba(165, 0, 68, 0.35);
    }

    .container {
      max-width: 1200px;
      margin: 20px auto;
      padding: 0 16px;
    }

    /* Targeta "El Meu Equip" quan es filtra */
    .my-team-banner {
      background: linear-gradient(135deg, rgba(0, 77, 152, 0.4) 0%, rgba(165, 0, 68, 0.4) 100%);
      border: 2px solid var(--fcb-gold);
      border-radius: 16px;
      padding: 20px;
      margin-bottom: 24px;
      box-shadow: 0 10px 30px rgba(0, 0, 0, 0.35);
    }

    .my-team-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
      margin-bottom: 16px;
      padding-bottom: 12px;
      border-bottom: 1px solid var(--border);
    }

    .my-team-title {
      font-size: 1.35rem;
      font-weight: 900;
      color: var(--fcb-gold);
      display: flex;
      align-items: center;
      gap: 10px;
    }

    .stats-row {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(120px, 1fr));
      gap: 10px;
      margin-bottom: 18px;
    }

    .stat-box {
      background: rgba(10, 14, 39, 0.65);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 12px;
      text-align: center;
    }

    .stat-box .lbl {
      font-size: 0.72rem;
      color: var(--text-muted);
      text-transform: uppercase;
      font-weight: 600;
    }

    .stat-box .val {
      font-size: 1.3rem;
      font-weight: 800;
      color: var(--text-main);
      margin-top: 4px;
    }

    .stat-box .val.gold {
      color: var(--fcb-gold);
    }

    /* Graella de Grups */
    .groups-filter {
      display: flex;
      gap: 8px;
      margin-bottom: 16px;
      flex-wrap: wrap;
    }

    .chip {
      background: rgba(255,255,255,0.06);
      border: 1px solid var(--border);
      color: var(--text-muted);
      padding: 7px 14px;
      border-radius: 999px;
      font-size: 0.8rem;
      font-weight: 600;
      cursor: pointer;
      transition: all 0.15s;
    }

    .chip.active, .chip:hover {
      background: var(--fcb-gold);
      color: var(--fcb-navy);
      border-color: var(--fcb-gold);
      font-weight: 700;
    }

    .groups-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(350px, 1fr));
      gap: 20px;
    }

    @media (max-width: 420px) {
      .groups-grid {
        grid-template-columns: 1fr;
      }
    }

    .card {
      background: var(--fcb-card);
      border: 1px solid var(--border);
      border-radius: 16px;
      overflow: hidden;
      box-shadow: 0 8px 24px rgba(0, 0, 0, 0.25);
    }

    .card-header {
      padding: 14px 18px;
      background: rgba(255, 255, 255, 0.03);
      border-bottom: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
    }

    .card-header h3 {
      font-size: 1rem;
      font-weight: 800;
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .group-dot {
      width: 10px;
      height: 10px;
      border-radius: 50%;
      display: inline-block;
    }

    .card-sub {
      font-size: 0.75rem;
      color: var(--text-muted);
      padding: 6px 18px;
      background: rgba(0, 0, 0, 0.2);
      border-bottom: 1px solid var(--border);
    }

    /* Taula de Classificació */
    .table-wrap {
      overflow-x: auto;
    }

    table.standings {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.84rem;
    }

    table.standings th {
      text-align: center;
      padding: 10px 6px;
      font-size: 0.72rem;
      text-transform: uppercase;
      color: var(--text-muted);
      border-bottom: 1px solid var(--border);
      font-weight: 700;
    }

    table.standings th.team-col,
    table.standings td.team-col {
      text-align: left;
      padding-left: 14px;
    }

    table.standings td {
      text-align: center;
      padding: 10px 6px;
      border-bottom: 1px solid rgba(255, 255, 255, 0.05);
      font-variant-numeric: tabular-nums;
    }

    table.standings tr:last-child td {
      border-bottom: none;
    }

    table.standings tr.highlight-team {
      background: rgba(237, 187, 0, 0.2) !important;
      font-weight: 700;
    }

    table.standings tr:hover {
      background: rgba(255, 255, 255, 0.04);
      cursor: pointer;
    }

    .pos-badge {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 22px;
      height: 22px;
      border-radius: 6px;
      font-weight: 800;
      font-size: 0.75rem;
    }

    .pos-ludovic {
      background: rgba(237, 187, 0, 0.2);
      color: var(--fcb-gold);
      border: 1px solid rgba(237, 187, 0, 0.5);
    }

    .pos-dika {
      background: rgba(59, 130, 246, 0.2);
      color: #60a5fa;
      border: 1px solid rgba(59, 130, 246, 0.4);
    }

    .pts-cell {
      font-weight: 900;
      color: var(--fcb-gold);
      font-size: 0.95rem;
    }

    .cup-tag {
      font-size: 0.65rem;
      padding: 2px 6px;
      border-radius: 4px;
      font-weight: 700;
      margin-left: 6px;
      display: inline-block;
      vertical-align: middle;
    }

    .cup-tag.ludovic {
      background: rgba(237, 187, 0, 0.15);
      color: var(--fcb-gold);
    }

    .cup-tag.dika {
      background: rgba(59, 130, 246, 0.15);
      color: #93c5fd;
    }

    /* Partits */
    .matches-list {
      display: flex;
      flex-direction: column;
      gap: 8px;
      padding: 14px;
    }

    .match-item {
      background: rgba(10, 14, 39, 0.55);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 10px 12px;
      display: grid;
      grid-template-columns: 1fr auto 1fr;
      align-items: center;
      gap: 10px;
      transition: all 0.15s;
    }

    .match-item:hover {
      border-color: rgba(237, 187, 0, 0.4);
      background: rgba(10, 14, 39, 0.8);
    }

    .match-item.highlight-team {
      border-color: var(--fcb-gold);
      background: rgba(237, 187, 0, 0.12);
    }

    .match-meta {
      grid-column: 1 / -1;
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 0.7rem;
      color: var(--text-muted);
      border-bottom: 1px solid rgba(255,255,255,0.05);
      padding-bottom: 5px;
      margin-bottom: 2px;
    }

    .court-badge {
      background: rgba(255, 255, 255, 0.07);
      padding: 2px 8px;
      border-radius: 4px;
      font-weight: 600;
      color: #cbd5e1;
    }

    .team-home {
      text-align: right;
      font-weight: 600;
      font-size: 0.85rem;
      line-height: 1.25;
    }

    .team-away {
      text-align: left;
      font-weight: 600;
      font-size: 0.85rem;
      line-height: 1.25;
    }

    .winner-name {
      color: var(--fcb-gold);
      font-weight: 800;
    }

    .score-pill {
      background: var(--fcb-card);
      border: 1px solid rgba(255, 255, 255, 0.15);
      padding: 5px 12px;
      border-radius: 8px;
      font-weight: 900;
      font-size: 0.95rem;
      min-width: 68px;
      text-align: center;
      font-variant-numeric: tabular-nums;
      letter-spacing: 0.5px;
    }

    .score-pill.played {
      background: linear-gradient(135deg, rgba(0, 77, 152, 0.5), rgba(165, 0, 68, 0.5));
      border-color: rgba(237, 187, 0, 0.4);
    }

    /* Quadres Eliminatòries (Brackets) */
    .bracket-section {
      margin-bottom: 32px;
    }

    .cup-banner {
      padding: 18px 22px;
      border-radius: 16px;
      margin-bottom: 18px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
    }

    .cup-banner.ludovic {
      background: linear-gradient(135deg, #A50044 0%, #5c0026 100%);
      border: 1px solid var(--fcb-gold);
    }

    .cup-banner.dika {
      background: linear-gradient(135deg, #004D98 0%, #002b56 100%);
      border: 1px solid #60a5fa;
    }

    .champion-box {
      background: rgba(0, 0, 0, 0.35);
      border: 1px solid var(--fcb-gold);
      padding: 8px 16px;
      border-radius: 12px;
      display: flex;
      align-items: center;
      gap: 10px;
    }

    .bracket-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
      gap: 16px;
    }

    .round-col {
      background: var(--fcb-card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 14px;
    }

    .round-title {
      font-size: 0.82rem;
      text-transform: uppercase;
      letter-spacing: 0.05em;
      color: var(--fcb-gold);
      font-weight: 800;
      margin-bottom: 12px;
      padding-bottom: 8px;
      border-bottom: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
    }

    /* Modal QR & Info */
    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(0, 0, 0, 0.75);
      backdrop-filter: blur(6px);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 200;
      padding: 20px;
    }

    .modal-backdrop.open {
      display: flex;
    }

    .modal-card {
      background: var(--fcb-card);
      border: 2px solid var(--fcb-gold);
      border-radius: 20px;
      max-width: 440px;
      width: 100%;
      padding: 24px;
      text-align: center;
      box-shadow: 0 20px 50px rgba(0,0,0,0.6);
    }

    .legend-bar {
      display: flex;
      gap: 16px;
      flex-wrap: wrap;
      font-size: 0.78rem;
      color: var(--text-muted);
      margin-bottom: 16px;
      padding: 10px 14px;
      background: rgba(255,255,255,0.03);
      border-radius: 10px;
      border: 1px solid var(--border);
    }

    footer {
      text-align: center;
      font-size: 0.78rem;
      color: var(--text-muted);
      margin-top: 40px;
      padding: 20px;
      border-top: 1px solid var(--border);
    }
  </style>
</head>
<body>
  <div class="stripes"></div>

  <header>
    <div class="header-inner">
      <div class="brand">
        <div class="crest">FCB</div>
        <div class="brand-title">
          <h1>Torneig Nadal Handbol <span class="gold">Aleví 2025</span></h1>
          <div class="brand-subtitle">
            <span class="live-pill"><span class="live-dot"></span> Resultats Oficials</span>
            <span>📍 Ciutat Esportiva Joan Gamper · 4 Pistes</span>
            <span id="last-updated-lbl"></span>
          </div>
        </div>
      </div>

      <div class="header-actions">
        <div class="team-selector-wrap">
          <select id="team-select" class="team-selector" onchange="onTeamSelect(this.value)">
            <option value="">🔍 Busca el teu equip (Tots els equips)...</option>
          </select>
        </div>
        <button class="btn-action" id="tv-mode-btn" onclick="toggleTVMode()" title="Rota automàticament les pantalles per a un monitor o TV">
          📺 Mode TV
        </button>
        <button class="btn-action" onclick="openHowItWorks()">
          ⚙️ Com s'actualitza des de l'Excel?
        </button>
      </div>
    </div>
  </header>

  <nav class="nav-tabs">
    <button class="tab-btn active" data-tab="classificacio" onclick="switchTab('classificacio')">
      📊 Classificacions (5 Grups)
    </button>
    <button class="tab-btn" data-tab="copes" onclick="switchTab('copes')">
      🏆 Fase Final · Copes (Tarda)
    </button>
    <button class="tab-btn" data-tab="partits" onclick="switchTab('partits')">
      🤾‍♂️ Tots els Partits i Pistes
    </button>
    <button class="tab-btn" data-tab="sorteig" onclick="switchTab('sorteig')">
      🎁 Sorteig Samarreta FCB (15:15h)
    </button>
  </nav>

  <main class="container">
    <!-- Banner quan un pare/entrenador selecciona el seu equip -->
    <div id="my-team-container" style="display: none;"></div>

    <!-- VISTA 1: CLASSIFICACIONS -->
    <section id="tab-classificacio" class="tab-section">
      <div class="legend-bar">
        <span><strong>Llegenda de classificació per a la tarda:</strong></span>
        <span><span class="cup-tag ludovic">Copa Ludovic Fabregas</span> 1rs, 2ns i 4 millors 3rs (14 equips)</span>
        <span><span class="cup-tag dika">Copa Dika Mem</span> Pitjor 3r, 4ts, 5ns i 6ns (16 equips)</span>
        <span style="margin-left:auto;">💡 <em>Toca qualsevol equip per veure tots els seus partits</em></span>
      </div>
      <div id="standings-grid" class="groups-grid"></div>
    </section>

    <!-- VISTA 2: FASE FINAL COPES -->
    <section id="tab-copes" class="tab-section" style="display: none;">
      <div id="copes-container"></div>
    </section>

    <!-- VISTA 3: TOTS ELS PARTITS I PISTES -->
    <section id="tab-partits" class="tab-section" style="display: none;">
      <div class="groups-filter" id="matches-filter-bar"></div>
      <div id="matches-container" class="groups-grid"></div>
    </section>

    <!-- VISTA 4: RULETA SORTEIG 15:15h -->
    <section id="tab-sorteig" class="tab-section" style="display: none;">
      <div class="card" style="max-width: 680px; margin: 0 auto; padding: 28px; text-align: center;">
        <h2 style="font-size: 1.5rem; font-weight: 900; color: var(--fcb-gold); margin-bottom: 8px;">
          🎁 Sorteig Oficial Torneig de Nadal FCB 2025
        </h2>
        <p style="color: var(--text-muted); font-size: 0.9rem; margin-bottom: 24px;">
          15:15h · Pista d'Handbol · Sorteig entre els clubs i jugadors participants
        </p>
        <div id="raffle-box" style="background: rgba(10,14,39,0.8); border: 2px solid var(--fcb-gold); border-radius: 16px; padding: 32px 20px; margin-bottom: 20px;">
          <div style="font-size: 0.8rem; text-transform: uppercase; color: var(--text-muted); letter-spacing: 0.08em; margin-bottom: 8px;">
            EQUIP / JUGADOR AFORTUNAT
          </div>
          <div id="raffle-winner" style="font-size: 2rem; font-weight: 900; color: #fff; min-height: 48px;">
            Prem el botó per girar!
          </div>
        </div>
        <button onclick="spinRaffle()" style="background: linear-gradient(135deg, var(--fcb-gold), #f59e0b); color: var(--fcb-navy); border: none; padding: 14px 32px; border-radius: 12px; font-size: 1.05rem; font-weight: 900; cursor: pointer; box-shadow: 0 6px 20px rgba(237, 187, 0, 0.35);">
          🎲 Sortir Guanyador a l'Atzar
        </button>
      </div>
    </section>
  </main>

  <!-- MODAL EXPLICACIÓ PEP -->
  <div id="info-modal" class="modal-backdrop" onclick="if(event.target===this) closeHowItWorks()">
    <div class="modal-card">
      <h3 style="color: var(--fcb-gold); font-size: 1.2rem; margin-bottom: 12px;">
        ⚡ Com funciona per a tu (Pep)?
      </h3>
      <p style="font-size: 0.88rem; color: #cbd5e1; line-height: 1.55; text-align: left; margin-bottom: 14px;">
        1. Aquesta pàgina web s'ha generat <strong>automàticament</strong> llegint el teu fitxer <code>Campionat Alevins.xlsx</code>.<br><br>
        2. El dia del torneig, tu <strong>només entres els resultats al teu Excel</strong> com has fet sempre.<br><br>
        3. Cada vegada que desis l'Excel, l'script <code>actualitzar_web.py</code> actualitza aquesta web a l'instant perquè tots els pares i entrenadors ho vegin des del mòbil amb un codi QR!
      </p>
      <button class="btn-action active" style="width: 100%; justify-content: center;" onclick="closeHowItWorks()">
        Entesos!
      </button>
    </div>
  </div>

  <footer>
    FC Barcelona · Secció d'Handbol Formatiu · Dades sincronitzades directament des de <strong>Campionat Alevins.xlsx</strong>
  </footer>

  <script>
    const DATA = __JSON_DATA_PLACEHOLDER__;

    let selectedTeam = '';
    let selectedGroupFilter = 'ALL';
    let currentTab = 'classificacio';
    let tvInterval = null;

    function init() {
      document.getElementById('last-updated-lbl').textContent = '🔄 Sincronitzat amb Excel';
      populateTeamSelector();
      renderStandings();
      renderCopes();
      renderMatchesFilter();
      renderMatches();
    }

    function populateTeamSelector() {
      const sel = document.getElementById('team-select');
      DATA.teams.forEach(t => {
        const opt = document.createElement('option');
        opt.value = t;
        opt.textContent = t;
        sel.appendChild(opt);
      });
    }

    function onTeamSelect(team) {
      selectedTeam = team;
      document.getElementById('team-select').value = team;
      renderMyTeamBanner();
      renderStandings();
      renderCopes();
      renderMatches();
      if (team) {
        window.scrollTo({ top: 0, behavior: 'smooth' });
      }
    }

    function renderMyTeamBanner() {
      const container = document.getElementById('my-team-container');
      if (!selectedTeam) {
        container.style.display = 'none';
        container.innerHTML = '';
        return;
      }

      // Find team standing & group
      let teamStanding = null;
      let teamGroup = null;
      let groupMatches = [];
      DATA.groups.forEach(g => {
        g.standings.forEach(s => {
          if (s.team === selectedTeam) {
            teamStanding = s;
            teamGroup = g;
          }
        });
        g.matches.forEach(m => {
          if (m.home === selectedTeam || m.away === selectedTeam) {
            groupMatches.push(m);
          }
        });
      });

      // Find cup matches
      let cupMatches = [];
      [...DATA.copa_ludovic, ...DATA.copa_dika].forEach(m => {
        if (m.home === selectedTeam || m.away === selectedTeam) {
          cupMatches.push(m);
        }
      });

      const matchCardsHtml = [
        ...groupMatches.map(m => renderMatchRow(m, true)),
        ...cupMatches.map(m => renderCupMatchRow(m))
      ].join('');

      container.style.display = 'block';
      container.innerHTML = `
        <div class="my-team-banner">
          <div class="my-team-header">
            <div>
              <div style="font-size: 0.75rem; text-transform: uppercase; color: #cbd5e1; font-weight: 700;">
                SEGUIMENT EN DIRECTE DE L'EQUIP
              </div>
              <div class="my-team-title">
                🤾‍♂️ ${selectedTeam}
                <span class="cup-tag ${teamStanding && teamStanding.cup.includes('Ludovic') ? 'ludovic' : 'dika'}">
                  ${teamStanding ? teamStanding.cup : ''}
                </span>
              </div>
            </div>
            <button class="btn-action" onclick="onTeamSelect('')">✕ Veure tots els equips</button>
          </div>

          ${teamStanding ? `
          <div class="stats-row">
            <div class="stat-box">
              <div class="lbl">Grup</div>
              <div class="val" style="font-size:1rem;">${teamGroup.name.split('·')[1] || teamGroup.name}</div>
            </div>
            <div class="stat-box">
              <div class="lbl">Posició Grup</div>
              <div class="val gold">${teamStanding.pos}è</div>
            </div>
            <div class="stat-box">
              <div class="lbl">Punts</div>
              <div class="val gold">${teamStanding.pts} pts</div>
            </div>
            <div class="stat-box">
              <div class="lbl">Balanç (G-E-P)</div>
              <div class="val">${teamStanding.pg}-${teamStanding.pe}-${teamStanding.pp}</div>
            </div>
            <div class="stat-box">
              <div class="lbl">Gols (GF / GC)</div>
              <div class="val">${teamStanding.gf} / ${teamStanding.gc} (${teamStanding.dg > 0 ? '+'+teamStanding.dg : teamStanding.dg})</div>
            </div>
          </div>
          ` : ''}

          <div style="font-size: 0.82rem; font-weight: 800; text-transform: uppercase; color: var(--fcb-gold); margin-bottom: 10px;">
            📅 Tots els partits de ${selectedTeam} (${groupMatches.length} Fase Grups + ${cupMatches.length} Eliminatòries)
          </div>
          <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 10px;">
            ${matchCardsHtml}
          </div>
        </div>
      `;
    }

    function renderStandings() {
      const grid = document.getElementById('standings-grid');
      grid.innerHTML = DATA.groups.map(g => {
        const rows = g.standings.map(s => {
          const isLudovic = s.cup.includes('Ludovic');
          const isSelected = s.team === selectedTeam;
          return `
            <tr class="${isSelected ? 'highlight-team' : ''}" onclick="onTeamSelect('${s.team.replace(/'/g, "\\'")}')">
              <td><span class="pos-badge ${isLudovic ? 'pos-ludovic' : 'pos-dika'}">${s.pos}</span></td>
              <td class="team-col">
                <strong>${s.team}</strong>
                <span class="cup-tag ${isLudovic ? 'ludovic' : 'dika'}">${isLudovic ? 'C. Ludovic' : 'C. Dika Mem'}</span>
              </td>
              <td>${s.pj}</td>
              <td>${s.pg}</td>
              <td>${s.pe}</td>
              <td>${s.pp}</td>
              <td>${s.gf}:${s.gc}</td>
              <td>${s.dg > 0 ? '+'+s.dg : s.dg}</td>
              <td class="pts-cell">${s.pts}</td>
            </tr>
          `;
        }).join('');

        return `
          <div class="card">
            <div class="card-header">
              <h3><span class="group-dot" style="background:${g.color}"></span> ${g.name}</h3>
              <span style="font-size:0.75rem; color:var(--text-muted);">6 equips</span>
            </div>
            <div class="card-sub">🕒 ${g.info}</div>
            <div class="table-wrap">
              <table class="standings">
                <thead>
                  <tr>
                    <th>#</th>
                    <th class="team-col">Equip</th>
                    <th>PJ</th>
                    <th>G</th>
                    <th>E</th>
                    <th>P</th>
                    <th>Gols</th>
                    <th>DG</th>
                    <th>PTS</th>
                  </tr>
                </thead>
                <tbody>${rows}</tbody>
              </table>
            </div>
          </div>
        `;
      }).join('');
    }

    function renderMatchRow(m, showGroup = false) {
      const played = m.gh !== null && m.ga !== null;
      const homeWon = played && m.gh > m.ga;
      const awayWon = played && m.ga > m.gh;
      const isSelected = selectedTeam && (m.home === selectedTeam || m.away === selectedTeam);

      return `
        <div class="match-item ${isSelected ? 'highlight-team' : ''}">
          <div class="match-meta">
            <span>🕒 <strong>${m.time}h</strong> ${showGroup ? '· ' + m.group_short : '· Partit #' + m.num}</span>
            <span class="court-badge">📍 ${m.court}</span>
          </div>
          <div class="team-home ${homeWon ? 'winner-name' : ''}">${m.home}</div>
          <div class="score-pill ${played ? 'played' : ''}">
            ${played ? `${m.gh} - ${m.ga}` : 'vs'}
          </div>
          <div class="team-away ${awayWon ? 'winner-name' : ''}">${m.away}</div>
        </div>
      `;
    }

    function renderCupMatchRow(m) {
      const played = m.gh !== null && m.ga !== null;
      const homeWon = played && m.gh > m.ga;
      const awayWon = played && m.ga > m.gh;
      const isSelected = selectedTeam && (m.home === selectedTeam || m.away === selectedTeam);

      return `
        <div class="match-item ${isSelected ? 'highlight-team' : ''}">
          <div class="match-meta">
            <span>🏆 <strong>${m.round}</strong> (${m.code})</span>
            <span class="court-badge">${m.cup || ''}</span>
          </div>
          <div class="team-home ${homeWon ? 'winner-name' : ''}">${m.home}</div>
          <div class="score-pill ${played ? 'played' : ''}">
            ${played ? `${m.gh} - ${m.ga}` : 'vs'}
          </div>
          <div class="team-away ${awayWon ? 'winner-name' : ''}">${m.away}</div>
        </div>
      `;
    }

    function renderCopes() {
      const container = document.getElementById('copes-container');

      function buildBracketHtml(title, subtitle, matches, cssClass) {
        const roundsOrder = [];
        const byRound = {};
        matches.forEach(m => {
          if (!byRound[m.round]) {
            byRound[m.round] = [];
            roundsOrder.push(m.round);
          }
          byRound[m.round].push(m);
        });

        const finalMatch = matches.find(m => m.round.toUpperCase() === 'FINAL');
        const champion = finalMatch && finalMatch.winner ? finalMatch.winner : 'En joc';

        const colsHtml = roundsOrder.map(rName => {
          const rMatches = byRound[rName];
          return `
            <div class="round-col">
              <div class="round-title">
                <span>${rName}</span>
                <span>${rMatches.length} ${rMatches.length === 1 ? 'partit' : 'partits'}</span>
              </div>
              <div style="display:flex; flex-direction:column; gap:10px;">
                ${rMatches.map(m => renderCupMatchRow(m)).join('')}
              </div>
            </div>
          `;
        }).join('');

        return `
          <div class="bracket-section">
            <div class="cup-banner ${cssClass}">
              <div>
                <h2 style="font-size:1.35rem; font-weight:900; text-transform:uppercase;">🏆 ${title}</h2>
                <div style="font-size:0.82rem; opacity:0.9; margin-top:2px;">${subtitle}</div>
              </div>
              <div class="champion-box">
                <span style="font-size:1.4rem;">🥇</span>
                <div>
                  <div style="font-size:0.68rem; text-transform:uppercase; color:var(--fcb-gold); font-weight:700;">Campió ${title}</div>
                  <div style="font-size:1rem; font-weight:900;">${champion}</div>
                </div>
              </div>
            </div>
            <div class="bracket-grid">${colsHtml}</div>
          </div>
        `;
      }

      container.innerHTML =
        buildBracketHtml(
          'Copa Ludovic Fabregas (Or)',
          '14 Equips · 5 Primers + 5 Segons + 4 Millors Tercers de Grup (Els 2 millors 1rs passen directe a Quarts)',
          DATA.copa_ludovic,
          'ludovic'
        ) +
        buildBracketHtml(
          'Copa Dika Mem (Plata)',
          '16 Equips · Pitjor Tercer + 5 Quarts + 5 Cinquens + 5 Sisens de Grup',
          DATA.copa_dika,
          'dika'
        );
    }

    function renderMatchesFilter() {
      const bar = document.getElementById('matches-filter-bar');
      const filters = [
        { id: 'ALL', label: 'Tots els Grups (75 partits)' },
        ...DATA.groups.map(g => ({ id: g.id, label: g.name }))
      ];
      bar.innerHTML = filters.map(f => `
        <button class="chip ${selectedGroupFilter === f.id ? 'active' : ''}" onclick="setGroupFilter('${f.id}')">
          ${f.label}
        </button>
      `).join('');
    }

    function setGroupFilter(fId) {
      selectedGroupFilter = fId;
      renderMatchesFilter();
      renderMatches();
    }

    function renderMatches() {
      const container = document.getElementById('matches-container');
      const groupsToShow = selectedGroupFilter === 'ALL'
        ? DATA.groups
        : DATA.groups.filter(g => g.id === selectedGroupFilter);

      container.innerHTML = groupsToShow.map(g => `
        <div class="card">
          <div class="card-header">
            <h3><span class="group-dot" style="background:${g.color}"></span> Partits ${g.name}</h3>
            <span style="font-size:0.75rem; color:var(--text-muted);">${g.matches.length} partits</span>
          </div>
          <div class="card-sub">🕒 ${g.info}</div>
          <div class="matches-list">
            ${g.matches.map(m => renderMatchRow(m, false)).join('')}
          </div>
        </div>
      `).join('');
    }

    function switchTab(tabId) {
      currentTab = tabId;
      document.querySelectorAll('.tab-btn').forEach(btn => {
        btn.classList.toggle('active', btn.dataset.tab === tabId);
      });
      document.querySelectorAll('.tab-section').forEach(sec => {
        sec.style.display = sec.id === 'tab-' + tabId ? 'block' : 'none';
      });
    }

    function toggleTVMode() {
      const btn = document.getElementById('tv-mode-btn');
      if (tvInterval) {
        clearInterval(tvInterval);
        tvInterval = null;
        btn.classList.remove('active');
        btn.textContent = '📺 Mode TV';
      } else {
        btn.classList.add('active');
        btn.textContent = '⏹️ Aturar Mode TV';
        const tabs = ['classificacio', 'copes', 'partits'];
        let i = 0;
        tvInterval = setInterval(() => {
          i = (i + 1) % tabs.length;
          switchTab(tabs[i]);
        }, 8000);
      }
    }

    function spinRaffle() {
      const el = document.getElementById('raffle-winner');
      const validTeams = DATA.teams.filter(t => !t.toLowerCase().includes('baixa'));
      let ticks = 0;
      const timer = setInterval(() => {
        const rand = validTeams[Math.floor(Math.random() * validTeams.length)];
        el.textContent = rand;
        el.style.color = ticks % 2 === 0 ? '#EDBB00' : '#ffffff';
        ticks++;
        if (ticks > 24) {
          clearInterval(timer);
          el.textContent = '🎉 ' + rand + ' 🎉';
          el.style.color = '#EDBB00';
        }
      }, 75);
    }

    function openHowItWorks() {
      document.getElementById('info-modal').classList.add('open');
    }

    function closeHowItWorks() {
      document.getElementById('info-modal').classList.remove('open');
    }

    init();
  </script>
</body>
</html>
"""

def build_html():
    raw_data = parse_xlsx(EXCEL_FILE)
    tournament_data = extract_tournament_data(raw_data)
    json_str = json.dumps(tournament_data, ensure_ascii=False)
    html_content = HTML_TEMPLATE.replace('__JSON_DATA_PLACEHOLDER__', json_str)
    with open(HTML_FILE, 'w', encoding='utf-8') as f:
        f.write(html_content)
    with open('index.html', 'w', encoding='utf-8') as f:
        f.write(html_content)
    print(f"OK! Fitxers '{HTML_FILE}' i 'index.html' generats correctament amb les dades de '{EXCEL_FILE}'.")

if __name__ == '__main__':
    build_html()
