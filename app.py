from flask import Flask, request, jsonify, render_template_string, session, redirect
from datetime import datetime, timedelta, timezone
import calendar
import os
import json
import threading
import time
import math
import gspread
from google.oauth2.service_account import Credentials

app = Flask(__name__)
app.secret_key = 'shift_app_secret_key'

JST = timezone(timedelta(hours=+9), 'JST')

def get_now_jst():
    return datetime.now(JST)

def get_business_date(dt):
    """朝5時までは前日の営業日として扱う"""
    if dt.hour < 5:
        return (dt - timedelta(days=1)).strftime('%Y-%m-%d')
    return dt.strftime('%Y-%m-%d')

def normalize_pos(pos_str):
    """'K (キッチン)' などの旧表記も 'K' / 'F' / 'Y' に正規化"""
    s = str(pos_str or '').strip()
    if s.startswith('K'):
        return 'K'
    if s.startswith('F'):
        return 'F'
    if s.startswith('Y'):
        return 'Y'
    return ''

def start_time_sort_key(time_str):
    """入り時間のソート用キー（朝5時未満は深夜帯として+24時間扱い、未指定は最後）"""
    if not time_str or time_str in ('-', '時間指定なし'):
        return 9999
    start_part = time_str.split('-')[0].strip() if '-' in time_str else time_str.strip()
    if ':' not in start_part:
        return 9999
    try:
        h, m = map(int, start_part.split(':'))
        if h < 5:
            h += 24
        return h * 60 + m
    except:
        return 9999

def round_time_30min(time_str, mode='in'):
    """30分単位丸め（in: 切り上げ / out: 切り捨て）"""
    if not time_str or ':' not in time_str:
        return ''
    try:
        h, m = map(int, time_str.split(':'))
        total_mins = h * 60 + m
        rounded = (math.ceil(total_mins / 30.0) if mode == 'in' else math.floor(total_mins / 30.0)) * 30
        return f"{(rounded // 60) % 24:02d}:{rounded % 60:02d}"
    except:
        return time_str

def calc_work_minutes(time_range):
    """'17:00-02:30' のような時間範囲から実働分数を計算（深夜5時対応）"""
    if not time_range or '-' not in time_range:
        return 0
    try:
        p = time_range.split('-')
        if len(p) < 2 or not p[0] or not p[1]:
            return 0
        sh, sm = map(int, p[0].split(':'))
        eh, em = map(int, p[1].split(':'))
        start_mins = sh * 60 + sm
        end_mins = eh * 60 + em
        if end_mins <= start_mins:
            end_mins += 24 * 60
        return max(0, end_mins - start_mins)
    except:
        return 0

def format_date_with_weekday(date_str):
    """'2026-12-05' -> '12/5 (土)'"""
    try:
        dt = datetime.strptime(date_str, '%Y-%m-%d')
        wd = ['月', '火', '水', '木', '金', '土', '日'][dt.weekday()]
        return f"{dt.month}/{dt.day} ({wd})"
    except:
        return date_str

DEFAULT_SHOPS = [
    {'id': 'shop1', 'name': '久留米焼鳥 つかさ 本店', 'short_name': 'つかさ 本店', 'manager_name': ''},
    {'id': 'shop2', 'name': '久留米焼鳥 つかさ 2号店', 'short_name': 'つかさ 2号店', 'manager_name': ''}
]

DATA_FILE = 'shift_data.json'
SPREADSHEET_NAME = 'shift_database'
SHEET_NAMES = ["Staff", "Settings", "Wishes", "Shifts", "Published", "Actual", "TimeClock"]
SCOPES = ['https://www.googleapis.com/auth/spreadsheets', 'https://www.googleapis.com/auth/drive']

try:
    if 'GOOGLE_CREDENTIALS_JSON' in os.environ:
        creds = Credentials.from_service_account_info(json.loads(os.environ['GOOGLE_CREDENTIALS_JSON']), scopes=SCOPES)
    else:
        creds = Credentials.from_service_account_file('credentials.json', scopes=SCOPES)
    gc = gspread.authorize(creds)
    sheet = gc.open(SPREADSHEET_NAME)
    print("✅ Google Sheets に正常に接続しました")
except Exception as e:
    print("⚠️ Google Sheets の接続に失敗しました:", e)
    sheet = None

def get_ws(title, cols=10):
    if sheet is None:
        return None
    try:
        return sheet.worksheet(title)
    except gspread.exceptions.WorksheetNotFound:
        return sheet.add_worksheet(title=title, rows=2000, cols=cols)

def rows_to_dicts(rows):
    if not rows or len(rows) < 2:
        return []
    headers = [str(h).strip() for h in rows[0]]
    result = []
    for row in rows[1:]:
        if not any(str(cell).strip() for cell in row):
            continue
        result.append({h: (str(row[i]) if i < len(row) else '') for i, h in enumerate(headers) if h})
    return result

def get_next_staff_code(db_dict):
    used = {str(info.get('staff_code', '')).strip() for info in db_dict.values()}
    num = 101
    while str(num) in used:
        num += 1
    return str(num)

default_data = {
    'shops': DEFAULT_SHOPS,
    'staffs_db': {},
    'required_settings': {
        d: {'K': 3 if d in ['金', '土', '日'] else 2,
            'F': 3 if d in ['金', '土', '日'] else 2,
            'Y': 2 if d in ['金', '土', '日'] else 1}
        for d in ['月', '火', '水', '木', '金', '土', '日']
    },
    'deadline_settings': {'deadline_first': '2026-11-15 23:59', 'deadline_second': '2026-11-30 23:59'},
    'wishes_data': [],
    'shifts_data': [],
    'published_shifts_data': [],
    'actual_shifts_data': [],
    'timeclock_logs': [],
    'admin_credentials': {'password': '1234', 'clock_pin': '0000'}
}

load_lock = threading.Lock()

def normalize_req_settings(raw_req):
    res = {}
    for d in ['月', '火', '水', '木', '金', '土', '日']:
        day_obj = raw_req.get(d, {})
        res[d] = {
            'K': int(day_obj.get('K', day_obj.get('K (キッチン)', 2))),
            'F': int(day_obj.get('F', day_obj.get('F (フロント)', 2))),
            'Y': int(day_obj.get('Y', day_obj.get('Y (やきば)', 1)))
        }
    return res

def load_data():
    if sheet:
        with load_lock:
            try:
                try:
                    batch_res = sheet.values_batch_get(SHEET_NAMES)
                    value_ranges = batch_res.get('valueRanges', [])
                except Exception:
                    for name in SHEET_NAMES:
                        get_ws(name)
                    batch_res = sheet.values_batch_get(SHEET_NAMES)
                    value_ranges = batch_res.get('valueRanges', [])

                def get_sheet_records(idx):
                    return rows_to_dicts(value_ranges[idx].get('values', [])) if idx < len(value_ranges) else []

                staff_recs = get_sheet_records(0)
                set_recs = get_sheet_records(1)
                wishes_data = get_sheet_records(2)
                shifts_data = get_sheet_records(3)
                published_shifts_data = get_sheet_records(4)
                actual_shifts_data = get_sheet_records(5)
                timeclock_logs = get_sheet_records(6)

                loaded_staffs = {}
                for r in staff_recs:
                    rc = {str(k).strip(): v for k, v in r.items()}
                    name = str(rc.get('name', '')).strip()
                    if not name:
                        continue
                    try:
                        wage = int(rc.get('wage', 1100))
                    except:
                        wage = 1100
                    raw_pass = str(rc.get('password', '0000')).strip()
                    if raw_pass in ('0', ''):
                        raw_pass = '0000'
                    code = str(rc.get('staff_code', '')).strip() or get_next_staff_code(loaded_staffs)
                    loaded_staffs[name] = {
                        'password': raw_pass,
                        'hourly_wage': wage,
                        'default_position': normalize_pos(rc.get('position', '')),
                        'shop_id': str(rc.get('shop_id', 'shop1')).strip(),
                        'staff_code': code
                    }

                shops_list = [dict(s) for s in default_data['shops']]
                dl_settings = default_data['deadline_settings'].copy()
                adm_creds = default_data['admin_credentials'].copy()
                req_settings = {k: dict(v) for k, v in default_data['required_settings'].items()}

                if set_recs:
                    sd = {str(r['key']): str(r['value']) for r in set_recs if 'key' in r and 'value' in r}
                    if 'shops_json' in sd:
                        shops_list = json.loads(sd['shops_json'])
                        for s in shops_list:
                            s.setdefault('manager_name', '')
                    if 'deadline_first' in sd: dl_settings['deadline_first'] = sd['deadline_first']
                    if 'deadline_second' in sd: dl_settings['deadline_second'] = sd['deadline_second']
                    if 'admin_password' in sd: adm_creds['password'] = sd['admin_password']
                    if 'clock_pin' in sd: adm_creds['clock_pin'] = sd['clock_pin']
                    if 'required_settings' in sd: req_settings = normalize_req_settings(json.loads(sd['required_settings']))

                for lst in [wishes_data, shifts_data, published_shifts_data, actual_shifts_data, timeclock_logs]:
                    for d in lst:
                        d.update((str(k).strip(), str(v)) for k, v in d.items())
                        if not d.get('shop_id'):
                            d['shop_id'] = 'shop1'

                return {
                    'shops': shops_list,
                    'staffs_db': loaded_staffs,
                    'required_settings': req_settings,
                    'deadline_settings': dl_settings,
                    'wishes_data': wishes_data,
                    'shifts_data': shifts_data,
                    'published_shifts_data': published_shifts_data,
                    'actual_shifts_data': actual_shifts_data,
                    'timeclock_logs': timeclock_logs,
                    'admin_credentials': adm_creds
                }
            except Exception as e:
                print("⚠️ スプレッドシート読み込みエラー:", e)

    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, 'r', encoding='utf-8') as f:
                data = json.load(f)
                for s in data.get('shops', []):
                    s.setdefault('manager_name', '')
                sdb = data.get('staffs_db', {})
                for info in sdb.values():
                    info['default_position'] = normalize_pos(info.get('default_position', ''))
                    if not info.get('staff_code'):
                        info['staff_code'] = get_next_staff_code(sdb)
                if 'required_settings' in data:
                    data['required_settings'] = normalize_req_settings(data['required_settings'])
                return data
        except:
            pass
    return default_data

save_lock = threading.Lock()
dirty_lock = threading.Lock()
dirty_sheets = set()
flush_timer = None
last_saved_str = "未保存"

def build_sheet_rows(title, data_copy):
    def build_rows(headers, data_list):
        return [headers] + [[d.get(h, '') for h in headers] for d in data_list]

    if title == "Staff":
        return [['name', 'password', 'wage', 'position', 'shop_id', 'staff_code']] + [
            [name, info['password'], info['hourly_wage'], normalize_pos(info['default_position']), info.get('shop_id', 'shop1'), info.get('staff_code', '')]
            for name, info in data_copy['staffs_db'].items()
        ]
    elif title == "Settings":
        return [
            ['key', 'value'],
            ['shops_json', json.dumps(data_copy['shops'], ensure_ascii=False)],
            ['required_settings', json.dumps(data_copy['required_settings'], ensure_ascii=False)],
            ['deadline_first', data_copy['deadline_settings']['deadline_first']],
            ['deadline_second', data_copy['deadline_settings']['deadline_second']],
            ['admin_password', data_copy['admin_credentials']['password']],
            ['clock_pin', data_copy['admin_credentials'].get('clock_pin', '0000')]
        ]
    elif title == "Wishes":
        return build_rows(['shop_id', 'staff_name', 'date', 'shift', 'time'], data_copy['wishes_data'])
    elif title == "Shifts":
        return build_rows(['shop_id', 'staff_name', 'date', 'shift', 'time'], data_copy['shifts_data'])
    elif title == "Published":
        return build_rows(['shop_id', 'staff_name', 'date', 'shift', 'time'], data_copy['published_shifts_data'])
    elif title == "Actual":
        return build_rows(['shop_id', 'staff_name', 'date', 'status', 'time'], data_copy['actual_shifts_data'])
    elif title == "TimeClock":
        return build_rows(['id', 'shop_id', 'staff_name', 'date', 'clock_in', 'clock_out', 'rounded_in', 'rounded_out', 'approved'], data_copy['timeclock_logs'])
    return []

def get_snapshot():
    return {
        'shops': [dict(s) for s in shops],
        'staffs_db': {k: dict(v) for k, v in staffs_db.items()},
        'required_settings': {k: dict(v) for k, v in required_settings.items()},
        'deadline_settings': dict(deadline_settings),
        'wishes_data': [dict(x) for x in wishes_data],
        'shifts_data': [dict(x) for x in shifts_data],
        'published_shifts_data': [dict(x) for x in published_shifts_data],
        'actual_shifts_data': [dict(x) for x in actual_shifts_data],
        'timeclock_logs': [dict(x) for x in timeclock_logs],
        'admin_credentials': dict(admin_credentials)
    }

def flush_dirty_sheets():
    global last_saved_str
    if sheet is None:
        return
    with save_lock:
        with dirty_lock:
            targets = list(dirty_sheets)
            dirty_sheets.clear()
        if not targets:
            return
        data_copy = get_snapshot()
        try:
            clear_ranges = [f"{t}!A1:Z5000" for t in targets]
            batch_data = [{'range': f"{t}!A1", 'values': build_sheet_rows(t, data_copy)} for t in targets]
            sheet.values_batch_clear({'ranges': clear_ranges})
            sheet.values_batch_update({'valueInputOption': 'RAW', 'data': batch_data})
            last_saved_str = get_now_jst().strftime('%H:%M:%S')
        except Exception as e:
            print("⚠️ バッチ保存エラー:", e)
            with dirty_lock:
                dirty_sheets.update(targets)

def save_data(immediate=True, targets=None):
    global flush_timer
    data = get_snapshot()
    try:
        with open(DATA_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except:
        pass

    target_list = targets if targets else SHEET_NAMES
    with dirty_lock:
        dirty_sheets.update(target_list)
        if flush_timer is not None:
            flush_timer.cancel()
            flush_timer = None

    if immediate:
        flush_dirty_sheets()
    else:
        with dirty_lock:
            flush_timer = threading.Timer(0.35, flush_dirty_sheets)
            flush_timer.daemon = True
            flush_timer.start()

app_data = load_data()
shops = app_data.get('shops', default_data['shops'])
staffs_db = app_data['staffs_db']
required_settings = app_data['required_settings']
deadline_settings = app_data['deadline_settings']
wishes_data = app_data['wishes_data']
shifts_data = app_data['shifts_data']
published_shifts_data = app_data['published_shifts_data']
actual_shifts_data = app_data['actual_shifts_data']
admin_credentials = app_data['admin_credentials']
timeclock_logs = app_data.get('timeclock_logs', [])
last_saved_str = get_now_jst().strftime('%H:%M:%S')

def refresh_global_data():
    global shops, staffs_db, required_settings, deadline_settings, wishes_data, shifts_data, published_shifts_data, actual_shifts_data, admin_credentials, timeclock_logs
    with dirty_lock:
        has_pending = len(dirty_sheets) > 0
    if not save_lock.locked() and not has_pending:
        new_data = load_data()
        if new_data and new_data.get('staffs_db') is not None:
            shops = new_data.get('shops', shops)
            staffs_db = new_data['staffs_db']
            required_settings = new_data['required_settings']
            deadline_settings = new_data['deadline_settings']
            wishes_data = new_data['wishes_data']
            shifts_data = new_data['shifts_data']
            published_shifts_data = new_data['published_shifts_data']
            actual_shifts_data = new_data['actual_shifts_data']
            admin_credentials = new_data['admin_credentials']
            timeclock_logs = new_data.get('timeclock_logs', [])
            return True
    return False

def background_auto_sync():
    while True:
        time.sleep(60)
        refresh_global_data()

threading.Thread(target=background_auto_sync, daemon=True).start()

def get_month_weeks(year, month):
    cal = calendar.Calendar(firstweekday=0)
    return [[{'full_date': dt.strftime('%Y-%m-%d'), 'date_str': f"{dt.month}/{dt.day}", 'weekday': ['月', '火', '水', '木', '金', '土', '日'][dt.weekday()], 'is_weekend': dt.weekday() >= 5, 'in_month': dt.month == month} for dt in week] for week in cal.monthdatescalendar(year, month)]

def get_month_days(year, month):
    _, last_day = calendar.monthrange(year, month)
    days = [{'full_date': datetime(year, month, day).strftime('%Y-%m-%d'), 'date_str': f"{month}/{day}", 'weekday': ['月', '火', '水', '木', '金', '土', '日'][datetime(year, month, day).weekday()], 'is_weekend': datetime(year, month, day).weekday() >= 5} for day in range(1, last_day + 1)]
    return days[:15], days[15:], f"{year}年{month}月"

# ==========================================
# 共通：時計ピッカー HTML / CSS / JS
# ==========================================
CLOCK_PICKER_PARTIAL = """
<style>
  .tp-trigger { display: inline-flex; align-items: center; justify-content: center; background: #262626; color: #E0E0E0; border: 1px solid #444; border-radius: 4px; cursor: pointer; font-variant-numeric: tabular-nums; user-select: none; transition: border-color 0.15s, background 0.15s; }
  .tp-trigger:hover { border-color: #D4AF37; background: #2f2f2f; }
  .tp-trigger.has-val { color: #FFA726; font-weight: bold; border-color: #665218; }
  .tp-cell-btn { font-size: 10px; padding: 2px 4px; min-width: 34px; }
  .tp-form-btn { font-size: 13px; padding: 8px 10px; width: 100%; box-sizing: border-box; justify-content: space-between; }
  .tp-overlay { display: none; position: fixed; inset: 0; background: rgba(0,0,0,0.82); z-index: 10000; justify-content: center; align-items: center; }
  .tp-modal { background: #1E1E1E; border: 1px solid #D4AF37; border-radius: 14px; padding: 16px; width: 295px; box-shadow: 0 12px 30px rgba(0,0,0,0.9); text-align: center; }
  .tp-mode-tabs { display: flex; gap: 6px; margin-bottom: 10px; }
  .tp-mode-tab { flex: 1; padding: 6px; border-radius: 6px; background: #262626; color: #aaa; border: 1px solid #333; font-size: 12px; font-weight: bold; cursor: pointer; }
  .tp-mode-tab.active { background: #D4AF37; color: #121212; border-color: #D4AF37; }
  .tp-display { font-size: 26px; font-weight: bold; color: #FFA726; letter-spacing: 2px; margin: 4px 0 10px 0; font-variant-numeric: tabular-nums; }
  .tp-display span { cursor: pointer; padding: 2px 6px; border-radius: 4px; }
  .tp-display span.active-part { background: rgba(212, 175, 55, 0.25); color: #D4AF37; }
  .tp-face { position: relative; width: 230px; height: 230px; border-radius: 50%; background: #141414; border: 2px solid #333; margin: 0 auto 12px auto; }
  .tp-center-dot { position: absolute; width: 8px; height: 8px; background: #D4AF37; border-radius: 50%; top: 50%; left: 50%; transform: translate(-50%, -50%); z-index: 3; }
  .tp-hand { position: absolute; top: 50%; left: 50%; height: 2px; background: #D4AF37; transform-origin: 0 50%; z-index: 2; pointer-events: none; transition: transform 0.15s, width 0.15s; }
  .tp-num { position: absolute; width: 30px; height: 30px; margin: -15px 0 0 -15px; border-radius: 50%; display: flex; align-items: center; justify-content: center; font-size: 12px; font-weight: bold; cursor: pointer; color: #E0E0E0; z-index: 4; transition: background 0.12s, color 0.12s; }
  .tp-num.inner { width: 24px; height: 24px; margin: -12px 0 0 -12px; font-size: 10px; color: #64b5f6; }
  .tp-num:hover { background: rgba(212,175,55,0.3); }
  .tp-num.selected { background: #D4AF37; color: #121212; }
  .tp-quick-grid { display: flex; flex-wrap: wrap; gap: 4px; justify-content: center; margin-bottom: 10px; }
  .tp-quick-btn { padding: 4px 7px; font-size: 11px; background: #262626; color: #E0E0E0; border: 1px solid #444; border-radius: 4px; cursor: pointer; }
  .tp-quick-btn:hover { border-color: #D4AF37; color: #D4AF37; }
  .tp-actions { display: flex; gap: 6px; justify-content: space-between; }
  .tp-actions button { flex: 1; padding: 7px; font-size: 12px; border-radius: 6px; }
</style>

<div id="clockPickerModal" class="tp-overlay" onclick="if(event.target===this) window.clockPicker.close()">
  <div class="tp-modal">
    <div id="tpTitle" style="font-size:12px; color:#aaa; margin-bottom:6px;">🕒 時間を選択</div>
    <div id="tpRangeTabs" class="tp-mode-tabs" style="display:none;">
      <button type="button" id="tpTabStart" class="tp-mode-tab active" onclick="window.clockPicker.switchTarget('start')">入り時間</button>
      <button type="button" id="tpTabEnd" class="tp-mode-tab" onclick="window.clockPicker.switchTarget('end')">上がり時間</button>
    </div>
    <div class="tp-display">
      <span id="tpHourDisp" class="active-part" onclick="window.clockPicker.setStep('hour')">17</span>:<span id="tpMinDisp" onclick="window.clockPicker.setStep('min')">00</span>
    </div>
    <div id="tpFace" class="tp-face">
      <div class="tp-center-dot"></div>
      <div id="tpHand" class="tp-hand"></div>
      <div id="tpNumbers"></div>
    </div>
    <div class="tp-quick-grid">
      <button type="button" class="tp-quick-btn" onclick="window.clockPicker.quickSelect('17:00')">17:00</button>
      <button type="button" class="tp-quick-btn" onclick="window.clockPicker.quickSelect('18:00')">18:00</button>
      <button type="button" class="tp-quick-btn" onclick="window.clockPicker.quickSelect('22:00')">22:00</button>
      <button type="button" class="tp-quick-btn" onclick="window.clockPicker.quickSelect('23:00')">23:00</button>
      <button type="button" class="tp-quick-btn" onclick="window.clockPicker.quickSelect('00:00')">00:00</button>
      <button type="button" class="tp-quick-btn" onclick="window.clockPicker.quickSelect('02:00')">02:00</button>
    </div>
    <div class="tp-actions">
      <button type="button" onclick="window.clockPicker.clearCurrent()" style="background:#444; color:#fff;">クリア</button>
      <button type="button" onclick="window.clockPicker.close()" style="background:#555; color:#fff;">閉じる</button>
      <button type="button" onclick="window.clockPicker.confirm()" style="background:#D4AF37; color:#121212;">決定</button>
    </div>
  </div>
</div>

<script>
window.clockPicker = {
  startInputId: null, endInputId: null, activeTarget: 'start', step: 'hour', selHour: 17, selMin: 0, onDoneCallback: null,
  openRange: function(startId, endId, initialTarget, titleText, onDone) {
    this.startInputId = startId; this.endInputId = endId; this.onDoneCallback = onDone || null;
    document.getElementById('tpTitle').innerText = titleText || '🕒 時間を選択';
    document.getElementById('tpRangeTabs').style.display = endId ? 'flex' : 'none';
    this.switchTarget(initialTarget || 'start', true);
    document.getElementById('clockPickerModal').style.display = 'flex';
  },
  switchTarget: function(target, keepOpen) {
    if (!keepOpen && this.activeTarget !== target) {
      this.applyToInput(this.activeTarget, `${String(this.selHour).padStart(2,'0')}:${String(this.selMin).padStart(2,'0')}`, false);
    }
    this.activeTarget = target;
    document.getElementById('tpTabStart').classList.toggle('active', target === 'start');
    document.getElementById('tpTabEnd').classList.toggle('active', target === 'end');
    const inp = document.getElementById(target === 'start' ? this.startInputId : this.endInputId);
    const curVal = inp ? inp.value : '';
    if (curVal && curVal.includes(':')) {
      const [h, m] = curVal.split(':').map(Number);
      this.selHour = isNaN(h) ? (target === 'start' ? 17 : 23) : h;
      this.selMin = isNaN(m) ? 0 : m;
    } else {
      this.selHour = (target === 'start') ? 17 : 23;
      this.selMin = 0;
    }
    this.setStep('hour');
  },
  setStep: function(step) {
    this.step = step;
    document.getElementById('tpHourDisp').classList.toggle('active-part', step === 'hour');
    document.getElementById('tpMinDisp').classList.toggle('active-part', step === 'min');
    this.renderFace();
  },
  renderFace: function() {
    document.getElementById('tpHourDisp').innerText = String(this.selHour).padStart(2, '0');
    document.getElementById('tpMinDisp').innerText = String(this.selMin).padStart(2, '0');
    const container = document.getElementById('tpNumbers'), hand = document.getElementById('tpHand');
    container.innerHTML = '';
    const cx = 115, cy = 115;
    if (this.step === 'hour') {
      const outerHours = [12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23];
      const innerHours = [0, 1, 2, 3, 4, 5, 9, 10, 11];
      const outerR = 92, innerR = 56;
      outerHours.forEach((h, idx) => {
        const rad = (idx * 30 - 90) * Math.PI / 180;
        const el = document.createElement('div');
        el.className = 'tp-num' + (this.selHour === h ? ' selected' : '');
        el.style.left = (cx + outerR * Math.cos(rad)) + 'px'; el.style.top = (cy + outerR * Math.sin(rad)) + 'px';
        el.innerText = h; el.onclick = () => { this.selHour = h; this.setStep('min'); };
        container.appendChild(el);
      });
      innerHours.forEach(h => {
        const rad = ((h % 12) * 30 - 90) * Math.PI / 180;
        const el = document.createElement('div');
        el.className = 'tp-num inner' + (this.selHour === h ? ' selected' : '');
        el.style.left = (cx + innerR * Math.cos(rad)) + 'px'; el.style.top = (cy + innerR * Math.sin(rad)) + 'px';
        el.innerText = h === 0 ? '0(24)' : h; el.onclick = () => { this.selHour = h; this.setStep('min'); };
        container.appendChild(el);
      });
      const isOuter = outerHours.includes(this.selHour);
      hand.style.width = (isOuter ? outerR : innerR) + 'px';
      hand.style.transform = `rotate(${(this.selHour % 12) * 30 - 90}deg)`;
    } else {
      const mins = [0, 5, 10, 15, 20, 25, 30, 35, 40, 45, 50, 55], r = 90;
      mins.forEach((m, idx) => {
        const rad = (idx * 30 - 90) * Math.PI / 180;
        const el = document.createElement('div');
        el.className = 'tp-num' + (this.selMin === m ? ' selected' : '');
        el.style.left = (cx + r * Math.cos(rad)) + 'px'; el.style.top = (cy + r * Math.sin(rad)) + 'px';
        el.innerText = String(m).padStart(2, '0'); el.onclick = () => { this.selMin = m; this.confirm(); };
        container.appendChild(el);
      });
      hand.style.width = r + 'px';
      hand.style.transform = `rotate(${(this.selMin / 5) * 30 - 90}deg)`;
    }
  },
  applyToInput: function(target, valStr, triggerCb) {
    const id = (target === 'start') ? this.startInputId : this.endInputId;
    const inp = document.getElementById(id), btn = document.getElementById('disp_' + id);
    if (inp) inp.value = valStr;
    if (btn) {
      if (valStr) {
        btn.innerText = valStr;
        btn.classList.add('has-val');
      } else {
        btn.innerText = btn.getAttribute('data-empty') || ((target === 'start') ? '開始' : '終了');
        btn.classList.remove('has-val');
      }
    }
    if (triggerCb && this.onDoneCallback) this.onDoneCallback();
  },
  quickSelect: function(valStr) {
    const [h, m] = valStr.split(':').map(Number);
    this.selHour = h; this.selMin = m; this.confirm();
  },
  confirm: function() {
    const valStr = `${String(this.selHour).padStart(2,'0')}:${String(this.selMin).padStart(2,'0')}`;
    this.applyToInput(this.activeTarget, valStr, true);
    if (this.activeTarget === 'start' && this.endInputId) this.switchTarget('end', true);
    else this.close();
  },
  clearCurrent: function() { this.applyToInput(this.activeTarget, '', true); this.close(); },
  close: function() { document.getElementById('clockPickerModal').style.display = 'none'; }
};
</script>
"""

# ==========================================
# HTML - 管理者画面
# ==========================================
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>{{ current_shop.name }} シフト・勤怠管理</title>
  <style>
    html { scroll-behavior: auto !important; }
    body { font-family: 'Noto Sans JP', sans-serif; margin: 0; background-color: #121212; color: #E0E0E0; display: flex; flex-direction: column; min-height: 100vh; }
    header { background-color: #1E1E1E; padding: 10px 20px; display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #D4AF37; position: fixed; top: 0; left: 0; width: 100%; z-index: 1000; box-sizing: border-box; flex-wrap: wrap; gap: 6px; }
    header h1 { display: flex; align-items: center; gap: 10px; margin: 0; font-size: 17px; color: #D4AF37; }
    .container { display: flex; gap: 15px; padding: 75px 15px 15px 15px; flex-wrap: wrap; margin-bottom: 20px; flex: 1; }
    aside { width: 185px; background-color: #1E1E1E; padding: 15px; border-radius: 8px; box-shadow: 0 4px 6px rgba(0,0,0,0.5); }
    aside h2 { font-size: 15px; color: #D4AF37; border-bottom: 1px solid #D4AF37; padding-bottom: 8px; margin-top: 0; }
    aside ul { list-style: none; padding: 0; margin: 10px 0 0 0; }
    aside ul li { margin-bottom: 8px; }
    aside ul li a { text-decoration: none; color: #E0E0E0; font-size: 13px; display: block; padding: 6px; border-radius: 4px; }
    aside ul li a.active { background-color: #D4AF37; color: #121212; font-weight: bold; }
    main { flex: 1; padding: 0 10px 10px 10px; min-width: 0; }
    .card { background: #1E1E1E; padding: 15px; border-radius: 8px; margin-bottom: 15px; border-left: 5px solid #D4AF37; }
    .card h3 { color: #D4AF37; font-size: 16px; margin-top: 0; border-bottom: 1px solid #333; padding-bottom: 8px; }
    form { display: flex; flex-direction: column; gap: 8px; }
    input, select, button { padding: 6px; border: 1px solid #333; border-radius: 4px; font-size: 12px; background: #262626; color: #E0E0E0; }
    button { background-color: #D4AF37; color: #121212; border: none; cursor: pointer; font-weight: bold; }
    .btn-green { background-color: #2E7D32; color: #FFFFFF; }
    .btn-danger { background-color: #D32F2F; color: #FFFFFF; }
    .table-responsive { overflow-x: auto; background: #1E1E1E; padding: 15px; border-radius: 8px; margin-bottom: 15px; max-height: 550px; }
    table { width: 100%; border-collapse: collapse; margin-top: 5px; white-space: nowrap; font-size: 12px; color: #E0E0E0; }
    th, td { border: 1px solid #333; padding: 5px 6px; text-align: center; background: #1E1E1E; }
    th { background-color: #262626; color: #D4AF37; position: sticky; top: 0; z-index: 2; }
    .shift-table th:first-child, .shift-table td:first-child { position: sticky; left: 0; z-index: 3; background-color: #1E1E1E; box-shadow: 2px 0 5px rgba(0,0,0,0.5); }
    .shift-table thead th:first-child { z-index: 4; background-color: #262626; }
    .shift-table tr.manager-row td:first-child { background-color: #262012; border-right: 2px solid #D4AF37; }
    .shift-table tr.summary-row td:first-child { background-color: #262626; }
    .weekend { background-color: #261111 !important; }
    .staff-grid { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 8px; max-height: 150px; overflow-y: auto; }
    .staff-chip { background: #262626; border: 1px solid #333; padding: 4px 8px; border-radius: 4px; display: flex; align-items: center; gap: 6px; font-size: 12px; }
    .staff-chip.is-mgr { border-color: #D4AF37; background: #262012; }
    .staff-name-btn { background: none; border: none; padding: 0; color: #E0E0E0; font-weight: bold; cursor: pointer; text-decoration: underline; }
    .wish-box { background: #1A1A1A; padding: 15px; border-radius: 8px; margin-bottom: 20px; border-left: 5px solid #2E7D32; color: #E0E0E0; }
    .admin-tab-menu { display: flex; gap: 6px; margin-bottom: 12px; flex-wrap: wrap; }
    .admin-tab-btn { padding: 8px 16px; background: #1E1E1E; border: 1px solid #333; border-radius: 4px; font-weight: bold; cursor: pointer; font-size: 12px; color: #E0E0E0; }
    .admin-tab-btn.active { background: #D4AF37; color: #121212; border-color: #D4AF37; }
    .admin-tab-content { display: none; }
    .admin-tab-content.active { display: block; }
    .wish-card-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(220px, 1fr)); gap: 10px; margin-top: 10px; }
    .wish-card { background: #262626; border: 1px solid #333; border-radius: 6px; padding: 10px; }
    .wish-card-header { font-weight: bold; color: #D4AF37; border-bottom: 1px solid #444; padding-bottom: 4px; margin-bottom: 6px; display: flex; justify-content: space-between; }
    .wish-item { font-size: 11px; margin: 3px 0; background: #181818; padding: 3px 6px; border-radius: 3px; display: flex; justify-content: space-between; align-items: center; }
    .badge-pending { background: #e67e22; color: #fff; padding: 2px 6px; border-radius: 3px; font-size: 10px; font-weight: bold; }
    .badge-approved { background: #27ae60; color: #fff; padding: 2px 6px; border-radius: 3px; font-size: 10px; font-weight: bold; }
    .mgr-badge { background: #D4AF37; color: #121212; padding: 1px 5px; border-radius: 3px; font-size: 9px; font-weight: bold; }
    .save-indicator { font-size: 11px; color: #4caf50; background: #1a2e1a; padding: 4px 8px; border-radius: 4px; border: 1px solid #2e7d32; }
    .refresh-indicator { font-size: 11px; color: #64b5f6; background: #152232; padding: 4px 8px; border-radius: 4px; border: 1px solid #1976d2; }
    .refresh-indicator.paused { color: #FFA726; background: #2e2212; border-color: #f57c00; }
    .pause-btn { font-size: 11px; padding: 4px 8px; background: #262626; color: #E0E0E0; border: 1px solid #555; border-radius: 4px; cursor: pointer; font-weight: bold; }
    .pause-btn.is-paused { background: #2E7D32; color: #fff; border-color: #4caf50; }
    .today-kpi { background: #262626; border: 1px solid #333; border-radius: 6px; padding: 10px 14px; margin-bottom: 10px; display: inline-block; min-width: 200px; }
    .today-kpi-label { font-size: 11px; color: #aaa; margin-bottom: 4px; }
    .today-kpi-val { font-size: 22px; font-weight: bold; color: #FFA726; }
    .cell-working { background: rgba(76, 175, 80, 0.08) !important; }
    .cell-off { background: rgba(244, 67, 54, 0.08) !important; }
  </style>
</head>
<body>
  <header>
    <h1><strong>{{ current_shop.name }}</strong> 管理画面</h1>
    <div style="display: flex; gap: 6px; align-items: center; flex-wrap: wrap;">
      {% if is_admin %}
      <span id="refreshCountdown" class="refresh-indicator">🔄 自動更新まで 60秒</span>
      <button type="button" id="togglePauseBtn" class="pause-btn" onclick="window.customActions.toggleAutoRefreshPause()">⏸️ 一時停止</button>
      <span id="saveStatus" class="save-indicator">☁️ 保存済 ({{ last_saved_str }})</span>
      {% endif %}
      <select onchange="window.location.href='/?shop_id=' + this.value" style="font-size: 12px; padding: 4px; border-color: #D4AF37; font-weight: bold;">
        {% for s in shops %}
        <option value="{{ s.id }}" {% if s.id == current_shop.id %}selected{% endif %}>🏪 {{ s.name }}</option>
        {% endfor %}
      </select>
      {% if is_admin %}
      <a href="/logout"><button class="btn-danger" style="padding: 5px 10px; font-size: 11px;">ログアウト</button></a>
      {% endif %}
    </div>
  </header>

  {% if not is_admin %}
    <div class="card" style="max-width: 350px; margin: 100px auto; padding: 25px;">
      <h2 style="text-align: center; color: #D4AF37; margin-top: 0;">🔒 管理者ログイン</h2>
      <form method="POST" action="/admin_login">
        <input type="hidden" name="shop_id" value="{{ current_shop.id }}">
        <input type="password" name="password" placeholder="管理者パスワード" required style="padding: 8px;" autofocus>
        <button type="submit" style="padding: 8px;">ログイン</button>
      </form>
      {% if login_error %}<div style="color:#ff5252; font-size:12px; margin-top:8px; font-weight:bold;">⚠️ パスワードが間違っています。</div>{% endif %}
      <div style="margin-top: 15px; padding-top: 12px; border-top: 1px solid #333; text-align: center;">
        <a href="/clock?shop_id={{ current_shop.id }}" style="color: #64b5f6; font-size: 12px; text-decoration: none;">⏱️ 店舗タイムカード画面へ戻る</a>
      </div>
    </div>
  {% else %}
    {{ clock_picker_partial|safe }}
    <div class="container">
      <aside class="no-print">
        <h2>🖥️ 管理メニュー</h2>
        <ul>
          <li><a href="/" class="active">📊 シフト・勤怠管理</a></li>
          <li><a href="/clock_mode?shop_id={{ current_shop.id }}" onclick="return confirm('管理画面をロックして店舗打刻専用モードに切り替えますか？')" style="background: #2c3e50; color: #fff;">⏱️ 店舗打刻モードへ切替</a></li>
          <li><a href="/admin/settings">⚙️ 店舗・パス設定</a></li>
        </ul>
        <button onclick="window.customActions.generateAutoShift()" style="width: 100%; margin-top: 12px; background: #8e44ad; padding: 8px; font-size: 12px; color: white;">🤖 自動シフト作成</button>
        <button class="btn-green" onclick="window.customActions.publishShifts()" style="width: 100%; margin-top: 8px; padding: 8px; font-size: 12px; background: #27ae60;">📢 シフトを確定・公開</button>
        <button onclick="window.customActions.syncFromSheets()" style="width: 100%; margin-top: 15px; background: #3498db; padding: 8px; font-size: 12px; color: white;">🔄 今すぐ最新同期</button>
      </aside>

      <main id="mainContent">
        <div class="no-print" style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px;">
          <form method="GET" action="/" style="flex-direction: row; gap: 4px;">
            <input type="hidden" name="shop_id" value="{{ current_shop.id }}">
            <select name="year" onchange="this.form.submit()">
              <option value="2025" {% if current_year == 2025 %}selected{% endif %}>2025年</option>
              <option value="2026" {% if current_year == 2026 %}selected{% endif %}>2026年</option>
              <option value="2027" {% if current_year == 2027 %}selected{% endif %}>2027年</option>
            </select>
            <select name="month" onchange="this.form.submit()">
              {% for m in range(1, 13) %}<option value="{{ m }}" {% if current_month == m %}selected{% endif %}>{{ m }}月</option>{% endfor %}
            </select>
            <select name="week_idx" onchange="this.form.submit()">
              <option value="all" {% if selected_week_idx == 'all' %}selected{% endif %}>📅 全体表示</option>
              {% for w_idx in range(weeks|length) %}<option value="{{ w_idx }}" {% if selected_week_idx|string == w_idx|string %}selected{% endif %}>第{{ w_idx+1 }}週</option>{% endfor %}
            </select>
          </form>
        </div>

        <div class="admin-tab-menu no-print">
          <button type="button" id="btn-tab-shift-create" class="admin-tab-btn active" onclick="window.customActions.switchAdminTab('tab-shift-create', this)">📊 シフト作成・管理</button>
          <button type="button" id="btn-tab-actual-work" class="admin-tab-btn" onclick="window.customActions.switchAdminTab('tab-actual-work', this)">
            💰 勤怠打刻承認・給料確定
            {% set pending_count = all_shop_timeclock|selectattr('approved', 'ne', '1')|list|length %}
            {% if pending_count > 0 %}<span style="background:#e74c3c; color:white; padding:1px 6px; border-radius:10px; margin-left:4px;">{{ pending_count }}</span>{% endif %}
          </button>
        </div>

        <!-- タブ1: シフト作成 -->
        <div id="tab-shift-create" class="admin-tab-content active">
          <div class="no-print" style="display: flex; gap: 12px; flex-wrap: wrap; margin-bottom: 12px;">
            <div class="card" style="flex: 1; min-width: 260px; margin-bottom: 0;">
              <h3>スタッフ管理 ({{ current_shop.short_name }} / {{ staffs|length }}名)</h3>
              <form onsubmit="window.customActions.submitAddStaff(event)" style="flex-direction: row; gap: 4px; flex-wrap: wrap;">
                <input type="text" id="new_staff_code" placeholder="番号(自動)" style="width: 65px;">
                <input type="text" id="new_staff_name" placeholder="スタッフ名" required style="flex: 1; min-width: 80px;">
                <input type="number" id="new_staff_wage" placeholder="時給" value="1100" min="0" required style="width: 55px;">
                <select id="new_staff_pos" style="width: 65px;">
                  <option value="">なし</option><option value="K">K</option><option value="F">F</option><option value="Y">Y</option>
                </select>
                <button type="submit" class="btn-green" style="padding: 5px 8px;">追加</button>
              </form>
              <div class="staff-grid">
                {% for staff, info in staffs.items() %}
                {% set is_mgr = (staff == current_shop.get('manager_name', '')) %}
                <div class="staff-chip {% if is_mgr %}is-mgr{% endif %}">
                  <button type="button" class="staff-name-btn" onclick="window.customActions.openPassModal('{{ staff }}', {{ info.hourly_wage }}, '{{ info.default_position }}', '{{ info.staff_code }}')">
                    {% if is_mgr %}<span class="mgr-badge">👑店長</span> {% endif %}<span style="color:#64b5f6; font-size:10px;">No.{{ info.staff_code }}</span> {{ staff }} <span style="font-size: 10px; color: #D4AF37;">[{{ info.default_position or '-' }}]</span>
                  </button>
                  <button onclick="window.customActions.deleteStaff('{{ staff }}')" class="btn-danger" style="padding: 1px 4px; font-size: 9px;">削除</button>
                </div>
                {% endfor %}
              </div>
            </div>

            <div class="card" style="flex: 1; min-width: 260px; margin-bottom: 0;">
              <h3>提出期限（前半/後半） & 必要人数</h3>
              <form onsubmit="window.customActions.submitDeadline(event)" style="flex-direction: column; gap: 4px; margin-bottom: 8px;">
                <div style="display:flex; gap:4px; align-items:center;">
                  <span style="font-size:10px; width:45px;">前半:</span>
                  <input type="datetime-local" id="deadline_first" value="{{ deadline_first_val }}" style="flex:1; font-size:10px; padding:3px;">
                </div>
                <div style="display:flex; gap:4px; align-items:center;">
                  <span style="font-size:10px; width:45px;">後半:</span>
                  <input type="datetime-local" id="deadline_second" value="{{ deadline_second_val }}" style="flex:1; font-size:10px; padding:3px;">
                </div>
                <button type="submit" style="padding: 4px; font-size: 10px;">締切日時を保存</button>
              </form>
              <form onsubmit="window.customActions.submitReq(event)">
                <select id="req_day" style="font-size: 11px; padding: 4px;">
                  <option value="月">月</option><option value="火">火</option><option value="水">水</option><option value="木">木</option><option value="金">金</option><option value="土">土</option><option value="日">日</option>
                </select>
                <div style="display: flex; gap: 3px;">
                  <input type="number" id="req_k" placeholder="K" min="0" required style="width: 100%; padding: 4px;">
                  <input type="number" id="req_f" placeholder="F" min="0" required style="width: 100%; padding: 4px;">
                  <input type="number" id="req_y" placeholder="Y" min="0" required style="width: 100%; padding: 4px;">
                </div>
                <button type="submit" style="padding: 5px; font-size: 11px;">人数保存</button>
              </form>
            </div>
          </div>

          <div id="passModal" style="display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.8); z-index: 9999; justify-content: center; align-items: center;">
            <div class="card" style="width: 280px;">
              <h3>🔑 スタッフ情報変更</h3>
              <p id="modalStaffLabel" style="font-size: 12px; color: #FFA726; margin-bottom: 8px;"></p>
              <label style="font-size: 11px; display: block;">シフト番号:</label>
              <input type="text" id="modalNewCode" style="width: 100%; margin-bottom: 6px;">
              <label style="font-size: 11px; display: block;">基本ポジション:</label>
              <select id="modalNewPos" style="width: 100%; margin-bottom: 6px;">
                <option value="">なし</option><option value="K">K</option><option value="F">F</option><option value="Y">Y</option>
              </select>
              <label style="font-size: 11px; display: block;">時給 (円):</label>
              <input type="number" id="modalNewWage" style="width: 100%; margin-bottom: 6px;" min="0">
              <label style="font-size: 11px; display: block;">新しいパスワード:</label>
              <input type="text" id="modalNewPass" placeholder="未入力ならそのまま" style="width: 100%; margin-bottom: 12px;">
              <div style="display: flex; gap: 8px; justify-content: flex-end;">
                <button type="button" onclick="window.customActions.closePassModal()" style="background: #95a5a6; padding: 5px 10px;">キャンセル</button>
                <button type="button" onclick="window.customActions.submitPassModal()" style="padding: 5px 10px;">保存</button>
              </div>
            </div>
          </div>

          <div class="wish-box no-print">
            <div style="display: flex; justify-content: space-between; align-items: center;">
              <h3 style="margin: 0; color: #2E7D32; font-size: 15px;">📥 スタッフ希望提出状況 ({{ current_shop.short_name }})</h3>
              <button onclick="window.customActions.applyAllWishes()" class="btn-green" style="padding: 5px 10px; font-size: 11px;">📥 全希望を一括反映</button>
            </div>
            <div class="wish-card-grid">
              {% for staff, info in staffs.items() %}
              {% set is_mgr = (staff == current_shop.get('manager_name', '')) %}
              <div class="wish-card">
                <div class="wish-card-header">
                  <span>{% if is_mgr %}<span class="mgr-badge">店長</span> {% else %}👤 {% endif %}{{ staff }} <small style="color:#64b5f6;">(No.{{ info.staff_code }})</small></span>
                </div>
                {% set staff_wishes = [] %}
                {% for w in wishes %}{% if w.staff_name == staff %}{% set _ = staff_wishes.append(w) %}{% endif %}{% endfor %}
                {% if staff_wishes|length > 0 %}
                  {% for w in staff_wishes %}
                  <div class="wish-item">
                    <span>
                      <strong>{{ w.date.split('-')[1]|int }}/{{ w.date.split('-')[2]|int }}</strong>: 
                      {% if w.shift == '希望休' %}<span style="color:#ff5252;">休</span>{% else %}<span style="color:#4caf50;">出</span>{% endif %}
                      {% if w.time and w.time != '-' %}<small>({{ w.time }})</small>{% endif %}
                    </span>
                    <button onclick="window.customActions.applyOneWish('{{ w.staff_name }}', '{{ w.date }}', '{{ w.shift }}', '{{ w.time }}')" style="padding: 1px 4px; font-size: 9px; background: #D4AF37; color: #121212; border-radius: 3px; cursor: pointer;">反映</button>
                  </div>
                  {% endfor %}
                {% else %}
                  <div style="font-size:11px; color:#777; padding:4px 0;">（未提出）</div>
                {% endif %}
              </div>
              {% endfor %}
            </div>
          </div>

          {% macro render_table(days_list, tbl_id) %}
          <div class="table-responsive" data-scroll-key="{{ tbl_id }}">
            <table class="shift-table">
              <thead>
                <tr>
                  <th>名前</th>
                  {% for day_info in days_list %}
                  <th class="{% if day_info.is_weekend %}weekend{% endif %}">{{ day_info.date_str }}<br><small>({{ day_info.weekday }})</small></th>
                  {% endfor %}
                </tr>
              </thead>
              <tbody>
                {% for staff, s_info in staffs.items() %}
                {% set is_mgr = (staff == current_shop.get('manager_name', '')) %}
                <tr class="{% if is_mgr %}manager-row{% endif %}">
                  <td>
                    {% if is_mgr %}<span class="mgr-badge">👑店長</span> {% endif %}<small style="color:#64b5f6;">No.{{ s_info.staff_code }}</small> <strong>{{ staff }}</strong><br>
                    <small style="color: #D4AF37; font-weight: bold;">[{{ s_info.default_position or '-' }}]</small>
                  </td>
                  {% for day_info in days_list %}
                    {% set current_shift = namespace(val='-', start='', end='') %}
                    {% for s in shifts %}
                      {% if s.staff_name == staff and s.date == day_info.full_date %}
                        {% set current_shift.val = s.shift %}
                        {% if '-' in s.time %}
                          {% set parts = s.time.split('-') %}
                          {% set current_shift.start = parts[0] %}
                          {% set current_shift.end = parts[1] if parts|length > 1 else '' %}
                        {% endif %}
                      {% endif %}
                    {% endfor %}
                    {% set is_off = (current_shift.val == '希望休') %}
                    {% set is_working = (not is_off) and (current_shift.start != '' or current_shift.end != '' or current_shift.val not in ('-', '')) %}
                  <td id="cell_{{ staff }}_{{ day_info.full_date }}" class="{% if is_off %}cell-off{% elif is_working %}cell-working{% endif %}">
                    <select class="shift-status-select" data-staff="{{ staff }}" data-date="{{ day_info.full_date }}" data-default-pos="{{ s_info.default_position }}" id="shift_{{ staff }}_{{ day_info.full_date }}" onchange="window.customActions.onStatusChange('{{ staff }}', '{{ day_info.full_date }}')" style="padding: 2px 4px; font-size: 11px; {% if is_off %}color: #ff5252; font-weight: bold;{% endif %}">
                      <option value="-" {% if not is_off %}selected{% endif %}>-</option>
                      <option value="希望休" {% if is_off %}selected{% endif %}>休</option>
                    </select>
                    <div style="margin-top: 3px; display: flex; gap: 2px; justify-content: center; align-items: center;">
                      <input type="hidden" id="start_{{ staff }}_{{ day_info.full_date }}" value="{{ '' if is_off else current_shift.start }}">
                      <input type="hidden" id="end_{{ staff }}_{{ day_info.full_date }}" value="{{ '' if is_off else current_shift.end }}">
                      <span id="disp_start_{{ staff }}_{{ day_info.full_date }}" data-empty="入り" class="tp-trigger tp-cell-btn {% if not is_off and current_shift.start %}has-val{% endif %}"
                            onclick="window.clockPicker.openRange('start_{{ staff }}_{{ day_info.full_date }}', 'end_{{ staff }}_{{ day_info.full_date }}', 'start', '🕒 {{ staff }} ({{ day_info.date_str }})', () => window.customActions.onTimeChange('{{ staff }}', '{{ day_info.full_date }}'))">
                        {{ ('' if is_off else current_shift.start) or '入り' }}
                      </span>
                      <span id="disp_end_{{ staff }}_{{ day_info.full_date }}" data-empty="上がり" class="tp-trigger tp-cell-btn {% if not is_off and current_shift.end %}has-val{% endif %}"
                            onclick="window.clockPicker.openRange('start_{{ staff }}_{{ day_info.full_date }}', 'end_{{ staff }}_{{ day_info.full_date }}', 'end', '🕒 {{ staff }} ({{ day_info.date_str }})', () => window.customActions.onTimeChange('{{ staff }}', '{{ day_info.full_date }}'))">
                        {{ ('' if is_off else current_shift.end) or '上がり' }}
                      </span>
                    </div>
                  </td>
                  {% endfor %}
                </tr>
                {% endfor %}

                <tr class="summary-row" style="background: #262626; border-top: 2px solid #D4AF37;">
                  <td style="font-weight: bold; font-size: 11px;">現在の人員<br><small style="color: #888;">(過不足)</small></td>
                  {% for day_info in days_list %}
                  {% set req = requirements.get(day_info.weekday, {'K':0, 'F':0, 'Y':0}) %}
                  {% set count = namespace(k=0, f=0, y=0) %}
                  {% for staff, s_info in staffs.items() %}
                    {% set ns_work = namespace(active=false) %}
                    {% for s in shifts %}
                      {% if s.staff_name == staff and s.date == day_info.full_date %}
                        {% set s_has_time = ('-' in s.time and (s.time.split('-')[0] != '' or (s.time.split('-')|length > 1 and s.time.split('-')[1] != ''))) %}
                        {% if s.shift != '希望休' and (s_has_time or s.shift not in ('-', '')) %}
                          {% set ns_work.active = true %}
                        {% endif %}
                      {% endif %}
                    {% endfor %}
                    {% if ns_work.active %}
                      {% if s_info.default_position == 'K' %}{% set count.k = count.k + 1 %}{% endif %}
                      {% if s_info.default_position == 'F' %}{% set count.f = count.f + 1 %}{% endif %}
                      {% if s_info.default_position == 'Y' %}{% set count.y = count.y + 1 %}{% endif %}
                    {% endif %}
                  {% endfor %}
                  <td class="count-cell" data-date="{{ day_info.full_date }}" data-req-k="{{ req['K'] }}" data-req-f="{{ req['F'] }}" data-req-y="{{ req['Y'] }}" style="font-size: 10px; line-height: 1.4; font-weight: bold; background: #262626;">
                    <div class="cnt-k" style="color: {% if count.k < req['K'] %}#ff5252{% else %}#4caf50{% endif %};">K: {{ count.k }} / {{ req['K'] }}</div>
                    <div class="cnt-f" style="color: {% if count.f < req['F'] %}#ff5252{% else %}#4caf50{% endif %};">F: {{ count.f }} / {{ req['F'] }}</div>
                    <div class="cnt-y" style="color: {% if count.y < req['Y'] %}#ff5252{% else %}#4caf50{% endif %};">Y: {{ count.y }} / {{ req['Y'] }}</div>
                  </td>
                  {% endfor %}
                </tr>
              </tbody>
            </table>
          </div>
          {% endmacro %}

          {% if selected_week_idx == 'all' %}
            <h2>📊 前半 (1日 〜 15日)</h2>{{ render_table(first_half, 'tbl_first') }}
            <h2>📊 後半 (16日 〜 月末)</h2>{{ render_table(second_half, 'tbl_second') }}
          {% else %}
            {{ render_table(weeks[selected_week_idx|int], 'tbl_week') }}
          {% endif %}
        </div>

        <!-- タブ2: 勤怠打刻承認・給料確定 -->
        <div id="tab-actual-work" class="admin-tab-content">
          <div class="card" style="border-left-color: #3498db;">
            <h3>💰 本日（{{ today_date_str }}）のトータル人件費</h3>
            <div class="today-kpi">
              <div class="today-kpi-label">本日のトータル人件費</div>
              <div class="today-kpi-val">￥{{ "{:,}".format(today_labor_summary.total_pay) }}</div>
            </div>
            {% if today_labor_summary.staff_items|length > 0 %}
            <div style="display:flex; flex-wrap:wrap; gap:6px; margin-top:4px;">
              {% for item in today_labor_summary.staff_items %}
              <div style="background:#181818; border:1px solid #333; padding:5px 10px; border-radius:4px; font-size:11px;">
                <strong>{{ item.name }}</strong>：{{ item.hours }}h / <span style="color:#FFA726;">￥{{ "{:,}".format(item.pay) }}</span>
                {% if item.is_confirmed %}<span style="color:#4caf50; font-size:9px;">(確定)</span>{% else %}<span style="color:#e67e22; font-size:9px;">(見込)</span>{% endif %}
              </div>
              {% endfor %}
            </div>
            {% else %}
            <p style="font-size:11px; color:#777; margin:0;">※本日の出退勤完了データは現在0件です。</p>
            {% endif %}
          </div>

          <div class="card" style="border-left-color: #e67e22;">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; border-bottom:1px solid #333; padding-bottom:8px; margin-bottom:8px;">
              <h3 style="border:none; padding:0; margin:0;">⏱️ 店舗打刻ログ（30分単位自動丸め・最終確定）</h3>
              <div style="display:flex; gap:6px; align-items:center; flex-wrap:wrap;">
                <select onchange="window.location.href='/?shop_id={{ current_shop.id }}&year={{ current_year }}&month={{ current_month }}&week_idx={{ selected_week_idx }}&tc_view=' + this.value" style="font-size:11px; padding:4px 8px; border-color:#e67e22;">
                  <option value="today" {% if tc_view == 'today' %}selected{% endif %}>📅 本日分のみ（未確定含む）</option>
                  <option value="month" {% if tc_view == 'month' %}selected{% endif %}>🗓️ {{ month_title }}の全ログを表示</option>
                </select>
                {% if tc_view == 'month' and timeclock_logs|length > 0 %}
                <button type="button" onclick="window.customActions.deleteMonthTimeclock('{{ current_year }}', '{{ current_month }}')" class="btn-danger" style="padding:4px 8px; font-size:11px;">
                  🗑️ {{ month_title }}分をすべて削除
                </button>
                {% endif %}
              </div>
            </div>
            <div class="table-responsive" data-scroll-key="tbl_tc" style="max-height: 320px;">
              <table>
                <thead>
                  <tr>
                    <th>状態</th><th>営業日</th><th>スタッフ名</th><th>生打刻 (出〜退)</th><th>30分丸め確定時間</th><th>時間 / 人件費</th><th>操作</th>
                  </tr>
                </thead>
                <tbody>
                  {% if timeclock_logs|length == 0 %}
                  <tr><td colspan="7" style="color:#777;">打刻データはありません</td></tr>
                  {% else %}
                  {% for log in timeclock_logs|reverse %}
                  <tr>
                    <td>{% if log.approved == '1' %}<span class="badge-approved">確定済</span>{% else %}<span class="badge-pending">未確定</span>{% endif %}</td>
                    <td>{{ log.date }}</td>
                    <td><strong>{{ log.staff_name }}</strong></td>
                    <td style="color:#aaa;">{{ log.clock_in or '-' }} 〜 {{ log.clock_out or '勤務中' }}</td>
                    <td>
                      <input type="text" id="approve_in_{{ log.id }}" value="{{ log.rounded_in or log.clock_in }}" style="width:55px; text-align:center;">
                      〜
                      <input type="text" id="approve_out_{{ log.id }}" value="{{ log.rounded_out or log.clock_out }}" style="width:55px; text-align:center;">
                    </td>
                    <td>
                      {% if log.calc_hours > 0 %}<strong>{{ log.calc_hours }}h</strong> / <span style="color:#FFA726;">￥{{ "{:,}".format(log.calc_pay) }}</span>{% else %}<span style="color:#777;">-</span>{% endif %}
                    </td>
                    <td>
                      <button onclick="window.customActions.approveTimeclock('{{ log.id }}', '{{ log.staff_name }}', '{{ log.date }}')" class="btn-green" style="padding: 4px 8px; font-size: 11px;">{% if log.approved == '1' %}再確定{% else %}✅ 承認して確定{% endif %}</button>
                      <button onclick="window.customActions.deleteTimeclock('{{ log.id }}')" class="btn-danger" style="padding: 4px 6px; font-size: 10px;">削除</button>
                    </td>
                  </tr>
                  {% endfor %}
                  {% endif %}
                </tbody>
              </table>
            </div>
          </div>

          <div class="card" style="border-left-color: #27ae60;">
            <h3>📝 管理者による手動実績入力・修正 ({{ current_shop.short_name }})</h3>
            <form onsubmit="window.customActions.submitActualWork(event)" style="display: flex; flex-wrap: wrap; gap: 8px; align-items: flex-end; flex-direction: row;">
              <div style="flex: 1; min-width: 120px;">
                <label style="font-size: 10px; display: block; margin-bottom: 2px;">営業日:</label>
                <input type="date" id="act_date" required value="{{ today_date_str }}" style="width:100%; box-sizing:border-box;">
              </div>
              <div style="flex: 1; min-width: 120px;">
                <label style="font-size: 10px; display: block; margin-bottom: 2px;">スタッフ名:</label>
                <select id="act_staff" required style="width:100%; box-sizing:border-box;">
                  <option value="">-- スタッフ選択 --</option>
                  {% for staff in staffs.keys() %}<option value="{{ staff }}">{{ staff }}</option>{% endfor %}
                </select>
              </div>
              <div style="flex: 1; min-width: 100px;">
                <label style="font-size: 10px; display: block; margin-bottom: 2px;">出勤ステータス:</label>
                <select id="act_status" required style="width:100%; box-sizing:border-box;">
                  <option value="定時">定時</option><option value="遅刻">遅刻</option><option value="早退">早退</option><option value="残業">残業</option><option value="欠勤">欠勤</option>
                </select>
              </div>
              <div style="flex: 1; min-width: 110px;">
                <label style="font-size: 10px; display: block; margin-bottom: 2px;">開始時間:</label>
                <input type="hidden" id="act_start_time" value="">
                <span id="disp_act_start_time" class="tp-trigger tp-form-btn" style="padding:6px 8px; font-size:12px;"
                      onclick="window.clockPicker.openRange('act_start_time', 'act_end_time', 'start', '🕒 手動実績 時間選択')">
                  <span>開始</span><span>🕒</span>
                </span>
              </div>
              <div style="flex: 1; min-width: 110px;">
                <label style="font-size: 10px; display: block; margin-bottom: 2px;">終了時間 (深夜5時まで):</label>
                <input type="hidden" id="act_end_time" value="">
                <span id="disp_act_end_time" class="tp-trigger tp-form-btn" style="padding:6px 8px; font-size:12px;"
                      onclick="window.clockPicker.openRange('act_start_time', 'act_end_time', 'end', '🕒 手動実績 時間選択')">
                  <span>終了</span><span>🕒</span>
                </span>
              </div>
              <button type="submit" class="btn-green" style="padding: 7px 15px; font-size: 12px; height: 31px;">実績を保存</button>
            </form>
          </div>

          <div class="card">
            <h3>💰 スタッフ別 確定実働・給料一覧 ({{ current_shop.short_name }} / {{ month_title }})</h3>
            <div class="table-responsive" data-scroll-key="tbl_salary">
              <table>
                <thead><tr><th>シフト番号</th><th>スタッフ名</th><th>基本ポジション</th><th>時給</th><th>確定出勤日数</th><th>総労働時間</th><th>概算給料</th></tr></thead>
                <tbody>
                  {% for staff, info in staffs.items() %}
                  {% set summary = admin_staff_summaries.get(staff, {'days': 0, 'hours': 0.0, 'pay': 0}) %}
                  <tr>
                    <td style="color:#64b5f6; font-weight:bold;">{{ info.staff_code }}</td>
                    <td><strong>{{ staff }}</strong>{% if staff == current_shop.get('manager_name', '') %} <span class="mgr-badge">店長</span>{% endif %}</td>
                    <td><strong>{{ info.default_position or '-' }}</strong></td>
                    <td>{{ info.hourly_wage }} 円</td>
                    <td>{{ summary.days }} 日</td>
                    <td>{{ summary.hours }} 時間</td>
                    <td style="color: #FFA726; font-weight: bold;">￥{{ "{:,}".format(summary.pay) }}</td>
                  </tr>
                  {% endfor %}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </main>
    </div>

    <script>
      function captureScrollPositions() {
        const tables = {};
        document.querySelectorAll('.table-responsive[data-scroll-key]').forEach(el => {
          tables[el.getAttribute('data-scroll-key')] = { left: el.scrollLeft, top: el.scrollTop };
        });
        return { winX: window.scrollX, winY: window.scrollY, tables };
      }
      function applyScrollPositions(pos) {
        if (!pos) return;
        if (pos.tables) {
          document.querySelectorAll('.table-responsive[data-scroll-key]').forEach(el => {
            const key = el.getAttribute('data-scroll-key');
            if (pos.tables[key]) { el.scrollLeft = pos.tables[key].left; el.scrollTop = pos.tables[key].top; }
          });
        }
        window.scrollTo(pos.winX || 0, pos.winY || 0);
      }
      function reloadKeepingScroll() {
        sessionStorage.setItem('savedScrollPos', JSON.stringify(captureScrollPositions()));
        location.reload();
      }
      function restoreTabState() {
        const savedTab = sessionStorage.getItem('adminActiveTab');
        if (savedTab && document.getElementById(savedTab)) {
          document.querySelectorAll('.admin-tab-content').forEach(c => c.classList.remove('active'));
          document.querySelectorAll('.admin-tab-btn').forEach(b => b.classList.remove('active'));
          document.getElementById(savedTab).classList.add('active');
          const btn = document.getElementById('btn-' + savedTab);
          if (btn) btn.classList.add('active');
        }
      }
      restoreTabState();
      const pendingScroll = sessionStorage.getItem('savedScrollPos');
      if (pendingScroll) {
        sessionStorage.removeItem('savedScrollPos');
        try { applyScrollPositions(JSON.parse(pendingScroll)); } catch(e) {}
      }
      function seamlessRefreshInPlace() {
        const pos = captureScrollPositions();
        return fetch(location.href).then(r => r.text()).then(html => {
          const doc = new DOMParser().parseFromString(html, 'text/html');
          const newMain = doc.getElementById('mainContent'), curMain = document.getElementById('mainContent');
          if (newMain && curMain) { curMain.innerHTML = newMain.innerHTML; restoreTabState(); applyScrollPositions(pos); }
          const newSave = doc.getElementById('saveStatus'), curSave = document.getElementById('saveStatus');
          if (newSave && curSave) curSave.innerText = newSave.innerText;
        });
      }
      function recalculateCountsForDate(date) {
        let k = 0, f = 0, y = 0;
        document.querySelectorAll(`.shift-status-select[data-date="${date}"]`).forEach(sel => {
          const staff = sel.getAttribute('data-staff');
          const cell = document.getElementById(`cell_${staff}_${date}`);
          const stVal = document.getElementById(`start_${staff}_${date}`).value;
          const enVal = document.getElementById(`end_${staff}_${date}`).value;
          const isOff = (sel.value === '希望休');
          const isWorking = !isOff && (stVal !== '' || enVal !== '');

          if (isOff) {
            sel.style.color = '#ff5252';
            sel.style.fontWeight = 'bold';
            if (cell) { cell.classList.remove('cell-working'); cell.classList.add('cell-off'); }
          } else {
            sel.style.color = '#E0E0E0';
            sel.style.fontWeight = 'normal';
            if (cell) {
              cell.classList.remove('cell-off');
              if (isWorking) cell.classList.add('cell-working');
              else cell.classList.remove('cell-working');
            }
          }

          if (isWorking) {
            const dpos = sel.getAttribute('data-default-pos') || '';
            if (dpos === 'K') k++;
            else if (dpos === 'F') f++;
            else if (dpos === 'Y') y++;
          }
        });
        document.querySelectorAll(`.count-cell[data-date="${date}"]`).forEach(cell => {
          const reqK = parseInt(cell.getAttribute('data-req-k') || '0', 10);
          const reqF = parseInt(cell.getAttribute('data-req-f') || '0', 10);
          const reqY = parseInt(cell.getAttribute('data-req-y') || '0', 10);
          const kDiv = cell.querySelector('.cnt-k'), fDiv = cell.querySelector('.cnt-f'), yDiv = cell.querySelector('.cnt-y');
          if (kDiv) { kDiv.innerText = `K: ${k} / ${reqK}`; kDiv.style.color = (k < reqK) ? '#ff5252' : '#4caf50'; }
          if (fDiv) { fDiv.innerText = `F: ${f} / ${reqF}`; fDiv.style.color = (f < reqF) ? '#ff5252' : '#4caf50'; }
          if (yDiv) { yDiv.innerText = `Y: ${y} / ${reqY}`; yDiv.style.color = (y < reqY) ? '#ff5252' : '#4caf50'; }
        });
      }
      const REFRESH_INTERVAL = 60;
      let secondsLeft = REFRESH_INTERVAL;
      let isAutoRefreshPaused = sessionStorage.getItem('adminAutoRefreshPaused') === 'true';
      function updatePauseUI() {
        const cdEl = document.getElementById('refreshCountdown'), btnEl = document.getElementById('togglePauseBtn');
        if (isAutoRefreshPaused) {
          if (cdEl) { cdEl.innerText = '⏸️ 自動更新停止中'; cdEl.classList.add('paused'); }
          if (btnEl) { btnEl.innerText = '▶️ 再開'; btnEl.classList.add('is-paused'); }
        } else {
          if (cdEl) { cdEl.innerText = `🔄 自動更新まで ${secondsLeft}秒`; cdEl.classList.remove('paused'); }
          if (btnEl) { btnEl.innerText = '⏸️ 一時停止'; btnEl.classList.remove('is-paused'); }
        }
      }
      updatePauseUI();
      setInterval(() => {
        if (isAutoRefreshPaused) return;
        secondsLeft--;
        const cdEl = document.getElementById('refreshCountdown');
        if (cdEl) cdEl.innerText = `🔄 自動更新まで ${secondsLeft}秒`;
        if (secondsLeft <= 0) {
          const passModal = document.getElementById('passModal'), clockModal = document.getElementById('clockPickerModal');
          const modalOpen = (passModal && passModal.style.display === 'flex') || (clockModal && clockModal.style.display === 'flex');
          const activeTag = document.activeElement ? document.activeElement.tagName : '';
          if (!modalOpen && activeTag !== 'INPUT' && activeTag !== 'SELECT') {
            if (cdEl) cdEl.innerText = '🔄 同期中...';
            fetch('/api/sync_from_sheets', { method: 'POST' })
              .then(() => seamlessRefreshInPlace())
              .finally(() => { secondsLeft = REFRESH_INTERVAL; updatePauseUI(); });
          } else { secondsLeft = 15; }
        }
      }, 1000);

      window.customActions = {
        currentShopId: '{{ current_shop.id }}', targetStaffForPass: '', currentYear: {{ current_year }}, currentMonth: {{ current_month }}, selectedWeekIdx: '{{ selected_week_idx }}',
        toggleAutoRefreshPause: function() {
          isAutoRefreshPaused = !isAutoRefreshPaused;
          sessionStorage.setItem('adminAutoRefreshPaused', isAutoRefreshPaused ? 'true' : 'false');
          if (!isAutoRefreshPaused) secondsLeft = REFRESH_INTERVAL;
          updatePauseUI();
        },
        syncFromSheets: function() {
          const cdEl = document.getElementById('refreshCountdown');
          if (cdEl) cdEl.innerText = '🔄 同期中...';
          fetch('/api/sync_from_sheets', { method: 'POST' }).then(res => res.json()).then(data => {
            if (data.success) seamlessRefreshInPlace().then(() => { secondsLeft = REFRESH_INTERVAL; updatePauseUI(); });
            else alert(data.message);
          }).catch(() => alert("通信エラー"));
        },
        switchAdminTab: function(tabId, btnElement) {
          sessionStorage.setItem('adminActiveTab', tabId);
          document.querySelectorAll('.admin-tab-content').forEach(c => c.classList.remove('active'));
          document.querySelectorAll('.admin-tab-btn').forEach(b => b.classList.remove('active'));
          document.getElementById(tabId).classList.add('active');
          btnElement.classList.add('active');
        },
        openPassModal: function(name, currentWage, defaultPos, staffCode) {
          this.targetStaffForPass = name;
          document.getElementById('modalStaffLabel').innerText = `「${name}」さんの情報変更`;
          document.getElementById('modalNewCode').value = staffCode || '';
          document.getElementById('modalNewPass').value = '';
          document.getElementById('modalNewWage').value = currentWage;
          document.getElementById('modalNewPos').value = defaultPos || '';
          document.getElementById('passModal').style.display = 'flex';
        },
        closePassModal: function() { document.getElementById('passModal').style.display = 'none'; },
        submitPassModal: function() {
          fetch('/api/update_staff_info', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              staff_name: this.targetStaffForPass,
              staff_code: document.getElementById('modalNewCode').value.trim(),
              new_password: document.getElementById('modalNewPass').value,
              new_wage: document.getElementById('modalNewWage').value,
              default_position: document.getElementById('modalNewPos').value
            })
          }).then(res => res.json()).then(data => { alert(data.message); this.closePassModal(); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
        },
        generateAutoShift: function() {
          if(confirm('自動シフト作成を開始しますか？')) {
            fetch('/api/generate_auto_shift', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ shop_id: this.currentShopId, year: this.currentYear, month: this.currentMonth, unit: this.selectedWeekIdx }) })
            .then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
          }
        },
        publishShifts: function() {
          if(confirm('シフト内容を確定し公開しますか？')) {
            fetch('/api/publish_shifts', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ shop_id: this.currentShopId }) })
            .then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
          }
        },
        submitDeadline: function(e) {
          e.preventDefault();
          fetch('/api/update_deadline', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ deadline_first: document.getElementById('deadline_first').value, deadline_second: document.getElementById('deadline_second').value }) })
          .then(res => res.json()).then(data => alert(data.message)).catch(() => alert("通信エラー"));
        },
        submitAddStaff: function(e) {
          e.preventDefault();
          fetch('/api/add_staff', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ shop_id: this.currentShopId, staff_code: document.getElementById('new_staff_code').value.trim(), name: document.getElementById('new_staff_name').value, wage: document.getElementById('new_staff_wage').value, default_position: document.getElementById('new_staff_pos').value })
          }).then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
        },
        deleteStaff: function(name) {
          if(confirm(`「${name}」さんを削除しますか？`)) {
            fetch('/api/delete_staff', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ name }) })
            .then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
          }
        },
        submitReq: function(e) {
          e.preventDefault();
          fetch('/api/update_requirement', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ day: document.getElementById('req_day').value, req_k: document.getElementById('req_k').value, req_f: document.getElementById('req_f').value, req_y: document.getElementById('req_y').value }) })
          .then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
        },
        onTimeChange: function(staff_name, date) {
          const stVal = document.getElementById(`start_${staff_name}_${date}`).value;
          const enVal = document.getElementById(`end_${staff_name}_${date}`).value;
          const sel = document.getElementById(`shift_${staff_name}_${date}`);
          if ((stVal || enVal) && sel && sel.value === '希望休') {
            sel.value = '-';
          }
          this.triggerUpdate(staff_name, date);
        },
        onStatusChange: function(staff_name, date) {
          const sel = document.getElementById(`shift_${staff_name}_${date}`);
          if (sel && sel.value === '希望休') {
            const stInp = document.getElementById(`start_${staff_name}_${date}`);
            const enInp = document.getElementById(`end_${staff_name}_${date}`);
            const stBtn = document.getElementById(`disp_start_${staff_name}_${date}`);
            const enBtn = document.getElementById(`disp_end_${staff_name}_${date}`);
            if (stInp) stInp.value = '';
            if (enInp) enInp.value = '';
            if (stBtn) { stBtn.innerText = '入り'; stBtn.classList.remove('has-val'); }
            if (enBtn) { enBtn.innerText = '上がり'; enBtn.classList.remove('has-val'); }
          }
          this.triggerUpdate(staff_name, date);
        },
        triggerUpdate: function(staff_name, date) {
          recalculateCountsForDate(date);
          secondsLeft = REFRESH_INTERVAL;
          const statusEl = document.getElementById('saveStatus');
          if (statusEl) { statusEl.innerText = '⚡ 送信中...'; statusEl.style.color = '#FFA726'; }
          const selVal = document.getElementById(`shift_${staff_name}_${date}`).value;
          const start = document.getElementById(`start_${staff_name}_${date}`).value;
          const end = document.getElementById(`end_${staff_name}_${date}`).value;
          let effectiveShift = '-';
          if (selVal === '希望休') {
            effectiveShift = '希望休';
          } else if (start || end) {
            effectiveShift = '出勤';
          }
          fetch('/api/update_shift', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
              shop_id: this.currentShopId,
              staff_name,
              date,
              shift: effectiveShift,
              time: (selVal !== '希望休' && (start || end)) ? `${start}-${end}` : ''
            })
          }).then(r => r.json()).then(d => { if (statusEl && d.saved_at) { statusEl.innerText = `☁️ 保存済 (${d.saved_at})`; statusEl.style.color = '#4caf50'; } });
        },
        applyOneWish: function(staff_name, date, shift, time) {
          if(confirm('希望を反映しますか？')) {
            fetch('/api/apply_one_wish', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ shop_id: this.currentShopId, staff_name, date, shift, time }) })
            .then(res => res.json()).then(data => { alert(data.message); reloadKeepingScroll(); });
          }
        },
        applyAllWishes: function() {
          if(confirm('すべての希望シフトを反映しますか？')) {
            fetch('/api/apply_all_wishes', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ shop_id: this.currentShopId }) })
            .then(res => res.json()).then(data => { alert(data.message); reloadKeepingScroll(); });
          }
        },
        submitActualWork: function(e) {
          e.preventDefault();
          const staff = document.getElementById('act_staff').value;
          if (!staff) { alert("スタッフ名を選択してください"); return; }
          const start = document.getElementById('act_start_time').value, end = document.getElementById('act_end_time').value;
          fetch('/api/update_actual_shift', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ shop_id: this.currentShopId, staff_name: staff, date: document.getElementById('act_date').value, status: document.getElementById('act_status').value, time: (start || end) ? `${start}-${end}` : '' }) })
          .then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
        },
        approveTimeclock: function(logId, staffName, date) {
          const clockIn = document.getElementById(`approve_in_${logId}`).value.trim();
          const clockOut = document.getElementById(`approve_out_${logId}`).value.trim();
          if (!clockIn || !clockOut) { alert("出勤時間と退勤時間の両方が入力されている必要があります。"); return; }
          fetch('/api/approve_timeclock', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ id: logId, shop_id: this.currentShopId, staff_name: staffName, date: date, clock_in: clockIn, clock_out: clockOut })
          }).then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
        },
        deleteTimeclock: function(logId) {
          if(confirm('この打刻ログを削除しますか？')) {
            fetch('/api/delete_timeclock', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ id: logId }) })
            .then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
          }
        },
        deleteMonthTimeclock: function(year, month) {
          if(confirm(`【警告】${year}年${month}月の打刻ログをすべて削除しますか？\n（※確定済みの給料データは残ります）`)) {
            fetch('/api/delete_month_timeclock', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ shop_id: this.currentShopId, year: year, month: month }) })
            .then(res => res.json()).then(data => { alert(data.message); if(data.success) reloadKeepingScroll(); }).catch(() => alert("通信エラー"));
          }
        }
      };
    </script>
  {% endif %}
</body>
</html>
"""

# ==========================================
# HTML - 設定画面
# ==========================================
SETTINGS_TEMPLATE = """
<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>⚙️ 店舗・管理者設定</title>
  <style>
    body { font-family: 'Noto Sans JP', sans-serif; margin: 0; background: #121212; color: #E0E0E0; display: flex; min-height: 100vh; }
    header { background: #1E1E1E; padding: 10px 20px; display: flex; justify-content: space-between; align-items: center; border-bottom: 2px solid #D4AF37; width: 100%; box-sizing: border-box;}
    .container { display: flex; padding: 20px; gap: 15px; width: 100%; flex-wrap: wrap; }
    aside { width: 180px; background: #1E1E1E; padding: 15px; border-radius: 8px; }
    aside h2 { color: #D4AF37; font-size: 15px; border-bottom: 1px solid #D4AF37; padding-bottom: 6px; margin-top: 0; }
    aside a { color: #E0E0E0; text-decoration: none; display: block; padding: 6px; margin-top: 5px; border-radius: 4px; font-size: 13px; }
    .card { background: #1E1E1E; padding: 20px; border-radius: 8px; width: 400px; max-width: 100%; border-left: 5px solid #D4AF37; margin-bottom: 15px; box-sizing: border-box; }
    input, select, button { padding: 8px; margin-top: 6px; width: 100%; box-sizing: border-box; background: #262626; color: white; border: 1px solid #333; border-radius: 4px; font-size: 13px; }
    button { background: #D4AF37; color: #121212; border: none; font-weight: bold; cursor: pointer; margin-top: 10px; }
    .shop-edit-box { background: #262626; border: 1px solid #3a3a3a; padding: 12px; border-radius: 6px; margin-bottom: 12px; }
    .shop-edit-label { font-size: 11px; color: #aaa; display: block; margin-top: 6px; }
  </style>
</head>
<body>
  <div style="display:flex; flex-direction:column; width:100%;">
    <header><h1 style="margin:0; font-size:17px; color:#D4AF37;">⚙️ 店舗・管理者設定</h1><a href="/"><button style="width:auto; padding:6px 12px; margin:0;">戻る</button></a></header>
    <div class="container">
      <aside><h2>メニュー</h2><a href="/">📊 シフト・勤怠管理</a><a href="/admin/settings" style="background:#D4AF37; color:#121212; font-weight:bold;">⚙️ 店舗・パス設定</a></aside>
      <div style="display:flex; flex-direction:column; gap:15px;">
        <div class="card">
          <h3 style="color:#D4AF37; margin-top:0;">🏪 既存店舗・店長の設定</h3>
          {% for s in shops %}
          <div class="shop-edit-box">
            <div style="font-size:11px; color:#64b5f6; font-weight:bold;">店舗ID: {{ s.id }}</div>
            <label class="shop-edit-label">店舗名:</label>
            <input type="text" id="edit_sn_{{ s.id }}" value="{{ s.name }}" style="margin-top:2px; background:#181818;">
            <label class="shop-edit-label">店舗略称（見出し・ボタン用）:</label>
            <input type="text" id="edit_short_n_{{ s.id }}" value="{{ s.short_name }}" style="margin-top:2px; background:#181818;">
            <label class="shop-edit-label" style="color:#D4AF37; font-weight:bold;">👑 店長指定（シフト表・出勤一覧の最上段に表示）:</label>
            <select id="edit_mgr_{{ s.id }}" style="margin-top:2px; background:#181818; border-color:#D4AF37;">
              <option value="">-- 店長未指定 --</option>
              {% for st_name, st_info in staffs_db.items() %}
                {% if st_info.get('shop_id', 'shop1') == s.id %}
                <option value="{{ st_name }}" {% if s.get('manager_name', '') == st_name %}selected{% endif %}>
                  No.{{ st_info.staff_code }} {{ st_name }} [{{ st_info.default_position or '-' }}]
                </option>
                {% endif %}
              {% endfor %}
            </select>
            <button type="button" onclick="updateShopInfo('{{ s.id }}')" style="margin-top:10px; padding:7px; font-size:12px;">💾 この店舗の設定を保存</button>
          </div>
          {% endfor %}

          <h3 style="color:#D4AF37; margin-top:18px; border-top:1px solid #333; padding-top:14px;">➕ 新しい店舗の追加</h3>
          <form onsubmit="addNewShop(event)">
            <input type="text" id="new_sn" placeholder="新しい店舗名 (例: くるめ焼鳥つかさ 津福店)" required>
            <input type="text" id="new_short_n" placeholder="店舗略称 (例: つかさ 津福店)" required>
            <button type="submit" style="background:#27ae60; color:white;">新しい店舗を追加</button>
          </form>
        </div>

        <div class="card">
          <h3 style="color:#D4AF37; margin-top:0;">🔒 パスワード設定</h3>
          <form onsubmit="updateAdminPasswords(event)">
            <label style="font-size:11px;">管理者パスワード (変更時のみ入力):</label>
            <input type="password" id="np" placeholder="新しい管理者パスワード">
            <label style="font-size:11px; margin-top:8px; display:block;">店舗タイムカード解除PIN (現在: {{ clock_pin }}):</label>
            <input type="text" id="ncp" value="{{ clock_pin }}">
            <button type="submit">パスワード設定を保存</button>
          </form>
        </div>
      </div>
    </div>
  </div>
  <script>
    function updateShopInfo(shopId) {
      const name = document.getElementById('edit_sn_' + shopId).value.trim();
      const shortName = document.getElementById('edit_short_n_' + shopId).value.trim();
      const managerName = document.getElementById('edit_mgr_' + shopId).value.trim();
      if (!name || !shortName) { alert('店舗名と店舗略称の両方を入力してください'); return; }
      fetch('/api/update_shop', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ shop_id: shopId, shop_name: name, short_name: shortName, manager_name: managerName })
      }).then(r => r.json()).then(d => { alert(d.message); if (d.success) location.reload(); }).catch(() => alert('通信エラー'));
    }
    function addNewShop(e) {
      e.preventDefault();
      fetch('/api/add_shop', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ shop_name: document.getElementById('new_sn').value.trim(), short_name: document.getElementById('new_short_n').value.trim() })
      }).then(r => r.json()).then(d => { alert(d.message); if (d.success) location.reload(); }).catch(() => alert('通信エラー'));
    }
    function updateAdminPasswords(e) {
      e.preventDefault();
      fetch('/api/update_password', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ new_password: document.getElementById('np').value, new_clock_pin: document.getElementById('ncp').value })
      }).then(r => r.json()).then(d => { alert(d.message); if (d.success) location.reload(); }).catch(() => alert('通信エラー'));
    }
  </script>
</body>
</html>
"""

# ==========================================
# HTML - 店舗タイムカード打刻画面 (/clock)
# ==========================================
CLOCK_TEMPLATE = """
<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>⏱️ タイムカード打刻 - {{ current_shop.short_name }}</title>
  <style>
    body { font-family: 'Noto Sans JP', sans-serif; margin: 0; background: #0f0f0f; color: #E0E0E0; display: flex; flex-direction: column; align-items: center; min-height: 100vh; }
    header { background: #1E1E1E; padding: 12px 20px; border-bottom: 2px solid #D4AF37; width: 100%; box-sizing: border-box; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; }
    .clock-box { text-align: center; margin: 20px 0 10px 0; }
    .date-disp { font-size: 16px; color: #aaa; }
    .time-disp { font-size: 48px; font-weight: bold; color: #D4AF37; letter-spacing: 2px; font-variant-numeric: tabular-nums; }
    .card { background: #1E1E1E; padding: 20px; border-radius: 10px; width: 90%; max-width: 460px; border: 1px solid #333; box-shadow: 0 6px 15px rgba(0,0,0,0.6); }
    select, input, button { padding: 12px; width: 100%; box-sizing: border-box; margin-bottom: 12px; background: #262626; color: white; border: 1px solid #444; border-radius: 6px; font-size: 16px; }
    button { font-weight: bold; cursor: pointer; border: none; }
    .btn-in { background: #27ae60; color: white; font-size: 20px; padding: 16px; }
    .btn-out { background: #c0392b; color: white; font-size: 20px; padding: 16px; }
    .status-list { margin-top: 20px; width: 90%; max-width: 460px; }
    .status-item { background: #1a1a1a; padding: 10px 14px; border-radius: 6px; margin-bottom: 6px; display: flex; justify-content: space-between; align-items: center; border-left: 4px solid #27ae60; font-size: 14px; }
    .status-item.done { border-left-color: #777; color: #888; }
    .modal-overlay { display: none; position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.85); z-index: 9999; justify-content: center; align-items: center; }
    .modal-box { background: #1E1E1E; padding: 22px; border-radius: 10px; width: 88%; max-width: 340px; border-left: 5px solid #D4AF37; }
    .staff-preview { text-align: center; font-size: 15px; font-weight: bold; padding: 8px; border-radius: 6px; background: #161616; margin-bottom: 12px; border: 1px solid #333; min-height: 22px; }
  </style>
</head>
<body>
  <header>
    <div style="font-weight:bold; color:#D4AF37;">⏱️ {{ current_shop.name }} タイムカード</div>
    <button type="button" onclick="openAdminAuthModal()" style="width:auto; margin:0; background:#262626; color:#aaa; padding:6px 10px; border-radius:4px; font-size:11px; border:1px solid #444;">🔒 管理者メニュー</button>
  </header>

  <div id="adminAuthModal" class="modal-overlay">
    <div class="modal-box">
      <h3 style="margin-top:0; color:#D4AF37; font-size:16px;">🔒 管理者認証</h3>
      <input type="password" id="modalAdminPass" placeholder="管理者パスワードを入力" style="font-size:14px; padding:10px; margin-bottom:10px;">
      <div style="display:flex; gap:8px; margin-bottom:12px;">
        <button type="button" onclick="closeAdminAuthModal()" style="background:#555; color:white; padding:10px; font-size:13px; margin:0;">キャンセル</button>
        <button type="button" onclick="submitAdminReturn()" style="background:#D4AF37; color:#121212; padding:10px; font-size:13px; margin:0;">管理画面へ移動</button>
      </div>
      <div style="border-top:1px solid #333; padding-top:10px;">
        <select id="modalShopSelect" onchange="switchClockShop()" style="font-size:13px; padding:8px; margin:0;">
          {% for s in shops %}<option value="{{ s.id }}" {% if s.id == current_shop.id %}selected{% endif %}>{{ s.name }}</option>{% endfor %}
        </select>
      </div>
    </div>
  </div>

  {% if not clock_unlocked %}
  <div class="card" style="margin-top: 60px;">
    <h3 style="margin-top:0; color:#D4AF37; text-align:center;">🔒 店舗タイムカード認証</h3>
    <form method="POST" action="/clock_unlock">
      <input type="hidden" name="shop_id" value="{{ current_shop.id }}">
      <input type="password" name="clock_pin" placeholder="店舗PINコード (初期: 0000)" required style="text-align:center; letter-spacing:4px;">
      <button type="submit" style="background:#D4AF37; color:#121212;">打刻画面を開く</button>
    </form>
    {% if pin_error %}<p style="color:#ff5252; font-size:12px; text-align:center;">PINコードが違います</p>{% endif %}
  </div>
  {% else %}
  <div class="clock-box">
    <div class="date-disp" id="liveDate">----/--/-- (--)</div>
    <div class="time-disp" id="liveTime">--:--:--</div>
  </div>

  <div class="card">
    <input type="text" id="clock_staff_code" inputmode="numeric" pattern="[0-9]*" placeholder="🔢 シフト番号を入力 (例: 101)" oninput="lookupStaffByCode()" style="text-align:center; font-size:20px; font-weight:bold; letter-spacing:2px; margin-bottom:8px;">
    <div id="staffNamePreview" class="staff-preview" style="color:#777;">番号を入力すると名前が表示されます</div>
    <input type="password" id="clock_staff_pass" inputmode="numeric" placeholder="🔑 個人パスワード (初期: 0000)" style="text-align:center; font-size:18px; letter-spacing:3px;">
    <div style="display:flex; gap:10px; margin-top:5px;">
      <button type="button" class="btn-in" onclick="submitClock('in')">☀️ 出勤</button>
      <button type="button" class="btn-out" onclick="submitClock('out')">🌙 退勤</button>
    </div>
    <p id="clockRefreshInfo" style="font-size:11px; color:#64b5f6; margin:5px 0 0 0; text-align:center;">🔄 自動更新まで 60秒</p>
  </div>

  <div class="status-list" id="clockStatusList">
    <h4 style="margin:0 0 8px 0; color:#D4AF37; font-size:13px;">📋 本日の営業日打刻状況 ({{ today_str }})</h4>
    {% if today_logs|length == 0 %}
      <div style="font-size:12px; color:#666; text-align:center; padding:10px;">本日の打刻はまだありません</div>
    {% else %}
      {% for log in today_logs %}
      <div class="status-item {% if log.clock_out %}done{% endif %}">
        <span><strong>{{ log.staff_name }}</strong></span>
        <span>
          出勤: <strong style="color:#4caf50;">{{ log.clock_in }}</strong>
          {% if log.clock_out %} / 退勤: <strong style="color:#ff5252;">{{ log.clock_out }}</strong>{% else %} <span style="color:#FFA726;">(勤務中)</span>{% endif %}
        </span>
      </div>
      {% endfor %}
    {% endif %}
  </div>

  <script>
    const shopStaffCodeMap = {{ staff_code_map_json|safe }};
    function lookupStaffByCode() {
      const code = document.getElementById('clock_staff_code').value.trim();
      const previewEl = document.getElementById('staffNamePreview');
      if (!code) { previewEl.innerText = '番号を入力すると名前が表示されます'; previewEl.style.color = '#777'; return; }
      if (shopStaffCodeMap[code]) { previewEl.innerText = `👤 ${shopStaffCodeMap[code]} さん`; previewEl.style.color = '#4caf50'; }
      else { previewEl.innerText = '⚠️ 該当する番号が見つかりません'; previewEl.style.color = '#ff5252'; }
    }
    function openAdminAuthModal() { document.getElementById('modalAdminPass').value = ''; document.getElementById('adminAuthModal').style.display = 'flex'; }
    function closeAdminAuthModal() { document.getElementById('adminAuthModal').style.display = 'none'; }
    function submitAdminReturn() {
      const pw = document.getElementById('modalAdminPass').value;
      if (!pw) { alert('管理者パスワードを入力してください'); return; }
      fetch('/api/verify_admin_return', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ password: pw }) })
      .then(r => r.json()).then(d => { if (d.success) window.location.href = '/?shop_id={{ current_shop.id }}'; else alert('⚠️ パスワードが違います'); });
    }
    function switchClockShop() {
      const pw = document.getElementById('modalAdminPass').value;
      const targetShop = document.getElementById('modalShopSelect').value;
      if (!pw) { alert('先に管理者パスワードを入力してください'); document.getElementById('modalShopSelect').value = '{{ current_shop.id }}'; return; }
      fetch('/api/verify_admin_return', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ password: pw, keep_clock_mode: true }) })
      .then(r => r.json()).then(d => { if (d.success) window.location.href = '/clock?shop_id=' + targetShop; else alert('⚠️ パスワードが違います'); });
    }
    function updateClock() {
      const now = new Date();
      const days = ['日', '月', '火', '水', '木', '金', '土'];
      document.getElementById('liveDate').innerText = `${now.getFullYear()}年${String(now.getMonth()+1).padStart(2,'0')}月${String(now.getDate()).padStart(2,'0')}日 (${days[now.getDay()]})`;
      document.getElementById('liveTime').innerText = `${String(now.getHours()).padStart(2,'0')}:${String(now.getMinutes()).padStart(2,'0')}:${String(now.getSeconds()).padStart(2,'0')}`;
    }
    setInterval(updateClock, 1000); updateClock();
    let clockSec = 60;
    setInterval(() => {
      clockSec--;
      const infoEl = document.getElementById('clockRefreshInfo');
      if (infoEl) infoEl.innerText = `🔄 自動更新まで ${clockSec}秒`;
      if (clockSec <= 0) {
        fetch(location.href).then(r => r.text()).then(html => {
          const doc = new DOMParser().parseFromString(html, 'text/html');
          const nl = doc.getElementById('clockStatusList'), cl = document.getElementById('clockStatusList');
          if (nl && cl) cl.innerHTML = nl.innerHTML;
        }).finally(() => { clockSec = 60; });
      }
    }, 1000);
    function submitClock(actionType) {
      const staffCode = document.getElementById('clock_staff_code').value.trim();
      const pass = document.getElementById('clock_staff_pass').value;
      if (!staffCode || !pass) { alert('シフト番号とパスワードを入力してください'); return; }
      fetch('/api/timeclock', {
        method: 'POST', headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ shop_id: '{{ current_shop.id }}', staff_code: staffCode, password: pass, action: actionType })
      }).then(r => r.json()).then(data => { alert(data.message); if (data.success) location.reload(); });
    }
  </script>
  {% endif %}
</body>
</html>
"""

# ==========================================
# HTML - スタッフ個人画面 (/staff)
# ==========================================
STAFF_TEMPLATE = """
<!DOCTYPE html>
<html lang="ja">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>スタッフポータル</title>
  <style>
    body { font-family: 'Noto Sans JP', sans-serif; margin: 0; background: #121212; color: #E0E0E0; }
    header { background: #1E1E1E; padding: 15px; border-bottom: 2px solid #D4AF37; display: flex; justify-content: space-between; align-items: center; }
    .card { background: #1E1E1E; padding: 20px; border-radius: 8px; max-width: 500px; margin: 20px auto; width: 90%; border-left: 5px solid #D4AF37; box-sizing: border-box; }
    select, input, button { padding: 10px; width: 100%; box-sizing: border-box; margin-bottom: 10px; background: #262626; color: white; border: 1px solid #333; border-radius: 4px; font-size: 14px; }
    button { background: #D4AF37; color: #121212; font-weight: bold; cursor: pointer; border: none; }
    .tab-menu { display: flex; gap: 4px; margin-bottom: 15px; }
    .tab-btn { flex: 1; padding: 9px 4px; background: #262626; color: #E0E0E0; border: 1px solid #444; font-size: 12px; }
    .tab-btn.active { background: #D4AF37; color: #121212; }
    .tab-pane { display: none; }
    .tab-pane.active { display: block; }
    .row-item { background: #262626; padding: 10px 12px; border-radius: 6px; margin-bottom: 6px; display: flex; justify-content: space-between; align-items: center; font-size: 13px; border: 1px solid #333; }
    .row-clickable { cursor: pointer; transition: border-color 0.15s, background 0.15s; }
    .row-clickable:hover { border-color: #D4AF37; background: #2e2e2e; }
    .date-link { text-decoration: underline; text-decoration-color: #D4AF37; text-underline-offset: 3px; cursor: pointer; }
    .member-chip { font-size: 11px; color: #64b5f6; background: rgba(100, 181, 246, 0.14); border: 1px solid #1976d2; padding: 2px 7px; border-radius: 10px; margin-left: 6px; white-space: nowrap; }
    .wish-date-status { display: none; background: #18222e; border: 1px solid #1976d2; border-radius: 6px; padding: 9px 11px; margin: -2px 0 10px 0; }
    .today-btn { background: linear-gradient(135deg, #2a3b4c, #1c2836); color: #90caf9; border: 1px solid #1976d2; padding: 11px 12px; border-radius: 6px; font-size: 13px; display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }
    .today-btn:hover { border-color: #D4AF37; color: #fff; }
    .date-check-bar { display: flex; gap: 6px; align-items: center; background: #181818; border: 1px solid #333; border-radius: 6px; padding: 6px 10px; margin-bottom: 12px; }
    .date-check-bar label { font-size: 11px; color: #aaa; white-space: nowrap; }
    .date-check-bar input[type="date"] { margin: 0; padding: 5px 8px; font-size: 12px; flex: 1; }
    .summary-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 8px; margin-bottom: 14px; }
    .summary-box { background: #181818; border: 1px solid #333; border-radius: 6px; padding: 10px 6px; text-align: center; }
    .summary-label { font-size: 11px; color: #aaa; margin-bottom: 4px; }
    .summary-val { font-size: 18px; font-weight: bold; color: #FFA726; font-variant-numeric: tabular-nums; }
    .hours-badge { background: rgba(76, 175, 80, 0.18); color: #81c784; border: 1px solid #2e7d32; padding: 3px 8px; border-radius: 12px; font-size: 12px; font-weight: bold; }
    .pending-badge { background: rgba(230, 126, 34, 0.2); color: #ffb74d; border: 1px solid #e67e22; padding: 2px 6px; border-radius: 4px; font-size: 10px; }
    .dm-overlay { display: none; position: fixed; inset: 0; background: rgba(0,0,0,0.82); z-index: 9999; justify-content: center; align-items: center; padding: 16px; }
    .dm-modal { background: #1E1E1E; border: 1px solid #D4AF37; border-radius: 12px; padding: 18px; width: 100%; max-width: 380px; max-height: 82vh; display: flex; flex-direction: column; box-shadow: 0 12px 30px rgba(0,0,0,0.9); }
    .dm-header { display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid #333; padding-bottom: 10px; margin-bottom: 10px; }
    .dm-nav { display: flex; gap: 6px; margin-bottom: 10px; }
    .dm-nav button { margin: 0; padding: 6px; font-size: 11px; background: #262626; color: #E0E0E0; border: 1px solid #444; }
    .dm-nav button:hover { border-color: #D4AF37; color: #D4AF37; }
    .dm-list { overflow-y: auto; flex: 1; display: flex; flex-direction: column; gap: 6px; }
    .dm-member { background: #262626; border: 1px solid #333; border-radius: 6px; padding: 9px 11px; display: flex; justify-content: space-between; align-items: center; font-size: 13px; }
    .dm-member.is-me { border-color: #D4AF37; background: rgba(212, 175, 55, 0.12); }
    .dm-member.is-mgr { border-left: 3px solid #D4AF37; }
    .pos-tag { font-size: 10px; font-weight: bold; padding: 2px 6px; border-radius: 4px; margin-left: 6px; }
    .pos-K { background: rgba(244, 67, 54, 0.22); color: #ff8a80; border: 1px solid #c62828; }
    .pos-F { background: rgba(33, 150, 243, 0.22); color: #82b1ff; border: 1px solid #1565c0; }
    .pos-Y { background: rgba(76, 175, 80, 0.22); color: #a5d6a7; border: 1px solid #2e7d32; }
    .pos-other { background: #333; color: #ccc; }
  </style>
</head>
<body>
  <header>
    <strong style="color:#D4AF37;">👤 スタッフ専用ページ</strong>
    {% if staff_name %}<a href="/staff_logout" style="color:#ff5252; font-size:12px; text-decoration:none;">ログアウト</a>{% endif %}
  </header>
  {% if not staff_name %}
  <div class="card">
    <h3 style="margin-top:0; color:#D4AF37;">🔑 スタッフログイン</h3>
    <form method="POST" action="/staff_login">
      <input type="text" name="staff_code" inputmode="numeric" placeholder="シフト番号 (例: 101)" required>
      <input type="password" name="password" placeholder="パスワード" required>
      <button type="submit">ログイン</button>
    </form>
    {% if login_error %}<p style="color:#ff5252; font-size:12px;">シフト番号またはパスワードが違います</p>{% endif %}
  </div>
  {% else %}
  {{ clock_picker_partial|safe }}
  <div class="card">
    <div style="margin-bottom:12px; font-size:14px;">こんにちは、<strong>{{ staff_name }}</strong> さん（{{ shop_name }}）</div>
    <div class="tab-menu">
      <button type="button" id="btn-pane-wish" class="tab-btn {% if active_tab == 'pane-wish' %}active{% endif %}" onclick="showTab('pane-wish', this)">📝 希望提出</button>
      <button type="button" id="btn-pane-pub" class="tab-btn {% if active_tab == 'pane-pub' %}active{% endif %}" onclick="showTab('pane-pub', this)">📅 確定シフト</button>
      <button type="button" id="btn-pane-actual" class="tab-btn {% if active_tab == 'pane-actual' %}active{% endif %}" onclick="showTab('pane-actual', this)">⏱️ 勤務実績</button>
    </div>

    <!-- タブ1: 希望提出 -->
    <div id="pane-wish" class="tab-pane {% if active_tab == 'pane-wish' %}active{% endif %}">
      <p style="font-size:11px; color:#aaa;">提出期限：前半 {{ deadlines.deadline_first }} / 後半 {{ deadlines.deadline_second }}</p>
      <form onsubmit="submitWish(event)">
        <input type="date" id="w_date" required onchange="onWishDateChange()" oninput="onWishDateChange()">
        <div id="w_date_status_box" class="wish-date-status"></div>
        <select id="w_type" onchange="document.getElementById('w_time_box').style.display = (this.value === '希望休') ? 'none' : 'flex';">
          <option value="出勤希望">出勤希望</option>
          <option value="希望休">希望休</option>
        </select>
        <div id="w_time_box" style="display:flex; gap:8px; margin-bottom:10px;">
          <input type="hidden" id="w_start" value="">
          <input type="hidden" id="w_end" value="">
          <span id="disp_w_start" class="tp-trigger tp-form-btn" onclick="window.clockPicker.openRange('w_start', 'w_end', 'start', '🕒 希望時間を選択')">
            <span>入り時間</span><span>🕒</span>
          </span>
          <span id="disp_w_end" class="tp-trigger tp-form-btn" onclick="window.clockPicker.openRange('w_start', 'w_end', 'end', '🕒 希望時間を選択')">
            <span>上がり時間</span><span>🕒</span>
          </span>
        </div>
        <button type="submit">希望を提出する</button>
      </form>
      <h4 style="color:#D4AF37; font-size:13px; margin-top:15px;">提出済みの希望一覧</h4>
      {% if my_wishes|length == 0 %}<p style="font-size:12px; color:#777;">提出済みの希望はありません</p>{% endif %}
      {% for w in my_wishes %}
      <div class="row-item row-clickable" onclick="openDayMembers('{{ w.date }}')">
        <span>
          <span class="date-link">{{ w.date_label }}</span> : <strong>{{ w.shift }}</strong> {% if w.time and w.time != '-' %}({{ w.time }}){% endif %}
          <span class="member-chip">確定 {{ w.member_count }}名</span>
        </span>
        <button type="button" onclick="event.stopPropagation(); deleteWish('{{ w.date }}')" style="width:auto; padding:4px 8px; background:#D32F2F; color:white; font-size:11px; margin:0;">取消</button>
      </div>
      {% endfor %}
    </div>

    <!-- タブ2: 確定シフト -->
    <div id="pane-pub" class="tab-pane {% if active_tab == 'pane-pub' %}active{% endif %}">
      <button type="button" class="today-btn" onclick="openDayMembers('{{ biz_today }}')">
        <span>👀 今日（{{ today_label }}）の出勤メンバーを見る</span>
        <span style="font-weight:bold; color:#D4AF37;">{{ today_member_count }}名 ›</span>
      </button>

      <div class="date-check-bar">
        <label for="check_member_date">📅 他の日の出勤を見る:</label>
        <input type="date" id="check_member_date" value="{{ biz_today }}" onchange="if(this.value) openDayMembers(this.value)">
      </div>

      <p style="font-size:11px; color:#aaa; margin:0 0 8px 0;">💡 日付をタップすると、その日の出勤メンバーを確認できます</p>

      {% if my_published|length == 0 %}<p style="font-size:12px; color:#777;">あなたの公開済みシフトはまだありません</p>{% endif %}
      {% for p in my_published %}
      <div class="row-item row-clickable" onclick="openDayMembers('{{ p.date }}')">
        <span>
          <strong class="date-link">{{ p.date_label }}</strong> : <strong>{{ p.display_shift }}</strong>
          <span class="member-chip">👥 {{ p.member_count }}名</span>
        </span>
        <span style="color:#FFA726; font-weight:bold;">{{ p.time or '時間指定なし' }} ›</span>
      </div>
      {% endfor %}
    </div>

    <!-- タブ3: 勤務実績 -->
    <div id="pane-actual" class="tab-pane {% if active_tab == 'pane-actual' %}active{% endif %}">
      <form method="GET" action="/staff" style="display:flex; gap:6px; margin-bottom:12px;">
        <input type="hidden" name="tab" value="pane-actual">
        <select name="year" onchange="this.form.submit()" style="margin-bottom:0;">
          <option value="2025" {% if current_year == 2025 %}selected{% endif %}>2025年</option>
          <option value="2026" {% if current_year == 2026 %}selected{% endif %}>2026年</option>
          <option value="2027" {% if current_year == 2027 %}selected{% endif %}>2027年</option>
        </select>
        <select name="month" onchange="this.form.submit()" style="margin-bottom:0;">
          {% for m in range(1, 13) %}<option value="{{ m }}" {% if current_month == m %}selected{% endif %}>{{ m }}月</option>{% endfor %}
        </select>
      </form>

      <div class="summary-grid">
        <div class="summary-box">
          <div class="summary-label">確定出勤日数</div>
          <div class="summary-val">{{ actual_summary.days }} 日</div>
        </div>
        <div class="summary-box">
          <div class="summary-label">合計労働時間</div>
          <div class="summary-val">{{ actual_summary.hours }} 時間</div>
        </div>
      </div>

      <h4 style="color:#D4AF37; font-size:13px; margin:0 0 8px 0;">📋 {{ current_year }}年{{ current_month }}月の勤務履歴</h4>
      {% if my_actual_records|length == 0 and my_pending_logs|length == 0 %}
        <p style="font-size:12px; color:#777; text-align:center; padding:12px 0;">この月の勤務記録はまだありません</p>
      {% else %}
        {% for rec in my_actual_records %}
        <div class="row-item row-clickable" onclick="openDayMembers('{{ rec.date }}')">
          <div>
            <div style="font-weight:bold;"><span class="date-link">{{ rec.date_label }}</span> <small style="color:#aaa; font-weight:normal;">[{{ rec.status }}]</small></div>
            <div style="font-size:12px; color:#FFA726; margin-top:2px;">🕒 {{ rec.time_disp }}</div>
          </div>
          <span class="hours-badge">{{ rec.hours }} 時間</span>
        </div>
        {% endfor %}

        {% for plog in my_pending_logs %}
        <div class="row-item row-clickable" style="border-left: 3px solid #e67e22;" onclick="openDayMembers('{{ plog.date }}')">
          <div>
            <div style="font-weight:bold;"><span class="date-link">{{ plog.date_label }}</span> <span class="pending-badge">打刻確認中</span></div>
            <div style="font-size:12px; color:#ccc; margin-top:2px;">🕒 {{ plog.time_disp }}</div>
          </div>
          <span style="font-size:12px; color:#ffb74d; font-weight:bold;">{{ plog.hours_disp }}</span>
        </div>
        {% endfor %}
      {% endif %}
    </div>
  </div>

  <!-- 日別出勤メンバー表示モーダル -->
  <div id="dayMembersModal" class="dm-overlay" onclick="if(event.target===this) closeDayMembers()">
    <div class="dm-modal">
      <div class="dm-header">
        <div>
          <div id="dmTitle" style="font-size:16px; font-weight:bold; color:#D4AF37;">📅 --/-- (--) の出勤</div>
          <div id="dmSubTitle" style="font-size:11px; color:#aaa; margin-top:2px;">{{ shop_name }}</div>
        </div>
        <button type="button" onclick="closeDayMembers()" style="width:auto; margin:0; padding:5px 10px; background:#333; color:#fff; font-size:12px;">✕ 閉じる</button>
      </div>
      <div class="dm-nav">
        <button type="button" onclick="shiftModalDate(-1)">◀ 前日</button>
        <button type="button" onclick="openDayMembers('{{ biz_today }}')" style="color:#90caf9;">今日へ</button>
        <button type="button" onclick="shiftModalDate(1)">翌日 ▶</button>
      </div>
      <div id="dmList" class="dm-list"></div>
    </div>
  </div>

  <script>
    const currentStaffName = {{ staff_name|tojson }};
    const dailyMembersMap = {{ daily_members_json|safe }};
    const dateLabelsMap = {{ date_labels_json|safe }};
    const myWishDatesSet = new Set({{ my_wishes|map(attribute='date')|list|tojson }});
    const myPubDatesSet = new Set({{ my_published|map(attribute='date')|list|tojson }});
    let activeModalDate = {{ biz_today|tojson }};

    function formatDateLabelFallback(dateStr) {
      if (dateLabelsMap[dateStr]) return dateLabelsMap[dateStr];
      const parts = dateStr.split('-').map(Number);
      if (parts.length !== 3) return dateStr;
      const dt = new Date(parts[0], parts[1] - 1, parts[2]);
      const wd = ['日', '月', '火', '水', '木', '金', '土'][dt.getDay()];
      return `${parts[1]}/${parts[2]} (${wd})`;
    }

    function onWishDateChange() {
      const dateStr = document.getElementById('w_date').value;
      const box = document.getElementById('w_date_status_box');
      if (!box) return;
      if (!dateStr) {
        box.style.display = 'none';
        return;
      }
      const label = formatDateLabelFallback(dateStr);
      const members = dailyMembersMap[dateStr] || [];
      let kCnt = 0, yCnt = 0, fCnt = 0;
      members.forEach(m => {
        const s = m.shift || '';
        if (s === 'K') kCnt++;
        else if (s === 'Y') yCnt++;
        else if (s === 'F') fCnt++;
      });

      const posBreakdown = members.length > 0
        ? `<span style="color:#aaa; font-size:11px; margin-left:6px;">(K:${kCnt} / Y:${yCnt} / F:${fCnt})</span>`
        : '';

      let selfNote = '';
      if (myPubDatesSet.has(dateStr)) {
        selfNote = '<div style="font-size:11px; color:#81c784; margin-top:4px;">✅ あなたはこの日の確定シフトに入っています</div>';
      } else if (myWishDatesSet.has(dateStr)) {
        selfNote = '<div style="font-size:11px; color:#ffb74d; margin-top:4px;">📝 あなたはこの日の希望を提出済みです（再提出で上書き）</div>';
      }

      box.style.display = 'block';
      box.innerHTML = `
        <div style="display:flex; justify-content:space-between; align-items:center; gap:8px;">
          <div>
            <span style="font-size:12px; color:#ccc;">📅 ${label} の確定出勤：</span>
            <strong style="font-size:14px; color:${members.length > 0 ? '#64b5f6' : '#aaa'};">${members.length}名</strong>
            ${posBreakdown}
          </div>
          <button type="button" onclick="openDayMembers('${dateStr}')" style="width:auto; margin:0; padding:4px 9px; font-size:11px; background:#262626; color:#D4AF37; border:1px solid #D4AF37; border-radius:4px;">
            👥 メンバー確認 ›
          </button>
        </div>
        ${selfNote}
      `;
    }

    function openDayMembers(dateStr) {
      if (!dateStr) return;
      activeModalDate = dateStr;
      const label = formatDateLabelFallback(dateStr);
      const members = dailyMembersMap[dateStr] || [];
      document.getElementById('dmTitle').innerText = `📅 ${label} の出勤（${members.length}名）`;
      const listEl = document.getElementById('dmList');
      listEl.innerHTML = '';

      if (members.length === 0) {
        listEl.innerHTML = '<div style="text-align:center; color:#888; font-size:13px; padding:24px 8px;">この日の公開済み出勤メンバーはまだいません</div>';
      } else {
        members.forEach(m => {
          const isMe = (m.name === currentStaffName);
          const posShort = m.shift || '';
          let posClass = 'pos-other';
          if (posShort === 'K') posClass = 'pos-K';
          else if (posShort === 'F') posClass = 'pos-F';
          else if (posShort === 'Y') posClass = 'pos-Y';

          const item = document.createElement('div');
          item.className = 'dm-member' + (isMe ? ' is-me' : '') + (m.is_manager ? ' is-mgr' : '');
          item.innerHTML = `
            <div>
              ${m.is_manager ? '<span style="font-size:10px; background:#D4AF37; color:#121212; font-weight:bold; padding:1px 5px; border-radius:4px; margin-right:5px;">👑店長</span>' : ''}
              <strong>${m.name}</strong>
              ${isMe ? '<span style="font-size:10px; color:#D4AF37; margin-left:4px;">(あなた)</span>' : ''}
              ${posShort ? `<span class="pos-tag ${posClass}">${posShort}</span>` : ''}
            </div>
            <div style="color:#FFA726; font-weight:bold; font-size:12px;">${m.time}</div>
          `;
          listEl.appendChild(item);
        });
      }
      document.getElementById('dayMembersModal').style.display = 'flex';
    }

    function shiftModalDate(deltaDays) {
      const parts = activeModalDate.split('-').map(Number);
      if (parts.length !== 3) return;
      const dt = new Date(parts[0], parts[1] - 1, parts[2] + deltaDays);
      const nextStr = `${dt.getFullYear()}-${String(dt.getMonth() + 1).padStart(2, '0')}-${String(dt.getDate()).padStart(2, '0')}`;
      openDayMembers(nextStr);
    }

    function closeDayMembers() {
      document.getElementById('dayMembersModal').style.display = 'none';
    }

    function showTab(id, btn) {
      document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
      document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
      document.getElementById(id).classList.add('active');
      btn.classList.add('active');
    }
    function submitWish(e) {
      e.preventDefault();
      const type = document.getElementById('w_type').value;
      const st = document.getElementById('w_start').value, en = document.getElementById('w_end').value;
      const timeStr = (type === '希望休') ? '-' : ((st || en) ? `${st}-${en}` : '-');
      fetch('/api/staff_submit_wish', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ date: document.getElementById('w_date').value, shift: type, time: timeStr }) })
      .then(r => r.json()).then(d => { alert(d.message); if (d.success) window.location.href = '/staff?tab=pane-wish'; });
    }
    function deleteWish(date) {
      fetch('/api/staff_delete_wish', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ date }) })
      .then(r => r.json()).then(d => { alert(d.message); if (d.success) window.location.href = '/staff?tab=pane-wish'; });
    }
  </script>
  {% endif %}
</body>
</html>
"""

# ==========================================
# ルーティング & API
# ==========================================
def get_current_shop(shop_id=None):
    sid = shop_id or request.args.get('shop_id') or session.get('shop_id') or (shops[0]['id'] if shops else 'shop1')
    for s in shops:
        if s['id'] == sid:
            session['shop_id'] = sid
            return s
    return shops[0] if shops else DEFAULT_SHOPS[0]

@app.route('/')
def index():
    current_shop = get_current_shop()
    now_jst = get_now_jst()
    biz_today = get_business_date(now_jst)
    year = int(request.args.get('year', now_jst.year))
    month = int(request.args.get('month', now_jst.month))
    week_idx = request.args.get('week_idx', 'all')
    tc_view = request.args.get('tc_view', 'today')

    manager_name = current_shop.get('manager_name', '')
    raw_shop_staffs = [(k, v) for k, v in staffs_db.items() if v.get('shop_id', 'shop1') == current_shop['id']]
    raw_shop_staffs.sort(key=lambda item: (0 if item[0] == manager_name else 1))
    shop_staffs = dict(raw_shop_staffs)

    shop_wishes = [w for w in wishes_data if w.get('shop_id', 'shop1') == current_shop['id']]
    shop_shifts = [s for s in shifts_data if s.get('shop_id', 'shop1') == current_shop['id']]

    all_shop_tc = [t for t in timeclock_logs if t.get('shop_id', 'shop1') == current_shop['id']]
    month_prefix = f"{year}-{month:02d}"
    filtered_tc = []
    for t in all_shop_tc:
        if tc_view == 'today':
            if t.get('date') != biz_today and t.get('approved') == '1':
                continue
        else:
            if not str(t.get('date', '')).startswith(month_prefix):
                continue
        tc_copy = dict(t)
        r_in = tc_copy.get('rounded_in') or tc_copy.get('clock_in')
        r_out = tc_copy.get('rounded_out') or tc_copy.get('clock_out')
        mins = calc_work_minutes(f"{r_in}-{r_out}") if (r_in and r_out) else 0
        wage = shop_staffs.get(tc_copy.get('staff_name'), {}).get('hourly_wage', 1100)
        tc_copy['calc_hours'] = round(mins / 60.0, 2)
        tc_copy['calc_pay'] = int((mins / 60.0) * wage)
        filtered_tc.append(tc_copy)

    # 本日の人件費サマリー
    today_actuals = {a['staff_name']: a for a in actual_shifts_data if a.get('shop_id', 'shop1') == current_shop['id'] and a.get('date') == biz_today and a.get('status') != '欠勤'}
    today_tcs = [t for t in all_shop_tc if t.get('date') == biz_today]
    today_items = []
    today_total_pay = 0
    for s_name, s_info in shop_staffs.items():
        wage = s_info.get('hourly_wage', 1100)
        if s_name in today_actuals:
            mins = calc_work_minutes(today_actuals[s_name].get('time', ''))
            if mins > 0:
                pay = int((mins / 60.0) * wage)
                today_total_pay += pay
                today_items.append({'name': s_name, 'hours': round(mins / 60.0, 2), 'pay': pay, 'is_confirmed': True})
        else:
            for t in today_tcs:
                if t.get('staff_name') == s_name:
                    r_in = t.get('rounded_in') or t.get('clock_in')
                    r_out = t.get('rounded_out') or t.get('clock_out')
                    if r_in and r_out:
                        mins = calc_work_minutes(f"{r_in}-{r_out}")
                        if mins > 0:
                            pay = int((mins / 60.0) * wage)
                            today_total_pay += pay
                            today_items.append({'name': s_name, 'hours': round(mins / 60.0, 2), 'pay': pay, 'is_confirmed': t.get('approved') == '1'})

    # 月間確定給料サマリー
    admin_staff_summaries = {}
    for s_name, s_info in shop_staffs.items():
        wage = s_info.get('hourly_wage', 1100)
        recs = [a for a in actual_shifts_data if a.get('shop_id', 'shop1') == current_shop['id'] and a.get('staff_name') == s_name and str(a.get('date', '')).startswith(month_prefix) and a.get('status') != '欠勤']
        total_mins = sum(calc_work_minutes(r.get('time', '')) for r in recs)
        admin_staff_summaries[s_name] = {
            'days': len(recs),
            'hours': round(total_mins / 60.0, 2),
            'pay': int((total_mins / 60.0) * wage)
        }

    first_half, second_half, month_title = get_month_days(year, month)
    weeks = get_month_weeks(year, month)
    dl_f = deadline_settings.get('deadline_first', '').replace(' ', 'T')[:16]
    dl_s = deadline_settings.get('deadline_second', '').replace(' ', 'T')[:16]

    return render_template_string(
        HTML_TEMPLATE,
        is_admin=session.get('is_admin', False),
        login_error=request.args.get('login_error', False),
        shops=shops,
        current_shop=current_shop,
        staffs=shop_staffs,
        wishes=shop_wishes,
        shifts=shop_shifts,
        requirements=required_settings,
        current_year=year,
        current_month=month,
        month_title=month_title,
        selected_week_idx=week_idx,
        weeks=weeks,
        first_half=first_half,
        second_half=second_half,
        deadline_first_val=dl_f,
        deadline_second_val=dl_s,
        last_saved_str=last_saved_str,
        today_date_str=biz_today,
        today_labor_summary={'total_pay': today_total_pay, 'staff_items': today_items},
        timeclock_logs=filtered_tc,
        all_shop_timeclock=all_shop_tc,
        tc_view=tc_view,
        admin_staff_summaries=admin_staff_summaries,
        clock_picker_partial=CLOCK_PICKER_PARTIAL
    )

@app.route('/admin_login', methods=['POST'])
def admin_login():
    pw = request.form.get('password', '')
    sid = request.form.get('shop_id', 'shop1')
    if pw == admin_credentials.get('password', '1234'):
        session['is_admin'] = True
        return redirect(f'/?shop_id={sid}')
    return redirect(f'/?shop_id={sid}&login_error=1')

@app.route('/logout')
def logout():
    session.pop('is_admin', None)
    return redirect('/')

@app.route('/clock_mode')
def clock_mode():
    sid = request.args.get('shop_id', 'shop1')
    session.pop('is_admin', None)
    session['clock_unlocked'] = True
    return redirect(f'/clock?shop_id={sid}')

@app.route('/admin/settings')
def admin_settings():
    if not session.get('is_admin'):
        return redirect('/')
    return render_template_string(SETTINGS_TEMPLATE, shops=shops, staffs_db=staffs_db, clock_pin=admin_credentials.get('clock_pin', '0000'))

@app.route('/clock')
def clock_page():
    current_shop = get_current_shop()
    biz_today = get_business_date(get_now_jst())
    shop_staffs = {k: v for k, v in staffs_db.items() if v.get('shop_id', 'shop1') == current_shop['id']}
    code_map = {str(info.get('staff_code', '')).strip(): name for name, info in shop_staffs.items() if info.get('staff_code')}
    today_logs = [t for t in timeclock_logs if t.get('shop_id', 'shop1') == current_shop['id'] and t.get('date') == biz_today]
    return render_template_string(
        CLOCK_TEMPLATE,
        shops=shops,
        current_shop=current_shop,
        clock_unlocked=session.get('clock_unlocked', False) or session.get('is_admin', False),
        pin_error=request.args.get('pin_error', False),
        today_str=format_date_with_weekday(biz_today),
        today_logs=today_logs,
        staff_code_map_json=json.dumps(code_map, ensure_ascii=False)
    )

@app.route('/clock_unlock', methods=['POST'])
def clock_unlock():
    sid = request.form.get('shop_id', 'shop1')
    pin = request.form.get('clock_pin', '')
    if pin == admin_credentials.get('clock_pin', '0000'):
        session['clock_unlocked'] = True
        return redirect(f'/clock?shop_id={sid}')
    return redirect(f'/clock?shop_id={sid}&pin_error=1')

@app.route('/staff')
def staff_portal():
    staff_name = session.get('staff_name')
    if not staff_name or staff_name not in staffs_db:
        return render_template_string(STAFF_TEMPLATE, staff_name=None, login_error=request.args.get('login_error', False))

    s_info = staffs_db[staff_name]
    shop_id = s_info.get('shop_id', 'shop1')
    current_shop_obj = next((s for s in shops if s['id'] == shop_id), {'name': '店舗', 'manager_name': ''})
    shop_name = current_shop_obj.get('name', '店舗')
    manager_name = current_shop_obj.get('manager_name', '')

    now_jst = get_now_jst()
    biz_today = get_business_date(now_jst)
    year = int(request.args.get('year', now_jst.year))
    month = int(request.args.get('month', now_jst.month))
    active_tab = request.args.get('tab', 'pane-wish')

    shop_pubs = [p for p in published_shifts_data if p.get('shop_id', 'shop1') == shop_id]
    daily_members = {}
    date_labels = {}
    for p in shop_pubs:
        d = p.get('date', '')
        st = p.get('shift', '')
        tm = p.get('time', '')
        has_time = ('-' in tm and (tm.split('-')[0] != '' or (len(tm.split('-')) > 1 and tm.split('-')[1] != '')))
        if st == '希望休' or (not has_time and st in ('-', '')):
            continue
        date_labels[d] = format_date_with_weekday(d)
        m_name = p.get('staff_name', '')
        m_pos = normalize_pos(staffs_db.get(m_name, {}).get('default_position', ''))
        daily_members.setdefault(d, []).append({
            'name': m_name,
            'shift': m_pos,
            'time': tm if (tm and tm != '-') else '時間指定なし',
            'is_manager': (m_name == manager_name)
        })

    # 並び順：店長が一番上 -> K -> Y -> F -> 入り時間が早い順
    pos_order = {'K': 1, 'Y': 2, 'F': 3}
    for d in daily_members:
        daily_members[d].sort(key=lambda m: (
            0 if m['is_manager'] else 1,
            pos_order.get(m['shift'], 9),
            start_time_sort_key(m['time']),
            m['name']
        ))

    date_labels[biz_today] = format_date_with_weekday(biz_today)

    my_wishes = []
    for w in wishes_data:
        if w.get('staff_name') == staff_name and w.get('shop_id', 'shop1') == shop_id:
            d = w.get('date', '')
            date_labels[d] = format_date_with_weekday(d)
            my_wishes.append({
                'date': d,
                'date_label': format_date_with_weekday(d),
                'shift': w.get('shift', ''),
                'time': w.get('time', ''),
                'member_count': len(daily_members.get(d, []))
            })
    my_wishes.sort(key=lambda x: x['date'])

    my_published = []
    my_pos = normalize_pos(s_info.get('default_position', ''))
    for p in shop_pubs:
        if p.get('staff_name') == staff_name:
            d = p.get('date', '')
            st = p.get('shift', '')
            tm = p.get('time', '')
            has_time = ('-' in tm and (tm.split('-')[0] != '' or (len(tm.split('-')) > 1 and tm.split('-')[1] != '')))
            if st == '希望休' or (not has_time and st in ('-', '')):
                continue
            disp_pos = f"出勤 ({my_pos})" if my_pos else "出勤"
            my_published.append({
                'date': d,
                'date_label': format_date_with_weekday(d),
                'display_shift': disp_pos,
                'time': tm if tm != '-' else '',
                'member_count': len(daily_members.get(d, []))
            })
    my_published.sort(key=lambda x: x['date'])

    month_prefix = f"{year}-{month:02d}"
    my_actuals = [a for a in actual_shifts_data if a.get('shop_id', 'shop1') == shop_id and a.get('staff_name') == staff_name and str(a.get('date', '')).startswith(month_prefix) and a.get('status') != '欠勤']
    my_actual_records = []
    total_mins = 0
    for a in sorted(my_actuals, key=lambda x: x.get('date', '')):
        d = a.get('date', '')
        date_labels[d] = format_date_with_weekday(d)
        mins = calc_work_minutes(a.get('time', ''))
        total_mins += mins
        my_actual_records.append({
            'date': d,
            'date_label': format_date_with_weekday(d),
            'status': a.get('status', '定時'),
            'time_disp': a.get('time', '-'),
            'hours': round(mins / 60.0, 2)
        })

    my_pending_logs = []
    for t in timeclock_logs:
        if t.get('shop_id', 'shop1') == shop_id and t.get('staff_name') == staff_name and str(t.get('date', '')).startswith(month_prefix) and t.get('approved') != '1':
            d = t.get('date', '')
            date_labels[d] = format_date_with_weekday(d)
            c_in, c_out = t.get('clock_in', ''), t.get('clock_out', '')
            mins = calc_work_minutes(f"{t.get('rounded_in') or c_in}-{t.get('rounded_out') or c_out}") if (c_in and c_out) else 0
            my_pending_logs.append({
                'date': d,
                'date_label': format_date_with_weekday(d),
                'time_disp': f"{c_in} 〜 {c_out or '勤務中'}",
                'hours_disp': f"{round(mins / 60.0, 2)} 時間" if mins > 0 else '勤務中'
            })

    return render_template_string(
        STAFF_TEMPLATE,
        staff_name=staff_name,
        shop_name=shop_name,
        active_tab=active_tab,
        deadlines=deadline_settings,
        my_wishes=my_wishes,
        my_published=my_published,
        biz_today=biz_today,
        today_label=format_date_with_weekday(biz_today),
        today_member_count=len(daily_members.get(biz_today, [])),
        current_year=year,
        current_month=month,
        actual_summary={'days': len(my_actual_records), 'hours': round(total_mins / 60.0, 2)},
        my_actual_records=my_actual_records,
        my_pending_logs=my_pending_logs,
        daily_members_json=json.dumps(daily_members, ensure_ascii=False),
        date_labels_json=json.dumps(date_labels, ensure_ascii=False),
        clock_picker_partial=CLOCK_PICKER_PARTIAL
    )

@app.route('/staff_login', methods=['POST'])
def staff_login():
    code = request.form.get('staff_code', '').strip()
    pw = request.form.get('password', '').strip()
    for name, info in staffs_db.items():
        if str(info.get('staff_code', '')).strip() == code and str(info.get('password', '')).strip() == pw:
            session['staff_name'] = name
            return redirect('/staff')
    return redirect('/staff?login_error=1')

@app.route('/staff_logout')
def staff_logout():
    session.pop('staff_name', None)
    return redirect('/staff')

@app.route('/api/staff_submit_wish', methods=['POST'])
def api_staff_submit_wish():
    staff_name = session.get('staff_name')
    if not staff_name or staff_name not in staffs_db:
        return jsonify({'success': False, 'message': 'ログインが必要です'})
    data = request.json
    date_str = data.get('date', '').strip()
    shift_val = data.get('shift', '出勤希望')
    time_val = data.get('time', '-')
    if not date_str:
        return jsonify({'success': False, 'message': '日付を選択してください'})
    shop_id = staffs_db[staff_name].get('shop_id', 'shop1')
    wishes_data[:] = [w for w in wishes_data if not (w.get('shop_id') == shop_id and w.get('staff_name') == staff_name and w.get('date') == date_str)]
    wishes_data.append({'shop_id': shop_id, 'staff_name': staff_name, 'date': date_str, 'shift': shift_val, 'time': time_val})
    save_data(immediate=True, targets=['Wishes'])
    return jsonify({'success': True, 'message': '希望シフトを提出しました！'})

@app.route('/api/staff_delete_wish', methods=['POST'])
def api_staff_delete_wish():
    staff_name = session.get('staff_name')
    if not staff_name or staff_name not in staffs_db:
        return jsonify({'success': False, 'message': 'ログインが必要です'})
    date_str = request.json.get('date', '')
    shop_id = staffs_db[staff_name].get('shop_id', 'shop1')
    wishes_data[:] = [w for w in wishes_data if not (w.get('shop_id') == shop_id and w.get('staff_name') == staff_name and w.get('date') == date_str)]
    save_data(immediate=True, targets=['Wishes'])
    return jsonify({'success': True, 'message': '希望を取り消しました'})

@app.route('/api/verify_admin_return', methods=['POST'])
def api_verify_admin_return():
    data = request.json
    if data.get('password') == admin_credentials.get('password', '1234'):
        if not data.get('keep_clock_mode'):
            session['is_admin'] = True
        return jsonify({'success': True})
    return jsonify({'success': False})

@app.route('/api/sync_from_sheets', methods=['POST'])
def api_sync_from_sheets():
    ok = refresh_global_data()
    return jsonify({'success': ok, 'message': '最新データに同期しました' if ok else '現在保存処理中のため少し待ってから再試行してください'})

@app.route('/api/add_staff', methods=['POST'])
def api_add_staff():
    data = request.json
    name = data.get('name', '').strip()
    if not name:
        return jsonify({'success': False, 'message': 'スタッフ名を入力してください'})
    if name in staffs_db:
        return jsonify({'success': False, 'message': '同じ名前のスタッフが既に登録されています'})
    code = data.get('staff_code', '').strip() or get_next_staff_code(staffs_db)
    staffs_db[name] = {
        'password': '0000',
        'hourly_wage': int(data.get('wage', 1100)),
        'default_position': normalize_pos(data.get('default_position', '')),
        'shop_id': data.get('shop_id', 'shop1'),
        'staff_code': code
    }
    save_data(immediate=True, targets=['Staff'])
    return jsonify({'success': True, 'message': f'「{name}」(No.{code}) を追加しました'})

@app.route('/api/update_staff_info', methods=['POST'])
def api_update_staff_info():
    data = request.json
    name = data.get('staff_name', '')
    if name not in staffs_db:
        return jsonify({'success': False, 'message': 'スタッフが見つかりません'})
    if data.get('staff_code'):
        staffs_db[name]['staff_code'] = str(data['staff_code']).strip()
    if data.get('new_password'):
        staffs_db[name]['password'] = str(data['new_password']).strip()
    if data.get('new_wage') != '':
        staffs_db[name]['hourly_wage'] = int(data['new_wage'])
    staffs_db[name]['default_position'] = normalize_pos(data.get('default_position', ''))
    save_data(immediate=True, targets=['Staff'])
    return jsonify({'success': True, 'message': f'「{name}」さんの情報を更新しました'})

@app.route('/api/delete_staff', methods=['POST'])
def api_delete_staff():
    name = request.json.get('name', '')
    if name in staffs_db:
        del staffs_db[name]
        settings_changed = False
        for s in shops:
            if s.get('manager_name') == name:
                s['manager_name'] = ''
                settings_changed = True
        save_data(immediate=True, targets=['Staff', 'Settings'] if settings_changed else ['Staff'])
        return jsonify({'success': True, 'message': f'「{name}」さんを削除しました'})
    return jsonify({'success': False, 'message': '見つかりません'})

@app.route('/api/update_deadline', methods=['POST'])
def api_update_deadline():
    data = request.json
    deadline_settings['deadline_first'] = data.get('deadline_first', '').replace('T', ' ')
    deadline_settings['deadline_second'] = data.get('deadline_second', '').replace('T', ' ')
    save_data(immediate=True, targets=['Settings'])
    return jsonify({'success': True, 'message': '提出締切日時を保存しました'})

@app.route('/api/update_requirement', methods=['POST'])
def api_update_requirement():
    data = request.json
    day = data.get('day', '月')
    required_settings[day] = {
        'K': int(data.get('req_k', 0)),
        'F': int(data.get('req_f', 0)),
        'Y': int(data.get('req_y', 0))
    }
    save_data(immediate=True, targets=['Settings'])
    return jsonify({'success': True, 'message': f'{day}曜日の必要人数を保存しました'})

@app.route('/api/update_shift', methods=['POST'])
def api_update_shift():
    data = request.json
    shop_id = data.get('shop_id', 'shop1')
    staff_name = data.get('staff_name', '')
    date_str = data.get('date', '')
    shift_val = data.get('shift', '-')
    time_val = data.get('time', '')

    shifts_data[:] = [s for s in shifts_data if not (s.get('shop_id') == shop_id and s.get('staff_name') == staff_name and s.get('date') == date_str)]
    if shift_val != '-' or time_val:
        shifts_data.append({'shop_id': shop_id, 'staff_name': staff_name, 'date': date_str, 'shift': shift_val, 'time': time_val})
    save_data(immediate=False, targets=['Shifts'])
    return jsonify({'success': True, 'saved_at': get_now_jst().strftime('%H:%M:%S')})

def apply_wish_record(shop_id, staff_name, date_str, wish_shift, wish_time):
    shifts_data[:] = [s for s in shifts_data if not (s.get('shop_id') == shop_id and s.get('staff_name') == staff_name and s.get('date') == date_str)]
    if wish_shift == '希望休':
        shifts_data.append({'shop_id': shop_id, 'staff_name': staff_name, 'date': date_str, 'shift': '希望休', 'time': ''})
    else:
        tm = wish_time if (wish_time and wish_time != '-' and '-' in wish_time) else '17:00-'
        shifts_data.append({'shop_id': shop_id, 'staff_name': staff_name, 'date': date_str, 'shift': '出勤', 'time': tm})

@app.route('/api/apply_one_wish', methods=['POST'])
def api_apply_one_wish():
    data = request.json
    apply_wish_record(data.get('shop_id', 'shop1'), data.get('staff_name', ''), data.get('date', ''), data.get('shift', ''), data.get('time', ''))
    save_data(immediate=True, targets=['Shifts'])
    return jsonify({'success': True, 'message': '希望をシフト表に反映しました'})

@app.route('/api/apply_all_wishes', methods=['POST'])
def api_apply_all_wishes():
    shop_id = request.json.get('shop_id', 'shop1')
    cnt = 0
    for w in wishes_data:
        if w.get('shop_id', 'shop1') == shop_id:
            apply_wish_record(shop_id, w.get('staff_name', ''), w.get('date', ''), w.get('shift', ''), w.get('time', ''))
            cnt += 1
    save_data(immediate=True, targets=['Shifts'])
    return jsonify({'success': True, 'message': f'{cnt}件の希望をシフト表に反映しました'})

@app.route('/api/generate_auto_shift', methods=['POST'])
def api_generate_auto_shift():
    data = request.json
    shop_id = data.get('shop_id', 'shop1')
    year = int(data.get('year', get_now_jst().year))
    month = int(data.get('month', get_now_jst().month))
    unit = str(data.get('unit', 'all'))

    if unit == 'all':
        f_half, s_half, _ = get_month_days(year, month)
        target_days = f_half + s_half
    else:
        weeks = get_month_weeks(year, month)
        target_days = weeks[int(unit)]

    shop_staffs = {k: v for k, v in staffs_db.items() if v.get('shop_id', 'shop1') == shop_id}
    wish_map = {(w.get('staff_name'), w.get('date')): w for w in wishes_data if w.get('shop_id', 'shop1') == shop_id}
    work_counts = {name: 0 for name in shop_staffs}

    for day_info in target_days:
        d_str = day_info['full_date']
        wd = day_info['weekday']
        req = required_settings.get(wd, {'K': 2, 'F': 2, 'Y': 1})

        shifts_data[:] = [s for s in shifts_data if not (s.get('shop_id') == shop_id and s.get('date') == d_str)]

        off_staffs = set()
        wished_work = {}
        for name in shop_staffs:
            w = wish_map.get((name, d_str))
            if w:
                if w.get('shift') == '希望休':
                    off_staffs.add(name)
                    shifts_data.append({'shop_id': shop_id, 'staff_name': name, 'date': d_str, 'shift': '希望休', 'time': ''})
                else:
                    wished_work[name] = w.get('time') if (w.get('time') and w.get('time') != '-') else '17:00-23:00'

        for pos in ['K', 'F', 'Y']:
            needed = int(req.get(pos, 0))
            candidates = [n for n, info in shop_staffs.items() if info.get('default_position') == pos and n not in off_staffs]
            candidates.sort(key=lambda n: (0 if n in wished_work else 1, work_counts[n]))
            for chosen in candidates[:needed]:
                tm = wished_work.get(chosen, '17:00-23:00')
                shifts_data.append({'shop_id': shop_id, 'staff_name': chosen, 'date': d_str, 'shift': '出勤', 'time': tm})
                work_counts[chosen] += 1

    save_data(immediate=True, targets=['Shifts'])
    return jsonify({'success': True, 'message': '自動シフトを作成しました！'})

@app.route('/api/publish_shifts', methods=['POST'])
def api_publish_shifts():
    shop_id = request.json.get('shop_id', 'shop1')
    published_shifts_data[:] = [p for p in published_shifts_data if p.get('shop_id', 'shop1') != shop_id]
    for s in shifts_data:
        if s.get('shop_id', 'shop1') == shop_id:
            published_shifts_data.append(dict(s))
    save_data(immediate=True, targets=['Published'])
    return jsonify({'success': True, 'message': 'シフトを確定し、スタッフ画面へ公開しました！'})

@app.route('/api/update_actual_shift', methods=['POST'])
def api_update_actual_shift():
    data = request.json
    shop_id = data.get('shop_id', 'shop1')
    staff_name = data.get('staff_name', '')
    date_str = data.get('date', '')
    status_val = data.get('status', '定時')
    time_val = data.get('time', '')
    actual_shifts_data[:] = [a for a in actual_shifts_data if not (a.get('shop_id') == shop_id and a.get('staff_name') == staff_name and a.get('date') == date_str)]
    actual_shifts_data.append({'shop_id': shop_id, 'staff_name': staff_name, 'date': date_str, 'status': status_val, 'time': time_val})
    save_data(immediate=True, targets=['Actual'])
    return jsonify({'success': True, 'message': '勤務実績を保存しました'})

@app.route('/api/timeclock', methods=['POST'])
def api_timeclock():
    data = request.json
    shop_id = data.get('shop_id', 'shop1')
    code = str(data.get('staff_code', '')).strip()
    pw = str(data.get('password', '')).strip()
    action = data.get('action', '')

    target_name = None
    for name, info in staffs_db.items():
        if info.get('shop_id', 'shop1') == shop_id and str(info.get('staff_code', '')).strip() == code:
            if str(info.get('password', '')).strip() == pw:
                target_name = name
            else:
                return jsonify({'success': False, 'message': 'パスワードが違います'})
            break
    if not target_name:
        return jsonify({'success': False, 'message': 'この店舗に該当するシフト番号が見つかりません'})

    now_jst = get_now_jst()
    biz_date = get_business_date(now_jst)
    now_hm = now_jst.strftime('%H:%M')

    open_log = next((t for t in reversed(timeclock_logs) if t.get('shop_id') == shop_id and t.get('staff_name') == target_name and t.get('date') == biz_date and not t.get('clock_out')), None)

    if action == 'in':
        if open_log:
            return jsonify({'success': False, 'message': f'{target_name}さんは既に出勤打刻済みです（{open_log["clock_in"]}）'})
        log_id = f"tc_{int(time.time() * 1000)}"
        timeclock_logs.append({
            'id': log_id, 'shop_id': shop_id, 'staff_name': target_name, 'date': biz_date,
            'clock_in': now_hm, 'clock_out': '', 'rounded_in': round_time_30min(now_hm, 'in'), 'rounded_out': '', 'approved': '0'
        })
        save_data(immediate=True, targets=['TimeClock'])
        return jsonify({'success': True, 'message': f'☀️ {target_name}さん 出勤打刻完了（{now_hm}）'})
    else:
        if not open_log:
            return jsonify({'success': False, 'message': f'{target_name}さんの未退勤データが見つかりません'})
        open_log['clock_out'] = now_hm
        open_log['rounded_out'] = round_time_30min(now_hm, 'out')
        save_data(immediate=True, targets=['TimeClock'])
        return jsonify({'success': True, 'message': f'🌙 {target_name}さん 退勤打刻完了（{now_hm}）'})

@app.route('/api/approve_timeclock', methods=['POST'])
def api_approve_timeclock():
    data = request.json
    log_id = data.get('id', '')
    shop_id = data.get('shop_id', 'shop1')
    staff_name = data.get('staff_name', '')
    date_str = data.get('date', '')
    c_in = data.get('clock_in', '')
    c_out = data.get('clock_out', '')

    for t in timeclock_logs:
        if t.get('id') == log_id:
            t['rounded_in'] = c_in
            t['rounded_out'] = c_out
            t['approved'] = '1'
            break

    actual_shifts_data[:] = [a for a in actual_shifts_data if not (a.get('shop_id') == shop_id and a.get('staff_name') == staff_name and a.get('date') == date_str)]
    actual_shifts_data.append({'shop_id': shop_id, 'staff_name': staff_name, 'date': date_str, 'status': '定時', 'time': f"{c_in}-{c_out}"})
    save_data(immediate=True, targets=['TimeClock', 'Actual'])
    return jsonify({'success': True, 'message': f'{staff_name}さんの勤怠（{c_in}〜{c_out}）を確定しました'})

@app.route('/api/delete_timeclock', methods=['POST'])
def api_delete_timeclock():
    log_id = request.json.get('id', '')
    timeclock_logs[:] = [t for t in timeclock_logs if t.get('id') != log_id]
    save_data(immediate=True, targets=['TimeClock'])
    return jsonify({'success': True, 'message': '打刻ログを削除しました'})

@app.route('/api/delete_month_timeclock', methods=['POST'])
def api_delete_month_timeclock():
    data = request.json
    shop_id = data.get('shop_id', 'shop1')
    prefix = f"{int(data.get('year'))}-{int(data.get('month')):02d}"
    timeclock_logs[:] = [t for t in timeclock_logs if not (t.get('shop_id') == shop_id and str(t.get('date', '')).startswith(prefix))]
    save_data(immediate=True, targets=['TimeClock'])
    return jsonify({'success': True, 'message': f'{prefix} の打刻ログを一括削除しました'})

@app.route('/api/update_shop', methods=['POST'])
def api_update_shop():
    data = request.json
    sid = data.get('shop_id', '')
    for s in shops:
        if s['id'] == sid:
            s['name'] = data.get('shop_name', s['name'])
            s['short_name'] = data.get('short_name', s['short_name'])
            s['manager_name'] = data.get('manager_name', '').strip()
            save_data(immediate=True, targets=['Settings'])
            return jsonify({'success': True, 'message': '店舗情報と店長設定を保存しました'})
    return jsonify({'success': False, 'message': '店舗が見つかりません'})

@app.route('/api/add_shop', methods=['POST'])
def api_add_shop():
    data = request.json
    new_id = f"shop{len(shops) + 1}_{int(time.time()) % 1000}"
    shops.append({'id': new_id, 'name': data.get('shop_name', ''), 'short_name': data.get('short_name', ''), 'manager_name': ''})
    save_data(immediate=True, targets=['Settings'])
    return jsonify({'success': True, 'message': '新しい店舗を追加しました'})

@app.route('/api/update_password', methods=['POST'])
def api_update_password():
    data = request.json
    if data.get('new_password'):
        admin_credentials['password'] = data['new_password'].strip()
    if data.get('new_clock_pin'):
        admin_credentials['clock_pin'] = data['new_clock_pin'].strip()
    save_data(immediate=True, targets=['Settings'])
    return jsonify({'success': True, 'message': 'パスワード設定を保存しました'})

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 5000)), debug=False)