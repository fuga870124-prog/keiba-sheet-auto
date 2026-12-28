import os
import re
import time
import json
import requests
import gspread

from datetime import datetime, timedelta
from zoneinfo import ZoneInfo
from bs4 import BeautifulSoup
from gspread.utils import rowcol_to_a1, ValidationConditionType
from google.oauth2.credentials import Credentials
from google.auth.transport.requests import AuthorizedSession


# ==========================================
# Google認証・共通設定
# ==========================================

oauth_token_info = json.loads(
    os.environ["GOOGLE_OAUTH_TOKEN_JSON"]
)

creds = Credentials.from_authorized_user_info(
    oauth_token_info,
    scopes=[
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
        "https://www.googleapis.com/auth/script.projects"
    ]
)

gc = gspread.authorize(creds)

session = requests.Session()

session.headers.update({
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ja,en-US;q=0.9,en;q=0.8",
    "Referer": "https://race.netkeiba.com/"
})

COURSE_CODES = {
    "01": "札幌",
    "02": "函館",
    "03": "福島",
    "04": "新潟",
    "05": "東京",
    "06": "中山",
    "07": "中京",
    "08": "京都",
    "09": "阪神",
    "10": "小倉"
}

MARKS = ["◎", "〇", "△", "▲", "☆", "✓", "×"]

REQUEST_INTERVAL = 8
HISTORY_REQUEST_INTERVAL = 1.0
MAX_RETRIES = 5


# ==========================================
# 印の双方向連動（Apps Script）自動設定
# ==========================================

MARK_SYNC_SCRIPT = r'''/**
 * 上部の出馬表（C列の印）と下部の比較表（A列の印）を双方向に同期します。
 * 同じ馬名（上部D列／比較表B列）をキーにして同期します。
 * シンプルトリガー onEdit を使うため、手動でトリガーを設定する必要はありません。
 */
function onEdit(e) {
  if (!e || !e.range) return;

  const range = e.range;
  const sheet = range.getSheet();
  if (range.getNumRows() !== 1 || range.getNumColumns() !== 1) return;

  const row = range.getRow();
  const col = range.getColumn();
  const lastRow = sheet.getLastRow();
  if (lastRow < 4) return;

  // 比較表の見出し行を探す
  const headerValues = sheet.getRange(1, 1, lastRow, 5).getDisplayValues();
  let comparisonHeaderRow = 0;
  for (let i = 0; i < headerValues.length; i++) {
    if (
      String(headerValues[i][0]).trim() === '印' &&
      String(headerValues[i][1]).trim() === '馬名' &&
      String(headerValues[i][4]).trim() === '前走コース一致'
    ) {
      comparisonHeaderRow = i + 1;
      break;
    }
  }
  if (!comparisonHeaderRow) return;

  const comparisonStartRow = comparisonHeaderRow + 1;
  const comparisonCount = Math.max(1, lastRow - comparisonHeaderRow);
  const comparisonNames = sheet
    .getRange(comparisonStartRow, 2, comparisonCount, 1)
    .getDisplayValues()
    .map(r => String(r[0]).trim());

  // 上部の出馬表 C列 → 比較表 A列
  if (col === 3 && row >= 3 && row < comparisonHeaderRow) {
    const horseName = String(sheet.getRange(row, 4).getDisplayValue()).trim();
    if (!horseName) return;
    const targetIndex = comparisonNames.findIndex(name => name === horseName);
    if (targetIndex >= 0) {
      sheet.getRange(comparisonStartRow + targetIndex, 1).setValue(range.getDisplayValue());
    }
    return;
  }

  // 比較表 A列 → 上部の出馬表 C列
  if (col === 1 && row >= comparisonStartRow) {
    const targetIndex = row - comparisonStartRow;
    const horseName = comparisonNames[targetIndex];
    if (!horseName) return;

    const topCount = Math.max(1, comparisonHeaderRow - 3);
    const topNames = sheet
      .getRange(3, 4, topCount, 1)
      .getDisplayValues()
      .map(r => String(r[0]).trim());
    const topIndex = topNames.findIndex(name => name === horseName);
    if (topIndex >= 0) {
      sheet.getRange(3 + topIndex, 3).setValue(range.getDisplayValue());
    }
  }
}
'''


def install_mark_sync_script(spreadsheet):
    """新規スプレッドシートに双方向印連動用のApps Scriptを自動作成する。"""

    api = AuthorizedSession(creds)

    create_response = api.post(
        "https://script.googleapis.com/v1/projects",
        json={
            "title": f"{spreadsheet.title} 印の双方向連動",
            "parentId": spreadsheet.id
        },
        timeout=60
    )

    if not create_response.ok:
        raise RuntimeError(
            "Apps Scriptプロジェクトの作成に失敗しました。"
            f" HTTP {create_response.status_code}: {create_response.text[:1200]}"
        )

    script_id = create_response.json().get("scriptId")
    if not script_id:
        raise RuntimeError("Apps Scriptの作成結果にscriptIdがありません。")

    content_response = api.put(
        f"https://script.googleapis.com/v1/projects/{script_id}/content",
        json={
            "files": [
                {
                    "name": "Code",
                    "type": "SERVER_JS",
                    "source": MARK_SYNC_SCRIPT
                },
                {
                    "name": "appsscript",
                    "type": "JSON",
                    "source": json.dumps({
                        "timeZone": "Asia/Tokyo",
                        "exceptionLogging": "STACKDRIVER",
                        "runtimeVersion": "V8"
                    }, ensure_ascii=False)
                }
            ]
        },
        timeout=60
    )

    if not content_response.ok:
        raise RuntimeError(
            "Apps Scriptへの連動コード登録に失敗しました。"
            f" HTTP {content_response.status_code}: {content_response.text[:1200]}"
        )

    return script_id


# ==========================================
# Google Sheets API再試行処理
# ==========================================

def run_with_retry(func, *args, **kwargs):

    for attempt in range(MAX_RETRIES):

        try:
            return func(*args, **kwargs)

        except Exception as e:

            error_text = str(e)

            retryable = any(
                code in error_text
                for code in ["429", "500", "502", "503", "504"]
            )

            if not retryable:
                raise

            if attempt == MAX_RETRIES - 1:
                raise

            wait_seconds = 15 * (attempt + 1)

            print(
                f"Google Sheets APIエラー。"
                f"{wait_seconds}秒待って再試行します。"
            )
            print(error_text)

            time.sleep(wait_seconds)


# ==========================================
# 開催日設定
# ==========================================

target_date = os.environ.get("TARGET_DATE", "").strip()
auto_date = os.environ.get("AUTO_DATE", "").strip()

if target_date:
    race_date = target_date

elif auto_date == "1":
    today = datetime.now(
        ZoneInfo("Asia/Tokyo")
    ).date()

    race_date = (
        today + timedelta(days=1)
    ).strftime("%Y%m%d")

else:
    race_date = input(
        "開催日を入力してください（例：20261227）："
    ).strip()

if not re.fullmatch(r"\d{8}", race_date):
    raise ValueError("開催日はYYYYMMDD形式で入力してください")

datetime.strptime(race_date, "%Y%m%d")

file_name = (
    datetime.strptime(race_date, "%Y%m%d").strftime("%Y-%m-%d")
    + "_出馬表"
)


# ==========================================
# 開催一覧・レースID取得
# ==========================================

list_url = (
    "https://race.netkeiba.com/top/"
    f"race_list_sub.html?kaisai_date={race_date}"
)

response = session.get(list_url, timeout=30)
response.raise_for_status()

soup = BeautifulSoup(response.content, "html.parser")

race_ids = re.findall(
    r"race_id=(\d{12})",
    response.text
)

race_ids = list(dict.fromkeys(race_ids))

if not race_ids:
    raise RuntimeError(
        "レースIDを取得できませんでした。開催一覧ページを確認してください。"
    )

if len(race_ids) > 36:
    raise RuntimeError(
        f"取得レース数が36件を超えています：{len(race_ids)}"
    )

race_list = []

for rid in race_ids:

    course_code = rid[4:6]
    race_no = int(rid[10:12])

    race_list.append({
        "race_id": rid,
        "course": COURSE_CODES.get(course_code, "不明"),
        "race_no": race_no
    })

race_list.sort(
    key=lambda x: (x["course"], x["race_no"])
)

print("================================")
print("開催日:", race_date)
print("取得レース数:", len(race_list))
print("ファイル名:", file_name)
print("================================")

for race in race_list:
    print(
        race["course"],
        race["race_no"],
        "R",
        race["race_id"]
    )


# ==========================================
# 共通関数
# ==========================================

def get_text(element):

    if element is None:
        return ""

    return element.get_text(" ", strip=True)


def get_race_name(soup):

    for selector in [".RaceName", ".RaceName span"]:

        element = soup.select_one(selector)

        if element:
            name = get_text(element)

            if name:
                return name

    title = get_text(soup.title)

    if title:

        name = title.split("|")[0].strip()
        name = name.replace("5走表示", "").strip()
        name = name.replace("出馬表", "").strip()

        if name:
            return name

    return "レース名不明"


def get_weight(text):

    match = re.search(r"(\d{3})kg", text)

    weight = match.group(1) if match else ""

    change_match = re.search(r"kg\s*\(([^)]+)\)", text)

    change = change_match.group(1) if change_match else ""

    return weight, change


def get_jockey(td):

    if td is None:
        return ""

    for a in td.find_all("a"):

        href = a.get("href", "")

        if "jockey" in href:

            name = get_text(a)

            if name:
                return name

    text = get_text(td)

    match = re.search(r"([^\s]+)\s+\d{2}\.\d", text)

    return match.group(1) if match else ""


def get_distance(text):

    match = re.search(
        r"(芝|ダート|ダ|障)\s*(\d{3,4})",
        text
    )

    if not match:
        return ""

    surface = match.group(1)

    if surface == "ダート":
        surface = "ダ"

    return f"{surface}{match.group(2)}"


# ==========================================
# 過去4走取得
# ==========================================

def get_past_records(past_cells):

    records = []

    if not past_cells:
        return records

    items = []

    for cell in past_cells:

        data_items = cell.select(".Data_Item")

        if data_items:
            items.extend(data_items)

        elif cell.select_one(".Data01"):
            items.append(cell)

    unique_items = []
    seen = set()

    for item in items:

        item_text = get_text(item)

        if item_text not in seen:

            seen.add(item_text)
            unique_items.append(item)

    for item in unique_items:

        data01 = item.select_one(".Data01")

        venue = ""
        finish = ""

        if data01:

            spans = data01.find_all(
                "span",
                recursive=False
            )

            if spans:

                date_place = get_text(spans[0])

                date_place = re.sub(
                    r"^\d{4}\.\d{2}\.\d{2}\s*",
                    "",
                    date_place
                )

                venue = date_place.strip()

            finish_node = data01.select_one(".Num")

            if finish_node:
                finish = get_text(finish_node)

        race_name = get_text(
            item.select_one(".Data02")
        )

        distance_text = get_text(
            item.select_one(".Data05")
        )

        distance = get_distance(distance_text)

        last3f_text = get_text(
            item.select_one(".Data06")
        )

        last3f_match = re.search(
            r"\((\d{2}\.\d)\)",
            last3f_text
        )

        last3f = (
            last3f_match.group(1)
            if last3f_match
            else ""
        )

        race_id = ""
        for link in item.select("a[href]"):
            href = link.get("href", "")
            match = re.search(r"race_id=(\d{12})", href)
            if match:
                race_id = match.group(1)
                break

        if any([venue, race_name, finish, distance, last3f]):

            records.append({
                "場所": venue,
                "レース名": race_name,
                "距離": distance,
                "着順": finish,
                "上がり3F": last3f,
                "レースID": race_id,
                "上がり順位": None
            })

    return records[:4]


def get_result_last3f_map(race_id, cache):
    """過去レースの全出走馬の上がり3Fを取得する。"""

    if not race_id:
        return {}

    if race_id in cache:
        return cache[race_id]

    url = (
        "https://race.netkeiba.com/race/result.html"
        f"?race_id={race_id}"
    )

    try:
        response = session.get(url, timeout=30)
        response.raise_for_status()
        soup = BeautifulSoup(response.content, "html.parser")

        table = soup.select_one("table.RaceTable01")
        if table is None:
            table = soup.select_one("table")

        if table is None:
            cache[race_id] = {}
            return {}

        header_rows = table.select("tr")
        header_labels = []
        for header_row in header_rows:
            ths = header_row.find_all(["th", "td"], recursive=False)
            labels = [get_text(th) for th in ths]
            if any("上り" in label or "上がり" in label for label in labels):
                header_labels = labels
                break

        last3f_index = None
        for i, label in enumerate(header_labels):
            if "上り" in label or "上がり" in label:
                last3f_index = i
                break

        result_map = {}
        for tr in table.select("tr.HorseList"):
            tds = tr.find_all("td", recursive=False)
            if not tds:
                continue

            # 通常のJRA/Netkeiba結果表では「上り」列をヘッダーから特定。
            candidate = ""
            if last3f_index is not None and last3f_index < len(tds):
                candidate = get_text(tds[last3f_index])

            # ヘッダー構造が異なる場合は、行内の小数2桁タイムから候補を探す。
            if not re.search(r"^\d{2}\.\d$", candidate):
                for td in reversed(tds):
                    value = get_text(td)
                    if re.fullmatch(r"\d{2}\.\d", value):
                        candidate = value
                        break

            if re.fullmatch(r"\d{2}\.\d", candidate):
                result_map.setdefault(candidate, 0)
                result_map[candidate] += 1

        # 同タイムは同順位。順位は「それより速いタイムの数＋1」。
        times = sorted(float(value) for value in result_map)
        ranks = {}
        for value in result_map:
            numeric = float(value)
            ranks[value] = 1 + sum(1 for other in times if other < numeric)

        cache[race_id] = ranks
        return ranks

    except Exception as e:
        print(f"過去レース結果の取得失敗 {race_id}: {e}")
        cache[race_id] = {}
        return {}

    finally:
        time.sleep(HISTORY_REQUEST_INTERVAL)


# ==========================================
# 出馬表取得
# ==========================================

def get_race_data(race, history_result_cache):

    rid = race["race_id"]

    url = (
        "https://race.netkeiba.com/race/"
        f"shutuba_past.html?race_id={rid}"
    )

    response = session.get(url, timeout=30)
    response.raise_for_status()

    soup = BeautifulSoup(
        response.content,
        "html.parser"
    )

    race_name = get_race_name(soup)

    race_data_text = get_text(soup.select_one(".RaceData01"))
    current_distance_text = get_distance(race_data_text)
    current_surface_match = re.match(r"(芝|ダ|障)", current_distance_text)
    current_surface = current_surface_match.group(1) if current_surface_match else ""
    current_distance_match = re.search(r"(\d{3,4})", current_distance_text)
    current_distance = int(current_distance_match.group(1)) if current_distance_match else None

    table = soup.select_one("table.Shutuba_Table")

    if table is None:
        raise RuntimeError("出馬表テーブルが見つかりません")

    horse_rows = table.select("tr.HorseList")

    if not horse_rows:
        raise RuntimeError("出走馬データが見つかりません")

    headers = [
        "枠番", "馬番", "印", "馬名", "騎手", "斤量",
        "馬体重", "前走比", "父", "母", "母父"
    ]

    for i in range(1, 5):
        number = ["一", "二", "三", "四"][i - 1]
        headers.extend([
            f"{number}走前\nレース名",
            f"{number}走前\n場所",
            f"{number}走前\n距離",
            f"{number}走前\n着順",
            f"{number}走前\n上がり3F"
        ])

    rows = []
    horse_past_records = []

    for tr in horse_rows:

        tds = tr.find_all("td", recursive=False)
        if len(tds) < 5:
            continue

        frame = get_text(tds[0])
        horse_no = get_text(tds[1])

        horse_info = tr.select_one("td.Horse_Info")
        if horse_info is None:
            continue

        father = get_text(horse_info.select_one(".Horse01"))
        horse_name_element = horse_info.select_one(".Horse02 a")
        if horse_name_element is None:
            horse_name_element = horse_info.select_one(".Horse02")
        horse_name = get_text(horse_name_element)
        mother = get_text(horse_info.select_one(".Horse03"))
        mother_father = get_text(horse_info.select_one(".Horse04")).strip("()（） ")

        weight_text = get_text(horse_info.select_one(".Weight"))
        weight, weight_change = get_weight(weight_text)

        jockey_td = tr.select_one("td.Jockey")
        jockey = get_jockey(jockey_td)
        jockey_text = get_text(jockey_td)
        burden_match = re.search(r"(\d{2}\.\d)", jockey_text)
        burden = burden_match.group(1) if burden_match else ""

        past_records = get_past_records(tr.select("td.Past"))
        horse_past_records.append(past_records)

        row = [
            frame, horse_no, "", horse_name, jockey, burden,
            weight, weight_change, father, mother, mother_father
        ]

        for i in range(4):
            if i < len(past_records):
                past = past_records[i]
                row.extend([
                    past["レース名"], past["場所"], past["距離"],
                    past["着順"], past["上がり3F"]
                ])
            else:
                row.extend(["", "", "", "", ""])

        rows.append(row)

    if not rows:
        raise RuntimeError("出走馬データを整理できませんでした")

    # 各過去レースの全出走馬の上がり3Fを取得し、各馬の過去走順位を付与。
    past_rank_rows = []
    for records in horse_past_records:
        rank_row = []
        for past in records:
            race_id = past.get("レースID", "")
            rank_map = get_result_last3f_map(race_id, history_result_cache)
            rank_row.append(rank_map.get(past.get("上がり3F", "")))
        while len(rank_row) < 4:
            rank_row.append(None)
        past_rank_rows.append(rank_row[:4])

    race_info = {
        "surface": current_surface,
        "distance": current_distance,
        "distance_text": current_distance_text
    }

    return race_name, headers, rows, race_info, past_rank_rows


# ==========================================
# シート名整理
# ==========================================

def clean_sheet_name(name):

    name = re.sub(
        r'[\[\]:*?/\\]',
        '',
        str(name)
    )

    name = name.strip()

    return name[:100] if name else "レース名不明"


def make_unique_sheet_name(
    base_name,
    used_names,
    course,
    race_no
):

    base_name = clean_sheet_name(base_name)

    if base_name not in used_names:

        used_names.add(base_name)
        return base_name

    suffix = f"_{course}{race_no:02d}R"

    new_name = base_name[:100-len(suffix)] + suffix

    counter = 2

    while new_name in used_names:

        extra = f"_{counter}"

        new_name = (
            base_name[:100-len(suffix)-len(extra)]
            + suffix
            + extra
        )

        counter += 1

    used_names.add(new_name)

    return new_name


# ==========================================
# 過去走の着順セルの色付け
# ==========================================

def make_past_formats(rows):

    formats = []

    for row_index, row in enumerate(rows, start=3):

        for past_index in range(4):

            # 着順列：15、20、25、30列目
            col_index = 15 + past_index * 5

            finish = str(
                row[col_index - 1]
            ).strip()

            if finish == "1":

                color = {
                    "red": 1.0,
                    "green": 0.75,
                    "blue": 0.75
                }

            elif finish == "2":

                color = {
                    "red": 0.70,
                    "green": 0.85,
                    "blue": 1.0
                }

            elif finish == "3":

                color = {
                    "red": 0.72,
                    "green": 0.92,
                    "blue": 0.72
                }

            else:
                continue

            cell = rowcol_to_a1(
                row_index,
                col_index
            )

            formats.append({
                "range": cell,
                "format": {
                    "backgroundColor": color,
                    "horizontalAlignment": "CENTER",
                    "verticalAlignment": "MIDDLE"
                }
            })

    return formats


# ==========================================
# 過去4走の上がり3F順位を色付け
# ==========================================

def make_past_last3f_formats(past_rank_rows):

    rank_colors = {
        1: {"red": 1.0, "green": 0.93, "blue": 0.35},   # 黄色
        2: {"red": 0.48, "green": 0.72, "blue": 1.0},   # 青色
        3: {"red": 1.0, "green": 0.65, "blue": 0.30}  # 橙色
    }

    formats = []
    last3f_columns = [16, 21, 26, 31]

    for row_index, rank_row in enumerate(past_rank_rows, start=3):
        for past_index, rank in enumerate(rank_row):
            if rank not in rank_colors:
                continue

            formats.append({
                "range": rowcol_to_a1(row_index, last3f_columns[past_index]),
                "format": {
                    "backgroundColor": rank_colors[rank],
                    "textFormat": {"bold": True},
                    "horizontalAlignment": "CENTER",
                    "verticalAlignment": "MIDDLE"
                }
            })

    return formats


# ==========================================
# 枠番セルをJRAの枠色で塗り分け
# ==========================================

def make_frame_formats(rows):

    frame_colors = {
        "1": {
            "backgroundColor": {
                "red": 1.0,
                "green": 1.0,
                "blue": 1.0
            },
            "foregroundColor": {
                "red": 0.0,
                "green": 0.0,
                "blue": 0.0
            }
        },
        "2": {
            "backgroundColor": {
                "red": 0.15,
                "green": 0.15,
                "blue": 0.15
            },
            "foregroundColor": {
                "red": 1.0,
                "green": 1.0,
                "blue": 1.0
            }
        },
        "3": {
            "backgroundColor": {
                "red": 0.85,
                "green": 0.10,
                "blue": 0.12
            },
            "foregroundColor": {
                "red": 1.0,
                "green": 1.0,
                "blue": 1.0
            }
        },
        "4": {
            "backgroundColor": {
                "red": 0.15,
                "green": 0.38,
                "blue": 0.75
            },
            "foregroundColor": {
                "red": 1.0,
                "green": 1.0,
                "blue": 1.0
            }
        },
        "5": {
            "backgroundColor": {
                "red": 1.0,
                "green": 0.85,
                "blue": 0.10
            },
            "foregroundColor": {
                "red": 0.0,
                "green": 0.0,
                "blue": 0.0
            }
        },
        "6": {
            "backgroundColor": {
                "red": 0.10,
                "green": 0.55,
                "blue": 0.25
            },
            "foregroundColor": {
                "red": 1.0,
                "green": 1.0,
                "blue": 1.0
            }
        },
        "7": {
            "backgroundColor": {
                "red": 1.0,
                "green": 0.50,
                "blue": 0.08
            },
            "foregroundColor": {
                "red": 0.0,
                "green": 0.0,
                "blue": 0.0
            }
        },
        "8": {
            "backgroundColor": {
                "red": 0.92,
                "green": 0.48,
                "blue": 0.68
            },
            "foregroundColor": {
                "red": 0.0,
                "green": 0.0,
                "blue": 0.0
            }
        }
    }

    formats = []

    for row_index, row in enumerate(rows, start=3):

        frame = str(row[0]).strip()

        if frame not in frame_colors:
            continue

        formats.append({
            "range": f"A{row_index}",
            "format": {
                "backgroundColor": frame_colors[frame]["backgroundColor"],
                "textFormat": {
                    "bold": True,
                    "foregroundColor": frame_colors[frame]["foregroundColor"]
                },
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE"
            }
        })

    return formats


# ==========================================
# コース・距離比較表を作成
# ==========================================

def build_comparison_table(rows, race_course, race_info):
    """過去4走のうち、今回と同距離で走った最速の上がり3Fを比較表に表示する。"""

    # A：印、B:D：馬名、E：前走コース一致、F/G：距離変化、
    # H:I：過去4走の同距離での最速上がり3F、J:R：メモ欄
    headers = [
        "印", "馬名", "", "", "前走コース一致",
        "距離延長", "距離短縮", "過去走同距離\n上がり3F", "", "メモ"
    ] + [""] * 8

    output_rows = []
    selected_times = []
    current_surface = race_info.get("surface", "")
    current_distance = race_info.get("distance")

    for row in rows:
        mark = row[2]
        horse_name = row[3]

        # 前走のみを使うコース一致・距離延長／短縮の判定
        first_base = 11
        past_venue = str(row[first_base + 1]).strip()
        first_distance_text = str(row[first_base + 2]).strip()
        first_surface_match = re.match(r"(芝|ダ|障)", first_distance_text)
        first_surface = first_surface_match.group(1) if first_surface_match else ""
        first_distance_match = re.search(r"(\d{3,4})", first_distance_text)
        first_distance = int(first_distance_match.group(1)) if first_distance_match else None

        same_course = (
            bool(race_course)
            and past_venue == race_course
            and bool(current_surface)
            and first_surface == current_surface
        )

        extension = (
            current_distance is not None
            and first_distance is not None
            and current_distance > first_distance
        )
        shortening = (
            current_distance is not None
            and first_distance is not None
            and current_distance < first_distance
        )

        # 過去4走から今回と同じ距離の上がり3Fを集め、最も速いタイムを選ぶ。
        matching_times = []
        if current_distance is not None:
            for past_index in range(4):
                base = 11 + past_index * 5
                distance_text = str(row[base + 2]).strip()
                distance_match = re.search(r"(\d{3,4})", distance_text)
                past_distance = int(distance_match.group(1)) if distance_match else None
                last3f_text = str(row[base + 4]).strip()

                if past_distance != current_distance:
                    continue

                time_match = re.search(r"(\d{2}\.\d)", last3f_text)
                if time_match:
                    time_value = time_match.group(1)
                    matching_times.append((float(time_value), time_value))

        fastest_time = min(matching_times, key=lambda item: item[0])[1] if matching_times else ""
        selected_times.append(fastest_time)

        # 18列分。H:Iは上がり3F、J:Rはメモ欄として後で結合する。
        output_rows.append([
            mark,
            horse_name,
            "",
            "",
            "✓" if same_course else "",
            "✓" if extension else "",
            "✓" if shortening else "",
            fastest_time,
            "",
            ""
        ] + [""] * 8)

    return headers, output_rows, selected_times


def make_comparison_last3f_formats(selected_times, comparison_start_row):
    """同距離での最速上がり3Fを、今回の出走馬間で速い順に色付けする。"""

    rank_colors = {
        1: {"red": 1.0, "green": 0.93, "blue": 0.35},  # 黄色：最速
        2: {"red": 0.48, "green": 0.72, "blue": 1.0},  # 青色：2位
        3: {"red": 1.0, "green": 0.65, "blue": 0.30}   # 橙色：3位
    }

    valid_values = sorted({float(value) for value in selected_times if value})
    ranks = {
        value: 1 + sum(1 for other in valid_values if other < value)
        for value in valid_values
    }

    formats = []
    # 比較表のデータ行は、見出し行の次の行から始まる。
    # H:Iは結合セルなので、左上のH列に色を付ける。
    for row_index, time_text in enumerate(selected_times, start=comparison_start_row + 1):
        if not time_text:
            continue

        rank = ranks.get(float(time_text))
        if rank not in rank_colors:
            continue

        formats.append({
            "range": f"H{row_index}",
            "format": {
                "backgroundColor": rank_colors[rank],
                "textFormat": {"bold": True},
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE"
            }
        })

    return formats


def format_comparison_table(worksheet, start_row, end_row, end_col):
    """比較表の馬名・上がり3F・メモ欄をセル結合して見やすくする。"""

    run_with_retry(
        worksheet.format,
        f"A{start_row}:R{start_row}",
        {
            "backgroundColor": {"red": 0.20, "green": 0.30, "blue": 0.45},
            "textFormat": {"bold": True, "foregroundColor": {"red": 1, "green": 1, "blue": 1}},
            "horizontalAlignment": "CENTER",
            "verticalAlignment": "MIDDLE",
            "wrapStrategy": "WRAP"
        }
    )

    if end_row > start_row:
        run_with_retry(
            worksheet.format,
            f"A{start_row + 1}:R{end_row}",
            {
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "wrapStrategy": "WRAP"
            }
        )
        run_with_retry(
            worksheet.format,
            f"B{start_row + 1}:D{end_row}",
            {
                "textFormat": {"bold": True, "fontSize": 12},
                "horizontalAlignment": "LEFT",
                "verticalAlignment": "MIDDLE",
                "wrapStrategy": "WRAP"
            }
        )
        run_with_retry(
            worksheet.format,
            f"J{start_row + 1}:R{end_row}",
            {
                "horizontalAlignment": "LEFT",
                "verticalAlignment": "MIDDLE",
                "wrapStrategy": "WRAP"
            }
        )

    merge_requests = []
    for row_num in range(start_row, end_row + 1):
        # B:D：馬名
        merge_ranges = [
            (1, 4),   # B:D
            (7, 9),   # H:I：上がり3F見出し・タイム
            (9, 18)   # J:R：メモ
        ]
        for start_col, end_col_index in merge_ranges:
            merge_requests.append({
                "mergeCells": {
                    "range": {
                        "sheetId": worksheet.id,
                        "startRowIndex": row_num - 1,
                        "endRowIndex": row_num,
                        "startColumnIndex": start_col,
                        "endColumnIndex": end_col_index
                    },
                    "mergeType": "MERGE_ALL"
                }
            })

    if merge_requests:
        run_with_retry(
            worksheet.spreadsheet.batch_update,
            {"requests": merge_requests}
        )

    height_requests = [
        {
            "updateDimensionProperties": {
                "range": {
                    "sheetId": worksheet.id,
                    "dimension": "ROWS",
                    "startIndex": start_row - 1,
                    "endIndex": start_row
                },
                "properties": {"pixelSize": 58},
                "fields": "pixelSize"
            }
        }
    ]

    if end_row > start_row:
        height_requests.append({
            "updateDimensionProperties": {
                "range": {
                    "sheetId": worksheet.id,
                    "dimension": "ROWS",
                    "startIndex": start_row,
                    "endIndex": end_row
                },
                "properties": {"pixelSize": 34},
                "fields": "pixelSize"
            }
        })

    run_with_retry(
        worksheet.spreadsheet.batch_update,
        {"requests": height_requests}
    )


# ==========================================
# 列幅・文字折り返し・行高さを設定
# ==========================================

def set_compact_layout(worksheet, last_row):

    column_widths = [
        35,   # A：枠番
        40,   # B：馬番
        40,   # C：印
        120,  # D：馬名
        75,   # E：騎手
        45,   # F：斤量
        55,   # G：馬体重
        45,   # H：前走比
        75,   # I：父
        75,   # J：母
        75    # K：母父
    ]

    for _ in range(4):
        column_widths.extend([
            110,  # レース名
            50,   # 場所
            50,   # 距離
            45,   # 着順
            60    # 上がり3F
        ])

    requests_body = []

    # 各列の幅を設定
    for index, width in enumerate(column_widths):

        requests_body.append({
            "updateDimensionProperties": {
                "range": {
                    "sheetId": worksheet.id,
                    "dimension": "COLUMNS",
                    "startIndex": index,
                    "endIndex": index + 1
                },
                "properties": {
                    "pixelSize": width
                },
                "fields": "pixelSize"
            }
        })

    # レース情報行の高さ
    requests_body.append({
        "updateDimensionProperties": {
            "range": {
                "sheetId": worksheet.id,
                "dimension": "ROWS",
                "startIndex": 0,
                "endIndex": 1
            },
            "properties": {
                "pixelSize": 42
            },
            "fields": "pixelSize"
        }
    })

    # 列見出し行の高さを十分に確保（2行表示の見出しも切れにくくする）
    requests_body.append({
        "updateDimensionProperties": {
            "range": {
                "sheetId": worksheet.id,
                "dimension": "ROWS",
                "startIndex": 1,
                "endIndex": 2
            },
            "properties": {
                "pixelSize": 85
            },
            "fields": "pixelSize"
        }
    })

    run_with_retry(
        worksheet.spreadsheet.batch_update,
        {"requests": requests_body}
    )

    last_col_letter = rowcol_to_a1(
        1,
        len(column_widths)
    ).replace("1", "")

    # データ部分の文字を折り返して表示
    if last_row >= 3:
        run_with_retry(
            worksheet.format,
            f"A3:{last_col_letter}{last_row}",
            {
                "wrapStrategy": "WRAP",
                "verticalAlignment": "MIDDLE",
                "horizontalAlignment": "CENTER"
            }
        )

        # データ行の高さを自動調整
        run_with_retry(
            worksheet.spreadsheet.batch_update,
            {
                "requests": [{
                    "autoResizeDimensions": {
                        "dimensions": {
                            "sheetId": worksheet.id,
                            "dimension": "ROWS",
                            "startIndex": 2,
                            "endIndex": last_row
                        }
                    }
                }]
            }
        )


# ==========================================
# Googleスプレッドシート作成
# ==========================================

spreadsheet = run_with_retry(
    gc.create,
    file_name
)

print("スプレッドシート作成成功")
print("ファイル名:", file_name)
print("URL:", spreadsheet.url)

mark_sync_status = "未設定"
mark_sync_error = ""
try:
    mark_sync_script_id = install_mark_sync_script(spreadsheet)
    mark_sync_status = "自動設定成功"
    print("印の双方向連動：自動設定成功")
    print("Apps Script ID:", mark_sync_script_id)
except Exception as e:
    mark_sync_status = "自動設定失敗"
    mark_sync_error = str(e)
    print("警告：印の双方向連動を自動設定できませんでした。")
    print("原因:", mark_sync_error)
    print("Apps Script APIの有効化とOAuth再認証が必要な場合があります。")

summary_ws = spreadsheet.sheet1

run_with_retry(
    summary_ws.update,
    values=[[
        "競馬場",
        "レース番号",
        "レース名",
        "結果",
        "出走頭数"
    ]],
    range_name="A1"
)

run_with_retry(
    summary_ws.format,
    "A1:E1",
    {
        "backgroundColor": {
            "red": 0.20,
            "green": 0.30,
            "blue": 0.45
        },
        "textFormat": {
            "bold": True,
            "foregroundColor": {
                "red": 1,
                "green": 1,
                "blue": 1
            }
        }
    }
)

run_with_retry(
    summary_ws.freeze,
    rows=1
)

used_names = {"一覧"}

summary_rows = []

success_count = 0
failure_count = 0
total_horses = 0

failed_races = []
history_result_cache = {}


# ==========================================
# 全レース処理
# ==========================================

for index, race in enumerate(race_list, start=1):

    course = race["course"]
    race_no = race["race_no"]
    rid = race["race_id"]

    print(
        f"\n[{index}/{len(race_list)}] "
        f"{course}{race_no}R 取得中..."
    )

    try:

        race_name, headers, rows, race_info, past_rank_rows = get_race_data(
            race,
            history_result_cache
        )

        sheet_name = make_unique_sheet_name(
            race_name,
            used_names,
            course,
            race_no
        )

        worksheet = run_with_retry(
            spreadsheet.add_worksheet,
            title=sheet_name,
            rows=max(100, len(rows) + 12),
            cols=max(len(headers) + 5, 18)
        )

        # 1行目に開催日・競馬場・レース番号・レース名を表示
        display_date = datetime.strptime(
            race_date,
            "%Y%m%d"
        ).strftime("%Y年%m月%d日")

        # 出走するレースのコース（芝・ダート・障害）と距離を表示
        distance_value = race_info.get("distance_text", "")
        distance_match = re.match(r"(芝|ダ|障)(\d{3,4})$", distance_value)
        if distance_match:
            surface_label = {
                "芝": "芝",
                "ダ": "ダート",
                "障": "障害"
            }[distance_match.group(1)]
            course_distance_text = (
                f"{surface_label}{distance_match.group(2)}m"
            )
        else:
            course_distance_text = "コース情報不明"

        race_title = (
            f"{display_date}｜{course} {race_no}R｜{race_name}"
            f"｜{course_distance_text}"
        )

        last_col_letter = rowcol_to_a1(
            1,
            len(headers)
        ).replace("1", "")

        run_with_retry(
            worksheet.merge_cells,
            f"A1:{last_col_letter}1"
        )

        run_with_retry(
            worksheet.update,
            values=[[race_title]],
            range_name="A1"
        )

        run_with_retry(
            worksheet.format,
            f"A1:{last_col_letter}1",
            {
                "backgroundColor": {
                    "red": 0.12,
                    "green": 0.22,
                    "blue": 0.38
                },
                "textFormat": {
                    "bold": True,
                    "fontSize": 14,
                    "foregroundColor": {
                        "red": 1,
                        "green": 1,
                        "blue": 1
                    }
                },
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "wrapStrategy": "WRAP"
            }
        )

        # 2行目に列見出しを書き込む
        run_with_retry(
            worksheet.update,
            values=[headers],
            range_name="A2"
        )

        # 3行目以降に出馬表データを書き込む
        run_with_retry(
            worksheet.update,
            values=rows,
            range_name="A3"
        )

        last_row = len(rows) + 2

        # 印のプルダウン
        if last_row >= 3:

            run_with_retry(
                worksheet.add_validation,
                f"C3:C{last_row}",
                ValidationConditionType.one_of_list,
                MARKS,
                strict=True,
                showCustomUi=True
            )

        # 列見出しの装飾
        run_with_retry(
            worksheet.format,
            f"A2:{last_col_letter}2",
            {
                "backgroundColor": {
                    "red": 0.20,
                    "green": 0.30,
                    "blue": 0.45
                },
                "textFormat": {
                    "bold": True,
                    "foregroundColor": {
                        "red": 1,
                        "green": 1,
                        "blue": 1
                    }
                },
                "horizontalAlignment": "CENTER",
                "verticalAlignment": "MIDDLE",
                "wrapStrategy": "WRAP"
            }
        )

        # レース情報と列見出しの2行を固定
        run_with_retry(
            worksheet.freeze,
            rows=2
        )

        # 列幅・文字折り返し・行の高さを設定
        set_compact_layout(
            worksheet,
            last_row
        )

        # 枠番セルをJRAの枠色で塗り分け
        frame_formats = make_frame_formats(rows)

        if frame_formats:
            run_with_retry(
                worksheet.batch_format,
                frame_formats
            )

        # 過去走の着順セル色付け
        past_formats = make_past_formats(rows)

        if past_formats:
            run_with_retry(
                worksheet.batch_format,
                past_formats
            )

        # 過去4走の上がり3Fを、そのレース全体の順位で色付け
        past_last3f_formats = make_past_last3f_formats(past_rank_rows)
        if past_last3f_formats:
            run_with_retry(
                worksheet.batch_format,
                past_last3f_formats
            )

        # シート下部にコース・距離比較表を追加
        comparison_headers, comparison_rows, comparison_last3f_times = build_comparison_table(
            rows,
            course,
            race_info
        )
        comparison_start_row = last_row + 3
        comparison_end_row = comparison_start_row + len(comparison_rows)

        run_with_retry(
            worksheet.update,
            values=[comparison_headers] + comparison_rows,
            range_name=f"A{comparison_start_row}"
        )

        # 比較表側の印にも、上部と同じ選択肢を設定
        if comparison_end_row > comparison_start_row:
            run_with_retry(
                worksheet.add_validation,
                f"A{comparison_start_row + 1}:A{comparison_end_row}",
                ValidationConditionType.one_of_list,
                MARKS,
                strict=True,
                showCustomUi=True
            )

        format_comparison_table(
            worksheet,
            comparison_start_row,
            comparison_end_row,
            len(comparison_headers)
        )

        # 同距離での最速上がり3Fを、出走馬間のタイム順位で色付け
        comparison_last3f_formats = make_comparison_last3f_formats(
            comparison_last3f_times,
            comparison_start_row
        )
        if comparison_last3f_formats:
            run_with_retry(
                worksheet.batch_format,
                comparison_last3f_formats
            )

        # 上がり3Fの色分け凡例
        legend_row = comparison_end_row + 2
        run_with_retry(
            worksheet.update,
            values=[[
                "過去4走の同距離での最速上がり3F：黄色＝最速／青色＝2位／橙色＝3位（同タイムは同順位）"
            ]],
            range_name=f"A{legend_row}"
        )
        run_with_retry(
            worksheet.merge_cells,
            f"A{legend_row}:R{legend_row}"
        )
        run_with_retry(
            worksheet.format,
            f"A{legend_row}:R{legend_row}",
            {
                "textFormat": {"bold": True},
                "horizontalAlignment": "LEFT",
                "verticalAlignment": "MIDDLE"
            }
        )

        success_count += 1
        total_horses += len(rows)

        summary_rows.append([
            course,
            f"{race_no}R",
            race_name,
            "成功",
            len(rows)
        ])

        past_count = sum(
            1
            for r in rows
            for i in range(4)
            if r[11 + i * 5]
        )

        print(
            f"成功：{sheet_name} "
            f"出走馬数 {len(rows)} "
            f"過去走取得数 {past_count}"
        )

    except Exception as e:

        failure_count += 1

        failed_races.append({
            "race_id": rid,
            "course": course,
            "race_no": race_no,
            "error": str(e)
        })

        summary_rows.append([
            course,
            f"{race_no}R",
            "",
            "失敗",
            0
        ])

        print(f"失敗：{course}{race_no}R")
        print("原因:", str(e))

    # 次のレースまで待機
    if index < len(race_list):
        time.sleep(REQUEST_INTERVAL)


# ==========================================
# 一覧シート更新
# ==========================================

if summary_rows:

    run_with_retry(
        summary_ws.update,
        values=summary_rows,
        range_name="A2"
    )

run_with_retry(
    summary_ws.freeze,
    rows=1
)


# ==========================================
# 最終結果
# ==========================================

print("\n")
print("================================")
print("全レース取得終了")
print("================================")

print("開催日:", race_date)
print("対象レース:", len(race_list))
print("成功:", success_count)
print("失敗:", failure_count)
print("出走馬数:", total_horses)

print("ファイル名:", file_name)
print("スプレッドシートURL:")
print(spreadsheet.url)
print("印の双方向連動:", mark_sync_status)
if mark_sync_error:
    print("連動設定エラー:", mark_sync_error)

if failed_races:

    print("\n失敗レース一覧")

    for item in failed_races:

        print(
            item["course"],
            item["race_no"],
            "R",
            item["error"]
        )

print("================================")

# 失敗があればログ上でも異常終了にする
if failure_count > 0:
    raise RuntimeError(
        f"{failure_count}レースの取得に失敗しました。"
        "ログを確認してください。"
    )
