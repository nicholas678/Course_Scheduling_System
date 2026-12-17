"""課表匯出:把已發布課表攤成格線,產生 Excel / PDF(HTML)/PNG(M5-1)。

三種對象(班級 / 教師 / 場地)共用同一個格線模型 `Grid`,再交給各格式的渲染器,
確保三種格式與畫面課表內容一致(驗收①)。資料來源一律是**已發布**課表(D4 快照)。

- Excel 由 openpyxl 產生,可在 api 同步跑(輕量)。
- PDF 需 WeasyPrint(系統依賴+中文字型只在 worker),故 PDF/PNG 走 worker 背景渲染;
  本模組只負責產出 HTML,實際 write_pdf 在 `app.workers.export_job`。
"""

import csv
import io
import re
import os
import zipfile
from dataclasses import dataclass, field, replace
from datetime import date

from sqlalchemy import select
from sqlalchemy.orm import Session

from app.core.week_parity import PARITY_SHORT
from app.models.assignment import SchedulingUnitType
from app.models.basedata import ClassUnit, Room, Teacher
from app.models.period import Period, PeriodTable, PeriodType
from app.models.semester import Semester
from app.models.timetable import ScheduleEntry, Timetable, TimetableStatus
from app.services import patrol_sheets
from app.services import period_tables as pt_service
from app.services import settings as app_settings

_WEEKDAYS = ["週一", "週二", "週三", "週四", "週五", "週六", "週日"]

# ── [本地修補] 外教合教注入 ───────────────────────────────────
# assign_net_teachers.py 喺已發佈課表之上衍生外教合教安排,寫出
# 「外教合教安排.csv」(班別/外教/星期/節次(period_no)/該班英文老師)。
# 匯出時如果搵到呢份 CSV,就將外教標示注入課表:
#   班級課表(包括全校課表總表入面每班嗰頁,經 school_grids 行 class_grid):
#     合教嗰節英文堂加一行「+Mr Newman」;
#   英文老師課表:合教嗰格加一行「+Mr Newman」;
#   外教課表:Mr Newman/Miss Candy 各自一張表,格入面寫英文/班別/英文老師名。
# 合教併班(2026-12-11 用戶決定):宿主班有小班(3D/3Dsc、4C/4Csc、
# 5B/5Bsc、6E/6Esc,一般以班名+「sc」推導)嗰陣,合教嗰節小班學生
# 併入大班一齊上全英堂——系統改唔到單一節次,匯出層處理:小班格寫
# 「英文/併入大班全英堂」、小班英文老師嗰節空格(空堂)、空堂表計
# 小班老師空堂;宿主班格不變。冇 CSV 就照舊大小班分開上。
# 外教已改名(2026-12-11):Mr Newman(20 班)/Miss Candy(10 班)。系統入面
# 教師紀錄未重新匯入之前可能仲係舊名「外教一/外教二」,注入時新舊名都認。
# CSV 路徑:環境變數 NET_CSV_PATH 優先;否則依次搵本檔案同一目錄、
# 目前工作目錄、/app。搵唔到或者讀唔到就照舊匯出,唔會報錯。
# 注意:課表重新排過/重新發佈之後,要重新行 assign_net_teachers.py
# 更新 CSV,唔係啲標示會對唔返新時段(對唔上英文堂嘅行會自動略過)。
#
# [本地修補] 原生全英授課模式:系統入面直接有科目「全英授課」嘅配課
# 嗰陣,外教安排已經喺 entry 本身,唔再靠 CSV 注入——只要有任何一筆
# 全英授課 entry,就成份 NET CSV 跳過(班級/教師/任教總表/合教併班
# 豁免全部唔注入),舊 CSV 留喺度都唔會重複標示或者將小班格寫返做
# 「英文」。冇全英授課 entry 先行返上面嘅舊 CSV 注入。
# 原生模型:非小班班別嗰筆 teachers = 宿主班英文老師 + NET;
# 有小班嘅宿主班係跑班群組同一時段兩筆——宿主筆 teachers 淨係宿主班
# 英文老師,小班筆 teachers 淨係 NET,兩筆都冇綁小班教室(唔可以再
# 靠房名分大小班,要靠老師係咪 NET 分)。顯示:
#   宿主/非小班班格:全英授課 / 宿主老師 / +NET名;
#   小班格:全英授課 / 併入大班全英堂(唔顯示任何老師);
#   宿主英文老師格:全英授課 / 宿主班 / +NET名;
#   NET 格:全英授課 / 宿主班 / 宿主老師名;
#   小班英文老師冇全英 entry,嗰節自然空堂(教師表空格、空堂表列空)。
NET_CSV_NAME = "外教合教安排.csv"
_NATIVE_NET_SUBJECT = "全英授課"
_MERGED_NET_LABEL = "併入大班全英堂"
_NET_NAMES = {"Mr Newman", "Miss Candy", "外教一", "外教二"}


def _is_native_net_subject(subject: str) -> bool:
    """原生全英授課科目:科目名恰好係「全英授課」(唔係英文/全英變體)。"""
    return (subject or "").strip() == _NATIVE_NET_SUBJECT


def _has_native_net(entries) -> bool:
    """有任何一筆全英授課 entry 就係原生模式,NET CSV 成份跳過。"""
    return any(_is_native_net_subject(e.subject) for e in entries)


def _pub_native_net(pub) -> bool:
    """呢份已發佈課表係咪原生全英模式(注入點 guard 用,唔淨靠
    _Published 清空 net_rows,舊 CSV 點都入唔到嚟)。"""
    return getattr(pub, "native_net", None) or _has_native_net(pub.entries)
_NET_ALIASES = {"Mr Newman": "外教一", "Miss Candy": "外教二",
                "外教一": "Mr Newman", "外教二": "Miss Candy"}
_NET_WEEKDAYS = {"星期一": 1, "星期二": 2, "星期三": 3, "星期四": 4, "星期五": 5,
                 "週一": 1, "週二": 2, "週三": 3, "週四": 4, "週五": 5}


def _net_csv_candidates() -> list[str]:
    paths = []
    env = os.environ.get("NET_CSV_PATH")
    if env:
        paths.append(env)
    paths.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), NET_CSV_NAME))
    paths.append(os.path.join(os.getcwd(), NET_CSV_NAME))
    paths.append(os.path.join("/app", NET_CSV_NAME))
    return paths


def _load_net_rows() -> list[dict]:
    """讀外教合教安排 CSV;冇檔/格式唔啱就回傳空清單(匯出照舊)。
    第一份有資料行嘅 CSV 先算數:空檔/舊檔唔好遮住後面正確嗰份。
    欄名容忍變體(外教/外教老師、該班英文老師/英文老師),星期容忍
    「星期三/週三/3」寫法。"""
    for path in _net_csv_candidates():
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                rows = []
                for r in csv.DictReader(f):
                    def col(*names):
                        for k, v in r.items():
                            if k and k.strip() in names:
                                return (v or "").strip()
                        return ""
                    period = next((v for k, v in r.items()
                                   if k and k.strip().startswith("節次")), None)
                    wd_raw = col("星期", "weekday")
                    wd = _NET_WEEKDAYS.get(wd_raw)
                    if wd is None and wd_raw.isdigit() and 1 <= int(wd_raw) <= 5:
                        wd = int(wd_raw)
                    try:
                        pno = int(str(period).strip())
                    except (TypeError, ValueError):
                        continue
                    cls, net = col("班別", "班級"), col("外教", "外教老師", "NET")
                    if not wd or not cls or not net:
                        continue
                    rows.append({
                        "cls": cls, "net": net, "weekday": wd,
                        "period_no": pno,
                        "teacher": col("該班英文老師", "英文老師", "教師"),
                    })
                if rows:
                    return rows
        except OSError:
            continue
    return []


# ── [本地修補] 當值注入 ───────────────────────────────────────
# generate_duty.py 喺已發佈課表之上生成當值表,寫出「當值安排.csv」
# (教師/星期/時段/崗位/時間)。匯出教師課表時如果搵到呢份 CSV,
# 就將當值標示注入非正課行(跟學校印製教師課表格式):
#   早上專行「7:40–8:00 / 值一」、小息一「小息一 值A二」、小息二「小息二 值B五」、
#   午膳行「上值二 午息」/「下值三 午息」、放學行「放學 2/F 家長隊」。
# 班級課表唔注入。CSV 路徑:環境變數 DUTY_CSV_PATH 優先;否則依次搵
# 本檔案同一目錄、目前工作目錄、/app。搵唔到就照舊匯出,唔會報錯。
# 注意:課表重新排過/重新發佈之後,要重新行 generate_duty.py 更新 CSV。
#
# [本地修補] 早上專行 + 支援輔導課注入(2026-12-11):
# 教師課表喺早會行上面加多一行「早上」(跟學校印製教師課表:早上當值同
# 早上支援輔導課共用同一行,一格只放一樣——當值寫時間+崗位,支援寫
# 時間+級別類型+房間,如「7:45–8:20 / P2英輔 (406)」)。支援安排由
# generate_duty.py 一併生成「支援課安排.csv」(教師/星期/類型/級別/時間/房間),
# 路徑搵法同當值 CSV(環境變數 SUPPORT_CSV_PATH 優先)。
# 早上行一律存在(冇 CSV 就空格),保持每張教師表格式一致;班級表唔加。
DUTY_CSV_NAME = "當值安排.csv"
_DUTY_KINDS = {"早上", "小息一", "小息二", "午膳上值", "午膳下值", "放學"}


def _duty_csv_candidates() -> list[str]:
    paths = []
    env = os.environ.get("DUTY_CSV_PATH")
    if env:
        paths.append(env)
    paths.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), DUTY_CSV_NAME))
    paths.append(os.path.join(os.getcwd(), DUTY_CSV_NAME))
    paths.append(os.path.join("/app", DUTY_CSV_NAME))
    return paths


def _load_duty_rows() -> list[dict]:
    """讀當值安排 CSV;冇檔/格式唔啱就回傳空清單(匯出照舊)。"""
    for path in _duty_csv_candidates():
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                rows = []
                for r in csv.DictReader(f):
                    wd = _NET_WEEKDAYS.get((r.get("星期") or "").strip())
                    kind = (r.get("時段") or "").strip()
                    if not wd or kind not in _DUTY_KINDS \
                            or not (r.get("教師") or "").strip() \
                            or not (r.get("崗位") or "").strip():
                        continue
                    rows.append({
                        "teacher": r["教師"].strip(),
                        "weekday": wd,
                        "kind": kind,
                        "post": r["崗位"].strip(),
                        "time": (r.get("時間") or "").strip(),
                    })
                return rows
        except OSError:
            continue
    return []


SUPPORT_CSV_NAME = "支援課安排.csv"
_SUPPORT_TYPES = {"中讀", "英讀", "中輔", "英輔", "數輔"}


def _support_csv_candidates() -> list[str]:
    paths = []
    env = os.environ.get("SUPPORT_CSV_PATH")
    if env:
        paths.append(env)
    paths.append(os.path.join(os.path.dirname(os.path.abspath(__file__)), SUPPORT_CSV_NAME))
    paths.append(os.path.join(os.getcwd(), SUPPORT_CSV_NAME))
    paths.append(os.path.join("/app", SUPPORT_CSV_NAME))
    return paths


def _load_support_rows() -> list[dict]:
    """讀支援課安排 CSV;冇檔/格式唔啱就回傳空清單(匯出照舊,早上行留空)。"""
    for path in _support_csv_candidates():
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                rows = []
                for r in csv.DictReader(f):
                    wd = _NET_WEEKDAYS.get((r.get("星期") or "").strip())
                    stype = (r.get("類型") or "").strip()
                    if not wd or stype not in _SUPPORT_TYPES \
                            or not (r.get("教師") or "").strip():
                        continue
                    rows.append({
                        "teacher": r["教師"].strip(),
                        "weekday": wd,
                        "type": stype,
                        "grade": (r.get("級別") or "").strip(),
                        "time": (r.get("時間") or "").strip(),
                        "room": (r.get("房間") or "").strip(),
                    })
                return rows
        except OSError:
            continue
    return []


class ExportError(Exception):
    """匯出前置條件不成立(呼叫端轉為 4xx)。"""


# ── 格線模型 ────────────────────────────────────────────────
@dataclass(frozen=True, slots=True)
class Cell:
    """一節一格。連堂的每一節各自一格、內容相同(v1.9.1):

    先前連堂合併成一格,Excel 的合併儲存格不會撐高列高,每張課表印出來長短不一;
    組長希望一節一節列出來。
    """
    lines: tuple[str, ...] = ()   # 科目 / 教師或班級 / 教室(逐行)


@dataclass
class Row:
    period_no: int
    label: str
    is_regular: bool
    time: str = ""                # 「08:30–09:10」;節次表沒填時間就空白(v1.9.1 印在節次下面)
    cells: list[Cell] = field(default_factory=list)  # 長度 = num_weekdays
    wed_no: str = ""              # [本地修補 v2] 星期三自己的節次編號(冇就留空)
    wed_time: str = ""            # [本地修補 v2] 星期三嗰格自己的時間(冇就留空)
    height_pt: float | None = None  # [本地修補] 指定列高(點);早上專行時間兩行要高啲


@dataclass
class Grid:
    title: str
    num_weekdays: int
    rows: list[Row] = field(default_factory=list)
    class_label: str = ""      # [本地修補 v2] 班別(如 1A):班級課表表頭用
    homeroom_name: str = ""    # [本地修補 v2] 班主任姓名:班級課表表頭用

    @property
    def weekday_names(self) -> list[str]:
        return _WEEKDAYS[: self.num_weekdays]


@dataclass(frozen=True, slots=True)
class Meta:
    school_name: str
    semester_label: str
    timetable_name: str
    printed_on: date


@dataclass
class _RawSheet:
    """[本地修補] 全校總覽表(任教總表/空堂表):版式同逐班/逐師 Grid
    唔同(欄係班別或者一欄名單),用原始列直接渲染 Excel。"""
    title: str
    subtitle: str
    rows: list[list[str]] = field(default_factory=list)
    widths: list[float] = field(default_factory=list)
    section_rows: set[int] = field(default_factory=set)   # 0-based:星期分段行
    header_rows: set[int] = field(default_factory=set)    # 0-based:欄名行
    freeze: str = "C3"
    landscape: bool = True


@dataclass(frozen=True, slots=True)
class _EntryView:
    weekday: int
    period_no: int
    span: int
    subject: str
    teachers: str
    classes: str
    room: str
    teacher_ids: frozenset[int]
    class_ids: frozenset[int]
    room_id: int | None
    table_id: int | None = None   # 這一格所屬的節次表(取第一個班級的)
    week_parity: str | None = None  # 單雙週(v1.3.0):odd / even;None = 每週
    unit_id: int | None = None      # 排課單位(跑班群組的各組課共用同一個)
    unit_type: str = ""
    unit_name: str = ""
    assignment_id: int = 0          # 配課 id:跑班各組照配課頁的順序(建立的先後)排列(v1.7.2)


class _Published:
    """一份已發布課表的匯出來源:格位、節次表、對象清單一次撈齊。"""

    def __init__(self, db: Session, semester_id: int) -> None:
        self.db = db
        semester = db.get(Semester, semester_id)
        if semester is None:
            raise ExportError("找不到學段")
        timetable = db.scalar(
            select(Timetable).where(
                Timetable.semester_id == semester_id,
                Timetable.status == TimetableStatus.published.value,
            )
        )
        if timetable is None:
            raise ExportError("此學段尚無已發布的課表")
        self.semester: Semester = semester
        self.timetable: Timetable = timetable
        self.entries = [
            _view(e)
            for e in db.scalars(
                select(ScheduleEntry).where(ScheduleEntry.timetable_id == self.timetable.id)
            )
        ]
        self.tables = {
            t.id: t for t in db.scalars(
                select(PeriodTable).where(PeriodTable.semester_id == semester_id)
            )
        }
        # [本地修補] 外教合教安排(冇 CSV 就係空清單,匯出照舊)。
        # 原生全英授課模式:entry 本身已經有 NET,成份 CSV 跳過唔讀,
        # 舊 CSV 留喺度都唔會注入(班級/教師/總覽/併班豁免全靠呢份清單)。
        self.native_net = _has_native_net(self.entries)
        self.net_rows = [] if self.native_net else _load_net_rows()
        # [本地修補] 當值安排(冇 CSV 就係空清單,匯出照舊)
        self.duty_rows = _load_duty_rows()
        # [本地修補] 早上支援輔導課安排(冇 CSV 就係空清單,早上行留空)
        self.support_rows = _load_support_rows()
        # [本地修補] 班主任對照:教師 id → (年級, 班名),教師表早會/班主任課
        # 跟班主任年級帶填(見 _fill_teacher_reserved)。小班班主任按宿主年級
        # 計;同時係真班主任又係小班班主任嗰陣,真班優先。
        self.homeroom_by_teacher: dict[int, tuple[int, str]] = {}
        classes = list(db.scalars(
            select(ClassUnit).where(ClassUnit.semester_id == semester_id)))
        for cls in sorted(classes, key=lambda c: _is_small_class_name(c.name)):
            if cls.homeroom_teacher_id is not None:
                self.homeroom_by_teacher.setdefault(
                    cls.homeroom_teacher_id, (cls.grade, cls.name))

    def meta(self) -> Meta:
        from app.core import clock
        return Meta(
            school_name=app_settings.school_name(self.db),
            semester_label=_hk_year_label(self.semester),
            timetable_name=self.timetable.name,
            printed_on=clock.school_today(),
        )

    def default_table(self) -> PeriodTable | None:
        tables = list(self.tables.values())
        return next((t for t in tables if t.is_default), tables[0] if tables else None)

    def class_table(self, cls: ClassUnit) -> PeriodTable | None:
        t = pt_service.resolve_period_table(self.db, cls)
        return t or self.default_table()


def _view(e: ScheduleEntry) -> _EntryView:
    a = e.assignment
    su = a.scheduling_unit
    room = e.room if e.room is not None else a.room
    return _EntryView(
        weekday=e.weekday, period_no=e.period_no, span=e.span,
        subject=a.subject.name,
        teachers="、".join(at.teacher.name for at in a.teachers),
        classes="、".join(m.class_unit.name for m in su.members),
        room=room.name if room else "",
        teacher_ids=frozenset(at.teacher_id for at in a.teachers),
        class_ids=frozenset(m.class_unit_id for m in su.members),
        room_id=e.effective_room_id,
        # 沒指定節次表的班級是 None(=學段預設表,也就是教師課表格線用的那套)
        table_id=su.members[0].class_unit.period_table_id if su.members else None,
        week_parity=a.week_parity,
        unit_id=su.id, unit_type=su.unit_type, unit_name=su.name,
        assignment_id=a.id,
    )


def _merge_groups(entries: list[_EntryView]) -> list[_EntryView]:
    """跑班群組同一節的各組課併成一格(v1.4.13,組長回報:班級課表只看得到一位老師)。

    群組裡每位老師各是一筆格位,班級課表的一格原本只取其中一筆。
    寫法同巡堂表與即時概況:組數少時科目、老師以「／」並列;
    社團這類 `GRID_GROUP_LIST_MIN` 組以上的大型跑班一格塞不下,只寫群組名稱與組數。
    v1.7.2 各組照配課頁的順序(配課 id)排列,同巡堂表;先前依科目、老師姓名的字碼排序,
    和組長在配課頁排好的順序對不上。
    """
    out: list[_EntryView] = []
    groups: dict[tuple[int | None, int, int], list[_EntryView]] = {}
    for e in entries:
        if e.unit_type == SchedulingUnitType.group.value:
            groups.setdefault((e.unit_id, e.weekday, e.period_no), []).append(e)
        else:
            out.append(e)
    for members in groups.values():
        members.sort(key=lambda m: m.assignment_id)
        first = members[0]
        if len(members) == 1:
            out.append(first)
            continue
        span = max(m.span for m in members)
        if len(members) >= patrol_sheets.GRID_GROUP_LIST_MIN:
            out.append(replace(first, subject=first.unit_name, teachers=f"共 {len(members)} 組",
                               room="", span=span))
            continue
        out.append(replace(
            first, span=span,
            subject=patrol_sheets.join([m.subject for m in members]),
            teachers=patrol_sheets.join([m.teachers for m in members]),
            room=patrol_sheets.join([m.room for m in members]),
        ))
    return out


def _is_small_class_name(name: str) -> bool:
    """[本地修補] 小班班名:「3Dsc」式(亦兼容舊測試資料「3小班」)。"""
    return name.endswith("sc") or "小班" in name


def _is_small_room(room: str) -> bool:
    """小班教室房名變體:「3年級小班教室/小班教室(3年級)/小班房」都認。"""
    return "小班" in (room or "")


def _is_english_subject(subject: str) -> bool:
    """英文科名變體:英文/全英/英語/English 都認。"""
    t = (subject or "").casefold()
    return any(k in t for k in ("英文", "全英", "英語", "english"))


def _split_names(text: str) -> list[str]:
    """班別/老師名串拆分,容忍 、,，/／ 同空白分隔。"""
    return [n for n in re.split(r"[、,，/／\s]+", text or "") if n]


def _entry_teacher_names(text: str) -> list[str]:
    """entry.teachers 拆名:系統用「、」join,所以淨拆「、/，」——
    唔可以拆空白,NET 名「Mr Newman/Miss Candy」有空格,拆咗就認唔出。"""
    return [n.strip() for n in re.split(r"[、，]+", text or "") if n.strip()]


def _native_class_entry(members: list[_EntryView],
                        cls_name: str) -> _EntryView:
    """[本地修補] 原生全英授課喺班級表/任教總表嘅一格。

    members 係同一時段嘅全英筆:非小班得一筆(teachers = 宿主英文
    老師 + NET);有小班就係跑班群組兩筆(宿主筆淨宿主老師、小班筆
    淨 NET,冇綁小班教室)。小班格淨寫「全英授課/併入大班全英堂」;
    宿主/非小班格寫「全英授課/宿主老師/+NET名」——老師串入面用
    換行分行,_class_lines 同任教總表會拆返做逐行。房名唔顯示
    (原生模型冇小班教室綁定,格入面唔應該出現房行)。"""
    names = [n for n in members[0].classes.split("、") if n]
    base = members[0]
    if _is_small_class_name(cls_name) and cls_name in names:
        return replace(base, subject=_NATIVE_NET_SUBJECT,
                       teachers=_MERGED_NET_LABEL, room="",
                       span=max(m.span for m in members))
    teacher_names: list[str] = []
    for m in members:
        for n in _entry_teacher_names(m.teachers):
            if n not in teacher_names:
                teacher_names.append(n)
    hosts = [n for n in teacher_names if n not in _NET_NAMES]
    nets = [n for n in teacher_names if n in _NET_NAMES]
    lines = []
    if hosts:
        lines.append("、".join(hosts))
    lines.extend(f"+{n}" for n in nets)
    if not lines:      # 老師名認唔出:照原串顯示,唔好成格冇老師
        lines = ["、".join(teacher_names)] if teacher_names else []
    return replace(base, subject=_NATIVE_NET_SUBJECT,
                   teachers="\n".join(lines), room="",
                   span=max(m.span for m in members))


def _class_entries(entries: list[_EntryView], cls_name: str) -> list[_EntryView]:
    """[本地修補] 班級課表只顯示自己班嗰筆(2026-12-11 用戶要求)。

    大小班拆班係跑班群組:宿主班同小班各一筆配課、同一時段平行上課,
    兩筆嘅 scheduling unit 成員都係 [宿主班, 小班],配課本身冇 class_id
    分邊筆屬邊班。原本 _merge_groups 將兩筆併埋,大班格同小班格都顯示
    兩個老師,好混亂。用戶要求:大班顯示大班老師、小班顯示小班老師。

    分辨方法:create_small_groups.py 將小班嗰筆綁定「N年級小班教室」,
    宿主班嗰筆冇綁(自己班房)。所以群組得兩筆、成員入面恰好一班係
    小班嗰陣,按房名揀返自己班嗰筆;揀唔到(房名唔符合)就退返原本
    併埋顯示,唔會成格唔見咗。真跑班(多班多科)照舊 _merge_groups。

    原生全英授課例外:兩筆都冇綁小班教室,房名分唔到邊筆打邊筆,
    要成組一齊睇——宿主筆(宿主老師)+小班筆(NET)合成宿主格
    「全英授課/宿主老師/+NET名」,小班格「全英授課/併入大班全英堂」
    (見 _native_class_entry)。非小班嘅全英筆(teachers 本身有齊
    宿主老師同 NET)同樣拆返做宿主老師一行、+NET名一行。
    """
    out: list[_EntryView] = []
    groups: dict[tuple[int | None, int, int], list[_EntryView]] = {}
    for e in entries:
        if e.unit_type == SchedulingUnitType.group.value:
            groups.setdefault((e.unit_id, e.weekday, e.period_no), []).append(e)
        elif _is_native_net_subject(e.subject):
            out.append(_native_class_entry([e], cls_name))
        else:
            out.append(e)
    for members in groups.values():
        if all(_is_native_net_subject(m.subject) for m in members):
            # 單雙週分開合成,唔好將單週同雙週嘅老師撈埋一格
            by_parity: dict[str | None, list[_EntryView]] = {}
            for m in members:
                by_parity.setdefault(m.week_parity, []).append(m)
            for same_parity in by_parity.values():
                out.append(_native_class_entry(same_parity, cls_name))
            continue
        names = [n for n in members[0].classes.split("、") if n]
        smalls = [n for n in names if _is_small_class_name(n)]
        if len(members) == 2 and len(smalls) == 1 and cls_name in names:
            want_small = cls_name == smalls[0]
            own = [m for m in members if _is_small_room(m.room) == want_small]
            if len(own) == 1:
                out.append(own[0])
                continue
        out.extend(_merge_groups(members))
    return out


def _native_teacher_entry(e: _EntryView, all_entries: list[_EntryView],
                          teacher_name: str) -> _EntryView:
    """[本地修補] 原生全英授課喺教師表嘅一格。

    宿主英文老師:「全英授課/宿主班/+NET名」;NET:「全英授課/宿主班/
    宿主老師名」。拍檔名點搵:非小班嗰筆 teachers 本身有齊兩位;
    有小班就係跑班群組另一筆(同 unit/星期/節次/單雙週)嘅老師。
    小班英文老師冇全英 entry,唔會行到呢度,嗰節自然空格。
    班別行用換行帶埋拍檔行,_teacher_lines 會拆返逐行;房行唔顯示。"""
    names = [n for n in e.classes.split("、") if n]
    hosts_cls = [n for n in names if not _is_small_class_name(n)]
    host_cls = "、".join(hosts_cls) if hosts_cls else e.classes
    partners: list[str] = []
    for n in _entry_teacher_names(e.teachers):
        if n != teacher_name and n not in partners:
            partners.append(n)
    for other in all_entries:
        if other is e or (e.assignment_id
                          and other.assignment_id == e.assignment_id) \
                or not _is_native_net_subject(other.subject):
            continue
        if e.unit_id is None or other.unit_id != e.unit_id \
                or other.weekday != e.weekday \
                or other.period_no != e.period_no \
                or other.week_parity != e.week_parity:
            continue
        for n in _entry_teacher_names(other.teachers):
            if n != teacher_name and n not in partners:
                partners.append(n)
    net_partners = [n for n in partners if n in _NET_NAMES]
    host_partners = [n for n in partners if n not in _NET_NAMES]
    if teacher_name in _NET_NAMES:
        extra = ["、".join(host_partners)] if host_partners else []
    elif net_partners:
        extra = [f"+{n}" for n in net_partners]
    elif host_partners:
        # 自己唔喺已知 NET 名單、拍檔又係宿主老師:自己就係嗰位 NET
        # (改咗名未更新名單都照顯示宿主老師名,唔好成行唔見)
        extra = ["、".join(host_partners)]
    else:
        extra = []
    return replace(e, subject=_NATIVE_NET_SUBJECT,
                   classes="\n".join([host_cls, *extra]), room="")


def _teacher_entries(entries: list[_EntryView],
                     all_entries: list[_EntryView] | None = None,
                     teacher_name: str = "") -> list[_EntryView]:
    """[本地修補] 教師課表大小班只顯示自己班(2026-12-11 用戶要求)。

    教師表本身只拎呢位老師自己嗰筆配課,但 _EntryView.classes 係成個
    跑班群組嘅成員(「5B、5Bsc」),所以大班老師同小班老師格入面都
    顯示兩班,好混亂。分辨方法同 _class_entries 一樣:小班嗰筆綁定
    「N年級小班教室」、宿主班嗰筆冇綁。群組得兩班、恰好一班係小班
    嗰陣,按房名將 classes 收窄返自己嗰班:小班老師「5Bsc」連小班
    教室行,大班老師淨「5B」。真跑班(多班/冇小班)照舊唔郁。

    原生全英授課例外:冇綁小班教室,房名分唔到;宿主老師同 NET
    兩張表都顯示宿主班,拍檔名由同組另一筆(或者同一筆 teachers)
    拎(見 _native_teacher_entry),所以要傳入全表 entries 同老師名。
    """
    out: list[_EntryView] = []
    for e in entries:
        if _is_native_net_subject(e.subject):
            out.append(_native_teacher_entry(
                e, all_entries if all_entries is not None else entries,
                teacher_name))
            continue
        names = [n for n in e.classes.split("、") if n]
        smalls = [n for n in names if _is_small_class_name(n)]
        if (e.unit_type == SchedulingUnitType.group.value
                and len(names) == 2 and len(smalls) == 1):
            if _is_small_room(e.room):
                out.append(replace(e, classes=smalls[0]))
            else:
                host = next(n for n in names if n != smalls[0])
                out.append(replace(e, classes=host))
            continue
        out.append(e)
    return out


def _same_class(csv_cls: str, cls_name: str) -> bool:
    """[本地修補] 外教 CSV 班別同系統班名對照:容忍前後空白、大小寫,
    同「3年3D」式年級前綴(CSV 由已發佈 API 出,正常係「3D」)。"""
    a = (csv_cls or "").strip()
    if "年" in a:
        a = a.split("年", 1)[1].strip()
    return a.casefold() == (cls_name or "").strip().casefold()


def _hk_year_label(semester) -> str:
    """[本地修補 v3] 學段標籤轉香港寫法:民國學年度 +1911 = 西曆學年,
    如 115 學年度第 1 學段 → 「2026-27 學年第 1 學段」。
    一年分三個學段,表頭必須寫明第幾學段,唔可以淨係寫學年。
    暑期輔導(term 4)同非民國年份就照返系統原本標籤。"""
    year = getattr(semester, "academic_year", None)
    term = getattr(semester, "term", None)
    if isinstance(year, int) and year < 1000 and term in (1, 2, 3):
        return f"{year + 1911}-{(year + 1912) % 100:02d} 學年第 {term} 學段"
    return semester.label


def _hhmm(p: Period) -> str:
    # [本地修補 v2] 放學係單一時間點(冇結束時間):照印開始時間,唔好成格空白
    if not p.start_time:
        return ""
    if p.end_time and p.end_time != p.start_time:
        return f"{p.start_time:%H:%M}–{p.end_time:%H:%M}"
    return f"{p.start_time:%H:%M}"


def _time_note(e: _EntryView, shown: PeriodTable, tables: dict[int, PeriodTable]) -> str:
    """這一格的實際上課時間——只有它屬於另一套節次表、且時間與所在列不同時才回傳。

    教師/場地課表只能照一套節次表畫格線。中小學、完全中學的跨部教師,
    另一部的課排在「同節次號」那一列,但實際時間不一樣(小學 40 分、中學 45 分);
    不標出來的話,課表上的時間就是錯的。
    """
    own = tables.get(e.table_id) if e.table_id is not None else None
    if own is None or own.id == shown.id:
        return ""

    def at(t: PeriodTable) -> Period | None:
        return next(
            (p for p in t.periods if p.weekday == e.weekday and p.period_no == e.period_no), None)
    mine, row = at(own), at(shown)
    if mine is None or not _hhmm(mine):
        return ""
    if row is not None and (row.start_time, row.end_time) == (mine.start_time, mine.end_time):
        return ""
    return _hhmm(mine)


# [本地修補 v2] 呢三格全校固定活動,約定由班主任上:班級課表匯出時喺活動名下面印埋班主任個名
_ACTIVITY_CELLS = {"智藝薈萃", "生命教育 / 課外活動", "喁喁語"}


def _morning_lines(wd: int, senior: bool) -> tuple[str, ...]:
    """[本地修補 v2] 第一行(早會/班主任課)各日、各年級帶印嘅內容,跟學校印製課表:
    週一全校早會(ZOOM);週二 1-3 年級早會(有蓋操場)、4-6 年級班主任課;
    週四掉轉;週五升旗禮/早操(籃球場);週三班主任課。"""
    if wd == 1:
        return ("早會（全校）", "ZOOM")
    if wd == 2:
        return ("班主任課",) if senior else ("早會（1-3）", "有蓋操場")
    if wd == 4:
        return ("早會（4-6）", "有蓋操場") if senior else ("班主任課",)
    if wd == 5:
        return ("升旗禮/早操", "籃球場")
    return ("班主任課",)


def _grid_from(
    table: PeriodTable | None,
    title: str,
    entries: list[_EntryView],
    lines_of,
    tables: dict[int, PeriodTable] | None = None,
    activity_teacher: str = "",
    show_homeroom: bool = False,
    grade: int | None = None,
) -> Grid:
    """把某對象的格位排進節次表格線。`lines_of(entry)` 決定每格顯示哪幾行。

    給了 `tables`(教師/場地課表)就會在跨節次表的格子多一行實際時間。
    """
    if table is None:
        return Grid(title=title, num_weekdays=5, rows=[])
    num_weekdays = table.num_weekdays
    periods = sorted(table.periods, key=lambda p: (p.period_no, p.weekday))
    # 每個 period_no 取一個代表(名稱/類型),weekday 小者優先
    by_no: dict[int, Period] = {}
    for p in periods:
        by_no.setdefault(p.period_no, p)
    # 另一套節次表才有的節次(中學七節、高中八節的完全中學,跨部老師的第八節):
    # 這套格線沒有那一列,不補的話那堂課會整個從課表上消失。只補用得到的列。
    for e in entries:
        own = (tables or {}).get(e.table_id) if e.table_id is not None else None
        for k in range(e.span):
            pno = e.period_no + k
            if pno in by_no or own is None:
                continue
            extra = next((p for p in sorted(own.periods, key=lambda p: p.weekday)
                          if p.period_no == pno), None)
            if extra is not None:
                by_no[pno] = extra
    order = sorted(by_no)
    # [本地修補] 逐格查回該日該節的紀錄:匯出時「固定用途」格要顯示返嗰格個名
    period_at = {(p.weekday, p.period_no): p for p in periods}
    # [本地修補 v2] 星期三自己的節次編號:班主任課、一般課同智藝薈萃依序編號;
    # 小息、午膳、放學唔編號(跟學校印製課表的格式)
    wed_no: dict[int, str] = {}
    _n = 0
    _hr_counted = False
    for p in sorted((p for p in periods if p.weekday == 3), key=lambda p: p.period_no):
        if p.type == PeriodType.homeroom.value:
            # 班主任課喺資料入面佔兩格(扮返印製課表嗰個跨格),但節次只編一次
            if _hr_counted:
                continue
            _hr_counted = True
            _n += 1
            wed_no[p.period_no] = str(_n)
        elif p.type == PeriodType.regular.value or p.name == "智藝薈萃":
            _n += 1
            wed_no[p.period_no] = str(_n)

    # (weekday, period_no) → 這一格的課。單雙週的格子有單週、雙週兩堂(v1.3.0)。
    # 連堂拆成每一節各一筆(v1.9.1),後面的實際上課時間也就照各自那一節算。
    placed: dict[tuple[int, int], list[_EntryView]] = {}
    for e in entries:
        for k in range(e.span):
            placed.setdefault((e.weekday, e.period_no + k), []).append(
                replace(e, period_no=e.period_no + k, span=1))

    grid = Grid(title=title, num_weekdays=num_weekdays)
    first_pno = order[0] if order else None
    for pno in order:
        rep = by_no[pno]
        is_regular = rep.type == PeriodType.regular.value
        # [本地修補 v2] 班主任課嗰行:資料寫真名「班主任課」,節次標籤譯做「第1課」
        # (班主任課 = 第 1 節,跟學校印製課表);格入面照印返班主任課
        label = "第1課" if rep.type == PeriodType.homeroom.value else rep.name
        row = Row(period_no=pno, label=label, is_regular=is_regular, time=_hhmm(rep))
        # [本地修補 v2] 帶埋星期三嗰格自己的節次編號同時間,俾 Excel 插欄用
        own_wed = period_at.get((3, pno))
        if own_wed is not None:
            row.wed_no = wed_no.get(pno, "")
            row.wed_time = _hhmm(own_wed)
        for wd in range(1, num_weekdays + 1):
            if (wd, pno) in placed:
                here = placed[(wd, pno)]
                alternating = sorted(
                    (x for x in here if x.week_parity), key=lambda x: x.week_parity != "odd")
                if alternating:
                    # 「單 生科 甲師」「雙 資科 乙師」:一行一週,一眼看出隔週輪流
                    e = alternating[0]
                    lines = [
                        f"{PARITY_SHORT[x.week_parity or '']} " + " ".join(lines_of(x))
                        for x in alternating
                    ]
                else:
                    e = here[-1]
                    lines = list(lines_of(e))
                note = _time_note(e, table, tables) if tables else ""
                if note:
                    lines.append(note)
                row.cells.append(Cell(lines=tuple(lines)))
            else:
                own = period_at.get((wd, pno))
                if (show_homeroom and grade is not None and pno == first_pno
                        and own is not None
                        and own.type in (PeriodType.morning.value,
                                         PeriodType.homeroom.value)):
                    # [本地修補 v2] 第一行:早會/班主任課跟年級帶印返學校印製課表
                    # 嘅內容同場地(節次表本身只存通用名,年級差異喺匯出度分)
                    row.cells.append(Cell(lines=_morning_lines(wd, grade >= 4)))
                elif (show_homeroom and own is not None
                        and own.type == PeriodType.homeroom.value and own.name):
                    # [本地修補 v2] 班主任課格喺班級課表印返格自己個名(班主任課),
                    # 同學校印製課表一樣;節次欄標籤就譯做第1課(見上面 label 處理)
                    row.cells.append(Cell(lines=(own.name,)))
                elif (wd == 3 and own is not None
                        and own.type != PeriodType.regular.value and own.name):
                    # [本地修補 v2] 星期三欄:非一般課格(班主任課/小息/午膳/智藝薈萃/放學)
                    # 一律印返嗰格自己的名,時間由星期三時間欄交代
                    if activity_teacher and own.name in _ACTIVITY_CELLS:
                        row.cells.append(Cell(lines=(own.name, activity_teacher)))
                    else:
                        row.cells.append(Cell(lines=(own.name,)))
                elif (show_homeroom and own is not None
                        and own.type != PeriodType.regular.value and own.name):
                    # [本地修補 v2] 非上課行(小息/午膳午息/護眼操/放學):
                    # 班級課表嘅週一至週五格印返格名,唔再空白
                    row.cells.append(Cell(lines=(own.name,)))
                elif (is_regular and own is not None
                        and own.type == PeriodType.reserved.value and own.name):
                    # [本地修補] 一般課列入面嘅「固定用途」格(如週五生命教育):
                    # 填返嗰格自己個名同時間,唔再空白;成列都係非一般課嗰啲照舊
                    if own.start_time and own.end_time:
                        label = (f"{own.start_time:%H:%M}–{own.end_time:%H:%M}",
                                 own.name)
                    else:
                        label = (own.name,)
                    if activity_teacher and own.name in _ACTIVITY_CELLS:
                        label = (*label, activity_teacher)
                    row.cells.append(Cell(lines=label))
                else:
                    row.cells.append(Cell())
        grid.rows.append(row)
    return grid


# ── 三種對象 → Grid ─────────────────────────────────────────
def _class_lines(e: _EntryView) -> list[str]:
    # 原生全英宿主格 teachers 帶換行(宿主老師一行、+NET名一行),拆返逐行
    lines = [e.subject, *e.teachers.split("\n"), e.room]
    return [x for x in lines if x]


def _teacher_lines(e: _EntryView) -> list[str]:
    # 原生全英教師格 classes 帶換行(宿主班一行、拍檔名一行),拆返逐行
    lines = [e.subject, *e.classes.split("\n"), e.room]
    return [x for x in lines if x]


def _room_lines(e: _EntryView) -> list[str]:
    return [x for x in (e.subject, e.classes, e.teachers) if x]


def _net_cell(grid: Grid, weekday: int, period_no: int) -> tuple[Row, int] | None:
    """喺格線搵 (星期, period_no) 嗰格;period_no 同節次表編號一致
    (assign_net_teachers.py 由已發佈 entry 嘅 period_no 逐節展開,
    星期三都係同一套編號,唔使換算)。"""
    for row in grid.rows:
        if row.period_no == period_no and 1 <= weekday <= len(row.cells):
            return row, weekday - 1
    return None


def _is_english_lines(lines) -> bool:
    """[本地修補] 合教格科目認「英文」同「全英」兩種寫法(全英授課/
    全英課堂):學校全英課堂科目名唔含「英文」二字,之前淨認「英文」
    會漏標外教名(班級表/總表/任教總表/英文老師表都中招)。"""
    return any(_is_english_subject(line) for line in lines)


def _host_of_small(cls_name: str) -> str | None:
    """小班班名 → 宿主班名:「5Bsc」→「5B」(一般推導,唔寫死名單)。"""
    name = (cls_name or "").strip()
    if name.endswith("sc") and len(name) > 2:
        return name[:-2]
    return None


def _csv_host_name(csv_cls: str) -> str:
    """外教 CSV 班別正規化做宿主班名(容忍「5年5B」式年級前綴)。"""
    a = (csv_cls or "").strip()
    if "年" in a:
        a = a.split("年", 1)[1].strip()
    return a


def _merged_small_exempt(pub: _Published) -> set[tuple[int, int, int, int]]:
    """[本地修補] 合教併班:小班英文老師合教嗰節空堂。

    回傳 {(weekday, period_no, assignment_id, teacher_id)}:邊筆小班
    英文配課喺合教嗰一節唔計有堂(教師表空格、空堂表列空堂)。
    認小班嗰筆:同宿主班+小班群組、科目英文/全英、時段覆蓋合教
    節次,而且係小班嗰筆(綁「N年級小班教室」)。連堂只豁免合教
    嗰一節,其餘節照計有堂。
    冇 NET CSV 就回傳空集合,行為照舊。原生全英模式唔使豁免:
    小班英文老師根本冇全英 entry,嗰節自然空堂,成份 CSV 跳過。"""
    if _pub_native_net(pub):
        return set()
    out: set[tuple[int, int, int, int]] = set()
    for r in pub.net_rows:
        host = _csv_host_name(r["cls"])
        small = f"{host}sc"
        for e in pub.entries:
            if e.weekday != r["weekday"] or not (
                    e.period_no <= r["period_no"] < e.period_no + e.span):
                continue
            if not _is_english_subject(e.subject):
                continue
            names = [n for n in e.classes.split("、") if n]
            if not any(_same_class(host, n) for n in names) \
                    or not any(_same_class(small, n) for n in names):
                continue
            # 認小班嗰筆以綁定「N年級小班教室」為準,唔靠 CSV 老師名:
            # assign_net_teachers 舊版大小班兩筆 entry 都映射去宿主班,
            # CSV 老師名可能俾小班嗰筆覆蓋咗(寫咗小班老師名),靠名
            # 判斷會將宿主筆都豁免、小班老師表又俾 guard 擋住唔清空。
            if not _is_small_room(e.room):
                continue    # 宿主班嗰筆,唔豁免
            for tid in e.teacher_ids:
                out.add((r["weekday"], r["period_no"],
                         e.assignment_id, tid))
    return out


def _net_host_teachers(pub: _Published,
                       r: dict) -> tuple[set[int], str]:
    """[本地修補] 合教嗰節宿主班英文老師。標示唔可以因為推導失敗
    成個消失(2026-12-11 回歸:宿主老師表冇「+Mr Newman」),所以
    三層後備:
    1. 實際 entry 推導:班別含宿主班、科目英文、時段覆蓋合教節、
       冇綁小班教室嗰筆(小班筆綁小班教室)。推導出多過一位(房名
       分唔到大小班)而 CSV 名喺入面,就用 CSV 名收窄。
    2. CSV「該班英文老師」名配對嗰節英文 entry。
    3. 嗰節英文 entry 老師入面,除小班老師(綁小班教室嗰筆)以外
       嘅任何一位。
    回傳 (teacher_ids, 老師名串);真係搵唔到先 (空集合, CSV 名)。"""
    host = _csv_host_name(r["cls"])
    cands = [e for e in pub.entries
             if e.weekday == r["weekday"]
             and e.period_no <= r["period_no"] < e.period_no + e.span
             and _is_english_subject(e.subject)
             and any(_same_class(host, n) for n in _split_names(e.classes))]
    csv_name = (r.get("teacher") or "").strip()

    def ids_names(entries):
        ids, names = set(), []
        for e in entries:
            ids |= set(e.teacher_ids)
            for n in _entry_teacher_names(e.teachers):
                if n not in names:
                    names.append(n)
        return ids, names

    # 1. 非小班教室嗰筆
    host_entries = [e for e in cands if not _is_small_room(e.room)]
    ids, names = ids_names(host_entries)
    if len(names) > 1 and csv_name in names:
        ids = {tid for e in host_entries
               if csv_name in _entry_teacher_names(e.teachers)
               for tid in e.teacher_ids}
        names = [csv_name]
    if ids:
        return ids, "、".join(names)
    # 2. CSV 老師名配對
    if csv_name:
        ids, _ = ids_names(
            [e for e in cands if csv_name in _entry_teacher_names(e.teachers)])
        if ids:
            return ids, csv_name
    # 3. 除小班老師以外任何一位英文老師
    small_ids, _ = ids_names([e for e in cands if _is_small_room(e.room)])
    ids, names = ids_names(cands)
    ids -= small_ids
    names = [n for n in names
             if n not in ids_names(
                 [e for e in cands if _is_small_room(e.room)])[1]]
    if ids:
        return ids, "、".join(names)
    return set(), csv_name


def _inject_net(grid: Grid, rows: list[dict], mode: str) -> None:
    """[本地修補] 將外教合教標示注入格線。mode:
    class        班級課表:合教英文堂加「+外教名」一行;
    small_merged 小班課表:合教嗰節小班併入大班,格寫
                 「英文/併入大班全英堂」,唔顯示小班老師;
    teacher      英文老師課表:合教嗰格(科目英文、班別吻合)加「+外教名」;
    net          外教自己課表:空格填英文/班別/英文老師名。
    對唔上英文堂嘅行(例如 CSV 係舊課表嘅)自動略過,唔會亂標。"""
    for r in rows:
        found = _net_cell(grid, r["weekday"], r["period_no"])
        if found is None:
            continue
        row, ci = found
        cell = row.cells[ci]
        if mode == "small_merged":
            # 淨靠 CSV 班別/星期/節次配對,唔靠格內容認科目
            if cell.lines:
                row.cells[ci] = Cell(lines=("英文", _MERGED_NET_LABEL))
            continue
        if mode == "net":
            if not cell.lines or cell.lines in _RESERVED_CELL_LINES:
                lines = ["英文", r["cls"]]
                if r["teacher"]:
                    lines.append(r["teacher"])
                row.cells[ci] = Cell(lines=tuple(lines))
            continue
        if not cell.lines:
            continue
        # class 模式(班級表/全校總表)淨靠 CSV 配對標示,格內容
        # 認唔認到英文科都照標,唔好成個外教名消失。
        if mode == "teacher":
            if not _is_english_lines(cell.lines):
                continue
            if not any(_same_class(r["cls"], n)
                       for line in cell.lines
                       for n in _split_names(line)):
                continue
        note = f"+{r['net']}"
        if note not in cell.lines:
            row.cells[ci] = Cell(lines=(*cell.lines, note))


def _duty_label(kind: str, post: str) -> str:
    """[本地修補] 當值格文字,跟學校印製教師課表格式。"""
    if kind in ("午膳上值", "午膳下值"):
        return f"{post} 午息"
    return f"{kind} {post}"


def _inject_duty(grid: Grid, rows: list[dict]) -> None:
    """[本地修補] 將當值標示注入教師格線嘅非正課行:
    早上→早上專行(時間+崗位兩行,跟學校印製格式)、小息一/小息二→同名行、
    午膳上/下值→午膳行、放學→放學行。格本身有堂(唔應該發生)就加一行,
    唔覆蓋堂嘅內容。早上格已有支援課(唔應該發生,生成時已避開)就唔覆蓋。"""
    def find_row(kind: str) -> Row | None:
        for row in grid.rows:
            if kind == "早上" and row.label == "早上":
                return row
            if kind in ("小息一", "小息二") and row.label == kind:
                return row
            if kind in ("午膳上值", "午膳下值") and row.label.startswith("午膳"):
                return row
            if kind == "放學" and row.label == "放學":
                return row
        return None

    for r in rows:
        row = find_row(r["kind"])
        if row is None or not (1 <= r["weekday"] <= len(row.cells)):
            continue
        ci = r["weekday"] - 1
        cell = row.cells[ci]
        if r["kind"] == "早上":
            if cell.lines:      # 已有支援課標示:一格一樣,唔覆蓋
                continue
            # 時間跟崗位(值一至六 07:40、值七至十 07:15);CSV 冇時間就按崗位推
            time = r.get("time") or ""
            time = time.replace("07:", "7:").replace("08:00", "8:00")
            if not time:
                time = "7:15–8:00" if r["post"] in (
                    "值七", "值八", "值九", "值十") else "7:40–8:00"
            row.cells[ci] = Cell(lines=(time, r["post"]))
            continue
        label = _duty_label(r["kind"], r["post"])
        if label in cell.lines:
            continue
        # 空格、或者格入面淨係行名本身(星期三非正課格印行名嗰種):直接換標示
        if not cell.lines or cell.lines == (row.label,) or \
                cell.lines in (("班主任課",), ("午膳午息",), ("小息一",), ("小息二",)):
            row.cells[ci] = Cell(lines=(label,))
        else:
            row.cells[ci] = Cell(lines=(*cell.lines, label))


def _inject_support(grid: Grid, rows: list[dict]) -> None:
    """[本地修補] 早上支援輔導課注入早上專行:「7:45–8:20 / P2英輔 (406)」。
    早上格已有當值標示(唔應該發生,生成時已避開)就唔覆蓋。"""
    row = next((x for x in grid.rows if x.label == "早上"), None)
    if row is None:
        return
    for r in rows:
        if not (1 <= r["weekday"] <= len(row.cells)):
            continue
        ci = r["weekday"] - 1
        if row.cells[ci].lines:
            continue
        grade = r["grade"]
        if grade and not grade.upper().startswith("P"):
            grade = f"P{grade}"
        label = f"{grade}{r['type']}"
        if r["room"]:
            label += f" ({r['room']})"
        time = (r["time"] or "").replace("07:", "7:").replace("08:", "8:")
        row.cells[ci] = Cell(lines=(time, label) if time else (label,))


def _prepend_morning_row(grid: Grid) -> None:
    """[本地修補] 教師課表加早上專行(早會行上面):早上當值同支援輔導課
    共用呢一行。冇 CSV 都照加(空格),每張教師表格式一致。
    時間欄兩行寫(跟學校印製格式),列高加大免截斷;星期三時間欄留空
    (2026-12-11 用戶要求,主時間欄照印)。"""
    n = grid.num_weekdays
    grid.rows.insert(0, Row(
        period_no=0, label="早上", is_regular=False,
        time="7:20–8:00/\n7:45–8:20",
        cells=[Cell() for _ in range(n)],
        wed_time="", height_pt=45))


# [本地修補] 教師表保留行本身嘅格名(填嗰陣可以覆蓋;真堂內容唔覆蓋)
_RESERVED_CELL_LINES = {
    (), ("班主任課",), ("早會",), ("升旗禮/早操",),
    ("小息一",), ("小息二",), ("午膳午息",), ("護眼操",), ("智藝薈萃",),
}


def _fill_teacher_reserved(grid: Grid,
                           homeroom: tuple[int, str] | None) -> None:
    """[本地修補] 教師個人課表保留行填返內容(2026-12-11 用戶要求),
    唔再成行空白:

    - 班主任跟對應年級帶,同班級課表一樣:早會行週一全校(ZOOM)、
      週二/四按 1-3/4-6 年級帶早會(有蓋操場)或班主任課、週三班主任課、
      週五升旗禮/早操(籃球場);班主任課行(第1課)全週「班主任課」。
    - 非班主任冇班主任課,全部去早會:早會行週一全校、週二早會(1-3)、
      週四早會(4-6)、週五升旗禮/早操,週三留空;班主任課行全週留空。
      外教/校長同樣按非班主任處理(全部去早會)。
    - 小息一/小息二/午膳午息/護眼操行:冇當值標示嗰日填返行名
      (星期三護眼操嗰列係智藝薈萃,冇派智藝嘅老師留空);當值注入喺呢步
      之後行,「小息二 值B六」「上值二 午息」等標示會蓋過行名。
    """
    for row in grid.rows:
        if row.label == "早上":
            continue
        for ci in range(len(row.cells)):
            wd = ci + 1
            if row.cells[ci].lines not in _RESERVED_CELL_LINES:
                continue    # 真堂/活動內容,唔覆蓋
            if row.period_no == 1 and row.label in (
                    "早會", "班主任課", "升旗禮/早操"):
                # 早會/班主任課行
                if homeroom is not None:
                    lines = _morning_lines(wd, homeroom[0] >= 4)
                elif wd == 1:
                    lines = ("早會（全校）", "ZOOM")
                elif wd == 2:
                    lines = ("早會（1-3）", "有蓋操場")
                elif wd == 4:
                    lines = ("早會（4-6）", "有蓋操場")
                elif wd == 5:
                    lines = ("升旗禮/早操", "籃球場")
                else:       # 星期三非班主任冇班主任課
                    lines = ()
                row.cells[ci] = Cell(lines=lines)
            elif row.label == "第1課":
                # 班主任課行:班主任全週填,非班主任留空
                row.cells[ci] = Cell(
                    lines=("班主任課",) if homeroom is not None else ())
            elif row.label in ("小息一", "小息二", "午膳午息"):
                row.cells[ci] = Cell(lines=(row.label,))
            elif row.label == "護眼操":
                # [本地修補] 星期三呢列係智藝薈萃:冇派智藝嘅老師留空
                # (2026-12-11 用戶要求),唔好成校都印智藝薈萃。有派嗰位
                # 格入面係「智藝薈萃+班別」真內容,唔喺保留行名單入面,
                # 上面已經 skip,照舊顯示。生命教育/喁喁語係正課節次
                # 配課,冇派本來就空格,唔使改。
                row.cells[ci] = Cell(
                    lines=() if wd == 3 else ("護眼操",))


def class_grid(pub: _Published, cls: ClassUnit) -> Grid:
    # [本地修補] 大小班只顯示自己班老師(見 _class_entries);全校總表
    # 班級分頁經 school_grids 行呢度,同單班匯出一樣有外教注入
    entries = _class_entries(
        [e for e in pub.entries if cls.id in e.class_ids], cls.name)
    # [本地修補 v2] 固定活動格印邊個名:嗰班班主任(約定由班主任上)
    homeroom = cls.homeroom_teacher.name if cls.homeroom_teacher else ""
    grid = _grid_from(pub.class_table(cls), f"{cls.grade}年{cls.name} 課表", entries,
                      _class_lines, activity_teacher=homeroom, show_homeroom=True,
                      grade=cls.grade)
    # [本地修補 v2] 表頭印班別+班主任(跟學校印製課表格式)
    grid.class_label = cls.name
    grid.homeroom_name = homeroom
    # [本地修補] 外教合教嗰節備註外教名(班級課表同全校總表班級分頁都經呢度);
    # 小班就合教嗰節併入大班,格寫「英文/併入大班全英堂」。
    # 原生全英模式唔注入 CSV:全英格已經由 _class_entries 組好
    # (宿主格 +NET名、小班格併入標籤),再注入會重複/寫錯科目。
    if not _pub_native_net(pub):
        host = _host_of_small(cls.name)
        if host is not None:
            _inject_net(grid, [r for r in pub.net_rows
                               if _same_class(r["cls"], host)], "small_merged")
        else:
            _inject_net(grid, [r for r in pub.net_rows
                               if _same_class(r["cls"], cls.name)], "class")
    return grid


def teacher_grid(pub: _Published, teacher: Teacher) -> Grid:
    # [本地修補] 大小班只顯示自己班(見 _teacher_entries);原生全英
    # 要全表 entries 搵拍檔名(宿主老師↔NET),一併傳入
    entries = _teacher_entries(
        [e for e in pub.entries if teacher.id in e.teacher_ids],
        pub.entries, teacher.name)
    grid = _grid_from(
        pub.default_table(), f"{teacher.name} 課表", entries, _teacher_lines, pub.tables)
    # [本地修補] 早上專行(當值/支援共用一行,一律存在)
    _prepend_morning_row(grid)
    # [本地修補] 保留行填返:早會/班主任課跟班主任年級帶(非班主任全部
    # 去早會),小息/午膳/護眼操填行名;當值標示之後注入蓋過行名
    _fill_teacher_reserved(
        grid, pub.homeroom_by_teacher.get(teacher.id))
    # [本地修補] 外教自己張表填合教節(新舊名都認,系統教師紀錄未改名前都得);
    # 英文老師張表合教格標外教名。原生全英模式唔注入 CSV:宿主老師同
    # NET 嘅全英格已經由 _teacher_entries 組好,小班英文老師冇全英
    # entry 自然空格,唔使再靠 CSV 清格。
    net_names = {teacher.name, _NET_ALIASES.get(teacher.name, "")}
    # [本地修補] 宿主班英文老師由實際 entry 推導(見 _net_host_teachers),
    # 唔信 CSV 老師名(舊 CSV 可能寫咗小班老師名):外教表顯示宿主
    # 老師名,「+外教名」標喺宿主老師表,兩邊都用推導結果。
    net_rows = []
    for r in ([] if _pub_native_net(pub) else pub.net_rows):
        host_ids, host_names = _net_host_teachers(pub, r)
        net_rows.append({**r, "teacher": host_names or r["teacher"],
                         "_host_teacher_ids": host_ids})
    _inject_net(grid, [r for r in net_rows if r["net"] in net_names], "net")
    _inject_net(grid, [r for r in net_rows
                       if teacher.id in r["_host_teacher_ids"]
                       or (not r["_host_teacher_ids"]
                           and r["teacher"] == teacher.name)], "teacher")
    # [本地修補] 合教併班:小班英文老師合教嗰節空堂,格留空(宿主班
    # 英文老師本人唔受影響;連堂只空合教嗰一節)
    for wd, pno, _aid, tid in _merged_small_exempt(pub):
        if tid != teacher.id:
            continue
        # 同一位老師同時教宿主班英文嗰陣,合教嗰節佢仲喺大班上堂,
        # 唔清空;判斷睇實際 entry(宿主筆冇綁小班教室),唔睇 CSV
        # 老師名——CSV 名可能係小班老師(舊版 assign 腳本覆蓋問題),
        # 靠名會誤擋小班老師清空(2026-12-11 用戶截圖)。
        if any(e.weekday == wd
               and e.period_no <= pno < e.period_no + e.span
               and _is_english_subject(e.subject)
               and not _is_small_room(e.room)
               and teacher.id in e.teacher_ids
               and any(_is_small_class_name(n)
                       for n in e.classes.split("、") if n)
               for e in pub.entries):
            continue
        found = _net_cell(grid, wd, pno)
        if found is not None:
            row, ci = found
            if row.cells[ci].lines \
                    and _is_english_lines(row.cells[ci].lines):
                row.cells[ci] = Cell()
    # [本地修補] 支援輔導課注入早上行;當值標示注入非正課行(早上/小息/午膳/放學)
    _inject_support(grid, [r for r in pub.support_rows if r["teacher"] == teacher.name])
    _inject_duty(grid, [r for r in pub.duty_rows if r["teacher"] == teacher.name])
    return grid


def room_grid(pub: _Published, room: Room) -> Grid:
    entries = _merge_groups([e for e in pub.entries if e.room_id == room.id])
    return _grid_from(pub.default_table(), f"{room.name} 課表", entries, _room_lines, pub.tables)


def build_grid(db: Session, semester_id: int, view: str, target_id: int) -> tuple[Grid, Meta]:
    pub = _Published(db, semester_id)
    if view == "class":
        obj = db.get(ClassUnit, target_id)
        if obj is None or obj.semester_id != semester_id:
            raise ExportError("找不到班級")
        return class_grid(pub, obj), pub.meta()
    if view == "teacher":
        obj_t = db.get(Teacher, target_id)
        if obj_t is None or obj_t.semester_id != semester_id:
            raise ExportError("找不到教師")
        return teacher_grid(pub, obj_t), pub.meta()
    if view == "room":
        obj_r = db.get(Room, target_id)
        if obj_r is None or obj_r.semester_id != semester_id:
            raise ExportError("找不到場地")
        return room_grid(pub, obj_r), pub.meta()
    raise ExportError(f"未知的檢視類型:{view}")


def _classes(db: Session, semester_id: int) -> list[ClassUnit]:
    return list(db.scalars(
        select(ClassUnit).where(ClassUnit.semester_id == semester_id)
        .order_by(ClassUnit.grade, ClassUnit.name)
    ))


def _teachers(db: Session, semester_id: int) -> list[Teacher]:
    """在職教師,依姓名排序。

    沒有排到課的也列入(會是一張空白課表)——全校發放時寧可多一張,也不要漏人
    (使用者回報 #22);離職教師則不列入,與代課推薦的口徑一致。
    """
    return list(db.scalars(
        select(Teacher).where(
            Teacher.semester_id == semester_id, Teacher.is_active.is_(True)
        ).order_by(Teacher.name)
    ))


def _school_items(
    pub: _Published, db: Session, semester_id: int, view: str,
) -> list[tuple[str, Grid]]:
    if view == "teacher":
        raw = [(t.name, teacher_grid(pub, t)) for t in _teachers(db, semester_id)]
    else:
        raw = [(f"{c.grade}年{c.name}", class_grid(pub, c)) for c in _classes(db, semester_id)]
    seen: dict[str, int] = {}
    items = []
    for name, grid in raw:
        clean = name.replace("/", "_").replace("\\", "_")
        seen[clean] = seen.get(clean, 0) + 1
        items.append((clean if seen[clean] == 1 else f"{clean}({seen[clean]})", grid))
    return items


def school_grids(
    db: Session, semester_id: int, view: str = "class",
) -> tuple[list[tuple[str, Grid]], Meta]:
    """全校每個班級(或每位在職教師)的課表,連同批次檔的檔名(不含副檔名),依序排好。

    總表 Excel、總表 PDF、批次 zip(Excel/PDF)共用這份清單,順序與檔名一致。
    同名的老師,第二位起檔名加「(2)」,免得 zip 裡互相蓋掉。
    """
    pub = _Published(db, semester_id)
    return _school_items(pub, db, semester_id, view), pub.meta()


# ── [本地修補] 全校總覽表:任教總表 + 空堂表(2026-12-11 用戶要求) ──
# 用戶要一張表睇全校星期一至五邊個喺邊班上課,同一張表睇每節邊啲
# 老師空堂(系統本身要入請假流程先有代課推薦,平時睇唔到邊節邊個空)。
# 兩張表只放教師版全校總表 Excel 最前兩個分頁,班級版唔出現;
# 批次 zip 逐個檔唔加,免得每份重複。PDF/HTML 逐張渲染唔包總覽表。

def _overview_periods(pub: _Published,
                      weekday: int) -> list[tuple[int, str, str, bool]]:
    """某日要列嘅節次:(period_no, 節次標籤, 時間, 係咪班主任課行)。
    第一節班主任課(period_no=2,08:10–08:25;星期三 08:00–08:10
    同早會格合併)要列(2026-12-11 用戶要求);正課節次全列,
    活動節(智藝/生命/喁喁語等固定用途格有配課嗰啲)都列;
    早會/小息/午膳/放學等保留行唔列。"""
    table = pub.default_table()
    if table is None:
        return []
    busy_slots = {(e.weekday, e.period_no + k)
                  for e in pub.entries for k in range(e.span)}
    out = []
    for p in sorted((p for p in table.periods if p.weekday == weekday),
                    key=lambda p: p.period_no):
        if p.period_no == 2 and p.type == PeriodType.homeroom.value:
            out.append((p.period_no, "1", _hhmm(p), True))
        elif p.type == PeriodType.regular.value \
                or (weekday, p.period_no) in busy_slots:
            out.append((p.period_no, _period_num(p.name) or p.name,
                        _hhmm(p), False))
    return out


def _teaching_overview_sheet(pub: _Published,
                             classes: list[ClassUnit]) -> _RawSheet:
    """全校任教總表:星期分段,行=節次,欄=每班(包括小班,跟宿主班後面),
    格=科目+自己班老師(大小班各顯示自己老師,同班級表一致),
    合教英文格加「+Mr Newman/+Miss Candy」,小班欄合教嗰節寫
    「英文/併入大班全英堂」;單雙週格一行一週。
    原生全英模式同班級表一致:宿主欄「全英授課/宿主老師/+NET名」、
    小班欄「全英授課/併入大班全英堂」(_class_entries 已組好),
    NET CSV 唔注入,唔會重複 +NET名或者將小班欄寫返做「英文」。"""
    # 每班 (weekday, period_no) → 格位清單(連堂逐節展開)
    placed: dict[int, dict[tuple[int, int], list[_EntryView]]] = {}
    for cls in classes:
        entries = _class_entries(
            [e for e in pub.entries if cls.id in e.class_ids], cls.name)
        slots: dict[tuple[int, int], list[_EntryView]] = {}
        for e in entries:
            for k in range(e.span):
                slots.setdefault((e.weekday, e.period_no + k), []).append(e)
        placed[cls.id] = slots
    # 原生全英模式:CSV 成份跳過(net_at 空,下面兩處注入自然唔行)
    net_at = {} if _pub_native_net(pub) else {
        (r["cls"], r["weekday"], r["period_no"]): r["net"]
        for r in pub.net_rows}

    sheet = _RawSheet(
        title="全校任教總表",
        subtitle="星期一至五各班任教老師(大小班各顯示自己班老師;"
                 "合教英文格標 +外教名;單/雙=單雙週輪流)",
        widths=[8, 13] + [13] * len(classes),
        freeze="C4")
    for wd in range(1, 6):
        sheet.section_rows.add(len(sheet.rows))
        sheet.rows.append([_WEEKDAYS[wd - 1]])
        sheet.header_rows.add(len(sheet.rows))
        sheet.rows.append(["節次", "時間", *[c.name for c in classes]])
        for pno, label, time, is_homeroom in _overview_periods(pub, wd):
            row = [label, time]
            for cls in classes:
                if is_homeroom:
                    # 第一節班主任課:每班班主任(小班=sc 班主任)帶自己班
                    hr = cls.homeroom_teacher.name \
                        if cls.homeroom_teacher else ""
                    row.append("\n".join(
                        x for x in ("班主任課", hr) if x))
                    continue
                here = placed[cls.id].get((wd, pno), [])
                alternating = sorted(
                    (x for x in here if x.week_parity),
                    key=lambda x: x.week_parity != "odd")
                if alternating:
                    lines = [f"{PARITY_SHORT[x.week_parity or '']} "
                             f"{x.subject} "
                             f"{x.teachers.replace(chr(10), ' ')}".strip()
                             for x in alternating]
                elif here:
                    e = here[-1]
                    # 原生全英 teachers 帶換行(宿主老師/+NET名),拆逐行
                    lines = [x for x in (e.subject,
                                         *e.teachers.split("\n")) if x]
                else:
                    lines = []
                host = _host_of_small(cls.name)
                if host is not None and lines and any(
                            w == wd and p == pno
                            and _same_class(c, host)
                            for c, w, p in net_at):
                    # 合教併班:小班欄唔顯示小班老師
                    lines = ["英文", _MERGED_NET_LABEL]
                    row.append("\n".join(lines))
                    continue
                net = next((v for (c, w, p), v in net_at.items()
                            if w == wd and p == pno
                            and _same_class(c, cls.name)), None)
                if net and lines and f"+{net}" not in lines:
                    lines.append(f"+{net}")
                row.append("\n".join(lines))
            sheet.rows.append(row)
    return sheet


def _free_period_sheet(pub: _Published,
                       teachers: list[Teacher]) -> _RawSheet:
    """空堂表:星期分段,行=節次,列出嗰節冇堂嘅老師,方便搵代課/
    調堂,唔使入請假流程先睇到。口徑:
    - 校長、外教唔列(唔入代課池);其餘在職老師全列,包括主任級、
      圖書館主任;班主任名後加 *。
    - 有堂包括大小班平行堂同活動堂(智藝/生命/喁喁語);例外係
      合教併班嗰節小班英文老師空堂(小班併入大班),計空堂。原生
      全英模式小班英文老師冇全英 entry,自然計空堂,唔使豁免;
      NET 照舊唔列入代課池。
    - 單雙週:兩週都空先算全空;淨係單週空寫「(單週空)」、
      淨係雙週空寫「(雙週空)」。
    - 只計正課堂表;早上支援/當值唔計入(嗰啲喺非正課時段)。"""
    pool = [t for t in teachers
            if t.name not in _NET_NAMES
            and getattr(t, "admin_title", None) != "校長"]
    busy: dict[tuple[int, int], dict[str, set[int]]] = {}
    merged_exempt = _merged_small_exempt(pub)
    for e in pub.entries:
        for k in range(e.span):
            pno = e.period_no + k
            slot = busy.setdefault((e.weekday, pno),
                                   {"odd": set(), "even": set()})
            ids = {tid for tid in e.teacher_ids
                   if (e.weekday, pno, e.assignment_id, tid)
                   not in merged_exempt}
            if e.week_parity in ("odd", "even"):
                slot[e.week_parity] |= ids
            else:
                slot["odd"] |= ids
                slot["even"] |= ids

    sheet = _RawSheet(
        title="空堂表",
        subtitle="每節冇堂嘅老師(* = 班主任;校長/外教不列;"
                 "(單週空)/(雙週空)=淨係嗰週空堂)",
        widths=[8, 13, 110, 8],
        freeze="C4", landscape=False)
    for wd in range(1, 6):
        sheet.section_rows.add(len(sheet.rows))
        sheet.rows.append([_WEEKDAYS[wd - 1]])
        sheet.header_rows.add(len(sheet.rows))
        sheet.rows.append(["節次", "時間", "空堂老師", "人數"])
        for pno, label, time, is_homeroom in _overview_periods(pub, wd):
            if is_homeroom:
                # 第一節班主任課:班主任(包括小班班主任)全部有事,
                # 空堂=非班主任(校長/外教照舊唔列)
                free = [t.name for t in pool
                        if t.id not in pub.homeroom_by_teacher]
                sheet.rows.append(
                    [label, time, "、".join(free), str(len(free))])
                continue
            slot = busy.get((wd, pno), {"odd": set(), "even": set()})
            free = []
            for t in pool:
                odd_free = t.id not in slot["odd"]
                even_free = t.id not in slot["even"]
                if not (odd_free or even_free):
                    continue
                name = t.name + ("*" if t.id in pub.homeroom_by_teacher
                                 else "")
                if odd_free and not even_free:
                    name += "(單週空)"
                elif even_free and not odd_free:
                    name += "(雙週空)"
                free.append(name)
            sheet.rows.append([label, time, "、".join(free), str(len(free))])
    return sheet


def _overview_sheets(pub: _Published, db: Session,
                     semester_id: int) -> list[_RawSheet]:
    return [
        _teaching_overview_sheet(pub, _classes(db, semester_id)),
        _free_period_sheet(pub, _teachers(db, semester_id)),
    ]


def school_workbook(db: Session, semester_id: int, view: str = "class") -> bytes:
    """全校總表:一個 Excel 檔,每個班級(或每位教師)一個分頁。

    [本地修補] 全校任教總表同空堂表只放教師版總表最前兩個分頁,
    班級版全校課表總表唔出現(用戶 2026-12-11 要求)。"""
    pub = _Published(db, semester_id)
    items = _school_items(pub, db, semester_id, view)
    extra = _overview_sheets(pub, db, semester_id) if view == "teacher" else None
    return grids_to_xlsx([g for _, g in items], pub.meta(),
                         extra_sheets=extra)


def zip_files(files: list[tuple[str, bytes]]) -> bytes:
    """把 (檔名, 內容) 打包成 zip。"""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files:
            z.writestr(name, data)
    return buf.getvalue()


def batch_zip(db: Session, semester_id: int, view: str = "class") -> bytes:
    """批次匯出:每個班級(或每位教師)各一個 Excel 檔,打包成 zip。

    PDF 版要派到 worker 渲染,由 api 層組合(`school_grids` + `grid_to_html` + `zip_files`)。
    """
    items, meta = school_grids(db, semester_id, view)
    return zip_files([(f"{name}.xlsx", grids_to_xlsx([g], meta)) for name, g in items])


def class_batch_zip(db: Session, semester_id: int) -> bytes:
    """批次匯出全部班級(保留舊名稱,供既有呼叫端使用)。"""
    return batch_zip(db, semester_id, "class")


# ── Excel 渲染 ──────────────────────────────────────────────
def _safe_sheet_title(title: str, used: set[str]) -> str:
    # Excel 分頁名 ≤31 字、不可含 : \ / ? * [ ]
    clean = title
    for ch in ':\\/?*[]':
        clean = clean.replace(ch, " ")
    clean = clean[:28].strip() or "課表"
    name, i = clean, 1
    while name in used:
        name = f"{clean[:26]}~{i}"
        i += 1
    used.add(name)
    return name


def _label(row: Row, sep: str) -> str:
    """節次欄:「第一節」下一行寫時間(v1.9.1;組長:印出來看不到時間)。"""
    return f"{row.label}{sep}{row.time}" if row.time else row.label


def _period_num(label: str) -> str:
    """[本地修補 v2] Excel 節次欄跟學校印製課表只印數字:「第N課」→ N;
    早會/小息/午膳/放學等非課堂行留空。"""
    if label.startswith("第") and label.endswith("課"):
        mid = label[1:-1]
        if mid.isdigit():
            return mid
    return ""


# 列高(點):上課節次照最多幾行算、整本活頁簿一致,每張印出來一樣長(v1.9.1)
_LINE_PT = 15
_REST_PT = 32


def grids_to_xlsx(grids: list[Grid], meta: Meta,
                  extra_sheets: list[_RawSheet] | None = None) -> bytes:
    """每張 Grid 一個分頁;extra_sheets(全校總覽表)排喺最前。

    連堂一節一格、不合併;上課節次的列高固定(格子最多幾行就留幾行,至少三行:
    科目、老師、教室),A4 直式縮成一頁,每張印出來一樣長(v1.9.1)。
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    wb.remove(wb.active)
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    head_fill = PatternFill("solid", fgColor="E8E8E8")
    shade = PatternFill("solid", fgColor="F5F5F5")
    used: set[str] = set()
    most = max([3, *(len(c.lines) for g in grids for r in g.rows if r.is_regular for c in r.cells)])
    regular_pt = most * _LINE_PT + 6

    # [本地修補] 全校總覽表(任教總表/空堂表)排最前兩個分頁
    for raw in extra_sheets or []:
        ws = wb.create_sheet(_safe_sheet_title(raw.title, used))
        ws.append([raw.title])
        ws.append([f"{meta.school_name}　{meta.semester_label}　"
                   f"列印日:{meta.printed_on}　{raw.subtitle}"])
        ws["A1"].font = Font(bold=True, size=14)
        for i, values in enumerate(raw.rows):
            ws.append(values)
            r = ws.max_row
            lines = max([1, *(str(v).count("\n") + 1 for v in values)])
            # 空堂名單一格好長:按欄寬估行數撐高列高,唔好截斷
            wrap_lines = max(
                [lines] + [len(str(v)) // 55 + 1 for v in values[2:]])
            ws.row_dimensions[r].height = max(18, wrap_lines * _LINE_PT + 4)
            for c in ws[r]:
                c.alignment = center
                c.border = border
                if i in raw.section_rows:
                    c.font = Font(bold=True, size=13)
                    c.fill = PatternFill("solid", fgColor="D9D9D9")
                    c.alignment = Alignment(horizontal="left",
                                            vertical="center")
                elif i in raw.header_rows:
                    c.font = Font(bold=True)
                    c.fill = head_fill
        for col, width in enumerate(raw.widths, start=1):
            ws.column_dimensions[get_column_letter(col)].width = width
        ws.freeze_panes = raw.freeze
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.paperSize = ws.PAPERSIZE_A3 if raw.landscape \
            else ws.PAPERSIZE_A4
        ws.page_setup.orientation = "landscape" if raw.landscape \
            else "portrait"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.print_title_cols = "A:B"

    for grid in grids:
        ws = wb.create_sheet(_safe_sheet_title(grid.title, used))
        ws.append([grid.title])
        ws.append([f"{meta.school_name}　{meta.semester_label}　列印日:{meta.printed_on}"])
        ws["A1"].font = Font(bold=True, size=14)
        # [本地修補 v2] 星期三有自己的節次/時間欄:「週三」表頭橫跨時間+堂兩欄,
        # 星期三節次欄自己一個表頭(跟學校印製課表的格式)
        with_wed = grid.num_weekdays == 5 and any(r.wed_no or r.wed_time for r in grid.rows)
        # [本地修補 v2] 班級課表表頭加一行:左邊班別、右邊班主任(跟學校印製課表)
        if grid.homeroom_name:
            ncols = 9 if with_wed else grid.num_weekdays + 2
            ws.append([f"班別:{grid.class_label}"])
            hr_cell = ws.cell(row=ws.max_row, column=ncols)
            hr_cell.value = f"班主任:{grid.homeroom_name}老師"
            hr_cell.alignment = Alignment(horizontal="right", vertical="center")
        names = grid.weekday_names
        # [本地修補 v2] 主節次欄跟學校印製課表拆做兩欄:節次 + 時間
        if with_wed:
            header = ["節次", "時間", names[0], names[1], "節次", names[2], "", *names[3:]]
        else:
            header = ["節次", "時間", *names]
        ws.append(header)
        if with_wed:
            ws.merge_cells(start_row=ws.max_row, start_column=6,
                           end_row=ws.max_row, end_column=7)
        head_row = ws.max_row
        for c in ws[head_row]:
            c.font = Font(bold=True)
            c.fill = head_fill
            c.alignment = center
            c.border = border
        # [本地修補 v2] 左上角跟學校印製課表:節次格直排「節/次」;
        # 時間格做斜線格(右上「星期」、左下「時間」)
        ws.cell(row=head_row, column=1).value = "節\n次"
        corner = ws.cell(row=head_row, column=2)
        corner.value = "　　　星期\n時間"
        corner.alignment = Alignment(wrap_text=True, vertical="center",
                                     horizontal="left")
        corner.border = Border(left=thin, right=thin, top=thin, bottom=thin,
                               diagonal=thin, diagonalDown=True)

        excel_rows: list[int] = []
        for row in grid.rows:
            values = [_period_num(row.label), row.time]
            for ci, cell in enumerate(row.cells):
                if with_wed and ci == 2:
                    values += [row.wed_no, row.wed_time]
                values.append("\n".join(cell.lines) if cell.lines else "")
            ws.append(values)
            r = ws.max_row
            excel_rows.append(r)
            ws.row_dimensions[r].height = (
                row.height_pt if row.height_pt is not None
                else regular_pt if row.is_regular else _REST_PT)
            for ci, c in enumerate(ws[r]):
                c.alignment = center
                c.border = border
                if ci <= 1 or not row.is_regular:
                    c.fill = shade

        # [本地修補 v2] 星期三節次欄:班主任課喺資料入面佔上下兩格,
        # 節次格跟學校印製課表上下合併(編號只出一次)
        if with_wed:
            for i in range(len(grid.rows) - 1):
                r0, r1 = grid.rows[i], grid.rows[i + 1]
                if (r0.wed_no and not r1.wed_no and len(r0.cells) > 2
                        and len(r1.cells) > 2
                        and r0.cells[2].lines == ("班主任課",)
                        and r1.cells[2].lines == ("班主任課",)):
                    ws.merge_cells(start_row=excel_rows[i], start_column=5,
                                   end_row=excel_rows[i + 1], end_column=5)
                    ws.cell(row=excel_rows[i], column=5).alignment = center
                    break

        ws.column_dimensions["A"].width = 8
        ncols_total = 2 + grid.num_weekdays + (2 if with_wed else 0)
        for col in range(2, ncols_total + 1):
            ws.column_dimensions[get_column_letter(col)].width = 16
        ws.column_dimensions["B"].width = 13
        if with_wed:
            ws.column_dimensions["E"].width = 6
            ws.column_dimensions["F"].width = 13
        ws.freeze_panes = ws.cell(row=head_row + 1, column=3)
        # A4 直式、縮成一頁:每張印出來一樣大
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = "portrait"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.print_options.horizontalCentered = True

    if not wb.sheetnames:  # 全空:給一張空白頁避免壞檔
        wb.create_sheet("課表")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ── HTML 渲染(供 worker 轉 PDF/PNG)─────────────────────────
def _esc(s: str) -> str:
    return (s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;"))


def grid_to_html(grid: Grid, meta: Meta) -> str:
    """單一對象的 A4 直式課表 HTML。中文由 worker 映像內嵌的 Noto CJK 呈現。"""
    head_cells = "".join(f"<th>{_esc(w)}</th>" for w in grid.weekday_names)
    subtitle = (f"{_esc(meta.school_name)}　{_esc(meta.semester_label)}　"
                f"{_esc(meta.timetable_name)}　列印日:{meta.printed_on}")
    body_rows = []
    for row in grid.rows:
        # [本地修補] 早上專行時間兩行寫,換行要變 <br> 先唔會截斷
        time = (f'<div class="time">{_esc(row.time).replace(chr(10), "<br>")}</div>'
                if row.time else "")
        tds = [f'<th class="pno">{_esc(row.label)}{time}</th>']
        for cell in row.cells:
            cls = "cell" if row.is_regular else "cell rest"
            # [本地修補] 早上專行加高,時間同當值/支援兩行內容完整顯示
            style = ' style="height:44px"' if row.height_pt else ""
            inner = "<br>".join(_esc(x) for x in cell.lines)
            tds.append(f'<td class="{cls}"{style}>{inner}</td>')
        body_rows.append(f"<tr>{''.join(tds)}</tr>")
    return f"""<!doctype html><html><head><meta charset="utf-8"><style>
@page {{ size: A4 portrait; margin: 14mm; }}
* {{ font-family: "Noto Sans CJK TC", "Noto Sans TC", sans-serif; }}
h1 {{ font-size: 18px; text-align: center; margin: 0 0 4px; }}
.meta {{ text-align: center; font-size: 12px; color: #444; margin-bottom: 10px; }}
table {{ border-collapse: collapse; width: 100%; table-layout: fixed; }}
th, td {{ border: 1px solid #333; padding: 4px; text-align: center; font-size: 12px;
  vertical-align: middle; word-break: break-all; }}
thead th {{ background: #e8e8e8; }}
.pno {{ background: #f2f2f2; width: 72px; font-size: 11px; }}
.pno .time {{ font-weight: normal; font-size: 10px; color: #555; }}
td.cell {{ height: 54px; }}
td.rest {{ height: 30px; background: #f7f7f7; color: #888; }}
</style></head><body>
<h1>{_esc(grid.title)}</h1>
<div class="meta">{subtitle}</div>
{f'<div class="meta">班別:{_esc(grid.class_label)}　班主任:{_esc(grid.homeroom_name)}老師</div>' if grid.homeroom_name else ''}
<table><thead><tr><th class="pno">節次</th>{head_cells}</tr></thead>
<tbody>{''.join(body_rows)}</tbody></table>
</body></html>"""
