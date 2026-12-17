#!/usr/bin/env python3
"""香港用語改名修補:導師→班主任、代導→代班主任、國小→小學、國中→中學、學期→學段。

用法:喺 repo 根目錄(D:\\Course_Scheduling_System)行
    python hk_terms_patch.py            # 真改
    python hk_terms_patch.py --dry-run  # 只睇會改邊啲檔,唔寫入

做嘅嘢:
1. frontend/src 同 backend/app 入面所有用戶可見字眼(介面標籤、錯誤訊息、
   匯入範本、匯出標籤)逐字替換。代碼識別名係英文,唔受影響;
   註解入面嘅舊字眼一併換,保持一致。測試檔(*.test.*)唔郁。
2. 匯入學制新舊名都認:「小學/國小」同「中學/國中」都可以寫,舊 Excel 唔使改。
3. 中學(junior_high)最高年級由 3 改 6(香港中學六年制):
   開新學期進位嗰陣中四至中六唔會俾系統當畢業唔複製。小學維持 6。
4. 學年顯示轉香港寫法:115 學年度顯示做「2026-2027 學年度」。
   只改顯示標籤(學期清單、調課單/巡堂表標題);資料庫同輸入照舊用 115。
   建立/複製學期同開學精靈嘅學年度輸入框標籤即時換算:
   輸入 N 就顯示「= (N+1911)-(N+1912) 學年度」,打字即刻跟住變。
5. 學期改稱學段(用戶 2026-12-17):顯示字眼「學期」→「學段」
   (學年度/學年唔郁);寒假輔導(term 3)改做正規「第 3 學段」:
   日期唔必填、唔再禁同其他學段重疊、配課照正規學段計應授/超鐘點;
   暑期輔導(term 4)保留輔導待遇不變。

冪等:重行第二次冇嘢改。作者更新之後合併有衝突或者新版加返舊字眼,
重行一次就得。

注意:行之前最好 git commit 或者備份一次,改錯可以還原。
改完要重建先生效:docker compose up -d --build
"""

import re
import sys
from pathlib import Path

# 替換次序重要:長詞先換,免得「國中小」變「小學中」、「代導教師」變「代班主任教師」
REPLACEMENTS = [
    ("寒暑假輔導", "暑期輔導"),
    ("寒假輔導", "第 3 學段"),
    ("國中小", "中小學"),
    ("代導教師", "代班主任"),
    ("代導", "代班主任"),
    ("導師", "班主任"),
    ("國小", "小學"),
    ("國中", "中學"),
    ("學期", "學段"),
]

SCAN_DIRS = ["frontend/src", "backend/app"]
TEXT_SUFFIXES = {".vue", ".ts", ".js", ".py", ".json", ".html", ".css"}
SKIP_PARTS = {"__pycache__", "node_modules"}


def is_test_file(path: Path) -> bool:
    return ".test." in path.name or path.name.startswith("test_")


def patch_text(text: str) -> tuple[str, int]:
    total = 0
    for old, new in REPLACEMENTS:
        count = text.count(old)
        if count:
            text = text.replace(old, new)
            total += count
    return text, total


def patch_importer_aliases(text: str) -> tuple[str, int]:
    """匯入學制:新名之外保留舊名做別名,舊 Excel 照樣匯入到。"""
    added = 0
    aliases = [
        ('"小學": ClassTrack.elementary,', '"國小": ClassTrack.elementary,'),
        ('"中學": ClassTrack.junior_high,', '"國中": ClassTrack.junior_high,'),
    ]
    for anchor, alias in aliases:
        if anchor in text and alias not in text:
            text = text.replace(anchor, anchor + "\n    " + alias, 1)
            added += 1
    return text, added


def patch_max_grade(text: str) -> tuple[str, int]:
    """中學最高年級 3→6(只改 semester_copy TRACK_MAX_GRADE 嗰行)。"""
    pattern = re.compile(r"(ClassTrack\.junior_high\.value:\s*)3\b")
    text, count = pattern.subn(r"\g<1>6", text)
    return text, count


def patch_year_display(text: str, rel: str) -> tuple[str, int]:
    """學年顯示:115 → 2026-2027 學年度(只改標籤,DB/輸入不變)。"""
    count = 0
    if rel == "backend/app/models/semester.py":
        pairs = [
            ('return f"{self.academic_year} 學年度{TERM_NAMES[self.term]}"',
             'return f"{self.academic_year + 1911}-{self.academic_year + 1912} 學年度{TERM_NAMES[self.term]}"'),
            ('return f"{self.academic_year} 學年度第 {self.term} 學期"',
             'return f"{self.academic_year + 1911}-{self.academic_year + 1912} 學年度第 {self.term} 學段"'),
            ('return f"{self.academic_year} 學年度第 {self.term} 學段"',
             'return f"{self.academic_year + 1911}-{self.academic_year + 1912} 學年度第 {self.term} 學段"'),
        ]
    elif rel == "backend/app/services/slip_layout.py":
        pairs = [
            ('return f"{school}{sem.academic_year}學年{TERM_NAMES[sem.term]}"',
             'return f"{school} {sem.academic_year + 1911}-{sem.academic_year + 1912}學年度{TERM_NAMES[sem.term]}"'),
            ('return f"{school}{sem.academic_year}學年第{_TERM_CN.get(sem.term, str(sem.term))}學期"',
             'return f"{school} {sem.academic_year + 1911}-{sem.academic_year + 1912}學年度第{_TERM_CN.get(sem.term, str(sem.term))}學段"'),
            ('return f"{school}{sem.academic_year}學年第{_TERM_CN.get(sem.term, str(sem.term))}學段"',
             'return f"{school} {sem.academic_year + 1911}-{sem.academic_year + 1912}學年度第{_TERM_CN.get(sem.term, str(sem.term))}學段"'),
        ]
    elif rel == "frontend/src/views/settings/Semesters.vue":
        # 即時換算標籤:輸入 N 顯示 = (N+1911)-(N+1912) 學年度。
        # 舊靜態提示版同未改版都認;改完嘅標籤唔會再中任何一條(冪等)
        pairs = [
            ("<n-text>學年度（115 = 2026-2027 學年度）</n-text>",
             "<n-text>學年度（= {{ (form.academic_year ?? 115) + 1911 }}-{{ (form.academic_year ?? 115) + 1912 }} 學年度）</n-text>"),
            ("<n-text>學年度</n-text>",
             "<n-text>學年度（= {{ (form.academic_year ?? 115) + 1911 }}-{{ (form.academic_year ?? 115) + 1912 }} 學年度）</n-text>"),
            ("<n-text>目標學年度（115 = 2026-2027 學年度）</n-text>",
             "<n-text>目標學年度（= {{ (copyForm.academic_year ?? 115) + 1911 }}-{{ (copyForm.academic_year ?? 115) + 1912 }} 學年度）</n-text>"),
            ("<n-text>目標學年度</n-text>",
             "<n-text>目標學年度（= {{ (copyForm.academic_year ?? 115) + 1911 }}-{{ (copyForm.academic_year ?? 115) + 1912 }} 學年度）</n-text>"),
        ]
    elif rel == "frontend/src/views/wizard/Wizard.vue":
        pairs = [
            ("<n-text>學年度</n-text>",
             "<n-text>學年度（= {{ (year ?? 115) + 1911 }}-{{ (year ?? 115) + 1912 }} 學年度）</n-text>"),
        ]
    else:
        return text, 0
    for old, new in pairs:
        if old in text:
            text = text.replace(old, new)
            count += 1
    return text, count


def patch_term3_regular(text: str, rel: str) -> tuple[str, int]:
    """term 3 由寒假輔導改正規第 3 學段:輔導待遇只剩 term 4 暑期輔導。

    後端 TUTORING_TERMS 係日期必填/重疊禁令/應授計法嘅總開關;
    前端 isTutoringTerm 控制複製學段日期處理同提示。排序推估日改 5 月
    (第三學段約 5 月開始,排喺第 2 學段之後)。
    複製對話框嘅 canCopySchedule 原本寫死第 1→第 2 學段先俾複製配課/
    課表(v1.9.4),第 3 學段成段唔顯示;改做同學年、正規學段之間
    (暑期輔導除外)、唔進位就俾複製,後端本身冇學段限制。
    openCopy 預設目標一併改:第 1→2、第 2→3 同學年帶配課,
    第 3→下學年第 1 學段進位。
    """
    count = 0
    if rel == "backend/app/models/semester.py":
        pairs = [
            ("TUTORING_TERMS = frozenset({TERM_WINTER, TERM_SUMMER})",
             "TUTORING_TERMS = frozenset({TERM_SUMMER})"),
            ("TERM_WINTER: date(ad + 1, 1, 20)",
             "TERM_WINTER: date(ad + 1, 5, 1)"),
        ]
    elif rel == "frontend/src/api/semesters.ts":
        pairs = [
            ("export const isTutoringTerm = (term: number) => term === 3 || term === 4",
             "export const isTutoringTerm = (term: number) => term === 4"),
        ]
    elif rel == "frontend/src/views/settings/Semesters.vue":
        pairs = [
            # 配課/課表複製唔再寫死 1→2:同學年正規學段之間都得(1→3、2→3),
            # 暑期輔導(term 4)照舊唔顯示
            ("  return !!src && src.term === 1 && f.term === 2 && f.academic_year === src.academic_year\n"
             "    && !f.grade_promotion && f.classes && f.subjects && f.teachers",
             "  return !!src && !isTutoringTerm(src.term) && !isTutoringTerm(f.term)\n"
             "    && f.academic_year === src.academic_year\n"
             "    && !f.grade_promotion && f.classes && f.subjects && f.teachers"),
            # 複製預設目標:第 2 學段去同學年第 3 學段,第 3 學段去下學年第 1 學段
            ("  const nextTerm = sem.term === 1\n",
             "  const nextTerm = sem.term === 1 || sem.term === 2\n"),
            ("    term: nextTerm ? 2 : sem.term,\n",
             "    term: nextTerm ? sem.term + 1 : sem.term === 3 ? 1 : sem.term,\n"),
        ]
    else:
        return text, 0
    for old, new in pairs:
        if old in text:
            text = text.replace(old, new)
            count += 1
    return text, count


def main() -> int:
    dry_run = "--dry-run" in sys.argv[1:]
    root = Path.cwd()
    for d in SCAN_DIRS:
        if not (root / d).is_dir():
            print(f"[錯誤] 搵唔到 {d},請喺 repo 根目錄行呢個腳本。")
            return 1

    print("香港用語改名:導師→班主任、代導→代班主任、國小→小學、國中→中學、學期→學段、第3學段正規化、115學年顯示2026-2027學年度")
    if dry_run:
        print("(--dry-run:只列出會改嘅檔,唔寫入)")
    else:
        print("提醒:改之前最好 git commit 或者備份一次。")

    changed_files = 0
    total_replacements = 0
    for scan_dir in SCAN_DIRS:
        for path in sorted((root / scan_dir).rglob("*")):
            if not path.is_file() or path.suffix not in TEXT_SUFFIXES:
                continue
            if SKIP_PARTS & set(path.parts) or is_test_file(path):
                continue
            try:
                original = path.read_text(encoding="utf-8")
            except (UnicodeDecodeError, OSError):
                continue
            rel = path.relative_to(root).as_posix()
            source = original
            if rel == "backend/app/services/importer.py":
                # 保護舊名別名行,免得通用替換將佢改返做新名(冪等);
                # 未改過嘅版本冇新名行,就唔保護,俾通用替換照改
                if '"小學": ClassTrack.elementary,' in source:
                    source = source.replace(
                        '"國小": ClassTrack.elementary,', '"\ue000": ClassTrack.elementary,')
                if '"中學": ClassTrack.junior_high,' in source:
                    source = source.replace(
                        '"國中": ClassTrack.junior_high,', '"\ue001": ClassTrack.junior_high,')
            text, count = patch_text(source)
            if rel == "backend/app/services/importer.py":
                text = text.replace("\ue000", "國小").replace("\ue001", "國中")
                text, added = patch_importer_aliases(text)
                count += added
            if rel == "backend/app/services/semester_copy.py":
                text, added = patch_max_grade(text)
                count += added
            text, added = patch_year_display(text, rel)
            count += added
            text, added = patch_term3_regular(text, rel)
            count += added
            if text != original:
                changed_files += 1
                total_replacements += count
                print(f"  {rel}: {count} 處")
                if not dry_run:
                    path.write_text(text, encoding="utf-8")

    if changed_files == 0:
        print("冇嘢要改(已經改過,或者呢個版本冇舊字眼)。")
    else:
        verb = "會改" if dry_run else "改咗"
        print(f"{verb} {changed_files} 個檔,共 {total_replacements} 處。")
        if not dry_run:
            print("下一步:docker compose up -d --build 重建,介面先會顯示新名。")
            print("匯入 Excel 寫「小學/中學」或者舊名「國小/國中」都得。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
