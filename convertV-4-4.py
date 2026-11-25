import os
import re
import json
import pandas as pd
import numpy as np
import tkinter as tk
from tkinter import messagebox, ttk, filedialog
from openpyxl import load_workbook


# ==============================================================
#  Константы
# ==============================================================
TYPE_MAP = {
    'dc': 'DC', 'hc': 'HC', 'ref': 'RF', 'rf': 'RF',
    'tk': 'TK', 'ot': 'OT', 'fr': 'FR', 'reefer': 'RF',
}
DEFAULT_SEPARATORS = ['/', ';', '|', '、', '\\']

INCOTERMS_MAP = {
    'FIFO': ('FI', 'FO'),
    'FILO': ('FI', 'LO'),
    'LIFO': ('LI', 'FO'),
    'LILO': ('LI', 'LO'),
}
INCOTERM_TERMS = ('FIFO', 'FILO', 'LIFO', 'LILO')

AMETIST_TYPE_MAP = {
    "20'DV":           {"size": "20", "type": "DC"},
    "40'HC":           {"size": "40", "type": "HC"},
    "40'REEF PLUGGED": {"size": "40", "type": "RF"},
    "40'REEF":         {"size": "40", "type": "RF"},
    "20'TC":           {"size": "20", "type": "TK"},
    "20'FR IN-GAUGE":  {"size": "20", "type": "FR"},
    "20'FR":           {"size": "20", "type": "FR"},
    "40'OT IN-GAUGE":  {"size": "40", "type": "OT"},
    "40'OT":           {"size": "40", "type": "OT"},
}

COLUMN_MAPPING_FILE = "column_mapping.json"
PORTS_MAPPING_FILE = "ports_mapping.json"
SETTINGS_FILE = "settings.json"

KNOWN_ROLES = {
    'port', 'pol', 'pod', 'line', 'special', 'rate',
    'rate_dynamic', 'container_type', 'container_owner',
    'container_size', 'start_date', 'end_date',
    'incoterms', 'pol_terms', 'pod_terms',
}


# ==============================================================
#  Логирование
# ==============================================================
log_widget = None


def log(msg):
    print(msg)
    if log_widget is not None:
        try:
            log_widget.configure(state='normal')
            log_widget.insert(tk.END, str(msg) + "\n")
            log_widget.see(tk.END)
            log_widget.configure(state='disabled')
            log_widget.update_idletasks()
        except Exception:
            pass


# ==============================================================
#  Числа и даты
# ==============================================================
def clean_number(value) -> float:
    if value is None:
        return np.nan
    try:
        if pd.isna(value):
            return np.nan
    except (TypeError, ValueError):
        pass

    s = str(value).strip()
    if s == "" or s.lower() in {"nan", "none", "null", "-"}:
        return np.nan

    s = re.sub(r"[^\d\-.,\s]", "", s)
    s = s.replace(" ", "").replace("\u00a0", "").replace("\u202f", "")
    if not s or s in {"-", ".", ","}:
        return np.nan

    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        parts = s.split(",")
        if len(parts[-1]) == 3 and len(parts) > 1:
            s = s.replace(",", "")
        else:
            s = s.replace(",", ".")

    try:
        return float(s)
    except ValueError:
        return np.nan


def format_date_value(v):
    """Приводит дату к 'YYYY-MM-DD'. Пустые и NaN → ''."""
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    try:
        if hasattr(v, 'strftime'):
            return v.strftime('%Y-%m-%d')
    except Exception:
        pass
    return str(v).strip()


# ==============================================================
#  Инкотермс (условия фрахта)
# ==============================================================
def parse_incoterm(value):
    """'LIFO' / 'LIFO (incl. ...)' → ('LI', 'FO') или (None, None)."""
    if value is None:
        return None, None
    try:
        if pd.isna(value):
            return None, None
    except (TypeError, ValueError):
        pass
    s = str(value).strip().upper()
    if not s:
        return None, None
    if s in INCOTERMS_MAP:
        return INCOTERMS_MAP[s]
    for term, pair in INCOTERMS_MAP.items():
        if re.search(rf'(?<![A-Z]){term}(?![A-Z])', s):
            return pair
    return None, None


def extract_incoterm_from_name(name):
    """Ищет FIFO/FILO/LIFO/LILO в имени колонки → ('LI', 'FO') или (None, None)."""
    return parse_incoterm(name)


# ==============================================================
#  Парсер типа контейнера
# ==============================================================
def _normalize_type_entry(entry):
    if isinstance(entry, dict):
        return {
            'size': str(entry.get('size', '')),
            'type': str(entry.get('type', '')),
            'owner': str(entry.get('owner', '')),
        }
    return {'size': '', 'type': '', 'owner': ''}


def parse_container_type(text, type_map=None):
    """Извлекает size/type/owner из строки типа контейнера."""
    empty = {'size': '', 'type': '', 'owner': ''}
    if text is None:
        return empty
    try:
        if pd.isna(text):
            return empty
    except (TypeError, ValueError):
        pass
    s = str(text).strip()
    if not s:
        return empty

    if type_map:
        if s in type_map:
            return _normalize_type_entry(type_map[s])
        s_upper = s.upper()
        s_norm = re.sub(r"[\s'’`\"\-]+", "", s_upper)
        for k, v in type_map.items():
            k_upper = k.upper()
            if k_upper == s_upper:
                return _normalize_type_entry(v)
            if re.sub(r"[\s'’`\"\-]+", "", k_upper) == s_norm:
                return _normalize_type_entry(v)

    size = ''
    m_size = re.search(r"(?<!\d)(\d{2})(?!\d)", s)
    if m_size:
        size = m_size.group(1)

    code_alias = {'GP': 'DC', 'DV': 'DC', 'HQ': 'HC', 'PW': 'HC'}
    cont_type = ''
    m_type = re.search(r"(?:^|[^A-Z])(DC|HC|RF|TK|OT|FR|GP|DV|HQ|PW)(?:[^A-Z]|$)",
                       s.upper())
    if m_type:
        code = m_type.group(1).upper()
        cont_type = code_alias.get(code, code)

    owner = ''
    s_upper = s.upper()
    if re.search(r"\bSOC\b", s_upper):
        owner = 'SOC'
    elif re.search(r"\bCOC\b", s_upper):
        owner = 'COC'

    return {'size': size, 'type': cont_type, 'owner': owner}


# ==============================================================
#  Замена формул значениями
# ==============================================================
def has_any_formulas(path, sheet_name=None):
    try:
        wb = load_workbook(path, data_only=False, read_only=True)
    except Exception:
        return False
    try:
        try:
            sheet = wb[sheet_name] if sheet_name else wb.active
        except KeyError:
            return False
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    return True
        return False
    finally:
        try:
            wb.close()
        except Exception:
            pass


def _convert_via_excel_com(path):
    try:
        import win32com.client
    except ImportError:
        return False, "pywin32 не установлен (pip install pywin32)"

    abspath = os.path.abspath(path)
    base, ext = os.path.splitext(abspath)
    temp_save = base + ".values_tmp" + ext

    excel = None
    wb = None
    ok = False
    err = None

    try:
        excel = win32com.client.Dispatch("Excel.Application")
        for attr, val in (('Visible', False), ('DisplayAlerts', False)):
            try:
                setattr(excel, attr, val)
            except Exception:
                pass
        try:
            excel.Application.CalculateBeforeSave = True
        except Exception:
            pass

        wb = excel.Workbooks.Open(abspath)
        try:
            wb.Application.CalculateFullRebuild()
        except Exception:
            pass

        xlCellTypeFormulas = -4123
        for sheet in wb.Worksheets:
            try:
                formula_cells = sheet.UsedRange.SpecialCells(xlCellTypeFormulas)
                formula_cells.Value = formula_cells.Value
            except Exception:
                pass

        wb.SaveAs(temp_save)
        ok = True

    except Exception as e:
        err = f"{type(e).__name__}: {e}"
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass

    import time
    time.sleep(0.3)

    if os.path.exists(temp_save):
        try:
            still_has_formulas = has_any_formulas(temp_save)
        except Exception:
            still_has_formulas = True

        if not still_has_formulas:
            try:
                os.replace(temp_save, abspath)
                if ok:
                    return True, "ok"
                log(f"   ℹ Excel вернул ошибку ({err}), но временный файл валиден — используем его")
                return True, "via temp save (recovered)"
            except Exception as e_replace:
                return False, (
                    f"{err or 'ошибка сохранения'}; "
                    f"не удалось подменить оригинал: {e_replace}. "
                    f"Готовый файл: {os.path.basename(temp_save)}"
                )
        else:
            try:
                os.remove(temp_save)
            except Exception:
                pass

    return False, err or "неизвестная ошибка"


def _recalc_via_libreoffice(path):
    import subprocess, shutil, tempfile

    soffice = (shutil.which("soffice") or shutil.which("soffice.exe")
               or r"C:\Program Files\LibreOffice\program\soffice.exe")
    if not soffice or not os.path.exists(soffice):
        return False, "LibreOffice не найден"

    tmpdir = tempfile.mkdtemp(prefix="recalc_")
    try:
        abspath = os.path.abspath(path)
        result = subprocess.run(
            [soffice, "--headless", "--calc",
             "--convert-to", "xlsx", "--outdir", tmpdir, abspath],
            capture_output=True, timeout=180
        )
        if result.returncode != 0:
            return False, f"код {result.returncode}"
        base = os.path.basename(abspath)
        produced = os.path.join(tmpdir, os.path.splitext(base)[0] + ".xlsx")
        if not os.path.exists(produced):
            return False, "выходной файл не создан"
        shutil.move(produced, abspath)
        return True, "ok"
    except Exception as e:
        return False, f"{type(e).__name__}: {e}"
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def _replace_formulas_with_values_openpyxl(path):
    try:
        wb_values = load_workbook(path, data_only=True)
        wb_formulas = load_workbook(path, data_only=False)
    except Exception as e:
        log(f"   ⚠ Не удалось открыть файл для замены формул: {e}")
        return

    try:
        for sheet_name in wb_formulas.sheetnames:
            ws_f = wb_formulas[sheet_name]
            ws_v = wb_values[sheet_name]
            for row in ws_f.iter_rows():
                for cell in row:
                    if isinstance(cell.value, str) and cell.value.startswith('='):
                        try:
                            cached = ws_v[cell.coordinate].value
                        except Exception:
                            cached = None
                        if cached is not None:
                            cell.value = cached
        wb_formulas.save(path)
    finally:
        try:
            wb_formulas.close()
        except Exception:
            pass
        try:
            wb_values.close()
        except Exception:
            pass


def convert_formulas_to_values(path, sheet_name=None):
    if not has_any_formulas(path, sheet_name):
        log("   ✅ Формул в файле нет — шаг пропущен.")
        return True

    log("   ⚠ В файле есть формулы. Пробую заменить их значениями...")

    log("   Попытка 1: Excel (pywin32)...")
    ok, msg = _convert_via_excel_com(path)
    if ok:
        log("   ✅ Формулы заменены значениями через Excel.")
        return True
    log(f"   ⚠ Excel: {msg}")

    log("   Попытка 2: LibreOffice headless...")
    ok, msg = _recalc_via_libreoffice(path)
    if ok:
        log("   ✅ Пересчитано через LibreOffice. Заменяю формулы значениями...")
        _replace_formulas_with_values_openpyxl(path)
        log("   ✅ Формулы заменены значениями.")
        return True
    log(f"   ⚠ LibreOffice: {msg}")

    log("   ❌ Автозамена не удалась. Спрашиваю пользователя.")

    answer = messagebox.askyesno(
        "В файле есть формулы — автозамена не удалась",
        f"Файл: {os.path.basename(path)}\n"
        f"Лист: {sheet_name or '(активный)'}\n\n"
        "В файле обнаружены формулы, и заменить их значениями автоматически "
        "не удалось.\n\n"
        "Если продолжить, столбец «Ставка» для этих ячеек будет пустым.\n\n"
        "─── Что сделать вручную ───\n"
        "1. Откройте файл в Excel.\n"
        "2. Выделите весь лист (Ctrl+A).\n"
        "3. Скопируйте (Ctrl+C).\n"
        "4. ПКМ → «Специальная вставка» → «Только значения» → ОК.\n"
        "   (или Ctrl+Shift+V → «Только значения»)\n"
        "5. Сохраните файл (Ctrl+S).\n"
        "6. Вернитесь в программу и нажмите «Создать таблицу» снова.\n\n"
        "Продолжить без замены формул?\n"
        "Да — получить результат с пустыми ставками.\n"
        "Нет — остановиться и заменить формулы вручную."
    )

    if not answer:
        log("   ⏸ Обработка остановлена пользователем.")
        return False

    log("   ▶ Продолжаем без замены формул — ставки из формул будут пустыми.")
    return True


# ==============================================================
#  Excel утилиты
# ==============================================================
def unmerge_cells(table_name, table_sheet):
    workbook = load_workbook(table_name)
    sheet = workbook[table_sheet]
    count = 0
    for merged_cell in list(sheet.merged_cells):
        min_col, min_row = merged_cell.min_col, merged_cell.min_row
        max_col, max_row = merged_cell.max_col, merged_cell.max_row
        value = sheet.cell(row=min_row, column=min_col).value
        sheet.unmerge_cells(start_row=min_row, start_column=min_col,
                            end_row=max_row, end_column=max_col)
        for row in range(min_row, max_row + 1):
            for col in range(min_col, max_col + 1):
                sheet.cell(row=row, column=col, value=value)
        count += 1
    workbook.save(table_name)
    log(f"🔓 Разъединено объединённых ячеек: {count}")


def remove_chinese_characters(text):
    cleaned = re.sub(r'[\u4e00-\u9fff]+', '', str(text))
    return ' '.join(cleaned.split())


def _sanitize_filename(name):
    """Заменяет недопустимые для имени файла символы на '_'."""
    safe = re.sub(r'[\\/:*?"<>|]', '_', str(name)).strip()
    return safe or 'sheet'

def _parse_ametist_section_title(title):
    """'EXPORT LED-AMBARLI' → ('Export', 'LED', 'AMBARLI')
       'IMPORT MERSIN/SANKO-LED' → ('Import', 'MERSIN/SANKO', 'LED')"""
    t = str(title).strip().upper()
    if t.startswith('EXPORT '):
        direction = 'Export'
        rest = t[len('EXPORT '):].strip()
        if '-' not in rest:
            return None, None, None
        pol, pod = rest.split('-', 1)          # LED-AMBARLI
    elif t.startswith('IMPORT '):
        direction = 'Import'
        rest = t[len('IMPORT '):].strip()
        if '-' not in rest:
            return None, None, None
        pol, pod = rest.rsplit('-', 1)         # MERSIN/SANKO-LED
    else:
        return None, None, None
    return direction, pol.strip(), pod.strip()


def _parse_ametist_rate_header(header):
    """'LIFO (SOC-IMO)' → {pol_terms, pod_terms, owner, imo}.
    Возвращает None если в заголовке нет инкотермса."""
    h = str(header).strip().upper()
    pol_t, pod_t = None, None
    for term, pair in INCOTERMS_MAP.items():
        if term in h:
            pol_t, pod_t = pair
            break
    if not pol_t:
        return None
    return {
        'pol_terms': pol_t,
        'pod_terms': pod_t,
        'owner': 'SOC' if 'SOC' in h else 'COC',
        'imo': 'IMO' in h,
    }


def _map_port(value, reverse_ports):
    """Возвращает список канонических портов. 'MERSIN/SANKO' → ['MERSIN', 'SANKO']."""
    v = str(value).strip()
    if not v:
        return ['']
    # 1. Прямое совпадение
    if v in reverse_ports:
        return [reverse_ports[v]]
    # 2. По нормализованному ключу
    norm_v = _norm_text(v)
    for k, std in reverse_ports.items():
        if _norm_text(k) == norm_v:
            return [std]
    # 3. Разбиваем по разделителям
    parts = [p.strip() for p in re.split(r'[/;|]', v) if p.strip()]
    if len(parts) > 1:
        result = []
        for p in parts:
            if p in reverse_ports:
                result.append(reverse_ports[p])
                continue
            norm_p = _norm_text(p)
            found = None
            for k, std in reverse_ports.items():
                if _norm_text(k) == norm_p:
                    found = std
                    break
            result.append(found if found else p)
        return result
    return [v]

def _dedupe_columns(columns):
    """Уникализирует имена колонок: дубликаты получают суффикс __2, __3 и т.д.
    Пустые имена остаются как есть — их отфильтрует вызывающий код.
    Нужно потому, что df.explode() падает на дублирующихся именах."""
    seen = {}
    result = []
    for c in columns:
        c_str = str(c).strip()
        if not c_str:
            result.append('')
            continue
        if c_str in seen:
            seen[c_str] += 1
            result.append(f"{c_str}__{seen[c_str]}")
        else:
            seen[c_str] = 0
            result.append(c_str)
    return result

def _looks_like_ports(series, ports_mapping, min_match_ratio=0.1):
    """True если достаточно много значений колонки совпадает с ports_mapping."""
    if series is None or len(series) == 0:
        return False

    known = set()
    for standard, variants in ports_mapping.items():
        known.add(_norm_text(standard))
        for v in variants:
            known.add(_norm_text(v))

    values = series.dropna().astype(str).str.strip()
    values = values[values.str.lower() != 'nan']
    values = values[values != '']
    if len(values) == 0:
        return False

    matches = sum(1 for v in values if _norm_text(v) in known)
    return matches / len(values) >= min_match_ratio


def _looks_like_codes_not_ports(series, ports_mapping, max_match_ratio=0.1, max_avg_len=4):
    """True если колонка скорее всего содержит коды стран (короткие значения
    без совпадений с ports_mapping), а не имена портов."""
    values = series.dropna().astype(str).str.strip()
    values = values[values.str.lower() != 'nan']
    values = values[values != '']
    if len(values) == 0:
        return False

    known = set()
    for standard, variants in ports_mapping.items():
        known.add(_norm_text(standard))
        for v in variants:
            known.add(_norm_text(v))

    matches = sum(1 for v in values if _norm_text(v) in known)
    match_ratio = matches / len(values)
    if match_ratio >= max_match_ratio:
        return False

    avg_len = values.str.len().mean()
    return avg_len <= max_avg_len


def _find_real_port_column(df, found_col, ports_mapping):
    """Если найденная по алиасу колонка содержит коды стран, а не порты —
    ищет соседнюю колонку с реальными портами. Возвращает имя колонки
    (исходное или найденное) либо None."""
    if found_col is None or found_col not in df.columns:
        return found_col

    if not _looks_like_codes_not_ports(df[found_col], ports_mapping):
        return found_col  # не подозрительно — оставляем

    cols = list(df.columns)
    idx = cols.index(found_col)
    for offset in (1, -1, 2, -2):
        neighbor_idx = idx + offset
        if 0 <= neighbor_idx < len(cols):
            neighbor = cols[neighbor_idx]
            if _looks_like_ports(df[neighbor], ports_mapping):
                log(f"   ℹ Колонка '{found_col}' содержит коды, а не порты — "
                    f"использую соседнюю '{neighbor}' (по содержимому)")
                return neighbor

    log(f"   ⚠ Колонка '{found_col}' содержит коды, но соседняя колонка с портами не найдена")
    return found_col


def _fill_mid_gaps(row, max_gap=2):
    """Заполняет пустые ячейки значением из ближайшей слева непустой,
    только если разрыв ≤ max_gap. Хвостовые пустые НЕ заполняет.
    Имитирует merged cells для внутренних ячеек блока."""
    result = list(row)
    n = len(result)
    last_idx = -1
    last_val = ''
    for i in range(n):
        v = result[i].strip() if i < n else ''
        if v and v.lower() not in ('nan', 'none'):
            if last_idx >= 0 and last_val:
                gap = i - last_idx - 1
                if gap <= max_gap:
                    for j in range(last_idx + 1, i):
                        result[j] = last_val
            last_idx = i
            last_val = v
    return result


def _fill_trailing(row, max_gap=5):
    """Заполняет хвостовые пустые ячейки значением последней непустой,
    если их ≤ max_gap. Промежуточные разрывы НЕ заполняет.
    Имитирует merged cells, у которых последняя ячейка не заполнена в исходнике."""
    result = list(row)
    n = len(result)
    last_idx = -1
    last_val = ''
    for i in range(n):
        v = result[i].strip() if i < n else ''
        if v and v.lower() not in ('nan', 'none'):
            last_idx = i
            last_val = v
    if last_idx < 0 or not last_val:
        return result
    trailing = 0
    for j in range(last_idx + 1, n):
        if not result[j].strip() or result[j].lower() in ('nan', 'none'):
            trailing += 1
        else:
            break
    if 0 < trailing <= max_gap:
        for j in range(last_idx + 1, last_idx + 1 + trailing):
            result[j] = last_val
    return result


def _combine_one_column(vals, all_aliases):
    """Для одной колонки: vals — список непустых значений из строк шапки
    сверху вниз. Перебирает комбинации, возвращает первую, что есть в all_aliases.
    Приоритет:
      1. Одиночные значения (сверху вниз).
      2. Пары {строка i, последняя строка}, i = 0..n-2.
      3. Тройки, четвёрки — комбинации верхних строк + последняя.
      4. Fallback: соединение всех значений через пробел.
    """
    if not vals:
        return ''
    if len(vals) == 1:
        return vals[0]

    n = len(vals)

    # 1. Одиночные
    for v in vals:
        if _norm_text(v) in all_aliases:
            return v

    # 2. Пары с последней строкой
    last = vals[-1]
    for i in range(n - 1):
        candidate = vals[i] + ' ' + last
        if _norm_text(candidate) in all_aliases:
            return candidate

    # 3. Тройки, четвёрки — наборы верхних строк + last
    from itertools import combinations
    for k in range(3, n + 1):
        for upper in combinations(range(n - 1), k - 1):
            parts = [vals[i] for i in upper] + [last]
            candidate = ' '.join(parts)
            if _norm_text(candidate) in all_aliases:
                return candidate

    # 4. Fallback
    return ' '.join(vals)


def _combine_rows_with_aliases(rows, get_row, all_aliases):
    """Для каждой колонки собирает непустые значения из указанных строк шапки
    сверху вниз. Для первой строки — агрессивное заполнение пустот
    (имитация merged cells в шапке), чтобы «POL...EXPORT COC» растекалось
    на все 4 подколонки 20'/40'/20'REF/40'REF."""
    rows_data = [get_row(idx) for idx in rows]
    n = len(rows_data)

    processed = []
    for i, row in enumerate(rows_data):
        if i == n - 1:
            processed.append(list(row))
            continue
        filled = _fill_mid_gaps(row, max_gap=8)
        filled = _fill_trailing(filled, max_gap=8)
        processed.append(filled)

    n_cols = len(processed[0]) if processed else 0
    result = []
    for col_idx in range(n_cols):
        vals = []
        for row in processed:
            v = row[col_idx].strip() if col_idx < len(row) else ''
            if v and v.lower() not in ('nan', 'none'):
                vals.append(v)
        result.append(_combine_one_column(vals, all_aliases))
    return result

# ==============================================================
#  Explode
# ==============================================================
def split_multi_value(value, separators, ports_mapping=None):
    if value is None:
        return [value]
    try:
        if pd.isna(value):
            return [value]
    except (TypeError, ValueError):
        pass

    s = str(value).strip()
    if not s:
        return [s]

    if ports_mapping:
        if s in ports_mapping:
            return [s]
        for variants in ports_mapping.values():
            if s in variants:
                return [s]

    for sep in separators:
        if sep and sep in s:
            parts = [p.strip() for p in s.split(sep)]
            parts = [p for p in parts if p]
            if len(parts) > 1:
                return parts

    return [s]


def explode_column(df, column_name, separators, ports_mapping=None):
    df = df.copy()
    df[column_name] = df[column_name].apply(
        lambda x: split_multi_value(x, separators, ports_mapping)
    )
    return df.explode(column_name, ignore_index=True)


# ==============================================================
#  JSON mapping + настройки
# ==============================================================
def load_ports_mapping(json_file=PORTS_MAPPING_FILE):
    try:
        with open(json_file, 'r', encoding='utf-8') as f:
            return json.load(f)
    except FileNotFoundError:
        log(f"⚠ {json_file} не найден — используется пустой словарь.")
        return {}
    except json.JSONDecodeError as e:
        raise ValueError(
            f"{json_file}: некорректный JSON.\n"
            f"{e.msg} (строка {e.lineno}, позиция {e.colno})"
        )


def save_ports_mapping(mapping, json_file=PORTS_MAPPING_FILE):
    with open(json_file, 'w', encoding='utf-8') as f:
        json.dump(mapping, f, ensure_ascii=False, indent=2)


def load_column_mapping(json_file=COLUMN_MAPPING_FILE):
    try:
        with open(json_file, 'r', encoding='utf-8') as f:
            return json.load(f)
    except FileNotFoundError:
        log(f"⚠ {json_file} не найден — создаю со значениями по умолчанию.")
        default_mapping = {
            "port": {"role": "port", "aliases": ["PORT"], "separators": DEFAULT_SEPARATORS + [","]},
            "pol": {"role": "pol", "aliases": ["POL", "POL FULL NAME"], "separators": DEFAULT_SEPARATORS + [","]},
            "pod": {"role": "pod", "aliases": ["POD", "POD FULL NAME"], "separators": DEFAULT_SEPARATORS + [","]},
            "line": {"role": "line", "aliases": ["CARRIER", "Line", "Line Name"]},
            "special": {"role": "special", "aliases": ["Special"]},
            "start_date": {"role": "start_date", "aliases": ["EFFECTIVE FROM", "StartData"]},
            "end_date": {"role": "end_date", "aliases": ["EFFECTIVE TO", "Дата окончания"]},
            "container_size": {"role": "container_size", "aliases": ["CONTAINER SIZE", "SIZE"]},
            "container_type": {"role": "container_type", "aliases": ["CONTAINER TYPE", "TYPE"], "type_map": {}},
            "container_owner": {"role": "container_owner", "aliases": ["OWNER", "CONTAINER OWNER", "CONTAINER OWNERSHIP", "CONTAINER OWNESHIP"]},
            "incoterms": {"role": "incoterms", "aliases": ["INCOTERMS", "Freight terms", "Условия фрахта", "Тип сервиса"]},
            "pol_terms": {"role": "pol_terms", "aliases": ["POL TERMS", "IN", "Условия POL", "FI/LI"]},
            "pod_terms": {"role": "pod_terms", "aliases": ["POD TERMS", "OUT", "Условия POD", "FO/LO"]},
            "rate_dynamic": {"role": "rate_dynamic", "aliases": ["rate", "Rate", "Freight"], "default_owner": "COC"},
            "20dc_coc": {"role": "rate", "aliases": ["20'DC COC"], "size": "20", "type": "DC", "owner": "COC"},
            "40hc_coc": {"role": "rate", "aliases": ["40'HC COC"], "size": "40", "type": "HC", "owner": "COC"},
            "20dc_soc": {"role": "rate", "aliases": ["20'DC SOC"], "size": "20", "type": "DC", "owner": "SOC"},
            "40hc_soc": {"role": "rate", "aliases": ["40'HC SOC"], "size": "40", "type": "HC", "owner": "SOC"},
        }
        save_column_mapping(default_mapping, json_file)
        return default_mapping
    except json.JSONDecodeError as e:
        raise ValueError(
            f"{json_file}: некорректный JSON.\n"
            f"{e.msg} (строка {e.lineno}, позиция {e.colno})"
        )


def save_column_mapping(mapping, json_file=COLUMN_MAPPING_FILE):
    with open(json_file, 'w', encoding='utf-8') as f:
        json.dump(mapping, f, ensure_ascii=False, indent=2)
    return True


def load_settings(path=SETTINGS_FILE):
    try:
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def save_settings(data, path=SETTINGS_FILE):
    try:
        with open(path, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log(f"⚠ Не удалось сохранить настройки: {e}")


# ==============================================================
#  Нормализация mapping
# ==============================================================
def _derive_meta_from_key(key):
    parts = key.lower().split('_')
    if len(parts) < 2:
        return None
    m = re.match(r'^(\d+)([a-z]+)$', parts[0])
    if not m:
        return None
    return {
        'size': m.group(1),
        'type': TYPE_MAP.get(m.group(2), m.group(2).upper()),
        'owner': parts[1].upper(),
        'special': '_'.join(parts[2:]) if len(parts) > 2 else '',
    }


def normalize_column_mapping(mapping):
    normalized = {}
    for key, value in mapping.items():
        if isinstance(value, dict):
            info = dict(value)
            if 'role' not in info:
                info['role'] = key if key in KNOWN_ROLES else 'rate'
            info.setdefault('aliases', info.get('aliases', info.get('variants', [])))
            normalized[key] = info
        else:
            aliases = list(value) if isinstance(value, (list, tuple)) else [value]
            if key in KNOWN_ROLES:
                info = {'role': key, 'aliases': aliases}
                if key in ('port', 'pol', 'pod'):
                    info['separators'] = DEFAULT_SEPARATORS + [","]
                normalized[key] = info
            else:
                meta = _derive_meta_from_key(key)
                if meta:
                    normalized[key] = {'role': 'rate', 'aliases': aliases, **meta}
                else:
                    normalized[key] = {'role': 'other', 'aliases': aliases}
    return normalized


# ==============================================================
#  Поиск колонок
# ==============================================================
def _norm_text(s):
    s = str(s)
    s = s.replace('’', "'").replace('‘', "'").replace('`', "'").replace('´', "'")
    return re.sub(r'\s+', ' ', s).strip().lower()


def find_column_in_df(df, aliases):
    """Ищет колонку по списку возможных названий.

    Если несколько колонок имеют одинаковое базовое имя (скрытые/видимые
    дубликаты, артефакты раскрытия многоуровневой шапки) — выбирает ту,
    где больше непустых значений. Так пустая скрытая колонка не «перебивает»
    заполненную видимую.
    """
    # Группируем все колонки по базовому имени (без суффикса __N, который
    # добавляет _dedupe_columns для дубликатов)
    norm_map = {}
    for col in df.columns:
        n = _norm_text(col)
        base = re.sub(r'__\d+$', '', n)
        norm_map.setdefault(base, []).append(col)

    def _non_empty_count(series):
        if series is None or len(series) == 0:
            return 0
        s = series.astype(str).str.strip()
        mask = (s != '') & (s.str.lower() != 'nan') & (s.str.lower() != 'none')
        return int(mask.sum())

    def _pick(candidates):
        if len(candidates) == 1:
            return candidates[0]
        best = max(candidates, key=lambda c: _non_empty_count(df[c]))
        best_cnt = _non_empty_count(df[best])
        first_cnt = _non_empty_count(df[candidates[0]])
        if best != candidates[0] and best_cnt > first_cnt:
            log(f"   ℹ '{candidates[0]}': несколько колонок с этим именем — "
                f"выбрана '{best}' (непустых: {best_cnt} vs {first_cnt})")
        return best

    matches = []

    # 1. Точное совпадение по алиасам
    for alias in aliases:
        key = _norm_text(alias)
        if key in norm_map:
            best = _pick(norm_map[key])
            if best not in matches:
                matches.append(best)

    # 2. Префиксный матч для инкотермс (LIFO → LIFO (incl. ...))
    for alias in aliases:
        key = _norm_text(alias)
        if key.upper() in INCOTERM_TERMS:
            for base, cols in norm_map.items():
                if (base.startswith(key + ' ')
                        or base.startswith(key + '(')
                        or base.startswith(key + '-')
                        or base.startswith(key + '_')):
                    best = _pick(cols)
                    if best not in matches:
                        matches.append(best)

    if not matches:
        return None
    return matches[0]


# ==============================================================
#  Детект шапки
# ==============================================================
def combine_cell_values(lower, upper, aliases_norm):
    l = (str(lower) if lower is not None else '').strip()
    u = (str(upper) if upper is not None else '').strip()

    if l.lower() in ('nan', 'none'):
        l = ''
    if u.lower() in ('nan', 'none'):
        u = ''

    if not l and not u:
        return ''
    if not u:
        return l
    if not l:
        return u

    if _norm_text(l) == _norm_text(u):
        return l

    candidates = [
        f"{l} {u}",
        f"{u} {l}",
        f"{l}{u}",
        f"{u}{l}",
    ]
    for cand in candidates:
        if _norm_text(cand) in aliases_norm:
            return cand

    return l


def detect_header_with_combine(df_raw, normalized_mapping, max_lookback=15):
    """Ищет лучший вариант шапки: одиночная строка, пара (row-1, row) или
    тройка (row-2, row-1, row). Возвращает (header_row, values, used_rows|None).

    Счёт ведётся по КОЛИЧЕСТВУ УНИКАЛЬНЫХ алиасов: 2-строчная комбинация,
    которая дважды матчит vct_coc_20, проигрывает 3-строчной, которая
    матчит vct_coc_20 + import_soc_20 (два разных алиаса)."""
    all_aliases = set()
    for info in normalized_mapping.values():
        for a in info.get('aliases', []):
            all_aliases.add(_norm_text(a))

    def get_row(row_idx):
        row = df_raw.iloc[row_idx]
        return ['' if (v is None or pd.isna(v)) else str(v) for v in row]

    def matched_aliases(vals):
        return {_norm_text(v) for v in vals if _norm_text(v) in all_aliases}

    n_rows = min(max_lookback, len(df_raw))
    best = {'row': 0, 'values': get_row(0),
            'aliases': matched_aliases(get_row(0)),
            'used_rows': None}
    best_depth = 1

    def consider(row_idx, rows, vals):
        nonlocal best, best_depth
        aliases = matched_aliases(vals)
        # 1) Больше УНИКАЛЬНЫХ алиасов — лучше.
        # 2) При равенстве — более короткая комбинация (меньше шума).
        key = (len(aliases), -len(rows))
        best_key = (len(best['aliases']), -best_depth)
        if key > best_key:
            best = {'row': row_idx, 'values': vals,
                    'aliases': aliases,
                    'used_rows': rows if len(rows) > 1 else None}
            best_depth = len(rows)

    for row_idx in range(n_rows):
        consider(row_idx, [row_idx], get_row(row_idx))
        if row_idx >= 1:
            rows = [row_idx - 1, row_idx]
            consider(row_idx, rows,
                     _combine_rows_with_aliases(rows, get_row, all_aliases))
        if row_idx >= 2:
            rows = [row_idx - 2, row_idx - 1, row_idx]
            consider(row_idx, rows,
                     _combine_rows_with_aliases(rows, get_row, all_aliases))

    return best['row'], best['values'], best['used_rows']


def read_with_detected_header(table_name, table_sheet, normalized_mapping):
    df_raw = pd.read_excel(table_name, sheet_name=table_sheet, header=None)

    header_row, header_values, used_rows = detect_header_with_combine(
        df_raw, normalized_mapping
    )

    header_values = [
        re.sub(r'\s+', ' ', str(v)).strip()
        if (v is not None and str(v).lower() not in ('nan', 'none')) else ''
        for v in header_values
    ]

    if used_rows:
        log(f"   ℹ Многоуровневая шапка ({len(used_rows)} строки): "
            f"{' + '.join(str(r) for r in used_rows)}")

    if all(v.strip().lower() in ('', 'nan', 'none') for v in header_values):
        for i in range(1, min(10, len(df_raw))):
            row_vals = df_raw.iloc[i].astype(str).str.strip().tolist()
            if any(v.lower() not in ('', 'nan', 'none') for v in row_vals):
                header_row = i
                header_values = [re.sub(r'\s+', ' ', v).strip() for v in row_vals]
                break

    # Диагностика дубликатов (типичный признак необработанных merges в шапке)
    from collections import Counter
    non_empty = [v for v in header_values if v.strip()]
    dupes = {k: v for k, v in Counter(non_empty).items() if v > 1}
    if dupes:
        sample = ', '.join(f"«{k}» ×{v}" for k, v in list(dupes.items())[:3])
        more = '…' if len(dupes) > 3 else ''
        log(f"   ⚠ Дубликаты в шапке: {sample}{more}")
        log(f"   ⚠ Если имена rate-колонок выглядят некорректно — "
            f"проверьте merges в исходнике (объединённые ячейки).")

    header_values = _dedupe_columns(header_values)

    df = df_raw.iloc[header_row + 1:].reset_index(drop=True)
    df.columns = header_values
    df = df.loc[:, [c for c in df.columns
                    if str(c).strip().lower() not in ('', 'nan', 'none')]]
    return df, header_row


# ==============================================================
#  Автовыбор листа
# ==============================================================

def _quick_sheet_score(path, sheet, column_mapping, max_rows=100):
    try:
        df_raw = pd.read_excel(path, sheet_name=sheet, header=None, nrows=max_rows)
        if len(df_raw) == 0:
            return (0, 0)
        hr, hv, _ = detect_header_with_combine(df_raw, column_mapping)
        if hr is None:
            return (0, 0)
        header_values = _dedupe_columns([
            re.sub(r'\s+', ' ', str(v)).strip()
            if (v is not None and str(v).lower() not in ('nan', 'none')) else ''
            for v in hv
        ])
        df = df_raw.iloc[hr + 1:].reset_index(drop=True)
        df.columns = header_values
        df = df.loc[:, [c for c in df.columns
                        if str(c).strip().lower() not in ('', 'nan', 'none')]]

        port_matches = 0
        rate_matches = 0
        for key, info in column_mapping.items():
            col = find_column_in_df(df, info.get('aliases', []))
            if col is None:
                continue
            role = info.get('role')
            if role in ('port', 'pol', 'pod'):
                port_matches += 1
            elif role in ('rate', 'rate_dynamic'):
                rate_matches += 1
        return (port_matches, rate_matches)
    except Exception:
        return None

def find_best_sheet(path, column_mapping):
    try:
        xl = pd.ExcelFile(path)
    except Exception:
        return None
    best, best_score = None, (0, 0)
    for sheet in xl.sheet_names:
        score = _quick_sheet_score(path, sheet, column_mapping)
        if score is None:
            continue
        if score > best_score:
            best_score, best = score, sheet
    return best


# ==============================================================
#  Универсальная конвертация
# ==============================================================
def allconvert_universal(table_name, table_sheet):
    log(f"\n▶ Старт обработки: {table_name} → лист '{table_sheet}'")

    log("Шаг 0/7: проверка и замена формул значениями...")
    if not convert_formulas_to_values(table_name, table_sheet):
        messagebox.showinfo(
            "Обработка отменена",
            "Замените формулы значениями в Excel и запустите снова."
        )
        return

    log("Шаг 1/7: разъединение объединённых ячеек...")
    unmerge_cells(table_name, table_sheet)

    log("Шаг 2/7: загрузка JSON-маппингов...")
    column_mapping = normalize_column_mapping(load_column_mapping())
    ports_mapping = load_ports_mapping()

    reverse_ports = {}
    for standard, variants in ports_mapping.items():
        reverse_ports[standard] = standard
        for v in variants:
            reverse_ports[v] = standard

    log("Шаг 3/7: чтение файла...")
    df, header_row = read_with_detected_header(table_name, table_sheet, column_mapping)
    log(f"   Строка заголовка: {header_row}")
    log(f"   Колонки в файле: {list(df.columns)}")

    log("Шаг 4/7: поиск колонок...")
    found_cols = {}
    for key, info in column_mapping.items():
        col = find_column_in_df(df, info.get('aliases', []))
        if col is not None:
            found_cols[key] = col
    log(f"   Найдены колонки: {found_cols}")

    port_col = None
    pol_col = None
    pod_col = None
    line_col = None
    special_col = None
    container_type_col = None
    container_type_map = {}
    container_size_col = None
    container_owner_col = None
    start_date_col = None
    end_date_col = None
    incoterms_col = None
    pol_terms_col = None
    pod_terms_col = None

    for key, info in column_mapping.items():
        role = info.get('role')
        col = found_cols.get(key)
        if not col:
            continue
        if role == 'port' and port_col is None:
            port_col = col
        elif role == 'pol' and pol_col is None:
            pol_col = col
        elif role == 'pod' and pod_col is None:
            pod_col = col
        elif role == 'line' and line_col is None:
            line_col = col
        elif role == 'special' and special_col is None:
            special_col = col
        elif role == 'container_type' and container_type_col is None:
            container_type_col = col
            container_type_map = info.get('type_map', {}) or {}
        elif role == 'container_size' and container_size_col is None:
            container_size_col = col
        elif role == 'container_owner' and container_owner_col is None:
            container_owner_col = col
        elif role == 'start_date' and start_date_col is None:
            start_date_col = col
        elif role == 'end_date' and end_date_col is None:
            end_date_col = col
        elif role == 'incoterms' and incoterms_col is None:
            incoterms_col = col
        elif role == 'pol_terms' and pol_terms_col is None:
            pol_terms_col = col
        elif role == 'pod_terms' and pod_terms_col is None:
            pod_terms_col = col

    # ── Валидация портовых колонок по содержимому ──
    # Иногда шапка «POD»/«POL» стоит над колонкой стран, а реальные порты
    # находятся в соседней колонке без заголовка.
    pol_col = _find_real_port_column(df, pol_col, ports_mapping)
    pod_col = _find_real_port_column(df, pod_col, ports_mapping)
    port_col = _find_real_port_column(df, port_col, ports_mapping)

    direction = combo_direction.get()
    ui_port_value = entry_pod.get().strip()

    src_pol_col = None
    src_pod_col = None

    if pol_col and pod_col:
        src_pol_col, src_pod_col = pol_col, pod_col
        log(f"   POL и POD оба из файла: '{pol_col}', '{pod_col}'.")
    elif pol_col:
        src_pol_col = pol_col
        if port_col:
            src_pod_col = port_col
            log(f"   POL ('{pol_col}'), PORT → POD ('{port_col}').")
        else:
            log(f"   POL из файла ('{pol_col}'), POD из UI: {ui_port_value!r}.")
    elif pod_col:
        src_pod_col = pod_col
        if port_col:
            src_pol_col = port_col
            log(f"   POD ('{pod_col}'), PORT → POL ('{port_col}').")
        else:
            log(f"   POD из файла ('{pod_col}'), POL из UI: {ui_port_value!r}.")
    elif port_col:
        if direction == "Import":
            src_pol_col = port_col
            log(f"   PORT ('{port_col}') → POL (Import), POD из UI: {ui_port_value!r}.")
        else:
            src_pod_col = port_col
            log(f"   PORT ('{port_col}') → POD (Export), POL из UI: {ui_port_value!r}.")
    else:
        real_cols = [repr(c) for c in df.columns.tolist()]

        suggestions = []
        try:
            xl = pd.ExcelFile(table_name)
            for sheet in xl.sheet_names:
                if sheet == table_sheet:
                    continue
                score = _quick_sheet_score(table_name, sheet, column_mapping)
                if score and score[0] > 0:
                    suggestions.append((sheet, score))
            suggestions.sort(key=lambda x: -x[1][0])
        except Exception:
            pass

        msg = (
            "Не найден ни один столбец с портами (role='port', 'pol' или 'pod').\n\n"
            f"Выбранный лист: '{table_sheet}'\n"
            f"Колонки на этом листе ({len(df.columns)} шт.):\n"
            + "\n".join(f"  - {c}" for c in real_cols)
        )
        if suggestions:
            msg += "\n\n💡 Похоже, нужный лист — другой. Листы, где есть столбцы с портами:\n"
            for sheet, (p, r) in suggestions:
                msg += f"  - '{sheet}'  (портов: {p}, ставок: {r})\n"
            msg += "\nВыберите нужный лист в списке и повторите."
        else:
            msg += "\n\n💡 Ни на одном листе файла не найдены столбцы с портами."

        raise ValueError(msg)

    log("Шаг 5/7: разворачивание мультизначных ячеек и замена портов...")

    def _sep_for(role_key):
        s = column_mapping.get(role_key, {}).get('separators')
        return s if s else DEFAULT_SEPARATORS + [","]

    if src_pol_col:
        df = explode_column(df, src_pol_col, _sep_for('pol'), ports_mapping=ports_mapping)
        df[src_pol_col] = df[src_pol_col].astype(str).str.strip().replace(reverse_ports)
    if src_pod_col:
        df = explode_column(df, src_pod_col, _sep_for('pod'), ports_mapping=ports_mapping)
        df[src_pod_col] = df[src_pod_col].astype(str).str.strip().replace(reverse_ports)

    # ── Incoterms — предвычисление per-row значений ──
    incoterms_pol_series = None
    incoterms_pod_series = None
    if incoterms_col:
        parsed_terms = df[incoterms_col].apply(parse_incoterm)
        incoterms_pol_series = parsed_terms.apply(
            lambda t: t[0] if t[0] else combo_terms_POL.get()
        )
        incoterms_pod_series = parsed_terms.apply(
            lambda t: t[1] if t[1] else combo_terms_POD.get()
        )
        vals = df[incoterms_col].dropna().astype(str).unique().tolist()
        log(f"   Найдена колонка INCOTERMS '{incoterms_col}': {vals[:5]}")

    if pol_terms_col and pod_terms_col:
        log(f"   Найдены колонки условий: '{pol_terms_col}' / '{pod_terms_col}'")
    elif pol_terms_col:
        log(f"   Найдена колонка условий POL: '{pol_terms_col}' (POD из UI)")
    elif pod_terms_col:
        log(f"   Найдена колонка условий POD: '{pod_terms_col}' (POL из UI)")

    def resolve_terms(info, col_name):
        """(pol_terms[], pod_terms[]) с приоритетами:
        1. JSON per-column (pol_terms/pod_terms в rate-ключе)
        2. Имя rate-колонки содержит FIFO/FILO/LIFO/LILO
        3. Колонка incoterms (per-row)
        4. Колонки pol_terms/pod_terms (per-row)
        5. UI
        """
        pol_override = info.get('pol_terms')
        pod_override = info.get('pod_terms')
        if pol_override or pod_override:
            log(f"   Термины '{col_name}' из JSON: "
                f"{pol_override or combo_terms_POL.get()}/{pod_override or combo_terms_POD.get()}")
            return ([pol_override or combo_terms_POL.get()] * len(df),
                    [pod_override or combo_terms_POD.get()] * len(df))

        from_name = extract_incoterm_from_name(col_name)
        if from_name[0]:
            log(f"   Термины '{col_name}' из имени колонки: {from_name[0]}/{from_name[1]}")
            return [from_name[0]] * len(df), [from_name[1]] * len(df)

        if incoterms_pol_series is not None:
            return incoterms_pol_series.values, incoterms_pod_series.values

        if pol_terms_col and pod_terms_col:
            return (df[pol_terms_col].astype(str).str.strip().str.upper().values,
                    df[pod_terms_col].astype(str).str.strip().str.upper().values)
        elif pol_terms_col:
            return (df[pol_terms_col].astype(str).str.strip().str.upper().values,
                    [combo_terms_POD.get()] * len(df))
        elif pod_terms_col:
            return ([combo_terms_POL.get()] * len(df),
                    df[pod_terms_col].astype(str).str.strip().str.upper().values)

        return [combo_terms_POL.get()] * len(df), [combo_terms_POD.get()] * len(df)

    log("Шаг 6/7: сборка итоговой таблицы...")
    all_dfs = []
    for key, info in column_mapping.items():
        role = info.get('role')
        if role not in ('rate', 'rate_dynamic'):
            continue

        col = found_cols.get(key)
        if col is None:
            log(f"   ⚠ Столбец '{key}' не найден — пропуск.")
            continue

        col = found_cols.get(key)
        if col is None:
            log(f"   ⚠ Столбец '{key}' не найден — пропуск.")
            continue

        # Пропускаем rate-колонки без единой читаемой ставки.
        # Сюда попадают: полностью пустые колонки, колонки с "Blank Sailing" /
        # "No svc" / "No service", формулы без кэшированных значений и т.п.
        parsed_rates = df[col].apply(clean_number)
        non_empty_count = int(parsed_rates.notna().sum())
        if non_empty_count == 0:
            raw_sample = df[col].dropna().astype(str).unique().tolist()[:3]
            log(f"   ⏭ Столбец '{key}' ('{col}') — нет ни одной читаемой ставки, "
                f"пропуск (примеры: {raw_sample})")
            continue

        sub = pd.DataFrame()
        sub['_pol'] = (df[src_pol_col].values if src_pol_col
                       else [ui_port_value] * len(df))
        sub['_pod'] = (df[src_pod_col].values if src_pod_col
                       else [ui_port_value] * len(df))
        sub['Ставка'] = parsed_rates.values   # ← используем уже вычисленное

        pol_terms_arr, pod_terms_arr = resolve_terms(info, col)
        sub['_pol_terms'] = pol_terms_arr
        sub['_pod_terms'] = pod_terms_arr

        if special_col:
            sub['Код спецставки'] = df[special_col].astype(str).values
        else:
            default_sp = info.get('special', '') or info.get('default_special', '') or ''
            sub['Код спецставки'] = [default_sp] * len(df)

        sub['_line'] = df[line_col].astype(str).values if line_col else None

        if start_date_col:
            sub['_start_date'] = df[start_date_col].apply(format_date_value).values
        else:
            sub['_start_date'] = [''] * len(df)
        if end_date_col:
            sub['_end_date'] = df[end_date_col].apply(format_date_value).values
        else:
            sub['_end_date'] = [''] * len(df)

        if role == 'rate':
            sub['Size'] = [info.get('size', '')] * len(df)
            sub['Type'] = [info.get('type', '')] * len(df)
            sub['Принадлежность контейнера'] = [info.get('owner', '')] * len(df)
        else:  # rate_dynamic
            type_col = None
            for alias in info.get('type_aliases', []):
                found = find_column_in_df(df, [alias])
                if found:
                    type_col = found
                    break
            if not type_col:
                type_col = container_type_col

            size_col = None
            for alias in info.get('size_aliases', []):
                found = find_column_in_df(df, [alias])
                if found:
                    size_col = found
                    break
            if not size_col:
                size_col = container_size_col

            owner_col = None
            for alias in info.get('owner_aliases', []):
                found = find_column_in_df(df, [alias])
                if found:
                    owner_col = found
                    break
            if not owner_col:
                owner_col = container_owner_col

            if not type_col and not size_col and not owner_col:
                log(f"   ⚠ Для '{key}' нет ни одной колонки size/type/owner — пропуск.")
                continue

            type_map = info.get('type_map', {}) or container_type_map
            default_owner = info.get('default_owner', 'COC')

            if type_col:
                parsed = df[type_col].apply(lambda x: parse_container_type(x, type_map))
            elif size_col:
                parsed = df[size_col].apply(lambda x: parse_container_type(x, type_map))
            else:
                parsed = pd.Series(
                    [{'size': '', 'type': '', 'owner': ''}] * len(df),
                    index=df.index
                )

            if size_col:
                sub['Size'] = df[size_col].apply(
                    lambda x: parse_container_type(x, None)['size']
                ).values
            else:
                sub['Size'] = parsed.apply(lambda d: d['size']).values

            sub['Type'] = parsed.apply(lambda d: d['type']).values

            if owner_col:
                sub['Принадлежность контейнера'] = (
                    df[owner_col].astype(str).str.strip().str.upper()
                    .replace({'NAN': '', 'NONE': ''}).values
                )
            else:
                sub['Принадлежность контейнера'] = (
                    parsed.apply(lambda d: d['owner'] or default_owner).values
                )

        all_dfs.append(sub)

    if not all_dfs:
        raise ValueError("Не найдено ни одной колонки со ставками (rate / rate_dynamic).")

    result = pd.concat(all_dfs, ignore_index=True)
    n = len(result)

    if line_col is not None:
        line_values = result['_line'].fillna('').astype(str).values
        log(f"   Линия из файла '{line_col}': {line_values[:3]}")
    else:
        lv = entry_line.get().strip()
        if not lv:
            log("   ⚠ Поле 'Линия' пустое и в файле нет колонки role='line'.")
        line_values = [lv] * n
        log(f"   Линия из UI: {lv!r} (для {n} строк)")

    my_table = pd.DataFrame({
        'StartData': result['_start_date'].values,
        'Дата окончания': result['_end_date'].values,
        'Линия': line_values,
        'Size': result['Size'].values,
        'Type': result['Type'].values,
        'Ставка': result['Ставка'].values,
        'Валюта': ['USD'] * n,
        'Приоритет использования': ['нет'] * n,
        'Порт отгрузки': result['_pol'].values,
        'Порт назначения': result['_pod'].values,
        'ТипPOL': result['_pol_terms'].values,
        'Тип POD': result['_pod_terms'].values,
        'Код спецставки': result['Код спецставки'].values,
    })
    my_table['Это спецставка'] = np.where(
        my_table['Код спецставки'].astype(str).str.strip().astype(bool), "да", "нет"
    )
    my_table['Источник'] = [entry_manager.get()] * n
    my_table['Клиент'] = [''] * n
    my_table['Владелец ставки'] = [''] * n
    my_table['Принадлежность контейнера'] = result['Принадлежность контейнера'].values
    my_table['Негабарит (Длина)'] = [''] * n
    my_table['Негабарит (Высота)'] = [''] * n
    my_table['Негабарит (Ширина)'] = [''] * n
    my_table['Класс опасности'] = [''] * n
    my_table['Комментарий'] = [entry_comments.get("1.0", tk.END).strip()] * n
    my_table['Конвертация'] = [entry_conv.get()] * n
    my_table['Экспедитор'] = [''] * n

    column_order = [
        'StartData', 'Дата окончания', 'Линия', 'Size', 'Type', 'Ставка', 'Валюта',
        'Приоритет использования', 'Порт отгрузки', 'Порт назначения', 'ТипPOL', 'Тип POD',
        'Это спецставка', 'Код спецставки', 'Источник', 'Клиент', 'Владелец ставки',
        'Принадлежность контейнера', 'Негабарит (Длина)', 'Негабарит (Высота)',
        'Негабарит (Ширина)', 'Класс опасности', 'Комментарий', 'Конвертация', 'Экспедитор'
    ]
    my_table = my_table[column_order]

    base, _ = os.path.splitext(table_name)
    safe_sheet = _sanitize_filename(table_sheet)
    out_path = f"{base}_{safe_sheet}_converted.xlsx"
    my_table.to_excel(out_path, index=False)

    log(f"✅ Готово: {out_path} (строк: {n})")
    messagebox.showinfo(
        "Success",
        f"Файл сохранён:\n{out_path}\n\n"
        f"Лист: {table_sheet}\n"
        f"Строк: {n}"
    )

def _convert_ametist(table_name, table_sheet):
    """Специализированный конвертер для AMETIST.
    Структура: секции EXPORT/IMPORT, у каждой пары блоков side-by-side
    по 4 rate-колонки (LIFO/LIFO (IMO)/LIFO (SOC)/LIFO (SOC-IMO) либо FIFO-аналог).
    Порты — в заголовке секции. Типы контейнеров — в колонке Type."""
    log(f"\n▶ AMETIST-режим: {table_name} → лист '{table_sheet}'")

    log("Шаг 0/4: проверка формул...")
    if not convert_formulas_to_values(table_name, table_sheet):
        messagebox.showinfo("Обработка отменена",
                            "Замените формулы значениями в Excel и запустите снова.")
        return

    log("Шаг 1/4: разъединение ячеек...")
    unmerge_cells(table_name, table_sheet)

    log("Шаг 2/4: загрузка маппингов...")
    ports_mapping = load_ports_mapping()
    reverse_ports = {}
    for standard, variants in ports_mapping.items():
        reverse_ports[standard] = standard
        for v in variants:
            reverse_ports[v] = standard

    log("Шаг 3/4: парсинг секций...")
    df_raw = pd.read_excel(table_name, sheet_name=table_sheet, header=None)

    all_rows = []
    section_count = 0
    skipped_sections = []
    i = 0
    while i < len(df_raw):
        row_values = df_raw.iloc[i].astype(str).tolist()
        sections = []
        seen_titles = set()
        for col_idx, val in enumerate(row_values):
            val_s = str(val).strip() if val else ''
            upper = val_s.upper()
            if not (upper.startswith('EXPORT ') or upper.startswith('IMPORT ')):
                continue
            if val_s in seen_titles:
                continue
            parsed = _parse_ametist_section_title(val_s)
            if not parsed[0]:
                continue
            seen_titles.add(val_s)
            sections.append({
                'col_idx': col_idx,
                'title': val_s,
                'direction': parsed[0],
                'pol': parsed[1],
                'pod': parsed[2],
            })

        if not sections:
            i += 1
            continue

        # Ищем строку с rate-заголовками. Она может быть не сразу после title:
        # unmerge_cells мог продублировать title по нескольким строкам,
        # если в исходнике merged header был на 2+ строки.
        header_row_idx = i + 1
        while header_row_idx < min(i + 5, len(df_raw)):
            candidate = df_raw.iloc[header_row_idx].astype(str).tolist()
            has_rate = any(
                _parse_ametist_rate_header(str(v).strip())
                for v in candidate if str(v).strip()
            )
            if has_rate:
                break
            header_row_idx += 1

        if header_row_idx >= len(df_raw):
            i += 1
            continue

        header_row = df_raw.iloc[header_row_idx].astype(str).tolist()

        max_end = header_row_idx
        for sec in sections:
            col_idx = sec['col_idx']
            rate_cols = []
            seen_semantic = set()
            for offset in range(1, 10):
                if col_idx + offset >= len(header_row):
                    break
                header_cell = str(header_row[col_idx + offset]).strip()
                if not header_cell or header_cell.lower() in ('nan', 'none'):
                    break
                parsed_hdr = _parse_ametist_rate_header(header_cell)
                if not parsed_hdr:
                    break
                # Дедупликация: unmerge_cells может продублировать заголовок
                # на соседнюю колонку (merged header на 2 колонки).
                semantic_key = (
                    parsed_hdr['pol_terms'], parsed_hdr['pod_terms'],
                    parsed_hdr['owner'], parsed_hdr['imo'],
                )
                if semantic_key in seen_semantic:
                    continue
                seen_semantic.add(semantic_key)
                rate_cols.append({'offset': offset, 'header': header_cell, **parsed_hdr})

            if not rate_cols:
                skipped_sections.append(sec['title'])
                continue

            j = header_row_idx + 1
            data_end = header_row_idx
            while j < len(df_raw):
                type_val = df_raw.iloc[j, col_idx] if col_idx < len(df_raw.columns) else None
                if pd.isna(type_val) or not str(type_val).strip():
                    break
                type_str = str(type_val).strip()
                parsed_type = parse_container_type(type_str, AMETIST_TYPE_MAP)
                if not parsed_type['size']:
                    break

                for rc in rate_cols:
                    rate_idx = col_idx + rc['offset']
                    if rate_idx >= len(df_raw.columns):
                        continue
                    rate_cell = df_raw.iloc[j, rate_idx]
                    if pd.isna(rate_cell):
                        continue
                    rate_val = clean_number(rate_cell)
                    if pd.isna(rate_val):
                        continue
                    all_rows.append({
                        'direction': sec['direction'],
                        'pol_raw': sec['pol'],
                        'pod_raw': sec['pod'],
                        'size': parsed_type['size'],
                        'type': parsed_type['type'],
                        'owner': rc['owner'],
                        'imo': rc['imo'],
                        'pol_terms': rc['pol_terms'],
                        'pod_terms': rc['pod_terms'],
                        'rate': rate_val,
                    })
                data_end = j
                j += 1

            max_end = max(max_end, data_end)
            section_count += 1

        i = max_end + 1

    log(f"   Найдено секций: {section_count}, ставок-кандидатов: {len(all_rows)}")
    if skipped_sections:
        log(f"   ⚠ Пропущено секций (не найдены rate-колонки): {skipped_sections}")

    if not all_rows:
        raise ValueError(
            "AMETIST-парсер не нашёл ни одной ставки. Проверьте, что структура файла "
            "не изменилась (заголовки EXPORT/IMPORT, колонки Type и LIFO/FIFO)."
        )

    log("Шаг 4/4: сборка итоговой таблицы...")
    records = []
    for r in all_rows:
        pol_list = _map_port(r['pol_raw'], reverse_ports)
        pod_list = _map_port(r['pod_raw'], reverse_ports)
        for pol_val in pol_list:
            for pod_val in pod_list:
                records.append({
                    'StartData': '',
                    'Дата окончания': '',
                    'Линия': entry_line.get().strip() or 'AMETIST',
                    'Size': r['size'],
                    'Type': r['type'],
                    'Ставка': r['rate'],
                    'Валюта': 'USD',
                    'Приоритет использования': 'нет',
                    'Порт отгрузки': pol_val,
                    'Порт назначения': pod_val,
                    'ТипPOL': r['pol_terms'],
                    'Тип POD': r['pod_terms'],
                    'Код спецставки': 'IMO' if r['imo'] else '',
                    'Источник': entry_manager.get(),
                    'Клиент': '',
                    'Владелец ставки': '',
                    'Принадлежность контейнера': r['owner'],
                    'Негабарит (Длина)': '',
                    'Негабарит (Высота)': '',
                    'Негабарит (Ширина)': '',
                    'Класс опасности': 'да' if r['imo'] else 'нет',
                    'Комментарий': entry_comments.get("1.0", tk.END).strip(),
                    'Конвертация': entry_conv.get(),
                    'Экспедитор': '',
                })

    my_table = pd.DataFrame(records)
    my_table['Это спецставка'] = np.where(
        my_table['Код спецставки'].astype(str).str.strip().astype(bool), "да", "нет"
    )

    column_order = [
        'StartData', 'Дата окончания', 'Линия', 'Size', 'Type', 'Ставка', 'Валюта',
        'Приоритет использования', 'Порт отгрузки', 'Порт назначения', 'ТипPOL', 'Тип POD',
        'Это спецставка', 'Код спецставки', 'Источник', 'Клиент', 'Владелец ставки',
        'Принадлежность контейнера', 'Негабарит (Длина)', 'Негабарит (Высота)',
        'Негабарит (Ширина)', 'Класс опасности', 'Комментарий', 'Конвертация', 'Экспедитор'
    ]
    my_table = my_table[column_order]

    base, _ = os.path.splitext(table_name)
    safe_sheet = _sanitize_filename(table_sheet)
    out_path = f"{base}_{safe_sheet}_converted.xlsx"
    my_table.to_excel(out_path, index=False)

    n = len(my_table)
    log(f"✅ Готово: {out_path} (строк: {n})")
    messagebox.showinfo(
        "Success",
        f"Файл сохранён:\n{out_path}\n\n"
        f"Лист: {table_sheet}\n"
        f"Строк: {n}"
    )

# ==============================================================
#  Валидация JSON при старте
# ==============================================================
def startup_validation():
    log("— Валидация JSON-файлов —")
    ok = True
    try:
        m = load_column_mapping()
        log(f"✅ column_mapping.json — OK ({len(m)} ключей)")
    except Exception as e:
        log(f"❌ column_mapping.json: {e}")
        ok = False
    try:
        m = load_ports_mapping()
        log(f"✅ ports_mapping.json — OK ({len(m)} портов)")
    except Exception as e:
        log(f"❌ ports_mapping.json: {e}")
        ok = False
    if not ok:
        log("⚠ Исправьте ошибки в JSON и перезапустите.")
    return ok


# ==============================================================
#  UI-хэндлеры
# ==============================================================
# def run_conversion():
#     table_name = entry_file_name.get().strip()
#     table_sheet = combo_sheet.get().strip()
#
#     if not table_name or not table_sheet:
#         messagebox.showwarning("Input Error", "Введите название файла и листа.")
#         return
#     if not os.path.exists(table_name):
#         messagebox.showerror("Error", f"Файл не найден:\n{table_name}")
#         return
#
#     try:
#         allconvert_universal(table_name, table_sheet)
#     except Exception as e:
#         log(f"❌ Ошибка: {e}")
#         messagebox.showerror("Error", f"Произошла ошибка:\n{e}")

def pick_file():
    path = filedialog.askopenfilename(
        title="Выберите Excel-файл",
        filetypes=[("Excel", "*.xlsx *.xls"), ("Все файлы", "*.*")]
    )
    if path:
        entry_file_name.delete(0, tk.END)
        entry_file_name.insert(0, path)
        load_sheets_into_combo(path)

def run_conversion():
    table_name = entry_file_name.get().strip()
    table_sheet = combo_sheet.get().strip()

    if not table_name or not table_sheet:
        messagebox.showwarning("Input Error", "Введите название файла и листа.")
        return
    if not os.path.exists(table_name):
        messagebox.showerror("Error", f"Файл не найден:\n{table_name}")
        return

    line_upper = entry_line.get().strip().upper()
    is_ametist = ('AMETIST' in line_upper) or ('AMETHYST' in line_upper)

    try:
        if is_ametist:
            _convert_ametist(table_name, table_sheet)
        else:
            allconvert_universal(table_name, table_sheet)
    except Exception as e:
        log(f"❌ Ошибка: {e}")
        messagebox.showerror("Error", f"Произошла ошибка:\n{e}")

def load_sheets_into_combo(path):
    try:
        xl = pd.ExcelFile(path)
        sheets = xl.sheet_names
        combo_sheet['values'] = sheets

        auto_selected = None
        try:
            mapping = normalize_column_mapping(load_column_mapping())
            auto_selected = find_best_sheet(path, mapping)
        except Exception as e:
            log(f"⚠ Ошибка авто-выбора листа: {e}")

        if auto_selected and auto_selected in sheets:
            combo_sheet.current(sheets.index(auto_selected))
            log(f"📄 Автовыбор листа: '{auto_selected}'")
        elif sheets:
            combo_sheet.current(0)
        log(f"📄 Загружены листы: {sheets}")
    except Exception as e:
        log(f"⚠ Не удалось прочитать листы: {e}")


def on_file_change(event=None):
    path = entry_file_name.get().strip()
    if path and os.path.exists(path):
        load_sheets_into_combo(path)


def clear_log():
    if log_widget is not None:
        log_widget.configure(state='normal')
        log_widget.delete("1.0", tk.END)
        log_widget.configure(state='disabled')


def clear_form():
    if not messagebox.askyesno(
        "Очистка формы",
        "Очистить все поля формы?\n\n"
        "Сохранённые настройки (settings.json) останутся как есть "
        "до момента закрытия программы."
    ):
        return

    entry_file_name.delete(0, tk.END)
    combo_sheet.set('')
    combo_sheet['values'] = []

    combo_direction.set('Import')

    entry_manager.delete(0, tk.END)
    entry_line.delete(0, tk.END)
    entry_pod.delete(0, tk.END)

    combo_terms_POL.set('FI')
    combo_terms_POD.set('FO')

    entry_conv.delete(0, tk.END)
    entry_comments.delete('1.0', tk.END)

    log("🧹 Форма очищена")
    entry_file_name.focus_set()


# ==============================================================
#  Создание окна
# ==============================================================
root = tk.Tk()
root.title("Конвертация таблиц со ставками линий")
root.geometry("760x920")

file_frame = tk.Frame(root)
file_frame.pack(pady=5, fill='x', padx=10)
tk.Label(file_frame, text="Файл Excel:").pack(side='left')
entry_file_name = tk.Entry(file_frame, width=50)
entry_file_name.pack(side='left', padx=5, fill='x', expand=True)
entry_file_name.bind('<FocusOut>', on_file_change)
entry_file_name.bind('<Return>', on_file_change)
tk.Button(file_frame, text="…", command=pick_file, width=3).pack(side='left')

sheet_frame = tk.Frame(root)
sheet_frame.pack(pady=5, fill='x', padx=10)
tk.Label(sheet_frame, text="Лист:").pack(side='left')
combo_sheet = ttk.Combobox(sheet_frame, width=48)
combo_sheet.pack(side='left', padx=5, fill='x', expand=True)

dir_frame = tk.Frame(root)
dir_frame.pack(pady=5, fill='x', padx=10)
tk.Label(dir_frame, text="Направление:").pack(side='left')
combo_direction = ttk.Combobox(dir_frame, values=["Import", "Export"], width=20)
combo_direction.pack(side='left', padx=5)
combo_direction.set("Import")

tk.Label(root, text="Источник ставки:").pack(pady=(5, 0))
entry_manager = tk.Entry(root, width=60)
entry_manager.pack(pady=3)

tk.Label(root, text="Линия (используется, если в файле нет колонки role='line'):").pack(pady=(5, 0))
entry_line = tk.Entry(root, width=60)
entry_line.pack(pady=3)

tk.Label(root, text="Порт POL/POD (для стороны, отсутствующей в файле):").pack(pady=(5, 0))
entry_pod = tk.Entry(root, width=60)
entry_pod.pack(pady=3)

terms_frame = tk.Frame(root)
terms_frame.pack(pady=5)
tk.Label(terms_frame, text="Условия POL:").pack(side='left', padx=(0, 5))
combo_terms_POL = ttk.Combobox(terms_frame, values=["FI", "LI"], width=4)
combo_terms_POL.pack(side='left', padx=(0, 20))
combo_terms_POL.current(0)
tk.Label(terms_frame, text="Условия POD:").pack(side='left', padx=(0, 5))
combo_terms_POD = ttk.Combobox(terms_frame, values=["FO", "LO"], width=4)
combo_terms_POD.pack(side='left')
combo_terms_POD.current(0)

tk.Label(root, text="Конвертация:").pack(pady=(5, 0))
entry_conv = tk.Entry(root, width=60)
entry_conv.pack(pady=3)

tk.Label(root, text="Комментарии:").pack(pady=(5, 0))
entry_comments = tk.Text(root, height=4, width=60)
entry_comments.pack(pady=3)

button_frame = tk.Frame(root)
button_frame.pack(pady=10)

tk.Button(button_frame, text="Создать таблицу", command=run_conversion,
          bg="#4CAF50", fg="white", height=2, width=24).pack(side='left', padx=6)

tk.Button(button_frame, text="Очистить форму", command=clear_form,
          height=2, width=24).pack(side='left', padx=6)

log_frame = tk.Frame(root)
log_frame.pack(fill='both', expand=True, padx=10, pady=(0, 10))
tk.Label(log_frame, text="Лог:").pack(anchor='w')
log_widget = tk.Text(log_frame, height=12, state='disabled', wrap='word',
                     bg="#f5f5f5", font=("Consolas", 9))
log_widget.pack(side='left', fill='both', expand=True)
log_scroll = tk.Scrollbar(log_frame, command=log_widget.yview)
log_scroll.pack(side='right', fill='y')
log_widget.config(yscrollcommand=log_scroll.set)

tk.Button(root, text="Очистить лог", command=clear_log).pack(pady=(0, 10))


# ==============================================================
#  Настройки
# ==============================================================
def apply_settings(s):
    if not s:
        return
    entry_manager.insert(0, s.get('manager', ''))
    entry_line.insert(0, s.get('line', ''))
    entry_pod.insert(0, s.get('pod', ''))
    entry_conv.insert(0, s.get('conversion', ''))
    combo_direction.set(s.get('direction', 'Import'))
    if s.get('terms_pol') in ("FI", "LI"):
        combo_terms_POL.set(s['terms_pol'])
    if s.get('terms_pod') in ("FO", "LO"):
        combo_terms_POD.set(s['terms_pod'])
    last_file = s.get('last_file', '')
    if last_file:
        entry_file_name.insert(0, last_file)
        if os.path.exists(last_file):
            load_sheets_into_combo(last_file)
        last_sheet = s.get('last_sheet', '')
        if last_sheet and last_sheet in (combo_sheet['values'] or ()):
            combo_sheet.set(last_sheet)


def on_close():
    save_settings({
        'manager': entry_manager.get(),
        'line': entry_line.get(),
        'pod': entry_pod.get(),
        'conversion': entry_conv.get(),
        'direction': combo_direction.get(),
        'terms_pol': combo_terms_POL.get(),
        'terms_pod': combo_terms_POD.get(),
        'last_file': entry_file_name.get().strip(),
        'last_sheet': combo_sheet.get().strip(),
    })
    root.destroy()


root.protocol("WM_DELETE_WINDOW", on_close)


# ==============================================================
#  Старт
# ==============================================================
startup_validation()
apply_settings(load_settings())
entry_file_name.focus_set()

root.mainloop()