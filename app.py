import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter import font as tkfont
from pathlib import Path
from collections import Counter
import math
import os
import queue
import subprocess
import sys
import threading
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from zipfile import ZipFile, ZIP_DEFLATED
from xml.sax.saxutils import escape
from pypdf import PdfReader
from pdf_analysis import (
    SIZES,
    analyze_page,
    analyze_page_dimensions_mm,
    set_page_size,
)
from tree_selection import (
    duplicate_name_keys as find_duplicate_name_keys,
    is_same_or_descendant,
    is_selected,
    item_state,
    normalize_path,
    selected_roots,
)

excel_rows = []
excel_summary = {}
pdf_records = []
last_browse_path = Path.home()
selection_rules = {}
scan_events = queue.Queue()
scan_total_events = queue.Queue()
scan_live_summary = Counter()
scan_cancel_event = None
is_scanning = False
scan_threshold_percent = 30.0
scan_fatal_error = None
scan_file_count = 0
scan_total_count = 0
scan_total_known = False
scan_generation = 0
scan_total_hint_path = None
duplicate_name_keys = set()
duplicate_name_counts = Counter()
tree_pdf_count = None
tree_pdf_count_path = None
tree_pdf_counts = {}
render_generation = 0
render_after_id = None
live_table_records = []
live_table_render_after_id = None
fit_table_after_id = None
search_render_after_id = None
tree_population_generation = 0
status_animation_after = None
status_animation_active = False
status_animation_frame = 0
folder_panel_collapsed = False
APP_TITLE = "PDF Page Counter V2"


def resource_path(filename):
    base_path = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base_path / filename


def get_scan_worker_count():
    cpu_count = os.cpu_count() or 4
    return max(2, min(16, cpu_count // 3))


def set_windows_app_user_model_id():
    if sys.platform != "win32":
        return

    import ctypes

    set_app_id = ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID
    set_app_id.argtypes = [ctypes.c_wchar_p]
    set_app_id.restype = ctypes.c_long
    result = set_app_id("PDFPageCounter.Tool.V2")
    if result != 0:
        raise OSError(
            "Could not set the Windows taskbar application ID "
            f"(HRESULT 0x{result & 0xFFFFFFFF:08X})."
        )


def analyze_pdf_file(pdf, transition_percent, cancel_event):
    if cancel_event.is_set():
        return None
    try:
        try:
            pypdf_error_message = ""
            reader = PdfReader(str(pdf), strict=False)
            if reader.is_encrypted:
                decrypted = reader.decrypt("")
                if decrypted == 0:
                    raise ValueError("PDF yêu cầu mật khẩu")
            pages = []
            for page_number, page in enumerate(reader.pages, start=1):
                if cancel_event.is_set():
                    return None
                try:
                    pages.append(analyze_page(page, page_number, transition_percent))
                except Exception as page_exc:
                    pages.append({
                        "page_number": page_number,
                        "width_mm": 210,
                        "height_mm": 297,
                        "area_ratio": 1,
                        "detected_size": "A4",
                        "size": "A4",
                        "analysis_error": str(page_exc) or page_exc.__class__.__name__,
                    })
        except Exception as pypdf_error:
            pypdf_error_message = (
                str(pypdf_error) or pypdf_error.__class__.__name__
            )
            pages = analyze_pdfium_pages(
                pdf,
                transition_percent,
                cancel_event,
            )
            if pages is None:
                return None
        return {
            "name": pdf.name,
            "path": str(pdf),
            "pages": pages,
            "error": None,
        }
    except Exception as exc:
        if "pypdf_error_message" in locals() and pypdf_error_message:
            error = (
                f"pypdf: {pypdf_error_message}; PDFium: "
                f"{str(exc) or exc.__class__.__name__}"
            )
        else:
            error = str(exc) or exc.__class__.__name__
        return {
            "name": pdf.name,
            "path": str(pdf),
            "pages": [],
            "error": error,
        }


def analyze_pdfium_pages(pdf, transition_percent, cancel_event):
    import pypdfium2

    document = pypdfium2.PdfDocument(str(pdf), password="")
    try:
        pages = []
        for index in range(len(document)):
            if cancel_event.is_set():
                return None
            page = document[index]
            try:
                try:
                    width_points, height_points = page.get_size()
                    width_mm = abs(float(width_points) * 25.4 / 72)
                    height_mm = abs(float(height_points) * 25.4 / 72)
                    pages.append(analyze_page_dimensions_mm(
                        width_mm,
                        height_mm,
                        index + 1,
                        transition_percent,
                    ))
                except Exception as page_exc:
                    pages.append({
                        "page_number": index + 1,
                        "width_mm": 210,
                        "height_mm": 297,
                        "area_ratio": 1,
                        "detected_size": "A4",
                        "size": "A4",
                        "analysis_error": str(page_exc) or page_exc.__class__.__name__,
                    })
            finally:
                page.close()
        return pages
    finally:
        document.close()


def scan_worker(
    selections,
    transition_percent,
    cancel_event,
    rules=None,
    generation=0,
):
    completed = 0
    discovered = 0
    seen_files = set()
    pending = {}
    fatal_error = False
    worker_count = get_scan_worker_count()
    pending_limit = worker_count * 2

    try:
        with ThreadPoolExecutor(max_workers=worker_count) as executor:
            def pdf_candidates(selection):
                if selection.is_file() and selection.suffix.lower() == ".pdf":
                    yield selection
                elif selection.is_dir():
                    def raise_walk_error(error):
                        raise error

                    for current, _directories, filenames in os.walk(
                        selection,
                        onerror=raise_walk_error,
                    ):
                        if cancel_event.is_set():
                            return
                        for filename in filenames:
                            if filename.lower().endswith(".pdf"):
                                yield Path(current, filename)

            def publish_completed(wait_for_one=False):
                nonlocal completed
                if wait_for_one and pending:
                    done, _ = wait(
                        pending,
                        return_when=FIRST_COMPLETED,
                    )
                else:
                    done = {
                        future for future in pending
                        if future.done()
                    }
                for future in done:
                    pdf = pending.pop(future)
                    if future.cancelled():
                        continue
                    try:
                        record = future.result()
                    except Exception as exc:
                        record = {
                            "name": pdf.name,
                            "path": str(pdf),
                            "pages": [],
                            "error": str(exc) or exc.__class__.__name__,
                        }
                    if record is not None:
                        scan_events.put(("file_result", record))
                        completed += 1

            try:
                for selection in selections:
                    if cancel_event.is_set():
                        break
                    for pdf in pdf_candidates(selection):
                        if cancel_event.is_set():
                            break
                        if not pdf.is_file():
                            continue
                        file_key = normalize_path(pdf)
                        if file_key in seen_files:
                            continue
                        seen_files.add(file_key)
                        if rules is not None and not is_selected(pdf, rules):
                            continue
                        discovered += 1
                        future = executor.submit(
                            analyze_pdf_file,
                            pdf,
                            transition_percent,
                            cancel_event,
                        )
                        pending[future] = pdf
                        if len(pending) >= pending_limit:
                            publish_completed(wait_for_one=True)
                    if cancel_event.is_set():
                        break
            except Exception as exc:
                fatal_error = True
                scan_events.put((
                    "scan_fatal",
                    str(exc) or exc.__class__.__name__,
                ))

            scan_total_events.put((
                "scan_total",
                generation,
                discovered,
                not cancel_event.is_set() and not fatal_error,
            ))
            while pending:
                if cancel_event.is_set():
                    for future in pending:
                        future.cancel()
                publish_completed(wait_for_one=True)
    except Exception as exc:
        fatal_error = True
        scan_events.put(("scan_fatal", str(exc) or exc.__class__.__name__))
        scan_total_events.put(("scan_total", generation, discovered, False))

    scan_events.put((
        "scan_done",
        completed,
        cancel_event.is_set(),
        discovered,
    ))


def record_matches(record):
    query = search_var.get().strip().casefold()
    if query and query not in record["name"].casefold() and query not in record["path"].casefold():
        return False

    selected_size = size_filter_var.get()
    if selected_size == "Lỗi đọc":
        return bool(record["error"])
    if selected_size == "Tên trùng":
        name_key = record["name"].strip().casefold()
        return name_key in duplicate_name_keys
    if selected_size != "Tất cả":
        return any(page["size"] == selected_size for page in record["pages"])
    return True


def record_row(record):
    if record["error"]:
        return (
            record["name"],
            "Lỗi",
            0,
            "",
            f"Không thể đọc PDF: {record['error']}",
        )

    counts = Counter(page["size"] for page in record["pages"])
    details = "  |  ".join(f"{size}: {counts[size]}" for size in SIZES)
    a4_count = sum(SIZES[page["size"]][2] for page in record["pages"])
    return record["name"], len(record["pages"]), a4_count, details, "OK"


def insert_record_row(record, row_index=None, scroll=True):
    if record_matches(record) and not table.exists(record["tree_id"]):
        if record["error"]:
            tags = ("error",)
        else:
            tags = ("success",)
            if (
                row_index if row_index is not None
                else len(table.get_children())
            ) % 2:
                tags += ("stripe",)
        if record["name"].strip().casefold() in duplicate_name_keys:
            tags += ("duplicate",)
        table.insert(
            "",
            "end",
            iid=record["tree_id"],
            values=record_row(record),
            tags=tags,
        )
        if scroll and is_scanning:
            table.see(record["tree_id"])
        return True
    return False


def clear_treeview(widget):
    children = widget.get_children()
    for start in range(0, len(children), 500):
        widget.delete(*children[start:start + 500])


def flush_live_table_records():
    global live_table_render_after_id
    live_table_render_after_id = None
    batch = live_table_records[:2]
    del live_table_records[:2]
    last_inserted_id = None
    visible_rows = len(table.get_children())
    for record in batch:
        if insert_record_row(record, row_index=visible_rows, scroll=False):
            visible_rows += 1
            last_inserted_id = record["tree_id"]
    if last_inserted_id is not None and table.exists(last_inserted_id):
        table.see(last_inserted_id)
    if live_table_records:
        live_table_render_after_id = root.after(
            25,
            flush_live_table_records,
        )


def schedule_live_table_flush(records):
    global live_table_render_after_id
    live_table_records.extend(records)
    if live_table_render_after_id is None:
        live_table_render_after_id = root.after(
            30,
            flush_live_table_records,
        )


def render_table_chunk(generation, records, position):
    global render_after_id
    if generation != render_generation:
        return
    batch = records[position:position + 50]
    for record in batch:
        insert_record_row(record)
    position += len(batch)
    if position < len(records):
        render_after_id = root.after(
            16, render_table_chunk, generation, records, position
        )
    else:
        render_after_id = None


def render_table():
    global render_generation, render_after_id
    render_generation += 1
    generation = render_generation
    if render_after_id is not None:
        root.after_cancel(render_after_id)
        render_after_id = None
    clear_treeview(table)
    matching_records = [record for record in pdf_records if record_matches(record)]
    render_after_id = root.after(
        1, render_table_chunk, generation, matching_records, 0
    )


def refresh_summary():
    global excel_rows, excel_summary, duplicate_name_keys
    counts = Counter()
    total_files = 0
    total_pages = 0
    errors = 0
    excel_rows = []

    for record in pdf_records:
        if record["error"]:
            errors += 1
            excel_rows.append({
                "Ten file": record["name"],
                "Duong dan": record["path"],
                "So trang": "Lỗi",
                "A0": 0, "A1": 0, "A2": 0, "A3": 0, "A4": 0,
                "Quy doi A4": 0,
                "Trang thai": f"Không thể đọc PDF: {record['error']}",
            })
            continue

        file_counts = Counter(page["size"] for page in record["pages"])
        counts.update(file_counts)
        total_files += 1
        total_pages += len(record["pages"])
        a4_count = sum(SIZES[page["size"]][2] for page in record["pages"])
        excel_rows.append({
            "Ten file": record["name"],
            "Duong dan": record["path"],
            "So trang": len(record["pages"]),
            "A0": file_counts["A0"],
            "A1": file_counts["A1"],
            "A2": file_counts["A2"],
            "A3": file_counts["A3"],
            "A4": file_counts["A4"],
            "Quy doi A4": a4_count,
            "Trang thai": "OK",
        })

    a4_total = sum(counts[name] * SIZES[name][2] for name in SIZES)
    excel_summary = {
        "Tong tep PDF": total_files,
        "Tong trang": total_pages,
        "Quy doi A4": a4_total,
        "A0": counts["A0"],
        "A1": counts["A1"],
        "A2": counts["A2"],
        "A3": counts["A3"],
        "A4": counts["A4"],
        "File loi": errors,
        "Nguong chuyen kho (%)": scan_threshold_percent,
    }

    duplicate_name_keys = find_duplicate_name_keys(pdf_records)

    pdf_value.config(text=str(total_files))
    page_value.config(text=str(total_pages))
    a4_value.config(text=str(a4_total))
    error_value.config(text=str(errors))
    for name in SIZES:
        size_values[name].config(text=str(counts[name]))


def update_scan_summary(records):
    for record in records:
        if record["error"]:
            scan_live_summary["errors"] += 1
            continue

        file_counts = Counter(page["size"] for page in record["pages"])
        scan_live_summary["files"] += 1
        scan_live_summary["pages"] += len(record["pages"])
        scan_live_summary["a4"] += sum(
            SIZES[page["size"]][2] for page in record["pages"]
        )
        scan_live_summary.update(file_counts)

    pdf_value.config(text=str(scan_live_summary["files"]))
    page_value.config(text=str(scan_live_summary["pages"]))
    a4_value.config(text=str(scan_live_summary["a4"]))
    error_value.config(text=str(scan_live_summary["errors"]))
    for name in SIZES:
        size_values[name].config(text=str(scan_live_summary[name]))


def cancel_scan():
    if scan_cancel_event is not None and not scan_cancel_event.is_set():
        scan_cancel_event.set()
        scan_button.set_text("Đang hủy...")
        scan_button.set_state("disabled")
        set_status("Đang dừng quét sau file hiện tại...", "working")


def update_scan_progress(completed):
    if not scan_total_known:
        return
    total = scan_total_count
    value = min(completed, total)
    progress["value"] = value
    percent = int(value * 100 / total) if total else 0
    scan_percent_label.config(text=f"{percent}%")


def apply_root_pdf_count(directory, count, error):
    global scan_total_count, scan_total_known
    global tree_pdf_count, tree_pdf_count_path
    if root_path_var.get() != directory:
        return
    tree_pdf_count_path = normalize_path(directory)
    if error:
        tree_pdf_count = None
        return
    tree_pdf_count = count
    tree_pdf_counts[normalize_path(directory)] = count
    if (
        is_scanning
        and not scan_total_known
        and scan_total_hint_path == tree_pdf_count_path
    ):
        scan_total_count = count
        scan_total_known = True
        progress.stop()
        progress.configure(
            mode="determinate",
            maximum=max(count, 1),
        )
        update_scan_progress(len(pdf_records))


def poll_scan_events():
    global is_scanning, scan_cancel_event, scan_fatal_error, scan_file_count
    global scan_total_count, scan_total_known, scan_total_hint_path
    global live_table_render_after_id, duplicate_name_keys, duplicate_name_counts
    while True:
        try:
            total_event = scan_total_events.get_nowait()
        except queue.Empty:
            break
        if total_event[0] == "root_total":
            apply_root_pdf_count(*total_event[1:])
            continue
        if total_event[1] != scan_generation or not is_scanning:
            continue
        if total_event[0] == "scan_total" and total_event[3]:
            scan_total_count = total_event[2]
            scan_total_known = True
            progress.stop()
            progress.configure(
                mode="determinate",
                maximum=max(scan_total_count, 1),
            )
            update_scan_progress(len(pdf_records))

    file_results = 0
    new_records = []
    for _ in range(20):
        try:
            event = scan_events.get_nowait()
        except queue.Empty:
            break

        if event[0] == "file_result":
            record = event[1]
            record["tree_id"] = f"pdf_{len(pdf_records)}"
            pdf_records.append(record)
            new_records.append(record)
            name_key = record["name"].strip().casefold()
            duplicate_name_counts[name_key] += 1
            if duplicate_name_counts[name_key] > 1:
                duplicate_name_keys.add(name_key)
            file_results += 1
        elif event[0] == "scan_fatal":
            scan_fatal_error = event[1]
            set_status(f"Lỗi khi duyệt thư mục: {event[1]}", "warning")
        elif event[0] == "tree_count":
            directory, count, error = event[1:]
            if root_path_var.get() == directory:
                apply_root_pdf_count(directory, count, error)
                marker = checkbox_marker(directory)
                tree.item(
                    tree_root_item,
                    text=f"{marker}  Chọn tất cả PDF ({count})"
                )
                if error:
                    selection_label.config(
                        text=f"Tìm thấy {count} PDF; một số thư mục không đọc được: {error}",
                        fg="#D97706",
                    )
                else:
                    selection_label.config(
                        text=f"Đã tìm thấy {count} file PDF trong thư mục và thư mục con.",
                        fg="#64748B",
                    )
        elif event[0] == "tree_entries":
            item, generation, entries, error = event[1:]
            if generation == tree_population_generation and tree.exists(item):
                insert_tree_batch(item, generation, entries, 0)
                if error and root_path_var.get() == tree.item(item, "values")[0]:
                    selection_label.config(
                        text=f"Một số mục không thể đọc: {error}",
                        fg="#D97706",
                    )
        elif event[0] == "tree_entries_error":
            item, generation, error = event[1:]
            if generation == tree_population_generation and tree.exists(item):
                tree.insert(
                    item,
                    "end",
                    text=f"Không thể đọc thư mục: {error}",
                    values=("", "error")
                )
        elif event[0] == "folder_count":
            item, generation, path_text, count, error = event[1:]
            if (
                generation == tree_population_generation
                and tree.exists(item)
                and tree.item(item, "values")[0] == path_text
            ):
                tree_pdf_counts[normalize_path(path_text)] = count
                text = tree.item(item, "text")
                name = text.split("  📁  ", 1)[-1].split("  (", 1)[0]
                count_text = (
                    f"{count} PDF"
                    if not error
                    else "PDF không đếm được"
                )
                tree.item(
                    item,
                    text=f"{checkbox_marker(path_text)}  📁  {name}  ({count_text})",
                )
                if (
                    item_state(Path(path_text), selection_rules) != "unchecked"
                ):
                    selection_label.config(
                        text=f"Mục đang chọn · {count_text}",
                        fg="#64748B",
                    )
        elif event[0] == "scan_done":
            is_scanning = False
            if scan_cancel_event is not None:
                scan_cancel_event.set()
            scan_cancel_event = None
            scan_button.set_text("Quét")
            scan_button.set_state("normal")
            export_button.set_state("normal")
            scan_file_count = event[3]
            scan_total_hint_path = None
            scan_count_label.config(
                text=f"Đã quét: {event[1]} file"
            )
            progress.stop()
            progress.configure(mode="determinate")
            if event[2]:
                if scan_total_known:
                    progress.configure(
                        maximum=max(scan_total_count, 1),
                    )
                    update_scan_progress(event[1])
                else:
                    progress.configure(maximum=max(event[1], 1))
                    progress["value"] = 0
                    scan_percent_label.config(text="Đã hủy")
            elif scan_fatal_error:
                if scan_total_known:
                    progress.configure(
                        maximum=max(scan_total_count, 1),
                    )
                    update_scan_progress(event[1])
                else:
                    progress.configure(maximum=max(scan_file_count, 1))
                    progress["value"] = event[1]
                    scan_percent_label.config(text="Lỗi")
            else:
                scan_total_count = scan_file_count
                scan_total_known = True
                progress.configure(maximum=max(scan_file_count, 1))
                progress["value"] = max(scan_file_count, 1)
                scan_percent_label.config(text="100%")
            if live_table_render_after_id is not None:
                root.after_cancel(live_table_render_after_id)
                live_table_render_after_id = None
            live_table_records.clear()
            refresh_summary()
            render_table()
            if event[2]:
                set_status(
                    f"Đã hủy · hoàn tất {event[1]}/{scan_file_count} file",
                    "warning"
                )
            elif scan_fatal_error:
                set_status(f"Lỗi khi quét: {scan_fatal_error}", "warning")
            elif scan_file_count == 0:
                set_status("Không tìm thấy file PDF trong mục đã chọn", "warning")
            elif not pdf_records:
                set_status("Không có kết quả PDF để hiển thị", "warning")
            else:
                error_count = sum(bool(record["error"]) for record in pdf_records)
                set_status(
                    f"Hoàn tất · {len(pdf_records)} file · {error_count} file lỗi",
                    "success"
                )
    if file_results:
        if is_scanning:
            update_scan_summary(new_records)
            schedule_live_table_flush(new_records)
        scan_count_label.config(text=f"Đã quét: {len(pdf_records)} file")
        update_scan_progress(len(pdf_records))
    events_pending = not scan_events.empty() or not scan_total_events.empty()
    root.after(50 if events_pending else 100, poll_scan_events)


def scan_folder(folder, rules=None, total_count=None, total_hint_path=None):
    global last_browse_path, pdf_records, scan_cancel_event, is_scanning
    global scan_threshold_percent, excel_rows, excel_summary
    global scan_fatal_error, scan_file_count, scan_total_count
    global scan_total_known, scan_generation, scan_total_hint_path
    global live_table_render_after_id, duplicate_name_keys, duplicate_name_counts
    if is_scanning:
        set_status("Đang quét; hãy hủy lượt hiện tại trước khi quét lượt mới.", "warning")
        return
    try:
        transition_percent = float(transition_percent_var.get())
    except ValueError:
        set_status("Tỷ lệ chuyển khổ phải là một số không âm.", "warning")
        return
    if not math.isfinite(transition_percent) or transition_percent < 0:
        set_status("Tỷ lệ chuyển khổ phải là một số không âm.", "warning")
        return

    selections = (
        [Path(path) for path in folder]
        if isinstance(folder, (list, tuple))
        else [Path(folder)]
    )
    if not selections:
        set_status("Chưa chọn thư mục hoặc file PDF.", "warning")
        return
    if len(selections) == 1:
        folder_label.config(text=f"Đang chọn: {selections[0]}")
    else:
        folder_label.config(text=f"Đang chọn: {len(selections)} mục")
    last_browse_path = (
        selections[0] if selections[0].is_dir() else selections[0].parent
    )

    pdf_records = []
    excel_rows = []
    excel_summary = {}
    scan_live_summary.clear()
    duplicate_name_keys.clear()
    duplicate_name_counts.clear()
    live_table_records.clear()
    if live_table_render_after_id is not None:
        root.after_cancel(live_table_render_after_id)
        live_table_render_after_id = None
    render_table()
    pdf_value.config(text="0")
    page_value.config(text="0")
    a4_value.config(text="0")
    error_value.config(text="0")
    for value in size_values.values():
        value.config(text="0")
    scan_threshold_percent = transition_percent
    scan_fatal_error = None
    scan_file_count = 0
    scan_total_count = total_count if total_count is not None else 0
    scan_total_known = total_count is not None
    scan_total_hint_path = (
        normalize_path(total_hint_path) if total_hint_path else None
    )
    scan_generation += 1

    scan_count_label.config(text="Đã quét: 0 file")
    progress["value"] = 0
    if scan_total_known:
        progress.stop()
        progress.configure(
            mode="determinate",
            maximum=max(scan_total_count, 1),
        )
        scan_percent_label.config(text="0%")
    else:
        progress.configure(mode="indeterminate")
        progress.start(12)
        scan_percent_label.config(text="Đếm...")
    scan_button.set_text("Hủy quét")
    scan_button.set_state("normal")
    export_button.set_state("disabled")
    set_status(
        f"Đang quét PDF... ({get_scan_worker_count()} luồng)",
        "working",
    )
    scan_cancel_event = threading.Event()
    is_scanning = True
    worker = threading.Thread(
        target=scan_worker,
        args=(
            selections,
            transition_percent,
            scan_cancel_event,
            rules,
            scan_generation,
        ),
        daemon=True,
    )
    worker.start()


def choose_source():
    selected = filedialog.askdirectory(
        title="Chọn thư mục gốc",
        initialdir=str(last_browse_path)
    )
    if selected:
        load_root(selected)


def count_pdf_files_worker(directory):
    errors = []

    def handle_walk_error(error):
        if not errors:
            errors.append(str(error))

    try:
        count = sum(
            name.lower().endswith(".pdf")
            for _current, _directories, filenames in os.walk(
                directory,
                onerror=handle_walk_error,
            )
            for name in filenames
        )
        error = errors[0] if errors else ""
        scan_total_events.put((
            "root_total",
            str(directory),
            count,
            error,
        ))
        scan_events.put((
            "tree_count",
            str(directory),
            count,
            error,
        ))
    except Exception as exc:
        scan_total_events.put((
            "root_total",
            str(directory),
            0,
            str(exc),
        ))
        scan_events.put(("tree_count", str(directory), 0, str(exc)))


def read_tree_entries_worker(item, generation, path_text):
    entries = []
    first_error = ""
    try:
        for entry in Path(path_text).iterdir():
            try:
                if entry.is_dir():
                    try:
                        count = sum(
                            1
                            for child in entry.iterdir()
                            if child.is_file()
                            and child.suffix.lower() == ".pdf"
                        )
                        entries.append(("directory", entry, count, ""))
                    except OSError as exc:
                        entries.append(("directory", entry, 0, str(exc)))
                elif entry.is_file() and entry.suffix.lower() == ".pdf":
                    entries.append(("file", entry, 0, ""))
            except OSError as exc:
                if not first_error:
                    first_error = str(exc)
        entries.sort(key=lambda pair: (pair[0] != "directory", pair[1].name.casefold()))
    except OSError as exc:
        scan_events.put(("tree_entries_error", item, generation, str(exc)))
        return
    scan_events.put(("tree_entries", item, generation, entries, first_error))


def count_folder_worker(item, generation, path_text):
    directory = Path(path_text)
    errors = []

    def handle_walk_error(error):
        if not errors:
            errors.append(str(error))

    try:
        count = sum(
            filename.lower().endswith(".pdf")
            for _current, _directories, filenames in os.walk(
                directory,
                onerror=handle_walk_error,
            )
            for filename in filenames
        )
        scan_events.put((
            "folder_count",
            item,
            generation,
            str(directory),
            count,
            errors[0] if errors else "",
        ))
    except Exception as exc:
        scan_events.put((
            "folder_count",
            item,
            generation,
            str(directory),
            0,
            str(exc),
        ))


def insert_tree_batch(item, generation, entries, position):
    if generation != tree_population_generation or not tree.exists(item):
        return
    batch = entries[position:position + 50]
    for kind, entry, count, error in batch:
        if kind == "directory":
            tree_pdf_counts[normalize_path(entry)] = count
            count_text = (
                f"{count} PDF trực tiếp"
                if not error
                else "PDF không đếm được"
            )
            child = tree.insert(
                item,
                "end",
                text=f"{checkbox_marker(entry)}  📁  {entry.name}  ({count_text})",
                values=(str(entry), "directory")
            )
            tree.insert(
                child, "end", text="Mở thư mục", values=("", "placeholder")
            )
        else:
            tree.insert(
                item,
                "end",
                text=f"{checkbox_marker(entry)}  📄  {entry.name}",
                values=(str(entry), "file")
            )
    position += len(batch)
    if position < len(entries):
        root.after(16, insert_tree_batch, item, generation, entries, position)


def load_root(path):
    global last_browse_path, tree_root_item, tree_population_generation
    global tree_pdf_count, tree_pdf_count_path

    directory = Path(path).expanduser()
    if not directory.is_dir():
        selection_label.config(
            text="Đường dẫn không phải là thư mục hợp lệ.",
            fg="#D97706"
        )
        return

    tree_pdf_counts.clear()
    last_browse_path = directory
    tree_pdf_count = None
    tree_pdf_count_path = normalize_path(directory)
    root_path_var.set(str(directory))
    folder_label.config(text=f"Đang chọn: {directory}")
    clear_treeview(tree)
    selection_rules.clear()
    tree_population_generation += 1
    tree_root_item = tree.insert(
        "",
        "end",
        text=f"{checkbox_marker(directory)}  Chọn tất cả PDF (đang đếm...)",
        values=(str(directory), "all"),
        open=True
    )
    populate_tree(tree_root_item, tree_population_generation)
    selection_label.config(
        text="Đang đếm file PDF trong thư mục...",
        fg="#64748B"
    )
    threading.Thread(
        target=count_pdf_files_worker,
        args=(directory,),
        daemon=True,
    ).start()


def populate_tree(item, generation=None):
    if generation is None:
        generation = tree_population_generation
    path_text, _kind = tree.item(item, "values")
    threading.Thread(
        target=read_tree_entries_worker,
        args=(item, generation, path_text),
        daemon=True,
    ).start()


def on_tree_open(_event=None):
    item = tree.focus()
    children = tree.get_children(item)
    if len(children) == 1 and tree.set(children[0], "kind") == "placeholder":
        tree.delete(children[0])
        populate_tree(item)


def checkbox_marker(path):
    return {
        "checked": "☑",
        "partial": "◩",
        "unchecked": "☐",
    }[item_state(Path(path), selection_rules)]


def refresh_tree_checks(parent=""):
    for item in tree.get_children(parent):
        path_text, kind = tree.item(item, "values")
        if kind in ("all", "directory", "file"):
            text = tree.item(item, "text")
            tree.item(item, text=f"{checkbox_marker(path_text)}{text[1:]}")
            refresh_tree_checks(item)


def toggle_tree_item(item):
    path_text, kind = tree.item(item, "values")
    if kind not in ("all", "directory", "file"):
        return

    path = Path(path_text)
    key = normalize_path(path)
    selected = item_state(path, selection_rules) != "checked"
    for rule_key, (rule_path, _selected) in list(selection_rules.items()):
        if is_same_or_descendant(rule_path, path):
            del selection_rules[rule_key]
    selection_rules[key] = (path, selected)
    refresh_tree_checks()
    if kind == "file":
        message = "Đã chọn file PDF." if selected else "Đã bỏ chọn file PDF."
    else:
        count = tree_pdf_counts.get(normalize_path(path))
        count_text = (
            f"{count} file PDF trực tiếp"
            if count is not None
            else "Đang đếm file PDF trong thư mục"
        )
        message = (
            f"Đã chọn mục này · {count_text}"
            if selected
            else f"Đã bỏ chọn mục này · {count_text}"
        )
        if selected:
            text = tree.item(item, "text")
            name = text.split("  📁  ", 1)[-1].split("  (", 1)[0]
            tree.item(
                item,
                text=f"{checkbox_marker(path)}  📁  {name}  (đang đếm...)",
            )
            threading.Thread(
                target=count_folder_worker,
                args=(item, tree_population_generation, str(path)),
                daemon=True,
            ).start()
    selection_label.config(
        text=message,
        fg="#64748B"
    )


def on_tree_click(event):
    item = tree.identify_row(event.y)
    if item and tree.identify_element(event.x, event.y) != "Treeitem.indicator":
        toggle_tree_item(item)
        return "break"


def calculate_checked():
    roots = selected_roots(selection_rules)
    if not roots:
        messagebox.showwarning(
            "Chưa chọn mục",
            "Đánh dấu thư mục hoặc file PDF cần tính trước.",
        )
        return
    root_path = Path(tree.item(tree_root_item, "values")[0])
    selects_entire_root = (
        len(roots) == 1
        and normalize_path(roots[0]) == normalize_path(root_path)
        and all(selected for _path, selected in selection_rules.values())
    )
    total_count = (
        tree_pdf_count
        if (
            selects_entire_root
            and tree_pdf_count_path == normalize_path(root_path)
        )
        else None
    )
    scan_folder(
        roots,
        selection_rules.copy(),
        total_count,
        root_path if selects_entire_root else None,
    )


def toggle_scan():
    if is_scanning:
        cancel_scan()
    else:
        calculate_checked()


def animate_status():
    global status_animation_after, status_animation_frame
    if not status_animation_active:
        status_animation_after = None
        return
    frames = ("◐", "◓", "◑", "◒")
    status_dot.config(text=frames[status_animation_frame], fg="#60A5FA")
    status_animation_frame = (status_animation_frame + 1) % len(frames)
    status_animation_after = root.after(140, animate_status)


def set_status(text, kind="ready"):
    global status_animation_after, status_animation_active
    colors = {
        "ready": "#4ADE80",
        "working": "#60A5FA",
        "success": "#34D399",
        "warning": "#FBBF24",
    }
    pill_colors = {
        "ready": "#14352B",
        "working": "#172F4D",
        "success": "#14352B",
        "warning": "#4A3916",
    }
    status_pill.config(
        bg=pill_colors[kind],
        highlightbackground=colors[kind],
    )
    status_dot.config(bg=pill_colors[kind], fg=colors[kind])
    status.config(
        text=text,
        bg=pill_colors[kind],
        fg=colors[kind],
    )
    if kind == "working":
        if not status_animation_active:
            status_animation_active = True
            animate_status()
    else:
        status_animation_active = False
        if status_animation_after is not None:
            root.after_cancel(status_animation_after)
            status_animation_after = None
        status_dot.config(text="●", fg=colors[kind])


class RoundedButton(tk.Canvas):
    def __init__(
        self,
        parent,
        text,
        command,
        bg,
        fg,
        activebackground,
        activeforeground,
        font,
        padx=10,
        pady=5,
        cursor="hand2",
    ):
        self._text = text
        self._command = command
        self._background = bg
        self._foreground = fg
        self._active_background = activebackground
        self._active_foreground = activeforeground
        self._font = tkfont.Font(root=parent, font=font)
        self._padx = padx
        self._pady = pady
        self._state = "normal"
        self._hovered = False

        super().__init__(
            parent,
            bg=parent.cget("bg"),
            highlightthickness=0,
            borderwidth=0,
            cursor=cursor,
            takefocus=True,
        )
        self.bind("<Button-1>", self._invoke)
        self.bind("<Return>", self._invoke)
        self.bind("<space>", self._invoke)
        self.bind("<Enter>", lambda _event: self.set_hovered(True))
        self.bind("<Leave>", lambda _event: self.set_hovered(False))
        self._redraw()

    def _redraw(self):
        width = self._font.measure(self._text) + self._padx * 2
        height = max(self._font.metrics("linespace") + self._pady * 2, 28)
        radius = min(9, height // 2)
        background = self._background
        foreground = self._foreground

        if self._state == "disabled":
            background = "#CBD5E1"
            foreground = "#64748B"
        elif self._hovered:
            background = self._active_background
            foreground = self._active_foreground

        self.configure(width=width, height=height)
        self.delete("all")
        corners = (
            (0, 0, 2 * radius, 2 * radius, 90),
            (width - 2 * radius, 0, width, 2 * radius, 0),
            (width - 2 * radius, height - 2 * radius, width, height, 270),
            (0, height - 2 * radius, 2 * radius, height, 180),
        )
        for x1, y1, x2, y2, start in corners:
            self.create_arc(
                x1,
                y1,
                x2,
                y2,
                start=start,
                extent=90,
                style=tk.PIESLICE,
                fill=background,
                outline=background,
            )
        self.create_rectangle(
            radius,
            0,
            width - radius,
            height,
            fill=background,
            outline=background,
        )
        self.create_rectangle(
            0,
            radius,
            width,
            height - radius,
            fill=background,
            outline=background,
        )
        self.create_text(
            width // 2,
            height // 2,
            text=self._text,
            fill=foreground,
            font=self._font,
        )

    def _invoke(self, _event):
        if self._state == "normal" and self._command is not None:
            self._command()
        return "break"

    def set_text(self, text):
        self._text = text
        self._redraw()

    def set_state(self, state):
        self._state = state
        self.configure(cursor="arrow" if state == "disabled" else "hand2")
        self._redraw()

    def set_hovered(self, hovered):
        self._hovered = hovered and self._state == "normal"
        self._redraw()


def collapse_folder_panel():
    global folder_panel_collapsed
    if folder_panel_collapsed:
        return
    folder_panel.pack_forget()
    collapsed_folder_toggle.pack(
        side="left",
        fill="y",
        padx=(0, 8),
        before=results_panel,
    )
    folder_panel_collapsed = True


def expand_folder_panel():
    global folder_panel_collapsed
    if not folder_panel_collapsed:
        return
    collapsed_folder_toggle.pack_forget()
    folder_panel.pack(
        side="left",
        fill="y",
        padx=(0, 14),
        before=results_panel,
    )
    folder_panel_collapsed = False


def column_name(index):
    name = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(65 + remainder) + name
    return name


def worksheet_xml(headers, rows):
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
        '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews>',
        '<cols>'
    ]

    for column_index, header in enumerate(headers, start=1):
        width = 18
        if header in ("Duong dan", "Ten file"):
            width = 36
        if header in ("Trang thai",):
            width = 24
        if header in ("Kich thuoc (mm)",):
            width = 22
        lines.append(
            f'<col min="{column_index}" max="{column_index}" width="{width}" customWidth="1"/>'
        )
    lines.append('</cols><sheetData>')

    def append_row(row_index, values, header=False):
        cells = []
        for column_index, value in enumerate(values, start=1):
            reference = f"{column_name(column_index)}{row_index}"
            style = ' s="1"' if header else ""
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cells.append(
                    f'<c r="{reference}"{style}><v>{value}</v></c>'
                )
            else:
                text = escape(str(value))
                cells.append(
                    f'<c r="{reference}" t="inlineStr"{style}><is><t>{text}</t></is></c>'
                )
        lines.append(f'<row r="{row_index}">' + "".join(cells) + "</row>")

    append_row(1, headers, header=True)
    for row_index, row in enumerate(rows, start=2):
        append_row(row_index, row)

    lines.append('</sheetData><autoFilter ref="A1:' + column_name(len(headers)) + str(len(rows) + 1) + '"/></worksheet>')
    return "".join(lines)


def export_excel():
    if is_scanning:
        set_status("Hãy đợi quét xong trước khi xuất Excel.", "warning")
        return
    if not excel_rows:
        set_status("Chưa có dữ liệu để xuất Excel", "warning")
        return

    folder_name = last_browse_path.name or "thu muc"
    output = filedialog.asksaveasfilename(
        title="Xuất file Excel",
        initialfile=f"Kết quả đếm trang của {folder_name}.xlsx",
        defaultextension=".xlsx",
        filetypes=[("Excel workbook", "*.xlsx")]
    )
    if not output:
        return

    headers = [
        "Tên file",
        "Tổng trang",
        "Tổng trang quy đổi A4",
        "A4",
        "A3",
        "A2",
        "A1",
        "A0",
        "Ghi chú",
    ]
    if len(excel_rows) > 1_048_575:
        set_status(
            "Excel không hỗ trợ quá 1.048.575 dòng dữ liệu trong một trang tính.",
            "warning"
        )
        return
    rows = [
        [
            row["Ten file"],
            row["So trang"],
            row["Quy doi A4"],
            row["A4"],
            row["A3"],
            row["A2"],
            row["A1"],
            row["A0"],
            "" if row["Trang thai"] == "OK" else row["Trang thai"],
        ]
        for row in excel_rows
    ]

    content_types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>'''

    workbook = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="Thống kê" sheetId="1" r:id="rId1"/></sheets>
</workbook>'''

    workbook_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''

    root_rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>'''

    styles = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2563EB"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs>
</styleSheet>'''

    try:
        with ZipFile(output, "w", ZIP_DEFLATED) as workbook_file:
            workbook_file.writestr("[Content_Types].xml", content_types)
            workbook_file.writestr("_rels/.rels", root_rels)
            workbook_file.writestr("xl/workbook.xml", workbook)
            workbook_file.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
            workbook_file.writestr("xl/styles.xml", styles)
            workbook_file.writestr(
                "xl/worksheets/sheet1.xml",
                worksheet_xml(headers, rows)
            )
        set_status(f"Đã xuất Excel: {Path(output).name}", "success")
        messagebox.showinfo(
            "Xuất Excel thành công",
            f"Đã xuất file Excel thành công:\n{output}",
        )
    except Exception as exc:
        set_status(f"Không thể xuất Excel: {exc}", "warning")


def table_record_for_row(row_id):
    return next(
        (item for item in pdf_records if item["tree_id"] == row_id),
        None,
    )


def open_file_location(event):
    row_id = table.identify_row(event.y)
    record = table_record_for_row(row_id)
    if record is None:
        return
    open_file_location_for_record(record)


def show_table_context_menu(event):
    row_id = table.identify_row(event.y)
    record = table_record_for_row(row_id)
    if record is None:
        return "break"
    table.selection_set(row_id)
    menu = tk.Menu(root, tearoff=0)
    menu.add_command(
        label="Mở thư mục chứa tệp",
        command=lambda: open_file_location_for_record(record),
    )
    menu.add_command(
        label="Xem chi tiết trang",
        command=lambda: open_page_details(record=record),
        state="disabled" if record["error"] else "normal",
    )
    try:
        menu.tk_popup(event.x_root, event.y_root)
    finally:
        menu.grab_release()
    return "break"


def open_file_location_for_record(record):
    file_path = Path(record["path"])
    if not file_path.is_file():
        set_status(f"Không tìm thấy file: {file_path}", "warning")
        return
    try:
        subprocess.Popen(["explorer.exe", "/select,", str(file_path)])
    except OSError as exc:
        set_status(f"Không thể mở thư mục chứa file: {exc}", "warning")
        return
    if is_scanning:
        if scan_cancel_event is not None and scan_cancel_event.is_set():
            set_status("Đang dừng quét sau file hiện tại...", "working")
        else:
            set_status("Đang quét PDF...", "working")
    else:
        set_status(f"Đã mở thư mục chứa {record['name']}.", "success")


def open_page_details(event=None, record=None):
    if record is None and event is not None:
        row_id = table.identify_row(event.y)
        record = table_record_for_row(row_id)
    if record is None:
        return

    window = tk.Toplevel(root)
    window.title(f"Chi tiết trang · {record['name']}")
    window.geometry("900x500")
    window.minsize(720, 360)
    window.configure(bg="#F1F5F9")

    tk.Label(
        window,
        text=record["path"],
        bg="#F1F5F9",
        fg="#64748B",
        anchor="w",
        font=("Segoe UI", 9),
    ).pack(fill="x", padx=14, pady=(12, 4))

    columns = (
        "page", "dimensions", "area", "detected",
        "current", "a4",
    )
    page_frame = tk.Frame(window, bg="#F1F5F9")
    page_frame.pack(fill="both", expand=True, padx=12, pady=8)
    page_scroll_y = ttk.Scrollbar(page_frame, orient="vertical")
    page_scroll_x = ttk.Scrollbar(page_frame, orient="horizontal")
    page_table = ttk.Treeview(
        page_frame,
        columns=columns,
        show="headings",
        style="Modern.Treeview",
        selectmode="browse",
        yscrollcommand=page_scroll_y.set,
        xscrollcommand=page_scroll_x.set,
    )
    page_scroll_y.config(command=page_table.yview)
    page_scroll_x.config(command=page_table.xview)
    headings = {
        "page": "Trang",
        "dimensions": "MediaBox (mm)",
        "area": "Tỷ lệ diện tích A4",
        "detected": "Nhận diện",
        "current": "Khổ hiện tại",
        "a4": "Quy đổi A4",
    }
    widths = {
        "page": 65,
        "dimensions": 170,
        "area": 130,
        "detected": 100,
        "current": 110,
        "a4": 100,
    }
    for column in columns:
        page_table.heading(column, text=headings[column])
        page_table.column(
            column,
            width=widths[column],
            minwidth=60,
            anchor="center" if column != "dimensions" else "w",
        )
    page_table.grid(row=0, column=0, sticky="nsew")
    page_scroll_y.grid(row=0, column=1, sticky="ns")
    page_scroll_x.grid(row=1, column=0, sticky="ew")
    page_frame.rowconfigure(0, weight=1)
    page_frame.columnconfigure(0, weight=1)

    def populate_pages(selected_id=None):
        clear_treeview(page_table)
        def insert_page_chunk(position):
            for index in range(position, min(position + 50, len(record["pages"]))):
                page = record["pages"][index]
                page_table.insert(
                    "",
                    "end",
                    iid=str(index),
                    values=(
                        page["page_number"],
                        f'{page["width_mm"]:.2f} × {page["height_mm"]:.2f}',
                        f'{page["area_ratio"]:.4f}',
                        page["detected_size"],
                        page["size"],
                        SIZES[page["size"]][2],
                    ),
                )
            position += 50
            if position < len(record["pages"]):
                window.after(16, insert_page_chunk, position)
            elif selected_id is not None and page_table.exists(selected_id):
                page_table.selection_set(selected_id)
                page_table.see(selected_id)
            elif record["pages"]:
                page_table.selection_set("0")

        insert_page_chunk(0)

    populate_pages()

    edit_bar = tk.Frame(window, bg="#F1F5F9")
    edit_bar.pack(fill="x", padx=12, pady=(0, 12))
    tk.Label(
        edit_bar,
        text="Sửa khổ của trang đang chọn:",
        bg="#F1F5F9",
        fg="#334155",
        font=("Segoe UI", 9),
    ).pack(side="left")
    edited_size_var = tk.StringVar(value="A4")
    size_editor = ttk.Combobox(
        edit_bar,
        textvariable=edited_size_var,
        values=tuple(SIZES),
        state="readonly",
        width=7,
    )
    size_editor.pack(side="left", padx=8)

    def select_page(_event=None):
        selected = page_table.selection()
        if selected:
            page = record["pages"][int(selected[0])]
            edited_size_var.set(page["size"])

    def apply_page_size():
        selected = page_table.selection()
        new_size = edited_size_var.get()
        if not selected or new_size not in SIZES:
            set_status("Chọn trang và khổ giấy hợp lệ để cập nhật.", "warning")
            return
        page = record["pages"][int(selected[0])]
        set_page_size(page, new_size)
        refresh_summary()
        render_table()
        populate_pages(selected[0])
        set_status(
            f"Đã cập nhật trang {page['page_number']} của {record['name']}.",
            "success",
        )

    page_table.bind("<<TreeviewSelect>>", select_page)
    select_page()
    RoundedButton(
        edit_bar,
        text="Cập nhật khổ",
        command=apply_page_size,
        bg="#2563EB",
        fg="#FFFFFF",
        activebackground="#1D4ED8",
        activeforeground="#FFFFFF",
        cursor="hand2",
        font=("Segoe UI", 9, "bold"),
        padx=12,
        pady=5,
    ).pack(side="left")


set_windows_app_user_model_id()
root = tk.Tk()
root.title(APP_TITLE)
app_icon_path = resource_path("pdf_page_counter_tool.png")
if not app_icon_path.is_file():
    app_icon_path = resource_path("supervisor_pdf_counter.ico")
if app_icon_path.is_file():
    if app_icon_path.suffix.lower() == ".ico":
        root.iconbitmap(str(app_icon_path))
    else:
        app_icon_image = tk.PhotoImage(file=str(app_icon_path))
        root.iconphoto(True, app_icon_image)
root.geometry("1280x860")
root.minsize(1080, 720)
root.configure(bg="#F8FAFC")

style = ttk.Style(root)
try:
    style.theme_use("clam")
except tk.TclError:
    pass

style.configure(
    "Horizontal.TProgressbar",
    troughcolor="#DBEAFE",
    background="#2563EB",
    bordercolor="#DBEAFE",
    lightcolor="#2563EB",
    darkcolor="#2563EB",
    thickness=9,
)
style.configure(
    "TEntry",
    fieldbackground="#FFFFFF",
    foreground="#0F172A",
    padding=(8, 6),
)
style.configure(
    "TCombobox",
    fieldbackground="#FFFFFF",
    foreground="#0F172A",
    padding=5,
)
style.configure(
    "Modern.Treeview",
    background="#FFFFFF",
    foreground="#1E293B",
    fieldbackground="#FFFFFF",
    borderwidth=0,
    rowheight=30,
    font=("Segoe UI", 9),
)
style.configure(
    "Modern.Treeview.Heading",
    background="#F1F5F9",
    foreground="#475569",
    borderwidth=0,
    relief="flat",
    padding=(8, 9),
    font=("Segoe UI", 9, "bold"),
)
style.map(
    "Modern.Treeview",
    background=[("selected", "#DBEAFE")],
    foreground=[("selected", "#1E3A8A")],
)

header = tk.Frame(root, bg="#0F172A", height=72)
header.pack(fill="x")
header.pack_propagate(False)

brand = tk.Frame(header, bg="#0F172A")
brand.pack(side="left", fill="y", padx=24)

logo = tk.Label(
    brand,
    text="PDF",
    bg="#2563EB",
    fg="#FFFFFF",
    font=("Segoe UI", 11, "bold"),
    width=4,
    height=1
)
logo.pack(side="left", pady=18)

tk.Label(
    brand,
    text=APP_TITLE,
    bg="#0F172A",
    fg="#F8FAFC",
    font=("Segoe UI", 16, "bold")
).pack(side="left", padx=12)

tk.Label(
    header,
    text="CÔNG CỤ KIỂM TRA SỐ HÓA",
    bg="#0F172A",
    fg="#94A3B8",
    font=("Segoe UI", 9, "bold"),
).pack(side="right", padx=26)

header_status = tk.Frame(header, bg="#0F172A")
header_status.pack(side="right", padx=(0, 20))

status_pill = tk.Frame(
    header_status,
    bg="#14352B",
    highlightthickness=1,
    highlightbackground="#4ADE80",
)
status_pill.pack(side="left", pady=15)

status_dot = tk.Label(
    status_pill,
    text="●",
    bg="#14352B",
    fg="#4ADE80",
    width=2,
    font=("Segoe UI", 10, "bold"),
)
status_dot.pack(side="left", padx=(7, 2), pady=5)
status = tk.Label(
    status_pill,
    text="Sẵn sàng",
    bg="#14352B",
    fg="#4ADE80",
    font=("Segoe UI", 9, "bold"),
    anchor="e",
)
status.pack(side="left", padx=(0, 10), pady=5)

tk.Frame(root, bg="#2563EB", height=3).pack(fill="x")

body = tk.Frame(root, bg="#F8FAFC")
body.pack(fill="both", expand=True, padx=18, pady=12)

folder_panel = tk.Frame(
    body,
    bg="#FFFFFF",
    width=286,
    highlightthickness=1,
    highlightbackground="#E2E8F0"
)
folder_panel.pack(side="left", fill="y", padx=(0, 14))
folder_panel.pack_propagate(False)

collapsed_folder_toggle = tk.Frame(body, bg="#F8FAFC", width=42)
collapsed_folder_toggle.pack_propagate(False)
expand_folder_button = RoundedButton(
    collapsed_folder_toggle,
    text="›",
    command=expand_folder_panel,
    bg="#FFFFFF",
    fg="#2563EB",
    activebackground="#DBEAFE",
    activeforeground="#1D4ED8",
    cursor="hand2",
    font=("Segoe UI", 14, "bold"),
    padx=8,
    pady=6,
)
expand_folder_button.pack(fill="x", pady=(0, 8))

folder_header = tk.Frame(folder_panel, bg="#FFFFFF")
folder_header.pack(fill="x", padx=12, pady=(12, 10))
tk.Label(
    folder_header,
    text="THƯ MỤC & TỆP PDF",
    bg="#FFFFFF",
    fg="#0F172A",
    font=("Segoe UI", 8, "bold"),
).pack(side="left")
collapse_folder_button = RoundedButton(
    folder_header,
    text="‹",
    command=collapse_folder_panel,
    bg="#F1F5F9",
    fg="#475569",
    activebackground="#E2E8F0",
    activeforeground="#1E293B",
    cursor="hand2",
    font=("Segoe UI", 11, "bold"),
    padx=6,
    pady=4,
)
collapse_folder_button.pack(side="right", padx=(6, 0))
action = RoundedButton(
    folder_header,
    text="Chọn thư mục",
    command=choose_source,
    bg="#2563EB",
    fg="#FFFFFF",
    activebackground="#1D4ED8",
    activeforeground="#FFFFFF",
    cursor="hand2",
    font=("Segoe UI", 9, "bold"),
    padx=9,
    pady=5,
)
action.pack(side="right")

root_path_var = tk.StringVar(value=str(last_browse_path))
path_bar = tk.Frame(folder_panel, bg="#FFFFFF")
path_bar.pack(fill="x", padx=12, pady=(0, 10))
path_entry = ttk.Entry(path_bar, textvariable=root_path_var)
path_entry.pack(side="left", fill="x", expand=True)
RoundedButton(
    path_bar,
    text="...",
    command=choose_source,
    bg="#E2E8F0",
    fg="#334155",
    activebackground="#CBD5E1",
    activeforeground="#334155",
    cursor="hand2",
    font=("Segoe UI", 9, "bold"),
    padx=9,
    pady=4,
).pack(side="left", padx=(5, 0))
RoundedButton(
    path_bar,
    text="Mở",
    command=lambda: load_root(root_path_var.get()),
    bg="#2563EB",
    fg="#FFFFFF",
    activebackground="#1D4ED8",
    activeforeground="#FFFFFF",
    cursor="hand2",
    font=("Segoe UI", 9, "bold"),
    padx=10,
    pady=4,
).pack(side="left", padx=(5, 0))
path_entry.bind("<Return>", lambda _event: load_root(root_path_var.get()))

tree_frame = tk.Frame(folder_panel, bg="#FFFFFF")
tree_frame.pack(fill="both", expand=True, padx=10)
tree_scroll = ttk.Scrollbar(tree_frame, orient="vertical")
tree = ttk.Treeview(
    tree_frame,
    columns=("path", "kind"),
    displaycolumns=(),
    selectmode="none",
    style="Modern.Treeview",
    yscrollcommand=tree_scroll.set
)
tree_scroll.config(command=tree.yview)
tree.pack(side="left", fill="both", expand=True)
tree_scroll.pack(side="right", fill="y")
tree.bind("<<TreeviewOpen>>", on_tree_open)
tree.bind("<Button-1>", on_tree_click)
tree.insert(
    "",
    "end",
    text="Chưa chọn thư mục",
    values=("", "placeholder")
)

selection_bar = tk.Frame(
    folder_panel,
    bg="#F8FAFC",
    highlightthickness=1,
    highlightbackground="#E2E8F0",
)
selection_bar.pack(fill="x", padx=12, pady=(8, 12))
selection_label = tk.Label(
    selection_bar,
    text="Chưa chọn mục nào",
    bg="#F8FAFC",
    fg="#64748B",
    anchor="w",
    font=("Segoe UI", 9),
)
selection_label.pack(side="left", fill="x", expand=True, padx=10, pady=8)

results_panel = tk.Frame(
    body,
    bg="#FFFFFF",
    highlightthickness=1,
    highlightbackground="#E2E8F0"
)
results_panel.pack(side="left", fill="both", expand=True)

results_heading = tk.Frame(results_panel, bg="#FFFFFF")
results_heading.pack(fill="x", padx=14, pady=(12, 2))
tk.Label(
    results_heading,
    text="Tổng quan kết quả",
    bg="#FFFFFF",
    fg="#0F172A",
    font=("Segoe UI", 13, "bold"),
).pack(side="left")

threshold_bar = tk.Frame(
    results_heading,
    bg="#F8FAFC",
    highlightthickness=1,
    highlightbackground="#E2E8F0",
)
threshold_bar.pack(side="right")
tk.Label(
    threshold_bar,
    text="Ngưỡng chuyển khổ:",
    bg="#F8FAFC",
    fg="#64748B",
    font=("Segoe UI", 8),
).pack(side="left", padx=(10, 0), pady=5)
transition_percent_var = tk.StringVar(value="30")
ttk.Entry(
    threshold_bar,
    textvariable=transition_percent_var,
    width=5,
    justify="right",
).pack(side="left", padx=(6, 3), pady=4)
tk.Label(
    threshold_bar,
    text="%",
    bg="#F8FAFC",
    fg="#64748B",
    font=("Segoe UI", 8),
).pack(side="left", padx=(0, 10))

folder_label = tk.Label(
    results_panel,
    text="Đang chọn: Chưa có dữ liệu",
    bg="#FFFFFF",
    fg="#64748B",
    anchor="w",
    font=("Segoe UI", 9)
)
folder_label.pack(fill="x", padx=14, pady=(0, 10))

cards = tk.Frame(results_panel, bg="#FFFFFF")
cards.pack(fill="x", padx=14, pady=(0, 10))

def draw_kpi_icon(parent, icon_name, color):
    icon = tk.Canvas(
        parent,
        width=22,
        height=22,
        bg="#FFFFFF",
        highlightthickness=0,
        borderwidth=0,
    )
    line_options = {"fill": color, "width": 1.6, "capstyle": tk.ROUND}
    if icon_name == "file":
        icon.create_line(5, 2, 12, 2, 17, 7, 17, 19, 5, 19, 5, 2, **line_options)
        icon.create_line(12, 2, 12, 7, 17, 7, **line_options)
        icon.create_line(8, 12, 14, 12, **line_options)
        icon.create_line(8, 15, 14, 15, **line_options)
    elif icon_name == "pages":
        icon.create_rectangle(7, 2, 18, 16, outline=color, width=1.5)
        icon.create_rectangle(3, 6, 14, 20, fill="#FFFFFF", outline=color, width=1.5)
        icon.create_line(6, 11, 11, 11, **line_options)
        icon.create_line(6, 14, 11, 14, **line_options)
    elif icon_name == "a4":
        icon.create_rectangle(4, 2, 18, 20, outline=color, width=1.5)
        icon.create_line(7, 7, 15, 7, **line_options)
        icon.create_line(7, 11, 15, 11, **line_options)
        icon.create_line(7, 15, 13, 15, **line_options)
    else:
        icon.create_polygon(
            11, 2, 20, 19, 2, 19,
            fill="",
            outline=color,
            width=1.5,
            joinstyle=tk.ROUND,
        )
        icon.create_line(11, 8, 11, 13, **line_options)
        icon.create_oval(10.2, 15.5, 11.8, 17.1, fill=color, outline=color)
    icon.pack(side="left")
    return icon


def make_card(parent, title, accent, tint, icon_name, badge):
    card = tk.Frame(
        parent,
        bg="#FFFFFF",
        highlightthickness=1,
        highlightbackground="#E2E8F0",
    )
    card.pack(side="left", fill="both", expand=True, padx=(0, 10))
    content = tk.Frame(card, bg="#FFFFFF")
    content.pack(fill="both", expand=True, padx=11, pady=8)
    card_top = tk.Frame(content, bg="#FFFFFF")
    card_top.pack(fill="x")
    draw_kpi_icon(card_top, icon_name, accent)
    tk.Label(
        card_top,
        text=badge,
        bg=tint,
        fg=accent,
        font=("Segoe UI", 8, "bold"),
        padx=6,
        pady=2,
    ).pack(side="right")
    tk.Label(
        content,
        text=title,
        bg="#FFFFFF",
        fg="#64748B",
        font=("Segoe UI", 8, "bold"),
    ).pack(anchor="w", pady=(3, 0))
    value = tk.Label(
        content,
        text="0",
        bg="#FFFFFF",
        fg="#0F172A",
        font=("Segoe UI", 17, "bold"),
    )
    value.pack(anchor="w")
    return value

pdf_value = make_card(
    cards, "TỆP PDF", "#2563EB", "#EFF6FF", "file", "PDF"
)
page_value = make_card(
    cards, "TỔNG TRANG", "#7C3AED", "#F5F3FF", "pages", "PAGES"
)
a4_value = make_card(
    cards, "QUY ĐỔI A4", "#059669", "#ECFDF5", "a4", "A4"
)
error_value = make_card(
    cards, "FILE LỖI", "#DC2626", "#FEF2F2", "warning", "!"
)

size_bar = tk.Frame(
    results_panel,
    bg="#FFFFFF",
    highlightthickness=1,
    highlightbackground="#E2E8F0",
)
size_bar.pack(fill="x", padx=14, pady=(0, 10))

size_values = {}
size_colors = {
    "A0": "#7C3AED",
    "A1": "#4F46E5",
    "A2": "#2563EB",
    "A3": "#0891B2",
    "A4": "#475569",
}
for index, name in enumerate(SIZES):
    item = tk.Frame(size_bar, bg="#FFFFFF")
    item.pack(side="left", fill="x", expand=True, pady=10)
    tk.Label(
        item,
        text=name,
        bg="#FFFFFF",
        fg=size_colors.get(name, "#475569"),
        font=("Segoe UI", 9, "bold"),
    ).pack()
    value = tk.Label(
        item,
        text="0",
        bg="#FFFFFF",
        fg="#0F172A",
        font=("Segoe UI", 13, "bold"),
    )
    value.pack(pady=(3, 0))
    size_values[name] = value
    if index < len(SIZES) - 1:
        tk.Frame(
            size_bar,
            bg="#E2E8F0",
            width=1,
        ).pack(side="left", fill="y", pady=10)

table_card = tk.Frame(
    results_panel,
    bg="#FFFFFF",
    highlightthickness=1,
    highlightbackground="#E2E8F0",
)
table_card.pack(fill="both", expand=True, padx=14, pady=(0, 12))

table_toolbar = tk.Frame(table_card, bg="#FFFFFF")
table_toolbar.pack(fill="x", padx=12, pady=(10, 8))
search_bar = tk.Frame(table_toolbar, bg="#FFFFFF")
search_bar.pack(side="left", fill="x", expand=True)
search_var = tk.StringVar()
tk.Label(
    search_bar,
    text="Tìm:",
    bg="#FFFFFF",
    fg="#64748B",
    font=("Segoe UI", 8),
).pack(side="left", padx=(0, 4))
ttk.Entry(
    search_bar,
    textvariable=search_var,
    width=20,
).pack(side="left", padx=(0, 6))
size_filter_var = tk.StringVar(value="Tất cả")
size_filter = ttk.Combobox(
    search_bar,
    textvariable=size_filter_var,
    values=("Tất cả", *SIZES.keys(), "Tên trùng", "Lỗi đọc"),
    state="readonly",
    width=16,
)
size_filter.pack(side="left")

def schedule_table_render(_event=None, *_args):
    global search_render_after_id
    if search_render_after_id is not None:
        root.after_cancel(search_render_after_id)
    search_render_after_id = root.after(30, apply_scheduled_table_render)


def apply_scheduled_table_render():
    global search_render_after_id
    search_render_after_id = None
    render_table()


search_var.trace_add("write", schedule_table_render)
size_filter_var.trace_add("write", schedule_table_render)

export_button = RoundedButton(
    table_toolbar,
    text="Xuất Excel",
    command=export_excel,
    bg="#059669",
    fg="#FFFFFF",
    activebackground="#047857",
    activeforeground="#FFFFFF",
    cursor="hand2",
    font=("Segoe UI", 9, "bold"),
    padx=9,
    pady=4,
)
export_button.pack(side="right", padx=(10, 8))

scan_button = RoundedButton(
    table_toolbar,
    text="Quét",
    command=toggle_scan,
    bg="#2563EB",
    fg="#FFFFFF",
    activebackground="#1D4ED8",
    activeforeground="#FFFFFF",
    cursor="hand2",
    font=("Segoe UI", 9, "bold"),
    padx=12,
    pady=4,
)
scan_button.pack(side="right", padx=(0, 8))

progress_group = tk.Frame(
    table_toolbar,
    bg="#EFF6FF",
    highlightthickness=1,
    highlightbackground="#DBEAFE",
)
progress_group.pack(side="right", padx=(0, 8))

scan_count_label = tk.Label(
    progress_group,
    text="Đã quét: 0 file",
    bg="#EFF6FF",
    fg="#1D4ED8",
    font=("Segoe UI", 8, "bold"),
    width=19,
    anchor="center",
)
scan_count_label.pack(side="left", padx=(8, 4), pady=5)

progress = ttk.Progressbar(
    progress_group,
    style="Horizontal.TProgressbar",
    orient="horizontal",
    mode="determinate",
    length=130
)
progress.pack(side="left", padx=(0, 8), pady=5)

scan_percent_label = tk.Label(
    progress_group,
    text="—",
    bg="#EFF6FF",
    fg="#1D4ED8",
    font=("Segoe UI", 8, "bold"),
    width=5,
    anchor="center",
)
scan_percent_label.pack(side="left", padx=(0, 8), pady=5)

frame = tk.Frame(table_card, bg="#FFFFFF")
frame.pack(fill="both", expand=True, padx=6, pady=(0, 6))

scroll_y = ttk.Scrollbar(frame, orient="vertical")
scroll_x = ttk.Scrollbar(frame, orient="horizontal")

table = ttk.Treeview(
    frame,
    columns=("file", "pages", "a4", "sizes", "status"),
    show="headings",
    style="Modern.Treeview",
    yscrollcommand=scroll_y.set,
    xscrollcommand=scroll_x.set
)
table.tag_configure("stripe", background="#F8FAFC")
table.tag_configure("error", foreground="#B91C1C")
table.tag_configure("success", foreground="#059669")
table.tag_configure("duplicate", foreground="#C2410C")
scroll_y.config(command=table.yview)
scroll_x.config(command=table.xview)

table.heading("file", text="Tên file PDF")
table.heading("pages", text="Số trang")
table.heading("a4", text="Quy đổi A4")
table.heading("sizes", text="Chi tiết khổ giấy")
table.heading("status", text="Trạng thái")

table.column("file", width=280, minwidth=50, stretch=False)
table.column("pages", width=80, minwidth=50, anchor="center", stretch=False)
table.column("a4", width=90, minwidth=50, anchor="center", stretch=False)
table.column("sizes", width=300, minwidth=50, stretch=False)
table.column("status", width=150, minwidth=50, stretch=False)
table.bind("<Double-1>", open_file_location)
table.bind("<Button-3>", show_table_context_menu)

def apply_fit_table_columns(event=None):
    global fit_table_after_id
    fit_table_after_id = None
    available_width = max(
        (event.width if event is not None else table.winfo_width()) - 4,
        1,
    )
    ratios = {
        "file": 0.29,
        "pages": 0.09,
        "a4": 0.10,
        "sizes": 0.33,
        "status": 0.19,
    }
    widths = {
        name: int(available_width * ratio)
        for name, ratio in ratios.items()
    }
    widths["status"] = available_width - sum(
        width for name, width in widths.items() if name != "status"
    )
    for name, width in widths.items():
        table.column(name, width=max(width, 50))


def fit_table_columns(event=None):
    global fit_table_after_id
    if fit_table_after_id is not None:
        root.after_cancel(fit_table_after_id)
    fit_table_after_id = root.after(
        80,
        apply_fit_table_columns,
        event,
    )


table.bind("<Configure>", fit_table_columns, add="+")
table.grid(row=0, column=0, sticky="nsew")
scroll_y.grid(row=0, column=1, sticky="ns")
scroll_x.grid(row=1, column=0, sticky="ew")
frame.rowconfigure(0, weight=1)
frame.columnconfigure(0, weight=1)
root.after_idle(fit_table_columns)

root.after(100, poll_scan_events)
root.mainloop()