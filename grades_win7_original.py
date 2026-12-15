
import sys
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox

try:
    import openpyxl
except ImportError:
    root = tk.Tk()
    root.withdraw()
    messagebox.showerror(
        "مكتبة ناقصة",
        "يرجى تثبيت مكتبة openpyxl أولاً بكتابة الأمر:\npip install openpyxl==3.0.10",
    )
    sys.exit()

def normalize_arabic(text):
    if not text:
        return ""
    text = str(text).strip()
    text = text.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي")
    return text

def identify_month(sheet, sheet_name):
    texts_to_check = [normalize_arabic(sheet_name)]
    for r in range(1, 6):
        for c in range(1, 10):
            val = sheet.cell(row=r, column=c).value
            if val:
                texts_to_check.append(normalize_arabic(val))

    full_text = " ".join(texts_to_check)

    if "المتوسطات" in full_text or "اجمالي متوسطات" in full_text:
        return "summary"
    if "سبتمبر" in full_text or "الاول" in full_text or "12/9" in full_text:
        return "سبتمبر"
    if "اكتوبر" in full_text or "الرابع" in full_text or "3/10" in full_text:
        return "اكتوبر"
    if "نوفمبر" in full_text or "الثامن" in full_text or "31/10" in full_text:
        return "نوفمبر"
    if "ديسمبر" in full_text or "الثالث عشر" in full_text or "5/12" in full_text:
        return "ديسمبر"
    return None

def find_header_and_start_row(sheet):
    avg_start_col = None

    for r in range(1, 11):
        for c in range(1, sheet.max_column + 1):
            val = normalize_arabic(sheet.cell(row=r, column=c).value)
            if "المتوسط" in val:
                avg_start_col = c
                break
        if avg_start_col:
            break

    start_row = None
    for r in range(1, 15):
        val = sheet.cell(row=r, column=1).value
        if str(val).strip() == "1":
            start_row = r
            break

    return avg_start_col, start_row

def get_active_week_cols(sheet, start_row, first_grade_col, avg_start_col):
    active_weeks = []
    for week_start in range(first_grade_col, avg_start_col, 4):
        has_grades = False
        for r in range(start_row, start_row + 60):
            for offset in range(4):
                val = sheet.cell(row=r, column=week_start + offset).value
                if isinstance(val, (int, float)) and val > 0:
                    has_grades = True
                    break
            if has_grades:
                break
        if has_grades:
            active_weeks.append(week_start)
    return active_weeks

def process_grades_and_transfer():
    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)

    file_path = filedialog.askopenfilename(
        parent=root,
        title="اختر ملف الإكسل الخاص برصد الدرجات",
        filetypes=(("Excel Files", "*.xlsx *.xlsm"), ("All Files", "*.*")),
    )

    if not file_path:
        root.destroy()
        return

    try:
        # Preserve VBA projects when the selected workbook is macro-enabled (.xlsm).
        keep_vba = file_path.lower().endswith('.xlsm')
        wb = openpyxl.load_workbook(file_path, keep_vba=keep_vba)

        months_target_cols = {
            "سبتمبر": 3,
            "اكتوبر": 7,
            "نوفمبر": 11,
            "ديسمبر": 15,
        }

        monthly_averages = {}
        processed_sheets = []
        summary_sheet_name = None

        for sheet_name in wb.sheetnames:
            sheet = wb[sheet_name]
            sheet_type = identify_month(sheet, sheet_name)

            if sheet_type == "summary":
                summary_sheet_name = sheet_name
                continue

            if not sheet_type:
                continue

            avg_start_col, start_row = find_header_and_start_row(sheet)
            if not avg_start_col or not start_row:
                continue

            first_grade_col = 3
            active_weeks = get_active_week_cols(
                sheet, start_row, first_grade_col, avg_start_col
            )

            monthly_averages[sheet_type] = {}

            for row in range(start_row, start_row + 60):
                student_num = sheet.cell(row=row, column=1).value
                student_name = sheet.cell(row=row, column=2).value

                if student_num is None and student_name is None:
                    continue

                row_avgs = []
                for offset in range(4):
                    values = []
                    for w_col in active_weeks:
                        val = sheet.cell(row=row, column=w_col + offset).value
                        if isinstance(val, (int, float)):
                            values.append(val)

                    target_cell = sheet.cell(row=row, column=avg_start_col + offset)

                    if values:
                        avg = round(sum(values) / len(values), 2)
                        target_cell.value = avg
                        row_avgs.append(avg)
                    else:
                        target_cell.value = None
                        row_avgs.append(None)

                if isinstance(student_num, (int, float)) or str(student_num).isdigit():
                    monthly_averages[sheet_type][int(student_num)] = row_avgs

            processed_sheets.append(
                "{0} ({1}) - عدد الأسابيع المحتسبة: {2}".format(
                    sheet_name, sheet_type, len(active_weeks)
                )
            )

        if summary_sheet_name and monthly_averages:
            summary_sheet = wb[summary_sheet_name]
            _, sum_start_row = find_header_and_start_row(summary_sheet)

            if sum_start_row:
                for row in range(sum_start_row, sum_start_row + 60):
                    student_num = summary_sheet.cell(row=row, column=1).value

                    if not (
                        isinstance(student_num, (int, float))
                        or str(student_num).isdigit()
                    ):
                        continue

                    s_id = int(student_num)

                    for month_key, start_col in months_target_cols.items():
                        if (
                            month_key in monthly_averages
                            and s_id in monthly_averages[month_key]
                        ):
                            avgs = monthly_averages[month_key][s_id]
                            for offset in range(4):
                                val = avgs[offset]
                                dest_cell = summary_sheet.cell(
                                    row=row, column=start_col + offset
                                )
                                dest_cell.value = val

                    total_months_avgs = []
                    for offset in range(4):
                        month_vals = []
                        for month_key in months_target_cols.keys():
                            if (
                                month_key in monthly_averages
                                and s_id in monthly_averages[month_key]
                            ):
                                val = monthly_averages[month_key][s_id][offset]
                                if isinstance(val, (int, float)):
                                    month_vals.append(val)

                        total_avg_cell = summary_sheet.cell(row=row, column=19 + offset)
                        if month_vals:
                            avg_val = round(sum(month_vals) / len(month_vals), 2)
                            total_avg_cell.value = avg_val
                            total_months_avgs.append(avg_val)
                        else:
                            total_avg_cell.value = None

                    exam1 = summary_sheet.cell(row=row, column=23).value
                    exam2 = summary_sheet.cell(row=row, column=24).value
                    exams = [x for x in (exam1, exam2) if isinstance(x, (int, float))]

                    two_months_avg_cell = summary_sheet.cell(row=row, column=25)
                    two_months_avg = None
                    if exams:
                        two_months_avg = round(sum(exams) / len(exams), 2)
                        two_months_avg_cell.value = two_months_avg
                    else:
                        two_months_avg_cell.value = None

                    final_total_cell = summary_sheet.cell(row=row, column=26)
                    if total_months_avgs or two_months_avg is not None:
                        total_sum = sum(total_months_avgs) + (
                            two_months_avg if two_months_avg is not None else 0
                        )
                        final_total_cell.value = round(total_sum, 2)
                    else:
                        final_total_cell.value = None

        if processed_sheets:
            wb.save(file_path)
            msg = "تم حساب المتوسطات بنجاح:\n\n" + "\n".join(processed_sheets)
            if summary_sheet_name:
                msg += "\n\nوتم تحديث ورقة '{0}' وحساب المجموع النهائي!".format(
                    summary_sheet_name
                )
            messagebox.showinfo("تم بنجاح", msg, parent=root)
        else:
            messagebox.showwarning(
                "تنبيه",
                "لم يتم العثور على أوراق الشهور أو عمود المتوسط في الملف!",
                parent=root,
            )

    except PermissionError:
        messagebox.showerror(
            "خطأ في الحفظ",
            "يرجى إغلاق ملف الإكسل أولاً من جهازك ثم إعادة المحاولة.",
            parent=root,
        )
    except Exception:
        messagebox.showerror(
            "حدث خطأ",
            "تفاصيل الخطأ:\n" + traceback.format_exc(),
            parent=root,
        )
    finally:
        root.destroy()

if __name__ == "__main__":
    process_grades_and_transfer()
