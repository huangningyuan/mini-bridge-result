import json
import os


def load_students(project_dir):
    path = os.path.join(project_dir, 'students.json')
    if not os.path.exists(path):
        return []
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)


def save_students(project_dir, students):
    path = os.path.join(project_dir, 'students.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(students, f, ensure_ascii=False, indent=2)


def add_student(project_dir, name, class_name):
    students = load_students(project_dir)
    if any(s['name'] == name for s in students):
        raise ValueError("学生 %s 已存在" % name)
    students.append({
        'name': name,
        'class': class_name,
        'active': True,
    })
    save_students(project_dir, students)


def rename_student(project_dir, old_name, new_name):
    students = load_students(project_dir)
    for s in students:
        if s['name'] == old_name:
            s['name'] = new_name
            save_students(project_dir, students)
            return
    raise ValueError("学生 %s 不存在" % old_name)


def set_active(project_dir, name, active):
    students = load_students(project_dir)
    for s in students:
        if s['name'] == name:
            s['active'] = active
            save_students(project_dir, students)
            return
    raise ValueError("学生 %s 不存在" % name)


def delete_student(project_dir, name, has_records):
    """Delete student only if has_records is False (no match history)."""
    if has_records:
        raise ValueError("有比赛记录的学生不能删除，请使用标记不活跃")
    students = load_students(project_dir)
    students = [s for s in students if s['name'] != name]
    save_students(project_dir, students)


def import_from_excel(project_dir, excel_path):
    """Import students from Excel (two columns: name, class)."""
    import openpyxl
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active
    students = load_students(project_dir)
    existing_names = {s['name'] for s in students}
    added = 0
    for row in ws.iter_rows(min_row=1, values_only=True):
        if row[0] is None:
            continue
        name = str(row[0]).strip()
        class_name = str(row[1]).strip() if len(row) > 1 and row[1] else ''
        if name and name not in existing_names:
            students.append({'name': name, 'class': class_name, 'active': True})
            existing_names.add(name)
            added += 1
    save_students(project_dir, students)
    return added