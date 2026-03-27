from flask import Flask, render_template_string, request, send_file, jsonify
import psycopg2
import configparser
import os
import statistics
from datetime import timedelta, datetime
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

# Initialize Flask app
app = Flask(__name__)

# Read configuration
config = configparser.ConfigParser()
config_path = os.path.join(os.path.dirname(__file__), 'settings.ini')
config.read(config_path)

# Database connection parameters
DB_HOST = config['DATABASE']['HOST']
DB_PORT = config['DATABASE']['PORT']
DB_NAME = config['DATABASE']['DB_NAME']
DB_USER = config['DATABASE']['USER']
DB_PASSWORD = config['DATABASE']['PASSWORD']


def get_db_connection():
    conn = psycopg2.connect(
        host=DB_HOST,
        port=DB_PORT,
        dbname=DB_NAME,
        user=DB_USER,
        password=DB_PASSWORD
    )
    return conn

def format_timedelta(td):
    if not td:
        return None
    total_seconds = int(td.total_seconds())
    days, remainder = divmod(total_seconds, 86400)
    hours, remainder = divmod(remainder, 3600)
    minutes, _ = divmod(remainder, 60)
    
    parts = []
    if days > 0:
        parts.append(f"{days} дн.")
    if hours > 0:
        parts.append(f"{hours} ч.")
    parts.append(f"{minutes} мин.")
    return " ".join(parts)

def calculate_stats(times):
    if not times:
        return None, None
    
    # Filter out negative times if any (data anomalies)
    valid_times = [t for t in times if t.total_seconds() >= 0]
    if not valid_times:
        return None, None

    avg_val = sum(valid_times, timedelta()) / len(valid_times)
    median_val = statistics.median(valid_times)
    return format_timedelta(avg_val), format_timedelta(median_val)

def get_group_name(group_id):
    conn = get_db_connection()
    cur = conn.cursor()
    cur.execute("SELECT name FROM groups WHERE id = %s", (group_id,))
    res = cur.fetchone()
    cur.close()
    conn.close()
    return res[0] if res else "Unknown Group"

def get_okdesk_stats(group_id, start_date, end_date, employee_ids=None):
    if not (group_id and start_date and end_date):
        return None

    # Ensure employee_ids is a set of integers if provided
    if employee_ids:
        try:
            employee_ids = set(map(int, employee_ids))
        except ValueError:
            employee_ids = None

    conn = get_db_connection()
    cur = conn.cursor()

    # --- Pre-fetch Users ---
    cur.execute("SELECT id, first_name, last_name FROM users")
    users_map = {row[0]: f"{row[1]} {row[2]}".strip() for row in cur.fetchall()}

    specialist_stats = {}

    def get_spec_entry(user_id):
        if user_id not in specialist_stats:
            specialist_stats[user_id] = {
                'name': users_map.get(user_id, f"Unknown ({user_id})") if user_id else "Не назначен",
                'ticket_count': 0,
                'reaction_times': [],
                'resolution_times': [],
                'escalation_times': [],
                'escalation_count': 0,
                'rating_good': 0, 'rating_normal': 0, 'rating_bad': 0,
                'avg_reaction': None, 'median_reaction': None,
                'avg_resolution': None, 'median_resolution': None,
                'avg_escalation': None, 'median_escalation': None,
                'csi_percent': None,
                'comment_count': 0,
                'same_day_resolved_count': 0
            }
        return specialist_stats[user_id]
        
    # --- 1. Completed Tickets (Count, Resolution) ---
    base_conditions = "WHERE i.group_id = %s AND i.deleted_at IS NULL"
        
    completion_query = f"""
        SELECT 
            i.id, 
            i.sequential_id, 
            s.name as status_name,
            i.assignee_id,
            i.created_at,
            i.reacted_at,
            i.completed_at
        FROM issues i 
        JOIN issue_statuses s ON i.status_id = s.id 
        {base_conditions}
        AND s.name IN ('Решена', 'Закрыта')
        AND i.completed_at::date BETWEEN %s AND %s
    """
    cur.execute(completion_query, (group_id, start_date, end_date))
    completed_rows = cur.fetchall()

    # Filter by employee_ids if provided
    if employee_ids:
        completed_rows = [row for row in completed_rows if row[3] in employee_ids]
    
    # --- 2. Reacted Tickets (Reaction Time) ---
    reaction_query = f"""
        SELECT 
            i.id,
            i.assignee_id,
            i.created_at,
            i.reacted_at
        FROM issues i 
        {base_conditions}
        AND i.created_at::date BETWEEN %s AND %s
        AND i.reacted_at IS NOT NULL
    """
    cur.execute(reaction_query, (group_id, start_date, end_date))
    reacted_rows = cur.fetchall()

    # Filter by employee_ids if provided
    if employee_ids:
        reacted_rows = [row for row in reacted_rows if row[1] in employee_ids]

    # --- 3. Escalations ---
    # Using Window Functions to find the 'start' time of the group assignment
    # This avoids correlated subqueries for each row
    escalation_query = """
        WITH escalation_candidates AS (
            SELECT 
                ial.trackable_id,
                ial.created_at as escalation_time,
                ial.assignee_group_was_id,
                ial.assignee_was_id
            FROM issue_assignee_logs ial
            WHERE ial.assignee_group_was_id = %(group_id)s
            AND ial.assignee_group_now_id IS NOT NULL 
            AND ial.assignee_group_now_id != ial.assignee_group_was_id
            AND ial.created_at::date BETWEEN %(start_date)s AND %(end_date)s
        ),
        relevant_logs AS (
            SELECT 
                ial.trackable_id,
                ial.created_at,
                ial.assignee_group_now_id
            FROM issue_assignee_logs ial
            JOIN escalation_candidates ec ON ial.trackable_id = ec.trackable_id
            WHERE ial.assignee_group_now_id = %(group_id)s
        ),
        calculated_starts AS (
            SELECT 
                ec.trackable_id,
                ec.assignee_was_id,
                ec.escalation_time,
                MAX(rl.created_at) FILTER (WHERE rl.created_at < ec.escalation_time) as prev_start_time
            FROM escalation_candidates ec
            LEFT JOIN relevant_logs rl ON ec.trackable_id = rl.trackable_id
            GROUP BY ec.trackable_id, ec.assignee_was_id, ec.escalation_time
        )
        SELECT 
            cs.trackable_id, 
            cs.assignee_was_id, 
            cs.escalation_time, 
            COALESCE(cs.prev_start_time, i.created_at) as start_time
        FROM calculated_starts cs
        JOIN issues i ON cs.trackable_id = i.id AND i.deleted_at IS NULL
    """
    
    cur.execute(escalation_query, {
        'group_id': group_id, 
        'start_date': start_date, 
        'end_date': end_date
    })
    escalation_rows = cur.fetchall()
    
    # Filter by employee_ids if provided (assignee_was_id is index 1)
    if employee_ids:
        escalation_rows = [row for row in escalation_rows if row[1] in employee_ids]

    # --- 4. Ratings (CSI: Хорошо + Нормально / всего оценок) ---
    # value: 0 = Плохо, 1 = Нормально, 2 = Хорошо (issue_rates.value)
    ratings_query = """
        WITH latest_rating AS (
            SELECT DISTINCT ON (issue_id) issue_id, value
            FROM issue_rates
            WHERE value IS NOT NULL AND value::text != ''
            ORDER BY issue_id, rated_at DESC NULLS LAST
        )
        SELECT i.assignee_id, lr.value
        FROM issues i
        JOIN issue_statuses s ON i.status_id = s.id
        JOIN latest_rating lr ON lr.issue_id = i.id
        WHERE i.group_id = %s
        AND i.deleted_at IS NULL
        AND s.name IN ('Решена', 'Закрыта')
        AND i.completed_at::date BETWEEN %s AND %s
    """
    cur.execute(ratings_query, (group_id, start_date, end_date))
    rating_rows = cur.fetchall()
    if employee_ids:
        rating_rows = [row for row in rating_rows if row[0] in employee_ids]

    # --- 5. Comments per ticket (assignee's comments on their completed issues) ---
    comments_query = """
        SELECT i.assignee_id, i.id, COUNT(c.id) AS comment_count
        FROM issues i
        JOIN issue_statuses s ON i.status_id = s.id
        LEFT JOIN comments c ON c.issue_id = i.id AND c.author_id = i.assignee_id AND c.author_type = 'User'
        WHERE i.group_id = %s
        AND i.deleted_at IS NULL
        AND s.name IN ('Решена', 'Закрыта')
        AND i.completed_at::date BETWEEN %s AND %s
        GROUP BY i.assignee_id, i.id
    """
    cur.execute(comments_query, (group_id, start_date, end_date))
    comments_rows = cur.fetchall()
    if employee_ids:
        comments_rows = [row for row in comments_rows if row[0] in employee_ids]

    # --- 6. Exclusions (Contractor Time) ---
    all_issue_ids = set()
    all_issue_ids.update(r[0] for r in completed_rows)
    all_issue_ids.update(r[0] for r in reacted_rows)
    all_issue_ids.update(r[0] for r in escalation_rows)
    
    exclusion_map = {}
    if all_issue_ids:
        # Optimization: Use tuple check only if set is not empty
        ids_tuple = tuple(all_issue_ids)
        exc_query = f"""
            SELECT ist.issue_id, ist.start_at, ist.end_at
            FROM issue_status_times ist
            JOIN issue_statuses s ON ist.status_id = s.id
            WHERE ist.issue_id IN %s
            AND s.name = 'Передано подрядчику'
        """
        cur.execute(exc_query, (ids_tuple,))
        for r in cur.fetchall():
            iid, start, end = r
            if iid not in exclusion_map:
                exclusion_map[iid] = []
            exclusion_map[iid].append((start, end))

    def calculate_net_duration(start, end, issue_id):
        if not start or not end or start >= end:
            return timedelta(0)
        
        total_duration = end - start
        excluded_duration = timedelta(0)
        
        if issue_id in exclusion_map:
            for ex_start, ex_end in exclusion_map[issue_id]:
                # Assume ongoing interval ends at 'end' for calculation purposes if None
                curr_ex_end = ex_end if ex_end else end
                
                ov_start = max(start, ex_start)
                ov_end = min(end, curr_ex_end)
                
                if ov_start < ov_end:
                    excluded_duration += (ov_end - ov_start)
        
        net = total_duration - excluded_duration
        return max(timedelta(0), net)

    # --- Process Data ---
    ticket_count = len(completed_rows)
    global_resolution_times = []
    
    for row in completed_rows:
        i_id = row[0]
        seq_id = row[1]
        status = row[2]
        assignee_id = row[3]
        created_at = row[4]
        reacted_at = row[5]
        completed_at = row[6]
        
        entry = get_spec_entry(assignee_id)
        entry['ticket_count'] += 1
        if completed_at and created_at and completed_at.date() == created_at.date():
            entry['same_day_resolved_count'] += 1
        if completed_at and reacted_at:
            res_time = calculate_net_duration(reacted_at, completed_at, i_id)
            global_resolution_times.append(res_time)
            entry['resolution_times'].append(res_time)

    global_reaction_times = []
    for row in reacted_rows:
        i_id = row[0]
        assignee_id = row[1]
        created_at = row[2]
        reacted_at = row[3]
        
        reac_time = calculate_net_duration(created_at, reacted_at, i_id)
        global_reaction_times.append(reac_time)
        get_spec_entry(assignee_id)['reaction_times'].append(reac_time)
        
    escalation_count = len(escalation_rows)
    global_escalation_times = []
    for row in escalation_rows:
        i_id = row[0]
        assignee_was_id = row[1]
        esc_time = row[2]
        start_time = row[3]
        
        duration = calculate_net_duration(start_time, esc_time, i_id)
        global_escalation_times.append(duration)
        
        entry = get_spec_entry(assignee_was_id)
        entry['escalation_count'] += 1
        entry['escalation_times'].append(duration)

    for row in rating_rows:
        assignee_id = row[0]
        raw_value = row[1]
        try:
            v = int(raw_value) if raw_value is not None else None
        except (ValueError, TypeError):
            v = None
        if v is not None:
            entry = get_spec_entry(assignee_id)
            if v == 2:
                entry['rating_good'] += 1
            elif v == 1:
                entry['rating_normal'] += 1
            elif v == 0:
                entry['rating_bad'] += 1

    for row in comments_rows:
        assignee_id = row[0]
        comment_count = row[2]
        get_spec_entry(assignee_id)['comment_count'] += comment_count

    cur.close()
    conn.close()

    # --- Calculate Final Stats ---
    avg_res, med_res = calculate_stats(global_resolution_times)
    avg_reac, med_reac = calculate_stats(global_reaction_times)
    avg_esc, med_esc = calculate_stats(global_escalation_times)

    total_rating_good = total_rating_normal = total_rating_bad = 0
    for uid, stats in specialist_stats.items():
        stats['avg_resolution'], stats['median_resolution'] = calculate_stats(stats['resolution_times'])
        stats['avg_reaction'], stats['median_reaction'] = calculate_stats(stats['reaction_times'])
        stats['avg_escalation'], stats['median_escalation'] = calculate_stats(stats['escalation_times'])
        total_rating_good += stats['rating_good']
        total_rating_normal += stats['rating_normal']
        total_rating_bad += stats['rating_bad']
        rating_total = stats['rating_good'] + stats['rating_normal'] + stats['rating_bad']
        if rating_total > 0:
            stats['csi_percent'] = round((stats['rating_good'] + stats['rating_normal']) / rating_total * 100, 1)
        if stats['ticket_count'] > 0:
            stats['avg_comments_per_ticket'] = round(stats['comment_count'] / stats['ticket_count'], 1)
            stats['same_day_resolved_pct'] = round(stats['same_day_resolved_count'] / stats['ticket_count'] * 100, 1)
            rating_with_count = stats['rating_good'] + stats['rating_normal'] + stats['rating_bad']
            stats['rating_coverage_pct'] = round(rating_with_count / stats['ticket_count'] * 100, 1)
        else:
            stats['avg_comments_per_ticket'] = None
            stats['same_day_resolved_pct'] = None
            stats['rating_coverage_pct'] = None
        def _avg_minutes(times_list):
            valid = [t for t in times_list if t.total_seconds() >= 0]
            if not valid:
                return None
            avg_td = sum(valid, timedelta()) / len(valid)
            return round(avg_td.total_seconds() / 60, 1)
        stats['avg_reaction_minutes'] = _avg_minutes(stats['reaction_times'])
        stats['avg_resolution_minutes'] = _avg_minutes(stats['resolution_times'])
        del stats['resolution_times']
        del stats['reaction_times']
        del stats['escalation_times']
        del stats['comment_count']
        del stats['same_day_resolved_count']

    displayed = [s for s in specialist_stats.values() if s['ticket_count'] > 0 or s['escalation_count'] > 0]
    n_displayed = len(displayed)
    total_solved_displayed = sum(s['ticket_count'] for s in displayed)
    avg_solved = total_solved_displayed / n_displayed if n_displayed > 0 else 0
    for stats in specialist_stats.values():
        stats['participation_pct'] = round((stats['ticket_count'] / avg_solved) * 100, 1) if avg_solved > 0 else None

    rating_total_global = total_rating_good + total_rating_normal + total_rating_bad
    csi_global = round((total_rating_good + total_rating_normal) / rating_total_global * 100, 1) if rating_total_global > 0 else None

    return {
        'ticket_count': ticket_count,
        'avg_reaction_time': avg_reac,
        'median_reaction_time': med_reac,
        'avg_resolution_time': avg_res,
        'median_resolution_time': med_res,
        'escalation_count': escalation_count,
        'avg_escalation_time': avg_esc,
        'median_escalation_time': med_esc,
        'rating_total': rating_total_global,
        'rating_good': total_rating_good,
        'rating_normal': total_rating_normal,
        'rating_bad': total_rating_bad,
        'csi_percent': csi_global,
        'avg_solved_per_specialist': round(avg_solved, 1) if n_displayed > 0 else None,
        'specialist_stats': specialist_stats
    }


def create_excel_report(stats, group_name, start_date, end_date):
    wb = Workbook()
    ws = wb.active
    ws.title = "Сводный отчет"
    
    # Styles
    title_font = Font(name='Arial', size=14, bold=True)
    header_font = Font(name='Arial', size=11, bold=True)
    normal_font = Font(name='Arial', size=11)
    
    border_style = Side(border_style="thin", color="000000")
    border = Border(left=border_style, right=border_style, top=border_style, bottom=border_style)
    
    fill_header = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid") # Light Green
    fill_sub_header = PatternFill(start_color="CFE2F3", end_color="CFE2F3", fill_type="solid") # Light Blue
    
    # Report Meta
    ws['A1'] = "Отчет по эффективности технической поддержки"
    ws['A1'].font = title_font
    ws.merge_cells('A1:K1')
    
    ws['A2'] = f"Группа: {group_name}"
    ws['A2'].font = normal_font
    
    ws['A3'] = f"Период: с {start_date} по {end_date}"
    ws['A3'].font = normal_font
    
    # --- Global Stats Section ---
    current_row = 5
    ws[f'A{current_row}'] = "ОБЩИЕ ПОКАЗАТЕЛИ"
    ws[f'A{current_row}'].font = header_font
    ws[f'A{current_row}'].fill = fill_header
    ws.merge_cells(f'A{current_row}:B{current_row}')
    
    current_row += 1
    metrics = [
        ("Решено заявок", stats.get('ticket_count', 0)),
        ("Среднее время реакции", f"{stats.get('avg_reaction_time', '-')} (Me: {stats.get('median_reaction_time', '-')})"),
        ("Среднее время решения", f"{stats.get('avg_resolution_time', '-')} (Me: {stats.get('median_resolution_time', '-')})"),
        ("Количество эскалаций", stats.get('escalation_count', 0)),
        ("Среднее время до эскалации", f"{stats.get('avg_escalation_time', '-')} (Me: {stats.get('median_escalation_time', '-')})"),
        ("CSI (оценки: хорошо+нормально)/всего", f"{stats.get('csi_percent', '-')}%" if stats.get('rating_total') else "- (оценок: 0)")
    ]
    
    for label, value in metrics:
        ws[f'A{current_row}'] = label
        ws[f'B{current_row}'] = value
        ws[f'A{current_row}'].font = normal_font
        ws[f'B{current_row}'].font = normal_font
        ws[f'A{current_row}'].border = border
        ws[f'B{current_row}'].border = border
        current_row += 1
        
    # --- Specialist Section ---
    current_row += 2
    ws[f'A{current_row}'] = "ДЕТАЛИЗАЦИЯ ПО СОТРУДНИКАМ"
    ws[f'A{current_row}'].font = header_font
    ws[f'A{current_row}'].fill = fill_header
    ws.merge_cells(f'A{current_row}:K{current_row}')
    
    current_row += 1
    headers = ["Сотрудник", "Решено заявок", "Время реакции (ср / мед)", "Время решения (ср / мед)", "Эскалации", "Время до эскалации (ср / мед)", "CSI %", "Участие (% от среднего)", "Ср. комментариев на заявку", "Доля решённых в день создания", "% решённых с оценкой (охват опроса)"]
    
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=current_row, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = fill_sub_header
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
        
    current_row += 1
    
    spec_stats = stats.get('specialist_stats', {})
    
    for uid, data in spec_stats.items():
        if data['ticket_count'] > 0 or data['escalation_count'] > 0:
            csi_str = f"{data.get('csi_percent')}%" if data.get('csi_percent') is not None else "-"
            participation_str = f"{data.get('participation_pct')}%" if data.get('participation_pct') is not None else "-"
            avg_comments_str = data.get('avg_comments_per_ticket') if data.get('avg_comments_per_ticket') is not None else "-"
            same_day_str = f"{data.get('same_day_resolved_pct')}%" if data.get('same_day_resolved_pct') is not None else "-"
            rating_coverage_str = f"{data.get('rating_coverage_pct')}%" if data.get('rating_coverage_pct') is not None else "-"
            row_data = [
                data['name'],
                data['ticket_count'],
                f"{data.get('avg_reaction') or '-'} / {data.get('median_reaction') or '-'}",
                f"{data.get('avg_resolution') or '-'} / {data.get('median_resolution') or '-'}",
                data['escalation_count'],
                f"{data.get('avg_escalation') or '-'} / {data.get('median_escalation') or '-'}",
                csi_str,
                participation_str,
                avg_comments_str,
                same_day_str,
                rating_coverage_str
            ]
            
            for col_idx, value in enumerate(row_data, 1):
                cell = ws.cell(row=current_row, column=col_idx, value=value)
                cell.font = normal_font
                cell.border = border
                cell.alignment = Alignment(wrap_text=True)
            current_row += 1

    # Auto-adjust column widths
    dims = {}
    for row in ws.rows:
        for cell in row:
            if cell.value:
                dims[cell.column_letter] = max((dims.get(cell.column_letter, 0), len(str(cell.value))))
                
    for col, value in dims.items():
        # Cap width at 50 for readability
        width = min(value + 2, 50) 
        ws.column_dimensions[col].width = width
    
    # Save to buffer
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def _score_csi(fact):
    if fact is None: return None
    if fact >= 0.95: return 1.0
    if fact >= 0.90: return 0.9
    if fact >= 0.85: return 0.8
    return 0.0

def _score_reaction(minutes):
    if minutes is None: return None
    if minutes <= 10: return 1.0
    if minutes <= 15: return 0.8
    if minutes <= 25: return 0.5
    return 0.0

def _score_resolution(minutes):
    if minutes is None: return None
    if minutes <= 40: return 1.0
    if minutes <= 55: return 0.8
    if minutes <= 70: return 0.5
    return 0.0

def _score_participation(ratio):
    if ratio is None: return None
    if ratio >= 0.85: return 1.0
    if ratio >= 0.80: return 0.9
    if ratio >= 0.70: return 0.8
    return 0.0


def create_kpi_excel_report(stats, group_name, start_date, end_date):
    wb = Workbook()
    ws = wb.active
    ws.title = "KPI по сотрудникам"

    title_font   = Font(name='Arial', size=13, bold=True)
    header_font  = Font(name='Arial', size=10, bold=True)
    name_font    = Font(name='Arial', size=10, bold=True)
    normal_font  = Font(name='Arial', size=10)
    kpi_font     = Font(name='Arial', size=11, bold=True)

    bs = Side(border_style="thin", color="000000")
    brd = Border(left=bs, right=bs, top=bs, bottom=bs)

    fill_hdr         = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
    fill_name        = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    fill_manual      = PatternFill(start_color="FCE5CD", end_color="FCE5CD", fill_type="solid")
    fill_discipline  = PatternFill(start_color="EAD1DC", end_color="EAD1DC", fill_type="solid")
    fill_kpi         = PatternFill(start_color="D0E0FB", end_color="D0E0FB", fill_type="solid")
    fill_sub         = PatternFill(start_color="CFE2F3", end_color="CFE2F3", fill_type="solid")

    pct_fmt  = '0%'
    pct1_fmt = '0.0%'
    num_fmt  = '0.0'

    # Title
    ws['A1'] = f"KPI сотрудников — {group_name}"
    ws['A1'].font = title_font
    ws['A1'].alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells('A1:K1')
    ws['A2'] = f"Период: {start_date} — {end_date}   |   * Ежемесячное тестирование заполняется вручную (оранжевые ячейки)"
    ws['A2'].font = normal_font
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center')
    ws.merge_cells('A2:K2')
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 18

    # Column headers
    HDR_ROW = 4
    col_headers = [
        "Сотрудник",
        "Тип показателя",
        "Наименование показателя",
        "Вес",
        "Норма\nмин (80%)",
        "Норма\nцель (90%)",
        "Норма\nмах (100%)",
        "Факт",
        "% выполнения",
        "% от бонуса",
        "KPI итого",
    ]
    for ci, h in enumerate(col_headers, 1):
        c = ws.cell(row=HDR_ROW, column=ci, value=h)
        c.font = header_font
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = brd
    ws.row_dimensions[HDR_ROW].height = 32

    # Indicator metadata: (display_name, discipline_type, weight, norm_min, norm_tgt, norm_max, key)
    INDICATORS = [
        ("CSI по результатам оценки",          "Выполнение показателей", 0.25, 0.85, 0.90, 0.95, "csi"),
        ("Ежемесячное тестирование",            "",                       0.20, 0.80, 0.90, 0.95, "testing"),
        ("Среднее время реакции (мин)",         "",                       0.30,   25,   15,   10, "reaction"),
        ("Среднее время решения (мин)",         "",                       0.25,   70,   55,   40, "resolution"),
        ("Коэффициент участия",                 "Испол. дисциплина",      None, 0.70, 0.80, 0.85, "participation"),
    ]

    cur_row = HDR_ROW + 1
    spec_stats = stats.get('specialist_stats', {})

    for uid, data in spec_stats.items():
        if data['ticket_count'] == 0 and data['escalation_count'] == 0:
            continue

        # --- Compute facts ---
        csi_fact         = (data['csi_percent'] / 100) if data.get('csi_percent') is not None else None
        react_fact       = data.get('avg_reaction_minutes')
        resol_fact       = data.get('avg_resolution_minutes')
        part_fact        = (data['participation_pct'] / 100) if data.get('participation_pct') is not None else None

        # --- Compute execution % ---
        csi_exec   = _score_csi(csi_fact)
        react_exec = _score_reaction(react_fact)
        resol_exec = _score_resolution(resol_fact)
        part_exec  = _score_participation(part_fact)

        # --- % от бонуса (exec × weight) ---
        csi_bonus   = round(csi_exec   * 0.25, 4) if csi_exec   is not None else None
        react_bonus = round(react_exec * 0.30, 4) if react_exec is not None else None
        resol_bonus = round(resol_exec * 0.25, 4) if resol_exec is not None else None

        # % Бланка (sum of 4 pct_bonus; testing = 0 when unknown)
        pct_blanka = sum(b for b in [csi_bonus, 0, react_bonus, resol_bonus] if b is not None)

        # KPI total = % Бланка × 0.75 + participation × 0.25
        if part_exec is not None:
            kpi_total = round(pct_blanka * 0.75 + part_exec * 0.25, 4)
        else:
            kpi_total = None

        facts  = [csi_fact,  None,       react_fact,  resol_fact,  part_fact]
        execs  = [csi_exec,  None,       react_exec,  resol_exec,  part_exec]
        bonuses= [csi_bonus, None,       react_bonus, resol_bonus, None]

        start_r = cur_row

        for i, (ind_name, ind_type, ind_w, n_min, n_tgt, n_max, key) in enumerate(INDICATORS):
            r    = cur_row + i
            fact = facts[i]
            exc  = execs[i]
            bon  = bonuses[i]
            is_testing      = key == "testing"
            is_participation= key == "participation"
            is_pct_key      = key in ("csi", "testing", "participation")

            def _cell(col, value=None, fmt=None, fill=None, bold=False, h_align='center'):
                c = ws.cell(row=r, column=col, value=value)
                c.font = name_font if bold else normal_font
                c.alignment = Alignment(horizontal=h_align, vertical='center', wrap_text=True)
                c.border = brd
                if fmt:
                    c.number_format = fmt
                if fill:
                    c.fill = fill
                return c

            # A: Сотрудник (only first row — will be merged)
            _cell(1, data['name'] if i == 0 else None, bold=True, fill=fill_name)

            # B: Тип
            f_b = fill_discipline if is_participation else None
            _cell(2, ind_type, fill=f_b)

            # C: Наименование
            f_c = fill_manual if is_testing else None
            c3 = _cell(3, ind_name, fill=f_c, h_align='left')

            # D: Вес
            _cell(4, ind_w, fmt=pct_fmt if ind_w is not None else None)

            # E/F/G: Нормы
            norm_fmt = pct1_fmt if is_pct_key else num_fmt
            _cell(5, n_min, fmt=norm_fmt)
            _cell(6, n_tgt, fmt=norm_fmt)
            _cell(7, n_max, fmt=norm_fmt)

            # H: Факт
            if is_testing:
                _cell(8, None, fill=fill_manual)
            else:
                fact_fmt = pct1_fmt if is_pct_key else num_fmt
                _cell(8, fact, fmt=fact_fmt)

            # I: % выполнения
            if is_testing:
                _cell(9, None, fill=fill_manual)
            else:
                _cell(9, exc, fmt=pct_fmt if exc is not None else None)

            # J: % от бонуса
            if is_testing:
                _cell(10, None, fill=fill_manual)
            elif is_participation:
                _cell(10, None)
            else:
                _cell(10, bon, fmt=pct_fmt if bon is not None else None)

            # K: KPI итого (first row only — will be merged)
            if i == 0:
                ck = ws.cell(row=r, column=11, value=kpi_total)
                ck.font = kpi_font
                ck.fill = fill_kpi
                ck.alignment = Alignment(horizontal='center', vertical='center')
                ck.border = brd
                if kpi_total is not None:
                    ck.number_format = pct1_fmt
            else:
                ck = ws.cell(row=r, column=11)
                ck.fill = fill_kpi
                ck.border = brd

            ws.row_dimensions[r].height = 18

        # Merge employee name and KPI columns across 5 indicator rows
        ws.merge_cells(start_row=start_r, start_column=1,  end_row=start_r + 4, end_column=1)
        ws.merge_cells(start_row=start_r, start_column=11, end_row=start_r + 4, end_column=11)

        cur_row += 5
        # Blank separator
        ws.row_dimensions[cur_row].height = 8
        cur_row += 1

    # Column widths
    widths = [22, 22, 32, 7, 13, 13, 13, 10, 12, 12, 11]
    for ci, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=ci).column_letter].width = w

    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return output


@app.route('/', methods=['GET'])
def index():
    group_id = request.args.get('groups')
    start_date = request.args.get('start_date')
    end_date = request.args.get('end_date')
    
    conn = get_db_connection()
    cur = conn.cursor()
    
    # Get all groups for dropdown
    cur.execute('SELECT id, name FROM groups ORDER BY name;')
    groups = cur.fetchall()
    
    # Fetch group stats if parameters are present
    stats = {}
    selected_employee_ids = request.args.getlist('employee_ids')
    
    if group_id and start_date and end_date:
        stats = get_okdesk_stats(group_id, start_date, end_date, selected_employee_ids) or {}

    cur.close()
    conn.close()

    # HTML template
    html = '''
    <!DOCTYPE html>
    <html lang="ru">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>KPI — Статистика Okdesk</title>
        <link rel="preconnect" href="https://fonts.googleapis.com">
        <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
        <link href="https://fonts.googleapis.com/css2?family=Manrope:wght@400;500;600;700&display=swap" rel="stylesheet">
        <style>
            :root {
                --bg: #0f1419;
                --bg-card: #1a2332;
                --bg-elevated: #243044;
                --border: #2d3a4f;
                --text: #e6edf3;
                --text-muted: #8b9cb3;
                --accent: #3b82f6;
                --accent-hover: #2563eb;
                --success: #22c55e;
                --success-dim: #166534;
                --warning: #eab308;
                --radius: 12px;
                --radius-sm: 8px;
                --shadow: 0 4px 24px rgba(0,0,0,0.25);
                --transition: 0.2s ease;
            }
            * { box-sizing: border-box; }
            body {
                font-family: 'Manrope', system-ui, sans-serif;
                background: var(--bg);
                color: var(--text);
                margin: 0;
                min-height: 100vh;
                line-height: 1.5;
            }
            .page {
                max-width: 1280px;
                margin: 0 auto;
                padding: 32px 24px 48px;
            }
            .header {
                margin-bottom: 32px;
            }
            .header h1 {
                font-size: 1.75rem;
                font-weight: 700;
                margin: 0 0 4px 0;
                letter-spacing: -0.02em;
            }
            .header p {
                color: var(--text-muted);
                margin: 0;
                font-size: 0.9375rem;
            }
            .panel {
                background: var(--bg-card);
                border: 1px solid var(--border);
                border-radius: var(--radius);
                padding: 24px;
                margin-bottom: 24px;
                box-shadow: var(--shadow);
            }
            .panel-title {
                font-size: 0.8125rem;
                font-weight: 600;
                text-transform: uppercase;
                letter-spacing: 0.06em;
                color: var(--text-muted);
                margin: 0 0 20px 0;
            }
            .form-grid {
                display: grid;
                grid-template-columns: 1fr 1fr;
                gap: 20px 24px;
            }
            @media (max-width: 700px) { .form-grid { grid-template-columns: 1fr; } }
            .field {
                display: flex;
                flex-direction: column;
                gap: 8px;
            }
            .field.full { grid-column: 1 / -1; }
            .field label {
                font-size: 0.875rem;
                font-weight: 500;
                color: var(--text);
            }
            .field input[type="date"],
            .field select {
                font-family: inherit;
                font-size: 0.9375rem;
                padding: 12px 14px;
                background: var(--bg-elevated);
                border: 1px solid var(--border);
                border-radius: var(--radius-sm);
                color: var(--text);
                transition: border-color var(--transition);
            }
            .field input:focus,
            .field select:focus {
                outline: none;
                border-color: var(--accent);
            }
            .field select { cursor: pointer; }
            .employees-wrap {
                background: var(--bg-elevated);
                border: 1px solid var(--border);
                border-radius: var(--radius-sm);
                padding: 12px;
                max-height: 220px;
                overflow-y: auto;
            }
            .employees-wrap::-webkit-scrollbar { width: 8px; }
            .employees-wrap::-webkit-scrollbar-track { background: var(--bg-card); border-radius: 4px; }
            .employees-wrap::-webkit-scrollbar-thumb { background: var(--border); border-radius: 4px; }
            .employee-item {
                display: flex;
                align-items: center;
                gap: 10px;
                padding: 8px 10px;
                border-radius: 6px;
                cursor: pointer;
                transition: background var(--transition);
            }
            .employee-item:hover { background: rgba(255,255,255,0.04); }
            .employee-item input { accent-color: var(--accent); cursor: pointer; }
            .employee-item label { cursor: pointer; font-weight: 400; margin: 0; }
            .employees-actions {
                display: flex;
                align-items: center;
                gap: 12px;
                margin-bottom: 10px;
            }
            .employees-actions label { font-weight: 400; margin: 0; }
            .employees-actions input { accent-color: var(--accent); cursor: pointer; }
            .search-employees {
                width: 100%;
                font-family: inherit;
                font-size: 0.875rem;
                padding: 10px 12px;
                background: var(--bg-card);
                border: 1px solid var(--border);
                border-radius: var(--radius-sm);
                color: var(--text);
                margin-top: 8px;
            }
            .search-employees:focus {
                outline: none;
                border-color: var(--accent);
            }
            .search-employees::placeholder { color: var(--text-muted); }
            .actions {
                display: flex;
                flex-wrap: wrap;
                gap: 12px;
                align-items: center;
                margin-top: 24px;
                padding-top: 20px;
                border-top: 1px solid var(--border);
            }
            .btn {
                font-family: inherit;
                font-size: 0.9375rem;
                font-weight: 600;
                padding: 12px 24px;
                border-radius: var(--radius-sm);
                border: none;
                cursor: pointer;
                text-decoration: none;
                display: inline-flex;
                align-items: center;
                gap: 8px;
                transition: background var(--transition), transform 0.1s ease;
            }
            .btn:active { transform: scale(0.98); }
            .btn-primary {
                background: var(--accent);
                color: #fff;
            }
            .btn-primary:hover { background: var(--accent-hover); }
            .btn-success {
                background: var(--success);
                color: #fff;
            }
            .btn-success:hover { background: #16a34a; }
            .btn-warning {
                background: var(--warning);
                color: #111;
            }
            .btn-warning:hover { background: #ca9e07; }
            .result-section { margin-top: 32px; }
            .stats-cards {
                display: grid;
                grid-template-columns: repeat(auto-fill, minmax(200px, 1fr));
                gap: 16px;
                margin-bottom: 28px;
            }
            .stat-card {
                background: var(--bg-card);
                border: 1px solid var(--border);
                border-radius: var(--radius);
                padding: 20px;
                box-shadow: var(--shadow);
            }
            .stat-card .label {
                font-size: 0.8125rem;
                color: var(--text-muted);
                margin-bottom: 6px;
            }
            .stat-card .value {
                font-size: 1.5rem;
                font-weight: 700;
                letter-spacing: -0.02em;
            }
            .stat-card .sub {
                font-size: 0.8125rem;
                color: var(--text-muted);
                margin-top: 4px;
            }
            .section-title {
                font-size: 1.125rem;
                font-weight: 600;
                margin: 0 0 16px 0;
            }
            .table-wrap {
                overflow-x: auto;
                border-radius: var(--radius);
                border: 1px solid var(--border);
            }
            .data-table {
                width: 100%;
                border-collapse: collapse;
                font-size: 0.875rem;
            }
            .data-table th {
                text-align: left;
                padding: 14px 16px;
                background: var(--bg-elevated);
                color: var(--text-muted);
                font-weight: 600;
                font-size: 0.75rem;
                text-transform: uppercase;
                letter-spacing: 0.04em;
                white-space: nowrap;
            }
            .data-table th:first-child { border-radius: var(--radius) 0 0 0; }
            .data-table td {
                padding: 14px 16px;
                border-top: 1px solid var(--border);
            }
            .data-table tbody tr { transition: background var(--transition); }
            .data-table tbody tr:hover { background: rgba(255,255,255,0.03); }
            .data-table .name { font-weight: 500; }
            .empty-state {
                text-align: center;
                padding: 48px 24px;
                color: var(--text-muted);
            }
            .hidden { display: none !important; }
        </style>
    </head>
    <body>
        <div class="page">
            <header class="header">
                <h1>KPI технической поддержки</h1>
                <p>Статистика по группам и специалистам Okdesk</p>
            </header>

            <section class="panel">
                <h2 class="panel-title">Параметры отчёта</h2>
                <form method="GET" id="main-form">
                    <div class="form-grid">
                        <div class="field">
                            <label for="groups">Группа</label>
                            <select name="groups" id="groups" required>
                                <option value="">— Выберите группу —</option>
                                {% for group in groups %}
                                <option value="{{ group[0] }}" {% if selected_group_id == group[0]|string %}selected{% endif %}>{{ group[1] }} ({{ group[0] }})</option>
                                {% endfor %}
                            </select>
                        </div>
                        <div class="field">
                            <label for="start_date">Дата начала</label>
                            <input type="date" id="start_date" name="start_date" value="{{ start_date }}" required>
                        </div>
                        <div class="field">
                            <label for="end_date">Дата окончания</label>
                            <input type="date" id="end_date" name="end_date" value="{{ end_date }}" required>
                        </div>
                        <div class="field full" id="employees-field" style="display:none;">
                            <label>Сотрудники</label>
                            <div class="employees-actions">
                                <input type="checkbox" id="select-all-employees">
                                <label for="select-all-employees">Выбрать всех</label>
                            </div>
                            <input type="text" class="search-employees" id="search-employees" placeholder="Поиск по имени..." autocomplete="off">
                            <div class="employees-wrap" id="employees-list"></div>
                        </div>
                    </div>
                    <div class="actions">
                        <button type="submit" class="btn btn-primary">Показать статистику</button>
                        {% if ticket_count is defined and ticket_count is not none %}
                        <a href="{{ url_for('export_excel', groups=selected_group_id, start_date=start_date, end_date=end_date, employee_ids=selected_employee_ids) }}" class="btn btn-success">Скачать Excel</a>
                        <a href="{{ url_for('export_kpi', groups=selected_group_id, start_date=start_date, end_date=end_date, employee_ids=selected_employee_ids) }}" class="btn btn-warning">Сохранить KPI в Excel</a>
                        {% endif %}
                    </div>
                </form>
            </section>

            {% if ticket_count is defined and ticket_count is not none %}
            <section class="result-section">
                <h2 class="section-title">Общие показатели</h2>
                <div class="stats-cards">
                    <div class="stat-card">
                        <div class="label">Решено заявок</div>
                        <div class="value">{{ ticket_count }}</div>
                    </div>
                    <div class="stat-card">
                        <div class="label">Время реакции</div>
                        <div class="value">{% if avg_reaction_time %}{{ avg_reaction_time }}{% else %}—{% endif %}</div>
                        <div class="sub">Медиана: {{ median_reaction_time or '—' }}</div>
                    </div>
                    <div class="stat-card">
                        <div class="label">Время решения</div>
                        <div class="value">{% if avg_resolution_time %}{{ avg_resolution_time }}{% else %}—{% endif %}</div>
                        <div class="sub">Медиана: {{ median_resolution_time or '—' }}</div>
                    </div>
                    <div class="stat-card">
                        <div class="label">Эскалации</div>
                        <div class="value">{{ escalation_count }}</div>
                        <div class="sub">{% if avg_escalation_time %}Ср. время: {{ avg_escalation_time }}{% else %}—{% endif %}</div>
                    </div>
                    <div class="stat-card">
                        <div class="label">CSI</div>
                        <div class="value">{% if csi_percent is not none %}{{ csi_percent }}%{% else %}—{% endif %}</div>
                        <div class="sub">{% if rating_total is defined and rating_total %}оценок: {{ rating_total }}{% endif %}</div>
                    </div>
                    <div class="stat-card">
                        <div class="label">На специалиста (ср.)</div>
                        <div class="value">{% if avg_solved_per_specialist is not none %}{{ avg_solved_per_specialist }}{% else %}—{% endif %}</div>
                    </div>
                </div>

                {% if specialist_stats %}
                <h2 class="section-title">Детализация по специалистам</h2>
                <div class="table-wrap">
                    <table class="data-table">
                        <thead>
                            <tr>
                                <th>Сотрудник</th>
                                <th>Решено</th>
                                <th>Реакция (ср / мед)</th>
                                <th>Решение (ср / мед)</th>
                                <th>Эскалации</th>
                                <th>До эскалации (ср / мед)</th>
                                <th>CSI %</th>
                                <th>Участие %</th>
                                <th>Комм. / заявка</th>
                                <th>В день создания %</th>
                                <th>Охват оценки %</th>
                            </tr>
                        </thead>
                        <tbody>
                            {% for uid, stats in specialist_stats.items() %}
                            {% if stats.ticket_count > 0 or stats.escalation_count > 0 %}
                            <tr>
                                <td class="name">{{ stats.name }}</td>
                                <td>{{ stats.ticket_count }}</td>
                                <td>{{ stats.avg_reaction or '—' }} / {{ stats.median_reaction or '—' }}</td>
                                <td>{{ stats.avg_resolution or '—' }} / {{ stats.median_resolution or '—' }}</td>
                                <td>{{ stats.escalation_count }}</td>
                                <td>{{ stats.avg_escalation or '—' }} / {{ stats.median_escalation or '—' }}</td>
                                <td>{{ (stats.csi_percent ~ '%') if stats.csi_percent is not none else '—' }}</td>
                                <td>{{ (stats.participation_pct ~ '%') if stats.participation_pct is not none else '—' }}</td>
                                <td>{{ stats.avg_comments_per_ticket if stats.avg_comments_per_ticket is not none else '—' }}</td>
                                <td>{{ (stats.same_day_resolved_pct ~ '%') if stats.same_day_resolved_pct is not none else '—' }}</td>
                                <td>{{ (stats.rating_coverage_pct ~ '%') if stats.rating_coverage_pct is not none else '—' }}</td>
                            </tr>
                            {% endif %}
                            {% endfor %}
                        </tbody>
                    </table>
                </div>
                {% endif %}
            </section>
            {% endif %}
        </div>
    </body>
    <script>
        const groupsSelect = document.getElementById('groups');
        const employeesField = document.getElementById('employees-field');
        const employeesList = document.getElementById('employees-list');
        const selectAllCheckbox = document.getElementById('select-all-employees');
        const searchInput = document.getElementById('search-employees');

        const preselectedIds = {{ selected_employee_ids | tojson | safe }} || [];
        let allEmployees = [];

        function renderEmployees(list, checkAll) {
            employeesList.innerHTML = '';
            list.forEach(emp => {
                const div = document.createElement('div');
                div.className = 'employee-item';
                div.dataset.name = emp.name.toLowerCase();
                const checkbox = document.createElement('input');
                checkbox.type = 'checkbox';
                checkbox.name = 'employee_ids';
                checkbox.value = emp.id;
                checkbox.id = 'emp-' + emp.id;
                checkbox.checked = checkAll !== undefined ? checkAll : preselectedIds.includes(String(emp.id));
                const label = document.createElement('label');
                label.htmlFor = 'emp-' + emp.id;
                label.textContent = emp.name;
                div.appendChild(checkbox);
                div.appendChild(label);
                div.addEventListener('click', function(e) {
                    if (e.target !== checkbox) checkbox.checked = !checkbox.checked;
                    updateSelectAllState();
                });
                employeesList.appendChild(div);
            });
            applySearchFilter();
            updateSelectAllState();
        }

        function applySearchFilter() {
            const q = (searchInput.value || '').trim().toLowerCase();
            employeesList.querySelectorAll('.employee-item').forEach(div => {
                div.classList.toggle('hidden', q && !(div.dataset.name || '').includes(q));
            });
        }

        function loadEmployees(groupId) {
            if (!groupId) {
                employeesField.style.display = 'none';
                return;
            }
            fetch('/api/employees/' + groupId)
                .then(r => r.json())
                .then(data => {
                    allEmployees = data;
                    if (data.length > 0) {
                        employeesField.style.display = 'block';
                        const checkAll = preselectedIds.length === 0;
                        renderEmployees(data, checkAll);
                    } else {
                        employeesField.style.display = 'none';
                    }
                })
                .catch(err => console.error('Error loading employees:', err));
        }

        function loadEmployeesForceAll(groupId) {
            if (!groupId) {
                employeesField.style.display = 'none';
                return;
            }
            fetch('/api/employees/' + groupId)
                .then(r => r.json())
                .then(data => {
                    allEmployees = data;
                    if (data.length > 0) {
                        employeesField.style.display = 'block';
                        renderEmployees(data, true);
                    } else {
                        employeesField.style.display = 'none';
                    }
                })
                .catch(err => console.error('Error loading employees:', err));
        }

        groupsSelect.addEventListener('change', function() {
            searchInput.value = '';
            loadEmployeesForceAll(this.value);
        });

        searchInput.addEventListener('input', applySearchFilter);

        selectAllCheckbox.addEventListener('change', function() {
            employeesList.querySelectorAll('input[type="checkbox"]').forEach(cb => cb.checked = this.checked);
        });

        employeesList.addEventListener('change', function(e) {
            if (e.target.type === 'checkbox') updateSelectAllState();
        });

        function updateSelectAllState() {
            const checkboxes = Array.from(employeesList.querySelectorAll('input[type="checkbox"]'));
            if (checkboxes.length === 0) return;
            const allChecked = checkboxes.every(cb => cb.checked);
            const someChecked = checkboxes.some(cb => cb.checked);
            selectAllCheckbox.checked = allChecked;
            selectAllCheckbox.indeterminate = someChecked && !allChecked;
        }

        if (groupsSelect.value) loadEmployees(groupsSelect.value);
    </script>
    </body>
    </html>
    '''
    
    return render_template_string(html, 
                                  groups=groups, 
                                  selected_group_id=group_id, 
                                  start_date=start_date or '', 
                                  end_date=end_date or '', 
                                  selected_employee_ids=selected_employee_ids,
                                  **stats)

@app.route('/api/employees/<int:group_id>')
def get_employees(group_id):
    conn = get_db_connection()
    cur = conn.cursor()
    # Get employees for the group (active users only usually, but we'll take all as per current requirement)
    cur.execute("""
        SELECT u.id, u.first_name, u.last_name 
        FROM users u
        JOIN employee_groups eg ON u.id = eg.employee_id
        WHERE eg.group_id = %s
        AND u.active = true
        ORDER BY u.last_name, u.first_name
    """, (group_id,))
    employees = [{'id': row[0], 'name': f"{row[2]} {row[1]}".strip()} for row in cur.fetchall()]
    cur.close()
    conn.close()
    return jsonify(employees)

@app.route('/export')
def export_excel():
    group_id = request.args.get('groups')
    start_date = request.args.get('start_date')
    end_date = request.args.get('end_date')
    employee_ids = request.args.getlist('employee_ids')
    
    if not (group_id and start_date and end_date):
        return "Missing parameters", 400
        
    stats = get_okdesk_stats(group_id, start_date, end_date, employee_ids)
    if not stats:
        return "No data found", 404
        
    group_name = get_group_name(group_id)
    
    excel_file = create_excel_report(stats, group_name, start_date, end_date)
    
    filename = f"okdesk_report_{group_id}_{start_date}_{end_date}.xlsx"
    return send_file(
        excel_file,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=filename
    )

@app.route('/export_kpi')
def export_kpi():
    group_id     = request.args.get('groups')
    start_date   = request.args.get('start_date')
    end_date     = request.args.get('end_date')
    employee_ids = request.args.getlist('employee_ids')

    if not (group_id and start_date and end_date):
        return "Missing parameters", 400

    stats = get_okdesk_stats(group_id, start_date, end_date, employee_ids)
    if not stats:
        return "No data found", 404

    group_name = get_group_name(group_id)
    excel_file = create_kpi_excel_report(stats, group_name, start_date, end_date)

    filename = f"KPI_{group_id}_{start_date}_{end_date}.xlsx"
    return send_file(
        excel_file,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name=filename
    )


if __name__ == '__main__':
    try:
        app.run(debug=True, port=5556, use_reloader=False)
    except Exception as e:
        print(f"Error starting app: {e}")
