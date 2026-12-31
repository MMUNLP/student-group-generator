"""Read a participant CSV/XLSX sheet, split students into groups and export them."""
import csv
import io
import math
import random
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

HEADERS = ['First name', 'Last name', 'Student ID', 'Email address', 'Group']
NAME_COLUMN = 'Surname/Name'
USER_COLUMN = 'Username'
GROUP_COLORS = (
    'E0F2FE',
    'DCFCE7',
    'FEF3C7',
    'FCE7F3',
    'EDE9FE',
    'FFEDD5',
    'CCFBF1',
    'FFE4E6',
)


def _header_key(value):
    return ' '.join(str(value or '').strip().split()).casefold()


def _read_table(data):
    if data.startswith(b'PK'):
        try:
            workbook = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        except (BadZipFile, InvalidFileException, KeyError, OSError, ValueError) as error:
            raise ValueError('Could not read the Excel workbook') from error
        try:
            sheet = workbook.active
            rows = sheet.iter_rows(values_only=True)
            headers = [str(value) if value is not None else '' for value in next(rows, ())]
            return headers, [(number, row) for number, row in enumerate(rows, start=2)]
        finally:
            workbook.close()

    try:
        text = data.decode('utf-8-sig')
    except UnicodeDecodeError:
        text = data.decode('cp1252', errors='replace')
    reader = csv.reader(io.StringIO(text))
    headers = next(reader, [])
    return headers, [(reader.line_num, row) for row in reader]


def parse_students(data):
    """Parse a participant CSV or XLSX workbook into a list of students."""
    headers, rows = _read_table(data)
    columns = {_header_key(header): index for index, header in enumerate(headers)}

    def column(*names):
        return next((columns[name.casefold()] for name in names
                     if name.casefold() in columns), None)

    combined_name = column(NAME_COLUMN)
    first_name = column('First name')
    last_name = column('Last name')
    username = column(USER_COLUMN)
    email_address = column('Email address')

    if combined_name is None and (first_name is None or last_name is None):
        raise ValueError(
            f'The file is missing name column(s): {NAME_COLUMN}, '
            'or both First name and Last name'
        )
    if username is None and email_address is None:
        raise ValueError(
            f'The file is missing a student identifier column: {USER_COLUMN} '
            'or Email address'
        )

    students = []
    seen = set()
    for line_number, values in rows:
        def value(index):
            if index is None or index >= len(values) or values[index] is None:
                return ''
            return str(values[index]).strip()

        if combined_name is not None:
            name = value(combined_name).split()
            parsed_first = ' '.join(name[1:]) if name else ''
            parsed_last = name[0] if name else ''
        else:
            parsed_first = value(first_name)
            parsed_last = value(last_name)

        identifier = value(username)
        email = value(email_address) or identifier
        if not parsed_first and not parsed_last and not identifier and not email:
            continue
        if (not parsed_first and not parsed_last) or not email:
            raise ValueError(
                f'Line {line_number}: both a name and a username or email address '
                'are required'
            )

        student_id = (identifier or email).split('@')[0]
        deduplication_key = (student_id or email).casefold()
        if deduplication_key in seen:
            continue
        seen.add(deduplication_key)
        students.append({
            'first_name': parsed_first,
            'last_name': parsed_last,
            'student_id': student_id,
            'email': email,
        })

    if not students:
        raise ValueError('No students found in the file')
    return students


def make_groups(students, size, rng=None):
    """
    Randomly split students into groups of at most `size`.

    Group sizes differ by no more than one, so there is never a tiny leftover group.
    """
    if size < 1:
        raise ValueError('Group size must be at least 1')
    shuffled = list(students)
    (rng or random.SystemRandom()).shuffle(shuffled)

    count = math.ceil(len(shuffled) / size)
    base, extra = divmod(len(shuffled), count)
    groups = []
    start = 0
    for index in range(count):
        end = start + base + (1 if index < extra else 0)
        groups.append(shuffled[start:end])
        start = end
    return groups


def _rows(groups):
    for number, members in enumerate(groups, start=1):
        for s in members:
            yield [s['first_name'], s['last_name'], s['student_id'], s['email'], number]


def to_xlsx(groups):
    """Return the groups as an .xlsx file laid out like the "project groups" workbook."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = 'Sheet1'
    sheet.append(HEADERS)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.fill = PatternFill('solid', fgColor='0F172A')
        cell.font = Font(bold=True, color='FFFFFF')
        cell.alignment = Alignment(horizontal='center')

    for number, members in enumerate(groups, start=1):
        fill = PatternFill('solid', fgColor=GROUP_COLORS[(number - 1) % len(GROUP_COLORS)])
        for member in members:
            row = [
                member['first_name'],
                member['last_name'],
                member['student_id'],
                member['email'],
                number,
            ]
            if str(row[2]).isdigit():
                row[2] = int(row[2])
            sheet.append(row)
            for cell in sheet[sheet.max_row]:
                cell.fill = fill
                # Stop a value starting with "=" from being run as a formula.
                if isinstance(cell.value, str):
                    cell.data_type = 's'

    for column, width in zip('ABCDE', (18, 18, 14, 34, 8)):
        sheet.column_dimensions[column].width = width
    sheet.auto_filter.ref = sheet.dimensions
    sheet.freeze_panes = 'A2'

    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def to_pdf(groups):
    """Return the groups as a readable, color-coded PDF document."""
    output = io.BytesIO()
    document = SimpleDocTemplate(
        output,
        pagesize=landscape(A4),
        rightMargin=36,
        leftMargin=36,
        topMargin=36,
        bottomMargin=36,
        title='Project Groups',
    )
    styles = getSampleStyleSheet()
    title_style = styles['Title']
    title_style.alignment = TA_CENTER
    table_data = [HEADERS, *list(_rows(groups))]
    table = Table(table_data, repeatRows=1, colWidths=(105, 105, 85, 210, 55))
    table_style = [
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#0F172A')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTNAME', (0, 1), (-1, -1), 'Helvetica'),
        ('FONTSIZE', (0, 0), (-1, -1), 9),
        ('ALIGN', (0, 0), (-1, 0), 'CENTER'),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('GRID', (0, 0), (-1, -1), 0.35, colors.HexColor('#64748B')),
        ('ROWBACKGROUNDS', (0, 1), (-1, -1), [colors.white]),
        ('LEFTPADDING', (0, 0), (-1, -1), 6),
        ('RIGHTPADDING', (0, 0), (-1, -1), 6),
        ('TOPPADDING', (0, 0), (-1, -1), 5),
        ('BOTTOMPADDING', (0, 0), (-1, -1), 5),
    ]
    first_data_row = 1
    for group_index, members in enumerate(groups):
        color = colors.HexColor(f'#{GROUP_COLORS[group_index % len(GROUP_COLORS)]}')
        last_data_row = first_data_row + len(members) - 1
        table_style.append(
            ('BACKGROUND', (0, first_data_row), (-1, last_data_row), color)
        )
        first_data_row = last_data_row + 1
    table.setStyle(TableStyle(table_style))

    document.build([
        Paragraph('Project Groups', title_style),
        Spacer(1, 12),
        table,
    ])
    return output.getvalue()
