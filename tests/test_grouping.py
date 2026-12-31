import io
import random
import unittest

from openpyxl import Workbook, load_workbook

from grouping import GROUP_COLORS, HEADERS, make_groups, parse_students, to_pdf, to_xlsx

SHEET = (
    '\ufeffSub ID,Surname/Name,Username\n'
    '1,Example Alex,100@student.example\n'
    '2,=Sample Morgan Lee,101@student.example\n'
    '3,Example Alex,100@student.example\n'
).encode('utf-8')

PARTICIPANT_CSV = (
    'index,First name,Last name,Username,Email address,Department,Groups\r\n'
    '0,Test,Participant,student001@student.example,'
    'student001@student.example,Example Department,EXAMPLE-GROUP\r\n'
).encode('utf-8')


class GroupingTests(unittest.TestCase):
    def test_parses_surname_first_and_drops_repeated_students(self):
        students = parse_students(SHEET)
        self.assertEqual(2, len(students))
        self.assertEqual(('Alex', 'Example', '100'),
                         (students[0]['first_name'], students[0]['last_name'], students[0]['student_id']))
        self.assertEqual('Morgan Lee', students[1]['first_name'])

    def test_rejects_the_wrong_csv(self):
        with self.assertRaisesRegex(ValueError, 'Surname/Name'):
            parse_students(b'Name,Email\nA,a@b\n')

    def test_parses_participant_export_without_grades(self):
        students = parse_students(PARTICIPANT_CSV)
        self.assertEqual([{
            'first_name': 'Test',
            'last_name': 'Participant',
            'student_id': 'student001',
            'email': 'student001@student.example',
        }], students)

    def test_parses_participant_xlsx(self):
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(['index', 'First name', 'Last name', 'Username', 'Email address'])
        sheet.append([
            0, 'Demo', 'Student', 'student002@student.example',
            'demo.student@student.example',
        ])
        output = io.BytesIO()
        workbook.save(output)

        students = parse_students(output.getvalue())
        self.assertEqual('Demo', students[0]['first_name'])
        self.assertEqual('student002', students[0]['student_id'])
        self.assertEqual('demo.student@student.example', students[0]['email'])

    def test_groups_are_balanced_and_keep_everyone(self):
        groups = make_groups(list(range(88)), 6, random.Random(1))
        self.assertEqual([6] * 13 + [5] * 2, [len(g) for g in groups])
        self.assertEqual(list(range(88)), sorted(x for g in groups for x in g))
        self.assertEqual([5, 4, 4], [len(g) for g in make_groups(list(range(13)), 6)])

    def test_excel_matches_the_project_groups_layout(self):
        sheet = load_workbook(io.BytesIO(to_xlsx([parse_students(SHEET)]))).active
        self.assertEqual(HEADERS, [c.value for c in sheet[1]])
        self.assertEqual(
            ['Alex', 'Example', 100, '100@student.example', 1],
            [c.value for c in sheet[2]],
        )
        self.assertEqual('s', sheet['B3'].data_type)
        self.assertEqual('00' + GROUP_COLORS[0], sheet['A2'].fill.fgColor.rgb)

    def test_pdf_contains_the_group_table(self):
        pdf = to_pdf([parse_students(SHEET)])
        self.assertTrue(pdf.startswith(b'%PDF-'))
        self.assertIn(b'Project Groups', pdf)


if __name__ == '__main__':
    unittest.main()
