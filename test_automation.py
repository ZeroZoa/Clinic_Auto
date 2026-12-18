"""오프라인 회귀 검사. 명단, 의뢰 목록, 결과 화면에는 합성 데이터만 사용한다."""
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch

from openpyxl import load_workbook
import automation as app
from pdf_roster import parse_pages


def table(chart="00123", date="2026-12-31"):
    return f"""<table><thead><tr><th>차트번호</th><th>의뢰일</th><th>의뢰번호</th></tr></thead>
    <tbody><tr class="odd"><td>{chart}</td><td>{date}</td><td>A</td></tr>
    <tr class="even"><td>{chart}</td><td>{date}</td><td>B</td></tr></tbody></table>"""


class AutomationTests(unittest.TestCase):
    def test_pdf_skips_room_c_before_lookup(self):
        columns = "차트번호 수진자명 주민등록번호 진료실 구분 수납"
        first = "검사 완료 환자 List\n2026-12-16\n" + columns
        first += "1 11111 가상인 111111-3****** 진료실C 외래 수납완료"
        first += "2 22222 예시명 111111-4****** 진료실 외래 수납완료"
        second = columns + "3 33333 가상인 111111-3****** 진료실 C 외래"
        second += " 수납완료4 44444 예시명 111111-4****** 진료실 외래"
        day, patients = parse_pages([first, second])
        self.assertEqual(patients, [("22222", "예시명"), ("44444", "예시명")])
        with self.assertRaisesRegex(ValueError, "조회할 대상이 없습니다"):
            parse_pages([first.replace("진료실 외래", "진료실C 외래")])
        with TemporaryDirectory() as folder, patch("pdf_roster.read_pdf_roster", return_value=(day, patients)), \
                patch.object(app, "setup_driver"), patch.object(app, "login"), \
                patch.object(app, "search_patient", return_value=[]) as lookup:
            dest = Path(folder) / "결과.xlsx"
            app.run_automation("id", "pw", "명단.pdf", "", "", dest, log_fn=lambda msg: None)
            self.assertEqual([call.args[3] for call in lookup.call_args_list], ["22222", "44444"])
            workbook = load_workbook(dest)
            self.assertEqual([row[0] for row in workbook.active.values], ["차트번호", "22222", "44444"])
            workbook.close()

    def test_pdf_roster_joined_rows(self):
        header = "검사 완료 환자 List\n2026-12-16\n차트번호 수진자명 주민등록번호 진료실 구분 수납"
        names = ["이미지", "이마지", "이마저", "아미지", "이마자"]
        charts = ["11111", "22222", "33333", "44444", "5555"]
        rows = [f"{i} {chart} {name} 111111-3****** 진료실 외래 수납완료"
                for i, (chart, name) in enumerate(zip(charts, names), 1)]
        page = header + "".join(rows) + "\n1 2026-12-17 16:32:40"
        day, patients = parse_pages([page])
        self.assertEqual(day, "2026-12-16")
        self.assertEqual(patients, list(zip(charts, names)))
        second = header + "\n6 123 예시명 111111-4****** 진료실 외래"
        self.assertEqual(parse_pages([page, second])[1][-1], ("123", "예시명"))
        for pages in [[""], [page.replace("22222", "")], [page.replace(rows[1], "")],
                      [page, second.replace("12-16", "12-17")], [page.replace("2026-12-16", "")]]:
            with self.assertRaises(ValueError):
                parse_pages(pages)

    def test_pdf_continuations_use_first_date(self):
        columns = "차트번호 수진자명 주민등록번호 진료실 구분 수납"
        first = "검사 완료 환자 List\n2026-12-19\n" + columns
        first += "".join(f"\n{i} {10000+i} 예시명 111111-3****** 진료실 외래 수납완료"
                         for i in range(1, 41))
        footer = "\n2 2026-12-21 09:30:00"
        for prefix in ("", columns):
            for start in (1, 41):
                with self.subTest(prefix=prefix, start=start):
                    second = prefix + f"{start} 20001 가상명 111111-4****** 진료실 외래 수납완료"
                    day, people = parse_pages([first, second + footer])
                    self.assertEqual(day, "2026-12-19")
                    self.assertEqual(len(people), 41)
                    self.assertEqual(people[-1], ("20001", "가상명"))
        for invalid in (footer, "42 20001 가상명 111111-4******", "41 가상명 111111-4******"):
            with self.assertRaisesRegex(ValueError, "2쪽"):
                parse_pages([first, invalid])

    def test_identity_and_dates(self):
        for chart, date in [("00456", "2026-12-31"), ("00123", "2027-01-05")]:
            with self.assertRaises(ValueError):
                app._orders(table(chart, date), "00123", "2026-12-31", "2027-01-04")

    def test_order_header_variants(self):
        args = "00123", "2026-12-31", "2027-01-04"
        html = table().replace("<th>", "<td>").replace("</th>", "</td>")
        html = html.replace("차트번호", "Chart No.").replace("의뢰일", "접수 일시")
        self.assertEqual(len(app._orders(html, *args)), 2)
        body = str(app.BeautifulSoup(html, "html.parser").tbody)
        headers = ["Chart No.", "접수 일시", "의뢰번호"]
        self.assertEqual(app._orders(body, *args, headers)[0][1], "A")
        with self.assertRaisesRegex(ValueError, "의뢰일/접수일"):
            app._orders(body, *args, ["Chart No.", "보고일", "의뢰번호"])
        with self.assertRaisesRegex(ValueError, "열 구성"):
            app._orders(body, *args, headers + ["추가"])
        with self.assertRaisesRegex(ValueError, "환자 또는 날짜"):
            app._orders(body, "00456", *args[1:], headers)

    def test_dates_grouped_above_mixed_patients(self):
        def group(day):
            return f'<tr class="reqDtRow no-hover"><td colspan="2">검색일자 : {day}</td></tr>'
        def row(patient, order):
            return f'<tr class="even"><td>{order}</td><td>{patient}</td></tr>'
        def table_with(body):
            return "<table><thead><tr><th>의뢰번호</th><th>등록번호</th></tr></thead><tbody>" + body + "</tbody></table>"
        args = "00123", "2026-12-01", "2026-12-02"
        body = (group(args[1]) + row("00456", "A") + row("00123", "B") +
                group(args[2]) + row("00123", "C"))
        self.assertEqual([r[:2] for r in app._orders(table_with(body), *args)],
                         [(args[1], "B"), (args[2], "C")])
        for body in [row("00123", "B") + group(args[1]), group("미상") + row("00123", "B"),
                     group("2026-11-30") + row("00123", "B")]:
            with self.assertRaises(ValueError):
                app._orders(table_with(body), *args)

    def test_detail_patient_and_order_must_match(self):
        row = ('<tr class="rowColor2"><td></td><td>FSH</td><td>5</td>'
               '<td class="hiddenTdReqNo">202612010010001</td>'
               '<td class="hiddenTdChartNo">123</td></tr>')
        def matches(markup):
            return app._detail_matches(app.BeautifulSoup(markup, "html.parser"), "00123", "20261201-001-0001")
        self.assertTrue(matches(row))
        self.assertFalse(matches(row + row.replace(">123<", ">456<")))
        self.assertFalse(matches(row.replace("0010001", "0010002")))

    def test_same_detail_html(self):
        state = {"cell": "first node", "html": "<tr></tr>", "text": "same"}
        new = {**state, "cell": "replacement node"}
        with patch.object(app, "_grid_state", side_effect=[state, new]):
            self.assertEqual(app._fresh_body(None, "", state, lambda s: s.tr), new["html"])

    def test_result_lines(self):
        html = """<tr class="rowColor2"><td></td><td>HbA1c 【코드】</td>
        <td>\nNGSP: <font>5.6</font><br>IFCC: 38</td></tr>"""
        items = app.parse_result_table(html)
        self.assertEqual(items, [{"검사명": "HbA1c", "결과": "5.6"}])
        text = app.flatten_patient(items + [{"검사명": "HbA1c", "결과": ""}])["검사결과"]
        self.assertIn("HbA1c : 5.6 / 결과값 없음", text)
        self.assertIn("LH : X", text)

    def test_list_and_detail_timeout(self):
        driver = Mock()
        elements = {sel: Mock() for sel in [app.SEL_DATE_START, app.SEL_DATE_END, app.SEL_REG_INPUT,
                                           app.SEL_DATE_RADIO, app.SEL_SEARCH_BTN, app.SEL_LIST_TABLE]}
        driver.find_element.side_effect = lambda by, selector: elements[selector]
        for selector, val in [(app.SEL_DATE_START, "2026-12-31"), (app.SEL_DATE_END, "2027-01-04"),
                              (app.SEL_REG_INPUT, "00123")]:
            elements[selector].get_property.return_value = val
        elements[app.SEL_LIST_TABLE].get_attribute.return_value = table()
        driver.execute_script.side_effect = lambda script, *args: "return !window.jQuery" in script
        body = app.BeautifulSoup(table(), "html.parser").tbody
        rows = [Mock() for row in body.select("tr")]
        for element, row in zip(rows, body.select("tr")):
            element.get_attribute.return_value = str(row)
        driver.find_elements.return_value = rows
        args = driver, "2026-12-31", "2027-01-04", "00123"
        with patch.object(app, "_fresh_body", side_effect=app.TimeoutException()):
            with self.assertRaisesRegex(ValueError, "목록 갱신"):
                app.search_patient(*args)
        with patch.object(app, "ActionChains"), patch.object(app, "_fresh_body", side_effect=[
            str(body), app.TimeoutException()
        ]):
            result = app.search_patient(*args)
            self.assertEqual([r["조회상태"] for r in result], ["확인 필요", "미조회"])
            self.assertTrue(all("검사결과" not in r for r in result))
        detail = '<tr class="rowColor2"><td></td><td>FSH</td><td>3.0</td></tr>'
        with patch.object(app, "ActionChains"), patch.object(app, "_fresh_body", side_effect=[
            str(body), detail, detail.replace("3.0", "4.0")
        ]):
            result = app.search_patient(*args)
            self.assertEqual([r["의뢰번호"] for r in result], ["A", "B"])
            self.assertEqual([r["검사결과"].splitlines()[0] for r in result], ["FSH : 자극검사 별도 확인"] * 2)

    def test_stimulation_filter_by_day(self):
        def order(day, values):
            return ({"의뢰일": day}, [{"검사명": k, "결과": v} for k, v in values])

        for repeated, other in [("FSH", "LH"), ("LH", "FSH")]:
            with self.subTest(repeated=repeated):
                orders = [
                    order("2026-12-01", [(repeated, "2.5")] * 3 + [(other, "1.0"), ("E2", "17")]),
                    order("2026-12-02", [("FSH", "3.0"), ("LH", "1.0")]),
                    order("2026-12-03", [(other, "2.0"), ("E2", "19")]),
                ]
                app._format_patient_orders(orders, {"2026-12-03"})
                first, second, third = [record["검사결과"].splitlines() for record, _ in orders]
                self.assertEqual(first[:3], ["FSH : 자극검사 별도 확인", "LH : 자극검사 별도 확인", "E2 : 17"])
                self.assertEqual(second[:2], ["FSH : 3.0", "LH : 1.0"])
                self.assertIn(f"{other} : 당일 중복 여부 확인 필요", third)
                self.assertIn("E2 : 19", third)
                separate = [order("2026-12-01", [("FSH", "2.5")])]
                app._format_patient_orders(separate, set())
                self.assertIn("FSH : 2.5", separate[0][0]["검사결과"].splitlines())

    def test_numeric_display_boundaries(self):
        cases = {
            "TSH": (["0.26", "0.27", "4.20", "4.21"], ["0.28", "4.19"]),
            "Free T4": (["0.91", "0.92", "1.68", "1.69"], ["0.93", "1.67"]),
            "Prolactin": (["100", "101"], ["99.9"]),
            "Platelet": (["149", "150"], ["151"]),
            "Cholesterol,total": (["200", "201"], ["199"]),
            "AST(SGOT)": (["40", "41"], ["39"]),
            "ALT(SGPT)": (["40", "41"], ["39"]),
            "Bilirubin, total": (["1.2", "1.3"], ["1.19"]),
            "BUN": (["21", "22"], ["20.9"]),
            "Creatinine": (["1.20", "1.21"], ["1.19"]),
            "Glucose(S)": (["100", "101"], ["99"]),
            "RBC(B)": (["4.09", "4.10", "5.60", "5.61"], ["4.11", "5.59"]),
            "WBC(B)": (["3.99", "4.00", "10.00", "10.01"], ["4.01", "9.99"]),
            "Hb": (["12.9", "13.0", "18.0", "18.1"], ["13.1", "17.9"]),
        }
        for name, (shown, hidden) in cases.items():
            for value in shown + hidden:
                with self.subTest(name=name, value=value):
                    items = [{"검사명": "Hct", "결과": "42"}, {"검사명": name, "결과": value}]
                    lines = app.flatten_patient(items)["검사결과"].splitlines()
                    self.assertEqual(f"{name} : {value}" in lines, value in shown)
                    self.assertEqual("Hct : 42" in lines, name == "Hb" and value in shown)

    def test_threshold_qualifiers_and_units(self):
        self.assertIn("DHEA-S [ECLIA] : X", app.flatten_patient([])["검사결과"].splitlines())
        for unit in ("10^6/μL", "10⁶/µL"):
            self.assertTrue(app._at_limit("RBC(B)", "4.10", unit))
        self.assertIsNone(app._at_limit("RBC(B)", "4.10", "10³/μL"))
        self.assertTrue(app._at_limit("Platelet", "150 10³/μL"))
        self.assertTrue(app._at_limit("TSH", "<0.27", "µIU/mL"))
        self.assertFalse(app._at_limit("BUN", "<21"))
        for value in ["검사 중", "<22", "21 mmol/L", "20~22", ""]:
            with self.subTest(value=value):
                row = app.flatten_patient([{"검사명": "BUN", "결과": value}])
                self.assertNotIn("조회상태", row)
                self.assertNotIn("_오류", row)
                self.assertNotIn("BUN :", row["검사결과"])

    def test_urine_display(self):
        for name in ["Blood", "Glucose", "Nitrite", "Protein", "Ketone", "Urobilinogen", "Bilirubin", "WBC"]:
            for value in ["negative", "Negative (-)", "", "Trace", "2+", "Positive"]:
                with self.subTest(name=name, value=value):
                    key = name + "(RU)"
                    html = f'<tr class="rowColor2"><td></td><td>{name} (RU)</td><td>{value}</td></tr>'
                    lines = app.flatten_patient(app.parse_result_table(html))["검사결과"].splitlines()
                    self.assertEqual(f"{key} : {value}" in lines, value in {"Trace", "2+", "Positive"})

    def test_pending_results_to_excel(self):
        names = [*app.BASIC_TESTS, *app.BLOOD_LIMITS, "Hct", *app.URINE_TESTS]
        html = "".join(
            f'<tr class="rowColor2"><td></td><td>{name}</td><td>결과완료예정일(2026/12/20)</td></tr>'
            for name in names
        )
        record = {"의뢰일": "2026-12-18"}
        app._format_patient_orders([(record, app.parse_result_table(html))], set())
        with TemporaryDirectory() as folder:
            dest = Path(folder) / "결과.xlsx"
            app._save_results(dest, [("00123", "테스트", record)])
            wb = load_workbook(dest)
            self.assertEqual(wb.active["C2"].value.splitlines(), [f"{name} : 검사 미완" for name in names])
            wb.close()

    def test_pending_is_not_a_measurement(self):
        values = [("FSH", "3"), ("FSH", "결과 완료<br>예정일 (2026/12/20)"),
                  ("Hb", "결과완료예정일(2026/12/20)"), ("Hct", "39")]
        html = "".join(f'<tr class="rowColor2"><td></td><td>{k}</td><td>{v}</td></tr>' for k, v in values)
        record = {"의뢰일": "2026-12-18"}
        app._format_patient_orders([(record, app.parse_result_table(html))], set())
        self.assertIn("FSH : 3 / 검사 미완", record["검사결과"])
        self.assertIn("Hb : 검사 미완", record["검사결과"])
        self.assertNotIn("Hct", record["검사결과"])

    def test_html_to_excel(self):
        values = [("FSH", "4"), ("LH", "3"), ("Estradiol(E2)", "65"), ("Testosterone", "1.7"),
                  ("Somatomedin-C(IGF-1)", "100"), ("25-(OH) Vitamin D", "22"),
                  ("HbA1c", "IFCC: 32<br><span>NGSP:</span><b>5.1</b>% eAG: 100(Estimated Average Glucose)"),
                  ("hct", "39"), ("Hb", "13.0"), ("Glucose (RU)", "Trace"), ("Glucose(S)", "90"),
                  ("RBC(B)", "5.60"), ("WBC(B)", "5"), ("WBC(RU)", "1+"), ("DHEA-S [ECLIA]", "77")]
        html = "".join(f'<tr class="rowColor2"><td></td><td>{k} 【AB】</td><td>{v}</td></tr>' for k,v in values)
        records = [({"의뢰일": "2026-12-15", "의뢰번호": "A"}, app.parse_result_table(html))]
        app._format_patient_orders(records, set())
        with TemporaryDirectory() as folder:
            dest = Path(folder) / "결과.xlsx"
            app._save_results(dest, [("00123", "테스트", records[0][0])])
            wb = load_workbook(dest)
            self.assertEqual(wb.active["C2"].value.splitlines(), [
                "FSH : 4", "LH : 3", "E2 : 65", "Testosterone : 1.7", "DHEA-S [ECLIA] : 77", "IGF-1 : 100",
                "HbA1c : 5.1", "25-(OH) Vitamin D : 22", "RBC(B) : 5.60", "Hb : 13.0", "Hct : 39",
                "Glucose(RU) : Trace", "WBC(RU) : 1+",
            ])
            wb.close()
        bad = html.replace("NGSP:", "N/A:")
        row = app.flatten_patient(app.parse_result_table(bad))
        self.assertIn("HbA1c : 결과값 없음", row["검사결과"])
        self.assertIn("NGSP", row["_오류"])

    def test_glucose_collection_note_is_not_a_measurement(self):
        note = ("Glucose치는 약물, 호르몬, 각종질환 및 혈청 분리가 안된 전혈을 "
                "방치시킬 경우 저하될 수 있습니다.")
        def detail(value):
            return f'<tr class="rowColor2"><td></td><td>Glucose(S)</td><td>{value}</td><td>mg/dL</td></tr>'
        for html, expected in [(detail(note), None), (detail("99") + detail(note), None),
                               (detail("100") + detail(note), "100"),
                               (detail(f"101<br>({note})"), "101")]:
            row = app.flatten_patient(app.parse_result_table(html, 3))
            self.assertNotIn("_오류", row)
            lines = [line for line in row["검사결과"].splitlines() if line.startswith("Glucose(S)")]
            self.assertEqual(lines, [f"Glucose(S) : {expected}"] if expected else [])
        row = app.flatten_patient(app.parse_result_table(detail("재검 중"), 3))
        self.assertNotIn("조회상태", row)
        self.assertNotIn("_오류", row)
        self.assertNotIn("Glucose(S)", row["검사결과"])

    def test_excel_optional_headers(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "20261216.xlsx"
            def read(rows):
                app.pd.DataFrame(rows).to_excel(path, index=False, header=False)
                return app.read_input_excel(path, "차트번호", "수신자명")[1].values.tolist()

            patients = [["12322", "가상인"], ["00234", "예시명"]]
            self.assertEqual(read(patients), patients)
            self.assertEqual(read([[123, "가상인"]]), [["00123", "가상인"]])
            self.assertEqual(read([["차트번호", "수신자명"], *patients]), patients)
            self.assertEqual(read([["수진자명", "등록번호"], ["예시명", "00234"]]), patients[1:])
            with self.assertRaisesRegex(ValueError, "행: 3"):
                read([patients[0], ["", ""], ["", "예시명"]])

    def test_workbook_and_stop(self):
        with TemporaryDirectory() as folder:
            source = Path(folder) / "명단_20261231.xlsx"
            dest = Path(folder) / "결과.xlsx"
            df = app.pd.DataFrame({"차트번호": ["123", ""], "이름": ["=TEST", "누락"]})
            df.to_excel(source, index=False, engine="openpyxl")
            with self.assertRaisesRegex(ValueError, "행: 3"):
                app.read_input_excel(source, "차트번호", "이름")
            df["차트번호"] = ["123", "00456"]
            df["이름"] = ["테스트", "샘플"]
            df.to_excel(source, index=False)
            args = "id", "pw", source, "차트번호", "이름", dest
            with patch.object(app, "setup_driver"), patch.object(app, "login"), patch.object(
                app, "search_patient", side_effect=[[], ValueError("환자 불일치")]
            ) as search:
                app.run_automation(*args, log_fn=lambda msg: None)
                self.assertEqual(search.call_args_list[0].args[1:4], ("2026-12-31", "2027-01-04", "00123"))
                workbook = load_workbook(dest)
                values = list(workbook.active.values)
                workbook.close()
                self.assertEqual(values, [
                    ("차트번호", "이름", "혈액검사결과"),
                    ("00123", "테스트", "의뢰 없음"),
                    ("00456", "샘플", "확인 필요 · 환자 불일치"),
                ])
                previous = dest.read_bytes()
                self.assertIsNone(app.run_automation(*args, log_fn=lambda msg: None, stop_flag=lambda: True))
                self.assertEqual(previous, dest.read_bytes())
                with patch.object(app.os, "replace", side_effect=PermissionError):
                    with self.assertRaises(PermissionError):
                        app._save_results(dest, [("00123", "테스트", {"조회상태": "의뢰 없음"})])
                self.assertEqual(previous, dest.read_bytes())


if __name__ == "__main__":
    unittest.main()
