"""Offline tests with synthetic inputs, not historical country estimates."""
import io
import math
import unittest
import zipfile
from fetch_pwt import build, read_xlsx


class AccountingTests(unittest.TestCase):
    def records(self):
        records = []
        for iso in ("ESP", "PRT"):
            for t in range(3):
                k, l, a = 100 * 1.04**t, 2 * 1.01**t, 1.02**t
                y = a * k**(1/3) * (l * 1_000_000)**(2/3)
                records.append(dict(countrycode=iso, country=iso, year=str(1973+t),
                                    rgdpna=str(y), rnna=str(k), emp=str(l),
                                    avh="1800", hc="2", labsh="0.66"))
        return records

    def test_known_productivity_and_identity(self):
        rows, _ = build(self.records(), 1973, 1975, 1/3, "persons")
        self.assertAlmostEqual(rows[2]["tfp_index"], 104.04)
        self.assertEqual(rows[2]["period"], "transition_year")
        self.assertEqual(rows[4]["period"], "transition_year")
        for row in rows:
            if row["output_growth"] is not None:
                self.assertAlmostEqual(row["tfp_growth"], 100 * math.log(1.02))
                self.assertAlmostEqual(row["output_growth"], sum(row[v] for v in
                    ("capital_contribution", "labor_contribution", "tfp_growth")))

    def test_missing_inputs_and_years_fail(self):
        records = self.records()
        records[1]["avh"] = ""
        with self.assertRaises(ValueError):
            build(records, 1973, 1975, 1/3, "hours")
        with self.assertRaises(ValueError):
            build(records[:-1], 1973, 1975, 1/3, "persons")

    def test_workbook_relationships_and_blank_cells(self):
        ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        columns = list(self.records()[0])
        data = io.BytesIO()
        def cell(i, value):
            return f'<c r="{chr(65+i)}1" t="inlineStr"><is><t>{value}</t></is></c>'
        header = '<row>' + ''.join(cell(i, v) for i, v in enumerate(columns)) + '</row>'
        body = []
        for record in self.records():
            body.append('<row>' + ''.join(cell(i, record[v]) for i, v in enumerate(columns)
                                         if v != "avh") + '</row>')
        with zipfile.ZipFile(data, "w") as z:
            z.writestr("xl/workbook.xml", f'<workbook xmlns="{ns}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" r:id="rId2"/></sheets></workbook>')
            z.writestr("xl/_rels/workbook.xml.rels", '<Relationships><Relationship Id="rId2" Target="worksheets/sheet2.xml"/></Relationships>')
            z.writestr("xl/worksheets/sheet2.xml", f'<worksheet xmlns="{ns}"><sheetData>{header}{"".join(body)}</sheetData></worksheet>')
        parsed = read_xlsx(data.getvalue())
        self.assertEqual(len(parsed), 6)
        self.assertEqual(parsed[0]["avh"], "")
        self.assertEqual(parsed[0]["hc"], "2")


if __name__ == "__main__":
    unittest.main()
