import unittest
from http.client import HTTPConnection
from threading import Thread
from urllib.parse import urlencode
from openedu.core import demo, read_xlsx
from openedu.web import make_server


def multipart(fields):
    boundary = "OpenEduTestBoundary"
    chunks = []
    for key, value in fields.items():
        chunks.append(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{key}\"".encode())
        if isinstance(value, bytes):
            chunks.append(b'; filename="sample.xlsx"\r\nContent-Type: application/octet-stream\r\n\r\n' + value)
        else:
            chunks.append(b"\r\n\r\n" + value.encode())
        chunks.append(b"\r\n")
    chunks.append(f"--{boundary}--\r\n".encode())
    return b"".join(chunks), f"multipart/form-data; boundary={boundary}"


class WebTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.server = make_server(0)
        cls.thread = Thread(target=cls.server.serve_forever, daemon=True)
        cls.thread.start()

    @classmethod
    def tearDownClass(cls):
        cls.server.shutdown()
        cls.server.server_close()
        cls.thread.join()

    def request(self, method, path, body=None, headers=None):
        client = HTTPConnection("127.0.0.1", self.server.server_port, timeout=5)
        try:
            client.request(method, path, body=body, headers=headers or {})
            response = client.getresponse()
            return response.status, response.read()
        finally:
            client.close()

    def post(self, path, fields):
        body, typ = multipart({"token": self.server.token, **fields})
        return self.request("POST", path, body, {"Content-Type": typ})

    def test_home(self):
        status, body = self.request("GET", "/")
        self.assertEqual(status, 200)
        self.assertIn(b"Compare workbooks", body)
        self.assertIn(b"Group statistics", body)

    def test_demo_download(self):
        status, body = self.request("GET", "/demo/before.xlsx")
        self.assertEqual(status, 200)
        self.assertEqual(len(read_xlsx(body).rows), 4)

    def test_sample_comparison(self):
        status, body = self.request("POST", "/demo", urlencode({"token": self.server.token}),
                                    {"Content-Type": "application/x-www-form-urlencoded"})
        self.assertEqual(status, 200)
        self.assertIn(b"S-102", body)

    def test_comparison_upload_and_export(self):
        before, after = demo()
        fields = {"before": before, "after": after, "key": "School ID", "output": "preview"}
        status, body = self.post("/compare", fields)
        self.assertEqual(status, 200)
        self.assertIn(b"Changed cells", body)
        status, body = self.post("/compare", {**fields, "output": "xlsx"})
        self.assertEqual(status, 200)
        self.assertEqual(len(read_xlsx(body, "Records").rows), 5)

    def test_group_upload_and_export(self):
        fields = {"data": demo()[1], "group": "District", "metric": "Staff FTE"}
        status, body = self.post("/group", fields)
        self.assertEqual(status, 200)
        self.assertIn(b"Grand total", body)
        status, body = self.post("/group", {**fields, "output": "xlsx"})
        self.assertEqual(status, 200)
        self.assertEqual(read_xlsx(body, "Totals").rows[0]["Sum: Staff FTE"], 3)

    def test_wrong_token(self):
        self.assertEqual(self.post("/demo", {"token": "wrong"})[0], 403)

    def test_wrong_host(self):
        self.assertEqual(self.request("GET", "/", headers={"Host": "example.com"})[0], 403)

    def test_invalid_upload(self):
        status, body = self.post("/group", {"data": b"bad", "group": "District"})
        self.assertEqual(status, 400)
        self.assertIn(b"Check your input", body)

    def test_russian_home(self):
        status, body = self.request("GET", "/?lang=ru")
        self.assertEqual(status, 200)
        page = body.decode()
        self.assertIn('lang="ru"', page)
        self.assertIn("Сверка таблиц", page)
        self.assertIn('action="/compare?lang=ru"', page)
        self.assertIn('formtarget="_blank"', page)

    def test_invalid_language_falls_back_to_english(self):
        status, body = self.request("GET", "/?lang=xx")
        self.assertEqual(status, 200)
        self.assertIn(b'lang="en"', body)

    def test_russian_demo_preview_and_report(self):
        status, body = self.post("/demo?lang=ru", {})
        self.assertEqual(status, 200)
        self.assertIn("Результаты сверки", body.decode())
        self.assertIn("Без изменений", body.decode())
        self.assertIn(b"/demo/report.xlsx", body)
        status, data = self.request("GET", "/demo/report.xlsx")
        self.assertEqual(status, 200)
        self.assertEqual(len(read_xlsx(data, "Records").rows), 5)

    def test_russian_group_preview(self):
        status, body = self.post("/group?lang=ru", {"data": demo()[1], "group": "District", "metric": "Staff FTE"})
        self.assertEqual(status, 200)
        page = body.decode()
        self.assertIn("Сумма: Staff FTE", page)
        self.assertIn("Всего", page)
        self.assertIn("North", page)

    def test_russian_validation_error(self):
        status, body = self.post("/group?lang=ru", {"data": b"bad", "group": "District"})
        self.assertEqual(status, 400)
        self.assertIn("Не удалось прочитать файл XLSX", body.decode())

    def test_russian_dynamic_error_is_escaped(self):
        status, body = self.post("/group?lang=ru", {"data": demo()[1], "group": "<script>alert(1)</script>"})
        self.assertEqual(status, 400)
        page = body.decode()
        self.assertIn("Не найдены столбцы:", page)
        self.assertIn("&lt;script&gt;", page)
        self.assertNotIn("<script>", page)

    def test_russian_comparison_preserves_export(self):
        before, after = demo()
        fields = {"before": before, "after": after, "key": "School ID"}
        status, body = self.post("/compare?lang=ru", fields)
        self.assertEqual(status, 200)
        self.assertIn("Изменённые ячейки", body.decode())
        status, data = self.post("/compare?lang=ru", {**fields, "output": "xlsx"})
        self.assertEqual(status, 200)
        self.assertEqual(len(read_xlsx(data, "Records").rows), 5)


if __name__ == "__main__":
    unittest.main()
