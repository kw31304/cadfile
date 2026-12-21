"""outlook_archiver 單元測試與模擬整合測試。"""

from datetime import datetime, timedelta
import importlib.util
import logging
from pathlib import Path
import sys
import tempfile
import unittest

_MODULE_PATH = Path(__file__).resolve().parent / "outlook_archiver.py"
_SPEC = importlib.util.spec_from_file_location("outlook_archiver_mod", _MODULE_PATH)
assert _SPEC and _SPEC.loader
oa = importlib.util.module_from_spec(_SPEC)
sys.modules[_SPEC.name] = oa
_SPEC.loader.exec_module(oa)


class DummyPropertyAccessor:
    def __init__(self, props: dict[str, object] | None = None) -> None:
        self._props = props or {}

    def GetProperty(self, tag: str) -> object:
        if tag not in self._props:
            raise KeyError(tag)
        return self._props[tag]


class DummyAttachment:
    def __init__(
        self,
        filename: str,
        size: int,
        att_type: int = oa.OL_BY_VALUE,
        content_id: str | None = None,
        hidden: bool = False,
        payload: bytes = b"dummy-cad-data",
    ) -> None:
        self.FileName = filename
        self.Size = size
        self.Type = att_type
        self._payload = payload
        props: dict[str, object] = {}
        if content_id is not None:
            props[oa.PR_ATTACH_CONTENT_ID] = content_id
        if hidden:
            props[oa.PR_ATTACHMENT_HIDDEN] = True
        self.PropertyAccessor = DummyPropertyAccessor(props)

    def SaveAsFile(self, path: str) -> None:
        Path(path).write_bytes(self._payload)


class DummyAttachments:
    def __init__(self, items: list[DummyAttachment]) -> None:
        self._items = items

    @property
    def Count(self) -> int:
        return len(self._items)

    def Item(self, idx: int) -> DummyAttachment:
        return self._items[idx - 1]


class DummyExchangeUser:
    def __init__(self, smtp: str) -> None:
        self.PrimarySmtpAddress = smtp


class DummySender:
    def __init__(self, smtp: str | None) -> None:
        self._smtp = smtp

    def GetExchangeUser(self):
        return DummyExchangeUser(self._smtp) if self._smtp else None


class DummyMailItem:
    def __init__(
        self,
        subject: str,
        sender_name: str,
        sender_email: str,
        attachments: list[DummyAttachment],
        *,
        received_time: datetime | None = None,
        email_type: str = "SMTP",
        exchange_smtp: str | None = None,
        internet_id: str | None = None,
        entry_id: str = "entry-1",
        item_class: int = oa.OL_MAIL,
        body: str = "",
        html_body: str = "",
    ) -> None:
        self.Class = item_class
        self.Subject = subject
        self.SenderName = sender_name
        self.SenderEmailAddress = sender_email
        self.SenderEmailType = email_type
        self.Sender = DummySender(exchange_smtp)
        self.ReceivedTime = received_time or datetime.now()
        self.Attachments = DummyAttachments(attachments)
        self.EntryID = entry_id
        self.Body = body
        self.HTMLBody = html_body
        props: dict[str, object] = {}
        if internet_id:
            props[oa.PR_INTERNET_MESSAGE_ID] = internet_id
        self.PropertyAccessor = DummyPropertyAccessor(props)


class DummyItems(list):
    def Sort(self, _field: str, _descending: bool = False) -> None:
        return None


class DummyFolder:
    def __init__(self, items: list[object]) -> None:
        self.Items = DummyItems(items)


class TestOutlookArchiver(unittest.TestCase):
    def test_parse_rules_markdown_handles_full_and_half_width_delimiters(self) -> None:
        md = (
            "# 規則\n"
            "## 合宏展\n"
            "- **主旨包含**：合宏展、報價\n"
            "- **寄件人包含**: 合宏展\n"
            "- **Email包含**: \n\n"
            "## 單井/測試*\n"
            "- **主旨包含**: \n"
            "- **寄件人包含**: 籃梅菁, 單井-籃梅菁、 單井\n"
            "- **Email包含**: singlewell \n"
            "- **附件包含**: SW- , sw_part\n"
            "- **內文包含**: 單井精密, SW_BODY\n"
        )
        with tempfile.TemporaryDirectory() as tmp:
            rules_path = Path(tmp) / "rules.md"
            rules_path.write_text(md, encoding="utf-8")
            rules = oa.parse_rules_markdown(rules_path)

        self.assertEqual(len(rules), 2)
        self.assertEqual(rules[0].folder_name, "合宏展")
        self.assertEqual(rules[0].subjects, ("合宏展", "報價"))
        self.assertEqual(rules[0].emails, ())
        self.assertEqual(rules[0].attachments, ())
        self.assertEqual(rules[0].bodies, ())
        self.assertEqual(rules[1].folder_name, "單井_測試_")
        self.assertEqual(rules[1].senders, ("籃梅菁", "單井-籃梅菁", "單井"))
        self.assertEqual(rules[1].emails, ("singlewell",))
        self.assertEqual(rules[1].attachments, ("SW-", "sw_part"))
        self.assertEqual(rules[1].bodies, ("單井精密", "SW_BODY"))

    def test_match_rule_order_case_insensitive_and_default(self) -> None:
        rules = [
            oa.ClassificationRule("合宏展", ("合宏展",), ("合宏展",), (), ("HHJ-",), ("合宏展內文",)),
            oa.ClassificationRule("單井", (), ("單井",), ("singlewell",), ("SW-",), ("單井內文",)),
        ]
        called = {"body": 0}

        def get_body_should_not_run() -> str:
            called["body"] += 1
            return "這裡面有合宏展內文"

        folder1, _ = oa.match_rule(
            rules, "Re: 合宏展 單井圖檔", "王小明", "test@example.com", body_getter=get_body_should_not_run
        )
        self.assertEqual(folder1, "合宏展")  # 由上往下第一條命中即停
        self.assertEqual(called["body"], 0)  # 第一階段命中時不應讀取內文

        folder2, _ = oa.match_rule(rules, "CAD 圖檔", "Alice", "Sales@SINGLEWELL.com.tw")
        self.assertEqual(folder2, "單井")  # 不分大小寫

        folder3, _ = oa.match_rule(
            rules, "(無主旨)", "Bob", "bob@other.com", attachment_names=["hhj-101.dwg", "說明.pdf"]
        )
        self.assertEqual(folder3, "合宏展")  # 附件檔名命中且不分大小寫

        # 兩階段測試：第二條的「主旨/寄件人/Email/附件」應優先於第一條的「內文包含」
        folder4, _ = oa.match_rule(
            rules,
            "請看圖檔",
            "單井業務",
            "user@other.com",
            attachment_names=["part.dwg"],
            body="備註：轉寄自合宏展內文",
        )
        self.assertEqual(folder4, "單井")

        # 第一階段全未命中時，第二階段才比對內文
        folder5, reason5 = oa.match_rule(
            rules,
            "(無主旨)",
            "Bob",
            "bob@other.com",
            attachment_names=["part.dwg"],
            body="您好，這是 單井內文 請查收",
        )
        self.assertEqual(folder5, "單井")
        self.assertIn("內文包含", reason5)

        folder6, _ = oa.match_rule(
            rules, "一般通知", "Bob", "bob@other.com", attachment_names=["other.dwg"], body="無關內容"
        )
        self.assertEqual(folder6, oa.DEFAULT_FOLDER)

    def test_resolve_unique_path_suffix_counter(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            target_dir = Path(tmp)
            (target_dir / "圖面.dwg").write_bytes(b"0")
            (target_dir / "圖面_1.dwg").write_bytes(b"1")
            resolved = oa.resolve_unique_path(target_dir, "圖面.dwg", mode="suffix_counter")
            self.assertEqual(resolved.name, "圖面_2.dwg")

    def test_should_skip_attachment_inline_and_type_filters(self) -> None:
        skip1, _ = oa.should_skip_attachment("image001.png", 5000, oa.OL_BY_VALUE, False, False, True)
        self.assertTrue(skip1)

        skip2, _ = oa.should_skip_attachment("image001.png", 25000, oa.OL_BY_VALUE, False, False, True)
        self.assertFalse(skip2)

        skip3, _ = oa.should_skip_attachment("logo.jpg", 12000, oa.OL_BY_VALUE, True, False, True)
        self.assertTrue(skip3)

        skip4, _ = oa.should_skip_attachment("圖檔.dwg", 1024, 5, False, False, True)
        self.assertTrue(skip4)

        skip5, _ = oa.should_skip_attachment("圖檔.dwg", 1024, oa.OL_BY_VALUE, False, False, True)
        self.assertFalse(skip5)

    def test_process_mailbox_end_to_end_and_dedup(self) -> None:
        rules = [
            oa.ClassificationRule("合宏展", ("合宏展",), ("合宏展",), ()),
            oa.ClassificationRule("單井", (), ("籃梅菁",), ("singlewell",)),
        ]
        logger = logging.getLogger("test_archiver")
        logger.handlers.clear()
        logger.addHandler(logging.NullHandler())

        now = datetime.now().replace(hour=14, minute=30, second=45, microsecond=0)
        earlier = (now - timedelta(days=1)).replace(hour=9, minute=15, second=0, microsecond=0)
        expected_now_sub = now.strftime("%Y-%m-%d_PM0230")
        expected_earlier_sub = earlier.strftime("%Y-%m-%d_AM0915")
        mails = [
            DummyMailItem(
                subject="合宏展 零件圖面",
                sender_name="陳先生",
                sender_email="/O=ORG/OU=EXCHANGE/CN=RECIPIENTS/CN=USER1",
                email_type="EX",
                exchange_smtp="chen@herhong.com",
                internet_id="<msg-1@example.com>",
                attachments=[
                    DummyAttachment("image001.png", 4096),  # 應排除
                    DummyAttachment("A01.dwg", 40960, payload=b"dwg-1"),
                ],
                received_time=now,
            ),
            DummyMailItem(
                subject="新圖面請確認",
                sender_name="王小姐",
                sender_email="wang@SINGLEWELL.com.tw",
                internet_id="<msg-2@example.com>",
                attachments=[
                    DummyAttachment("A01.dwg", 20480, payload=b"dwg-2"),
                ],
                received_time=earlier,
            ),
            DummyMailItem(
                subject="很久以前的信",
                sender_name="合宏展",
                sender_email="old@herhong.com",
                internet_id="<msg-old@example.com>",
                attachments=[DummyAttachment("old.dwg", 10000)],
                received_time=now - timedelta(days=30),
            ),
        ]

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db_path = root / "state.db"
            output_root = root / "out"
            store = oa.StateStore(db_path)
            try:
                # 先測 dry-run：不寫檔也不寫 state.db
                dry_stats = oa.process_mailbox(
                    DummyFolder(mails),
                    rules,
                    store,
                    output_root,
                    logger,
                    dry_run=True,
                    days_back=14,
                )
                self.assertEqual(dry_stats["saved_attachments"], 2)
                self.assertFalse((output_root / "合宏展").exists())

                # 正式執行：下載 2 個附件，並依收件日期時間分別建子資料夾
                real_stats = oa.process_mailbox(
                    DummyFolder(mails),
                    rules,
                    store,
                    output_root,
                    logger,
                    dry_run=False,
                    days_back=14,
                )
                self.assertEqual(real_stats["saved_attachments"], 2)
                self.assertEqual(real_stats["skipped_attachments"], 1)
                self.assertTrue((output_root / "合宏展" / expected_now_sub / "A01.dwg").exists())
                self.assertTrue((output_root / "單井" / expected_earlier_sub / "A01.dwg").exists())

                # 再次執行：應全部因防重複機制被略過
                second_stats = oa.process_mailbox(
                    DummyFolder(mails),
                    rules,
                    store,
                    output_root,
                    logger,
                    dry_run=False,
                    days_back=14,
                )
                self.assertEqual(second_stats["saved_attachments"], 0)
                self.assertEqual(second_stats["skipped_checked"], 2)
            finally:
                store.close()

    def test_process_mailbox_whole_mail_attachment_name_rule(self) -> None:
        rules = [
            oa.ClassificationRule("合宏展", ("合宏展",), ("合宏展",), (), ("HHJ-",)),
        ]
        logger = logging.getLogger("test_archiver_att_rule")
        logger.handlers.clear()
        logger.addHandler(logging.NullHandler())

        now = datetime.now().replace(hour=12, minute=0, second=0, microsecond=0)
        expected_sub = now.strftime("%Y-%m-%d_%p%I%M")
        mails = [
            DummyMailItem(
                subject="(無主旨)",
                sender_name="外部寄件人",
                sender_email="someone@gmail.com",
                internet_id="<msg-att-1@example.com>",
                attachments=[
                    DummyAttachment("image001.png", 2048),  # 內嵌圖應被排除
                    DummyAttachment("HHJ-999.dwg", 30720),  # 命中附件包含
                    DummyAttachment("加工說明.pdf", 40960),  # 整封信連動一起進合宏展
                ],
                received_time=now,
            ),
        ]

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store = oa.StateStore(root / "state.db")
            try:
                stats = oa.process_mailbox(
                    DummyFolder(mails),
                    rules,
                    store,
                    root / "out",
                    logger,
                    dry_run=False,
                    days_back=14,
                )
                self.assertEqual(stats["saved_attachments"], 2)
                self.assertEqual(stats["skipped_attachments"], 1)
                self.assertTrue((root / "out" / "合宏展" / expected_sub / "HHJ-999.dwg").exists())
                self.assertTrue((root / "out" / "合宏展" / expected_sub / "加工說明.pdf").exists())
            finally:
                store.close()

    def test_process_mailbox_body_fallback_rule(self) -> None:
        rules = [
            oa.ClassificationRule("合宏展", ("合宏展",), (), (), (), ("案號:HHJ",)),
        ]
        logger = logging.getLogger("test_archiver_body_rule")
        logger.handlers.clear()
        logger.addHandler(logging.NullHandler())

        now = datetime.now().replace(hour=10, minute=5, second=0, microsecond=0)
        expected_sub = now.strftime("%Y-%m-%d_%p%I%M")
        mails = [
            DummyMailItem(
                subject="(無主旨)",
                sender_name="外部寄件人",
                sender_email="someone@gmail.com",
                internet_id="<msg-body-1@example.com>",
                attachments=[DummyAttachment("drawing.dwg", 20480)],
                received_time=now,
                body="請協助加工 案號:hhj 零件，謝謝。",
            ),
        ]

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store = oa.StateStore(root / "state.db")
            try:
                stats = oa.process_mailbox(
                    DummyFolder(mails),
                    rules,
                    store,
                    root / "out",
                    logger,
                    dry_run=False,
                    days_back=14,
                )
                self.assertEqual(stats["saved_attachments"], 1)
                self.assertTrue((root / "out" / "合宏展" / expected_sub / "drawing.dwg").exists())
            finally:
                store.close()

    def test_save_rules_markdown_roundtrip_and_state_store_helpers(self) -> None:
        rules = [
            oa.ClassificationRule("合宏展", ("合宏展",), ("潘金坤",), ("@hhj.com.tw",), ("HHJ",), ("案號",)),
            oa.ClassificationRule("單井", (), ("籃梅菁",), ("singlewell",), (), ()),
        ]
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            rules_path = root / "rules.md"
            oa.save_rules_markdown(rules_path, rules)
            loaded = oa.parse_rules_markdown(rules_path)
            self.assertEqual(loaded, rules)

            store = oa.StateStore(root / "state.db")
            try:
                store.mark_attachment_downloaded("m1", "1:a.dwg:100", root / "a.dwg", "合宏展")
                store.mark_message_checked("m1", "測試", "downloaded")
                history = store.list_downloaded_attachments()
                self.assertEqual(len(history), 1)
                self.assertEqual(history[0][1], "合宏展")

                store.clear_all()
                self.assertEqual(store.list_downloaded_attachments(), [])
                self.assertFalse(store.is_message_checked("m1"))
            finally:
                store.close()

    def test_build_and_save_email_html_record_in_subfolder(self) -> None:
        doc = oa.build_email_html_document(
            subject="合宏展 <測試> 主旨",
            sender_name="林先生",
            sender_email="lin@hhj.com.tw",
            received_dt=datetime(2026, 11, 27, 9, 10, 5),
            matched_reason="主旨包含 '合宏展'",
            attachment_names=["part1.dwg"],
            body_text="備用純文字",
            html_body="<html><body><p>你好，請看圖檔</p><script>alert(1)</script></body></html>",
            message_id="<abc123@mail.gmail.com>",
        )
        self.assertIn("合宏展 &lt;測試&gt; 主旨", doc)
        self.assertIn("lin@hhj.com.tw", doc)
        self.assertIn("你好，請看圖檔", doc)
        self.assertNotIn("alert(1)", doc)
        self.assertIn("https://mail.yahoo.com/n/search/keyword=", doc)
        self.assertIn("from:lin@hhj.com.tw", doc)
        self.assertIn("&lt;abc123@mail.gmail.com&gt;", doc)

        url_exact = oa.build_yahoo_search_url("ming.tzee@gmail.com")
        self.assertEqual(
            url_exact,
            "https://mail.yahoo.com/n/search/keyword=ming.tzee%2540gmail.com?.src=ym",
        )

        q_no_subj = oa.build_yahoo_search_query(
            sender_email="ming.tzee@gmail.com",
            sender_name="明澤高建平",
            subject="(無主旨)",
            attachment_names=["A050-407A.dwg"],
        )
        self.assertEqual(q_no_subj, "from:ming.tzee@gmail.com A050-407A.dwg")

        rules = [oa.ClassificationRule("合宏展", ("合宏展",), (), (), (), ())]
        logger = logging.getLogger("test_archiver_html")
        logger.handlers.clear()
        logger.addHandler(logging.NullHandler())

        same_minute = datetime.now().replace(hour=9, minute=30, second=0, microsecond=0)
        expected_sub = same_minute.strftime("%Y-%m-%d_%p%I%M")
        mails = [
            DummyMailItem(
                subject="合宏展 第一封",
                sender_name="林先生",
                sender_email="lin@hhj.com.tw",
                internet_id="<html-1@example.com>",
                attachments=[DummyAttachment("p1.dwg", 10240)],
                received_time=same_minute,
                body="第一封純文字內文",
            ),
            DummyMailItem(
                subject="合宏展 第二封",
                sender_name="林先生",
                sender_email="lin@hhj.com.tw",
                internet_id="<html-2@example.com>",
                attachments=[DummyAttachment("p2.dwg", 10240)],
                received_time=same_minute,
                html_body="<html><body><b>第二封 HTML 內文</b></body></html>",
            ),
        ]

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store = oa.StateStore(root / "state.db")
            try:
                oa.process_mailbox(
                    DummyFolder(mails),
                    rules,
                    store,
                    root / "out",
                    logger,
                    dry_run=True,
                    days_back=14,
                    save_email_html=True,
                )
                self.assertFalse((root / "out" / "合宏展").exists())

                oa.process_mailbox(
                    DummyFolder(mails),
                    rules,
                    store,
                    root / "out",
                    logger,
                    dry_run=False,
                    days_back=14,
                    save_email_html=True,
                )
                sub_dir = root / "out" / "合宏展" / expected_sub
                html1 = sub_dir / oa.EMAIL_HTML_FILENAME
                html2 = sub_dir / "_信件內容_1.html"
                self.assertTrue(html1.exists())
                self.assertTrue(html2.exists())
                self.assertIn("第一封純文字內文", html1.read_text(encoding="utf-8"))
                self.assertIn("第二封 HTML 內文", html2.read_text(encoding="utf-8"))
            finally:
                store.close()

    def test_archive_report_grouping_and_datetime_filter(self) -> None:
        rows = [
            ("2026-11-27T10:01:52", "單井", r"d:\圖檔\CAD\單井\2026-11-20_PM0346\訂單1.pdf"),
            ("2026-11-27T10:01:51", "良俥", r"d:\圖檔\CAD\良俥\2026-11-23_AM0943\B.dwg"),
            ("2026-11-27T10:01:50", "良俥", r"d:\圖檔\CAD\良俥\2026-11-23_AM0943\A.dwg"),
            ("2026-11-27T10:01:49", "合宏展", r"d:\圖檔\CAD\合宏展\2026-11-25_AM1000\C.dwg"),
        ]
        records = oa.build_archive_report_records(rows)
        self.assertEqual(len(records), 4)
        self.assertEqual(records[0].received_dt, datetime(2026, 11, 20, 15, 46))
        self.assertEqual(records[1].received_dt, datetime(2026, 11, 23, 9, 43))

        # 依日期時間範圍篩選
        filtered_dt = oa.filter_archive_report_records(
            records,
            start_dt=datetime(2026, 11, 23, 9, 0),
            end_dt=datetime(2026, 11, 23, 12, 0),
        )
        self.assertEqual(len(filtered_dt), 2)
        self.assertTrue(all(r.vendor == "良俥" for r in filtered_dt))

        # 依廠商與關鍵字篩選
        filtered_kw = oa.filter_archive_report_records(records, vendor="良俥", keyword="B.dwg")
        self.assertEqual(len(filtered_kw), 1)
        self.assertEqual(filtered_kw[0].filename, "B.dwg")

        # 依廠商 - 日期批次分組（最新廠商與批次排前面）
        grouped = oa.group_report_by_vendor_date(records)
        self.assertEqual([v for v, _ in grouped], ["合宏展", "良俥", "單井"])
        self.assertEqual([r.filename for r in grouped[1][1][0][2]], ["A.dwg", "B.dwg"])

    def test_smart_numeric_datetime_search_windows(self) -> None:
        ref = datetime(2026, 11, 27, 10, 0)
        rows = [
            ("2026-11-27T10:00:00", "單井", r"d:\圖檔\CAD\單井\2026-10-22_PM0242\pm242.dwg"),
            ("2026-11-27T10:00:00", "單井", r"d:\圖檔\CAD\單井\2026-10-22_PM0236\pm236.dwg"),
            ("2026-11-27T10:00:00", "單井", r"d:\圖檔\CAD\單井\2026-10-22_AM0240\am240.dwg"),
            ("2026-11-27T10:00:00", "單井", r"d:\圖檔\CAD\單井\2026-10-22_PM0250\pm250.dwg"),
        ]
        records = oa.build_archive_report_records(rows)

        # 12 碼含 AM/PM 智慧比對：202610220240 應命中 02:40±5分 與 14:40±5分（pm242, pm236, am240），排除 pm250
        res12 = oa.parse_smart_datetime_windows("202610220240", tolerance_minutes=5, reference_dt=ref)
        self.assertTrue(res12.is_valid)
        hit12 = oa.filter_archive_report_records(records, time_windows=res12.windows)
        self.assertEqual({r.filename for r in hit12}, {"pm242.dwg", "pm236.dwg", "am240.dwg"})

        # 8 碼省略年 (12H 制)：10220240 結果應相同
        res8_ampm = oa.parse_smart_datetime_windows("10220240", tolerance_minutes=5, reference_dt=ref)
        self.assertTrue(res8_ampm.is_valid)
        hit8_ampm = oa.filter_archive_report_records(records, time_windows=res8_ampm.windows)
        self.assertEqual({r.filename for r in hit8_ampm}, {"pm242.dwg", "pm236.dwg", "am240.dwg"})

        # 8 碼省略年 (24H 制)：10221440 只命中 PM 14:40±5分（pm242, pm236），不命中 AM 02:40
        res8_24h = oa.parse_smart_datetime_windows("10221440", tolerance_minutes=5, reference_dt=ref)
        self.assertTrue(res8_24h.is_valid)
        hit8_24h = oa.filter_archive_report_records(records, time_windows=res8_24h.windows)
        self.assertEqual({r.filename for r in hit8_24h}, {"pm242.dwg", "pm236.dwg"})

        # 8 碼整日 YYYYMMDD 與 4 碼 MMDD：20261022 / 1022 命中全天 4 筆
        res_day = oa.parse_smart_datetime_windows("20261022", reference_dt=ref)
        self.assertTrue(res_day.is_valid)
        self.assertEqual(len(oa.filter_archive_report_records(records, time_windows=res_day.windows)), 4)

        res_mmdd = oa.parse_smart_datetime_windows("1022", reference_dt=ref)
        self.assertTrue(res_mmdd.is_valid)
        self.assertEqual(len(oa.filter_archive_report_records(records, time_windows=res_mmdd.windows)), 4)

        # 未輸入完的數字應標為 is_valid=False 且不崩潰
        res_partial = oa.parse_smart_datetime_windows("2026102", reference_dt=ref)
        self.assertFalse(res_partial.is_valid)

    def test_unified_report_query_mixed_keywords_and_datetime(self) -> None:
        ref = datetime(2026, 11, 27, 10, 0)
        rows = [
            ("2026-11-27T10:00:00", "單井", r"d:\圖檔\CAD\單井\2026-10-22_PM0242\訂單-4070.pdf"),
            ("2026-11-27T10:00:00", "合宏展", r"d:\圖檔\CAD\合宏展\2026-10-22_PM0241\HHJ-101.dwg"),
            ("2026-11-27T10:00:00", "單井", r"d:\圖檔\CAD\單井\2026-10-23_AM0900\其他.dwg"),
        ]
        records = oa.build_archive_report_records(rows)

        # 混合搜尋：關鍵字 + 省略年 12H 日期時間
        q1 = oa.parse_unified_report_query("單井 10220240", reference_dt=ref)
        self.assertEqual(q1.keywords, ("單井",))
        self.assertTrue(q1.has_datetime_filter)
        hit1 = oa.filter_archive_report_records(records, keywords=q1.keywords, time_windows=q1.time_windows)
        self.assertEqual([r.filename for r in hit1], ["訂單-4070.pdf"])

        # 純數字料號 (4070 非合法月日)：應自動判定為關鍵字搜尋
        q2 = oa.parse_unified_report_query("4070", reference_dt=ref)
        self.assertFalse(q2.has_datetime_filter)
        self.assertEqual(q2.keywords, ("4070",))
        hit2 = oa.filter_archive_report_records(records, keywords=q2.keywords, time_windows=q2.time_windows or None)
        self.assertEqual([r.filename for r in hit2], ["訂單-4070.pdf"])

        # 帶分隔符的日期時間 '2026-10-22 14:40'
        q3 = oa.parse_unified_report_query("2026-10-22 14:40", reference_dt=ref)
        self.assertEqual(q3.keywords, ())
        self.assertTrue(q3.has_datetime_filter)
        hit3 = oa.filter_archive_report_records(records, keywords=q3.keywords, time_windows=q3.time_windows)
        self.assertEqual({r.filename for r in hit3}, {"訂單-4070.pdf", "HHJ-101.dwg"})

    def test_v12_portable_config_rules_and_scheduler_command(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            app_dir = root / "tool"
            app_dir.mkdir(parents=True, exist_ok=True)

            # 全新環境預設輸出目錄應為 <BASE_DIR>\歸檔圖檔
            default_out = oa.get_default_output_root(app_dir)
            self.assertEqual(default_out, app_dir / "歸檔圖檔")

            # 原生開發 / 既有 d:\圖檔\CAD\outlook_archiver 環境應維持輸出至 d:\圖檔\CAD
            legacy_app_dir = Path(r"d:\圖檔\CAD\outlook_archiver")
            if legacy_app_dir.exists():
                self.assertEqual(oa.get_default_output_root(legacy_app_dir), Path(r"d:\圖檔\CAD"))

            # config.json 讀寫與損毀容錯
            cfg_path = app_dir / "config.json"
            cfg_init = oa.load_app_config(cfg_path, base_dir=app_dir)
            self.assertEqual(cfg_init.output_root_dir, str(app_dir / "歸檔圖檔"))

            custom_cfg = oa.AppConfig(
                output_root_dir=str(root / "MyCAD"),
                days_back=14,
                target_account_email="colleague@example.com",
                target_folder_name="",
                auto_schedule_enabled=True,
                auto_schedule_interval_minutes=15,
                auto_schedule_run_on_startup=False,
            )
            oa.save_app_config(custom_cfg, cfg_path)
            reloaded = oa.load_app_config(cfg_path, base_dir=app_dir)
            self.assertEqual(reloaded, custom_cfg)

            # 舊版 config.json（不含 auto_schedule_* 欄位）應自動補齊預設值
            cfg_path.write_text(
                '{"output_root_dir": "D:\\\\CAD", "days_back": 7, "target_account_email": ""}',
                encoding="utf-8",
            )
            legacy_loaded = oa.load_app_config(cfg_path, base_dir=app_dir)
            self.assertTrue(legacy_loaded.auto_schedule_enabled)
            self.assertEqual(legacy_loaded.auto_schedule_interval_minutes, 30)
            self.assertTrue(legacy_loaded.auto_schedule_run_on_startup)

            cfg_path.write_text("{broken json", encoding="utf-8")
            fallback = oa.load_app_config(cfg_path, base_dir=app_dir)
            self.assertEqual(fallback.output_root_dir, str(app_dir / "歸檔圖檔"))

            # ensure_rules_file 僅於檔案不存在時建立範本，不覆蓋既有規則
            rules_path = app_dir / "rules.md"
            self.assertTrue(oa.ensure_rules_file(rules_path))
            self.assertTrue(rules_path.exists())
            parsed_starter = oa.parse_rules_markdown(rules_path)
            self.assertEqual(len(parsed_starter), 1)
            self.assertEqual(parsed_starter[0].folder_name, "範例客戶A")

            rules_path.write_text("# 自訂規則\n", encoding="utf-8")
            self.assertFalse(oa.ensure_rules_file(rules_path))
            self.assertEqual(rules_path.read_text(encoding="utf-8"), "# 自訂規則\n")

            # build_scheduler_command：EXE 與直譯模式（預設為開機登入啟動 --minimized，保留 --auto 相容）
            fake_exe = str(app_dir / "OutlookArchiver_V1.4.0.exe")
            exe_cmd, exe_args, exe_cwd = oa.build_scheduler_command(
                base_dir=app_dir, is_frozen=True, executable_path=fake_exe
            )
            self.assertEqual(Path(exe_cmd), Path(fake_exe).resolve())
            self.assertEqual(exe_args, "--minimized")
            self.assertEqual(Path(exe_cwd), Path(fake_exe).resolve().parent)

            _exe2, exe_auto_args, _cwd2 = oa.build_scheduler_command(
                base_dir=app_dir, is_frozen=True, executable_path=fake_exe, mode="auto"
            )
            self.assertEqual(exe_auto_args, "--auto")

            py_cmd, py_args, py_cwd = oa.build_scheduler_command(
                base_dir=app_dir, is_frozen=False, executable_path=r"C:\Python313\python.exe"
            )
            self.assertTrue(py_cmd.endswith("python.exe") or py_cmd.endswith("pythonw.exe"))
            self.assertIn("-X utf8", py_args)
            self.assertIn("outlook_archiver_gui.py", py_args)
            self.assertIn("--minimized", py_args)
            self.assertEqual(Path(py_cwd), app_dir)

    def test_integrity_audit_repair_missing_and_modified_original_backup(self) -> None:
        import sqlite3

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db_path = root / "state.db"

            # 模擬舊版沒有 file_size / sha256 欄位的資料庫，驗證自動 ALTER TABLE 與指紋回填
            legacy_file = root / "合宏展" / "2026-12-01_AM0900" / "legacy.dwg"
            legacy_file.parent.mkdir(parents=True, exist_ok=True)
            legacy_file.write_bytes(b"legacy-v1-content")

            raw_conn = sqlite3.connect(db_path)
            with raw_conn:
                raw_conn.execute(
                    """
                    CREATE TABLE processed_attachments (
                        message_key TEXT NOT NULL,
                        attachment_key TEXT NOT NULL,
                        saved_path TEXT NOT NULL,
                        target_folder TEXT NOT NULL,
                        processed_at TEXT NOT NULL,
                        PRIMARY KEY (message_key, attachment_key)
                    )
                    """
                )
                raw_conn.execute(
                    """
                    INSERT INTO processed_attachments
                        (message_key, attachment_key, saved_path, target_folder, processed_at)
                    VALUES ('<legacy-msg>', '1:legacy.dwg:5000', ?, '合宏展', '2026-12-01T09:00:00')
                    """,
                    (str(legacy_file),),
                )
            raw_conn.close()

            store = oa.StateStore(db_path)
            logger = logging.getLogger("test_integrity")
            logger.handlers.clear()
            logger.addHandler(logging.NullHandler())

            try:
                # 首次稽核應自動回填舊檔指紋，無缺檔或變更
                audit0 = oa.inspect_archived_files(store)
                self.assertEqual(audit0.total_records, 1)
                self.assertEqual(audit0.backfilled_count, 1)
                self.assertEqual(audit0.missing_count, 0)
                self.assertEqual(audit0.modified_count, 0)

                # 再透過 process_mailbox 下載兩筆新圖檔並記錄指紋
                rules = [oa.ClassificationRule("合宏展", ("合宏展",), (), (), (), ())]
                mail = DummyMailItem(
                    subject="合宏展 測試圖檔",
                    sender_name="王先生",
                    sender_email="wang@hhj.com.tw",
                    internet_id="<msg-repair@example.com>",
                    attachments=[
                        DummyAttachment("A01.dwg", 12000, payload=b"original-A01-cad-bytes"),
                        DummyAttachment("B02.dwg", 15000, payload=b"original-B02-cad-bytes"),
                    ],
                    received_time=datetime.now().replace(hour=10, minute=15, second=0, microsecond=0),
                )
                folder = DummyFolder([mail])
                oa.process_mailbox(
                    folder=folder,
                    rules=rules,
                    state_store=store,
                    output_root=root,
                    logger=logger,
                    days_back=7,
                    use_datetime_subfolder=True,
                    save_email_html=False,
                )

                tracked = {Path(r.saved_path).name: r for r in store.list_tracked_attachments()}
                path_a = Path(tracked["A01.dwg"].saved_path)
                path_b = Path(tracked["B02.dwg"].saved_path)
                self.assertIsNotNone(tracked["A01.dwg"].sha256)
                self.assertIsNotNone(tracked["B02.dwg"].sha256)

                # 模擬手動刪除 A01.dwg，並手動編輯 B02.dwg
                path_a.unlink()
                path_b.write_bytes(b"edited-by-user-B02-cad-bytes")

                audit1 = oa.inspect_archived_files(store)
                self.assertEqual(audit1.missing_count, 1)
                self.assertEqual(audit1.modified_count, 1)
                self.assertEqual(audit1.ok_count, 1)  # legacy.dwg 仍完好

                # 執行補齊：A01.dwg 應還原至原路徑；B02.dwg 保留修改版並另存 B02_原始檔.dwg
                repair_stats = oa.repair_archived_files(
                    folder=folder,
                    state_store=store,
                    issues=list(audit1.issues),
                    logger=logger,
                )
                self.assertEqual(repair_stats["restored_missing"], 1)
                self.assertEqual(repair_stats["saved_original_backups"], 1)
                self.assertEqual(repair_stats["not_found"], 0)
                self.assertEqual(repair_stats["errors"], 0)

                self.assertTrue(path_a.exists())
                self.assertEqual(path_a.read_bytes(), b"original-A01-cad-bytes")
                self.assertEqual(path_b.read_bytes(), b"edited-by-user-B02-cad-bytes")
                backup_b = path_b.parent / "B02_原始檔.dwg"
                self.assertTrue(backup_b.exists())
                self.assertEqual(backup_b.read_bytes(), b"original-B02-cad-bytes")

                # 補齊後應寫入資料庫與報表清單（包含 B02_原始檔.dwg）
                report_filenames = {Path(row[2]).name for row in store.list_downloaded_attachments()}
                self.assertIn("B02_原始檔.dwg", report_filenames)

                # 補齊後再次檢查：A01 與 B02_原始檔 正常，B02 標記為已有原始備份（不再重複存檔）
                audit2 = oa.inspect_archived_files(store)
                self.assertEqual(audit2.missing_count, 0)
                self.assertEqual(audit2.modified_count, 0)
                self.assertEqual(audit2.backed_up_count, 1)
                self.assertEqual(audit2.ok_count, 3)

                repeat_stats = oa.repair_archived_files(
                    folder=folder,
                    state_store=store,
                    issues=list(audit2.issues),
                    logger=logger,
                )
                self.assertEqual(repeat_stats["saved_original_backups"], 0)
                self.assertEqual(repeat_stats["skipped_existing_backup"], 1)

                # 若使用者刪除 B02_原始檔.dwg，應可再偵測缺檔並精準補回原路徑而不產生 _1 重複檔
                backup_b.unlink()
                audit3 = oa.inspect_archived_files(store)
                self.assertEqual(audit3.missing_count, 1)
                self.assertEqual(audit3.modified_count, 1)
                restore_backup_stats = oa.repair_archived_files(
                    folder=folder,
                    state_store=store,
                    issues=list(audit3.issues),
                    logger=logger,
                )
                self.assertEqual(restore_backup_stats["restored_missing"], 1)
                self.assertEqual(restore_backup_stats["saved_original_backups"], 0)
                self.assertEqual(restore_backup_stats["skipped_existing_backup"], 1)
                self.assertTrue(backup_b.exists())
                self.assertFalse((path_b.parent / "B02_原始檔_1.dwg").exists())
            finally:
                store.close()

    def test_daily_log_rotation_retention_and_source_tags(self) -> None:
        from datetime import date

        with tempfile.TemporaryDirectory() as tmp:
            log_dir = Path(tmp) / "logs"
            log_dir.mkdir(parents=True, exist_ok=True)
            ref_today = date(2026, 12, 2)

            # 建立連續 20 天的日誌，應僅保留最近 15 天（2026-11-18 ~ 2026-12-02）
            for offset in range(20):
                day = ref_today - timedelta(days=offset)
                (log_dir / f"archiver_{day.strftime('%Y-%m-%d')}.log").write_text(
                    f"day-{day}\n", encoding="utf-8"
                )

            removed = oa.cleanup_old_logs(log_dir, retention_days=15, today=ref_today)
            self.assertEqual(len(removed), 5)
            remaining = sorted(p.name for p in log_dir.glob("archiver_*.log"))
            self.assertEqual(len(remaining), 15)
            self.assertEqual(remaining[0], "archiver_2026-11-18.log")
            self.assertEqual(remaining[-1], "archiver_2026-12-02.log")

            # get_latest_log_path 測試：若今天尚未產生則回傳最新歷史日誌
            today_real = oa.get_daily_log_path(log_dir)
            if today_real.exists():
                self.assertEqual(oa.get_latest_log_path(log_dir), today_real)
                today_real.unlink()
            latest = oa.get_latest_log_path(log_dir)
            self.assertIsNotNone(latest)
            assert latest is not None
            expected_fallback = sorted(p.name for p in log_dir.glob("archiver_*.log"))[-1]
            self.assertEqual(latest.name, expected_fallback)

            # DailyLogFileHandler + 執行來源標籤測試
            orig_log_dir = oa.LOG_DIR
            oa.LOG_DIR = log_dir
            try:
                logger_sched = oa.setup_logging(source="schedule")
                logger_sched.info("測試排程紀錄")
                logger_man = oa.setup_logging(source="manual_gui")
                logger_man.info("測試手動紀錄")
                logger_rep = oa.setup_logging(source="manual_repair")
                logger_rep.info("測試補檔紀錄")
                for h in list(logger_rep.handlers):
                    h.close()
                logger_rep.handlers.clear()
                logger_rep.filters.clear()
            finally:
                oa.LOG_DIR = orig_log_dir

            today_file = oa.get_daily_log_path(log_dir)
            self.assertTrue(today_file.exists())
            content = today_file.read_text(encoding="utf-8")
            self.assertIn("[INFO] [排程自動] 測試排程紀錄", content)
            self.assertIn("[INFO] [手動執行] 測試手動紀錄", content)
            self.assertIn("[INFO] [手動補檔] 測試補檔紀錄", content)

            # build_arg_parser 與 build_scheduler_command 測試
            args_auto = oa.build_arg_parser().parse_args(["--auto"])
            self.assertTrue(args_auto.auto)
            self.assertIsNone(args_auto.source)
            args_sched = oa.build_arg_parser().parse_args(["--source", "schedule"])
            self.assertEqual(args_sched.source, "schedule")

            _py, py_args_startup, _cwd = oa.build_scheduler_command(
                base_dir=Path(tmp), is_frozen=False, executable_path=r"C:\Python313\python.exe"
            )
            self.assertIn("--minimized", py_args_startup)
            _py2, py_args_auto, _cwd2 = oa.build_scheduler_command(
                base_dir=Path(tmp),
                is_frozen=False,
                executable_path=r"C:\Python313\python.exe",
                mode="auto",
            )
            self.assertIn("--source schedule", py_args_auto)

    def test_list_downloaded_attachments_returns_all_without_truncation_by_default(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store = oa.StateStore(root / "state.db")
            try:
                total = 5055
                with store._conn:
                    store._conn.executemany(
                        """
                        INSERT INTO processed_attachments
                            (message_key, attachment_key, saved_path, target_folder, processed_at)
                        VALUES (?, ?, ?, ?, ?)
                        """,
                        [
                            (
                                f"m{i}",
                                f"1:file_{i}.dwg:100",
                                str(root / "合宏展" / "2026-11-26_AM0938" / f"file_{i}.dwg"),
                                "合宏展",
                                f"2026-11-27T10:{i // 60:02d}:{i % 60:02d}",
                            )
                            for i in range(total)
                        ],
                    )
                all_rows = store.list_downloaded_attachments()
                self.assertEqual(len(all_rows), total)
                limited_rows = store.list_downloaded_attachments(limit=500)
                self.assertEqual(len(limited_rows), 500)
            finally:
                store.close()

    def test_execution_lock_prevents_concurrent_runs_and_skips_auto_schedule(self) -> None:
        import subprocess
        import sys

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            db_path = root / "state.db"
            lock_path = oa.get_execution_lock_path(db_path)

            first_lock = oa.ExecutionLock(lock_path=lock_path, owner_label="手動執行")
            second_lock = oa.ExecutionLock(lock_path=lock_path, owner_label="排程自動")

            first_lock.acquire()
            try:
                busy, holder = oa.ExecutionLock.is_busy(lock_path)
                self.assertTrue(busy)
                self.assertIn("手動執行", holder)

                with self.assertRaises(oa.ExecutionLockBusyError) as ctx:
                    second_lock.acquire()
                self.assertIn("手動執行", ctx.exception.holder_desc)

                # 跨行程測試：子行程嘗試取得鎖應被阻擋
                probe_code = (
                    "import sys; sys.path.insert(0, r'"
                    + str(Path(__file__).resolve().parent)
                    + "'); import outlook_archiver as oa; from pathlib import Path; "
                    + f"lk = oa.ExecutionLock(Path(r'{lock_path}'), owner_label='子行程'); "
                    + "print('BUSY' if not lk.try_acquire() else 'ACQUIRED')"
                )
                sub_res = subprocess.run(
                    [sys.executable, "-c", probe_code],
                    capture_output=True,
                    text=True,
                    check=True,
                )
                self.assertEqual(sub_res.stdout.strip(), "BUSY")

                # main(--auto) 遇到執行鎖被佔用時應安全略過並回傳 0
                orig_state_db = oa.STATE_DB_PATH
                orig_log_dir = oa.LOG_DIR
                oa.STATE_DB_PATH = db_path
                oa.LOG_DIR = root / "logs"
                try:
                    rc_auto = oa.main(["--auto"])
                    self.assertEqual(rc_auto, 0)
                    rc_manual = oa.main([])
                    self.assertEqual(rc_manual, 1)
                finally:
                    oa.STATE_DB_PATH = orig_state_db
                    oa.LOG_DIR = orig_log_dir
                    logger = oa.logging.getLogger("outlook_archiver")
                    for h in list(logger.handlers):
                        h.close()
                    logger.handlers.clear()
                    logger.filters.clear()
            finally:
                first_lock.release()

            self.assertFalse(first_lock.meta_path.exists())
            busy_after, _ = oa.ExecutionLock.is_busy(lock_path)
            self.assertFalse(busy_after)

    def test_inspect_archived_files_filters_by_target_folders(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            store = oa.StateStore(root / "state.db")
            try:
                p_hhj = root / "合宏展" / "2026-12-01_AM0900" / "A.dwg"
                p_sw = root / "單井" / "2026-12-01_AM0900" / "B.dwg"
                p_hhj.parent.mkdir(parents=True, exist_ok=True)
                p_hhj.write_bytes(b"hhj-ok")
                # 故意讓單井 B.dwg 缺檔，另外再加一筆合宏展缺檔
                p_hhj_missing = root / "合宏展" / "2026-12-01_AM0901" / "A_miss.dwg"

                store.mark_attachment_downloaded(
                    "m1", "1:A.dwg:6", p_hhj, "合宏展",
                    file_size=6, sha256=oa.compute_file_sha256(p_hhj),
                )
                store.mark_attachment_downloaded(
                    "m2", "1:A_miss.dwg:10", p_hhj_missing, "合宏展",
                    file_size=10, sha256="deadbeef",
                )
                store.mark_attachment_downloaded(
                    "m3", "1:B.dwg:12", p_sw, "單井",
                    file_size=12, sha256="cafebabe",
                )

                self.assertEqual(set(store.list_tracked_folders()), {"合宏展", "單井"})

                # 僅掃描「單井」：總筆數應為 1 且僅回報 B.dwg 缺檔
                res_sw = oa.inspect_archived_files(store, target_folders=["單井"])
                self.assertEqual(res_sw.total_records, 1)
                self.assertEqual(res_sw.missing_count, 1)
                self.assertEqual([i.target_folder for i in res_sw.issues], ["單井"])

                # 傳入空清單：回傳 0 筆
                res_empty = oa.inspect_archived_files(store, target_folders=[])
                self.assertEqual(res_empty.total_records, 0)
                self.assertEqual(res_empty.issues, ())

                # target_folders=None：掃描全部 3 筆，2 筆缺檔
                res_all = oa.inspect_archived_files(store, target_folders=None)
                self.assertEqual(res_all.total_records, 3)
                self.assertEqual(res_all.missing_count, 2)
            finally:
                store.close()


if __name__ == "__main__":
    unittest.main()
