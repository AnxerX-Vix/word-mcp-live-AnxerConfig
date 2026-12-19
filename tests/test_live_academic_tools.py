import asyncio
import json
import unittest
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from word_document_server.tools import live_tools


class _FieldsList(list):
    def Update(self):
        pass


def _make_para(text="", style_name="Normal", fields=None):
    p = MagicMock()
    p.Range.Text = text
    p.Range.Start = 10
    p.Range.End = 10 + len(text) + 1
    p.Range.Fields = _FieldsList(fields or [])
    p.Style.NameLocal = style_name
    p.Format = SimpleNamespace(
        Alignment=0, SpaceBefore=0, SpaceAfter=0,
        KeepWithNext=False, LineSpacingRule=0, LineSpacing=12.0,
    )
    p.Range.Font = SimpleNamespace(Name="Calibri", Size=11, Bold=False, Italic=False)
    p.Previous.return_value = None
    p.Next.return_value = None
    return p


class _CaptionLabels(list):
    def Add(self, name):
        self.append(SimpleNamespace(Name=name))


def _call_tool(coro):
    """Run async live tool and parse JSON from return value or FastMCP ToolError."""
    try:
        return json.loads(asyncio.run(coro))
    except Exception as exc:
        if type(exc).__name__ == "ToolError":
            return json.loads(str(exc))
        raise


class TestLiveAcademicTools(unittest.TestCase):
    def _mock_com(self):
        app = MagicMock()
        doc = MagicMock()
        doc.Name = "skripsi.docx"
        app.CaptionLabels = _CaptionLabels([SimpleNamespace(Name="Figure"), SimpleNamespace(Name="Table")])
        app.CaptionLabels.Add = MagicMock(side_effect=lambda n: app.CaptionLabels.append(SimpleNamespace(Name=n))) if False else app.CaptionLabels.Add
        doc.Fields.Count = 3
        return app, doc

    def test_insert_caption_table_mid_document(self):
        app, doc = self._mock_com()
        tbl = MagicMock()
        tbl.Range.Start = 20
        tbl.Range.End = 50
        prev_p = _make_para("BAB II", style_name="Heading 1")
        prev_p.Range.End = 20
        cap_p = _make_para("", style_name="Normal")
        cap_p.Previous.return_value = prev_p

        pre_rng = MagicMock()
        pre_rng.Paragraphs.return_value = prev_p

        def _insert_after():
            tbl.Range.Start = 21

        pre_rng.InsertParagraphAfter.side_effect = _insert_after

        post_rng = MagicMock()
        post_rng.Paragraphs.return_value = cap_p

        def _doc_range(s, e):
            if (s, e) == (19, 19):
                return pre_rng
            if (s, e) == (20, 20):
                return post_rng
            return MagicMock()

        doc.Range.side_effect = _doc_range
        doc.Tables = MagicMock()
        doc.Tables.Count = 1
        doc.Tables.return_value = tbl

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = json.loads(asyncio.run(
                live_tools.word_live_insert_caption(label="Tabel", title="Data Uji", by_chapter=True)
            ))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(res["captions_inserted"], 1)
        self.assertIn("Tabel", [c.Name for c in app.CaptionLabels])
        pre_rng.InsertParagraphAfter.assert_called_once()
        cap_p.Range.Collapse.assert_called_once_with(1)
        self.assertEqual(prev_p.Style.NameLocal, "Heading 1")
        self.assertEqual(prev_p.Range.Text, "BAB II")
        self.assertEqual(cap_p.Format.Alignment, 0)  # left
        self.assertTrue(cap_p.Format.KeepWithNext)
        self.assertEqual(cap_p.Format.LineSpacingRule, 0)  # 1.0
        self.assertEqual(prev_p.Format.LineSpacingRule, 1)  # 1.5
        field_texts = [c.kwargs["Text"] for c in doc.Fields.Add.call_args_list]
        self.assertIn("STYLEREF 1 \\s", field_texts)
        self.assertIn("SEQ Tabel \\* ARABIC \\s 1", field_texts)

    def test_insert_caption_table_at_document_start(self):
        app, doc = self._mock_com()
        tbl = MagicMock()
        tbl.Range.Start = 0
        tbl.Range.End = 30
        row1 = MagicMock()
        tbl.Rows.return_value = row1
        cap_p = _make_para("", style_name="Normal")

        doc.Paragraphs.return_value = cap_p
        doc.Tables = MagicMock()
        doc.Tables.Count = 1
        doc.Tables.return_value = tbl

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = json.loads(asyncio.run(
                live_tools.word_live_insert_caption(label="Tabel", title="Awal", by_chapter=False)
            ))

        self.assertTrue(res.get("success"), res)
        tbl.Rows.assert_called_once_with(1)
        row1.Range.Select.assert_called_once()
        app.Selection.SplitTable.assert_called_once()
        doc.Paragraphs.assert_called_once_with(1)
        cap_p.Range.Collapse.assert_called_once_with(1)
        self.assertEqual(cap_p.Format.Alignment, 0)
        self.assertTrue(cap_p.Format.KeepWithNext)

    def test_insert_caption_figure_defaults_and_no_chapter_at_doc_end(self):
        app, doc = self._mock_com()
        shp = MagicMock()
        shp_p = _make_para("")
        shp_p.Next.return_value = None  # simulate last paragraph in document
        cap_p = _make_para("Gambar 1", style_name="Caption")
        dup_rng = MagicMock()
        dup_rng.Paragraphs.Count = 2
        dup_rng.Paragraphs.return_value = cap_p
        shp_p.Range.Duplicate = dup_rng
        cap_p.Next.return_value = None  # no paragraph after end of doc
        shp.Range.Paragraphs.return_value = shp_p

        doc.InlineShapes = MagicMock()
        doc.InlineShapes.Count = 1
        doc.InlineShapes.return_value = shp

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = json.loads(asyncio.run(
                live_tools.word_live_insert_caption(label="Gambar", by_chapter=False)
            ))

        self.assertTrue(res.get("success"), res)
        shp_p.Next.assert_not_called()
        dup_rng.InsertParagraphAfter.assert_called_once()
        dup_rng.Paragraphs.assert_called_once_with(2)
        cap_p.Range.Collapse.assert_called_once_with(1)
        self.assertEqual(cap_p.Format.Alignment, 1)  # center
        self.assertFalse(cap_p.Format.KeepWithNext)
        self.assertEqual(cap_p.Format.LineSpacingRule, 0)  # 1.0
        field_texts = [c.kwargs["Text"] for c in doc.Fields.Add.call_args_list]
        self.assertEqual(field_texts, ["SEQ Gambar \\* ARABIC"])

    def test_update_fields_stories_tocs_tofs(self):
        app, doc = self._mock_com()
        story2 = MagicMock()
        story2.ShapeRange.Count = 0
        story2.NextStoryRange = None
        story1 = MagicMock()
        story1.ShapeRange.Count = 1
        shp = MagicMock()
        shp.TextFrame.HasText = True
        story1.ShapeRange.__iter__.return_value = [shp]
        story1.NextStoryRange = story2
        doc.StoryRanges = [story1]
        doc.Shapes = []
        toc = MagicMock()
        tof = MagicMock()
        doc.TablesOfContents = [toc]
        doc.TablesOfFigures = [tof]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = json.loads(asyncio.run(live_tools.word_live_update_fields()))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(res["stories_updated"], 2)
        self.assertEqual(res["toc_updated"], 1)
        self.assertEqual(res["tof_updated"], 1)
        doc.Fields.Update.assert_called_once()
        shp.TextFrame.TextRange.Fields.Update.assert_called_once()
        toc.Update.assert_called_once()
        tof.Update.assert_called_once()

    def test_list_cross_reference_indonesian_and_custom_labels(self):
        app, doc = self._mock_com()
        app.CaptionLabels.append(SimpleNamespace(Name="Lampiran"))
        doc.Paragraphs = [
            _make_para("Gambar 2.1 Arsitektur\r"),
            _make_para("Tabel 2.1 Hasil\r"),
            _make_para("Lampiran 1 Kode\r"),
        ]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_fig = json.loads(asyncio.run(live_tools.word_live_list_cross_reference_items(ref_type="figure")))
            r_tbl = json.loads(asyncio.run(live_tools.word_live_list_cross_reference_items(ref_type="table")))
            r_cus = json.loads(asyncio.run(live_tools.word_live_list_cross_reference_items(ref_type="Lampiran")))

        self.assertEqual(r_fig["count"], 1)
        self.assertEqual(r_tbl["count"], 1)
        self.assertEqual(r_cus["count"], 1)

    def test_insert_toc_modes(self):
        app, doc = self._mock_com()
        doc.TablesOfContents.Count = 1
        doc.TablesOfFigures.Count = 2

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_toc = json.loads(asyncio.run(live_tools.word_live_insert_toc(toc_type="toc")))
            r_fig = json.loads(asyncio.run(live_tools.word_live_insert_toc(toc_type="figures")))
            r_tbl = json.loads(asyncio.run(live_tools.word_live_insert_toc(toc_type="tables")))

        self.assertTrue(r_toc["success"])
        self.assertEqual(r_fig["caption_label"], "Gambar")
        self.assertEqual(r_tbl["caption_label"], "Tabel")
        doc.TablesOfContents.Add.assert_called_once()
        self.assertEqual(doc.TablesOfFigures.Add.call_count, 2)

    def test_insert_caption_manual_chapter_and_start_number(self):
        app, doc = self._mock_com()
        shp = MagicMock()
        shp_p = _make_para("")
        cap_p = _make_para("", style_name="Normal")
        dup_rng = MagicMock()
        dup_rng.Paragraphs.Count = 2
        dup_rng.Paragraphs.return_value = cap_p
        shp_p.Range.Duplicate = dup_rng
        shp.Range.Paragraphs.return_value = shp_p

        doc.InlineShapes = MagicMock()
        doc.InlineShapes.Count = 1
        doc.InlineShapes.return_value = shp

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r1 = json.loads(asyncio.run(live_tools.word_live_insert_caption(
                label="Gambar", chapter_number=2, start_number=1,
            )))
            r2 = json.loads(asyncio.run(live_tools.word_live_insert_caption(
                label="Gambar", by_chapter=False, start_number=5,
            )))

        self.assertTrue(r1.get("success"), r1)
        self.assertTrue(r2.get("success"), r2)
        field_texts = [c.kwargs["Text"] for c in doc.Fields.Add.call_args_list]
        self.assertEqual(field_texts, ["SEQ Gambar \\* ARABIC \\r 1", "SEQ Gambar \\* ARABIC \\r 5"])

    def test_manage_style_crud_builtin_and_numbering(self):
        app, doc = self._mock_com()

        def _make_style(name, builtin=False, stype=1):
            s = MagicMock()
            s.NameLocal = name
            s.BuiltIn = builtin
            s.Type = stype
            s.InUse = True
            s.Font = SimpleNamespace(Name="Calibri", Size=11.0, Bold=False, Italic=False, Underline=0, Color=0)
            s.ParagraphFormat = SimpleNamespace(
                Alignment=0, LineSpacingRule=0, LineSpacing=12.0,
                SpaceBefore=0.0, SpaceAfter=0.0, FirstLineIndent=0.0,
                LeftIndent=0.0, KeepWithNext=False, KeepTogether=False,
            )
            return s

        h1 = _make_style("Heading 1", builtin=True, stype=1)
        styles_dict = {"Heading 1": h1}

        def _get_style(name):
            if name not in styles_dict:
                raise KeyError(name)
            return styles_dict[name]

        def _add_style(Name, Type):
            s = _make_style(Name, builtin=False, stype=Type)
            styles_dict[Name] = s
            return s

        styles_obj = MagicMock()
        styles_obj.__iter__.side_effect = lambda: iter(styles_dict.values())
        styles_obj.side_effect = _get_style
        styles_obj.Add.side_effect = _add_style
        doc.Styles = styles_obj

        lv = MagicMock()
        lt = MagicMock()
        lt.ListLevels.return_value = lv
        doc.ListTemplates.Add.return_value = lt

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_list = json.loads(asyncio.run(live_tools.word_live_manage_style(action="list")))
            r_get = json.loads(asyncio.run(live_tools.word_live_manage_style(action="get", style_name="Heading 1")))
            r_create = json.loads(asyncio.run(live_tools.word_live_manage_style(
                action="create", style_name="BodySkripsi", style_type="paragraph",
                base_style="Normal", next_paragraph_style="BodySkripsi",
                font_name="Times New Roman", font_size=12, bold=False, italic=False,
                underline=True, color_rgb="#1F4E79", alignment="justify",
                line_spacing=18.0, line_spacing_rule="exact",
                space_before=0, space_after=6, first_line_indent=28.35, left_indent=0,
                keep_with_next=False, keep_together=True,
            )))
            r_upd = json.loads(asyncio.run(live_tools.word_live_manage_style(
                action="update", style_name="Heading 1", bold=True,
                enable_numbering=True, number_prefix="BAB ",
            )))
            r_del_builtin = json.loads(asyncio.run(live_tools.word_live_manage_style(
                action="delete", style_name="Heading 1",
            )))
            r_del_custom = json.loads(asyncio.run(live_tools.word_live_manage_style(
                action="delete", style_name="BodySkripsi",
            )))

        self.assertTrue(r_list["success"])
        self.assertEqual(r_list["count"], 1)
        self.assertTrue(r_get["success"])
        self.assertEqual(r_get["style"]["name"], "Heading 1")
        self.assertTrue(r_create["success"])
        body = styles_dict["BodySkripsi"]
        self.assertEqual(body.Font.Name, "Times New Roman")
        self.assertEqual(body.Font.Color, 0x1F + (0x4E << 8) + (0x79 << 16))
        self.assertEqual(body.ParagraphFormat.LineSpacingRule, 4)
        self.assertEqual(body.ParagraphFormat.LineSpacing, 18.0)
        self.assertEqual(body.ParagraphFormat.FirstLineIndent, 28.35)
        self.assertTrue(body.ParagraphFormat.KeepTogether)
        self.assertTrue(r_upd["success"])
        self.assertEqual(lv.NumberFormat, "BAB %1")
        h1.LinkToListTemplate.assert_called_once_with(ListTemplate=lt, ListLevelNumber=1)
        self.assertIn("error", r_del_builtin)
        self.assertTrue(r_del_custom["success"])
        body.Delete.assert_called_once()

    def test_replace_text_over_255_chars_and_story_ranges(self):
        app, doc = self._mock_com()
        doc.TrackRevisions = False

        long_find = "A" * 280
        long_repl = "B" * 300

        def _make_story(text, story_type=2):
            rng = MagicMock()
            rng.Text = text
            rng.Start = 0
            rng.End = len(text)
            rng.StoryType = story_type
            rng.NextStoryRange = None
            rng.ShapeRange.Count = 0

            def _dup():
                d = MagicMock()
                d.Text = rng.Text
                d.Start = 0
                d.End = len(rng.Text)
                def _set_range(s, e):
                    d._s, d._e = s, e
                    d.Text = rng.Text[s:e]
                d.SetRange.side_effect = _set_range
                return d

            type(rng).Duplicate = property(lambda self: _dup())
            return rng

        body_story = _make_story(f"Intro {long_find} Outro", story_type=1)
        header_story = _make_story(f"Header {long_find}", story_type=7)
        textbox_rng = _make_story(f"Box {long_find}", story_type=5)
        shp = MagicMock()
        shp.TextFrame.HasText = True
        shp.TextFrame.TextRange = textbox_rng
        header_story.ShapeRange.Count = 1
        header_story.ShapeRange.__iter__.return_value = [shp]
        body_story.NextStoryRange = header_story

        doc.StoryRanges = [body_story]
        doc.Shapes = []

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = json.loads(asyncio.run(live_tools.word_live_replace_text(
                find_text=long_find, replace_text=long_repl, replace_all=True,
            )))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(res["replacements"], 3)

    def test_manage_images_list_resize_delete(self):
        app, doc = self._mock_com()
        ishp = MagicMock()
        ishp.Type = 3
        ishp.Width = 283.464567
        ishp.Height = 141.732283
        img_p = _make_para("")
        img_p.Next.return_value = _make_para("Gambar 1.1 Diagram", style_name="Caption")
        ishp.Range.Paragraphs.return_value = img_p

        fshp = MagicMock()
        fshp.Type = 13
        fshp.Width = 141.732283
        fshp.Height = 141.732283
        f_p = _make_para("Paragraf sekitar")
        fshp.Anchor.Paragraphs.return_value = f_p

        doc.InlineShapes = [ishp]
        doc.Shapes = [fshp]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_list = json.loads(asyncio.run(live_tools.word_live_manage_images(action="list")))
            r_resize = json.loads(asyncio.run(live_tools.word_live_manage_images(
                action="resize", image_index=1, width_cm=12.0, lock_aspect_ratio=True,
            )))
            r_del = json.loads(asyncio.run(live_tools.word_live_manage_images(
                action="delete", image_index=2,
            )))

        self.assertTrue(r_list["success"])
        self.assertEqual(r_list["count"], 2)
        self.assertTrue(r_list["images"][0]["has_caption"])
        self.assertFalse(r_list["images"][1]["has_caption"])
        self.assertAlmostEqual(r_list["images"][0]["width_cm"], 10.0, places=1)
        self.assertTrue(r_resize["success"])
        self.assertEqual(ishp.LockAspectRatio, -1)
        self.assertAlmostEqual(ishp.Width, 12.0 * (72.0 / 2.54), places=2)
        self.assertTrue(r_del["success"])
        fshp.Delete.assert_called_once()

    def test_manage_footnotes_crud(self):
        app, doc = self._mock_com()
        fn1 = MagicMock()
        fn1.Range.Text = "Catatan awal"
        fn1.Reference.Paragraphs.return_value = _make_para("Paragraf induk footnote")
        footnotes_list = [fn1]

        def _add_fn(Range):
            fn_new = MagicMock()
            fn_new.Range = SimpleNamespace(Text="", Collapse=MagicMock(), InsertAfter=MagicMock())
            footnotes_list.append(fn_new)
            return fn_new

        fn_col = MagicMock()
        type(fn_col).Count = property(lambda self: len(footnotes_list))
        fn_col.side_effect = lambda idx: footnotes_list[idx - 1]
        fn_col.Add.side_effect = _add_fn
        doc.Footnotes = fn_col
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 2
        doc.Content.Duplicate.Find.Execute.return_value = True

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_list = json.loads(asyncio.run(live_tools.word_live_manage_footnotes(action="list")))
            r_add = json.loads(asyncio.run(live_tools.word_live_manage_footnotes(
                action="add", text="Catatan baru", target_text="kata kunci",
            )))
            r_add_long = json.loads(asyncio.run(live_tools.word_live_manage_footnotes(
                action="add", text="X" * (live_tools._INSERT_CHUNK_SIZE + 50), target_text="kata kunci",
            )))
            r_upd = json.loads(asyncio.run(live_tools.word_live_manage_footnotes(
                action="update", footnote_index=1, text="Catatan revisi",
            )))
            r_del = json.loads(asyncio.run(live_tools.word_live_manage_footnotes(
                action="delete", footnote_index=1,
            )))

        self.assertEqual(r_list["count"], 1)
        self.assertEqual(r_list["footnotes"][0]["reference_paragraph"], "Paragraf induk footnote")
        self.assertTrue(r_add["success"])
        self.assertEqual(r_add["footnote_count"], 2)
        self.assertEqual(footnotes_list[1].Range.Text, "Catatan baru")
        self.assertTrue(r_add_long["success"])
        footnotes_list[2].Range.InsertAfter.assert_called_once_with("X" * 50)
        self.assertTrue(r_upd["success"])
        self.assertEqual(fn1.Range.Text, "Catatan revisi")
        self.assertTrue(r_del["success"])
        fn1.Delete.assert_called_once()

    def test_manage_hyperlinks_crud(self):
        app, doc = self._mock_com()
        hl1 = MagicMock(TextToDisplay="Repo", Address="https://example.com", SubAddress="", ScreenTip="")
        hl_list = [hl1]

        hl_col = MagicMock()
        type(hl_col).Count = property(lambda self: len(hl_list))
        hl_col.side_effect = lambda idx: hl_list[idx - 1]
        hl_col.Add.side_effect = lambda **kw: hl_list.append(MagicMock(**kw))
        doc.Hyperlinks = hl_col
        doc.Content.Duplicate.Find.Execute.return_value = True

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_list = json.loads(asyncio.run(live_tools.word_live_manage_hyperlinks(action="list")))
            r_add = json.loads(asyncio.run(live_tools.word_live_manage_hyperlinks(
                action="add", sub_address="Bab_2", target_text="lihat Bab 2",
            )))
            r_upd = json.loads(asyncio.run(live_tools.word_live_manage_hyperlinks(
                action="update", hyperlink_index=1, address="https://updated.example.com",
            )))
            r_del = json.loads(asyncio.run(live_tools.word_live_manage_hyperlinks(
                action="delete", hyperlink_index=1,
            )))

        self.assertEqual(r_list["count"], 1)
        self.assertTrue(r_add["success"])
        self.assertEqual(r_add["hyperlink_count"], 2)
        self.assertTrue(r_upd["success"])
        self.assertEqual(hl1.Address, "https://updated.example.com")
        self.assertTrue(r_del["success"])
        hl1.Delete.assert_called_once()

    def test_set_page_layout_multicolumn_per_section(self):
        from word_document_server.tools import live_layout_tools

        app, doc = self._mock_com()
        ps1 = MagicMock()
        ps1.TextColumns = SimpleNamespace(SetCount=MagicMock(), Spacing=0.0, LineBetween=False)
        ps2 = MagicMock()
        ps2.TextColumns = SimpleNamespace(SetCount=MagicMock(), Spacing=0.0, LineBetween=False)
        sections = [SimpleNamespace(PageSetup=ps1), SimpleNamespace(PageSetup=ps2)]

        sec_col = MagicMock()
        type(sec_col).Count = property(lambda self: len(sections))
        sec_col.side_effect = lambda idx: sections[idx - 1]
        doc.Sections = sec_col

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_ieee = json.loads(asyncio.run(live_layout_tools.word_live_set_page_layout(
                section_index=2, columns=2, line_between_columns=True,
            )))
            r_custom = json.loads(asyncio.run(live_layout_tools.word_live_set_page_layout(
                section_index=1, columns=3, column_spacing_inches=0.3, line_between_columns=False,
            )))
            r_bad = _call_tool(live_layout_tools.word_live_set_page_layout(columns=0))

        self.assertTrue(r_ieee.get("success"), r_ieee)
        self.assertEqual(r_ieee["section"], 2)
        ps2.TextColumns.SetCount.assert_called_once_with(2)
        self.assertAlmostEqual(ps2.TextColumns.Spacing, 0.25 * 72.0, places=2)
        self.assertTrue(ps2.TextColumns.LineBetween)
        self.assertTrue(r_custom.get("success"), r_custom)
        ps1.TextColumns.SetCount.assert_called_once_with(3)
        self.assertAlmostEqual(ps1.TextColumns.Spacing, 0.3 * 72.0, places=2)
        self.assertFalse(ps1.TextColumns.LineBetween)
        self.assertIn("error", r_bad)

    def test_mcp_live_only_profile_filter(self):
        import os
        from fastmcp import FastMCP
        import word_document_server.main as srv_main

        async def _list_names(mcp_inst):
            tools = await mcp_inst.list_tools()
            return [t.name for t in tools]

        orig_mcp = srv_main.mcp
        try:
            for val in ("true", "1", "YES"):
                test_mcp = FastMCP("test-live")
                srv_main.mcp = test_mcp
                with patch.dict(os.environ, {"MCP_LIVE_ONLY": val}):
                    srv_main.register_tools()
                names = asyncio.run(_list_names(test_mcp))
                self.assertEqual(len(names), 56, f"Expected 56 live tools for {val}, got {len(names)}")
                self.assertTrue(all(n.startswith("word_live_") or n == "word_screen_capture" for n in names))

            full_mcp = FastMCP("test-full")
            srv_main.mcp = full_mcp
            with patch.dict(os.environ, {"MCP_LIVE_ONLY": "false"}):
                srv_main.register_tools()
            full_names = asyncio.run(_list_names(full_mcp))
            self.assertEqual(len(full_names), 131)
        finally:
            srv_main.mcp = orig_mcp

    def test_get_paragraph_format_compact_and_table_info(self):
        from word_document_server.tools import live_read_tools

        app, doc = self._mock_com()

        def _make_fmt_para(raw_text, style="Normal", bold=False, row=None, col=None, in_tbl=False, tbl_start=None):
            p = MagicMock()
            p.Range.Text = raw_text
            p.Range.Start = 10
            p.Range.End = 10 + len(raw_text)
            p.Range.Style = style
            p.Range.Font.Name = "Times New Roman"
            p.Range.Font.Size = 12
            p.Range.Font.Bold = bold
            p.Range.Font.Italic = False
            p.Range.ListFormat.ListType = 0
            p.Range.HighlightColorIndex = 0
            p.Range.Information.side_effect = lambda code: in_tbl if code == 12 else False
            p.Format = SimpleNamespace(
                Alignment=0, SpaceBefore=0.0, SpaceAfter=0.0,
                LineSpacing=12.0, LineSpacingRule=0,
                PageBreakBefore=False, KeepWithNext=False, KeepTogether=False,
            )
            if row is not None and col is not None:
                p.Range.Cells.Count = 1
                p.Range.Cells.return_value = SimpleNamespace(RowIndex=row, ColumnIndex=col)
            else:
                p.Range.Cells.Count = 0
            if tbl_start is not None:
                p.Range.Tables.Count = 1
                p.Range.Tables.return_value = SimpleNamespace(Range=SimpleNamespace(Start=tbl_start))
            else:
                p.Range.Tables.Count = 0
            return p

        p1 = _make_fmt_para("Normal paragraph text that is longer than ten chars\r", style="Normal", bold=False)
        p2 = _make_fmt_para("Cell A1\r\u0007", style="Normal", bold=True, row=1, col=1, in_tbl=True, tbl_start=50)
        p3 = _make_fmt_para("\r\u0007", style="Normal", bold=False, row=None, col=None, in_tbl=True, tbl_start=50)

        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 3
        doc.Paragraphs.side_effect = lambda idx: SimpleNamespace(Range=SimpleNamespace(Start=idx, End=idx))
        doc.Tables = MagicMock()
        doc.Tables.Count = 1
        doc.Tables.return_value = SimpleNamespace(Range=SimpleNamespace(Start=50))
        doc.Range.side_effect = lambda s, e: SimpleNamespace(Paragraphs=[p1, p2, p3][s - 1:e])

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_omit = json.loads(asyncio.run(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=3, omit_defaults=True, text_preview_chars=10,
            )))
            r_explicit = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=1,
                fields=["index", "style", "bold"], omit_defaults=True,
            ))
            r_alias_tbl = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=2, end_paragraph=2,
                fields=["index", "text"], include_table_info=True,
            ))

        self.assertTrue(r_omit.get("success"), r_omit)
        item1, item2, item3 = r_omit["paragraphs"]
        self.assertEqual(item1["text_preview"], "Normal par...")
        self.assertNotIn("style", item1)
        self.assertNotIn("bold", item1)
        self.assertNotIn("in_table", item1)
        # Auto-detected table cell via \u0007
        self.assertTrue(item2["in_table"])
        self.assertEqual(item2["table_index"], 1)
        self.assertEqual(item2["row"], 1)
        self.assertEqual(item2["col"], 1)
        self.assertNotIn("is_row_end_mark", item2)
        self.assertTrue(item3["is_row_end_mark"])
        # Explicit fields keeps style=="Normal" even with omit_defaults=True
        self.assertEqual(r_explicit["paragraphs"][0], {"index": 1, "style": "Normal", "bold": False})
        # "text" alias -> "text_preview" and include_table_info preserved when fields is set
        self.assertEqual(r_alias_tbl["paragraphs"][0], {
            "index": 2,
            "text_preview": "Cell A1",
            "in_table": True,
            "table_index": 1,
            "row": 1,
            "col": 1,
            "is_row_end_mark": False,
        })

    def test_get_page_text_boundary_flags_and_compact(self):
        from word_document_server.tools import live_read_tools

        app, doc = self._mock_com()
        doc.ComputeStatistics.return_value = 3
        doc.GoTo.side_effect = lambda What, Which, Count: SimpleNamespace(Start=100 if Count == 2 else 200)

        p1 = SimpleNamespace(Range=SimpleNamespace(Text="Spilled from prev\r", Start=80, End=120))
        p2 = SimpleNamespace(Range=SimpleNamespace(Text="Middle\r", Start=120, End=160))
        p3 = SimpleNamespace(Range=SimpleNamespace(Text="Spills to next\r", Start=160, End=230))

        before_paras = MagicMock()
        before_paras.Count = 1
        before_paras.Last.Range.Start = 50
        span_paras = MagicMock()
        span_paras.__iter__.side_effect = lambda: iter([p1, p2, p3])
        span_paras.return_value = p1

        doc.Range.side_effect = lambda s, e: SimpleNamespace(Paragraphs=before_paras if s == 0 else span_paras)

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_full = _call_tool(live_read_tools.word_live_get_page_text(page=2))
            r_compact = _call_tool(live_read_tools.word_live_get_page_text(
                page=2, fields=["index", "text", "continues_from_prev_page"], omit_defaults=True,
            ))

        self.assertTrue(r_full.get("success"), r_full)

        self.assertTrue(r_full["paragraphs"][0]["continues_from_prev_page"])
        self.assertFalse(r_full["paragraphs"][0]["continues_to_next_page"])
        self.assertFalse(r_full["paragraphs"][1]["continues_from_prev_page"])
        self.assertTrue(r_full["paragraphs"][2]["continues_to_next_page"])
        self.assertEqual(r_compact["paragraphs"][0], {
            "index": 2, "text": "Spilled from prev", "continues_from_prev_page": True,
        })

    def test_insert_paragraphs_1_based_and_before_forward_order(self):
        app, doc = self._mock_com()
        doc_paras = ["Intro\r", "Target\r"]

        def _make_target_para(idx1):
            start = sum(len(x) for x in doc_paras[:idx1 - 1])
            p = MagicMock()
            p.Range.Start = start
            p.Range.Text = doc_paras[idx1 - 1]
            return p

        doc.Paragraphs = MagicMock()
        type(doc.Paragraphs).Count = property(lambda self: len(doc_paras))
        doc.Paragraphs.side_effect = _make_target_para

        inserted_log = []

        def _range_factory(s, e):
            r = MagicMock()
            r._s = s

            def _ins_before():
                r._ins_idx = len(inserted_log)

            def _ins_after(txt):
                inserted_log.append(txt)
                p_rng.End = r._s + len(txt) + 1

            p_rng = MagicMock()
            p_rng.End = s + 1
            r.InsertParagraphBefore.side_effect = _ins_before
            r.InsertAfter.side_effect = _ins_after
            r.Paragraphs.return_value = SimpleNamespace(Range=p_rng)
            return r

        doc.Range.side_effect = _range_factory

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_1based = _call_tool(live_tools.word_live_insert_paragraphs(
                paragraphs=["First", "Second", "Third"],
                target_paragraph_index=2,
                position="before",
            ))
            r_oob = _call_tool(live_tools.word_live_insert_paragraphs(
                paragraphs=["Bad"], target_paragraph_index=0,
            ))
            r_0based = _call_tool(live_tools.word_live_insert_paragraphs(
                paragraphs=["Legacy"], target_paragraph_index=0, index_base=0, position="before",
            ))

        self.assertTrue(r_1based.get("success"), r_1based)
        self.assertEqual(inserted_log[:3], ["First", "Second", "Third"])
        self.assertIn("out of range (1-2)", r_oob["error"])
        self.assertTrue(r_0based.get("success"), r_0based)
        self.assertEqual(inserted_log[3], "Legacy")

    def test_apply_list_multilevel_bullet_and_structured_com_error(self):
        from word_document_server.core.word_com import describe_error_structured, format_error_json

        app, doc = self._mock_com()
        para = MagicMock()
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 2
        doc.Paragraphs.return_value = para
        bullet_lt = MagicMock()
        outline_lt = MagicMock()
        app.ListGalleries.side_effect = lambda idx: SimpleNamespace(
            ListTemplates=lambda _: outline_lt if idx == 3 else bullet_lt
        )

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = _call_tool(live_tools.word_live_apply_list(
                start_paragraph=1, end_paragraph=2, list_type="bullet", level=1,
            ))
            res_out = _call_tool(live_tools.word_live_apply_list(
                start_paragraph=1, end_paragraph=1, list_type="outline", level=2,
            ))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(para.Range.ListFormat.ApplyListTemplate.call_count, 2)
        first_call = para.Range.ListFormat.ApplyListTemplate.call_args_list[0].kwargs
        self.assertIs(first_call["ListTemplate"], bullet_lt)
        self.assertEqual(first_call["ApplyTo"], 0)
        self.assertEqual(first_call["DefaultListBehavior"], 2)
        self.assertEqual(para.Range.ListFormat.ListIndent.call_count, 2)
        self.assertTrue(res_out.get("success"), res_out)
        self.assertEqual(para.Range.ListFormat.ApplyListTemplateWithLevel.call_args.kwargs["ApplyLevel"], 3)

        class com_error(Exception):
            pass

        err = com_error(-2147352567, "Exception occurred.", (0, "Microsoft Word", "Value out of range", "", 0, -2146823680), None)
        structured = describe_error_structured(err, context="word_live_apply_list")
        self.assertEqual(structured["hresult"], "0x800a1200")
        self.assertEqual(structured["context"], "word_live_apply_list")
        self.assertIn("Value out of range", structured["error"])
        self.assertTrue(structured["suggestion"])
        parsed = json.loads(format_error_json(err, context="word_live_apply_list"))
        self.assertEqual(parsed["hresult"], "0x800a1200")

    def test_format_text_batch_operations_and_screen_updating(self):
        app, doc = self._mock_com()
        app.ScreenUpdating = True
        doc.TrackRevisions = False

        p1 = _make_para("First para\r")
        p2 = _make_para("Second para\r")
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 2
        doc.Paragraphs.side_effect = lambda idx: p1 if idx == 1 else p2

        formatted_ranges = []

        def _make_rng(s=0, e=5):
            r = MagicMock()
            r.Start = s
            r.End = e
            r.Paragraphs = [p1]
            r.Font = SimpleNamespace(Bold=None, Italic=None, Underline=0, StrikeThrough=None, Name="", Size=0, Color=0)
            r.HighlightColorIndex = 0
            formatted_ranges.append(r)
            return r

        doc.Range.side_effect = lambda s, e: _make_rng(s, e)

        sr = MagicMock()
        sr.Start = 30
        sr.End = 36
        sr.Find.Execute.side_effect = [True, True, False]
        sr.Duplicate = _make_rng(30, 36)
        doc.Content.Duplicate = sr

        ops = [
            {"find_text": "et al.", "match_case": True, "italic": True},
            {"start": 10, "end": 20, "bold": True, "font_color": "#FF0000"},
            {"start_paragraph": 1, "end_paragraph": 2, "font_name": "Times New Roman", "font_size": 12, "highlight_color": 7},
        ]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            res = _call_tool(live_tools.word_live_format_text(operations=ops, suppress_screen_update=True))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(res["operations_executed"], 3)
        self.assertEqual(res["ranges_formatted"], 4)
        mock_undo.assert_called_once_with(app, "MCP: Batch Format Text", doc)
        self.assertTrue(app.ScreenUpdating)

    def test_set_paragraph_spacing_batch_operations(self):
        from word_document_server.tools import live_layout_tools

        app, doc = self._mock_com()
        app.ScreenUpdating = True
        paras = {i: _make_para(f"P{i}\r") for i in (1, 2, 3)}
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 3
        doc.Paragraphs.side_effect = lambda idx: paras[idx]

        ops = [
            {
                "start_paragraph": 1, "end_paragraph": 2,
                "space_before_pt": 6.0, "space_after_pt": 0.0,
                "line_spacing": 18.0, "line_spacing_rule": "multiple",
                "alignment": "justify", "keep_with_next": True, "keep_together": False,
            },
            {
                "start_paragraph": 3,
                "space_after_pt": 12.0, "alignment": "center", "keep_together": True,
            },
        ]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            res = _call_tool(live_layout_tools.word_live_set_paragraph_spacing(operations=ops))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(res["operations_executed"], 2)
        self.assertEqual(res["paragraphs_affected"], 3)
        mock_undo.assert_called_once_with(app, "MCP: Batch Set Paragraph Spacing", doc)
        self.assertEqual(paras[1].Format.SpaceBefore, 6.0)
        self.assertEqual(paras[1].Format.LineSpacingRule, 5)
        self.assertEqual(paras[2].Format.Alignment, 3)
        self.assertTrue(paras[2].Format.KeepWithNext)
        self.assertEqual(paras[3].Format.Alignment, 1)
        self.assertTrue(paras[3].Format.KeepTogether)
        self.assertTrue(app.ScreenUpdating)

    def test_delete_comment_bulk_indices_and_delete_all(self):
        from word_document_server.tools import live_read_tools

        app, doc = self._mock_com()
        deleted_order = []

        def _make_comment(cid):
            c = MagicMock()
            c.Range.Text = f"Comment {cid}"
            c.Delete.side_effect = lambda: (deleted_order.append(cid), comments.remove(c))
            return c

        comments = [_make_comment(1), _make_comment(2), _make_comment(3)]
        c_col = MagicMock()
        type(c_col).Count = property(lambda self: len(comments))
        c_col.side_effect = lambda idx: comments[idx - 1]
        doc.Comments = c_col

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_batch = _call_tool(live_read_tools.word_live_delete_comment(comment_indices=[1, 3]))
            r_all = _call_tool(live_read_tools.word_live_delete_comment(delete_all=True))

        self.assertTrue(r_batch.get("success"), r_batch)
        self.assertEqual(r_batch["deleted_indices"], [3, 1])
        self.assertEqual(r_batch["deleted_count"], 2)
        self.assertEqual(r_batch["remaining_comments"], 1)
        self.assertEqual(deleted_order[:2], [3, 1])
        self.assertTrue(r_all.get("success"), r_all)
        self.assertEqual(r_all["deleted_count"], 1)
        self.assertEqual(r_all["remaining_comments"], 0)

    def test_spacing_auto_multiplier_indents_tabs_and_format_color_indent(self):
        from word_document_server.tools import live_layout_tools, live_read_tools

        app, doc = self._mock_com()
        p1 = _make_para("Heading\r")
        p1.Format.TabStops = MagicMock()
        p1.Format.LeftIndent = 0.0
        p1.Format.RightIndent = 0.0
        p1.Format.FirstLineIndent = 0.0
        p1.Format.PageBreakBefore = False
        p1.Format.KeepTogether = False
        p1.Range.Style = "Normal"
        p1.Range.Font.Name = "Times New Roman"
        p1.Range.Font.Size = 12
        p1.Range.Font.Bold = False
        p1.Range.Font.Italic = False
        p1.Range.Font.Color = 0x1F + (0x4E << 8) + (0x79 << 16)  # #1F4E79
        p1.Range.ListFormat.ListType = 0
        p1.Range.HighlightColorIndex = 0
        p1.Range.Cells.Count = 0

        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 1
        doc.Paragraphs.side_effect = lambda idx: p1
        doc.Range.return_value = SimpleNamespace(Paragraphs=[p1])

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_sp = _call_tool(live_layout_tools.word_live_set_paragraph_spacing(
                paragraph_index=1,
                line_spacing=1.5,
                left_indent_cm=1.0,
                right_indent_cm=0.5,
                first_line_indent_cm=-0.75,
                clear_existing_tabs=True,
                tab_stops=[{"position_cm": 15.0, "alignment": "right", "leader": "dots"}],
            ))
            r_fmt = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=1,
                fields=["index", "font_color", "left_indent_pt"],
            ))

        self.assertTrue(r_sp.get("success"), r_sp)
        self.assertEqual(p1.Format.LineSpacingRule, 5)
        self.assertAlmostEqual(p1.Format.LineSpacing, 18.0, places=2)
        pt_cm = 72.0 / 2.54
        self.assertAlmostEqual(p1.Format.LeftIndent, 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(p1.Format.RightIndent, 0.5 * pt_cm, places=2)
        self.assertAlmostEqual(p1.Format.FirstLineIndent, -0.75 * pt_cm, places=2)
        p1.Format.TabStops.ClearAll.assert_called_once()
        p1.Format.TabStops.Add.assert_called_once()
        ts_kwargs = p1.Format.TabStops.Add.call_args.kwargs
        self.assertAlmostEqual(ts_kwargs["Position"], 15.0 * pt_cm, places=2)
        self.assertEqual(ts_kwargs["Alignment"], 2)
        self.assertEqual(ts_kwargs["Leader"], 1)
        self.assertTrue(r_fmt.get("success"), r_fmt)
        self.assertEqual(r_fmt["paragraphs"][0]["font_color"], "#1F4E79")
        self.assertAlmostEqual(r_fmt["paragraphs"][0]["left_indent_pt"], 1.0 * pt_cm, places=2)

    def test_manage_sections_header_footer_and_page_numbers(self):
        import os
        import tempfile
        from word_document_server.tools import live_layout_tools

        app, doc = self._mock_com()
        sec1, sec2, sec3 = MagicMock(), MagicMock(), MagicMock()
        sec1.Range.Start, sec1.Range.End = 0, 100
        sec2.Range.Start, sec2.Range.End = 100, 200
        sec3.Range.Start, sec3.Range.End = 200, 300
        sec1.PageSetup.Orientation = 0
        sec2.PageSetup.Orientation = 1
        sec3.PageSetup.Orientation = 0
        sections = [sec1, sec2, sec3]

        sec_col = MagicMock()
        type(sec_col).Count = property(lambda self: len(sections))
        sec_col.side_effect = lambda idx: sections[idx - 1]
        doc.Sections = sec_col

        p1 = _make_para("Section break anchor\r")
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 1
        doc.Paragraphs.return_value = p1

        deleted_ranges = []
        doc.Range.side_effect = lambda s, e: SimpleNamespace(
            Delete=lambda: (deleted_ranges.append((s, e)), sections.pop())
        )

        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
            img_path = tf.name
        try:
            ishp = MagicMock()
            sec1.Headers.return_value.Range.InlineShapes.AddPicture.return_value = ishp
            ftr_pns = MagicMock()
            ftr_pns.Count = 1
            ftr_fld = MagicMock(Type=33)
            sec1.Footers.return_value.PageNumbers = ftr_pns
            sec1.Footers.return_value.Range.Fields = MagicMock(Count=1)
            sec1.Footers.return_value.Range.Fields.return_value = ftr_fld

            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.core.word_com.undo_record"):
                r_list = _call_tool(live_layout_tools.word_live_manage_sections(action="list"))
                r_ins = _call_tool(live_layout_tools.word_live_manage_sections(
                    action="insert_break", paragraph_index=1, break_type="continuous",
                ))
                r_keep = _call_tool(live_layout_tools.word_live_manage_sections(
                    action="keep_only", keep_indices=[1],
                ))
                r_hf = _call_tool(live_layout_tools.word_live_add_header_footer(
                    section_index=1, header_text="Kop Surat", link_to_previous=False,
                    different_first_page=True, header_image_path=img_path,
                    header_image_width_cm=3.0, clear_existing=True,
                ))
                r_pn = _call_tool(live_layout_tools.word_live_add_page_numbers(
                    section_index=1, number_style="lower_roman",
                    restart_numbering=True, starting_number=1,
                ))
                r_pn_rm = _call_tool(live_layout_tools.word_live_add_page_numbers(
                    section_index=1, remove=True,
                ))
        finally:
            os.unlink(img_path)

        self.assertEqual(r_list["count"], 3)
        self.assertTrue(r_ins["success"])
        p1.Range.Duplicate.InsertBreak.assert_called_once_with(Type=3)
        self.assertEqual(r_keep["deleted_breaks"], [2])
        self.assertEqual(deleted_ranges, [(199, 200)])
        self.assertTrue(r_hf["success"])
        self.assertEqual(sec1.PageSetup.DifferentFirstPageHeaderFooter, -1)
        self.assertFalse(sec1.Headers.return_value.LinkToPrevious)
        self.assertAlmostEqual(ishp.Width, 3.0 * (72.0 / 2.54), places=2)
        self.assertTrue(r_pn["success"])
        self.assertEqual(ftr_pns.NumberStyle, 2)
        self.assertTrue(ftr_pns.RestartNumberingAtSection)
        self.assertEqual(ftr_pns.StartingNumber, 1)
        self.assertTrue(r_pn_rm["removed"])
        ftr_fld.Delete.assert_called_once()

    def test_format_table_academic_and_modify_table_image_nested(self):
        import os
        import tempfile

        app, doc = self._mock_com()
        tbl = MagicMock()
        r1 = MagicMock()
        tbl.Rows = MagicMock()
        tbl.Rows.Count = 2
        tbl.Rows.return_value = r1
        tbl.Columns = MagicMock()
        tbl.Columns.Count = 2
        cell = MagicMock()
        tbl.Cell.return_value = cell
        borders_map = {bid: MagicMock() for bid in (-1, -2, -3, -4, -5, -6)}
        tbl.Borders.side_effect = lambda bid: borders_map[bid]

        doc.Tables = MagicMock()
        doc.Tables.Count = 1
        doc.Tables.return_value = tbl
        nested_tbl = MagicMock()
        doc.Tables.Add.return_value = nested_tbl

        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
            img_path = tf.name
        try:
            ishp = MagicMock()
            cell.Range.InlineShapes.AddPicture.return_value = ishp
            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.core.word_com.undo_record"):
                r_fmt = _call_tool(live_tools.word_live_format_table(
                    table_index=1,
                    repeat_header_rows=[1],
                    allow_row_break_across_pages=False,
                    cell_vertical_alignment="center",
                    cell_padding_pt={"top": 4.0, "left": 6.0},
                    borders={"top": True, "bottom": "double", "left": False},
                ))
                r_img = _call_tool(live_tools.word_live_modify_table(
                    table_index=1, operation="insert_image_in_cell",
                    row=1, col=1, image_path=img_path, width_cm=4.0, alignment="center",
                ))
                r_nst = _call_tool(live_tools.word_live_modify_table(
                    table_index=1, operation="add_nested_table",
                    row=2, col=2, nested_rows=2, nested_cols=2, data=[["A", "B"], ["C", "D"]],
                ))
        finally:
            os.unlink(img_path)

        self.assertTrue(r_fmt.get("success"), r_fmt)
        self.assertEqual(r1.HeadingFormat, -1)
        self.assertEqual(tbl.Rows.AllowBreakAcrossPages, 0)
        self.assertEqual(tbl.Range.Cells.VerticalAlignment, 1)
        self.assertEqual(tbl.TopPadding, 4.0)
        self.assertEqual(tbl.LeftPadding, 6.0)
        self.assertEqual(borders_map[-1].LineStyle, 1)
        self.assertEqual(borders_map[-3].LineStyle, 7)
        self.assertEqual(borders_map[-2].LineStyle, 0)
        self.assertTrue(r_img.get("success"), r_img)
        self.assertAlmostEqual(ishp.Width, 4.0 * (72.0 / 2.54), places=2)
        self.assertEqual(cell.Range.ParagraphFormat.Alignment, 1)
        self.assertTrue(r_nst.get("success"), r_nst)
        doc.Tables.Add.assert_called_once()

    def test_manage_shapes_list_extract_delete(self):
        app, doc = self._mock_com()
        deleted_order = []

        def _make_shp(sid, text):
            s = MagicMock()
            s.Name = f"TextBox {sid}"
            s.Type = 17
            s.Left, s.Top, s.Width, s.Height = 10.0, 20.0, 100.0, 50.0
            s.TextFrame.HasText = bool(text)
            s.TextFrame.TextRange.Text = text
            s.Delete.side_effect = lambda: (deleted_order.append(sid), shapes.remove(s))
            return s

        shapes = [_make_shp(1, "Box A"), _make_shp(2, ""), _make_shp(3, "Box C")]
        shp_col = MagicMock()
        type(shp_col).Count = property(lambda self: len(shapes))
        shp_col.side_effect = lambda idx: shapes[idx - 1]
        doc.Shapes = shp_col

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_list = _call_tool(live_tools.word_live_manage_shapes(action="list"))
            r_ext = _call_tool(live_tools.word_live_manage_shapes(action="extract_text"))
            r_del = _call_tool(live_tools.word_live_manage_shapes(action="delete", shape_indices=[1, 3]))

        self.assertEqual(r_list["count"], 3)
        self.assertEqual(r_ext["count"], 2)
        self.assertEqual(r_del["deleted_indices"], [3, 1])
        self.assertEqual(deleted_order, [3, 1])
        self.assertEqual(r_del["remaining_shapes"], 1)

    def test_format_table_diagonal_exclusion_cell_bold_wildcards_and_batch(self):
        app, doc = self._mock_com()
        app.ScreenUpdating = True

        def _make_tbl():
            t = MagicMock()
            t.Rows = MagicMock()
            t.Rows.Count = 2
            t.Columns = MagicMock()
            t.Columns.Count = 2
            cells = {(r, c): MagicMock() for r in (1, 2) for c in (1, 2)}
            t.Cell.side_effect = lambda r, c: cells[(r, c)]
            bmap = {bid: SimpleNamespace(LineStyle=99) for bid in (-1, -2, -3, -4, -5, -6, -7, -8)}
            t.Borders.side_effect = lambda bid: bmap[bid]
            t._cells = cells
            t._bmap = bmap
            return t

        t1, t2 = _make_tbl(), _make_tbl()
        doc.Tables = MagicMock()
        doc.Tables.Count = 2
        doc.Tables.side_effect = lambda idx: t1 if idx == 1 else t2

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            r_single = _call_tool(live_tools.word_live_format_table(
                table_index=1,
                border_style="single",
                cell_bold=[[1, 0, True], [0, 2, False]],
            ))
            self.assertTrue(r_single.get("success"), r_single)
            for bid in (-1, -2, -3, -4, -5, -6):
                self.assertEqual(t1._bmap[bid].LineStyle, 1)
            self.assertEqual(t1._bmap[-7].LineStyle, 0)
            self.assertEqual(t1._bmap[-8].LineStyle, 0)
            self.assertTrue(t1._cells[(1, 1)].Range.Font.Bold)
            self.assertFalse(t1._cells[(1, 2)].Range.Font.Bold)
            self.assertFalse(t1._cells[(2, 2)].Range.Font.Bold)

            r_diag = _call_tool(live_tools.word_live_format_table(
                table_index=1,
                border_style="single",
                borders={"diagonal_down": True},
            ))
            self.assertTrue(r_diag.get("success"), r_diag)
            self.assertEqual(t1._bmap[-7].LineStyle, 1)
            self.assertEqual(t1._bmap[-8].LineStyle, 0)

            mock_undo.reset_mock()
            r_batch = _call_tool(live_tools.word_live_format_table(
                operations=[
                    {"table_index": 1, "cell_bold": [[0, 0, True]]},
                    {"table_index": 2, "border_style": "none"},
                ],
                suppress_screen_update=True,
            ))

        self.assertTrue(r_batch.get("success"), r_batch)
        self.assertEqual(r_batch["operations_executed"], 2)
        self.assertEqual(r_batch["tables_formatted"], 2)
        mock_undo.assert_called_once_with(app, "MCP: Batch Format Table", doc)
        self.assertTrue(app.ScreenUpdating)
        self.assertTrue(all(c.Range.Font.Bold is True for c in t1._cells.values()))
        self.assertTrue(all(b.LineStyle == 0 for b in t2._bmap.values()))

    def test_find_text_advances_range_and_stops_on_non_advancing_end(self):
        from word_document_server.tools import live_read_tools

        app, doc = self._mock_com()
        full_text = "alpha target one and target two"
        doc.Content.End = len(full_text)

        def _make_search_rng(hits):
            sr = MagicMock()
            sr._idx = 0
            sr._set_calls = []

            def _exec(**kwargs):
                self.assertEqual(kwargs.get("Wrap"), 0)
                if sr._idx >= len(hits):
                    return False
                s, e = hits[sr._idx]
                sr._idx += 1
                sr.Start = s
                sr.End = e
                sr.Text = full_text[s:e]
                return True

            def _set_range(s, e):
                sr._set_calls.append((s, e))

            sr.Find.Execute.side_effect = _exec
            sr.SetRange.side_effect = _set_range
            sr.Duplicate = MagicMock()
            sr.Duplicate.Text = "ctx"
            return sr

        sr_ok = _make_search_rng([(6, 12), (21, 27)])
        doc.Content.Duplicate = sr_ok
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_ok = _call_tool(live_read_tools.word_live_find_text(search_text="target"))

        self.assertTrue(r_ok.get("success"), r_ok)
        self.assertEqual(r_ok["match_count"], 2)
        self.assertEqual([(m["start"], m["end"]) for m in r_ok["matches"]], [(6, 12), (21, 27)])
        self.assertEqual(sr_ok._set_calls, [(12, len(full_text)), (27, len(full_text))])

        # Simulate Find returning the same match repeatedly — must break on found_end <= prev_end
        sr_stuck = _make_search_rng([(6, 12), (6, 12), (6, 12)])
        doc.Content.Duplicate = sr_stuck
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_stuck = _call_tool(live_read_tools.word_live_find_text(search_text="target", max_results=10))

        self.assertTrue(r_stuck.get("success"), r_stuck)
        self.assertEqual(r_stuck["match_count"], 1)

    def test_get_paragraph_format_ruler_tab_stops_and_list_type(self):
        from word_document_server.tools import live_read_tools

        app, doc = self._mock_com()

        def _make_ruler_para(text, first_line=0.0, tabs=None, list_type=0, num_style=None, list_level=1, list_str=""):
            p = MagicMock()
            p.Range.Text = text
            p.Range.Start = 0
            p.Range.End = len(text)
            p.Range.Style = "Normal"
            p.Range.Font.Name = "Times New Roman"
            p.Range.Font.Size = 12
            p.Range.Font.Bold = False
            p.Range.Font.Italic = False
            p.Range.Font.Color = 0
            p.Range.HighlightColorIndex = 0
            p.Range.Information.return_value = False
            p.Range.Cells.Count = 0
            p.Format = SimpleNamespace(
                Alignment=0, SpaceBefore=0.0, SpaceAfter=0.0,
                LineSpacing=12.0, LineSpacingRule=0,
                PageBreakBefore=False, KeepWithNext=False, KeepTogether=False,
                LeftIndent=0.0, FirstLineIndent=first_line,
                TabStops=tabs if tabs is not None else [],
            )
            lf = MagicMock()
            lf.ListType = list_type
            lf.ListLevelNumber = list_level
            lf.ListString = list_str
            if num_style is not None:
                lf.ListTemplate.ListLevels.return_value = SimpleNamespace(NumberStyle=num_style)
            p.Range.ListFormat = lf
            return p

        tabs_p1 = [
            SimpleNamespace(CustomTab=True, Position=72.0, Alignment=2, Leader=1),
            SimpleNamespace(CustomTab=False, Position=36.0, Alignment=0, Leader=0),
        ]
        p1 = _make_ruler_para("BAB 1 Pendahuluan\r", first_line=-21.26, tabs=tabs_p1, list_type=4, num_style=0, list_level=1, list_str="BAB 1")
        p2 = _make_ruler_para("Subbab\r", first_line=0.0, tabs=[], list_type=4, num_style=0, list_level=2, list_str="1.1")
        p3 = _make_ruler_para("Roman\r", first_line=0.0, tabs=[], list_type=4, num_style=2, list_level=1, list_str="i.")
        p4 = _make_ruler_para("Bullet\r", list_type=2, list_str="-")

        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 4
        doc.Paragraphs.side_effect = lambda idx: SimpleNamespace(Range=SimpleNamespace(Start=idx, End=idx))
        doc.Range.side_effect = lambda s, e: SimpleNamespace(Paragraphs=[p1, p2, p3, p4][s - 1:e])

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_full = _call_tool(live_read_tools.word_live_get_paragraph_format(start_paragraph=1, end_paragraph=4))
            r_omit = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=2, end_paragraph=2, omit_defaults=True,
            ))

        self.assertTrue(r_full.get("success"), r_full)
        it1, it2, it3, it4 = r_full["paragraphs"]
        self.assertAlmostEqual(it1["first_line_indent_pt"], -21.26, places=2)
        self.assertEqual(it1["tab_stops"], [{"position_pt": 72.0, "alignment": "right", "leader": "dots"}])
        self.assertEqual(it1["list_type"], "arabic")
        self.assertEqual(it2["list_type"], "arabic")
        self.assertEqual(it3["list_type"], "lower_roman")
        self.assertEqual(it4["list_type"], "bullet")
        self.assertNotIn("first_line_indent_pt", r_omit["paragraphs"][0])
        self.assertNotIn("tab_stops", r_omit["paragraphs"][0])

    def test_soft_line_break_in_insert_and_replace_and_reject_x07(self):
        app, doc = self._mock_com()
        doc.TrackRevisions = False
        doc.Content.End = 20

        end_rng = MagicMock()
        doc.Range.return_value = end_rng

        story_rng = MagicMock()
        story_rng.StoryType = 1
        story_rng.NextStoryRange = None
        story_rng.ShapeRange.Count = 0
        dup = MagicMock()
        dup.Start = 2
        dup.End = 6
        dup.Find.Execute.side_effect = [True, False]
        story_rng.Duplicate = dup
        doc.StoryRanges = [story_rng]
        doc.Shapes = []

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_ins = _call_tool(live_tools.word_live_insert_text(text="Baris 1^lBaris 2", position="end"))
            r_rep = _call_tool(live_tools.word_live_replace_text(find_text="A^lB", replace_text="C^lD"))
            r_bad_ins = _call_tool(live_tools.word_live_insert_text(text="Bad^l\x07"))
            r_bad_rep = _call_tool(live_tools.word_live_replace_text(find_text="ok", replace_text="Bad^l\x07"))

        self.assertTrue(r_ins.get("success"), r_ins)
        end_rng.InsertAfter.assert_called_once_with("Baris 1\x0bBaris 2")
        self.assertTrue(r_rep.get("success"), r_rep)
        self.assertEqual(dup.Find.Execute.call_args_list[0].kwargs["FindText"], "A\x0bB")
        self.assertEqual(dup.Text, "C\x0bD")
        self.assertIn("0x7", r_bad_ins["error"])
        self.assertIn("0x7", r_bad_rep["error"])

    def test_setup_heading_numbering_h3_trailing_and_page_break_restore(self):
        app, doc = self._mock_com()
        p1 = _make_para("BAB 1 Pendahuluan\r", style_name="Heading 1")
        p1.Format.PageBreakBefore = True
        p2 = _make_para("1.1 Latar Belakang\r", style_name="Heading 2")
        p2.Format.PageBreakBefore = False
        p3 = _make_para("1.1.1 Konteks\r", style_name="Heading 3")
        p3.Format.PageBreakBefore = True

        paras = {1: p1, 2: p2, 3: p3}
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 3
        doc.Paragraphs.side_effect = lambda idx: paras[idx]

        def _fake_apply_lt(**kwargs):
            # Simulate Word clearing PageBreakBefore during ApplyListTemplateWithLevel
            p1.Format.PageBreakBefore = False
            p3.Format.PageBreakBefore = False

        p1.Range.ListFormat.ApplyListTemplateWithLevel.side_effect = _fake_apply_lt

        styles = {-2: MagicMock(), -3: MagicMock(), -4: MagicMock()}
        doc.Styles.side_effect = lambda sid: styles[sid]

        levels = {1: MagicMock(), 2: MagicMock(), 3: MagicMock()}
        lt = MagicMock()
        lt.ListLevels.side_effect = lambda lvl: levels[lvl]
        doc.ListTemplates.Add.return_value = lt

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = _call_tool(live_tools.word_live_setup_heading_numbering(
                h1_paragraphs=[1],
                h2_paragraphs=[2],
                h3_paragraphs=[3],
                h1_number_format="BAB %1",
                h3_number_format="%1.%2.%3",
                h3_font_size=11.0,
                h3_bold=False,
                h3_space_before=6.0,
                h3_space_after=3.0,
                trailing_character="none",
            ))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(res["h1_applied"], 1)
        self.assertEqual(res["h2_applied"], 1)
        self.assertEqual(res["h3_applied"], 1)
        self.assertEqual(styles[-4].Font.Size, 11.0)
        self.assertFalse(styles[-4].Font.Bold)
        self.assertEqual(styles[-4].ParagraphFormat.SpaceBefore, 6.0)
        self.assertEqual(styles[-4].ParagraphFormat.SpaceAfter, 3.0)
        self.assertFalse(styles[-4].ParagraphFormat.KeepWithNext)
        for lvl_idx in (1, 2, 3):
            self.assertEqual(levels[lvl_idx].TrailingCharacter, 2)
            self.assertEqual(levels[lvl_idx].TextPosition, 0)
            self.assertEqual(levels[lvl_idx].TabPosition, 0)
        self.assertEqual(levels[3].NumberFormat, "%1.%2.%3")
        self.assertEqual(levels[3].LinkedStyle, "Heading 3")
        self.assertTrue(p1.Format.PageBreakBefore)
        self.assertFalse(p2.Format.PageBreakBefore)
        self.assertTrue(p3.Format.PageBreakBefore)

    def test_v21_add_table_style_none_and_insert_image_own_paragraph(self):
        import os
        import tempfile
        from fastmcp import FastMCP
        import word_document_server.main as srv_main

        # Verify FastMCP schema allows null for word_live_add_table(style=None)
        orig_mcp = srv_main.mcp
        try:
            test_mcp = FastMCP("test-schema")
            srv_main.mcp = test_mcp
            srv_main.register_tools()
            tools = {t.name: t for t in asyncio.run(test_mcp.list_tools())}
            style_schema = tools["word_live_add_table"].parameters["properties"]["style"]
            self.assertEqual(style_schema.get("default"), "Table Grid")
            any_of_types = [x.get("type") for x in style_schema.get("anyOf", [])]
            self.assertIn("null", any_of_types)
        finally:
            srv_main.mcp = orig_mcp

        app, doc = self._mock_com()
        doc.Content.End = 20
        doc.Tables = MagicMock()
        doc.Tables.__iter__.return_value = iter([])

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_tbl = _call_tool(live_tools.word_live_add_table(rows=2, cols=2, style=None))

        self.assertTrue(r_tbl.get("success"), r_tbl)
        self.assertIsNone(r_tbl["style"])
        doc.Styles.assert_not_called()

        # Verify own_paragraph=True inserts dedicated paragraph before non-empty target paragraph
        p_text = _make_para("Paragraf teks\r")
        p_empty = _make_para("\r")
        p_text.Range.InlineShapes.AddPicture.return_value = SimpleNamespace(Width=144.0, Height=96.0)
        p_empty.Range.InlineShapes.AddPicture.return_value = SimpleNamespace(Width=144.0, Height=96.0)
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 2
        doc.Paragraphs.side_effect = lambda idx: p_text if idx == 1 else p_empty

        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
            img_path = tf.name
        try:
            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.core.word_com.undo_record"):
                r_own = _call_tool(live_tools.word_live_insert_image(
                    image_path=img_path, paragraph_index=1, own_paragraph=True,
                ))
                r_inline = _call_tool(live_tools.word_live_insert_image(
                    image_path=img_path, paragraph_index=1, own_paragraph=False,
                ))
                r_empty = _call_tool(live_tools.word_live_insert_image(
                    image_path=img_path, paragraph_index=2, own_paragraph=True,
                ))
        finally:
            os.unlink(img_path)

        self.assertTrue(r_own.get("success"), r_own)
        self.assertTrue(r_own["own_paragraph"])
        p_text.Range.InsertParagraphBefore.assert_called_once()
        self.assertTrue(r_inline.get("success"), r_inline)
        self.assertFalse(r_inline["own_paragraph"])
        self.assertTrue(r_empty.get("success"), r_empty)
        self.assertFalse(r_empty["own_paragraph"])
        p_empty.Range.InsertParagraphBefore.assert_not_called()

    def test_v22_manage_equations_crud_and_convert_to_text(self):
        app, doc = self._mock_com()
        p1 = _make_para("Rumus 1\r")
        p1.Range.Start, p1.Range.End = 0, 10
        p2 = _make_para("Rumus 2\r")
        p2.Range.Start, p2.Range.End = 10, 22
        doc.Paragraphs = [p1, p2]

        om1 = MagicMock()
        om1.Range.Text = "x^2 + y^2\r"
        om1.Range.Start = 0
        om1.Type = 0  # display
        om1.Range.Paragraphs.return_value = p1

        om2 = MagicMock()
        om2.Range.Text = "a/b"
        om2.Range.Start = 12
        om2.Type = 1  # inline
        om2.Range.Paragraphs.return_value = p2
        dup_rng = MagicMock()
        om2.Range.Duplicate = dup_rng

        omaths_list = [om1, om2]
        om_col = MagicMock()
        type(om_col).Count = property(lambda self: len(omaths_list))
        om_col.side_effect = lambda idx: omaths_list[idx - 1]
        doc.OMaths = om_col
        doc.Range.side_effect = lambda s, e: SimpleNamespace(Paragraphs=SimpleNamespace(Count=1 if e <= 10 else 2))

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_list = _call_tool(live_tools.word_live_manage_equations(action="list"))
            r_upd = _call_tool(live_tools.word_live_manage_equations(
                action="update", equation_index=1, equation_text="x⁻¹ + √y ≤ ∞", display_type="inline",
            ))
            r_conv = _call_tool(live_tools.word_live_manage_equations(
                action="convert_to_text", equation_index=2, plain_text="a / b",
            ))
            omaths_list.pop(1)
            r_del = _call_tool(live_tools.word_live_manage_equations(action="delete", equation_index=1))

        self.assertEqual(r_list["count"], 2)
        self.assertEqual(r_list["equations"][0], {"index": 1, "text": "x^2 + y^2", "display_type": "display", "paragraph_index": 1})
        self.assertEqual(r_list["equations"][1], {"index": 2, "text": "a/b", "display_type": "inline", "paragraph_index": 2})
        self.assertTrue(r_upd.get("success"), r_upd)
        self.assertEqual(om1.Type, 1)
        self.assertEqual(om1.Range.Text, "x^(-1) + \u221a y \u2264 \u221e")
        om1.BuildUp.assert_called_once()
        self.assertTrue(r_conv.get("success"), r_conv)
        om2.Remove.assert_called_once()
        self.assertEqual(dup_rng.Text, "a / b")
        self.assertTrue(r_del.get("success"), r_del)
        om1.Range.Delete.assert_called_once()

    def test_v22_insert_equation_unicode_normalizer_inline_ieee_and_batch(self):
        norm = live_tools._normalize_unicode_math("x⁻¹ − a₀ⁿ + ½√x + ∑ᵢ₌₁ᵏ i ≤ y ≥ z ≠ 0 × 1 · 2 ∞")
        self.assertEqual(norm, r"x^(-1) - a_0^n + 1/2\sqrt x + \sum_(i=1)^k i \le y \ge z \ne 0 \times 1 \cdot 2 \infty")

        app, doc = self._mock_com()
        app.ScreenUpdating = True
        doc.PageSetup = SimpleNamespace(PageWidth=595.0, LeftMargin=72.0, RightMargin=72.0)

        p1 = _make_para("Nilai eigen A⁻¹ adalah x² + y²\r")
        p1.Format.TabStops = MagicMock()
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 1
        doc.Paragraphs.return_value = p1

        sr_inline = MagicMock()
        sr_inline.Find.Execute.side_effect = [True, True, False]
        p1.Range.Duplicate = sr_inline

        end_rng = MagicMock()
        end_rng.Paragraphs.return_value = p1
        doc.Content = end_rng

        omaths_created = []

        def _omaths_add(rng):
            om = MagicMock()
            om.Range.Duplicate = MagicMock()
            omaths_created.append((rng.Text, om))
            return SimpleNamespace(OMaths=SimpleNamespace(Count=1, __call__=lambda s, i: om) if False else MagicMock(Count=1, return_value=om))

        doc.OMaths = MagicMock()
        doc.OMaths.Add.side_effect = _omaths_add
        type(doc.OMaths).Count = property(lambda self: len(omaths_created))

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            r_ieee = _call_tool(live_tools.word_live_insert_equation(
                equation="E = mc^2", display_type="display", equation_number="(1)",
            ))
            r_batch = _call_tool(live_tools.word_live_insert_equation(
                operations=[
                    {"find_text": "A⁻¹", "paragraph_index": 1},
                    {"find_text": "x² + y²", "paragraph_index": 1},
                    {"find_text": "missing_expr", "paragraph_index": 1},
                ],
                suppress_screen_update=True,
            ))

        self.assertTrue(r_ieee.get("success"), r_ieee)
        self.assertEqual(r_ieee["display_type"], "display")
        self.assertEqual(omaths_created[0][1].Type, 0)
        p1.Format.TabStops.ClearAll.assert_called_once()
        self.assertEqual(p1.Format.TabStops.Add.call_count, 2)
        omaths_created[0][1].Range.Duplicate.InsertAfter.assert_called_once_with("\t(1)")

        self.assertTrue(r_batch.get("success"), r_batch)
        self.assertEqual(r_batch["operations_executed"], 3)
        self.assertEqual(r_batch["equations_inserted"], 2)
        self.assertEqual(r_batch["skipped"], 1)
        mock_undo.assert_called_with(app, "MCP: Batch Insert Equations", doc)
        self.assertTrue(app.ScreenUpdating)
        self.assertEqual(omaths_created[1][0], "A^(-1)")
        self.assertEqual(omaths_created[1][1].Type, 1)
        self.assertEqual(omaths_created[2][0], "x^2 + y^2")
        self.assertEqual(omaths_created[2][1].Type, 1)

    def test_v22_modify_table_batch_and_set_range_none_safe(self):
        from word_document_server.core import table_com

        app, doc = self._mock_com()
        app.ScreenUpdating = True
        doc.TrackRevisions = False

        tbl = MagicMock()
        tbl.Rows = MagicMock()
        tbl.Rows.Count = 3
        tbl.Columns = MagicMock()
        tbl.Columns.Count = 3
        cells = {(r, c): MagicMock() for r in range(1, 4) for c in range(1, 4)}
        tbl.Cell.side_effect = lambda r, c: cells[(r, c)]

        doc.Tables = MagicMock()
        doc.Tables.Count = 1
        doc.Tables.return_value = tbl

        # Direct unit check on table_com.set_range with None row & None cells
        sr_res = table_com.set_range(tbl, [["A", None, "C"], None, ["D", "E", None]], start_row=1, start_col=1)
        self.assertEqual(sr_res["cells_updated"], 4)
        self.assertEqual(cells[(1, 1)].Range.Text, "A")
        self.assertEqual(cells[(1, 3)].Range.Text, "C")
        self.assertEqual(cells[(3, 1)].Range.Text, "D")

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            r_batch = _call_tool(live_tools.word_live_modify_table(
                table_index=1,
                operations=[
                    {"operation": "set_cell", "row": 1, "col": 2, "text": "B"},
                    {"operation": "set_range", "start_row": 2, "start_col": 1, "cells": [["X", None, "Z"]]},
                    {"operation": "delete_row", "row": 3},
                ],
                suppress_screen_update=True,
            ))

        self.assertTrue(r_batch.get("success"), r_batch)
        self.assertEqual(r_batch["operations_executed"], 3)
        self.assertEqual(len(r_batch["results"]), 3)
        mock_undo.assert_called_once_with(app, "MCP: Batch Modify Table", doc)
        self.assertTrue(app.ScreenUpdating)
        self.assertEqual(cells[(1, 2)].Range.Text, "B")
        self.assertEqual(cells[(2, 1)].Range.Text, "X")
        self.assertEqual(cells[(2, 3)].Range.Text, "Z")
        tbl.Rows.return_value.Delete.assert_called_once()

    def test_v22_insert_toc_list_delete_replace(self):
        app, doc = self._mock_com()
        tocs = []

        def _make_toc(start=42, end=120, text="BAB 1\t1"):
            t = MagicMock()
            t.Range.Start = start
            t.Range.End = end
            t.Range.Text = text
            t.Delete.side_effect = lambda: tocs.remove(t)
            return t

        toc1 = _make_toc()
        tocs.append(toc1)

        toc_col = MagicMock()
        type(toc_col).Count = property(lambda self: len(tocs))
        toc_col.side_effect = lambda idx: tocs[idx - 1]
        toc_col.Add.side_effect = lambda **kw: tocs.append(_make_toc())
        doc.TablesOfContents = toc_col
        doc.TablesOfFigures = MagicMock(Count=0)
        doc.Range.side_effect = lambda s, e: SimpleNamespace(Start=s, End=e)

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_list = _call_tool(live_tools.word_live_insert_toc(toc_type="toc", action="list"))
            r_rep = _call_tool(live_tools.word_live_insert_toc(toc_type="toc", action="replace", toc_index=1))
            r_del = _call_tool(live_tools.word_live_insert_toc(toc_type="toc", action="delete", toc_index=1))

        self.assertEqual(r_list["count"], 1)
        self.assertEqual(r_list["items"][0]["range_start"], 42)
        self.assertTrue(r_rep.get("success"), r_rep)
        toc1.Delete.assert_called_once()
        toc_col.Add.assert_called_once()
        self.assertTrue(r_del.get("success"), r_del)
        self.assertEqual(r_del["toc_count"], 0)

    def test_v22_manage_style_outline_level_trailing_and_format_text_whole_word(self):
        app, doc = self._mock_com()
        s_normal = MagicMock()
        s_normal.NameLocal = "Normal"
        s_normal.Type = 1
        s_normal.ListTemplate = None
        s_h1 = MagicMock()
        s_h1.NameLocal = "Heading 1"
        s_h1.BuiltIn = True
        s_h1.Type = 1
        s_h1.Font = SimpleNamespace(Name="Calibri", Size=16.0, Bold=True, Italic=False, Underline=0, Color=0)
        s_h1.ParagraphFormat = SimpleNamespace(
            Alignment=0, LineSpacingRule=0, LineSpacing=12.0,
            SpaceBefore=0.0, SpaceAfter=0.0, FirstLineIndent=0.0,
            LeftIndent=0.0, KeepWithNext=False, KeepTogether=False,
            OutlineLevel=1, TabStops=MagicMock(),
        )
        lv = MagicMock()
        lt = MagicMock()
        lt.ListLevels.return_value = lv
        doc.ListTemplates.Add.return_value = lt
        doc.Styles.side_effect = lambda name: s_normal if name == "Normal" else s_h1

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_upd = _call_tool(live_tools.word_live_manage_style(
                action="update",
                style_name="Heading 1",
                enable_numbering=True,
                number_prefix="BAB ",
                outline_level="body_text",
                trailing_character="none",
                number_position_cm=0.5,
                text_position_cm=1.0,
                tab_stops=[{"position_cm": 14.0, "alignment": "right", "leader": "dots"}],
            ))

        self.assertTrue(r_upd.get("success"), r_upd)
        self.assertEqual(s_h1.ParagraphFormat.OutlineLevel, 10)
        self.assertEqual(lv.TrailingCharacter, 2)
        pt_cm = 72.0 / 2.54
        self.assertAlmostEqual(lv.NumberPosition, 0.5 * pt_cm, places=2)
        self.assertAlmostEqual(lv.TextPosition, 1.0 * pt_cm, places=2)
        self.assertEqual(lv.TabPosition, 0)
        s_h1.ParagraphFormat.TabStops.Add.assert_called_once()

        # format_text: whole_word + PageBreakBefore preserved + stray list removed when target style has ListTemplate=None
        p_target = _make_para("Heading text\r")
        p_target.Range.Font.StrikeThrough = False
        p_target.Format.PageBreakBefore = True
        p_target.Range.ListFormat = MagicMock(ListType=4)
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 1
        doc.Paragraphs.return_value = p_target
        doc.Range.return_value = SimpleNamespace(Paragraphs=[p_target], Text="Heading text\r")

        sr = MagicMock()
        sr.Start, sr.End = 0, 3
        sr.Find.Execute.side_effect = [True, False]
        sr.Duplicate = MagicMock(Paragraphs=[p_target], Font=SimpleNamespace(Bold=None, Italic=None, Underline=0, StrikeThrough=None, Name="", Size=0, Color=0), HighlightColorIndex=0)
        doc.Content.Duplicate = sr

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_ft = _call_tool(live_tools.word_live_format_text(
                start_paragraph=1,
                style_name="Normal",
                preserve_direct_formatting=True,
            ))
            r_ww = _call_tool(live_tools.word_live_format_text(
                operations=[{"find_text": "dan", "whole_word": True, "bold": True}],
            ))

        self.assertTrue(r_ft.get("success"), r_ft)
        self.assertTrue(p_target.Format.PageBreakBefore)
        p_target.Range.ListFormat.RemoveNumbers.assert_called_once()
        self.assertTrue(r_ww.get("success"), r_ww)
        self.assertTrue(sr.Find.Execute.call_args.kwargs["MatchWholeWord"])

    def test_v22_insert_paragraphs_after_and_read_screen_filters(self):
        from word_document_server.tools import live_read_tools, screen_capture_tools

        app, doc = self._mock_com()
        p1 = _make_para("First\r")
        p1.Range.Start, p1.Range.End = 0, 6
        p2 = _make_para("Second\r")
        p2.Range.Start, p2.Range.End = 6, 13
        doc.Content.End = 20  # mid-document target
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 2
        doc.Paragraphs.side_effect = lambda idx: p1 if idx == 1 else p2

        after_calls = []

        def _mk_rng(s, e):
            r = MagicMock()
            r.Start = s
            r.End = s
            def _ins_after(txt):
                after_calls.append(txt)
                r.End = s + len(txt)
            r.InsertAfter.side_effect = _ins_after
            return r

        doc.Range.side_effect = _mk_rng
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_after = _call_tool(live_tools.word_live_insert_paragraphs(
                paragraphs=["Inserted A", "Inserted B"],
                target_paragraph_index=1,
                position="after",
            ))

        self.assertTrue(r_after.get("success"), r_after)
        self.assertEqual(after_calls, ["Inserted A\r", "Inserted B\r"])

        # find_text alias in word_live_find_text
        sr = MagicMock()
        sr.Start, sr.End, sr.Text = 0, 5, "hello"
        sr.Find.Execute.side_effect = [True, False]
        sr.Duplicate = MagicMock(Text="hello")
        doc.Content.Duplicate = sr
        doc.Content.End = 5
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_find = _call_tool(live_read_tools.word_live_find_text(find_text="hello"))
        self.assertTrue(r_find.get("success"), r_find)
        self.assertEqual(r_find["search_text"], "hello")
        self.assertEqual(r_find["match_count"], 1)

        # exclude_tables & styles filter in word_live_get_paragraph_format
        def _mk_fmt_p(text, style, in_tbl):
            p = MagicMock()
            p.Range.Text = text
            p.Range.Start, p.Range.End = 0, len(text)
            p.Range.Style = style
            p.Range.Font = SimpleNamespace(Name="Calibri", Size=11, Bold=False, Italic=False, Color=0)
            p.Range.HighlightColorIndex = 0
            p.Range.ListFormat = SimpleNamespace(ListType=0)
            p.Range.Information.side_effect = lambda code: in_tbl if code == 12 else False
            p.Range.Cells.Count = 0
            p.Format = SimpleNamespace(
                Alignment=0, SpaceBefore=0.0, SpaceAfter=0.0, LineSpacing=12.0, LineSpacingRule=0,
                PageBreakBefore=False, KeepWithNext=False, KeepTogether=False,
                LeftIndent=0.0, FirstLineIndent=0.0, TabStops=[],
            )
            return p

        pa = _mk_fmt_p("Heading\r", "Heading 1", False)
        pb = _mk_fmt_p("Body\r", "Normal", False)
        pc = _mk_fmt_p("In table\r\u0007", "Heading 1", True)
        doc.Paragraphs.Count = 3
        doc.Paragraphs.side_effect = lambda idx: SimpleNamespace(Range=SimpleNamespace(Start=idx, End=idx))
        doc.Range.side_effect = lambda s, e: SimpleNamespace(Paragraphs=[pa, pb, pc])
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_filt = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=3, exclude_tables=True, styles=["Heading 1"],
            ))
        self.assertTrue(r_filt.get("success"), r_filt)
        self.assertEqual(len(r_filt["paragraphs"]), 1)
        self.assertEqual(r_filt["paragraphs"][0]["text_preview"], "Heading")

        # page navigation in word_screen_capture
        import io
        import os
        import tempfile
        from PIL import Image
        buf = io.BytesIO()
        Image.new("RGB", (10, 10)).save(buf, "PNG")
        doc.ActiveWindow.Hwnd = 12345
        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
            out_png = tf.name
        try:
            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.tools.screen_capture_tools._capture_window_to_png", return_value=buf.getvalue()):
                r_cap = _call_tool(screen_capture_tools.word_screen_capture(output_path=out_png, page=4))
        finally:
            if os.path.exists(out_png):
                os.unlink(out_png)
        self.assertTrue(r_cap.get("success"), r_cap)
        self.assertEqual(r_cap["page"], 4)
        app.Selection.GoTo.assert_called_once_with(What=1, Which=1, Count=4)

    def test_v22_normalize_unicode_math_fractions_brackets_and_braces(self):
        self.assertEqual(
            live_tools._normalize_unicode_math("(1 + 0,5z⁻¹) / (1 − 0,8z⁻¹)"),
            "(1 + 0,5z^(-1))/(1 - 0,8z^(-1))",
        )
        self.assertEqual(
            live_tools._normalize_unicode_math("(1 + 0,5z⁻¹) / [(1 − 0,5z⁻¹)(1 − 0,3z⁻¹)]"),
            "(1 + 0,5z^(-1))/((1 - 0,5z^(-1))(1 - 0,3z^(-1)))",
        )
        self.assertEqual(
            live_tools._normalize_unicode_math("[x[n] + y[n]] / [z[n] - 1]"),
            "(x[n] + y[n])/(z[n] - 1)",
        )
        self.assertEqual(
            live_tools._normalize_unicode_math("y[n] = x[n]"),
            "y[n] = x[n]",
        )
        self.assertEqual(
            live_tools._normalize_unicode_math("a_{n+1} + z^{-1} + x^{a_{k-1}}"),
            "a_(n+1) + z^(-1) + x^(a_(k-1))",
        )

    def test_v23_spacing_preset_rules_ignore_numeric_line_spacing(self):
        from word_document_server.tools import live_layout_tools

        app, doc = self._mock_com()
        app.ScreenUpdating = True
        p1, p2, p3 = _make_para("P1\r"), _make_para("P2\r"), _make_para("P3\r")
        for p in (p1, p2, p3):
            p.Format.LineSpacing = 12.0
            p.Format.LineSpacingRule = 5
        paras = {1: p1, 2: p2, 3: p3}
        doc.Paragraphs = MagicMock()
        doc.Paragraphs.Count = 3
        doc.Paragraphs.side_effect = lambda idx: paras[idx]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_single = _call_tool(live_layout_tools.word_live_set_paragraph_spacing(
                paragraph_index=1, line_spacing=1, line_spacing_rule="single",
            ))
            r_one_half = _call_tool(live_layout_tools.word_live_set_paragraph_spacing(
                paragraph_index=2, line_spacing=1.5, line_spacing_rule="1.5",
            ))
            self.assertTrue(r_single.get("success"), r_single)
            self.assertEqual(p1.Format.LineSpacingRule, 0)
            self.assertEqual(p1.Format.LineSpacing, 12.0)
            self.assertTrue(r_one_half.get("success"), r_one_half)
            self.assertEqual(p2.Format.LineSpacingRule, 1)
            self.assertEqual(p2.Format.LineSpacing, 12.0)

            p1.Format.LineSpacingRule = 5
            p2.Format.LineSpacingRule = 5
            r_batch = _call_tool(live_layout_tools.word_live_set_paragraph_spacing(
                operations=[
                    {"start_paragraph": 1, "line_spacing": 1, "line_spacing_rule": "SINGLE"},
                    {"start_paragraph": 2, "line_spacing": 2, "line_spacing_rule": "double"},
                    {"start_paragraph": 3, "line_spacing": 1.5},
                ],
            ))

        self.assertTrue(r_batch.get("success"), r_batch)
        self.assertEqual(p1.Format.LineSpacingRule, 0)
        self.assertEqual(p1.Format.LineSpacing, 12.0)
        self.assertEqual(p2.Format.LineSpacingRule, 2)
        self.assertEqual(p2.Format.LineSpacing, 12.0)
        self.assertEqual(p3.Format.LineSpacingRule, 5)
        self.assertAlmostEqual(p3.Format.LineSpacing, 18.0, places=2)

    def test_v23_screen_capture_lock_and_multi_page(self):
        import io
        import os
        import tempfile
        import threading
        import time
        from PIL import Image
        from word_document_server.tools import screen_capture_tools

        app, doc = self._mock_com()
        doc.ActiveWindow.Hwnd = 999
        buf = io.BytesIO()
        Image.new("RGB", (20, 15)).save(buf, "PNG")
        png_data = buf.getvalue()

        with tempfile.TemporaryDirectory() as tmpdir:
            base_out = os.path.join(tmpdir, "shot.png")
            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.tools.screen_capture_tools.time.sleep") as mock_sleep, \
                 patch("word_document_server.tools.screen_capture_tools._capture_window_to_png", return_value=png_data):
                r_multi = _call_tool(screen_capture_tools.word_screen_capture(
                    output_path=base_out, pages=[1, 3],
                ))
                r_single = _call_tool(screen_capture_tools.word_screen_capture(
                    output_path=os.path.join(tmpdir, "single.png"), page=2,
                ))

            self.assertTrue(r_multi.get("success"), r_multi)
            self.assertEqual(r_multi["count"], 2)
            self.assertEqual([c["page"] for c in r_multi["captures"]], [1, 3])
            self.assertTrue(r_multi["captures"][0]["path"].endswith("shot_p1.png"))
            self.assertTrue(r_multi["captures"][1]["path"].endswith("shot_p3.png"))
            self.assertTrue(os.path.isfile(r_multi["captures"][0]["path"]))
            self.assertTrue(os.path.isfile(r_multi["captures"][1]["path"]))
            self.assertEqual(mock_sleep.call_count, 3)
            self.assertTrue(r_single.get("success"), r_single)
            self.assertEqual(r_single["page"], 2)
            goto_counts = [c.kwargs["Count"] for c in app.Selection.GoTo.call_args_list]
            self.assertEqual(goto_counts, [1, 3, 2])

            # Verify _CAPTURE_LOCK prevents concurrent capture overlap
            active_workers = 0
            max_overlap = 0
            guard = threading.Lock()

            def _slow_capture(_hwnd):
                nonlocal active_workers, max_overlap
                with guard:
                    active_workers += 1
                    max_overlap = max(max_overlap, active_workers)
                time.sleep(0.05)
                with guard:
                    active_workers -= 1
                return png_data

            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.tools.screen_capture_tools.time.sleep"), \
                 patch("word_document_server.tools.screen_capture_tools._capture_window_to_png", side_effect=_slow_capture):
                t1 = threading.Thread(target=lambda: asyncio.run(
                    screen_capture_tools.word_screen_capture(output_path=os.path.join(tmpdir, "t1.png"), page=1)
                ))
                t2 = threading.Thread(target=lambda: asyncio.run(
                    screen_capture_tools.word_screen_capture(output_path=os.path.join(tmpdir, "t2.png"), page=2)
                ))
                t1.start()
                t2.start()
                t1.join()
                t2.join()
            self.assertEqual(max_overlap, 1)

    def test_v23_list_open_broken_collection_fallback_and_errors(self):
        from word_document_server.core import word_com
        from word_document_server.tools import live_read_tools

        class com_error(Exception):
            pass

        missing_member = com_error(
            -2147352567, "Exception occurred.",
            (0, "Microsoft Word", "The requested member of the collection does not exist.", "", 0, -2146822347),
            None,
        )

        # Case A: Documents(1) fails in /Automation -Embedding / Compatibility Mode, ActiveDocument works
        app, _ = self._mock_com()
        active_doc = MagicMock()
        active_doc.Name = "skripsi.docx"
        active_doc.FullName = r"D:\docs\skripsi.docx"
        active_doc.Saved = True
        active_doc.TrackRevisions = False
        active_doc.ComputeStatistics.return_value = 12
        app.ActiveDocument = active_doc
        docs_col = MagicMock()
        docs_col.Count = 1
        docs_col.side_effect = missing_member
        docs_col.__iter__.side_effect = lambda: iter([])
        app.Documents = docs_col

        with patch("word_document_server.core.word_com.get_word_app", return_value=app):
            r_list = _call_tool(live_read_tools.word_live_list_open())
            found = word_com.find_document(app, "skripsi.docx")

        self.assertTrue(r_list.get("success"), r_list)
        self.assertEqual(r_list["count"], 1)
        self.assertEqual(r_list["documents"][0]["name"], "skripsi.docx")
        self.assertTrue(r_list["documents"][0]["active"])
        self.assertIs(found, active_doc)

        # Case B: Documents(1) succeeds and matches ActiveDocument -> deduplicated to count == 1
        docs_ok = MagicMock()
        docs_ok.Count = 1
        docs_ok.side_effect = lambda idx: active_doc
        app.Documents = docs_ok
        with patch("word_document_server.core.word_com.get_word_app", return_value=app):
            r_dedup = _call_tool(live_read_tools.word_live_list_open())
        self.assertEqual(r_dedup["count"], 1)

        # Case C: Both Documents(1) and ActiveDocument fail -> structured COM error
        app_bad, _ = self._mock_com()
        type(app_bad).ActiveDocument = property(lambda self: (_ for _ in ()).throw(missing_member))
        docs_bad = MagicMock()
        docs_bad.Count = 1
        docs_bad.side_effect = missing_member
        docs_bad.__iter__.side_effect = lambda: iter([])
        app_bad.Documents = docs_bad
        with patch("word_document_server.core.word_com.get_word_app", return_value=app_bad):
            r_err = _call_tool(live_read_tools.word_live_list_open())
        self.assertEqual(r_err["context"], "word_live_list_open")
        self.assertEqual(r_err["hresult"], "0x800a1735")
        self.assertIn("requested member", r_err["error"])

    def test_v23_manage_style_existing_list_template_and_unnumbered_warning(self):
        app, doc = self._mock_com()
        pt_cm = 72.0 / 2.54

        lv1 = SimpleNamespace(TrailingCharacter=0, NumberPosition=0.0, TextPosition=28.0, TabPosition=28.0, LinkedStyle="")
        lv2 = SimpleNamespace(TrailingCharacter=0, NumberPosition=0.0, TextPosition=28.0, TabPosition=28.0, LinkedStyle="")
        lt_existing = MagicMock()
        lt_existing.ListLevels.side_effect = lambda lvl: lv1 if lvl == 1 else lv2

        def _make_heading_style(name, level, outline, pbb):
            s = MagicMock()
            s.NameLocal = name
            s.BuiltIn = True
            s.Type = 1
            s.ListTemplate = lt_existing
            s.ListLevelNumber = level
            s.Font = SimpleNamespace(Name="Times New Roman", Size=12.0, Bold=True, Italic=False, Underline=0, Color=0)
            s.ParagraphFormat = SimpleNamespace(
                Alignment=0, LineSpacingRule=0, LineSpacing=12.0,
                SpaceBefore=0.0, SpaceAfter=0.0, FirstLineIndent=-28.0,
                LeftIndent=28.0, KeepWithNext=True, KeepTogether=False,
                OutlineLevel=outline, PageBreakBefore=pbb, TabStops=MagicMock(),
            )

            # Simulate Word COM resetting style ParagraphFormat when LinkToListTemplate runs
            def _relink(ListTemplate=None, ListLevelNumber=None):
                s.ParagraphFormat.OutlineLevel = 10
                s.ParagraphFormat.PageBreakBefore = False
                s.ParagraphFormat.LeftIndent = 28.0
                s.ParagraphFormat.FirstLineIndent = -28.0

            s.LinkToListTemplate.side_effect = _relink
            return s

        s_h1 = _make_heading_style("Heading 1", 1, outline=1, pbb=True)
        s_h2 = _make_heading_style("Heading 2", 2, outline=2, pbb=False)

        s_body = MagicMock()
        s_body.NameLocal = "BodyPlain"
        s_body.BuiltIn = False
        s_body.Type = 1
        s_body.ListTemplate = None
        s_body.Font = SimpleNamespace(Name="Calibri", Size=11.0, Bold=False, Italic=False, Underline=0, Color=0)
        s_body.ParagraphFormat = SimpleNamespace(
            Alignment=0, LineSpacingRule=0, LineSpacing=12.0,
            SpaceBefore=0.0, SpaceAfter=0.0, FirstLineIndent=14.0,
            LeftIndent=7.0, KeepWithNext=False, KeepTogether=False,
            OutlineLevel=10, TabStops=MagicMock(),
        )
        style_map = {"Heading 1": s_h1, "Heading 2": s_h2, "BodyPlain": s_body}
        doc.Styles.side_effect = lambda name: style_map[name]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_h1_a = _call_tool(live_tools.word_live_manage_style(
                action="update",
                style_name="Heading 1",
                number_position_cm=0,
                text_position_cm=1.27,
                trailing_character="tab",
            ))
            r_h1_b = _call_tool(live_tools.word_live_manage_style(
                action="update",
                style_name="Heading 1",
                number_position_cm=0,
                text_position_cm=2.5,
                trailing_character="tab",
            ))
            r_h2 = _call_tool(live_tools.word_live_manage_style(
                action="update",
                style_name="Heading 2",
                number_position_cm=0,
                text_position_cm=1.0,
                trailing_character="none",
            ))
            self.assertEqual(lv2.TrailingCharacter, 2)
            self.assertEqual(lv2.TabPosition, 0)
            # Partial update on Heading 2: re-set non-zero NumberPosition + tab, then pass ONLY text_position_cm
            lv2.NumberPosition = 0.5 * pt_cm
            lv2.TrailingCharacter = 0
            r_h2_partial = _call_tool(live_tools.word_live_manage_style(
                action="update",
                style_name="Heading 2",
                text_position_cm=1.27,
            ))
            r_plain = _call_tool(live_tools.word_live_manage_style(
                action="update",
                style_name="BodyPlain",
                trailing_character="none",
                number_position_cm=0.5,
            ))

        self.assertTrue(r_h1_a.get("success"), r_h1_a)
        self.assertAlmostEqual(r_h1_a["style"]["paragraph"]["left_indent"], 1.27 * pt_cm, places=2)
        self.assertAlmostEqual(r_h1_a["style"]["paragraph"]["first_line_indent"], -1.27 * pt_cm, places=2)
        self.assertTrue(r_h1_b.get("success"), r_h1_b)
        self.assertNotIn("warnings", r_h1_b)
        self.assertEqual(lv1.TrailingCharacter, 0)
        self.assertEqual(lv1.NumberPosition, 0.0)
        self.assertAlmostEqual(lv1.TextPosition, 2.5 * pt_cm, places=2)
        self.assertAlmostEqual(lv1.TabPosition, 2.5 * pt_cm, places=2)
        self.assertEqual(lv1.LinkedStyle, "Heading 1")
        s_h1.LinkToListTemplate.assert_called_with(ListTemplate=lt_existing, ListLevelNumber=1)
        self.assertAlmostEqual(s_h1.ParagraphFormat.LeftIndent, 2.5 * pt_cm, places=2)
        self.assertAlmostEqual(s_h1.ParagraphFormat.FirstLineIndent, -2.5 * pt_cm, places=2)
        self.assertEqual(s_h1.ParagraphFormat.OutlineLevel, 1)
        self.assertTrue(s_h1.ParagraphFormat.PageBreakBefore)

        self.assertTrue(r_h2.get("success"), r_h2)
        self.assertAlmostEqual(r_h2["style"]["paragraph"]["left_indent"], 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(r_h2["style"]["paragraph"]["first_line_indent"], -1.0 * pt_cm, places=2)
        s_h2.LinkToListTemplate.assert_called_with(ListTemplate=lt_existing, ListLevelNumber=2)

        self.assertTrue(r_h2_partial.get("success"), r_h2_partial)
        self.assertAlmostEqual(lv2.NumberPosition, 0.5 * pt_cm, places=2)
        self.assertAlmostEqual(lv2.TextPosition, 1.27 * pt_cm, places=2)
        self.assertAlmostEqual(lv2.TabPosition, 1.27 * pt_cm, places=2)
        self.assertAlmostEqual(s_h2.ParagraphFormat.LeftIndent, 1.27 * pt_cm, places=2)
        self.assertAlmostEqual(s_h2.ParagraphFormat.FirstLineIndent, (0.5 - 1.27) * pt_cm, places=2)

        self.assertTrue(r_plain.get("success"), r_plain)
        self.assertIn("warnings", r_plain)
        self.assertIn("ListTemplate", r_plain["warnings"][0])
        self.assertIn("trailing_character", r_plain["warnings"][0])
        s_body.LinkToListTemplate.assert_not_called()
        self.assertEqual(s_body.ParagraphFormat.LeftIndent, 7.0)
        self.assertEqual(s_body.ParagraphFormat.FirstLineIndent, 14.0)

    def test_v231_setup_heading_numbering_alpha_positions_and_strip_letters(self):
        app, doc = self._mock_com()
        pt_cm = 72.0 / 2.54

        lvs = {
            1: SimpleNamespace(NumberFormat="", NumberStyle=0, StartAt=1, Alignment=0, TrailingCharacter=0, NumberPosition=0.0, TextPosition=0.0, TabPosition=0.0, LinkedStyle=""),
            2: SimpleNamespace(NumberFormat="", NumberStyle=0, StartAt=1, Alignment=0, TrailingCharacter=0, NumberPosition=0.0, TextPosition=0.0, TabPosition=0.0, LinkedStyle=""),
            3: SimpleNamespace(NumberFormat="", NumberStyle=0, StartAt=1, Alignment=0, TrailingCharacter=0, NumberPosition=0.0, TextPosition=0.0, TabPosition=0.0, LinkedStyle=""),
        }
        lt = MagicMock()
        lt.ListLevels.side_effect = lambda lvl: lvs[lvl]
        doc.ListTemplates.Add.return_value = lt

        def _make_style(name, outline, pbb):
            s = MagicMock()
            s.NameLocal = name
            s.ParagraphFormat = SimpleNamespace(
                OutlineLevel=outline, PageBreakBefore=pbb,
                LeftIndent=28.0, FirstLineIndent=-28.0,
                Alignment=0, SpaceBefore=0.0, SpaceAfter=0.0,
                LineSpacingRule=0, LineSpacing=12.0,
                KeepWithNext=False, KeepTogether=False,
            )

            def _relink(ListTemplate=None, ListLevelNumber=None):
                s.ParagraphFormat.OutlineLevel = 10
                s.ParagraphFormat.PageBreakBefore = False
                s.ParagraphFormat.LeftIndent = 28.0
                s.ParagraphFormat.FirstLineIndent = -28.0

            s.LinkToListTemplate.side_effect = _relink
            return s

        styles_map = {
            -2: _make_style("Heading 1", outline=1, pbb=True),
            -3: _make_style("Heading 2", outline=2, pbb=False),
            -4: _make_style("Heading 3", outline=3, pbb=False),
        }
        doc.Styles.side_effect = lambda sid: styles_map[sid]

        texts = {
            1: "A. Judul Utama\r",
            2: "II. Tinjauan Pustaka\r",
            3: "b) Sub Bagian\r",
            4: "A Study Case\r",
            5: "API Gateway\r",
        }
        deleted_spans = []
        paras = {}
        for idx, txt in texts.items():
            p = MagicMock()
            p.Range.Text = txt
            p.Range.Start = idx * 100
            p.Range.End = idx * 100 + len(txt)
            p.Style.NameLocal = "Normal"
            p.Format.PageBreakBefore = (idx == 1)
            paras[idx] = p

        doc.Paragraphs.Count = len(paras)
        doc.Paragraphs.side_effect = lambda idx: paras[idx]

        def _range(s, e):
            r = MagicMock()
            r.Start = s
            r.End = e
            r.Delete.side_effect = lambda: deleted_spans.append((s, e, texts[s // 100][s % 100:e % 100]))
            return r

        doc.Range.side_effect = _range

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            res = _call_tool(live_tools.word_live_setup_heading_numbering(
                h1_paragraphs=[1, 2, 4, 5],
                h2_paragraphs=[3],
                h1_number_style="uppercase_letter",
                h2_number_style="arabic",
                h1_number_position_cm=0.0,
                h1_text_position_cm=1.0,
                h2_number_position_cm=0.5,
                h2_text_position_cm=1.5,
                trailing_character="tab",
                strip_manual_numbers=True,
            ))

        self.assertTrue(res.get("success"), res)
        self.assertEqual(lvs[1].NumberStyle, 3)  # uppercase_letter
        self.assertEqual(lvs[2].NumberStyle, 0)  # arabic
        self.assertAlmostEqual(lvs[1].TextPosition, 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(lvs[1].TabPosition, 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(lvs[2].NumberPosition, 0.5 * pt_cm, places=2)
        self.assertAlmostEqual(lvs[2].TextPosition, 1.5 * pt_cm, places=2)
        self.assertAlmostEqual(styles_map[-2].ParagraphFormat.LeftIndent, 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(styles_map[-2].ParagraphFormat.FirstLineIndent, -1.0 * pt_cm, places=2)
        self.assertEqual(styles_map[-2].ParagraphFormat.OutlineLevel, 1)
        self.assertTrue(styles_map[-2].ParagraphFormat.PageBreakBefore)
        self.assertAlmostEqual(styles_map[-3].ParagraphFormat.LeftIndent, 1.5 * pt_cm, places=2)
        self.assertAlmostEqual(styles_map[-3].ParagraphFormat.FirstLineIndent, (0.5 - 1.5) * pt_cm, places=2)
        self.assertEqual(styles_map[-3].ParagraphFormat.OutlineLevel, 2)
        styles_map[-2].LinkToListTemplate.assert_called_once_with(ListTemplate=lt, ListLevelNumber=1)
        styles_map[-3].LinkToListTemplate.assert_called_once_with(ListTemplate=lt, ListLevelNumber=2)

        # Stripped only delimiter-terminated prefixes, leaving ordinary words untouched
        self.assertEqual(res["stripped"], 3)
        self.assertEqual([d[2] for d in deleted_spans], ["A. ", "II. ", "b) "])

    def test_v231_apply_list_multilevel_continue_previous_and_cm_indents(self):
        app, doc = self._mock_com()
        pt_cm = 72.0 / 2.54

        prev_lv1 = SimpleNamespace(
            NumberFormat="%1.", NumberStyle=3, StartAt=1,
            TrailingCharacter=0, NumberPosition=0.0, TextPosition=18.0, TabPosition=18.0,
        )
        prev_lt = MagicMock()
        prev_lt.OutlineNumbered = True
        prev_lt.ListLevels.side_effect = lambda lvl: prev_lv1

        p1 = MagicMock()
        p1.Range.ListFormat.ListTemplate = prev_lt
        p1.Range.ListFormat.ListType = 4
        p1.Range.Start, p1.Range.End = 0, 10
        p2 = MagicMock()
        p2.Range.ListFormat.ListTemplate = None
        p2.Range.ListFormat.ListType = 0
        p2.Range.Start, p2.Range.End = 10, 20
        p3 = MagicMock()
        p3.Range.ListFormat.ListTemplate = None
        p3.Range.ListFormat.ListType = 0
        p3.Range.Start, p3.Range.End = 20, 30
        p3.Format = SimpleNamespace(LeftIndent=28.0, FirstLineIndent=-28.0)

        paras = {1: p1, 2: p2, 3: p3}
        doc.Paragraphs.Count = 3
        doc.Paragraphs.side_effect = lambda idx: paras[idx]
        applied_rng = MagicMock()
        doc.Range.return_value = applied_rng

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_reuse = _call_tool(live_tools.word_live_apply_list(
                start_paragraph=3, end_paragraph=3,
                list_type="multilevel", continue_previous=True,
                number_position_cm=0.2, text_position_cm=1.0, trailing_character="tab",
            ))

        self.assertTrue(r_reuse.get("success"), r_reuse)
        self.assertTrue(r_reuse.get("reused_previous_template"))
        self.assertNotIn("warnings", r_reuse)
        doc.ListTemplates.Add.assert_not_called()
        # Preserved existing NumberFormat/NumberStyle on reused template
        self.assertEqual(prev_lv1.NumberFormat, "%1.")
        self.assertEqual(prev_lv1.NumberStyle, 3)
        self.assertAlmostEqual(prev_lv1.NumberPosition, 0.2 * pt_cm, places=2)
        self.assertAlmostEqual(prev_lv1.TextPosition, 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(prev_lv1.TabPosition, 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(p3.Format.LeftIndent, 1.0 * pt_cm, places=2)
        self.assertAlmostEqual(p3.Format.FirstLineIndent, (0.2 - 1.0) * pt_cm, places=2)
        applied_rng.ListFormat.ApplyListTemplateWithLevel.assert_called_once_with(
            ListTemplate=prev_lt, ContinuePreviousList=True, ApplyTo=2, DefaultListBehavior=0,
        )

        # Fallback when no previous compatible list exists + explicit start_at disables ContinuePreviousList
        p1.Range.ListFormat.ListTemplate = None
        p1.Range.ListFormat.ListType = 0
        new_lv1 = SimpleNamespace(
            NumberFormat="", NumberStyle=0, StartAt=1, Alignment=0,
            TrailingCharacter=0, NumberPosition=0.0, TextPosition=0.0, TabPosition=0.0,
        )
        new_lt = MagicMock()
        new_lt.ListLevels.return_value = new_lv1
        doc.ListTemplates.Add.return_value = new_lt
        applied_rng.reset_mock()
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_fallback = _call_tool(live_tools.word_live_apply_list(
                start_paragraph=2, end_paragraph=2,
                list_type="multilevel", continue_previous=True,
                number_format={1: "%1."}, start_at={1: 4},
                trailing_character="space",
            ))

        self.assertTrue(r_fallback.get("success"), r_fallback)
        self.assertFalse(r_fallback.get("reused_previous_template"))
        self.assertIn("warnings", r_fallback)
        doc.ListTemplates.Add.assert_called_once()
        self.assertEqual(new_lv1.StartAt, 4)
        self.assertEqual(new_lv1.TrailingCharacter, 1)
        self.assertEqual(new_lv1.TabPosition, 0.0)
        applied_rng.ListFormat.ApplyListTemplateWithLevel.assert_called_once_with(
            ListTemplate=new_lt, ContinuePreviousList=False, ApplyTo=2, DefaultListBehavior=0,
        )

    def test_v231_insert_paragraphs_batch_descending_and_screen_updating(self):
        app, doc = self._mock_com()
        app.ScreenUpdating = True
        doc.Content.End = 40
        doc.Paragraphs.Count = 4

        events = []
        paras = {}
        for idx in range(1, 5):
            p = MagicMock()
            p.Range.Start = (idx - 1) * 10
            p.Range.End = idx * 10
            paras[idx] = p
        doc.Paragraphs.side_effect = lambda idx: paras[idx]

        def _range(s, e):
            r = MagicMock()
            r.Start = s
            r.End = e
            r.Style = None
            r.Paragraphs.return_value = SimpleNamespace(Range=SimpleNamespace(End=e + 1))

            def _ins_after(txt):
                events.append(("after", s, txt, r.Style))
                r.End = s + len(txt)

            def _ins_before():
                events.append(("before_mark", s))

            r.InsertAfter.side_effect = _ins_after
            r.InsertParagraphBefore.side_effect = _ins_before
            return r

        doc.Range.side_effect = _range

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            # Invalid operation must abort BEFORE any mutation
            r_bad = _call_tool(live_tools.word_live_insert_paragraphs(
                operations=[
                    {"target_paragraph_index": 2, "paragraphs": ["OK"], "position": "after"},
                    {"target_paragraph_index": 99, "paragraphs": ["Bad"], "position": "after"},
                ]
            ))
            self.assertIn("error", r_bad)
            self.assertEqual(len(events), 0)
            mock_undo.assert_not_called()

            r_ok = _call_tool(live_tools.word_live_insert_paragraphs(
                operations=[
                    {"target_paragraph_index": 2, "paragraphs": ["B1"], "position": "before", "style": "Normal"},
                    {"target_paragraph_index": 2, "paragraphs": ["A1"], "position": "after", "style": "Quote"},
                    {"target_paragraph_index": 3, "paragraphs": ["C1"], "position": "after"},
                    {"target_paragraph_index": 2, "paragraphs": ["A2"], "position": "after", "style": "Quote"},
                ],
                suppress_screen_update=True,
            ))

        self.assertTrue(r_ok.get("success"), r_ok)
        self.assertEqual(r_ok["operations_executed"], 4)
        self.assertEqual(r_ok["paragraphs_inserted"], 4)
        mock_undo.assert_called_once_with(app, "MCP: Batch Insert Paragraphs", doc)
        self.assertTrue(app.ScreenUpdating)
        # Execution order: idx 3 after -> idx 2 after (op 3 then op 1 to preserve order) -> idx 2 before
        exec_order = [(r["operation_index"], r["target_paragraph_index"], r["position"], r["style"]) for r in r_ok["results"]]
        self.assertEqual(exec_order, [
            (2, 3, "after", "Normal"),
            (3, 2, "after", "Quote"),
            (1, 2, "after", "Quote"),
            (0, 2, "before", "Normal"),
        ])

    def test_v231_delete_text_batch_operations_and_paragraph_indices(self):
        app, doc = self._mock_com()
        app.ScreenUpdating = True
        doc.Content.End = 50
        doc.Tables.Count = 0

        paras = {
            1: MagicMock(Range=SimpleNamespace(Start=0, End=10)),
            2: MagicMock(Range=SimpleNamespace(Start=10, End=20)),
            3: MagicMock(Range=SimpleNamespace(Start=20, End=30)),
            4: MagicMock(Range=SimpleNamespace(Start=30, End=40)),
            5: MagicMock(Range=SimpleNamespace(Start=40, End=50)),
        }
        doc.Paragraphs.Count = 5
        doc.Paragraphs.side_effect = lambda idx: paras[idx]

        deleted = []

        def _range(s, e):
            r = MagicMock()
            r.Start = s
            r.End = e
            r.Delete.side_effect = lambda: deleted.append((s, e))
            return r

        doc.Range.side_effect = _range

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            r_bad = _call_tool(live_tools.word_live_delete_text(
                paragraph_indices=[2, 99],
            ))
            self.assertIn("error", r_bad)
            mock_undo.assert_not_called()

            # Combine overlapping ops (5-15 merges with para 2 = 10-20 -> 5-20), para 4 (30-40), and protected final para 5
            r_ok = _call_tool(live_tools.word_live_delete_text(
                operations=[{"start": 5, "end": 15}, {"start": 49, "end": 50}],
                paragraph_indices=[2, 4, 5],
                suppress_screen_update=True,
            ))

        self.assertTrue(r_ok.get("success"), r_ok)
        self.assertEqual(deleted, [(30, 40), (5, 20)])
        self.assertEqual(r_ok["ranges_deleted"], 2)
        self.assertEqual(r_ok["deleted_ranges"], ["30-40", "5-20"])
        self.assertEqual(len(r_ok["skipped"]), 2)
        self.assertIn("warnings", r_ok)
        mock_undo.assert_called_once_with(app, "MCP: Batch Delete Text", doc)
        self.assertTrue(app.ScreenUpdating)

    def test_v231_replace_text_delete_empty_paragraph_and_guards(self):
        app, doc = self._mock_com()
        doc.TrackRevisions = False
        doc.Shapes = []
        doc.Content.End = 100

        deleted_labels = []

        def _make_para(label, start, end, text, in_table=False):
            p = MagicMock()
            p.Range.Start = start
            p.Range.End = end
            p.Range.Text = text
            p.Range.Information.return_value = in_table
            p.Range.Delete.side_effect = lambda: deleted_labels.append(label)
            return p

        p_empty_a = _make_para("empty_a", 0, 1, "\r", in_table=False)
        p_text = _make_para("text", 10, 20, "Keep me\r", in_table=False)
        p_sec = _make_para("sec", 30, 32, "\x0c\r", in_table=False)
        p_tbl = _make_para("tbl", 40, 42, "\r\x07", in_table=True)
        p_empty_b = _make_para("empty_b", 50, 51, "\r", in_table=False)
        p_final = _make_para("final", 99, 100, "\r", in_table=False)
        candidates = [p_empty_a, p_text, p_sec, p_tbl, p_empty_b, p_final]

        story = MagicMock()
        story.StoryType = 1
        story.NextStoryRange = None
        story.ShapeRange.Count = 0
        dup = MagicMock()
        dup._idx = 0

        def _exec(**kwargs):
            if dup._idx >= len(candidates):
                return False
            dup._cur = candidates[dup._idx]
            dup._idx += 1
            dup.Start = dup._cur.Range.Start
            dup.End = dup._cur.Range.Start + 1
            return True

        dup.Find.Execute.side_effect = _exec
        dup.Paragraphs.side_effect = lambda _i: dup._cur
        story.Duplicate = dup
        doc.StoryRanges = [story]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_del = _call_tool(live_tools.word_live_replace_text(
                find_text="^m", replace_text="", delete_empty_paragraph=True,
            ))

        self.assertTrue(r_del.get("success"), r_del)
        self.assertEqual(r_del["empty_paragraphs_deleted"], 2)
        # Deleted descending: empty_b before empty_a; text, section break, table cell, final para kept
        self.assertEqual(deleted_labels, ["empty_b", "empty_a"])

        # Track Changes active -> skip physical deletion with warning
        deleted_labels.clear()
        dup._idx = 0
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_tc = _call_tool(live_tools.word_live_replace_text(
                find_text="^m", replace_text="", replace_all=False,
                track_changes=True, delete_empty_paragraph=True,
            ))
        self.assertTrue(r_tc.get("success"), r_tc)
        self.assertEqual(r_tc["empty_paragraphs_deleted"], 0)
        self.assertEqual(deleted_labels, [])
        self.assertIn("warnings", r_tc)

    def test_v231_get_paragraph_format_compact_preset_and_tab_dedup(self):
        from word_document_server.tools import live_read_tools

        app, doc = self._mock_com()
        long_text = "Heading text " + ("X" * 80) + "\r"
        p = MagicMock()
        p.Range.Text = long_text
        p.Range.Start = 0
        p.Range.End = len(long_text)
        p.Range.Style = "Heading 1"
        p.Range.Font.Name = "Times New Roman"
        p.Range.Font.Size = 12
        p.Range.Font.Bold = True
        p.Range.Font.Italic = False
        p.Range.Font.Color = 0
        p.Range.HighlightColorIndex = 0
        p.Range.Information.return_value = False
        p.Range.Cells.Count = 0
        p.Format = SimpleNamespace(
            Alignment=0, SpaceBefore=12.0, SpaceAfter=0.0,
            LineSpacing=12.0, LineSpacingRule=0,
            PageBreakBefore=True, KeepWithNext=False, KeepTogether=False,
            LeftIndent=36.0, FirstLineIndent=-36.0,
            TabStops=[
                SimpleNamespace(CustomTab=True, Position=36.0, Alignment=6, Leader=0),
                SimpleNamespace(CustomTab=True, Position=36.0001, Alignment=6, Leader=0),
                SimpleNamespace(CustomTab=True, Position=144.0, Alignment=2, Leader=1),
            ],
        )
        p.Range.ListFormat = SimpleNamespace(ListType=0)

        doc.Paragraphs.Count = 1
        doc.Paragraphs.return_value = p
        span = MagicMock()
        span.Paragraphs = [p]
        doc.Range.return_value = span

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_compact = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=1, compact=True,
            ))
            r_tabs = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=1, compact=True,
                fields=["index", "tab_stops"],
            ))

        self.assertTrue(r_compact.get("success"), r_compact)
        item = r_compact["paragraphs"][0]
        # 50-char preview + "..."
        self.assertEqual(len(item["text_preview"]), 53)
        self.assertEqual(item["style"], "Heading 1")
        self.assertEqual(item["space_before_pt"], 12.0)
        self.assertTrue(item["page_break_before"])
        self.assertEqual(item["left_indent_pt"], 36.0)
        self.assertEqual(item["first_line_indent_pt"], -36.0)
        # Default/zero/excluded fields omitted
        self.assertNotIn("tab_stops", item)
        self.assertNotIn("font_name", item)
        self.assertNotIn("char_start", item)
        self.assertNotIn("space_after_pt", item)
        self.assertNotIn("keep_with_next", item)

        # Explicit fields=["index", "tab_stops"] still returns deduplicated tab stops
        tabs = r_tabs["paragraphs"][0]["tab_stops"]
        self.assertEqual(len(tabs), 2)
        self.assertAlmostEqual(tabs[0]["position_pt"], 36.0, places=2)
        self.assertEqual(tabs[0]["alignment"], "list")
        self.assertEqual(tabs[1]["alignment"], "right")

    def test_v240_audit_document_flat_opc_xml(self):
        from word_document_server.tools import live_read_tools

        xml = """<?xml version="1.0" encoding="UTF-8"?>
        <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
          <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">
            <pkg:xmlData>
              <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                  <w:name w:val="Normal"/>
                  <w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="24"/></w:rPr>
                </w:style>
                <w:style w:type="table" w:styleId="TableGrid">
                  <w:name w:val="Table Grid"/>
                  <w:tblPr>
                    <w:tblBorders>
                      <w:top w:val="single"/>
                      <w:left w:val="single"/>
                      <w:bottom w:val="single"/>
                      <w:right w:val="single"/>
                      <w:insideH w:val="single"/>
                      <w:insideV w:val="single"/>
                    </w:tblBorders>
                  </w:tblPr>
                </w:style>
              </w:styles>
            </pkg:xmlData>
          </pkg:part>
          <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
            <pkg:xmlData>
              <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                          xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                <w:body>
                  <w:p>
                    <w:pPr><w:shd w:fill="EFEFEF"/></w:pPr>
                    <w:r>
                      <w:rPr><w:color w:val="1F4E79"/><w:highlight w:val="yellow"/></w:rPr>
                      <w:t>Colored text</w:t>
                    </w:r>
                    <w:r>
                      <w:drawing>
                        <wp:inline>
                          <wp:extent cx="6480000" cy="1800000"/>
                          <a:srcRect l="10000" r="0" t="0" b="0"/>
                        </wp:inline>
                      </w:drawing>
                    </w:r>
                  </w:p>
                  <w:tbl>
                    <w:tblPr>
                      <w:tblW w:w="10000" w:type="dxa"/>
                      <w:tblBorders><w:top w:val="single"/></w:tblBorders>
                    </w:tblPr>
                    <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>H1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>H2</w:t></w:r></w:p></w:tc></w:tr>
                    <w:tr><w:tc><w:p><w:r><w:t>C1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>C2</w:t></w:r></w:p></w:tc></w:tr>
                  </w:tbl>
                  <w:tbl>
                    <w:tblPr>
                      <w:tblStyle w:val="TableGrid"/>
                      <w:tblW w:w="5000" w:type="dxa"/>
                    </w:tblPr>
                    <w:tr><w:tc><w:p><w:r><w:t>StyleBorder</w:t></w:r></w:p></w:tc></w:tr>
                  </w:tbl>
                  <w:tbl>
                    <w:tblPr>
                      <w:tblStyle w:val="TableGrid"/>
                      <w:tblW w:w="5000" w:type="dxa"/>
                      <w:tblBorders>
                        <w:top w:val="nil"/>
                        <w:left w:val="nil"/>
                        <w:bottom w:val="nil"/>
                        <w:right w:val="nil"/>
                        <w:insideH w:val="nil"/>
                        <w:insideV w:val="nil"/>
                      </w:tblBorders>
                    </w:tblPr>
                    <w:tr><w:tc><w:p><w:r><w:t>NoBorder</w:t></w:r></w:p></w:tc></w:tr>
                  </w:tbl>
                  <w:p>
                    <w:pPr>
                      <w:sectPr>
                        <w:pgSz w:w="11906" w:h="16838"/>
                        <w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/>
                        <w:titlePg/>
                        <w:cols w:num="1"/>
                      </w:sectPr>
                    </w:pPr>
                  </w:p>
                  <w:p>
                    <w:r>
                      <w:drawing>
                        <wp:anchor><wp:extent cx="1800000" cy="900000"/></wp:anchor>
                      </w:drawing>
                    </w:r>
                  </w:p>
                  <w:sectPr>
                    <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
                    <w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440" w:header="720" w:footer="720"/>
                    <w:cols w:num="2"/>
                  </w:sectPr>
                </w:body>
              </w:document>
            </pkg:xmlData>
          </pkg:part>
        </pkg:package>"""

        app, doc = self._mock_com()
        doc.Name = "Document1"
        doc.WordOpenXML = xml
        doc.ComputeStatistics.return_value = 3
        doc.Paragraphs.Count = 7

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            res = _call_tool(live_read_tools.word_live_audit_document())

        self.assertTrue(res.get("success"), res)
        self.assertEqual(res["document"], "Document1")
        self.assertEqual(res["pages"], 3)
        self.assertEqual(res["sections_count"], 2)
        self.assertEqual(res["tables"], 3)
        self.assertEqual(res["images"], 2)
        self.assertEqual(res["sections"][0]["orientation"], "portrait")
        self.assertTrue(res["sections"][0]["different_first_page"])
        self.assertEqual(res["sections"][1]["orientation"], "landscape")
        self.assertEqual(res["sections"][1]["columns"], 2)
        self.assertEqual(res["fonts"][0]["name"], "Times New Roman")
        self.assertEqual(res["font_sizes_pt"], [12.0])
        self.assertEqual(res["colors"]["text_colors"][0]["color"], "#1F4E79")
        self.assertEqual(res["colors"]["shading_colors"][0]["color"], "#EFEFEF")
        self.assertEqual(res["colors"]["highlight_colors"][0]["color"], "yellow")
        self.assertTrue(res["table_summaries"][0]["repeat_header_row"])
        self.assertTrue(res["table_summaries"][0]["exceeds_content_width"])
        self.assertTrue(res["table_summaries"][0]["has_borders"])
        self.assertTrue(res["table_summaries"][1]["has_borders"])   # inherited from TableGrid style
        self.assertFalse(res["table_summaries"][2]["has_borders"])  # direct tblBorders overridden to nil
        self.assertTrue(res["image_summaries"][0]["has_crop"])
        self.assertTrue(res["image_summaries"][0]["exceeds_content_width"])
        self.assertFalse(res["image_summaries"][1]["is_inline"])
        self.assertTrue(any("Table 1" in w for w in res["warnings"]))
        self.assertTrue(any("Image 1" in w for w in res["warnings"]))

    def test_v240_diagnose_layout_xml_fast_path_toc_heading_and_fallback(self):
        from word_document_server.tools import live_read_tools

        xml = """<?xml version="1.0" encoding="UTF-8"?>
        <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
          <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">
            <pkg:xmlData>
              <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style>
                <w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/></w:style>
              </w:styles>
            </pkg:xmlData>
          </pkg:part>
          <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
            <pkg:xmlData>
              <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:body>
                  <w:p><w:r><w:t>Cover</w:t></w:r></w:p>
                  <w:p><w:pPr><w:pStyle w:val="TOCHeading"/><w:pageBreakBefore/></w:pPr><w:r><w:t>Contents</w:t></w:r></w:p>
                  <w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>""" + ("A" * 115) + """</w:t></w:r></w:p>
                  <w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>K1</w:t></w:r></w:p>
                  <w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>K2</w:t></w:r></w:p>
                  <w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>K3</w:t></w:r></w:p>
                  <w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>K4</w:t></w:r></w:p>
                  <w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>K5</w:t></w:r></w:p>
                  <w:p><w:r><w:br w:type="page"/></w:r></w:p>
                  <w:tbl>
                    <w:tr><w:tc><w:p><w:r><w:t>R1C1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>R1C2</w:t></w:r></w:p></w:tc></w:tr>
                    <w:tr><w:tc><w:p><w:r><w:t>R2C1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>R2C2</w:t></w:r></w:p></w:tc></w:tr>
                  </w:tbl>
                  <w:sectPr/>
                </w:body>
              </w:document>
            </pkg:xmlData>
          </pkg:part>
        </pkg:package>"""

        app, doc = self._mock_com()
        doc.WordOpenXML = xml
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_xml = _call_tool(live_read_tools.word_live_diagnose_layout())

        self.assertTrue(r_xml.get("success"), r_xml)
        self.assertEqual(r_xml["engine"], "xml")
        # 9 body paragraphs + 4 table cell paragraphs + 2 row-end marks = 15 (matches Word Paragraphs.Count)
        self.assertEqual(r_xml["total_paragraphs"], 15)
        self.assertEqual(sum(r_xml["style_summary"].values()), 13)  # row-end marks excluded from style_summary
        types = [iss["type"] for iss in r_xml["issues"]]
        self.assertIn("keep_with_next_chain", types)
        self.assertIn("heading_on_body_text", types)
        self.assertIn("manual_page_breaks", types)
        self.assertNotIn("page_break_before_misuse", types)

        # COM fallback (no WordOpenXML string) also ignores TOC Heading
        app2, doc2 = self._mock_com()
        p1 = MagicMock()
        p1.Format = SimpleNamespace(KeepWithNext=False, PageBreakBefore=False)
        p1.Range.Text = "Intro\r"
        p1.Range.Style = "Normal"
        p2 = MagicMock()
        p2.Format = SimpleNamespace(KeepWithNext=False, PageBreakBefore=True)
        p2.Range.Text = "Daftar Isi\r"
        p2.Range.Style = "TOC Heading"
        doc2.Paragraphs = MagicMock()
        doc2.Paragraphs.Count = 2
        doc2.Paragraphs.__iter__.side_effect = lambda: iter([p1, p2])
        doc2.Content.Duplicate.Find.Execute.return_value = False
        with patch("word_document_server.core.word_com.get_word_app", return_value=app2), \
             patch("word_document_server.core.word_com.find_document", return_value=doc2):
            r_com = _call_tool(live_read_tools.word_live_diagnose_layout())

        self.assertTrue(r_com.get("success"), r_com)
        self.assertEqual(r_com["engine"], "com_fallback")
        self.assertNotIn("page_break_before_misuse", [iss["type"] for iss in r_com["issues"]])

    def test_v240_get_paragraph_format_xml_fast_path_inheritance_and_fallback(self):
        from word_document_server.tools import live_read_tools

        xml = """<?xml version="1.0" encoding="UTF-8"?>
        <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
          <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">
            <pkg:xmlData>
              <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                  <w:name w:val="Normal"/>
                  <w:pPr><w:spacing w:after="120" w:line="360" w:lineRule="auto"/></w:pPr>
                  <w:rPr><w:rFonts w:ascii="Calibri"/><w:sz w:val="22"/></w:rPr>
                </w:style>
                <w:style w:type="paragraph" w:styleId="Heading1">
                  <w:name w:val="heading 1"/>
                  <w:basedOn w:val="Normal"/>
                  <w:pPr>
                    <w:jc w:val="center"/>
                    <w:spacing w:before="240"/>
                    <w:tabs>
                      <w:tab w:val="list" w:pos="720"/>
                      <w:tab w:val="list" w:pos="720"/>
                    </w:tabs>
                  </w:pPr>
                  <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
                </w:style>
                <w:style w:type="table" w:styleId="TableGrid">
                  <w:name w:val="Table Grid"/>
                  <w:tblPr><w:tblBorders><w:top w:val="single"/></w:tblBorders></w:tblPr>
                </w:style>
              </w:styles>
            </pkg:xmlData>
          </pkg:part>
          <pkg:part pkg:name="/word/numbering.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml">
            <pkg:xmlData>
              <w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:abstractNum w:abstractNumId="1">
                  <w:lvl w:ilvl="0">
                    <w:start w:val="1"/>
                    <w:numFmt w:val="upperLetter"/>
                    <w:lvlText w:val="%1."/>
                    <w:pPr><w:ind w:left="720" w:hanging="720"/></w:pPr>
                  </w:lvl>
                  <w:lvl w:ilvl="1">
                    <w:start w:val="1"/>
                    <w:numFmt w:val="decimal"/>
                    <w:lvlText w:val="%1.%2"/>
                    <w:pPr><w:ind w:left="1080" w:hanging="540"/></w:pPr>
                  </w:lvl>
                </w:abstractNum>
                <w:abstractNum w:abstractNumId="2">
                  <w:lvl w:ilvl="0">
                    <w:numFmt w:val="unknownCustomFmt"/>
                    <w:lvlText w:val="%1."/>
                  </w:lvl>
                </w:abstractNum>
                <w:num w:numId="5"><w:abstractNumId w:val="1"/></w:num>
                <w:num w:numId="9"><w:abstractNumId w:val="2"/></w:num>
              </w:numbering>
            </pkg:xmlData>
          </pkg:part>
          <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
            <pkg:xmlData>
              <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:body>
                  <w:p>
                    <w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr>
                    <w:r><w:t>Inherited heading text</w:t></w:r>
                  </w:p>
                  <w:p>
                    <w:pPr><w:pStyle w:val="Heading1"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="5"/></w:numPr></w:pPr>
                    <w:r><w:t>Second heading</w:t></w:r>
                  </w:p>
                  <w:p>
                    <w:pPr><w:numPr><w:ilvl w:val="1"/><w:numId w:val="5"/></w:numPr></w:pPr>
                    <w:r><w:t>Sub item</w:t></w:r>
                  </w:p>
                  <w:tbl>
                    <w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>
                    <w:tr>
                      <w:tc><w:p><w:r><w:t>Cell plain</w:t></w:r></w:p></w:tc>
                      <w:tc><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Cell heading</w:t></w:r></w:p></w:tc>
                    </w:tr>
                  </w:tbl>
                  <w:p>
                    <w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="9"/></w:numPr></w:pPr>
                    <w:r><w:t>Unresolved list</w:t></w:r>
                  </w:p>
                  <w:sectPr/>
                </w:body>
              </w:document>
            </pkg:xmlData>
          </pkg:part>
        </pkg:package>"""

        app, doc = self._mock_com()
        doc.WordOpenXML = xml
        doc.Paragraphs.Count = 7  # 3 body + 2 cells + 1 row-end mark + 1 unresolved para

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_full = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=6, exclude_tables=True,
            ))
            r_cmp = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=6, compact=True,
            ))

        self.assertTrue(r_full.get("success"), r_full)
        self.assertEqual(r_full["engine"], "xml")
        self.assertEqual(len(r_full["paragraphs"]), 3)
        p1, p2, p3 = r_full["paragraphs"]
        self.assertEqual(p1["style"], "Heading 1")
        self.assertEqual(p1["font_name"], "Calibri")  # inherited via basedOn Normal
        self.assertEqual(p1["font_size"], 14.0)
        self.assertTrue(p1["bold"])
        self.assertEqual(p1["alignment"], "center")
        self.assertEqual(p1["space_before_pt"], 12.0)
        self.assertEqual(p1["space_after_pt"], 6.0)
        self.assertEqual(p1["line_spacing_rule"], "1.5_lines")
        self.assertEqual(p1["list_type"], "upper_letter")
        self.assertEqual(p1["list_string"], "A.")
        self.assertEqual(p1["left_indent_pt"], 36.0)        # inherited from numbering.xml
        self.assertEqual(p1["first_line_indent_pt"], -36.0) # inherited hanging indent
        self.assertEqual(len(p1["tab_stops"]), 1)           # deduplicated
        self.assertEqual(p2["list_string"], "B.")
        self.assertEqual(p3["list_string"], "B.1")
        self.assertEqual(p3["left_indent_pt"], 54.0)
        self.assertEqual(p3["first_line_indent_pt"], -27.0)

        # Compact mode preserves numbering indents, list_string, table cell metadata, and table style
        self.assertEqual(r_cmp["engine"], "xml")
        cmp_by_idx = {p["index"]: p for p in r_cmp["paragraphs"]}
        self.assertNotIn("tab_stops", cmp_by_idx[1])
        self.assertEqual(cmp_by_idx[1]["list_string"], "A.")
        self.assertEqual(cmp_by_idx[1]["left_indent_pt"], 36.0)
        self.assertEqual(cmp_by_idx[1]["first_line_indent_pt"], -36.0)
        self.assertTrue(cmp_by_idx[4]["in_table"])
        self.assertEqual(cmp_by_idx[4]["table_index"], 1)
        self.assertEqual(cmp_by_idx[4]["row"], 1)
        self.assertEqual(cmp_by_idx[4]["col"], 1)
        self.assertFalse(cmp_by_idx[4].get("is_row_end_mark", False))
        self.assertEqual(cmp_by_idx[4]["style"], "Table Grid")
        self.assertTrue(cmp_by_idx[5]["in_table"])
        self.assertEqual(cmp_by_idx[5]["col"], 2)
        self.assertEqual(cmp_by_idx[5]["style"], "Heading 1")  # explicit pStyle preserved
        self.assertTrue(cmp_by_idx[6]["is_row_end_mark"])

        # Unresolved custom numFmt OR live-only field char_start must fall back to COM
        com_p = MagicMock()
        com_p.Range.Text = "Unresolved list\r"
        com_p.Range.Start = 50
        com_p.Range.End = 66
        com_p.Range.Style = "Normal"
        com_p.Range.Font.Name = "Calibri"
        com_p.Range.Font.Size = 11
        com_p.Range.Font.Bold = False
        com_p.Range.Font.Italic = False
        com_p.Range.Font.Color = 0
        com_p.Range.HighlightColorIndex = 0
        com_p.Range.ListFormat = SimpleNamespace(ListType=4, ListLevelNumber=1, ListString="1.")
        com_p.Format = SimpleNamespace(
            Alignment=0, SpaceBefore=0.0, SpaceAfter=0.0,
            LineSpacing=12.0, LineSpacingRule=0,
            PageBreakBefore=False, KeepWithNext=False, KeepTogether=False,
            LeftIndent=0.0, FirstLineIndent=0.0, TabStops=[],
        )
        span = MagicMock()
        span.Paragraphs = [com_p]
        doc.Range.return_value = span
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc):
            r_fb_char = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=1, end_paragraph=1, fields=["index", "char_start"],
            ))
            r_fb_unres = _call_tool(live_read_tools.word_live_get_paragraph_format(
                start_paragraph=7, end_paragraph=7, compact=True,
            ))
        self.assertEqual(r_fb_char["engine"], "com_fallback")
        self.assertEqual(r_fb_char["paragraphs"][0]["char_start"], 50)
        self.assertEqual(r_fb_unres["engine"], "com_fallback")
        self.assertEqual(r_fb_unres["paragraphs"][0]["list_string"], "1.")

    def test_v240_manage_images_stage_a_list_crop_layout_replace_reset_alt(self):
        import base64
        import io
        import os
        import tempfile
        from PIL import Image, ImageDraw

        # Build a 100x80 PNG with 10px white margin around a black box
        im = Image.new("RGB", (100, 80), (255, 255, 255))
        ImageDraw.Draw(im).rectangle([10, 10, 89, 69], fill=(0, 0, 0))
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        png_bytes = buf.getvalue()
        b64_png = base64.b64encode(png_bytes).decode("ascii")
        img_opc = (
            '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
            '<pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png">'
            f'<pkg:binaryData>{b64_png}</pkg:binaryData>'
            '</pkg:part></pkg:package>'
        )

        app, doc = self._mock_com()
        ps = SimpleNamespace(PageWidth=595.0, LeftMargin=72.0, RightMargin=72.0)
        doc.Sections.return_value = SimpleNamespace(PageSetup=ps)

        ishp = MagicMock()
        ishp.Type = 3
        ishp.Width = 200.0
        ishp.Height = 160.0
        ishp.ScaleWidth = 100.0
        ishp.ScaleHeight = 100.0
        ishp.Rotation = 0.0
        ishp.Title = "Old Title"
        ishp.AlternativeText = "Old Alt"
        ishp.PictureFormat = SimpleNamespace(
            CropLeft=0.0, CropRight=0.0, CropTop=0.0, CropBottom=0.0,
            Brightness=0.2, Contrast=0.8, ColorType=2,
        )
        ishp.Range.WordOpenXML = img_opc
        ishp.Range.Sections.return_value = SimpleNamespace(PageSetup=ps)
        ishp.Range.Paragraphs.return_value = _make_para("Img para")
        ishp.Range.ParagraphFormat = SimpleNamespace(Alignment=0)

        converted_shp = MagicMock()
        converted_shp.Type = 13
        converted_shp.Width = 200.0
        converted_shp.Height = 160.0
        converted_shp.WrapFormat = SimpleNamespace(Type=0)
        converted_shp.PictureFormat = SimpleNamespace(
            CropLeft=0.0, CropRight=0.0, CropTop=0.0, CropBottom=0.0,
            Brightness=0.2, Contrast=0.8, ColorType=2,
        )
        converted_shp.Name = "ConvertedPic"
        ishp.ConvertToShape.return_value = converted_shp
        converted_shp.ConvertToInlineShape.return_value = ishp

        doc.InlineShapes = [ishp]
        doc.Shapes = []

        with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as tf:
            tf.write(png_bytes)
            repl_path = tf.name

        try:
            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.core.word_com.undo_record"):
                # Upgraded list
                r_list = _call_tool(live_tools.word_live_manage_images(action="list"))
                # Crop percent & over-dimension guard
                r_crop_pct = _call_tool(live_tools.word_live_manage_images(
                    action="crop", image_index=1, crop_percent={"left": 10, "right": 10},
                ))
                r_crop_bad = _call_tool(live_tools.word_live_manage_images(
                    action="crop", image_index=1, crop_left_cm=10.0, crop_right_cm=10.0,
                ))
                # trim_whitespace via Pillow
                ishp.PictureFormat.CropLeft = 0.0
                ishp.PictureFormat.CropRight = 0.0
                r_trim = _call_tool(live_tools.word_live_manage_images(
                    action="crop", image_index=1, trim_whitespace=True, whitespace_tolerance=10,
                ))
                # set_alt_text
                r_alt = _call_tool(live_tools.word_live_manage_images(
                    action="set_alt_text", image_index=1, title="Diagram 1", alt_text="Architecture overview",
                ))
                # set_layout: inline alignment
                r_al = _call_tool(live_tools.word_live_manage_images(
                    action="set_layout", image_index=1, alignment="center",
                ))
                # set_layout: inline -> floating conversion updates index list
                def _to_shape():
                    doc.InlineShapes = []
                    doc.Shapes = [converted_shp]
                    return converted_shp
                ishp.ConvertToShape.side_effect = _to_shape
                r_flt = _call_tool(live_tools.word_live_manage_images(
                    action="set_layout", image_index=1, wrap_type="square", z_order="bring_to_front",
                ))
                # reset floating with reset_size=True
                r_rst = _call_tool(live_tools.word_live_manage_images(
                    action="reset", image_index=1, reset_size=True,
                ))
                # convert back to inline
                def _to_inline():
                    doc.Shapes = []
                    doc.InlineShapes = [ishp]
                    return ishp
                converted_shp.ConvertToInlineShape.side_effect = _to_inline
                r_inl = _call_tool(live_tools.word_live_manage_images(
                    action="set_layout", image_index=1, wrap_type="inline",
                ))
                # replace inline image preserving metadata & width
                new_ishp = MagicMock()
                new_ishp.Type = 3
                new_ishp.Width = 200.0
                new_ishp.Height = 160.0
                ishp.Range.Duplicate.InlineShapes.AddPicture.return_value = new_ishp
                r_rep = _call_tool(live_tools.word_live_manage_images(
                    action="replace", image_index=1, image_path=repl_path, keep_size=True,
                ))
        finally:
            os.unlink(repl_path)

        self.assertTrue(r_list.get("success"), r_list)
        self.assertTrue(r_list["images"][0]["is_inline"])
        self.assertAlmostEqual(r_list["images"][0]["dpi_approx"], 36.0, places=1)
        self.assertFalse(r_list["images"][0]["exceeds_content_width"])

        self.assertTrue(r_crop_pct.get("success"), r_crop_pct)
        self.assertAlmostEqual(r_crop_pct["crop_pt"]["left"], 20.0, places=1)
        self.assertIn("error", r_crop_bad)

        self.assertTrue(r_trim.get("success"), r_trim)
        self.assertAlmostEqual(ishp.PictureFormat.CropLeft, 20.0, places=1)
        self.assertAlmostEqual(ishp.PictureFormat.CropRight, 20.0, places=1)
        self.assertAlmostEqual(ishp.PictureFormat.CropTop, 20.0, places=1)
        self.assertAlmostEqual(ishp.PictureFormat.CropBottom, 20.0, places=1)

        self.assertTrue(r_alt.get("success"), r_alt)
        self.assertEqual(ishp.Title, "Diagram 1")
        self.assertEqual(ishp.AlternativeText, "Architecture overview")

        self.assertTrue(r_al.get("success"), r_al)
        self.assertEqual(ishp.Range.ParagraphFormat.Alignment, 1)

        self.assertTrue(r_flt.get("success"), r_flt)
        self.assertTrue(r_flt["converted"])
        self.assertFalse(r_flt["is_inline"])
        self.assertEqual(r_flt["new_image_index"], 1)
        self.assertEqual(converted_shp.WrapFormat.Type, 0)
        converted_shp.ZOrder.assert_called_once_with(0)

        self.assertTrue(r_rst.get("success"), r_rst)
        self.assertEqual(converted_shp.PictureFormat.Brightness, 0.5)
        self.assertEqual(converted_shp.PictureFormat.Contrast, 0.5)
        self.assertEqual(converted_shp.PictureFormat.ColorType, 1)
        converted_shp.ScaleWidth.assert_called_once_with(1.0, True)
        converted_shp.ScaleHeight.assert_called_once_with(1.0, True)

        self.assertTrue(r_inl.get("success"), r_inl)
        self.assertTrue(r_inl["converted"])
        self.assertTrue(r_inl["is_inline"])

        self.assertTrue(r_rep.get("success"), r_rep)
        self.assertEqual(new_ishp.Title, "Diagram 1")
        self.assertEqual(new_ishp.AlternativeText, "Architecture overview")
        self.assertEqual(new_ishp.Width, 200.0)

    def _make_two_image_opc_xml(self):
        import base64
        import io
        from PIL import Image

        def _png_b64(size, color):
            im = Image.new("RGB", size, color)
            buf = io.BytesIO()
            im.save(buf, format="PNG")
            raw = buf.getvalue()
            return raw, base64.b64encode(raw).decode("ascii")

        raw1, b64_1 = _png_b64((60, 40), (255, 0, 0))   # image #1: red 60x40
        raw2, b64_2 = _png_b64((100, 50), (0, 0, 255))  # image #2: blue 100x50
        xml = f"""<?xml version="1.0" encoding="UTF-8"?>
        <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
          <pkg:part pkg:name="/word/_rels/document.xml.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">
            <pkg:xmlData>
              <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
                <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.png"/>
              </Relationships>
            </pkg:xmlData>
          </pkg:part>
          <pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png"><pkg:binaryData>{b64_1}</pkg:binaryData></pkg:part>
          <pkg:part pkg:name="/word/media/image2.png" pkg:contentType="image/png"><pkg:binaryData>{b64_2}</pkg:binaryData></pkg:part>
          <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
            <pkg:xmlData>
              <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                          xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <w:body>
                  <w:p><w:r><w:drawing><wp:inline><wp:docPr id="1" name="PicOne"/><a:blip r:embed="rId1"/></wp:inline></w:drawing></w:r></w:p>
                  <w:p><w:r><w:drawing><wp:inline><wp:docPr id="2" name="PicTwo"/><a:blip r:embed="rId2"/></wp:inline></w:drawing></w:r></w:p>
                </w:body>
              </w:document>
            </pkg:xmlData>
          </pkg:part>
        </pkg:package>"""
        return xml, raw1, raw2

    def test_v250_manage_images_rotate_flip_r_embed_and_com(self):
        xml, _raw1, _raw2 = self._make_two_image_opc_xml()
        app, doc = self._mock_com()
        ps = SimpleNamespace(PageWidth=595.0, LeftMargin=72.0, RightMargin=72.0)
        doc.Sections.return_value = SimpleNamespace(PageSetup=ps)
        doc.WordOpenXML = xml

        def _make_inline(name, w, h):
            s = MagicMock()
            s.Type = 3
            s.Name = name
            s.Width = w
            s.Height = h
            s.Title = ""
            s.AlternativeText = ""
            s.Range.WordOpenXML = xml  # full doc XML to prove r:embed picks image #2!
            s.Range.Sections.return_value = SimpleNamespace(PageSetup=ps)
            s.Range.ParagraphFormat = SimpleNamespace(Alignment=0)
            s.Range.Duplicate.InlineShapes.AddPicture.return_value = MagicMock(Type=3, Width=h, Height=w, Name=name)
            return s

        ishp1 = _make_inline("PicOne", 120.0, 80.0)
        ishp2 = _make_inline("PicTwo", 200.0, 100.0)

        fshp = MagicMock()
        fshp.Type = 13
        fshp.Name = "FloatPic"
        fshp.Rotation = 30.0
        doc.InlineShapes = [ishp1, ishp2]
        doc.Shapes = [fshp]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            # Floating COM rotate (relative & absolute) + flip
            r_rel = _call_tool(live_tools.word_live_manage_images(action="rotate", image_index=3, angle_deg=90))
            r_abs = _call_tool(live_tools.word_live_manage_images(action="rotate", image_index=3, angle_deg=-90, rotation_mode="absolute"))
            r_flp = _call_tool(live_tools.word_live_manage_images(action="flip", image_index=3, flip="horizontal"))
            # Inline keep_inline=True rotates image #2 (100x50 blue -> 50x100) via r:embed
            r_inl = _call_tool(live_tools.word_live_manage_images(action="rotate", image_index=2, angle_deg=90, keep_inline=True))
            # Inline keep_inline=False converts to Shape
            conv = MagicMock(Type=13, Name="Converted", Rotation=0.0)
            def _to_shape():
                doc.InlineShapes = [ishp1]
                doc.Shapes = [fshp, conv]
                return conv
            ishp2.ConvertToShape.side_effect = _to_shape
            r_conv = _call_tool(live_tools.word_live_manage_images(action="rotate", image_index=2, angle_deg=180, keep_inline=False))

        self.assertTrue(r_rel.get("success"), r_rel)
        self.assertEqual(r_rel["rotation_deg"], 120.0)
        self.assertEqual(r_abs["rotation_deg"], 270.0)
        self.assertTrue(r_flp.get("success"), r_flp)
        fshp.Flip.assert_called_once_with(0)
        self.assertTrue(r_inl.get("success"), r_inl)
        self.assertTrue(r_inl["is_inline"])
        self.assertEqual(r_inl["pixel_size"], [50, 100])  # image #2 swapped from 100x50!
        self.assertTrue(r_conv.get("success"), r_conv)
        self.assertTrue(r_conv["converted"])
        self.assertFalse(r_conv["is_inline"])
        self.assertEqual(r_conv["new_image_index"], 3)

        # Verify _find_index matches fresh COM proxies after ConvertToInlineShape() and ConvertToShape()
        i_a = MagicMock(Type=3, Range=SimpleNamespace(Start=100, End=101))
        i_b = MagicMock(Type=3, Range=SimpleNamespace(Start=200, End=201))
        flt_src = MagicMock(Type=13, ID=77, Name="MovedPic", Anchor=SimpleNamespace(Start=10), Left=0.0, Top=0.0)
        conv_ret_proxy = MagicMock(Type=3, Range=SimpleNamespace(Start=10, End=11))
        conv_list_proxy = MagicMock(Type=3, Range=SimpleNamespace(Start=10, End=11))  # distinct proxy!
        conv_ret_proxy.Range.ParagraphFormat = SimpleNamespace(Alignment=0)

        def _convert_to_inl():
            doc.InlineShapes = [conv_list_proxy, i_a, i_b]
            doc.Shapes = []
            return conv_ret_proxy

        flt_src.ConvertToInlineShape.side_effect = _convert_to_inl
        doc.InlineShapes = [i_a, i_b]
        doc.Shapes = [flt_src]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_back = _call_tool(live_tools.word_live_manage_images(
                action="set_layout", image_index=3, wrap_type="inline",
            ))

        self.assertTrue(r_back.get("success"), r_back)
        self.assertTrue(r_back["converted"])
        self.assertTrue(r_back["is_inline"])
        self.assertEqual(r_back["new_image_index"], 1)  # NOT 3!

        # Convert back to floating with distinct Shape proxies matched by ID
        shp_ret_proxy = MagicMock(Type=13, ID=99, Name="NewFloat", WrapFormat=SimpleNamespace(Type=0))
        shp_list_proxy = MagicMock(Type=13, ID=99, Name="NewFloat", WrapFormat=SimpleNamespace(Type=0))
        shp_other = MagicMock(Type=13, ID=55, Name="OtherFloat", WrapFormat=SimpleNamespace(Type=0))

        def _convert_to_flt():
            doc.InlineShapes = [i_a, i_b]
            doc.Shapes = [shp_other, shp_list_proxy]
            return shp_ret_proxy

        conv_list_proxy.ConvertToShape.side_effect = _convert_to_flt
        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_to_flt = _call_tool(live_tools.word_live_manage_images(
                action="set_layout", image_index=1, wrap_type="square",
            ))
        self.assertTrue(r_to_flt.get("success"), r_to_flt)
        self.assertEqual(r_to_flt["new_image_index"], 4)  # 2 inline + 2nd floating

    def test_v250_manage_images_adjust_and_style(self):
        class _ComPictureFormat:
            def __init__(self):
                self.Brightness = 0.5
                self.Contrast = 0.5
                self._color_type = 1
                self.TransparentBackground = 0
                self.TransparencyColor = 0

            @property
            def ColorType(self):
                return self._color_type

            @ColorType.setter
            def ColorType(self, val):
                self._color_type = val
                # Simulate Word COM resetting Brightness/Contrast when ColorType changes
                self.Brightness = 0.5
                self.Contrast = 0.5

        app, doc = self._mock_com()
        shp = MagicMock()
        shp.Type = 13
        shp.PictureFormat = _ComPictureFormat()
        shp.Line = MagicMock()
        shp.Shadow = MagicMock()
        shp.Glow = MagicMock()
        shp.SoftEdge = MagicMock()
        doc.InlineShapes = []
        doc.Shapes = [shp]

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_bad = _call_tool(live_tools.word_live_manage_images(action="adjust", image_index=1, brightness=1.5))
            r_adj = _call_tool(live_tools.word_live_manage_images(
                action="adjust", image_index=1,
                brightness=0.7, contrast=0.65, color_mode="grayscale", transparent_color="#00FF00",
            ))
            r_untr = _call_tool(live_tools.word_live_manage_images(
                action="adjust", image_index=1, transparent_color="none",
            ))
            r_sty = _call_tool(live_tools.word_live_manage_images(
                action="style", image_index=1,
                border_color="#1F4E79", border_width_pt=1.5, border_dash="dash",
                shadow=True, glow_radius_pt=5.0, glow_color="#FF0000", soft_edge_pt=2.5,
            ))
            r_noborder = _call_tool(live_tools.word_live_manage_images(
                action="style", image_index=1, border_color="none",
            ))

        self.assertIn("error", r_bad)
        self.assertTrue(r_adj.get("success"), r_adj)
        self.assertEqual(r_adj["brightness"], 0.7)
        self.assertEqual(r_adj["contrast"], 0.65)
        self.assertEqual(r_adj["color_mode"], "grayscale")
        self.assertEqual(shp.PictureFormat.Brightness, 0.7)
        self.assertEqual(shp.PictureFormat.Contrast, 0.65)
        self.assertEqual(shp.PictureFormat.ColorType, 2)
        self.assertEqual(shp.PictureFormat.TransparencyColor, 0x00FF00)
        self.assertFalse(r_untr["transparent_background"])
        self.assertTrue(r_sty.get("success"), r_sty)
        self.assertEqual(shp.Line.Weight, 1.5)
        self.assertEqual(shp.Line.DashStyle, 4)
        self.assertEqual(shp.Shadow.Visible, -1)
        self.assertEqual(shp.Glow.Radius, 5.0)
        self.assertEqual(shp.SoftEdge.Radius, 2.5)
        self.assertTrue(r_noborder.get("success"), r_noborder)
        self.assertEqual(shp.Line.Visible, 0)

    def test_v250_manage_images_extract_and_compress(self):
        import base64
        import io
        import os
        import tempfile
        from PIL import Image

        xml, _raw1, raw2 = self._make_two_image_opc_xml()
        app, doc = self._mock_com()
        doc.WordOpenXML = xml

        ishp1 = MagicMock(Type=3, Name="PicOne", Width=120.0, Height=80.0, ScaleWidth=100.0, ScaleHeight=100.0)
        ishp1.Range.WordOpenXML = xml
        ishp1.PictureFormat = SimpleNamespace(CropLeft=0.0, CropRight=0.0, CropTop=0.0, CropBottom=0.0)

        ishp2 = MagicMock(Type=3, Name="PicTwo", Width=100.0, Height=50.0, ScaleWidth=100.0, ScaleHeight=100.0)
        ishp2.Range.WordOpenXML = xml
        # 10% crop on left/right of original 100pt width (10px off 100px each side -> 80x50)
        ishp2.PictureFormat = SimpleNamespace(CropLeft=10.0, CropRight=10.0, CropTop=0.0, CropBottom=0.0)
        ishp2.ScaleWidth = 80.0  # makes orig_w = (100 / 0.8) + 20 = ... use uncropped scale calc:
        ishp2.Width = 80.0
        ishp2.ScaleWidth = 100.0

        doc.InlineShapes = [ishp1, ishp2]
        doc.Shapes = []

        # Large noisy PNG for downscale compress test
        big_im = Image.new("RGB", (1200, 900))
        big_im.putdata([(i % 256, (i * 3) % 256, (i * 7) % 256) for i in range(1200 * 900)])
        big_buf = io.BytesIO()
        big_im.save(big_buf, format="PNG")
        big_b64 = base64.b64encode(big_buf.getvalue()).decode("ascii")
        big_xml = (
            '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
            '<pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png">'
            f'<pkg:binaryData>{big_b64}</pkg:binaryData></pkg:part></pkg:package>'
        )

        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = os.path.join(tmpdir, "pic2_cropped.png")
            with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
                 patch("word_document_server.core.word_com.find_document", return_value=doc), \
                 patch("word_document_server.core.word_com.undo_record"):
                # Extract image #2 with apply_crop=True (must NOT pick red image #1!)
                r_ext = _call_tool(live_tools.word_live_manage_images(
                    action="extract", image_index=2, output_path=out_path, apply_crop=True,
                ))
                # Small image skip_if_smaller (no crop, already smaller than target DPI)
                ishp1.Width = 200.0
                ishp1.Height = 133.0
                r_skip = _call_tool(live_tools.word_live_manage_images(
                    action="compress", image_index=1, max_dpi=150, skip_if_smaller=True,
                ))
                # Big image downscaled to 150 DPI at 2 in x 1.5 in (= 300x225 px) + bake_crop=True
                big_ishp = MagicMock(Type=3, Name="BigPic", Width=144.0, Height=108.0, ScaleWidth=100.0, ScaleHeight=100.0, Title="Big", AlternativeText="Alt")
                big_ishp.Range.WordOpenXML = big_xml
                big_ishp.Range.ParagraphFormat = SimpleNamespace(Alignment=0)
                big_ishp.PictureFormat = SimpleNamespace(CropLeft=12.0, CropRight=12.0, CropTop=0.0, CropBottom=0.0)
                repl_obj = MagicMock(Type=3, Width=144.0, Height=108.0)
                repl_obj.PictureFormat = SimpleNamespace(CropLeft=12.0, CropRight=12.0, CropTop=0.0, CropBottom=0.0)
                big_ishp.Range.Duplicate.InlineShapes.AddPicture.return_value = repl_obj
                doc.InlineShapes = [big_ishp]
                r_comp = _call_tool(live_tools.word_live_manage_images(
                    action="compress", image_index=1, max_dpi=150, jpeg_quality=80, bake_crop=True,
                ))

            with Image.open(out_path) as extracted:
                self.assertEqual(extracted.size, (80, 50))
                self.assertEqual(extracted.getpixel((40, 25)), (0, 0, 255))  # blue image #2!

        self.assertTrue(r_ext.get("success"), r_ext)
        self.assertTrue(r_ext["applied_crop"])
        self.assertTrue(r_skip.get("success"), r_skip)
        self.assertTrue(r_skip["skipped"])
        self.assertTrue(r_comp.get("success"), r_comp)
        self.assertFalse(r_comp["skipped"])
        self.assertLessEqual(r_comp["new_px"][0], 300)
        self.assertLess(r_comp["new_bytes"], r_comp["old_bytes"])
        self.assertTrue(r_comp["baked_crop"])
        self.assertEqual(repl_obj.PictureFormat.CropLeft, 0.0)
        self.assertEqual(repl_obj.PictureFormat.CropRight, 0.0)

    def test_v250_manage_images_batch_operations_and_apply_to_all(self):
        app, doc = self._mock_com()
        app.ScreenUpdating = True
        s1 = MagicMock(Type=13, Name="S1")
        s1.PictureFormat = SimpleNamespace(Brightness=0.5, Contrast=0.5, ColorType=1, TransparentBackground=0)
        s2 = MagicMock(Type=13, Name="S2")
        s2.PictureFormat = SimpleNamespace(Brightness=0.5, Contrast=0.5, ColorType=1, TransparentBackground=0)
        doc.InlineShapes = []
        doc.Shapes = [s1, s2]

        del_order = []
        s1.Delete.side_effect = lambda: del_order.append("S1")
        s2.Delete.side_effect = lambda: del_order.append("S2")

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record") as mock_undo:
            r_ops = _call_tool(live_tools.word_live_manage_images(
                operations=[
                    {"action": "adjust", "image_index": 1, "brightness": 0.8},
                    {"action": "set_alt_text", "image_index": 2, "title": "Chart 2"},
                ],
                suppress_screen_update=True,
            ))
            self.assertTrue(r_ops.get("success"), r_ops)
            self.assertEqual(r_ops["operations_executed"], 2)
            mock_undo.assert_called_once_with(app, "MCP: Batch Manage Images", doc)
            self.assertTrue(app.ScreenUpdating)
            self.assertEqual(s1.PictureFormat.Brightness, 0.8)
            self.assertEqual(s2.Title, "Chart 2")

            mock_undo.reset_mock()
            r_all_del = _call_tool(live_tools.word_live_manage_images(
                action="delete", apply_to_all=True, suppress_screen_update=True,
            ))

        self.assertTrue(r_all_del.get("success"), r_all_del)
        self.assertEqual(del_order, ["S2", "S1"])  # descending order!
        mock_undo.assert_called_once_with(app, "MCP: Batch Manage Images", doc)
        self.assertTrue(app.ScreenUpdating)

    def test_v250_add_table_clears_page_break_before_and_row_end_parity(self):
        from word_document_server.core.word_xml import extract_body_paragraphs, parse_flat_opc

        # add_table clears PageBreakBefore on table AND empty trailing paragraph without calling doc.Styles when style=None
        app, doc = self._mock_com()
        doc.Content.End = 20
        doc.Tables = MagicMock()
        doc.Tables.__iter__.return_value = iter([])
        tbl_mock = MagicMock()
        tbl_mock.Range.End = 50
        tbl_mock.Range.ParagraphFormat = SimpleNamespace(PageBreakBefore=True)
        trailing_empty = MagicMock()
        trailing_empty.Range.Text = "\r"
        trailing_empty.Format = SimpleNamespace(PageBreakBefore=True)
        trailing_text = MagicMock()
        trailing_text.Range.Text = "Keep break on real heading\r"
        trailing_text.Format = SimpleNamespace(PageBreakBefore=True)
        doc.Tables.Add.return_value = tbl_mock
        doc.Range.side_effect = lambda s, e: (
            SimpleNamespace(Paragraphs=MagicMock(return_value=trailing_empty))
            if (s, e) == (50, 50) else MagicMock()
        )

        with patch("word_document_server.core.word_com.get_word_app", return_value=app), \
             patch("word_document_server.core.word_com.find_document", return_value=doc), \
             patch("word_document_server.core.word_com.undo_record"):
            r_tbl = _call_tool(live_tools.word_live_add_table(rows=2, cols=2, style=None))
            # Non-empty paragraph after table must retain PageBreakBefore=True
            doc.Range.side_effect = lambda s, e: (
                SimpleNamespace(Paragraphs=MagicMock(return_value=trailing_text))
                if (s, e) == (50, 50) else MagicMock()
            )
            r_tbl2 = _call_tool(live_tools.word_live_add_table(rows=2, cols=2, style=None))

        self.assertTrue(r_tbl.get("success"), r_tbl)
        self.assertTrue(r_tbl2.get("success"), r_tbl2)
        doc.Styles.assert_not_called()
        self.assertFalse(tbl_mock.Range.ParagraphFormat.PageBreakBefore)
        self.assertFalse(trailing_empty.Format.PageBreakBefore)
        self.assertTrue(trailing_text.Format.PageBreakBefore)

        # Row-end mark inherits Table Grid style and default spacing from styles.xml
        xml = """<?xml version="1.0" encoding="UTF-8"?>
        <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
          <pkg:part pkg:name="/word/styles.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml">
            <pkg:xmlData>
              <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                  <w:name w:val="Normal"/>
                  <w:pPr><w:spacing w:after="160" w:line="260" w:lineRule="auto"/></w:pPr>
                </w:style>
                <w:style w:type="table" w:styleId="TableGrid">
                  <w:name w:val="Table Grid"/>
                  <w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
                </w:style>
              </w:styles>
            </pkg:xmlData>
          </pkg:part>
          <pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">
            <pkg:xmlData>
              <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:body>
                  <w:tbl>
                    <w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>
                    <w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr>
                  </w:tbl>
                  <w:sectPr/>
                </w:body>
              </w:document>
            </pkg:xmlData>
          </pkg:part>
        </pkg:package>"""
        paras = extract_body_paragraphs(parse_flat_opc(xml), include_row_end_marks=True)
        rem = paras[-1]
        self.assertTrue(rem["is_row_end_mark"])
        self.assertEqual(rem["style"], "Table Grid")
        self.assertEqual(rem["space_after_pt"], 0.0)
        self.assertEqual(rem["line_spacing_rule"], "single")


if __name__ == "__main__":
    unittest.main()
