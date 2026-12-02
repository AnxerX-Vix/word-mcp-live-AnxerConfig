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
            r_bad = json.loads(asyncio.run(live_layout_tools.word_live_set_page_layout(columns=0)))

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


if __name__ == "__main__":
    unittest.main()
