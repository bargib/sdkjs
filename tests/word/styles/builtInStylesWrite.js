/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {

	let logicDocument = AscTest.CreateLogicDocument();
	let styleManager  = logicDocument.GetStyles();
	AscTest.Editor.macros = new AscCommon.CDocumentMacros();

	const ALWAYS_WRITTEN = ["Default Paragraph Font", "No List", "Normal", "Normal Table", "Table Grid"];

	function GetStyleId(name)
	{
		return styleManager.GetStyleIdByName(name);
	}

	// Saves the document and opens the result
	function Reopen(document)
	{
		let data   = new AscCommonWord.BinaryFileWriter(document).Write();
		let result = AscFormat.ExecuteNoHistory(function()
		{
			let result = new AscWord.CDocument(AscTest.DrawingDocument, true);
			result.Api = AscTest.Editor;
			new AscCommonWord.BinaryFileReader(result, {}).Read(data);
			return result;
		}, this, []);
		AscTest.DrawingDocument.m_oLogicDocument = logicDocument;
		return result;
	}

	// The names of the styles that were in the opened document
	function GetDocumentStyles(document)
	{
		let styles = document.GetStyles();
		return Object.keys(styles.DocumentStyles).map(id => styles.Get(id).GetName()).sort();
	}

	function GetWrittenStyles(document)
	{
		return GetDocumentStyles(Reopen(document || logicDocument));
	}

	function InitDocument()
	{
		logicDocument.SetDocPosType(docpostype_Content);
		AscTest.ClearDocument();
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		AscTest.AddTextToParagraph(p, "ABC");
		AscTest.MoveCursorToParagraph(p, true);
		return p;
	}

	function CreateStyledParagraph(styleName)
	{
		let p = AscTest.CreateParagraph();
		AscTest.AddTextToParagraph(p, styleName);
		p.SetParagraphStyleById(GetStyleId(styleName));
		return p;
	}

	function CreateTextBox(paragraph)
	{
		let shapeTrack = new AscFormat.NewShapeTrack("rect", 0, 0, logicDocument.theme, null, null, null, 0);
		shapeTrack.track({}, 50, 30);
		let shape = shapeTrack.getShape(true, logicDocument.GetDrawingDocument(), null);
		shape.setBDeleted(false);
		shape.createTextBoxContent();
		shape.getDocContent().AddToContent(0, paragraph);

		let drawing = new ParaDrawing(50, 30, null, logicDocument.GetDrawingDocument(), logicDocument, null);
		shape.setParent(drawing);
		drawing.Set_GraphicObject(shape);
		return drawing;
	}

	// The names of the styles that the gallery shows
	function GetGallery(document)
	{
		let generator = new AscCommon.StylePreviewGenerator({});
		generator.InitCanvas            = function(){};
		generator.GenerateDefaultStyles = function(){};
		generator.OnBegin({WordControl : {m_oLogicDocument : document}});
		return generator.styles.map(style => style.GetName()).sort();
	}

	// A footnote finds its document only in the document editor
	let isDocumentEditor;

	QUnit.module("Built-in styles written on save", {
		beforeEach : function()
		{
			isDocumentEditor = AscTest.Editor.isDocumentEditor;
			AscTest.Editor.isDocumentEditor = true;
		},
		afterEach : function()
		{
			AscTest.Editor.isDocumentEditor = isDocumentEditor;
		}
	});

	QUnit.test("Unused styles", function (assert)
	{
		InitDocument();
		assert.deepEqual(GetWrittenStyles(), ALWAYS_WRITTEN, "only the default styles are written");
		assert.deepEqual(GetGallery(Reopen(logicDocument)), GetGallery(logicDocument), "the gallery shows the same styles after opening the file");
	});

	QUnit.test("A used style is written with the styles that it refers to", function (assert)
	{
		InitDocument().SetParagraphStyleById(GetStyleId("Heading 1"));
		assert.deepEqual(GetWrittenStyles(), ALWAYS_WRITTEN.concat(["Heading 1", "Heading 1 Char"]).sort());
	});

	QUnit.test("A style that only another style uses", function (assert)
	{
		InitDocument();
		let api       = new AscBuilder.ApiDocument(logicDocument);
		let paragraph = api.CreateStyle("Custom paragraph", "paragraph");
		let table     = api.CreateStyle("Custom table", "table");
		let quote     = api.CreateStyle("Custom quote", "paragraph");
		paragraph.GetTextPr().SetStyle(api.GetStyle("Strong"));
		table.GetConditionalTableStyle("firstRow").GetTextPr().SetStyle(api.GetStyle("Emphasis"));
		quote.SetBasedOn(api.GetStyle("Intense Quote"));

		assert.deepEqual(GetWrittenStyles(), ALWAYS_WRITTEN.concat([
			"Custom paragraph", "Strong", "Custom table", "Emphasis",
			"Custom quote", "Intense Quote", "Intense Quote Char"
		]).sort());

		["Custom paragraph", "Custom table", "Custom quote"].forEach(name => styleManager.Remove(GetStyleId(name)));
		assert.deepEqual(GetWrittenStyles(), ALWAYS_WRITTEN, "not without the other styles");
	});

	QUnit.test("Every place that can use a style", function (assert)
	{
		function Check(styleName, place, use)
		{
			use(InitDocument());
			let names = GetWrittenStyles();
			assert.true(names.includes(styleName), place);
			assert.false(names.includes("Book Title"), place + ": an unused style is not written");
		}

		Check("Strong", "a run", p => p.GetElement(0).SetRStyle(GetStyleId("Strong")));
		Check("Emphasis", "a paragraph mark", p => p.TextPr.SetRStyle(GetStyleId("Emphasis")));
		Check("Heading 3", "a table cell", () => {
			let table = AscTest.CreateTable(2, 2);
			logicDocument.AddToContent(1, table);
			table.GetRow(0).GetCell(0).GetContent().AddToContent(0, CreateStyledParagraph("Heading 3"));
		});
		Check("Plain Table 2", "a table", () => {
			let table = AscTest.CreateTable(2, 2);
			logicDocument.AddToContent(1, table);
			table.Set_TableStyle(GetStyleId("Plain Table 2"));
		});
		Check("Quote", "a header", () => AscTest.CreateDefaultHeader(AscTest.GetFinalSection()).AddToContent(0, CreateStyledParagraph("Quote")));
		Check("Subtitle", "a text box", p => p.GetElement(0).Add_ToContent(0, CreateTextBox(CreateStyledParagraph("Subtitle"))));
		Check("Heading 4", "a content control", () => {
			let sdt = AscTest.CreateBlockLvlSdt();
			logicDocument.AddToContent(1, sdt);
			sdt.GetContent().AddToContent(0, CreateStyledParagraph("Heading 4"));
		});
		Check("footnote text", "a footnote", () => logicDocument.AddFootnote());
		assert.true(GetWrittenStyles().includes("footnote reference"), "a footnote reference");
		Check("endnote text", "an endnote", () => logicDocument.AddEndnote());
		Check("Title", "a tracked change of the style", p => {
			p.SetParagraphStyleById(GetStyleId("Title"));
			AscTest.SetTrackRevisions(true);
			p.SetParagraphStyleById(GetStyleId("Normal"));
			AscTest.SetTrackRevisions(false);
		});
	});

	QUnit.test("The text keeps its style", function (assert)
	{
		InitDocument().SetParagraphStyleById(GetStyleId("Intense Quote"));
		let document = Reopen(Reopen(logicDocument));
		let style    = document.GetStyles().Get(document.GetElement(0).GetParagraphStyle());
		assert.strictEqual(style.GetName(), "Intense Quote");
		assert.true(style.GetTextPr().Is_Equal(styleManager.Get(GetStyleId("Intense Quote")).GetTextPr()), "with the same look");
	});

	QUnit.test("A changed style is written, even if nothing uses it", function (assert)
	{
		InitDocument();
		let style  = styleManager.Get(GetStyleId("Title"));
		let textPr = style.GetTextPr().Copy();
		let newPr  = textPr.Copy();
		newPr.Bold = true;
		style.SetTextPr(newPr);
		assert.true(GetWrittenStyles().includes("Title"));
		style.SetTextPr(textPr);
		assert.false(GetWrittenStyles().includes("Title"), "not when it is changed back");
	});

	QUnit.test("A style of the opened document stays in it", function (assert)
	{
		let p = InitDocument();
		p.SetParagraphStyleById(GetStyleId("Title"));
		let document = Reopen(logicDocument);
		document.GetElement(0).SetParagraphStyleById(document.GetStyles().GetDefaultParagraph());
		assert.true(GetWrittenStyles(document).includes("Title"), "also when it is not used any more");

		document.Styles = AscFormat.ExecuteNoHistory(() => document.Styles.Copy(), this, []);
		assert.true(GetWrittenStyles(document).includes("Title"), "also with a copy of the styles, as in a mail merge");
	});

	QUnit.test("A document that hides the built-in styles", function (assert)
	{
		InitDocument();
		let document = Reopen(logicDocument);
		let styles   = document.GetStyles();
		styles.LatentStyles = Object.assign(new AscWord.LatentStyles(), {DefSemiHidden : true});
		styles.LatentStyles.ApplyTo(styles.Style, styles.DocumentStyles);
		assert.deepEqual(GetWrittenStyles(document), ALWAYS_WRITTEN, "the hidden styles are not written");

		document.GetElement(0).SetParagraphStyleById(styles.GetStyleIdByName("Subtitle"));
		let names = GetWrittenStyles(document);
		assert.true(names.includes("Subtitle"), "a hidden style that is used is written");
		assert.false(names.includes("Title"), "the ones that are not used are not");

		let reopened = Reopen(document);
		assert.false(GetGallery(reopened).includes("Title"), "and are still hidden afterwards");
		assert.false(GetGallery(reopened).includes("Subtitle"), "the used one too");
	});

	// The last test, because the numbering stays in the document
	QUnit.test("A style of a numbering", function (assert)
	{
		InitDocument();
		let num = logicDocument.GetNumbering().CreateNum();
		let lvl = num.GetLvl(0).Copy();
		lvl.SetPStyle(GetStyleId("Heading 5"));
		num.SetLvl(lvl, 0);
		assert.true(GetWrittenStyles().includes("Heading 5"), "the style of a level is written");
	});
});
