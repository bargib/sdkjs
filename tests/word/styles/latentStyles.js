/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {

	AscTest.CreateLogicDocument();
	AscTest.Editor.macros = new AscCommon.CDocumentMacros();

	function GetStyle(document, name)
	{
		let styles = document.GetStyles();
		return styles.Get(styles.GetStyleIdByName(name));
	}

	// A document that contains only a few of the built-in styles, like most files
	function CreateDocument(latentStyles)
	{
		let document = CreateEmptyDocument();
		let styles   = document.GetStyles();
		["Title", "Quote", "Heading 1", "Heading 2", "Header", "TOC Heading"].forEach(name => styles.Remove(GetStyle(document, name).GetId()));
		styles.LatentStyles = latentStyles;
		return document;
	}

	function CreateEmptyDocument()
	{
		let document = new AscWord.CDocument(AscTest.DrawingDocument, true);
		document.Api = AscTest.Editor;
		return document;
	}

	// Saves the document and opens the result
	function Reopen(document)
	{
		let data   = new AscCommonWord.BinaryFileWriter(document).Write();
		let result = CreateEmptyDocument();
		new AscCommonWord.BinaryFileReader(result, {}).Read(data);
		return result;
	}

	function CreateLatentStyles(props, exceptions)
	{
		let latentStyles = Object.assign(new AscWord.LatentStyles(), props);
		(exceptions || []).forEach(exception => Object.assign(latentStyles.AddException(), exception));
		return latentStyles;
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

	QUnit.module("Built-in styles that a document hides");

	QUnit.test("A template that hides the built-in styles", function (assert)
	{
		let document = Reopen(CreateDocument(CreateLatentStyles({DefSemiHidden : true}, [
			{Name : "heading 1", SemiHidden : false, QFormat : true},
			{Name : "Quote", QFormat : true},
			{Name : "TOC Heading", SemiHidden : false, QFormat : true}
		])));

		let gallery = GetGallery(document);
		assert.true(gallery.includes("Heading 1"), "a style with an exception that shows it");
		assert.true(gallery.includes("TOC Heading"), "a style that is only shown because of its exception");
		["Title", "Quote", "Heading 2", "Header"].forEach(name => assert.false(gallery.includes(name), name + " is hidden"));
		assert.true(gallery.includes("Subtitle"), "a style that is in the document has its own setting");

		// The editor writes all built-in styles, so the setting has to be on the style too
		let title = GetStyle(Reopen(document), "Title");
		assert.true(title.GetSemiHidden(), "the style is saved as hidden");
		assert.notStrictEqual(title.GetUnhideWhenUsed(), true, "and not only until it is used");
	});

	QUnit.test("Settings of an ordinary document", function (assert)
	{
		let expected = GetGallery(Reopen(CreateDocument(null)));
		["Title", "Quote", "Heading 1", "Heading 2", "Header"].forEach(name => assert.true(expected.includes(name), name + " is shown without w:latentStyles"));

		let untilUsed = {SemiHidden : true, UnhideWhenUsed : true};
		assert.deepEqual(GetGallery(Reopen(CreateDocument(CreateLatentStyles({}, [
			{Name : "heading 1", QFormat : true},
			Object.assign({Name : "heading 2", QFormat : true}, untilUsed),
			{Name : "Title", QFormat : true},
			{Name : "Quote", QFormat : true},
			Object.assign({Name : "header"}, untilUsed),
			Object.assign({Name : "TOC Heading", QFormat : true}, untilUsed)
		])))), expected, "nothing is hidden for good");

		assert.deepEqual(GetGallery(Reopen(CreateDocument(CreateLatentStyles({DefSemiHidden : true, DefUnhideWhenUsed : true}, [
			{Name : "heading 1", SemiHidden : false, UnhideWhenUsed : false, QFormat : true},
			{Name : "heading 2", QFormat : true},
			{Name : "Title", SemiHidden : false, UnhideWhenUsed : false, QFormat : true},
			{Name : "Quote", SemiHidden : false, UnhideWhenUsed : false, QFormat : true},
			{Name : "TOC Heading", QFormat : true}
		])))), expected, "the same with the values of older documents");
	});

	QUnit.test("Settings that do not make the styles quick styles", function (assert)
	{
		function Check(props, isShown, message)
		{
			let document = Reopen(CreateDocument(CreateLatentStyles(props)));
			[document, Reopen(document)].forEach((document, round) => {
				let gallery = GetGallery(document);
				["Title", "Quote", "Heading 1", "Heading 2"].forEach(name =>
					assert.strictEqual(gallery.includes(name), isShown, name + ", " + message + ", round " + (round + 1)));
			});
		}

		// Without w:defQFormat the styles are no quick styles
		let untilUsed = {DefSemiHidden : true, DefUnhideWhenUsed : true};
		Check({}, false, "an empty list");
		Check(untilUsed, false, "hidden until used");
		Check(Object.assign({DefQFormat : false}, untilUsed), false, "hidden until used and no quick styles");
		Check(Object.assign({DefQFormat : true}, untilUsed), true, "hidden until used, but quick styles");
	});

	QUnit.test("The settings are saved as they were", function (assert)
	{
		let latentStyles = CreateLatentStyles({
			Count : 376, DefLocked : true, DefQFormat : true, DefSemiHidden : true, DefUiPriority : 42, DefUnhideWhenUsed : true
		}, [
			{Name : "Normal", SemiHidden : false, UiPriority : 0, UnhideWhenUsed : false, QFormat : true, Locked : false},
			{Name : "heading 1", UiPriority : 9},
			{Name : "Not in the editor & more", Locked : true}
		]);

		let document = Reopen(CreateDocument(latentStyles));
		assert.deepEqual(document.GetStyles().LatentStyles, latentStyles, "after one round");
		assert.deepEqual(Reopen(document).GetStyles().LatentStyles, latentStyles, "after two rounds");
		assert.deepEqual(document.GetStyles().Copy().LatentStyles, latentStyles, "in a copy of the styles");
		assert.strictEqual(Reopen(CreateDocument(null)).GetStyles().LatentStyles, null, "nothing is added to a document without them");
	});

	QUnit.test("Copied content does not bring the settings of its document", function (assert)
	{
		function Write(copyParams)
		{
			let writer = new BinaryStyleTableWriter(new AscCommon.CMemory(), document, {}, copyParams, new AscCommonWord.DocSaveParams());
			let isWritten = false;
			writer.WriteLatentStyles = () => isWritten = true;
			writer.Write();
			return isWritten;
		}
		let document = CreateDocument(CreateLatentStyles());
		assert.true(Write(null), "written on save");
		assert.false(Write({oUsedStyleMap : {}}), "not written on copy");
	});
});
