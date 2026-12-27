/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function () {

	let logicDocument = AscTest.CreateLogicDocument();
	let styleManager  = logicDocument.GetStyles();

	function AddStyle(name, isQFormat, isSemiHidden, isUnhideWhenUsed)
	{
		let style = AscTest.CreateParagraphStyle(name);
		style.SetQFormat(isQFormat);
		style.SetSemiHidden(isSemiHidden);
		style.SetUnhideWhenUsed(isUnhideWhenUsed);
		return style;
	}

	// The names of the styles that the gallery shows
	function GetGallery()
	{
		let generator = new AscCommon.StylePreviewGenerator({});
		generator.InitCanvas            = function(){};
		generator.GenerateDefaultStyles = function(){};
		generator.OnBegin({WordControl : {m_oLogicDocument : logicDocument}});
		return generator.styles.map(style => style.GetName());
	}

	QUnit.module("Hidden styles in the style gallery");

	QUnit.test("Styles that a template hides are not shown", function (assert)
	{
		AddStyle("Letter text", true, null, null);
		AddStyle("Hidden style", true, true, null);
		AddStyle("Hidden style 2", true, true, false);
		AddStyle("Not hidden", true, false, null);
		// Many files have unused headings like this
		AddStyle("Hidden until used", true, true, true);
		AddStyle("Not a quick style", null, null, null);

		let gallery = GetGallery();
		assert.true(gallery.includes("Letter text"), "a style of the template");
		assert.false(gallery.includes("Hidden style"), "a hidden style");
		assert.false(gallery.includes("Hidden style 2"), "a hidden style, with unhideWhenUsed turned off");
		assert.true(gallery.includes("Not hidden"), "a style with semiHidden turned off");
		assert.true(gallery.includes("Hidden until used"), "a style that is only hidden until it is used");
		assert.false(gallery.includes("Not a quick style"), "a style without qFormat");
	});

	QUnit.test("Built-in styles", function (assert)
	{
		let gallery = GetGallery();
		["Normal", "Heading 1", "Heading 9", "Title", "Quote", "Header", "Footer", "footnote text", "endnote text"].forEach(function(name)
		{
			assert.true(gallery.includes(name), name + " is shown as before");
		});

		// Header and the like are shown without qFormat, but a template can hide them too
		["Quote", "Header"].forEach(function(name)
		{
			let style = styleManager.Get(styleManager.GetStyleIdByName(name));
			style.SetSemiHidden(true);
			style.SetUnhideWhenUsed(null);
			assert.false(GetGallery().includes(name), name + " is not shown when it is hidden");
		});
	});

	// "Update style from selection" goes through the same call as a new style
	QUnit.test("A hidden style stays hidden when it is updated from the text", function (assert)
	{
		AscTest.ClearDocument();
		let style = AddStyle("Hidden and updated", true, true, null);
		let p = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, p);
		AscTest.AddTextToParagraph(p, "ABC");
		p.SetParagraphStyleById(style.GetId());
		AscTest.MoveCursorToParagraph(p, true);
		p.SetParagraphAlign(AscCommon.align_Center);

		let uiStyle = logicDocument.GetStyleFromFormatting();
		uiStyle.put_Name(style.GetName());
		logicDocument.Add_NewStyle(uiStyle);

		assert.strictEqual(style.GetParaPr().Jc, AscCommon.align_Center, "the style is updated");
		assert.strictEqual(p.GetParagraphStyle(), style.GetId(), "the paragraph still has it");
		assert.true(style.GetSemiHidden(), "it is still marked as hidden");
		assert.false(GetGallery().includes(style.GetName()), "and is not shown");
	});
});
