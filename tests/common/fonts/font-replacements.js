/**
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

// The administrator's font replacements: allfontsgen writes them to AllFonts.js as
// window["__fonts_replacements"], see core's DesktopEditor/fontengine/FontReplacements.h.
$(function ()
{
	const app = AscFonts.g_fontApplication;

	// Records the name the search for the closest font is asked for, instead of searching
	function pick(name)
	{
		const original = app.GetFontIndex;
		let requested;
		app.GetFontIndex = function (select)
		{
			requested = select.wsName;
			return {m_wsFontName: requested};
		};
		try
		{
			app.GetFontFileWeb(name, 0);
		}
		finally
		{
			app.GetFontIndex = original;
		}
		return requested;
	}

	QUnit.module("Font replacements", {
		afterEach: function ()
		{
			app.InitReplacements(undefined);
		}
	});

	QUnit.test("The search gets the replacement instead of the missing font", function (assert)
	{
		app.InitReplacements([["Consolas", "Liberation Mono"], ["Ærø", "Lato"]]);

		assert.strictEqual(pick("Consolas"), "Liberation Mono", "replaced");
		assert.strictEqual(pick("CONSOLAS"), "Liberation Mono", "case is ignored");
		assert.strictEqual(pick("Ærø"), "Lato", "letters outside ASCII");
		assert.strictEqual(pick("Consolas Condensed"), "Consolas Condensed", "only the whole name counts");
		assert.strictEqual(pick("Liberation Mono"), "Liberation Mono", "other fonts are untouched");
	});

	// The same names are in the tests of core (DesktopEditor/fontengine/test/test.cpp) and server
	// (tests/unit/fontReplacements.tests.js): all three must agree on what the same font is.
	QUnit.test("Names are compared like in core and server", function (assert)
	{
		function isSame(name1, name2)
		{
			app.InitReplacements([[name1, "Lato"]]);
			return pick(name2) === "Lato";
		}
		assert.true(isSame("Garamond", "GARAMOND"), "case");
		assert.true(isSame("Times New Roman", "TimesNewRoman"), "spaces");
		assert.true(isSame("TimesNewRoman", "Times New Roman"), "spaces, the other way round");
		assert.true(isSame("Century Gothic", "Century-Gothic"), "dashes");
		assert.true(isSame("Arial Narrow", "Arial,Narrow"), "commas");
		assert.true(isSame("Arial", "Arial-"), "a dash at the end");
		assert.true(isSame("Arial,", "Arial"), "a comma at the end");
		assert.false(isSame("Arial", "Arial Narrow"), "part of a name");
		assert.false(isSame("Arial Narrow", "Arial_Narrow"), "other characters");
		assert.true(isSame("ÆRØ", "ærø"), "case of Latin letters outside A-Z");
		assert.true(isSame("ŁÓDŹ", "łódź"), "case of Latin letters outside A-Z");
		assert.false(isSame("École", "Ecole"), "accents");
		assert.false(isSame("Ж", "ж"), "case in other scripts");
	});

	QUnit.test("The result is what the document's text is drawn with", function (assert)
	{
		app.InitReplacements([["Consolas", "Liberation Mono"]]);
		const original = app.GetFontIndex;
		app.GetFontIndex = function (select)
		{
			return {m_wsFontName: select.wsName};
		};
		const info = {};
		assert.strictEqual(app.GetFontInfoName("Consolas", info), "Liberation Mono", "name of the drawn font");
		assert.strictEqual(info.Name, "Liberation Mono", "and in the info for the glyphs");
		assert.strictEqual(app.GetFontFile("Consolas", 1).m_wsFontName, "Liberation Mono", "the lookup with a style agrees");
		app.GetFontIndex = original;
	});

	QUnit.test("A new list replaces the old one and its cached fonts", function (assert)
	{
		app.InitReplacements([["Consolas", "Liberation Mono"]]);
		assert.strictEqual(pick("Consolas"), "Liberation Mono", "first list");
		app.InitReplacements([["Consolas", "Cousine"]]);
		assert.strictEqual(pick("Consolas"), "Cousine", "second list");
		app.InitReplacements(undefined);
		assert.strictEqual(pick("Consolas"), "Consolas", "an older AllFonts.js has no list");
	});

	QUnit.test("Symbol fonts keep their own glyph mapping", function (assert)
	{
		app.InitReplacements([["Symbol", "Lato"], ["Wingdings", "Lato"]]);

		assert.strictEqual(pick("Symbol"), "Symbol", "Symbol is not replaced");
		assert.strictEqual(pick("Wingdings"), "Wingdings", "Wingdings is not replaced");

		app.InitReplacements([["symbol", "Lato"], ["WINGDINGS", "Lato"]]);

		assert.strictEqual(pick("Symbol"), "Symbol", "also if the list has another case");
		assert.strictEqual(pick("Wingdings"), "Wingdings", "for both fonts");
	});
});
