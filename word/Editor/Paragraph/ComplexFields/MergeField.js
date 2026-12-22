/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

(function(window)
{
	/**
	 * MERGEFIELD field
	 * @constructor
	 * @extends AscWord.FieldInstructionBase
	 */
	function CFieldInstructionMERGEFIELD()
	{
		AscWord.FieldInstructionBase.call(this);
		
		this.Name       = "";
		this.TextBefore = ""; // \b
		this.TextAfter  = ""; // \f
		this.TextFormat = ""; // \* Upper, Lower, FirstCap or Caps
		this.DateFormat = ""; // \@
		this.NumberFormat = ""; // \#
	}
	CFieldInstructionMERGEFIELD.prototype = Object.create(AscWord.FieldInstructionBase.prototype);
	CFieldInstructionMERGEFIELD.prototype.constructor = CFieldInstructionMERGEFIELD;
	CFieldInstructionMERGEFIELD.prototype.Type = AscWord.fieldtype_MERGEFIELD;
	
	CFieldInstructionMERGEFIELD.prototype.SetName = function(value)
	{
		this.Name = value;
	};
	CFieldInstructionMERGEFIELD.prototype.GetName = function()
	{
		return this.Name;
	};
	CFieldInstructionMERGEFIELD.prototype.SetTextBefore = function(value)
	{
		this.TextBefore = value;
	};
	CFieldInstructionMERGEFIELD.prototype.SetTextAfter = function(value)
	{
		this.TextAfter = value;
	};
	CFieldInstructionMERGEFIELD.prototype.SetDateFormat = function(value)
	{
		this.DateFormat = value;
	};
	CFieldInstructionMERGEFIELD.prototype.SetNumberFormat = function(value)
	{
		this.NumberFormat = value;
	};
	CFieldInstructionMERGEFIELD.prototype.addGeneralSwitches = function(switches)
	{
		AscWord.FieldInstructionBase.prototype.addGeneralSwitches.call(this, switches);

		for (let i = 0; i < (switches ? switches.length : 0); ++i)
		{
			let format = TEXT_FORMATS[switches[i].toUpperCase()];
			if (format)
				this.TextFormat = format;
		}
	};
	/**
	 * The text that replaces the field in a merged letter: the value with its date or number format and its case
	 * switch applied, and the texts of the \b and \f switches around it if it is not empty
	 * @param {string} value
	 * @param {number} [lcid] the language of the field, for the names and separators of dates and numbers
	 * @returns {string}
	 */
	CFieldInstructionMERGEFIELD.prototype.GetMergedText = function(value, lcid)
	{
		return this.GetMergedValue(value, lcid).text;
	};
	/**
	 * The merged text, and how its number is written
	 * @param {*} value the value from the data source
	 * @param {number} [lcid] the field's language
	 * @returns {{text: string, culture: ?Object}} culture: the field's language for a number that it formats, DATA_CULTURE for
	 * a number as it stands in the data source, and null for any other text, which is in the editor's language. The other
	 * switches do not change it.
	 */
	CFieldInstructionMERGEFIELD.prototype.GetMergedValue = function(value, lcid)
	{
		let text = (undefined === value || null === value) ? "" : "" + value;
		if (!text)
			return {text : "", culture : null};

		let formatted = this.private_ApplyDateOrNumberFormat(text, lcid, "number" === typeof value ? value : undefined);
		return {
			text    : this.TextBefore + applyTextFormat(formatted.text, this.TextFormat) + this.TextAfter,
			culture : formatted.culture
		};
	};
	/**
	 * Formats a value that is read as a date with \@, or as a number with \#. Other values stay as they are.
	 * The value is read in the editor's language, as the data source is converted with it, and formatted in the
	 * field's language.
	 * @param {string} text
	 * @param {number} [lcid] the field's language
	 * @param {number} [number] the value, when the data source gave a number and not a text
	 * @returns {{text: string, culture: ?Object}} culture: as GetMergedValue gives it
	 */
	CFieldInstructionMERGEFIELD.prototype.private_ApplyDateOrNumberFormat = function(text, lcid, number)
	{
		let unchanged = {text : text, culture : isDataNumber(text) ? DATA_CULTURE : null};
		if (!this.DateFormat && !this.NumberFormat)
			return unchanged;

		let cultureInfo = (undefined !== lcid && AscCommon.g_aCultureInfos[lcid]) || AscCommon.g_oDefaultCultureInfo;
		let parsed = AscCommon.g_oFormatParser.parse(text, AscCommon.g_oDefaultCultureInfo);

		if (undefined === number)
			number = parseNumber(text, parsed);

		if (this.DateFormat && parsed && parsed.bDateTime)
		{
			let format = AscCommon.oNumFormatCache.get(this.DateFormat, AscCommon.NumFormatType.WordFieldDate);
			return format ? {text : format.formatToWord(parsed.value, 15, cultureInfo), culture : null} : unchanged;
		}
		if (this.NumberFormat && null !== number)
		{
			let format = AscCommon.oNumFormatCache.get(this.NumberFormat, AscCommon.NumFormatType.WordFieldNumeric);
			return format ? {text : format.formatToWord(number, 15, cultureInfo), culture : cultureInfo} : unchanged;
		}
		return unchanged;
	};
	CFieldInstructionMERGEFIELD.prototype.ToString = function()
	{
		let result = " MERGEFIELD ";
		if (this.Name)
			result += quote(this.Name) + " ";

		if (this.TextBefore)
			result += "\\b " + quote(this.TextBefore) + " ";

		if (this.TextAfter)
			result += "\\f " + quote(this.TextAfter) + " ";

		if (this.DateFormat)
			result += "\\@ " + quote(this.DateFormat) + " ";

		if (this.NumberFormat)
			result += "\\# " + quote(this.NumberFormat) + " ";

		if (this.TextFormat)
			result += "\\* " + this.TextFormat + " ";

		if (this.isMergeFormat())
			result += "\\* MERGEFORMAT ";
		
		return result;
	};

	const TEXT_FORMATS = {
		"UPPER"    : "Upper",
		"LOWER"    : "Lower",
		"FIRSTCAP" : "FirstCap",
		"CAPS"     : "Caps"
	};

	/**
	 * Changes the case of a text letter by letter and keeps its length: as in the proprietary editors a letter that has
	 * no single letter in the other case, such as \u00DF, stays as it is
	 * @param {string} text
	 * @param {string} method toUpperCase or toLowerCase
	 * @returns {string}
	 */
	function changeCase(text, method)
	{
		return text.split("").map(function(letter)
		{
			let other = letter[method]();
			return 1 === other.length ? other : letter;
		}).join("");
	}
	function applyTextFormat(text, format)
	{
		switch (format)
		{
			case "Upper": return changeCase(text, "toUpperCase");
			case "Lower": return changeCase(text, "toLowerCase");
			case "FirstCap": return changeCase(text.charAt(0), "toUpperCase") + text.slice(1);
			case "Caps": return text.replace(/(^|\s)(\S)/g, function(match, space, letter) { return space + changeCase(letter, "toUpperCase"); });
		}
		return text;
	}

	// How a number from the data source is written: a point as the decimal separator and no group separators
	const DATA_CULTURE = {NumberGroupSeparator : "", NumberDecimalSeparator : "."};
	function isDataNumber(text)
	{
		return /^\s*[-+]?\d+(\.\d+)?\s*$/.test(text);
	}

	/**
	 * A value read as a number. Recipients converted on the server, from xlsx or CSV, have numbers with a point as
	 * the decimal separator and no group separators, so that form comes first: "1.234" is 1.234, also in Danish.
	 * Other text is read in the editor's language, so Danish "1.234,5" is 1234.5.
	 * @param {string} text
	 * @param {?Object} parsed the value parsed in the editor's language
	 * @returns {?number}
	 */
	function parseNumber(text, parsed)
	{
		if (isDataNumber(text))
			return parseFloat(text);

		return parsed && !parsed.bDateTime && "number" === typeof parsed.value ? parsed.value : null;
	}

	/**
	 * An argument or switch text for a field instruction, as the parser reads it back. It is quoted only when it has
	 * to be: when it is empty, holds a space, a tab or a quotation mark, or starts with a backslash. The parser reads \"
	 * in quotes as a quotation mark and keeps every other backslash, so a quoted text cannot end with a backslash.
	 */
	function quote(text)
	{
		if (text && !/[ \t"]/.test(text) && '\\' !== text.charAt(0))
			return text;

		// The parser reads \" in quotes as a quotation mark and keeps every other backslash
		return "\"" + text.replace(/"/g, "\\\"") + "\"";
	}
	//------------------------------------------------------IF field----------------------------------------------------
	const QUOTES_OPEN  = "\"\u201C\u201D\u201E"; // a text can also stand in typographic quotation marks
	const QUOTES_CLOSE = "\"\u201C\u201D";
	const OPERATORS = {
		"="  : function(a, b) { return a === b; },
		"<>" : function(a, b) { return a !== b; },
		"<"  : function(a, b) { return a < b; },
		">"  : function(a, b) { return a > b; },
		"<=" : function(a, b) { return a <= b; },
		">=" : function(a, b) { return a >= b; }
	};

	/**
	 * Reads the code of an IF field. The code comes in parts: its own text, and the values of the fields nested in it.
	 * A value is read as one piece, so its spaces, quotation marks and wildcards are not taken for code. The code is
	 * split as the proprietary editors do it: into texts in quotation marks, nested fields, and what stands between
	 * spaces. So an operator has to stand on its own: 10>9 is one piece and no comparison.
	 * @param {Array<string|{text: string, source: *}|{value: string, source: *, culture: ?Object}>} parts text of the
	 * code, as a string or with the source that formats it, and the values of nested fields. culture: how the numbers
	 * in the value are written, when that is not in the editor's language.
	 * @constructor
	 */
	function CIfFieldCode(parts)
	{
		this.items         = [];
		this.sources       = []; // for each item where its formatting comes from, if that is known
		this.pos           = 0;
		this.isMergeFormat = false;

		for (let i = 0; i < parts.length; ++i)
		{
			let part = parts[i];
			if ("string" !== typeof part && undefined !== part.value)
			{
				this.items.push(part);
				this.sources.push(part.source);
				continue;
			}

			let text = "string" === typeof part ? part : part.text;
			for (let j = 0; j < text.length; ++j)
			{
				this.items.push(text.charAt(j));
				this.sources.push(part.source);
			}
		}
	}
	CIfFieldCode.prototype.skipSpaces = function()
	{
		while (" " === this.items[this.pos] || "\t" === this.items[this.pos])
			++this.pos;
	};
	/**
	 * Reads the word that names the field
	 * @returns {string} in upper case
	 */
	CIfFieldCode.prototype.readName = function()
	{
		this.skipSpaces();

		let name = "";
		while ("string" === typeof this.items[this.pos] && /[A-Za-z]/.test(this.items[this.pos]))
			name += this.items[this.pos++];

		return name.toUpperCase();
	};
	/**
	 * Reads an expression or a text: in quotation marks, a nested field, or up to the next space, quotation mark or
	 * nested field
	 * @returns {?{text: string, pattern: string, isWildcard: boolean, isQuoted: boolean, isValue: boolean,
	 * culture: ?Object, segments: Array<{text: string, source: *}>, quoteSource: *}} null at the end of the code.
	 * isValue: it holds the value of a nested field. culture: that of the value, when all digits of the text are in it.
	 * segments: the text in pieces, each with the source of its formatting. quoteSource: that of the quotation mark
	 * before the text.
	 */
	CIfFieldCode.prototype.readText = function()
	{
		this.skipSpaces();
		if (this.pos >= this.items.length)
			return null;

		let result = {text : "", pattern : "", isWildcard : false, isQuoted : false, isValue : false, culture : null, segments : [], quoteSource : null};
		let first  = this.items[this.pos];
		if ("string" !== typeof first)
		{
			this.add(result, first, this.sources[this.pos++]);
		}
		else if (-1 !== QUOTES_OPEN.indexOf(first))
		{
			result.quoteSource = this.sources[this.pos++];
			result.isQuoted    = true;
			this.readQuoted(result, "\"" === first ? "\"" : QUOTES_CLOSE);
		}
		else
		{
			this.readUnquoted(result);
		}
		return result;
	};
	CIfFieldCode.prototype.readQuoted = function(result, close)
	{
		while (this.pos < this.items.length)
		{
			let item = this.items[this.pos++];

			// \" is a quotation mark, as in the other field codes
			if ("\\" === item && "\"" === this.items[this.pos])
				item = this.items[this.pos++];
			else if ("string" === typeof item && -1 !== close.indexOf(item))
				return;

			this.add(result, item, this.sources[this.pos - 1]);
		}
	};
	CIfFieldCode.prototype.readUnquoted = function(result)
	{
		while (this.pos < this.items.length)
		{
			let item = this.items[this.pos];
			if ("string" !== typeof item || " " === item || "\t" === item || -1 !== QUOTES_OPEN.indexOf(item))
				return;

			this.add(result, item, this.sources[this.pos++]);
		}
	};
	/**
	 * Adds a character of the code or the value of a nested field. Only the ? and * of the code are wildcards.
	 */
	CIfFieldCode.prototype.add = function(result, item, source)
	{
		let text = "string" === typeof item ? item : item.value;
		let last = result.segments[result.segments.length - 1];
		// The culture is that of the one piece with digits. A text without them, such as a unit, does not change it.
		if (/\d/.test(text))
			result.culture = !/\d/.test(result.text) && item.culture ? item.culture : null;

		if (last && last.source === (source || null))
			last.text += text;
		else
			result.segments.push({text : text, source : source || null});

		if ("string" !== typeof item)
		{
			result.text    += item.value;
			result.pattern += escapeRegExp(item.value);
			result.isValue  = true;
		}
		else if ("*" === item || "?" === item)
		{
			result.text      += item;
			result.pattern   += "*" === item ? "[\\s\\S]*" : "[\\s\\S]";
			result.isWildcard = true;
		}
		else
		{
			result.text    += item;
			result.pattern += escapeRegExp(item);
		}
	};
	/**
	 * @returns {?string} null when the next piece of the code is no operator
	 */
	CIfFieldCode.prototype.readOperator = function()
	{
		let item = this.readText();
		return item && !item.isQuoted && !item.isValue && Object.prototype.hasOwnProperty.call(OPERATORS, item.text) ? item.text : null;
	};
	/**
	 * Reads the text for a comparison that holds or does not hold. A switch starts with a backslash and is no text.
	 * @returns {{text: string, segments: Array<{text: string, source: *}>}}
	 */
	CIfFieldCode.prototype.readResultText = function()
	{
		this.skipSpaces();
		if ("\\" === this.items[this.pos])
			return {text : "", segments : []};

		return this.readText() || {text : "", segments : []};
	};
	/**
	 * Reads the \* switches: the one that sets the case of the result, and MERGEFORMAT
	 * @returns {string} Upper, Lower, FirstCap, Caps or an empty string
	 */
	CIfFieldCode.prototype.readTextFormat = function()
	{
		let format = "";
		for (let item = this.readText(); item; item = this.readText())
		{
			if (0 !== item.text.indexOf("\\*"))
				continue;

			let name = item.text.length > 2 ? item : this.readText();
			name = (name ? name.text : "").replace("\\*", "").toUpperCase();
			if ("MERGEFORMAT" === name)
				this.isMergeFormat = true;

			format = TEXT_FORMATS[name] || format;
		}
		return format;
	};

	function escapeRegExp(text)
	{
		return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
	}
	/**
	 * A number read as the proprietary editors read the numbers of a field code: with the decimal separator of the
	 * language, and with its group separator only between groups of three digits. In Danish "1.000" is 1000, "1,5" is
	 * 1.5 and "1.5" is no number. A unit or another text can follow, as in "1.000 kg" and "10a", but no digits and no
	 * operators: "10-12" and "10%" are no numbers.
	 * @param {string} text
	 * @param {{NumberGroupSeparator: string, NumberDecimalSeparator: string}} [culture] the editor's language without it
	 * @returns {?number}
	 */
	function parseLocalNumber(text, culture)
	{
		culture = culture || AscCommon.g_oDefaultCultureInfo;
		let group   = escapeRegExp(culture.NumberGroupSeparator);
		let decimal = escapeRegExp(culture.NumberDecimalSeparator);
		let match   = new RegExp("^\\s*([-+]?)(\\d+|\\d{1,3}(?:" + group + "\\d{3})+)(?:" + decimal + "(\\d+))?[^\\d+\\-*/%^]*$").exec(text);
		if (!match)
			return null;

		return parseFloat(match[1] + match[2].split(culture.NumberGroupSeparator).join("") + "." + (match[3] || "0"));
	}
	/**
	 * The number that an expression stands for. What is written in the code is in the editor's language; the value of
	 * a nested field can be written in another way, such as one from the data source.
	 * @param {{text: string, isQuoted: boolean, isWildcard: boolean, culture: ?Object}} expression
	 * @returns {?number}
	 */
	function toNumber(expression)
	{
		// Outside quotation marks an asterisk after a number is no wildcard: 1* is 1
		let text   = !expression.isQuoted && expression.isWildcard ? expression.text.replace(/\*+$/, "") : expression.text;
		let number = expression.culture ? parseLocalNumber(text, expression.culture) : null;
		return null !== number ? number : parseLocalNumber(text);
	}
	/**
	 * The order of two texts in the editor's language, with lower case before upper case. An engine without language
	 * support, such as the one of the document builder, orders by the letters first and then puts lower case first.
	 * @returns {number} negative, zero or positive
	 */
	function compareTexts(a, b)
	{
		if ("undefined" !== typeof Intl && Intl.Collator)
		{
			try
			{
				return new Intl.Collator(AscCommon.g_oDefaultCultureInfo.Name, {"caseFirst" : "lower"}).compare(a, b);
			}
			catch (e)
			{
				// A language that the engine does not know: the order below
			}
		}

		let lowerA = a.toLowerCase();
		let lowerB = b.toLowerCase();
		if (lowerA !== lowerB)
			return lowerA < lowerB ? -1 : 1;

		return a === b ? 0 : (a > b ? -1 : 1);
	}
	/**
	 * Whether the comparison of an IF field holds, as the proprietary editors decide it. The first expression decides
	 * how: a number outside quotation marks is compared as a number, and then the second expression is read as a
	 * number too. Everything else is compared as text: with = and <> exactly, upper and lower case kept apart, and
	 * with the wildcards ? and * in the second text; with the other operators in the order of the language.
	 */
	function compareIf(left, operator, right)
	{
		let a = left.isQuoted ? null : toNumber(left);
		let b = null !== a ? toNumber(right) : null;
		if (null !== b)
			return OPERATORS[operator](a, b);

		if ("=" === operator || "<>" === operator)
		{
			let isEqual = right.isWildcard ? new RegExp("^" + right.pattern + "$").test(left.text) : left.text === right.text;
			return isEqual === ("=" === operator);
		}

		return OPERATORS[operator](compareTexts(left.text, right.text), 0);
	}
	/**
	 * Reads the comparison that the code of a field starts with: the name of the field, two expressions and the
	 * operator between them
	 * @param {CIfFieldCode} code
	 * @param {string} name the name of the field, in upper case
	 * @returns {?boolean} whether the comparison holds; null when the code is that of another field or no comparison
	 * that can be read
	 */
	function readComparison(code, name)
	{
		if (name !== code.readName())
			return null;

		let left     = code.readText();
		let operator = code.readOperator();
		let right    = code.readText();
		return left && operator && right ? compareIf(left, operator, right) : null;
	}
	/**
	 * Whether the comparison of a NEXTIF or SKIPIF field holds. It is read and decided as that of an IF field.
	 * @param {Array<string|{text: string, source: *}|{value: string, source: *}>} parts the code in order: its text,
	 * and the values of the fields nested in it
	 * @param {string} name NEXTIF or SKIPIF
	 * @returns {?boolean} null when the code is that of another field or no comparison that can be read
	 */
	function calculateFieldComparison(parts, name)
	{
		return readComparison(new CIfFieldCode(parts), name);
	}
	/**
	 * The pieces of a text after its case is changed, which keeps its length
	 */
	function formatSegments(segments, text)
	{
		let pos = 0;
		return segments.map(function(segment)
		{
			pos += segment.text.length;
			return {text : text.substring(pos - segment.text.length, pos), source : segment.source};
		});
	}
	/**
	 * The result of an IF field in a mail merge: the text for a comparison that holds, or the text for one that does
	 * not, with the case switch of the field applied. As in the proprietary editors the result is formatted like that
	 * text in the code, piece by piece, unless the field has the MERGEFORMAT switch, which keeps the formatting of
	 * its result.
	 * @param {Array<string|{text: string, source: *}|{value: string, source: *}>} parts the code in order: its text,
	 * and the values of the fields nested in it
	 * @returns {?{text: string, segments: ?Array<{text: string, source: *}>, culture: ?Object}} null when the code is
	 * no comparison that can be read. segments: the text in pieces with the sources of their formatting, as given with
	 * the parts; null to keep the formatting of the result. culture: that of a nested field, when all digits of the
	 * text are in its value.
	 */
	function calculateIfField(parts)
	{
		let code  = new CIfFieldCode(parts);
		let holds = readComparison(code, "IF");
		if (null === holds)
			return null;

		let trueText  = code.readResultText();
		let falseText = code.readResultText();
		let chosen    = holds ? trueText : falseText;
		let text      = applyTextFormat(chosen.text, code.readTextFormat());
		let hasSource = chosen.segments.some(function(segment) { return null !== segment.source; });
		return {text : text, segments : !code.isMergeFormat && hasSource ? formatSegments(chosen.segments, text) : null, culture : chosen.culture || null};
	}

	//------------------------------------------------------Rules-------------------------------------------------------
	// The fields that a rule can be, whether they compare, and the result they show in the template
	const RULES = {
		"IF"       : {isComparison : true,  result : "If"},
		"NEXTIF"   : {isComparison : true,  result : "Next Record If"},
		"SKIPIF"   : {isComparison : true,  result : "Skip Record If"},
		"NEXT"     : {isComparison : false, result : "Next Record"},
		"MERGEREC" : {isComparison : false, result : "Merge Record #"},
		"MERGESEQ" : {isComparison : false, result : "Merge Sequence #"}
	};

	// What a text of a rule cannot hold: each of these quotation marks ends it in the proprietary editors, which show
	// the backslash of \" too
	const NOT_IN_RULE_TEXT = /["\u201C\u201D\u201E\u00AB\u00BB]/;

	/**
	 * Splits a text at the merge fields in it, which are written as in the template: \u00ABName\u00BB. Only the names
	 * of known fields count, as a text can hold such quotation marks itself.
	 * @param {string} text
	 * @param {string[]} fieldNames
	 * @returns {Array<{text: string}|{field: string}>}
	 */
	function splitAtFields(text, fieldNames)
	{
		return text.split(/(\u00AB[^\u00AB\u00BB]*\u00BB)/).filter(Boolean).map(function(piece)
		{
			let name = /^\u00AB[^\u00AB\u00BB]*\u00BB$/.test(piece) ? piece.slice(1, -1) : null;
			return -1 !== fieldNames.indexOf(name) ? {field : name} : {text : piece};
		});
	}
	/**
	 * The name of a merge field, from a code that has nothing but the name
	 * @param {string} code
	 * @returns {?string} null for a code with switches, for another field, and for a name that the code does not give
	 */
	function readPlainMergeFieldName(code)
	{
		let match = /^[ \t]*MERGEFIELD[ \t]+("(?:\\"|[^"])*"|[^ \t"]+)[ \t]*$/i.exec(code);
		if (!match)
			return null;

		let name = new CFieldInstructionParser().GetInstructionClass(code).GetName();
		return name && (name === match[1] || quote(name) === match[1] || "\"" + name + "\"" === match[1]) ? name : null;
	}
	/**
	 * The code of a merge field that has nothing but a name
	 * @param {string} name
	 * @returns {string}
	 */
	function createMergeFieldCode(name)
	{
		return " MERGEFIELD " + quote(name) + " ";
	}
	/**
	 * Whether the code of a merge field gives its name again. It does not for a name that starts with a backslash, or one
	 * that ends with a backslash and has to be quoted.
	 */
	function isWritableFieldName(name)
	{
		return !!name && name === readPlainMergeFieldName(createMergeFieldCode(name));
	}
	/**
	 * The field code of a mail merge rule
	 * @param {{type: string, field: string, operator: string, value: string, trueText: string, falseText: string}} rule
	 * the texts and the value can hold merge fields, written as \u00ABName\u00BB
	 * @param {string[]} fieldNames the names that are merge fields in the texts and in the value
	 * @returns {?Array<{text: string, role: ?string}|{field: string, role: ?string}>} the code in order: its text and
	 * the merge fields nested in it. role: trueText or falseText for the pieces of these texts. null when the rule
	 * cannot be written as a field.
	 */
	function createRuleCode(rule, fieldNames)
	{
		let kind = Object.prototype.hasOwnProperty.call(RULES, rule.type) ? RULES[rule.type] : null;
		if (!kind)
			return null;

		if (!kind.isComparison)
			return [{text : " " + rule.type + " ", role : null}];

		if (!isWritableFieldName(rule.field) || !Object.prototype.hasOwnProperty.call(OPERATORS, rule.operator))
			return null;

		let texts  = "IF" === rule.type ? ["value", "trueText", "falseText"] : ["value"];
		let pieces = texts.map(function(name) { return splitAtFields(rule[name] || "", fieldNames); });
		let isValid = pieces.every(function(text, index)
		{
			// A backslash at the end would take the closing quotation mark into the text
			return !/\\$/.test(rule[texts[index]] || "") && text.every(function(piece)
			{
				return undefined !== piece.field ? isWritableFieldName(piece.field) : !NOT_IN_RULE_TEXT.test(piece.text);
			});
		});
		if (!isValid)
			return null;

		let code = [{text : " " + rule.type + " ", role : null}, {field : rule.field, role : null}, {text : " " + rule.operator, role : null}];
		texts.forEach(function(name, index)
		{
			let role = "value" === name ? null : name;
			code.push({text : " ", role : null}, {text : "\"", role : role});
			pieces[index].forEach(function(piece)
			{
				code.push(undefined !== piece.field ? {field : piece.field, role : role} : {text : piece.text, role : role});
			});
			code.push({text : "\"", role : role});
		});
		code.push({text : " ", role : null});
		return code;
	}
	/**
	 * Reads a field code as a mail merge rule
	 * @param {Array<{text: string, source: *}|{value: string, source: *}>} parts the code in order: its text, and for
	 * each merge field nested in it its name as value, written as \u00ABName\u00BB
	 * @returns {?{type: string, field: string, operator: string, value: string, trueText: string, falseText: string,
	 * sources: {trueText: Array, falseText: Array}}} null for a code that a rule cannot hold without a loss, such as one
	 * with switches, or one that compares anything but a merge field. sources: where the formatting of the texts comes
	 * from, piece by piece.
	 */
	function readRuleCode(parts)
	{
		let code = new CIfFieldCode(parts);
		let type = code.readName();
		if (!Object.prototype.hasOwnProperty.call(RULES, type))
			return null;

		let rule = {type : type, field : "", operator : "=", value : "", trueText : "", falseText : "", sources : {trueText : [], falseText : []}};
		if (RULES[type].isComparison)
		{
			let left     = code.readText();
			let operator = code.readOperator();
			let right    = code.readText();
			// In quotation marks the merge field would be compared as text, which a rule does not tell apart
			if (!left || !operator || !right || left.isQuoted || !left.isValue || 1 !== left.segments.length)
				return null;

			// Outside quotation marks 26* is the number 26, but a rule writes it in quotation marks, as a text with a wildcard.
			// Such a number can start with a space that does not break.
			if (!right.isQuoted && /^\s*[-+]?\d[\s\S]*\*$/.test(right.text))
				return null;

			rule.field    = left.text.slice(1, -1);
			rule.operator = operator;
			rule.value    = right.text;
		}
		if ("IF" === type)
		{
			["trueText", "falseText"].forEach(function(name)
			{
				let text = code.readResultText();
				rule[name]         = text.text;
				// An empty text is formatted like its quotation marks
				rule.sources[name] = text.segments.length || !text.quoteSource ? text.segments.map(function(segment) { return segment.source; }) : [text.quoteSource];
			});
		}
		code.skipSpaces();
		return code.pos >= code.items.length && isWritable(rule, parts) ? rule : null;
	}
	/**
	 * Whether a rule that was read gives the same code again. A text can hold what a rule cannot write, and one that looks
	 * like a merge field would become one.
	 */
	function isWritable(rule, parts)
	{
		let names = parts.filter(function(part) { return undefined !== part.value; }).map(function(part) { return part.value.slice(1, -1); });
		let code  = createRuleCode(rule, names);
		return !!code && names.length === code.filter(function(part) { return undefined !== part.field; }).length;
	}
	/**
	 * What the field of a rule shows in the template. It has to show something, or it could not be found again.
	 * @param {{type: string, trueText: string, falseText: string}} rule
	 * @returns {string}
	 */
	function getRuleResult(rule)
	{
		return ("IF" === rule.type && (rule.trueText || rule.falseText))
			|| "\u00AB" + AscCommon.translateManager.getValue(RULES[rule.type].result) + "\u00BB";
	}

	/**
	 * A mail merge field other than MERGEFIELD: IF, NEXT, NEXTIF, SKIPIF, MERGEREC, MERGESEQ or FILLIN. Read as their
	 * own type they are not taken for cross-references, and updating them keeps their result. The mail merge fills IF,
	 * MERGEREC and MERGESEQ and follows NEXT, NEXTIF and SKIPIF; FILLIN is not evaluated.
	 * @constructor
	 * @extends AscWord.FieldInstructionBase
	 * @param {number} type
	 */
	function CFieldInstructionOtherMailMergeField(type)
	{
		AscWord.FieldInstructionBase.call(this);

		this.Type = type;
	}
	CFieldInstructionOtherMailMergeField.prototype = Object.create(AscWord.FieldInstructionBase.prototype);
	CFieldInstructionOtherMailMergeField.prototype.constructor = CFieldInstructionOtherMailMergeField;
	CFieldInstructionOtherMailMergeField.prototype.ToString = function()
	{
		return this.InstructionLine;
	};
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'].CFieldInstructionMERGEFIELD = CFieldInstructionMERGEFIELD;
	window['AscWord'].CFieldInstructionOtherMailMergeField = CFieldInstructionOtherMailMergeField;
	window['AscWord'].quoteFieldArgument = quote;
	window['AscWord'].calculateIfField = calculateIfField;
	window['AscWord'].calculateFieldComparison = calculateFieldComparison;
	window['AscWord'].createMailMergeRuleCode = createRuleCode;
	window['AscWord'].readMailMergeRuleCode = readRuleCode;
	window['AscWord'].readPlainMergeFieldName = readPlainMergeFieldName;
	window['AscWord'].createMergeFieldCode = createMergeFieldCode;
	window['AscWord'].getMailMergeRuleResult = getRuleResult;
	
})(window);
