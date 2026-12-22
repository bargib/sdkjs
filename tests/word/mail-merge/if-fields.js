// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();

	// The preview reports to the interface, which these tests do not have
	editor.sync_PreviewMailMergeResult = function () {};
	editor.sync_EndPreviewMailMergeResult = function () {};

	const records = [
		{ Name : 'Anna', Gender : 'F', Amount : '1500', City : 'Ishøj' },
		{ Name : 'Bo', Gender : 'M', Amount : '90', City : '' }
	];

	// Adds a run to the paragraph. Its items are text, {instr : '...'} for field code and field chars.
	function addRun(paragraph, items, bold)
	{
		const run = AscTest.CreateRun();
		if (bold)
			run.SetBold(true);

		items.forEach(function (item) {
			if (typeof item === 'string')
			{
				run.AddText(item);
			}
			else if (undefined !== item.instr)
			{
				run.AddInstrText(item.instr);
			}
			else
			{
				run.AddToContent(-1, item);
				item.SetRun(run);
			}
		});
		paragraph.AddToContent(paragraph.Content.length - 1, run);
		return run;
	}

	function fieldChars()
	{
		return {
			begin    : new ParaFieldChar(fldchartype_Begin, logicDocument),
			separate : new ParaFieldChar(fldchartype_Separate, logicDocument),
			end      : new ParaFieldChar(fldchartype_End, logicDocument)
		};
	}

	// A field nested in the code of another field: {code : ' MERGEFIELD Name ', result : '«Name»'}, or with its
	// own pieces of code in `pieces`
	function nested(code, result)
	{
		return { pieces : Array.isArray(code) ? code : [code], result : undefined === result ? '«»' : result };
	}

	function merge(name)
	{
		return nested(' MERGEFIELD ' + name + ' ', '«' + name + '»');
	}

	// The run items of a field. The pieces of its code are text, and fields made with nested() or merge().
	function fieldItems(pieces, result)
	{
		const chars = fieldChars();
		let items = [chars.begin];
		pieces.forEach(function (piece) {
			if (typeof piece === 'string')
				items.push({ instr : piece });
			else
				items = items.concat(fieldItems(piece.pieces, piece.result));
		});
		return items.concat([chars.separate, result, chars.end]);
	}

	function addField(paragraph, pieces, result, bold)
	{
		return addRun(paragraph, fieldItems(pieces, result), bold);
	}

	function newTemplate()
	{
		AscTest.ClearDocument();
		logicDocument.FieldsManager = new CDocumentFieldsManager();
		logicDocument.MailMergeMap = records;
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		return paragraph;
	}

	// The texts of the merged letters: the paragraphs that do not end a section
	function letters(merged)
	{
		return merged.Content.filter(function (element, index) {
			return element.IsParagraph() && !element.Get_SectionPr() && index < merged.Content.length - 1;
		}).map(AscTest.GetParagraphText);
	}

	function fieldBegins(paragraph)
	{
		const begins = [];
		paragraph.ProcessComplexFields();
		paragraph.CheckRunContent(function (run) {
			run.Content.forEach(function (item) {
				if (para_FieldChar === item.Type && item.IsBegin())
					begins.push(item);
			});
		});
		return begins;
	}

	// The runs of a paragraph as text, with | between them, to see that the structure comes back
	function runs(paragraph)
	{
		return paragraph.Content.map(function (run) {
			return run.Content.map(function (item) {
				return para_Text === item.Type || para_Space === item.Type ? String.fromCodePoint(item.Value) : '<' + item.Type + '>';
			}).join('');
		}).join('|');
	}

	// The text that a paragraph shows: without what stands in the code of a field, such as the result of a field
	// nested there
	function shown(paragraph)
	{
		const inCode = [];
		let text = '';
		paragraph.CheckRunContent(function (run) {
			run.Content.forEach(function (item) {
				if (para_FieldChar === item.Type && item.IsBegin())
					inCode.push(true);
				else if (para_FieldChar === item.Type && item.IsSeparate())
					inCode[inCode.length - 1] = false;
				else if (para_FieldChar === item.Type && item.IsEnd())
					inCode.pop();
				else if ((para_Text === item.Type || para_Space === item.Type) && -1 === inCode.indexOf(true))
					text += String.fromCodePoint(item.Value);
			});
		});
		return text;
	}

	function inEditorLanguage(lcid, check)
	{
		const editorCulture = AscCommon.g_oDefaultCultureInfo;
		AscCommon.g_oDefaultCultureInfo = AscCommon.g_aCultureInfos[lcid];
		try
		{
			check();
		}
		finally
		{
			AscCommon.g_oDefaultCultureInfo = editorCulture;
		}
	}

	// The value of a merge field in the code of another field, as the mail merge reads it
	function data(value, switches)
	{
		const instruction = new CFieldInstructionParser().GetInstructionClass(' MERGEFIELD Value ' + (switches || ''));
		const merged = instruction.GetMergedValue(value, 1030);
		return { value : merged.text, culture : merged.culture };
	}

	// The result of an IF field whose code is given as text, or as pieces: text and {value : '...'} for a nested field
	function result(code)
	{
		const calculated = AscWord.calculateIfField(Array.isArray(code) ? code : [code]);
		return calculated ? calculated.text : null;
	}

	// An IF field as in a file, with its parts in their own runs: the text for "M" is bold in the code, the text
	// for everything else is italic, and the result in the template is underlined
	function addFormattedIf(paragraph, switches)
	{
		const outer = fieldChars();
		addRun(paragraph, [outer.begin]);
		addRun(paragraph, fieldItems([' IF ', merge('Gender'), ' = "M" '], '').slice(1, -3));
		addRun(paragraph, [{ instr : '"Mr."' }]).SetBold(true);
		addRun(paragraph, [{ instr : ' ' }]);
		addRun(paragraph, [{ instr : '"Ms."' }]).SetItalic(true);
		addRun(paragraph, [{ instr : (switches || '') + ' ' }]);
		addRun(paragraph, [outer.separate]);
		addRun(paragraph, ['Mr.']).SetUnderline(true);
		addRun(paragraph, [outer.end]);
	}

	// How the run with this text is formatted: b for bold, i for italic, u for underlined
	function formatOf(paragraph, text)
	{
		const run = paragraph.Content.filter(function (item) {
			return item instanceof AscWord.ParaRun && item.GetText() === text;
		})[0];
		if (!run)
			return null;

		const pr = run.Get_CompiledPr(false);
		return (pr.Bold ? 'b' : '') + (pr.Italic ? 'i' : '') + (pr.Underline ? 'u' : '');
	}

	QUnit.module('IF field: the comparison');

	// The results below are those of the Danish version of the proprietary editor, checked on 22 December 2026 with
	// IF fields that need no data source. Where it shows an error text or no sensible result, the code is no
	// comparison here and gives null: the field is left as it is.
	function checkInDanish(assert, cases)
	{
		inEditorLanguage(1030, function () {
			cases.forEach(function (item) {
				assert.strictEqual(result(item[0]), item[1], item[0].trim());
			});
		});
	}

	QUnit.test('texts are compared exactly, with wildcards in the second text', function (assert) {
		checkInDanish(assert, [
			[' IF "M" = "m" "same" "different" ', 'different'],
			[' IF "M" = "M" "same" "different" ', 'same'],
			[' IF "M " = "M" "same" "different" ', 'different'],
			[' IF "" = "" "same" "different" ', 'same'],
			[' IF "a"="a" "yes" "no" ', 'yes'],
			[' IF "Ishøj" = "Is*" "yes" "no" ', 'yes'],
			[' IF "Ishøj" = "I?høj" "yes" "no" ', 'yes'],
			[' IF "Ishøj" <> "Is*" "yes" "no" ', 'no'],
			[' IF Ishøj = Is* "yes" "no" ', 'yes'],
			[' IF "Is*" = "Ishøj" "yes" "no" ', 'no']
		]);
		assert.strictEqual(result(' IF "abc" = "a.c" "yes" "no" '), 'no', 'a point is no wildcard');
	});

	QUnit.test('the first expression decides between numbers and text', function (assert) {
		checkInDanish(assert, [
			[' IF 10 > 9 "yes" "no" ', 'yes'],
			[' IF -5 < 0 "yes" "no" ', 'yes'],
			[' IF 05 = 5 "same" "different" ', 'same'],
			[' IF "10" > "9" "yes" "no" ', 'no'],
			[' IF "05" = "5" "same" "different" ', 'different'],
			[' IF 10 > "9" "yes" "no" ', 'yes'],
			[' IF "10" > 9 "yes" "no" ', 'no'],
			[' IF 10 > 9a "yes" "no" ', 'yes'],
			[' IF 123 = 1* "yes" "no" ', 'no'],
			[' IF "abc" > 5 "yes" "no" ', 'yes']
		]);
	});

	QUnit.test('numbers in the code are written in the editor language', function (assert) {
		checkInDanish(assert, [
			[' IF 1,50 = 1,5 "same" "different" ', 'same'],
			[' IF 2,5 < 10,5 "yes" "no" ', 'yes'],
			[' IF 1,0 = 1 "same" "different" ', 'same'],
			[' IF 1.000 > 999 "yes" "no" ', 'yes'],
			[' IF 1.5 > 10 "yes" "no" ', 'no'],
			[' IF 1.50 = 1.5 "same" "different" ', 'different'],
			[' IF "1,5" > 1 "yes" "no" ', 'yes'],
			[' IF "1.000" > 999 "yes" "no" ', 'no'],
			[' IF "1.234,5" > 1000 "yes" "no" ', 'no']
		]);
		inEditorLanguage(1033, function () {
			assert.strictEqual(result(' IF 1.50 = 1.5 "same" "different" '), 'same', 'English: a point is the decimal separator');
			assert.strictEqual(result(' IF 1,000 > 999 "yes" "no" '), 'yes', 'English: a comma groups three digits');
			assert.strictEqual(result(' IF 1,50 = 1,5 "same" "different" '), 'different', 'English: 1,50 is no number');
		});
	});

	// Also checked in the Danish version of the proprietary editor, with the values in the data source
	QUnit.test('a unit or a text can follow a number, in both expressions', function (assert) {
		inEditorLanguage(1030, function () {
			const check = function (value, left, right) {
				const nestedValue = data(value);
				const holds = function (code) { return 'yes' === result(code.concat([' "yes" "no" '])); };
				assert.deepEqual([' = 10', ' > 9', ' < 9'].map(function (code) { return holds([' IF ', nestedValue, code]); }), left, value);
				assert.deepEqual([' IF 10 = ', ' IF 9 < ', ' IF 9 > '].map(function (code) { return holds([code, nestedValue]); }), right,
					value + ' as the second expression');
			};
			['10', '10a', '10 a', '10 (a)', '10, st.', '10. sal', '10;', '10 \u20AC', '10?', '0010', '10\u00BD'].forEach(function (value) {
				check(value, [true, true, false], [true, true, false]);
			});
			['10-', '10 %', '10*', '10/a', '10a-5', '1/2', '20-12-2026', '(10)', '1.5', ''].forEach(function (value) {
				check(value, [false, false, true], [false, false, true]);
			});
			['1.500 kr.', '1.234,5 kg', '10,5a', '2635 Ish\u00F8j', 'a10'].forEach(function (value) {
				check(value, [false, true, false], [false, true, false]);
			});
		});
		checkInDanish(assert, [
			[' IF 1500 = "1.500,00 kg" "same" "different" ', 'same'],
			[' IF 1.500kg > 999 "yes" "no" ', 'yes'],
			[' IF 10a = 10 "same" "different" ', 'same'],
			[' IF 10% > 9 "yes" "no" ', 'no'],
			[' IF 1 = "1.5" "same" "different" ', 'different'],
			[' IF 12 = "12-34" "same" "different" ', 'different']
		]);
	});

	QUnit.test('wildcards for a number', function (assert) {
		checkInDanish(assert, [
			[' IF 2635 = "26*" "yes" "no" ', 'yes'],
			[' IF 2635 <> "26*" "yes" "no" ', 'no'],
			[' IF 2635 = "*" "yes" "no" ', 'yes'],
			[' IF 2635 = "a*" "yes" "no" ', 'no'],
			[' IF 2635 = "26??" "yes" "no" ', 'no'],
			[' IF 2635 = 26* "yes" "no" ', 'no'],
			[' IF 2635 = "" "yes" "no" ', 'no']
		]);
	});

	QUnit.test('texts are ordered as in the editor language, lower case first', function (assert) {
		checkInDanish(assert, [
			[' IF "a" < "b" "yes" "no" ', 'yes'],
			[' IF "B" < "a" "yes" "no" ', 'no'],
			[' IF "å" > "z" "yes" "no" ', 'yes'],
			[' IF "a" < "A" "yes" "no" ', 'yes'],
			[' IF "A" < "a" "yes" "no" ', 'no'],
			[' IF "a" < "B" "yes" "no" ', 'yes'],
			[' IF "a" <= "A" "yes" "no" ', 'yes'],
			[' IF "a" >= "A" "yes" "no" ', 'no']
		]);
	});

	QUnit.test('without language support texts are ordered by their letters, lower case first', function (assert) {
		// As in the document builder, whose engine has no Intl
		const intl = window.Intl;
		window.Intl = undefined;
		try
		{
			checkInDanish(assert, [
				[' IF "a" < "b" "yes" "no" ', 'yes'],
				[' IF "B" < "a" "yes" "no" ', 'no'],
				[' IF "a" < "A" "yes" "no" ', 'yes'],
				[' IF "A" < "a" "yes" "no" ', 'no'],
				[' IF "a" < "B" "yes" "no" ', 'yes'],
				[' IF "a" <= "A" "yes" "no" ', 'yes'],
				[' IF "a" >= "A" "yes" "no" ', 'no'],
				[' IF "a" <= "a" "yes" "no" ', 'yes']
			]);
		}
		finally
		{
			window.Intl = intl;
		}
	});

	QUnit.test('the texts for a comparison that holds or not', function (assert) {
		checkInDanish(assert, [
			[' IF 1 = 2 "yes" ', ''],
			[' IF 1 = 1 \u201Dyes\u201D \u201Dno\u201D ', 'yes'],
			[' IF 1 = 1 yes no ', 'yes'],
			[' IF 1 = 1 "yes" "no" \\* Upper ', 'YES']
		]);
		assert.strictEqual(result(' IF 1 = 1 '), '', 'no texts at all');
		assert.strictEqual(result(' IF 1 = 1 "Dear Mr." "Dear Ms." '), 'Dear Mr.', 'a text with spaces');
		assert.strictEqual(result(' IF 1 = 1 "Say \\"hi\\"" "no" '), 'Say "hi"', 'a quotation mark in a text');
		assert.strictEqual(result(' IF 1 = 1 \u201Cyes\u201D \u201Cno\u201D '), 'yes', 'English typographic quotation marks');
		assert.strictEqual(result(' IF 1 = 1 "yes" "no" \\* MERGEFORMAT '), 'yes', 'MERGEFORMAT is no text');
		assert.strictEqual(result(' IF 1 = 2 "yes" \\* MERGEFORMAT '), '', 'a switch is not taken for the second text');
		assert.strictEqual(result(' if 1 = 1 "yes" "no" '), 'yes', 'the field name in lower case');
	});

	QUnit.test('the result comes in pieces with the sources of their formatting', function (assert) {
		const code = function (switches) {
			return [' IF 1 = 1 "', { text : 'bold ', source : 'B' }, { text : 'and ', source : 'I' }, { value : 'Anna', source : 'F' },
				'" "no" ' + switches];
		};
		assert.deepEqual(AscWord.calculateIfField(code('')), {
			text : 'bold and Anna',
			segments : [{ text : 'bold ', source : 'B' }, { text : 'and ', source : 'I' }, { text : 'Anna', source : 'F' }],
			culture : null
		}, 'the text of the code and the value of a nested field');
		assert.deepEqual(AscWord.calculateIfField(code('\\* Upper ')).segments,
			[{ text : 'BOLD ', source : 'B' }, { text : 'AND ', source : 'I' }, { text : 'ANNA', source : 'F' }], 'with the case switch');
		assert.strictEqual(AscWord.calculateIfField(code('\\* MERGEFORMAT ')).segments, null,
			'MERGEFORMAT keeps the formatting of the result');
		assert.deepEqual(AscWord.calculateIfField([' IF 1 = 1 "', { text : 'Straße ', source : 'B' }, { text : 'Nord', source : 'I' },
			'" "no" \\* Upper ']).segments, [{ text : 'STRAßE ', source : 'B' }, { text : 'NORD', source : 'I' }],
			'a letter without a single capital stays, so the pieces keep their length');
		assert.strictEqual(AscWord.calculateIfField([' IF 1 = 1 "yes" "no" ']).segments, null, 'no sources given');
	});

	QUnit.test('code that is no comparison gives no result', function (assert) {
		checkInDanish(assert, [
			[' IF 10>9 "yes" "no" ', null],
			[' IF 1 == 1 "yes" "no" ', null],
			[' IF 1 "yes" "no" ', null],
			[' IF a="a" "yes" "no" ', null],
			[' IF "a"=a "yes" "no" ', null],
			[' IF 1 toString 2 "yes" "no" ', null],
			[' IF 1 __proto__ 2 "yes" "no" ', null]
		]);
		assert.strictEqual(result(' IF '), null, 'no expressions');
		assert.strictEqual(result(' IF 1 = '), null, 'no second expression');
		assert.strictEqual(result(' NEXTIF 1 = 1 '), null, 'another field');
	});

	QUnit.test('the values of nested fields', function (assert) {
		const code = function (value) {
			return [' IF ', { value : value }, ' = "New York" "yes" "no" '];
		};
		assert.strictEqual(result(code('New York')), 'yes', 'a value with a space is one piece');
		assert.strictEqual(result(code('')), 'no', 'an empty value');
		assert.strictEqual(result([' IF ', { value : 'a "b" c' }, ' = ', { value : 'a "b" c' }, ' "yes" "no" ']), 'yes',
			'a value with quotation marks');
		assert.strictEqual(result([' IF', { value : 'M' }, '="M" "yes" "no" ']), 'yes', 'no spaces around the field');
		assert.strictEqual(result([' IF 1 = 1 "Dear ', { value : 'Anna' }, '!" "no" ']), 'Dear Anna!',
			'a value in a text, without spaces added around it');
		assert.strictEqual(result([' IF "What!" = ', { value : 'What?' }, ' "yes" "no" ']), 'no',
			'a question mark in a value is no wildcard');
		assert.strictEqual(result([' IF "What?" = ', { value : 'What?' }, ' "yes" "no" ']), 'yes');

		inEditorLanguage(1030, function () {
			assert.strictEqual(result([' IF ', { value : '1500' }, ' > 1000 "high" "low" ']), 'high', 'a number from the data source');
			assert.strictEqual(result([' IF ', { value : '90' }, ' > 1000 "high" "low" ']), 'low', '90 is less than 1000');
			assert.strictEqual(result([' IF ', data('1.234'), ' < 2 "low" "high" ']), 'low',
				'the data source gives a point as the decimal separator, also in Danish');
			assert.strictEqual(result([' IF ', data('1.234,5'), ' > 1000 "high" "low" ']), 'high', 'a Danish text in the data source');
			assert.strictEqual(result([' IF ', { value : '1.234' }, ' < 2 "low" "high" ']), 'high',
				'a value that is not from the data source is written as the code');
			assert.strictEqual(result([' IF 2 < ', { value : '1.234' }, ' "yes" "no" ']), 'yes', 'also as the second expression');
			assert.strictEqual(result([' IF ', data('1.234', '\\b " " \\f " "'), ' < 2 "low" "high" ']), 'low', 'spaces around it from the switches of the field');
			[['', ''], [' ', ''], ['', ' ']].forEach(function (around) {
				const inner = AscWord.calculateIfField([' IF 1 = 1 "', data(around[0]), data('1.234'), data(around[1]), '" "0" ']);
				assert.strictEqual(result([' IF ', { value : inner.text, culture : inner.culture }, ' < 2 "low" "high" ']), 'low',
					'empty values and spaces around it in an IF field');
			});
			assert.strictEqual(result([' IF ', { value : '1.000,50' }, ' > 1000 "high" "low" ']), 'high',
				'a value formatted in the editor language');
			assert.strictEqual(result([' IF "', { value : '90' }, '" > 1000 "high" "low" ']), 'high',
				'in quotation marks the value is compared as text, and the text 90 comes after 1000');
		});
	});

	QUnit.module('IF field: in the mail merge');

	QUnit.test('IF fields with a merge field in their code', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Dear ']);
		addField(paragraph, [' IF ', merge('Gender'), ' = "M" "Mr." "Ms." '], 'Mr.');
		addRun(paragraph, [' ']);
		addField(paragraph, [' MERGEFIELD Name '], '«Name»');

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Dear Ms. Anna', 'Dear Mr. Bo']);
		assert.strictEqual(fieldBegins(merged.Content[0]).length, 0, 'no field is left in the letter');
		assert.strictEqual(shown(paragraph), 'Dear Mr. «Name»', 'the template is left as it was');
	});

	QUnit.test('a merge field in the texts of an IF field', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' IF ', merge('City'), ' <> "" "from ', merge('City'), '." "no city" '], 'from «City».');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['from Ishøj.', 'no city']);
	});

	QUnit.test('numbers from the records are compared as numbers', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' IF ', merge('Amount'), ' > 1000 "high" "low" '], 'high');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['high', 'low']);
	});

	// Checked in the Danish version of the proprietary editor: 1.000 is a thousand, whether a merge field formats it
	// or an IF field gives it
	QUnit.test('a formatted number in the code of an IF field is compared as it is written', function (assert) {
		const formatted = nested(' MERGEFIELD Amount \\# "#,##0" ', '«Amount»');
		const merged = function (lcid, pieces) {
			const paragraph = newTemplate();
			addField(paragraph, pieces, 'x').Set_Lang({ Val : lcid });
			return letters(logicDocument.Get_MailMergedDocument());
		};
		inEditorLanguage(1030, function () {
			assert.deepEqual(merged(1030, [' IF ', formatted, ' > 999 "high" "low" ']), ['high', 'low'], '1.500 in Danish');
			assert.deepEqual(merged(1030, [' IF 999 < ', formatted, ' "high" "low" ']), ['high', 'low'], 'as the second expression');
			assert.deepEqual(merged(1033, [' IF ', formatted, ' > 999 "high" "low" ']), ['high', 'low'],
				'1,500 from a field in English');
			const inner = nested([' IF 1 = 1 "1.500" "0" '], 'x');
			assert.deepEqual(merged(1030, [' IF ', inner, ' < 2 "low" "high" ']), ['high', 'high'], 'the result of an IF field');
			const value = nested([' IF 1 = 1 ', merge('Amount'), ' "0" '], 'x');
			records[0].Amount = '1.500';
			assert.deepEqual(merged(1030, [' IF ', value, ' < 2 "low" "high" ']), ['low', 'high'],
				'the value 1.5 of the data source, given by an IF field');
			records[0].Amount = '1500';
		});
	});

	// Checked in the Danish version of the proprietary editor with the values 1.5 and 1500 in the data source
	QUnit.test('the other switches of a merge field do not change how its number is read', function (assert) {
		inEditorLanguage(1030, function () {
			['', '\\f " kg"', '\\f "kg"', '\\* Upper', '\\* Upper \\f " kg"'].forEach(function (switches) {
				[['1.5', ['no', 'no', 'yes', 'yes']], ['1500', ['yes', 'yes', 'no', 'no']]].forEach(function (item) {
					assert.deepEqual([' > 999', ' = 1500', ' < 2', ' = 1,5'].map(function (code) {
						return result([' IF ', data(item[0], switches), code, ' "yes" "no" ']);
					}), item[1], item[0] + ' ' + switches);
				});
			});
			const inner = AscWord.calculateIfField([' IF 1 = 1 "', data('2.5'), ' kg" "0" ']);
			assert.strictEqual(result([' IF ', { value : inner.text, culture : inner.culture }, ' > 10 "yes" "no" ']), 'no',
				'a unit that an IF field adds');
		});
	});

	QUnit.test('the case switch does not change how a text with a unit is read', function (assert) {
		const amounts = records.map(function (record) { return record.Amount; });
		inEditorLanguage(1030, function () {
			records[0].Amount = '1,500 kg';
			records[1].Amount = '1,500 KG';
			['', '\\* Upper ', '\\* Lower '].forEach(function (switches) {
				const paragraph = newTemplate();
				addField(paragraph, [' IF ', nested(' MERGEFIELD Amount ' + switches, 'x'), ' > 999 "high" "low" '], 'x').Set_Lang({ Val : 1033 });
				assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['low', 'low'], 'a field in English ' + switches);
			});
		});
		records.forEach(function (record, index) { record.Amount = amounts[index]; });
	});

	QUnit.test('characters outside the basic plane in the code', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' IF 1 = 1 "\u{1F600}!" "no" '], 'x');
		addField(paragraph, [' IF ', nested(' QUOTE ', '\u{1F600}'), ' = "\u{1F600}" "same" "different" '], 'x');
		assert.strictEqual(shown(logicDocument.Get_MailMergedDocument(0, 0).Content[0]), '\u{1F600}!same');
	});

	QUnit.test('the switches of a merge field apply in the code of an IF field', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' IF ', nested(' MERGEFIELD Name \\* Upper ', '«Name»'), ' = "ANNA" "yes" "no" '], 'no');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['yes', 'no']);
	});

	QUnit.test('an IF field in the texts of an IF field', function (assert) {
		const paragraph = newTemplate();
		const inner = nested([' IF ', merge('Amount'), ' > 1000 "Dr." "Ms." '], 'Ms.');
		addField(paragraph, [' IF ', merge('Gender'), ' = "M" "Mr." "', inner, '" '], 'Mr.');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dr.', 'Mr.']);
	});

	QUnit.test('a field that the mail merge does not fill stands for its result', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' IF ', nested(' PAGE ', '1'), ' = 1 "first page" "another page" '], 'another page');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['first page', 'first page']);
	});

	QUnit.test('the result is formatted as its text in the code', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Dear ']);
		addFormattedIf(paragraph);

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Dear Ms.', 'Dear Mr.']);
		assert.strictEqual(formatOf(merged.Content[0], 'Ms.'), 'i', 'italic, as the text for a comparison that does not hold');
		assert.strictEqual(formatOf(merged.Content[2], 'Mr.'), 'b', 'bold, as the text for a comparison that holds');
	});

	QUnit.test('with MERGEFORMAT the result keeps the formatting of the result in the template', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Dear ']);
		addFormattedIf(paragraph, ' \\* MERGEFORMAT');

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Dear Ms.', 'Dear Mr.']);
		assert.strictEqual(formatOf(merged.Content[0], 'Ms.'), 'u');
		assert.strictEqual(formatOf(merged.Content[2], 'Mr.'), 'u');
	});

	QUnit.test('a text with mixed formatting keeps it piece by piece', function (assert) {
		const paragraph = newTemplate();
		const chars = fieldChars();
		addRun(paragraph, [chars.begin, { instr : ' IF 1 = 1 "' }]);
		addRun(paragraph, [{ instr : 'bold ' }]).SetBold(true);
		addRun(paragraph, [{ instr : 'and italic' }]).SetItalic(true);
		addRun(paragraph, [{ instr : '" "no" ' }]);
		addRun(paragraph, [chars.separate]);
		addRun(paragraph, ['old']).SetUnderline(true);
		addRun(paragraph, [chars.end]);
		AscTest.Recalculate();
		const template = runs(paragraph);

		const letter = logicDocument.Get_MailMergedDocument().Content[0];
		assert.strictEqual(AscTest.GetParagraphText(letter), 'bold and italic');
		assert.strictEqual(formatOf(letter, 'bold '), 'b');
		assert.strictEqual(formatOf(letter, 'and italic'), 'i');

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(formatOf(paragraph, 'bold '), 'b', 'in the preview');
		assert.strictEqual(formatOf(paragraph, 'and italic'), 'i', 'in the preview');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(runs(paragraph), template, 'the template is back');
	});

	QUnit.test('a text that starts with a nested field is formatted as the result of that field', function (assert) {
		const paragraph = newTemplate();
		const outer = fieldChars();
		const inner = fieldChars();
		addRun(paragraph, [outer.begin, { instr : ' IF 1 = 1 "' }, inner.begin, { instr : ' MERGEFIELD Name ' }, inner.separate]);
		addRun(paragraph, ['«Name»'], true);
		addRun(paragraph, [inner.end, { instr : '" "no" ' }, outer.separate, 'old', outer.end]);

		const letter = logicDocument.Get_MailMergedDocument().Content[0];
		assert.strictEqual(AscTest.GetParagraphText(letter), 'Anna');
		assert.strictEqual(formatOf(letter, 'Anna'), 'b');
	});

	QUnit.test('an IF field that is no comparison keeps its result', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' IF ', merge('Gender'), ' "M" "Mr." "Ms." '], 'kept');

		const letter = logicDocument.Get_MailMergedDocument().Content[0];
		assert.strictEqual(AscTest.GetParagraphText(letter), 'kept');
		assert.strictEqual(fieldBegins(letter).length, 1, 'the field stays, with the value of the merge field in its code');
	});

	QUnit.test('an IF field in the code of a field that stays becomes code', function (assert) {
		const paragraph = newTemplate();
		const condition = nested([' IF ', merge('Gender'), ' = "M" "men" "women" '], 'men');
		addField(paragraph, [' HYPERLINK "https://example.org/', condition, '" '], 'link');

		const letter = logicDocument.Get_MailMergedDocument().Content[0];
		assert.strictEqual(AscTest.GetParagraphText(letter), 'link', 'the result of the outer field is kept');
		const begins = fieldBegins(letter);
		assert.strictEqual(begins.length, 1, 'only the outer field is left');
		assert.strictEqual(begins[0].GetComplexField().GetInstructionLine().trim(), 'HYPERLINK "https://example.org/women"');
	});

	QUnit.test('MERGEREC and MERGESEQ give the number of the record', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' MERGEREC '], '0');
		addRun(paragraph, ['/']);
		addField(paragraph, [' MERGESEQ '], '0');
		addRun(paragraph, [' ']);
		addField(paragraph, [' IF ', nested(' MERGESEQ ', '0'), ' = 1 "first" "later" '], 'first');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['1/1 first', '2/2 later'], 'all records');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument(1, 1)), ['2/1 first'],
			'only the second record: its number in the list is 2, among the merged letters 1');
	});

	QUnit.test('IF fields in the header of each letter and of the final section', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Body']);
		const header = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr()).GetElement(0);
		addField(header, [' IF ', merge('Gender'), ' = "M" "Mr." "Ms." '], 'Mr.');

		const merged = logicDocument.Get_MailMergedDocument();
		const headers = [];
		merged.Content.forEach(function (element) {
			const sectPr = element.Get_SectionPr && element.Get_SectionPr();
			if (sectPr)
				headers.push(sectPr);
		});
		headers.push(merged.SectPr);
		assert.deepEqual(headers.map(function (sectPr) {
			return AscTest.GetParagraphText(sectPr.Get_Header_Default().GetContent().GetElement(0));
		}), ['Ms.', 'Mr.', 'Mr.'], 'each letter, and the final section with the last record');
	});

	QUnit.module('IF field: in the preview');

	QUnit.test('the preview formats the result as its text in the code', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Dear ']);
		addFormattedIf(paragraph);
		AscTest.Recalculate();
		const template = runs(paragraph);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(formatOf(paragraph, 'Ms.'), 'i', 'first record');
		logicDocument.Preview_MailMergeResult(1);
		assert.strictEqual(formatOf(paragraph, 'Mr.'), 'b', 'second record');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(runs(paragraph), template, 'the template is back');
		assert.strictEqual(formatOf(paragraph, 'Mr.'), 'u', 'with the formatting of its result');
	});

	QUnit.test('the preview shows the result for each record and the template comes back', function (assert) {
		const paragraph = newTemplate();
		addRun(paragraph, ['Dear ']);
		addField(paragraph, [' IF ', merge('Gender'), ' = "M" "Mr." "Ms." '], 'Mr.');
		addRun(paragraph, [' no. ']);
		addField(paragraph, [' MERGEREC '], '0');
		addRun(paragraph, ['/']);
		addField(paragraph, [' MERGESEQ '], '0');
		AscTest.Recalculate();
		const template = runs(paragraph);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(shown(paragraph), 'Dear Ms. no. 1/', 'first record: no letters are merged, so MERGESEQ is empty');
		logicDocument.Preview_MailMergeResult(1);
		assert.strictEqual(shown(paragraph), 'Dear Mr. no. 2/', 'second record');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(runs(paragraph), template, 'the template is back, with the fields nested in the code');
	});
});
