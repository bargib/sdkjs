// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();

	// The preview reports to the interface, which these tests do not have
	editor.sync_PreviewMailMergeResult = function () {};
	editor.sync_EndPreviewMailMergeResult = function () {};

	const records = [
		{ Name : 'Anna', Gender : 'F' },
		{ Name : 'Bo', Gender : 'M' },
		{ Name : 'Carl', Gender : 'M' },
		{ Name : 'Dea', Gender : 'F' }
	];

	// Adds a run to the paragraph. Its items are text, {instr : '...'} for field code, field chars and footnote
	// references.
	function addRun(paragraph, items)
	{
		const run = AscTest.CreateRun();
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
				if (item.SetRun)
					item.SetRun(run);
			}
		});
		paragraph.AddToContent(paragraph.Content.length - 1, run);
		return run;
	}

	// A merge field nested in the code of another field
	function merge(name)
	{
		return { pieces : [' MERGEFIELD ' + name + ' '], result : '«' + name + '»' };
	}

	// The run items of a complex field. The pieces of its code are text, and fields made with merge(). Without a
	// result the field has no separator, as a NEXT field often has none.
	function fieldItems(pieces, result)
	{
		let items = [new ParaFieldChar(fldchartype_Begin, logicDocument)];
		pieces.forEach(function (piece) {
			if (typeof piece === 'string')
				items.push({ instr : piece });
			else
				items = items.concat(fieldItems(piece.pieces, piece.result));
		});
		if (undefined !== result)
			items.push(new ParaFieldChar(fldchartype_Separate, logicDocument), result);

		items.push(new ParaFieldChar(fldchartype_End, logicDocument));
		return items;
	}

	function addField(paragraph, pieces, result)
	{
		return addRun(paragraph, fieldItems(pieces, result));
	}

	function addName(paragraph)
	{
		return addField(paragraph, [' MERGEFIELD Name '], '«Name»');
	}

	// A simple field, as fldSimple in a file
	function addSimpleField(paragraph, code, result)
	{
		const parser = new CFieldInstructionParser();
		const field = new AscCommonWord.ParaField(AscWord.fieldtype_UNKNOWN);
		parser.InitParaFieldArguments(parser.GetInstructionClass(code).Type, code, field);
		const run = AscTest.CreateRun();
		run.AddText(result);
		field.Add_ToContent(0, run);
		paragraph.AddToContent(paragraph.Content.length - 1, field);
		logicDocument.Register_Field(field);
		return field;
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

	// The fields that are left in the letters: the codes of the complex ones and the types of the simple ones
	function fieldsLeft(merged)
	{
		const left = [];
		merged.Content.forEach(function (element) {
			if (!element.IsParagraph())
				return;

			element.ProcessComplexFields();
			element.Content.forEach(function (item) {
				if (item instanceof AscCommonWord.ParaField)
					left.push(item.FieldType);
			});
			element.CheckRunContent(function (run) {
				run.Content.forEach(function (item) {
					if (para_FieldChar === item.Type && item.IsBegin())
						left.push(item.GetComplexField().GetInstructionLine().trim());
				});
			});
		});
		return left;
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

	QUnit.module('NEXTIF and SKIPIF: the comparison');

	QUnit.test('the comparison is read as that of an IF field', function (assert) {
		const holds = AscWord.calculateFieldComparison;
		assert.strictEqual(holds([' SKIPIF "a" = "a" '], 'SKIPIF'), true, 'equal texts');
		assert.strictEqual(holds([' SKIPIF "a" = "b" '], 'SKIPIF'), false, 'different texts');
		assert.strictEqual(holds([' NEXTIF 10 > 9 '], 'NEXTIF'), true, 'numbers');
		assert.strictEqual(holds([' NEXTIF "Anna" = "A*" '], 'NEXTIF'), true, 'a wildcard');
		assert.strictEqual(holds([' SKIPIF ', { value : 'M' }, ' = "M" '], 'SKIPIF'), true, 'the value of a nested field');
		assert.strictEqual(holds([' SKIPIF ', { value : '' }, ' = "M" '], 'SKIPIF'), false, 'an empty value');
		assert.strictEqual(holds([' SKIPIF "a" = "a" '], 'NEXTIF'), null, 'another field');
		assert.strictEqual(holds([' SKIPIF "a" '], 'SKIPIF'), null, 'no comparison');
		assert.strictEqual(holds([' SKIPIF 10>9 '], 'SKIPIF'), null, 'an operator that does not stand on its own');
	});

	QUnit.module('NEXT, NEXTIF and SKIPIF: in the mail merge');

	QUnit.test('SKIPIF leaves out the letters whose comparison holds', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' SKIPIF ', merge('Gender'), ' = "M" ']);
		addName(paragraph);
		addRun(paragraph, [' ']);
		addField(paragraph, [' MERGEREC '], '0');
		addRun(paragraph, ['/']);
		addField(paragraph, [' MERGESEQ '], '0');

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Anna 1/1', 'Dea 4/2'],
			'MERGEREC is the number in the list, MERGESEQ counts the letters that are merged');
		assert.deepEqual(fieldsLeft(merged), [], 'the SKIPIF fields are taken out of the letters');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument(1, 3)), ['Dea 4/1'], 'a part of the list');
	});

	QUnit.test('when every letter is left out, there is no merged document', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' SKIPIF ', merge('Name'), ' <> "" ']);
		addName(paragraph);
		const manager = logicDocument.FieldsManager;
		assert.strictEqual(logicDocument.Get_MailMergedDocument(), null, 'all records');
		assert.strictEqual(logicDocument.Get_MailMergedDocument(1, 2), null, 'a part of the list');
		assert.strictEqual(logicDocument.FieldsManager, manager, 'the template has its fields manager back');
		assert.strictEqual(shown(paragraph), '«Name»', 'the template is as it was');
	});

	QUnit.test('NEXT puts the next record into the same letter', function (assert) {
		const paragraph = newTemplate();
		addName(paragraph);
		addRun(paragraph, [' ']);
		addField(paragraph, [' MERGEREC '], '0');
		addRun(paragraph, ['/']);
		addField(paragraph, [' MERGESEQ '], '0');
		addRun(paragraph, [', ']);
		addField(paragraph, [' NEXT ']);
		addName(paragraph);
		addRun(paragraph, [' ']);
		addField(paragraph, [' MERGEREC '], '0');
		addRun(paragraph, ['/']);
		addField(paragraph, [' MERGESEQ '], '0');

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Anna 1/1, Bo 2/1', 'Carl 3/2, Dea 4/2'],
			'two records in each letter: MERGEREC goes on, MERGESEQ is the number of the letter');
		assert.deepEqual(fieldsLeft(merged), [], 'the NEXT fields are taken out of the letters');
	});

	QUnit.test('after the last record the fields stay empty', function (assert) {
		const paragraph = newTemplate();
		addName(paragraph);
		addRun(paragraph, [', ']);
		addField(paragraph, [' NEXT '], '«Next Record»');
		addName(paragraph);
		addRun(paragraph, [' ']);
		addField(paragraph, [' MERGEREC '], '0');
		addRun(paragraph, ['/']);
		addField(paragraph, [' MERGESEQ '], '0');
		addRun(paragraph, [', ']);
		addField(paragraph, [' NEXT '], '«Next Record»');
		addName(paragraph);

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Anna, Bo 2/1, Carl', 'Dea,  /, '],
			'the list ends in the second letter');
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument(0, 1)), ['Anna, Bo 2/1, '],
			'the records after the merged part of the list are not taken');
	});

	QUnit.test('NEXTIF goes on to the next record when its comparison holds', function (assert) {
		const paragraph = newTemplate();
		addName(paragraph);
		addField(paragraph, [' NEXTIF ', merge('Gender'), ' = "F" ']);
		addRun(paragraph, [', ']);
		addName(paragraph);

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Anna, Bo', 'Carl, Carl', 'Dea, '], 'only after a woman');
		assert.deepEqual(fieldsLeft(merged), [], 'the NEXTIF fields are taken out of the letters');
	});

	QUnit.test('SKIPIF after NEXT compares the next record and leaves out the whole letter', function (assert) {
		const paragraph = newTemplate();
		addName(paragraph);
		addField(paragraph, [' NEXT ']);
		addField(paragraph, [' SKIPIF ', merge('Gender'), ' = "M" ']);
		addRun(paragraph, [', ']);
		addName(paragraph);
		addRun(paragraph, [' ']);
		addField(paragraph, [' MERGESEQ '], '0');

		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Carl, Dea 1'],
			'the letter with Anna and Bo is left out and not counted');
	});

	QUnit.test('simple fields after a simple NEXT field take the next record', function (assert) {
		const paragraph = newTemplate();
		addSimpleField(paragraph, ' MERGEFIELD Name ', '«Name»');
		addRun(paragraph, [', ']);
		addSimpleField(paragraph, ' NEXT ', '«Next Record»');
		addSimpleField(paragraph, ' MERGEFIELD Name \\* Upper ', '«Name»');

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Anna, BO', 'Carl, DEA']);
		assert.deepEqual(fieldsLeft(merged), [], 'no fields are left in the letters');
	});

	QUnit.test('the cells of a table are read row by row, as on a sheet of labels', function (assert) {
		newTemplate();
		const table = AscTest.CreateTable(2, 2);
		logicDocument.AddToContent(0, table);
		[[0, 0], [0, 1], [1, 0], [1, 1]].forEach(function (pos, index) {
			const cell = table.GetRow(pos[0]).GetCell(pos[1]).GetContent().GetElement(0);
			if (index > 0)
				addField(cell, [' NEXT ']);

			addName(cell);
		});

		const merged = logicDocument.Get_MailMergedDocument(0, 2);
		const tables = merged.Content.filter(function (element) { return element.IsTable(); });
		assert.strictEqual(tables.length, 1, 'one sheet for the three records');
		assert.deepEqual([[0, 0], [0, 1], [1, 0], [1, 1]].map(function (pos) {
			return AscTest.GetParagraphText(tables[0].GetRow(pos[0]).GetCell(pos[1]).GetContent().GetElement(0));
		}), ['Anna', 'Bo', 'Carl', ''], 'a record in each label, and the label after the last record is empty');
	});

	QUnit.test('footnotes and headers take the record that the letter ends with', function (assert) {
		const paragraph = newTemplate();
		const first = logicDocument.Footnotes.CreateFootnote();
		addName(first.GetElement(0));
		const second = logicDocument.Footnotes.CreateFootnote();
		addName(second.GetElement(0));
		addRun(paragraph, ['a', new AscWord.CRunFootnoteReference(first)]);
		addField(paragraph, [' NEXT ']);
		addRun(paragraph, ['b', new AscWord.CRunFootnoteReference(second)]);
		addName(AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr()).GetElement(0));

		const merged = logicDocument.Get_MailMergedDocument();
		const notes = [];
		const headers = [];
		merged.Content.forEach(function (element) {
			if (!element.IsParagraph())
				return;

			element.CheckRunContent(function (run) {
				run.Content.forEach(function (item) {
					if (para_FootnoteReference === item.Type)
						notes.push(AscTest.GetParagraphText(item.GetFootnote().GetElement(0)));
				});
			});
			if (element.Get_SectionPr())
				headers.push(element.Get_SectionPr());
		});
		headers.push(merged.SectPr);
		assert.deepEqual(notes, ['Bo', 'Bo', 'Dea', 'Dea'], 'footnotes, also the one before the NEXT field');
		assert.deepEqual(headers.map(function (sectPr) {
			return AscTest.GetParagraphText(sectPr.Get_Header_Default().GetContent().GetElement(0));
		}), ['Bo', 'Dea', 'Dea'], 'the headers of the two letters and of the final section');

		const ended = logicDocument.Get_MailMergedDocument(0, 2);
		assert.deepEqual(letters(ended), ['ab', 'ab'], 'three records make two letters');
		assert.strictEqual(AscTest.GetParagraphText(ended.SectPr.Get_Header_Default().GetContent().GetElement(0)), '',
			'when the list ends in a letter, its header is empty');
	});

	QUnit.test('a field whose comparison cannot be read stays and changes nothing', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' SKIPIF ', merge('Gender'), ' "M" ']);
		addField(paragraph, [' NEXTIF 1=1 ']);
		addName(paragraph);

		const merged = logicDocument.Get_MailMergedDocument(0, 1);
		assert.deepEqual(letters(merged), ['Anna', 'Bo'], 'a letter for each record');
		assert.deepEqual(fieldsLeft(merged), ['SKIPIF F "M"', 'NEXTIF 1=1', 'SKIPIF M "M"', 'NEXTIF 1=1'],
			'the fields stay, with the merge field in the code filled');
	});

	// The proprietary editors pass over these fields in the text that an IF field does not give, and stop with an error
	// when they are in the one that it gives
	QUnit.test('in the code of another field they do nothing', function (assert) {
		const next = { pieces : [' NEXT '] };
		const skip = { pieces : [' SKIPIF 1 = 1 '], result : '' };
		const merged = function (pieces) {
			const paragraph = newTemplate();
			addField(paragraph, pieces, 'x');
			addName(paragraph);
			return logicDocument.Get_MailMergedDocument(0, 1);
		};
		assert.deepEqual(letters(merged([' IF 1 = 2 "a', next, '" "b" '])), ['bAnna', 'bBo'], 'NEXT in the text that is not given');
		assert.deepEqual(letters(merged([' IF 1 = 2 "a', skip, '" "b" '])), ['bAnna', 'bBo'], 'SKIPIF in the text that is not given');
		assert.deepEqual(letters(merged([' IF 1 = 1 "a', next, skip, '" "b" '])), ['aAnna', 'aBo'], 'in the text that is given');
		assert.deepEqual(fieldsLeft(merged([' IF 1 = 1 "a', next, skip, '" "b" '])), [], 'and none is left');

		const paragraph = newTemplate();
		addField(paragraph, [' IF 1 = 2 "a', next, '" "b" '], 'x');
		addField(paragraph, [' NEXT ']);
		addName(paragraph);
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['bBo', 'bDea'], 'a NEXT field of its own still counts');
		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(shown(paragraph), 'bBo', 'also in the preview');
		logicDocument.EndPreview_MailMergeResult();
	});

	QUnit.test('in the result of another field they do nothing', function (assert) {
		const next = { pieces : [' NEXT '] };
		const skip = { pieces : [' SKIPIF 1 = 1 '], result : '' };
		// A field whose result holds other fields
		const addOuter = function (paragraph, code, inner) {
			const outer = fieldItems([code], '');
			addRun(paragraph, outer.slice(0, -2).concat(fieldItems(inner.pieces, inner.result), outer.slice(-1)));
		};
		[[' IF 1 = 1 "A" "B" ', 'A'], [' PAGE ', '']].forEach(function (outer) {
			[next, skip].forEach(function (inner) {
				const paragraph = newTemplate();
				addOuter(paragraph, outer[0], inner);
				addName(paragraph);
				const merged = logicDocument.Get_MailMergedDocument(0, 1);
				assert.ok(merged, outer[0] + inner.pieces[0]);
				assert.deepEqual([0, 2].map(function (index) { return shown(merged.Content[index]); }), [outer[1] + 'Anna', outer[1] + 'Bo'],
					outer[0] + inner.pieces[0]);
			});
		});
	});

	QUnit.test('a field over two paragraphs, and one without an end', function (assert) {
		const first = newTemplate();
		const outer = fieldItems([' HYPERLINK "http://example.org" '], 'a');
		addRun(first, outer.slice(0, -1));
		addField(first, [' NEXT ']);
		const second = AscTest.CreateParagraph();
		logicDocument.AddToContent(1, second);
		addField(second, [' NEXT ']);
		addRun(second, outer.slice(-1));
		addName(second);
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument(0, 1)).filter(function (text) { return text !== 'a'; }), ['Anna', 'Bo'],
			'NEXT in the result, in both paragraphs');
		addField(second, [' NEXT ']);
		addName(second);
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument(0, 1)).filter(function (text) { return text !== 'a'; }), ['AnnaBo'],
			'NEXT after the end of the field');

		const paragraph = newTemplate();
		addRun(paragraph, outer.slice(0, 1));
		addField(paragraph, [' NEXT ']);
		addField(paragraph, [' NEXT ']);
		addRun(paragraph, ['b']);
		assert.strictEqual(logicDocument.private_GetMailMergeFieldsInTextOrder(logicDocument.Content).rules.size, 2,
			'a field without an end holds no other fields');

		// A simple field that holds a SKIPIF field and then the begin of a field without an end
		const simple = addSimpleField(newTemplate(), ' PAGE ', '');
		const inside = AscTest.CreateRun();
		fieldItems([' SKIPIF 1 = 1 '], '').concat(fieldItems([' PAGE '], '').slice(0, 1)).forEach(function (item) {
			if (undefined !== item.instr)
				inside.AddInstrText(item.instr);
			else if (typeof item !== 'string')
				inside.AddToContent(-1, item);
		});
		inside.Content.forEach(function (item) { item.SetRun(inside); });
		simple.Add_ToContent(0, inside);
		const text = logicDocument.private_GetMailMergeFieldsInTextOrder(logicDocument.Content);
		assert.strictEqual(text.fields.length, 3, 'all fields are found');
		assert.strictEqual(text.rules.size, 0, 'a begin without an end does not close the simple field around it');
	});

	QUnit.test('a simple NEXTIF or SKIPIF field compares no record and is left alone', function (assert) {
		const paragraph = newTemplate();
		addSimpleField(paragraph, ' SKIPIF "a" = "a" ', '');
		addSimpleField(paragraph, ' NEXTIF "a" = "a" ', '');
		addName(paragraph);

		const merged = logicDocument.Get_MailMergedDocument(0, 1);
		assert.deepEqual(letters(merged), ['Anna', 'Bo']);
		assert.deepEqual(fieldsLeft(merged), [AscWord.fieldtype_SKIPIF, AscWord.fieldtype_NEXTIF, AscWord.fieldtype_SKIPIF,
			AscWord.fieldtype_NEXTIF]);
	});

	// The simple numbers of a record, as other editors save them: MERGEREC/MERGESEQ
	function addSimpleNumbers(paragraph)
	{
		addSimpleField(paragraph, ' MERGEREC ', '0');
		addRun(paragraph, ['/']);
		addSimpleField(paragraph, ' MERGESEQ ', '0');
	}

	QUnit.test('simple MERGEREC and MERGESEQ fields without a NEXT field', function (assert) {
		addSimpleNumbers(newTemplate());
		addSimpleNumbers(AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr()).GetElement(0));

		const merged = logicDocument.Get_MailMergedDocument(1, 3);
		assert.deepEqual(letters(merged), ['2/1', '3/2', '4/3'], 'each letter has its own numbers');
		assert.deepEqual(fieldsLeft(merged), [], 'no fields are left in the letters');
		const headers = merged.Content.filter(function (element) { return element.Get_SectionPr(); })
			.map(function (element) { return element.Get_SectionPr(); }).concat([merged.SectPr]);
		assert.deepEqual(headers.map(function (sectPr) {
			return AscTest.GetParagraphText(sectPr.Get_Header_Default().GetContent().GetElement(0));
		}), ['2/1', '3/2', '4/3', '4/3'], 'the headers, also of the final section');
	});

	QUnit.test('simple MERGEREC and MERGESEQ fields with NEXT and SKIPIF', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' SKIPIF ', merge('Name'), ' = "Anna" ']);
		addSimpleNumbers(paragraph);
		addRun(paragraph, [', ']);
		addField(paragraph, [' NEXT ']);
		addSimpleNumbers(paragraph);
		addSimpleNumbers(AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr()).GetElement(0));

		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['2/1, 3/1', '4/2, /'], 'they follow the record, and are empty after the last one');
		assert.strictEqual(AscTest.GetParagraphText(merged.SectPr.Get_Header_Default().GetContent().GetElement(0)), '/',
			'the header of a letter in which the list ends');
	});

	QUnit.module('NEXT, NEXTIF and SKIPIF: in the preview');

	QUnit.test('simple MERGEREC and MERGESEQ fields in the preview', function (assert) {
		const paragraph = newTemplate();
		addSimpleNumbers(paragraph);
		addRun(paragraph, [', ']);
		addField(paragraph, [' NEXT '], '');
		addSimpleNumbers(paragraph);
		AscTest.Recalculate();

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(shown(paragraph), '1/, 2/', 'first record: no letters are merged, so MERGESEQ is empty');
		logicDocument.Preview_MailMergeResult(3);
		assert.strictEqual(shown(paragraph), '4/, /', 'last record');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(shown(paragraph), '0/0, 0/0', 'the template is back');
	});

	QUnit.test('the fields after NEXT show the next record and the template comes back', function (assert) {
		const paragraph = newTemplate();
		addName(paragraph);
		addRun(paragraph, [', ']);
		addField(paragraph, [' NEXT '], '«Next Record»');
		addName(paragraph);
		addRun(paragraph, [' ']);
		addField(paragraph, [' MERGEREC '], '0');
		const header = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr()).GetElement(0);
		addName(header);
		addSimpleField(header, ' MERGEFIELD Name ', '«Name»');
		AscTest.Recalculate();
		const template = runs(paragraph);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(shown(paragraph), 'Anna, Bo 2', 'first record: the NEXT field shows nothing');
		assert.strictEqual(shown(header), 'BoBo', 'the header shows the record that the letter ends with');
		logicDocument.Preview_MailMergeResult(2);
		assert.strictEqual(shown(paragraph), 'Carl, Dea 4', 'third record');
		logicDocument.Preview_MailMergeResult(3);
		assert.strictEqual(shown(paragraph), 'Dea,  ', 'last record: nothing follows it');
		assert.strictEqual(shown(header), '', 'and the header is empty');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(runs(paragraph), template, 'the template is back');
		assert.strictEqual(shown(header), '«Name»«Name»', 'also in the header');
	});

	QUnit.test('every record can be previewed, also one whose letter SKIPIF leaves out', function (assert) {
		const paragraph = newTemplate();
		addField(paragraph, [' SKIPIF ', merge('Gender'), ' = "M" '], 'skip');
		addName(paragraph);
		addField(paragraph, [' NEXTIF ', merge('Gender'), ' = "M" '], 'next');
		addRun(paragraph, [', ']);
		addName(paragraph);
		AscTest.Recalculate();
		const template = runs(paragraph);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(shown(paragraph), 'Anna, Anna', 'first record');
		logicDocument.Preview_MailMergeResult(1);
		assert.strictEqual(shown(paragraph), 'Bo, Carl', 'second record: its letter is left out of the merge');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(runs(paragraph), template, 'the template is back');
	});

	QUnit.test('simple fields in the preview', function (assert) {
		const paragraph = newTemplate();
		addSimpleField(paragraph, ' MERGEFIELD Name ', '«Name»');
		addRun(paragraph, [', ']);
		addSimpleField(paragraph, ' NEXT ', '«Next Record»');
		addSimpleField(paragraph, ' MERGEFIELD Name ', '«Name»');
		AscTest.Recalculate();
		const template = AscTest.GetParagraphText(paragraph);

		logicDocument.Preview_MailMergeResult(0);
		assert.strictEqual(AscTest.GetParagraphText(paragraph), 'Anna, Bo', 'first record');
		logicDocument.Preview_MailMergeResult(3);
		assert.strictEqual(AscTest.GetParagraphText(paragraph), 'Dea, ', 'last record');
		logicDocument.EndPreview_MailMergeResult();
		assert.strictEqual(AscTest.GetParagraphText(paragraph), template, 'the template is back, with the text of the NEXT field');
	});
});
