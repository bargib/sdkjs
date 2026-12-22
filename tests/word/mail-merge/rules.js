// SPDX-FileCopyrightText: Euro-Office contributors
// SPDX-License-Identifier: AGPL-3.0-only

$(function () {
	const logicDocument = AscTest.CreateLogicDocument();

	const records = [
		{ Name : 'Anna', Gender : 'F', 'Home town' : 'Ishøj' },
		{ Name : 'Bo', Gender : 'M', 'Home town' : '' }
	];
	const names = ['Name', 'Gender', 'Home town'];

	function newTemplate(recipients)
	{
		AscTest.ClearDocument();
		logicDocument.FieldsManager = new CDocumentFieldsManager();
		logicDocument.MailMergeMap = recipients || records;
		const paragraph = AscTest.CreateParagraph();
		logicDocument.AddToContent(0, paragraph);
		paragraph.SetThisElementCurrent();
		paragraph.MoveCursorToStartPos();
		return paragraph;
	}

	function ifRule(changes)
	{
		return Object.assign({ type : 'IF', field : 'Gender', operator : '=', value : 'M', trueText : 'Mr.', falseText : 'Ms.' }, changes);
	}

	function letters(merged)
	{
		return merged.Content.filter(function (element, index) {
			return element.IsParagraph() && !element.Get_SectionPr() && index < merged.Content.length - 1;
		}).map(AscTest.GetParagraphText);
	}

	// The fields of a paragraph, the outer ones first
	function fields(paragraph)
	{
		const found = [];
		paragraph.ProcessComplexFields();
		paragraph.CheckRunContent(function (run) {
			run.Content.forEach(function (item) {
				if (para_FieldChar === item.Type && item.IsBegin())
					found.push(item.GetComplexField());
			});
		});
		return found;
	}

	// Puts the cursor into the result of the first field, where a click on its text puts it
	function moveToField(paragraph)
	{
		const field = fields(paragraph)[0];
		const run = field.GetResultRun();
		logicDocument.RemoveSelection();
		run.Make_ThisElementCurrent(false);
		run.SetCursorPosition(1);
		return field;
	}

	function currentRule()
	{
		const current = logicDocument.GetCurrentMailMergeRule();
		if (!current)
			return null;

		const rule = Object.assign({}, current.rule);
		delete rule.sources;
		return rule;
	}

	// The code as text, with nested merge fields in braces
	function code(rule)
	{
		const parts = AscWord.createMailMergeRuleCode(rule, names);
		return parts && parts.map(function (part) { return undefined === part.field ? part.text : '{' + part.field + '}'; }).join('');
	}

	QUnit.module('Mail merge rules: the field code');

	QUnit.test('the code of each rule', function (assert) {
		assert.strictEqual(code(ifRule()), ' IF {Gender} = "M" "Mr." "Ms." ');
		assert.strictEqual(code(ifRule({ operator : '<>', value : '', trueText : 'from «Home town»', falseText : '' })),
			' IF {Gender} <> "" "from {Home town}" "" ', 'a merge field in a text, and empty texts');
		assert.strictEqual(code({ type : 'SKIPIF', field : 'Name', operator : '=', value : 'Bo' }), ' SKIPIF {Name} = "Bo" ');
		assert.strictEqual(code({ type : 'NEXTIF', field : 'Name', operator : '>=', value : '1' }), ' NEXTIF {Name} >= "1" ');
		['NEXT', 'MERGEREC', 'MERGESEQ'].forEach(function (type) {
			assert.strictEqual(code({ type : type }), ' ' + type + ' ');
		});
	});

	QUnit.test('a rule that cannot be written as a field', function (assert) {
		assert.strictEqual(code({ type : 'DATE' }), null, 'another field');
		assert.strictEqual(code({ type : 'constructor' }), null, 'a name that every object has');
		assert.strictEqual(code(ifRule({ field : '' })), null, 'no field');
		assert.strictEqual(code(ifRule({ operator : 'like' })), null, 'an unknown operator');
		assert.strictEqual(code(ifRule({ trueText : 'C:\\' })), null, 'a text that ends with a backslash');
		assert.strictEqual(code(ifRule({ trueText : 'C:\\«Name»' })), ' IF {Gender} = "M" "C:\\{Name}" "Ms." ', 'but not one that holds a backslash');
		['a "b"', 'a “b”', 'a „b“', 'a »b«', 'a «Unknown»'].forEach(function (text) {
			assert.strictEqual(code(ifRule({ falseText : text })), null, 'quotation marks end the text in other editors: ' + text);
			assert.strictEqual(code(ifRule({ value : text })), null, 'also in the value: ' + text);
		});
	});

	QUnit.module('Mail merge rules: in the document');

	QUnit.test('an added rule is merged and can be read again', function (assert) {
		[
			[ifRule(), ['Ms.', 'Mr.']],
			[ifRule({ field : 'Home town', operator : '<>', value : '', trueText : 'from «Home town»', falseText : 'no town' }),
				['from Ishøj', 'no town']],
			[{ type : 'IF', field : 'Name', operator : '=', value : 'A*', trueText : 'yes', falseText : '' }, ['yes', '']]
		].forEach(function (item) {
			const paragraph = newTemplate();
			assert.strictEqual(logicDocument.AddMailMergeRule(item[0]), true, 'added');
			assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), item[1], 'merged');
			moveToField(paragraph);
			assert.deepEqual(currentRule(), item[0], 'read');
		});
	});

	QUnit.test('rules that act on the records', function (assert) {
		newTemplate();
		logicDocument.AddMailMergeRule({ type : 'SKIPIF', field : 'Gender', operator : '=', value : 'M' });
		logicDocument.AddMailMergeRule({ type : 'MERGEREC' });
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['1'], 'SKIPIF');

		newTemplate();
		logicDocument.AddMailMergeRule({ type : 'MERGEREC' });
		logicDocument.AddMailMergeRule({ type : 'NEXT' });
		logicDocument.AddMailMergeRule({ type : 'MERGEREC' });
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['12'], 'NEXT');
	});

	QUnit.test('every rule shows something in the template', function (assert) {
		[[ifRule(), 'Mr.'], [ifRule({ trueText : '' }), 'Ms.'], [ifRule({ trueText : '', falseText : '' }), '«If»'],
			[{ type : 'NEXT' }, '«Next Record»'], [{ type : 'SKIPIF', field : 'Name', operator : '=', value : '' }, '«Skip Record If»']
		].forEach(function (item) {
			const paragraph = newTemplate();
			logicDocument.AddMailMergeRule(item[0]);
			assert.strictEqual(fields(paragraph)[0].GetResultText(), item[1]);
		});
	});

	QUnit.test('changing a rule keeps the text around it, its merge fields and its formatting', function (assert) {
		const paragraph = newTemplate();
		AscTest.EnterText('Dear ');
		logicDocument.AddMailMergeRule(ifRule({ falseText : 'Ms. «Name»' }));
		AscTest.EnterText(', hello');

		// The first text is bold in the code
		fields(paragraph)[0].GetInstructionParts().forEach(function (part) {
			if (part instanceof AscWord.ParaInstrText && 'Mr."'.indexOf(part.GetValue()) !== -1 && /Mr/.test(part.GetRun().Content.map(function (item) { return item.GetValue ? item.GetValue() : ''; }).join('')))
				part.GetRun().SetBold(true);
		});

		moveToField(paragraph);
		assert.strictEqual(logicDocument.EditMailMergeRule(ifRule({ trueText : 'Sir', falseText : 'Madam «Name»' })), true, 'changed');
		const merged = logicDocument.Get_MailMergedDocument();
		assert.deepEqual(letters(merged), ['Dear Madam Anna, hello', 'Dear Sir, hello']);

		const runs = [];
		merged.Content.forEach(function (element) {
			if (element.IsParagraph())
				element.CheckRunContent(function (run) { if ('Sir' === run.GetText()) runs.push(run); });
		});
		assert.strictEqual(runs.length === 1 && runs[0].Get_CompiledPr(false).Bold, true, 'the first text is still bold');
	});

	QUnit.test('changing a rule without a recipient list keeps its merge fields', function (assert) {
		const paragraph = newTemplate();
		logicDocument.AddMailMergeRule(ifRule({ trueText : '«Home town»' }));
		logicDocument.MailMergeMap = [];
		logicDocument.MailMergeFields = [];
		moveToField(paragraph);
		logicDocument.EditMailMergeRule(ifRule({ operator : '<>', trueText : 'in «Home town»' }));
		logicDocument.MailMergeMap = records;
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['in Ishøj', 'Ms.']);
	});

	QUnit.test('adding and changing a rule can be undone', function (assert) {
		const paragraph = newTemplate();
		AscTest.EnterText('Dear ');
		logicDocument.AddMailMergeRule(ifRule());
		moveToField(paragraph);
		logicDocument.EditMailMergeRule(ifRule({ value : 'F' }));
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear Mr.', 'Dear Ms.'], 'changed');
		logicDocument.Document_Undo();
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear Ms.', 'Dear Mr.'], 'the first rule again');
		logicDocument.Document_Undo();
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear ', 'Dear '], 'no rule');
	});

	QUnit.test('a field that holds more than a rule is not offered for changing', function (assert) {
		[
			' IF 1 = 1 "yes" "no" ', ' IF "a" "b" ', ' DATE ', ' MERGEREC \\* MERGEFORMAT '
		].forEach(function (instruction) {
			const paragraph = newTemplate();
			logicDocument.AddComplexField(instruction);
			paragraph.ProcessComplexFields();
			const field = fields(paragraph)[0];
			assert.strictEqual(logicDocument.private_ReadMailMergeRule(field), null, instruction.trim());
		});

		let paragraph = newTemplate();
		putField(paragraph, [' IF ', NAME, ' = "Anna" "yes" "no" \\* Upper '], ['yes']);
		assert.strictEqual(logicDocument.private_ReadMailMergeRule(moveToField(paragraph)), null, 'a switch');
		assert.strictEqual(logicDocument.GetCurrentComplexField().HasNestedFields(), true, 'its merge field would be lost if the code was changed as text');
		assert.strictEqual(fields(paragraph)[1].HasNestedFields(), false, 'the merge field itself has no other field in it');

		paragraph = newTemplate();
		assert.strictEqual(logicDocument.GetCurrentMailMergeRule(), null, 'no field at the cursor');
		assert.strictEqual(logicDocument.EditMailMergeRule(ifRule()), false, 'nothing to change');
		assert.strictEqual(AscTest.GetParagraphText(paragraph), '', 'and nothing is added');
	});

	QUnit.test('a merge field that was inserted in the code of a field is nested in it', function (assert) {
		// The text of a run before which a merge field is inserted as the editor does it
		[['yes" "', true, 'in the code'], ['result', false, 'in the result'], ['before', false, 'before the field'], ['after', false, 'behind the field']].forEach(function (item) {
			const paragraph = newTemplate();
			AscTest.EnterText('before');
			putField(paragraph, [' IF "a" = "a" "', 'yes" "', 'no" '], ['result']);
			AscTest.EnterText('after');
			const code = function (run) { return run.Content.map(function (part) { return part.Value ? String.fromCodePoint(part.Value) : ''; }).join(''); };
			const run  = paragraph.Content.filter(function (part) { return part instanceof AscWord.ParaRun && 0 === code(part).indexOf(item[0]); })[0];
			run.Make_ThisElementCurrent(false);
			run.SetCursorPosition(0);
			logicDocument.Add_MailMergeField('Name');
			assert.strictEqual(logicDocument.GetAllFields(false).filter(function (other) { return other instanceof AscWord.CSimpleField; }).length, 1, item[2] + ': inserted');
			assert.strictEqual(fields(paragraph)[0].HasNestedFields(), item[1], item[2]);
		});
	});

	QUnit.test('a merge field in another paragraph than the ends of the field is nested in it', function (assert) {
		// Splits the paragraph behind the first run with each text, and puts a merge field at the start of the paragraph
		// with the given number
		function hasNested(paragraph, breaks, index)
		{
			const code = function (run) { return run.Content.map(function (part) { return part.Value ? String.fromCodePoint(part.Value) : ''; }).join(''); };
			breaks.forEach(function (text) {
				const last = logicDocument.Content[logicDocument.Content.length - 1];
				const run  = last.Content.filter(function (part) { return part instanceof AscWord.ParaRun && text === code(part); })[0];
				run.Make_ThisElementCurrent(false);
				run.SetCursorPosition(run.Content.length);
				logicDocument.AddNewParagraph();
			});
			logicDocument.Content.forEach(function (element) { element.ProcessComplexFields(); });
			assert.strictEqual(logicDocument.Content.length, breaks.length + 1, 'the number of paragraphs');
			if (null !== index)
			{
				logicDocument.Content[index].SetThisElementCurrent();
				logicDocument.Content[index].MoveCursorToStartPos();
				logicDocument.Add_MailMergeField('Name');
				assert.strictEqual(logicDocument.GetAllFields(false).filter(function (other) { return other instanceof AscWord.CSimpleField; }).length, 1, 'inserted');
			}
			const field = logicDocument.GetAllFields(false).filter(function (other) { return other instanceof AscWord.CComplexField; })[0];
			return field.HasNestedFields();
		}
		function template(code)
		{
			const paragraph = newTemplate();
			AscTest.EnterText('before');
			putField(paragraph, code || [' IF "a" = "a" "Hi', ' there', '" "no" '], ['first', 'second', 'third']);
			AscTest.EnterText('after');
			return paragraph;
		}
		const all = ['before', ' IF "a" = "a" "Hi', ' there', 'first', 'second', 'third'];
		[[0, false, 'before the field'], [2, true, 'between the first and the last paragraph of the code'], [3, true, 'in the last paragraph of the code'],
			[4, false, 'in the result'], [5, false, 'between the first and the last paragraph of the result'], [null, false, 'no merge field']].forEach(function (item) {
			assert.strictEqual(hasNested(template(), all, item[0]), item[1], item[2]);
		});
		assert.strictEqual(hasNested(template([' IF "a" = "a" "Hi', NAME, '" "no" ']), [' IF "a" = "a" "Hi'], null), true, 'a complex field in another paragraph');
	});

	QUnit.test('two rules with the same code can be told apart', function (assert) {
		const paragraph = newTemplate();
		logicDocument.AddMailMergeRule(ifRule());
		AscTest.EnterText('/');
		logicDocument.AddMailMergeRule(ifRule());
		const outer = fields(paragraph).filter(function (field) { return field.InstructionCF.length; });
		assert.strictEqual(outer.length, 2, 'two rules');
		const read = function (field) {
			field.GetResultRun().Make_ThisElementCurrent(false);
			field.GetResultRun().SetCursorPosition(1);
			return Object.assign({ id : logicDocument.GetCurrentMailMergeRule().field.GetFieldId() }, currentRule());
		};
		const first  = read(outer[0]);
		const second = read(outer[1]);
		assert.notDeepEqual(second, first, 'they are not the same rule');
		AscTest.EnterText('x');
		logicDocument.Recalculate();
		assert.deepEqual(read(outer[0]), first, 'the first one is still the same when the text around it changes');
		assert.strictEqual(logicDocument.EditMailMergeRule(Object.assign({}, first, { trueText : 'Sir' })), true, 'and can be changed');
		assert.deepEqual(read(outer[1]), second, 'the second one is not changed');
	});

	// Writes a field with everything in runs of its own. A piece is a text, or the code of a nested field.
	function putField(paragraph, code, result, hasEnd)
	{
		function addRun(fill)
		{
			const run = new AscWord.Run();
			fill(run);
			paragraph.Add(run);
		}
		function addChar(type)
		{
			addRun(function (run) {
				const fieldChar = new ParaFieldChar(type, logicDocument);
				run.AddToContent(-1, fieldChar);
				fieldChar.SetRun(run);
			});
		}
		function addPieces(pieces, add)
		{
			pieces.forEach(function (piece) {
				if ('string' === typeof piece)
					addRun(function (run) { run[add](piece); });
				else
					putField(paragraph, [].concat(piece.code), piece.result || ['x']);
			});
		}
		addChar(fldchartype_Begin);
		addPieces(code, 'AddInstrText');
		addChar(fldchartype_Separate);
		addPieces(result, 'AddText');
		if (false !== hasEnd)
			addChar(fldchartype_End);
		paragraph.ProcessComplexFields();
	}
	const NAME = { code : ' MERGEFIELD Name ' };

	QUnit.test('a rule is only offered when it can be written again without a change', function (assert) {
		function read(code, result)
		{
			const paragraph = newTemplate();
			putField(paragraph, code, result || ['go']);
			moveToField(paragraph);
			return currentRule();
		}
		[
			[[' SKIPIF ', NAME, ' = 26* '], 'outside quotation marks an asterisk after a number is no wildcard'],
			[[' SKIPIF ', NAME, ' = \u00A026* '], 'also after a space that does not break'],
			[[' SKIPIF ', NAME, ' = \u202F+1.500* '], 'and with a sign'],
			[[' SKIPIF ', NAME, ' = "\u00ABName\u00BB" '], 'a text that looks like a merge field'],
			[[' IF ', NAME, ' = "Anna" "\u00ABName\u00BB" "no" '], 'also in the texts'],
			[[' IF ', NAME, ' = "Anna" "say \\"hi\\"" "no" '], 'a quotation mark in a text'],
			[[' IF ', NAME, ' = "Anna" C:\\ "no" '], 'a backslash at the end of a text'],
			[[' IF ', { code : ' MERGEFIELD Name \\* Upper ' }, ' = "Anna" "yes" "no" '], 'a merge field with a switch'],
			[[' IF ', { code : [' MERGEFIELD "Na', { code : ' PAGE ' }, 'me" '] }, ' = "Anna" "yes" "no" '], 'a field in the code of a merge field'],
			[[' IF ', { code : ' MERGEFIELD Name ', result : ['x', { code : ' PAGE ' }] }, ' = "Anna" "yes" "no" '], 'a field in the result of a merge field']
		].forEach(function (item) {
			assert.strictEqual(read(item[0]), null, item[1]);
		});
		[' PAGE ', ' NEXT ', ' MERGEFIELD Name '].forEach(function (code) {
			assert.strictEqual(read([' IF ', NAME, ' = "Anna" "yes" "no" '], ['yes ', { code : code }]), null, 'another field in the result:' + code);
		});
		[['26', '26'], ['"26*"', '26*'], ['A*', 'A*'], ['26?', '26?'], ['26*5', '26*5'], ['Anna', 'Anna'], ['"a\\b"', 'a\\b']].forEach(function (item) {
			const rule = read([' SKIPIF ', NAME, ' = ' + item[0] + ' ']);
			assert.strictEqual(rule && rule.value, item[1], 'read: ' + item[0]);
		});
	});

	QUnit.test('a page or column break in the result of a merge field is more than a rule', function (assert) {
		[['break_Line', true], ['break_Page', false], ['break_Column', false]].forEach(function (item) {
			const paragraph = newTemplate();
			logicDocument.AddMailMergeRule(ifRule());
			fields(paragraph)[1].GetResultRun().AddToContent(1, new AscWord.CRunBreak(AscWord[item[0]]));
			moveToField(paragraph);
			assert.deepEqual(currentRule(), item[1] ? ifRule() : null, item[0]);
		});
	});

	QUnit.test('a field without an end, or in several paragraphs, is no rule', function (assert) {
		let paragraph = newTemplate();
		putField(paragraph, [' IF ', NAME, ' = "Anna" "yes" "no" '], ['yes'], false);
		const run = paragraph.Content.filter(function (item) { return item.GetText && 'yes' === item.GetText(); })[0];
		run.Make_ThisElementCurrent(false);
		run.SetCursorPosition(1);
		assert.strictEqual(currentRule(), null, 'without an end');
		assert.strictEqual(logicDocument.EditMailMergeRule({ type : 'MERGESEQ' }), false, 'and not changed');

		paragraph = newTemplate();
		logicDocument.AddMailMergeRule(ifRule());
		const field = fields(paragraph)[0];
		field.GetEndChar().GetRun().Make_ThisElementCurrent(false);
		field.GetEndChar().GetRun().SetCursorPosition(0);
		logicDocument.AddNewParagraph();
		logicDocument.Content[0].ProcessComplexFields();
		logicDocument.Content[1].ProcessComplexFields();
		logicDocument.Content[1].MoveCursorToStartPos();
		assert.strictEqual(logicDocument.private_ReadMailMergeRule(field), null, 'the end in the next paragraph');
	});

	QUnit.test('names of merge fields', function (assert) {
		function rule(name)
		{
			return { type : 'IF', field : name, operator : '=', value : 'F', trueText : 'yes', falseText : 'no' };
		}
		function template(name)
		{
			const record = {};
			record[name] = 'F';
			return newTemplate([record]);
		}
		['Home town', 'Æøå \uD83D\uDC0E', 'A"B', 'A\\B', 'A\u00A0B', 'A\u00BBB', '26*', 'First\tName', 'First\nName'].forEach(function (name) {
			const paragraph = template(name);
			assert.strictEqual(logicDocument.AddMailMergeRule(rule(name)), true, 'added: ' + name);
			assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['yes'], 'merged');
			moveToField(paragraph);
			assert.deepEqual(currentRule(), rule(name), 'read');
		});
		['\\Test', 'A B\\'].forEach(function (name) {
			const paragraph = template(name);
			assert.strictEqual(logicDocument.AddMailMergeRule(rule(name)), false, 'a field code cannot hold the name ' + name);
			assert.strictEqual(AscTest.GetParagraphText(paragraph), '', 'and nothing is added');
		});
		['\u00ABNameX', '\u00ABName ', 'Name\u00BB', '\u00AB'].forEach(function (text) {
			assert.strictEqual(code(ifRule({ trueText : text })), null, 'not closed: ' + text);
			assert.strictEqual(code(ifRule({ value : text })), null, 'also in the value');
		});
	});

	QUnit.test('the rule in a selection', function (assert) {
		['IF', 'NEXTIF', 'SKIPIF', 'NEXT'].forEach(function (type) {
			const paragraph = newTemplate();
			AscTest.EnterText('Dear ');
			logicDocument.AddMailMergeRule(ifRule({ type : type }));
			AscTest.EnterText(' and more');

			fields(paragraph)[0].SelectField();
			assert.strictEqual((currentRule() || {}).type, type, type + ': the whole field');
			logicDocument.SelectAll();
			assert.strictEqual((currentRule() || {}).type, type, type + ': the only one in the text');
			assert.strictEqual(logicDocument.EditMailMergeRule({ type : 'MERGESEQ' }), true, 'changed');
			assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear 1 and more', 'Dear 2 and more'], 'the text around it stays');
		});

		const paragraph = newTemplate();
		logicDocument.AddMailMergeRule(ifRule());
		moveToField(paragraph);
		logicDocument.MoveCursorRight(true, false);
		assert.strictEqual(logicDocument.IsSelectionUse(), true, 'a letter of the result is selected');
		assert.strictEqual((currentRule() || {}).type, 'IF', 'a part of the result');

		newTemplate();
		logicDocument.AddMailMergeRule(ifRule());
		logicDocument.AddMailMergeRule(ifRule());
		logicDocument.SelectAll();
		assert.strictEqual(currentRule(), null, 'two rules');

		const both = newTemplate();
		logicDocument.AddMailMergeRule(ifRule());
		const simple = new AscCommonWord.ParaField(AscWord.fieldtype_NEXT);
		const run    = AscTest.CreateRun();
		run.AddText('next');
		simple.Add_ToContent(0, run);
		both.AddToContent(both.Content.length - 1, simple);
		logicDocument.SelectAll();
		assert.strictEqual(logicDocument.GetAllFields(true).length, 3, 'a rule, its merge field and a simple field');
		assert.strictEqual(currentRule(), null, 'a rule and a simple field');
	});

	QUnit.test('a rule in a footnote is not in a selection of the text that refers to it', function (assert) {
		const paragraph = newTemplate();
		AscTest.EnterText('Text');
		const footnote = logicDocument.Footnotes.CreateFootnote();
		putField(footnote.GetElement(0), [' IF ', NAME, ' = "Anna" "yes" "no" '], ['yes']);
		const run = AscTest.CreateRun();
		run.AddToContent(0, new AscWord.CRunFootnoteReference(footnote));
		paragraph.AddToContent(paragraph.Content.length - 1, run);
		footnote.GetElement(0).ProcessComplexFields();
		assert.ok(logicDocument.private_ReadMailMergeRule(fields(footnote.GetElement(0))[0]), 'the footnote has a rule');

		paragraph.SetThisElementCurrent();
		logicDocument.SelectAll();
		assert.strictEqual(logicDocument.GetAllFields(true).length, 2, 'the fields of the footnote are listed with the text');
		assert.strictEqual(currentRule(), null, 'but there is no rule in the selection');
		logicDocument.RemoveSelection();
	});

	QUnit.test('an empty text keeps its formatting', function (assert) {
		const paragraph = newTemplate();
		logicDocument.AddMailMergeRule(ifRule());
		fields(paragraph)[0].GetInstructionParts().forEach(function (part) {
			if (part instanceof AscWord.ParaInstrText && 'Mr."'.indexOf(part.GetValue()) !== -1 && /Mr/.test(part.GetRun().Content.map(function (item) { return item.GetValue ? item.GetValue() : ''; }).join('')))
				part.GetRun().SetBold(true);
		});
		['', 'Sir'].forEach(function (text) {
			moveToField(paragraph);
			logicDocument.EditMailMergeRule(ifRule({ trueText : text }));
		});
		const runs = [];
		logicDocument.Get_MailMergedDocument().Content.forEach(function (element) {
			if (element.IsParagraph())
				element.CheckRunContent(function (run) { if ('Sir' === run.GetText()) runs.push(run); });
		});
		assert.strictEqual(runs.length === 1 && runs[0].Get_CompiledPr(false).Bold, true);
	});

	QUnit.test('a header that another user edits is locked for adding and for changing', function (assert) {
		newTemplate();
		const header = AscTest.CreateDefaultHeader(logicDocument.GetFinalSectPr());
		header.SetThisElementCurrent();
		logicDocument.AddMailMergeRule(ifRule());
		const paragraph = header.GetElement(0);
		moveToField(paragraph);
		assert.deepEqual(currentRule(), ifRule(), 'the rule in the header');

		logicDocument.HdrFtr.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeOther, false);
		const added   = logicDocument.AddMailMergeRule(ifRule());
		const changed = logicDocument.EditMailMergeRule(ifRule({ value : 'F' }));
		logicDocument.HdrFtr.Lock.Set_Type(AscCommon.c_oAscLockTypes.kLockTypeNone, false);
		assert.strictEqual(added, false, 'not added');
		assert.strictEqual(changed, false, 'not changed');
		assert.strictEqual(logicDocument.EditMailMergeRule(ifRule({ value : 'F' })), true, 'changed without the lock');
		logicDocument.SetDocPosType(docpostype_Content);
	});

	QUnit.test('changing a rule while changes are tracked', function (assert) {
		const paragraph = newTemplate();
		AscTest.EnterText('Dear ');
		logicDocument.AddMailMergeRule(ifRule());
		AscTest.EnterText('!');
		moveToField(paragraph);
		AscTest.SetTrackRevisions(true);
		const changed = logicDocument.EditMailMergeRule(ifRule({ trueText : 'Sir' }));
		AscTest.SetTrackRevisions(false);
		assert.strictEqual(changed, true);
		logicDocument.AcceptAllRevisionChanges();
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear Ms.!', 'Dear Sir!']);
	});

	// A paragraph with a rule in a content control or a link: "Dear [Mr/Ms RULE more]!", or with the rule alone in it
	function ruleInside(kind, isAlone)
	{
		let paragraph = newTemplate();
		AscTest.EnterText('Dear ');
		let holder = null;
		if ('block' === kind)
		{
			holder = AscTest.CreateBlockLvlSdt();
			logicDocument.AddToContent(1, holder);
			paragraph = holder.GetElement(0);
			paragraph.SetParagraphAlign(AscCommon.align_Center);
			paragraph.SetThisElementCurrent();
			paragraph.MoveCursorToStartPos();
		}
		else if ('text' !== kind)
		{
			holder = 'link' === kind ? new AscCommonWord.ParaHyperlink() : new AscWord.CInlineLevelSdt();
			paragraph.AddToContent(1, holder);
			const inner = 'nested' === kind ? new AscWord.CInlineLevelSdt() : holder;
			if (inner !== holder)
				holder.AddToContent(0, inner);
			const run = AscTest.CreateRun();
			inner.AddToContent(0, run);
			run.Make_ThisElementCurrent(false);
		}
		if (!isAlone)
			AscTest.EnterText('Mr/Ms ');
		logicDocument.AddMailMergeRule(ifRule());
		if (!isAlone)
			AscTest.EnterText(' more');
		return { paragraph : paragraph, holder : holder };
	}

	function letterTexts()
	{
		const paragraphs = logicDocument.Get_MailMergedDocument().GetAllParagraphs({ All : true });
		return paragraphs.map(AscTest.GetParagraphText).filter(function (text) { return text && 'Dear ' !== text; });
	}

	// The text of the template with the results of its fields. Merging it for every case takes too much memory.
	function templateTexts()
	{
		return logicDocument.GetAllParagraphs({ All : true }).map(AscTest.GetParagraphText);
	}

	QUnit.test('a rule in a content control or a link is changed in its place', function (assert) {
		['text', 'inline', 'nested', 'link', 'block'].forEach(function (kind) {
			const start = 'block' === kind ? '' : 'Dear ';
			[false, true].forEach(function (isTracked) {
				[false, true].forEach(function (isAlone) {
					const name = kind + (isTracked ? ', tracked' : '') + (isAlone ? ', alone' : '');
					const expected = function (sir, mark) {
						return ['Ms.', sir].map(function (text) { return start + (isAlone ? text + mark : 'Mr/Ms ' + text + mark + ' more'); });
					};
					[true, false].forEach(function (isAccepted) {
						if (!isTracked && !isAccepted)
							return;

						const place = ruleInside(kind, isAlone);
						moveToField(place.paragraph);
						AscTest.SetTrackRevisions(isTracked);
						assert.strictEqual(logicDocument.EditMailMergeRule(ifRule({ trueText : 'Sir' })), true, name + ': changed');
						AscTest.SetTrackRevisions(false);
						if (isTracked)
							logicDocument[isAccepted ? 'AcceptAllRevisionChanges' : 'RejectAllRevisionChanges']();
						else
							AscTest.EnterText('#');

						assert.deepEqual(letterTexts(), expected(isAccepted ? 'Sir' : 'Mr.', isTracked ? '' : '#'), name + (isTracked ? (isAccepted ? ', accepted' : ', rejected') : ', the cursor is behind it'));
						assert.strictEqual(fields(place.paragraph).length, 2, name + ': one rule with its merge field');
						if (place.holder)
							assert.ok(-1 !== ('block' === kind ? logicDocument : place.paragraph).Content.indexOf(place.holder), name + ': what holds it stays');
						if ('block' === kind)
							assert.ok(place.holder.GetElement(0) === place.paragraph && AscCommon.align_Center === place.paragraph.GetParagraphAlign(), name + ': the paragraph stays');
					});
				});
			});
		});
	});

	QUnit.test('a rule in one run with the text around it', function (assert) {
		const paragraph = newTemplate();
		const run = AscTest.CreateRun();
		paragraph.AddToContent(0, run);
		const addChar = function (type) {
			const item = new ParaFieldChar(type, logicDocument);
			run.AddToContent(-1, item);
			item.SetRun(run);
		};
		run.AddText('Dear ');
		addChar(fldchartype_Begin);
		run.AddInstrText(' NEXT ');
		addChar(fldchartype_Separate);
		run.AddText('next');
		addChar(fldchartype_End);
		run.AddText(' more');
		paragraph.ProcessComplexFields();
		run.Make_ThisElementCurrent(false);
		run.SetCursorPosition(run.GetElementPosition(fields(paragraph)[0].GetEndChar()));
		assert.strictEqual((currentRule() || {}).type, 'NEXT');
		assert.strictEqual(logicDocument.EditMailMergeRule({ type : 'MERGESEQ' }), true);
		assert.deepEqual(letters(logicDocument.Get_MailMergedDocument()), ['Dear 1 more', 'Dear 2 more']);
	});

	QUnit.test('a locked content control keeps its rule and its text', function (assert) {
		const lockType = Asc.c_oAscSdtLockType;
		['inline', 'nested', 'block'].forEach(function (kind) {
			['Unlocked', 'SdtLocked', 'ContentLocked', 'SdtContentLocked'].forEach(function (lock) {
				['cursor', 'field', 'control', 'all'].forEach(function (selection) {
					[false, true].forEach(function (isAlone) {
						const place = ruleInside(kind, isAlone);
						place.holder.SetContentControlLock(lockType[lock]);
						moveToField(place.paragraph);
						if ('field' === selection)
							fields(place.paragraph)[0].SelectField();
						else if ('control' === selection)
							place.holder.SelectContentControl();
						else if ('all' === selection)
							logicDocument.SelectAll();

						const name    = [kind, lock, selection, isAlone ? 'alone' : 'with text'].join(', ');
						const before  = templateTexts();
						const changed = logicDocument.EditMailMergeRule(currentRule());
						if ('Unlocked' === lock || ('SdtLocked' === lock && 'cursor' === selection))
							assert.strictEqual(changed, true, name + ': changed');
						else if ('SdtLocked' !== lock)
							assert.strictEqual(changed, false, name + ': not changed');
						assert.deepEqual(templateTexts(), before, name + ': the same text');
						assert.ok(-1 !== ('block' === kind ? logicDocument : place.paragraph).Content.indexOf(place.holder), name + ': the control stays');
					});
				});
			});
		});
	});
});
