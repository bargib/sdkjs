/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

$(function ()
{
	const logicDocument = AscTest.CreateLogicDocument();
	const builderApi = AscBuilder.Slide.Api;
	if (AscBuilder.Slide.init)
		AscBuilder.Slide.init();

	const EMU_IN_MM = 36000;
	const BLUR = 6;
	const DISTANCE = 10;
	// A shape of 60 x 40 mm at (30, 20), with the shadow moved to the right
	const SHAPE = {x : 30, y : 20, w : 60, h : 40};
	const SHADOW_RIGHT = SHAPE.x + SHAPE.w + DISTANCE;
	const MIDDLE = SHAPE.y + SHAPE.h / 2;

	logicDocument.addNextSlide(0);

	function CreateShadow(options)
	{
		const shadow = new Asc.asc_CShadowProperty();
		shadow.putPreset("l");
		shadow.blurRad = BLUR * EMU_IN_MM;
		shadow.dist = DISTANCE * EMU_IN_MM;
		shadow.dir = 0;
		shadow.putTransparency(0);
		if (options && options.color)
			shadow.color = AscFormat.CreateUniColorRGB(...options.color);
		return Object.assign(shadow, options && options.values);
	}
	function CreateShape(shadow, options)
	{
		const fill = options && options.isNoFill ? builderApi.CreateNoFill() : builderApi.CreateSolidFill(builderApi.CreateRGBColor(0, 0, 255));
		const stroke = options && options.isNoFill
			? builderApi.CreateStroke(4 * EMU_IN_MM, builderApi.CreateSolidFill(builderApi.CreateRGBColor(0, 0, 255)))
			: builderApi.CreateStroke(0, builderApi.CreateNoFill());
		const apiShape = builderApi.CreateShape("rect", SHAPE.w * EMU_IN_MM, SHAPE.h * EMU_IN_MM, fill, stroke);
		builderApi.GetPresentation().GetSlideByIndex(0).AddObject(apiShape);
		apiShape.SetPosition(SHAPE.x * EMU_IN_MM, SHAPE.y * EMU_IN_MM);
		const shape = apiShape.Shape;
		if (options && options.rot)
			shape.spPr.xfrm.setRot(options.rot);
		shape.changeShadow(shadow);
		shape.recalculate();
		return shape;
	}

	// The page is 150 x 100 mm; offsetX moves it like scrolling does
	function CreatePage(scale, offsetX)
	{
		const canvas = document.createElement("canvas");
		canvas.width = 150 * scale;
		canvas.height = 100 * scale;
		const graphics = new AscCommon.CGraphics();
		graphics.init(canvas.getContext("2d", {willReadFrequently : true}), canvas.width, canvas.height, 150, 100);
		graphics.m_oFontManager = AscCommon.g_fontManager;
		graphics.m_oCoordTransform.tx = (offsetX || 0) * scale;
		return {
			graphics : graphics,
			context : canvas.getContext("2d"),
			getPixel : function (x, y)
			{
				return Array.from(canvas.getContext("2d").getImageData(Math.floor((x + (offsetX || 0)) * scale), Math.floor(y * scale), 1, 1).data);
			},
			getAlpha : function (x, y)
			{
				return this.getPixel(x, y)[3] / 255;
			}
		};
	}
	function Draw(shape, scale, offsetX)
	{
		const page = CreatePage(scale || 10, offsetX);
		shape.draw(page.graphics);
		return page;
	}
	function CheckClose(assert, actual, expected, delta, message)
	{
		assert.ok(Math.abs(actual - expected) <= delta, message + ": " + actual.toFixed(3) + ", expected " + expected.toFixed(3));
	}
	// Share of the shadow which is left at a distance from its edge, when the standard deviation is a third of the blur radius
	const FADE = [[-1, 0.999], [-2 / 3, 0.977], [-1 / 3, 0.841], [0, 0.5], [1 / 3, 0.159], [2 / 3, 0.023], [1, 0.001]];
	function CheckFade(assert, page, message, alpha)
	{
		FADE.forEach(function ([distance, share])
		{
			CheckClose(assert, page.getAlpha(SHADOW_RIGHT + distance * BLUR, MIDDLE), share * (alpha || 1), 0.03, message + ", " + distance.toFixed(2) + " of the blur radius from the edge");
		});
	}

	QUnit.module("Soft shadows");

	QUnit.test("The edge fades out over the blur radius", function (assert)
	{
		const shape = CreateShape(CreateShadow());
		CheckFade(assert, Draw(shape, 10), "100 %");
		CheckFade(assert, Draw(shape, 4), "Smaller zoom");
		assert.deepEqual(Draw(shape).getPixel(SHAPE.x + 5, MIDDLE), [0, 0, 255, 255], "The shape is drawn above its shadow");
	});

	QUnit.test("A shadow without blur keeps its hard edge", function (assert)
	{
		[0, null].forEach(function (blurRad)
		{
			const page = Draw(CreateShape(CreateShadow({values : {blurRad : blurRad}})));
			assert.strictEqual(page.getAlpha(SHADOW_RIGHT - 0.5, MIDDLE), 1, "Inside, blur radius " + blurRad);
			assert.strictEqual(page.getAlpha(SHADOW_RIGHT + 0.5, MIDDLE), 0, "Outside, blur radius " + blurRad);
		});
	});

	QUnit.test("Blur is read and set in millimetres", function (assert)
	{
		const shadow = new Asc.asc_CShadowProperty();
		shadow["putPreset"]("t");
		assert.strictEqual(shadow["getBlur"](), 50800 / EMU_IN_MM, "Blur of a new shadow");
		assert.strictEqual(shadow["getPreset"](), "t", "Preset of a new shadow");

		shadow["putBlur"](BLUR);
		assert.strictEqual(shadow.blurRad, BLUR * EMU_IN_MM, "Stored in EMU");
		assert.strictEqual(shadow["getBlur"](), BLUR, "Read back");
		assert.strictEqual(shadow["getPreset"](), null, "Another blur is not the preset");

		const read = CreateShape(shadow).spPr.effectProps.EffectLst.outerShdw;
		assert.strictEqual(read.blurRad, BLUR * EMU_IN_MM, "Applied to the shape");

		shadow["putBlur"](0);
		assert.strictEqual(shadow["getBlur"](), 0, "No blur");
		shadow.blurRad = null;
		assert.strictEqual(shadow["getBlur"](), 0, "No value in the file");
	});

	QUnit.test("Colour and transparency of the shadow", function (assert)
	{
		const shadow = CreateShadow({color : [200, 100, 50]});
		shadow.putTransparency(60);
		const page = Draw(CreateShape(shadow));
		CheckFade(assert, page, "Transparent", 0.4);
		const pixel = page.getPixel(SHADOW_RIGHT - BLUR, MIDDLE);
		[200, 100, 50].forEach((value, index) => CheckClose(assert, pixel[index], value, 3, "Colour channel " + index));
	});

	QUnit.test("The shadow of a shape without fill is a soft copy of its outline", function (assert)
	{
		const page = Draw(CreateShape(CreateShadow({color : [255, 0, 0]}), {isNoFill : true}));
		const pixel = page.getPixel(SHADOW_RIGHT, MIDDLE);
		assert.ok(pixel[0] > 240 && pixel[2] < 15, "The outline has the colour of the shadow: " + pixel);
		assert.ok(pixel[3] > 100 && pixel[3] < 255, "It is blurred: " + pixel[3]);
		assert.strictEqual(page.getAlpha(SHAPE.x + SHAPE.w / 2 + DISTANCE, MIDDLE), 0, "The inside is empty");
	});

	QUnit.test("The shadow of a rotated shape keeps its direction", function (assert)
	{
		// Rotated by 90 degrees the shape is 40 mm wide
		const page = Draw(CreateShape(CreateShadow({values : {algn : 3}}), {rot : Math.PI / 2}));
		const right = SHAPE.x + SHAPE.w / 2 + SHAPE.h / 2 + DISTANCE;
		CheckClose(assert, page.getAlpha(right, MIDDLE), 0.5, 0.03, "At the edge");
		CheckClose(assert, page.getAlpha(right + BLUR / 3, MIDDLE), 0.159, 0.03, "Outside the edge");
	});

	QUnit.test("Only a part of the shadow is on the page", function (assert)
	{
		const shape = CreateShape(CreateShadow());
		CheckFade(assert, Draw(shape, 10, -SHADOW_RIGHT + BLUR), "Most of it is to the left of the page");
		CheckClose(assert, Draw(shape, 10, 150 - SHAPE.x - 1).getAlpha(SHAPE.x + 0.5, MIDDLE), 1, 0, "Most of it is to the right of the page");
		[-SHADOW_RIGHT + 0.05, -SHADOW_RIGHT - BLUR, -1000, 1000].forEach(function (offset)
		{
			const page = Draw(shape, 10, offset);
			CheckClose(assert, page.getAlpha(-offset + 0.05, MIDDLE), offset === -SHADOW_RIGHT + 0.05 ? 0.5 : 0, 0.03, "Moved by " + offset + " mm");
		});
	});

	QUnit.test("The drawing surface is left as it was", function (assert)
	{
		const shape = CreateShape(CreateShadow());
		const page = CreatePage(10);
		page.context.beginPath();
		page.context.rect(0, 0, SHADOW_RIGHT * 10, 1000);
		page.context.clip();
		page.graphics.put_GlobalAlpha(true, 0.5);
		shape.draw(page.graphics);
		CheckClose(assert, page.getAlpha(SHADOW_RIGHT - BLUR, MIDDLE), 0.5, 0.01, "The alpha of the page is used");
		assert.strictEqual(page.getAlpha(SHADOW_RIGHT + 1, MIDDLE), 0, "The clipping of the page is used");
		assert.strictEqual(page.context.shadowBlur, 0, "No blur for what is drawn next");
		assert.strictEqual(page.context.shadowOffsetX, 0, "No offset for what is drawn next");
		assert.strictEqual(page.context.globalAlpha, 0.5, "The alpha is kept");
		assert.deepEqual(Draw(shape).getPixel(SHADOW_RIGHT, MIDDLE), Draw(shape).getPixel(SHADOW_RIGHT, MIDDLE), "Drawing again gives the same result");
	});

	QUnit.test("Bounds include the blur", function (assert)
	{
		// Animations need them before the shape is drawn for the first time
		const shape = CreateShape(CreateShadow());
		CheckClose(assert, shape.getBoundsByDrawing(true).r, SHADOW_RIGHT + BLUR, 0.001, "Right");
		CheckClose(assert, shape.getBoundsByDrawing(true).t, SHAPE.y - BLUR, 0.001, "Top");
		CheckClose(assert, shape.bounds.r, SHAPE.x + SHAPE.w, 0.001, "The bounds of the shape itself are not changed");

		// Used by animations and transitions
		const texture = shape.shdwSp.getAnimTexture(10, true);
		const pixel = texture.canvas.getContext("2d").getImageData(Math.floor(SHADOW_RIGHT * 10 - texture.x), Math.floor(MIDDLE * 10 - texture.y), 1, 1).data;
		CheckClose(assert, pixel[3] / 255, 0.5, 0.03, "The texture of the shadow is soft");
	});

	QUnit.test("A wide outline is not cut off", function (assert)
	{
		// The outline is 4 mm wide, half of it is outside the shape
		const shape = CreateShape(CreateShadow({values : {blurRad : 0.5 * EMU_IN_MM}}), {isNoFill : true});
		const page = Draw(shape);
		CheckClose(assert, page.getAlpha(SHADOW_RIGHT + 1, MIDDLE), 1, 0.02, "In the outer half of the outline");
		CheckClose(assert, page.getAlpha(SHADOW_RIGHT + 2, MIDDLE), 0.5, 0.25, "At its edge");
		assert.ok(shape.getBoundsByDrawing(true).r >= SHADOW_RIGHT + 2 + 0.5, "The bounds include it");
	});

	// A horizontal line of 70 mm from (30, 30) with a large arrow head
	function CreateArrow(width, shadow)
	{
		const stroke = builderApi.CreateStroke(width * EMU_IN_MM, builderApi.CreateSolidFill(builderApi.CreateRGBColor(0, 0, 255)));
		const apiShape = builderApi.CreateShape("line", 70 * EMU_IN_MM, 0, builderApi.CreateNoFill(), stroke);
		builderApi.GetPresentation().GetSlideByIndex(0).AddObject(apiShape);
		apiShape.SetPosition(30 * EMU_IN_MM, 30 * EMU_IN_MM);
		const shape = apiShape.Shape;
		const pen = shape.spPr.ln.createDuplicate();
		const arrow = new AscFormat.EndArrow();
		arrow.setType(AscFormat.LineEndType.Triangle);
		arrow.setW(AscFormat.LineEndSize.Large);
		arrow.setLen(AscFormat.LineEndSize.Large);
		pen.setTailEnd(arrow);
		const join = new AscFormat.LineJoin();
		join.setType(AscFormat.LineJoinType.Round);
		pen.setJoin(join);
		shape.spPr.setLn(pen);
		shape.spPr.xfrm.setExtY(0);
		shape.changeShadow(shadow);
		shape.recalculate();
		return shape;
	}
	// A shape of 60 x 40 mm with an outline with pointed corners
	function CreateOutlined(type, width, options)
	{
		const blue = () => builderApi.CreateSolidFill(builderApi.CreateRGBColor(0, 0, 255));
		const size = options && options.size || [SHAPE.w, SHAPE.h];
		const apiShape = builderApi.CreateShape(type, size[0] * EMU_IN_MM, size[1] * EMU_IN_MM, options && options.isNoFill ? builderApi.CreateNoFill() : blue(),
			width ? builderApi.CreateStroke(width * EMU_IN_MM, blue()) : builderApi.CreateStroke(0, builderApi.CreateNoFill()));
		builderApi.GetPresentation().GetSlideByIndex(0).AddObject(apiShape);
		apiShape.SetPosition(40 * EMU_IN_MM, 30 * EMU_IN_MM);
		const shape = apiShape.Shape;
		if (width)
		{
			const join = new AscFormat.LineJoin();
			join.setType(AscFormat.LineJoinType.Miter);
			shape.spPr.ln.setJoin(join);
		}
		shape.spPr.xfrm.setRot(options && options.rot || 0);
		shape.changeShadow(options && options.shadow || null);
		shape.recalculate();
		return shape;
	}

	// What is drawn on a canvas, in pixels
	function GetExtent(canvas)
	{
		const data = canvas.getContext("2d").getImageData(0, 0, canvas.width, canvas.height).data;
		const extent = {l : Infinity, t : Infinity, r : 0, b : 0};
		for (let index = 3; index < data.length; index += 4)
		{
			if (data[index] < 26)
				continue;
			const x = ((index - 3) / 4) % canvas.width;
			const y = Math.floor((index - 3) / 4 / canvas.width);
			extent.l = Math.min(extent.l, x);
			extent.t = Math.min(extent.t, y);
			extent.r = Math.max(extent.r, x + 1);
			extent.b = Math.max(extent.b, y + 1);
		}
		return extent;
	}
	function DrawShadow(shape, scale)
	{
		const page = CreatePage(scale || 10);
		shape.updateShdwPosition();
		shape.shdwSp.draw(page.graphics);
		return page;
	}
	QUnit.test("An arrow head is not cut off on a small page", function (assert)
	{
		const getHeight = (extent) => extent.b - extent.t;
		[0.05, 1].forEach(function (width)
		{
			const hard = getHeight(GetExtent(DrawShadow(CreateArrow(width, CreateShadow({values : {blurRad : 0}})), 0.4).context.canvas));
			const soft = getHeight(GetExtent(DrawShadow(CreateArrow(width, CreateShadow({values : {blurRad : 0.1 * EMU_IN_MM}})), 0.4).context.canvas));
			assert.ok(hard >= 10 && soft >= hard, "Line of " + width + " mm: " + soft + " pixels high, " + hard + " without blur");
		});
	});

	QUnit.test("A large blur does not need a large canvas", function (assert)
	{
		const shape = CreateShape(CreateShadow({values : {blurRad : 720 * 12700}}));
		const page = CreatePage(10);
		const createElement = document.createElement;
		const canvases = [];
		document.createElement = function (name)
		{
			const element = createElement.apply(document, arguments);
			if (name === "canvas")
				canvases.push(element);
			return element;
		};
		try
		{
			shape.draw(page.graphics);
		}
		finally
		{
			document.createElement = createElement;
		}
		assert.strictEqual(canvases.length, 1, "One canvas is used");
		assert.ok(canvases[0].width < SHAPE.w * 10 + 10 && canvases[0].height < SHAPE.h * 10 + 10,
			"It is as large as the shape: " + canvases[0].width + " x " + canvases[0].height);
	});

	// A picture with a red left half; the rest is transparent or has another colour
	function LoadPicture(url, rightColor, redWidth, red)
	{
		const canvas = document.createElement("canvas");
		canvas.width = 60;
		canvas.height = 40;
		const context = canvas.getContext("2d");
		context.fillStyle = red || "rgb(255, 0, 0)";
		context.fillRect(0, 0, redWidth || 30, 40);
		if (rightColor)
		{
			context.fillStyle = rightColor;
			context.fillRect(30, 0, 30, 40);
		}
		if (!editor.ImageLoader)
			editor.ImageLoader = {map_image_index : {}};
		const src = AscCommon.getFullImageSrc2(url);
		editor.ImageLoader.map_image_index[src] = {src : src, Image : canvas, Status : AscFonts.ImageLoadStatus.Complete};
	}
	function CreatePicture(url, shadow, options)
	{
		const apiImage = builderApi.CreateImage(url, SHAPE.w * EMU_IN_MM, SHAPE.h * EMU_IN_MM);
		builderApi.GetPresentation().GetSlideByIndex(0).AddObject(apiImage);
		apiImage.SetPosition(SHAPE.x * EMU_IN_MM, SHAPE.y * EMU_IN_MM);
		const picture = apiImage.Drawing || apiImage.Image;
		if (options && options.fill)
			picture.spPr.setFill(options.fill);
		if (options && options.effects)
			picture.blipFill.Effects = options.effects;
		if (options && options.flipH)
			picture.spPr.xfrm.setFlipH(true);
		if (shadow)
			picture.changeShadow(shadow);
		picture.recalculate();
		return picture;
	}
	const HALF_RIGHT = SHAPE.x + SHAPE.w / 2 + DISTANCE;

	QUnit.test("The shadow of a picture follows its transparent parts", function (assert)
	{
		LoadPicture("half.png");
		const shadow = CreateShadow({color : [0, 0, 255]});
		let page = Draw(CreatePicture("half.png", shadow));
		assert.deepEqual(page.getPixel(SHAPE.x + 5, MIDDLE), [255, 0, 0, 255], "The picture is drawn above its shadow");
		CheckClose(assert, page.getAlpha(HALF_RIGHT, MIDDLE), 0.5, 0.03, "At the edge of the visible part");
		CheckClose(assert, page.getAlpha(HALF_RIGHT + BLUR / 3, MIDDLE), 0.159, 0.03, "It fades out");
		assert.deepEqual(page.getPixel(HALF_RIGHT - DISTANCE + 2, MIDDLE).slice(0, 3), [0, 0, 255], "It has the colour of the shadow");
		assert.strictEqual(page.getAlpha(SHADOW_RIGHT - 1, MIDDLE), 0, "No shadow of the transparent part");

		page = Draw(CreatePicture("half.png", CreateShadow({values : {blurRad : 0}})));
		assert.strictEqual(page.getAlpha(HALF_RIGHT - 1.5, MIDDLE), 1, "Without blur: inside");
		assert.strictEqual(page.getAlpha(HALF_RIGHT + 1.5, MIDDLE), 0, "Without blur: outside");

		shadow.putTransparency(60);
		page = Draw(CreatePicture("half.png", shadow));
		CheckClose(assert, page.getAlpha(HALF_RIGHT - BLUR, MIDDLE), 0.4, 0.02, "The transparency of the shadow is used");

		page = Draw(CreatePicture("half.png", CreateShadow(), {flipH : true}));
		CheckFade(assert, page, "Mirrored picture");
		assert.strictEqual(page.getAlpha(SHAPE.x + SHAPE.w / 2 - 1, MIDDLE), 0, "Mirrored picture, transparent part");
	});

	QUnit.test("A picture which does not rotate with the shape keeps its size in the shadow", function (assert)
	{
		LoadPicture("quarter.png", null, 15);
		[true, false].forEach(function (rotWithShape)
		{
			const picture = CreatePicture("quarter.png", CreateShadow({values : {dist : 50 * EMU_IN_MM}}));
			picture.blipFill.rotWithShape = rotWithShape;
			CheckClose(assert, Draw(picture).getAlpha(SHAPE.x + 15 + 50, MIDDLE), 0.5, 0.05, "At the edge of the visible part, rotWithShape " + rotWithShape);
		});
	});

	QUnit.test("The shadow of a shape filled with a picture follows its transparent parts", function (assert)
	{
		LoadPicture("half.png");
		const fill = new AscFormat.CUniFill();
		fill.fill = new AscFormat.CBlipFill();
		fill.fill.setRasterImageId("half.png");
		fill.fill.setStretch(true);
		[BLUR, 0].forEach(function (blur)
		{
			const shadow = CreateShadow({values : {blurRad : blur * EMU_IN_MM}});
			shadow.putTransparency(60);
			const shape = CreateShape(shadow);
			shape.spPr.setFill(fill);
			shape.recalculate();
			const page = Draw(shape);
			assert.deepEqual(page.getPixel(SHAPE.x + 5, MIDDLE), [255, 0, 0, 255], "The picture is drawn above its shadow, blur " + blur);
			CheckClose(assert, page.getAlpha(HALF_RIGHT - blur - 1, MIDDLE), 0.4, 0.02, "Shadow of the visible part, blur " + blur);
			assert.strictEqual(page.getAlpha(SHADOW_RIGHT - 5, MIDDLE), 0, "No shadow of the transparent part, blur " + blur);
		});
	});

	QUnit.test("The outline of a picture is a part of its shadow", function (assert)
	{
		LoadPicture("full.png", "rgb(255, 0, 0)");
		const fill = new AscFormat.CUniFill();
		fill.fill = new AscFormat.CBlipFill();
		fill.fill.setRasterImageId("full.png");
		fill.fill.setStretch(true);
		const pen = new AscFormat.CLn();
		pen.setW(4 * EMU_IN_MM);
		pen.setFill(AscFormat.CreateSolidFillRGB(0, 0, 255));
		const create = {
			"Shape" : (shadow) => CreateShape(shadow),
			"Shape filled with a picture" : function (shadow)
			{
				const shape = CreateShape(shadow);
				shape.spPr.setFill(fill);
				return shape;
			},
			"Picture" : (shadow) => CreatePicture("full.png", shadow),
			"Picture with a fill" : (shadow) => CreatePicture("full.png", shadow, {fill : AscFormat.CreateSolidFillRGB(0, 255, 0)})
		};
		for (const name in create)
		{
			// The outline is 4 mm wide, half of it is outside the shape
			[[100000, 30], [50000, 15], [150000, 45]].forEach(function ([scale, halfWidth])
			{
				const shape = create[name](CreateShadow({values : {blurRad : 0, algn : 3, sx : scale, sy : scale}}));
				shape.spPr.setLn(pen);
				shape.recalculate();
				const extent = GetExtent(DrawShadow(shape).context.canvas);
				const middle = SHAPE.x + SHAPE.w / 2 + DISTANCE;
				CheckClose(assert, extent.l / 10, middle - halfWidth - 2 * scale / 100000, 0.15, name + ", " + scale / 1000 + " %, left");
				CheckClose(assert, extent.r / 10, middle + halfWidth + 2 * scale / 100000, 0.15, name + ", " + scale / 1000 + " %, right");
			});
		}

		// The outline is scaled like the picture, also when the shape is turned or not a rectangle
		const turned = (type, rot) => function (shadow)
		{
			const shape = CreateOutlined(type, 4, {rot : rot, shadow : shadow});
			shape.spPr.setFill(fill);
			return shape;
		};
		const shapes = {"Shape filled with a picture" : create["Shape filled with a picture"], "Picture" : create["Picture"], "Ellipse" : turned("ellipse", 0), "Rectangle on its side" : turned("rect", Math.PI / 2)};
		for (const name in shapes)
		{
			[[50000, 50000], [150000, 150000], [50000, 150000]].forEach(function ([sx, sy])
			{
				const shape = shapes[name](CreateShadow({values : {blurRad : 0, algn : 3, dist : 0, sx : sx, sy : sy}}));
				shape.spPr.setLn(pen);
				shape.recalculate();
				const extent = GetExtent(DrawShadow(shape).context.canvas);
				const isOnSide = name === "Rectangle on its side";
				const size = [(SHAPE.w + 4) * sx / 100000, (SHAPE.h + 4) * sy / 100000];
				CheckClose(assert, (extent.r - extent.l) / 10, size[isOnSide ? 1 : 0], 0.3, name + ", " + sx / 1000 + " x " + sy / 1000 + " %, width");
				CheckClose(assert, (extent.b - extent.t) / 10, size[isOnSide ? 0 : 1], 0.3, name + ", " + sx / 1000 + " x " + sy / 1000 + " %, height");
			});
		}

		// Nothing but the outline can be seen of this picture
		LoadPicture("empty.png", null, 0.001, "rgba(0, 0, 0, 0)");
		const empty = CreatePicture("empty.png", CreateShadow({values : {blurRad : 0}}));
		empty.spPr.setLn(pen);
		empty.recalculate();
		const page = DrawShadow(empty);
		assert.strictEqual(page.getAlpha(SHADOW_RIGHT + 1, MIDDLE), 1, "The outline of a transparent picture");
		assert.strictEqual(page.getAlpha(SHADOW_RIGHT - 5, MIDDLE), 0, "Inside the outline");
	});

	QUnit.test("The tiles of a picture get the size of the shadow", function (assert)
	{
		LoadPicture("tile.png");
		// Only the upper left quarter of the picture is visible
		editor.ImageLoader.map_image_index[AscCommon.getFullImageSrc2("tile.png")].Image.getContext("2d").clearRect(0, 20, 60, 20);
		const fill = new AscFormat.CUniFill();
		fill.fill = new AscFormat.CBlipFill();
		fill.fill.setRasterImageId("tile.png");
		const sizes = [[100, 100], [50, 50], [150, 150], [50, 150]];
		[null, false].forEach((rotWithShape) => sizes.forEach(function ([width, height])
		{
			const shape = CreateShape(CreateShadow({values : {blurRad : 0, algn : 3, sx : width * 1000, sy : height * 1000}}));
			fill.fill.rotWithShape = rotWithShape;
			// The first tile does not begin in the corner of the shape
			fill.fill.tile = new AscFormat.CBlipFillTile(4 * EMU_IN_MM, 3 * EMU_IN_MM);
			shape.spPr.setFill(fill);
			shape.recalculate();
			const shadow = DrawShadow(shape);
			shape.shdwSp = null;
			const page = Draw(shape);
			const [pagePixels, shadowPixels] = [page, shadow].map(({context}) => context.getImageData(0, 0, context.canvas.width, context.canvas.height));
			const getAlpha = (pixels, x, y) => pixels.data[(Math.floor(y * 10) * pixels.width + Math.floor(x * 10)) * 4 + 3] / 255;
			let different = 0, visible = 0, count = 0;
			for (let x = 0.25; x < SHAPE.w; x += 0.5)
			{
				for (let y = 0.25; y < SHAPE.h; y += 0.5)
				{
					const expected = getAlpha(pagePixels, SHAPE.x + x, SHAPE.y + y);
					const actual = getAlpha(shadowPixels, SHAPE.x + SHAPE.w / 2 + DISTANCE + (x - SHAPE.w / 2) * width / 100, MIDDLE + (y - SHAPE.h / 2) * height / 100);
					visible += expected;
					++count;
					if (Math.abs(actual - expected) > 0.5)
						++different;
				}
			}
			assert.ok(visible > count / 8 && visible < count / 2 && different < count / 10, width + " x " + height + " %, rotWithShape " + rotWithShape + ": " + different + " of " + count + " points are different, " + Math.round(visible) + " visible");
		}));
	});

	QUnit.test("The pointed corners of a shadow which is stretched are not cut off", function (assert)
	{
		// How far the tip of a triangle reaches above it, which is stretched with the shadow
		const getTip = (w, h) => 6 / 2 / Math.sin(Math.atan2(w / 2, h));

		// A Morph transition resizes it with the transform
		const shape = CreateOutlined("triangle", 6, {isNoFill : true, shadow : CreateShadow({values : {blurRad : 0.1 * EMU_IN_MM}})});
		shape.updateShdwPosition();
		const transform = new AscCommon.CMatrix();
		AscCommon.global_MatrixTransformer.ScaleAppend(transform, 1, 2.5);
		AscCommon.global_MatrixTransformer.MultiplyAppend(transform, shape.shdwSp.transform);
		const page = CreatePage(10);
		shape.shdwSp.draw(page.graphics, transform);
		CheckClose(assert, GetExtent(page.context.canvas).t / 10, 30 - 2.5 * getTip(60, 40), 0.5, "Resized by the transform");

		LoadPicture("full.png", "rgb(255, 0, 0)");
		const fill = new AscFormat.CUniFill();
		fill.fill = new AscFormat.CBlipFill();
		fill.fill.setRasterImageId("full.png");
		fill.fill.setStretch(true);
		const picture = CreateOutlined("triangle", 6, {size : [20, 40], shadow : CreateShadow({values : {blurRad : 0.1 * EMU_IN_MM, dist : 20 * EMU_IN_MM, dir : 90 * 60000, algn : 7, sx : 100000, sy : 250000}})});
		picture.spPr.setFill(fill);
		picture.recalculate();
		picture.updateShdwPosition();
		const top = picture.shdwSp.transform.TransformPointY(0, 3 * 2.5);
		CheckClose(assert, GetExtent(DrawShadow(picture).context.canvas).t / 10, top - 2.5 * getTip(20, 40), 0.5, "Shadow of a picture, 250 % high");
	});

	QUnit.test("The fill behind a picture and the shadow", function (assert)
	{
		LoadPicture("half.png");
		const transparentFill = AscFormat.CreateSolidFillRGB(0, 255, 0);
		transparentFill.setTransparent(0);
		CheckClose(assert, Draw(CreatePicture("half.png", CreateShadow(), {fill : transparentFill})).getAlpha(HALF_RIGHT, MIDDLE), 0.5, 0.03,
			"A transparent fill does not remove the shadow of the picture");
		CheckFade(assert, Draw(CreatePicture("half.png", CreateShadow(), {fill : AscFormat.CreateSolidFillRGB(0, 255, 0)})), "A visible fill has a shadow");
	});

	QUnit.test("A colour made transparent has no shadow", function (assert)
	{
		LoadPicture("white.png", "rgb(255, 255, 255)");
		const effect = new AscFormat.CClrChange();
		effect.clrFrom = AscFormat.CreateUniColorRGB(255, 255, 255);
		effect.clrTo = AscFormat.CreateUniColorRGB(255, 255, 255);
		effect.clrTo.addColorMod(new AscFormat.CColorMod("alpha", 0));
		const page = Draw(CreatePicture("white.png", CreateShadow(), {effects : [effect]}));
		CheckClose(assert, page.getAlpha(HALF_RIGHT, MIDDLE), 0.5, 0.03, "At the edge of the visible part");
		assert.strictEqual(page.getAlpha(SHADOW_RIGHT - 1, MIDDLE), 0, "No shadow of the transparent colour");
		CheckFade(assert, Draw(CreatePicture("white.png", CreateShadow())), "Without the effect");
	});

	function MorphSlides(slide1, slide2, width, height)
	{
		const effect = new AscCommonSlide.CSlideMorphEffect(slide1, slide2);
		return function (time)
		{
			const canvas = document.createElement("canvas");
			canvas.width = width;
			canvas.height = height;
			effect.morph(time);
			effect.draw(canvas, {x : 0, y : 0, w : width, h : height});
			return canvas.getContext("2d").getImageData(0, 0, width, height);
		};
	}
	// The Morph transition between two slides with one drawing each, on a page of the size of the slide
	function CreateMorph(drawing1, drawing2)
	{
		const slides = [drawing1, drawing2].map(function (drawing)
		{
			const slide = builderApi.CreateSlide().Slide;
			slide.setSlideSize(150, 100);
			slide.shapeAdd(0, drawing);
			drawing.setParent(slide);
			return slide;
		});
		const morph = MorphSlides(slides[0], slides[1], 1500, 1000);
		return (time) => morph(time).data;
	}
	function DrawStill(drawing)
	{
		const page = CreatePage(10);
		page.context.fillStyle = "white";
		page.context.fillRect(0, 0, 1500, 1000);
		drawing.draw(page.graphics);
		return page.context.getImageData(0, 0, 1500, 1000).data;
	}
	// The largest difference between two pages, on every millimetre between the edges
	function GetDifference(page1, page2)
	{
		let result = {value : 0};
		for (let y = 0; y < 100; ++y)
		{
			for (let x = 0; x < 150; ++x)
			{
				const index = ((y * 10 + 5) * 1500 + x * 10 + 5) * 4;
				for (let channel = 0; channel < 3; ++channel)
				{
					const value = Math.abs(page1[index + channel] - page2[index + channel]);
					if (value > result.value)
						result = {value : value, x : x, y : y};
				}
			}
		}
		return result;
	}

	QUnit.test("The shadow does not jump when a Morph transition starts and ends", function (assert)
	{
		LoadPicture("half.png");
		const variants = {
			"Shape" : function () { return CreateShape(CreateShadow()); },
			"Rotated shape" : function () { return CreateShape(CreateShadow(), {rot : Math.PI / 6}); },
			"Shape with an outline only" : function () { return CreateShape(CreateShadow(), {isNoFill : true}); },
			"Larger shadow" : function () { return CreateShape(CreateShadow({values : {sx : 120000, sy : 120000}})); },
			"Shadow without blur" : function () { return CreateShape(CreateShadow({values : {blurRad : 0}})); },
			"Picture" : function () { return CreatePicture("half.png", CreateShadow()); },
			"Mirrored picture" : function () { return CreatePicture("half.png", CreateShadow(), {flipH : true}); }
		};
		for (const name in variants)
		{
			const drawings = [variants[name](), variants[name]()];
			const still = DrawStill(drawings[0]);
			const drawMorph = CreateMorph(drawings[0], drawings[1]);
			[0, 1].forEach(function (time)
			{
				const difference = GetDifference(drawMorph(time), still);
				assert.ok(difference.value <= 12, name + (time ? ", end" : ", start") + ": " + JSON.stringify(difference));
			});
		}
	});

	QUnit.test("A hard shadow fades in and out in a Morph transition", function (assert)
	{
		function Create()
		{
			const shadow = CreateShadow({values : {blurRad : 0}});
			shadow.putTransparency(50);
			return CreateShape(shadow);
		}
		const morph = CreateMorph(Create(), Create());
		// Halfway both shadows are half as strong: 255 * 0.75 * 0.75
		[[0.0001, 127], [0.5, 143], [0.9999, 127]].forEach(function ([time, expected])
		{
			CheckClose(assert, morph(time)[(MIDDLE * 10 * 1500 + (SHADOW_RIGHT - 5) * 10) * 4], expected, 2, "Time " + time);
		});
	});

	QUnit.test("The shadow follows a shape which is moved by a Morph transition", function (assert)
	{
		const MOVE = 20;
		const shape1 = CreateShape(CreateShadow());
		const shape2 = CreateShape(CreateShadow());
		shape2.spPr.xfrm.setOffX(SHAPE.x + MOVE);
		shape2.recalculate();
		const page = CreateMorph(shape1, shape2)(0.5);
		FADE.forEach(function ([distance, share])
		{
			const x = Math.floor((SHADOW_RIGHT + MOVE / 2 + distance * BLUR) * 10);
			// The shadows of both shapes are drawn on top of each other, each with half of its strength
			const expected = 1 - Math.pow(1 - share / 2, 2);
			CheckClose(assert, 1 - page[(MIDDLE * 10 * 1500 + x) * 4] / 255, expected, 0.03, "Halfway, " + distance.toFixed(2) + " of the blur radius from the edge");
		});
	});

	QUnit.test("The shadow follows a shape which changes its size in a Morph transition", function (assert)
	{
		LoadPicture("half.png");
		const SMALL = {x : 60, y : 50, w : 20, h : 10};
		const HALFWAY = {x : 45, y : 35, w : 40, h : 25};
		const shadow = (values) => CreateShadow({values : Object.assign({blurRad : 0}, values)});
		const variants = {
			"Shape" : () => CreateShape(shadow()),
			"Rotated shape" : () => CreateShape(shadow(), {rot : Math.PI / 6}),
			"Mirrored shape" : function ()
			{
				const shape = CreateShape(shadow());
				shape.spPr.xfrm.setFlipH(true);
				shape.spPr.xfrm.setFlipV(true);
				return shape;
			},
			"Larger shadow" : () => CreateShape(shadow({sx : 120000, sy : 120000})),
			"Shadow aligned to a corner" : () => CreateShape(shadow({sx : 120000, sy : 120000, algn : AscFormat.RECT_ALIGN_TL})),
			"Picture" : () => CreatePicture("half.png", shadow()),
			"Mirrored picture" : () => CreatePicture("half.png", shadow(), {flipH : true})
		};
		function Create(create, size)
		{
			const drawing = create();
			const xfrm = drawing.spPr.xfrm;
			xfrm.setOffX(size.x);
			xfrm.setOffY(size.y);
			xfrm.setExtX(size.w);
			xfrm.setExtY(size.h);
			drawing.recalculate();
			return drawing;
		}
		// Both shadows are half transparent halfway, only the place is compared
		const isCovered = (page) => page.filter((value, index) => index % 4 === 0).map((value) => value < 128 ? 1 : 0);
		for (const name in variants)
		{
			const expected = isCovered(DrawStill(Create(variants[name], HALFWAY)));
			[[SHAPE, SMALL, "smaller"], [SMALL, SHAPE, "larger"]].forEach(function ([from, to, text])
			{
				const actual = isCovered(CreateMorph(Create(variants[name], from), Create(variants[name], to))(0.5));
				const covered = expected.filter((value) => value).length;
				const different = expected.filter((value, index) => value !== actual[index]).length;
				assert.ok(covered && different < covered / 40, name + " gets " + text + ", halfway: " + different + " of " + covered + " pixels are different");
			});
		}
	});

	QUnit.test("The shadow follows a shape which is turned by a Morph transition", function (assert)
	{
		LoadPicture("half.png");
		const shadow = CreateShadow({values : {blurRad : 0}});
		const variants = {
			"Shape" : () => CreateShape(shadow),
			"Mirrored shape" : function ()
			{
				const shape = CreateShape(shadow);
				shape.spPr.xfrm.setFlipH(true);
				return shape;
			},
			"Shape with an outline only" : () => CreateShape(shadow, {isNoFill : true}),
			"Picture" : () => CreatePicture("half.png", shadow),
			"Mirrored picture" : () => CreatePicture("half.png", shadow, {flipH : true})
		};
		const SIZES = {from : {w : 60, h : 40}, to : {w : 40, h : 20}, halfway : {w : 50, h : 30}};
		function Create(create, degrees, size)
		{
			const drawing = create();
			const xfrm = drawing.spPr.xfrm;
			xfrm.setRot(degrees * Math.PI / 180);
			xfrm.setExtX(size.w);
			xfrm.setExtY(size.h);
			drawing.recalculate();
			return drawing;
		}
		const isCovered = (page) => page.filter((value, index) => index % 4 === 0).map((value) => value < 128 ? 1 : 0);
		// The last one goes the shorter way round, past 0 degrees
		const turns = [[0, 45, 22.5], [0, 90, 45], [90, 0, 45], [0, 180, 90], [135, 315, 225], [320, 60, 10]];
		for (const name in variants)
		{
			// The width of an outline would change with the size
			const sizes = name === "Shape with an outline only" ? {from : SIZES.from, to : SIZES.from, halfway : SIZES.from} : SIZES;
			turns.forEach(function ([from, to, halfway])
			{
				const expected = isCovered(DrawStill(Create(variants[name], halfway, sizes.halfway)));
				const actual = isCovered(CreateMorph(Create(variants[name], from, sizes.from), Create(variants[name], to, sizes.to))(0.5));
				const covered = expected.filter((value) => value).length;
				const different = expected.filter((value, index) => value !== actual[index]).length;
				assert.ok(covered && different < covered / 40, name + " from " + from + " to " + to + " degrees, halfway: " + different + " of " + covered + " pixels are different");
			});
		}
	});

	QUnit.test("A Morph transition of a line, which has no height", function (assert)
	{
		const lines = [1, 2].map(function ()
		{
			const line = CreateShape(CreateShadow(), {isNoFill : true});
			line.spPr.xfrm.setExtY(0);
			line.recalculate();
			return line;
		});
		lines[1].spPr.xfrm.setExtX(SHAPE.w / 2);
		lines[1].recalculate();
		const page = CreateMorph(lines[0], lines[1])(0.5);
		const x = SHAPE.x + SHAPE.w * 3 / 4 + DISTANCE - 5;
		assert.ok(page[(SHAPE.y * 10 * 1500 + x * 10) * 4] < 128, "It still has a shadow");
	});

	function CreateSlideWith(drawing)
	{
		const index = logicDocument.GetSlidesCount();
		logicDocument.addNextSlide(index);
		editor.WordControl.Thumbnails.CalculatePlaces();
		logicDocument.Set_CurPage(index);
		const slide = logicDocument.Slides[index];
		slide.shapeAdd(slide.cSld.spTree.length, drawing);
		drawing.setParent(slide);
		drawing.recalculate();
		return slide;
	}
	// Plays an animation of a drawing on its own slide, returns the page at a time in milliseconds
	function CreateAnimation(drawing, presetClass, presetId, subtype)
	{
		const slide = CreateSlideWith(drawing);
		slide.graphicObjects.resetSelection();
		slide.graphicObjects.selectObject(drawing, 0);
		logicDocument.AddAnimation(presetClass, presetId, subtype || 0, null, false, false);
		slide.graphicObjects.resetSelection();

		const player = new AscFormat.CAnimationPlayer(slide, null);
		const width = Math.round(player.getSlideWidth() * 4);
		const height = Math.round(player.getSlideHeight() * 4);
		player.timer.onFrame = function () {}; // The test sets the time
		player.start();
		player.timer.stopFrames();
		player.onNextSlide();
		player.onFrame();
		return {
			slide : slide,
			width : width,
			height : height,
			// With attributes the page shows them instead of those of the animation
			getPage : function (time, attributes)
			{
				const canvas = document.createElement("canvas");
				canvas.width = width;
				canvas.height = height;
				player.timer.elapsed = time;
				player.onFrame();
				if (attributes)
					player.animationDrawer.getSandwich(drawing.GetId()).getAttributesMap = () => attributes;
				player.drawFrame(canvas, {x : 0, y : 0, w : width, h : height});
				return canvas.getContext("2d").getImageData(0, 0, width, height);
			},
			stop : () => player.stop()
		};
	}
	// The middle and the size, in millimetres, of the blue pixels: those of the shape, but not of its shadow
	function GetBlue(page)
	{
		let left = Infinity, top = Infinity, right = 0, bottom = 0;
		for (let index = 0; index < page.data.length; index += 4)
		{
			if (page.data[index + 2] > 200 && page.data[index] < 50 && page.data[index + 3] > 200)
			{
				const x = (index / 4) % page.width;
				const y = Math.floor(index / 4 / page.width);
				left = Math.min(left, x);
				top = Math.min(top, y);
				right = Math.max(right, x + 1);
				bottom = Math.max(bottom, y + 1);
			}
		}
		return {x : (left + right) / 8, y : (top + bottom) / 8, w : (right - left) / 4, h : (bottom - top) / 4};
	}
	function CheckBlue(assert, page, expected, message)
	{
		const blue = GetBlue(page);
		for (const key in expected)
			CheckClose(assert, blue[key], expected[key], 0.8, message + ", " + key);
	}

	// Two pages of the same size, the shadows may differ a little where they are blurred
	function CheckSame(assert, actual, expected, message)
	{
		let different = 0;
		for (let index = 0; index < expected.data.length; index += 4)
		{
			if (Math.abs(actual.data[index] - expected.data[index]) > 40)
				++different;
		}
		assert.ok(different < 1500, message + ": " + different + " pixels are different");
	}

	QUnit.test("An animation turns and resizes a shape around its own centre, not that of the shape and its shadow", function (assert)
	{
		const shadows = {
			"No shadow" : null,
			"Soft shadow" : CreateShadow(),
			"Hard shadow" : CreateShadow({values : {blurRad : 0}}),
			"Shadow down to the left" : CreateShadow({values : {dir : 135 * 60000}})
		};
		// One turn and one and a half times the size, both in two seconds
		const animations = {
			"Spin" : {id : AscFormat.EMPHASIS_SPIN, sizes : {0 : [60, 40], 500 : [40, 60], 1000 : [60, 40], 1500 : [40, 60]}},
			"Grow/Shrink" : {id : AscFormat.EMPHASIS_GROW_SHRINK, sizes : {0 : [60, 40], 500 : [67.5, 45], 1000 : [75, 50], 2000 : [90, 60]}}
		};
		for (const shadow in shadows)
		{
			for (const name in animations)
			{
				const shape = CreateShape(shadows[shadow] || CreateShadow());
				if (!shadows[shadow])
					shape.changeShadow(null);
				shape.spPr.xfrm.setOffX(90);
				shape.spPr.xfrm.setOffY(60);
				const animation = CreateAnimation(shape, AscFormat.PRESET_CLASS_EMPH, animations[name].id);
				for (const time in animations[name].sizes)
				{
					const [w, h] = animations[name].sizes[time];
					CheckBlue(assert, animation.getPage(Number(time)), {x : 90 + SHAPE.w / 2, y : 60 + SHAPE.h / 2, w : w, h : h}, shadow + ", " + name + ", " + time + " ms");
				}
				// Halfway to the next quarter of a turn the corners reach furthest out
				if (name === "Spin")
					CheckBlue(assert, animation.getPage(250), {w : 100 / Math.SQRT2, h : 100 / Math.SQRT2}, shadow + ", " + name + ", an eighth of a turn");
				animation.stop();
			}
		}
	});

	QUnit.test("An animated size is that of the shape itself", function (assert)
	{
		const centre = {x : SHAPE.x + SHAPE.w / 2, y : MIDDLE};
		[null, 10, 30].forEach(function (distance)
		{
			const shape = CreateShape(CreateShadow({values : {dist : distance * EMU_IN_MM}}));
			if (distance === null)
				shape.changeShadow(null);
			const animation = CreateAnimation(shape, AscFormat.PRESET_CLASS_ENTR, AscFormat.ENTRANCE_BASIC_ZOOM);
			const text = "Shadow at " + distance + " mm, ";
			CheckBlue(assert, animation.getPage(250), Object.assign({w : SHAPE.w / 2, h : SHAPE.h / 2}, centre), text + "halfway");
			CheckBlue(assert, animation.getPage(5000), Object.assign({w : SHAPE.w, h : SHAPE.h}, centre), text + "at the end");

			// A file can also have a part of the slide as the size
			const size = {"ppt_w" : 45 / logicDocument.GetWidthMM(), "ppt_h" : 50 / logicDocument.GetHeightMM()};
			CheckBlue(assert, animation.getPage(5000, size), Object.assign({w : 45, h : 50}, centre), text + "45 x 50 mm");
			animation.stop();
		});
	});

	QUnit.test("A horizontal line can be resized by an animation", function (assert)
	{
		const line = CreateShape(CreateShadow(), {isNoFill : true});
		line.spPr.xfrm.setExtY(0);
		const animation = CreateAnimation(line, AscFormat.PRESET_CLASS_ENTR, AscFormat.ENTRANCE_BASIC_ZOOM);
		CheckBlue(assert, animation.getPage(250), {x : SHAPE.x + SHAPE.w / 2, y : SHAPE.y}, "Halfway");
		CheckBlue(assert, animation.getPage(5000), {x : SHAPE.x + SHAPE.w / 2, y : SHAPE.y, w : SHAPE.w, h : 4}, "At the end");
		animation.stop();
	});

	// The texture of an animation has to show as much as the page does
	function CheckTexture(assert, drawing, message)
	{
		const expected = GetExtent(Draw(drawing).context.canvas);
		const texture = drawing.getAnimTexture(10, false);
		const actual = GetExtent(texture.canvas);
		const offset = {l : texture.x, t : texture.y, r : texture.x, b : texture.y};
		for (const side in expected)
			CheckClose(assert, (actual[side] + offset[side]) / 10, expected[side] / 10, 0.25, message + ", " + side);
	}

	QUnit.test("The margin of an animation is as wide as the corners of the outline need", function (assert)
	{
		// The tip of a triangle, and the corners next to it, in line widths
		const top = 0.5 / Math.sin(Math.atan2(30, 40));
		const side = 0.5 / Math.sin(Math.atan2(40, 30) / 2);
		const reach = {"ellipse" : 0.5, "roundRect" : 0.5, "rect" : Math.SQRT1_2, "diamond" : 0.5 / Math.sin(Math.atan2(20, 30)), "triangle" : Math.max(top, side)};
		for (const type in reach)
			CheckClose(assert, CreateOutlined(type, 6).getOutlineMargin(), 6 * reach[type], 0.05, type);

		// The most pointed corner is where the path starts and ends
		const slanted = CreateOutlined("triangle", 6);
		slanted.spPr.geometry.setAdjValue("adj", 100000);
		slanted.recalculate();
		CheckClose(assert, slanted.getOutlineMargin(), 3 / Math.sin(Math.atan2(40, 60) / 2), 0.05, "triangle with its tip to the right");

		// A corner next to a curve of the fourth degree, which here is straight
		const curved = CreateOutlined("rect", 4, {isNoFill : true});
		const geometry = new AscFormat.Geometry();
		geometry.AddPathCommand(0, undefined, "none", undefined, undefined, undefined);
		geometry.AddPathCommand(1, String(25 * EMU_IN_MM), String(40 * EMU_IN_MM));
		geometry.AddPathCommand(2, String(30 * EMU_IN_MM), "0");
		const points = [0, 0.25, 0.5, 0.75, 1].map((part) => ({x : String((30 + 5 * part) * EMU_IN_MM), y : String(40 * part * EMU_IN_MM)}));
		geometry.pathLst[0].nurbsTo(points, [1, 1, 1, 1, 1], [0, 0, 0, 0, 0, 1, 1, 1, 1, 1], 4);
		curved.spPr.setGeometry(geometry);
		curved.recalculate();
		assert.ok(GetExtent(Draw(curved).context.canvas).t / 10 < 30 - 12, "The corner next to the curve is pointed");
		CheckTexture(assert, curved, "Curve of the fourth degree");

		["hexagon", "star5", "triangle", "rect", "heart", "cloud", "moon"].forEach(function (type)
		{
			[0, Math.PI / 6].forEach((rot) => CheckTexture(assert, CreateOutlined(type, 4, {isNoFill : true, rot : rot}), type + ", turned " + Math.round(rot * 180 / Math.PI)));
		});
	});

	QUnit.test("A thick outline does not change the way of an animation", function (assert)
	{
		const LEFT = 8;
		const effects = {"Fly In" : AscFormat.ENTRANCE_FLY_IN_FROM, "Wipe" : AscFormat.ENTRANCE_WIPE_FROM};
		for (const name in effects)
		{
			["ellipse", "roundRect", "hexagon"].forEach(function (type)
			{
				const [thin, thick] = [0, 4].map(function (width)
				{
					const animation = CreateAnimation(CreateOutlined(type, width), AscFormat.PRESET_CLASS_ENTR, effects[name], LEFT);
					const blue = GetBlue(animation.getPage(250));
					animation.stop();
					return blue;
				});
				CheckClose(assert, thick.x + thick.w / 2, thin.x + thin.w / 2 + (name === "Fly In" ? 2 : 0), 0.6, name + ", " + type + ", right side");
			});
		}
	});

	QUnit.test("Arrow heads and pointed corners are not cut off in an animation", function (assert)
	{
		const shadows = {"no shadow" : null, "hard shadow" : CreateShadow({values : {blurRad : 0}}), "soft shadow" : CreateShadow()};
		for (const name in shadows)
		{
			CheckTexture(assert, CreateArrow(4, shadows[name]), "Arrow, " + name);
			CheckTexture(assert, CreateOutlined("triangle", 4, {isNoFill : true, size : [70, 8], shadow : shadows[name]}), "Flat triangle, " + name);
		}
	});

	QUnit.test("The shadows in a group are not cut off in an animation", function (assert)
	{
		function Group(drawings, rot, flipH)
		{
			const group = new AscFormat.CGroupShape();
			group.setBDeleted(false);
			group.setSpPr(new AscFormat.CSpPr());
			group.spPr.setParent(group);
			const xfrm = new AscFormat.CXfrm();
			group.spPr.setXfrm(xfrm);
			xfrm.setParent(group.spPr);
			["setOffX", "setChOffX"].forEach((name) => xfrm[name](30));
			["setOffY", "setChOffY"].forEach((name) => xfrm[name](20));
			["setExtX", "setChExtX"].forEach((name) => xfrm[name](70));
			["setExtY", "setChExtY"].forEach((name) => xfrm[name](50));
			xfrm.setRot(rot);
			xfrm.setFlipH(flipH);
			drawings.forEach(function (drawing, index)
			{
				drawing.deleteDrawingBase();
				group.addToSpTree(index, drawing);
				drawing.setGroup(group);
			});
			return group;
		}
		function Create(blur, rot, flipH, isNested)
		{
			const inner = CreateShape(null);
			inner.spPr.xfrm.setOffX(40);
			inner.spPr.xfrm.setOffY(30);
			const shape = CreateShape(CreateShadow({values : {blurRad : blur * EMU_IN_MM, dist : 20 * EMU_IN_MM}}));
			const group = isNested ? Group([Group([shape, inner], 0, false)], rot, flipH) : Group([shape, inner], rot, flipH);
			CreateSlideWith(group);
			group.recalculate();
			return group;
		}
		[0, BLUR].forEach(function (blur)
		{
			CheckTexture(assert, Create(blur, 0, false), "Blur " + blur);
			CheckTexture(assert, Create(blur, Math.PI / 4, true), "Blur " + blur + ", turned and mirrored");
			CheckTexture(assert, Create(blur, 0, false, true), "Blur " + blur + ", group in a group");
		});

		const arrow = CreateArrow(3, CreateShadow());
		const group = Group([arrow, CreateShape(null)], 0, false);
		CreateSlideWith(group);
		group.recalculate();
		CheckTexture(assert, group, "Arrow in a group");
	});

	QUnit.test("A half transparent picture and its shadow do not get darker in an animation", function (assert)
	{
		LoadPicture("semi.png", null, null, "rgba(255, 0, 0, 0.5)");
		const shadow = CreateShadow({values : {dist : 70 * EMU_IN_MM, blurRad : 0}});
		const animation = CreateAnimation(CreatePicture("semi.png", shadow), AscFormat.PRESET_CLASS_EMPH, AscFormat.EMPHASIS_GROW_SHRINK);
		const page = animation.getPage(0);
		const getPixel = (x) => Array.from(page.data.slice((MIDDLE * 4 * page.width + x * 4) * 4, (MIDDLE * 4 * page.width + x * 4) * 4 + 3));
		getPixel(SHAPE.x + 10).forEach((value, index) => CheckClose(assert, value, [255, 127, 127][index], 2, "Picture, channel " + index));
		getPixel(SHAPE.x + 10 + 70).forEach((value, index) => CheckClose(assert, value, 127, 2, "Shadow, channel " + index));
		animation.stop();
	});

	QUnit.test("A Morph transition begins where the animations of the shape and its shadow ended", function (assert)
	{
		const animations = {
			"Motion path" : [AscFormat.PRESET_CLASS_PATH, AscFormat.MOTION_RIGHT],
			"Grow/Shrink" : [AscFormat.PRESET_CLASS_EMPH, AscFormat.EMPHASIS_GROW_SHRINK]
		};
		for (const name in animations)
		{
			const animation = CreateAnimation(CreateShape(CreateShadow()), ...animations[name]);
			const last = animation.getPage(100000);
			animation.stop();
			const next = CreateSlideWith(CreateShape(CreateShadow()));
			const morph = MorphSlides(animation.slide, next, animation.width, animation.height);
			CheckSame(assert, morph(0.0001), last, name + ", at the start");
			const still = CreateAnimation(CreateShape(CreateShadow()), AscFormat.PRESET_CLASS_EMPH, AscFormat.EMPHASIS_SPIN);
			CheckSame(assert, morph(0.9999), still.getPage(0), name + ", at the end");
			still.stop();
		}
	});

	QUnit.test("The shadow of a picture which does not rotate with the shape is not turned by a Morph transition", function (assert)
	{
		LoadPicture("half.png");
		function Create()
		{
			const picture = CreatePicture("half.png", CreateShadow({values : {dist : 60 * EMU_IN_MM, blurRad : 0}}));
			picture.blipFill.rotWithShape = false;
			picture.spPr.xfrm.setRot(Math.PI / 2);
			picture.recalculate();
			return picture;
		}
		// Only the shadow, which is to the right of the picture
		const getShadow = (page) => page.filter((value, index) => index % 4 === 0 && (index / 4) % 1500 > 850).map((value) => value < 128 ? 1 : 0);
		const expected = getShadow(DrawStill(Create()));
		const morph = CreateMorph(Create(), Create());
		[0.0001, 0.5].forEach(function (time)
		{
			const actual = getShadow(morph(time));
			const covered = expected.filter((value) => value).length;
			const different = expected.filter((value, index) => value !== actual[index]).length;
			assert.ok(covered && different < covered / 40, "Time " + time + ": " + different + " of " + covered + " pixels are different");
		});
	});

	QUnit.test("The blur keeps its width when the shape changes its size in a Morph transition", function (assert)
	{
		function Create(width)
		{
			const shape = CreateShape(CreateShadow());
			shape.spPr.xfrm.setExtX(width);
			shape.recalculate();
			return shape;
		}
		const expected = DrawStill(Create(33));
		const actual = CreateMorph(Create(60), Create(6))(0.5);
		const edge = SHAPE.x + 33 + DISTANCE;
		const getDarkness = (page, x) => 255 - page[(MIDDLE * 10 * 1500 + x * 10) * 4];
		[3, 6, 9, 12, 18].forEach(function (distance)
		{
			CheckClose(assert, getDarkness(actual, edge + distance), getDarkness(expected, edge + distance), 5, distance + " mm from the edge");
		});
	});

	QUnit.test("A shape with a shadow flies in from outside the slide to its own place", function (assert)
	{
		// It comes from the bottom, with the shadow above it
		const shape = CreateShape(CreateShadow({values : {dir : 270 * 60000}}));
		const animation = CreateAnimation(shape, AscFormat.PRESET_CLASS_ENTR, AscFormat.ENTRANCE_FLY_IN_FROM);
		assert.ok(animation.getPage(0).data.every((value) => value === 255), "Only the white slide at the start");
		const blue = GetBlue(animation.getPage(5000));
		CheckClose(assert, blue.x, SHAPE.x + SHAPE.w / 2, 0.3, "At the end, x");
		CheckClose(assert, blue.y, MIDDLE, 0.3, "At the end, y");
		animation.stop();
	});

	QUnit.test("Surfaces without a canvas get a hard edge", function (assert)
	{
		const shape = CreateShape(CreateShadow());
		const renderer = new AscCommon.CDocumentRenderer();
		renderer.BeginPage(150, 100);
		assert.strictEqual(shape.shdwSp.drawSoftShdw(renderer, shape.shdwSp.transform), false, "PDF");
		const start = renderer.Memory.pos;
		shape.shdwSp.draw(renderer);
		assert.ok(renderer.Memory.pos > start, "The hard shadow is written");
	});
});
