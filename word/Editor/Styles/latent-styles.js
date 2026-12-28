/*
 * SPDX-FileCopyrightText: 2026 Euro-Office contributors
 * SPDX-License-Identifier: AGPL-3.0-only
 */

"use strict";

(function(window)
{
	/**
	 * What a document says about the built-in styles that it does not contain (w:latentStyles)
	 * @constructor
	 */
	function LatentStyles()
	{
		this.Count             = 0;
		this.DefLocked         = false;
		this.DefQFormat        = false;
		this.DefSemiHidden     = false;
		this.DefUiPriority     = 99;
		this.DefUnhideWhenUsed = false;
		this.Exceptions        = [];
	}
	/**
	 * Values that an exception does not set are undefined, the defaults apply to them
	 * @returns {{Name: string, Locked: ?boolean, QFormat: ?boolean, SemiHidden: ?boolean, UiPriority: ?number, UnhideWhenUsed: ?boolean}}
	 */
	LatentStyles.prototype.AddException = function()
	{
		let exception = {
			Name           : "",
			Locked         : undefined,
			QFormat        : undefined,
			SemiHidden     : undefined,
			UiPriority     : undefined,
			UnhideWhenUsed : undefined
		};
		this.Exceptions.push(exception);
		return exception;
	};
	/**
	 * Mark the built-in styles that the document does not contain as the document wants them
	 * @param {Object.<string, CStyle>} styles
	 * @param {Object.<string, boolean>} documentStyles - ids of the styles that the document contains
	 */
	LatentStyles.prototype.ApplyTo = function(styles, documentStyles)
	{
		let exceptions = {};
		this.Exceptions.forEach(exception => exceptions[GetNameKey(exception.Name)] = exception);

		for (let styleId in styles)
		{
			let style = styles[styleId];
			// Unused built-in table styles are only left out of the file as long as they are unchanged,
			// and the gallery does not show table styles
			if (documentStyles[styleId] || style.IsTableStyle())
				continue;

			let exception = exceptions[GetNameKey(style.GetName())] || {};
			let qFormat   = GetFlag(exception.QFormat, this.DefQFormat);
			style.SetSemiHidden(GetFlag(exception.SemiHidden, this.DefSemiHidden));
			// The gallery also shows styles that are hidden until they are used. That is right for the headings,
			// but it must not add TOC Heading and the like, which it does not show otherwise.
			if (!qFormat || !style.GetSemiHidden())
				style.SetQFormat(qFormat);
			style.SetUnhideWhenUsed(GetFlag(exception.UnhideWhenUsed, this.DefUnhideWhenUsed));
		}
	};
	// Style names are compared like this when a document is opened
	function GetNameKey(name)
	{
		return name.toLowerCase().replace(/\s/g, "");
	}
	// Styles have null for a flag that is off, so that it is not written to the file
	function GetFlag(value, defaultValue)
	{
		return (undefined === value ? defaultValue : value) ? true : null;
	}
	//--------------------------------------------------------export----------------------------------------------------
	window['AscWord'] = window['AscWord'] || {};
	window['AscWord'].LatentStyles = LatentStyles;

})(window);
