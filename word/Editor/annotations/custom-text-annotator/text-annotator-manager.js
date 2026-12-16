/*
 * (c) Copyright Ascensio System SIA 2010-2025
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation. In accordance with
 * Section 7(a) of the GNU AGPL its Section 15 shall be amended to the effect
 * that Ascensio System SIA expressly excludes the warranty of non-infringement
 * of any third-party rights.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR  PURPOSE. For
 * details, see the GNU AGPL at: http://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA at 20A-6 Ernesta Birznieka-Upish
 * street, Riga, Latvia, EU, LV-1050.
 *
 * The  interactive user interfaces in modified source and object code versions
 * of the Program must display Appropriate Legal Notices, as required under
 * Section 5 of the GNU AGPL version 3.
 *
 * Pursuant to Section 7(b) of the License you must retain the original Product
 * logo when distributing the program. Pursuant to Section 7(e) we decline to
 * grant you any rights under trademark law for use of our trademarks.
 *
 * All the Product's GUI elements, including illustrations and icon sets, as
 * well as technical writing content are licensed under the terms of the
 * Creative Commons Attribution-ShareAlike 4.0 International. See the License
 * terms at http://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 */

"use strict";

(function(window)
{
	const EVENT_TIMEOUT = 400;
	
	/**
	 * Paragraphs in scope for annotations (Supported_Content): top-level body paragraphs and paragraphs
	 * in table cells at any depth. Headers, footers, footnotes, endnotes and shapes are excluded.
	 * A fresh Props object without OnlyMainDocument is used on purpose, so that the cached list of
	 * CDocument.GetAllParagraphs (AllParagraphsList) is neither read nor written. Paragraphs from
	 * headers/footers/notes are filtered out by their top document content.
	 * @param {AscWord.Document} logicDocument
	 * @returns {AscWord.Paragraph[]}
	 */
	function getSupportedParagraphs(logicDocument)
	{
		if (!logicDocument)
			return [];
		
		let all    = logicDocument.GetAllParagraphs({All : true, Shapes : false});
		let result = [];
		for (let i = 0; i < all.length; ++i)
		{
			let p = all[i];
			if (p && p.GetTopDocumentContent && p.GetTopDocumentContent() === logicDocument)
				result.push(p);
		}
		return result;
	}
	
	/**
	 * @param editor
	 * @constructor
	 */
	function TextAnnotatorEventManager(editor)
	{
		this.editor = editor;
		
		this.logicDocument = null;
		this.textAnnotator = null;
		
		this.sendPara       = {};
		this.sendTextLength = {}; // paraId -> length (in code points) of the last text sent to plugins
		this.waitPara       = {};
		
		this.curParagraph = null;
		this.curRanges    = null;
		
		this.plugins = {};
	}
	TextAnnotatorEventManager.prototype.init = function()
	{
		if (this.logicDocument && this.textAnnotator)
			return;
		
		this.logicDocument = this.editor.private_GetLogicDocument();
		this.textAnnotator = this.logicDocument ? this.logicDocument.GetCustomTextAnnotator() : null;
	};
	/**
	 * Queues all Supported_Content paragraphs, so that onParagraphText is sent for each of them
	 */
	TextAnnotatorEventManager.prototype.queueAllParagraphs = function()
	{
		if (!this.logicDocument || !this.textAnnotator)
			return;
		
		let paragraphs = getSupportedParagraphs(this.logicDocument);
		for (let i = 0; i < paragraphs.length; ++i)
		{
			this.textAnnotator.addParagraphToCheck(paragraphs[i]);
		}
	};
	/**
	 * Called when the editor switches from view mode to edit mode
	 */
	TextAnnotatorEventManager.prototype.onEditModeEnabled = function()
	{
		this.init();
		if (!this.hasPluginListeners())
			return;
		
		this.queueAllParagraphs();
	};
	/**
	 * @param {AscWord.Paragraph} paragraph
	 */
	TextAnnotatorEventManager.prototype.onChangeParagraph = function(paragraph)
	{
		this.init();
		if (!this.logicDocument)
			return;
		
		let paraId = paragraph.GetId();
		
		this.sendPara[paraId] = "" + this.logicDocument.GetRecalcId();
		
		// Не посылаем сразу сообщение, чтобы не посылать их на каждое действие при быстром наборе
		if (this.waitPara[paraId])
			clearTimeout(this.waitPara[paraId]);
		
		let _t = this;
		this.waitPara[paraId] = setTimeout(function(){
			_t.send(paragraph);
			_t.waitPara[paraId] = null;
		}, EVENT_TIMEOUT);
	};
	TextAnnotatorEventManager.prototype.send = function(paragraph)
	{
		if (!this.hasPluginListeners()
			|| !this.textAnnotator
			|| this.editor.isViewMode
			|| !this.editor.canEdit()
			|| !paragraph.IsUseInDocument())
			return;
		
		// Defence in depth: only Supported_Content (Requirement 18.3)
		try
		{
			if (!paragraph.GetTopDocumentContent || paragraph.GetTopDocumentContent() !== this.logicDocument)
				return;
		}
		catch (err)
		{
			return;
		}
		
		// Чтобы не было моргания при быстром изменении параграфа, мы не чистим метки сразу при изменении.
		// Поэтому, отправляем в плагин новые позиции меток, чтобы плагин сам решал обновить всю разметку или
		// просто удалить какие-то метки
		
		let obj = this.textAnnotator.getEventObject(paragraph);
		let paraId = paragraph.GetId();
		let recalcId = this.sendPara[paraId];
		
		let text = obj.text;
		this.sendTextLength[paraId] = obj.length;
		
		let objByGuid = {};
		for (let handlerId in obj.ranges)
		{
			let _ranges = obj.ranges[handlerId];
			
			let guid = this.getGuid(handlerId);
			if (!objByGuid[guid])
			{
				objByGuid[guid] = {
					"paragraphId" : paraId,
					"recalcId"    : recalcId,
					"text"        : text,
					"annotations" : []
				};
			}
			
			let handlerName = this.getHandlerName(handlerId);
			
			for (let rangeId in _ranges)
			{
				let start = _ranges[rangeId].start;
				let end   = _ranges[rangeId].end;
				
				if (undefined === start || undefined === end)
					continue;
				
				let range = {
					"id" : rangeId,
					"start" : start,
					"length" : end - start
				};
				if (handlerName)
					range["name"] = handlerName;
				
				objByGuid[guid]["annotations"].push(range);
			}
		}
		
		let excludeGuids = {};
		for (let guid in objByGuid)
		{
			let guids = {};
			guids[guid] = true;
			window.g_asc_plugins.onPluginEvent2("onParagraphText", objByGuid[guid], guids);
			
			excludeGuids[guid] = 1;
		}
		
		let _obj = {
			"paragraphId" : paraId,
			"recalcId"    : recalcId,
			"text"        : text
		};
		
		window.g_asc_plugins.onPluginEvent2("onParagraphText", _obj, null, false, false, excludeGuids);
	};
	TextAnnotatorEventManager.prototype.onResponse = function(obj)
	{
		this.init();
		
		if (!obj || !this.textAnnotator)
			return;
		
		let name = obj["name"];
		if (name)
		{
			if (this.plugins[obj["guid"]])
				this.plugins[obj["guid"]][name] = true;
			
			obj["guid"] += "AnnotationName:" + name;
		}
		
		switch (obj["type"])
		{
			case "highlightText":
			{
				let guid     = obj["guid"];
				let paraId   = obj["paragraphId"];
				let recalcId = obj["recalcId"];
				let ranges   = obj["ranges"];
				
				if (undefined === guid
					|| this.sendPara[paraId] !== "" + recalcId
					|| !ranges
					|| !Array.isArray(ranges))
					return;
				
				let paragraph = AscCommon.g_oTableId.GetById(paraId);
				if (!paragraph || !(paragraph instanceof AscWord.Paragraph) || !paragraph.IsUseInDocument())
					return;
				
				let textLength = this.sendTextLength[paraId];
				if ("number" !== typeof textLength)
					return;
				
				let _ranges = [];
				for (let i = 0; i < ranges.length; ++i)
				{
					let _r = this.parseHighlightTextRange(ranges[i]);
					if (_r && _r.start + _r.length <= textLength)
						_ranges.push(_r);
				}
				
				this.textAnnotator.highlightTextResponse(guid, paraId, _ranges);
				break;
			}
		}
	};
	/**
	 * Also copies the optional Range_Style / Range_Data fields, validated by AscWord.CustomAnnotationStyle
	 * (design 2.2). Invalid or missing optional values become null; they never make the range invalid.
	 * @returns {?{start: number, length: number, id: string, color: ?{r,g,b}, darkColor: ?{r,g,b},
	 * style: ?string, data: ?{message: string, kind: string, suggestions: string[]}}} null when the range is
	 * malformed: missing fields, or start/length that are not non-negative integers
	 */
	TextAnnotatorEventManager.prototype.parseHighlightTextRange = function(obj)
	{
		if (!obj || undefined === obj["start"] || undefined === obj["length"] || undefined === obj["id"])
			return null;
		
		let start  = obj["start"];
		let length = obj["length"];
		if (!Number.isInteger(start) || !Number.isInteger(length) || start < 0 || length < 0)
			return null;
		
		let styleApi = AscWord.CustomAnnotationStyle;
		let info     = styleApi ? styleApi.parseRangeInfo(obj) : null;
		
		return {
			start     : start,
			length    : length,
			id        : obj["id"],
			color     : info ? info.color : null,
			darkColor : info ? info.darkColor : null,
			style     : info ? info.style : null,
			data      : info ? info.data : null
		};
	};
	/**
	 * @returns {boolean} true if the range was found and selected
	 */
	TextAnnotatorEventManager.prototype.selectRange = function(obj)
	{
		this.init();
		if (!obj || !obj["paragraphId"] || !obj["guid"] || !obj["rangeId"] || !this.textAnnotator)
			return false;
		
		let handlerId = this.getHandlerId(obj);
		return !!this.textAnnotator.getMarks().selectRange(obj["paragraphId"], handlerId, obj["rangeId"]);
	};
	/**
	 * @returns {boolean} true if something was removed
	 */
	TextAnnotatorEventManager.prototype.removeRange = function(obj)
	{
		this.init();
		if (!obj || !obj["paragraphId"] || !obj["guid"] || (!obj["rangeId"] && true !== obj["all"]) || !this.textAnnotator)
			return false;
		
		let handlerId = this.getHandlerId(obj);
		
		if (true === obj["all"])
			return !!this.textAnnotator.getMarks().removeAllRanges(obj["paragraphId"], handlerId);
		
		return !!this.textAnnotator.getMarks().removeRange(obj["paragraphId"], handlerId, obj["rangeId"]);
	};
	TextAnnotatorEventManager.prototype.onCurrentRanges = function(paragraph, ranges)
	{
		let prevRanges = this.curRanges || {};
		let prevPara   = this.curParagraph;
		
		let currPara   = paragraph;
		let currRanges = ranges || {};
		
		let changePara = currPara !== prevPara;
		
		for (let handlerId in prevRanges)
		{
			let noHandler = !currRanges[handlerId];
			for (let rangeId in prevRanges[handlerId])
			{
				if (changePara || noHandler || !currRanges[handlerId][rangeId])
				{
					if (!prevPara)
						continue;
					
					let obj = {
						"paragraphId" : prevPara.GetId(),
						"rangeId"     : rangeId
					};
					this.addNameFromHandlerId(handlerId, obj);
					let guids = {}; guids[this.getGuid(handlerId)] = true;
					window.g_asc_plugins.onPluginEvent2("onBlurAnnotation", obj, guids);
				}
			}
		}
		
		for (let handlerId in currRanges)
		{
			if (!currPara)
				break;
			
			let noHandler = !prevRanges[handlerId];
			for (let rangeId in currRanges[handlerId])
			{
				if (changePara || noHandler || !prevRanges[handlerId][rangeId])
				{
					let obj = {
						"paragraphId" : currPara.GetId(),
						"rangeId"     : rangeId
					};
					this.addNameFromHandlerId(handlerId, obj);
					let guids = {}; guids[this.getGuid(handlerId)] = true;
					window.g_asc_plugins.onPluginEvent2("onFocusAnnotation", obj, guids);
				}
			}
		}
		
		this.curParagraph = currPara;
		this.curRanges    = currRanges;
	};
	TextAnnotatorEventManager.prototype.onClick = function(paragraph, ranges)
	{
		let paraId = paragraph.GetId();
		for (let handlerId in ranges)
		{
			let _ranges = [];
			let obj = {
				"paragraphId" : paraId,
				"ranges"      : _ranges
			};
			this.addNameFromHandlerId(handlerId, obj);
			for (let rangeId in ranges[handlerId])
			{
				_ranges.push(rangeId);
			}
			let guids = {}; guids[this.getGuid(handlerId)] = true;
			window.g_asc_plugins.onPluginEvent2("onClickAnnotation", obj, guids);
		}
	};
	TextAnnotatorEventManager.prototype.getHandlerId = function(obj)
	{
		return (obj["name"] ? obj["guid"] + "AnnotationName:" + obj["name"] : obj["guid"]);
	};
	TextAnnotatorEventManager.prototype.addNameFromHandlerId = function(handlerId, obj)
	{
		let name = this.getHandlerName(handlerId);
		if (name)
			obj["name"] = name;
	};
	TextAnnotatorEventManager.prototype.getHandlerName = function(handlerId)
	{
		let pos = handlerId.indexOf("AnnotationName:");
		if (-1 !== pos)
			return handlerId.substr(pos + 15);
		
		return null;
	};
	TextAnnotatorEventManager.prototype.getGuid = function(handlerId)
	{
		let pos = handlerId.indexOf("AnnotationName:");
		if (-1 !== pos)
			return handlerId.substr(0, pos);
		else
			return handlerId;
	};
	TextAnnotatorEventManager.prototype.addPluginListener = function(guid)
	{
		this.init();
		
		this.plugins[guid] = {};
		
		// All Supported_Content paragraphs go through the normal debounced pipeline (empty ones included)
		this.queueAllParagraphs();
	};
	TextAnnotatorEventManager.prototype.removePluginListener = function(guid)
	{
		this.init();
		
		delete this.plugins[guid];
		
		if (!this.textAnnotator)
			return;
		
		// Removes every handler with id === guid or guid + "AnnotationName:*" (keys are collected before
		// removing) and redraws each affected paragraph
		this.textAnnotator.getMarks().removeAllMarksByGuid(guid);
	};
	TextAnnotatorEventManager.prototype.hasPluginListeners = function()
	{
		for (let guid in this.plugins)
		{
			return true;
		}
		
		return false;
	};
	TextAnnotatorEventManager.prototype.getRecalcId = function(paraId)
	{
		return this.sendPara[paraId];
	};
	
	//-------------------------------------------------------------export-----------------------------------------------
	AscCommon.TextAnnotatorEventManager = TextAnnotatorEventManager;
})(window);
