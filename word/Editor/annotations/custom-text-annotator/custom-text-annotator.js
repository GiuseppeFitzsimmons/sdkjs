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
	const MAX_ACTION_TIME = 20;
	const HOVER_POPUP_DELAY = 500;
	
	/**
	 * CustomTextAnnotator manages external text annotation workflows for document paragraphs.
	 *
	 * This class handles the process of sending paragraph text to external applications/plugins
	 * for analysis and receives back highlight positions that can be rendered and made interactive.
	 * It maintains state for paragraphs at different stages of the annotation pipeline.
	 
	 * @param {AscWord.Document} logicDocument
	 * @constructor
	 */
	function CustomTextAnnotator(logicDocument)
	{
		this.logicDocument = logicDocument;
		
		this.waitingParagraphs  = {};
		this.paragraphs         = {};
		this.checkingParagraphs = {};
		
		this.eventManager = this.logicDocument.GetApi().getTextAnnotatorEventManager();
		this.marks        = new AscWord.CustomMarks(logicDocument);
		
		this.textGetter = new TextGetter(this.marks);
		this.markSetter = new MarkSetter(this.marks);
		
		// Suggestion_Box state (Phase 3). At most one pending hover timer.
		this.popupShown     = false; // asc_onShowAnnotationPopup was sent and no hide followed
		this.popupCursorKey = null;  // cursor position when the popup was shown; a change hides the popup
		this.hoverTimer     = null;
		this.hoverKey       = null;  // paraId + handlerId + rangeId of the range the hover timer is for
		this.hoverSeen      = false; // a paragraph reported a range with data during the current mouse move
	}
	
	CustomTextAnnotator.prototype.getMarks = function()
	{
		return this.marks;
	};
	CustomTextAnnotator.prototype.isActive = function()
	{
		return true;
	};
	CustomTextAnnotator.prototype.addParagraphToCheck = function(para)
	{
		this.checkingParagraphs[para.GetId()] = para;
	};
	CustomTextAnnotator.prototype.hasPluginListeners = function()
	{
		return !!(this.eventManager && this.eventManager.hasPluginListeners && this.eventManager.hasPluginListeners());
	};
	/**
	 * Queues the paragraph only if it is Supported_Content (its top document content is the main document)
	 * @param {AscWord.Paragraph} para
	 */
	CustomTextAnnotator.prototype.queueSupportedParagraph = function(para)
	{
		if (para && para.GetId && para.GetTopDocumentContent && para.GetTopDocumentContent() === this.logicDocument)
			this.addParagraphToCheck(para);
	};
	/**
	 * Paragraph split, join (Concat / ConcatBefore): all ranges of every paragraph involved are discarded
	 * (design 1.9, deliberate deviation from Requirement 5.7) and the paragraphs that stay in the document
	 * are queued for a new onParagraphText. Not a history action. Never throws.
	 * @param {AscWord.Paragraph[]} clearParagraphs paragraphs whose ranges are discarded
	 * @param {AscWord.Paragraph[]} queueParagraphs paragraphs queued for a new onParagraphText
	 */
	CustomTextAnnotator.prototype.onParagraphsRestructured = function(clearParagraphs, queueParagraphs)
	{
		this.onDocumentEdit();
		
		try
		{
			for (let i = 0; i < clearParagraphs.length; ++i)
			{
				let para = clearParagraphs[i];
				if (para && para.GetId && this.marks.removeParagraph(para.GetId()))
					AscWord.CustomMarks.safeReDraw(para);
			}
			
			if (!this.hasPluginListeners())
				return;
			
			for (let i = 0; i < queueParagraphs.length; ++i)
			{
				this.queueSupportedParagraph(queueParagraphs[i]);
			}
		}
		catch (err)
		{
		}
	};
	/**
	 * Paragraph removed from the document: its ranges are discarded (Requirement 1.5). Never throws.
	 * @param {AscWord.Paragraph} paragraph
	 */
	CustomTextAnnotator.prototype.onDetachParagraph = function(paragraph)
	{
		try
		{
			if (paragraph && paragraph.GetId)
				this.marks.removeParagraph(paragraph.GetId());
		}
		catch (err)
		{
		}
	};
	/**
	 * Paragraph (re)added to the document, for example by undo/redo or a co-editor's change: queue it for
	 * a new onParagraphText. Only when a plugin listens, so that document loading is unaffected. Never throws.
	 * @param {AscWord.Paragraph} paragraph
	 */
	CustomTextAnnotator.prototype.onAttachParagraph = function(paragraph)
	{
		try
		{
			if (this.hasPluginListeners())
				this.queueSupportedParagraph(paragraph);
		}
		catch (err)
		{
		}
	};
	CustomTextAnnotator.prototype.continueProcessing = function()
	{
		if (!this.isActive())
			return;
		
		let startTime = performance.now();
		while (true)
		{
			if (performance.now() - startTime > MAX_ACTION_TIME)
				break;
			
			let paragraph = this.popNextParagraph();
			if (!paragraph)
				break;
			
			this.handleParagraph(paragraph);
		}
	};
	CustomTextAnnotator.prototype.onCurrentParagraph = function(paragraph)
	{
		this.eventManager.onCurrentRanges(paragraph, this.getCurrentRanges(paragraph));
		
		// Selection change: hide the Suggestion_Box when the cursor or selection moved since it was shown
		if (this.popupShown)
		{
			try
			{
				if (this.getCursorKey() !== this.popupCursorKey)
					this.hidePopup();
			}
			catch (err)
			{
			}
		}
	};
	CustomTextAnnotator.prototype.onClick = function(x, y, page, e)
	{
		if (!e || AscCommon.g_mouse_button_left !== e.Button)
			return;
		
		let anchorPos = null;
		let drawingObjects = this.logicDocument.GetDrawingObjects();
		if (-1 !== drawingObjects.IsInDrawingObject(x, y, page, this.logicDocument))
		{
			let paragraph = drawingObjects.getParagraphByXY(x, y, page);
			if (paragraph)
			{
				let transform = paragraph.Get_ParentTextTransform();
				if (transform)
				{
					let inverted = transform.CreateDublicate().Invert();
					let _x = inverted.TransformPointX(x, y);
					let _y = inverted.TransformPointY(x, y);
					x = _x;
					y = _y;
				}
				anchorPos = paragraph.Get_NearestPos(0, x, y, false);
			}
		}
		else
		{
			anchorPos = this.logicDocument.Get_NearestPos(page, x, y);
		}
		
		if (!anchorPos || !anchorPos.Paragraph || !anchorPos.ContentPos)
			return;
		
		let paragraph = anchorPos.Paragraph;
		let ranges    = this.getRangesByParaContentPos(paragraph, anchorPos.ContentPos);
		this.eventManager.onClick(paragraph, ranges);
		
		// Suggestion_Box (Requirement 12.1): only for ranges that carry Range_Data (Requirement 13.6)
		try
		{
			let target = this.canShowPopup() ? this.findRangeWithData(paragraph, ranges) : null;
			if (!target)
				return;
			
			// Mark the hover state for this range, so that a pending or later hover timer does not show it again
			this.cancelHoverTimer();
			this.hoverKey = target.key;
			
			// Shown after the mouse up handling has finished (cursor and selection are final by then, which is
			// the baseline for hiding on selection change) and after the browser's click event for this mouse up
			let _t = this;
			setTimeout(function()
			{
				try
				{
					_t.showPopupForRange(paragraph, target.handlerId, target.rangeId);
				}
				catch (err)
				{
				}
			}, 0);
		}
		catch (err)
		{
		}
	};
	//------------------------------------------------------------------------------------------------------------------
	// Suggestion_Box (Phase 3)
	//------------------------------------------------------------------------------------------------------------------
	/**
	 * @returns {boolean} false in view mode or when the document cannot be edited
	 */
	CustomTextAnnotator.prototype.canShowPopup = function()
	{
		let api = this.logicDocument.GetApi();
		return !!(api && !api.isViewMode && (!api.canEdit || api.canEdit()));
	};
	/**
	 * Picks, among the ranges returned by getRangesByParaContentPos, the range with Range_Data that starts first
	 * @returns {?{handlerId: string, rangeId: string, key: string}}
	 */
	CustomTextAnnotator.prototype.findRangeWithData = function(paragraph, ranges)
	{
		if (!paragraph || !ranges)
			return null;
		
		let paraId = paragraph.GetId();
		let result = null;
		let resultPos = null;
		for (let handlerId in ranges)
		{
			for (let rangeId in ranges[handlerId])
			{
				let info = this.marks.getRangeInfo(paraId, handlerId, rangeId);
				if (!info || !info.data)
					continue;
				
				let startMark = ranges[handlerId][rangeId];
				let startPos  = startMark && startMark.getParaPos ? startMark.getParaPos() : null;
				if (!startPos)
					continue;
				
				if (!result || startPos.Compare(resultPos) < 0)
				{
					result    = {handlerId : handlerId, rangeId : rangeId, key : getRangeKey(paraId, handlerId, rangeId)};
					resultPos = startPos;
				}
			}
		}
		return result;
	};
	/**
	 * Current text of a range, in the same units and the same text extraction as onParagraphText: the paragraph text
	 * from TextGetter, sliced by code points between the range's start and end offsets.
	 * @returns {?string} null when the range does not exist
	 */
	CustomTextAnnotator.prototype.getRangeText = function(paraId, handlerId, rangeId)
	{
		let paragraph = AscCommon.g_oTableId.GetById(paraId);
		if (!paragraph || !(paragraph instanceof AscWord.Paragraph) || !this.marks.getRangeInfo(paraId, handlerId, rangeId))
			return null;
		
		let obj   = this.getEventObject(paragraph);
		let range = obj.ranges[handlerId] ? obj.ranges[handlerId][rangeId] : null;
		if (!range || undefined === range.start || undefined === range.end || range.end < range.start)
			return null;
		
		// TextGetter appends exactly one code point per counted element, so Array.from splits it back per element
		return Array.from(obj.text).slice(range.start, range.end).join("");
	};
	/**
	 * Sends asc_onShowAnnotationPopup(info, x, y) for the range, with x, y the screen position below the range end
	 * @returns {boolean}
	 */
	CustomTextAnnotator.prototype.showPopupForRange = function(paragraph, handlerId, rangeId)
	{
		if (!paragraph || !this.canShowPopup() || !paragraph.IsUseInDocument() || !paragraph.IsRecalculated())
			return false;
		
		let paraId = paragraph.GetId();
		let info   = this.marks.getRangeInfo(paraId, handlerId, rangeId);
		let entry  = this.marks._getRangeEntry(paraId, handlerId, rangeId);
		if (!info || !info.data || !entry || !entry.end)
			return false;
		
		let rangeText = this.getRangeText(paraId, handlerId, rangeId);
		if (null === rangeText)
			return false;
		
		let endPos = entry.end.getParaPos();
		if (!endPos || endPos.GetDepth() < 0)
			return false;
		
		// Saves and restores the paragraph cursor
		let xy = paragraph.Get_XYByContentPos(endPos);
		let drawingDocument = this.logicDocument.GetDrawingDocument();
		if (!xy || !drawingDocument)
			return false;
		
		let coords = drawingDocument.ConvertCoordsToCursorWR(xy.X, xy.Y + xy.Height, xy.PageNum, xy.Transform);
		if (!coords)
			return false;
		
		let obj = {
			"guid"        : this.eventManager.getGuid(handlerId),
			"name"        : this.eventManager.getHandlerName(handlerId),
			"paragraphId" : paraId,
			"rangeId"     : rangeId,
			"data"        : info.data,
			"rangeText"   : rangeText
		};
		
		this.popupShown     = true;
		this.popupCursorKey = this.getCursorKey();
		this.logicDocument.GetApi().sendEvent("asc_onShowAnnotationPopup", obj, coords.X, coords.Y);
		return true;
	};
	/**
	 * Sends asc_onHideAnnotationPopup() if a popup could be open
	 * @param {boolean} [force=false] send even if no show was sent
	 */
	CustomTextAnnotator.prototype.hidePopup = function(force)
	{
		if (!this.popupShown && !force)
			return;
		
		this.popupShown     = false;
		this.popupCursorKey = null;
		
		let api = this.logicDocument.GetApi();
		if (api)
			api.sendEvent("asc_onHideAnnotationPopup");
	};
	/**
	 * Called by CustomMarks on every run edit (typing, deleting, undo/redo, co-editing changes) and on paragraph
	 * split/join. Cheap when no popup is open and no hover timer is pending. Never throws.
	 */
	CustomTextAnnotator.prototype.onDocumentEdit = function()
	{
		try
		{
			if (this.hoverTimer || this.hoverKey)
				this.cancelHoverTimer();
			
			if (this.popupShown)
				this.hidePopup();
		}
		catch (err)
		{
		}
	};
	CustomTextAnnotator.prototype.cancelHoverTimer = function()
	{
		if (this.hoverTimer)
			clearTimeout(this.hoverTimer);
		
		this.hoverTimer = null;
		this.hoverKey   = null;
	};
	/**
	 * Called from CDocument.UpdateCursorType before the mouse move is dispatched to the content
	 */
	CustomTextAnnotator.prototype.onHoverStart = function()
	{
		this.hoverSeen = false;
	};
	/**
	 * Called from CDocument.UpdateCursorType after the mouse move: the pointer is over no range with data, so the
	 * pending hover timer is cancelled
	 */
	CustomTextAnnotator.prototype.onHoverEnd = function()
	{
		if (!this.hoverSeen && (this.hoverTimer || this.hoverKey))
			this.cancelHoverTimer();
	};
	/**
	 * Called from Paragraph.UpdateCursorType. Starts a 500 ms timer when the pointer enters a range with Range_Data
	 * (Requirement 12.2). Only does a lookup when the paragraph has ranges. Never throws.
	 * @param {AscWord.Paragraph} paragraph
	 * @param {?AscWord.CParagraphContentPos} contentPos null when the pointer is not over text
	 */
	CustomTextAnnotator.prototype.onHoverParagraph = function(paragraph, contentPos)
	{
		try
		{
			if (!contentPos || !paragraph || !this.marks.paragraphs[paragraph.GetId()])
				return;
			
			if (AscCommon.global_mouseEvent && AscCommon.global_mouseEvent.IsPressed)
				return;
			
			if (!this.canShowPopup())
				return;
			
			let target = this.findRangeWithData(paragraph, this.getRangesByParaContentPos(paragraph, contentPos));
			if (!target)
				return;
			
			this.hoverSeen = true;
			
			// Same range as before: the timer is pending, or it already fired / the popup was shown by a click
			if (target.key === this.hoverKey)
				return;
			
			this.cancelHoverTimer();
			this.hoverKey = target.key;
			
			let _t = this;
			this.hoverTimer = setTimeout(function()
			{
				_t.hoverTimer = null;
				try
				{
					_t.showPopupForRange(paragraph, target.handlerId, target.rangeId);
				}
				catch (err)
				{
				}
			}, HOVER_POPUP_DELAY);
		}
		catch (err)
		{
		}
	};
	/**
	 * Identifies the cursor and selection state; a change means the selection changed
	 * @returns {string}
	 */
	CustomTextAnnotator.prototype.getCursorKey = function()
	{
		let logicDocument = this.logicDocument;
		let paragraph     = logicDocument.GetCurrentParagraph ? logicDocument.GetCurrentParagraph() : null;
		if (!paragraph || !paragraph.GetParaContentPos || !paragraph.GetId)
			return "";
		
		let pos = paragraph.GetParaContentPos(false, false);
		let key = paragraph.GetId() + ":" + (pos ? pos.Data.slice(0, pos.Depth).join(",") : "");
		if (logicDocument.IsSelectionUse() && !logicDocument.IsSelectionEmpty())
			key += ":S";
		
		return key;
	};
	/**
	 * Replaces the current text of a range with the given text. Must run inside a started action (one history
	 * point). The inserted text goes into the run that holds the first replaced character, at that character's
	 * position, so it keeps that character's formatting (Requirement 13.2). An empty text only deletes.
	 * Reuses Paragraph.private_ReplaceSubstring (the ReplaceCurrentWord path): select [start, end), Remove with
	 * content correction off (so the run stays), then AddText into the run.
	 * @returns {boolean}
	 */
	CustomTextAnnotator.prototype.replaceRangeText = function(paraId, handlerId, rangeId, text)
	{
		let paragraph = AscCommon.g_oTableId.GetById(paraId);
		let entry     = this.marks._getRangeEntry(paraId, handlerId, rangeId);
		if (!paragraph || !(paragraph instanceof AscWord.Paragraph) || !entry || !entry.start || !entry.end)
			return false;
		
		let endPos = entry.end.getParaPos();
		let first  = this.getFirstRangeElement(paragraph, entry.start, entry.end);
		if (!first || !endPos || endPos.GetDepth() < 0)
			return false;
		
		let startPos = paragraph.GetPosByElement(first.run);
		if (!startPos)
			return false;
		startPos.Update(first.pos, startPos.GetDepth() + 1);
		
		let cmp = startPos.Compare(endPos);
		if (cmp > 0)
			return false;
		
		// Empty range: nothing to remove (an empty selection would make Remove delete the next character)
		if (0 === cmp)
		{
			if (text)
				first.run.AddText(text, first.pos);
			return true;
		}
		
		return !!paragraph.private_ReplaceSubstring(text, startPos, endPos);
	};
	/**
	 * Run and in-run position of the first counted element (text, space, tab, break; the elements TextGetter and
	 * MarkSetter count) at or after the start mark and before the end mark. A start mark at the end of a run is
	 * thereby moved to the next run, which holds the first replaced character. Falls back to the start mark's own
	 * position when the range holds no counted element.
	 * @returns {?{run: AscWord.CRun, pos: number}}
	 */
	CustomTextAnnotator.prototype.getFirstRangeElement = function(paragraph, startMark, endMark)
	{
		let startRun = startMark.getRun();
		let endRun   = endMark.getRun();
		if (!startRun || !endRun)
			return null;
		
		let fallback = {run : startRun, pos : startMark.getPos()};
		let result   = null;
		let started  = false;
		
		let visitor = new AscWord.DocumentVisitor();
		visitor.run = function(run)
		{
			if (!started && run !== startRun)
				return true;
			
			let from = started ? 0 : startMark.getPos();
			let to   = run === endRun ? endMark.getPos() : run.GetElementsCount();
			started  = true;
			
			for (let pos = from; pos < to; ++pos)
			{
				let item = run.GetElement(pos);
				if (item && (item.IsText() || item.IsSpace() || item.IsTab() || item.IsBreak()))
				{
					result = {run : run, pos : pos};
					this.stop();
					return true;
				}
			}
			
			if (run === endRun)
				this.stop();
			
			return true;
		};
		paragraph.visit(visitor);
		
		if (result && result.run instanceof AscWord.CRun)
			return result;
		
		return fallback.run instanceof AscWord.CRun ? fallback : null;
	};
	function getRangeKey(paraId, handlerId, rangeId)
	{
		return paraId + "\u0001" + handlerId + "\u0001" + rangeId;
	}
	////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	// Private area
	////////////////////////////////////////////////////////////////////////////////////////////////////////////////////
	CustomTextAnnotator.prototype.popNextParagraph = function()
	{
		for (let paraId in this.checkingParagraphs)
		{
			let paragraph = this.checkingParagraphs[paraId];
			delete this.checkingParagraphs[paraId];
			
			if (!paragraph.IsUseInDocument())
				continue;
			
			return paragraph;
		}
		
		return null;
	};
	CustomTextAnnotator.prototype.handleParagraph = function(paragraph)
	{
		this.eventManager.onChangeParagraph(paragraph);
	};
	CustomTextAnnotator.prototype.getEventObject = function(paragraph)
	{
		this.textGetter.check(paragraph);
		return {
			text   : this.textGetter.text,
			// number of code points (run elements) in the text; text.length counts UTF-16 units
			length : this.textGetter.pos,
			ranges : this.textGetter.ranges
		};
	};
	CustomTextAnnotator.prototype.highlightTextResponse = function(handlerId, paraId, ranges)
	{
		let paragraph = AscCommon.g_oTableId.GetById(paraId);
		if (!paragraph || !paragraph.IsUseInDocument())
			return;
		
		ranges.sort(function(a, b){
			return a.start - b.start;
		});
		this.markSetter.placeMarks(paragraph, ranges, handlerId);
		
		let _ranges = [];
		ranges.forEach(function(r) {
			_ranges.push([r.start, r.length, r.id]);
		});
		//console.log(`Response from handlerId=${handlerId} ParaId=${paraId}; Ranges=${_ranges}`);
		
		// TODO: Надо проверить ситуацию, когда меток не было, и они не появились
		paragraph.ReDraw();
	};
	CustomTextAnnotator.prototype.getCurrentRanges = function(paragraph)
	{
		if (!paragraph)
			return {};
		
		let paraPos = paragraph.GetParaContentPos(false, false);
		return this.getRangesByParaContentPos(paragraph, paraPos);
	};
	CustomTextAnnotator.prototype.getRangesByParaContentPos = function(paragraph, paraPos)
	{
		if (!paraPos || !paragraph)
			return {};
		
		let marks = this.marks.getMarksByPos(paragraph, paraPos);
		let ranges = {};
		for (let i = 0; i < marks.length; ++i)
		{
			let mark      = marks[i];
			let handlerId = mark.getHandlerId();
			let rangeId   = mark.getRangeId();
			if (!ranges[handlerId])
				ranges[handlerId] = {};
			
			if (!ranges[handlerId][rangeId])
				ranges[handlerId][rangeId] = mark;
		}
		return ranges;
	};
	/**
	 * @param customMarks {AscWord.CustomMarks}
	 * @constructor
	 */
	function TextGetter(customMarks)
	{
		AscWord.DocumentVisitor.call(this);
		this.marks  = customMarks;
		this.text   = "";
		this.pos    = 0;
		this.ranges = {};
	}
	TextGetter.prototype = Object.create(AscWord.DocumentVisitor.prototype);
	TextGetter.prototype.constructor = TextGetter;
	TextGetter.prototype.check = function(paragraph)
	{
		this.pos    = 0
		this.text   = "";
		this.ranges = {};
		this.traverseParagraph(paragraph);
	};
	TextGetter.prototype.run = function(run)
	{
		this.handleMarks(run);
		for (let pos = 0, len = run.GetElementsCount(); pos < len; ++pos)
		{
			let item = run.GetElement(pos);
			if (item.IsSpace() || (item.IsText() && item.IsNBSP()))
				this.text += String.fromCodePoint(0x20);
			else if (item.IsText())
				this.text += String.fromCodePoint(item.GetCodePoint());
			else if (item.IsTab())
				this.text += String.fromCodePoint(0x09);
			else if (item.IsBreak())
				this.text += "\n";
			else
				continue;
			
			++this.pos;
		}
		return true;
	};
	TextGetter.prototype.handleMarks = function(run)
	{
		let _t = this;
		this.marks.forEachInRun(run.GetId(), function(mark){
			let rangeId = mark.getRangeId();
			let handlerId = mark.getHandlerId();
			let pos = mark.getPos() + _t.pos;
			
			if (!_t.ranges[handlerId])
				_t.ranges[handlerId] = {};
			
			if (!_t.ranges[handlerId][rangeId])
				_t.ranges[handlerId][rangeId] = {};
			
			if (mark.isStart())
				_t.ranges[handlerId][rangeId].start = pos;
			else
				_t.ranges[handlerId][rangeId].end = pos;
		});
	};
	/**
	 * @param customMarks {AscWord.CustomMarks}
	 * @constructor
	 */
	function MarkSetter(customMarks)
	{
		AscWord.DocumentVisitor.call(this);
		
		this.para      = null;
		this.pos       = -1;
		this.firstPos  = true;
		this.ranges    = [];
		this.rangePos  = 0;
		this.endMarks  = {};
		this.handlerId = null;
		
		this.customMarks = customMarks;
	}
	MarkSetter.prototype = Object.create(AscWord.DocumentVisitor.prototype);
	MarkSetter.prototype.constructor = MarkSetter;
	MarkSetter.prototype.placeMarks = function(paragraph, ranges, handlerId)
	{
		this.para      = paragraph;
		this.pos       = -1;
		this.firstPos  = true;
		this.ranges    = ranges;
		this.rangePos  = 0;
		this.endMarks  = {};
		this.handlerId = handlerId;
		
		this.customMarks.clear(paragraph, handlerId);
		
		this.traverseParagraph(paragraph);
	};
	MarkSetter.prototype.run = function(run)
	{
		this.checkStartPosition(run);
		
		for (let pos = 0, len = run.GetElementsCount(); pos < len; ++pos)
		{
			let item = run.GetElement(pos);
			if (item.IsText() || item.IsSpace() || item.IsTab() || item.IsBreak())
				this.handleNextPosition(run, pos + 1);
		}
		return true;
	};
	MarkSetter.prototype.handleNextPosition = function(run, pos)
	{
		++this.pos;
		
		while (this.rangePos < this.ranges.length && this.ranges[this.rangePos].start <= this.pos)
		{
			let range = this.ranges[this.rangePos];
			let endPos = range.start + range.length;
			let markId = range.id;
			
			let mark = new AscWord.CustomMarkStart(run, pos, this.para, this.handlerId, markId);
			this.customMarks.add(mark);
			// After add, so that the range entry exists; the info lives on the entry next to start/end
			this.customMarks.setRangeInfo(mark, range);
			
			if (!this.endMarks[endPos])
				this.endMarks[endPos] = [];
			
			this.endMarks[endPos].push(markId);
			
			++this.rangePos;
		}
		
		if (this.endMarks[this.pos])
		{
			for (let i = 0, count = this.endMarks[this.pos].length; i < count; ++i)
			{
				let markId = this.endMarks[this.pos][i];
				let mark = new AscWord.CustomMarkEnd(run, pos, this.para, this.handlerId, markId);
				this.customMarks.add(mark);
			}
		}
	};
	MarkSetter.prototype.checkStartPosition = function(run)
	{
		if (!this.firstPos)
			return;
		
		this.firstPos = false;
		this.handleNextPosition(run, 0);
	};
	//-------------------------------------------------------------export-----------------------------------------------
	AscWord.CustomTextAnnotator = CustomTextAnnotator;
})(window);
