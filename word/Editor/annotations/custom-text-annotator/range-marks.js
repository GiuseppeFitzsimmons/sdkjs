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
	/**
	 * Class for handling a collection of custom annotation range marks
	 * @param {AscWord.Document} logicDocument
	 * @constructor
	 */
	function CustomMarks(logicDocument)
	{
		this.logicDocument = logicDocument;
		this.runs = {}; // runId -> markId
		this.paragraphs = {}; // paraId -> handlerId -> rangeId -> {start, end}
	}
	
	CustomMarks.prototype.add = function(mark)
	{
		let rangeId   = mark.getRangeId();
		let runId     = mark.getRun().GetId();
		let paraId    = mark.getParagraph().GetId();
		let handlerId = mark.getHandlerId();
		
		if (!this.runs[runId])
			this.runs[runId] = {};
		
		this.runs[runId][mark.getId()] = mark;
		
		if (!this.paragraphs[paraId])
			this.paragraphs[paraId] = {};
		
		if (!this.paragraphs[paraId][handlerId])
			this.paragraphs[paraId][handlerId] = {};
		
		if (!this.paragraphs[paraId][handlerId][rangeId])
			this.paragraphs[paraId][handlerId][rangeId] = {start : null, end : null};
		
		if (mark.isStart())
			this.paragraphs[paraId][handlerId][rangeId].start = mark;
		else
			this.paragraphs[paraId][handlerId][rangeId].end = mark;
	};
	/**
	 * Stores the parsed style info of a range (see CustomAnnotationStyle.parseRangeInfo) on the range entry,
	 * next to start/end. The entry is the same object that the shift/drop logic keeps or deletes, so the info
	 * follows the range automatically. Call after the start mark was added.
	 * @param {CustomMark} mark start mark of the range
	 * @param {?{color, darkColor, style, data}} info
	 */
	CustomMarks.prototype.setRangeInfo = function(mark, info)
	{
		let paragraph = mark ? mark.getParagraph() : null;
		if (!paragraph)
			return;
		
		let entry = this._getRangeEntry(paragraph.GetId(), mark.getHandlerId(), mark.getRangeId());
		if (!entry)
			return;
		
		entry.color     = info && info.color ? info.color : null;
		entry.darkColor = info && info.darkColor ? info.darkColor : null;
		entry.style     = info && info.style ? info.style : null;
		entry.data      = info && info.data ? info.data : null;
	};
	/**
	 * @returns {?{color: ?{r,g,b}, darkColor: ?{r,g,b}, style: ?string, data: ?{message: string, kind: string, suggestions: string[]}}}
	 * null when the range does not exist; otherwise an object whose fields are null when not supplied or invalid
	 */
	CustomMarks.prototype.getRangeInfo = function(paraId, handlerId, rangeId)
	{
		let entry = this._getRangeEntry(paraId, handlerId, rangeId);
		if (!entry)
			return null;
		
		return {
			color     : entry.color || null,
			darkColor : entry.darkColor || null,
			style     : entry.style || null,
			data      : entry.data || null
		};
	};
	CustomMarks.prototype.clear = function(paragraph, handlerId)
	{
		let paraId = paragraph.GetId();
		if (!this.paragraphs[paraId] || !this.paragraphs[paraId][handlerId])
			return;
		
		for (let rangeId in this.paragraphs[paraId][handlerId])
		{
			this.removeMarkFromRun(this.paragraphs[paraId][handlerId][rangeId].start);
			this.removeMarkFromRun(this.paragraphs[paraId][handlerId][rangeId].end);
		}
		
		delete this.paragraphs[paraId][handlerId];
	};
	CustomMarks.prototype.removeMarkFromRun = function(mark)
	{
		if (!mark)
			return;
		
		let runId = mark.getRun().GetId();
		if (!this.runs[runId])
			return;
		
		if (this.runs[runId] && this.runs[runId][mark.getId()])
			delete this.runs[runId][mark.getId()];
	};
	/**
	 * @param {AscWord.Paragraph} paragraph
	 * @param {AscWord.CParagraphContentPos} paraContentPos
	 * @returns {[]}
	 */
	CustomMarks.prototype.getStartedMarks = function(paragraph, paraContentPos)
	{
		let paraId = paragraph.GetId();
		if (!this.paragraphs[paraId])
			return [];
		
		let marks = this.paragraphs[paraId];
		
		let result = [];
		for (let handlerId in marks)
		{
			for (let rangeId in marks[handlerId])
			{
				let startMark = marks[handlerId][rangeId].start;
				let endMark   = marks[handlerId][rangeId].end;
				if (!startMark || !endMark)
					continue;
				
				let startPos = startMark.getParaPos();
				let endPos   = endMark.getParaPos();
				if (!startPos || !endPos)
					continue;
				
				if (paraContentPos.Compare(startPos) > 0 && paraContentPos.Compare(endPos) < 0)
					result.push(startMark);
			}
		}
		return result;
	};
	/**
	 * @param {AscWord.Paragraph} paragraph
	 * @param {AscWord.CParagraphContentPos} paraContentPos
	 * @returns {[]}
	 */
	CustomMarks.prototype.getMarksByPos = function(paragraph, paraContentPos)
	{
		let paraId = paragraph.GetId();
		if (!this.paragraphs[paraId])
			return [];
		
		let marks = this.paragraphs[paraId];
		
		let result = [];
		for (let handlerId in marks)
		{
			for (let rangeId in marks[handlerId])
			{
				let startMark = marks[handlerId][rangeId].start;
				let endMark   = marks[handlerId][rangeId].end;
				if (!startMark || !endMark)
					continue;
				
				let startPos = startMark.getParaPos();
				let endPos   = endMark.getParaPos();
				if (!startPos || !endPos)
					continue;
				
				if (paraContentPos.Compare(startPos) >= 0 && paraContentPos.Compare(endPos) <= 0)
					result.push(startMark);
			}
		}
		return result;
	};
	CustomMarks.prototype.selectRange = function(paraId, handlerId, rangeId)
	{
		let paragraph = AscCommon.g_oTableId.GetById(paraId);
		if (!paragraph
			|| !this.paragraphs[paraId]
			|| !this.paragraphs[paraId][handlerId]
			|| !this.paragraphs[paraId][handlerId][rangeId])
			return false;
		
		let start = this.paragraphs[paraId][handlerId][rangeId].start;
		let end   = this.paragraphs[paraId][handlerId][rangeId].end;
		if (!start || !end)
			return false;
		
		let startPos = start.getParaPos();
		let endPos   = end.getParaPos();
		if (!startPos || !endPos)
			return false;
		
		this.logicDocument.RemoveSelection();
		paragraph.SetSelectionUse(true);
		paragraph.SetSelectionContentPos(startPos, endPos, false);
		paragraph.SetThisElementCurrent();
		this.logicDocument.UpdateSelection();
		this.logicDocument.UpdateInterface();
		this.logicDocument.UpdateTracks();
		return true;
	};
	/**
	 * @returns {boolean} true if the range existed and was removed
	 */
	CustomMarks.prototype.removeRange = function(paraId, handlerId, rangeId)
	{
		let paragraph = AscCommon.g_oTableId.GetById(paraId);
		if (!this.paragraphs[paraId]
			|| !this.paragraphs[paraId][handlerId]
			|| !this.paragraphs[paraId][handlerId][rangeId])
			return false;
		
		this.removeMarkFromRun(this.paragraphs[paraId][handlerId][rangeId].start);
		this.removeMarkFromRun(this.paragraphs[paraId][handlerId][rangeId].end);
		delete this.paragraphs[paraId][handlerId][rangeId];
		
		this._checkEmptyParaHandler(paraId, handlerId);
		this._checkEmptyPara(paraId);
		
		if (paragraph)
			paragraph.ReDraw();
		
		return true;
	};
	/**
	 * @returns {boolean} true if the handler had ranges in the paragraph
	 */
	CustomMarks.prototype.removeAllRanges = function(paraId, handlerId)
	{
		let paragraph = AscCommon.g_oTableId.GetById(paraId);
		if (!this.paragraphs[paraId]
			|| !this.paragraphs[paraId][handlerId])
			return false;
		
		for (let rangeId in this.paragraphs[paraId][handlerId])
		{
			this.removeMarkFromRun(this.paragraphs[paraId][handlerId][rangeId].start);
			this.removeMarkFromRun(this.paragraphs[paraId][handlerId][rangeId].end);
		}
		
		delete this.paragraphs[paraId][handlerId];
		this._checkEmptyPara(paraId);
		
		if (paragraph)
			paragraph.ReDraw();
		
		return true;
	};
	CustomMarks.prototype.removeAllMarks = function(handlerId)
	{
		// removeAllRanges deletes entries from this.paragraphs, so iterate over a snapshot of the keys
		let paraIds = Object.keys(this.paragraphs);
		for (let i = 0; i < paraIds.length; ++i)
		{
			this.removeAllRanges(paraIds[i], handlerId);
		}
	};
	/**
	 * Removes every handler of the given plugin guid (the bare guid and all "guidAnnotationName:*" handlers)
	 * and redraws each affected paragraph once.
	 * @param {string} guid
	 */
	CustomMarks.prototype.removeAllMarksByGuid = function(guid)
	{
		let prefix  = guid + "AnnotationName:";
		let paraIds = Object.keys(this.paragraphs);
		for (let i = 0; i < paraIds.length; ++i)
		{
			let paraId = paraIds[i];
			if (!this.paragraphs[paraId])
				continue;
			
			let handlerIds = Object.keys(this.paragraphs[paraId]);
			let changed    = false;
			for (let j = 0; j < handlerIds.length; ++j)
			{
				let handlerId = handlerIds[j];
				if (handlerId !== guid && 0 !== handlerId.indexOf(prefix))
					continue;
				
				let ranges = this.paragraphs[paraId][handlerId];
				for (let rangeId in ranges)
				{
					this.removeMarkFromRun(ranges[rangeId].start);
					this.removeMarkFromRun(ranges[rangeId].end);
				}
				delete this.paragraphs[paraId][handlerId];
				changed = true;
			}
			
			if (!changed)
				continue;
			
			this._checkEmptyPara(paraId);
			let paragraph = AscCommon.g_oTableId.GetById(paraId);
			if (paragraph && paragraph.ReDraw)
				paragraph.ReDraw();
		}
	};
	CustomMarks.prototype.flatRunMarks = function(runId)
	{
		if (!this.runs[runId])
			return null;
		
		let result = [];
		this.forEachInRun(runId, function(mark){
			result.push(mark);
		});
		result.sort(function(a, b){
			let aPos = a.getPos();
			let bPos = b.getPos();
			if (aPos === bPos && a.isStart() !== b.isStart())
				return a.isStart() ? -1 : 1;
			
			return aPos - bPos;
		});
		return result;
	};
	/**
	 * Called after count elements were inserted into the run at the run-relative position pos
	 * (including undo/redo and co-editing changes)
	 */
	CustomMarks.prototype.onAddToRun = function(runId, pos, count)
	{
		this.applyRunEdit(runId, pos, count, true);
	};
	/**
	 * Called after count elements were removed from the run starting at the run-relative position pos
	 * (including undo/redo and co-editing changes)
	 */
	CustomMarks.prototype.onRemoveFromRun = function(runId, pos, count)
	{
		this.applyRunEdit(runId, pos, count, false);
	};
	/**
	 * Applies the shift / dirty rules (design 1.9) to every range affected by an edit inside one run.
	 * Never throws: an annotation problem must not break editing.
	 */
	CustomMarks.prototype.applyRunEdit = function(runId, pos, count, isInsert)
	{
		if (!(count > 0))
			return;
		
		// Typing and any other text change close the Suggestion_Box (Requirement 12.5). Cheap when no popup is open.
		this.notifyDocumentEdit();
		
		try
		{
			this._applyRunEdit(runId, pos, count, isInsert);
		}
		catch (err)
		{
			// Annotations are visual only; the document edit must go through. Positions can no longer be
			// trusted, so the paragraph's ranges are treated as dirty and discarded.
			try
			{
				let run  = AscCommon.g_oTableId.GetById(runId);
				let para = run && run.GetParagraph ? run.GetParagraph() : null;
				if (para && this.removeParagraph(para.GetId()))
					safeReDraw(para);
			}
			catch (err2)
			{
			}
		}
	};
	/**
	 * The hook runs after the run content changed. Every mark is mapped to a paragraph-wide element offset
	 * (sum of the element counts of the preceding runs plus the run-relative position), so a mark at the end
	 * of one run and a mark at position 0 of the next run share the same offset. Offsets of runs after the
	 * edited run already include the edit, so their pre-edit offset is (offset - delta).
	 */
	CustomMarks.prototype._applyRunEdit = function(runId, pos, count, isInsert)
	{
		let runMarks  = this.runs[runId];
		let run       = AscCommon.g_oTableId ? AscCommon.g_oTableId.GetById(runId) : null;
		let runPara   = run && run.GetParagraph ? run.GetParagraph() : null;
		let runParaId = runPara && runPara.GetId ? runPara.GetId() : null;
		let ranges    = runParaId ? this.paragraphs[runParaId] : null;
		
		if (!ranges)
		{
			// No ranges in this paragraph: marks left in the run (if any) are not part of a known range
			this._applyPlainMarkEdit(runMarks, null, pos, count, isInsert);
			return;
		}
		
		let layout  = getRunOffsets(runPara);
		let offsets = layout ? layout.offsets : null;
		let order   = layout ? layout.order : null;
		let runOff  = offsets ? offsets[runId] : undefined;
		if (undefined === runOff)
		{
			// The run is not reachable from its paragraph (should not happen): drop the paragraph's ranges that
			// have a mark in this run, the positions can no longer be trusted
			this._dropRangesWithMarksInRun(runMarks, runParaId);
			return;
		}
		
		let delta  = isInsert ? count : -count;
		let runLen = run.GetElementsCount ? run.GetElementsCount() : 0;
		
		// Pre-edit paragraph offset of a mark; null when its run is not in the paragraph
		function preOffset(mark)
		{
			let markRun = mark.getRun();
			if (!markRun)
				return null;
			
			if (markRun === run)
				return runOff + mark.getPos();
			
			let markRunId = markRun.GetId();
			let off       = offsets[markRunId];
			if (undefined === off)
				return null;
			
			// Runs after the edited run moved by delta; undo that to get the pre-edit offset
			return order[markRunId] > order[runId] ? off + mark.getPos() - delta : off + mark.getPos();
		}
		// Current (post-edit) physical offset of a mark, with marks of the edited run not yet updated
		function curOffset(mark)
		{
			let markRun = mark.getRun();
			if (markRun === run)
				return runOff + mark.getPos();
			
			return offsets[markRun.GetId()] + mark.getPos();
		}
		
		// 1. Classify every range of the paragraph. Nothing is changed while iterating.
		let toDrop = [];
		let toMove = []; // {mark, pos}
		let known  = {};
		for (let handlerId in ranges)
		{
			for (let rangeId in ranges[handlerId])
			{
				let entry = ranges[handlerId][rangeId];
				if (!entry || !entry.start || !entry.end)
					continue;
				
				known[entry.start.getId()] = true;
				known[entry.end.getId()]   = true;
				
				let s = preOffset(entry.start);
				let e = preOffset(entry.end);
				if (null === s || null === e)
				{
					// A mark sits in a run that is no longer part of the paragraph: the range can't be trusted
					toDrop.push({handlerId : handlerId, rangeId : rangeId});
					continue;
				}
				
				let action = CustomMarks.classifyEdit(isInsert, runOff + pos, count, s, e);
				if (EDIT_DROP === action)
				{
					toDrop.push({handlerId : handlerId, rangeId : rangeId});
					continue;
				}
				
				let shift = EDIT_SHIFT === action ? delta : 0;
				queueMarkMove(entry.start, s + shift);
				queueMarkMove(entry.end, e + shift);
			}
		}
		
		function queueMarkMove(mark, target)
		{
			let inRun = mark.getRun() === run;
			if (!inRun && curOffset(mark) === target)
				return;
			
			let newPos = target - runOff;
			if (newPos < 0 || newPos > runLen)
				return;
			
			if (inRun && newPos === mark.getPos())
				return;
			
			toMove.push({mark : mark, pos : newPos});
		}
		
		// 2. Marks of this run that belong to no known range of the paragraph keep the plain behaviour
		this._applyPlainMarkEdit(runMarks, known, pos, count, isInsert);
		
		// 3. Apply moves and drops after the iteration. Not a history action: annotations stay out of
		//    undo/redo and the co-editing stream.
		for (let i = 0; i < toMove.length; ++i)
		{
			let mark = toMove[i].mark;
			if (mark.getRun() !== run)
			{
				this.removeMarkFromRun(mark);
				mark.run = run;
				if (!this.runs[runId])
					this.runs[runId] = {};
				this.runs[runId][mark.getId()] = mark;
			}
			mark.pos = toMove[i].pos;
		}
		
		let dropped = false;
		for (let i = 0; i < toDrop.length; ++i)
		{
			if (this._dropRange(runParaId, toDrop[i].handlerId, toDrop[i].rangeId))
				dropped = true;
		}
		
		if (dropped)
			safeReDraw(runPara);
	};
	/**
	 * Tells the annotator that the document text changed (Suggestion_Box hide). Never throws.
	 */
	CustomMarks.prototype.notifyDocumentEdit = function()
	{
		try
		{
			let annotator = this.logicDocument && this.logicDocument.GetCustomTextAnnotator
				? this.logicDocument.GetCustomTextAnnotator()
				: null;
			if (annotator && annotator.onDocumentEdit)
				annotator.onDocumentEdit();
		}
		catch (err)
		{
		}
	};
	CustomMarks.prototype._applyPlainMarkEdit = function(runMarks, known, pos, count, isInsert)
	{
		for (let markId in runMarks)
		{
			let mark = runMarks[markId];
			if (known && known[mark.getId()])
				continue;
			
			if (isInsert)
				mark.onAdd(pos, count);
			else
				mark.onRemove(pos, count);
		}
	};
	CustomMarks.prototype._dropRangesWithMarksInRun = function(runMarks, paraId)
	{
		let list = [];
		for (let markId in runMarks)
		{
			let mark = runMarks[markId];
			list.push({handlerId : mark.getHandlerId(), rangeId : mark.getRangeId()});
		}
		
		let dropped = false;
		for (let i = 0; i < list.length; ++i)
		{
			if (this._dropRange(paraId, list[i].handlerId, list[i].rangeId))
				dropped = true;
		}
		
		if (dropped)
			safeReDraw(AscCommon.g_oTableId.GetById(paraId));
	};
	CustomMarks.prototype._getRangeEntry = function(paraId, handlerId, rangeId)
	{
		if (null === paraId
			|| !this.paragraphs[paraId]
			|| !this.paragraphs[paraId][handlerId]
			|| !this.paragraphs[paraId][handlerId][rangeId])
			return null;
		
		return this.paragraphs[paraId][handlerId][rangeId];
	};
	/**
	 * Removes a range and its marks without redrawing
	 * @returns {boolean}
	 */
	CustomMarks.prototype._dropRange = function(paraId, handlerId, rangeId)
	{
		let entry = this._getRangeEntry(paraId, handlerId, rangeId);
		if (!entry)
			return false;
		
		this.removeMarkFromRun(entry.start);
		this.removeMarkFromRun(entry.end);
		delete this.paragraphs[paraId][handlerId][rangeId];
		
		this._checkEmptyParaHandler(paraId, handlerId);
		this._checkEmptyPara(paraId);
		return true;
	};
	/**
	 * Discards every range of the paragraph (all handlers) and removes their marks from the runs.
	 * Used on paragraph split, join and delete. Does not redraw.
	 * @param {string} paraId
	 * @returns {boolean} true if the paragraph had ranges
	 */
	CustomMarks.prototype.removeParagraph = function(paraId)
	{
		let paraRanges = this.paragraphs[paraId];
		if (!paraRanges)
			return false;
		
		for (let handlerId in paraRanges)
		{
			for (let rangeId in paraRanges[handlerId])
			{
				this.removeMarkFromRun(paraRanges[handlerId][rangeId].start);
				this.removeMarkFromRun(paraRanges[handlerId][rangeId].end);
			}
		}
		
		delete this.paragraphs[paraId];
		return true;
	};
	
	const EDIT_KEEP  = "keep";
	const EDIT_SHIFT = "shift";
	const EDIT_DROP  = "drop";
	
	/**
	 * Pure classification of an edit against a range [s, e) (design 1.9). Positions are in one coordinate
	 * system; an end outside the edited run may be passed as -Infinity (s) or +Infinity (e).
	 * Insert of n at p:  p <= s -> shift; s < p < e -> drop; p >= e -> keep.
	 * Delete of [p, p+n): p+n <= s -> shift; p >= e -> keep; otherwise (full or partial overlap) -> drop.
	 * @param {boolean} isInsert
	 * @param {number} p
	 * @param {number} n
	 * @param {number} s
	 * @param {number} e
	 * @returns {string} "keep" | "shift" | "drop"
	 */
	CustomMarks.classifyEdit = function(isInsert, p, n, s, e)
	{
		if (isInsert)
		{
			if (p <= s)
				return EDIT_SHIFT;
			if (p < e)
				return EDIT_DROP;
			return EDIT_KEEP;
		}
		
		if (p + n <= s)
			return EDIT_SHIFT;
		if (p >= e)
			return EDIT_KEEP;
		return EDIT_DROP;
	};
	CustomMarks.EDIT_KEEP  = EDIT_KEEP;
	CustomMarks.EDIT_SHIFT = EDIT_SHIFT;
	CustomMarks.EDIT_DROP  = EDIT_DROP;
	
	/**
	 * Paragraph-wide element offset of every run, in the same traversal order as TextGetter / MarkSetter
	 * (DocumentVisitor). Counts all run elements, so the offsets are consistent with run-relative mark
	 * positions.
	 * @param {AscWord.Paragraph} paragraph
	 * @returns {?{offsets: Object.<string, number>, order: Object.<string, number>}} runId -> offset of the
	 * run's first element, and runId -> traversal index of the run
	 */
	function getRunOffsets(paragraph)
	{
		if (!paragraph || !paragraph.visit || !AscWord.DocumentVisitor)
			return null;
		
		let visitor = new AscWord.DocumentVisitor();
		let offsets = {};
		let order   = {};
		let offset  = 0;
		let index   = 0;
		visitor.run = function(run)
		{
			let id = run.GetId();
			offsets[id] = offset;
			order[id]   = index++;
			offset += run.GetElementsCount();
			return true;
		};
		paragraph.visit(visitor);
		return {offsets : offsets, order : order};
	}
	function safeReDraw(paragraph)
	{
		if (!paragraph || !paragraph.ReDraw || !paragraph.Parent || !paragraph.Pages || !paragraph.Pages.length)
			return;
		
		try
		{
			paragraph.ReDraw();
		}
		catch (err)
		{
		}
	}
	CustomMarks.safeReDraw = safeReDraw;
	CustomMarks.prototype.onSplitRun = function(runId, pos, nextRunId)
	{
		let _t = this;
		let nextRun = AscCommon.g_oTableId.GetById(nextRunId);
		this.forEachInRun(runId, function(mark){
			mark.onSplit(pos, nextRun);
			
			if (mark.getRun().GetId() === nextRunId)
			{
				if (_t.runs[runId])
					delete _t.runs[runId][mark.getId()];
				
				if (!_t.runs[nextRunId])
					_t.runs[nextRunId] = {};
				
				_t.runs[nextRunId][mark.getId()] = mark;
			}
		});
	};
	CustomMarks.prototype.onConcatRun = function(runId, runLen, nextRunId)
	{
		let _t = this;
		let prevRun = AscCommon.g_oTableId.GetById(runId);
		this.forEachInRun(nextRunId, function(mark){
			mark.onConcat(runLen, prevRun);
			
			if (_t.runs[nextRunId])
				delete _t.runs[nextRunId][mark.getId()];
			
			if (!_t.runs[runId])
				_t.runs[runId] = {};
				
			_t.runs[runId][mark.getId()] = mark;
		});
		
		delete this.runs[nextRunId];
	};
	CustomMarks.prototype.forEachInRun = function(runId, f)
	{
		for (let id in this.runs[runId])
		{
			f.call(this, this.runs[runId][id]);
		}
	};
	CustomMarks.prototype._checkEmptyParaHandler = function(paraId, handlerId)
	{
		if (!this.paragraphs[paraId] || !this.paragraphs[paraId][handlerId])
			return;
		
		for (let rangeId in this.paragraphs[paraId][handlerId])
		{
			return;
		}
		
		delete this.paragraphs[paraId][handlerId];
	};
	CustomMarks.prototype._checkEmptyPara = function(paraId)
	{
		if (!this.paragraphs[paraId])
			return;
		
		for (let handlerId in this.paragraphs[paraId])
		{
			return;
		}
		
		delete this.paragraphs[paraId];
	};
	
	let idCounter = 0;
	function getNextId()
	{
		return ++idCounter;
	}
	
	/**
	 * @param run {AscWord.Run}
	 * @param pos {number}
	 * @param paragraph {AscWord.Paragraph}
	 * @param handlerId {string}
	 * @param rangeId {string}
	 * @constructor
	 */
	function CustomMark(run, pos, paragraph, handlerId, rangeId)
	{
		this.id        = getNextId();
		this.run       = run;
		this.paragraph = paragraph;
		this.pos       = pos;
		this.handlerId = handlerId;
		this.rangeId   = rangeId;
	}
	CustomMark.prototype.getId = function()
	{
		return this.id;
	};
	CustomMark.prototype.getRangeId = function()
	{
		return this.rangeId;
	};
	CustomMark.prototype.getHandlerId = function()
	{
		return this.handlerId;
	};
	CustomMark.prototype.isStart = function()
	{
		return true;
	};
	CustomMark.prototype.onAdd = function(pos, count)
	{
		if (this.pos >= pos)
			this.pos += count;
	};
	CustomMark.prototype.onRemove = function(pos, count)
	{
		if (this.pos > pos + count)
			this.pos -= count;
		else if (this.pos > pos)
			this.pos = Math.max(0, pos);
	};
	CustomMark.prototype.onSplit = function(pos, nextRun)
	{
		if (this.pos < pos)
			return;
		
		this.pos -= pos;
		this.run = nextRun;
	};
	CustomMark.prototype.onConcat = function(pos, prevRun)
	{
		this.pos += pos;
		this.run = prevRun;
	};
	CustomMark.prototype.getPos = function()
	{
		return this.pos;
	};
	CustomMark.prototype.getRun = function()
	{
		return this.run;
	};
	CustomMark.prototype.getParagraph = function()
	{
		return this.run ? this.run.GetParagraph() : null;
	};
	CustomMark.prototype.getParaPos = function()
	{
		let paragraph = this.getParagraph();
		let paraPos   = paragraph ? paragraph.GetPosByElement(this.run) : null;
		if (!paraPos)
			return new AscWord.CParagraphContentPos();
		
		paraPos.Update(this.pos, paraPos.GetDepth() + 1);
		return paraPos;
	};
	
	/**
	 * Метка начала промежутка
	 * @constructor
	 */
	function CustomMarkStart()
	{
		CustomMark.apply(this, arguments);
	}
	CustomMarkStart.prototype = Object.create(CustomMark.prototype);
	CustomMarkStart.prototype.constructor = CustomMarkStart;
	CustomMarkStart.prototype.isStart = function()
	{
		return true;
	};
	
	/**
	 * Метка окончания промежутка
	 * @constructor
	 */
	/**
	 * Метка начала промежутка
	 * @constructor
	 */
	function CustomMarkEnd()
	{
		CustomMark.apply(this, arguments);
	}
	CustomMarkEnd.prototype = Object.create(CustomMark.prototype);
	CustomMarkEnd.prototype.constructor = CustomMarkEnd;
	CustomMarkEnd.prototype.isStart = function()
	{
		return false;
	};
	/**
	 * An insert exactly at the range end must not grow the range (design 1.9: p >= e -> unchanged)
	 */
	CustomMarkEnd.prototype.onAdd = function(pos, count)
	{
		if (this.pos > pos)
			this.pos += count;
	};
	//------------------------------------------------------range style------------------------------------------------
	// Validation of the optional per-range style fields (design 2.2). Mirrored by
	// platform/public/plugins/harper/lib-eo/color.js; keep the two identical.
	
	/**
	 * @param {*} v "#RRGGBB" or {r, g, b} with integer components 0..255
	 * @returns {?{r: number, g: number, b: number}} null when the value is missing or invalid
	 */
	function parseColor(v)
	{
		if ("string" === typeof v && /^#[0-9a-fA-F]{6}$/.test(v))
		{
			return {
				r : parseInt(v.slice(1, 3), 16),
				g : parseInt(v.slice(3, 5), 16),
				b : parseInt(v.slice(5, 7), 16)
			};
		}
		
		if (v && "object" === typeof v
			&& [v.r, v.g, v.b].every(function(c){return Number.isInteger(c) && c >= 0 && c <= 255;}))
			return {r : v.r, g : v.g, b : v.b};
		
		return null;
	}
	/**
	 * @param {*} v
	 * @returns {?string} "straight" | "wavy" | "dotted", or null when invalid
	 */
	function parseStyle(v)
	{
		return ("straight" === v || "wavy" === v || "dotted" === v) ? v : null;
	}
	/**
	 * Range_Data: kept only when it is a plain object, and stored as given. The Suggestion_Box (Phase 3)
	 * reads message, kind and suggestions from it and renders them as plain text.
	 * @param {*} v
	 * @returns {?Object}
	 */
	function parseData(v)
	{
		if (!v || "object" !== typeof v || "[object Object]" !== Object.prototype.toString.call(v))
			return null;
		
		// Plain object: prototype is null or an Object.prototype (also one from another realm, whose own
		// prototype is null). Class instances, Date, Map etc. are rejected.
		let proto = Object.getPrototypeOf(v);
		if (null !== proto && Object.prototype !== proto && null !== Object.getPrototypeOf(proto))
			return null;
		
		return v;
	}
	/**
	 * @param {Object} obj a range object from AnnotateParagraph
	 * @returns {{color: ?{r,g,b}, darkColor: ?{r,g,b}, style: ?string, data: ?Object}}
	 */
	function parseRangeInfo(obj)
	{
		return {
			color     : parseColor(obj ? obj["color"] : undefined),
			darkColor : parseColor(obj ? obj["darkColor"] : undefined),
			style     : parseStyle(obj ? obj["style"] : undefined),
			data      : parseData(obj ? obj["data"] : undefined)
		};
	}
	
	//--------------------------------------------------------export----------------------------------------------------
	AscWord.CustomAnnotationStyle = {
		parseColor     : parseColor,
		parseStyle     : parseStyle,
		parseData      : parseData,
		parseRangeInfo : parseRangeInfo
	};
	AscWord.CustomMarks       = CustomMarks;
	AscWord.CustomMarkStart   = CustomMarkStart;
	AscWord.CustomMarkEnd     = CustomMarkEnd;
	
})(window);
