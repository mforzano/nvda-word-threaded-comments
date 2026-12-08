# Word threaded comments backport for NVDA 2026.x.
# Ports the comment reading from NVDA PR 20894 (Leonard de Ruijter), which ships in NVDA 2027.1.
# NVDA is licensed under the GNU General Public License, version 2 or later, and so is this file.
#
# NVDA 2026.3.2 reads the UIA Name of a modern Word comment, which for a threaded comment is Word's
# summary ("Comment thread started by X, with N replies by Y"). This add-on reads the comment text
# from the thread element (FullDescription, or the edit field inside it) and each reply after it.

import functools

import braille
import globalPluginHandler
import scriptHandler
import speech
import textInfos
import ui
import UIAHandler
from comtypes import COMError
from logHandler import log
from speech.commands import EndUtteranceCommand
from UIAHandler.utils import CacheableUIAElementArray, createUIAMultiPropertyCondition

from NVDAObjects.UIA import UIA
import NVDAObjects.UIA.wordDocument as wordDocument

_COMMENT_THREAD_PROPERTY_IDS = (
	UIAHandler.UIA_FullDescriptionPropertyId,
	UIAHandler.UIA_AnnotationAuthorPropertyId,
	UIAHandler.UIA_AnnotationDateTimePropertyId,
)
"""The UIA properties holding the text, author and date of a comment in a comment thread."""

_COMMENT_THREAD_CONTROL_TYPES = [UIAHandler.UIA_TreeItemControlTypeId, UIAHandler.UIA_GroupControlTypeId]
"""The UIA control types of the comments in a comment thread, for modern and classic comments."""


def _getCommentEditText(element):
	"""Returns the text of the edit field inside a comment element, or an empty string."""
	cacheRequest = UIAHandler.handler.clientObject.createCacheRequest()
	cacheRequest.addPattern(UIAHandler.UIA_TextPatternId)
	editElement = element.FindFirstBuildCache(
		UIAHandler.TreeScope_Children,
		UIAHandler.handler.clientObject.createPropertyCondition(
			UIAHandler.UIA_ControlTypePropertyId,
			UIAHandler.UIA_EditControlTypeId,
		),
		cacheRequest,
	)
	if not editElement:
		return ""
	textPattern = editElement.GetCachedPattern(UIAHandler.UIA_TextPatternId).QueryInterface(
		UIAHandler.IUIAutomationTextPattern,
	)
	return textPattern.DocumentRange.GetText(-1).rstrip()


def _getCachedCommentInfo(element, **kwargs):
	"""Builds a comment dict from an element cached with _COMMENT_THREAD_PROPERTY_IDS."""
	comment, author, date = (
		element.GetCachedPropertyValue(propertyId) for propertyId in _COMMENT_THREAD_PROPERTY_IDS
	)
	info = dict(comment=comment or _getCommentEditText(element), author=author, date=date)
	info.update(kwargs)
	return info


def _getCommentThreadElement(element):
	"""Returns the comment thread element that a comment element belongs to."""
	cacheRequest = UIAHandler.handler.clientObject.createCacheRequest()
	cacheRequest.addProperty(UIAHandler.UIA_ControlTypePropertyId)
	cacheRequest.addProperty(UIAHandler.UIA_IsAnnotationPatternAvailablePropertyId)
	parent = UIAHandler.handler.baseTreeWalker.GetParentElementBuildCache(element, cacheRequest)
	if (
		parent
		and parent.CachedControlType == element.CachedControlType
		and parent.GetCachedPropertyValue(UIAHandler.UIA_IsAnnotationPatternAvailablePropertyId)
	):
		# The comment element is a reply within the thread.
		return parent
	return element


def _getCommentThreadInfo(threadElement, resolved):
	"""Returns the root comment of a thread as a dict, with its replies under the "replies" key."""
	cacheRequest = UIAHandler.handler.clientObject.createCacheRequest()
	for propertyId in _COMMENT_THREAD_PROPERTY_IDS:
		cacheRequest.addProperty(propertyId)
	cacheRequest.TreeScope = UIAHandler.TreeScope_Element | UIAHandler.TreeScope_Children
	cacheRequest.treeFilter = createUIAMultiPropertyCondition(
		{
			UIAHandler.UIA_ControlTypePropertyId: _COMMENT_THREAD_CONTROL_TYPES,
			UIAHandler.UIA_IsAnnotationPatternAvailablePropertyId: True,
		},
	)
	threadElement = threadElement.buildUpdatedCache(cacheRequest)
	replyElements = CacheableUIAElementArray(threadElement.getCachedChildren())
	replies = [
		_getCachedCommentInfo(replyElements.getElement(index), isReply=True)
		for index in range(replyElements.length)
	]
	return _getCachedCommentInfo(threadElement, resolved=resolved, replies=replies)


def _isResolvedCommentAtPosition(position):
	"""Returns True if the comment at the position is marked resolved."""
	resolvedCommentId = UIA._UIACustomAnnotationTypes.microsoftWord_resolvedComment.id
	if not resolvedCommentId:
		return False
	annotationTypes = position._rangeObj.getAttributeValue(UIAHandler.UIA_AnnotationTypesAttributeId)
	if not isinstance(annotationTypes, tuple):
		annotationTypes = (annotationTypes,)
	return resolvedCommentId in annotationTypes


def _isCommentElement(element):
	return (
		element.GetCachedPropertyValue(UIAHandler.UIA_AnnotationAnnotationTypeIdPropertyId)
		== UIAHandler.AnnotationType_Comment
	)


def getCommentInfoFromPosition(position):
	"""
	Replacement for wordDocument.getCommentInfoFromPosition.
	Returns a dict with comment, author and date, plus resolved and replies for threaded comments,
	or None if there is no comment at the position.
	"""
	val = position._rangeObj.getAttributeValue(UIAHandler.UIA_AnnotationObjectsAttributeId)
	if not val:
		return None
	try:
		elementArray = val.QueryInterface(UIAHandler.IUIAutomationElementArray)
	except COMError:
		return None
	cacheRequest = UIAHandler.handler.baseCacheRequest.clone()
	for propertyId in (
		UIAHandler.UIA_ControlTypePropertyId,
		UIAHandler.UIA_NamePropertyId,
		UIAHandler.UIA_AnnotationAnnotationTypeIdPropertyId,
		UIAHandler.UIA_AnnotationAuthorPropertyId,
		UIAHandler.UIA_AnnotationDateTimePropertyId,
	):
		cacheRequest.addProperty(propertyId)
	for index in range(elementArray.length):
		element = elementArray.getElement(index).buildUpdatedCache(cacheRequest)
		if not _isCommentElement(element):
			# With classic comments, the annotation object is the edit field in the element of the comment.
			element = UIAHandler.handler.baseTreeWalker.GetParentElementBuildCache(element, cacheRequest)
			if not element or not _isCommentElement(element):
				continue
		if element.CachedControlType in _COMMENT_THREAD_CONTROL_TYPES:
			return _getCommentThreadInfo(
				_getCommentThreadElement(element),
				resolved=_isResolvedCommentAtPosition(position),
			)
		return dict(
			comment=element.CachedName,
			author=element.GetCachedPropertyValue(UIAHandler.UIA_AnnotationAuthorPropertyId),
			date=element.GetCachedPropertyValue(UIAHandler.UIA_AnnotationDateTimePropertyId),
		)
	return None


def getPresentableCommentInfoFromPosition(commentInfo):
	"""Replacement for wordDocument.getPresentableCommentInfoFromPosition. Presents one comment, without replies."""
	if not commentInfo.get("date"):
		message = _("Comment: {comment} by {author}")
	elif commentInfo.get("isReply"):
		message = "Reply: {comment} by {author} on {date}"
	elif commentInfo.get("resolved"):
		message = "Resolved comment: {comment} by {author} on {date}"
	else:
		message = _("Comment: {comment} by {author} on {date}")
	return message.format(
		comment=commentInfo.get("comment") or "",
		author=commentInfo.get("author") or "",
		date=commentInfo.get("date") or "",
	)


def script_reportCurrentComment(self, gesture):
	"""Replacement for WordDocument.script_reportCurrentComment that also reads replies."""
	caretInfo = self.makeTextInfo(textInfos.POSITION_CARET)
	commentInfo = getCommentInfoFromPosition(caretInfo)
	if commentInfo is None:
		ui.message(_("No comments"))
		return
	lines = [
		getPresentableCommentInfoFromPosition(commentInfo),
		*(getPresentableCommentInfoFromPosition(reply) for reply in commentInfo.get("replies", ())),
	]
	text = "\n".join(lines)
	repeats = scriptHandler.getLastScriptRepeatCount()
	if repeats == 0:
		speechSequence = []
		for line in lines:
			if speechSequence:
				speechSequence.append(EndUtteranceCommand())
			speechSequence.append(line)
		speech.speak(speechSequence)
		braille.handler.message(text)
	elif repeats == 1:
		ui.browseableMessage(text, _("Comment"))


class GlobalPlugin(globalPluginHandler.GlobalPlugin):
	def __init__(self):
		super().__init__()
		self._originals = None
		if hasattr(wordDocument, "_getCommentInfoFromPosition"):
			# NVDA 2027.1 and later already include the fix.
			log.info("wordThreadedComments: NVDA already reads threaded comments, add-on inactive")
			return
		WordDocument = wordDocument.WordDocument
		original = WordDocument.script_reportCurrentComment
		self._originals = (
			wordDocument.getCommentInfoFromPosition,
			wordDocument.getPresentableCommentInfoFromPosition,
			original,
		)
		wordDocument.getCommentInfoFromPosition = getCommentInfoFromPosition
		wordDocument.getPresentableCommentInfoFromPosition = getPresentableCommentInfoFromPosition
		# Keep the gesture, description and category of the original script.
		WordDocument.script_reportCurrentComment = functools.wraps(original)(script_reportCurrentComment)
		log.info("wordThreadedComments: patched Word UIA comment reading")

	def terminate(self):
		if self._originals:
			(
				wordDocument.getCommentInfoFromPosition,
				wordDocument.getPresentableCommentInfoFromPosition,
				wordDocument.WordDocument.script_reportCurrentComment,
			) = self._originals
		super().terminate()
