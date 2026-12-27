/**
 * Chat Log Formatter + Advance Find & Replace Pro cho Google Docs
 * Tương thích Google Apps Script (V8 Runtime)
 *
 * Tính năng:
 * 1. Định dạng thông minh nhật ký trò chuyện (Discord / Chat Log):
 *    - Chuyển ngày giờ [YYYY-MM-DD HH:mm:ss] -> (DD/MM/YYYY; HH:mm)
 *    - Reply: - (Reply to NAME: Content) & - (Reply: - Original message was deleted)
 *    - Nhãn thông minh: - (<Label>: <Content>) (VD: - (Translated: Test))
 *    - Thẻ Media: (Video), (Image), (Audio), (Sticker), (GIF)...
 *    - Tag @Name & lệnh /slash (nền xanh, chữ trắng)
 *    - Sự kiện hệ thống: • NAME used /slash, • NAME joined the server., • NAME added the server.
 *    - Spoiler: ||nội dung|| (chữ đen, nền đen)
 * 2. Định dạng nhanh 1-click vùng đang bôi đen
 * 3. Advance Find & Replace (Regex, nhóm bắt giữ $1/$2, tô sáng, định dạng sau thay thế)
 * 4. Chèn văn bản có đầy đủ màu nền, chữ, bullet từ Tab Soạn nhanh vào Google Docs
 */

/**
 * Tự động tạo menu khi mở Google Docs
 */
function onOpen() {
  DocumentApp.getUi()
    .createMenu('⚡ Chat & Find Pro')
    .addItem('Mở thanh công cụ (Sidebar)', 'showSidebar')
    .addItem('Mở cửa sổ lớn (Chế độ soạn thảo)', 'showDialog')
    .addSeparator()
    .addItem('Định dạng Chat toàn bài (Chuẩn mẫu)', 'quickFormatChatInDoc')
    .addItem('Chuyển nhanh ngày giờ toàn bài', 'quickConvertDatesInDoc')
    .addToUi();
}

/**
 * Mở giao diện ở thanh bên phải Google Docs
 */
function showSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setTitle('Chat & Find Pro')
    .setWidth(370);
  DocumentApp.getUi().showSidebar(html);
}

/**
 * Mở giao diện hộp thoại rộng (tối ưu cho Tab Soạn nhanh 2 cột)
 */
function showDialog() {
  var html = HtmlService.createHtmlOutputFromFile('Sidebar')
    .setWidth(960)
    .setHeight(660);
  DocumentApp.getUi().showModalDialog(html, 'Chat Log Formatter + Advance Find & Replace Pro');
}

/**
 * 1-click định dạng toàn bộ log chat theo chuẩn mẫu
 */
function quickFormatChatInDoc() {
  var ui = DocumentApp.getUi();
  var res = formatChatInDoc(getDefaultChatOptions_());
  if (!res.success) {
    ui.alert('Thông báo', res.message, ui.ButtonSet.OK);
    return;
  }
  ui.alert('Hoàn tất định dạng Chat', res.message, ui.ButtonSet.OK);
}

/**
 * 1-click chuyển đổi ngày giờ [YYYY-MM-DD HH:mm:ss] -> (DD/MM/YYYY; HH:mm)
 */
function quickConvertDatesInDoc() {
  var ui = DocumentApp.getUi();
  var opts = getDefaultChatOptions_();
  opts.enableReply = false;
  opts.enableSmartLabel = false;
  opts.enableMedia = false;
  opts.enableMention = false;
  opts.enableSlash = false;
  opts.enableSystemEvent = false;
  opts.enableSpoiler = false;
  var res = formatChatInDoc(opts);
  if (!res.success) {
    ui.alert('Thông báo', res.message, ui.ButtonSet.OK);
    return;
  }
  ui.alert('Hoàn tất chuyển đổi ngày giờ', res.message, ui.ButtonSet.OK);
}

function getDefaultChatOptions_() {
  return {
    scope: 'all',
    includeHeaderFooter: false,
    enableDate: true,
    allowSlashDateInput: true,
    dateTemplate: '({DD}/{MM}/{YYYY}; {HH}:{mm})',
    dateBold: false,
    dateItalic: false,
    enableReply: true,
    boldBareReply: false,
    enableSmartLabel: true,
    enableMedia: true,
    mediaKeywords: 'Video, Image, Photo, Audio, Voice message, Attachment, Sticker, GIF, File, Call, Embed',
    enableMention: true,
    enableSlash: true,
    tagBgColor: '#0000ff',
    tagFgColor: '#ffffff',
    enableSystemEvent: true,
    enableSpoiler: true,
    stripSpoilerMarkers: true
  };
}

/* ============================================================================
 * 1. BỘ ĐỊNH DẠNG THÔNG MINH NHẬT KÝ TRÒ CHUYỆN (SMART CHAT FORMATTER)
 * ============================================================================ */

function getMentionRegex_() {
  try {
    return new RegExp('(^|[\\s(\\[{"\'.,;!?])(@[\\p{L}\\p{N}_.-]*[\\p{L}\\p{N}_])', 'gu');
  } catch (e) {
    return /(^|[\s(\[{"'.,;!?])(@[A-Za-z0-9_À-ỹ.-]*[A-Za-z0-9_À-ỹ])/g;
  }
}

function getSlashRegex_() {
  return /(^|[\s(\[{"'])(\/[A-Za-z0-9_-]+)/g;
}

function getReplyToRegex_() {
  return /(^|[\r\n])(\s*-\s*\(\s*Reply\s+to\s+)([^:()\r\n]+:)([^)\r\n]*\))/gi;
}

function getBareReplyRegex_() {
  return /(^|[\r\n])(\s*-\s*\(\s*)(Reply:)([^)\r\n]*\))/gi;
}

function getSmartLabelRegex_() {
  return /(^|[\r\n])(\s*-\s*\()([^:()\r\n]{1,40}:)([^)\r\n]+\))/g;
}

function getSystemEventRegex_() {
  return /^\s*(?:[-•*]\s+)?(.+?)\s+((?:used\s+\/[A-Za-z0-9_-]+|joined\s+the\s+server|added\s+(?:the\s+server|.+?\s+to\s+the\s+server)|left\s+the\s+server|boosted\s+the\s+server|pinned\s+a\s+message|started\s+a\s+call|changed\s+the\s+channel|created\s+a\s+thread).*)$/i;
}

function getSpoilerRegex_() {
  return /\|\|([^\r\n|]+?)\|\|/g;
}

function buildMediaRegex_(keywordsStr) {
  var raw = (keywordsStr || 'Video, Image, Photo, Audio, Voice message, Attachment, Sticker, GIF, File')
    .split(',')
    .map(function (s) { return s.trim(); })
    .filter(function (s) { return s.length > 0; });
  if (!raw.length) return null;
  var escaped = raw.map(escapeRegExp_);
  return new RegExp('\\((?:' + escaped.join('|') + ')\\)', 'gi');
}

function isReplyLabel_(labelText) {
  var norm = String(labelText || '').trim().toLowerCase();
  return norm === 'reply:' || norm.indexOf('reply to ') === 0;
}

/**
 * Quét & xem trước thống kê các thành phần trò chuyện tìm thấy trên Google Docs
 */
function previewChatFormat(opts) {
  try {
    var doc = DocumentApp.getActiveDocument();
    var segments = getTargetTextSegments_(doc, opts.scope || 'all', !!opts.includeHeaderFooter);
    if (segments.error) {
      return { success: false, message: segments.error };
    }

    var stats = {
      dates: 0,
      replies: 0,
      labels: 0,
      media: 0,
      mentions: 0,
      slashes: 0,
      systemEvents: 0,
      spoilers: 0
    };
    var samples = [];
    var MAX_SAMPLES = 30;
    var addSample = function (type, text) {
      if (samples.length < MAX_SAMPLES) {
        samples.push({ type: type, text: text });
      }
    };

    var dateRegex = buildDateRegex_(!!opts.allowSlashDateInput);
    var mediaRegex = opts.enableMedia ? buildMediaRegex_(opts.mediaKeywords) : null;
    var mentionRegex = getMentionRegex_();
    var slashRegex = getSlashRegex_();
    var replyToRegex = getReplyToRegex_();
    var bareReplyRegex = getBareReplyRegex_();
    var smartLabelRegex = getSmartLabelRegex_();
    var sysEventRegex = getSystemEventRegex_();
    var spoilerRegex = getSpoilerRegex_();

    for (var i = 0; i < segments.items.length; i++) {
      var seg = segments.items[i];
      var fullText = seg.textElement.getText();
      var slice = fullText.slice(seg.start, seg.end);
      var m;

      if (opts.enableDate) {
        dateRegex.lastIndex = 0;
        while ((m = dateRegex.exec(slice)) !== null) {
          stats.dates++;
          addSample('Ngày giờ', m[0] + ' → ' + formatDateOutput_(m[1], m[2], m[3], m[4], m[5], m[6], opts.dateTemplate));
        }
      }

      if (opts.enableReply) {
        replyToRegex.lastIndex = 0;
        while ((m = replyToRegex.exec(slice)) !== null) {
          stats.replies++;
          addSample('Reply', (m[2] + m[3] + m[4]).trim());
        }
        bareReplyRegex.lastIndex = 0;
        while ((m = bareReplyRegex.exec(slice)) !== null) {
          stats.replies++;
          addSample('Reply', (m[2] + m[3] + m[4]).trim());
        }
      }

      if (opts.enableSmartLabel) {
        smartLabelRegex.lastIndex = 0;
        while ((m = smartLabelRegex.exec(slice)) !== null) {
          if (isReplyLabel_(m[3])) continue;
          stats.labels++;
          addSample('Nhãn', (m[2] + m[3] + m[4]).trim());
        }
      }

      if (opts.enableMedia && mediaRegex) {
        mediaRegex.lastIndex = 0;
        while ((m = mediaRegex.exec(slice)) !== null) {
          stats.media++;
          addSample('Media', m[0]);
        }
      }

      if (opts.enableMention) {
        mentionRegex.lastIndex = 0;
        while ((m = mentionRegex.exec(slice)) !== null) {
          stats.mentions++;
          addSample('Mention', m[2]);
        }
      }

      if (opts.enableSlash) {
        slashRegex.lastIndex = 0;
        while ((m = slashRegex.exec(slice)) !== null) {
          stats.slashes++;
          addSample('Lệnh /', m[2]);
        }
      }

      if (opts.enableSystemEvent && seg.start === 0 && seg.end === fullText.length) {
        var sm = sysEventRegex.exec(fullText);
        if (sm && sm[1].trim().length <= 45 && !/^[\(\[]/.test(sm[1].trim())) {
          stats.systemEvents++;
          addSample('Sự kiện', '• ' + sm[1].trim() + ' ' + sm[2].trim());
        }
      }

      if (opts.enableSpoiler) {
        spoilerRegex.lastIndex = 0;
        while ((m = spoilerRegex.exec(slice)) !== null) {
          stats.spoilers++;
          addSample('Spoiler', m[0]);
        }
      }
    }

    var total = stats.dates + stats.replies + stats.labels + stats.media +
      stats.mentions + stats.slashes + stats.systemEvents + stats.spoilers;

    return {
      success: true,
      total: total,
      stats: stats,
      samples: samples
    };
  } catch (err) {
    return { success: false, message: 'Lỗi quét xem trước: ' + err.message };
  }
}

/**
 * Thực thi định dạng toàn bộ quy tắc trò chuyện trực tiếp trên Google Docs
 */
function formatChatInDoc(opts) {
  try {
    var doc = DocumentApp.getActiveDocument();
    var segments = getTargetTextSegments_(doc, opts.scope || 'all', !!opts.includeHeaderFooter);
    if (segments.error) {
      return { success: false, message: segments.error };
    }

    var stats = {
      dates: 0,
      replies: 0,
      labels: 0,
      media: 0,
      mentions: 0,
      slashes: 0,
      systemEvents: 0,
      spoilers: 0
    };

    var dateRegex = buildDateRegex_(!!opts.allowSlashDateInput);
    var dateTemplate = opts.dateTemplate || '({DD}/{MM}/{YYYY}; {HH}:{mm})';
    var spoilerRegex = getSpoilerRegex_();
    var sysEventRegex = getSystemEventRegex_();
    var replyToRegex = getReplyToRegex_();
    var bareReplyRegex = getBareReplyRegex_();
    var smartLabelRegex = getSmartLabelRegex_();
    var mediaRegex = opts.enableMedia ? buildMediaRegex_(opts.mediaKeywords) : null;
    var mentionRegex = getMentionRegex_();
    var slashRegex = getSlashRegex_();

    var tagBg = opts.tagBgColor || '#0000ff';
    var tagFg = opts.tagFgColor || '#ffffff';

    for (var i = 0; i < segments.items.length; i++) {
      var seg = segments.items[i];
      var textElem = seg.textElement;
      var fullText = textElem.getText();
      var segStart = seg.start;
      var segEnd = seg.end;
      var isFullElement = (segStart === 0 && segEnd === fullText.length);

      /* --- PHA 1: CÁC THAO TÁC THAY ĐỔI ĐỘ DÀI CHUỖI / CẤU TRÚC ĐOẠN --- */

      // 1A. Chuyển đổi ngày giờ [YYYY-MM-DD HH:mm:ss] -> (DD/MM/YYYY; HH:mm)
      if (opts.enableDate) {
        var dateMatches = findMatchesInSegment_(fullText, segStart, segEnd, dateRegex, false);
        var deltaLen = 0;
        for (var d = dateMatches.length - 1; d >= 0; d--) {
          var dm = dateMatches[d];
          var g = dm.groups;
          var formattedDate = formatDateOutput_(g[1], g[2], g[3], g[4], g[5], g[6], dateTemplate);
          replaceRangeWithFormatting_(textElem, dm.start, dm.end, formattedDate, {
            bold: opts.dateBold ? 'on' : 'off',
            italic: opts.dateItalic ? 'on' : 'off',
            underline: 'off'
          });
          deltaLen += (formattedDate.length - (dm.end - dm.start));
          stats.dates++;
        }
        if (dateMatches.length > 0) {
          fullText = textElem.getText();
          segEnd = isFullElement ? fullText.length : Math.min(fullText.length, segEnd + deltaLen);
        }
      }

      // 1B. Chuyển đổi Spoiler ||nội dung|| -> chữ đen trên nền đen
      if (opts.enableSpoiler) {
        var spMatches = findMatchesInSegment_(fullText, segStart, segEnd, spoilerRegex, false);
        var spDelta = 0;
        for (var s = spMatches.length - 1; s >= 0; s--) {
          var sm = spMatches[s];
          var inner = opts.stripSpoilerMarkers ? sm.groups[1] : sm.matchedText;
          replaceRangeWithFormatting_(textElem, sm.start, sm.end, inner, {
            foregroundColor: '#000000',
            backgroundColor: '#000000'
          });
          spDelta += (inner.length - (sm.end - sm.start));
          stats.spoilers++;
        }
        if (spMatches.length > 0) {
          fullText = textElem.getText();
          segEnd = isFullElement ? fullText.length : Math.min(fullText.length, segEnd + spDelta);
        }
      }

      // 1C. Sự kiện hệ thống -> Chuyển sang Bullet ListItem & In đậm NAME
      if (opts.enableSystemEvent && isFullElement) {
        var evMatch = sysEventRegex.exec(fullText);
        if (evMatch && evMatch[1].trim().length <= 45 && !/^[\(\[]/.test(evMatch[1].trim())) {
          var evName = evMatch[1].trim();
          var evRest = evMatch[2].trim();
          var cleanLine = evName + ' ' + evRest;
          var parentEl = textElem.getParent();

          if (parentEl && parentEl.getType() === DocumentApp.ElementType.PARAGRAPH) {
            var grandParent = parentEl.getParent();
            if (grandParent && grandParent.getType() === DocumentApp.ElementType.BODY_SECTION) {
              var body = grandParent.asBody();
              var childIdx = body.getChildIndex(parentEl);
              var attrs = parentEl.getAttributes();
              var listItem = body.insertListItem(childIdx, cleanLine);
              listItem.setGlyphType(DocumentApp.GlyphType.BULLET);
              if (attrs[DocumentApp.Attribute.FONT_FAMILY]) {
                listItem.editAsText().setFontFamily(attrs[DocumentApp.Attribute.FONT_FAMILY]);
              }
              if (attrs[DocumentApp.Attribute.FONT_SIZE]) {
                listItem.editAsText().setFontSize(attrs[DocumentApp.Attribute.FONT_SIZE]);
              }
              parentEl.removeFromParent();
              textElem = listItem.editAsText();
            } else {
              textElem.setText(cleanLine);
            }
          } else if (parentEl && parentEl.getType() === DocumentApp.ElementType.LIST_ITEM) {
            parentEl.asListItem().setGlyphType(DocumentApp.GlyphType.BULLET);
            if (fullText !== cleanLine) {
              textElem.setText(cleanLine);
            }
          }

          fullText = textElem.getText();
          segStart = 0;
          segEnd = fullText.length;
          if (evName.length > 0) {
            textElem.setBold(0, evName.length - 1, true);
            if (fullText.length > evName.length) {
              textElem.setBold(evName.length, fullText.length - 1, false);
            }
          }
          stats.systemEvents++;
        }
      }

      /* --- PHA 2: ÁP DỤNG ĐỊNH DẠNG INLINE (KHÔNG ĐỔI ĐỘ DÀI CHUỖI) --- */

      // 2A. Reply to NAME: Content
      if (opts.enableReply) {
        var rMatches = findMatchesInSegment_(fullText, segStart, segEnd, replyToRegex, false);
        for (var r = 0; r < rMatches.length; r++) {
          var rm = rMatches[r];
          var leadLen = rm.groups[1].length;
          var prefixLen = rm.groups[2].length;
          var nameLen = rm.groups[3].length;
          var lineStart = rm.start + leadLen;
          var lineEnd = rm.end - 1;

          // Cả dòng Reply: In nghiêng + Gạch chân (tắt đậm mặc định)
          textElem.setItalic(lineStart, lineEnd, true);
          textElem.setUnderline(lineStart, lineEnd, true);
          textElem.setBold(lineStart, lineEnd, false);

          // Riêng NAME: -> In đậm + In nghiêng + Gạch chân
          var nameStart = lineStart + prefixLen;
          var nameEnd = nameStart + nameLen - 1;
          if (nameEnd >= nameStart) {
            textElem.setBold(nameStart, nameEnd, true);
          }
          stats.replies++;
        }

        // Reply không có tên: - (Reply: - Original message was deleted)
        var brMatches = findMatchesInSegment_(fullText, segStart, segEnd, bareReplyRegex, false);
        for (var br = 0; br < brMatches.length; br++) {
          var brm = brMatches[br];
          var brLead = brm.groups[1].length;
          var brPre = brm.groups[2].length;
          var brWordLen = brm.groups[3].length;
          var bStart = brm.start + brLead;
          var bEnd = brm.end - 1;

          textElem.setItalic(bStart, bEnd, true);
          textElem.setUnderline(bStart, bEnd, true);
          textElem.setBold(bStart, bEnd, false);
          if (opts.boldBareReply && brWordLen > 0) {
            textElem.setBold(bStart + brPre, bStart + brPre + brWordLen - 1, true);
          }
          stats.replies++;
        }
      }

      // 2B. Nhãn thông minh: - (<Label>: <Content>) (VD: - (Translated: Test))
      if (opts.enableSmartLabel) {
        var lMatches = findMatchesInSegment_(fullText, segStart, segEnd, smartLabelRegex, false);
        for (var l = 0; l < lMatches.length; l++) {
          var lm = lMatches[l];
          if (isReplyLabel_(lm.groups[3])) continue;

          var lLead = lm.groups[1].length;
          var lPre = lm.groups[2].length;
          var lLabelLen = lm.groups[3].length;
          var lStart = lm.start + lLead;
          var lEnd = lm.end - 1;

          textElem.setItalic(lStart, lEnd, true);
          textElem.setUnderline(lStart, lEnd, true);
          textElem.setBold(lStart, lEnd, false);

          if (lLabelLen > 0) {
            textElem.setBold(lStart + lPre, lStart + lPre + lLabelLen - 1, true);
          }
          stats.labels++;
        }
      }

      // 2C. Thẻ Media: (Video), (Image), (Audio)...
      if (opts.enableMedia && mediaRegex) {
        var mMatches = findMatchesInSegment_(fullText, segStart, segEnd, mediaRegex, false);
        for (var k = 0; k < mMatches.length; k++) {
          var mm = mMatches[k];
          if (mm.end > mm.start) {
            textElem.setItalic(mm.start, mm.end - 1, true);
            textElem.setUnderline(mm.start, mm.end - 1, true);
            stats.media++;
          }
        }
      }

      // 2D. Mention @Name -> nền xanh, chữ trắng
      if (opts.enableMention) {
        var atMatches = findMatchesInSegment_(fullText, segStart, segEnd, mentionRegex, false);
        for (var a = 0; a < atMatches.length; a++) {
          var am = atMatches[a];
          var aStart = am.start + am.groups[1].length;
          var aEnd = aStart + am.groups[2].length - 1;
          if (aEnd >= aStart) {
            textElem.setBackgroundColor(aStart, aEnd, tagBg);
            textElem.setForegroundColor(aStart, aEnd, tagFg);
            stats.mentions++;
          }
        }
      }

      // 2E. Lệnh /slash -> nền xanh, chữ trắng
      if (opts.enableSlash) {
        var slMatches = findMatchesInSegment_(fullText, segStart, segEnd, slashRegex, false);
        for (var sl = 0; sl < slMatches.length; sl++) {
          var slm = slMatches[sl];
          var slStart = slm.start + slm.groups[1].length;
          var slEnd = slStart + slm.groups[2].length - 1;
          if (slEnd >= slStart) {
            textElem.setBackgroundColor(slStart, slEnd, tagBg);
            textElem.setForegroundColor(slStart, slEnd, tagFg);
            stats.slashes++;
          }
        }
      }
    }

    var parts = [];
    if (stats.dates) parts.push(stats.dates + ' ngày giờ');
    if (stats.replies) parts.push(stats.replies + ' Reply');
    if (stats.labels) parts.push(stats.labels + ' nhãn');
    if (stats.media) parts.push(stats.media + ' thẻ media');
    if (stats.mentions) parts.push(stats.mentions + ' @mention');
    if (stats.slashes) parts.push(stats.slashes + ' /slash');
    if (stats.systemEvents) parts.push(stats.systemEvents + ' sự kiện');
    if (stats.spoilers) parts.push(stats.spoilers + ' spoiler');

    var msg = parts.length
      ? 'Đã định dạng: ' + parts.join(', ') + '.'
      : 'Không tìm thấy mẫu trò chuyện nào phù hợp trong phạm vi đã chọn.';

    return {
      success: true,
      stats: stats,
      message: msg
    };
  } catch (err) {
    return { success: false, message: 'Lỗi định dạng Chat: ' + err.message };
  }
}

/**
 * Áp dụng nhanh 1 kiểu định dạng riêng lên đoạn đang bôi đen trong Google Docs
 */
function applyQuickStyleToSelection(styleType, opts) {
  try {
    var doc = DocumentApp.getActiveDocument();
    var segments = getTargetTextSegments_(doc, 'selection', false);
    if (segments.error) {
      return { success: false, message: segments.error };
    }
    if (!segments.items.length) {
      return { success: false, message: 'Vùng chọn không chứa văn bản.' };
    }

    var tagBg = (opts && opts.tagBgColor) || '#0000ff';
    var tagFg = (opts && opts.tagFgColor) || '#ffffff';
    var count = 0;

    for (var i = 0; i < segments.items.length; i++) {
      var seg = segments.items[i];
      var t = seg.textElement;
      if (seg.end <= seg.start) continue;
      var s = seg.start;
      var e = seg.end - 1;

      if (styleType === 'tag') {
        t.setBackgroundColor(s, e, tagBg);
        t.setForegroundColor(s, e, tagFg);
        count++;
      } else if (styleType === 'spoiler') {
        t.setBackgroundColor(s, e, '#000000');
        t.setForegroundColor(s, e, '#000000');
        count++;
      } else if (styleType === 'media') {
        t.setItalic(s, e, true);
        t.setUnderline(s, e, true);
        count++;
      } else if (styleType === 'reply_label') {
        t.setItalic(s, e, true);
        t.setUnderline(s, e, true);
        t.setBold(s, e, false);
        var slice = t.getText().slice(s, seg.end);
        // Nếu có "Reply to NAME:" thì đậm NAME:, nếu có "(Label:" thì đậm Label:
        var mReply = /(Reply\s+to\s+)([^:()\r\n]+:)/i.exec(slice);
        if (mReply) {
          var ns = s + mReply.index + mReply[1].length;
          t.setBold(ns, ns + mReply[2].length - 1, true);
        } else {
          var mLbl = /(\()([^:()\r\n]+:)/.exec(slice);
          if (mLbl && !isReplyLabel_(mLbl[2])) {
            var ls = s + mLbl.index + mLbl[1].length;
            t.setBold(ls, ls + mLbl[2].length - 1, true);
          }
        }
        count++;
      } else if (styleType === 'clear_style') {
        t.setBold(s, e, false);
        t.setItalic(s, e, false);
        t.setUnderline(s, e, false);
        t.setBackgroundColor(s, e, null);
        t.setForegroundColor(s, e, '#000000');
        count++;
      }
    }

    return {
      success: true,
      message: 'Đã áp dụng định dạng nhanh cho ' + count + ' đoạn đang chọn!'
    };
  } catch (err) {
    return { success: false, message: 'Lỗi định dạng nhanh: ' + err.message };
  }
}

/* ============================================================================
 * 2. TÌM & THAY THẾ NÂNG CAO (ADVANCED FIND & REPLACE)
 * ============================================================================ */

function previewFind(params) {
  try {
    validateFindParams_(params);
    var doc = DocumentApp.getActiveDocument();
    var segments = getTargetTextSegments_(doc, params.scope, params.includeHeaderFooter);
    if (segments.error) {
      return { success: false, message: segments.error };
    }

    var regex = buildRegex_(params.findText, {
      useRegex: !!params.useRegex,
      matchCase: !!params.matchCase
    });

    var replaceTemplate = prepareReplaceString_(params.replaceText || '', !!params.interpretEscapes);
    var totalMatches = 0;
    var samples = [];
    var MAX_SAMPLES = 25;

    for (var i = 0; i < segments.items.length; i++) {
      var seg = segments.items[i];
      var fullText = seg.textElement.getText();
      var matches = findMatchesInSegment_(fullText, seg.start, seg.end, regex, !!params.wholeWord);

      for (var j = 0; j < matches.length; j++) {
        var m = matches[j];
        totalMatches++;

        if (samples.length < MAX_SAMPLES) {
          var ctxStart = Math.max(0, m.start - 20);
          var ctxEnd = Math.min(fullText.length, m.end + 20);
          var repPreview = computeReplacement_(m, replaceTemplate, !!params.useRegex);
          samples.push({
            before: (ctxStart > 0 ? '…' : '') + fullText.slice(ctxStart, m.start),
            match: m.matchedText,
            after: fullText.slice(m.end, ctxEnd) + (ctxEnd < fullText.length ? '…' : ''),
            replacement: repPreview
          });
        }
      }
    }

    return {
      success: true,
      count: totalMatches,
      samples: samples
    };
  } catch (err) {
    return { success: false, message: 'Lỗi tìm kiếm: ' + err.message };
  }
}

function highlightMatches(params) {
  try {
    validateFindParams_(params);
    var doc = DocumentApp.getActiveDocument();
    var segments = getTargetTextSegments_(doc, params.scope, params.includeHeaderFooter);
    if (segments.error) {
      return { success: false, message: segments.error };
    }

    var regex = buildRegex_(params.findText, {
      useRegex: !!params.useRegex,
      matchCase: !!params.matchCase
    });
    var color = params.highlightColor || '#fef08a';
    var totalMatches = 0;

    for (var i = 0; i < segments.items.length; i++) {
      var seg = segments.items[i];
      var fullText = seg.textElement.getText();
      var matches = findMatchesInSegment_(fullText, seg.start, seg.end, regex, !!params.wholeWord);

      for (var j = 0; j < matches.length; j++) {
        var m = matches[j];
        if (m.end > m.start) {
          seg.textElement.setBackgroundColor(m.start, m.end - 1, color);
          totalMatches++;
        }
      }
    }

    return {
      success: true,
      count: totalMatches,
      message: 'Đã tô sáng ' + totalMatches + ' kết quả khớp.'
    };
  } catch (err) {
    return { success: false, message: 'Lỗi tô sáng: ' + err.message };
  }
}

function clearHighlights(params) {
  try {
    var doc = DocumentApp.getActiveDocument();
    var segments = getTargetTextSegments_(doc, params.scope, params.includeHeaderFooter);
    if (segments.error) {
      return { success: false, message: segments.error };
    }

    var hasQuery = params.findText && params.findText.length > 0;
    var regex = hasQuery
      ? buildRegex_(params.findText, {
          useRegex: !!params.useRegex,
          matchCase: !!params.matchCase
        })
      : null;

    var count = 0;
    for (var i = 0; i < segments.items.length; i++) {
      var seg = segments.items[i];
      var fullText = seg.textElement.getText();
      if (!fullText.length) continue;

      if (hasQuery) {
        var matches = findMatchesInSegment_(fullText, seg.start, seg.end, regex, !!params.wholeWord);
        for (var j = 0; j < matches.length; j++) {
          var m = matches[j];
          if (m.end > m.start) {
            seg.textElement.setBackgroundColor(m.start, m.end - 1, null);
            count++;
          }
        }
      } else if (seg.end > seg.start) {
        seg.textElement.setBackgroundColor(seg.start, seg.end - 1, null);
        count++;
      }
    }

    return {
      success: true,
      count: count,
      message: hasQuery
        ? 'Đã xóa tô sáng của ' + count + ' kết quả khớp.'
        : 'Đã xóa toàn bộ màu tô sáng trong phạm vi đã chọn.'
    };
  } catch (err) {
    return { success: false, message: 'Lỗi xóa tô sáng: ' + err.message };
  }
}

function executeFindReplace(params) {
  try {
    validateFindParams_(params);
    var doc = DocumentApp.getActiveDocument();
    var segments = getTargetTextSegments_(doc, params.scope, params.includeHeaderFooter);
    if (segments.error) {
      return { success: false, message: segments.error };
    }

    var regex = buildRegex_(params.findText, {
      useRegex: !!params.useRegex,
      matchCase: !!params.matchCase
    });

    var replaceTemplate = prepareReplaceString_(params.replaceText || '', !!params.interpretEscapes);
    var formatting = params.formatting || {};
    var totalReplaced = 0;

    for (var i = 0; i < segments.items.length; i++) {
      var seg = segments.items[i];
      var textElem = seg.textElement;
      var fullText = textElem.getText();
      var matches = findMatchesInSegment_(fullText, seg.start, seg.end, regex, !!params.wholeWord);

      if (!matches.length) continue;

      for (var j = matches.length - 1; j >= 0; j--) {
        var m = matches[j];
        var replacement = computeReplacement_(m, replaceTemplate, !!params.useRegex);
        replaceRangeWithFormatting_(textElem, m.start, m.end, replacement, formatting);
        totalReplaced++;
      }
    }

    return {
      success: true,
      count: totalReplaced,
      message: 'Đã thay thế thành công ' + totalReplaced + ' vị trí.'
    };
  } catch (err) {
    return { success: false, message: 'Lỗi thay thế: ' + err.message };
  }
}

/* ============================================================================
 * 3. CHÈN VĂN BẢN CÓ ĐỊNH DẠNG (GỒM BULLET, MÀU NỀN, SPOILER) VÀO DOCS
 * ============================================================================ */

/**
 * @param {Array<{isBullet:boolean, runs:Array<{text:string, bold:boolean, italic:boolean, underline:boolean, fontFamily:string, fontSize:number, fg:string, bg:string}>}>} blocks
 */
function insertStructuredContent(blocks) {
  try {
    if (!blocks || !blocks.length) {
      return { success: false, message: 'Không có nội dung để chèn vào Google Docs.' };
    }

    var doc = DocumentApp.getActiveDocument();
    var body = doc.getBody();
    var cursor = doc.getCursor();
    var insertIndex = -1;

    if (cursor) {
      var curEl = cursor.getElement();
      while (curEl && curEl.getParent() && curEl.getParent().getType() !== DocumentApp.ElementType.BODY_SECTION) {
        curEl = curEl.getParent();
      }
      if (curEl && curEl.getParent() && curEl.getParent().getType() === DocumentApp.ElementType.BODY_SECTION) {
        insertIndex = body.getChildIndex(curEl) + 1;
      }
    }

    for (var pIdx = 0; pIdx < blocks.length; pIdx++) {
      var block = blocks[pIdx];
      var runs = block.runs || [];
      var targetEl;

      if (block.isBullet) {
        if (insertIndex >= 0) {
          targetEl = body.insertListItem(insertIndex, '');
          insertIndex++;
        } else {
          targetEl = body.appendListItem('');
        }
        targetEl.setGlyphType(DocumentApp.GlyphType.BULLET);
      } else {
        if (insertIndex >= 0) {
          targetEl = body.insertParagraph(insertIndex, '');
          insertIndex++;
        } else {
          targetEl = body.appendParagraph('');
        }
      }

      if (!runs.length) continue;

      var textObj = targetEl.editAsText();
      var fullStr = '';
      for (var r = 0; r < runs.length; r++) {
        fullStr += runs[r].text;
      }
      if (!fullStr.length) continue;
      textObj.setText(fullStr);

      var offset = 0;
      for (var k = 0; k < runs.length; k++) {
        var run = runs[k];
        var len = run.text.length;
        if (len > 0) {
          var endIdx = offset + len - 1;
          textObj.setBold(offset, endIdx, !!run.bold);
          textObj.setItalic(offset, endIdx, !!run.italic);
          textObj.setUnderline(offset, endIdx, !!run.underline);
          if (run.fontFamily) {
            textObj.setFontFamily(offset, endIdx, run.fontFamily);
          }
          if (run.fontSize && !isNaN(Number(run.fontSize))) {
            textObj.setFontSize(offset, endIdx, Number(run.fontSize));
          }
          if (run.fg) {
            textObj.setForegroundColor(offset, endIdx, run.fg);
          }
          if (run.bg) {
            textObj.setBackgroundColor(offset, endIdx, run.bg);
          }
          offset += len;
        }
      }
    }

    return {
      success: true,
      message: 'Đã chèn ' + blocks.length + ' dòng trò chuyện kèm đầy đủ định dạng vào Google Docs!'
    };
  } catch (err) {
    return { success: false, message: 'Lỗi chèn vào Docs: ' + err.message };
  }
}

/* ============================================================================
 * CÁC HÀM TIỆN ÍCH NỘI BỘ (HELPERS)
 * ============================================================================ */

function buildDateRegex_(allowSlashInput) {
  if (allowSlashInput) {
    return /\[(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\]/g;
  }
  return /\[(\d{4})-(\d{1,2})-(\d{1,2})\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\]/g;
}

function formatDateOutput_(year, month, day, hour, minute, second, template) {
  var pad = function (val) {
    return String(val || '00').padStart(2, '0');
  };
  var tpl = template || '({DD}/{MM}/{YYYY}; {HH}:{mm})';
  return tpl
    .replace(/\{DD\}/g, pad(day))
    .replace(/\{MM\}/g, pad(month))
    .replace(/\{YYYY\}/g, String(year))
    .replace(/\{HH\}/g, pad(hour))
    .replace(/\{mm\}/g, pad(minute))
    .replace(/\{ss\}/g, pad(second));
}

function validateFindParams_(params) {
  if (!params || !params.findText || !params.findText.length) {
    throw new Error('Vui lòng nhập từ khóa hoặc mẫu cần tìm.');
  }
}

function escapeRegExp_(str) {
  return str.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function buildRegex_(pattern, opts) {
  var source = opts.useRegex ? pattern : escapeRegExp_(pattern);
  var flags = opts.matchCase ? 'g' : 'gi';
  try {
    return new RegExp(source, flags);
  } catch (e) {
    throw new Error('Biểu thức Regex không hợp lệ: ' + e.message);
  }
}

function prepareReplaceString_(str, interpretEscapes) {
  if (!interpretEscapes) return str;
  return str
    .replace(/\\n/g, '\n')
    .replace(/\\t/g, '\t')
    .replace(/\\r/g, '\r');
}

function isWordChar_(ch) {
  if (!ch) return false;
  try {
    return /[\p{L}\p{N}_]/u.test(ch);
  } catch (e) {
    return /[A-Za-z0-9_À-ỹ]/.test(ch);
  }
}

function findMatchesInSegment_(fullText, segStart, segEnd, regex, wholeWord) {
  var results = [];
  regex.lastIndex = 0;
  var m;

  while ((m = regex.exec(fullText)) !== null) {
    if (m[0].length === 0) {
      regex.lastIndex++;
      continue;
    }
    var mStart = m.index;
    var mEnd = mStart + m[0].length;

    if (mStart >= segStart && mEnd <= segEnd) {
      var passWholeWord = true;
      if (wholeWord) {
        var prevCh = mStart > 0 ? fullText.charAt(mStart - 1) : '';
        var nextCh = mEnd < fullText.length ? fullText.charAt(mEnd) : '';
        if (isWordChar_(prevCh) || isWordChar_(nextCh)) {
          passWholeWord = false;
        }
      }
      if (passWholeWord) {
        results.push({
          start: mStart,
          end: mEnd,
          matchedText: m[0],
          groups: m
        });
      }
    }
  }
  return results;
}

function computeReplacement_(matchObj, replaceTemplate, useRegex) {
  if (!useRegex) {
    return replaceTemplate;
  }
  return replaceTemplate.replace(/\$(?:\$|&|(\d{1,2}))/g, function (token, groupNum) {
    if (token === '$$') return '$';
    if (token === '$&') return matchObj.matchedText;
    var idx = Number(groupNum);
    if (idx > 0 && idx < matchObj.groups.length) {
      return matchObj.groups[idx] !== undefined ? matchObj.groups[idx] : '';
    }
    return token;
  });
}

function replaceRangeWithFormatting_(textElem, start, end, replacement, formatting) {
  var originalLen = textElem.getText().length;

  if (replacement.length === 0) {
    if (start === 0 && end >= originalLen) {
      textElem.setText('');
    } else if (end > start) {
      textElem.deleteText(start, end - 1);
    }
    return;
  }

  textElem.insertText(start, replacement);
  var deleteStart = start + replacement.length;
  var deleteEnd = end + replacement.length - 1;
  if (deleteEnd >= deleteStart) {
    textElem.deleteText(deleteStart, deleteEnd);
  }

  var fmtStart = start;
  var fmtEnd = start + replacement.length - 1;
  applyFormattingRange_(textElem, fmtStart, fmtEnd, formatting);
}

function applyFormattingRange_(textElem, start, end, fmt) {
  if (!fmt || end < start) return;

  if (fmt.bold === 'on') textElem.setBold(start, end, true);
  else if (fmt.bold === 'off') textElem.setBold(start, end, false);

  if (fmt.italic === 'on') textElem.setItalic(start, end, true);
  else if (fmt.italic === 'off') textElem.setItalic(start, end, false);

  if (fmt.underline === 'on') textElem.setUnderline(start, end, true);
  else if (fmt.underline === 'off') textElem.setUnderline(start, end, false);

  if (fmt.fontFamily) {
    textElem.setFontFamily(start, end, fmt.fontFamily);
  }
  if (fmt.fontSize && !isNaN(Number(fmt.fontSize))) {
    textElem.setFontSize(start, end, Number(fmt.fontSize));
  }
  if (fmt.foregroundColor) {
    textElem.setForegroundColor(start, end, fmt.foregroundColor);
  }
  if (fmt.backgroundColor) {
    textElem.setBackgroundColor(start, end, fmt.backgroundColor);
  }
}

function getTargetTextSegments_(doc, scope, includeHeaderFooter) {
  var items = [];

  if (scope === 'selection') {
    var selection = doc.getSelection();
    if (!selection) {
      return {
        items: [],
        error: 'Bạn chưa bôi đen đoạn văn bản nào trên Google Docs. Hãy chọn văn bản trước hoặc đổi phạm vi sang Toàn bộ tài liệu.'
      };
    }

    var rangeElements = selection.getRangeElements();
    for (var i = 0; i < rangeElements.length; i++) {
      var re = rangeElements[i];
      var el = re.getElement();
      if (re.isPartial()) {
        if (el.getType() === DocumentApp.ElementType.TEXT) {
          var txt = el.asText();
          items.push({
            textElement: txt,
            start: re.getStartOffset(),
            end: re.getEndOffsetInclusive() + 1
          });
        }
      } else {
        collectTextElements_(el, items);
      }
    }
    return { items: items };
  }

  collectTextElements_(doc.getBody(), items);
  if (includeHeaderFooter) {
    var header = doc.getHeader();
    if (header) collectTextElements_(header, items);
    var footer = doc.getFooter();
    if (footer) collectTextElements_(footer, items);
  }

  return { items: items };
}

function collectTextElements_(element, outList) {
  if (!element) return;
  var type = element.getType();
  if (type === DocumentApp.ElementType.TEXT) {
    var txt = element.asText();
    var len = txt.getText().length;
    if (len > 0) {
      outList.push({
        textElement: txt,
        start: 0,
        end: len
      });
    }
    return;
  }

  if (typeof element.getNumChildren === 'function') {
    var count = element.getNumChildren();
    for (var i = 0; i < count; i++) {
      collectTextElements_(element.getChild(i), outList);
    }
  }
}
