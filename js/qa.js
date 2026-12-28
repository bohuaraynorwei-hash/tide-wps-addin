/**
 * Quality checks for a localization batch.
 *
 * Every check is deterministic and explainable: no model, no heuristics that
 * cannot be traced to a rule. Each finding names the rule that fired, because a
 * reviewer has to be able to disagree with a specific claim.
 */
(function (root) {
  'use strict';

  var SEVERITY_ORDER = { high: 0, medium: 1, low: 2 };
  var numberWords = typeof module !== 'undefined' && module.exports && typeof require === 'function'
    ? require('./number-words.js') : root.TideNumberWords;

  // The pane translates Chinese sources; callers can override via sourceLang.
  var DEFAULT_SOURCE_LANG = 'zh-CN';

  function cjk(text) {
    return /[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]/.test(String(text || ''));
  }

  // Only conventions confirmed for a specific project/region take part in a
  // numeric verdict. Anything else stays unconfirmed and gets reported as
  // needing a human decision instead of being guessed.
  var NUMBER_CONVENTIONS = {
    'zh': { group: ',', decimal: '.' },
    'zh-cn': { group: ',', decimal: '.' },
    'zh-tw': { group: ',', decimal: '.' },
    'en': { group: ',', decimal: '.' },
    'en-us': { group: ',', decimal: '.' },
    'en-gb': { group: ',', decimal: '.' },
    'ja': { group: ',', decimal: '.' },
    'ja-jp': { group: ',', decimal: '.' },
    'ko': { group: ',', decimal: '.' },
    'ko-kr': { group: ',', decimal: '.' },
    'pt-br': { group: '.', decimal: ',' }
  };

  // Exact code only. A language root is not evidence: pt-PT, ru-RU or fr-FR
  // group differently (spaces) and must not inherit pt-BR's dotted groups.
  function numberConvention(lang) {
    var code = String(lang || '').trim().toLowerCase();
    if (!code) return null;
    return NUMBER_CONVENTIONS[code] || null;
  }

  // Read one token under a convention.
  //   value      what to compare
  //   ambiguous  separators present but the convention is not confirmed, so no
  //              numeric verdict is possible (even when both sides look equal)
  function readNumber(token, conv) {
    var text = String(token || '');
    var percent = /%$/.test(text) ? '%' : '';
    if (percent) text = text.slice(0, -1);
    var dots = (text.match(/\./g) || []).length;
    var commas = (text.match(/,/g) || []).length;
    if (!dots && !commas) return { value: text + percent, ambiguous: false };
    if (!conv) return { value: text + percent, ambiguous: true };
    var group = conv.group;
    var decimal = conv.decimal;
    // Repeated legal groups are allowed: 1,234,567 / 1.234.567 / 1.234.567,89.
    var grouped = new RegExp('^\\d{1,3}(?:\\' + group + '\\d{3})+$');
    var decimalOnly = new RegExp('^\\d+\\' + decimal + '\\d+$');
    var both = new RegExp('^\\d{1,3}(?:\\' + group + '\\d{3})+\\' + decimal + '\\d+$');
    var digits;
    if (both.test(text)) {
      digits = text.split(group).join('').replace(decimal, '.');
    } else if (decimalOnly.test(text)) {
      digits = text.replace(decimal, '.');
    } else if (grouped.test(text)) {
      digits = text.split(group).join('');
    } else {
      // Does not fit this locale's grammar: a version number, an id, or a typo.
      // Compare literally rather than inventing a numeric reading.
      return { value: text + percent, ambiguous: false };
    }
    if (digits.indexOf('.') > -1) digits = digits.replace(/0+$/, '').replace(/\.$/, '');
    return { value: digits + percent, ambiguous: false };
  }

  // Placeholders, tags and ids must not enter the numeric comparison.
  function maskNonNumbers(text) {
    return String(text || '')
      .replace(/\{[^{}]*\}/g, ' ')
      .replace(/\$\{[^{}]*\}/g, ' ')
      .replace(/%\d*\$?[sdifx]/gi, ' ')
      .replace(/\$\d+/g, ' ')
      .replace(/<[^<>]*>/g, ' ')
      .replace(/\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b/gi, ' ');
  }

  function readNumbers(text, conv) {
    // Normalise the glyphs, leaving separator interpretation to readNumber.
    var masked = maskNonNumbers(String(text || '')
      .replace(/([０-９])([．，])(?=[０-９])/g, function (_, digit, mark) {
        return digit + (mark === '．' ? '.' : ',');
      })
      .replace(/[０-９％]/g, function (s) { return String.fromCharCode(s.charCodeAt(0) - 0xFEE0); })
      .replace(/[๐-๙]/g, function (s) { return String(s.charCodeAt(0) - 0x0E50); }));
    var tokens = masked.match(/\d+(?:[.,]\d+)*%?/g) || [];
    var values = [];
    var ambiguous = [];
    tokens.forEach(function (token) {
      var read = readNumber(token, conv);
      values.push(read.value);
      if (read.ambiguous) ambiguous.push(token);
    });
    return { values: values.sort(), ambiguous: ambiguous, masked: masked };
  }

  function sameMultiset(a, b) {
    if (a.length !== b.length) return false;
    for (var i = 0; i < a.length; i += 1) if (a[i] !== b[i]) return false;
    return true;
  }

  // Terms are checked in the direction that matters: a source term present in
  // the source must have its approved target in the translation.
  function terminologyMisses(source, target, terms) {
    var misses = [];
    (terms || []).forEach(function (term) {
      var zh = String(term.zh || '');
      var en = String(term.en || '');
      if (!zh || !en || term.status === 'needs_review') return;
      if (source.indexOf(zh) === -1) return;
      // Accept inflected forms: "Hook" is satisfied by "hooked" / "hooks".
      var present = root.TideMorph
        ? root.TideMorph.containsPhrase(target, en)
        : target.toLowerCase().indexOf(en.toLowerCase()) > -1;
      if (!present) {
        misses.push({ zh: zh, en: en });
      }
    });
    return misses;
  }

  // Full-width block plus CJK punctuation: any of these in a Latin/Cyrillic/
  // Korean/Thai target means the translator left the source marks in place.
  var FULLWIDTH = /[\u3000-\u303F\uFF01-\uFF60]/;
  var LATIN_LETTER = 'A-Za-z\u00C0-\u024F\u0400-\u04FF';

  // Tags, placeholders and printf specifiers are structure, not punctuation.
  // Replace with a non-space sentinel: masking with spaces used to fabricate
  // " ." sequences (tag + period), which then tripped the stray-space rule.
  function maskDecorations(text) {
    return String(text)
      .replace(/\b(?:https?:\/\/|www\.)\S+/gi, '\u0001')   // URLs contain ':' and '.'
      .replace(/\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b/g, '\u0001')
      .replace(/\b[\w-]+\.(?:txt|json|md|js|css|html|png|jpg|jpeg|pdf|xlsx|csv|xml)\b/gi, '\u0001')
      .replace(/<[^>]*>/g, '\u0001')
      .replace(/\{\d+\}/g, '\u0001')
      .replace(/%[sdif]/g, '\u0001');
  }

  /**
   * Language-specific punctuation and spacing rules. Each finding names the
   * rule, because these are mechanical checks a translator may still override.
   */
  // Shape-based abbreviation detection: no fixed word list. A period belongs to
  // an abbreviation when the token before it is an initial (J.), carries inner
  // dots (U.S.A, e.g), is a short capitalised form (Mr, Dr, No, St, Jan) or a
  // short lowercase form (vs, etc). Everything else is treated as a sentence end.
  function looksLikeAbbreviation(token) {
    if (!token) return false;
    if (/^[A-Z]$/.test(token)) return true;
    if (token.indexOf('.') > -1) return true;
    if (/^[A-Z][A-Za-z0-9]{0,2}$/.test(token)) return true;
    if (/^[a-z]{1,3}$/.test(token)) return true;
    return false;
  }

  function maskAbbreviations(text) {
    return text.replace(/\b([A-Za-z][A-Za-z0-9]*(?:\.[A-Za-z]+)*)\./g, function (whole, token) {
      return looksLikeAbbreviation(token) ? '\u0001' : whole;
    });
  }

  function punctuationFormat(target, lang) {
    var out = [];
    var text = maskDecorations(target);
    if (!text.trim()) return out;

    // Chinese and Japanese are the only targets that legitimately use full-width
    // punctuation; Korean and Thai use ASCII marks even though they are CJK-adjacent.
    var usesFullwidth = lang.code === 'zh' || lang.code === 'ja';
    var full = text.match(FULLWIDTH);
    if (!usesFullwidth && full) {
      out.push(['medium', '译文出现全角字符，该语言应使用半角标点', [full[0]]]);
    }

    if (lang.asciiInCJK) {
      var ascii = text.match(/[,.;:!?]/);
      if (/[\u3400-\u9fff][,.;:!?]/.test(text) || /[,.;:!?][\u3400-\u9fff]/.test(text)) {
        out.push(['low', '中日文句中使用半角标点，应改用全角', ascii ? [ascii[0]] : []]);
      }
    }

    if (lang.spaceAfter) {
      // "word,punct" with a letter immediately after the mark.
      var LETTER_ANY = LATIN_LETTER + '\\uAC00-\\uD7A3';
      var afterMark = new RegExp('[,;:!?](?=[' + LETTER_ANY + '])');
      var glued = text.match(afterMark);
      if (glued) {
        out.push(['medium', '标点符号后缺少空格', [glued[0]]]);
      }
      // Sentence punctuation glued to the next capital, including quoted or
      // ellipsis endings; abbreviations such as "e.g." are masked out first.
      // A leading ellipsis is punctuation, not a sentence end: "…Next" at the
      // start of a string is legitimate, while "Wait...And" is still checked.
      var noAbbrev = maskAbbreviations(text.replace(/(^|\s)(?:\.{3,}|\u2026)/g, '$1\u0001'));
      var gluedSentence = noAbbrev.match(/[^0-9][.!?\u2026]["\u201D\u00BB]?(?=[A-Z\u00C0-\u00DD])/);
      if (gluedSentence) {
        var mark = gluedSentence[0].match(/[.!?\u2026]/);
        out.push(['low', '句号后缺少空格', mark ? [mark[0]] : ['.']]);
      }
      // Space before a comma or period is never right in these languages.
      var stray = text.match(/\s+([,.])/);
      if (stray) {
        out.push(['low', '逗号或句号前多了空格', [stray[1]]]);
      }
    }

    if (lang.spaceBefore) {
      // French: ; : ! ? » take a space (or narrow no-break space) before them.
      var before = text.match(/[^\s\u00A0\u202F]([;:!?»])/);
      if (before) {
        out.push(['medium', '法语标点前需要空格（; : ! ? »）', [before[1]]]);
      } else if (/([ \t])[;:!?»]/.test(text)) {
        // A plain space is not a no-break space: the mark can start a line.
        var plain = text.match(/([ \t])([;:!?»])/);
        out.push(['low', '法语标点前建议使用不换行空格（NBSP）', plain ? [plain[2]] : []]);
      }
      if (/«[^\s\u00A0\u202F]/.test(text)) {
        out.push(['low', '法语的「«」后需要空格', ['«']]);
      }
      var strayFr = text.match(/\s+([,.])/);
      if (strayFr) {
        out.push(['low', '逗号或句号前不应有空格', [strayFr[1]]]);
      }
    }

    return out;
  }

  function withFindings(findings, row, category, severity, message, highlights) {
    findings.push({
      row: row.row,
      sheet: row.sheet || '',
      category: category,
      severity: severity,
      message: message,
      highlight: highlights || [],
      source: row.source,
      target: row.target
    });
  }

  function checkRow(row, terms, options) {
    var opts = options || {};
    var lang = (root.TideLangs ? root.TideLangs.get(opts.lang || 'en') : null) ||
      { cjk: false, final: /[.!?]$/, wrong: /[。，、；：？！]/ };
    var findings = [];
    var source = String(row.source || '');
    var target = String(row.target || '');

    if (!target.trim()) {
      withFindings(findings, row, 'empty', 'high', '空译文');
      return findings;
    }

    if (target === source && cjk(target)) {
      withFindings(findings, row, 'untranslated', 'high', '译文与原文相同');
    }

    // Placeholder QA is opt-in: it only runs when the punctuation panel's
    // 「占位符」button is active.
    if (opts.checkPlaceholders) {
      if (root.TideEngine) {
        var tokens = root.TideEngine.checkTokens(source, target);
        if (!tokens.ok) {
          var detail = [];
          if (tokens.missing.length) detail.push('缺 ' + tokens.missing.join(' '));
          if (tokens.extra.length) detail.push('多 ' + tokens.extra.join(' '));
          withFindings(findings, row, 'placeholder', 'high',
            '占位符不一致：' + detail.join('，'), tokens.missing.concat(tokens.extra));
        }
      }

      var literalNewlines = function (text) { return (String(text).match(/\\n/g) || []).length; };
      var realNewlines = function (text) { return (String(text).match(/\n/g) || []).length; };
      var sourceNl = literalNewlines(source);
      var targetNl = literalNewlines(target);
      var sourceReal = realNewlines(source);
      var targetReal = realNewlines(target);

      // A different way of writing the same line break is not a different
      // number of breaks. Compare totals first, so 2 literal \n against 1 real
      // newline is reported as the count error it is.
      var sourceNlCount = sourceNl + sourceReal;
      var targetNlCount = targetNl + targetReal;
      var counts = function (literal, real) {
        return '（\\n ' + literal + '，实际换行 ' + real + '）';
      };

      if (sourceNlCount !== targetNlCount) {
        withFindings(findings, row, 'placeholder', 'high',
          '换行符总数不一致：原文 ' + sourceNlCount + counts(sourceNl, sourceReal) +
          '，译文 ' + targetNlCount + counts(targetNl, targetReal), ['\\n']);
      } else if (sourceNl !== targetNl || sourceReal !== targetReal) {
        // Same total, different mix of literal and real breaks: one medium
        // finding in either direction. The old check only fired when one side
        // was pure literal and the other pure real, so a mixed side slipped
        // through as two high findings (or none).
        withFindings(findings, row, 'placeholder', 'medium',
          '换行符表示不一致：总数相同（' + sourceNlCount + '），原文' + counts(sourceNl, sourceReal) +
          '，译文' + counts(targetNl, targetReal), []);
      }

      var colorRe = /<\/?color[^>]*>/gi;
      var sourceColor = (source.match(colorRe) || []).length;
      var targetColor = (target.match(colorRe) || []).length;
      if (sourceColor !== targetColor && (!root.TideEngine || tokens.ok)) {
        withFindings(findings, row, 'placeholder', 'high',
          '颜色代码数量不一致：原文 ' + sourceColor + '，译文 ' + targetColor, ['color']);
      }
    }

    // Each side is read with its own convention: the source is Chinese unless
    // the caller says otherwise, the target follows opts.lang.
    var sourceConv = numberConvention(opts.sourceLang || DEFAULT_SOURCE_LANG);
    var targetConv = numberConvention(opts.lang);
    var sourceRead = readNumbers(source, sourceConv);
    var targetRead = readNumbers(target, targetConv);
    if (sourceRead.ambiguous.length || targetRead.ambiguous.length) {
      // Separators present, convention unknown: identical text is not evidence
      // of an identical value (1.234 is 1234 in pt-BR and 1.234 in zh-CN).
      withFindings(findings, row, 'number', 'low',
        '数字约定未确认，需人工核对：原文 [' + sourceRead.values.join(' ') +
        ']，译文 [' + targetRead.values.join(' ') + ']（含歧义分隔符 ' +
        sourceRead.ambiguous.concat(targetRead.ambiguous).join(' ') + '）');
    } else if (sourceRead.values.length || targetRead.values.length) {
      // Preserve digit-only verdicts, including ambiguity. Try words only for
      // an actual unmatched digit, so ordinary prose never creates findings.
      if (!sameMultiset(sourceRead.values, targetRead.values)) {
        var resolved = numberWords
          ? numberWords.resolve(sourceRead, opts.sourceLang || DEFAULT_SOURCE_LANG, targetRead, opts.lang || 'en')
          : { source: sourceRead.values, target: targetRead.values };
        if (!sameMultiset(resolved.source, resolved.target)) {
          withFindings(findings, row, 'number', 'medium',
            '数字不一致：原文 [' + resolved.source.join(' ') + ']，译文 [' +
            resolved.target.join(' ') + ']');
        }
      }
    }

    var misses = terminologyMisses(source, target, terms);
    if (misses.length) {
      withFindings(findings, row, 'terminology', 'medium',
        '术语未使用：' + misses.map(function (m) { return m.zh + ' → ' + m.en; }).join('；'));
    }

    if (cjk(source) && !lang.cjk) {
      var ratio = target.length / Math.max(source.length, 1);
      if (ratio > 2.4 || ratio < 0.2) {
        withFindings(findings, row, 'length', 'low',
          '长度比例异常：' + ratio.toFixed(2) + '（原文 ' + source.length + ' 字符，译文 ' + target.length + '）');
      }
    }

    if (lang.final && /[。！？!?]$/.test(source.trim()) && !lang.final.test(target.trim())) {
      withFindings(findings, row, 'punctuation', 'low', '原文是陈述/感叹/疑问句，译文缺少句末标点');
    }
    punctuationFormat(target, lang).forEach(function (item) {
      withFindings(findings, row, 'punct-format', item[0], item[1], item[2]);
    });

    if (lang.wrong && lang.wrong.test(target)) {
      withFindings(findings, row, 'punctuation', 'medium', '译文里出现不用于该语言的标点');
    }

    if (/^\s|\s$/.test(target) || /  +/.test(target)) {
      withFindings(findings, row, 'whitespace', 'low', '译文首尾或中间有多余空格');
    }

    if (opts.maxLengthByFunction && row.function && opts.maxLengthByFunction[row.function]) {
      var limit = opts.maxLengthByFunction[row.function];
      if (target.length > limit) {
        withFindings(findings, row, 'length', 'medium',
          '超出该功能长度上限：' + target.length + ' > ' + limit);
      }
    }

    if (Array.isArray(opts.only)) {
      findings = findings.filter(function (finding) {
        return opts.only.indexOf(finding.category) > -1;
      });
    }
    return findings;
  }

  function runQA(rows, terms, options) {
    var opts = options || {};
    var findings = [];
    (rows || []).forEach(function (row) {
      findings = findings.concat(checkRow(row, terms, opts));
    });
    // Dedicated buttons request one family only; filtering here keeps the
    // individual checks unchanged.
    // An explicit list is authoritative: an empty list means "no checks".
    if (Array.isArray(opts.only)) {
      findings = findings.filter(function (finding) {
        return opts.only.indexOf(finding.category) > -1;
      });
    }
    findings.sort(function (a, b) {
      return (SEVERITY_ORDER[a.severity] - SEVERITY_ORDER[b.severity]) || (a.row - b.row);
    });
    return findings;
  }

  function summarize(findings) {
    var byCategory = {};
    var bySeverity = { high: 0, medium: 0, low: 0 };
    (findings || []).forEach(function (finding) {
      byCategory[finding.category] = (byCategory[finding.category] || 0) + 1;
      bySeverity[finding.severity] = (bySeverity[finding.severity] || 0) + 1;
    });
    return { total: (findings || []).length, byCategory: byCategory, bySeverity: bySeverity };
  }

  var api = { runQA: runQA, checkRow: checkRow, summarize: summarize, terminologyMisses: terminologyMisses };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (root) root.TideQA = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);
