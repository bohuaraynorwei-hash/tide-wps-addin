/**
 * Deterministic cardinal matching for QA. Parse the longest complete phrase,
 * never a substring of a word. Ambiguous determiners can fill a missing one,
 * but the presence of "un", "eine", etc. alone need not add a new quantity.
 */
(function (root) {
  'use strict';

  // Alternative inflections share a slot. Spaces separate consecutive values.
  var SMALL = {
    en: 'zero one two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen seventeen eighteen nineteen',
    de: 'null eins|ein|eine|einen|einem|einer|eines zwei|zweien|zweier|zwo drei|dreien|dreier vier|vieren fünf|fünfen sechs|sechsen sieben acht neun|neunen zehn elf zwölf dreizehn vierzehn fünfzehn sechzehn siebzehn achtzehn neunzehn',
    fr: 'zéro un|une deux trois quatre cinq six sept huit neuf dix onze douze treize quatorze quinze seize dix-sept dix-huit dix-neuf',
    es: 'cero uno|un|una dos tres cuatro cinco seis siete ocho nueve diez once doce trece catorce quince dieciséis diecisiete dieciocho diecinueve',
    pt: 'zero um|uma dois|duas três quatro cinco seis sete oito nove dez onze doze treze quatorze|catorze quinze dezesseis|dezasseis dezessete|dezassete dezoito dezenove|dezanove',
    it: 'zero uno|una|un due tre quattro cinque sei sette otto nove dieci undici dodici tredici quattordici quindici sedici diciassette diciotto diciannove',
    ru: 'ноль|нуль|нуля|нулю|нулём|нулем|нуле один|одна|одно|одну|одного|одному|одним|одном|одной|одною|одни|одних|одними два|две|двух|двум|двумя три|трёх|трех|трём|трем|тремя четыре|четырёх|четырех|четырём|четырем|четырьмя пять|пяти|пятью шесть|шести|шестью семь|семи|семью восемь|восьми|восемью|восьмью девять|девяти|девятью десять|десяти|десятью одиннадцать двенадцать тринадцать четырнадцать пятнадцать шестнадцать семнадцать восемнадцать девятнадцать',
    vi: 'không một hai ba bốn năm sáu bảy|bẩy tám chín mười mười-một mười-hai mười-ba mười-bốn mười-lăm mười-sáu mười-bảy mười-tám mười-chín'
  };
  var TENS = {
    en: 'twenty thirty forty fifty sixty seventy eighty ninety',
    de: 'zwanzig dreißig|dreissig vierzig fünfzig sechzig siebzig achtzig neunzig',
    fr: 'vingt trente quarante cinquante soixante septante quatre-vingt|quatre-vingts|huitante nonante',
    es: 'veinte treinta cuarenta cincuenta sesenta setenta ochenta noventa',
    pt: 'vinte trinta quarenta cinquenta sessenta setenta oitenta noventa',
    it: 'venti trenta quaranta cinquanta sessanta settanta ottanta novanta',
    ru: 'двадцать|двадцати|двадцатью тридцать|тридцати|тридцатью сорок|сорока пятьдесят|пятидесяти|пятьюдесятью шестьдесят|шестидесяти|шестьюдесятью семьдесят|семидесяти|семьюдесятью восемьдесят|восьмидесяти|восемьюдесятью девяносто|девяноста',
    vi: 'hai-mươi ba-mươi bốn-mươi năm-mươi sáu-mươi bảy-mươi tám-mươi chín-mươi'
  };
  var UNITS = {
    en: 'hundred thousand million billion',
    de: 'hundert|einhundert tausend|eintausend million|millionen milliarde|milliarden',
    es: 'cien|ciento mil millón|millones',
    fr: 'cent|cents mille million|millions milliard|milliards',
    pt: 'cem|cento mil milhão|milhões bilhão|bilhões',
    it: 'cento mille|mila milione|milioni miliardo|miliardi',
    ru: 'сто|ста тысяча|тысячи|тысяч миллион|миллиона|миллионов миллиард|миллиарда|миллиардов',
    vi: 'trăm nghìn|ngàn triệu tỷ|tỉ'
  };
  var PERCENT = {
    en: 'percent|per cent', fr: 'pour cent', es: 'por ciento', it: 'per cento|percento',
    pt: 'por cento', de: 'prozent', ru: 'процент|процента|процентов', vi: 'phần trăm'
  };
  var cache = Object.create(null);
  var nonWord;
  try {
    nonWord = new RegExp('[^\\p{L}\\p{M}\\p{N}_\\s%]+', 'gu');
  } catch (e) {
    // Some older WPS webviews lack Unicode property escapes.
    nonWord = /[^a-zÀ-ɏ\u0300-\u036f\u1e00-\u1effа-яё0-9_\s%]+/g;
  }

  function dictionary(lang) {
    if (cache[lang]) return cache[lang];
    var words = Object.create(null), longest = 1;
    var small = SMALL[lang].split(' ');
    function add(n, forms) {
      forms.split('|').forEach(function (form) {
        var phrase = form.replace(/-/g, ' ');
        words[phrase] = n;
        longest = Math.max(longest, phrase.split(' ').length);
      });
    }
    small.forEach(function (forms, n) {
      add(n, forms);
      if (lang === 'ru' && n > 10) add(n, forms.slice(0, -1) + 'и|' + forms + 'ю');
    });
    UNITS[lang].split(' ').forEach(function (forms, i) {
      add([100, 1000, 1000000, 1000000000][i], forms);
    });
    TENS[lang].split(' ').forEach(function (forms, i) {
      var base = (i + 2) * 10;
      add(base, forms);
      forms.split('|').forEach(function (ten) {
        if (ten === 'quatre-vingts') return;
        for (var j = 1; j <= 9; j++) {
          var unit = small[j], join = ' ';
          if (lang === 'de') {
            add(base + j, (j === 1 ? 'ein' : unit.split('|')[0]) + 'und' + ten);
            continue;
          }
          if (lang === 'it') {
            var stem = j === 1 || j === 8 ? ten.slice(0, -1) : ten;
            add(base + j, stem + (j === 3 ? 'tré' : unit.split('|')[0]));
            continue;
          }
          if (lang === 'es' && base === 20) {
            add(base + j, 'veintiuno|veintiún|veintiuna veintidós veintitrés veinticuatro veinticinco veintiséis veintisiete veintiocho veintinueve'.split(' ')[j - 1]);
            continue;
          }
          if (lang === 'es') join = ' y ';
          if (lang === 'pt') join = ' e ';
          if (lang === 'fr' && j === 1 && ten !== 'quatre-vingt') join = ' et ';
          if (lang === 'vi') unit = ({1: 'mốt', 4: 'bốn|tư', 5: 'lăm'})[j] || unit;
          unit.split('|').forEach(function (word) { add(base + j, ten + join + word); });
        }
      });
    });
    if (lang === 'fr') {
      for (var k = 10; k < 20; k++) {
        add(60 + k, 'soixante ' + (k === 11 ? 'et ' : '') + small[k]);
        add(80 + k, 'quatre-vingt ' + small[k]);
      }
    }
    if (lang === 'de' || lang === 'it') {
      // Build only ordinary single-token compounds, not arbitrary suffixes.
      for (var h = 1; h < 10; h++) {
        var hundred = (h === 1 ? (lang === 'de' ? 'ein' : '') : small[h].split('|')[0]) +
          (lang === 'de' ? 'hundert' : 'cento');
        add(h * 100, hundred);
      }
    }
    var hundreds = {
      es: 'doscientos trescientos cuatrocientos quinientos seiscientos setecientos ochocientos novecientos',
      pt: 'duzentos trezentos quatrocentos quinhentos seiscentos setecentos oitocentos novecentos',
      ru: 'двести триста четыреста пятьсот шестьсот семьсот восемьсот девятьсот'
    }[lang];
    if (hundreds) hundreds.split(' ').forEach(function (form, i) {
      add(200 + i * 100, form);
      if (lang !== 'ru') add(200 + i * 100, form.replace(/os$/, 'as'));
    });
    return (cache[lang] = { words: words, longest: longest });
  }

  function readWestern(text, lang) {
    var d = dictionary(lang), out = [];
    // Keep punctuation as a separator; honor hyphens inside twenty-one etc.
    var tokens = text.replace(/[-\u2010\u2011]/g, ' ').replace(/[%％]/g, ' % ')
      .replace(nonWord, ' | ')
      .trim().split(/\s+/);
    function phrase(i) {
      for (var len = Math.min(d.longest, tokens.length - i); len; len--) {
        var key = tokens.slice(i, i + len).join(' ');
        if (d.words[key] != null) return { n: d.words[key], end: i + len, word: key };
      }
    }
    for (var i = 0; i < tokens.length;) {
      var part = phrase(i);
      if (!part) { i++; continue; }
      var n = part.n, end = part.end, next = phrase(end);
      // A scale consumes its multiplier: "one hundred" must never supply "one".
      while (n && next && next.n > n && [100, 1000, 1000000, 1000000000].indexOf(next.n) !== -1) {
        n *= next.n;
        end = next.end;
        next = phrase(end);
      }
      if (n >= 100) {
        if ((tokens[end] === 'and' && lang === 'en') || (tokens[end] === 'e' && lang === 'pt') ||
            (lang === 'vi' && /^(lẻ|linh)$/.test(tokens[end]))) next = phrase(end + 1);
        if (next && next.n < 100) { n += next.n; end = next.end; }
      }
      var percent = tokens[end] === '%';
      if (percent) end++;
      else PERCENT[lang].split('|').some(function (suffix) {
        var count = suffix.split(' ').length;
        if (tokens.slice(end, end + count).join(' ') !== suffix) return false;
        percent = true;
        end += count;
        return true;
      });
      var determiner = n === 1 && /^(ein|eine|einem|einen|einer|eines|un|une|una|um|uma)$/.test(part.word) &&
        end < tokens.length && !/^(\||et|e|und|y|ou|oder|o)$/.test(tokens[end]) && !phrase(end);
      var ambiguous = lang === 'vi' && /^(không|năm|ba)$/.test(part.word) ||
        lang === 'it' && part.word === 'sei';
      out.push({value: String(n) + (percent ? '%' : ''), optional: !percent && (determiner || ambiguous)});
      i = end;
    }
    return out;
  }

  // Parse a complete run of East Asian or Thai numerals. A rejected run
  // cannot supply smaller standalone units (e.g. 十一 does not mean 一).
  function readEastern(text, lang) {
    var out = [], ko = lang === 'ko', th = lang === 'th';
    var words = th ? 'ศูนย์ หนึ่ง สอง สาม สี่ ห้า หก เจ็ด แปด เก้า สิบ ร้อย พัน หมื่น แสน ล้าน' :
      ko ? '영 일 이 삼 사 오 육 칠 팔 구 십 백 천 만' : '零 一 二 三 四 五 六 七 八 九 十 百 千 万';
    var dict = Object.create(null);
    words.split(' ').forEach(function (w, i) { dict[w] = i < 10 ? i : Math.pow(10, i - 9); });
    if (th) { dict['เอ็ด'] = 1; dict['ยี่'] = 2; }
    else if (ko) { dict['공'] = 0; }
    else { dict['〇'] = 0; dict['两'] = dict['兩'] = 2; dict['萬'] = 10000; }
    var native = {
      '한':1, '하나':1, '두':2, '둘':2, '세':3, '셋':3, '네':4, '넷':4,
      '다섯':5, '여섯':6, '일곱':7, '여덟':8, '아홉':9, '열':10, '스물':20, '스무':20,
      '서른':30, '마흔':40, '쉰':50, '예순':60, '일흔':70, '여든':80, '아흔':90
    };
    var parts = new RegExp(Object.keys(dict).join('|'), 'g');
    var re = new RegExp('(?:' + (ko ? Object.keys(native).join('|') + '|' : '') + parts.source + ')+', 'g');
    var m;
    while ((m = re.exec(text))) {
      var raw = m[0], before = text.slice(Math.max(m.index - 12, 0), m.index), after = text.slice(re.lastIndex, re.lastIndex + 20);
      if (/\d$/.test(before) || /^\d/.test(after)) continue;
      var pct = /^\s*[%％]/.test(after);
      if (ko) {
        pct = pct || /^\s*퍼센트/.test(after);
        if (/[가-힣]$/.test(before)) continue;
        if (!pct && /^[가-힣]/.test(after) &&
            !/^(개|명|번|장|회|마리|시간|분|초|점|단계|레벨|원|골드|배|건|권|칸|가지|골|팀|일|년|월|쌍|팩|달)/.test(after) &&
            !/^(을|를|만|가|도|로|으로|에|의|씩)(?![가-힣])/.test(after)) continue;
      } else if (th) {
        pct = pct || /^\s*เปอร์เซ็นต์/.test(after) || /ร้อยละ\s*$/.test(before);
        if (raw === 'ร้อย' && /^ละ/.test(after)) continue;
      } else {
        pct = pct || /百分之$/.test(before) || /^\s*パーセント/.test(after);
        if (raw === '百' && /^分之/.test(after)) continue;
        // Exclude common non-quantitative uses (唯一, 统一, 一般, 一起).
        if (raw === '一' && /[唯统統划劃]$/.test(before)) continue;
        if (!pct && /^[\u3400-\u9fffぁ-ん]/.test(after) &&
            !/^(小时|小時|時間|金币|金幣|[个個次人位名件张張枚本日天年月分秒点點级級层層关關条條种種倍只匹颗顆回つ円元套场場步组組连連块塊项項袋箱份座支把局队隊星章轮輪头頭对對段台册冊球発度歳番こ体胜勝包款卡串杯周卷])/.test(after)) continue;
      }
      var value = 0, digit = null, prev = Infinity, valid = true;
      var pair = ko && raw.match(/^(열|스물|서른|마흔|쉰|예순|일흔|여든|아흔)(.+)$/);
      if (ko && native[raw]) value = native[raw];
      else if (pair && native[pair[2]] < 10) value = native[pair[1]] + native[pair[2]];
      else {
        var list = raw.match(parts) || [];
        if (list.join('') !== raw || /^(เอ็ด|ยี่(?!สิบ))/.test(raw)) continue;
        for (var i = 0; i < list.length; i++) {
          var x = dict[list[i]];
          if (x < 10) {
            if (digit !== null && !(digit === 0 && value)) { valid = false; break; }
            digit = x;
          } else {
            if (x >= prev || digit === 0) { valid = false; break; }
            value += (digit === null ? 1 : digit) * x;
            prev = x;
            digit = null;
          }
        }
        value += digit || 0;
      }
      if (valid) out.push({value: String(value) + (pct ? '%' : ''), optional: false});
    }
    return out;
  }

  function read(text, locale) {
    var lang = String(locale || '').toLowerCase().trim().split(/[-_]/)[0];
    var input = String(text || '').toLowerCase();
    if (input.normalize) input = input.normalize('NFC');
    if (/^(zh|ja|ko|th)$/.test(lang)) return readEastern(input, lang);
    return Object.prototype.hasOwnProperty.call(SMALL, lang) ? readWestern(input, lang) : [];
  }

  // Retain explicit and unambiguous values for diagnostics, including wrong
  // quantities. Use ambiguous forms only to cover deficits of the same value.
  function resolve(source, sourceLang, target, targetLang) {
    function collect(side, lang) {
      var values = side.values.slice(), optional = [], counts = Object.create(null);
      read(side.masked, lang).forEach(function (word) {
        (word.optional ? optional : values).push(word.value);
      });
      values.forEach(function (v) { counts[v] = (counts[v] || 0) + 1; });
      return { values: values, optional: optional, counts: counts };
    }
    function fill(side, other) {
      side.optional.forEach(function (v) {
        if ((side.counts[v] || 0) < (other.counts[v] || 0)) {
          side.counts[v] = (side.counts[v] || 0) + 1;
          side.values.push(v);
        }
      });
      // A determiner may be the only available interpretation of a wrong
      // quantity ("2" vs "une pièce"). Keep it visible in the warning.
      return (side.values.length ? side.values : side.optional).sort();
    }
    var left = collect(source, sourceLang), right = collect(target, targetLang);
    return { source: fill(left, right), target: fill(right, left) };
  }

  var api = { read: read, resolve: resolve };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  if (root) root.TideNumberWords = api;
})(typeof globalThis !== 'undefined' ? globalThis : this);

