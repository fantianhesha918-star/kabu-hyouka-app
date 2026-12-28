/* 株買付判断 評価エンジン(Excel版v5の数式をそのまま移植)
   配点・しきい値は v5 の「買付判断」「追加評価」シートと同一。変更しないこと。 */
(function (root) {
  'use strict';

  // 業種平均(v5「業種平均」シート): [業種, 自己資本比率, 営業利益率, ROE, 配当性向下限, 配当性向上限, PER, PBR, ROA]
  var IND_ROWS = [
    ['食料品',45,10,8,30,60,18,1.2,null],['建設業',50,8,10,20,50,15,1.1,null],['銀行業',4.5,100,7,20,50,11,1,0.3],
    ['不動産業',35,20,12,30,70,14,1.3,null],['卸売業',40,5,10,25,60,13,1,null],['小売業',35,4,10,25,60,18,1.4,null],
    ['情報・通信業',55,18,15,20,50,25,2,null],['サービス業',45,12,13,25,60,20,1.8,null],['電気機器',55,8,12,25,60,22,1.8,null],
    ['機械',50,10,12,25,60,18,1.5,null],['化学',55,12,10,30,60,17,1.4,null],['医薬品',65,20,15,30,60,25,2.2,null],
    ['陸運業',40,6,8,25,60,14,1.1,null],['海運業',45,15,15,20,50,10,0.9,null],['電力・ガス',30,10,8,30,70,12,0.8,null],
    ['保険',10,100,8,30,60,10,0.8,0.9],['パルプ・紙',40,5,8,25,60,12,0.9,null],['鉱業',45,20,15,30,60,8,0.9,null],
    ['商社',35,100,13,25,50,10,1.1,1.7],['輸送機器',40,8,11,25,50,11,1,null],['その他金融',20,100,10,30,50,11,1.3,1],
    ['金属製品',45,7,9,25,60,14,1.2,1],['非鉄金属',40,9,11,25,60,13,1.1,1.1],['その他製品',55,10,12,25,60,18,1.6,1.3],
    ['繊維製品',50,6,8,25,60,12,1,0.9],['精密機器',60,12,14,25,60,22,2,1.6],['メガバンク',4.5,100,9,40,50,14,1.3,0.6],
    // 2026-12-27追加(v5に無い業種)。第三者サイトの集計の幅から決めた暫定値
    ['倉庫・運輸関連業',50,7,8,25,60,14,1,null]
  ];
  var IND = {};
  IND_ROWS.forEach(function (r) {
    IND[r[0]] = { eq: r[1], opm: r[2], roe: r[3], pl: r[4], pu: r[5], per: r[6], pbr: r[7], roa: r[8] };
  });

  var ROA_SECTORS = ['銀行業', '保険', '証券', 'メガバンク', 'その他金融'];       // 旧式どおり金融のみROAを採点
  var CF_EXCLUDE = ['銀行業', 'メガバンク', '保険', 'その他金融'];               // B5の対象外
  var SECTOR_ALIAS = { '食料品': ['食品'], '電力・ガス': ['電気・ガス'], '輸送機器': ['輸送用機器'], '倉庫・運輸関連業': ['倉庫・運輸'] };   // マネックスの業種表記の別名(一覧の名前と違うもの)
var DEBT_EXCLUDE = ['銀行業', 'メガバンク'];                                 // 有利子負債比率の対象外(預金が負債に入るため意味が違う)
  var KEI_SECTORS = ['銀行業', 'メガバンク', '保険', '証券', 'その他金融'];       // 営業利益が無い金融は、黒字年数を経常利益で数える
  var NO_CHECK_SECTORS = ['銀行業', '保険', '不動産業', '商社'];                    // PER×PBRチェックの除外(v5の式のまま)

  // Excelの表記ゆれ対策: 全角→半角、記号の除去
  function nfkc(s) { return String(s == null ? '' : s).normalize('NFKC'); }
  function blank(v) { return v === null || v === undefined || v === '' || (typeof v === 'number' && isNaN(v)); }
  function parseNum(s) {
    if (typeof s === 'number') return isNaN(s) ? null : s;
    var t = nfkc(s).replace(/[,\s]/g, '').replace(/(期以上|倍|回|期|年|%|円)/g, '');
    if (t === '' || /^[-－―—ー]+$/.test(t)) return null;
    var n = Number(t);
    return isNaN(n) ? null : n;
  }
  function f15(x) { return (x === null || !isFinite(x)) ? x : Number(Number(x).toPrecision(15)); }   // Excelの15桁比較に合わせる
  function round(x, d) {                     // Excel ROUND(四捨五入、0から遠い方へ)
    var m = Math.pow(10, d || 0);
    var v = Math.abs(x) * m;
    v = Math.round(v + 1e-9);
    return (x < 0 ? -v : v) / m;
  }

  // マネックス「指標一覧」の貼り付けテキストから必要な項目を拾う
  var LABELS = {
    per: '予想PER（会社予想）', pbr: 'PBR', roe: '実績ROE', roa: '実績ROA', eq: '自己資本比率',
    debt: '有利子負債比率', yield: '予想配当利回り', payout: '配当性向', incYears: '連続増配年数（直近実績）',
    profitYears: '連続黒字年数（営業利益）', inc10: '10年間の増配回数', dec10: '10年間の減配回数', profitYearsKei: '連続黒字年数（経常利益）'
  };
  // ページ全体をコピーしても、必要な項目だけを拾う。
  //  - 「ラベル<タブ/空白/コロン>値」「ラベル(改行)値」のどちらの並びでも可
  //  - 「PBR」が「PBR相対水準(2年)」に誤反応しない(ラベルの直後が値でなければ別項目とみなす)
  //  - 値の後ろに業種平均などが並んでいても、先頭の値だけを採る
  var ALIASES = {                                // 見出しの表記ゆれ(先に書いたものを優先)
    per: ['予想PER(会社予想)', '予想PER'], pbr: ['PBR'], roe: ['実績ROE'], roa: ['実績ROA'],
    eq: ['自己資本比率'], debt: ['有利子負債比率'], yield: ['予想配当利回り'], payout: ['配当性向'],
    incYears: ['連続増配年数(直近実績)', '連続増配年数'], profitYears: ['連続黒字年数(営業利益)'], profitYearsKei: ['連続黒字年数(経常利益)'],
    inc10: ['10年間の増配回数'], dec10: ['10年間の減配回数']
  };
  var VAL_RE = /^([+\-]?\d[\d,]*(?:\.\d+)?)\s*(期以上|倍|回|期|年|%|円)?/;
  var DASH_RE = /^[-－―—ー]+(?=\s|$)/;
  function normLine(s) {                         // 比較用: 全角→半角、空白・「?」「※」類を除去
    return nfkc(s).replace(/[\s\u00a0]/g, '').replace(/[?？※*＊]/g, '');
  }
  function takeValue(rest) {                     // 先頭の値だけを取り出す。値でなければ null
    var t = nfkc(rest).replace(/^[\s\u00a0:：=?？※*＊]+/, '');
    if (t === '') return '';                     // 空(次の行を見る)
    var m = VAL_RE.exec(t.replace(/^[+＋]/, '')) ;
    if (m) return m[0].replace(/\s+/g, '');
    if (DASH_RE.test(t)) return '-';
    return null;
  }
  function parsePaste(text) {
    var out = { found: {}, raw: {}, missing: [], code: '', name: '' };
    var src = nfkc(text);
    var lines = src.split(/\r?\n/).map(function (l) { return l.replace(/\u00a0/g, ' '); });
    var nl = lines.map(function (l) { return l.replace(/^\s+/, ''); });
    var keys = Object.keys(ALIASES);

    function matchAt(line, lab) {                // 行頭が見出しと一致すれば、その直後の位置を返す(空白・?は無視)
      var p = 0, q = 0;
      while (p < line.length && q < lab.length) {
        var ch = line.charAt(p);
        if (/[\s?？※*＊]/.test(ch)) { p++; continue; }
        if (ch !== lab.charAt(q)) return -1;
        p++; q++;
      }
      return q < lab.length ? -1 : p;
    }
    keys.forEach(function (f) {
      var al = ALIASES[f].map(function (x) { return nfkc(x).replace(/\s/g, ''); });
      var raw = null, sawLabel = false;
      for (var a = 0; a < al.length && raw === null; a++) {
        for (var i = 0; i < nl.length && raw === null; i++) {
          if (!nl[i].trim()) continue;
          var p = matchAt(nl[i], al[a]);
          if (p < 0) continue;
          var v = takeValue(nl[i].slice(p));
          if (v === null) continue;              // 「PBR相対水準…」など別項目
          sawLabel = true;
          if (v === '') {                        // 値が次の行にある並び
            for (var j = i + 1; j < nl.length; j++) {
              if (!nl[j].trim()) continue;
              var v2 = takeValue(nl[j]);
              if (v2) v = v2;
              break;                              // 最初の非空行だけ見る(他の見出しなら値なし)
            }
          }
          if (v !== '') raw = v;
        }
      }
      if (raw !== null) { out.raw[f] = raw; out.found[f] = parseNum(raw); }
      else { out.found[f] = null; if (sawLabel) out.raw[f] = '-'; else out.missing.push(f); }
    });

    // 連続増配はマネックス表示に合わせ「10期以上」が上限(2026-12-27)
    out.incCapped = /以上/.test(out.raw.incYears || '');

    // 見出し部分に「銘柄名(1234)」があればコードと名前も拾う
    var cm = /(?:^|\n)\s*(?:編集\s*)?(\d{3}[0-9A-Z])\s+([^\s\t\n]{1,20})/.exec(src) || /([^\s\t\n()（）]{1,20})\s*[（(]\s*(\d{3}[0-9A-Z])\s*[）)]/.exec(src);
    if (cm) {
      if (/^\d{3}[0-9A-Z]$/.test(cm[1])) { out.code = cm[1]; out.name = cm[2]; }
      else { out.name = cm[1]; out.code = cm[2]; }
    }
    // 現在値・予想1株配当・業種(銘柄ページ上部の表示)
    var pm = /現在値\s*([\d,]+(?:\.\d+)?)\s*円/.exec(src);
    if (pm) out.price = parseNum(pm[1]);
    var dm = /年間1株配当[^\n]*\n\s*([\d,]+(?:\.\d+)?)\s*円/.exec(src);
    if (dm) out.dps = parseNum(dm[1]);
    // 「年間1株配当」は実績のことがある。予想配当利回り×株価から予想配当を逆算し、0.5円を超えて違えば逆算値を採用する
    var ym = /配当利回り\(予\)\s+([\d.,]+)%/.exec(src);
    var yv = (out.found && out.found.yield != null) ? out.found.yield : (ym ? parseNum(ym[1]) : null);
    if (yv > 0 && out.price > 0) {
      var imp = Math.round(yv * out.price / 100 * 2) / 2;
      if (out.dps == null || Math.abs(out.dps - imp) > 0.5) { out.dpsAct = out.dps; out.dps = imp; out.dpsFromYield = true; }
    }
    // 実績の1株配当: 指標一覧の「実績配当利回り」×現在値から逆算(配当ページが無くても今期の増配率が出せる)
    var am = /実績配当利回り\s*([\d.,]+)\s*%/.exec(src);
    if (am && out.price > 0) { var ay = parseNum(am[1]); if (ay > 0) { out.dps0 = Math.round(ay * out.price / 100 * 2) / 2; } }
    var mc = /時価総額\s*([\d,]+(?:\.\d+)?)億円/.exec(src);       // 概算: 1株配当 × 株式数(時価総額÷現在値)、百万円
    if (mc && out.price > 0 && out.dps != null) out.divEst = Math.round(out.dps * (parseNum(mc[1]) * 100) / out.price);
    // 業種: 「東証プライムパルプ・紙」の行、または「オリジナル業種分類：」の次の行から探す(なければ冒頭30行)
    var ls = src.split(/\r?\n/), cand = [], k2;
    ls.forEach(function (l, ix) {
      if (/^\s*(東証|名証|札証|福証|JASDAQ|NEO)/.test(l)) cand.push(l.replace(/\s/g, ''));
      if (/オリジナル業種分類/.test(l)) cand.push((ls[ix + 1] || '').replace(/\s/g, ''));
    });
    if (cand.length) out.sectorText = cand[0].replace(/^(東証プライム|東証スタンダード|東証グロース|東証|名証|札証|福証)/, '').slice(0, 20);
    var best = '', bestLen = 0;
    [cand.join('\n'), ls.slice(0, 30).join('\n')].forEach(function (hay) {
      if (best) return;
      Object.keys(IND).forEach(function (k) { if (hay.indexOf(k) >= 0 && k.length > best.length) best = k; });
    });
    if (!best) {                                                                  // マネックスの表記が一覧と違うとき(例「東証プライム建設」)は、別名で探す(業種の行だけ。本文は見ない)
      var hayc = cand.join('\n');
      Object.keys(IND).forEach(function (k) {
        var names = SECTOR_ALIAS[k] || [];
        if (/業$/.test(k) && k.length >= 3) names = names.concat(k.slice(0, -1));
        names.forEach(function (nm) { if (hayc.indexOf(nm) >= 0 && nm.length > bestLen) { best = k; bestLen = nm.length; } });
      });
    }
    if (best === '銀行業' && /大手銀行/.test(cand.join('\n'))) best = 'メガバンク';   // 「銀行 >大手銀行」ならメガバンク
    if (best) out.industry = best;
    // 営業利益が「－」の金融(銀行など)は、経常利益の連続黒字年数で代用する
    if (best && KEI_SECTORS.indexOf(best) >= 0 && out.found.profitYears == null && out.found.profitYearsKei != null) {
      out.found.profitYears = out.found.profitYearsKei; out.raw.profitYears = out.raw.profitYearsKei; out.profitBasis = '経常利益';
      var mi = out.missing.indexOf('profitYears'); if (mi >= 0) out.missing.splice(mi, 1);
    }
    out.keiYears = out.found.profitYearsKei; delete out.found.profitYearsKei; delete out.raw.profitYearsKei;
    out.missing = out.missing.filter(function (m) { return m !== 'profitYearsKei'; });
    return out;
  }

  // マネックス「業績」ページ(決算期ごとの表)から、営業利益(直近・前期・来期予想)と予想EPSを拾う。
  // 行: 決算期 売上高 (前期比) 営業利益 (前期比) 経常利益 (前期比) 当期利益 (前期比) EPS BPS
  function parsePerformance(text) {
    var rows = [];
    nfkc(text).split(/\r?\n/).forEach(function (l) {
      var m = /^\s*(\d{4})\/(\d{2})\s*([^\s\d]{0,2})?(?=\s|$)/.exec(l);
      if (!m) return;
      var rest = l.slice(m[0].length).trim();
      var t = rest.indexOf('\t') >= 0 ? rest.split('\t') : rest.split(/\s+/);
      t = t.map(function (x) { return x.trim(); });
      if (rest.indexOf('\t') < 0) t = t.filter(function (x) { return x !== ''; });
      if (t.length < 8) return;                                                // 配当ページのサマリー行など、短い行は業績表ではない
      if (!/%$/.test(t[1] || '')) return;                                      // 貸借対照表などの同形式の行を除く(前期比の%がある行だけ)
      if (t.length !== 10 || !/円$/.test(t[8])) {                               // 列数が合わない行は、別の年の値と取り違えないよう「値なし」で記録
        rows.push({ ym: m[1] + m[2], forecast: /予/.test(m[3] || ''), sales: null, op: null, opG: null, kei: null, keiG: null, ni: null, eps: null, bps: null }); return;
      }
      rows.push({ ym: m[1] + m[2], forecast: /予/.test(m[3] || ''), sales: parseNum(t[0]), ni: parseNum(t[6]), op: parseNum(t[2]), opG: parseNum(t[3]), kei: parseNum(t[4]), keiG: parseNum(t[5]), eps: parseNum(t[8]), bps: parseNum(t[9]) });
    });
    rows.sort(function (a, b) { return a.ym < b.ym ? -1 : (a.ym > b.ym ? 1 : 0); });
    var out = { found: false, op0: null, opPrev: null, opNext: null, eps: null, period: '', fperiod: '', series: [] };
    var act = rows.filter(function (r) { return !r.forecast; }), fc = rows.filter(function (r) { return r.forecast; });
    if (act.length < 1) return out;
    out.found = true;
    out.series = rows.filter(function (r) { return r.op !== null || r.sales !== null; }).map(function (r) { return { ym: r.ym, fc: r.forecast, sales: r.sales, op: r.op, kei: r.kei, ni: r.ni, eps: r.eps, bps: r.bps }; });
    var a0 = act[act.length - 1], a1 = act.length > 1 ? act[act.length - 2] : null;
    out.bps0 = a0.bps; out.op0 = a0.op; out.period = a0.ym; out.opG0 = a0.opG;
    out.opPrev = a1 ? a1.op : null;
    if (fc.length) { var f = fc[0]; out.opNext = f.op; out.opGNext = f.opG; out.keiNext = f.kei; out.keiGNext = f.keiG; out.eps = f.eps; out.fperiod = f.ym; }
    return out;
  }

  // マネックス「配当」ページ: 1株配当推移・成長率・株主還元(配当総額)
  function parseDividend(text) {
    var src = nfkc(text), out = { found: false, rows: [], dps0: null, dpsNext: null, period: '', g: {}, mg: {}, divTotal0: null, divTotalPeriod: '', payoutCheck: null };
    var lines = src.split(/\r?\n/), i, m;
    var at = -1;
    for (i = 0; i < lines.length; i++) { if (/^\s*1株配当推移\s*$/.test(lines[i])) { at = i; break; } }
    if (at < 0) return out;
    for (i = at + 1; i < lines.length; i++) {
      m = /^\s*(\d{4})\/(\d{2})\s*(\((?:予想|予)\)|予想|予)?\s+([\d,]+(?:\.\d+)?)\s*円\s*$/.exec(lines[i]);
      if (!m) { if (/^\s*$/.test(lines[i])) continue; break; }
      out.rows.push({ y: Number(m[1]), mo: m[2], ym: m[1] + m[2], forecast: !!m[3], dps: parseNum(m[4]) });
    }
    var act = out.rows.filter(function (r) { return !r.forecast; }), fc = out.rows.filter(function (r) { return r.forecast; });
    if (!act.length) return out;
    out.found = true;
    var a0 = act[act.length - 1]; out.dps0 = a0.dps; out.period = a0.ym;
    if (fc.length) out.dpsNext = fc[0].dps;
    [3, 5, 10].forEach(function (n) {
      var base = null; act.forEach(function (r) { if (r.y === a0.y - n && r.mo === a0.mo) base = r.dps; });
      out.g[n] = (base > 0 && a0.dps > 0) ? round((Math.pow(a0.dps / base, 1 / n) - 1) * 100, 2) : null;
      var gm = new RegExp('成長率\\(' + n + '年\\)\\s+(-?[\\d.]+)%').exec(src);
      out.mg[n] = gm ? parseNum(gm[1]) : null;
    });
    // 株主還元の表: 決算期 当期純利益 配当総額 自己株式取得 総還元 配当性向 総還元性向 期末時価総額 配当利回り 総還元利回り
    var best = null;
    lines.forEach(function (l) {
      var mm = /^\s*(\d{4})\/(\d{2})\s+(.*)$/.exec(l); if (!mm) return;
      var t = mm[3].trim().split(/\s+/);
      if (t.length !== 9 || !/%$/.test(t[4]) || !/%$/.test(t[8])) return;
      var ym = mm[1] + mm[2]; if (!best || ym > best.ym) best = { ym: ym, ni: parseNum(t[0]), div: parseNum(t[1]), pay: parseNum(t[4]) };
    });
    if (best) {
      out.divTotal0 = best.div; out.divTotalPeriod = best.ym;
      out.payoutCheck = (best.ni > 0 && best.div !== null) ? { calc: round(best.div / best.ni * 100, 1), shown: best.pay } : null;
    }
    return out;
  }

  // マネックス「キャッシュフロー推移」: 決算期 営業CF 投資CF 財務CF 現金等 フリーCF
  function parseCF(text) {
    var rows = [];
    nfkc(text).split(/\r?\n/).forEach(function (l) {
      var m = /^\s*(\d{4})\/(\d{2})\s*([^\s\d]{0,2})?(?=\s)/.exec(l);
      if (!m || /予/.test(m[3] || '')) return;
      var t = l.slice(m[0].length).trim().split(/\s+/);
      if (t.length !== 5 || t.some(function (x) { return /[%円]/.test(x); })) return;
      var v = parseNum(t[0]), iv = parseNum(t[1]), fv = parseNum(t[4]);
      var okSum = (v !== null && iv !== null && fv !== null) ? Math.abs(v + iv - fv) <= Math.max(1, Math.abs(fv) * 0.001) : false;
      if (v !== null) rows.push({ ym: m[1] + m[2], cf: v, inv: iv, fcf: fv, sumOK: okSum });
    });
    rows.sort(function (a, b) { return a.ym < b.ym ? -1 : (a.ym > b.ym ? 1 : 0); });
    var out = { found: rows.length > 0, cf0: null, cf3: null, period: '', sum0: false, sum3: false, series: rows.map(function (r) { return { ym: r.ym, cf: r.cf, inv: r.inv, fcf: r.fcf }; }) };
    if (!rows.length) return out;
    out.cf0 = rows[rows.length - 1].cf; out.period = rows[rows.length - 1].ym; out.sum0 = rows[rows.length - 1].sumOK;
    if (rows.length >= 3) { var l3 = rows.slice(-3); out.cf3 = Math.round((l3[0].cf + l3[1].cf + l3[2].cf) / 3); out.sum3 = l3.every(function (r) { return r.sumOK; }); }
    return out;
  }

  // ---- 読み取った数字のつじつま合わせ ----
  // 見出しのない表は「列の位置」で読んでいるので、別の数字と突き合わせて位置が合っているか確かめる。
  //  block: 合わない → 自動入力しない(キー: op, eps, dps, cf0, cf3)   warn: 注意として表示   note: 確かめようがない点
  function crossCheck(text, p, pf, cf, dv) {
    var src = nfkc(text), res = { block: {}, warn: [], note: [], verified: {} };
    function top(re) { var m = re.exec(src); return m ? parseNum(m[1]) : null; }
    function near(a, b, abs, rel) { return Math.abs(a - b) <= Math.max(abs, Math.abs(b) * (rel || 0)); }

    // (1) ページ上部の表示 と 指標一覧 の一致(別銘柄・別時点の混在を検出)
    [['PER\\(予\\)\\s+([\\d.,]+)倍', 'per', '予想PER'], ['PBR\\(実\\)\\s+([\\d.,]+)倍', 'pbr', 'PBR'], ['ROE\\(実\\)\\s+([-\\d.,]+)%', 'roe', 'ROE'],
     ['ROA\\(実\\)\\s+([-\\d.,]+)%', 'roa', 'ROA'], ['配当利回り\\(予\\)\\s+([\\d.,]+)%', 'yield', '予想配当利回り']].forEach(function (c) {
      var a = top(new RegExp(c[0])), b = p.found[c[1]];
      if (a !== null && b !== null && b !== undefined && !near(a, b, 0.06, 0.005))
        res.warn.push('ページ上部の' + c[2] + '(' + a + ')と指標一覧(' + b + ')が違います。別の銘柄・別の時点のコピーが混ざっていないか確認してください。');
    });

    // (2) 営業利益: 列の位置を、ページ上部の「予想経常利益」で確かめる
    if (pf.found && pf.opNext !== null && pf.keiNext !== null) {
      var topKei = top(/予想経常利益\(予\)\s*\(増益率\)\s*([-\d,]+)/);
      if (topKei !== null) {
        if (topKei === pf.keiNext) res.verified.op = true;
        else res.block.op = '業績表の経常利益(' + pf.keiNext + ')が、ページ上部の予想経常利益(' + topKei + ')と合いません。列の並びが想定と違う可能性があるため、営業利益は自動入力しませんでした。';
      }
    }
    if (pf.found && !res.verified.op && !res.block.op)
      res.note.push('営業利益の列の位置は未確認です(ページ上部の「予想経常利益」が貼り付けに無い、または会社予想が無いため)。既定の並び(売上高・営業利益・経常利益…)で読んでいます。値を目で確認してください。');
    if (pf.found && pf.opNext !== null && pf.op0 !== null && pf.opGNext !== null && pf.op0 > 0 && !near((pf.opNext / pf.op0 - 1) * 100, pf.opGNext, 0.6))
      res.warn.push('来期予想の営業利益の前期比が、表示(' + pf.opGNext + '%)と合いません(変則決算の可能性、または列ずれ)。');
    if (pf.found && pf.op0 !== null && pf.opPrev !== null && pf.opG0 !== null && pf.opPrev > 0 && !near((pf.op0 / pf.opPrev - 1) * 100, pf.opG0, 0.6))
      res.warn.push('直近の営業利益の前期比が、表示(' + pf.opG0 + '%)と合いません(変則決算の可能性、または列ずれ)。');

    // (3) 予想EPS: 株価 ÷ EPS が予想PERと合うか
    if (pf.found && pf.eps !== null) {
      var per = (p.found.per !== null && p.found.per !== undefined) ? p.found.per : top(/PER\(予\)\s+([\d.,]+)倍/);
      if (per > 0 && p.price > 0 && pf.eps > 0) {
        if (near(p.price / pf.eps, per, 0.3, 0.03)) res.verified.eps = true;
        else res.block.eps = '株価÷予想EPS(' + (p.price / pf.eps).toFixed(1) + '倍)が予想PER(' + per + '倍)と合いません。予想EPSは自動入力しませんでした。';
      } else res.note.push('予想EPSは、予想PER・株価と突き合わせられませんでした。値を目で確認してください。');
    }

    // (4) 予想1株配当: 配当 ÷ 株価 が予想配当利回りと合うか
    if (p.dps !== undefined && p.dps !== null) {
      var yl = (p.found.yield !== null && p.found.yield !== undefined) ? p.found.yield : top(/配当利回り\(予\)\s+([\d.,]+)%/);
      if (yl !== null && p.price > 0) {
        if (p.dpsFromYield && !(dv && dv.found)) { res.verified.dps = true; res.note.push('予想1株配当は、予想配当利回り(' + yl + '%)×株価から逆算した' + p.dps + '円です' + (p.dpsAct != null ? '(ページの「年間1株配当」' + p.dpsAct + '円は実績とみて使いませんでした)' : '') + '。会社の予想配当と違う場合は直してください。'); }
        else if (!near(p.dps / p.price * 100, yl, 0.12, 0.03)) res.block.dps = '1株配当÷株価(' + (p.dps / p.price * 100).toFixed(2) + '%)が予想配当利回り(' + yl + '%)と合いません。予想1株配当は自動入力しませんでした。';
        else res.verified.dps = true;
      }
    }

    // (4b) 直近の実績BPS: 株価÷BPS が PBR と合うか(BPSの列位置の確認)
    if (pf.found && pf.bps0 > 0 && p.price > 0 && p.found && p.found.pbr > 0) {
      var pbx = p.price / pf.bps0;
      if (near(pbx, p.found.pbr, 0.03, 0.1)) res.verified.bps = true;
      else res.block.bps = '株価÷BPS(' + pbx.toFixed(2) + '倍)がPBR(' + p.found.pbr + '倍)と合いません。BPSは自動入力しませんでした(参考指標が出ません)。';
    }

    // (4c) 配当ページ: 1株配当の推移と成長率・配当総額の検算
    if (dv && dv.found) {
      var yl2 = (p.found && p.found.yield != null) ? p.found.yield : top(/配当利回り\(予\)\s+([\d.,]+)%/);
      if (dv.dpsNext != null && yl2 !== null && p.price > 0) {
        if (near(dv.dpsNext / p.price * 100, yl2, 0.12, 0.03)) res.verified.dps = true;
        else res.block.dps = '予想1株配当' + dv.dpsNext + '円÷株価(' + (dv.dpsNext / p.price * 100).toFixed(2) + '%)が予想配当利回り(' + yl2 + '%)と合いません。予想1株配当・増配率は自動入力しませんでした。';
      }
      var bad = [];
      [3, 5, 10].forEach(function (n) { if (dv.g[n] !== null && dv.mg[n] !== null && Math.abs(dv.g[n] - dv.mg[n]) > 0.06) bad.push(n + '年(計算' + dv.g[n] + '%・表示' + dv.mg[n] + '%)'); });
      if (bad.length) res.block.dgr = '1株配当の推移から計算した増配率が、ページの成長率と合いません: ' + bad.join('、') + '。増配率は自動入力しませんでした。';
      else if (dv.g[3] !== null && dv.mg[3] !== null) res.verified.dgr = true;
      else res.note.push('増配率は1株配当の推移から計算した値です(ページの成長率と照合できませんでした)。');
      if (dv.payoutCheck && Math.abs(dv.payoutCheck.calc - dv.payoutCheck.shown) > 0.15) res.block.divTotal = '配当総額÷当期純利益(' + dv.payoutCheck.calc + '%)が表の配当性向(' + dv.payoutCheck.shown + '%)と合いません。配当総額は自動入力しませんでした。';
      else if (dv.payoutCheck) res.verified.divTotal = true;
    }

    // (5) 営業CF: 営業CF + 投資CF = フリーCF が成り立つか
    if (cf.found) {
      if (!cf.sum0) { res.block.cf0 = res.block.cf3 = 'キャッシュフロー表で「営業CF＋投資CF＝フリーCF」が成り立ちません。列の並びが想定と違う可能性があるため、営業CFは自動入力しませんでした。'; }
      else if (cf.cf3 !== null && !cf.sum3) { res.block.cf3 = '直近3期のうち、「営業CF＋投資CF＝フリーCF」が成り立たない年があります。3期平均は自動入力しませんでした。'; }
      if (cf.sum0) res.note.push('営業CFは「営業CF＋投資CF＝フリーCF」で検算済みです(営業CFと投資CFの取り違えだけは数字からは判別できません)。' + (cf.cf0 <= 0 ? '直近の営業CFがマイナスです。列の取り違えがないか確認してください。' : ''));
    }
    return res;
  }

  // 評価本体。i = 入力(数値はnullで未入力)
  function evaluate(i) {
    var ind = IND[i.industry] || null;
    var warn = [];
    var items = [];
    function add(key, label, raw, pts, max, min) { items.push({ key: key, label: label, raw: raw, pts: pts, max: max, min: min }); return pts; }

    var price = parseNum(i.price);
    var B5 = parseNum(i.per), B6 = parseNum(i.pbr);
    var B8 = blank(parseNum(i.yield)) ? null : round(parseNum(i.yield), 2);
    var B9 = blank(parseNum(i.roe)) ? null : round(parseNum(i.roe), 2);
    var B10 = blank(parseNum(i.eq)) ? null : round(parseNum(i.eq), 2);
    var B11 = blank(parseNum(i.debt)) ? null : round(parseNum(i.debt), 2);
    var B12 = blank(parseNum(i.payout)) ? null : round(parseNum(i.payout), 2);
    var ov = parseNum(i.incOverride);
    var B13 = !blank(ov) ? ov : parseNum(i.incYears);
    var B14 = parseNum(i.profitYears);
    var isFin = ROA_SECTORS.indexOf(i.industry) >= 0;
    var B15 = isFin ? parseNum(i.roa) : null;
    var B16 = parseNum(i.inc10);
    var B17 = parseNum(i.dec10);

    if (!ind) {
      return { ok: false, warn: ['業種を選んでください'], items: [] };
    }
    if (blank(price) || price <= 0) warn.push('現在株価が未入力です');

    // C5 / C6
    var c5 = (blank(B5) || B5 <= 0) ? 0 : (B5 <= f15(ind.per * 0.9) ? 2 : (B5 <= f15(ind.per * 1.1) ? 1 : 0));
    var c6 = (blank(B6) || B6 <= 0) ? 0 : (B6 <= f15(ind.pbr * 0.9) ? 2 : (B6 <= f15(ind.pbr * 1.1) ? 1 : 0));
    if (blank(B5)) warn.push('予想PERが取れていません(0点扱い)');
    else if (B5 <= 0) warn.push('予想PERが0以下です(0点扱い)');
    if (blank(B6)) warn.push('PBRが取れていません(0点扱い)');
    else if (B6 <= 0) warn.push('PBRが0以下です(0点扱い)');
    add('per', '予想PER', B5, c5, 2, 0);
    add('pbr', 'PBR', B6, c6, 2, 0);

    // C7 PER×PBRチェック
    var c7 = (NO_CHECK_SECTORS.indexOf(i.industry) < 0 && !blank(B5) && !blank(B6) && B5 >= 20 && B6 <= 0.7) ? -2 : 0;
    add('perpbr', 'PER×PBRチェック', null, c7, 0, -2);
    var D7 = blank(B5) ? '' : (B5 <= f15(ind.per * 0.5) ? '一過性爆益の疑い（要確認）' : '正常（実力値）');

    // C8 配当利回り
    var c8 = 0;
    if (blank(B8)) warn.push('予想配当利回りが取れていません(0点扱い)');
    else c8 = B8 >= 4 ? 5 : (B8 >= 3.5 ? 4 : (B8 >= 3 ? 2 : (B8 >= 2 ? 1 : 0)));
    add('yield', '予想配当利回り', B8, c8, 5, 0);

    // C9 ROE
    var c9 = 0;
    if (blank(B9)) warn.push('ROEが取れていません(0点扱い)');
    else c9 = B9 >= f15(ind.roe * 1.2) ? 4 : (B9 >= ind.roe ? 2 : (B9 >= f15(ind.roe * 0.8) ? 1 : 0));
    add('roe', 'ROE', B9, c9, 4, 0);

    // C10 自己資本比率
    var c10 = 0;
    if (blank(B10)) warn.push('自己資本比率が取れていません(0点扱い)');
    else c10 = B10 >= f15(ind.eq * 1.1) ? 2 : (B10 >= f15(ind.eq * 0.9) ? 1 : 0);
    add('eq', '自己資本比率', B10, c10, 2, 0);

    // C11 有利子負債
    var c11 = 0;
    var debtEx = DEBT_EXCLUDE.indexOf(i.industry) >= 0;
    if (debtEx) { /* 銀行は対象外(0点) */ }
    else if (blank(B11)) warn.push('有利子負債比率が取れていません(0点扱い)');
    else c11 = B11 <= 50 ? 2 : (B11 <= 100 ? 1 : (B11 <= 200 ? 0 : -1));
    if (debtEx) add('debt', '有利子負債比率(銀行は対象外)', B11, 0, 0, 0); else add('debt', '有利子負債比率', B11, c11, 2, -1);

    // C12 配当性向
    var c12 = 0;
    if (blank(B12)) warn.push('配当性向が取れていません(0点扱い)');
    else if (B12 >= 0) c12 = (B12 >= ind.pl && B12 <= ind.pu) ? 3 : (B12 < ind.pl ? 2 : 0);
    add('payout', '配当性向', B12, c12, 3, 0);

    // C13 連続増配
    var c13 = 0;
    if (blank(B13)) warn.push('連続増配年数が取れていません(0点扱い)');
    else c13 = B13 >= 10 ? 6 : (B13 >= 7 ? 4 : (B13 >= 5 ? 3 : (B13 >= 3 ? 1 : -1)));
    add('inc', '連続増配年数', B13, c13, 6, -1);

    // C14 黒字年数
    var c14 = 0;
    if (blank(B14)) warn.push('連続黒字年数が取れていません(0点扱い)');
    else c14 = B14 >= 10 ? 5 : (B14 >= 7 ? 3 : (B14 >= 5 ? 1 : (B14 >= 0 ? -1 : 0)));
    add('profit', KEI_SECTORS.indexOf(i.industry) >= 0 ? '黒字年数(金融は経常利益)' : '黒字年数(営業利益)', B14, c14, 5, -1);

    // C15 ROA(金融のみ)
    var c15 = blank(B15) ? 0 : (B15 >= 0.6 ? 2 : (B15 >= 0.4 ? 1 : 0));
    if (isFin && blank(B15)) warn.push('金融のためROAが必要です(0点扱い)');
    add('roa', 'ROA(金融のみ)', isFin ? B15 : null, c15, 2, 0);

    // C16 10年増配
    var c16 = 0;
    if (blank(B16)) warn.push('10年増配回数が取れていません(0点扱い)');
    else c16 = B16 === 10 ? 8 : (B16 >= 9 ? 6 : (B16 >= 7 ? 4 : (B16 >= 5 ? 2 : (B16 >= 3 ? 1 : 0))));
    add('inc10', '10年増配回数', B16, c16, 8, 0);

    // C17 10年減配
    var c17 = 0;
    if (blank(B17)) warn.push('10年減配回数が取れていません(0点扱い)');
    else c17 = B17 >= 5 ? -15 : (B17 >= 4 ? -12 : (B17 >= 3 ? -9 : (B17 >= 2 ? -6 : (B17 >= 1 ? -3 : 0))));
    add('dec10', '10年減配回数', B17, c17, 0, -15);

    var old = c5 + c6 + c7 + c8 + c9 + c10 + c11 + c12 + c13 + c14 + c15 + c16 + c17;

    // 業界平均の見立て(C21)
    var valuation = (c5 === 2 && c6 === 2) ? '超割安' : ((c5 >= 1 && c6 >= 1) ? '割安' : ((c5 === 0 && c6 === 0) ? '割高' : '普通'));

    // 購入基準 D5
    var D5 = null;
    if (!blank(price) && !blank(B5) && !blank(B6) && B5 !== 0 && B6 !== 0) {
      var a = price * (ind.per / B5), b = price * (ind.pbr / B6);
      var avg = (a + b) / 2;
      if (isFinite(avg)) D5 = avg;
    }

    // ---- 追加評価 ----
    var dps = parseNum(i.dps), eps = parseNum(i.eps);
    var pb = (blank(dps) || blank(eps) || eps <= 0) ? null : f15(dps / eps * 100);    // 予想配当性向
    var plUpper = ind.pu;
    var b1 = (pb === null) ? 0 : (pb <= plUpper ? 0 : (pb <= 80 ? -1 : (pb <= 100 ? -3 : -5)));
    if (pb === null) warn.push('予想EPS/予想配当が未入力で、予想配当性向が出ません(B1は0点扱い)');

    var op0 = parseNum(i.op0), opPrev = parseNum(i.opPrev), opNext = parseNum(i.opNext);
    var opChg = (blank(op0) || blank(opPrev) || opPrev <= 0) ? null : f15((op0 / opPrev - 1) * 100);
    var opNextUp = (blank(opNext) || blank(op0)) ? null : (opNext > op0 ? '増益' : '増益でない');
    var b2 = 0;
    if (opChg === null) warn.push('営業利益(直近・前期)が未入力です(B2は0点扱い)');
    else if (opChg <= -30) b2 = opNextUp === '増益' ? -1 : -3;
    else if (opChg <= -10) b2 = opNextUp === '増益' ? 0 : -1;

    var base = parseNum(i.b3base);
    var cond1 = (B13 !== null && !blank(B13) && B13 >= 3) || (!blank(B17) && B17 === 0) ? 1 : 0;
    var cond2 = (pb === null) ? 0 : (pb <= plUpper ? 1 : 0);
    var cond = i.b3cond === 'あり' ? 1 : 0;
    var b3 = 0;
    if (!blank(base)) {
      if (cond1 + cond2 === 2) b3 = Math.max(0, base - cond);
      else if (cond1 + cond2 === 1) b3 = Math.max(0, base - cond - 1);
    }
    var b3note = blank(base) ? '方針未確認(0点)' : (cond1 + cond2 < 2 ? '宣言のみ/裏づけ不足' : '裏づけあり');

    var div = parseNum(i.divTotal), cf0 = parseNum(i.cf0), cf3 = parseNum(i.cf3);
    var ratio = null;
    if (!(blank(div) || (blank(cf0) && blank(cf3)))) {
      var den = !blank(cf3) ? cf3 : cf0;
      ratio = den <= 0 ? 999 : f15(div / den * 100);
    }
    var cfExcluded = CF_EXCLUDE.indexOf(i.industry) >= 0;
    var b5 = (cfExcluded || ratio === null) ? 0 : (ratio > 100 ? -3 : (ratio > 70 ? -1 : 0));
    var b5note = cfExcluded ? '金融のため対象外(0点)' : (ratio === null ? '未確認(0点)' : (ratio > 100 ? '配当が営業CFを超過。要注意' : ''));

    var adj = b1 + b2 + b3 + b5;
    var total = old + adj;
    var verdict = total >= 23 ? '買い' : (total >= 18 ? '監視' : '見送り');

    var action;
    if (D5 === null) action = '購入基準なし(要確認)';
    else if (verdict === '見送り') action = '見送り';
    else if (!blank(price) && price <= D5) action = verdict === '買い' ? '買い' : '監視（買い場）';
    else if (!blank(price) && price <= f15(D5 * 1.05)) action = verdict === '買い' ? '買い（分割）' : '監視（分割検討）';
    else action = '見送り';

    return {
      ok: true, warn: warn, items: items, old: old, adj: adj, total: total, verdict: verdict, action: action,
      valuation: valuation, D5: D5, buyBase: D5 === null ? null : round(D5, 0), splitLimit: D5 === null ? null : round(D5 * 1.05, 0),
      floorRef: D5 === null ? null : round(D5 * 0.95, 0), price: price, D7: D7,
      extra: [
        { key: 'b1', label: 'B1 予想配当性向', raw: pb === null ? null : round(pb, 1), pts: b1, max: 0, min: -5, note: pb === null ? '予想EPS/配当が未入力' : ('業種上限 ' + plUpper + '%') },
        { key: 'b2', label: 'B2 営業利益トレンド', raw: opChg === null ? null : round(opChg, 1), pts: b2, max: 0, min: -3, note: opChg === null ? '営業利益が未入力' : ('来期予想 ' + (opNextUp || '不明')) },
        { key: 'b3', label: 'B3 配当方針', raw: blank(base) ? null : base, pts: b3, max: 3, min: 0, note: b3note },
        { key: 'b5', label: 'B5 営業CFカバー', raw: ratio === null ? null : round(ratio, 1), pts: b5, max: 0, min: -3, note: b5note }
      ],
      vals: { B5: B5, B6: B6, B8: B8, B9: B9, B10: B10, B11: B11, B12: B12, B13: B13, B14: B14, B15: B15, B16: B16, B17: B17, pb: pb, opChg: opChg }
    };
  }

  // 参考指標(点数には入れない): ミックス係数=PER×PBR(5以下が魅力的)、簡易理論株価=BPS+予想EPS×10、安全域=理論株価÷株価(2以上で合格・3以上が魅力的)
  function refIndicators(i) {
    var per = parseNum(i.per), pbr = parseNum(i.pbr), eps = parseNum(i.eps), bps = parseNum(i.bps), px = parseNum(i.price);
    var o = { mix: null, theory: null, safety: null, dgNext: null, dg3: parseNum(i.dg3), dg5: parseNum(i.dg5), dg10: parseNum(i.dg10) };
    var dps = parseNum(i.dps), dps0 = parseNum(i.dps0);
    if (dps > 0 && dps0 > 0) o.dgNext = round((dps / dps0 - 1) * 100, 1);
    if (per > 0 && pbr > 0) o.mix = round(per * pbr, 1);
    if (bps > 0 && eps !== null && eps > 0) { o.theory = Math.round(bps + eps * 10); if (px > 0) o.safety = round(o.theory / px, 1); }
    return o;
  }
  // 評価リスト: 候補銘柄(targets)と評価記録(records)から、各銘柄の状態(未評価/休み/済)と順番を決める
  //  休みの条件: 直近2回の行動判定がどちらも「見送り」(点数は問わない)、または直近5回の質的評価がすべて「監視」(行動判定は問わない)。期限なし。
  //  済み: 今期の開始日(6/1か12/1の直近)以降に評価がある。overrides[code] = 'rest' | 'active' で手動指定を優先。
  var REST_DAYS = 300, REST_SCORE = 10, WATCH_REST = 5;
  function roundStart(today) {
    var y = Number(today.slice(0, 4)), md = today.slice(5);
    if (md >= '12-01') return y + '-12-01';
    if (md >= '06-01') return y + '-06-01';
    return (y - 1) + '-12-01';
  }
  function addDays(d, n) { var t = new Date(d + 'T00:00:00Z'); t.setUTCDate(t.getUTCDate() + n); return t.toISOString().slice(0, 10); }
  function buildQueue(targets, records, opts) {
    opts = opts || {};
    var today = opts.today, since = opts.since || roundStart(today), ov = opts.overrides || {}, skipped = opts.skipped || [];
    var byCode = {};
    (records || []).forEach(function (r) {
      var c = String(r['銘柄コード']); (byCode[c] = byCode[c] || []).push([String(r['評価日']).slice(0, 10), r['最終スコア'], r['行動判定'], r['質的評価']]);
    });
    var rank = { '買い': 0, '監視': 1, '見送り': 2 };
    var list = (targets || []).map(function (t, idx) {
      var c = String(t.c), h = (t.h || []).concat(byCode[c] || []), seen = {};
      h = h.filter(function (x) { var k = x[0]; if (seen[k]) return false; seen[k] = 1; return true; });   // 同じ日の重複は1つ(記録側が優先されるよう先に記録を見る必要はなく、同日は同一評価とみなす)
      h.sort(function (a, b) { return a[0] < b[0] ? -1 : (a[0] > b[0] ? 1 : 0); });
      var last = h.length ? h[h.length - 1] : null, prev = h.length > 1 ? h[h.length - 2] : null;
      var ruleRest = !!(last && prev && last[2] === '見送り' && prev[2] === '見送り');
      var watchRest = h.length >= WATCH_REST && h.slice(-WATCH_REST).every(function (x) { return x[3] === '監視'; });
      var until = last ? addDays(last[0], REST_DAYS) : null;
      var status, why = '';
      if (last && last[0] >= since) status = 'done';
      else if (ov[c] === 'done@' + since) { status = 'done'; why = '手動で済'; }
      else if (ov[c] === 'active') status = 'todo';
      else if (ov[c] === 'rest') { status = 'rest'; why = '手動で休み'; }
      else if (ruleRest) { status = 'rest'; why = '見送り2回連続(自分で評価し直すまで休み)'; }
      else if (watchRest) { status = 'rest'; why = '監視が' + WATCH_REST + '回連続(休みを解除するまで評価しません)'; }
      else status = 'todo';
      var act = last ? String(last[2] || '') : '';
      var pr = act.indexOf('買い') === 0 ? 0 : (act.indexOf('監視') === 0 ? 1 : 2);
      return { c: c, n: t.n, i: t.i, status: status, why: why, ruleRest: ruleRest, last: last, idx: idx, pr: pr, skipped: skipped.indexOf(c) >= 0 };
    });
    var todo = list.filter(function (x) { return x.status === 'todo'; });
    todo.sort(function (a, b) { return (a.skipped - b.skipped) || (a.pr - b.pr) || (a.idx - b.idx); });
    return { list: list, next: todo, since: since };
  }

  var api = { parseDividend: parseDividend, buildQueue: buildQueue, roundStart: roundStart, refIndicators: refIndicators, IND: IND, IND_ROWS: IND_ROWS, parsePaste: parsePaste, parsePerformance: parsePerformance, parseCF: parseCF, crossCheck: crossCheck, evaluate: evaluate, parseNum: parseNum, round: round, LABELS: LABELS, ROA_SECTORS: ROA_SECTORS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.KabuEngine = api;
})(typeof window !== 'undefined' ? window : this);
