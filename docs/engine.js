/* 株買付判断 評価エンジン(Excel版v5の数式をそのまま移植)
   配点・しきい値は v5 の「買付判断」「追加評価」シートと同一。変更しないこと。 */
(function (root) {
  'use strict';

  // 業種平均(v5「業種平均」シート): [業種, 自己資本比率, 営業利益率, ROE, 配当性向下限, 配当性向上限, PER, PBR, ROA]
  var IND_ROWS = [
    ['食料品',45,10,8,30,60,18,1.2,null],['建設業',50,8,10,20,50,15,1.1,null],['銀行業',6,100,7,20,50,11,0.6,0.3],
    ['不動産業',35,20,12,30,70,14,1.3,null],['卸売業',40,5,10,25,60,13,1,null],['小売業',35,4,10,25,60,18,1.4,null],
    ['情報・通信業',55,18,15,20,50,25,2,null],['サービス業',45,12,13,25,60,20,1.8,null],['電気機器',55,8,12,25,60,22,1.8,null],
    ['機械',50,10,12,25,60,18,1.5,null],['化学',55,12,10,30,60,17,1.4,null],['医薬品',65,20,15,30,60,25,2.2,null],
    ['陸運業',40,6,8,25,60,14,1.1,null],['海運業',45,15,15,20,50,10,0.9,null],['電力・ガス',30,10,8,30,70,12,0.8,null],
    ['保険',10,100,8,30,60,10,0.8,0.9],['パルプ・紙',40,5,8,25,60,12,0.9,null],['鉱業',45,20,15,30,60,8,0.9,null],
    ['商社',35,100,13,25,50,10,1.1,1.7],['輸送機器',40,8,11,25,50,11,1,null],['その他金融',20,100,10,30,50,11,1.3,1],
    ['金属製品',45,7,9,25,60,14,1.2,1],['非鉄金属',40,9,11,25,60,13,1.1,1.1],['その他製品',55,10,12,25,60,18,1.6,1.3],
    ['繊維製品',50,6,8,25,60,12,1,0.9],['精密機器',60,12,14,25,60,22,2,1.6],['メガバンク',13,100,9,40,50,14,1,0.6]
  ];
  var IND = {};
  IND_ROWS.forEach(function (r) {
    IND[r[0]] = { eq: r[1], opm: r[2], roe: r[3], pl: r[4], pu: r[5], per: r[6], pbr: r[7], roa: r[8] };
  });

  var ROA_SECTORS = ['銀行業', '保険', '証券', 'メガバンク', 'その他金融'];       // 旧式どおり金融のみROAを採点
  var CF_EXCLUDE = ['銀行業', 'メガバンク', '保険', 'その他金融'];               // B5の対象外
  var NO_CHECK_SECTORS = ['銀行業', '保険', '不動産', '商社'];                    // PER×PBRチェックの除外(v5の式のまま)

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
    profitYears: '連続黒字年数（営業利益）', inc10: '10年間の増配回数', dec10: '10年間の減配回数'
  };
  function normLabel(s) { return nfkc(s).replace(/\s/g, ''); }
  function parsePaste(text) {
    var out = { found: {}, raw: {}, missing: [] };
    var lines = nfkc(text).split(/\r?\n/);
    var map = {};                              // 正規化ラベル → 値文字列
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i];
      if (!line.trim()) continue;
      var parts = line.split('\t');
      if (parts.length >= 2) {
        var k = normLabel(parts[0]);
        var v = parts.slice(1).join('\t').trim();
        if (!(k in map) || map[k] === '') map[k] = v;
      } else {
        // ラベルだけの行 → 次の空でない行を値として扱う
        var key = normLabel(line);
        var j = i + 1;
        while (j < lines.length && !lines[j].trim()) j++;
        if (j < lines.length && !(key in map)) { map[key] = lines[j].trim(); }
      }
    }
    Object.keys(LABELS).forEach(function (f) {
      var key = normLabel(LABELS[f]);
      if (key in map) { out.raw[f] = map[key]; out.found[f] = parseNum(map[key]); }
      else { out.missing.push(f); out.found[f] = null; }
    });
    // 連続増配「10期以上」は頭打ちなので実年数の上書きを促す
    out.incCapped = /以上/.test(out.raw.incYears || '');
    return out;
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
    if (blank(B11)) warn.push('有利子負債比率が取れていません(0点扱い)');
    else c11 = B11 <= 50 ? 2 : (B11 <= 100 ? 1 : (B11 <= 200 ? 0 : -1));
    add('debt', '有利子負債比率', B11, c11, 2, -1);

    // C12 配当性向
    var c12 = 0;
    if (blank(B12)) warn.push('配当性向が取れていません(0点扱い)');
    else if (B12 >= 0) c12 = (B12 >= ind.pl && B12 <= ind.pu) ? 3 : (B12 < ind.pl ? 2 : 0);
    add('payout', '配当性向', B12, c12, 3, 0);

    // C13 連続増配
    var c13 = 0;
    if (blank(B13)) warn.push('連続増配年数が取れていません(0点扱い)');
    else c13 = B13 >= 20 ? 10 : (B13 >= 15 ? 8 : (B13 >= 10 ? 6 : (B13 >= 7 ? 4 : (B13 >= 5 ? 3 : (B13 >= 3 ? 1 : -1)))));
    add('inc', '連続増配年数', B13, c13, 10, -1);

    // C14 黒字年数
    var c14 = 0;
    if (blank(B14)) warn.push('連続黒字年数が取れていません(0点扱い)');
    else c14 = B14 >= 10 ? 5 : (B14 >= 7 ? 3 : (B14 >= 5 ? 1 : (B14 >= 0 ? -1 : 0)));
    add('profit', '黒字年数(営業利益)', B14, c14, 5, -1);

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

  var api = { IND: IND, IND_ROWS: IND_ROWS, parsePaste: parsePaste, evaluate: evaluate, parseNum: parseNum, round: round, LABELS: LABELS, ROA_SECTORS: ROA_SECTORS };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.KabuEngine = api;
})(typeof window !== 'undefined' ? window : this);
