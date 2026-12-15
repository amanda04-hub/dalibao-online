/* 沿用舊案：學校舊案裡的工程會範本（投標須知、各類契約、投標廠商聲明書），在使用者電腦上換成工程會最新版。
   做法與 tools/merge3.py、tools/carry_choices.py、tools/update_templates.py 相同（Python 版每週用在大禮包範本庫）：
   1. 認出這份是哪一種工程會範本、照哪一版做的。
   2. 三方合併：工程會舊版（base）× 學校舊案（ours）× 工程會最新版（theirs），學校的勾選、填寫、增刪搬到最新版上，
      工程會修正的段落藍字黃底。
   3. 對不上、或工程會幾乎整份改寫時：用最新版，只把勾選與填空搬過去。
   工程會各版條文從本網站的 pcc/ 資料夾讀（每週一自動更新），舊案檔案只在這台電腦處理，不會上傳。 */
"use strict";

/* ---------- difflib.SequenceMatcher（Python 標準函式庫的同一套演算法，autojunk=False） ---------- */
class SM {
  constructor(a, b) {
    this.a = a; this.b = b; this.b2j = new Map(); this._mb = null;
    for (let j = 0; j < b.length; j++) { const k = b[j]; const l = this.b2j.get(k); if (l) l.push(j); else this.b2j.set(k, [j]); }
  }
  longest(alo, ahi, blo, bhi) {
    let bi = alo, bj = blo, bs = 0, j2len = new Map();
    for (let i = alo; i < ahi; i++) {
      const nj = new Map(), idx = this.b2j.get(this.a[i]);
      if (idx) for (const j of idx) {
        if (j < blo) continue;
        if (j >= bhi) break;
        const k = (j2len.get(j - 1) || 0) + 1;
        nj.set(j, k);
        if (k > bs) { bi = i - k + 1; bj = j - k + 1; bs = k; }
      }
      j2len = nj;
    }
    return [bi, bj, bs];
  }
  blocks() {
    if (this._mb) return this._mb;
    const la = this.a.length, lb = this.b.length, q = [[0, la, 0, lb]], mb = [];
    while (q.length) {
      const [alo, ahi, blo, bhi] = q.pop();
      const [i, j, k] = this.longest(alo, ahi, blo, bhi);
      if (k) {
        mb.push([i, j, k]);
        if (alo < i && blo < j) q.push([alo, i, blo, j]);
        if (i + k < ahi && j + k < bhi) q.push([i + k, ahi, j + k, bhi]);
      }
    }
    mb.sort((x, y) => x[0] - y[0] || x[1] - y[1] || x[2] - y[2]);
    let i1 = 0, j1 = 0, k1 = 0;
    const out = [];
    for (const [i2, j2, k2] of mb) {
      if (i1 + k1 === i2 && j1 + k1 === j2) k1 += k2;
      else { if (k1) out.push([i1, j1, k1]); i1 = i2; j1 = j2; k1 = k2; }
    }
    if (k1) out.push([i1, j1, k1]);
    out.push([la, lb, 0]);
    return (this._mb = out);
  }
  opcodes() {
    let i = 0, j = 0;
    const out = [];
    for (const [ai, bj, size] of this.blocks()) {
      let tag = "";
      if (i < ai && j < bj) tag = "replace"; else if (i < ai) tag = "delete"; else if (j < bj) tag = "insert";
      if (tag) out.push([tag, i, ai, j, bj]);
      i = ai + size; j = bj + size;
      if (size) out.push(["equal", ai, i, bj, j]);
    }
    return out;
  }
  ratio() { const m = this.blocks().reduce((s, x) => s + x[2], 0); return calc(m, this.a.length + this.b.length); }
  quick() {
    const full = new Map();
    for (const x of this.b) full.set(x, (full.get(x) || 0) + 1);
    const avail = new Map();
    let m = 0;
    for (const x of this.a) {
      const n = avail.has(x) ? avail.get(x) : (full.get(x) || 0);
      avail.set(x, n - 1);
      if (n > 0) m++;
    }
    return calc(m, this.a.length + this.b.length);
  }
  realQuick() { return calc(Math.min(this.a.length, this.b.length), this.a.length + this.b.length); }
}
const calc = (m, l) => l ? 2 * m / l : 1;
const chars = s => typeof s === "string" ? s.split("") : s;      // 以字串位置為單位，後面切字串才對得上
const sm = (a, b) => new SM(chars(a), chars(b));
const reEsc = s => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/* ---------- Word 段落文字（與 merge3.py 相同：w:t 與 w:sym，方框兩種寫法當成同一種） ---------- */
const MW = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const EMPTY = "□☐", FULL = "■☑☒";
const canon = c => EMPTY.includes(c) ? "□" : FULL.includes(c) ? "■" : c;
const mnorm = s => [...s].map(canon).join("").normalize("NFKC").replace(/\s+/g, "");
const mkey = s => mnorm(s).replace(/[□■]/g, "").replace(/^([一二三四五六七八九十百]+、|[(（][一二三四五六七八九十0-9-]+[)）]|\d+[.、])/, "");
const VER_LINE = /^\(?\d{3}\.\d{1,2}\.\d{1,2}(版本?|修正)\)?$/;

function mOwnP(el) { for (let x = el.parentNode; x; x = x.parentNode) if (x.localName === "p" && x.namespaceURI === MW) return x; return null; }
function mSegs(p) {
  const out = [];
  let pos = 0;
  for (const el of p.getElementsByTagNameNS(MW, "*")) {
    if (el.localName !== "t" && el.localName !== "sym") continue;
    if (mOwnP(el) !== p) continue;
    let s;
    if (el.localName === "t") s = el.textContent;
    else { const c = parseInt(el.getAttributeNS(MW, "char") || el.getAttribute("w:char"), 16); s = isNaN(c) ? "□" : String.fromCodePoint(c); }
    out.push({el, s, a: pos, b: pos + s.length});
    pos += s.length;
  }
  return out;
}
const mText = p => mSegs(p).map(g => g.s).join("");
const visible = s => s.replace(//g, "□").replace(//g, "■");
function newT(doc, text) { const t = doc.createElementNS(MW, "w:t"); t.textContent = text; t.setAttribute("xml:space", "preserve"); return t; }
function symToT(el, text) { const t = newT(el.ownerDocument, text); el.parentNode.replaceChild(t, el); return t; }
function setT(el, text) { el.textContent = text; el.setAttribute("xml:space", "preserve"); }
function span(p, s, e, rep) {
  rep = visible(rep);
  const sg = mSegs(p);
  if (!sg.length) {
    const r = p.ownerDocument.createElementNS(MW, "w:r");
    r.appendChild(newT(p.ownerDocument, rep));
    p.appendChild(r);
    return;
  }
  if (s === e) {
    for (let {el, s: txt, a, b} of sg) {
      if ((a < s && s <= b) || (s === 0 && a === 0)) {
        if (el.localName === "sym") el = symToT(el, txt);
        const k = s - a, cur = el.textContent;
        setT(el, cur.slice(0, k) + rep + cur.slice(k));
        return;
      }
    }
    let {el, s: txt} = sg[sg.length - 1];
    if (el.localName === "sym") el = symToT(el, txt);
    setT(el, el.textContent + rep);
    return;
  }
  let first = true;
  for (let {el, s: txt, a, b} of sg) {
    if (b <= s || a >= e) continue;
    if (el.localName === "sym") el = symToT(el, txt);
    const x = Math.max(s, a) - a, y = Math.min(e, b) - a;
    setT(el, txt.slice(0, x) + (first ? rep : "") + txt.slice(y));
    first = false;
  }
}
function setText(p, target) {
  const cur = mText(p);
  for (const [tag, i1, i2, j1, j2] of sm(cur, target).opcodes().reverse()) if (tag !== "equal") span(p, i1, i2, target.slice(j1, j2));
}
function markRev(p) {
  for (const r of [...p.getElementsByTagNameNS(MW, "r")]) {
    if (mOwnP(r) !== p) continue;
    if (![...r.childNodes].some(n => n.localName === "t" || n.localName === "sym")) continue;
    setProp(r, "color", "0000FE");
    setProp(r, "highlight", "yellow");
  }
}
const bodyParas = doc => [...doc.getElementsByTagNameNS(MW, "body")[0].getElementsByTagNameNS(MW, "p")];

/* ---------- 三方合併（merge3.py） ---------- */
function transfer(b, o, t) {
  let res = t;
  const U = "_＿╴";
  for (let [tag, i1, i2, j1, j2] of sm(b, o).opcodes().reverse()) {
    if (tag === "equal") continue;
    if ([...b.slice(Math.max(0, i1 - 1), i2 + 1)].some(c => U.includes(c))) {
      while (i1 > 0 && U.includes(b[i1 - 1])) i1--;
      while (i2 < b.length && U.includes(b[i2])) i2++;
      while (j1 > 0 && U.includes(o[j1 - 1])) j1--;
      while (j2 < o.length && U.includes(o[j2])) j2++;
    }
    const seg = b.slice(i1, i2), rep = o.slice(j1, j2);
    if (!seg.trim() && !rep.trim()) continue;
    let done = false;
    if (/^[_＿╴○\s]+$/.test(seg || "_")) {
      for (const ctx of [6, 4, 3, 2]) {
        const lpart = b.slice(Math.max(0, i1 - ctx), i1), rpart = b.slice(i2, i2 + ctx);
        const re = new RegExp(reEsc(lpart) + (seg ? "[_＿╴○\\s]+" : "") + reEsc(rpart), "g");
        const ms = [...res.matchAll(re)];
        if (ms.length === 1) {
          const m = ms[0];
          res = res.slice(0, m.index) + lpart + rep + rpart + res.slice(m.index + m[0].length);
          done = true;
          break;
        }
      }
      if (done) continue;
    }
    for (const ctx of [12, 8, 5, 3]) {
      const pl = b.slice(Math.max(0, i1 - ctx), i1), pr = b.slice(i2, i2 + ctx), pat = pl + seg + pr;
      if (pat.length >= 3 && res.split(pat).length - 1 === 1) {
        const at = res.indexOf(pat) + pl.length;
        res = res.slice(0, at) + rep + res.slice(at + seg.length);
        done = true;
        break;
      }
    }
    if (!done) return null;
  }
  return res;
}
function align(A, B) {
  const m = new Map(), ins = [];
  for (const [tag, i1, i2, j1, j2] of sm(A, B).opcodes()) {
    if (tag === "equal") for (let k = 0; k < i2 - i1; k++) m.set(i1 + k, j1 + k);
    else if (tag === "insert") for (let j = j1; j < j2; j++) ins.push([i1 - 1, j]);
    else if (tag === "replace") {
      let jj = j1;
      for (let i = i1; i < i2; i++) {
        let best = null;
        for (let j = jj; j < Math.min(j2, jj + 8); j++) {
          const s = sm(A[i], B[j]);
          if (s.realQuick() < 0.5 || s.quick() < 0.5) continue;
          const r = s.ratio();
          if (r >= 0.5 && (!best || r > best[0])) best = [r, j];
        }
        if (best) {
          for (let j = jj; j < best[1]; j++) ins.push([i - 1, j]);
          m.set(i, best[1]);
          jj = best[1] + 1;
        }
      }
      for (let j = jj; j < j2; j++) ins.push([i2 - 1, j]);
    }
  }
  return [m, ins];
}
function similarity(baseTexts, oursTexts) {
  const A = baseTexts.map(mnorm).filter(Boolean), B = oursTexts.map(mnorm).filter(Boolean);
  return sm(A, B).blocks().reduce((s, x) => s + x[2], 0) / Math.max(B.length, 1);
}
function closestOld(oRaw, bRaw, olds) {
  const on = mnorm(oRaw);
  let best = bRaw, bestR = sm(mnorm(bRaw), on).ratio();
  for (const x of olds) {
    const s = sm(mnorm(x), on);
    if (s.realQuick() <= bestR || s.quick() <= bestR) continue;
    const r = s.ratio();
    if (r > bestR) { best = x; bestR = r; }
  }
  return best;
}
function merge3(bTexts, O, T, {stale = new Set(), recent = new Set(), olds = []} = {}) {
  const op = bodyParas(O), tp = bodyParas(T);
  const bt = bTexts.map(mnorm), ot = op.map(p => mnorm(mText(p))), tt = tp.map(p => mnorm(mText(p)));
  const oursStale = ot.filter(x => x && stale.has(mkey(x))).map(mkey);
  const isStale = k => stale.has(mkey(ot[k]));
  const replacedByOld = i => {
    const kb = mkey(bt[i]);
    if (oursStale.length && recent.has(kb)) return true;
    return oursStale.some(s => sm(kb, s).ratio() >= 0.6);
  };
  const [mBO, insO] = align(bt, ot), [mBT, insT] = align(bt, tt);
  const rep = {"學校改的段落": 0, "工程會改的段落": 0, "兩邊都改已合併": 0, "要人看": []};
  const pccChanged = new Set(insT.map(x => x[1]));
  for (const [i, j] of mBT) if (tt[j] !== bt[i]) pccChanged.add(j);
  const sets = [], dels = [];
  for (let i = 0; i < bt.length; i++) {
    const j = mBT.get(i), k = mBO.get(i);
    const oChanged = k !== undefined && ot[k] !== bt[i];
    let tChanged = j !== undefined && tt[j] !== bt[i];
    if (j === undefined) {
      if (oChanged) rep["要人看"].push({"情形": "工程會新版刪掉了這段，舊案原本有填寫", "舊案": mText(op[k]).slice(0, 200)});
      continue;
    }
    if (k === undefined) {
      if (!bt[i]) continue;
      if (replacedByOld(i)) continue;
      if (!tChanged) { dels.push(tp[j]); rep["學校改的段落"]++; }
      else rep["要人看"].push({"情形": "舊案刪掉的段落，工程會新版有修改，先保留新版", "新版": mText(tp[j]).slice(0, 200)});
      continue;
    }
    if (oChanged && isStale(k)) continue;
    if (oChanged) {
      const bRaw = bTexts[i];
      const old = olds.length ? closestOld(mText(op[k]), bRaw, olds) : bRaw;
      const bUse = old;
      if (old !== bRaw) tChanged = true;
      if (!tChanged) { sets.push([tp[j], mText(op[k])]); rep["學校改的段落"]++; }
      else {
        const nw = transfer(bUse, mText(op[k]), mText(tp[j]));
        if (nw !== null) { sets.push([tp[j], nw]); rep["兩邊都改已合併"]++; }
        else if (VER_LINE.test(ot[k]) && VER_LINE.test(tt[j])) { /* 版次那一行：用新版 */ }
        else rep["要人看"].push({"情形": "工程會改了條文，舊案的勾選或填寫搬不過去，先用新版", "新版": mText(tp[j]).slice(0, 200), "舊案": mText(op[k]).slice(0, 200)});
      }
    }
  }
  for (const [p, text] of sets) setText(p, text);
  // 學校加的段落：接在對應的新版段落後面（含圖片、連結、註腳的段落搬過去會壞檔：列給人看）
  const groups = new Map();
  for (const [a, k] of insO) { if (!groups.has(a)) groups.set(a, []); groups.get(a).push(k); }
  for (const [a, ks] of groups) {
    let aa = a;
    while (aa >= 0 && !mBT.has(aa)) aa--;
    let anchor = aa >= 0 ? tp[mBT.get(aa)] : null;
    for (const k of ks) {
      const src = op[k];
      if (!ot[k] || isStale(k)) continue;
      const risky = /r:(id|embed|link)=|footnoteReference|endnoteReference|commentReference/.test(new XMLSerializer().serializeToString(src));
      if (!anchor || anchor.parentNode.localName !== src.parentNode.localName || risky) {
        rep["要人看"].push({"情形": "舊案加的段落沒辦法自動放進新版，請自己貼上", "舊案": mText(src).slice(0, 200)});
        continue;
      }
      const nw = T.importNode(src, true);
      anchor.parentNode.insertBefore(nw, anchor.nextSibling);
      anchor = nw;
      rep["學校改的段落"]++;
    }
  }
  const changed = [...pccChanged].sort((x, y) => x - y).filter(j => tt[j]);
  rep["工程會改的段落"] = changed.length;
  if (changed.length > 0.3 * tt.filter(Boolean).length) rep["工程會大幅修正"] = true;
  else changed.forEach(j => markRev(tp[j]));
  for (const p of dels) {
    const par = p.parentNode;
    if (!par) continue;
    const onlyP = par.localName === "tc" && [...par.childNodes].filter(n => n.localName === "p").length === 1;
    if (onlyP || p.getElementsByTagNameNS(MW, "sectPr").length) setText(p, "");
    else par.removeChild(p);
  }
  return rep;
}

/* ---------- 勾選與填空搬到新版（carry_choices.py） ---------- */
const BOX_E = "□☐", BOX_F = "■☑☒";
const isBox = c => BOX_E.includes(c) || BOX_F.includes(c);
const BLANK = "[_＿╴]{2,}|○{2,}|[　 ]{6,}";
function bare(s) {
  s = mnorm(s);
  s = s.replace(new RegExp(BLANK, "g"), "").replace(/[□■☐☑☒○_＿╴]/g, "");
  s = s.replace(/^([一二三四五六七八九十]+、|\([一二三四五六七八九十0-9-]+\)|\d+\.)/, "");
  return s.replace(/[:：。.]+$/, "");
}
function ctxOf(b, i, n = 4) {
  const out = [];
  for (let k = i - 1; k >= 0 && out.length < n; k--) if (b[k]) out.push(b[k]);
  return out.reverse().join("").slice(-80);
}
function opts(s) {
  const out = [];
  for (let i = 0; i < s.length; i++) if (isBox(s[i])) out.push([i, BOX_F.includes(s[i]), mnorm(s.slice(i + 1, i + 30).split(/[□■☐☑☒]/)[0]).slice(0, 12)]);
  return out;
}
function fills(t2, o) {
  let n = 0, last = 0;
  const out = [];
  for (const m of t2.matchAll(new RegExp(BLANK, "g"))) {
    const s0 = m.index, e0 = s0 + m[0].length;
    const left = mnorm(t2.slice(Math.max(0, s0 - 8), s0)).slice(-5), right = mnorm(t2.slice(e0, e0 + 8)).slice(0, 5);
    let fill = null;
    if (left || right) {
      for (let lw = left.length; lw > 1; lw--) {
        const L = left.slice(-lw);
        const i = L ? o.indexOf(L) : 0;
        if (i < 0) continue;
        const start = i + L.length;
        let cand;
        if (right) {
          const j = o.indexOf(right.slice(0, 3), start);
          if (j < 0 || j - start > 40) continue;
          cand = o.slice(start, j);
        } else cand = o.slice(start, start + 40).split(/[，。；：\n]/)[0];
        cand = cand.replace(/^[　 _＿╴]+|[　 _＿╴]+$/g, "");
        const near = mnorm(t2.slice(Math.max(0, s0 - 12), e0 + 12));
        if (cand && !new RegExp("^(" + BLANK + ")$").test(cand) && !near.includes(mnorm(cand))
            && !/^(新臺幣|新台幣|元|日|天|%)+$/.test(mnorm(cand))) fill = cand;
        break;
      }
    }
    out.push(t2.slice(last, s0));
    if (fill) { out.push(fill); n++; } else out.push(m[0]);
    last = e0;
  }
  out.push(t2.slice(last));
  return [out.join(""), n];
}
function carryPara(t, o) {
  let n;
  [t, n] = fills(t, o);
  const res = t.split("");
  const to = opts(t), used = new Set();
  for (const [, on, lab] of opts(o)) {
    if (!lab) continue;
    let best = null;
    to.forEach(([pos, , tl], k) => {
      if (used.has(k) || !tl) return;
      const L = Math.min(lab.length, tl.length);
      const r = L >= 2 ? sm(lab.slice(0, L), tl.slice(0, L)).ratio() : 0;
      if (r >= 0.75 && (!best || r > best[0])) best = [r, k, pos];
    });
    if (best) {
      used.add(best[1]);
      if (BOX_F.includes(res[best[2]]) !== on) { res[best[2]] = on ? "■" : "□"; n++; }
    }
  }
  return [res.join(""), n];
}
function carry(O, T) {
  const op = bodyParas(O), tp = bodyParas(T);
  const otx = op.map(mText), ttx = tp.map(mText);
  const ob = otx.map(bare), tb = ttx.map(bare);
  const todo = [];
  otx.forEach((s, k) => { if ([...s].some(isBox) || /○{2,}|\d/.test(s)) todo.push(k); });
  const rep = {"搬了": 0, "沒搬到": []};
  const fillable = [];
  ttx.forEach((s, j) => { if (tb[j] && (new RegExp(BLANK).test(s) || [...s].some(isBox))) fillable.push(j); });
  const pairs = [], nO = Math.max(op.length, 1), nT = Math.max(tp.length, 1);
  for (const k of todo) {
    const ticked = [...otx[k]].some(c => BOX_F.includes(c));
    for (const j of fillable) {
      const s = sm(ob[k], tb[j]);
      if (s.realQuick() < 0.5 || s.quick() < 0.5) continue;
      const r = s.ratio(), short = Math.min(ob[k].length, tb[j].length) < 20;
      if (r < (short ? 0.85 : 0.6)) continue;
      let score = r - 0.3 * Math.abs(k / nO - j / nT) + (ticked ? 0.3 : 0);
      if (short) {
        const cr = sm(ctxOf(ob, k), ctxOf(tb, j)).ratio();
        if (cr < 0.25 && Math.abs(k / nO - j / nT) > 0.05) continue;
        score += 0.6 * cr;
      }
      pairs.push([score, k, j]);
    }
  }
  pairs.sort((x, y) => y[0] - x[0] || y[1] - x[1] || y[2] - x[2]);
  const match = new Map(), used = new Set();
  for (const [, k, j] of pairs) if (!match.has(k) && !used.has(j)) { match.set(k, j); used.add(j); }
  for (const k of todo) {
    const o = otx[k];
    if (!match.has(k)) {
      if ([...o].some(c => BOX_F.includes(c)) || /○{2,}/.test(o)) rep["沒搬到"].push(o.trim().slice(0, 80));
      continue;
    }
    const j = match.get(k);
    const [nw, n] = carryPara(mText(tp[j]), o);
    if (n) { setText(tp[j], nw); rep["搬了"] += n; }
    else if ([...o].some(c => BOX_F.includes(c)) && ![...mText(tp[j])].some(c => BOX_F.includes(c))) rep["沒搬到"].push(o.trim().slice(0, 80));
  }
  return rep;
}

/* ---------- 認出是哪一種工程會範本、哪一版 ---------- */
const PCC_MAP = [
  [/投標須知/, /評選須知|評審須知|審查須知/, 9808],
  [/統包.*契約/, /變更|封面|用印/, 9813],
  [/工程採購契約/, /統包|變更|封面|用印/, 9812],
  [/財物採購契約/, /藝文/, 9815],
  [/勞務採購契約/, /藝文/, 9816],
  [/技術服務契約/, /變更/, 9817],
  [/投標廠商聲明書/, /電子報價/, 9830],
];
const pccWhich = name => { for (const [inc, exc, eid] of PCC_MAP) if (inc.test(name) && !exc.test(name)) return eid; return null; };
function verOf(name, text) {
  const m = name.match(/(?<!\d)(1\d{2})(\d{2})(\d{2})(?!\d)/);
  if (m && +m[2] >= 1 && +m[2] <= 12 && +m[3] >= 1 && +m[3] <= 31) return m[1] + m[2] + m[3];
  const vs = [];
  for (const x of (text || "").matchAll(/(1\d{2})\s*[.．/年]\s*(\d{1,2})\s*[.．/月]\s*(\d{1,2})\s*日?\s*(?:修正)?\s*(?:版|修正)/g)) {
    const y = +x[1], mo = +x[2], d = +x[3];
    if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) vs.push(`${y}${String(mo).padStart(2, "0")}${String(d).padStart(2, "0")}`);
  }
  return vs.length ? vs.sort().pop() : "";
}
const PCC = {};
async function pccData(eid) {
  if (!PCC[eid]) {
    const [j, d] = await Promise.all([fetch(`pcc/${eid}.json`, {cache: "no-cache"}), fetch(`pcc/${eid}.docx`, {cache: "no-cache"})]);
    if (!j.ok || !d.ok) throw new Error("讀不到工程會範本資料");
    const data = await j.json();
    data.docx = new Uint8Array(await d.arrayBuffer());
    data.vlist = Object.keys(data.vers).sort().reverse();
    data.staleSet = new Set(data.stale);
    data.recentSet = new Set(data.chg.flatMap(c => c["新"].map(mkey)));
    PCC[eid] = data;
  }
  return PCC[eid];
}
function oldTexts(P, baseV) {
  const baseKeys = new Set(P.vers[baseV].map(mkey));
  let srcs = [];
  for (const v of P.vlist) if (v < baseV) srcs = srcs.concat(P.vers[v]);
  for (const c of P.chg) srcs = srcs.concat(c["舊"]);
  srcs = srcs.concat(srcs.map(s => s.replace(/^\s*[一二三四五六七八九十百]+、/, "")));
  const out = [], seen = new Set();
  for (const s of srcs) {
    const k = mkey(s);
    if (k.length >= 8 && !baseKeys.has(k) && !seen.has(s)) { seen.add(s); out.push(s); }
  }
  return out;
}

/* 一份舊案的工程會範本 → 最新版。回傳 {data: 新的 docx, rec: 紀錄}；不是工程會範本回傳 null。 */
function guessEids(name) {
  const e = pccWhich(name);
  if (e) return [e];
  if (/契約/.test(name) && !/變更|封面|用印|藝文|附件|議定/.test(name)) return [9812, 9813, 9815, 9816, 9817];
  if (/須知/.test(name) && !/評選|評審|審查/.test(name)) return [9808];
  if (/聲明書/.test(name) && !/電子報價/.test(name)) return [9830];
  return [];
}
async function updatePccDoc(name, bytes, eids) {
  eids = eids || guessEids(name);
  if (!eids.length) return null;
  const ents = unzip(bytes);
  const docEnt = ents.find(e => e.name === "word/document.xml");
  if (!docEnt) return null;
  const dec = new TextDecoder();
  const oSrc = dec.decode(await readEntry(docEnt));
  const parse = s => new DOMParser().parseFromString(s, "application/xml");
  const O = parse(oSrc);
  if (O.getElementsByTagName("parsererror").length || !O.getElementsByTagNameNS(MW, "body").length) return null;
  const oTexts = bodyParas(O).map(mText);
  let eid = eids[0];
  if (eids.length > 1) {                                     // 檔名只寫「契約」：跟每一種契約範本比，取最像的
    let best = -1;
    for (const x of eids) { const s = similarity((await pccData(x)).vers[(await pccData(x)).latest], oTexts); if (s > best) { best = s; eid = x; } }
  }
  const P = await pccData(eid);
  const body = O.getElementsByTagNameNS(MW, "body")[0];
  const top = [...body.childNodes].filter(n => n.localName === "p").slice(0, 40).map(mText).join("\n");
  const vTxt = verOf(name, top), latest = P.latest;
  let baseV;
  if (P.vers[vTxt]) baseV = vTxt;
  else if (vTxt && vTxt < latest && P.vlist.some(v => v > vTxt)) baseV = P.vlist.filter(v => v > vTxt).sort()[0];
  else baseV = P.vlist.slice(0, 6).map(v => [similarity(P.vers[v], oTexts), v]).sort((a, b) => b[0] - a[0] || (b[1] > a[1] ? 1 : -1))[0][1];
  const sim = similarity(P.vers[baseV], oTexts);
  const rec = {"範本": P.title, "原版次": baseV, "文件寫的版次": vTxt, "最新版": latest, "相似度": Math.round(sim * 1000) / 1000};
  if (sim < 0.5) return null;                               // 跟工程會範本差太多：當成學校自己的文件
  if (baseV === latest && sim >= 0.7) { rec["狀態"] = "最新"; return {data: bytes, rec}; }
  const lEnts = unzip(P.docx);
  const lDocEnt = lEnts.find(e => e.name === "word/document.xml");
  const tSrc = dec.decode(await readEntry(lDocEnt));
  const T = parse(tSrc);
  // 聲明書學校只填開頭的機關、案名：一律用最新版，把填的字搬過去（逐段合併會留下舊條文）
  if (eid === 9830 || sim < 0.7 || similarity(P.vers[baseV], P.vers[latest]) < 0.7) {
    const c = carry(O, T);
    rec["狀態"] = "改用工程會最新版，勾選已搬過來";
    rec["搬過來的勾選填寫"] = c["搬了"];
    rec["要人看"] = c["沒搬到"].map(x => ({"情形": "舊案原本勾選或填寫的這段，新版找不到對應的地方", "舊案": x}));
  } else {
    const r = merge3(P.vers[baseV], O, T, {stale: P.staleSet, recent: P.recentSet, olds: oldTexts(P, baseV)});
    if (r["工程會大幅修正"]) {
      const c = carry(parse(oSrc), T);
      r["搬過來的勾選填寫"] = c["搬了"];
      r["要人看"] = r["要人看"].filter(m => !/搬不過去|刪掉了這段|刪掉的段落/.test(m["情形"]))
        .concat(c["沒搬到"].map(x => ({"情形": "舊案原本勾選或填寫的這段，新版找不到對應的地方", "舊案": x})));
    }
    // 核對：近幾年工程會修正的主要新條文，文件裡都要有
    const blank = s => s.replace(/[_＿╴○]+/g, "");
    const have = blank(bodyParas(T).map(p => mkey(mText(p))).join(""));
    const now = new Set(P.vers[latest].map(mkey));
    for (const c of P.chg) {
      if (c.v > latest) continue;
      for (const line of c["新"]) {
        const k = mkey(line), bk = blank(k);
        if (k.length >= 12 && now.has(k) && !/^\s*[□■(（\[［A-Za-z0-9註]/.test(line) && !(have.includes(bk.slice(0, 15)) && have.includes(bk.slice(-15))))
          r["要人看"].push({"情形": "工程會修正的新條文沒有出現在文件裡，請照修正對照表補上", "新版": line.slice(0, 200), "對照表": c["表"]});
      }
    }
    Object.assign(rec, r, {"狀態": "已換成新版"});
  }
  const out = [];
  const xml = xmlStr(T, tSrc);
  for (const en of lEnts) {
    if (en.name === "word/document.xml") out.push({name: en.name, data: new TextEncoder().encode(xml)});
    else out.push({name: en.name, method: en.method, crc: en.crc, usize: en.usize, raw: en.raw});
  }
  return {data: new Uint8Array(await (await zip(out)).arrayBuffer()), rec};
}
