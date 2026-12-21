/* Tra từ tiếng Trung – Office Add-in (Word / Excel / PowerPoint) */
(function () {
  "use strict";

  const NSHARD = 64;
  const MAX_CHARS = 60;      // độ dài tối đa để tra từ điển
  const MAX_TRANSLATE = 1000; // độ dài tối đa để dịch câu
  const MAX_WORD_LEN = 8;    // độ dài từ dài nhất khi tách từ
  const MAX_STROKE_CARDS = 20;
  const HAN = /[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF\u{20000}-\u{2FFFF}]/u;

  const $ = (s) => document.querySelector(s);
  const resultEl = $("#result");
  const queryEl = $("#query");
  const autoEl = $("#auto");

  /* ---------- Từ điển (tải theo phần, có cache) ---------- */
  const shardCache = new Map();
  function loadShard(i) {
    if (!shardCache.has(i)) {
      const p = fetch(`dict/${i}.json`).then((r) => {
        if (!r.ok) throw new Error("Không tải được từ điển");
        return r.json();
      });
      p.catch(() => shardCache.delete(i));
      shardCache.set(i, p);
    }
    return shardCache.get(i);
  }
  const shardOf = (ch) => ch.codePointAt(0) % NSHARD;

  async function lookupMany(keys) {
    const need = [...new Set(keys.map((k) => shardOf([...k][0])))];
    const shards = await Promise.all(need.map(loadShard));
    const byId = new Map(need.map((n, i) => [n, shards[i]]));
    return (k) => byId.get(shardOf([...k][0]))[k] || null;
  }

  /* ---------- Pinyin số -> dấu thanh ---------- */
  const TONES = { a: "āáǎà", e: "ēéěè", i: "īíǐì", o: "ōóǒò", u: "ūúǔù", "ü": "ǖǘǚǜ" };
  function syllable(s) {
    const m = s.match(/^([a-zA-Zü:]+)([1-5])$/);
    if (!m) return s.replace(/u:/g, "ü");
    let [, base, tone] = m;
    base = base.replace(/u:/g, "ü").replace(/v/g, "ü");
    tone = +tone;
    if (tone === 5) return base;
    const lower = base.toLowerCase();
    let idx = lower.search(/[ae]/);
    if (idx < 0) idx = lower.indexOf("ou");
    if (idx < 0) {
      for (let i = lower.length - 1; i >= 0; i--) if ("aeiouü".includes(lower[i])) { idx = i; break; }
    }
    if (idx < 0) return base;
    const v = lower[idx];
    let mark = TONES[v][tone - 1];
    if (base[idx] !== v) mark = mark.toUpperCase();
    return base.slice(0, idx) + mark + base.slice(idx + 1);
  }
  const prettyPinyin = (py) => py.split(" ").map(syllable).join(" ");

  // "LT:個|个[ge4]" -> "Lượng từ: 个 (gè)"; "xem 什麼|什么[shen2 me5]" -> "xem 什么 (shén me)"
  const HANSEQ = "[\\u3400-\\u9FFF\\uF900-\\uFAFF\\u{20000}-\\u{2FFFF}·]+";
  const REF_RE = new RegExp(`(${HANSEQ})(?:\\|(${HANSEQ}))?\\[([a-zA-Z:ü0-9 ]+)\\]`, "gu");
  function formatDef(d) {
    return d
      .replace(/^LT:/, "Lượng từ: ")
      .replace(REF_RE, (_, a, b, py) => `${b || a} (${prettyPinyin(py)})`)
      .replace(/,(?=\S)/g, ", ");
  }

  /* ---------- Tách từ: khớp dài nhất từ trái sang ---------- */
  async function segment(text) {
    const chars = [...text];
    // gom tất cả khoá có thể để tải trước các phần từ điển cần dùng
    const keys = [];
    for (let i = 0; i < chars.length; i++)
      if (HAN.test(chars[i]))
        for (let L = 1; L <= MAX_WORD_LEN && i + L <= chars.length; L++) keys.push(chars.slice(i, i + L).join(""));
    const get = await lookupMany(keys.length ? keys : ["一"]);
    const segs = [];
    let i = 0;
    while (i < chars.length) {
      if (!HAN.test(chars[i])) {
        let j = i;
        while (j < chars.length && !HAN.test(chars[j])) j++;
        segs.push({ text: chars.slice(i, j).join(""), han: false });
        i = j;
        continue;
      }
      let found = null;
      for (let L = Math.min(MAX_WORD_LEN, chars.length - i); L >= 1; L--) {
        const w = chars.slice(i, i + L).join("");
        const e = get(w);
        if (e) { found = { text: w, han: true, entries: e }; break; }
      }
      if (!found) found = { text: chars[i], han: true, entries: null };
      segs.push(found);
      i += [...found.text].length;
    }
    return { segs, get };
  }

  // Chọn cách đọc chính: ưu tiên mục chữ thường (không phải tên riêng)
  // Xếp hạng: ưu tiên chữ thường (không phải tên riêng), không phải "biến thể", có âm Hán Việt
  function score(e) {
    let s = 0;
    if (e[2][0] === e[2][0].toLowerCase()) s += 4;
    if (!/^(biến thể|dạng cổ|xem )/i.test(e[4][0] || "")) s += 2;
    if (e[3] && !e[3].includes("_")) s += 1;
    return s;
  }
  const ranked = (entries) => entries.map((e, i) => [e, i]).sort((a, b) => score(b[0]) - score(a[0]) || a[1] - b[1]).map((x) => x[0]);
  function mainEntry(entries) {
    return entries ? ranked(entries)[0] : null;
  }

  /* ---------- Hiển thị ---------- */
  const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  let lastQuery = "";
  let renderToken = 0;

  async function lookup(raw) {
    let full = (raw || "").replace(/\s+/g, " ").trim();
    if (!full || !HAN.test(full)) return;
    if ([...full].length > MAX_TRANSLATE) full = [...full].slice(0, MAX_TRANSLATE).join("");
    if (full === lastQuery) return;
    lastQuery = full;
    queryEl.value = full;
    const text = [...full].length > MAX_CHARS ? [...full].slice(0, MAX_CHARS).join("") : full;
    const token = ++renderToken;
    resultEl.innerHTML = '<div class="loading">Đang tra…</div>';
    let data;
    try {
      data = await segment(text);
    } catch (err) {
      resultEl.innerHTML = `<div class="loading">⚠️ ${esc(err.message)}</div>`;
      lastQuery = "";
      return;
    }
    if (token !== renderToken) return;
    render(text, data, full);
  }

  function render(text, { segs, get }, full) {
    const pyLine = [], hvLine = [];
    for (const s of segs) {
      if (!s.han) { pyLine.push(s.text.trim()); continue; }
      const e = mainEntry(s.entries);
      pyLine.push(e ? prettyPinyin(e[2]) : "?");
      if (e && e[3]) hvLine.push(e[3].split(" ").map((x) => x.split("/")[0]).join(" "));
    }

    let html = `
      <section class="sentence">
        <div class="han">${esc(text)}</div>
        <div class="py">${esc(pyLine.filter(Boolean).join(" "))}</div>
        ${hvLine.length ? `<div class="hv">${esc(hvLine.join(" "))}</div>` : ""}
        <div class="tools">
          <button class="btn ghost" data-speak="${esc(text)}">🔊 Nghe</button>
          <button class="btn ghost" id="copyPy">📋 Chép pinyin</button>
        </div>
      </section>`;

    // Từ vựng (bỏ trùng)
    const seen = new Set();
    const words = segs.filter((s) => s.han && !seen.has(s.text) && seen.add(s.text));

    // Dịch câu: tự dịch khi có từ 2 từ trở lên, hoặc đoạn dài hơn phần tra từ điển
    const autoTrans = full !== text || segs.filter((s) => s.han).length > 1;
    html += `<h3>Dịch câu</h3>
      <section class="trans" id="trans">
        ${full !== text ? `<div class="full han">${esc(full)}</div>` : ""}
        <div class="vi" id="transVi">${autoTrans ? '<span class="muted">Đang dịch…</span>' : ""}</div>
        <div class="row">
          ${autoTrans ? "" : '<button class="btn ghost" id="transBtn">🌐 Dịch sang tiếng Việt</button>'}
          <button class="btn ghost" id="transCopy" style="display:none">📋 Chép bản dịch</button>
          <span class="src" id="transSrc"></span>
        </div>
      </section>`;
    if (full !== text) html += `<p class="notfound">Phần từ điển và nét viết bên dưới chỉ tra ${MAX_CHARS} ký tự đầu.</p>`;
    html += `<h3>Nghĩa ${words.length > 1 ? `(${words.length} từ)` : ""}</h3>`;
    html += words.map(wordCard).join("");

    // Nếu bôi đen 1 từ nhiều chữ, thêm nghĩa từng chữ
    const chars = [...new Set([...text].filter((c) => HAN.test(c)))];
    if (words.length === 1 && chars.length > 1) {
      html += `<h3>Nghĩa từng chữ</h3>`;
      html += chars.map((c) => wordCard({ text: c, entries: get(c) }, true)).join("");
    }

    html += `<h3>Cách viết (thứ tự nét)</h3><div class="chars">`;
    chars.slice(0, MAX_STROKE_CARDS).forEach((c, i) => {
      const e = mainEntry(get(c));
      html += `
        <div class="charCard">
          <div class="stage" id="stage${i}">${gridSvg()}</div>
          <div class="meta"><b>${e ? esc(prettyPinyin(e[2])) : ""}</b>${e && e[3] ? " · " + esc(e[3]) : ""}<br><span id="strokes${i}"></span></div>
          <div class="row">
            <button class="btn ghost" data-anim="${i}">▶ Viết</button>
            <button class="btn ghost" data-quiz="${i}">✍️ Tập viết</button>
          </div>
        </div>`;
    });
    html += `</div>`;
    if (chars.length > MAX_STROKE_CARDS) html += `<p class="notfound">Chỉ hiện ${MAX_STROKE_CARDS} chữ đầu.</p>`;

    resultEl.innerHTML = html;
    const doTrans = () => showTranslation(full);
    if (autoTrans) doTrans();
    else $("#transBtn").onclick = doTrans;
    $("#copyPy").onclick = () => navigator.clipboard && navigator.clipboard.writeText(pyLine.join(" "));
    setupWriters(chars.slice(0, MAX_STROKE_CARDS));
  }

  function wordCard(s, compact) {
    if (!s.entries) {
      return `<div class="word"><div class="head"><span class="han">${esc(s.text)}</span></div>
        <div class="notfound">Không có trong từ điển.</div></div>`;
    }
    const entries = ranked(s.entries);
    const e0 = entries[0];
    const simp = e0[1], trad = e0[0];
    const shown = s.text;
    const other = shown === simp ? trad : simp;
    const readings = entries.map((e) => {
      const defs = compact ? e[4].slice(0, 3) : e[4];
      return `<div class="reading">
          <span class="py">${esc(prettyPinyin(e[2]))}</span>${e[3] ? `<span class="hv">${esc(e[3])}</span>` : ""}${e[0] !== e0[0] && e[0] !== shown ? `<span class="variant han"> · chữ ${esc(e[0])}</span>` : ""}
          <ol>${defs.map((d) => `<li>${esc(formatDef(d))}</li>`).join("")}</ol>
        </div>`;
    }).join("");
    return `<div class="word">
        <div class="head">
          <span class="han">${esc(shown)}</span>
          ${other !== shown ? `<span class="trad han">${shown === simp ? "Phồn thể" : "Giản thể"}: ${esc(other)}</span>` : ""}
          <button class="btn ghost" data-speak="${esc(shown)}">🔊</button>
        </div>
        ${readings}
      </div>`;
  }

  function gridSvg() {
    return `<svg class="grid" width="110" height="110" viewBox="0 0 110 110">
      <rect x="1" y="1" width="108" height="108" fill="#fff" stroke="#e3b2aa" stroke-width="1.5"/>
      <g stroke="#f0d3ce" stroke-dasharray="3 3">
        <line x1="0" y1="0" x2="110" y2="110"/><line x1="110" y1="0" x2="0" y2="110"/>
        <line x1="55" y1="0" x2="55" y2="110"/><line x1="0" y1="55" x2="110" y2="55"/>
      </g></svg>`;
  }

  /* ---------- Hoạt hình nét viết (Hanzi Writer) ---------- */
  let writers = [];
  const strokeShards = new Map();
  function loadStrokes(c) {
    const i = shardOf(c);
    if (!strokeShards.has(i)) {
      const p = fetch(`strokes/${i}.json`).then((r) => {
        if (!r.ok) throw new Error("no data");
        return r.json();
      });
      p.catch(() => strokeShards.delete(i));
      strokeShards.set(i, p);
    }
    return strokeShards.get(i).then((s) => {
      if (!s[c]) throw new Error("no data");
      return s[c];
    });
  }
  const charDataLoader = (c, onLoad, onError) => loadStrokes(c).then(onLoad, onError);

  function setupWriters(chars) {
    writers = [];
    if (typeof HanziWriter === "undefined") return;
    chars.forEach((c, i) => {
      const stage = document.getElementById("stage" + i);
      const holder = document.createElement("div");
      holder.style.position = "absolute";
      holder.style.inset = "0";
      stage.appendChild(holder);
      try {
        const w = HanziWriter.create(holder, c, {
          width: 110, height: 110, padding: 6,
          strokeColor: "#222", radicalColor: "#c0392b", outlineColor: "#e8e2da",
          strokeAnimationSpeed: 1.2, delayBetweenStrokes: 180,
          showCharacter: true, showOutline: true, charDataLoader,
          onLoadCharDataError: () => {
            holder.innerHTML = `<div class="noData han">${esc(c)}</div>`;
            const st = document.getElementById("strokes" + i);
            if (st) st.textContent = "(chưa có dữ liệu nét)";
          },
        });
        writers[i] = w;
        loadStrokes(c).then((d) => {
          const st = document.getElementById("strokes" + i);
          if (st && d && d.strokes) st.textContent = `${d.strokes.length} nét`;
        }).catch(() => {});
        // tự viết lần lượt từng chữ
        setTimeout(() => w.animateCharacter(), 300 + i * 900);
      } catch (_) { /* bỏ qua */ }
    });
  }

  /* ---------- Dịch câu (Google Dịch, dự phòng MyMemory) ---------- */
  const transCache = new Map();
  async function googleTranslate(t) {
    const url = "https://translate.googleapis.com/translate_a/single?client=gtx&sl=zh-CN&tl=vi&dt=t&q=" + encodeURIComponent(t);
    const r = await fetch(url);
    if (!r.ok) throw new Error("google " + r.status);
    const j = await r.json();
    const out = (j[0] || []).map((x) => x[0]).join("");
    if (!out) throw new Error("google empty");
    return { text: out, src: "Google Dịch" };
  }
  async function myMemoryTranslate(t) {
    const url = "https://api.mymemory.translated.net/get?langpair=zh-CN|vi&q=" + encodeURIComponent(t.slice(0, 450));
    const r = await fetch(url);
    if (!r.ok) throw new Error("mymemory " + r.status);
    const j = await r.json();
    const out = j && j.responseData && j.responseData.translatedText;
    if (!out || j.responseStatus !== 200) throw new Error("mymemory empty");
    return { text: out, src: "MyMemory" };
  }
  function translate(t) {
    if (!transCache.has(t)) {
      const p = googleTranslate(t).catch(() => myMemoryTranslate(t));
      p.catch(() => transCache.delete(t));
      transCache.set(t, p);
    }
    return transCache.get(t);
  }
  async function showTranslation(t) {
    const token = renderToken;
    const vi = $("#transVi"), btn = $("#transBtn");
    if (btn) btn.style.display = "none";
    if (vi) vi.innerHTML = '<span class="muted">Đang dịch…</span>';
    try {
      const res = await translate(t);
      if (token !== renderToken) return;
      $("#transVi").textContent = res.text;
      $("#transSrc").textContent = "Dịch máy: " + res.src;
      const c = $("#transCopy");
      c.style.display = "";
      c.onclick = () => navigator.clipboard && navigator.clipboard.writeText(res.text);
    } catch (_) {
      if (token !== renderToken) return;
      $("#transVi").innerHTML = '<span class="muted">Không dịch được (kiểm tra kết nối mạng).</span>';
      if (btn) { btn.style.display = ""; btn.textContent = "🔁 Thử lại"; }
    }
  }

  /* ---------- Phát âm ---------- */
  function speak(text) {
    if (!("speechSynthesis" in window)) return;
    const u = new SpeechSynthesisUtterance(text);
    u.lang = "zh-CN";
    const v = speechSynthesis.getVoices().find((v) => /^zh(-|_)CN/i.test(v.lang)) ||
              speechSynthesis.getVoices().find((v) => /^zh/i.test(v.lang));
    if (v) u.voice = v;
    u.rate = 0.85;
    speechSynthesis.cancel();
    speechSynthesis.speak(u);
  }

  resultEl.addEventListener("click", (ev) => {
    const b = ev.target.closest("button");
    if (!b) return;
    if (b.dataset.speak) speak(b.dataset.speak);
    if (b.dataset.anim) { const w = writers[+b.dataset.anim]; w && (w.cancelQuiz(), w.showCharacter(), w.animateCharacter()); }
    if (b.dataset.quiz) { const w = writers[+b.dataset.quiz]; w && (w.hideCharacter(), w.quiz({ showHintAfterMisses: 2 })); }
  });

  $("#searchForm").addEventListener("submit", (ev) => {
    ev.preventDefault();
    lastQuery = "";
    lookup(queryEl.value);
  });

  /* ---------- Kết nối với Office: bắt sự kiện bôi đen ---------- */
  let timer = null;
  function readSelection() {
    if (!autoEl.checked) return;
    Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, (res) => {
      if (res.status === Office.AsyncResultStatus.Succeeded && typeof res.value === "string") lookup(res.value);
    });
  }
  function onSelectionChanged() {
    clearTimeout(timer);
    timer = setTimeout(readSelection, 250);
  }

  function startStandalone() {
    const q = new URLSearchParams(location.search).get("q");
    if (q) lookup(q);
  }

  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady((info) => {
      if (info && info.host) {
        Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, onSelectionChanged);
        readSelection();
      } else {
        startStandalone();
      }
    });
  } else {
    startStandalone();
  }
})();
