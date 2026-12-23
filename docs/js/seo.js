/* 곶 됴코 여름 하ᄂᆞ니 — 서·논술형 (2026-12-09 v180) · 1단계: AI 없이, 기준표로 채점
 * 선생님: 평가 만들기(문항·채점 기준표) → 학생 답을 문항별로 모아 같은 답은 한 번에 채점 → 종이 답안(스캔을 이 컴퓨터에서만 열어 보며 채점,
 *         옮긴 글 엑셀 불러오기) → 엑셀 내려받기 · 학생에게 공개
 * 학생: 답은 위쪽 '과제'에서 써서 낸다(보통 과제와 같음). 공개되면 여기서 기준별 점수·선생님 한마디·예시 답을 본다.
 * 자료는 /suneung-korean/js/account.js 의 KMA.seo(기능, 인자)로 읽고 쓴다(asg · asgKey/_g_{과제} · users/{uid}.seo).
 * 스캔한 답안 그림은 어디에도 올리지 않는다 — 브라우저 안에서만 열고, 저장되는 것은 점수와 옮겨 적은 글뿐.
 */
(function () {
  "use strict";
  var root = document.getElementById("seo"), LAB = "가나다라마바사아";
  function $(s, r) { return (r || document).querySelector(s); }
  function $$(s, r) { return [].slice.call((r || document).querySelectorAll(s)); }
  function esc(s) { return String(s == null ? "" : s).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; }); }
  function K() { return window.KMA; }
  function pw() { return (K() && KMA.teacher && KMA.teacher()) || ""; }
  function bad(e) { return { ok: false, msg: (e && e.msg) || "연결하지 못했어요. 잠시 뒤 다시 해 주세요." }; }
  function T(fn) { var a = [].slice.call(arguments, 1); return K() && KMA.seo ? KMA.seo(fn, [pw()].concat(a)).catch(bad) : Promise.resolve(bad()); }
  function S(fn) { var a = [].slice.call(arguments, 1); return K() && KMA.seo ? KMA.seo(fn, a).catch(bad) : Promise.resolve(bad()); }
  function isT() { return !!(K() && KMA.role && KMA.role()); }
  function h(html) { root.innerHTML = html; }
  function toast(t) { var e = $("#seoToast"); if (!e) { e = document.createElement("div"); e.id = "seoToast"; e.setAttribute("role", "status"); document.body.appendChild(e); } e.textContent = t; e.className = "on"; clearTimeout(toast.t); toast.t = setTimeout(function () { e.className = ""; }, 2600); }
  function norm(s) { return String(s || "").replace(/[\s.,!?'"‘’“”·…~()\[\]{}<>\-]/g, "").toLowerCase(); }
  function ptsOf(rb, e) { var s = 0; (rb || []).forEach(function (x, i) { if (String(e || "").charAt(i) === "1") s += +x.p || 0; }); return s; }
  function maxOf(rb) { return (rb || []).reduce(function (s, x) { return s + (+x.p || 0); }, 0); }
  function zeros(rb) { return (rb || []).map(function () { return "0"; }).join(""); }
  function day(t) { return t ? new Date(t + 9 * 3600000).toISOString().slice(5, 10).replace("-", ".") : ""; }
  function crumbs(a) { return '<p class="s-crumb"><a href="#/">서·논술형</a>' + a.map(function (x) { return " › " + esc(x); }).join("") + "</p>"; }
  function loadJs(src) { loadJs.m = loadJs.m || {}; return loadJs.m[src] || (loadJs.m[src] = new Promise(function (res, rej) { var s = document.createElement("script"); s.src = src; s.onload = res; s.onerror = function () { delete loadJs.m[src]; rej(new Error("load")); }; document.head.appendChild(s); })); }
  function xlsx() { return window.XLSX ? Promise.resolve() : loadJs("https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"); }

  /* ───────── 첫 화면 ───────── */
  function home() {
    document.title = "서·논술형 · 국어의 모든 것";
    h('<section class="s-hero"><h1 class="old" lang="okm">곶 됴코 여름 하ᄂᆞ니</h1><p>서·논술형 — 기준을 알고 쓰고, 기준으로 돌려받습니다.</p></section>' +
      '<section class="s-sec"><div class="s-row"><h2>문항 모음</h2></div><p class="s-sub">' + (isT() ? "주제별로 문항을 골라 평가에 담을 수 있습니다." : "평가가 없을 때도 주제를 골라 써 보고, 기준표로 스스로 확인할 수 있습니다.") + '</p><div id="sB"></div></section><div id="sT"></div><div id="sS"><p class="s-sub">불러오는 중…</p></div>' +
      '<section class="s-how"><h2>이렇게 씁니다</h2><ol><li><b>쓴다</b><span>선생님이 낸 평가를 위쪽 ‘과제’에서 열어 답을 써서 냅니다. 종이 답안지에 쓸 수도 있습니다.</span></li>' +
      '<li><b>채점한다</b><span>선생님은 채점 기준표를 세우고, 같은 답은 한 번에 채점합니다.</span></li>' +
      '<li><b>돌려받는다</b><span>무엇을 써서 점수를 받았고 무엇이 빠졌는지, 기준별로 봅니다. 예시 답과 견주어 다시 써 봅니다.</span></li></ol></section>');
    bankData().then(function (B) { var e = $("#sB"); if (e) e.innerHTML = subjBtns(B, "") + basket(); bindPick(home); }).catch(function () {});
    if (isT()) S("seoList").then(function (r) {
      var L = (r.ok && r.list) || [];
      $("#sT").innerHTML = '<section class="s-sec"><div class="s-row"><h2>평가 <small>선생님</small></h2><a class="s-btn pri" href="#/new">＋ 새 평가 만들기</a></div>' +
        (r.ok ? (L.length ? '<ul class="s-list">' + L.slice().reverse().map(function (a) {
          return "<li><span><b>" + esc(a.title) + "</b><small>" + a.n + "문항 · " + esc(a.cls || "모든 학생") + (a.due ? " · 마감 " + esc(a.due.slice(5).replace("-", ".")) : "") + (a.rel ? " · " + day(a.rel) + " 공개" : "") + "</small></span>" +
            '<span class="s-acts"><a class="s-btn pri" href="#/g/' + a.id + '">채점</a><a class="s-btn" href="#/p/' + a.id + '">종이 답안</a><a class="s-btn" href="#/sheet/' + a.id + '">답안지 인쇄</a><a class="s-btn" href="#/edit/' + a.id + '">고치기</a></span></li>';
        }).join("") + "</ul>" : '<p class="s-sub">아직 만든 평가가 없습니다. ‘새 평가 만들기’로 문항과 채점 기준표를 만들어 보세요.</p>') : '<p class="s-sub">' + esc(r.msg || "선생님 아이디로 로그인해 주세요.") + "</p>") + "</section>";
    });
    if (isT()) { $("#sS").innerHTML = ""; return; }   /* 선생님에게는 '내 평가'를 보이지 않는다 */
    S("seoMyList").then(function (r) {
      var B = $("#sS"); if (!B) return;
      if (!r.ok) { B.innerHTML = '<section class="s-sec"><h2>내 평가</h2><p class="s-sub">로그인하면 선생님이 낸 서·논술형 평가와 내 결과를 볼 수 있습니다.</p><button type="button" class="s-btn pri" id="sLogin">로그인</button></section>'; var b = $("#sLogin"); if (b) b.onclick = function () { if (K() && KMA.open) KMA.open(); }; return; }
      var L = r.list || [];
      B.innerHTML = '<section class="s-sec"><h2>내 평가</h2>' + (L.length ? '<ul class="s-list">' + L.slice().reverse().map(function (a) {
        var st = a.res ? "결과가 나왔어요" : a.done ? "제출함 · 채점을 기다리는 중" : "아직 쓰지 않음";
        return "<li><span><b>" + esc(a.title) + "</b><small>" + a.n + "문항" + (a.due ? " · 마감 " + esc(a.due.slice(5).replace("-", ".")) : "") + " · " + st + "</small></span><span class=\"s-acts\">" +
          (a.res ? '<a class="s-btn pri" href="#/r/' + a.id + '">결과 보기</a>' : a.done ? "" : '<a class="s-btn pri" href="#asg=' + a.id + '">답 쓰러 가기</a>') + "</span></li>";
      }).join("") + "</ul>" : '<p class="s-sub">선생님이 낸 서·논술형 평가가 아직 없습니다.</p>') + "</section>";
    });
  }

  /* ───────── 문항 모음 (v210): 주제마다 교과서가 묻는 것(요지)과 새로 쓴 문항 ─────────
   * 학생: 써 보고 기준표로 스스로 확인한다(쓴 글은 이 브라우저에만 남는다).  선생님: 문항을 담아 평가를 만든다. */
  function bankData() { return window.SEOBANK ? Promise.resolve(window.SEOBANK) : loadJs("data/bank.js?v=210").then(function () { return window.SEOBANK; }); }
  function sget(k) { try { return localStorage.getItem(k) || ""; } catch (e) { return ""; } }
  function sset(k, v) { try { localStorage.setItem(k, v); } catch (e) {} }
  function picks(v) { if (v) { picks.v = v; try { sessionStorage.setItem("seo.pick", JSON.stringify(v)); } catch (e) {} } if (!picks.v) { try { picks.v = JSON.parse(sessionStorage.getItem("seo.pick") || "[]") || []; } catch (e) { picks.v = []; } } return picks.v; }
  function subOf(B, code) { return B.subj.filter(function (x) { return code.indexOf(x[0]) === 0; })[0] || B.subj[0]; }
  function itemsOf(B, code) { return B.items.filter(function (q) { return q.code === code; }); }
  function condText(q) { return "<조건>\n" + q.cond.concat(["공백 포함 " + q.min + "~" + q.max + "자로 쓸 것"]).map(function (c) { return "· " + c; }).join("\n"); }
  function toQ(q) { return { ask: q.ask, body: (q.body ? q.body + "\n\n" : "") + condText(q), rb: q.rb.map(function (e) { return { t: e.t, p: e.p }; }), ex: q.ex, memo: "" }; }
  function subjBtns(B, on) { return '<nav class="s-flt" aria-label="과목">' + B.subj.map(function (x) { return '<a class="' + (x[0] === on ? "on" : "") + '"' + (x[0] === on ? ' aria-current="true"' : "") + ' href="#/bank/' + x[0] + '">' + esc(x[1]) + "</a>"; }).join("") + "</nav>"; }
  function basket() { var n = picks().length; return isT() && n ? '<div class="s-pick"><span>담은 문항 <b>' + n + '개</b></span><span class="s-acts"><button type="button" class="s-lnk" id="bC">비우기</button><a class="s-btn pri" href="#/new">이 문항으로 평가 만들기</a></span></div>' : ""; }
  function bindPick(re) {
    $$("[data-pick]").forEach(function (b) { b.onclick = function () { var L = picks().slice(), i = L.indexOf(b.dataset.pick); if (i < 0) { if (L.length >= 20) return toast("한 평가에는 20문항까지 담을 수 있습니다."); L.push(b.dataset.pick); } else L.splice(i, 1); picks(L); re(); }; });
    var c = $("#bC"); if (c) c.onclick = function () { picks([]); re(); };
  }
  function pickBtn(q) { var on = picks().indexOf(q.id) >= 0; return isT() ? '<button type="button" class="s-btn" data-pick="' + q.id + '" aria-pressed="' + on + '">' + (on ? "✓ 담음" : "평가에 담기") + "</button>" : ""; }
  function noBank() { h(crumbs(["문항 모음"]) + '<p class="s-sub">문항을 불러오지 못했습니다. 새로 고쳐 주세요.</p>'); }
  function bank(sub) {
    document.title = "문항 모음 · 서·논술형";
    bankData().then(function (B) {
      var S0 = B.subj.filter(function (x) { return x[0] === sub; })[0] || B.subj[0], y = window.scrollY;
      var codes = Object.keys(B.names).filter(function (c) { return c.indexOf(S0[0]) === 0; });
      h('<div class="s-bk"><div>' + crumbs(["문항 모음"]) + '<h1>문항 모음</h1></div>' + subjBtns(B, S0[0]) + basket() + '<ul class="s-list">' + codes.map(function (c) {
        var n = itemsOf(B, c).length, m = Object.keys(B.by[c] || {}).length;
        return '<li><span><b><a href="#/b/' + c + '">' + esc(B.names[c]) + "</a></b><small>" + (isT() ? "[" + c + "] · " : "") + (n ? "써 볼 문항 " + n + "개" : "문항 준비 중") + (m ? " · 교과서 " + m + "단원에서 다룸" : "") + '</small></span><span class="s-acts"><a class="s-btn' + (n ? " pri" : "") + '" href="#/b/' + c + '">' + (n ? "문항 보기" : "무엇을 묻나 보기") + "</a></span></li>";
      }).join("") + "</ul></div>");
      window.scrollTo(0, y); bindPick(function () { bank(sub); });
    }).catch(noBank);
  }
  function topic(code) {
    bankData().then(function (B) {
      if (!B.names[code]) return bank("");
      var S0 = subOf(B, code), L = itemsOf(B, code), by = B.by[code] || {}, ks = Object.keys(by), y = window.scrollY;
      document.title = B.names[code] + " · 문항 모음";
      h('<div class="s-bk"><div><p class="s-crumb"><a href="#/">서·논술형</a> › <a href="#/bank/' + S0[0] + '">문항 모음 · ' + esc(S0[1]) + '</a></p><h1>' + esc(B.names[code]) + (isT() ? " <small>[" + code + "]</small>" : "") + '</h1><p class="s-sub"><a href="/middle-korean/#/learn/' + encodeURIComponent("[" + code + "]") + '">이 주제의 개념 먼저 보기</a></p></div>' + basket() +
        '<section class="s-sec"><h2>써 볼 문항</h2>' + (L.length ? '<ul class="s-list">' + L.map(function (q) { return "<li><span><b>" + esc(q.t) + "</b><small>" + q.k + " · " + maxOf(q.rb) + "점 · " + q.min + "~" + q.max + '자</small></span><span class="s-acts">' + pickBtn(q) + '<a class="s-btn pri" href="#/w/' + q.id + '">' + (isT() ? "문항 보기" : sget("seo.w." + q.id) ? "이어 쓰기" : "써 보기") + "</a></span></li>"; }).join("") + "</ul>" : '<p class="s-sub">이 주제의 문항은 준비하고 있습니다.</p>') + "</section>" +
        '<section class="s-sec"><h2>교과서에서는 이렇게 물어요</h2>' + (ks.length ? '<div class="s-gist">' + ks.map(function (k) { return "<div><b>" + esc(B.units[k][0]) + "</b><small>" + esc(B.units[k][1]) + "</small><ul>" + by[k].map(function (t) { return "<li>" + esc(t) + "</li>"; }).join("") + "</ul></div>"; }).join("") + '</div><p class="s-note">비상교육·지학사 교과서의 서·논술형 평가가 묻는 내용을 간추려 새로 쓴 글입니다.</p>' : '<p class="s-sub">아직 간추린 자료가 없습니다.</p>') + "</section></div>");
      window.scrollTo(0, y); bindPick(function () { topic(code); });
    }).catch(noBank);
  }
  function write(id) {
    bankData().then(function (B) {
      var q = B.items.filter(function (x) { return x.id === id; })[0]; if (!q) return bank("");
      var key = "seo.w." + id, seen = isT(), ck = {};
      document.title = q.t + " · 서·논술형";
      function draw() {
        var v = sget(key), y = window.scrollY;
        h('<p class="s-crumb"><a href="#/">서·논술형</a> › <a href="#/b/' + q.code + '">' + esc(B.names[q.code]) + '</a></p><div class="s-res"><header><p class="s-lab">' + q.k + " · " + maxOf(q.rb) + "점</p><h1>" + esc(q.t) + "</h1></header>" + basket() +
          '<section class="s-card"><p class="s-ask">' + esc(q.ask) + '</p><p class="s-body">' + esc((q.body ? q.body + "\n\n" : "") + condText(q)) + "</p>" +
          (isT() ? '<div class="s-acts">' + pickBtn(q) + "</div>" : '<div class="s-f"><label for="wA">내 답</label><textarea id="wA" rows="8" maxlength="3000" class="serif">' + esc(v) + '</textarea></div><div class="s-row"><span class="s-sub" id="wN" aria-live="polite"></span><button type="button" class="s-btn pri" id="wOk">' + (seen ? "답 고쳐 쓰는 중" : "다 썼어요 · 기준으로 확인하기") + '</button></div><p class="s-note">쓴 글은 이 브라우저에만 남고 선생님께 보내지지 않습니다.</p>') + "</section>" +
          (seen ? '<section class="s-card"><h2>' + (isT() ? "채점 기준표" : "내 답에 있는 것에 표시해 보세요") + "</h2>" + q.rb.map(function (e, i) { return isT() ? '<div class="s-el"><span><b>' + LAB.charAt(i) + "</b> " + esc(e.t) + "</span><b>" + e.p + "</b></div>" : '<label class="s-chk el"><input type="checkbox" data-c="' + i + '"' + (ck[i] ? " checked" : "") + "><span>" + esc(e.t) + " <small>" + e.p + "점</small></span></label>"; }).join("") + (isT() ? "" : '<p class="sc" id="wS"></p>') +
            '<details class="s-ex"' + (isT() ? " open" : "") + '><summary>예시 답 보기</summary><p class="serif">' + esc(q.ex) + "</p></details></section>" : "") + "</div>");
        window.scrollTo(0, y); bindPick(draw);
        if (isT()) return;
        var a = $("#wA"), cnt = function () { var n = a.value.replace(/\n/g, "").length; $("#wN").textContent = "공백 포함 " + n + "자 / " + q.min + "~" + q.max + "자" + (n > q.max ? " · " + (n - q.max) + "자 넘음" : ""); }, sc = function () { var e = $("#wS"); if (e) e.textContent = "스스로 매긴 점수 " + q.rb.reduce(function (s, x, i) { return s + (ck[i] ? x.p : 0); }, 0) + " / " + maxOf(q.rb) + "점"; };
        a.oninput = function () { sset(key, a.value); cnt(); }; cnt(); sc();
        $$("[data-c]").forEach(function (c) { c.onchange = function () { ck[+c.dataset.c] = c.checked; sc(); }; });
        var ok = $("#wOk"); if (seen) ok.remove(); else ok.onclick = function () { if (a.value.trim().length < 10) { toast("먼저 답을 써 주세요."); a.focus(); return; } sset(key, a.value); seen = true; draw(); };
      }
      draw();
    }).catch(noBank);
  }

  /* ───────── 평가 만들기 · 고치기 (문항과 채점 기준표) ───────── */
  function blankQ() { return { ask: "", body: "", rb: [{ t: "", p: 2 }, { t: "", p: 2 }], ex: "", memo: "" }; }
  function edit(aid) {
    if (!isT()) return needT();
    var M = { id: aid || "", title: "", cls: "", due: "", msg: "", paper: 1, qs: [blankQ()] }, CL = [], cur = 0;
    document.title = (aid ? "평가 고치기" : "새 평가") + " · 서·논술형";
    h(crumbs([aid ? "평가 고치기" : "새 평가 만들기"]) + '<p class="s-sub">불러오는 중…</p>');
    Promise.all([K().classes ? KMA.classes().catch(bad) : bad(), aid ? T("seoLoad", aid) : null, !aid && picks().length ? bankData().catch(function () { return null; }) : null]).then(function (x) {
      if (!aid && x[2]) { var PQ = picks().map(function (id) { return x[2].items.filter(function (q) { return q.id === id; })[0]; }).filter(Boolean).map(toQ); if (PQ.length) M.qs = PQ; }
      CL = (x[0] && x[0].ok && x[0].list) || [];
      if (aid) {
        var r = x[1]; if (!r || !r.ok) return h(crumbs(["평가 고치기"]) + '<p class="s-sub">' + esc((r && r.msg) || "불러오지 못했어요.") + "</p>");
        var a = r.a, g = r.g || {};
        M = { id: aid, title: a.title || "", cls: a.cls || "", due: a.due || "", msg: a.msg || "", paper: a.paper ? 1 : 0, qs: (a.items || []).map(function (it, i) { var n = i + 1; return { ask: (it.txt || {}).ask || "", body: (it.txt || {}).body || "", rb: ((g.rb || {})[n] || []).map(function (e) { return { t: e.t, p: e.p }; }), ex: (g.ex || {})[n] || "", memo: (g.memo || {})[n] || "" }; }) };
        if (!M.qs.length) M.qs = [blankQ()];
      }
      draw();
    });
    function draw() {
      var q = M.qs[cur], tot = maxOf(q.rb);
      h(crumbs([aid ? "평가 고치기" : "새 평가 만들기"]) +
        '<div class="s-top"><div class="s-f grow"><label for="eT">평가 이름</label><input id="eT" maxlength="60" value="' + esc(M.title) + '" placeholder="예: 음운의 변동 서술형 평가"></div>' +
        '<div class="s-f"><label for="eC">학급</label><select id="eC"><option value="">모든 학생</option>' + CL.map(function (c) { return '<option' + (c === M.cls ? " selected" : "") + ">" + esc(c) + "</option>"; }).join("") + (M.cls && CL.indexOf(M.cls) < 0 ? "<option selected>" + esc(M.cls) + "</option>" : "") + "</select></div>" +
        '<div class="s-f"><label for="eD">마감일(선택)</label><input id="eD" type="date" value="' + esc(M.due) + '"></div>' +
        '<button type="button" class="s-btn pri" id="eSave">' + (aid ? "고친 내용 저장" : "저장하고 학생에게 내기") + "</button></div>" +
        '<div class="s-cols"><nav class="s-side" aria-label="문항 목록">' + M.qs.map(function (x, i) { return '<button type="button" class="s-qb' + (i === cur ? " on" : "") + '" data-q="' + i + '">' + (i + 1) + "번 · " + maxOf(x.rb) + "점<small>" + esc((x.ask || "발문을 써 주세요").slice(0, 22)) + "</small></button>"; }).join("") +
        (aid ? '<p class="s-note">이미 낸 평가는 문항 수를 바꿀 수 없습니다.</p>' : '<button type="button" class="s-btn dash" id="eAdd">＋ 문항 더하기</button>' + (M.qs.length > 1 ? '<button type="button" class="s-btn dash" id="eDel">이 문항 빼기</button>' : "")) + "</nav>" +
        '<main class="s-card"><div class="s-f"><label for="eA">' + (cur + 1) + '번 발문</label><textarea id="eA" rows="2" maxlength="600" placeholder="예: ‘굳이’를 [구지]로 발음하는 까닭을 음운 변동의 이름을 넣어 쓰시오.">' + esc(q.ask) + "</textarea></div>" +
        '<div class="s-f"><label for="eB">제시 자료(선택) <small>글·조건·&lt;보기&gt;</small></label><textarea id="eB" rows="3" maxlength="4000">' + esc(q.body) + "</textarea></div>" +
        '<h3>채점 기준표 <small>요소마다 ‘했다 / 안 했다’로만 판정합니다. 공개하기 전에는 학생에게 보이지 않습니다.</small></h3><div id="eR">' +
        q.rb.map(function (e, i) { return '<div class="s-rb"><b>' + LAB.charAt(i) + '</b><input aria-label="요소 ' + LAB.charAt(i) + '" data-rt="' + i + '" maxlength="120" value="' + esc(e.t) + '" placeholder="예: ‘구개음화’라는 이름을 썼다"><input aria-label="' + LAB.charAt(i) + ' 배점" data-rp="' + i + '" inputmode="numeric" class="num" value="' + esc(e.p) + '"><span>점</span>' + (q.rb.length > 1 ? '<button type="button" class="s-x" data-rx="' + i + '" aria-label="요소 ' + LAB.charAt(i) + ' 빼기">×</button>' : "") + "</div>"; }).join("") + "</div>" +
        '<div class="s-row left">' + (q.rb.length < 8 ? '<button type="button" class="s-btn dash" id="eRa">＋ 요소 더하기</button>' : "") + '<span class="s-sub">합계 <b id="eTot">' + tot + "</b>점</span></div>" +
        '<div class="s-f"><label for="eX">예시 답 <small>공개한 뒤 학생에게 보입니다</small></label><textarea id="eX" rows="2" maxlength="1500" class="serif">' + esc(q.ex) + "</textarea></div>" +
        '<div class="s-f"><label for="eM">채점 메모 <small>선생님만 봅니다</small></label><textarea id="eM" rows="2" maxlength="1000" placeholder="예: 조건을 다르게 표현해도 인정한다. 맞춤법은 감점하지 않는다.">' + esc(q.memo) + "</textarea></div></main>" +
        '<aside class="s-side"><section class="s-card"><h3>답을 받는 방법</h3><p class="s-note"><b>온라인 제출</b> — 학생이 위쪽 ‘과제’에서 글로 써서 냅니다.</p>' +
        '<label class="s-chk"><input type="checkbox" id="eP"' + (M.paper ? " checked" : "") + '><span><b>종이 답안지도 받기</b><small>답안지를 인쇄해 나눠 주고, 걷어서 스캔합니다.</small></span></label></section>' +
        '<section class="s-card"><div class="s-f"><label for="eG">학생에게 줄 안내 말(선택)</label><textarea id="eG" rows="3" maxlength="400">' + esc(M.msg) + '</textarea></div></section><p class="s-msg" id="eMsg" role="alert"></p>' + (aid ? '<button type="button" class="s-lnk" id="eKill">이 평가 지우기</button>' : "") + "</aside></div>");
      $("#eT").oninput = function () { M.title = this.value; }; $("#eC").onchange = function () { M.cls = this.value; }; $("#eD").onchange = function () { M.due = this.value; };
      $("#eA").oninput = function () { q.ask = this.value; }; $("#eB").oninput = function () { q.body = this.value; }; $("#eX").oninput = function () { q.ex = this.value; }; $("#eM").oninput = function () { q.memo = this.value; };
      $("#eG").oninput = function () { M.msg = this.value; }; $("#eP").onchange = function () { M.paper = this.checked ? 1 : 0; };
      $$("[data-rt]").forEach(function (i) { i.oninput = function () { q.rb[+i.dataset.rt].t = i.value; }; });
      $$("[data-rp]").forEach(function (i) { i.oninput = function () { q.rb[+i.dataset.rp].p = Math.max(0, Math.round(+i.value || 0)); $("#eTot").textContent = maxOf(q.rb); }; });
      $$("[data-rx]").forEach(function (b) { b.onclick = function () { q.rb.splice(+b.dataset.rx, 1); draw(); }; });
      $$("[data-q]").forEach(function (b) { b.onclick = function () { cur = +b.dataset.q; draw(); }; });
      var x = $("#eRa"); if (x) x.onclick = function () { q.rb.push({ t: "", p: 1 }); draw(); };
      x = $("#eAdd"); if (x) x.onclick = function () { if (M.qs.length >= 20) return; M.qs.push(blankQ()); cur = M.qs.length - 1; draw(); };
      x = $("#eDel"); if (x) x.onclick = function () { M.qs.splice(cur, 1); cur = Math.max(0, cur - 1); draw(); };
      x = $("#eKill"); if (x) x.onclick = function () {
        if (!window.confirm("‘" + M.title + "’ 평가를 지웁니다. 학생이 낸 답과 채점한 내용도 함께 지워지고 되돌릴 수 없습니다. 지울까요?")) return;
        T("seoDelete", aid).then(function (r) { if (!r.ok) { $("#eMsg").textContent = r.msg || "지우지 못했어요."; return; } toast("평가를 지웠습니다."); location.hash = "#/"; });
      };
      $("#eSave").onclick = function () {
        var m = $("#eMsg"), badQ = -1;
        M.qs.forEach(function (x, i) { if (badQ < 0 && (!x.ask.trim() || !x.rb.some(function (e) { return e.t.trim(); }))) badQ = i; });
        if (!M.title.trim()) { m.textContent = "평가 이름을 써 주세요."; return; }
        if (badQ >= 0) { m.textContent = (badQ + 1) + "번 문항의 발문과 채점 요소를 써 주세요."; cur = badQ; return; }
        this.disabled = true; m.textContent = "저장하는 중…";
        T("seoSave", M).then(function (r) { if (!r.ok) { $("#eSave").disabled = false; m.textContent = r.msg || "저장하지 못했어요."; return; } if (!aid) picks([]); toast(aid ? "저장했습니다." : "평가를 냈습니다. 학생은 위쪽 ‘과제’에서 답을 씁니다."); location.hash = "#/"; });
      };
    }
  }
  function needT() { h(crumbs([]) + '<p class="s-sub">선생님 아이디로 로그인해야 쓸 수 있는 화면입니다.</p><a class="s-btn" href="#/">처음으로</a>'); }

  /* ───────── 채점 자료 ───────── */
  function whoOf(D, u) { var r = D.rows.filter(function (x) { return x.uid === u; })[0], s = D.subs[u] || {}; return r ? (r.name ? r.name + "(" + r.id + ")" : r.id) : (s.id || "학생"); }
  /* n번 문항의 답 하나하나: 온라인 제출 + 종이 답안지 */
  function units(D, n) {
    var k = "seo:" + D.a.id + ":" + n, G = D.g.g || {}, P = D.g.p || {}, out = [];
    Object.keys(D.subs).forEach(function (u) { var s = D.subs[u]; if (!s || typeof s !== "object" || !s.ans) return; out.push({ sid: u, uid: u, who: whoOf(D, u), src: "온라인", text: String(s.ans[k] == null ? "" : s.ans[k]).trim(), gr: (G[u] || {})[n] || null }); });
    Object.keys(P).sort().forEach(function (pid) { var p = P[pid]; if (!p) return; out.push({ sid: pid, uid: p.uid || "", who: "종이 " + (p.no || pid.replace(/^\D+/, "") + "째 장"), src: "종이", text: String((p.t || {})[n] || "").trim(), gr: (G[pid] || {})[n] || null }); });
    return out;
  }
  function groups(D, n) {
    var rb = (D.g.rb || {})[n] || [], m = {}, L = [];
    units(D, n).forEach(function (u) {
      var key = u.gr && u.gr.x ? "x:" + u.sid : (u.src === "종이" && !u.text ? "p:" + u.sid : "t:" + norm(u.text));
      var g = m[key]; if (!g) { g = m[key] = { key: key, text: u.text, units: [], blank: !u.text, paperOnly: key.charAt(0) === "p" }; L.push(g); }
      g.units.push(u);
    });
    L.forEach(function (g) {
      var f = g.units.filter(function (u) { return u.gr && u.gr.e; })[0];
      g.e = f ? (f.gr.e + zeros(rb)).slice(0, rb.length) : zeros(rb); g.fb = f ? f.gr.fb || "" : "";
      g.done = g.units.every(function (u) { return u.gr && u.gr.c === 1 && u.gr.e === g.e; });
    });
    L.sort(function (a, b) { return b.units.length - a.units.length; });
    return L;
  }
  function results(D) {   /* 학생 uid → 확정된 결과(온라인 답이 먼저, 없으면 종이 답안) */
    var res = {}, nq = (D.a.items || []).length, tot = 0, n;
    for (n = 1; n <= nq; n++) tot += maxOf((D.g.rb || {})[n]);
    for (n = 1; n <= nq; n++) (function (n) {
      var rb = (D.g.rb || {})[n] || [];
      units(D, n).sort(function (a, b) { return (a.src === "종이") - (b.src === "종이"); }).forEach(function (u) {
        if (!u.uid || !u.gr || u.gr.c !== 1) return;
        var r = res[u.uid] || (res[u.uid] = { sc: 0, max: tot, q: {}, t: {} }); if (r.q[n]) return;
        r.q[n] = { e: u.gr.e, sc: ptsOf(rb, u.gr.e), fb: u.gr.fb || "" }; if (u.src === "종이") r.t[n] = u.text; r.sc += r.q[n].sc;
      });
    })(n);
    return res;
  }

  /* ───────── 채점: 문항별로 답 모아 보기 ───────── */
  function grade(aid) {
    if (!isT()) return needT();
    var D = null, n = 1, sel = null, E = {}, flt = "all";
    document.title = "채점 · 서·논술형";
    h(crumbs(["채점"]) + '<p class="s-sub">불러오는 중…</p>');
    T("seoLoad", aid).then(function (r) { if (!r.ok) return h(crumbs(["채점"]) + '<p class="s-sub">' + esc(r.msg || "불러오지 못했어요.") + "</p>"); D = r; D.g.g = D.g.g || {}; D.g.p = D.g.p || {}; D.g.rb = D.g.rb || {}; draw(); });
    function ek(g) { return n + "|" + g.key; }
    function cur(g) { var x = E[ek(g)]; return x ? { e: x.e, fb: x.fb, dirty: true } : { e: g.e, fb: g.fb, dirty: false }; }
    function draw() {
      var a = D.a, nq = (a.items || []).length, rb = D.g.rb[n] || [], it = a.items[n - 1] || {}, G = groups(D, n), tot = 0, dn = 0, left = 0, all = 0, y = window.scrollY;
      for (var i = 1; i <= nq; i++) groups(D, i).forEach(function (g) { all += g.units.length; if (g.done) dn += g.units.length; else if (i === n) left++; });
      if (!sel || !G.some(function (g) { return g.key === sel; })) sel = (G.filter(function (g) { return !g.done; })[0] || G[0] || {}).key || null;
      var GV = G.filter(function (g) { return flt === "todo" ? !(g.done && !E[ek(g)]) : flt === "paper" ? g.units.some(function (u) { return u.src === "종이"; }) : true; });
      if (GV.length && !GV.some(function (g) { return g.key === sel; })) sel = GV[0].key;
      var sg = G.filter(function (g) { return g.key === sel; })[0];
      h(crumbs([a.cls || "모든 학생", "채점"]) + '<div class="s-top"><h1>' + esc(a.title) + '</h1><span class="s-sub">확정 <b>' + dn + " / " + all + "</b> 답 · 이 문항에 남은 묶음 " + left + "개" + (a.rel ? " · " + day(a.rel) + " 공개함" : "") + "</span>" +
        '<span class="s-acts"><a class="s-btn" href="#/p/' + aid + '">종이 답안</a><button type="button" class="s-btn" id="gX">엑셀로 내려받기</button><button type="button" class="s-btn pri" id="gR">확정한 결과 학생에게 공개</button></span></div>' +
        '<nav class="s-tabs" aria-label="문항">' + a.items.map(function (x, i) { var GG = groups(D, i + 1), dd = GG.length && GG.every(function (g) { return g.done; }); return '<button type="button" class="' + (i + 1 === n ? "on" : "") + '" data-n="' + (i + 1) + '">' + (i + 1) + "번 <small>" + (!GG.length ? "답 없음" : dd ? "확정됨" : "채점 중") + "</small></button>"; }).join("") + "</nav>" +
        '<div class="s-cols"><aside class="s-side s-card"><p class="s-lab">' + n + "번 · " + maxOf(rb) + '점</p><p class="s-ask">' + esc((it.txt || {}).ask || "") + "</p>" + ((it.txt || {}).body ? '<p class="s-body">' + esc(it.txt.body) + "</p>" : "") +
        ((D.g.ex || {})[n] ? '<p class="s-lab">예시 답</p><p class="serif">' + esc(D.g.ex[n]) + "</p>" : "") + '<p class="s-lab">채점 요소</p>' + rb.map(function (e, i) { return '<div class="s-el"><span><b>' + LAB.charAt(i) + "</b> " + esc(e.t) + "</span><b>" + e.p + "</b></div>"; }).join("") +
        ((D.g.memo || {})[n] ? '<p class="s-lab">채점 메모</p><p class="s-note">' + esc(D.g.memo[n]) + "</p>" : "") + '<p class="s-note"><a href="#/edit/' + aid + '">기준표 고치기</a></p></aside>' +
        '<main class="s-main"><div class="s-row"><h2>답 묶음 ' + G.length + '개 <small>같은 답끼리 모았습니다 · 많은 순</small></h2><span class="s-flt" role="group" aria-label="걸러 보기">' +
        [["all", "전체"], ["todo", "미확정만"], ["paper", "종이 답안만"]].map(function (f) { return '<button type="button" class="' + (flt === f[0] ? "on" : "") + '" data-f="' + f[0] + '" aria-pressed="' + (flt === f[0]) + '">' + f[1] + "</button>"; }).join("") + "</span></div>" + (GV.length ? GV.map(function (g) {
          var gi = G.indexOf(g), c = cur(g), sc = ptsOf(rb, c.e), on = !c.dirty && g.done, src = {}; g.units.forEach(function (u) { src[u.src] = (src[u.src] || 0) + 1; });
          return '<section class="s-grp' + (g.key === sel ? " sel" : "") + (on ? " done" : "") + '" data-g="' + gi + '"><div class="t"><p class="s-lab"><b>' + g.units.length + "명</b> · " + Object.keys(src).map(function (k) { return k + " " + src[k]; }).join(" · ") + (g.key.charAt(0) === "x" ? " · 따로 뗀 답" : "") + '</p><p class="serif">' + (g.paperOnly ? '<span class="s-sub">(옮겨 적지 않은 종이 답안 — <a href="#/p/' + aid + '">종이 답안 화면</a>에서 그림을 보며 채점)</span>' : g.blank ? '<span class="s-sub">(답을 쓰지 않음)</span>' : esc(g.text)) + "</p></div>" +
            '<div class="c">' + rb.map(function (e, i) { return '<label><input type="checkbox" data-e="' + i + '"' + (c.e.charAt(i) === "1" ? " checked" : "") + "> " + LAB.charAt(i) + "</label>"; }).join("") + '<b class="sc">' + sc + " / " + maxOf(rb) + '</b><button type="button" class="s-btn ' + (on ? "" : "pri") + '" data-ok' + (on ? " disabled" : "") + ">" + (on ? "확정됨" : "이 묶음 확정") + "</button></div></section>";
        }).join("") : '<p class="s-sub">' + (G.length ? "여기에 해당하는 묶음이 없습니다." : "아직 낸 답이 없습니다. 학생이 ‘과제’에서 답을 내거나, 종이 답안을 넣으면 여기에 모입니다.") + "</p>") + "</main>" +
        '<aside class="s-side s-card" id="gSide">' + (sg ? '<p class="s-lab">고른 묶음 · ' + sg.units.length + "명</p>" + '<p class="serif">' + (sg.blank ? "(답 없음)" : esc(sg.text.slice(0, 120))) + '</p><ul class="s-who">' + sg.units.map(function (u) { return "<li><span>" + esc(u.who) + ' <small>' + u.src + "</small></span>" + (sg.units.length > 1 ? '<button type="button" class="s-lnk" data-x="' + esc(u.sid) + '">떼어 내기</button>' : "") + "</li>"; }).join("") + "</ul>" +
          '<p class="s-note">한 학생만 점수를 달리 주려면 ‘떼어 내기’로 묶음에서 뗍니다.</p><div class="s-f"><label for="gF">이 묶음에 줄 한마디(선택)</label><textarea id="gF" rows="3" maxlength="300">' + esc(cur(sg).fb) + "</textarea></div>" : '<p class="s-sub">묶음을 고르면 학생이 보입니다.</p>') + "</aside></div>");
      window.scrollTo(0, y);
      $$("[data-n]").forEach(function (b) { b.onclick = function () { n = +b.dataset.n; sel = null; draw(); }; });
      $$("[data-f]").forEach(function (b) { b.onclick = function () { flt = b.dataset.f; draw(); }; });
      $$(".s-grp").forEach(function (s) {
        var g = G[+s.dataset.g];
        s.onclick = function (ev) { if (/^(INPUT|BUTTON|A|LABEL)$/.test(ev.target.tagName)) return; sel = g.key; draw(); };
        $$("[data-e]", s).forEach(function (cb) { cb.onchange = function () { var c = cur(g), e = c.e.split(""); e[+cb.dataset.e] = cb.checked ? "1" : "0"; E[ek(g)] = { e: e.join(""), fb: c.fb }; sel = g.key; draw(); }; });
        $("[data-ok]", s).onclick = function () { confirmG(g); };
      });
      var f = $("#gF"); if (f && sg) f.oninput = function () { var c = cur(sg); E[ek(sg)] = { e: c.e, fb: f.value }; var b = $('.s-grp.sel [data-ok]'); if (b) { b.disabled = false; b.textContent = "이 묶음 확정"; b.classList.add("pri"); } };
      $$("[data-x]").forEach(function (b) { b.onclick = function () { detach(sg, b.dataset.x); }; });
      $("#gX").onclick = function () { excel(D); };
      $("#gR").onclick = function () { release(); };
    }
    function put(patch) { return T("seoPut", aid, patch).then(function (r) { if (!r.ok) toast(r.msg || "저장하지 못했어요."); return r.ok; }); }
    function confirmG(g) {
      var c = cur(g), patch = { g: {} };
      g.units.forEach(function (u) { var o = { e: c.e, c: 1, fb: c.fb || "" }; if (u.gr && u.gr.x) o.x = 1; patch.g[u.sid] = {}; patch.g[u.sid][n] = o; });
      put(patch).then(function (ok) { if (!ok) return; g.units.forEach(function (u) { (D.g.g[u.sid] = D.g.g[u.sid] || {})[n] = patch.g[u.sid][n]; }); delete E[ek(g)];
        var G = groups(D, n), nx = G.filter(function (x) { return !x.done; })[0]; sel = nx ? nx.key : g.key; draw(); });
    }
    function detach(g, sid) {
      var c = cur(g), patch = { g: {} }; patch.g[sid] = {}; patch.g[sid][n] = { e: c.e, c: 0, fb: "", x: 1 };
      put(patch).then(function (ok) { if (!ok) return; (D.g.g[sid] = D.g.g[sid] || {})[n] = patch.g[sid][n]; sel = "x:" + sid; draw(); });
    }
    function release() {
      var res = results(D), us = Object.keys(res), nq = D.a.items.length, part = us.filter(function (u) { return Object.keys(res[u].q).length < nq; }).length;
      if (!us.length) return toast("확정한 답이 없습니다. 묶음을 확정한 뒤 공개해 주세요.");
      if (!window.confirm(us.length + "명에게 결과를 공개합니다. 채점 요소와 예시 답도 학생에게 보이게 됩니다." + (part ? "\n(" + part + "명은 아직 확정하지 않은 문항이 있어, 확정한 문항만 보입니다.)" : "") + "\n공개할까요?")) return;
      T("seoRelease", aid, res).then(function (r) { if (!r.ok) return toast(r.msg || "공개하지 못했어요."); D.a.rel = r.at; toast(r.n + "명에게 공개했습니다." + (r.miss ? " (" + r.miss + "명은 아이디가 없어 적지 못했습니다.)" : "")); draw(); });
    }
  }

  /* ───────── 엑셀 ───────── */
  function excel(D) {
    var a = D.a, nq = a.items.length, head = ["구분", "학생", "아이디·번호"], rows = [], byS = {}, n;
    for (n = 1; n <= nq; n++) { head.push(n + "번 답"); ((D.g.rb || {})[n] || []).forEach(function (e, i) { head.push(n + "번 " + LAB.charAt(i) + "(" + e.p + ")"); }); head.push(n + "번 점수", n + "번 확정"); }
    head.push("합계");
    for (n = 1; n <= nq; n++) units(D, n).forEach(function (u) { (byS[u.sid] = byS[u.sid] || { u: u, q: {} }).q[n] = u; });
    Object.keys(byS).forEach(function (sid) {
      var b = byS[sid], r0 = D.rows.filter(function (x) { return x.uid === b.u.uid; })[0], pno = b.u.src === "종이" ? (D.g.p[sid] || {}).no || "" : "", row = [b.u.src, r0 ? r0.name || r0.id : b.u.who, pno || (r0 ? r0.id : (D.subs[sid] || {}).id || "")], sum = 0;
      for (var n = 1; n <= nq; n++) { var u = b.q[n], rb = (D.g.rb || {})[n] || [], e = u && u.gr ? u.gr.e : "", sc = u && u.gr ? ptsOf(rb, e) : "";
        row.push(u ? u.text : ""); rb.forEach(function (x, i) { row.push(u && u.gr ? (e.charAt(i) === "1" ? 1 : 0) : ""); }); row.push(sc, u && u.gr && u.gr.c === 1 ? "확정" : ""); if (sc !== "") sum += sc; }
      row.push(sum); rows.push(row);
    });
    var name = (a.title || "서논술형").replace(/[\\/:*?"<>|]/g, " ") + " 채점결과";
    xlsx().then(function () {
      var wb = XLSX.utils.book_new(), ws = XLSX.utils.aoa_to_sheet([head].concat(rows)), rbs = [["문항", "요소", "채점 요소", "배점", "예시 답"]];
      for (var n = 1; n <= nq; n++) ((D.g.rb || {})[n] || []).forEach(function (e, i) { rbs.push([n + "번", LAB.charAt(i), e.t, e.p, i ? "" : (D.g.ex || {})[n] || ""]); });
      XLSX.utils.book_append_sheet(wb, ws, "채점결과"); XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rbs), "기준표"); XLSX.writeFile(wb, name + ".xlsx");
    }).catch(function () {   /* 엑셀 도구를 받지 못하면 CSV(엑셀에서 열림) */
      var csv = "﻿" + [head].concat(rows).map(function (r) { return r.map(function (v) { return '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"'; }).join(","); }).join("\r\n");
      var l = document.createElement("a"); l.href = URL.createObjectURL(new Blob([csv], { type: "text/csv" })); l.download = name + ".csv"; document.body.appendChild(l); l.click(); setTimeout(function () { URL.revokeObjectURL(l.href); l.remove(); }, 500);
    });
  }

  /* ───────── 종이 답안: 스캔을 보며 채점 · 옮긴 글 엑셀 불러오기 ───────── */
  function paper(aid) {
    if (!isT()) return needT();
    var D = null, IM = [], i = 0, n = 1, full = false, pick = false, CROP = {}, E = null, DRF = {}, MT = {};   /* DRF: 확정 전 판정·옮긴 글(장|문항), MT: 장마다 번호·학생 */
    try { CROP = JSON.parse(localStorage.getItem("seo.crop." + aid) || "{}") || {}; } catch (e) { CROP = {}; }
    document.title = "종이 답안 · 서·논술형";
    h(crumbs(["종이 답안"]) + '<p class="s-sub">불러오는 중…</p>');
    T("seoLoad", aid).then(function (r) { if (!r.ok) return h(crumbs(["종이 답안"]) + '<p class="s-sub">' + esc(r.msg || "불러오지 못했어요.") + "</p>"); D = r; D.g.g = D.g.g || {}; D.g.p = D.g.p || {}; D.g.rb = D.g.rb || {}; draw(); });
    function pids() { var m = {}; Object.keys(D.g.p).forEach(function (k) { if (D.g.p[k]) m[k] = 1; }); IM.forEach(function (c, j) { m["p_" + pad(j + 1)] = 1; }); return Object.keys(m).sort(); }
    function pad(x) { return ("00" + x).slice(-3); }
    function imgOf(pid) { var m = /^p_(\d+)$/.exec(pid); return m ? IM[+m[1] - 1] || null : null; }
    function draw() {
      var a = D.a, L = pids(), rb = D.g.rb[n] || [], it = a.items[n - 1] || {}; if (i >= L.length) i = Math.max(0, L.length - 1);
      var pid = L[i], p = (pid && D.g.p[pid]) || {}, gr = pid ? (D.g.g[pid] || {})[n] : null;
      var ek = pid + "|" + n;
      if (!E || E.k !== ek) E = DRF[ek] || (DRF[ek] = { k: ek, pid: pid, n: n, e: gr && gr.e ? (gr.e + zeros(rb)).slice(0, rb.length) : zeros(rb), t: (p.t || {})[n] || "" });
      var M = MT[pid] || (MT[pid] = { no: p.no || "", uid: p.uid || "" });
      var hint = null; if (norm(E.t)) groups(D, n).forEach(function (g) { if (!hint && g.done && g.key === "t:" + norm(E.t) && g.units.some(function (u) { return u.sid !== pid; })) hint = g; });
      h(crumbs([a.cls || "모든 학생", "종이 답안"]) + '<div class="s-top"><h1>' + esc(a.title) + ' <small>종이 답안</small></h1><span class="s-acts"><label class="s-btn pri" for="pF">스캔 파일 고르기(PDF·그림)</label><input id="pF" type="file" accept="application/pdf,image/*" multiple hidden>' +
        '<button type="button" class="s-btn" id="pI">옮긴 글 엑셀 불러오기</button><a class="s-btn" href="#/g/' + aid + '">묶음 채점으로</a></span></div>' +
        '<p class="s-note">스캔 파일은 이 컴퓨터의 브라우저 안에서만 엽니다. 사이트에 올리지 않으며, 저장되는 것은 점수와 옮겨 적은 글뿐입니다. 답안 그림을 다시 보려면 같은 파일을 다시 고르면 됩니다(장 차례가 같아야 합니다).</p>' +
        '<nav class="s-tabs" aria-label="문항">' + a.items.map(function (x, j) { return '<button type="button" class="' + (j + 1 === n ? "on" : "") + '" data-n="' + (j + 1) + '">' + (j + 1) + "번</button>"; }).join("") + "</nav>" +
        (L.length ? '<div class="s-cols"><nav class="s-side s-card" aria-label="답안지 목록"><p class="s-lab">답안지 ' + L.length + "장 · " + n + "번</p>" + L.map(function (k, j) { var q = D.g.p[k] || {}, g = (D.g.g[k] || {})[n]; return '<button type="button" class="s-qb' + (j === i ? " on" : "") + '" data-i="' + j + '">' + esc(q.no || (j + 1) + "째 장") + "<small>" + (g && g.c === 1 ? "확정" : j === i ? "보는 중" : "아직") + "</small></button>"; }).join("") + "</nav>" +
          '<main class="s-card s-main"><div class="s-row"><h2>' + esc(M.no || (i + 1) + "째 장") + " · " + n + '번 칸</h2><span class="s-acts"><button type="button" class="s-btn" id="pPrev">← 앞 장</button><button type="button" class="s-btn" id="pFull">' + (full ? "문항 칸만 보기" : "답안지 전체 보기") + '</button><button type="button" class="s-btn" id="pPick">' + (pick ? "끌어서 칸을 잡으세요" : CROP[n] ? "칸 다시 잡기" : "이 문항 칸 잡기") + "</button></span></div>" +
          (imgOf(pid) ? '<div class="s-scan"><canvas id="pCv"></canvas></div>' : '<div class="s-scan none">스캔 파일을 고르면 이 자리에 답안 그림이 보입니다.' + (E.t ? "<br>옮긴 글만 있는 답안입니다." : "") + "</div>") + "</main>" +
          '<aside class="s-side s-card"><div class="s-f"><label for="pNo">학년·반·번호</label><input id="pNo" maxlength="20" value="' + esc(M.no) + '" placeholder="예: 3반 21번"></div>' +
          '<div class="s-f"><label for="pU">학생 아이디와 잇기(선택)</label><select id="pU"><option value="">잇지 않음 — 엑셀에만 남음</option>' + D.rows.map(function (r) { return '<option value="' + esc(r.uid) + '"' + (r.uid === M.uid ? " selected" : "") + ">" + esc((r.name ? r.name + " " : "") + "(" + r.id + ")") + "</option>"; }).join("") + "</select></div>" +
          '<p class="s-lab">' + n + "번 채점 요소 · " + maxOf(rb) + "점</p>" + rb.map(function (e, j) { return '<label class="s-chk el"><input type="checkbox" data-e="' + j + '"' + (E.e.charAt(j) === "1" ? " checked" : "") + "><span><b>" + LAB.charAt(j) + "</b> " + esc(e.t) + " <small>" + e.p + "</small></span></label>"; }).join("") +
          '<p class="sc" id="pSc">' + ptsOf(rb, E.e) + " / " + maxOf(rb) + '점</p><div class="s-f"><label for="pT">옮겨 적기 <small>선택 — 적어 두면 같은 답 묶음에 들어갑니다</small></label><textarea id="pT" rows="3" maxlength="1500">' + esc(E.t) + "</textarea></div>" +
          (hint ? '<p class="s-hint">같은 답을 쓴 묶음(' + hint.units.length + "명)이 이미 확정되어 있습니다. <button type=\"button\" class=\"s-lnk\" id=\"pH\">그 판정 넣기</button></p>" : "") +
          '<button type="button" class="s-btn pri block" id="pOk">확정하고 다음 장 →</button><button type="button" class="s-lnk" id="pDel">이 답안지 지우기</button></aside></div>'
          : '<p class="s-sub">아직 넣은 종이 답안이 없습니다. 걷은 답안지를 스캔한 PDF(또는 그림 파일)를 고르거나, 글눈 같은 도구로 옮겨 적은 엑셀을 불러오세요.</p>'));
      $$("[data-n]").forEach(function (b) { b.onclick = function () { keep(); n = +b.dataset.n; E = null; draw(); }; });
      $$("[data-i]").forEach(function (b) { b.onclick = function () { i = +b.dataset.i; E = null; draw(); }; });
      $("#pF").onchange = function () { files(this.files); };
      $("#pI").onclick = function () { importer(); };
      if (!L.length) return;
      $("#pNo").oninput = function () { M.no = this.value; }; $("#pU").onchange = function () { M.uid = this.value; }; $("#pT").oninput = function () { E.t = this.value; };
      $$("[data-e]").forEach(function (cb) { cb.onchange = function () { var e = E.e.split(""); e[+cb.dataset.e] = cb.checked ? "1" : "0"; E.e = e.join(""); $("#pSc").textContent = ptsOf(rb, E.e) + " / " + maxOf(rb) + "점"; }; });
      $("#pPrev").onclick = function () { if (i > 0) { i--; E = null; draw(); } };
      $("#pFull").onclick = function () { keep(); full = !full; pick = false; draw(); };
      $("#pPick").onclick = function () { keep(); pick = !pick; draw(); };
      var hb = $("#pH"); if (hb) hb.onclick = function () { E.e = hint.e; draw(); };
      $("#pOk").onclick = function () {
        var patch = { p: {}, g: {} }, t = {}; t[n] = E.t.trim();
        patch.p[pid] = { no: M.no.trim().slice(0, 20), uid: M.uid, t: t }; patch.g[pid] = {}; patch.g[pid][n] = { e: E.e, c: 1, fb: "" };
        T("seoPut", aid, patch).then(function (r) { if (!r.ok) return toast(r.msg || "저장하지 못했어요.");
          var o = D.g.p[pid] = D.g.p[pid] || {}; o.no = patch.p[pid].no; o.uid = M.uid; (o.t = o.t || {})[n] = t[n]; (D.g.g[pid] = D.g.g[pid] || {})[n] = patch.g[pid][n]; delete DRF[ek];
          if (i < L.length - 1) i++; else toast("마지막 장까지 확정했습니다."); E = null; draw(); });
      };
      $("#pDel").onclick = function () { if (!window.confirm("이 답안지의 점수와 옮긴 글을 지웁니다. 지울까요?")) return;
        T("seoPut", aid, null, [["p", pid], ["g", pid]]).then(function (r) { if (!r.ok) return toast(r.msg || "지우지 못했어요."); delete D.g.p[pid]; delete D.g.g[pid]; delete MT[pid]; Object.keys(DRF).forEach(function (k) { if (k.indexOf(pid + "|") === 0) delete DRF[k]; }); E = null; draw(); }); };
      paint(imgOf(pid));
    }
    function keep() { var t = $("#pT"); if (t && E) E.t = t.value; }
    /* 답안 그림: 문항 칸(자른 곳)만 크게, 또는 전체. '칸 다시 잡기'는 전체 그림에서 끌어서 잡는다(모든 장에 같은 자리) */
    function paint(src) {
      var cv = $("#pCv"); if (!cv || !src) return;
      var c = (!full && !pick && CROP[n]) || [0, 0, 1, 1], sx = c[0] * src.width, sy = c[1] * src.height, sw = (c[2] - c[0]) * src.width, sh = (c[3] - c[1]) * src.height;
      var W = Math.min(1400, Math.max(600, Math.round(sw))); cv.width = W; cv.height = Math.round(W * sh / sw);
      var x = cv.getContext("2d"); x.drawImage(src, sx, sy, sw, sh, 0, 0, cv.width, cv.height);
      if (!pick) { cv.style.cursor = ""; cv.onpointerdown = null; return; }
      cv.style.cursor = "crosshair"; var p0 = null;
      function pos(ev) { var r = cv.getBoundingClientRect(); return [Math.max(0, Math.min(1, (ev.clientX - r.left) / r.width)), Math.max(0, Math.min(1, (ev.clientY - r.top) / r.height))]; }
      cv.onpointerdown = function (ev) { p0 = pos(ev); cv.setPointerCapture(ev.pointerId); };
      cv.onpointermove = function (ev) { if (!p0) return; var p1 = pos(ev); x.drawImage(src, 0, 0, cv.width, cv.height); x.strokeStyle = "#2F4F7F"; x.lineWidth = 3; x.strokeRect(p0[0] * cv.width, p0[1] * cv.height, (p1[0] - p0[0]) * cv.width, (p1[1] - p0[1]) * cv.height); };
      cv.onpointerup = function (ev) { if (!p0) return; var p1 = pos(ev), r = [Math.min(p0[0], p1[0]), Math.min(p0[1], p1[1]), Math.max(p0[0], p1[0]), Math.max(p0[1], p1[1])]; p0 = null;
        if (r[2] - r[0] < 0.05 || r[3] - r[1] < 0.02) return toast("칸을 조금 더 크게 잡아 주세요.");
        CROP[n] = r; try { localStorage.setItem("seo.crop." + aid, JSON.stringify(CROP)); } catch (e) {} pick = false; full = false; draw(); toast(n + "번 칸을 잡았습니다. 모든 장에 같은 자리가 쓰입니다."); };
    }
    function files(fl) {
      var arr = [].slice.call(fl || []); if (!arr.length) return; IM = []; toast("답안지를 여는 중…");
      arr.reduce(function (pr, f) { return pr.then(function () { return /pdf$/i.test(f.type) || /\.pdf$/i.test(f.name) ? pdf(f) : pic(f); }); }, Promise.resolve()).then(function () { i = 0; E = null; draw(); toast("답안지 " + IM.length + "장을 열었습니다."); })
        .catch(function () { toast("파일을 열지 못했습니다. PDF나 그림 파일인지 확인해 주세요."); draw(); });
    }
    function pic(f) { return new Promise(function (res, rej) { var im = new Image(); im.onload = function () { var c = document.createElement("canvas"); c.width = im.naturalWidth; c.height = im.naturalHeight; c.getContext("2d").drawImage(im, 0, 0); URL.revokeObjectURL(im.src); IM.push(c); res(); }; im.onerror = rej; im.src = URL.createObjectURL(f); }); }
    function pdf(f) {
      var base = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/";
      return loadJs(base + "pdf.min.js").then(function () { window.pdfjsLib.GlobalWorkerOptions.workerSrc = base + "pdf.worker.min.js"; return f.arrayBuffer(); }).then(function (buf) { return window.pdfjsLib.getDocument({ data: buf }).promise; }).then(function (doc) {
        var ch = Promise.resolve(); for (var k = 1; k <= doc.numPages; k++) (function (k) { ch = ch.then(function () { return doc.getPage(k); }).then(function (pg) { var v = pg.getViewport({ scale: 1 }), s = 1500 / v.width, vp = pg.getViewport({ scale: s }), c = document.createElement("canvas"); c.width = Math.round(vp.width); c.height = Math.round(vp.height);
          return pg.render({ canvasContext: c.getContext("2d"), viewport: vp }).promise.then(function () { IM.push(c); }); }); })(k);
        return ch;
      });
    }
    /* 옮긴 글 엑셀: 글눈(Fairhand) 같은 도구가 손글씨를 옮겨 적은 표. 열 이름이 도구마다 달라 번호 열과 문항별 답 열을 직접 고른다 */
    function importer() {
      var inp = document.createElement("input"); inp.type = "file"; inp.accept = ".xlsx,.xls,.csv";
      inp.onchange = function () { var f = inp.files[0]; if (!f) return;
        xlsx().then(function () { return f.arrayBuffer(); }).then(function (buf) { var wb = XLSX.read(buf, { type: "array" }); step(wb, wb.SheetNames.indexOf("답안") >= 0 ? "답안" : wb.SheetNames[0]); }).catch(function () { toast("엑셀 파일을 읽지 못했습니다."); }); };
      inp.click();
      function step(wb, sn) {
        var R = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: "" }).filter(function (r) { return r.some(function (v) { return String(v).trim(); }); }), H = (R[0] || []).map(String), nq = D.a.items.length;
        var opt = function (selIdx) { return '<option value="-1">(없음)</option>' + H.map(function (x, j) { return '<option value="' + j + '"' + (j === selIdx ? " selected" : "") + ">" + esc(x || (j + 1) + "번째 열") + "</option>"; }).join(""); };
        var gno = H.map(function (x, j) { return /번호|학번/.test(x) ? j : -1; }).filter(function (j) { return j >= 0; })[0];
        h(crumbs(["종이 답안", "옮긴 글 엑셀 불러오기"]) + '<section class="s-card"><h2>옮긴 글 엑셀 불러오기</h2><p class="s-note">손글씨를 옮겨 적은 표(글눈 등)에서 번호와 문항별 답을 가져와 같은 답 묶음에 넣습니다. 점수는 가져오지 않고, 이 평가의 기준표로 채점합니다. 열 이름은 도구마다 다르니 맞는 열을 골라 주세요.</p>' +
          '<div class="s-top"><div class="s-f"><label for="iS">시트</label><select id="iS">' + wb.SheetNames.map(function (x) { return "<option" + (x === sn ? " selected" : "") + ">" + esc(x) + "</option>"; }).join("") + '</select></div><div class="s-f"><label for="iN">번호(학번) 열</label><select id="iN">' + opt(gno == null ? -1 : gno) + "</select></div>" +
          D.a.items.map(function (x, j) { return '<div class="s-f"><label for="iQ' + j + '">' + (j + 1) + '번 답 열</label><select id="iQ' + j + '" data-iq="' + (j + 1) + '">' + opt(-1) + "</select></div>"; }).join("") + "</div>" +
          '<div class="s-tw"><table><thead><tr>' + H.map(function (x) { return "<th>" + esc(x) + "</th>"; }).join("") + "</tr></thead><tbody>" + R.slice(1, 6).map(function (r) { return "<tr>" + H.map(function (x, j) { return "<td>" + esc(String(r[j] == null ? "" : r[j]).slice(0, 40)) + "</td>"; }).join("") + "</tr>"; }).join("") + '</tbody></table></div><p class="s-sub">자료 ' + Math.max(0, R.length - 1) + '줄 (앞 5줄만 보입니다)</p>' +
          '<div class="s-row left"><button type="button" class="s-btn pri" id="iGo">불러오기</button><button type="button" class="s-btn" id="iNo">그만두기</button><span class="s-msg" id="iM" role="alert"></span></div></section>');
        $("#iS").onchange = function () { step(wb, this.value); }; $("#iNo").onclick = function () { E = null; draw(); };
        $("#iGo").onclick = function () {
          var cn = +$("#iN").value, cq = {}, patch = { p: {} }, cnt = 0, base = Date.now() % 100000;
          $$("[data-iq]").forEach(function (s) { if (+s.value >= 0) cq[+s.dataset.iq] = +s.value; });
          if (!Object.keys(cq).length) { $("#iM").textContent = "문항의 답이 들어 있는 열을 하나 이상 골라 주세요."; return; }
          R.slice(1).forEach(function (r, j) { var t = {}, any = false; Object.keys(cq).forEach(function (q) { var v = String(r[cq[q]] == null ? "" : r[cq[q]]).trim().slice(0, 1500); t[q] = v; if (v) any = true; }); if (!any || cnt >= 300) return;
            patch.p["x_" + base + "_" + pad(j + 1)] = { no: cn >= 0 ? String(r[cn]).trim().slice(0, 20) : (j + 1) + "째 줄", uid: "", t: t }; cnt++; });
          if (!cnt) { $("#iM").textContent = "가져올 답이 없습니다."; return; }
          try { if (new Blob([JSON.stringify(D.g), JSON.stringify(patch)]).size > 900000) { $("#iM").textContent = "한 평가에 담을 수 있는 양을 넘습니다. 학급별로 평가를 나누거나 줄 수를 줄여 주세요."; return; } } catch (e) {}
          this.disabled = true; T("seoPut", aid, patch).then(function (r) { if (!r.ok) { $("#iM").textContent = r.msg || "저장하지 못했어요."; $("#iGo").disabled = false; return; } Object.keys(patch.p).forEach(function (k) { D.g.p[k] = patch.p[k]; }); toast(cnt + "명의 답을 넣었습니다. ‘묶음 채점’에서 같은 답끼리 채점하세요."); location.hash = "#/g/" + aid; });
        };
      }
    }
  }

  /* ───────── 답안지 인쇄 ───────── */
  function sheet(aid) {
    if (!isT()) return needT();
    h(crumbs(["답안지 인쇄"]) + '<p class="s-sub">불러오는 중…</p>');
    T("seoLoad", aid).then(function (r) { if (!r.ok) return h(crumbs(["답안지 인쇄"]) + '<p class="s-sub">' + esc(r.msg || "불러오지 못했어요.") + "</p>"); var a = r.a;
      h('<div class="s-noprint">' + crumbs(["답안지 인쇄"]) + '<div class="s-row left"><button type="button" class="s-btn pri" id="shP">인쇄하기</button><span class="s-sub">A4 한 장입니다. 이름 대신 학년·반·번호만 쓰게 합니다. 한 사람이 한 장씩 쓰고, 번호 차례로 모아 스캔하면 맞추기 쉽습니다.</span></div></div>' +
        '<article class="s-sheet"><header><h1>' + esc(a.title) + '</h1><div class="id"><span>학년</span><i></i><span>반</span><i></i><span>번호</span><i></i></div></header>' +
        a.items.map(function (it, j) { return '<section><p class="q"><b>' + (j + 1) + ".</b> " + esc((it.txt || {}).ask || "") + ((a.pts || {})[j + 1] ? " <small>[" + a.pts[j + 1] + "점]</small>" : "") + "</p>" + ((it.txt || {}).body ? '<p class="b">' + esc(it.txt.body) + "</p>" : "") + '<div class="box"></div></section>'; }).join("") + "</article>");
      $("#shP").onclick = function () { window.print(); };
    });
  }

  /* ───────── 학생: 내 결과 ───────── */
  function result(aid) {
    document.title = "내 결과 · 서·논술형";
    h(crumbs(["내 결과"]) + '<p class="s-sub">불러오는 중…</p>');
    S("seoMine", aid).then(function (r) {
      if (!r.ok) return h(crumbs(["내 결과"]) + '<p class="s-sub">' + esc(r.relogin ? "로그인하면 내 결과를 볼 수 있습니다." : r.msg || "불러오지 못했어요.") + '</p><a class="s-btn" href="#/">처음으로</a>');
      var a = r.a, m = r.mine;
      if (!m || !a.rel) return h(crumbs([a.title || "", "내 결과"]) + '<section class="s-card"><h1>' + esc(a.title) + '</h1><p class="s-sub">아직 결과가 공개되지 않았습니다. 선생님이 채점을 마치면 여기에서 볼 수 있습니다.</p><a class="s-btn" href="#/">처음으로</a></section>');
      h(crumbs([a.title || "", "내 결과"]) + '<div class="s-res"><header><p class="s-lab">' + esc(a.title) + '</p><h1>내 점수 ' + m.sc + " / " + m.max + "점</h1></header>" + a.items.map(function (it, j) {
        var n = j + 1, q = (m.q || {})[n], rb = (a.rb || {})[n] || [], mine = (r.ans[it.k] != null && String(r.ans[it.k]).trim()) || (m.t || {})[n] || "";
        return '<section class="s-card"><p class="s-lab">' + n + "번" + (q ? " · " + q.sc + " / " + maxOf(rb) + "점" : " · 아직 채점하지 않음") + '</p><p class="s-ask">' + esc((it.txt || {}).ask || "") + '</p><p class="s-lab">내가 쓴 답</p><p class="serif mine">' + (mine ? esc(mine) : '<span class="s-sub">(답을 쓰지 않음)</span>') + "</p>" +
          (q ? '<p class="s-lab">무엇을 쓰면 점수가 되나</p><ul class="s-crit">' + rb.map(function (e, i) { var on = q.e.charAt(i) === "1"; return '<li class="' + (on ? "on" : "") + '"><i aria-hidden="true"></i><span>' + esc(e.t) + '<span class="sr">' + (on ? " — 썼음" : " — 쓰지 않음") + "</span></span><b>" + (on ? e.p : 0) + " / " + e.p + "</b></li>"; }).join("") + "</ul>" +
            (q.fb ? '<div class="s-fb"><b>선생님 한마디</b><p>' + esc(q.fb) + "</p></div>" : "") : "") +
          ((a.ex || {})[n] ? '<details class="s-ex"><summary>예시 답 보기</summary><p class="serif">' + esc(a.ex[n]) + '</p></details><div class="s-f"><label for="rw' + n + '">예시 답을 접어 두고 다시 써 보기 <small>저장되지 않는 연습 칸입니다</small></label><textarea id="rw' + n + '" rows="3"></textarea></div>' : "") + "</section>";
      }).join("") + "</div>");
    });
  }

  var VIEW = "", ROLE0 = "";
  function route() {
    var p = location.hash.replace(/^#\/?/, "").split("/");
    VIEW = p[0] || "home"; ROLE0 = (K() && KMA.role && KMA.role()) || "";
    if (p[0] === "bank") return bank(decodeURIComponent(p[1] || ""));
    if (p[0] === "b" && p[1]) return topic(decodeURIComponent(p[1]));
    if (p[0] === "w" && p[1]) return write(p[1]);
    if (!K() || !KMA.seo) return h('<p class="s-sub">불러오지 못했습니다. 새로 고쳐 주세요.</p>');
    if (p[0] === "new") return edit("");
    if (p[0] === "edit" && p[1]) return edit(p[1]);
    if (p[0] === "g" && p[1]) return grade(p[1]);
    if (p[0] === "p" && p[1]) return paper(p[1]);
    if (p[0] === "sheet" && p[1]) return sheet(p[1]);
    if (p[0] === "r" && p[1]) return result(p[1]);
    return home();
  }
  window.addEventListener("hashchange", function () { if (!/^#asg=/.test(location.hash)) { route(); window.scrollTo(0, 0); } });
  /* 과제(답 쓰는 화면)를 닫으면 첫 화면의 목록을 새로 그린다 — '제출함'이 바로 보이게 */
  try { var RUN0 = false; new MutationObserver(function () { var r = document.body.classList.contains("kma-running"); if (RUN0 && !r && VIEW === "home") home(); RUN0 = r; }).observe(document.body, { attributes: true, attributeFilter: ["class"] }); } catch (e) {}
  /* 선생님인지는 조금 뒤에 정해질 수 있다 — 달라지면 화면을 다시 그린다(쓰던 글이 있는 화면은 선생님 → 선생님이면 그대로) */
  document.addEventListener("kma:role", function () { var r = (K() && KMA.role && KMA.role()) || ""; if (!!r !== !!ROLE0) route(); });
  route();
})();
