// ===================================================================
// 일정관리 · 📖 다이어리 보기 (샘플)
// 펼친 책 모양(왼쪽·오른쪽 쪽) + 오른쪽 인덱스 탭(연간·월간·주간·하루·메모)
// + 쪽 넘김 효과. 일정은 ScheduleCalendar 데이터를 그대로 씁니다.
// ===================================================================
(function () {
  'use strict';
  var STORE_KEY = 'tongDiary_v1';
  var PREF_KEY = 'tongDiaryPrefs_v1';
  var TT_KEY = 'tongTeacherTimetable_v1';
  var TABS = [
    { id: 'year', label: '연간' },
    { id: 'month', label: '월간' },
    { id: 'week', label: '주간' },
    { id: 'day', label: '하루' },
    { id: 'memo', label: '메모' }
  ];
  // [도구, 아이콘, 이름, 단축키]  — 스마트 판서 보드와 같은 글자를 씁니다.
  var PEN_TOOLS = [['sel', '↖', '선택', 'V'], ['pen', '✒️', '펜', 'P'], ['hl', '🖍', '형광펜', 'H'], ['text', '🅣', '텍스트', 'T'], ['erase', '🧽', '지우개', 'E'],
    ['num', '①', '번호', 'S'], ['sq', '🔢', '사각번호', 'Q'], ['stamp', '⭐', '스탬프', 'I'],
    ['line', '╱', '직선', 'L'], ['rect', '▭', '사각형', 'R'], ['ellipse', '◯', '원', 'C']];
  var SHAPE_TOOLS = { line: 1, rect: 1, ellipse: 1 };
  var STAMPS = ['⭐', '✅', '❗', '❤️', '👍', '🎉', '📌', '🔥', '참 잘했어요', '중요', '완료', '마감', '시험', '회의', '출장', '확인'];
  var PEN_COLORS = [['#1b2e5a', '남색'], ['#111827', '검정'], ['#dc2626', '빨강'], ['#2563eb', '파랑'], ['#16a34a', '초록'], ['#facc15', '노랑']];
  var PEN_SIZES = [[1.4, '가늘게'], [2.4, '보통'], [4, '굵게']];
  var COLOR_KEYS = { '#dc2626': '1', '#16a34a': '2', '#2563eb': '3', '#facc15': '4', '#1b2e5a': '5', '#111827': '6' };
  var DOW = ['일', '월', '화', '수', '목', '금', '토'];
  var MONTH_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];

  var state = { view: 'month', date: todayKey(), memoPage: 1, side: 'L' };
  var active = false;
  var busy = false;
  var store = readJson(STORE_KEY, {});
  var prefs = readJson(PREF_KEY, { flip: true });
  var pane, book, pageL, pageR, titleEl;

  function el(id) { return document.getElementById(id); }
  function readJson(k, d) { try { var v = JSON.parse(localStorage.getItem(k) || 'null'); return v == null ? d : v; } catch (e) { return d; } }
  function writeJson(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} }
  function saveStore() { writeJson(STORE_KEY, store); }
  function bucket(name) { if (!store[name] || typeof store[name] !== 'object') store[name] = {}; return store[name]; }
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function pad(n) { return (n < 10 ? '0' : '') + n; }
  function keyOf(d) { return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }
  function todayKey() { return keyOf(new Date()); }
  function dateOf(k) { var p = String(k).split('-').map(Number); return new Date(p[0], (p[1] || 1) - 1, p[2] || 1); }
  function addDays(k, n) { var d = dateOf(k); d.setDate(d.getDate() + n); return keyOf(d); }
  function mondayOf(k) { var d = dateOf(k); var w = (d.getDay() + 6) % 7; d.setDate(d.getDate() - w); return keyOf(d); }
  function isoWeek(k) {
    var d = dateOf(k); d.setDate(d.getDate() + 3 - (d.getDay() + 6) % 7);
    var y1 = new Date(d.getFullYear(), 0, 4);
    return 1 + Math.round(((d - y1) / 86400000 - 3 + (y1.getDay() + 6) % 7) / 7);
  }
  function monthKey(k) { return String(k).slice(0, 7); }

  // ---------- 데이터 ----------
  function events() {
    try { return (window.ScheduleCalendar && ScheduleCalendar.getData) ? ScheduleCalendar.getData() : []; } catch (e) { return []; }
  }
  function eventsOn(k, list) {
    return (list || events()).filter(function (e) { var end = e.end || e.start; return e.start <= k && k <= end; })
      .sort(function (a, b) { return String(a.start).localeCompare(String(b.start)) || String(a.title).localeCompare(String(b.title)); });
  }
  function eventClass(e) {
    try { return window.ScheduleCalendar && ScheduleCalendar.propertyClass ? ScheduleCalendar.propertyClass(e) : 'type-none'; } catch (x) { return 'type-none'; }
  }
  function timetableFor(k) {
    var tt = readJson(TT_KEY, null);
    var dn = DOW[dateOf(k).getDay()];
    var row = tt && tt[dn];
    var out = [];
    for (var p = 1; p <= 7; p++) {
      var c = row && row[p];
      out.push({ p: p, subject: c && c.subject || '', cls: c && c.className || '', room: c && c.room || '' });
    }
    return out;
  }

  // ---------- 쪽 그리기 ----------
  function chip(e) {
    return '<button type="button" class="tdy-chip ' + eventClass(e) + '" data-ev="' + esc(e.id) + '" title="' + esc(e.title) + '">' + esc(e.title) + '</button>';
  }
  function head(big, small) {
    return '<div class="tdy-head"><strong>' + big + '</strong>' + (small ? '<span>' + small + '</span>' : '') + '</div>';
  }
  function foot(text, align) { return '<div class="tdy-foot' + (align ? ' r' : '') + '">' + esc(text) + '</div>'; }

  function miniMonth(y, m, list) {
    var first = new Date(y, m, 1), days = new Date(y, m + 1, 0).getDate();
    var lead = (first.getDay() + 6) % 7, today = todayKey(), cells = '';
    for (var i = 0; i < lead; i++) cells += '<i></i>';
    for (var d = 1; d <= days; d++) {
      var k = y + '-' + pad(m + 1) + '-' + pad(d);
      var has = eventsOn(k, list).length;
      cells += '<i class="' + (has ? 'on' : '') + (k === today ? ' today' : '') + '">' + d + '</i>';
    }
    return '<div class="tdy-mini">' + cells + '</div>';
  }
  function yearPage(y, from, list) {
    var html = '';
    for (var m = from; m < from + 6; m++) {
      var mk = y + '-' + pad(m + 1);
      var evs = list.filter(function (e) { return monthKey(e.start) === mk; }).slice(0, 2);
      html += '<button type="button" class="tdy-ycell" data-goto-month="' + mk + '">' +
        '<div class="tdy-ycell-h"><b>' + (m + 1) + '월</b><small>' + MONTH_EN[m] + '</small></div>' +
        miniMonth(y, m, list) +
        '<div class="tdy-ycell-ev">' + (evs.length ? evs.map(function (e) { return '<span>' + esc(e.start.slice(8)) + ' ' + esc(e.title) + '</span>'; }).join('') : '<span class="muted">일정 없음</span>') + '</div>' +
        '</button>';
    }
    return '<div class="tdy-ygrid">' + html + '</div>';
  }
  function renderYear() {
    var y = dateOf(state.date).getFullYear(), list = events();
    var goal = bucket('yearGoal')[y] || '';
    return {
      title: y + '년',
      L: head(String(y), 'YEAR') +
        '<label class="tdy-goal">올해 목표 <input data-store="yearGoal" data-key="' + y + '" value="' + esc(goal) + '" placeholder="예: 우리 반 모두 1년 무사히!"></label>' +
        yearPage(y, 0, list) + foot(y + ' · 1월–6월'),
      R: head('', '') + '<div class="tdy-goal-sp"></div>' + yearPage(y, 6, list) + foot('7월–12월 · 한 번 누르면 크게 · 두 번 누르면 월간으로', true)
    };
  }

  function monthCells(weeks, cols, today, list, curM) {
    var html = '';
    weeks.forEach(function (mon) {
      html += '<div class="tdy-mrow">';
      cols.forEach(function (ci) {
        var k = addDays(mon, ci), d = dateOf(k), out = d.getMonth() !== curM;
        var evs = eventsOn(k, list);
        html += '<div class="tdy-mcell' + (out ? ' out' : '') + (k === today ? ' today' : '') + (ci >= 5 ? ' wkend' : '') + '" data-goto-day="' + k + '">' +
          '<span class="n">' + d.getDate() + '</span>' +
          (out ? '' : evs.slice(0, 3).map(chip).join('') + (evs.length > 3 ? '<em>+' + (evs.length - 3) + '</em>' : '')) +
          '</div>';
      });
      html += '</div>';
    });
    return html;
  }
  function renderMonth() {
    var d = dateOf(state.date), y = d.getFullYear(), m = d.getMonth();
    var first = keyOf(new Date(y, m, 1)), last = keyOf(new Date(y, m + 1, 0));
    var weeks = [], w = mondayOf(first);
    while (w <= last) { weeks.push(w); w = addDays(w, 7); }
    var list = events(), today = todayKey(), mk = y + '-' + pad(m + 1);
    var wk = '<div class="tdy-wkcol">' + weeks.map(function (x) { return '<span>W' + isoWeek(x) + '</span>'; }).join('') + '</div>';
    var goals = bucket('goals')[mk] || [];
    var goalHtml = '<div class="tdy-mmemo"><h4>이달 목표 · 메모</h4>' + checklist('goals', mk, goals, '목표 추가') +
      '<textarea data-store="monthMemo" data-key="' + mk + '" placeholder="이달 메모">' + esc(bucket('monthMemo')[mk] || '') + '</textarea></div>';
    return {
      title: y + '년 ' + (m + 1) + '월',
      L: head((m + 1) + '월', MONTH_EN[m] + ' ' + y) +
        '<div class="tdy-month"><div class="tdy-dow c4"><i></i><span>월</span><span>화</span><span>수</span><span>목</span></div>' +
        '<div class="tdy-mbody">' + wk + '<div class="tdy-mgrid c4">' + monthCells(weeks, [0, 1, 2, 3], today, list, m) + '</div></div></div>' +
        foot(pad(m + 1) + ' / ' + y),
      R: head('', '') +
        '<div class="tdy-month"><div class="tdy-dow c3m"><span>금</span><span class="sat">토</span><span class="sun">일</span><span>MEMO</span></div>' +
        '<div class="tdy-mbody r"><div class="tdy-mgrid c3">' + monthCells(weeks, [4, 5, 6], today, list, m) + '</div>' + goalHtml + '</div></div>' +
        foot('칸을 누르면 크게 · 날짜 숫자는 하루 쪽 · 두 번 누르면 일정 추가', true)
    };
  }

  function dayBox(k, list, today, compact) {
    var d = dateOf(k), evs = eventsOn(k, list);
    var tt = timetableFor(k).filter(function (c) { return c.subject || c.cls; });
    return '<div class="tdy-wday' + (k === today ? ' today' : '') + (compact ? ' compact' : '') + '" data-goto-day="' + k + '">' +
      '<div class="tdy-wday-h"><b>' + DOW[d.getDay()] + '</b><span>' + (d.getMonth() + 1) + '.' + d.getDate() + '</span></div>' +
      '<div class="tdy-wday-b">' + evs.map(chip).join('') +
      (tt.length ? '<div class="tdy-tt-line">' + tt.map(function (c) { return '<i>' + c.p + '</i>' + esc(c.cls || c.subject); }).join(' ') + '</div>' : '') +
      (!evs.length && !tt.length ? '<span class="muted">—</span>' : '') + '</div></div>';
  }
  function renderWeek() {
    var mon = mondayOf(state.date), list = events(), today = todayKey();
    var d = dateOf(mon), sun = dateOf(addDays(mon, 6));
    var wkKey = d.getFullYear() + '-W' + pad(isoWeek(mon));
    var range = (d.getMonth() + 1) + '.' + d.getDate() + ' – ' + (sun.getMonth() + 1) + '.' + sun.getDate();
    return {
      title: (d.getMonth() + 1) + '월 W' + isoWeek(mon) + ' (' + range + ')',
      L: head('W' + isoWeek(mon), range) +
        '<div class="tdy-week">' + [0, 1, 2].map(function (i) { return dayBox(addDays(mon, i), list, today); }).join('') + '</div>' + foot(wkKey),
      R: head('', '') +
        '<div class="tdy-week">' + [3, 4].map(function (i) { return dayBox(addDays(mon, i), list, today); }).join('') +
        '<div class="tdy-wend">' + dayBox(addDays(mon, 5), list, today, true) + dayBox(addDays(mon, 6), list, today, true) + '</div>' +
        '<label class="tdy-wmemo">이번 주 메모<textarea data-store="weekMemo" data-key="' + wkKey + '" placeholder="이번 주 꼭 챙길 것">' + esc(bucket('weekMemo')[wkKey] || '') + '</textarea></label>' +
        '</div>' + foot('칸을 누르면 크게 · 요일을 누르면 하루 쪽', true)
    };
  }

  function checklist(store_, key, items, placeholder) {
    return '<ul class="tdy-check" data-list="' + store_ + '" data-key="' + key + '">' + items.map(function (it, i) {
      return '<li class="' + (it.done ? 'done' : '') + '"><label><input type="checkbox" data-check="' + i + '"' + (it.done ? ' checked' : '') + '><span>' + esc(it.t) + '</span></label><button type="button" data-del="' + i + '" aria-label="지우기">×</button></li>';
    }).join('') + '<li class="add"><input type="text" data-add placeholder="＋ ' + placeholder + ' (Enter)"></li></ul>';
  }
  function renderDay() {
    var k = state.date, d = dateOf(k), list = events(), evs = eventsOn(k, list);
    var tt = timetableFor(k), hasTT = tt.some(function (c) { return c.subject || c.cls; });
    var weekend = d.getDay() === 0 || d.getDay() === 6;
    var ttHtml = '<div class="tdy-sec"><h4>시간표</h4>' + (weekend ? '<p class="muted">주말입니다.</p>' : hasTT ?
      '<table class="tdy-tt">' + tt.map(function (c) { return '<tr><th>' + c.p + '교시</th><td>' + esc(c.cls) + '</td><td>' + esc(c.subject) + '</td><td class="muted">' + esc(c.room) + '</td></tr>'; }).join('') + '</table>' :
      '<p class="muted">내 시간표를 등록하면 여기에 교시별 수업이 나옵니다.</p>') + '</div>';
    var evHtml = '<div class="tdy-sec"><h4>일정 <button type="button" class="tdy-mini-btn" data-add-event="' + k + '">＋ 일정 추가</button></h4>' +
      (evs.length ? '<div class="tdy-evlist">' + evs.map(function (e) {
        var span = e.end && e.end !== e.start ? '<small>' + e.start.slice(5).replace('-', '.') + '–' + e.end.slice(5).replace('-', '.') + '</small>' : '';
        return '<button type="button" class="tdy-ev ' + eventClass(e) + '" data-ev="' + esc(e.id) + '"><span>' + esc(e.title) + '</span>' + span + '</button>';
      }).join('') + '</div>' : '<p class="muted">이날 일정이 없습니다.</p>') + '</div>';
    return {
      title: (d.getMonth() + 1) + '월 ' + d.getDate() + '일 (' + DOW[d.getDay()] + ')',
      L: head((d.getMonth() + 1) + '.' + d.getDate(), DOW[d.getDay()] + ' · ' + d.getFullYear()) + evHtml + ttHtml + foot(k),
      R: head('', '') +
        '<div class="tdy-sec"><h4>할 일</h4>' + checklist('todos', k, bucket('todos')[k] || [], '할 일') + '</div>' +
        '<label class="tdy-sec tdy-lined-wrap"><h4>수업 · 하루 메모</h4><textarea class="tdy-lined" data-store="notes" data-key="' + k + '" placeholder="오늘 수업에서 남길 것, 학생 관찰, 내일 준비…">' + esc(bucket('notes')[k] || '') + '</textarea></label>' +
        foot('하루 쪽', true)
    };
  }
  function renderMemo() {
    var n = state.memoPage, a = n * 2 - 1, b = n * 2, memo = bucket('memo');
    return {
      title: '메모 ' + a + '–' + b + '쪽',
      L: head('메모', a + '쪽') + '<textarea class="tdy-lined full" data-store="memo" data-key="' + a + '" placeholder="자유 메모">' + esc(memo[a] || '') + '</textarea>' + foot(a + '쪽'),
      R: head('', b + '쪽') + '<textarea class="tdy-lined full" data-store="memo" data-key="' + b + '">' + esc(memo[b] || '') + '</textarea>' + foot(b + '쪽', true)
    };
  }
  function build() {
    return state.view === 'year' ? renderYear() : state.view === 'week' ? renderWeek() :
      state.view === 'day' ? renderDay() : state.view === 'memo' ? renderMemo() : renderMonth();
  }

  // ---------- 화면 틀 ----------
  var PAGE_W = 600, PAGE_H = 780, PAD = 8;
  var view, sizer, curScale = 1, curSingle = false;
  var zoom = 1;
  var ZOOMS = [1, 1.25, 1.5, 2, 2.5, 3];
  var tabsNav = null;
  // 인덱스 탭은 책 왼쪽 가장자리에 튀어나온 책갈피로 둡니다.
  // 일정관리 메뉴(일정 추가·NEIS·구글…)는 다이어리에서는 왼쪽 세로 메뉴 대신 위 막대에 올립니다.
  function dockTabs() {
    if (!tabsNav) return;
    var on = active && !pane.hidden; tabsNav.hidden = !on;
    var rail = document.querySelector('#calendarModal .cal-rail'), bar = pane.querySelector('.tdy-bar');
    if (!rail || !bar) return;
    var inBar = on && window.innerWidth > 600;
    if (inBar && rail.parentNode !== bar) { bar.insertBefore(rail, bar.firstChild); rail.classList.add('in-bar'); }
    else if (!inBar && rail.parentNode === bar) {
      rail.classList.remove('in-bar');
      var content = document.querySelector('#calendarModal .calendar-content'); if (content) content.appendChild(rail);
    }
  }
  window.addEventListener('resize', function () { dockTabs(); });
  function skeleton() {
    pane.innerHTML =
      '<div class="tdy-bar">' +
        '<strong id="tdyTitle"></strong>' +
        '<div class="tdy-nav"><button type="button" data-nav="-1">◀ 이전</button><button type="button" data-nav="0">오늘</button><button type="button" data-nav="1">다음 ▶</button></div>' +
        '<div class="tdy-zoom" role="group" aria-label="확대">' +
          '<button type="button" data-zoom="-" title="작게 (-)">－</button>' +
          '<button type="button" data-zoom="1" id="tdyZoomVal" title="원래 크기로 (Ctrl+1)">100%</button>' +
          '<button type="button" data-zoom="+" title="크게 (+ · 두 손가락으로 벌려도 됩니다)">＋</button>' +
          '<button type="button" data-zoom="one" id="tdyOneBtn" title="한 쪽만 크게 보기 (O)">📄 한 쪽</button>' +
        '</div>' +
        // 펜 · 지우개는 늘 꺼내 두고, 나머지 도구(색·굵기·형광펜·스탬프·도형)는 🎨 도구로 펼칩니다.
        '<div class="tdy-quick" id="tdyPenBtn" role="group" aria-label="펜 도구">' +
          '<button type="button" data-q="pen" title="펜 (P) · 한 번 더 누르면 펜 끄기 · 태블릿 펜은 켜지 않아도 바로 써집니다"><b>✒️</b><span>펜</span></button>' +
          '<button type="button" data-q="erase" title="지우개 (E)"><b>🧽</b><span>지우개</span></button>' +
          '<button type="button" data-q="more" title="색 · 굵기 · 형광펜 · 스탬프 · 도형 등 도구 펼치기"><b><i class="tdy-qdot"></i></b><span>도구</span></button>' +
        '</div>' +
        '<label class="tdy-flip-pref"><input type="checkbox" id="tdyFlipPref"' + (prefs.flip ? ' checked' : '') + '> 넘김 효과</label>' +
        '<label class="tdy-flip-pref" title="켜 두면 TONG을 열 때 홈 대신 다이어리가 먼저 나옵니다"><input type="checkbox" id="tdyStartPref"' + (prefs.startDiaryOn === true ? ' checked' : '') + '> 첫 화면</label>' +
        '<button type="button" class="tdy-key-btn" id="tdyKeyBtn" title="단축키 (?)">⌨️ 단축키</button>' +
      '</div>' +
      '<div class="tdy-stage">' +
        '<div class="tdy-penbar" id="tdyPenBar" hidden>' +
          '<div class="tdy-pen-group tools">' + PEN_TOOLS.map(function (t) { return '<button type="button" data-pen-tool="' + t[0] + '" data-k="' + t[3] + '" title="' + t[2] + ' (' + t[3] + ')"><b>' + t[1] + '</b><small>' + t[2] + '</small></button>'; }).join('') + '</div>' +
          '<div class="tdy-pen-group sws">' + PEN_COLORS.map(function (c) { return '<button type="button" class="sw" data-pen-color="' + c[0] + '" title="' + c[1] + ' (' + COLOR_KEYS[c[0]] + ')" style="--c:' + c[0] + '"></button>'; }).join('') + '</div>' +
          '<div class="tdy-pen-group">' + PEN_SIZES.map(function (z) { return '<button type="button" class="sz" data-pen-size="' + z[0] + '" title="' + z[1] + '"><i style="width:' + (z[0] * 2 + 2) + 'px;height:' + (z[0] * 2 + 2) + 'px"></i></button>'; }).join('') + '</div>' +
          '<div class="tdy-pen-group"><button type="button" data-pen-act="undo" data-k="Z" title="되돌리기 (Z · Ctrl+Z)"><b>↶</b><small>되돌리기</small></button><button type="button" data-pen-act="redo" data-k="X" title="다시 실행 (X)"><b>↷</b><small>다시</small></button><button type="button" data-pen-act="clear" data-k="⇧E" title="지금 보이는 쪽의 손글씨를 지웁니다 (Shift+E)"><b>🗑</b><small>쪽 지우기</small></button></div>' +
          '<div class="tdy-pen-group"><button type="button" data-pen-act="auto" id="tdyAutoBtn" data-k="A" title="꾹 눌러 반듯해진 밑줄·원 왼쪽 위에 번호 스탬프를 자동으로 찍습니다 (A)"><b><u>①</u></b><small>밑줄 자동<br>번호</small></button><button type="button" data-pen-act="penonly" id="tdyPenOnlyBtn" title="켜면 손가락·손바닥으로는 글씨가 생기지 않고 넘기기·이동만 합니다"><b>✋</b><small>손가락은<br>넘기기만</small></button></div>' +
        '</div>' +
        '<div class="tdy-stamps" id="tdyStamps" hidden><p>스탬프를 고른 뒤 쪽을 누르세요</p><div>' + STAMPS.map(function (x) {
          return '<button type="button" data-stamp="' + x + '" class="' + (x.length > 2 ? 'seal' : '') + '">' + x + '</button>';
        }).join('') + '</div></div>' +
        '<button type="button" class="tdy-fitbtn" id="tdyFitBtn" title="전체 보기 (Ctrl+1)">↩ 전체 보기</button>' +
        '<div class="tdy-view" id="tdyView"><div class="tdy-sizer" id="tdySizer">' +
          '<div class="tdy-book" id="tdyBook"><section class="tdy-page L" id="tdyPageL"></section><div class="tdy-spine"></div><section class="tdy-page R" id="tdyPageR"></section></div>' +
        '</div></div>' +
        '<nav class="tdy-tabs" aria-label="다이어리 목차">' + TABS.map(function (t) {
          return '<button type="button" class="tdy-tab t-' + t.id + '" data-tab="' + t.id + '">' + t.label + '</button>';
        }).join('') +
        '</nav>' +
      '</div>';
    book = el('tdyBook'); pageL = el('tdyPageL'); pageR = el('tdyPageR'); titleEl = el('tdyTitle');
    view = el('tdyView'); sizer = el('tdySizer');
    tabsNav = pane.querySelector('.tdy-tabs');
    tabsNav.addEventListener('click', function (e) {
      var b = e.target.closest('[data-tab]'); if (!b) return;
      e.stopPropagation(); openView(b.dataset.tab);
    });
    el('tdyFlipPref').addEventListener('change', function () { prefs.flip = this.checked; writeJson(PREF_KEY, prefs); });
    el('tdyStartPref').addEventListener('change', function () { prefs.startDiaryOn = this.checked; delete prefs.startDiary; writeJson(PREF_KEY, prefs); flash(this.checked ? 'TONG을 켜면 다이어리가 먼저 나옵니다.' : 'TONG을 켜면 홈 화면이 먼저 나옵니다.'); });
    el('tdyPenBar').addEventListener('click', onPenBar);
    pane.querySelector('.tdy-quick').addEventListener('click', function (e) {
      var b = e.target.closest('[data-q]'); if (!b) return;
      e.stopPropagation();
      var q = b.dataset.q;
      if (q === 'more') { prefs.toolsOpen = !prefs.toolsOpen; writeJson(PREF_KEY, prefs); if (!pen.on) setPenOn(true); else showPenBar(); return; }
      if (q === 'pen' && pen.on && pen.tool === 'pen') { setPenOn(false); return; }
      selectTool(q, true);
    });
    el('tdyStamps').addEventListener('click', function (e) {
      var b = e.target.closest('[data-stamp]'); if (!b) return;
      e.stopPropagation();
      pen.stamp = b.dataset.stamp; prefs.stamp = pen.stamp; writeJson(PREF_KEY, prefs);
      el('tdyStamps').hidden = true; syncPenBar();
    });
    el('tdyFitBtn').addEventListener('click', function () { animateZoom(1); });
    el('tdyKeyBtn').addEventListener('click', toggleKeys);
    pane.querySelector('.tdy-zoom').addEventListener('click', onZoomBtn);
    initInk();
    initGestures();
    syncPenBar();
    pane.addEventListener('click', onClick);
    pane.addEventListener('dblclick', onDbl);
    pane.addEventListener('change', onChange);
    pane.addEventListener('input', onInput);
    pane.addEventListener('keydown', onKeyInPane);
    pane.addEventListener('wheel', function (e) { e.stopPropagation(); }, { passive: true });
    if (window.ResizeObserver) new ResizeObserver(function () { if (active && !busy) relayout(); }).observe(view);
  }
  var suppressClick = 0;
  function narrow() { return curSingle; }

  // ---------- 크기 맞추기 · 확대 ----------
  // 쪽은 늘 같은 크기(600×780)로 그린 뒤 화면에 맞게 통째로 키우고 줄입니다.
  // 그래서 확대하거나 기기를 돌려도 손글씨가 글자·칸과 같은 자리에 남습니다.
  function wantSingle() {
    var vw = view.clientWidth, vh = view.clientHeight;
    return !!prefs.onePage || vw < 640 || vw < vh * 1.05;
  }
  function layout() {
    var vw = view.clientWidth, vh = view.clientHeight;
    if (!vw || !vh) return false;
    var single = curSingle, bh = PAGE_H + PAD * 2;
    // 양옆 빈 곳이 남으면 쪽을 옆으로 넓혀 책이 화면을 꽉 채우게 합니다 (최대 1.3배).
    var pw = ((vw - 2) / (vh - 2) * bh - PAD * 2) / (single ? 1 : 2);
    pw = Math.round(Math.max(PAGE_W, Math.min(PAGE_W * 1.3, pw)));
    var bw = single ? pw + PAD * 2 : pw * 2 + PAD * 2;
    var wChanged = Math.abs(bw - (parseFloat(book.style.width) || 0)) > 0.5;
    var fit = Math.min((vw - 2) / bw, (vh - 2) / bh);
    var sc = Math.max(0.2, fit * zoom);
    book.style.width = bw + 'px'; book.style.height = bh + 'px';
    book.style.transform = 'scale(' + sc + ')';
    sizer.style.width = Math.round(bw * sc) + 'px'; sizer.style.height = Math.round(bh * sc) + 'px';
    var changed = wChanged || Math.abs(sc - curScale) > 0.001;
    curScale = sc;
    var zv = el('tdyZoomVal'); if (zv) zv.textContent = Math.round(zoom * 100) + '%';
    var ob = el('tdyOneBtn'); if (ob) ob.classList.toggle('on', !!prefs.onePage);
    pane.classList.toggle('tdy-zoomed', zoom > 1.01);
    return changed;
  }
  function relayout() {
    if (wantSingle() !== curSingle) { paint(); return; }
    if (layout()) resizeInk();
  }
  function resizeInk() { pane.querySelectorAll('.tdy-book > .tdy-page canvas.tdy-ink').forEach(function (c) { sizeInk(c, c.parentNode); }); }
  function setZoom(z, cx, cy) {
    z = Math.max(1, Math.min(3, z));
    if (Math.abs(z - zoom) < 0.001) return;
    var r = view.getBoundingClientRect();
    if (cx == null) { cx = r.left + view.clientWidth / 2; cy = r.top + view.clientHeight / 2; }
    var sr = sizer.getBoundingClientRect();
    var fx = (cx - sr.left) / sr.width, fy = (cy - sr.top) / sr.height;
    zoom = z;
    layout(); resizeInk();
    var nr = sizer.getBoundingClientRect();
    view.scrollLeft += (nr.left + fx * nr.width) - cx;
    view.scrollTop += (nr.top + fy * nr.height) - cy;
  }
  // 부드럽게 확대·축소 (cx, cy: 화면에서 고정할 점)
  var zoomAnim = 0;
  function animateZoom(z, cx, cy, after) {
    cancelAnimationFrame(zoomAnim);
    var from = zoom, t0 = performance.now(), dur = 220;
    (function frame(now) {
      var t = Math.min(1, (now - t0) / dur), e = 1 - Math.pow(1 - t, 3);
      setZoom(from + (z - from) * e, cx, cy);
      if (t < 1) zoomAnim = requestAnimationFrame(frame); else if (after) after();
    })(t0);
  }
  // 달력 칸·요일 칸을 누르면 그 칸을 화면 가운데에 크게 띄웁니다.
  function zoomToEl(node) {
    var r = node.getBoundingClientRect(), vr = view.getBoundingClientRect();
    var k = Math.min((view.clientHeight * 0.62) / r.height, (view.clientWidth * 0.8) / r.width);
    var z = Math.max(1.5, Math.min(3, zoom * k));
    var cx = r.left + r.width / 2, cy = r.top + r.height / 2;
    animateZoom(z, cx, cy, function () {
      var nr = node.getBoundingClientRect();
      var tl = view.scrollLeft + (nr.left + nr.width / 2) - (vr.left + view.clientWidth / 2);
      var tt = view.scrollTop + (nr.top + nr.height / 2) - (vr.top + view.clientHeight / 2);
      if (view.scrollTo) view.scrollTo({ left: tl, top: tt, behavior: 'smooth' }); else { view.scrollLeft = tl; view.scrollTop = tt; }
    });
    if (!pen.on) setPenOn(true);
    flash('크게 펼쳤습니다 · 펜으로 쓰세요 (↩ 전체 보기)');
  }
  function onZoomBtn(e) {
    var b = e.target.closest('[data-zoom]'); if (!b) return;
    var v = b.dataset.zoom, i;
    if (v === '+') { for (i = 0; i < ZOOMS.length && ZOOMS[i] <= zoom + 0.01; i++); setZoom(ZOOMS[Math.min(i, ZOOMS.length - 1)]); }
    else if (v === '-') { for (i = ZOOMS.length - 1; i >= 0 && ZOOMS[i] >= zoom - 0.01; i--); setZoom(ZOOMS[Math.max(i, 0)]); }
    else if (v === '1') animateZoom(1);
    else if (v === 'one') { prefs.onePage = !prefs.onePage; writeJson(PREF_KEY, prefs); paint(); }
  }
  // 손가락 하나: 확대했을 때는 화면 이동, 아닐 때는 좌우로 밀어 넘기기. 손가락 둘: 벌리고 오므려 확대.
  function initGestures() {
    var ptrs = {}, g = null;
    function count() { return Object.keys(ptrs).length; }
    function two() { var k = Object.keys(ptrs); return [ptrs[k[0]], ptrs[k[1]]]; }
    view.addEventListener('pointerdown', function (e) {
      if (busy) return;
      if (e.pointerType === 'mouse' && e.button !== 0) return;
      var interactive = e.target.closest('input,textarea,select');
      if (interactive && e.pointerType === 'mouse') return;
      ptrs[e.pointerId] = { x: e.clientX, y: e.clientY };
      if (count() === 2 && e.pointerType === 'touch') {
        if (inkDown && inkDown.abort) inkDown.abort();
        var p = two();
        g = { pinch: true, d: Math.hypot(p[0].x - p[1].x, p[0].y - p[1].y) || 1, z: zoom };
        suppressClick = Date.now() + 500;
      } else if (count() === 1) {
        g = { pinch: false, x: e.clientX, y: e.clientY, sl: view.scrollLeft, st: view.scrollTop, moved: false, type: e.pointerType, t: performance.now(), hist: [] };
      }
    });
    window.addEventListener('pointermove', function (e) {
      if (!g || !ptrs[e.pointerId]) return;
      ptrs[e.pointerId] = { x: e.clientX, y: e.clientY };
      if (g.pinch && count() >= 2) {
        var p = two(), d = Math.hypot(p[0].x - p[1].x, p[0].y - p[1].y);
        setZoom(g.z * d / g.d, (p[0].x + p[1].x) / 2, (p[0].y + p[1].y) / 2);
        return;
      }
      if (g.pinch || inkDown) return;
      var dx = e.clientX - g.x, dy = e.clientY - g.y;
      if (Math.abs(dx) + Math.abs(dy) > 8) g.moved = true;
      if (zoom > 1.01) { if (g.moved) { view.scrollLeft = g.sl - dx; view.scrollTop = g.st - dy; } return; }
      g.hist.push([performance.now(), e.clientX]); if (g.hist.length > 6) g.hist.shift();
      // 손가락을 따라 종이가 넘어갑니다.
      if (!g.drag && !g.noDrag && Math.abs(dx) > 14 && Math.abs(dx) > Math.abs(dy) * 1.3 && !busy) {
        var n = dx < 0 ? 1 : -1, ch = navChange(n);
        if (!ch) { g.noDrag = true; return; }
        closeTextEditor(true);
        if (!canAnimate()) { g.noDrag = true; return; }
        g.drag = { leaf: startLeaf(ch, n), n: n, single: narrow() };
        g.x0 = e.clientX;
      }
      if (g.drag) {
        var w = book.getBoundingClientRect().width;
        if (g.drag.single) g.drag.leaf.set((g.drag.n > 0 ? -(e.clientX - g.x0) : (e.clientX - g.x0)) / (w * 0.9));
        else g.drag.leaf.set((g.drag.n > 0 ? -(e.clientX - g.x0) : (e.clientX - g.x0)) / (w * 0.5));
      }
    }, { passive: true });
    function end(e) {
      if (!ptrs[e.pointerId]) return;
      delete ptrs[e.pointerId];
      if (!g) return;
      if (g.pinch) { if (!count()) g = null; return; }
      var dx = e.clientX - g.x, dy = e.clientY - g.y, was = g; g = null;
      if (was.drag) {
        suppressClick = Date.now() + 350;
        var h = was.hist, v = 0;
        if (h.length > 1) { var a = h[0], b = h[h.length - 1]; v = (b[1] - a[1]) / Math.max(1, b[0] - a[0]); }
        var toward = was.drag.n > 0 ? -v : v;   // 넘기는 방향 속도(px/ms)
        var lf = was.drag.leaf, commit = e.type !== 'pointercancel' && (lf.get() > 0.33 || toward > 0.45) && toward > -0.3;
        lf.finish(commit, toward * 1.6);
        return;
      }
      if (inkDown || e.type === 'pointercancel') return;
      if (was.moved) suppressClick = Date.now() + 300;
    }
    window.addEventListener('pointerup', end);
    window.addEventListener('pointercancel', end);
    view.addEventListener('wheel', function (e) {
      if (!e.ctrlKey) return;
      e.preventDefault();
      setZoom(zoom * (e.deltaY < 0 ? 1.12 : 0.89), e.clientX, e.clientY);
    }, { passive: false });
  }
  var lastTitle = '';
  function paint() {
    closeTextEditor(true);
    if (sel) { sel = null; var sb0 = el('tdySelBar'); if (sb0) sb0.remove(); }
    var r = build();
    lastTitle = r.title;
    if (!titleEl.classList.contains('warn')) titleEl.textContent = r.title;
    pageL.innerHTML = r.L; pageR.innerHTML = r.R;
    curSingle = wantSingle();
    book.classList.toggle('single', curSingle);
    book.classList.toggle('show-R', curSingle && state.side === 'R');
    if (tabsNav) tabsNav.querySelectorAll('.tdy-tab').forEach(function (b) { b.classList.toggle('active', b.dataset.tab === state.view); });
    book.className = book.className.replace(/\bv-\w+/g, '').trim() + ' v-' + state.view;
    layout();
    attachInk(pageL, 'L'); attachInk(pageR, 'R');
  }

  // ---------- 펜 (손글씨) ----------
  // 태블릿 펜(pointerType 'pen')은 언제나 바로 써지고, ✏️ 펜을 켜면 마우스·손가락으로도 씁니다.
  // 획은 쪽 크기에 대한 비율(0~1)로 저장해서 창 크기가 바뀌어도 같은 자리에 남습니다.
  var INK_KEY = 'tongDiaryInk_v1';
  var ink = readJson(INK_KEY, {});
  var pen = { on: false, tool: prefs.penTool || 'pen', color: prefs.penColor || '#1b2e5a', size: prefs.penSize || 2.4, stamp: prefs.stamp || '⭐' };
  var inkUndo = [], inkRedo = [];
  var inkDown = null;
  var lastPen = 0, penNearTimer = null;
  function inkKey(side) {
    var v = state.view;
    if (v === 'memo') return 'n:' + (state.memoPage * 2 - (side === 'L' ? 1 : 0));
    if (v === 'year') return 'y:' + dateOf(state.date).getFullYear() + ':' + side;
    if (v === 'month') return 'm:' + monthKey(state.date) + ':' + side;
    if (v === 'week') return 'w:' + mondayOf(state.date) + ':' + side;
    return 'd:' + state.date + ':' + side;
  }
  function saveInk() {
    try { localStorage.setItem(INK_KEY, JSON.stringify(ink)); }
    catch (e) { flash('저장 공간이 가득 찼습니다. 오래된 손글씨를 지우거나 백업해 주세요.'); }
  }
  function flash(msg) {
    var t = el('tdyTitle'); if (!t) return;
    t.textContent = msg; t.classList.add('warn');
    clearTimeout(flash.timer);
    flash.timer = setTimeout(function () { t.textContent = lastTitle; t.classList.remove('warn'); }, 2600);
  }
  function attachInk(page, side) {
    var c = document.createElement('canvas');
    c.className = 'tdy-ink'; c.dataset.key = inkKey(side);
    page.appendChild(c);
    sizeInk(c, page);
  }
  function sizeInk(c, page) {
    var w = page.clientWidth, h = page.clientHeight;
    if (!w || !h) return;
    var k = Math.min(4, Math.max(1, curScale * (window.devicePixelRatio || 1)));
    c.width = Math.round(w * k); c.height = Math.round(h * k);
    c.style.width = w + 'px'; c.style.height = h + 'px';
    drawInk(c);
  }
  // 스탬프·텍스트: 쪽 너비에 대한 비율로 위치·크기를 저장합니다. b = 지우개가 쓰는 테두리 상자(비율)
  var FONT = '"Noto Sans KR", "Malgun Gothic", sans-serif';
  function sizeMul(z) { return z <= 1.5 ? 0.8 : z >= 3.5 ? 1.35 : 1; }
  function itemFont(s, W) { return (s.t === 'text' ? '700 ' : '900 ') + Math.round(s.f * W) + 'px ' + FONT; }
  function measureItem(s, ctx, W, H) {
    ctx.save(); ctx.font = itemFont(s, W);
    var lines = String(s.s).split('\n'), fs = s.f * W, lh = fs * 1.3, w = 0;
    lines.forEach(function (l) { w = Math.max(w, ctx.measureText(l).width); });
    ctx.restore();
    var seal = s.t === 'stamp' && s.s.length > 2, padX = seal ? fs * 0.45 : 0, padY = seal ? fs * 0.3 : 0;
    var bw = w + padX * 2, bh = lines.length * lh + padY * 2;
    var x0 = s.t === 'text' ? s.x * W : s.x * W - bw / 2, y0 = s.t === 'text' ? s.y * H : s.y * H - bh / 2;
    return { x0: x0, y0: y0, w: bw, h: bh, lines: lines, fs: fs, lh: lh, padX: padX, padY: padY, seal: seal };
  }
  function drawItem(ctx, s, W, H) {
    var m = measureItem(s, ctx, W, H);
    s.b = [m.x0 / W, m.y0 / H, (m.x0 + m.w) / W, (m.y0 + m.h) / H].map(function (v) { return Math.round(v * 10000) / 10000; });
    ctx.save();
    ctx.font = itemFont(s, W); ctx.textBaseline = 'middle';
    if (s.t === 'stamp') {
      ctx.translate(s.x * W, s.y * H); ctx.rotate(m.seal ? -0.09 : 0);
      if (m.seal) {
        ctx.globalAlpha = 0.9; ctx.strokeStyle = s.c; ctx.fillStyle = s.c; ctx.lineWidth = Math.max(1.5, m.fs * 0.12);
        var r = m.fs * 0.35, x = -m.w / 2, y = -m.h / 2;
        ctx.beginPath(); ctx.moveTo(x + r, y); ctx.arcTo(x + m.w, y, x + m.w, y + m.h, r); ctx.arcTo(x + m.w, y + m.h, x, y + m.h, r);
        ctx.arcTo(x, y + m.h, x, y, r); ctx.arcTo(x, y, x + m.w, y, r); ctx.closePath(); ctx.stroke();
        ctx.textAlign = 'center'; ctx.fillText(s.s, 0, m.fs * 0.04);
      } else { ctx.textAlign = 'center'; ctx.fillText(s.s, 0, m.fs * 0.06); }
    } else {
      ctx.fillStyle = s.c; ctx.textAlign = 'left';
      m.lines.forEach(function (l, i) { ctx.fillText(l, s.x * W, s.y * H + m.lh * (i + 0.5)); });
    }
    ctx.restore();
  }
  // 번호 스탬프: 이 쪽에서 아직 안 쓴 가장 작은 번호 (0 · SS 로 1번부터 다시)
  function nextNum(key) {
    var ser = ink['#ser:' + key] || 0, used = {};
    (ink[key] || []).forEach(function (o) { if (o.t === 'num' && (o.ser || 0) === ser) used[o.n] = true; });
    var n = 1; while (used[n]) n++; return n;
  }
  function autoNumFor(p, c, key) {
    var n = p.length / 2, W = c.width, H = c.height, asp = W / H, i;
    var f = r4(0.017 * sizeMul(pen.size)), gap = 0.006;
    var xs = [], ys = [];
    for (i = 0; i < p.length; i += 2) { xs.push(p[i]); ys.push(p[i + 1]); }
    var minX = Math.min.apply(null, xs), maxX = Math.max.apply(null, xs), minY = Math.min.apply(null, ys), maxY = Math.max.apply(null, ys);
    var x, y;
    if (n === 2) {
      var dx = (p[2] - p[0]) * W, dy = (p[3] - p[1]) * H;
      if (Math.hypot(dx, dy) < 30) return null;
      if (Math.abs(dx) >= Math.abs(dy)) {
        var lf = p[0] <= p[2], lx = lf ? p[0] : p[2], ly = lf ? p[1] : p[3];
        x = lx - f - gap; y = ly - (f + gap * 0.6) * asp;
        if (x < f + 0.01) { x = lx + f * 0.4; y = ly - (f + gap * 2) * asp; }
      } else {
        var tf = p[1] <= p[3], tx = tf ? p[0] : p[2], ty = tf ? p[1] : p[3];
        x = tx - f - gap; y = ty;
      }
    } else {
      var cx = (minX + maxX) / 2, cy = (minY + maxY) / 2, rx = (maxX - minX) / 2, ry = (maxY - minY) / 2;
      if (Math.max(rx * W, ry * H) < 12) return null;
      x = cx - rx * 0.78 - f * 0.45; y = cy - ry * 0.78 - f * 0.45 * asp;
    }
    x = Math.max(f + 0.004, Math.min(1 - f - 0.004, x)); y = Math.max(f * asp + 0.004, Math.min(1 - f * asp - 0.004, y));
    var col = pen.color === '#facc15' ? '#ea580c' : sealColor();
    return { t: 'num', sh: prefs.numShape === 's' ? 's' : 'c', n: nextNum(key), ser: ink['#ser:' + key] || 0, x: r4(x), y: r4(y), f: f, c: col };
  }
  function toggleAutoStamp() {
    prefs.autoStamp = prefs.autoStamp === false; writeJson(PREF_KEY, prefs); syncPenBar();
    flash(prefs.autoStamp ? '꾹 눌러 반듯해진 밑줄·원에 번호 스탬프를 함께 찍습니다. (A)' : '밑줄·원 자동 번호 스탬프를 껐습니다. (A)');
  }
  function resetNums() {
    var keys = curSingle ? [inkKey(state.side)] : [inkKey('L'), inkKey('R')], any = false;
    keys.forEach(function (k) {
      var ser = ink['#ser:' + k] || 0;
      if ((ink[k] || []).some(function (o) { return o.t === 'num' && (o.ser || 0) === ser; })) { ink['#ser:' + k] = ser + 1; any = true; }
    });
    if (any) saveInk();
    flash('다음 번호 스탬프는 1번부터 찍힙니다.');
  }
  function drawNum(ctx, s, W, H) {
    var R = s.f * W, x = s.x * W, y = s.y * H;
    s.b = [r4((x - R) / W), r4((y - R) / H), r4((x + R) / W), r4((y + R) / H)];
    ctx.save();
    ctx.fillStyle = s.c; ctx.strokeStyle = '#fff'; ctx.lineWidth = Math.max(1.5, R * 0.12);
    ctx.beginPath();
    if (s.sh === 's') { var k = R * 0.25; ctx.moveTo(x - R + k, y - R); ctx.arcTo(x + R, y - R, x + R, y + R, k); ctx.arcTo(x + R, y + R, x - R, y + R, k); ctx.arcTo(x - R, y + R, x - R, y - R, k); ctx.arcTo(x - R, y - R, x + R, y - R, k); ctx.closePath(); }
    else ctx.arc(x, y, R, 0, Math.PI * 2);
    ctx.shadowColor = 'rgba(0,0,0,.25)'; ctx.shadowBlur = R * 0.3; ctx.fill(); ctx.shadowBlur = 0; ctx.stroke();
    ctx.fillStyle = '#fff'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle';
    ctx.font = '900 ' + Math.round(R * (s.n > 9 ? 1.0 : 1.25)) + 'px ' + FONT;
    ctx.fillText(String(s.n), x, y + R * 0.06);
    ctx.restore();
  }
  // 도형을 점 목록(쪽 크기 비율)으로 만듭니다. 손글씨 획과 같은 방식으로 저장되어 지우개·되돌리기가 그대로 됩니다.
  function shapePoints(sh, W, H) {
    var pts = [], i;
    if (sh.type === 'line') pts = [[sh.x1, sh.y1], [sh.x2, sh.y2]];
    else if (sh.type === 'poly') pts = sh.pts;
    else {
      var x0 = sh.x1 != null ? Math.min(sh.x1, sh.x2) : sh.x, y0 = sh.y1 != null ? Math.min(sh.y1, sh.y2) : sh.y;
      var w = sh.x1 != null ? Math.abs(sh.x2 - sh.x1) : sh.w, h = sh.y1 != null ? Math.abs(sh.y2 - sh.y1) : sh.h;
      if (sh.type === 'rect') pts = [[x0, y0], [x0 + w, y0], [x0 + w, y0 + h], [x0, y0 + h], [x0, y0]];
      else for (i = 0; i <= 72; i++) { var a = i / 72 * Math.PI * 2; pts.push([x0 + w / 2 + Math.cos(a) * w / 2, y0 + h / 2 + Math.sin(a) * h / 2]); }
    }
    var out = [];
    // 사각형·삼각형 변은 점을 촘촘히 넣어 굵기가 고르게 보이게 합니다.
    for (i = 0; i < pts.length; i++) {
      if (i && sh.type !== 'line' && sh.type !== 'circle') {
        var p0 = pts[i - 1], p1 = pts[i];
        for (var t = 0.1; t < 1; t += 0.1) out.push(r4((p0[0] + (p1[0] - p0[0]) * t) / W), r4((p0[1] + (p1[1] - p0[1]) * t) / H));
      }
      out.push(r4(pts[i][0] / W), r4(pts[i][1] / H));
    }
    return out;
  }
  // 손으로 그린 선 → 직선·삼각형·사각형·원·별 (스마트 판서 보드와 같은 규칙)
  function rdp(points, eps) {
    if (points.length < 3) return points.slice();
    var a = points[0], b = points[points.length - 1], maxD = -1, idx = 0;
    var dx = b.x - a.x, dy = b.y - a.y, len = Math.hypot(dx, dy) || 1;
    for (var i = 1; i < points.length - 1; i++) {
      var d = Math.abs(dy * points[i].x - dx * points[i].y + b.x * a.y - b.y * a.x) / len;
      if (d > maxD) { maxD = d; idx = i; }
    }
    if (maxD <= eps) return [a, b];
    return rdp(points.slice(0, idx + 1), eps).slice(0, -1).concat(rdp(points.slice(idx), eps));
  }
  function resamplePath(pts, n, pathLen) {
    var step = pathLen / n, out = [{ x: pts[0].x, y: pts[0].y }], acc = 0;
    for (var i = 1; i < pts.length && out.length < n; i++) {
      var a = pts[i - 1], b = pts[i], d = Math.hypot(b.x - a.x, b.y - a.y);
      while (acc + d >= step && out.length < n) {
        var t = (step - acc) / d;
        a = { x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t };
        out.push(a); d = Math.hypot(b.x - a.x, b.y - a.y); acc = 0;
      }
      acc += d;
    }
    return out;
  }
  function detectStar(pts, pathLen, k) {
    var N = 160, rs = resamplePath(pts, N, pathLen);
    if (rs.length < N * 0.8) return null;
    var cx = 0, cy = 0;
    rs.forEach(function (p) { cx += p.x; cy += p.y; });
    cx /= rs.length; cy /= rs.length;
    var raw = rs.map(function (p) { return Math.hypot(p.x - cx, p.y - cy); });
    var L = raw.length, r = raw.map(function (_, i) { return (raw[(i - 2 + L) % L] + raw[(i - 1 + L) % L] + raw[i] + raw[(i + 1) % L] + raw[(i + 2) % L]) / 5; });
    var maxR = Math.max.apply(null, r);
    if (maxR < 20 * k) return null;
    var minIdx = 0;
    r.forEach(function (v, i) { if (v < r[minIdx]) minIdx = i; });
    if (r[minIdx] > 0.6 * maxR) return null;
    var peaks = [], high = false, best = -1;
    for (var q = 0; q <= L; q++) {
      var i = (minIdx + q) % L;
      if (!high && r[i] > 0.75 * maxR) { high = true; best = i; }
      else if (high && r[i] > r[best]) best = i;
      if (high && (r[i] < 0.6 * maxR || q === L)) { high = false; peaks.push(best); }
    }
    if (peaks.length !== 5) return null;
    var R = 0;
    peaks.forEach(function (pi) { R += Math.hypot(rs[pi].x - cx, rs[pi].y - cy); });
    R /= 5;
    var top = peaks.reduce(function (a, b) { return rs[b].y < rs[a].y ? b : a; });
    var rot = Math.atan2(rs[top].y - cy, rs[top].x - cx), verts = [];
    for (var v = 0; v <= 10; v++) { var rr = v % 2 ? R * 0.4 : R, ang = rot + v * Math.PI / 5; verts.push([cx + rr * Math.cos(ang), cy + rr * Math.sin(ang)]); }
    return { type: 'poly', pts: verts };
  }
  function recognizeShape(pts, k) {
    // k: 화면 1px 이 캔버스에서 몇 px 인지 (확대해도 같은 손놀림으로 인식되게)
    if (!pts || pts.length < 6) return null;
    var minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity, pathLen = 0;
    pts.forEach(function (p, i) {
      minX = Math.min(minX, p.x); minY = Math.min(minY, p.y); maxX = Math.max(maxX, p.x); maxY = Math.max(maxY, p.y);
      if (i) pathLen += Math.hypot(p.x - pts[i - 1].x, p.y - pts[i - 1].y);
    });
    var w = maxX - minX, h = maxY - minY, diag = Math.hypot(w, h);
    if (diag < 24 * k) return null;
    var s0 = pts[0], s1 = pts[pts.length - 1], chord = Math.hypot(s1.x - s0.x, s1.y - s0.y);
    if (chord > 0.9 * pathLen) {
      var x2 = s1.x, y2 = s1.y, ang = Math.abs(Math.atan2(s1.y - s0.y, s1.x - s0.x) * 180 / Math.PI);
      if (ang < 7 || ang > 173) y2 = s0.y; else if (Math.abs(ang - 90) < 7) x2 = s0.x;
      return { type: 'line', x1: s0.x, y1: s0.y, x2: x2, y2: y2 };
    }
    if (chord > Math.max(40 * k, 0.3 * diag)) return null;
    var star = detectStar(pts, pathLen, k);
    if (star) return star;
    var far = 0, farD = -1;
    pts.forEach(function (p, i) { var dd = Math.hypot(p.x - s0.x, p.y - s0.y); if (dd > farD) { farD = dd; far = i; } });
    var eps = 0.07 * diag;
    var poly = rdp(pts.slice(0, far + 1), eps).slice(0, -1).concat(rdp(pts.slice(far).concat([s0]), eps));
    var corners = [];
    poly.slice(0, -1).forEach(function (p) {
      if (!corners.some(function (c) { return Math.hypot(c.x - p.x, c.y - p.y) < 0.15 * diag; })) corners.push(p);
    });
    if (corners.length === 3) return { type: 'poly', pts: corners.concat([corners[0]]).map(function (p) { return [p.x, p.y]; }) };
    if (corners.length === 4) return { type: 'rect', x: minX, y: minY, w: w, h: h };
    var ratio = w / Math.max(1, h);
    if (ratio > 0.82 && ratio < 1.22) { var rr = (w + h) / 2, cx = (minX + maxX) / 2, cy = (minY + maxY) / 2; return { type: 'circle', x: cx - rr / 2, y: cy - rr / 2, w: rr, h: rr }; }
    return { type: 'circle', x: minX, y: minY, w: w, h: h };
  }
  function hitItem(list, nx, ny, pad) {
    for (var i = list.length - 1; i >= 0; i--) {
      var b = list[i].b; if (!b || list[i].p) continue;
      if (nx >= b[0] - pad && nx <= b[2] + pad && ny >= b[1] - pad && ny <= b[3] + pad) return i;
    }
    return -1;
  }
  function drawStroke(ctx, s, W, H) {
    if (s.t === 'num') return drawNum(ctx, s, W, H);
    if (s.t === 'stamp' || s.t === 'text') return drawItem(ctx, s, W, H);
    var p = s.p; if (!p || p.length < 2) return;
    ctx.save();
    ctx.lineCap = 'round'; ctx.lineJoin = 'round';
    ctx.strokeStyle = s.c;
    ctx.globalAlpha = s.t === 'hl' ? 0.32 : 1;
    if (s.t === 'hl') ctx.globalCompositeOperation = 'multiply';
    var base = s.w * W;
    if (p.length === 2) {
      ctx.fillStyle = s.c; ctx.beginPath(); ctx.arc(p[0] * W, p[1] * H, base / 2, 0, Math.PI * 2); ctx.fill(); ctx.restore(); return;
    }
    if (s.t === 'hl' || p.length < 9) {
      ctx.lineWidth = base;
      ctx.beginPath(); ctx.moveTo(p[0] * W, p[1] * H);
      for (var i = 2; i < p.length; i += 2) ctx.lineTo(p[i] * W, p[i + 1] * H);
      ctx.stroke(); ctx.restore(); return;
    }
    for (var j = 2; j < p.length; j += 2) {
      var pr = s.r && s.r[j / 2] != null ? s.r[j / 2] : 0.5;
      ctx.lineWidth = Math.max(0.6, base * (0.55 + pr * 0.9));
      ctx.beginPath(); ctx.moveTo(p[j - 2] * W, p[j - 1] * H); ctx.lineTo(p[j] * W, p[j + 1] * H); ctx.stroke();
    }
    ctx.restore();
  }
  function drawInk(c) {
    var ctx = c.getContext('2d'); ctx.clearRect(0, 0, c.width, c.height);
    (ink[c.dataset.key] || []).forEach(function (s) { drawStroke(ctx, s, c.width, c.height); });
    drawSel(c);
  }
  function cloneWithInk(page) {
    var copy = page.cloneNode(true);
    var src = page.querySelector('canvas.tdy-ink'), dst = copy.querySelector('canvas.tdy-ink');
    if (src && dst && src.width) { dst.width = src.width; dst.height = src.height; dst.getContext('2d').drawImage(src, 0, 0); }
    return copy;
  }
  function eraseAt(c, x, y) {
    var list = ink[c.dataset.key]; if (!list || !list.length) return;
    var W = c.width, H = c.height, r = 12 * (c.width / c.getBoundingClientRect().width), hit = false;
    var hi = hitItem(list, x / W, y / H, 0.004);
    if (hi >= 0) { inkDown.removed.push({ i: hi, s: list[hi] }); list.splice(hi, 1); drawInk(c); return; }
    for (var i = list.length - 1; i >= 0; i--) {
      var p = list[i].p; if (!p) continue;
      for (var j = 0; j < p.length; j += 2) {
        var dx = p[j] * W - x, dy = p[j + 1] * H - y;
        if (dx * dx + dy * dy < r * r) { inkDown.removed.push({ i: i, s: list[i] }); list.splice(i, 1); hit = true; break; }
      }
    }
    if (hit) drawInk(c);
  }
  function initInk() {
    // 사파리에서 애플펜슬 획이 화면 스크롤로 바뀌지 않게 막습니다.
    function stylusGuard(e) {
      if (!e.touches) return;
      for (var i = 0; i < e.touches.length; i++) if (e.touches[i].touchType === 'stylus') { e.preventDefault(); return; }
      if (pen.on && !prefs.penOnly && e.target.closest && e.target.closest('.tdy-page')) e.preventDefault();
    }
    book.addEventListener('touchstart', stylusGuard, { passive: false });
    // S펜은 화면에 닿기 전(떠 있을 때)부터 신호가 옵니다. 펜이 가까이 오면 글상자도 스크롤 대신 필기로 받습니다.
    function notePen(e) {
      if (e.pointerType !== 'pen') return;
      lastPen = Date.now();
      if (!book.classList.contains('pen-near')) book.classList.add('pen-near');
      if (!prefs.penSeen) { prefs.penSeen = true; prefs.penOnly = true; writeJson(PREF_KEY, prefs); syncPenBar(); }
      clearTimeout(penNearTimer);
      penNearTimer = setTimeout(function () { book.classList.remove('pen-near'); }, 2500);
    }
    book.addEventListener('pointerover', notePen);
    book.addEventListener('pointermove', notePen);
    // S펜 옆 버튼은 지우개로 쓰므로 길게 누를 때 뜨는 메뉴를 막습니다.
    book.addEventListener('contextmenu', function (e) { if (Date.now() - lastPen < 1500 || pen.on) e.preventDefault(); });
    book.addEventListener('touchmove', stylusGuard, { passive: false });
    book.addEventListener('pointerdown', function (e) {
      if (busy || inkDown) return;
      var page = e.target.closest('.tdy-page');
      if (!page || page.parentNode !== book) return;
      if (e.target.closest('.tdy-selbar, .tdy-textin')) return;
      var isPen = e.pointerType === 'pen';
      if (isPen) notePen(e);
      // 펜으로 쓰는 동안 닿은 손바닥은 무시합니다.
      if (e.pointerType === 'touch' && Date.now() - lastPen < 1200) { e.preventDefault(); e.stopPropagation(); suppressClick = Date.now() + 500; return; }
      if (!isPen && !pen.on) return;
      if (!isPen && e.pointerType === 'touch' && prefs.penOnly && pen.tool !== 'sel') return;
      if (!isPen && e.button !== 0) return;
      if (e.target.closest('.tdy-check li.add input') && !isPen) return;
      var c = page.querySelector('canvas.tdy-ink'); if (!c) return;
      e.preventDefault(); e.stopPropagation();
      if (document.activeElement && document.activeElement.blur && page.contains(document.activeElement)) document.activeElement.blur();
      var rect = c.getBoundingClientRect(), sxr = c.width / rect.width, syr = c.height / rect.height;
      // 펜 지우개 끝(버튼 5)·S펜 옆 버튼(버튼 2)을 누른 채 쓰면 지우개가 됩니다.
      var tool = e.button === 5 || (e.buttons & 32) || (isPen && e.button === 2) ? 'erase' : pen.tool;
      if (tool === 'sel') { selDown(e, c, rect); return; }
      if (sel) clearSel();
      if (tool === 'stamp' || tool === 'text' || tool === 'num' || tool === 'sq') {
        var nx0 = (e.clientX - rect.left) / rect.width, ny0 = (e.clientY - rect.top) / rect.height;
        suppressClick = Date.now() + 400;
        if (tool === 'num' || tool === 'sq') {
          var key0 = c.dataset.key, ser = ink['#ser:' + key0] || 0;
          prefs.numShape = tool === 'sq' ? 's' : 'c'; writeJson(PREF_KEY, prefs);
          addItem(c, { t: 'num', sh: tool === 'sq' ? 's' : 'c', n: nextNum(key0), ser: ser, x: r4(nx0), y: r4(ny0), f: r4(0.019 * sizeMul(pen.size)), c: sealColor() });
          return;
        }
        if (tool === 'stamp') { addItem(c, { t: 'stamp', s: pen.stamp, x: r4(nx0), y: r4(ny0), f: r4(0.05 * sizeMul(pen.size) * (pen.stamp.length > 2 ? 0.55 : 1)), c: sealColor() }); return; }
        openTextEditor(page, c, nx0, ny0);
        return;
      }
      inkDown = { id: e.pointerId, c: c, rect: rect, tool: tool, removed: [], shape: SHAPE_TOOLS[tool] ? tool : null,
        s: { t: tool === 'hl' ? 'hl' : 'pen', c: tool === 'hl' ? (pen.color === '#1b2e5a' || pen.color === '#111827' ? '#facc15' : pen.color) : pen.color,
          w: (tool === 'hl' ? 7 + pen.size * 3 : pen.size) / rect.width, p: [], r: [] } };
      inkDown.abort = function () {
        window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
        inkDown = null; drawInk(c);
      };
      try { book.setPointerCapture(e.pointerId); } catch (x) {}
      add(e);
      function add(ev) {
        var x = (ev.clientX - rect.left) * sxr, y = (ev.clientY - rect.top) * syr;
        if (inkDown.tool === 'erase') { eraseAt(c, x, y); return; }
        var s = inkDown.s, n = s.p.length;
        // 도형 도구(직선·사각형·원): 누른 곳에서 지금 손끝까지 반듯한 도형을 그립니다.
        if (inkDown.shape || inkDown.snapped) {
          if (!inkDown.from) { inkDown.from = [x, y]; }
          var sh = inkDown.shape ? { type: inkDown.shape === 'ellipse' ? 'circle' : inkDown.shape, x1: inkDown.from[0], y1: inkDown.from[1], x2: x, y2: y } : inkDown.snapped;
          if (!inkDown.shape) { if (sh.type !== 'line') return; sh.x2 = x; sh.y2 = y; }
          s.p = shapePoints(sh, c.width, c.height); s.r = [];
          drawInk(c); drawStroke(c.getContext('2d'), s, c.width, c.height);
          return;
        }
        // 그리다 멈추고 꾹(0.55초) 누르고 있으면 반듯한 도형으로 바꿉니다.
        var a = inkDown.anchor;
        if (!a || Math.hypot(x - a[0], y - a[1]) > 6 * sxr) {
          inkDown.anchor = [x, y];
          clearTimeout(inkDown.hold);
          inkDown.hold = setTimeout(snapHeld, 550);
        }
        var nx = Math.round(x / c.width * 10000) / 10000, ny = Math.round(y / c.height * 10000) / 10000;
        if (n && Math.abs(s.p[n - 2] - nx) < 0.0008 && Math.abs(s.p[n - 1] - ny) < 0.0008) return;
        s.p.push(nx, ny); s.r.push(ev.pressure && ev.pointerType === 'pen' ? Math.round(ev.pressure * 100) / 100 : 0.5);
        var ctx = c.getContext('2d'), L = s.p.length;
        if (s.t === 'hl') { drawInk(c); drawStroke(ctx, s, c.width, c.height); return; }
        if (L < 4) { drawStroke(ctx, { t: 'pen', c: s.c, w: s.w, p: [nx, ny] }, c.width, c.height); return; }
        var pr = s.r[s.r.length - 1];
        ctx.save(); ctx.lineCap = 'round'; ctx.strokeStyle = s.c;
        ctx.lineWidth = Math.max(0.6, s.w * c.width * (0.55 + pr * 0.9));
        ctx.beginPath(); ctx.moveTo(s.p[L - 4] * c.width, s.p[L - 3] * c.height); ctx.lineTo(nx * c.width, ny * c.height); ctx.stroke();
        ctx.restore();
      }
      function snapHeld() {
        if (!inkDown || inkDown.snapped || inkDown.shape || inkDown.tool === 'erase') return;
        var s = inkDown.s, pts = [];
        for (var i = 0; i < s.p.length; i += 2) pts.push({ x: s.p[i] * c.width, y: s.p[i + 1] * c.height });
        var sh = recognizeShape(pts, sxr);
        if (!sh) return;
        if (sh.type === 'line') { sh.x1 = pts[0].x; sh.y1 = pts[0].y; }
        inkDown.snapped = sh;
        s.p = shapePoints(sh, c.width, c.height); s.r = [];
        drawInk(c); drawStroke(c.getContext('2d'), s, c.width, c.height);
        if (navigator.vibrate) try { navigator.vibrate(12); } catch (x) {}
      }
      function move(ev) {
        if (ev.pointerId !== inkDown.id) return;
        ev.preventDefault();
        var list = ev.getCoalescedEvents ? ev.getCoalescedEvents() : null;
        if (list && list.length) list.forEach(add); else add(ev);
      }
      function up(ev) {
        if (ev.pointerId !== inkDown.id) return;
        window.removeEventListener('pointermove', move); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
        var d = inkDown; inkDown = null;
        clearTimeout(d.hold);
        suppressClick = Date.now() + 350;
        if (d.shape && d.s.p.length >= 4) {
          var bw = 0; for (var q = 2; q < d.s.p.length; q += 2) bw = Math.max(bw, Math.abs(d.s.p[q] - d.s.p[0]) * d.c.width + Math.abs(d.s.p[q + 1] - d.s.p[1]) * d.c.height);
          if (bw < 6 * sxr) d.s.p = [];
        }
        var key = d.c.dataset.key;
        if (d.tool === 'erase') { if (d.removed.length) { pushUndo({ key: key, type: 'erase', removed: d.removed }); saveInk(); } }
        else if (d.s.p.length >= 2) {
          (ink[key] = ink[key] || []).push(d.s);
          // 꾹 눌러 반듯해진 밑줄·원에는 왼쪽 위에 번호 스탬프를 함께 찍습니다 (스마트 판서와 같음, A 로 켜고 끄기).
          var auto = d.snapped && prefs.autoStamp !== false && (d.snapped.type === 'line' || d.snapped.type === 'circle') ? autoNumFor(d.s.p, d.c, key) : null;
          if (auto) ink[key].push(auto);
          pushUndo({ key: key, type: 'add', n: auto ? 2 : 1 }); saveInk();
        }
        if (inkUndo.length > 200) inkUndo.shift();
        drawInk(d.c);
      }
      window.addEventListener('pointermove', move, { passive: false });
      window.addEventListener('pointerup', up);
      window.addEventListener('pointercancel', up);
    }, true);
  }
  // ---------- 선택 (↖ V): 눌러 고르거나 끌어서 여러 개를 감싼 뒤 옮기기 · 모서리로 크기 바꾸기 ----------
  var sel = null; // { c, key, items }
  function cloneItem(s) { var o = JSON.parse(JSON.stringify(s)); delete o.b; return o; }
  function setItem(dst, src) { Object.keys(dst).forEach(function (k) { delete dst[k]; }); var o = cloneItem(src); Object.keys(o).forEach(function (k) { dst[k] = o[k]; }); }
  function itemBox(s, W, H) {
    if (!s.p) return s.b ? s.b.slice() : null;
    var p = s.p, x0 = 1e9, y0 = 1e9, x1 = -1e9, y1 = -1e9;
    for (var i = 0; i < p.length; i += 2) { x0 = Math.min(x0, p[i]); x1 = Math.max(x1, p[i]); y0 = Math.min(y0, p[i + 1]); y1 = Math.max(y1, p[i + 1]); }
    var px = (s.w || 0) / 2, py = px * W / H;
    return [x0 - px, y0 - py, x1 + px, y1 + py];
  }
  function selBox() {
    if (!sel || !sel.items.length) return null;
    var W = sel.c.width, H = sel.c.height, b = null;
    sel.items.forEach(function (s) { var q = itemBox(s, W, H); if (!q) return; b = b ? [Math.min(b[0], q[0]), Math.min(b[1], q[1]), Math.max(b[2], q[2]), Math.max(b[3], q[3])] : q; });
    return b;
  }
  function cssK(c) { var r = c.getBoundingClientRect(); return r.width ? c.width / r.width : 1; }
  function drawSel(c) {
    if (!sel || sel.c !== c) return;
    var b = selBox(); if (!b) return;
    var W = c.width, H = c.height, k = cssK(c), pd = 5 * k, hs = 6 * k;
    var x0 = b[0] * W - pd, y0 = b[1] * H - pd, x1 = b[2] * W + pd, y1 = b[3] * H + pd;
    var ctx = c.getContext('2d');
    ctx.save();
    ctx.fillStyle = 'rgba(37, 99, 235, .06)'; ctx.fillRect(x0, y0, x1 - x0, y1 - y0);
    ctx.setLineDash([6 * k, 4 * k]); ctx.lineWidth = 1.5 * k; ctx.strokeStyle = '#2563eb'; ctx.strokeRect(x0, y0, x1 - x0, y1 - y0);
    ctx.setLineDash([]); ctx.fillStyle = '#fff'; ctx.lineWidth = 2 * k;
    [[x0, y0], [x1, y0], [x0, y1], [x1, y1]].forEach(function (q) { ctx.fillRect(q[0] - hs, q[1] - hs, hs * 2, hs * 2); ctx.strokeRect(q[0] - hs, q[1] - hs, hs * 2, hs * 2); });
    ctx.restore();
    placeSelBar();
  }
  function placeSelBar() {
    var bar = el('tdySelBar');
    var b = sel && selBox();
    if (!b) { if (bar) bar.remove(); return; }
    var page = sel.c.parentNode;
    if (!bar || bar.parentNode !== page) {
      if (bar) bar.remove();
      bar = document.createElement('div'); bar.id = 'tdySelBar'; bar.className = 'tdy-selbar';
      bar.innerHTML = '<button type="button" data-sa="0.8" title="작게">－ 작게</button><button type="button" data-sa="1.25" title="크게">＋ 크게</button><button type="button" data-sa="del" title="지우기 (Delete)">🗑</button>';
      bar.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
      bar.addEventListener('click', function (ev) {
        ev.stopPropagation(); suppressClick = Date.now() + 300;
        var t = ev.target.closest('[data-sa]'); if (!t) return;
        if (t.dataset.sa === 'del') deleteSel(); else scaleSel(Number(t.dataset.sa));
      });
      page.appendChild(bar);
    }
    var W = page.clientWidth, H = page.clientHeight, bw = bar.offsetWidth || 170, bh = bar.offsetHeight || 34;
    var left = Math.max(4, Math.min(W - bw - 4, b[0] * W)), top = b[1] * H - bh - 12;
    if (top < 4) top = Math.min(H - bh - 4, b[3] * H + 12);
    bar.style.left = left + 'px'; bar.style.top = top + 'px';
  }
  function clearSel() { if (!sel) return; var c = sel.c; sel = null; var bar = el('tdySelBar'); if (bar) bar.remove(); if (c.isConnected) drawInk(c); }
  function xformItem(dst, o, k, ax, ay, dx, dy) {
    setItem(dst, o);
    function mx(x) { return r4(ax + (x - ax) * k + dx); }
    function my(y) { return r4(ay + (y - ay) * k + dy); }
    if (o.p) { dst.p = o.p.map(function (v, i) { return i % 2 ? my(v) : mx(v); }); }
    else { dst.x = mx(o.x); dst.y = my(o.y); if (o.f) dst.f = r4(Math.max(0.006, o.f * k)); }
  }
  function commitEdit(before) {
    var after = sel.items.map(cloneItem);
    if (JSON.stringify(after) === JSON.stringify(before)) return;
    pushUndo({ key: sel.key, type: 'edit', items: sel.items.slice(), before: before, after: after }); saveInk();
  }
  function scaleSel(k) {
    var b = selBox(); if (!b) return;
    var before = sel.items.map(cloneItem), ax = (b[0] + b[2]) / 2, ay = (b[1] + b[3]) / 2;
    sel.items.forEach(function (s, i) { xformItem(s, before[i], k, ax, ay, 0, 0); });
    commitEdit(before); drawInk(sel.c);
  }
  function deleteSel() {
    if (!sel) return;
    var list = ink[sel.key] || [], removed = [];
    sel.items.forEach(function (s) { var i = list.indexOf(s); if (i >= 0) removed.push({ i: i, s: s }); });
    removed.sort(function (a, b) { return a.i - b.i; });
    removed.slice().reverse().forEach(function (r) { list.splice(r.i, 1); });
    if (removed.length) { pushUndo({ key: sel.key, type: 'erase', removed: removed }); saveInk(); }
    clearSel();
  }
  function pickAt(list, nx, ny, rect, W, H) {
    var tol = 14, i, best = null, bestA = 1e9;
    for (i = list.length - 1; i >= 0; i--) {
      var s = list[i];
      if (!s.p) { var b = s.b; if (b && nx >= b[0] - 0.004 && nx <= b[2] + 0.004 && ny >= b[1] - 0.004 && ny <= b[3] + 0.004) return s; continue; }
      for (var j = 0; j < s.p.length; j += 2) if (Math.hypot((s.p[j] - nx) * rect.width, (s.p[j + 1] - ny) * rect.height) < tol) return s;
    }
    // 선이 아닌 안쪽을 눌렀으면 그 둘레를 가진 가장 작은 그림(사각형·원 등)을 고릅니다.
    for (i = list.length - 1; i >= 0; i--) {
      if (!list[i].p) continue;
      var q = itemBox(list[i], W, H), a = (q[2] - q[0]) * (q[3] - q[1]);
      if (nx >= q[0] && nx <= q[2] && ny >= q[1] && ny <= q[3] && a < bestA) { best = list[i]; bestA = a; }
    }
    return best;
  }
  function selDown(e, c, rect) {
    var key = c.dataset.key, list = ink[key] = ink[key] || [], W = c.width, H = c.height;
    var nx0 = (e.clientX - rect.left) / rect.width, ny0 = (e.clientY - rect.top) / rect.height;
    var mode = null, ax = 0, ay = 0, sx = 0, sy = 0;
    suppressClick = Date.now() + 400;
    if (sel && sel.c === c) {
      var b = selBox(), px = 5 / rect.width, py = 5 / rect.height;
      if (b) {
        var bx0 = b[0] - px, by0 = b[1] - py, bx1 = b[2] + px, by1 = b[3] + py;
        [[bx0, by0, bx1, by1], [bx1, by0, bx0, by1], [bx0, by1, bx1, by0], [bx1, by1, bx0, by0]].forEach(function (q) {
          if (!mode && Math.hypot((q[0] - nx0) * rect.width, (q[1] - ny0) * rect.height) < 20) { mode = 'resize'; sx = q[0]; sy = q[1]; ax = q[2]; ay = q[3]; }
        });
        if (!mode && nx0 >= bx0 && nx0 <= bx1 && ny0 >= by0 && ny0 <= by1) mode = 'move';
      }
    }
    if (!mode) {
      var hit = pickAt(list, nx0, ny0, rect, W, H);
      if (sel) clearSel();
      if (hit) { sel = { c: c, key: key, items: [hit] }; mode = 'move'; drawInk(c); }
      else mode = 'box';
    }
    var before = sel ? sel.items.map(cloneItem) : null, moved = false, cur = [nx0, ny0];
    inkDown = { id: e.pointerId, c: c, abort: function () { done(); } };
    try { book.setPointerCapture(e.pointerId); } catch (x) {}
    function mv(ev) {
      if (ev.pointerId !== e.pointerId) return;
      ev.preventDefault();
      var nx = (ev.clientX - rect.left) / rect.width, ny = (ev.clientY - rect.top) / rect.height;
      cur = [nx, ny];
      if (!moved && Math.hypot((nx - nx0) * rect.width, (ny - ny0) * rect.height) < 3) return;
      moved = true;
      if (mode === 'move') sel.items.forEach(function (s, i) { xformItem(s, before[i], 1, 0, 0, nx - nx0, ny - ny0); });
      else if (mode === 'resize') {
        var vx = (sx - ax) * rect.width, vy = (sy - ay) * rect.height, wx = (nx - ax) * rect.width, wy = (ny - ay) * rect.height;
        var k = Math.max(0.1, Math.min(8, (vx * wx + vy * wy) / Math.max(1, vx * vx + vy * vy)));
        sel.items.forEach(function (s, i) { xformItem(s, before[i], k, ax, ay, 0, 0); });
      }
      drawInk(c);
      if (mode === 'box') {
        var ctx = c.getContext('2d'), kk = cssK(c);
        ctx.save(); ctx.setLineDash([6 * kk, 4 * kk]); ctx.lineWidth = 1.5 * kk; ctx.strokeStyle = '#2563eb'; ctx.fillStyle = 'rgba(37, 99, 235, .08)';
        var rx = Math.min(nx0, nx) * W, ry = Math.min(ny0, ny) * H, rw = Math.abs(nx - nx0) * W, rh = Math.abs(ny - ny0) * H;
        ctx.fillRect(rx, ry, rw, rh); ctx.strokeRect(rx, ry, rw, rh); ctx.restore();
      }
    }
    function done() {
      window.removeEventListener('pointermove', mv); window.removeEventListener('pointerup', up); window.removeEventListener('pointercancel', up);
      inkDown = null;
    }
    function up(ev) {
      if (ev.pointerId !== e.pointerId) return;
      done(); suppressClick = Date.now() + 350;
      if (mode === 'box') {
        var x0 = Math.min(nx0, cur[0]), x1 = Math.max(nx0, cur[0]), y0 = Math.min(ny0, cur[1]), y1 = Math.max(ny0, cur[1]);
        var got = moved ? list.filter(function (s) { var q = itemBox(s, W, H); if (!q) return false; var cx = (q[0] + q[2]) / 2, cy = (q[1] + q[3]) / 2; return cx >= x0 && cx <= x1 && cy >= y0 && cy <= y1; }) : [];
        sel = got.length ? { c: c, key: key, items: got } : null;
        drawInk(c); if (!sel) placeSelBar();
        return;
      }
      if (moved && before) commitEdit(before);
      drawInk(c);
    }
    window.addEventListener('pointermove', mv, { passive: false });
    window.addEventListener('pointerup', up);
    window.addEventListener('pointercancel', up);
  }
  function redrawVisible() { pane.querySelectorAll('.tdy-book > .tdy-page canvas.tdy-ink').forEach(drawInk); }
  function pushUndo(u) { inkUndo.push(u); inkRedo = []; if (inkUndo.length > 200) inkUndo.shift(); }
  function r4(v) { return Math.round(v * 10000) / 10000; }
  function sealColor() { return pen.color === '#1b2e5a' || pen.color === '#111827' ? '#dc2626' : pen.color; }
  function addItem(c, item) {
    var key = c.dataset.key;
    (ink[key] = ink[key] || []).push(item); pushUndo({ key: key, type: 'add' }); drawInk(c); saveInk();
  }
  // 텍스트: 쪽 위 누른 자리에 글상자를 띄우고, Enter(줄바꿈은 Shift+Enter)나 바깥을 누르면 글씨로 남깁니다.
  var textEd = null;
  function closeTextEditor(commit) {
    if (!textEd) return;
    var t = textEd; textEd = null;
    var v = t.ta.value.replace(/\s+$/, '');
    t.ta.remove();
    if (commit && v) addItem(t.c, { t: 'text', s: v, x: t.x, y: t.y, f: t.f, c: t.color });
    else if (t.old) { drawInk(t.c); }
  }
  function openTextEditor(page, c, nx, ny) {
    closeTextEditor(true);
    var key = c.dataset.key, list = ink[key] || [], hi = hitItem(list, nx, ny, 0.004), old = null;
    var f = r4(0.025 * sizeMul(pen.size)), color = pen.color, x = r4(nx), y = r4(ny - f * 0.65);
    if (hi >= 0 && list[hi].t === 'text') {
      old = list[hi]; list.splice(hi, 1); pushUndo({ key: key, type: 'erase', removed: [{ i: hi, s: old }] }); saveInk(); drawInk(c);
      f = old.f; color = old.c; x = old.x; y = old.y;
    }
    var W = page.clientWidth, H = page.clientHeight;
    var ta = document.createElement('textarea');
    ta.className = 'tdy-textin'; ta.rows = 1; ta.value = old ? old.s : '';
    ta.style.left = (x * W) + 'px'; ta.style.top = (y * H) + 'px';
    ta.style.fontSize = Math.round(f * W) + 'px'; ta.style.color = color;
    ta.placeholder = '글씨 입력 · Enter';
    page.appendChild(ta);
    textEd = { ta: ta, c: c, x: x, y: y, f: f, color: color, old: old };
    function fit() { ta.style.height = 'auto'; ta.style.height = ta.scrollHeight + 'px'; ta.style.width = 'auto'; ta.style.width = Math.min(W - x * W - 8, Math.max(120, ta.scrollWidth + 12)) + 'px'; }
    ta.addEventListener('input', fit);
    ta.addEventListener('keydown', function (ev) {
      ev.stopPropagation();
      if (ev.key === 'Enter' && !ev.shiftKey && !ev.isComposing) { ev.preventDefault(); closeTextEditor(true); }
      else if (ev.key === 'Escape') { ev.preventDefault(); closeTextEditor(true); }
    });
    ta.addEventListener('blur', function () { setTimeout(function () { if (textEd && textEd.ta === ta) closeTextEditor(true); }, 0); });
    ta.addEventListener('pointerdown', function (ev) { ev.stopPropagation(); });
    fit();
    setTimeout(function () { ta.focus(); }, 0);
  }
  function undoInk() {
    var u = inkUndo.pop(); if (!u) { flash('되돌릴 손글씨가 없습니다.'); return; }
    var list = ink[u.key] = ink[u.key] || [];
    clearSel();
    if (u.type === 'edit') u.items.forEach(function (s, i) { setItem(s, u.before[i]); });
    else if (u.type === 'add') { u.items = list.splice(Math.max(0, list.length - (u.n || 1))); }
    else u.removed.slice().reverse().forEach(function (r) { list.splice(Math.min(r.i, list.length), 0, r.s); });
    inkRedo.push(u);
    saveInk(); redrawVisible();
  }
  function redoInk() {
    var u = inkRedo.pop(); if (!u) { flash('다시 실행할 것이 없습니다.'); return; }
    var list = ink[u.key] = ink[u.key] || [];
    clearSel();
    if (u.type === 'edit') u.items.forEach(function (s, i) { setItem(s, u.after[i]); });
    else if (u.type === 'add') { (u.items || []).forEach(function (x) { list.push(x); }); }
    else u.removed.forEach(function (r) { var i = list.indexOf(r.s); if (i >= 0) list.splice(i, 1); });
    inkUndo.push(u);
    saveInk(); redrawVisible();
  }
  function setPenOn(on) {
    pen.on = on;
    if (!on) { closeTextEditor(true); el('tdyStamps').hidden = true; clearSel(); }
    if (on && pen.tool === 'erase') { pen.tool = 'pen'; syncPenBar(); }
    pane.classList.toggle('tdy-pen-on', on);
    showPenBar();
  }
  function showPenBar() {
    var bar = el('tdyPenBar'), want = !(pen.on && prefs.toolsOpen);
    if (bar.hidden !== want) { bar.hidden = want; if (active) relayout(); }
    syncPenBar();
  }
  function syncPenBar() {
    var bar = el('tdyPenBar'); if (!bar) return;
    bar.querySelectorAll('[data-pen-tool]').forEach(function (b) { b.classList.toggle('on', b.dataset.penTool === pen.tool); });
    bar.querySelectorAll('[data-pen-color]').forEach(function (b) { b.classList.toggle('on', b.dataset.penColor === pen.color); });
    bar.querySelectorAll('[data-pen-size]').forEach(function (b) { b.classList.toggle('on', Number(b.dataset.penSize) === pen.size); });
    pane.classList.toggle('tdy-erasing', pen.tool === 'erase');
    pane.classList.toggle('tdy-texting', pen.tool === 'text');
    pane.classList.toggle('tdy-stamping', pen.tool === 'stamp');
    pane.classList.toggle('tdy-selecting', pen.tool === 'sel');
    var sb = bar.querySelector('[data-pen-tool="stamp"] b'); if (sb) sb.textContent = pen.stamp.length > 2 ? '🔖' : pen.stamp;
    var ss = el('tdyStamps'); if (ss) ss.querySelectorAll('[data-stamp]').forEach(function (b) { b.classList.toggle('on', b.dataset.stamp === pen.stamp); });
    var po = el('tdyPenOnlyBtn'); if (po) po.classList.toggle('on', !!prefs.penOnly);
    var ab = el('tdyAutoBtn'); if (ab) ab.classList.toggle('on', prefs.autoStamp !== false);
    var qk = pane.querySelector('.tdy-quick');
    if (qk) {
      qk.querySelector('[data-q="pen"]').classList.toggle('on', pen.on && pen.tool !== 'erase');
      qk.querySelector('[data-q="erase"]').classList.toggle('on', pen.on && pen.tool === 'erase');
      qk.querySelector('[data-q="more"]').classList.toggle('on', pen.on && !!prefs.toolsOpen);
      var dot = qk.querySelector('.tdy-qdot'); if (dot) dot.style.background = pen.color;
      var pb = qk.querySelector('[data-q="pen"] b'), cur = PEN_TOOLS.filter(function (t) { return t[0] === pen.tool; })[0];
      if (pb) pb.textContent = pen.on && cur && pen.tool !== 'erase' ? (pen.tool === 'stamp' ? (pen.stamp.length > 2 ? '🔖' : pen.stamp) : cur[1]) : '✒️';
      var ps = qk.querySelector('[data-q="pen"] span'); if (ps) ps.textContent = pen.on && cur && pen.tool !== 'erase' ? cur[2].replace('사각번호', '사각') : '펜';
    }
  }
  function selectTool(t, fromBar) {
    if (!pen.on) setPenOn(true);
    if (t !== 'text') closeTextEditor(true);
    if (t !== 'sel') clearSel();
    var again = pen.tool === t;
    pen.tool = t;
    var ss = el('tdyStamps');
    if (t === 'stamp') ss.hidden = fromBar ? (again ? !ss.hidden : false) : !ss.hidden ? true : false;
    else ss.hidden = true;
    prefs.penTool = t === 'erase' ? 'pen' : t; writeJson(PREF_KEY, prefs);
    syncPenBar();
  }
  function onPenBar(e) {
    var b = e.target.closest('button'); if (!b) return;
    e.stopPropagation();
    if (b.dataset.penTool) selectTool(b.dataset.penTool, true);
    if (b.dataset.penColor) { pen.color = b.dataset.penColor; if (pen.tool === 'erase') pen.tool = 'pen'; }
    if (b.dataset.penSize) pen.size = Number(b.dataset.penSize);
    if (b.dataset.penAct === 'undo') undoInk();
    if (b.dataset.penAct === 'redo') redoInk();
    if (b.dataset.penAct === 'auto') toggleAutoStamp();
    if (b.dataset.penAct === 'penonly') { prefs.penOnly = !prefs.penOnly; flash(prefs.penOnly ? '손가락으로는 넘기기·이동만 합니다. 글씨는 펜으로 쓰세요.' : '손가락으로도 글씨를 씁니다.'); }
    if (b.dataset.penAct === 'clear') {
      var keys = (curSingle ? [inkKey(state.side)] : [inkKey('L'), inkKey('R')]).filter(function (k) { return ink[k] && ink[k].length; });
      if (!keys.length) { flash('이 쪽에는 손글씨가 없습니다.'); return; }
      if (!confirm('지금 펼친 쪽의 손글씨를 모두 지울까요?')) return;
      keys.forEach(function (k) { pushUndo({ key: k, type: 'erase', removed: ink[k].map(function (s, i) { return { i: i, s: s }; }) }); ink[k] = []; });
      saveInk(); redrawVisible();
    }
    prefs.penTool = pen.tool === 'erase' ? 'pen' : pen.tool; prefs.penColor = pen.color; prefs.penSize = pen.size; writeJson(PREF_KEY, prefs);
    syncPenBar();
  }

  // ---------- 쪽 넘김 ----------
  function canAnimate() { return prefs.flip && !(window.matchMedia && matchMedia('(prefers-reduced-motion: reduce)').matches); }
  function go(change, dir) {
    if (busy) return;
    if (!dir || !canAnimate()) { change(); paint(); return; }
    startLeaf(change, dir).finish(true, 0);
  }
  // 종이 넘김: 한 장을 가는 세로 띠로 잘라 경첩처럼 이어 붙이고, 띠마다 조금씩 꺾어
  // 둥근 원통처럼 말리게 합니다. 말린 부분(접힌 곳)이 바깥에서 안쪽으로 굴러 가며 넘어가고,
  // 접힌 곳 바로 앞 아래 쪽에는 그림자가 지고, 말린 면은 빛을 받는 각도에 따라 밝기가 바뀝니다.
  var STRIPS = 24, CURL = 0.36;
  function blankPage() { var d = document.createElement('section'); d.className = 'tdy-page tdy-blank'; return d; }
  function startLeaf(change, dir) {
    var single = curSingle;
    var snap = JSON.stringify(state), oldTitle = lastTitle;
    var vis = single ? (state.side === 'R' ? pageR : pageL) : null;
    var oldL = cloneWithInk(pageL), oldR = cloneWithInk(pageR), oldVis = single ? cloneWithInk(vis) : null;
    change(); paint();
    if (!titleEl.classList.contains('warn')) titleEl.textContent = oldTitle;   // 다 넘어간 뒤에 제목을 바꿉니다
    var newVis = single ? cloneWithInk(state.side === 'R' ? pageR : pageL) : null;
    var newL = single ? null : cloneWithInk(pageL), newR = single ? null : cloneWithInk(pageR);
    busy = true;
    // 한 쪽 보기: 앞으로는 지금 쪽이 왼쪽으로 말려 넘어가고, 뒤로는 앞 쪽이 왼쪽에서 말려 돌아옵니다.
    var reverse = single && dir < 0;
    var hinge = single || dir > 0 ? 'fwd' : 'back';
    var W = (single ? (state.side === 'R' ? pageR : pageL) : pageL).offsetWidth;
    var H = pageL.offsetHeight || pageR.offsetHeight, sw = W / STRIPS;
    var extra = [];
    if (!single) {
      var hold = document.createElement('div'); hold.className = 'tdy-hold ' + (dir > 0 ? 'L' : 'R');
      hold.appendChild(dir > 0 ? oldL : oldR); extra.push(hold);
    } else if (reverse) {
      var hold1 = document.createElement('div'); hold1.className = 'tdy-hold one';
      hold1.appendChild(oldVis); extra.push(hold1);
    }
    var under = document.createElement('div'); under.className = 'tdy-under ' + (single ? 'one' : (dir > 0 ? 'R' : 'L'));
    var leaf = document.createElement('div'); leaf.className = 'tdy-curl ' + hinge + (single ? ' one' : '');
    var frontSrc = single ? (reverse ? newVis : oldVis) : (dir > 0 ? oldR : oldL);
    var backSrc = single ? blankPage() : (dir > 0 ? newL : newR);
    function piece(src, off, cls) {
      var f = document.createElement('div'); f.className = 'tdy-cface ' + cls;
      var win = document.createElement('div'); win.className = 'tdy-cwin';
      var pg = src.classList.contains('tdy-blank') ? blankPage() : cloneWithInk(src);
      pg.style.width = W + 'px'; pg.style.height = H + 'px'; pg.style.left = (-off) + 'px';
      win.appendChild(pg); f.appendChild(win);
      var sh = document.createElement('i'); sh.className = 'tdy-shade'; f.appendChild(sh);
      return { face: f, shade: sh };
    }
    var parent = leaf, strips = [], fwdHinge = hinge === 'fwd';
    for (var i = 0; i < STRIPS; i++) {
      var st = document.createElement('div'); st.className = 'tdy-strip';
      st.style.width = (sw + 0.8) + 'px';
      var pos = i === 0 ? '0px' : sw + 'px';
      if (fwdHinge) st.style.left = pos; else st.style.right = pos;
      var fOff = fwdHinge ? i * sw : (STRIPS - 1 - i) * sw;
      var bOff = fwdHinge ? (STRIPS - 1 - i) * sw : i * sw;
      var fp = piece(frontSrc, fOff, 'front'), bp = piece(backSrc, bOff, 'back');
      st.appendChild(fp.face); st.appendChild(bp.face);
      parent.appendChild(st); parent = st;
      strips.push({ el: st, fs: fp.shade, bs: bp.shade });
    }
    extra.forEach(function (x) { book.appendChild(x); });
    book.appendChild(under); book.appendChild(leaf);
    var prog = 0, raf = 0, sign = fwdHinge ? -1 : 1, r = CURL * W / Math.PI;
    function setRaw(q) {
      // q: 0(펼침) ~ 1(다 넘어감). 접힌 곳 f 가 바깥 끝(1)에서 경첩(−CURL)까지 움직입니다.
      var f = 1 - q * (1 + CURL), prev = 0;
      for (var i = 0; i < STRIPS; i++) {
        var u = (i + 0.5) / STRIPS;
        var t = Math.max(0, Math.min(1, (u - f) / CURL));
        var th = 180 * t, d = th - prev; prev = th;
        strips[i].el.style.transform = 'rotateY(' + (sign * d).toFixed(2) + 'deg)';
        var rad = th * Math.PI / 180, lit = Math.sin(rad);
        // 말린 곳 바깥쪽은 어둡게, 꼭대기는 살짝 밝게
        strips[i].fs.style.opacity = (t > 0 && t < 1 ? 0.06 + Math.pow(lit, 0.8) * 0.34 * (th < 90 ? 1 : 1.25) : 0).toFixed(3);
        strips[i].bs.style.opacity = (t > 0 ? (t < 1 ? 0.08 + lit * 0.3 : 0.1) : 0).toFixed(3);
      }
      // 접힌 곳 바로 앞(새로 드러나는 쪽)에 지는 그림자
      var x0 = Math.max(0, Math.min(1, f + r / W)) * 100, side = fwdHinge ? '90deg' : '270deg';
      var depth = Math.sin(Math.min(1, q * 1.15) * Math.PI) * 0.34;
      under.style.background = 'linear-gradient(' + side + ', rgba(0,0,0,0) ' + Math.max(0, x0 - 1).toFixed(1) + '%, rgba(40,26,6,' + depth.toFixed(3) + ') ' + x0.toFixed(1) + '%, rgba(40,26,6,0) ' + Math.min(100, x0 + 14).toFixed(1) + '%)';
    }
    function set(p) { prog = Math.max(0, Math.min(1, p)); setRaw(reverse ? 1 - prog : prog); }
    set(0);
    return {
      dir: dir, set: set,
      get: function () { return prog; },
      finish: function (commit, velocity) {
        cancelAnimationFrame(raf);
        var from = prog, to = commit ? 1 : 0, dist = Math.abs(to - from);
        var dur = Math.max(400, Math.min(1100, dist * 1100 / Math.max(1, Math.abs(velocity || 0) * 1.3)));
        var t0 = performance.now();
        function frame(now) {
          var t = Math.min(1, (now - t0) / dur);
          // 처음엔 천천히 들리고, 가운데서 빨라졌다가, 내려앉을 때 부드럽게 멈춥니다.
          var e = from === 0 && commit ? (1 - Math.cos(Math.PI * t)) / 2 : 1 - Math.pow(1 - t, 2.4);
          set(from + (to - from) * e);
          if (t < 1) { raf = requestAnimationFrame(frame); return; }
          extra.forEach(function (x) { x.remove(); }); under.remove(); leaf.remove();
          busy = false;
          if (!commit) { var st = JSON.parse(snap); Object.keys(st).forEach(function (k) { state[k] = st[k]; }); paint(); }
          else if (!titleEl.classList.contains('warn')) titleEl.textContent = lastTitle;
        }
        raf = requestAnimationFrame(frame);
      }
    };
  }
  var ORDER = { year: 0, month: 1, week: 2, day: 3, memo: 4 };
  function step(k, n) {
    if (state.view === 'year') { var y = dateOf(k); return keyOf(new Date(y.getFullYear() + n, 0, 1)); }
    if (state.view === 'month') { var d = dateOf(k); return keyOf(new Date(d.getFullYear(), d.getMonth() + n, 1)); }
    if (state.view === 'week') return addDays(mondayOf(k), 7 * n);
    return addDays(k, n);
  }
  function navChange(n) {
    if (narrow()) {
      if (n > 0 && state.side === 'L') return function () { state.side = 'R'; };
      if (n < 0 && state.side === 'R') return function () { state.side = 'L'; };
    }
    if (state.view === 'memo' && n < 0 && state.memoPage <= 1) return null;
    return function () {
      if (state.view === 'memo') state.memoPage = Math.max(1, state.memoPage + n); else state.date = step(state.date, n);
      state.side = n > 0 ? 'L' : 'R';
    };
  }
  function nav(n) {
    closeTextEditor(true);
    if (n === 0) { var t = todayKey(); return go(function () { state.date = t; state.side = 'L'; }, state.date < t ? 1 : -1); }
    var ch = navChange(n); if (ch) go(ch, n > 0 ? 1 : -1);
  }
  function openView(view, dateKey) {
    var dir = ORDER[view] === ORDER[state.view] ? (dateKey && dateKey < state.date ? -1 : 1) : (ORDER[view] > ORDER[state.view] ? 1 : -1);
    go(function () { state.view = view; if (dateKey) state.date = dateKey; state.side = 'L'; }, dir);
  }

  // ---------- 이벤트 ----------
  function onClick(e) {
    if (Date.now() < suppressClick) return;
    if (e.pointerType === 'touch' && Date.now() - lastPen < 1200 && e.target.closest('.tdy-book')) return;
    var t = e.target;
    var b;
    if ((b = t.closest('[data-nav]'))) return nav(Number(b.dataset.nav));
    if ((b = t.closest('[data-tab]'))) return openView(b.dataset.tab);
    if ((b = t.closest('[data-ev]'))) { e.stopPropagation(); if (window.ScheduleCalendar && ScheduleCalendar.editEvent) ScheduleCalendar.editEvent(b.dataset.ev); return; }
    if ((b = t.closest('[data-add-event]'))) { if (window.ScheduleCalendar && ScheduleCalendar.addOn) ScheduleCalendar.addOn(b.dataset.addEvent); return; }
    if ((b = t.closest('[data-del]'))) {
      var ul = b.closest('[data-list]'), arr = bucket(ul.dataset.list)[ul.dataset.key] || [];
      arr.splice(Number(b.dataset.del), 1); bucket(ul.dataset.list)[ul.dataset.key] = arr; saveStore(); paint(); return;
    }
    if (t.closest('input,textarea,label')) return;
    if ((b = t.closest('[data-goto-month]'))) {
      // 연간: 한 번 누르면 그 달 칸을 크게 펼쳐 쓰고, 두 번 누르면 월간으로 넘어갑니다.
      var mk = b.dataset.gotoMonth, now = Date.now();
      clearTimeout(dayTimer);
      if (yTap && yTap.mk === mk && now - yTap.t < 380) { yTap = null; return openView('month', mk + '-01'); }
      yTap = { mk: mk, t: now };
      if (zoom > 1.01) return;
      dayTimer = setTimeout(function () { yTap = null; zoomToEl(b); }, 350);
      return;
    }
    if ((b = t.closest('[data-goto-day]'))) {
      var k = b.dataset.gotoDay;
      clearTimeout(dayTimer);
      // 날짜 숫자·요일 머리를 누르면 하루 쪽으로, 칸의 빈 곳을 누르면 그 칸을 크게 펼쳐 씁니다.
      var toDay = t.closest('.tdy-mcell .n, .tdy-wday-h') || b.classList.contains('out');
      if (!toDay && zoom > 1.01) return;
      dayTimer = setTimeout(function () { if (toDay) openView('day', k); else zoomToEl(b); }, 230);
    }
  }
  var dayTimer = null, yTap = null;
  function onDbl(e) {
    var b = e.target.closest('.tdy-mcell[data-goto-day]');
    if (!b || e.target.closest('[data-ev]')) return;
    clearTimeout(dayTimer);
    if (window.ScheduleCalendar && ScheduleCalendar.addOn) ScheduleCalendar.addOn(b.dataset.gotoDay);
  }
  function onChange(e) {
    var t = e.target;
    if (t.matches('[data-check]')) {
      var ul = t.closest('[data-list]'), arr = bucket(ul.dataset.list)[ul.dataset.key] || [];
      var it = arr[Number(t.dataset.check)]; if (it) it.done = t.checked;
      saveStore(); t.closest('li').classList.toggle('done', t.checked);
    }
  }
  function onInput(e) {
    var t = e.target;
    if (t.matches('[data-store]')) { bucket(t.dataset.store)[t.dataset.key] = t.value; saveStore(); }
  }
  function onKeyInPane(e) {
    var t = e.target;
    if (t.matches('[data-add]') && e.key === 'Enter' && !e.isComposing) {
      e.preventDefault();
      var v = t.value.trim(); if (!v) return;
      var ul = t.closest('[data-list]'), b = bucket(ul.dataset.list);
      (b[ul.dataset.key] = b[ul.dataset.key] || []).push({ t: v, done: false });
      saveStore(); paint();
      var again = pane.querySelector('[data-list="' + ul.dataset.list + '"] [data-add]'); if (again) again.focus();
    }
  }
  // ---------- 단축키 (스마트 판서 보드와 같은 글자) ----------
  var KEYS = [
    ['쓰기', [['V', '선택 — 눌러 고르거나 끌어 감싸고, 옮기기 · 모서리로 크기'], ['Delete', '고른 것 지우기'], ['P', '펜'], ['H', '형광펜'], ['T', '텍스트'], ['1~6', '색 (빨 · 초 · 파 · 노 · 남 · 검)'], ['R · C · L', '사각형 · 원 · 직선'], ['꾹 멈춤', '손으로 그린 도형을 반듯하게'], ['Esc', '펜 끄기']]],
    ['스탬프', [['S · Q', '원형 · 사각 번호 스탬프'], ['SS · 0', '번호 1번부터 다시'], ['A', '밑줄·원 자동 번호 켜기/끄기'], ['I', '스탬프 모음 (⭐ · 참 잘했어요 …)']]],
    ['고치기', [['Z · Ctrl+Z', '되돌리기'], ['X · Ctrl+Y', '다시 실행'], ['E', '지우개'], ['Shift+E', '이 쪽 손글씨 모두 지우기']]],
    ['넘기기', [['Space · →', '다음 쪽'], ['←', '이전 쪽'], ['Home', '오늘'], ['Y · M · W · D · N', '연간 · 월간 · 주간 · 하루 · 메모']]],
    ['화면', [['Ctrl+1', '확대 (한 번 더 → 전체 보기)'], ['+ / -', '크게 / 작게'], ['O', '한 쪽 크게'], ['F', '창 크기'], ['?', '단축키 보기']]]
  ];
  function toggleKeys() {
    var box = el('tdyKeys');
    if (box) { box.remove(); return; }
    box = document.createElement('div'); box.id = 'tdyKeys'; box.className = 'tdy-keys';
    box.innerHTML = '<div class="tdy-keys-card"><h3>⌨️ 다이어리 단축키 <button type="button" aria-label="닫기">✕</button></h3><div class="tdy-keys-grid">' +
      KEYS.map(function (g) {
        return '<section><h4>' + g[0] + '</h4>' + g[1].map(function (k) { return '<p><kbd>' + k[0] + '</kbd><span>' + k[1] + '</span></p>'; }).join('') + '</section>';
      }).join('') + '</div><p class="tdy-keys-foot">스마트 판서 보드와 같은 글자입니다. 글상자에 쓰는 중에는 단축키가 동작하지 않습니다.</p></div>';
    box.addEventListener('click', function (e) { if (e.target === box || e.target.closest('h3 button')) box.remove(); });
    pane.appendChild(box);
  }
  var keyS = 0;
  var COLOR_BY_KEY = { '1': '#dc2626', '2': '#16a34a', '3': '#2563eb', '4': '#facc15', '5': '#1b2e5a', '6': '#111827' };
  document.addEventListener('keydown', function (e) {
    if (!active || pane.hidden) return;
    if (e.target.closest && e.target.closest('input,textarea,select,[contenteditable="true"]')) return;
    var overlay = el('calEditorOverlay'); if (overlay && !overlay.hidden) return;
    // 사용설명서 등 다른 창이 위에 떠 있으면 그 창이 키를 받습니다.
    var mods = document.querySelectorAll('.modal.show');
    for (var mi = 0; mi < mods.length; mi++) if (!mods[mi].contains(pane)) return;
    var k = e.key, low = k.length === 1 ? k.toLowerCase() : k, ctrl = e.ctrlKey || e.metaKey;
    function stop() { e.preventDefault(); e.stopPropagation(); }
    if (ctrl && !e.shiftKey && low === 'z') { stop(); undoInk(); return; }
    if (ctrl && (low === 'y' || (e.shiftKey && low === 'z'))) { stop(); redoInk(); return; }
    if (ctrl && k === '1') { stop(); animateZoom(zoom > 1.01 ? 1 : 2); return; }
    if (ctrl || e.altKey) return;
    if (k === 'ArrowRight' || k === 'PageDown' || k === ' ') { stop(); nav(1); return; }
    if (k === 'ArrowLeft' || k === 'PageUp') { stop(); nav(-1); return; }
    if (k === 'Home') { stop(); nav(0); return; }
    if (sel && (k === 'Delete' || k === 'Backspace')) { stop(); deleteSel(); return; }
    if (k === 'Escape' && sel) { stop(); clearSel(); return; }
    if (k === 'Escape') { if (el('tdyKeys')) { stop(); el('tdyKeys').remove(); return; } if (pen.on) { stop(); setPenOn(false); } return; }
    if (k === '?' || k === 'F1') { stop(); toggleKeys(); return; }
    if (COLOR_BY_KEY[k]) { stop(); if (!pen.on) setPenOn(true); pen.color = COLOR_BY_KEY[k]; if (pen.tool === 'erase') pen.tool = 'pen'; prefs.penColor = pen.color; writeJson(PREF_KEY, prefs); syncPenBar(); return; }
    if (e.shiftKey && low === 'e') { stop(); if (!pen.on) setPenOn(true); var cb = pane.querySelector('[data-pen-act="clear"]'); if (cb) cb.click(); return; }
    if (low === 's' && !e.shiftKey) {
      stop();
      // S 를 빠르게 두 번 → 번호를 1번부터 다시 (스마트 판서 보드와 같음)
      if (Date.now() - (keyS || 0) < 450) { keyS = 0; resetNums(); return; }
      keyS = Date.now(); selectTool('num'); return;
    }
    if (low === 'a' && !e.shiftKey) { stop(); toggleAutoStamp(); return; }
    var tools = { v: 'sel', p: 'pen', h: 'hl', t: 'text', q: 'sq', i: 'stamp', e: 'erase', l: 'line', r: 'rect', c: 'ellipse' };
    if (tools[low] && !e.shiftKey) { stop(); selectTool(tools[low]); return; }
    if (low === 'z') { stop(); undoInk(); return; }
    if (low === 'x') { stop(); redoInk(); return; }
    if (k === '+' || k === '=') { stop(); pane.querySelector('[data-zoom="+"]').click(); return; }
    if (k === '-' || k === '_') { stop(); pane.querySelector('[data-zoom="-"]').click(); return; }
    if (k === '0') { stop(); resetNums(); return; }
    if (low === 'o') { stop(); pane.querySelector('[data-zoom="one"]').click(); return; }
    if (low === 'f') { var fb = el('calFullscreenToggleBtn'); if (fb) { stop(); fb.click(); } return; }
    var views = { y: 'year', m: 'month', w: 'week', d: 'day', n: 'memo' };
    if (views[low]) { stop(); if (state.view !== views[low]) openView(views[low]); }
  }, true);

  // ---------- 일정관리 창과 연결 ----------
  var OTHER = ['calLayout', 'calWeekPane', 'calTodayPane'];
  function hideOthers() {
    var modal = el('calendarModal'); if (modal) modal.classList.add('tdy-on');
    OTHER.forEach(function (id) { var n = el(id); if (n) n.hidden = true; });
    var tb = document.querySelector('#calendarModal .cal-toolbar'); if (tb) tb.hidden = true;
    var hint = document.querySelector('#calendarModal .cal-gesture-hint'); if (hint) hint.hidden = true;
  }
  function show() {
    active = true; pane.hidden = false; hideOthers();
    document.querySelectorAll('#calendarModal [data-cal-view]').forEach(function (b) { b.classList.remove('active'); b.setAttribute('aria-selected', 'false'); });
    var tab = el('calDiaryTab'); tab.classList.add('active'); tab.setAttribute('aria-selected', 'true');
    paint();
    if (window.TongCalRail) TongCalRail.sync();
    dockTabs(); setTimeout(dockTabs, 0); setTimeout(dockTabs, 300);
    floatWidget(true);
  }
  function hide() {
    active = false; pane.hidden = true;
    var modal = el('calendarModal'); if (modal) modal.classList.remove('tdy-on');
    var tab = el('calDiaryTab'); tab.classList.remove('active'); tab.setAttribute('aria-selected', 'false');
    if (window.TongCalRail) setTimeout(TongCalRail.sync, 0);
    var tb = document.querySelector('#calendarModal .cal-toolbar'); if (tb) tb.hidden = false;
    var hint = document.querySelector('#calendarModal .cal-gesture-hint'); if (hint) hint.hidden = false;
    dockTabs(); floatWidget(false);
  }
  // 다이어리 화면에서는 오른쪽 아래 '오늘' 위젯을 숨깁니다.
  var widgetHooked = false;
  function floatWidget() {
    var modal = el('calendarModal');
    function place() { document.body.classList.toggle('tdy-hide-widget', !!(active && !pane.hidden && modal && modal.classList.contains('show'))); }
    if (!widgetHooked && modal && window.MutationObserver) {
      widgetHooked = true;
      new MutationObserver(place).observe(modal, { attributes: true, attributeFilter: ['class'] });
    }
    place();
  }
  // 일정 입력 창: 태블릿 키보드가 올라오면 보이는 높이에 맞추고, 제목 줄을 끌어 옮길 수 있게 합니다.
  function fitEditor() {
    var ov = document.getElementById('calEditorOverlay');
    if (!ov || ov.dataset.tdyFit) return;
    ov.dataset.tdyFit = '1';
    var card = ov.querySelector('.cal-editor-card'), head = ov.querySelector('.cal-editor-head');
    var vv = window.visualViewport;
    function size() {
      if (ov.hidden) return;
      var h = vv ? vv.height : window.innerHeight;
      ov.style.setProperty('--tdy-vvh', Math.round(h) + 'px');
      // 키보드 때문에 화면이 밀려 올라간 만큼 창도 따라 내려 보이는 곳에 둡니다.
      ov.style.paddingTop = (14 + (vv ? Math.max(0, vv.offsetTop) : 0)) + 'px';
    }
    if (vv) { vv.addEventListener('resize', size); vv.addEventListener('scroll', size); }
    window.addEventListener('resize', size);
    card.addEventListener('focusin', function (e) {
      size();
      setTimeout(function () { if (e.target.scrollIntoView) e.target.scrollIntoView({ block: 'nearest' }); }, 320);
    });
    new MutationObserver(function () {
      if (!ov.hidden) { ov.style.setProperty('--tdy-dx', '0px'); ov.style.setProperty('--tdy-dy', '0px'); size(); }
    }).observe(ov, { attributes: true, attributeFilter: ['hidden'] });
    var drag = null;
    head.addEventListener('pointerdown', function (e) {
      if (e.target.closest('button')) return;
      drag = { id: e.pointerId, x: e.clientX, y: e.clientY,
        dx: parseFloat(ov.style.getPropertyValue('--tdy-dx')) || 0, dy: parseFloat(ov.style.getPropertyValue('--tdy-dy')) || 0 };
      try { head.setPointerCapture(e.pointerId); } catch (x) {}
      head.style.cursor = 'grabbing';
    });
    head.addEventListener('pointermove', function (e) {
      if (!drag || e.pointerId !== drag.id) return;
      var r = card.getBoundingClientRect(), W = window.innerWidth, H = vv ? vv.height : window.innerHeight;
      var nx = drag.dx + e.clientX - drag.x, ny = drag.dy + e.clientY - drag.y;
      // 제목 줄이 화면 밖으로 나가지 않게 막습니다.
      var baseL = r.left - (parseFloat(ov.style.getPropertyValue('--tdy-dx')) || 0), baseT = r.top - (parseFloat(ov.style.getPropertyValue('--tdy-dy')) || 0);
      nx = Math.max(-baseL + 4 - r.width + 120, Math.min(W - baseL - 120, nx));
      ny = Math.max(-baseT + 4, Math.min(H - baseT - 56, ny));
      ov.style.setProperty('--tdy-dx', nx + 'px'); ov.style.setProperty('--tdy-dy', ny + 'px');
    });
    function end() { drag = null; head.style.cursor = ''; }
    head.addEventListener('pointerup', end); head.addEventListener('pointercancel', end);
  }
  function init() {
    try { fitEditor(); } catch (x) {}
    pane = el('calDiaryPane'); var tab = el('calDiaryTab');
    if (!pane || !tab) return;
    skeleton();
    tab.addEventListener('click', show);
    document.querySelectorAll('#calendarModal [data-cal-view]').forEach(function (b) {
      b.addEventListener('click', function () { if (active) { hide(); if (window.ScheduleCalendar) ScheduleCalendar.render(); } }, true);
    });
    window.addEventListener('resize', function () { if (active) paint(); });
    // 기본은 홈 화면으로 시작합니다. 다이어리의 [첫 화면]을 직접 켠 경우에만 다이어리를 먼저 엽니다.
    // (예전 설정 startDiary 는 기본값이 '켜짐'이라 모두에게 다이어리가 먼저 떴으므로 읽지 않습니다)
    // (다른 창이 떠 있거나, 바로가기 주소로 들어왔으면 열지 않습니다)
    if (prefs.startDiaryOn === true && !location.hash && !/[?&](open|tool|page|mode|guide)=/.test(location.search)) {
      var tries = 0;
      (function tryOpen() {
        if (document.querySelector('.modal.show')) return;
        if (!window.ScheduleCalendar || !ScheduleCalendar.open) { if (++tries < 20) setTimeout(tryOpen, 150); return; }
        ScheduleCalendar.open();
      })();
    }
  }
  window.TongDiary = {
    refresh: function () { if (!active || !pane) return; hideOthers(); if (!busy && !inkDown && !(document.activeElement && pane.contains(document.activeElement) && document.activeElement.matches('textarea,input'))) paint(); },
    show: function (view, dateKey) { if (view) state.view = view; if (dateKey) state.date = dateKey; show(); },
    // 백업 복원 뒤 다시 읽기
    reload: function () { store = readJson(STORE_KEY, {}); ink = readJson(INK_KEY, {}); inkUndo = []; inkRedo = []; if (active) paint(); },
    data: function () { return { store: readJson(STORE_KEY, {}), ink: readJson(INK_KEY, {}) }; }
  };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();

// ===================================================================
// 일정관리 오른쪽 메뉴 (위쪽 머리줄·보기 단추를 오른쪽 세로 메뉴로 옮겨 위아래 공간을 넓힙니다)
// 기존 단추는 그대로 두고 숨긴 뒤, 오른쪽 메뉴가 그 단추를 대신 눌러 줍니다.
// ===================================================================
(function () {
  'use strict';
  var ITEMS = [
    { icon: '✕', label: '닫기', sel: '#calendarModal .calendar-head .close-btn', cls: 'close' },
    { sep: '일정' },
    { icon: '＋', label: '일정 추가', sel: '#calAddBtn', cls: 'primary' },
    { icon: '🏫', label: 'NEIS 학사', sel: '#calNeisSyncBtn' },
    { icon: '↶', label: 'NEIS 되돌리기', fn: 'TongNeisUndo', neisUndo: true },
    { icon: 'G', label: '구글 동기화', sel: '#calGoogleBtn', cls: 'g', panel: 'calGooglePanel' },
    { icon: '⇄', label: '가져오기 내보내기', sel: '#calTransferBtn', panel: 'calTransferPanel' },
    { sep: '' },
    { icon: '⛶', label: '창 크기', sel: '#calFullscreenToggleBtn' },
    { icon: '❓', label: '사용법', sel: '#calHelpBtn' }
  ];
  var rail = null;
  function q(s) { return document.querySelector(s); }
  function build() {
    var content = q('#calendarModal .calendar-content');
    if (!content || rail) return;
    content.classList.add('cal-railed');
    rail = document.createElement('nav');
    rail.className = 'cal-rail';
    rail.setAttribute('aria-label', '일정관리 메뉴');
    rail.innerHTML = '<div class="cal-rail-title">📅<span>일정관리</span></div>' + ITEMS.map(function (it, i) {
      if (it.sep != null) return '<div class="cal-rail-sep">' + it.sep + '</div>';
      return '<button type="button" class="cal-rail-btn ' + (it.cls || '') + '" data-rail="' + i + '" title="' + it.label + '">' +
        '<b>' + it.icon + '</b><span>' + it.label + '</span></button>';
    }).join('');
    content.appendChild(rail);
    rail.addEventListener('click', function (e) {
      var b = e.target.closest('[data-rail]'); if (!b) return;
      var it = ITEMS[Number(b.dataset.rail)];
      if (it.panel) {
        // 다른 서랍은 닫고, 이 서랍을 오른쪽에 엽니다.
        ['calGooglePanel', 'calTransferPanel'].forEach(function (id) { var p = document.getElementById(id); if (p && id !== it.panel) p.open = false; });
      }
      if (it.fn) {
        if (it.neisUndo && !confirm('마지막 NEIS 학사일정 가져오기를 되돌릴까요?\n(그때 새로 넣은 일정은 지우고, 그때 지운 일정은 되살립니다)')) return;
        if (typeof window[it.fn] === 'function') window[it.fn]();
        setTimeout(sync, 0); return;
      }
      var target = it.view ? q('#calendarModal [data-cal-view="' + it.view + '"]') : q(it.sel);
      if (target) target.click();
      if (it.sel === '#calNeisSyncBtn') setTimeout(sync, 2500);
      setTimeout(sync, 0);
    });
    var tabs = q('#calendarModal .cal-view-tabs');
    if (tabs && window.MutationObserver) new MutationObserver(sync).observe(tabs, { subtree: true, attributes: true, attributeFilter: ['class'] });
    ['calGooglePanel', 'calTransferPanel'].forEach(function (id) {
      var p = document.getElementById(id); if (p) p.addEventListener('toggle', sync);
    });
    // 서랍 바깥(달력)을 누르면 서랍을 닫습니다.
    content.addEventListener('pointerdown', function (e) {
      if (e.target.closest('.cal-rail, #calGooglePanel, #calTransferPanel, .cal-editor-overlay')) return;
      ['calGooglePanel', 'calTransferPanel'].forEach(function (id) { var p = document.getElementById(id); if (p && p.open) p.open = false; });
    });
    sync();
  }
  function sync() {
    if (!rail) return;
    rail.querySelectorAll('[data-rail]').forEach(function (b) {
      var it = ITEMS[Number(b.dataset.rail)], on = false;
      var dOn = !!(q('#calDiaryTab') && q('#calDiaryTab').classList.contains('active'));
      if (it.view) { var t = q('#calendarModal [data-cal-view="' + it.view + '"]'); on = !dOn && !!(t && t.classList.contains('active')); }
      else if (it.diary) { var d = q('#calDiaryTab'); on = !!(d && d.classList.contains('active')); }
      else if (it.panel) { var p = document.getElementById(it.panel); on = !!(p && p.open); }
      if (it.neisUndo) { var has = false; try { has = !!localStorage.getItem('tongNeisLastSync_v1'); } catch (e) {} b.hidden = !has; }
      b.classList.toggle('on', on);
    });
  }
  window.TongCalRail = { sync: sync };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', build); else build();
})();
