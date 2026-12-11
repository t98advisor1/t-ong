// Google 캘린더 NEIS 학사일정 묶음 기능 검사 (브라우저 없이 Node 로 실행)
//   node tools/test-google-neis-groups.js
// app.js 의 GoogleCalendarSync 모듈만 떼어 가짜 Google Calendar API 와 함께 돌립니다.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const source = fs.readFileSync(path.join(__dirname, '..', 'app.js'), 'utf8');
const startMark = 'var GoogleCalendarSync = (function () {';
const start = source.indexOf(startMark);
const end = source.indexOf('\n})();', start);
if (start < 0 || end < 0) throw new Error('GoogleCalendarSync 모듈을 찾지 못했습니다.');
const moduleCode = source.slice(start, end + 6);

function assert(condition, message) { if (!condition) throw new Error(message); }

function makeEnv(opts) {
  const store = new Map(Object.entries(opts.storage || {}));
  const localStorage = {
    getItem: k => (store.has(k) ? store.get(k) : null),
    setItem: (k, v) => store.set(k, String(v)),
    removeItem: k => store.delete(k)
  };
  const elements = {};
  const document = {
    getElementById(id) {
      if (!elements[id]) elements[id] = { id, disabled: false, hidden: false, textContent: '', innerHTML: '', value: '', checked: false, dataset: {}, open: false, listeners: {}, addEventListener(type, fn) { this.listeners[type] = fn; } };
      return elements[id];
    },
    querySelector: () => null,
    addEventListener() {},
    visibilityState: 'hidden',
    head: { appendChild() {} }
  };
  // 가짜 Google Calendar (기본 캘린더)
  // 일정마다 _cal(들어 있는 캘린더)을 둡니다. 'primary' 가 기본 캘린더, 나머지는 앱이 만든 캘린더입니다.
  const server = { events: new Map(), calendars: new Map(), seq: 0, calls: [], limitEvery: opts.limitEvery || 0, deleteCount: 0, calendarListStatus: opts.calendarListStatus || 403 };
  (opts.remote || []).forEach(ev => server.events.set(ev.id, Object.assign({ status: 'confirmed', _cal: 'primary', updated: new Date(Date.UTC(2026, 10, 1)).toISOString() }, ev)));
  (opts.calendars || []).forEach(c => server.calendars.set(c.id, c));
  function stamp() { server.seq++; return new Date(Date.UTC(2026, 11, 1) + server.seq * 1000).toISOString(); }
  function json(status, body) { return { status, ok: status >= 200 && status < 300, json: async () => body }; }
  async function fetch(url, options) {
    options = options || {};
    const method = options.method || 'GET';
    const u = new URL(url);
    server.calls.push({ method, path: u.pathname, search: u.search });
    if (u.hostname === 'openidconnect.googleapis.com') return json(200, { sub: 'acct-1', email: 'teacher@example.com' });
    if (u.pathname.endsWith('/users/me/calendarList')) {
      if (server.calendarListStatus !== 200) return json(server.calendarListStatus, { error: { message: 'Request had insufficient authentication scopes.' } });
      return json(200, { items: [...server.calendars.values()] });
    }
    if (/\/calendars$/.test(u.pathname) && method === 'POST') {
      const body = JSON.parse(options.body);
      const cal = Object.assign({ id: 'cal' + (++server.seq) + '@group.calendar.google.com' }, body);
      server.calendars.set(cal.id, cal);
      return json(200, cal);
    }
    const cm = u.pathname.match(/\/calendars\/([^/]+)$/);
    if (cm) {
      const calId = decodeURIComponent(cm[1]);
      if (!server.calendars.has(calId)) return json(404, { error: { message: 'Not Found' } });
      if (method === 'DELETE') { server.calendars.delete(calId); [...server.events.values()].filter(ev => ev._cal === calId).forEach(ev => server.events.delete(ev.id)); return { status: 204, ok: true, json: async () => null }; }
      return json(200, server.calendars.get(calId));
    }
    const m = u.pathname.match(/\/calendars\/([^/]+)\/events(?:\/([^/]+))?$/);
    if (!m) return json(404, { error: { message: 'not found' } });
    const calId = decodeURIComponent(m[1]);
    if (calId !== 'primary' && !server.calendars.has(calId)) return json(404, { error: { message: 'Not Found' } });
    const eventId = m[2] && decodeURIComponent(m[2]);
    if (method === 'GET') {
      const filter = u.searchParams.get('privateExtendedProperty');
      const syncToken = u.searchParams.get('syncToken');
      const showDeleted = u.searchParams.get('showDeleted') === 'true';
      let items = [...server.events.values()].filter(ev => ev._cal === calId);
      if (syncToken) items = items.filter(ev => ev.updated > syncToken);
      if (!showDeleted && !syncToken) items = items.filter(ev => ev.status !== 'cancelled');
      const maxResults = Number(u.searchParams.get('maxResults') || 0);
      if (filter) {
        const [k, v] = filter.split('=');
        items = items.filter(ev => ev.status !== 'cancelled' && ((ev.extendedProperties || {}).private || {})[k] === v);
      }
      if (maxResults === 1) items = items.filter(ev => ev.status !== 'cancelled').slice(0, 1);
      return json(200, { items: JSON.parse(JSON.stringify(items)), nextSyncToken: new Date(Date.UTC(2026, 11, 1) + server.seq * 1000).toISOString() });
    }
    if (method === 'POST') {
      const body = JSON.parse(options.body);
      const ev = Object.assign({ id: 'g' + (++server.seq), status: 'confirmed', _cal: calId, updated: stamp() }, body);
      server.events.set(ev.id, ev);
      return json(200, ev);
    }
    const existing = server.events.get(eventId);
    if (!existing || existing.status === 'cancelled' || existing._cal !== calId) return json(404, { error: { message: 'Not Found' } });
    if (method === 'PATCH') {
      const body = JSON.parse(options.body);
      Object.assign(existing, body, { updated: stamp() });
      return json(200, existing);
    }
    if (method === 'DELETE') {
      server.deleteCount++;
      if (server.limitEvery && server.deleteCount % server.limitEvery === 0) return json(403, { error: { message: 'Rate Limit Exceeded' } });
      existing.status = 'cancelled'; existing.updated = stamp();
      return { status: 204, ok: true, json: async () => null };
    }
    return json(400, {});
  }
  let calendar = JSON.parse(JSON.stringify(opts.local || []));
  const toasts = [];
  const confirms = [];
  const context = {
    console, URL, Promise, Date, JSON, Math, Object, Array, String, Number, encodeURIComponent, decodeURIComponent, setTimeout, clearTimeout, setInterval, clearInterval,
    localStorage, document, fetch,
    location: { search: '' },
    window: {},
    escapeHtml: s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])),
    showToast: (msg, kind) => toasts.push({ msg, kind }),
    confirm: msg => { confirms.push(msg); return true; },
    openModal() {},
    ScheduleCalendar: { getData: () => calendar.slice(), setData: v => { calendar = v.slice(); } },
    // 가짜 Google 로그인: 요청한 권한을 모두 허락합니다. opts.denyScope 에 적은 권한은 허락하지 않습니다.
    google: { accounts: { oauth2: { initTokenClient: o => ({ requestAccessToken(req) { context.lastTokenRequest = { scope: o.scope, req }; setTimeout(() => o.callback({ access_token: 't', expires_in: 3600, scope: o.scope.split(' ').filter(x => x !== opts.denyScope).join(' ') }), 0); } }), revoke() {} } } },
    Intl
  };
  context.window.google = context.google;
  vm.createContext(context);
  vm.runInContext(moduleCode + '\nthis.GoogleCalendarSync = GoogleCalendarSync;', context);
  return { ctx: context, gcs: context.GoogleCalendarSync, server, store, elements, toasts, confirms, getLocal: () => calendar };
}

const baseStorage = (links, extra) => Object.assign({
  tongGoogleCalendarConfig_v1: JSON.stringify({ clientId: '1-test.apps.googleusercontent.com', activeAccountId: 'acct-1', autoSync: false }),
  tongGoogleCalendarSync_v1: JSON.stringify({ 'acct-1': { accountId: 'acct-1', email: 'teacher@example.com', calendarId: 'primary', calendarName: 'Google 기본 캘린더', syncMode: 'primary-v1', syncToken: '2026-11-15T00:00:00.000Z', links: links || {}, pendingDeletes: [], lastSyncAt: 1 } }),
  tongNeisSchool_v1: JSON.stringify({ atptCode: 'J10', schoolCode: '7531000', schoolName: '신천고등학교' })
}, extra || {});

function legacyRemote(id, localId, school, title, date) {
  return { id, summary: title, start: { date }, end: { date }, description: '', extendedProperties: { private: { tongLocalId: localId, tongProperty: '학사', tongTarget: '전체' } }, _school: school };
}

async function connect(env) {
  env.gcs.init();
  env.gcs.connect(false, false);
  for (let i = 0; i < 200 && !env.gcs.validToken(); i++) await new Promise(r => setTimeout(r, 5));
  // finishConnection 이 끝날 때까지 기다립니다.
  for (let i = 0; i < 400; i++) { await new Promise(r => setTimeout(r, 5)); if (!env.elements.googleCalSyncBtn.disabled && env.elements.googleCalSyncBtn.textContent !== '동기화 중…') break; }
}
async function idle(env) { for (let i = 0; i < 600; i++) { await new Promise(r => setTimeout(r, 5)); if (env.elements.googleCalSyncBtn.textContent !== '동기화 중…') return; } throw new Error('동기화가 끝나지 않음'); }

(async () => {
  // ── 상황: 학교 세 곳을 차례로 불러와 Google 에 학교 표시 없는 일정이 쌓였고, T-ong 달력에는 지금 학교(신천고)만 남아 있음
  const remote = [
    legacyRemote('a1', 'neis-20260302-aaaaa', 'A', '입학식', '2026-03-02'),
    legacyRemote('a2', 'neis-20260715-aaaab', 'A', '방학식', '2026-07-15'),
    legacyRemote('b1', 'neis-20260302-bbbba', 'B', '입학식', '2026-03-02'),
    legacyRemote('b2', 'neis-20261020-bbbbb', 'B', '지필평가', '2026-10-20'),
    legacyRemote('c1', 'neis-20260303-cccca', 'C', '개학식', '2026-03-03'),
    { id: 'mine', summary: '교직원 회의', start: { date: '2026-12-15' }, end: { date: '2026-12-16' }, extendedProperties: { private: { tongLocalId: 'my-1', tongProperty: '회의' } } },
    { id: 'plain', summary: 'Google에서 만든 학사 메모', start: { date: '2026-12-20' }, end: { date: '2026-12-21' } }
  ];
  const local = [
    { id: 'neis-20260303-cccca', neisSchool: 'J10:7531000', title: '개학식', start: '2026-03-03', end: '2026-03-03', property: '학사', target: '전체', memo: '신천고등학교 NEIS 학사일정 (해당없음)', createdAt: 1, updatedAt: 1 },
    { id: 'my-1', title: '교직원 회의', start: '2026-12-15', end: '2026-12-15', property: '회의', target: '전체', memo: '', createdAt: 1, updatedAt: 1 }
  ];
  const links = {
    'neis-20260303-cccca': { googleId: 'c1', lastLocalUpdated: 1, lastGoogleUpdated: '2026-11-01T00:00:00.000Z' },
    'my-1': { googleId: 'mine', lastLocalUpdated: 1, lastGoogleUpdated: '2026-11-01T00:00:00.000Z' },
    // 백업 복원 등으로 T-ong 에서 빠졌는데 연결만 남은 NEIS 일정
    'neis-20260715-aaaab': { googleId: 'a2', lastLocalUpdated: 1, lastGoogleUpdated: '2026-11-01T00:00:00.000Z' }
  };
  const env = makeEnv({ remote, local, storage: baseStorage(links) });
  await connect(env);
  await idle(env);

  // 1) 연결 후 첫 동기화: 지금 학교 일정에 학교 표시가 붙고, 연결만 남은 다른 학교 일정은 지워짐
  const c1 = env.server.events.get('c1');
  const p = c1.extendedProperties.private;
  assert(p.tongSource === 'neis' && p.tongNeisSchool === 'J10:7531000' && p.tongNeisSchoolName === '신천고등학교', '지금 학교 일정에 학교 표시가 붙지 않음: ' + JSON.stringify(p));
  assert(c1.description === 'T-ong · 신천고등학교 NEIS 학사일정', '설명 문구 오류: ' + c1.description);
  assert(env.server.events.get('a2').status === 'cancelled', '연결만 남은 NEIS 일정이 지워지지 않음');
  assert(env.server.events.get('mine').extendedProperties.private.tongSource === undefined, 'NEIS 가 아닌 일정에 표시가 붙음');
  const writesFirst = env.server.calls.filter(c => c.method !== 'GET');
  assert(!writesFirst.some(c => c.path.endsWith('/mine')), 'NEIS 가 아닌 일정을 건드림');
  // 학교 표시를 붙인 뒤 다시 동기화해도 또 PATCH 하지 않음
  const before = env.server.calls.length;
  await env.gcs.syncNow(true); await idle(env);
  assert(!env.server.calls.slice(before).some(c => c.method === 'PATCH'), '표시를 붙인 뒤에도 계속 PATCH 함');

  // 2) 학교별 묶음 찾기
  await env.gcs.scanNeisGroups(); await idle(env);
  const html = env.elements.googleNeisGroupList.innerHTML;
  assert(html.includes('신천고등학교') && html.includes('지금 학교'), '지금 학교 묶음이 보이지 않음: ' + html);
  assert(html.includes('학교 이름을 알 수 없는 예전 NEIS 일정'), '예전 일정 묶음이 보이지 않음');
  assert(!html.includes('교직원 회의') && !html.includes('Google에서 만든'), 'NEIS 가 아닌 일정이 묶음에 들어감');
  assert(/Google 일정 3건/.test(html), '예전 일정 건수 오류(3건이어야 함): ' + html);

  // 3) 예전 일정 묶음 지우기 (버튼 클릭) — 중간에 요청 한도(403)가 나도 다시 시도해 모두 지움
  env.server.limitEvery = 2;
  const list = env.elements.googleNeisGroupList;
  const unknownIndex = html.split('data-neis-group="').slice(1).map(s => s.split('"')[0]).find(i => i !== 'others' && !html.split('<div class="google-neis-group">')[Number(i) + 1].includes('지금 학교'));
  list.listeners.click({ target: { closest: () => ({ disabled: false, getAttribute: () => unknownIndex }) } });
  await idle(env); await new Promise(r => setTimeout(r, 3000)); await idle(env);
  ['a1', 'b1', 'b2'].forEach(id => assert(env.server.events.get(id).status === 'cancelled', id + ' 가 지워지지 않음'));
  assert(env.server.events.get('c1').status !== 'cancelled', '지금 학교 일정까지 지워짐');
  assert(env.server.events.get('mine').status !== 'cancelled', '다른 일정이 지워짐');
  assert(env.getLocal().some(x => x.id === 'neis-20260303-cccca'), 'T-ong 의 지금 학교 일정이 사라짐');
  assert(env.store.get('tongNeisAcademicHold_v1') === undefined, '지금 학교가 아닌데 자동 조회를 멈춤');
  assert(env.toasts.some(t => /3건을 Google 캘린더에서 지웠습니다/.test(t.msg)), '완료 안내 오류: ' + JSON.stringify(env.toasts.slice(-3)));

  // 4) 지금 학교 묶음 지우기 → T-ong 달력에서도 지우고 자동 재등록을 멈춤
  env.server.limitEvery = 0;
  await env.gcs.scanNeisGroups(); await idle(env);
  assert(/Google 일정 1건/.test(env.elements.googleNeisGroupList.innerHTML), '남은 묶음 오류');
  list.listeners.click({ target: { closest: () => ({ disabled: false, getAttribute: () => '0' }) } });
  await idle(env); await new Promise(r => setTimeout(r, 200)); await idle(env);
  assert(env.server.events.get('c1').status === 'cancelled', '지금 학교 일정이 Google 에서 지워지지 않음');
  assert(!env.getLocal().some(x => /^neis-/.test(x.id)), 'T-ong 달력에 NEIS 일정이 남음');
  assert(env.getLocal().some(x => x.id === 'my-1'), '내 일정이 T-ong 에서 사라짐');
  assert(JSON.parse(env.store.get('tongNeisAcademicHold_v1')) === 'J10:7531000', '자동 재등록 멈춤 표시가 없음');
  assert(/지금 선택한 학교/.test(env.confirms[env.confirms.length - 1]), '지금 학교 확인 문구 누락');
  await env.gcs.syncNow(true); await idle(env);
  assert(env.server.events.get('mine').status !== 'cancelled', '동기화 후 다른 일정이 지워짐');
  assert(env.getLocal().length === 1, '동기화 후 지운 일정이 되살아남: ' + JSON.stringify(env.getLocal()));

  // 5) 새로 올리는 NEIS 일정은 처음부터 학교 표시가 붙고, Google 에서 가져와도 학교 정보가 유지됨
  const env2 = makeEnv({ remote: [], local: [{ id: 'neis-20261224-zzzzz', neisSchool: 'J10:7531000', neisSchoolName: '신천고등학교', title: '방학식', start: '2026-12-24', end: '2026-12-24', property: '학사', target: '전체', memo: '신천고등학교 NEIS 학사일정 (해당없음)', createdAt: 1, updatedAt: 5 }], storage: baseStorage({}) });
  await connect(env2); await idle(env2);
  const created = [...env2.server.events.values()][0];
  assert(created && created.extendedProperties.private.tongNeisSchool === 'J10:7531000', '새 NEIS 일정에 학교 표시 없음');
  const savedLinks = JSON.parse(env2.store.get('tongGoogleCalendarSync_v1'))['acct-1'].links;
  assert(savedLinks['neis-20261224-zzzzz'] && savedLinks['neis-20261224-zzzzz'].neisTag === 1, '연결 저장 오류');
  const env3 = makeEnv({ remote: [created], local: [], storage: baseStorage({}) });
  await connect(env3); await idle(env3);
  const pulled = env3.getLocal().find(x => x.id === 'neis-20261224-zzzzz');
  assert(pulled && pulled.neisSchool === 'J10:7531000' && pulled.neisSchoolName === '신천고등학교' && pulled.memo.indexOf('신천고등학교 NEIS') === 0, '가져온 NEIS 일정에 학교 정보가 없음: ' + JSON.stringify(pulled));

  // 6) 'NEIS 학사일정은 내 캘린더에 따로 넣기'를 켜면 권한을 더 묻고, 학사일정을 새 캘린더로 옮김
  const NEIS_SCOPE = 'https://www.googleapis.com/auth/calendar.app.created';
  const sepRemote = [
    legacyRemote('c1', 'neis-20260303-cccca', 'C', '개학식', '2026-03-03'),
    legacyRemote('a1', 'neis-20260302-aaaaa', 'A', '입학식', '2026-03-02'),
    { id: 'mine', summary: '교직원 회의', start: { date: '2026-12-15' }, end: { date: '2026-12-16' }, extendedProperties: { private: { tongLocalId: 'my-1', tongProperty: '회의' } } }
  ];
  const sepLocal = () => [
    { id: 'neis-20260303-cccca', neisSchool: 'J10:7531000', neisSchoolName: '신천고등학교', title: '개학식', start: '2026-03-03', end: '2026-03-03', property: '학사', target: '전체', memo: '신천고등학교 NEIS 학사일정 (해당없음)', createdAt: 1, updatedAt: 1 },
    { id: 'neis-20260304-ccccb', neisSchool: 'J10:7531000', neisSchoolName: '신천고등학교', title: '입학식', start: '2026-03-04', end: '2026-03-04', property: '학사', target: '전체', memo: '', createdAt: 1, updatedAt: 1 },
    { id: 'my-1', title: '교직원 회의', start: '2026-12-15', end: '2026-12-15', property: '회의', target: '전체', memo: '', createdAt: 1, updatedAt: 1 }
  ];
  const sepLinks = () => ({
    'neis-20260303-cccca': { googleId: 'c1', lastLocalUpdated: 1, lastGoogleUpdated: '2026-11-01T00:00:00.000Z', neisTag: 1 },
    'my-1': { googleId: 'mine', lastLocalUpdated: 1, lastGoogleUpdated: '2026-11-01T00:00:00.000Z' }
  });
  const env6 = makeEnv({ remote: sepRemote, local: sepLocal(), storage: baseStorage(sepLinks()) });
  await connect(env6); await idle(env6);
  assert(!env6.ctx.lastTokenRequest.scope.includes(NEIS_SCOPE), '켜지 않았는데 캘린더 만들기 권한을 요청함');
  assert(env6.server.calendars.size === 0, '켜지 않았는데 캘린더를 만듦');
  const primaryNeisBefore = [...env6.server.events.values()].filter(e => e._cal === 'primary' && e.status !== 'cancelled' && /^neis-2026030[34]/.test(e.extendedProperties.private.tongLocalId)).length;
  assert(primaryNeisBefore === 2, '처음엔 지금 학교 학사일정 2건이 기본 캘린더에 있어야 함: ' + primaryNeisBefore);
  env6.elements.googleCalNeisSeparateInput.checked = true;
  env6.elements.googleCalNeisSeparateInput.listeners.change();
  for (let i = 0; i < 200 && !(env6.ctx.lastTokenRequest.scope.includes(NEIS_SCOPE)); i++) await new Promise(r => setTimeout(r, 5));
  assert(env6.ctx.lastTokenRequest.scope.includes(NEIS_SCOPE), '켤 때 캘린더 만들기 권한을 요청하지 않음');
  assert(env6.ctx.lastTokenRequest.req.login_hint === 'teacher@example.com', '지금 계정으로 권한을 묻지 않음');
  await new Promise(r => setTimeout(r, 50)); await idle(env6);
  const cals6 = [...env6.server.calendars.values()];
  assert(cals6.length === 1 && cals6[0].summary === 'T-ong 나이스 학사일정', '내 캘린더에 T-ong 나이스 학사일정이 생기지 않음: ' + JSON.stringify(cals6));
  const neisCal = cals6[0].id;
  const inNeisCal = () => [...env6.server.events.values()].filter(e => e._cal === neisCal && e.status !== 'cancelled');
  assert(inNeisCal().length === 2, '학사일정 2건이 새 캘린더로 옮겨지지 않음: ' + inNeisCal().length);
  assert(env6.server.events.get('c1').status === 'cancelled', '기본 캘린더의 옛 학사일정이 남음');
  assert(env6.server.events.get('mine').status !== 'cancelled' && env6.server.events.get('mine')._cal === 'primary', '내 일정이 옮겨지거나 지워짐');
  assert(env6.server.events.get('a1').status !== 'cancelled', '다른 학교 예전 일정을 묻지 않고 건드림');
  assert(/T-ong 나이스 학사일정'에 들어갑니다/.test(env6.elements.googleCalNeisSeparateNote.textContent) && !env6.elements.googleCalNeisSeparateNote.hidden, '안내 문구 오류: ' + env6.elements.googleCalNeisSeparateNote.textContent);
  // 다음 동기화: 기본 캘린더에 남은 '지운 흔적'으로 T-ong 학사일정을 지우지 않고, 다시 옮기지도 않음
  const before6 = env6.server.calls.length;
  await env6.gcs.syncNow(true); await idle(env6);
  assert(env6.getLocal().filter(x => /^neis-/.test(x.id)).length === 2, '옮긴 뒤 동기화에서 T-ong 학사일정이 사라짐: ' + JSON.stringify(env6.getLocal().map(x => x.id)));
  assert(!env6.server.calls.slice(before6).some(c => c.method === 'POST' || c.method === 'DELETE'), '옮긴 뒤에도 계속 만들거나 지움');
  assert(inNeisCal().length === 2, '두 번째 동기화 뒤 새 캘린더 일정 수가 바뀜');
  // 새 학사일정은 바로 새 캘린더로
  env6.ctx.ScheduleCalendar.setData(env6.getLocal().concat([{ id: 'neis-20260305-ccccc', neisSchool: 'J10:7531000', neisSchoolName: '신천고등학교', title: '진단평가', start: '2026-03-05', end: '2026-03-05', property: '학사', target: '전체', memo: '', createdAt: 9, updatedAt: 9 }]));
  await env6.gcs.syncNow(true); await idle(env6);
  assert(inNeisCal().some(e => e.summary === '진단평가'), '새 학사일정이 새 캘린더에 들어가지 않음');
  assert(![...env6.server.events.values()].some(e => e._cal === 'primary' && e.summary === '진단평가'), '새 학사일정이 기본 캘린더에도 들어감');

  // 7) 학교별 묶음 찾기는 두 캘린더를 함께 보고, 지울 때 각자 있는 캘린더에서 지움
  await env6.gcs.scanNeisGroups(); await idle(env6);
  const html6 = env6.elements.googleNeisGroupList.innerHTML;
  assert(/신천고등학교/.test(html6) && /Google 일정 3건/.test(html6), '새 캘린더의 지금 학교 묶음이 보이지 않음: ' + html6);
  assert(/Google 일정 1건/.test(html6), '기본 캘린더의 예전 일정 묶음이 보이지 않음: ' + html6);
  const otherIdx = html6.split('data-neis-group="').slice(1).map(x => x.split('"')[0]).find(i => i !== 'others' && !html6.split('<div class="google-neis-group">')[Number(i) + 1].includes('지금 학교'));
  env6.elements.googleNeisGroupList.listeners.click({ target: { closest: () => ({ disabled: false, getAttribute: () => otherIdx }) } });
  await idle(env6); await new Promise(r => setTimeout(r, 100)); await idle(env6);
  assert(env6.server.events.get('a1').status === 'cancelled', '기본 캘린더의 예전 일정이 지워지지 않음');
  assert(inNeisCal().length === 3, '다른 묶음을 지우다 지금 학교 일정까지 지움');

  // 8) Google 에서 'T-ong 나이스 학사일정' 캘린더를 통째로 지우면 T-ong 학사일정도 지우고, 캘린더를 다시 만들지 않음
  const calls8 = env6.server.calls.length;
  await env6.ctx.fetch('https://www.googleapis.com/calendar/v3/calendars/' + encodeURIComponent(neisCal), { method: 'DELETE' });
  await env6.gcs.syncNow(true); await idle(env6);
  assert(!env6.getLocal().some(x => /^neis-/.test(x.id)), '캘린더를 지웠는데 T-ong 학사일정이 남음');
  assert(env6.getLocal().some(x => x.id === 'my-1'), '내 일정까지 지워짐');
  assert(env6.server.calendars.size === 0, '지운 캘린더를 다시 만듦');
  assert(!env6.server.calls.slice(calls8).some(c => c.method === 'POST'), '지운 뒤 일정을 다시 올림');
  assert(JSON.parse(env6.store.get('tongNeisAcademicHold_v1')) === 'J10:7531000', '자동 재등록을 멈추지 않음');
  assert(env6.toasts.some(t => /캘린더를 지워서 T-ong 달력의 NEIS 학사일정 3건도 지웠습니다/.test(t.msg)), '캘린더 삭제 안내 없음');
  assert(env6.server.events.get('mine').status !== 'cancelled', '캘린더 삭제 처리 중 내 일정이 지워짐');

  // 9) 따로 넣기를 끄면 기본 캘린더로 되돌리고, 비어 있는 캘린더를 지움
  const env9 = makeEnv({ remote: sepRemote.filter(e => e.id !== 'a1'), local: sepLocal(), storage: baseStorage(sepLinks(), { tongGoogleCalendarConfig_v1: JSON.stringify({ clientId: '1-test.apps.googleusercontent.com', activeAccountId: 'acct-1', autoSync: false, neisSeparate: true }) }) });
  await connect(env9); await idle(env9);
  const cal9 = [...env9.server.calendars.keys()][0];
  assert(cal9 && [...env9.server.events.values()].filter(e => e._cal === cal9 && e.status !== 'cancelled').length === 2, '켜 둔 상태로 연결했을 때 옮겨지지 않음');
  env9.elements.googleCalNeisSeparateInput.checked = false;
  env9.elements.googleCalNeisSeparateInput.listeners.change();
  await new Promise(r => setTimeout(r, 30)); await idle(env9);
  assert(env9.server.calendars.size === 0, '끈 뒤 빈 캘린더가 남음');
  const back = [...env9.server.events.values()].filter(e => e._cal === 'primary' && e.status !== 'cancelled' && /^neis-/.test(e.extendedProperties.private.tongLocalId || ''));
  assert(back.length === 2, '끈 뒤 학사일정이 기본 캘린더로 돌아오지 않음: ' + back.length);
  await env9.gcs.syncNow(true); await idle(env9);
  assert(env9.getLocal().filter(x => /^neis-/.test(x.id)).length === 2, '되돌린 뒤 T-ong 학사일정이 사라짐');

  // 10) 권한을 허락하지 않으면 기본 캘린더에 그대로 두고 안내함
  const env10 = makeEnv({ remote: sepRemote, local: sepLocal(), storage: baseStorage(sepLinks()), denyScope: NEIS_SCOPE });
  await connect(env10); await idle(env10);
  env10.elements.googleCalNeisSeparateInput.checked = true;
  env10.elements.googleCalNeisSeparateInput.listeners.change();
  await new Promise(r => setTimeout(r, 50)); await idle(env10);
  assert(env10.server.calendars.size === 0, '권한이 없는데 캘린더를 만듦');
  assert(env10.server.events.get('c1').status !== 'cancelled', '권한이 없는데 일정을 옮김');
  assert(/허용하지 않아/.test(env10.elements.googleCalNeisSeparateNote.textContent), '권한 거절 안내 없음: ' + env10.elements.googleCalNeisSeparateNote.textContent);

  console.log('ok — NEIS 학사일정 묶음 검사 통과');
})().catch(error => { console.error(error.stack || error); process.exitCode = 1; });
