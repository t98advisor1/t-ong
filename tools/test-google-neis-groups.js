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
  const server = { events: new Map(), seq: 0, calls: [], limitEvery: opts.limitEvery || 0, deleteCount: 0 };
  (opts.remote || []).forEach(ev => server.events.set(ev.id, Object.assign({ status: 'confirmed', updated: new Date(Date.UTC(2026, 10, 1)).toISOString() }, ev)));
  function stamp() { server.seq++; return new Date(Date.UTC(2026, 11, 1) + server.seq * 1000).toISOString(); }
  function json(status, body) { return { status, ok: status >= 200 && status < 300, json: async () => body }; }
  async function fetch(url, options) {
    options = options || {};
    const method = options.method || 'GET';
    const u = new URL(url);
    server.calls.push({ method, path: u.pathname, search: u.search });
    if (u.hostname === 'openidconnect.googleapis.com') return json(200, { sub: 'acct-1', email: 'teacher@example.com' });
    const m = u.pathname.match(/\/calendars\/([^/]+)\/events(?:\/([^/]+))?$/);
    if (!m) return json(404, { error: { message: 'not found' } });
    const eventId = m[2] && decodeURIComponent(m[2]);
    if (method === 'GET') {
      const filter = u.searchParams.get('privateExtendedProperty');
      const syncToken = u.searchParams.get('syncToken');
      const showDeleted = u.searchParams.get('showDeleted') === 'true';
      let items = [...server.events.values()];
      if (syncToken) items = items.filter(ev => ev.updated > syncToken);
      if (!showDeleted && !syncToken) items = items.filter(ev => ev.status !== 'cancelled');
      if (filter) {
        const [k, v] = filter.split('=');
        items = items.filter(ev => ev.status !== 'cancelled' && ((ev.extendedProperties || {}).private || {})[k] === v);
      }
      return json(200, { items: JSON.parse(JSON.stringify(items)), nextSyncToken: new Date(Date.UTC(2026, 11, 1) + server.seq * 1000).toISOString() });
    }
    if (method === 'POST') {
      const body = JSON.parse(options.body);
      const ev = Object.assign({ id: 'g' + (++server.seq), status: 'confirmed', updated: stamp() }, body);
      server.events.set(ev.id, ev);
      return json(200, ev);
    }
    const existing = server.events.get(eventId);
    if (!existing || existing.status === 'cancelled') return json(404, { error: { message: 'Not Found' } });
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
    google: { accounts: { oauth2: { initTokenClient: o => ({ requestAccessToken() { setTimeout(() => o.callback({ access_token: 't', expires_in: 3600 }), 0); } }), revoke() {} } } }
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

  console.log('ok — NEIS 학사일정 묶음 검사 통과');
})().catch(error => { console.error(error.stack || error); process.exitCode = 1; });
