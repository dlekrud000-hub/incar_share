/* =========================================================
   공동계약 확인서 생성기
   - 엑셀 불러오기 / 직접 입력
   - 규정 자동 검증 (기여율 합계·5% 단위·주모집자 최고 등)
   - PDF 저장 (현재 건 / 전체 1개 파일 / 건별 ZIP)
   - 전산반영 엑셀 (공동계약 업로드 양식 그대로)
   ========================================================= */
document.addEventListener('DOMContentLoaded', () => {
'use strict';

const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];

const ROLES = ['주 모집자', '공동모집자(1)', '공동모집자(2)', '공동모집자(3)', '공동모집자(4)', '공동모집자(5)'];
const RATE_COLORS = ['#f2c200', '#4285f4', '#34a853', '#ea4335', '#a142f4', '#00a3a3'];
const CONTRACT_FIELDS = [
    ['insurer', '보험사'], ['policyNo', '증권번호'], ['contractDate', '계약확정일'],
    ['contractor', '계약자'], ['insured', '피보험자'], ['premium', '월 보험료'],
];
const MIN_FONT = 7;

/* ---------------- 상태 ---------------- */
const state = {
    list: [],
    cur: 0,
    filter: 'all',
    query: '',
    settings: { branch1: '', branch2: '', dateMode: 'contract' },
};

function todayYMD() {
    const d = new Date();
    return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, '0'), String(d.getDate()).padStart(2, '0')];
}
function blankContract() {
    return {
        insurer: '', policyNo: '', contractDate: '', contractor: '', insured: '', premium: '',
        members: ROLES.map(() => ({ name: '', empNo: '', rate: '' })),
    };
}
function esc(v) {
    return String(v ?? '').replace(/[&<>"']/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
}
const isBlank = v => v === undefined || v === null || String(v).trim() === '';

/* ---------------- 값 정리 ---------------- */
// 0.3 / "30%" / "30" → 30
function normRate(v) {
    if (isBlank(v)) return '';
    if (typeof v === 'number') {
        const n = v > 0 && v <= 1 ? v * 100 : v;
        return String(Math.round(n * 100) / 100);
    }
    const s = String(v).trim().replace(/,/g, '');
    const n = parseFloat(s);
    if (isNaN(n)) return s;
    if (s.endsWith('%')) return String(Math.round(n * 100) / 100);
    const m = n > 0 && n < 1 ? n * 100 : n;
    return String(Math.round(m * 100) / 100);
}
function rateNum(v) {
    if (isBlank(v)) return NaN;
    const n = parseFloat(String(v).replace('%', ''));
    return isNaN(n) ? NaN : n;
}
function fmtDate(v) {
    if (isBlank(v)) return '';
    if (v instanceof Date && !isNaN(v)) {
        return `${v.getFullYear()}-${String(v.getMonth() + 1).padStart(2, '0')}-${String(v.getDate()).padStart(2, '0')}`;
    }
    if (typeof v === 'number' && v > 20000 && v < 80000 && window.XLSX) { // 엑셀 날짜 일련번호
        const p = XLSX.SSF.parse_date_code(v);
        if (p) return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}`;
    }
    return String(v).trim();
}
function parseYMD(s) {
    const m = String(s || '').match(/(\d{4})\D*?(\d{1,2})\D*?(\d{1,2})/);
    if (!m) return null;
    const mo = +m[2], d = +m[3];
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    return [m[1], String(mo).padStart(2, '0'), String(d).padStart(2, '0')];
}
function fmtPremium(v) {
    if (isBlank(v)) return '';
    const n = Number(String(v).replace(/,/g, ''));
    return isNaN(n) ? String(v) : n.toLocaleString('ko-KR');
}
function txt(v) {
    if (isBlank(v)) return '';
    if (typeof v === 'number') return Number.isInteger(v) ? String(v) : String(v);
    return String(v).trim();
}

/* ---------------- 규정 검증 ---------------- */
function activeMembers(c) {
    return c.members.map((m, i) => ({ ...m, i })).filter(m => !isBlank(m.name) || !isBlank(m.empNo) || !isBlank(m.rate));
}
function isEmptyContract(c) {
    return CONTRACT_FIELDS.every(([k]) => isBlank(c[k])) && activeMembers(c).length === 0;
}

function validate(c, policyCount) {
    const errors = [], warns = [], bad = new Set(), warnF = new Set();
    const E = (msg, ...f) => { errors.push(msg); f.forEach(x => bad.add(x)); };
    const W = (msg, ...f) => { warns.push(msg); f.forEach(x => warnF.add(x)); };

    if (isEmptyContract(c)) return { status: 'empty', errors, warns, bad, warnF, sum: 0 };

    if (isBlank(c.policyNo)) E('증권번호가 비어 있습니다.', 'policyNo');
    else if (policyCount[String(c.policyNo).trim()] > 1) W('같은 증권번호가 목록에 두 번 이상 있습니다.', 'policyNo');
    if (isBlank(c.insurer)) E('보험사가 비어 있습니다.', 'insurer');
    else if (!insurerCode(c.insurer)) W(`'${c.insurer}'의 보험사코드를 찾지 못했습니다. 보험사명을 확인해 주세요. (전산반영 엑셀에 코드가 비어서 나갑니다)`, 'insurer');
    if (isBlank(c.contractDate)) W('계약확정일이 비어 있습니다.', 'contractDate');
    else if (!parseYMD(c.contractDate)) W('계약확정일 형식을 확인해 주세요. (예: 2026-12-15)', 'contractDate');

    const act = activeMembers(c);
    const primary = c.members[0];
    if (isBlank(primary.name) && isBlank(primary.empNo) && isBlank(primary.rate)) {
        E('주 모집자가 비어 있습니다.', 'm0.name', 'm0.empNo', 'm0.rate');
    }
    const joints = act.filter(m => m.i > 0);
    if (joints.length === 0) E('공동모집자가 최소 1명 있어야 합니다.', 'm1.name', 'm1.empNo', 'm1.rate');

    let sum = 0, rateOk = true;
    const seenEmp = {};
    act.forEach(m => {
        const role = ROLES[m.i];
        if (isBlank(m.name)) E(`${role}: 성명이 비어 있습니다.`, `m${m.i}.name`);
        if (isBlank(m.empNo)) E(`${role}: 사원번호가 비어 있습니다.`, `m${m.i}.empNo`);
        else {
            const emp = String(m.empNo).trim();
            if (!/^\d+$/.test(emp)) W(`${role}: 사원번호에 숫자 외 문자가 있습니다.`, `m${m.i}.empNo`);
            if (seenEmp[emp] !== undefined) E(`${ROLES[seenEmp[emp]]}와 ${role}의 사원번호가 같습니다.`, `m${m.i}.empNo`, `m${seenEmp[emp]}.empNo`);
            else seenEmp[emp] = m.i;
        }
        const r = rateNum(m.rate);
        if (isNaN(r)) { E(`${role}: 기여율이 비어 있거나 숫자가 아닙니다.`, `m${m.i}.rate`); rateOk = false; }
        else {
            sum += r;
            if (r <= 0) E(`${role}: 기여율은 0보다 커야 합니다.`, `m${m.i}.rate`);
            else if (Math.abs(r / 5 - Math.round(r / 5)) > 1e-9) E(`${role}: 기여율 ${r}%는 5% 단위가 아닙니다.`, `m${m.i}.rate`);
        }
    });
    sum = Math.round(sum * 100) / 100;
    if (act.length && rateOk && sum !== 100) {
        E(`기여율 합계가 ${sum}%입니다. 100%가 되어야 합니다.`, ...act.map(m => `m${m.i}.rate`));
    }

    const pr = rateNum(primary.rate);
    if (!isNaN(pr)) {
        joints.forEach(m => {
            const r = rateNum(m.rate);
            if (isNaN(r)) return;
            if (r > pr) E(`${ROLES[m.i]}(${r}%)의 기여율이 주 모집자(${pr}%)보다 큽니다.`, 'm0.rate', `m${m.i}.rate`);
        });
    }

    // 중간에 빈 칸이 있는 경우
    for (let i = 1; i < 6; i++) {
        const empty = isBlank(c.members[i].name) && isBlank(c.members[i].empNo) && isBlank(c.members[i].rate);
        if (empty && joints.some(m => m.i > i)) { W(`${ROLES[i]} 칸이 비어 있고 뒤 칸에 입력이 있습니다.`); break; }
    }

    const status = errors.length ? 'error' : warns.length ? 'warn' : 'ok';
    return { status, errors, warns, bad, warnF, sum };
}
function validateAll() {
    const count = {};
    state.list.forEach(c => { const p = String(c.policyNo || '').trim(); if (p) count[p] = (count[p] || 0) + 1; });
    state.list.forEach(c => { c._v = validate(c, count); });
}

/* ---------------- 문서 HTML ---------------- */
function footerDate(c) {
    const mode = state.settings.dateMode;
    if (mode === 'blank') return '&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;년&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;월&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;일';
    const p = mode === 'today' ? todayYMD() : parseYMD(c.contractDate);
    return p ? `${p[0]}년 ${p[1]}월 ${p[2]}일` : '0000년 00월 00일';
}

function docHTML(c, mode) {
    const edit = mode === 'edit';
    const cell = (key, val, extra = '') =>
        edit ? `<input data-f="${key}" value="${esc(val)}" ${extra} autocomplete="off">`
             : `<span class="v fit">${esc(val)}</span>`;
    const premiumVal = edit ? c.premium : fmtPremium(c.premium);

    const contractRow = CONTRACT_FIELDS.map(([k]) => `<td>${cell(k, k === 'premium' ? premiumVal : c[k], k === 'premium' ? 'inputmode="numeric"' : '')}</td>`).join('');

    const memberRows = ROLES.map((role, i) => {
        const m = c.members[i];
        return `<tr>
            <td>${role}</td>
            <td>${cell(`m${i}.rate`, m.rate, 'inputmode="decimal"')}</td>
            <td>${cell(`m${i}.empNo`, m.empNo, 'inputmode="numeric"')}</td>
            <td>${cell(`m${i}.name`, m.name)}</td>
            <td></td>
        </tr>`;
    }).join('');


    const s = state.settings;
    const signVal = (key, val, ph) => edit
        ? `<input data-s="${key}" value="${esc(val)}" placeholder="${esc(ph)}">`
        : `<span class="v fit">${esc(val)}</span>`;

    return `<div class="doc">
        <div class="doc-head"><h1>공동계약 확인서</h1></div>

        <h2>1. 대상 계약</h2>
        <table class="t-contract">
            <colgroup>${'<col>'.repeat(6)}</colgroup>
            <thead><tr>${CONTRACT_FIELDS.map(([, l]) => `<th>${l}</th>`).join('')}</tr></thead>
            <tbody><tr>${contractRow}</tr></tbody>
        </table>

        <h2>2. 계약 기여율</h2>
        <table class="t-member">
            <colgroup>${'<col>'.repeat(5)}</colgroup>
            <thead><tr><th>구분</th><th>기여율(%)</th><th>사원번호</th><th>성명</th><th>서명</th></tr></thead>
            <tbody>${memberRows}</tbody>
        </table>

        <p class="note-title">3. 기타</p>
        <ul class="guidelines">
            <li>1) 상기 계약에 관한 제반 사항은 영업지원기준 및 영업가족 공동계약 규정에 따른다.</li>
            <li>2) 공동계약 모집자 수는 최대 5명으로 하며, 모집자 간 기여율은 자율적으로 설정한다.</li>
            <li>3) 주 모집자의 기여율은 계약에 참여한 모집자 중 가장 높아야 한다.</li>
            <li class="ind">(단, 기여율은 5% 단위로 설정한다.)</li>
            <li>4) 계약 기여율에 따른 수수료 분배는 모집 수수료에 한한다. (제 시상, 시책 제외)</li>
            <li>5) 공동계약 건의 무효, 해지, 취소, 청약철회, 감액 등의 사유로 기지급 수수료 환수 발생 시,</li>
            <li class="ind">계약 기여율에 비례하여 환수 책임을 적용한다.</li>
            <li>6) 공동 모집자 변경 불가 (사유 불문)</li>
        </ul>

        <div class="sign-area">
            <div data-date>${footerDate(c)}</div>
            <div>인카금융서비스(주)</div>
            <div class="sign-line"><span class="slot${isBlank(s.branch1) ? ' blank' : ''}">${signVal('branch1', s.branch1, '##사업단 / 본부 / 지점')}</span><span class="seal"></span></div>
            <div class="sign-line"><span class="slot${isBlank(s.branch2) ? ' blank' : ''}">${signVal('branch2', s.branch2, '사업단장 / 본부장 / 지점장 ###')}</span><span class="seal">(인)</span></div>
        </div>
    </div>`;
}

/* 칸 너비에 맞춰 글자 크기 줄이기 */
const measureCtx = document.createElement('canvas').getContext('2d');
function fitText(el) {
    const value = el.tagName === 'INPUT' ? el.value : el.textContent;
    el.style.fontSize = '';
    if (!value) return;
    const cs = getComputedStyle(el);
    const base = parseFloat(cs.fontSize);
    const avail = el.clientWidth - 4;
    if (avail <= 0) return;
    measureCtx.font = `${cs.fontWeight} ${base}px ${cs.fontFamily}`;
    const w = measureCtx.measureText(value).width;
    if (w > avail) el.style.fontSize = `${Math.max(MIN_FONT, base * avail / w)}px`;
}

/* ---------------- 화면 그리기 ---------------- */
const docWrap = $('#doc-wrap');
const listEl = $('#contract-list');

function current() { return state.list[state.cur]; }

function renderAll() {
    validateAll();
    renderDoc();
    renderList();
    renderPanel();
}

function renderDoc() {
    const c = current();
    docWrap.innerHTML = docHTML(c, 'edit');
    $$('input', docWrap).forEach(fitText);
    markFields();
    $('#pager-text').textContent = `${state.cur + 1} / ${state.list.length}`;
    $('#prev-button').disabled = state.cur === 0;
    $('#next-button').disabled = state.cur >= state.list.length - 1;
}

function markFields() {
    const v = current()._v;
    $$('input[data-f]', docWrap).forEach(inp => {
        inp.classList.toggle('bad', v.bad.has(inp.dataset.f));
        inp.classList.toggle('warnf', !v.bad.has(inp.dataset.f) && v.warnF.has(inp.dataset.f));
    });
}

const STATUS_LABEL = { error: '오류', warn: '확인', ok: '정상', empty: '빈 건' };

function matchesQuery(c) {
    const q = state.query.trim().toLowerCase();
    if (!q) return true;
    const hay = [c.policyNo, c.insurer, c.contractor, c.insured, insurerCode(c.insurer)?.code, ...c.members.flatMap(m => [m.name, m.empNo])].join(' ').toLowerCase();
    return hay.includes(q);
}

function renderList() {
    const counts = { error: 0, warn: 0, ok: 0 };
    state.list.forEach(c => { if (counts[c._v.status] !== undefined) counts[c._v.status]++; });
    $('#summary').innerHTML = `
        <div><b>${state.list.length}</b><span>전체</span></div>
        <div class="e"><b>${counts.error}</b><span>오류</span></div>
        <div class="w"><b>${counts.warn}</b><span>확인</span></div>
        <div class="o"><b>${counts.ok}</b><span>정상</span></div>`;

    const items = state.list.map((c, i) => ({ c, i }))
        .filter(({ c }) => state.filter === 'all' || c._v.status === state.filter)
        .filter(({ c }) => matchesQuery(c));

    if (!items.length) {
        listEl.innerHTML = `<li class="empty-msg">해당하는 계약이 없습니다.</li>`;
        return;
    }
    listEl.innerHTML = items.map(({ c, i }) => {
        const act = activeMembers(c);
        const lead = act[0] ? act[0].name || act[0].empNo : '';
        const t1 = [c.insurer, c.policyNo].filter(x => !isBlank(x)).join(' · ') || '(새 계약)';
        const t2 = lead ? `${lead}${act.length > 1 ? ` 외 ${act.length - 1}명` : ''}` : '모집자 미입력';
        const st = c._v.status;
        return `<li data-i="${i}" class="${i === state.cur ? 'cur' : ''}">
            <span class="no">${i + 1}</span>
            <span><div class="t1">${esc(t1)}</div><div class="t2">${esc(t2)}</div></span>
            <span class="badge ${st}">${STATUS_LABEL[st]}</span>
        </li>`;
    }).join('');
}

function renderPanel() {
    const c = current();
    const v = c._v;
    const act = activeMembers(c);
    const bar = act.map(m => {
        const r = rateNum(m.rate);
        return isNaN(r) || r <= 0 ? '' : `<i style="width:${Math.min(r, 100)}%;background:${RATE_COLORS[m.i]}" title="${esc(ROLES[m.i])} ${r}%"></i>`;
    }).join('');
    const sumClass = v.sum === 100 ? 'ok' : act.length ? 'error' : '';
    let html = `<div class="sumline"><span>기여율 합계</span><b class="${sumClass}" style="color:${sumClass === 'ok' ? 'var(--green)' : sumClass ? 'var(--red)' : 'inherit'}">${v.sum}%</b></div>
        <div class="ratebar">${bar}</div>`;
    if (v.status === 'empty') html += `<div class="chk"><i>·</i><span>계약 정보를 입력하거나 엑셀을 불러오면 규정을 자동으로 검사합니다.</span></div>`;
    html += v.errors.map(e => `<div class="chk error"><i>✕</i><span>${esc(e)}</span></div>`).join('');
    html += v.warns.map(w => `<div class="chk warn"><i>!</i><span>${esc(w)}</span></div>`).join('');
    if (v.status === 'ok') html += `<div class="chk ok"><i>✓</i><span>규정 검사를 모두 통과했습니다. 출력 후 각 모집자 서명을 받으세요.</span></div>`;
    $('#checks').innerHTML = html;
}

function go(i) {
    if (i < 0 || i >= state.list.length) return;
    state.cur = i;
    renderDoc();
    renderList();
    renderPanel();
    const li = $(`#contract-list li[data-i="${i}"]`);
    if (li) li.scrollIntoView({ block: 'nearest' });
}

/* ---------------- 편집 ---------------- */
docWrap.addEventListener('input', e => {
    const inp = e.target;
    const c = current();
    if (inp.dataset.f) {
        const f = inp.dataset.f;
        const m = f.match(/^m(\d)\.(\w+)$/);
        if (m) c.members[+m[1]][m[2]] = inp.value;
        else c[f] = inp.value;
        validateAll();
        markFields();
        renderList();
        renderPanel();
        if (f === 'contractDate') updateDateLine();
    } else if (inp.dataset.s) {
        state.settings[inp.dataset.s] = inp.value;
        syncSettingsInputs();
    }
    fitText(inp);
});
// 기여율 칸은 칸을 벗어날 때 0.3, 30% → 30 으로 정리
docWrap.addEventListener('change', e => {
    const f = e.target.dataset.f;
    if (f && /\.rate$/.test(f)) {
        const m = f.match(/^m(\d)/);
        const c = current();
        c.members[+m[1]].rate = normRate(e.target.value);
        e.target.value = c.members[+m[1]].rate;
        validateAll(); markFields(); renderList(); renderPanel();
    }
});
// Enter → 다음 칸
docWrap.addEventListener('keydown', e => {
    if (e.key !== 'Enter' || e.target.tagName !== 'INPUT') return;
    e.preventDefault();
    const all = $$('input', docWrap);
    const nx = all[all.indexOf(e.target) + 1];
    if (nx) nx.focus();
});

function updateDateLine() {
    const el = $('[data-date]', docWrap);
    if (el) el.innerHTML = footerDate(current());
}

/* ---------------- 설정 패널 ---------------- */
const branch1 = $('#branch-name'), branch2 = $('#branch-name-2'), dateMode = $('#date-mode');
function syncSettingsInputs() {
    if (document.activeElement !== branch1) branch1.value = state.settings.branch1;
    if (document.activeElement !== branch2) branch2.value = state.settings.branch2;
    const d1 = $('input[data-s="branch1"]', docWrap), d2 = $('input[data-s="branch2"]', docWrap);
    if (d1 && document.activeElement !== d1) { d1.value = state.settings.branch1; fitText(d1); }
    if (d2 && document.activeElement !== d2) { d2.value = state.settings.branch2; fitText(d2); }
}
branch1.addEventListener('input', () => { state.settings.branch1 = branch1.value; syncSettingsInputs(); });
branch2.addEventListener('input', () => { state.settings.branch2 = branch2.value; syncSettingsInputs(); });
dateMode.addEventListener('change', () => { state.settings.dateMode = dateMode.value; updateDateLine(); });

// 소속·관리자·날짜 설정은 이 브라우저에 기억 (고객 데이터는 저장하지 않음)
const SETTINGS_KEY = 'jc-settings-v1';
try {
    const saved = JSON.parse(localStorage.getItem(SETTINGS_KEY) || 'null');
    if (saved) Object.assign(state.settings, saved);
} catch (e) { /* 무시 */ }
function saveSettings() { try { localStorage.setItem(SETTINGS_KEY, JSON.stringify(state.settings)); } catch (e) { /* 무시 */ } }
[branch1, branch2, dateMode].forEach(el => el.addEventListener('change', saveSettings));
docWrap.addEventListener('change', e => { if (e.target.dataset.s) saveSettings(); });
dateMode.value = state.settings.dateMode;
branch1.value = state.settings.branch1;
branch2.value = state.settings.branch2;

/* ---------------- 목록 조작 ---------------- */
listEl.addEventListener('click', e => {
    const li = e.target.closest('li[data-i]');
    if (li) go(+li.dataset.i);
});
$('#search').addEventListener('input', e => { state.query = e.target.value; renderList(); });
$$('.filters button').forEach(b => b.addEventListener('click', () => {
    $$('.filters button').forEach(x => x.classList.toggle('on', x === b));
    state.filter = b.dataset.filter;
    renderList();
}));
$('#prev-button').addEventListener('click', () => go(state.cur - 1));
$('#next-button').addEventListener('click', () => go(state.cur + 1));
document.addEventListener('keydown', e => {
    if (/INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)) return;
    if (e.key === 'ArrowLeft') go(state.cur - 1);
    if (e.key === 'ArrowRight') go(state.cur + 1);
});

$('#add-button').addEventListener('click', () => {
    const c = current();
    if (state.list.length === 1 && isEmptyContract(c)) { focusFirst(); return; }
    state.list.push(blankContract());
    state.cur = state.list.length - 1;
    renderAll();
    focusFirst();
    toast('새 계약을 추가했습니다.');
});
function focusFirst() { const f = $('input[data-f="insurer"]', docWrap); if (f) f.focus(); }

$('#delete-button').addEventListener('click', () => {
    const c = current();
    if (!isEmptyContract(c) && !confirm(`현재 계약(${c.policyNo || '증권번호 없음'})을 목록에서 삭제할까요?`)) return;
    state.list.splice(state.cur, 1);
    if (!state.list.length) state.list.push(blankContract());
    state.cur = Math.min(state.cur, state.list.length - 1);
    renderAll();
});

$('#reset-button').addEventListener('click', () => {
    const hasData = state.list.some(c => !isEmptyContract(c));
    if (hasData && !confirm('불러오거나 입력한 계약을 모두 지울까요? (소속·관리자 설정은 유지됩니다)')) return;
    state.list = [blankContract()];
    state.cur = 0;
    renderAll();
    toast('초기화했습니다.');
});

/* ---------------- 드롭다운 ---------------- */
$$('[data-dd]').forEach(btn => btn.addEventListener('click', e => {
    e.stopPropagation();
    const menu = document.getElementById(btn.dataset.dd);
    const open = menu.classList.contains('open');
    $$('.dd-menu').forEach(m => m.classList.remove('open'));
    if (!open) menu.classList.add('open');
}));
document.addEventListener('click', e => {
    if (!e.target.closest('.dd-menu') || e.target.closest('a,button')) $$('.dd-menu').forEach(m => m.classList.remove('open'));
});

/* ---------------- 엑셀 불러오기 ---------------- */
const fileInput = $('#excel-file-input');
$('#upload-button').addEventListener('click', () => fileInput.click());
fileInput.addEventListener('change', e => {
    const f = e.target.files[0];
    if (f) loadFile(f);
    fileInput.value = '';
});

// 드래그 앤 드롭
const overlay = $('#drop-overlay');
let dragDepth = 0;
window.addEventListener('dragenter', e => { if ([...e.dataTransfer.types].includes('Files')) { dragDepth++; overlay.hidden = false; } });
window.addEventListener('dragleave', () => { dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) overlay.hidden = true; });
window.addEventListener('dragover', e => e.preventDefault());
window.addEventListener('drop', e => {
    e.preventDefault();
    dragDepth = 0; overlay.hidden = true;
    const f = e.dataTransfer.files[0];
    if (f) loadFile(f);
});

function loadFile(file) {
    const reader = new FileReader();
    reader.onload = ev => {
        try {
            const wb = XLSX.read(new Uint8Array(ev.target.result), { type: 'array', cellDates: true });
            const parsed = parseWorkbook(wb);
            if (!parsed.length) { toast('불러올 계약이 없습니다. 증권번호가 입력된 행이 있는지 확인해 주세요.', true); return; }

            const hasData = state.list.some(c => !isEmptyContract(c));
            let mode = 'replace';
            if (hasData) mode = confirm(`이미 ${state.list.length}건이 있습니다.\n[확인] 기존 목록 뒤에 추가\n[취소] 기존 목록을 지우고 새로 불러오기`) ? 'append' : 'replace';

            if (mode === 'replace') {
                state.list = parsed;
                state.cur = 0;
            } else {
                state.list = state.list.filter(c => !isEmptyContract(c)).concat(parsed);
                state.cur = state.list.length - parsed.length;
            }
            renderAll();
            const errs = parsed.filter(c => c._v.status === 'error').length;
            toast(`${file.name}에서 ${parsed.length}건을 불러왔습니다.${errs ? ` 오류 ${errs}건은 목록에서 빨간색으로 표시됩니다.` : ''}`);
        } catch (err) {
            console.error(err);
            toast('파일을 읽지 못했습니다. 업로드 양식의 엑셀 파일인지 확인해 주세요.', true);
        }
    };
    reader.readAsArrayBuffer(file);
}

function parseWorkbook(wb) {
    const sheetName = wb.SheetNames.find(n => n.includes('양식')) || wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const fmt = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
    const raw = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: '' });
    const clean = v => String(v ?? '').replace(/\s+/g, '');

    const h = fmt.findIndex(r => r.some(v => clean(v) === '증권번호'));
    if (h === -1) throw new Error('증권번호 헤더 없음');
    const main = fmt[h].map(clean);
    const sub = (fmt[h + 1] || []).map(clean);
    const col = (name, arr = main) => arr.indexOf(name);
    const colAny = names => { for (const n of names) { const i = col(n); if (i !== -1) return i; } return -1; };

    const ci = {
        insurer: col('보험사'),
        policyNo: col('증권번호'),
        contractDate: colAny(['계약일', '계약확정일']),
        contractor: col('계약자'),
        insured: col('피보험자'),
        premium: colAny(['월보험료', '보험료']),
    };
    const memberCols = ROLES.map((_, i) => {
        const s = i === 0 ? '' : `(${i})`;
        return { name: col(`이름${s}`, sub), empNo: col(`사원번호${s}`, sub), rate: col(`기여율${s}`, sub) };
    });

    const out = [];
    for (let r = h + 2; r < fmt.length; r++) {
        const F = fmt[r] || [], R = raw[r] || [];
        const get = (i, useRaw) => (i < 0 ? '' : useRaw ? R[i] : F[i]);
        const policy = txt(get(ci.policyNo));
        if (isBlank(policy) || /^#/.test(policy)) continue; // 빈 행, #N/A 행 제외

        const c = {
            insurer: txt(get(ci.insurer)),
            policyNo: policy,
            contractDate: fmtDate(get(ci.contractDate, true)),
            contractor: txt(get(ci.contractor)),
            insured: txt(get(ci.insured)),
            premium: txt(get(ci.premium, true)),
            members: [],
        };
        const found = memberCols.map(mc => ({
            name: txt(get(mc.name)),
            empNo: txt(get(mc.empNo)),
            rate: normRate(get(mc.rate, true)),
        }));
        // 주 모집자는 고정, 공동모집자는 빈 칸 없이 앞으로 당김
        const joints = found.slice(1).filter(m => !isBlank(m.name) || !isBlank(m.empNo) || !isBlank(m.rate));
        c.members = [found[0], ...joints];
        while (c.members.length < 6) c.members.push({ name: '', empNo: '', rate: '' });
        out.push(c);
    }
    return out;
}

/* ---------------- PDF ---------------- */
const stage = $('#render-stage');
const progress = $('#progress'), progressText = $('#progress-text'), progressBar = $('#progress-bar');
function showProgress(t, ratio) { progress.hidden = false; progressText.textContent = t; progressBar.style.width = `${Math.round(ratio * 100)}%`; }
function hideProgress() { progress.hidden = true; }
const tick = () => new Promise(r => requestAnimationFrame(() => setTimeout(r, 0)));

async function renderPage(c) {
    stage.innerHTML = docHTML(c, 'static');
    const imgs = $$('img', stage);
    await Promise.all(imgs.map(img => img.complete ? null : new Promise(r => { img.onload = img.onerror = r; })));
    $$('.fit', stage).forEach(fitText);
    if (document.fonts && document.fonts.ready) await document.fonts.ready;
    const canvas = await html2canvas($('.doc', stage), { scale: 2, backgroundColor: '#ffffff', logging: false });
    return canvas.toDataURL('image/jpeg', 0.92);
}
function newPdf() {
    const { jsPDF } = window.jspdf;
    return new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait', compress: true });
}
function pdfName(c, i) {
    const n = `${c.insurer || '보험사미상'}_${c.policyNo || `증권번호미상_${i + 1}`}.pdf`;
    return n.replace(/[\\/:*?"<>|]/g, '_');
}
function download(blob, name) {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}
function stamp() { return todayYMD().join(''); }

function targets(kind) {
    if (kind === 'current') return [{ c: current(), i: state.cur }];
    const skip = $('#skip-error').checked;
    return state.list.map((c, i) => ({ c, i }))
        .filter(({ c }) => c._v.status !== 'empty')
        .filter(({ c }) => !(skip && c._v.status === 'error'));
}

$$('[data-pdf]').forEach(b => b.addEventListener('click', () => makePdf(b.dataset.pdf)));

async function makePdf(kind) {
    validateAll();
    const list = targets(kind);
    if (!list.length) {
        if (kind !== 'current' || isEmptyContract(current())) {
            // 데이터가 없으면 현재 화면(빈 양식)을 그대로 저장
            list.push({ c: current(), i: state.cur });
            kind = 'current';
        }
    }
    const errCount = list.filter(({ c }) => c._v.status === 'error').length;
    if (errCount && !confirm(`규정 오류가 있는 계약 ${errCount}건이 포함되어 있습니다. 그래도 저장할까요?\n(오류 건을 빼려면 PDF 메뉴의 '오류 있는 건은 빼고 저장'을 체크하세요)`)) return;

    try {
        if (kind === 'zip') {
            const zip = new JSZip();
            for (let k = 0; k < list.length; k++) {
                showProgress(`PDF 만드는 중 (${k + 1}/${list.length})`, k / list.length);
                await tick();
                const pdf = newPdf();
                pdf.addImage(await renderPage(list[k].c), 'JPEG', 0, 0, 210, 297);
                let name = pdfName(list[k].c, list[k].i);
                if (zip.file(name)) name = name.replace(/\.pdf$/, `_${k + 1}.pdf`);
                zip.file(name, pdf.output('arraybuffer'));
            }
            showProgress('ZIP으로 묶는 중…', 1);
            const blob = await zip.generateAsync({ type: 'blob' });
            download(blob, `공동계약확인서_건별_${stamp()}.zip`);
        } else {
            const pdf = newPdf();
            for (let k = 0; k < list.length; k++) {
                showProgress(`PDF 만드는 중 (${k + 1}/${list.length})`, k / list.length);
                await tick();
                if (k > 0) pdf.addPage();
                pdf.addImage(await renderPage(list[k].c), 'JPEG', 0, 0, 210, 297);
            }
            const name = kind === 'current'
                ? (isEmptyContract(list[0].c) ? '공동계약확인서_빈양식.pdf' : pdfName(list[0].c, list[0].i))
                : `공동계약확인서_전체${list.length}건_${stamp()}.pdf`;
            download(pdf.output('blob'), name);
        }
        toast(`PDF ${kind === 'zip' ? `${list.length}개(ZIP)` : list.length > 1 ? `1개(${list.length}쪽)` : '1개'}를 저장했습니다.`);
    } catch (err) {
        console.error(err);
        toast('PDF를 만드는 중 문제가 생겼습니다. 새로고침 후 다시 시도해 주세요.', true);
    } finally {
        stage.innerHTML = '';
        hideProgress();
    }
}

/* ---------------- 전산반영 엑셀 (공동계약 업로드 양식) ---------------- */
// 업로드 양식의 '참조' 시트와 같은 표: [보험사코드, 보험사명, 보험분류]
const INSURERS = [
    ['48', 'ABL생명', '생명보험'], ['37', 'AIA생명', '생명보험'], ['39', 'DB생명', '생명보험'], ['55', 'IBK연금', '생명보험'],
    ['32', 'iM라이프', '생명보험'], ['38', 'KB라이프', '생명보험'], ['40', 'KDB생명', '생명보험'], ['47', 'NH농협생명', '생명보험'],
    ['34', '교보생명', '생명보험'], ['35', '동양생명', '생명보험'], ['44', '라이나생명', '생명보험'], ['42', '메트라이프', '생명보험'],
    ['30', '미래에셋생명', '생명보험'], ['36', '삼성생명', '생명보험'], ['45', '신한라이프', '생명보험'], ['50', '처브라이프', '생명보험'],
    ['56', '카디프생명', '생명보험'], ['46', '푸본현대생명', '생명보험'], ['57', '하나생명', '생명보험'], ['31', '한화생명', '생명보험'],
    ['28', '흥국생명', '생명보험'],
    ['33', 'AIG손보', '손해보험'], ['12', 'DB손보', '손해보험'], ['18', 'KB손보', '손해보험'], ['10', 'MG손보', '손해보험'],
    ['52', 'NH농협손보', '손해보험'], ['58', '라이나손보', '손해보험'], ['11', '롯데손보', '손해보험'], ['13', '메리츠화재', '손해보험'],
    ['15', '삼성화재', '손해보험'], ['54', '하나손보', '손해보험'], ['16', '한화손보', '손해보험'], ['20', '현대해상', '손해보험'],
    ['17', '흥국화재', '손해보험'],
];
const KIND_CODE = { '생명보험': '01', '손해보험': '02' };
// 이름 표기가 조금 달라도 찾도록 정리: 공백 제거, 소문자, 흔한 긴 이름 → 짧은 이름
function normInsurer(name) {
    return String(name || '').replace(/\s|\(주\)|㈜|주식회사/g, '').toLowerCase()
        .replace(/손해보험$/, '손보').replace(/해상화재보험$/, '해상').replace(/화재해상보험$/, '화재')
        .replace(/화재보험$/, '화재').replace(/해상보험$/, '해상').replace(/화재해상$/, '화재').replace(/해상화재$/, '해상').replace(/생명보험$/, '생명').replace(/^메트라이프생명$/, '메트라이프')
        .replace(/^농협/, 'nh농협').replace(/^nh(?!농협)/, 'nh농협');
}
const INSURER_MAP = {};
INSURERS.forEach(([code, name, kind]) => { INSURER_MAP[normInsurer(name)] = { code, name, kind }; });
function insurerCode(name) {
    if (isBlank(name)) return null;
    const key = normInsurer(name);
    if (INSURER_MAP[key]) return INSURER_MAP[key];
    // 숫자 코드를 직접 넣은 경우
    const byCode = INSURERS.find(([code]) => code === key.padStart(2, '0'));
    return byCode ? { code: byCode[0], name: byCode[1], kind: byCode[2] } : null;
}

$('#export-button').addEventListener('click', () => {
    validateAll();
    let list = state.list.filter(c => !isEmptyContract(c));
    if (!list.length) { toast('내보낼 계약이 없습니다.', true); return; }

    const errCount = list.filter(c => c._v.status === 'error').length;
    if (errCount && confirm(`규정 오류가 있는 계약이 ${errCount}건 있습니다.\n[확인] 오류 건은 빼고 내보내기\n[취소] 오류 건도 포함해서 내보내기`)) {
        list = list.filter(c => c._v.status !== 'error');
        if (!list.length) { toast('오류 없는 계약이 없어 내보내지 않았습니다.', true); return; }
    }

    const num = v => { const n = Number(String(v ?? '').replace(/[,%]/g, '')); return isBlank(v) || isNaN(n) ? (v ?? '') : n; };
    const strCell = v => ({ t: 's', v: String(v ?? ''), z: '@' });
    // 사원번호: 숫자면 숫자로, 앞자리가 0이거나 문자가 섞이면 글자 그대로
    const emp = v => { const t = String(v ?? '').trim(); return /^[1-9]\d*$/.test(t) ? Number(t) : t; };

    // 시트 '양식' — 업로드 양식과 같은 열 순서
    const header = ['보험종목', '보험사코드', '증권번호', '모집사원번호', '모집자 배분율'];
    for (let i = 1; i <= 5; i++) header.push(`공동모집자${i} 사원번호`, `배분율${i}`);
    header.push('WM센터 사원번호', 'WM센터 배분율');

    const noCode = [];
    const rows = list.map(c => {
        const ins = insurerCode(c.insurer);
        if (!ins) noCode.push(c.insurer || '(빈 보험사)');
        const m = c.members;
        const joints = m.slice(1).filter(x => !isBlank(x.empNo) || !isBlank(x.rate));
        const row = [
            ins ? strCell(KIND_CODE[ins.kind]) : strCell(''),
            ins ? strCell(ins.code) : strCell(''),
            String(c.policyNo ?? '').trim(),
            emp(m[0].empNo), num(m[0].rate),
        ];
        for (let i = 0; i < 5; i++) {
            const j = joints[i];
            row.push(j ? emp(j.empNo) : '', j && !isBlank(j.rate) ? num(j.rate) : '');
        }
        row.push('', '');
        return row;
    });

    const ws = XLSX.utils.aoa_to_sheet([header, ...rows]);
    ws['!cols'] = [7.5, 9, 27, 13.25, 13.25, 15.6, 6.4, 15.6, 6.4, 15.6, 6.4, 15.6, 6.4, 15.6, 6.4, 15.6, 13.25].map(w => ({ wch: w }));

    // 시트 '참조' — 업로드 양식에 있던 코드표 그대로
    const ref = [['보험종목', '', '', '보험사코드', '보험사명', '보험분류']];
    const kinds = [['01', '생보'], ['02', '손보'], ['03', '일반']];
    INSURERS.forEach(([code, name, kind], i) => {
        ref.push([kinds[i] ? strCell(kinds[i][0]) : '', kinds[i] ? kinds[i][1] : '', '', strCell(code), name, kind]);
    });
    const wsRef = XLSX.utils.aoa_to_sheet(ref);
    wsRef['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 1 } }];
    wsRef['!cols'] = [10.75, 9, 9, 9.6, 17.75, 9].map(w => ({ wch: w }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '양식');
    XLSX.utils.book_append_sheet(wb, wsRef, '참조');
    XLSX.writeFile(wb, `공동계약업로드양식_${stamp()}.xlsx`);

    const uniq = [...new Set(noCode)];
    if (uniq.length) toast(`${list.length}건을 내보냈습니다. 보험사코드를 못 찾은 보험사: ${uniq.join(', ')} — 엑셀에서 코드를 직접 입력해 주세요.`, true);
    else toast(`${list.length}건을 업로드 양식으로 내보냈습니다.`);
});

/* ---------------- 알림 ---------------- */
function toast(msg, isErr) {
    const t = document.createElement('div');
    t.className = `toast${isErr ? ' error' : ''}`;
    t.textContent = msg;
    $('#toasts').appendChild(t);
    setTimeout(() => t.remove(), isErr ? 6000 : 3500);
}

window.addEventListener('beforeunload', e => {
    if (state.list.some(c => !isEmptyContract(c))) { e.preventDefault(); e.returnValue = ''; }
});
window.addEventListener('resize', () => $$('input', docWrap).forEach(fitText));

/* ---------------- 시작 ---------------- */
state.list = [blankContract()];
renderAll();
});
