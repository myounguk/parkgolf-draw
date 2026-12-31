/* =========================================================
   파크골프 자동 조편성기 (parkgolf-draw)
   100% 무료 · 서버/API 키 없음 · 입력한 명단은 이 기기 안에서만 처리
   - 명단 붙여넣기(유연한 파싱) / 엑셀·CSV 불러오기(SheetJS 로컬 번들)
   - 제약 기반 자동 조편성: 같은 지역 금지 · 같은 학반 금지
   - 샷건 출발홀 자동 배정 / 순차 출발
   - parkgolf 스코어카드 `엑셀 대진표 불러오기` 양식 A 와 100% 호환 .xlsx 저장
   ========================================================= */
(function () {
  'use strict';

  const SCORECARD_URL = 'https://myounguk.github.io/parkgolf/';
  // 학번 앞 두 자리 → 학년 기준: 26학번 = 1학년, 25학번 = 2학년, 24학번 = 3학년
  const ENTRY_YEAR_YY = 26;

  /* ---------- 샘플 명단 (가상 인물 · 실제 개인정보 아님) ---------- */
  const SAMPLE_ROSTER = [
    '26 군위 김가온',
    '26 군위 이나래',
    '(1-군위) 박하람',
    '26 군위, 최도윤',
    '26 군위\t정서윤',
    '25 고령 윤하준',
    '25-고령, 장예린',
    '(2-고령) 임태오',
    '25 고령 신아름',
    '25 고령 권민서',
    '26 상주 황준호',
    '26 상주 서지호',
    '(1-상주) 문채원',
    '26 상주 조은우',
    '25 구미 배수아',
    '25 구미 강현우',
    '26-A 노아인',
    '26-A 유다인',
    '26-A 김서진',
    '25-B 박지안',
    '25-B 이로운',
    '25-B 최하율',
    '26-C 정하음',
    '26-C 한별',
    '26-C 구름',
    '25-D 겨울',
    '25-D 도담',
    '25-D 하늘'
  ].join('\n');

  /* ---------- 지역 목록 (경북·대구·경남·부산·울산 등 자주 쓰는 시·군) ---------- */
  const REGION_BASES = [
    '군위', '고령', '상주', '구미', '의성', '칠곡', '성주', '김천', '안동', '영천',
    '경산', '청도', '봉화', '영주', '문경', '예천', '울진', '영덕', '포항', '경주', '영양', '경북',
    '대구', '경남', '창원', '진주', '사천', '통영', '거제', '밀양', '양산', '김해', '함안',
    '창녕', '고성', '남해', '하동', '산청', '함양', '거창', '합천', '울산', '울주', '부산',
    '서울', '인천', '대전', '광주', '세종', '경기', '강원', '충북', '충남', '전북', '전남', '제주'
  ];
  const REGION_ALIAS = {
    '경상북도': '경북', '경상남도': '경남', '전라남도': '전남', '전라북도': '전북',
    '충청남도': '충남', '충청북도': '충북', '강원도': '강원', '강원특별자치도': '강원',
    '제주도': '제주', '제주특별자치도': '제주', '서울특별시': '서울', '부산광역시': '부산',
    '대구광역시': '대구', '인천광역시': '인천', '광주광역시': '광주', '대전광역시': '대전',
    '울산광역시': '울산', '세종특별자치시': '세종'
  };
  const REGION_SET = {};
  REGION_BASES.forEach(r => { REGION_SET[r] = true; });

  function canonicalRegion(tok) {
    const t = String(tok == null ? '' : tok).replace(/\s+/g, '');
    if (!t) return '';
    if (REGION_SET[t]) return t;
    if (REGION_ALIAS[t]) return REGION_ALIAS[t];
    const stripped = t.replace(/(특별자치도|특별자치시|특별시|광역시|시|군|구|도)$/, '');
    if (stripped && stripped !== t) {
      if (REGION_SET[stripped]) return stripped;
      if (REGION_ALIAS[stripped]) return REGION_ALIAS[stripped];
    }
    return '';
  }

  /* =========================================================
     1) 명단 파싱
     지원 예: `26 군위 박병후`, `25-C, 김정열`, `26-A\t최성엽`,
              `(1-군위)박병후`, `박병후(1-군위)`, `군위 박병후`, `A반 홍길동`
     ========================================================= */
  const HEADER_WORDS = /^(번호|연번|no|no\.|성명|이름|성함|학반|소속|지역|명단|순번|학교|학년|반|조|조별|출발홀|출발시간|비고|class|name|group)$/i;

  function assignName(ctx, t) {
    const s = String(t || '').trim();
    if (!s) return;
    if (/^[가-힣]{1,5}$/.test(s) || /^[A-Za-z]{2,12}$/.test(s)) ctx.nameParts.push(s);
  }

  function applyToken(ctx, tokRaw) {
    const t = String(tokRaw || '').trim();
    if (!t) return;
    let m;

    // 1) 학년 + 지역/반 결합: 1-군위, 2-C, 1-A반
    m = t.match(/^([1-6])\s*[-–_]\s*([가-힣]{1,5}|[A-Za-z])\s*(반)?$/);
    if (m) {
      ctx.grade = Number(m[1]);
      const rest = m[2];
      if (/^[A-Za-z]$/.test(rest)) {
        ctx.ban = rest.toUpperCase();
        if (m[3]) ctx.banWithWord = true;
      } else {
        const rk = canonicalRegion(rest);
        if (rk) { ctx.region = rest; ctx.regionKey = rk; } else assignName(ctx, rest);
      }
      return;
    }

    // 2) 연도 두 자리 + 반/지역: 26-A, 26A반, 25-고령, 26군위
    m = t.match(/^(2\d)\s*[-–_]?\s*([A-Za-z]|[가-힣]{1,5})\s*(반)?$/);
    if (m) {
      ctx.year = m[1];
      const rest = m[2];
      if (/^[A-Za-z]$/.test(rest)) {
        ctx.ban = rest.toUpperCase();
        if (m[3]) ctx.banWithWord = true;
        return;
      }
      const rk = canonicalRegion(rest);
      if (rk) { ctx.region = rest; ctx.regionKey = rk; return; }
      assignName(ctx, rest);
      return;
    }

    // 3) 연도 두 자리 단독: 26 / 25
    if (/^2\d$/.test(t) && ctx.year === null) { ctx.year = t; return; }

    // 4) "1학년"
    m = t.match(/^([1-6])학년$/);
    if (m) { ctx.grade = Number(m[1]); return; }

    // 5) 반: A, a, A반
    m = t.match(/^([A-Ha-h])반?$/);
    if (m) { ctx.ban = m[1].toUpperCase(); if (/반$/.test(t)) ctx.banWithWord = true; return; }

    // 6) 숫자반: 3반
    m = t.match(/^([1-9])반$/);
    if (m) { ctx.ban = m[1] + '반'; return; }

    // 7) 반 + 학년: a2, B1
    m = t.match(/^([A-Ha-h])([1-6])$/);
    if (m) {
      ctx.ban = m[1].toUpperCase();
      if (ctx.grade === null) ctx.grade = Number(m[2]);
      return;
    }

    // 8) 지역 (군위, 고령, 상주, 구미, 창원시, 경북 ...)
    const rk = canonicalRegion(t);
    if (rk) { ctx.region = t; ctx.regionKey = rk; return; }

    // 9) 숫자만 (명단 번호 등) → 무시
    if (/^[\d.\-_~]+$/.test(t)) return;

    // 10) 이름
    assignName(ctx, t);
  }

  function parseRosterLine(rawLine) {
    let s = String(rawLine == null ? '' : rawLine).replace(/\u00a0/g, ' ').trim();
    if (!s) return null;

    // 앞머리 번호·기호 제거: "1. ", "1) ", "① ", "- ", "• "
    let prev;
    do {
      prev = s;
      s = s.replace(/^(?:[-*•·▶▷●○◆◇★]|\[\d{1,3}\]|\(\d{1,3}\)|\d{1,3}[.)]|[①-⑳])\s*/, '').trim();
    } while (s !== prev);
    if (!s) return null;

    // 한 줄 전체가 머리글(번호 성명 학반 ...)이면 건너뜀
    const probe = s.split(/[\s,\t|/]+/).filter(Boolean);
    if (probe.length && probe.every(t => HEADER_WORDS.test(t))) return null;

    const ctx = { grade: null, year: null, region: '', regionKey: '', ban: '', banWithWord: false, nameParts: [] };

    // 괄호 안 내용 분리: (1-군위)박병후, 박병후(1-군위), 홍길동(군위)
    const parens = [];
    s = s.replace(/[\(（]([^\)）]*)[\)）]/g, (m0, inner) => { parens.push(inner); return ' '; });

    const tokens = s.split(/[\s,\t|/]+/).filter(Boolean);
    tokens.forEach(tok => applyToken(ctx, tok));
    parens.forEach(inner => {
      String(inner).split(/[\s,\t|/]+/).filter(Boolean).forEach(tok => applyToken(ctx, tok));
    });

    if (!ctx.nameParts.length) return null;
    const name = ctx.nameParts.join('');

    let grade = ctx.grade;
    let year = ctx.year;
    if (grade === null && year !== null) {
      const g = ENTRY_YEAR_YY - Number(year) + 1;
      if (g >= 1 && g <= 6) grade = g;
    }
    if (year === null && grade !== null) {
      const yy = ENTRY_YEAR_YY - grade + 1;
      if (yy >= 0) year = String(yy).padStart(2, '0');
    }

    // 학반 표시 문자열
    const yearTxt = year ? String(year) : '';
    let classLabel = '';
    if (yearTxt && ctx.ban && !ctx.region) {
      classLabel = yearTxt + '-' + ctx.ban + (ctx.banWithWord ? '반' : '');
    } else if (yearTxt && ctx.region && ctx.ban) {
      classLabel = yearTxt + ' ' + ctx.region + ' ' + ctx.ban;
    } else if (yearTxt && ctx.region) {
      classLabel = yearTxt + ' ' + ctx.region;
    } else if (ctx.ban && ctx.region) {
      classLabel = ctx.region + ' ' + ctx.ban;
    } else if (ctx.ban) {
      classLabel = ctx.ban + '반';
    } else if (ctx.region) {
      classLabel = ctx.region;
    } else if (yearTxt) {
      classLabel = yearTxt;
    }

    // 대진표 성명 표시: (학년-지역)이름  또는  (학년-반)이름
    const tag = ctx.region || ctx.ban;
    let displayName = name;
    if (tag && grade) displayName = '(' + grade + '-' + tag + ')' + name;
    else if (tag) displayName = '(' + tag + ')' + name;

    return {
      raw: String(rawLine),
      name: name,
      grade: grade,
      year: yearTxt,
      region: ctx.region,
      regionKey: ctx.regionKey,
      ban: ctx.ban,
      banKey: ctx.ban || '',
      classLabel: classLabel,
      displayName: displayName
    };
  }

  function parseRosterText(text) {
    const players = [];
    const skipped = [];
    String(text == null ? '' : text).split(/\r?\n/).forEach((line, i) => {
      const raw = line.trim();
      if (!raw) return;
      const p = parseRosterLine(raw);
      if (p) { p.id = 'p' + players.length; p.lineNo = i + 1; players.push(p); }
      else skipped.push({ raw: raw, lineNo: i + 1 });
    });
    return { players: players, skipped: skipped };
  }

  /* =========================================================
     2) 제약 기반 조편성
     ========================================================= */
  function banLabel(k) {
    return /반$/.test(k) ? k : k + '반';
  }

  function buildGroupSizes(n, mode) {
    if (n <= 0) return [];
    if (n <= 4) return [n];
    let g = mode === '3' ? Math.max(1, Math.floor(n / 3)) : Math.ceil(n / 4);
    while (Math.ceil(n / g) > 4) g++;
    g = Math.min(g, n);
    const base = Math.floor(n / g);
    const rem = n % g;
    const sizes = [];
    for (let i = 0; i < g; i++) sizes.push(base + (i < rem ? 1 : 0));
    return sizes;
  }

  function conflictPairs(members, opts) {
    let pairs = 0;
    if (opts.noRegion) {
      const cnt = Object.create(null);
      for (let i = 0; i < members.length; i++) {
        const k = members[i].regionKey;
        if (k) cnt[k] = (cnt[k] || 0) + 1;
      }
      for (const k in cnt) if (cnt[k] > 1) pairs += cnt[k] * (cnt[k] - 1) / 2;
    }
    if (opts.noClass) {
      const cnt = Object.create(null);
      for (let i = 0; i < members.length; i++) {
        const k = members[i].banKey;
        if (k) cnt[k] = (cnt[k] || 0) + 1;
      }
      for (const k in cnt) if (cnt[k] > 1) pairs += cnt[k] * (cnt[k] - 1) / 2;
    }
    return pairs;
  }

  function totalConflicts(groups, opts) {
    let t = 0;
    for (let i = 0; i < groups.length; i++) t += conflictPairs(groups[i], opts);
    return t;
  }

  function groupDupDetails(members, opts) {
    const out = [];
    if (opts.noRegion) {
      const cnt = Object.create(null);
      const disp = Object.create(null);
      members.forEach(p => {
        if (!p.regionKey) return;
        cnt[p.regionKey] = (cnt[p.regionKey] || 0) + 1;
        if (!disp[p.regionKey]) disp[p.regionKey] = p.region || p.regionKey;
      });
      Object.keys(cnt).forEach(k => { if (cnt[k] > 1) out.push(disp[k] + ' ' + cnt[k] + '명'); });
    }
    if (opts.noClass) {
      const cnt = Object.create(null);
      members.forEach(p => { if (p.banKey) cnt[p.banKey] = (cnt[p.banKey] || 0) + 1; });
      Object.keys(cnt).forEach(k => { if (cnt[k] > 1) out.push(banLabel(k) + ' ' + cnt[k] + '명'); });
    }
    return out;
  }

  function addConflictCount(members, p, opts) {
    let c = 0;
    for (let i = 0; i < members.length; i++) {
      const m = members[i];
      if (opts.noRegion && p.regionKey && m.regionKey === p.regionKey) c++;
      if (opts.noClass && p.banKey && m.banKey === p.banKey) c++;
    }
    return c;
  }

  function conflictsWithAny(members, p, opts) {
    for (let i = 0; i < members.length; i++) {
      const m = members[i];
      if (m === p) continue;
      if (opts.noRegion && p.regionKey && m.regionKey === p.regionKey) return true;
      if (opts.noClass && p.banKey && m.banKey === p.banKey) return true;
    }
    return false;
  }

  // 무작위 그리디: 어려운 사람(같은 지역·학반 인원이 많은 사람)부터 배치
  function randomGreedy(players, sizes, opts) {
    const groups = sizes.map(s => ({ size: s, members: [] }));
    const regionTotal = Object.create(null);
    const banTotal = Object.create(null);
    players.forEach(p => {
      if (p.regionKey) regionTotal[p.regionKey] = (regionTotal[p.regionKey] || 0) + 1;
      if (p.banKey) banTotal[p.banKey] = (banTotal[p.banKey] || 0) + 1;
    });
    const order = players.map(p => ({
      p: p,
      w: (p.regionKey ? regionTotal[p.regionKey] : 0) + (p.banKey ? banTotal[p.banKey] : 0) + Math.random() * 1.5
    })).sort((a, b) => b.w - a.w);

    for (let oi = 0; oi < order.length; oi++) {
      const p = order[oi].p;
      let bestGi = -1;
      let bestScore = -Infinity;
      for (let gi = 0; gi < groups.length; gi++) {
        const g = groups[gi];
        if (g.members.length >= g.size) continue;
        if (addConflictCount(g.members, p, opts) !== 0) continue;
        const score = (g.size - g.members.length) + Math.random() * 0.8;
        if (score > bestScore) { bestScore = score; bestGi = gi; }
      }
      if (bestGi < 0) {
        // 어쩔 수 없이 충돌 → 추가 충돌이 가장 적은 조
        let worstScore = Infinity;
        for (let gi = 0; gi < groups.length; gi++) {
          const g = groups[gi];
          if (g.members.length >= g.size) continue;
          const score = addConflictCount(g.members, p, opts) * 10 + Math.random();
          if (score < worstScore) { worstScore = score; bestGi = gi; }
        }
      }
      if (bestGi < 0) bestGi = 0;
      groups[bestGi].members.push(p);
    }
    return groups.map(g => g.members);
  }

  // 충돌이 남아 있으면 사람을 서로 맞바꿔 가며 충돌을 줄인다 (지역 최적화)
  function repairBySwaps(groups, opts, maxIter) {
    let cur = totalConflicts(groups, opts);
    for (let it = 0; it < maxIter && cur > 0; it++) {
      const badIdx = [];
      for (let i = 0; i < groups.length; i++) if (conflictPairs(groups[i], opts) > 0) badIdx.push(i);
      if (!badIdx.length) break;
      const ai = badIdx[Math.floor(Math.random() * badIdx.length)];
      const gA = groups[ai];
      const involved = gA.filter(p => conflictsWithAny(gA, p, opts));
      if (!involved.length) break;
      const p = involved[Math.floor(Math.random() * involved.length)];
      const beforeA = conflictPairs(gA, opts);

      let best = null;
      for (let bi = 0; bi < groups.length; bi++) {
        if (bi === ai) continue;
        const gB = groups[bi];
        const beforeB = conflictPairs(gB, opts);
        for (let j = 0; j < gB.length; j++) {
          const q = gB[j];
          if (q === p) continue;
          const newA = gA.map(x => (x === p ? q : x));
          const newB = gB.map(x => (x === q ? p : x));
          const delta = conflictPairs(newA, opts) + conflictPairs(newB, opts) - beforeA - beforeB;
          if (delta < 0 && (!best || delta < best.delta || (delta === best.delta && Math.random() < 0.3))) {
            best = { bi: bi, j: j, delta: delta };
          }
        }
      }
      if (!best) break; // 더 줄일 수 없는 지역 최적 → 다음 시도에서 다시
      const gB = groups[best.bi];
      const q = gB[best.j];
      gA[gA.indexOf(p)] = q;
      gB[best.j] = p;
      cur += best.delta;
    }
    return cur;
  }

  function groupSignature(groups) {
    return groups.map(g => g.map(p => p.id).sort().join(',')).slice().sort().join('|');
  }

  function drawGroups(players, opts, avoidSig) {
    const sizes = buildGroupSizes(players.length, opts.sizeMode);
    const limit = opts.attempts || 300;
    let best = null;
    let bestConf = Infinity;
    let tries = 0;
    let stale = 0;
    let avoid = avoidSig || '';
    for (let t = 0; t < limit; t++) {
      tries++;
      const groups = randomGreedy(players, sizes, opts);
      let conf = totalConflicts(groups, opts);
      if (conf > 0) conf = repairBySwaps(groups, opts, 220);
      if (conf < bestConf) {
        bestConf = conf;
        best = groups.map(g => g.slice());
        stale = 0;
      } else {
        stale++;
      }
      if (bestConf === 0 && groupSignature(best) !== avoid) break;
      if (bestConf === 0 && t >= 8) break; // 피하려던 배치와 같을 때만 몇 번 더 시도
      if (stale >= 80) break;
    }
    return { groups: best, conflicts: bestConf, tries: tries, sizes: sizes };
  }

  /* =========================================================
     3) 출발홀·출발시간 배정
     ========================================================= */
  function parseTimeToMin(str) {
    const m = String(str || '').match(/^(\d{1,2}):(\d{2})$/);
    if (!m) return 7 * 60 + 30;
    return Number(m[1]) * 60 + Number(m[2]);
  }
  function fmtMin(mins) {
    let mm = ((mins % 1440) + 1440) % 1440;
    return String(Math.floor(mm / 60)).padStart(2, '0') + ':' + String(mm % 60).padStart(2, '0');
  }

  function assignStartSlots(groupCount, cfg) {
    const slots = [];
    const courses = ['A', 'B', 'C', 'D'];
    const baseTime = parseTimeToMin(cfg.startTime || '07:30');

    if (cfg.startMode === 'sequential') {
      const interval = Number(cfg.seqInterval) || 7;
      for (let i = 0; i < groupCount; i++) {
        slots.push({ hole: 'A1', time: fmtMin(baseTime + i * interval) });
      }
      return slots;
    }

    let ci = courses.indexOf(String(cfg.startCourse || 'A').toUpperCase());
    if (ci < 0) ci = 0;
    let hole = Number(cfg.startHole) || 1;
    let sub = 1;
    const per = Number(cfg.perHole) === 2 ? 2 : 1;
    const timeText = fmtMin(baseTime);
    for (let i = 0; i < groupCount; i++) {
      const course = courses[ci];
      slots.push({ hole: per === 2 ? course + '-' + hole + '-' + sub : course + hole, time: timeText });
      if (per === 2 && sub < 2) {
        sub++;
      } else {
        sub = 1;
        hole++;
        if (hole > 9) { hole = 1; ci = (ci + 1) % 4; }
      }
    }
    return slots;
  }

  /* =========================================================
     4) 엑셀(.xlsx) — parkgolf 스코어카드 `엑셀 대진표 불러오기` 양식 A 와 100% 호환
        헤더: 조별 | 출발홀 | 출발시간 | 학반 | 성 명
        조별·출발홀·출발시간은 조 인원수만큼 세로 병합
     ========================================================= */
  function cleanGroupName(name) {
    return String(name || '').replace(/[\\\/\?\*\[\]:]/g, '').replace(/\s+/g, ' ').trim();
  }

  function makeSheetName(groupName) {
    const clean = cleanGroupName(groupName);
    let name = '대진표_조편성' + (clean ? '_' + clean : '');
    if (name.length > 31) name = name.slice(0, 31);
    return name.replace(/_+$/, '');
  }

  function makeExcelFileName(cfg) {
    const clean = cleanGroupName(cfg && cfg.groupName).replace(/\s+/g, '_');
    const d = new Date();
    const stamp = d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0');
    return '대진표_' + (clean || '조편성') + '_' + stamp + '.xlsx';
  }

  function buildWorkbook(groupsView, cfg) {
    const aoa = [['조별', '출발홀', '출발시간', '학반', '성 명']];
    const merges = [];
    let r = 1;
    groupsView.forEach(g => {
      const start = r;
      g.members.forEach((p, i) => {
        aoa.push([
          i === 0 ? g.label : '',
          i === 0 ? g.hole : '',
          i === 0 ? g.time : '',
          p.classLabel || '',
          p.displayName || p.name || ''
        ]);
        r++;
      });
      const end = r - 1;
      if (end > start) {
        [0, 1, 2].forEach(c => merges.push({ s: { r: start, c: c }, e: { r: end, c: c } }));
      }
    });
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    ws['!merges'] = merges;
    ws['!cols'] = [{ wch: 9 }, { wch: 11 }, { wch: 11 }, { wch: 13 }, { wch: 18 }];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, makeSheetName(cfg && cfg.groupName));
    return wb;
  }

  /* =========================================================
     5) 화면(UI)
     ========================================================= */
  const $ = id => document.getElementById(id);
  const state = {
    players: [],
    skipped: [],
    groupsView: null,
    drawnConfig: null,
    conflicts: 0,
    tries: 0
  };

  function toast(msg) {
    const el = $('toast');
    if (!el) return;
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(el._t);
    el._t = setTimeout(() => el.classList.remove('show'), 2200);
  }

  function escapeHtml(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  }

  function activeSeg(id) {
    const wrap = $(id);
    const b = wrap && wrap.querySelector('button.active');
    return b ? b.dataset.value : '';
  }

  function setSeg(id, value) {
    const wrap = $(id);
    if (!wrap) return;
    wrap.querySelectorAll('button').forEach(b => {
      const on = b.dataset.value === String(value);
      b.classList.toggle('active', on);
      b.setAttribute('aria-pressed', on ? 'true' : 'false');
    });
  }

  function readConfig() {
    return {
      noRegion: $('optNoRegion').checked,
      noClass: $('optNoClass').checked,
      sizeMode: activeSeg('segSizeMode') || '4',
      startMode: activeSeg('segStartMode') || 'shotgun',
      startCourse: $('startCourse').value,
      startHole: Number($('startHole').value) || 1,
      perHole: Number($('perHole').value) === 2 ? 2 : 1,
      seqInterval: Number($('seqInterval').value) || 7,
      startTime: $('startTime').value || '07:30',
      groupName: activeSeg('segGroupName') || ($('groupName').value || '').trim()
    };
  }

  /* ---------- 명단 입력 → 파싱 ---------- */
  function onRosterInput() {
    const text = $('rosterInput').value;
    const res = parseRosterText(text);
    state.players = res.players;
    state.skipped = res.skipped;
    renderParsed();
    const btn = $('btnDraw');
    if (btn) btn.disabled = state.players.length === 0;
  }

  function renderParsed() {
    const players = state.players;
    const skipped = state.skipped;
    const sumEl = $('parseSummary');
    const skipEl = $('skippedNote');
    const listWrap = $('parsedListWrap');
    const listEl = $('parsedList');

    if (!players.length) {
      sumEl.hidden = false;
      sumEl.className = 'parse-summary warn';
      sumEl.innerHTML = $('rosterInput').value.trim()
        ? '⚠️ 명단을 알아보지 못했어요. 한 줄에 한 명씩 <b>지역/학반 이름</b> 순서로 적어 주세요.<small>예: 26 군위 김가온 · 25-C, 박지안 · (1-고령) 윤하준</small>'
        : '명단을 입력하거나 <b>🧪 샘플 명단 채우기</b>를 눌러 보세요.';
      skipEl.hidden = true;
      listWrap.hidden = true;
      listEl.innerHTML = '';
      return;
    }

    const regionKeys = [];
    const banKeys = [];
    players.forEach(p => {
      if (p.regionKey && regionKeys.indexOf(p.regionKey) < 0) regionKeys.push(p.regionKey);
      if (p.banKey && banKeys.indexOf(p.banKey) < 0) banKeys.push(p.banKey);
    });

    const parts = ['✅ <b>' + players.length + '명</b> 인식'];
    if (regionKeys.length) parts.push('지역 ' + regionKeys.length + '종 <small style="display:inline;opacity:.8">(' + regionKeys.join('·') + ')</small>');
    if (banKeys.length) parts.push('학반 ' + banKeys.length + '종 <small style="display:inline;opacity:.8">(' + banKeys.map(banLabel).join('·') + ')</small>');

    sumEl.hidden = false;
    sumEl.className = 'parse-summary';
    sumEl.innerHTML = parts.join(' · ');

    if (skipped.length) {
      skipEl.hidden = false;
      skipEl.textContent = '⚠️ ' + skipped.length + '줄은 명단으로 읽지 못해 건너뛰었어요: ' + skipped.slice(0, 2).map(s => '"' + s.raw + '"').join(', ') + (skipped.length > 2 ? ' 외' : '');
    } else {
      skipEl.hidden = true;
      skipEl.textContent = '';
    }

    listWrap.hidden = false;
    listEl.innerHTML = players.map((p, i) => {
      const tags = [];
      if (p.classLabel) tags.push('<span class="tag tag-class">' + escapeHtml(p.classLabel) + '</span>');
      if (p.region) tags.push('<span class="tag tag-region">지역 ' + escapeHtml(p.region) + '</span>');
      if (p.banKey) tags.push('<span class="tag tag-class">' + escapeHtml(banLabel(p.banKey)) + '</span>');
      if (p.grade) tags.push('<span class="tag tag-grade">' + p.grade + '학년</span>');
      if (!p.classLabel && !p.region && !p.banKey) tags.push('<span class="tag tag-none">지역·학반 없음</span>');
      return '<li><span class="pl-no">' + (i + 1) + '</span><span class="pl-name">' + escapeHtml(p.name) + '</span>' + tags.join(' ') + '</li>';
    }).join('');
  }

  /* ---------- 명단 파일(엑셀/CSV) 불러오기 ---------- */
  function workbookToRosterText(wb) {
    const lines = [];
    (wb.SheetNames || []).forEach(sheetName => {
      const ws = wb.Sheets[sheetName];
      if (!ws) return;
      let rows;
      try {
        rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false, blankrows: false });
      } catch (e) { return; }
      if (!rows || !rows.length) return;

      // 1~10행 안에서 머리글(성명/이름/학반/지역 ...) 찾기
      let headerRow = -1;
      for (let r = 0; r < Math.min(rows.length, 10); r++) {
        const cells = (rows[r] || []).map(c => String(c == null ? '' : c).replace(/\s+/g, '').toLowerCase());
        if (cells.some(c => /성명|이름|성함|name|선수/.test(c))) { headerRow = r; break; }
      }
      const startRow = headerRow >= 0 ? headerRow + 1 : 0;
      for (let r = startRow; r < rows.length; r++) {
        const cells = (rows[r] || []).map(c => String(c == null ? '' : c).replace(/\u00a0/g, ' ').trim()).filter(Boolean);
        if (!cells.length) continue;
        lines.push(cells.join(' '));
      }
    });
    return lines.join('\n');
  }

  function handleRosterFile(file) {
    if (!file) return;
    if (!/\.(xlsx|xls|csv)$/i.test(file.name || '')) {
      toast('엑셀(.xlsx, .xls) 또는 .csv 파일만 불러올 수 있어요.');
      return;
    }
    if (typeof XLSX === 'undefined') {
      toast('엑셀 읽기 기능을 불러오지 못했어요. 인터넷 연결 후 새로고침해 주세요.');
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const buf = reader.result;
        let wb;
        if (/\.csv$/i.test(file.name)) {
          let text;
          try { text = new TextDecoder('utf-8', { fatal: true }).decode(buf); }
          catch (e1) {
            try { text = new TextDecoder('euc-kr').decode(buf); }
            catch (e2) { text = new TextDecoder('utf-8').decode(buf); }
          }
          wb = XLSX.read(String(text || '').replace(/^\uFEFF/, ''), { type: 'string' });
        } else {
          wb = XLSX.read(buf, { type: 'array' });
        }
        const text = workbookToRosterText(wb);
        if (!text.trim()) { toast('파일에서 명단을 찾지 못했어요.'); return; }
        $('rosterInput').value = text;
        onRosterInput();
        toast('📂 ' + file.name + ' — ' + state.players.length + '명 인식!');
      } catch (err) {
        console.error('명단 파일 불러오기 실패:', err);
        toast('파일을 열지 못했어요. 다른 파일로 시도해 주세요.');
      }
    };
    reader.onerror = () => toast('파일을 읽지 못했어요.');
    reader.readAsArrayBuffer(file);
  }

  /* ---------- 조편성 실행 ---------- */
  function runDraw(isReshuffle) {
    if (!state.players.length) { toast('먼저 명단을 입력해 주세요.'); return; }
    const cfg = readConfig();
    const opts = { noRegion: cfg.noRegion, noClass: cfg.noClass, sizeMode: cfg.sizeMode, attempts: 300 };
    const avoid = (isReshuffle && state.groupsView) ? groupSignature(state.groupsView.map(g => g.members)) : '';
    const res = drawGroups(state.players, opts, avoid);
    const slots = assignStartSlots(res.groups.length, cfg);
    state.groupsView = res.groups.map((members, i) => ({
      label: (i + 1) + '조',
      hole: slots[i].hole,
      time: slots[i].time,
      members: members,
      dups: groupDupDetails(members, opts)
    }));
    state.drawnConfig = cfg;
    state.drawnOpts = opts;
    state.conflicts = res.conflicts;
    state.tries = res.tries;

    renderResult();
    const sec = $('resultSection');
    const wasHidden = sec.hidden;
    sec.hidden = false;
    if (isReshuffle) toast('🔀 다시 섞었어요!');
    if (wasHidden) {
      requestAnimationFrame(() => { try { sec.scrollIntoView({ behavior: 'smooth', block: 'start' }); } catch (e) {} });
    }
  }

  function renderResult() {
    const gv = state.groupsView || [];
    const cfg = state.drawnConfig || {};
    const totalPlayers = gv.reduce((s, g) => s + g.members.length, 0);
    const ok = state.conflicts === 0;

    const sum = $('resultSummary');
    sum.className = 'result-summary' + (ok ? '' : ' conflict');
    sum.innerHTML =
      '<span class="rs-big">총 ' + totalPlayers + '명</span><span class="rs-sep">·</span>' +
      '<span class="rs-big">' + gv.length + '개 조</span><span class="rs-sep">·</span>' +
      '<span class="rs-big">' + (ok ? '충돌 0건 ✅' : '⚠️ 중복 ' + state.conflicts + '건') + '</span>';

    const note = $('resultNote');
    if (ok) {
      const conds = [];
      if (cfg.noRegion) conds.push('같은 지역 금지');
      if (cfg.noClass) conds.push('같은 학반 금지');
      note.hidden = false;
      note.className = 'result-note';
      note.textContent = (conds.length ? conds.join(' · ') + ' 조건을 모두 지켰어요.' : '조건 없이 무작위로 나눴어요.')
        + (cfg.startMode === 'sequential' ? ' 순차 출발(A1, ' + cfg.seqInterval + '분 간격).' : ' 샷건 출발홀 자동 배정.');
    } else {
      note.hidden = false;
      note.className = 'result-note warn';
      note.textContent = '⚠️ 인원 구성상 같은 지역·학반을 한 조에 넣을 수밖에 없어요. 중복 표시된 조를 확인하고, 조건을 끄거나 명단을 조정해 보세요.';
    }

    $('groupCards').innerHTML = gv.map(g => {
      const hasConflict = g.dups.length > 0;
      return '' +
        '<article class="group-card' + (hasConflict ? ' has-conflict' : '') + '">' +
          '<header class="group-head">' +
            '<span class="group-no">' + escapeHtml(g.label) + '</span>' +
            '<span class="group-chips">' +
              '<span class="chip chip-hole">출발홀 <b>' + escapeHtml(g.hole) + '</b></span>' +
              '<span class="chip chip-time">출발 <b>' + escapeHtml(g.time) + '</b></span>' +
            '</span>' +
          '</header>' +
          '<ul class="members">' +
            g.members.map((p, i) =>
              '<li class="member">' +
                '<span class="member-no">' + (i + 1) + '</span>' +
                '<span class="member-main">' +
                  '<span class="member-name">' + escapeHtml(p.name) + '</span>' +
                  (p.classLabel ? '<span class="member-class">' + escapeHtml(p.classLabel) + '</span>' : '') +
                '</span>' +
              '</li>'
            ).join('') +
          '</ul>' +
          (hasConflict ? '<div class="conflict-badge">⚠️ 중복 확인 (' + escapeHtml(g.dups.join(', ')) + ')</div>' : '') +
        '</article>';
    }).join('');
  }

  /* ---------- 엑셀 저장 ---------- */
  function exportExcel() {
    if (!state.groupsView || !state.groupsView.length) { toast('먼저 조편성을 실행해 주세요.'); return; }
    try {
      const wb = buildWorkbook(state.groupsView, state.drawnConfig);
      const data = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([data], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const fname = makeExcelFileName(state.drawnConfig);
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = fname;
      a.style.display = 'none';
      document.body.appendChild(a);
      a.click();
      setTimeout(() => {
        try { document.body.removeChild(a); URL.revokeObjectURL(url); } catch (e) {}
      }, 2000);
      toast('📥 ' + fname);
    } catch (err) {
      console.error('엑셀 저장 실패:', err);
      toast('엑셀 저장 중 문제가 생겼어요.');
    }
  }

  /* ---------- 카톡 공유용 텍스트 ---------- */
  function buildShareText() {
    const gv = state.groupsView || [];
    const cfg = state.drawnConfig || {};
    const total = gv.reduce((s, g) => s + g.members.length, 0);
    const lines = [];
    lines.push('⛳ ' + (cfg.groupName || '조편성') + ' (총 ' + total + '명 · ' + gv.length + '개 조)');
    gv.forEach(g => {
      lines.push('');
      lines.push('■ ' + g.label + ' · 출발홀 ' + g.hole + ' · ' + g.time);
      g.members.forEach((p, i) => {
        lines.push((i + 1) + '. ' + p.name + (p.classLabel ? ' (' + p.classLabel + ')' : ''));
      });
      if (g.dups && g.dups.length) lines.push('⚠️ 중복 확인: ' + g.dups.join(', '));
    });
    return lines.join('\n');
  }

  async function copyShareText() {
    if (!state.groupsView || !state.groupsView.length) { toast('먼저 조편성을 실행해 주세요.'); return; }
    const text = buildShareText();
    let ok = false;
    try {
      if (navigator.clipboard && window.isSecureContext) {
        await navigator.clipboard.writeText(text);
        ok = true;
      }
    } catch (e) { ok = false; }
    if (!ok) {
      try {
        const ta = document.createElement('textarea');
        ta.value = text;
        ta.setAttribute('readonly', '');
        ta.style.position = 'fixed';
        ta.style.top = '-1000px';
        ta.style.opacity = '0';
        document.body.appendChild(ta);
        ta.select();
        ta.setSelectionRange(0, text.length);
        ok = document.execCommand('copy');
        document.body.removeChild(ta);
      } catch (e2) { ok = false; }
    }
    toast(ok ? '📋 카톡용 텍스트를 복사했어요!' : '복사가 안 됐어요. 길게 눌러 직접 복사해 주세요.');
  }

  /* ---------- 이벤트 연결 ---------- */
  function bindEvents() {
    let parseTimer = null;
    $('rosterInput').addEventListener('input', () => {
      clearTimeout(parseTimer);
      parseTimer = setTimeout(onRosterInput, 100);
    });

    $('btnSample').addEventListener('click', () => {
      $('rosterInput').value = SAMPLE_ROSTER;
      onRosterInput();
      toast('🧪 샘플 명단 28명을 채웠어요!');
    });

    $('btnClearRoster').addEventListener('click', () => {
      $('rosterInput').value = '';
      onRosterInput();
      $('resultSection').hidden = true;
      state.groupsView = null;
    });

    $('btnRosterFile').addEventListener('click', () => {
      const inp = $('rosterFileInput');
      if (inp) inp.click();
    });
    $('rosterFileInput').addEventListener('change', e => {
      const f = e.target.files && e.target.files[0];
      if (f) handleRosterFile(f);
      e.target.value = '';
    });

    // 세그먼트 버튼
    $('segSizeMode').addEventListener('click', e => {
      const b = e.target.closest('button');
      if (!b) return;
      setSeg('segSizeMode', b.dataset.value);
    });
    $('segStartMode').addEventListener('click', e => {
      const b = e.target.closest('button');
      if (!b) return;
      setSeg('segStartMode', b.dataset.value);
      const mode = b.dataset.value;
      $('shotgunOpts').hidden = mode !== 'shotgun';
      $('seqOpts').hidden = mode !== 'sequential';
    });
    // 그룹·조 이름 8개 버튼(2×4) — 선택값을 숨김 입력에 저장해 시트 이름·파일명·카톡 헤더에 그대로 반영
    $('segGroupName').addEventListener('click', e => {
      const b = e.target.closest('button');
      if (!b) return;
      setSeg('segGroupName', b.dataset.value);
      $('groupName').value = b.dataset.value;
    });

    $('btnDraw').addEventListener('click', () => runDraw(false));
    $('btnReshuffle').addEventListener('click', () => runDraw(true));
    $('btnExcel').addEventListener('click', exportExcel);
    $('btnCopyText').addEventListener('click', copyShareText);

    if ('serviceWorker' in navigator) {
      window.addEventListener('load', () => {
        navigator.serviceWorker.register('./sw.js').catch(() => {});
      });
    }
  }

  function init() {
    bindEvents();
    onRosterInput();
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();

  // 검증용 공개 (앱 내부 동작에는 영향 없음)
  window.ParkgolfDraw = {
    parseRosterLine: parseRosterLine,
    parseRosterText: parseRosterText,
    buildGroupSizes: buildGroupSizes,
    conflictPairs: conflictPairs,
    groupDupDetails: groupDupDetails,
    drawGroups: drawGroups,
    assignStartSlots: assignStartSlots,
    buildWorkbook: buildWorkbook,
    makeSheetName: makeSheetName,
    buildShareText: buildShareText,
    SAMPLE_ROSTER: SAMPLE_ROSTER
  };
})();
