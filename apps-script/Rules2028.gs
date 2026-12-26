/**
 * Rules2028.gs — 2028 대입 규칙 탭 4개를 AI 프롬프트에 붙이는 도우미
 *
 * 읽는 탭: 지원자격2028, 서류반영2028, 진로선택2028, 매핑대조2028
 * 쓰는 곳: Prompt.gs 의 프롬프트 끝에  + 규칙2028_(req)  한 줄만 붙이면 된다.
 *
 * - 학생 자료(req) 안에 나오는 대학 이름만 골라 붙인다. 대학이 없으면 공통 규칙만 붙인다.
 * - 탭은 6시간 캐시. 시트를 고친 뒤에는 메뉴의 '캐시 비우기' 또는 규칙2028_캐시비우기()를 실행.
 * - 다른 파일의 함수 이름과 겹치지 않도록 모두 '규칙2028' 으로 시작한다.
 */

// 시트 주소는 코드에 적지 않는다. 시트에 딸린 스크립트면 getActive()로 충분하고,
// 따로 떨어진 스크립트면 [프로젝트 설정 → 스크립트 속성]에 '시트ID'를 넣는다.
var 규칙2028_탭들 = ['지원자격2028', '서류반영2028', '진로선택2028', '매핑대조2028'];
var 규칙2028_최대글자 = 7000;      // 프롬프트에 붙는 최대 길이
var 규칙2028_대학당최대줄 = 6;      // 한 대학·한 탭에서 가져오는 최대 줄 수

// 학생 자료에 자주 쓰이는 줄임말 → 탭에 적힌 이름
var 규칙2028_별칭 = {
  '한국외대': '한국외국어대', '외대': '한국외국어대',
  '포스텍': '포항공과대', 'POSTECH': '포항공과대', '포항공대': '포항공과대',
  '서울과기대': '서울과학기술대', '교통대': '국립한국교통대',
  '한예종': '한국예술종합학교', '카톨릭대': '가톨릭대',
  '시립대': '서울시립대', '금오공대': '국립금오공과대',
  '해양대': '국립한국해양대', '부경대': '국립부경대',
  '공주대': '국립공주대', '한밭대': '국립한밭대', '목포대': '국립목포대',
  '순천대': '국립순천대', '군산대': '국립군산대', '창원대': '국립창원대',
  '경국대': '국립경국대', '안동대': '국립경국대'
};

/** 탭 하나를 2차원 배열로 읽는다 (캐시 우선, 100KB 제한을 피하려고 조각내어 저장) */
function 규칙2028_읽기_(탭) {
  var cache = CacheService.getScriptCache();
  var key = 'R2028_' + 탭;
  try {
    var n = cache.get(key + '_n');
    if (n) {
      var keys = [];
      for (var i = 0; i < Number(n); i++) keys.push(key + '_' + i);
      var got = cache.getAll(keys);
      var s = '';
      for (var j = 0; j < keys.length; j++) {
        if (got[keys[j]] == null) { s = null; break; }
        s += got[keys[j]];
      }
      if (s) return JSON.parse(s);
    }
  } catch (e) { /* 캐시가 깨졌으면 시트에서 다시 읽는다 */ }

  var ss;
  try { ss = SpreadsheetApp.getActive(); } catch (e) { ss = null; }
  if (!ss) {
    var id = PropertiesService.getScriptProperties().getProperty('시트ID');
    if (!id) return [];
    ss = SpreadsheetApp.openById(id);
  }
  var sh = ss.getSheetByName(탭);
  if (!sh) return [];
  var v = sh.getDataRange().getDisplayValues();

  try {
    var str = JSON.stringify(v);
    var size = 25000; // 한글 3바이트 × 25000자 ≈ 75KB < 100KB
    var put = {};
    var cnt = 0;
    for (var p = 0; p < str.length; p += size) {
      put[key + '_' + cnt] = str.substring(p, p + size);
      cnt++;
    }
    put[key + '_n'] = String(cnt);
    cache.putAll(put, 21600);
  } catch (e) { /* 캐시 실패는 무시 */ }
  return v;
}

/** 캐시 비우기 — 시트를 고친 뒤 실행 */
function 규칙2028_캐시비우기() {
  var cache = CacheService.getScriptCache();
  규칙2028_탭들.forEach(function (탭) {
    var key = 'R2028_' + 탭;
    var n = Number(cache.get(key + '_n') || 0);
    var keys = [key + '_n'];
    for (var i = 0; i < Math.max(n, 20); i++) keys.push(key + '_' + i);
    cache.removeAll(keys);
  });
}

/** '가톨릭대(성의)' → '가톨릭대', '서울대학교' → '서울대' */
function 규칙2028_대학이름_(s) {
  return String(s || '')
    .replace(/\(.*?\)/g, '')
    .replace(/대학교/g, '대')
    .replace(/\s+/g, '')
    .trim();
}

/** 학생 자료 안 글자 전체를 한 줄 문자열로 */
function 규칙2028_자료글자_(req) {
  var t;
  try { t = typeof req === 'string' ? req : JSON.stringify(req || {}); } catch (e) { t = String(req || ''); }
  t = t.replace(/대학교/g, '대').replace(/\s+/g, '');
  Object.keys(규칙2028_별칭).forEach(function (k) {
    if (t.indexOf(k) >= 0) t += '|' + 규칙2028_별칭[k];
  });
  return t;
}

/** 탭에서 '대학' 칸 번호 찾기 */
function 규칙2028_열_(header, name) {
  for (var i = 0; i < header.length; i++) if (String(header[i]).trim() === name) return i;
  return -1;
}

/** 한 줄을 '머리: 값 | 머리: 값' 으로 (빈 칸, 쪽 번호 칸은 뺀다) */
function 규칙2028_한줄_(header, row) {
  var out = [];
  for (var i = 0; i < header.length; i++) {
    var h = String(header[i]).trim();
    var v = String(row[i] == null ? '' : row[i]).trim();
    if (!v || h === '쪽' || h === '지역') continue;
    out.push(h + ': ' + v);
  }
  return '- ' + out.join(' | ');
}

/** 학생 자료에 나온 대학 목록 (탭에 있는 대학 이름 중에서) */
function 규칙2028_언급대학_(text) {
  var names = {};
  ['서류반영2028', '진로선택2028', '매핑대조2028', '지원자격2028'].forEach(function (탭) {
    var v = 규칙2028_읽기_(탭);
    if (!v.length) return;
    var c = 규칙2028_열_(v[0], '대학');
    if (c < 0) return;
    for (var r = 1; r < v.length; r++) {
      String(v[r][c] || '').split(/[,\/]/).forEach(function (raw) {
        var n = 규칙2028_대학이름_(raw.replace(/\[.*?\]/g, ''));
        if (n.length >= 2 && n !== '—') names[n] = true;
      });
    }
  });
  var found = Object.keys(names).filter(function (n) { return text.indexOf(n) >= 0; });
  // '한국외대'와 '한국외국어대'가 둘 다 잡히면 정식 이름 하나만 남긴다
  return found.filter(function (n) { var to = 규칙2028_별칭[n]; return !(to && found.indexOf(to) >= 0); })
    // '서울대'와 '서울대(교대 아님)'처럼 긴 이름이 먼저 오도록
    .sort(function (a, b) { return b.length - a.length; });
}

/**
 * 프롬프트에 붙일 2028 규칙 블록을 만든다.
 * 사용: 프롬프트문자열 + 규칙2028_(req)
 */
function 규칙2028_(req) {
  try {
    var text = 규칙2028_자료글자_(req);
    var 대학들 = 규칙2028_언급대학_(text);
    var 줄 = [];

    줄.push('');
    줄.push('## [참고] 2028학년도 대입 규칙 (시트 지식베이스)');
    줄.push('※ 2026년 5월 발표된 대학별 시행계획을 정리한 『2028 대입정보 119』 기준. 2027년 9월 모집요강에서 바뀔 수 있으므로 "모집요강으로 최종 확인"이라고 함께 적을 것. 표에 없는 내용은 지어내지 말 것.');
    줄.push('※ 2028학년도부터 내신은 5등급제, 진로선택 과목도 석차등급이 나옴. 사회·과학 융합선택은 성취도만 나오는 경우가 많음.');

    // 1) 공통 규칙 (지원자격 탭에서 대학 칸이 빈 줄)
    var 자격 = 규칙2028_읽기_('지원자격2028');
    if (자격.length) {
      var cU = 규칙2028_열_(자격[0], '대학');
      var 공통 = [];
      for (var r = 1; r < 자격.length; r++) {
        if (!String(자격[r][cU] || '').trim()) 공통.push(규칙2028_한줄_(자격[0], 자격[r]));
      }
      if (공통.length) {
        줄.push('');
        줄.push('### 지원 자격 공통 규칙');
        줄 = 줄.concat(공통);
      }
    }

    // 2) 학생 자료에 나온 대학별
    if (대학들.length) {
      var 이름표 = { '서류반영2028': '서류 반영', '진로선택2028': '진로·융합선택 과목 반영', '지원자격2028': '지원 자격·지역균형', '매핑대조2028': '서류평가 역량 비율 대조' };
      대학들.slice(0, 8).forEach(function (u) {
        var 묶음 = [];
        규칙2028_탭들.forEach(function (탭) {
          var v = 규칙2028_읽기_(탭);
          if (!v.length) return;
          var c = 규칙2028_열_(v[0], '대학');
          if (c < 0) return;
          var 찾음 = [];
          for (var r = 1; r < v.length && 찾음.length < 규칙2028_대학당최대줄; r++) {
            var cell = 규칙2028_대학이름_(v[r][c]);
            if (!cell) continue;
            // 정확히 같은 이름이거나, 여러 대학이 한 칸에 적힌 줄(학교폭력 예시)에 들어 있을 때
            var hit = cell === u || cell.split(/[,\/\]]/).some(function (x) {
              var n = 규칙2028_대학이름_(x.replace(/\[.*?\]/g, ''));
              return n === u || 규칙2028_별칭[n] === u;
            });
            if (hit) 찾음.push(규칙2028_한줄_(v[0], v[r]));
          }
          if (찾음.length) {
            묶음.push('· ' + 이름표[탭]);
            묶음 = 묶음.concat(찾음);
          }
        });
        if (묶음.length) {
          줄.push('');
          줄.push('### ' + u);
          줄 = 줄.concat(묶음);
        }
      });
    } else {
      줄.push('');
      줄.push('(학생 자료에 희망 대학이 없어 대학별 규칙은 붙이지 않음. 희망 대학을 적으면 서류 반영 비율·진로선택 반영 방법이 함께 들어감.)');
    }

    줄.push('');
    줄.push('위 규칙을 쓸 때: 희망 대학의 서류 반영 방식(서류형/면접형, 역량 비율)과 진로선택 반영 방법에 맞춰 이 학생이 보완할 점을 구체적으로 짚을 것.');

    var out = 줄.join('\n');
    if (out.length > 규칙2028_최대글자) out = out.substring(0, 규칙2028_최대글자) + '\n…(길이 제한으로 일부 생략, 시트 탭에서 확인)';
    return '\n' + out + '\n';
  } catch (e) {
    // 규칙 블록이 실패해도 분석 자체는 멈추지 않게
    return '';
  }
}

/** 편집기에서 실행해 보는 시험용 — 실행 기록(로그)에서 결과 확인 */
function 규칙2028_시험() {
  Logger.log(규칙2028_({ 희망대학: '경희대, 한국외대, 부산대', 희망학과: '경영학과' }));
}
