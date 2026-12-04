/**
 * 엔포크 와인 클래스 · 견적 알림
 * 홈페이지에서 견적서를 받으면 → 구글 시트에 한 줄 기록 + 메일 알림 (유입 경로 포함)
 *
 * 처음 한 번: 위쪽 함수 목록에서 setup 을 골라 ▶실행 → 권한 허용
 * 그다음: 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자)
 * 코드 수정 후: 배포 → 배포 관리 → ✏️ → 버전: 새 버전 → 배포 (주소 유지)
 */

// 알림 받을 메일 주소 (비워 두면 이 스크립트 소유자 계정으로 보냅니다)
const NOTIFY_EMAIL = '';

const SHEET_NAME = '견적요청';
const HEADERS = ['접수시각', '견적번호', '기업명', '담당자', '인원', '희망일자', '예상합계(원)', '페이지',
  '유입경로', '유입 사이트', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_term', 'utm_content',
  '처음 들어온 페이지', '처음 방문시각', '머문 시간', '기기', '브라우저', 'User-Agent',
  '이메일', '연락처', '개인정보 동의', '고객 사본 메일'];

// 고객에게 보내는 메일의 회신 주소와 보내는 이름
const REPLY_TO = 'kej0613@naver.com';
const SENDER_NAME = '엔포크 Nfolk 와인 클래스';
const SITE = 'https://nfolkclass.netlify.app';
const PLAN_URL = SITE + '/files/nfolk-wine-class-plan.docx';
const PRICE = 55000;

/** 처음 한 번 실행: 기록용 시트를 만들고 권한을 받습니다. */
function setup() {
  const ss = getSheet_().getParent();
  Logger.log('기록 시트: ' + ss.getUrl());
  Logger.log('알림 메일: ' + notifyTo_());
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) || '{}';
    const d = JSON.parse(raw);

    const company = clip_(d.company, 48);
    const person = clip_(d.person, 28);
    const people = Math.max(0, Math.min(99999, parseInt(d.people, 10) || 0));
    const date = /^\d{4}-\d{2}-\d{2}$/.test(d.date || '') ? d.date : clip_(d.date, 20);
    const qno = clip_(d.qno, 30);
    const page = clip_(d.page, 300);
    if (!company || !person || !people) return json_({ ok: false, error: 'missing' });

    const ref = clip_(d.ref, 300);
    const utm = {};
    ['utm_source', 'utm_medium', 'utm_campaign', 'utm_term', 'utm_content'].forEach(function (k) {
      utm[k] = clip_(d[k], 100);
    });
    const source = sourceLabel_(ref, utm, clip_(d.browser, 40));
    const refHost = hostOf_(ref);
    const landing = clip_(d.landing, 300);
    const firstAt = d.firstAt ? new Date(d.firstAt) : '';
    const stay = formatStay_(parseInt(d.stay, 10));
    const device = clip_(d.device, 20);
    const browser = clip_(d.browser, 40);
    const ua = clip_(d.ua, 300);

    const agree = d.agree === true;
    const emailRaw = agree ? clip_(d.email, 80) : '';
    const email = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(emailRaw) ? emailRaw : '';
    const phone = agree ? clip_(d.phone, 20).replace(/[^0-9+()\-\s]/g, '') : '';

    // 고객에게 견적서 사본 + 기획안 양식 링크 발송
    let copyMail = '';
    // 남용 방지: 같은 주소는 10분에 한 번, 하루 최대 40통
    const cache = CacheService.getScriptCache();
    const dayKey = 'mails_' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyyMMdd');
    const sentToday = parseInt(cache.get(dayKey) || '0', 10);
    if (email && (cache.get('m_' + email) || sentToday >= 40)) copyMail = '생략(발송 제한)';
    else if (email) {
      cache.put('m_' + email, '1', 600);
      cache.put(dayKey, String(sentToday + 1), 21600);
      try {
        const opts = { name: SENDER_NAME, replyTo: REPLY_TO };
        const b64 = String(d.pdf || '');
        if (b64 && b64.length < 8 * 1024 * 1024) {
          const safe = company.replace(/[\\\/:*?"<>|]/g, '').slice(0, 30);
          opts.attachments = [Utilities.newBlob(Utilities.base64Decode(b64), 'application/pdf',
            '엔포크_와인클래스_견적서_' + safe + '_' + date + '.pdf')];
        }
        MailApp.sendEmail(email, '[엔포크] 와인 클래스 견적서를 보내 드립니다', [
          person + '님, 안녕하세요. 엔포크 와인 클래스입니다.',
          '',
          '홈페이지에서 발급하신 견적서 사본을 첨부해 드립니다.',
          '· 기업명: ' + company,
          '· 인원: ' + people + '명 / 희망 일자: ' + date,
          '· 예상 합계: ' + (people * PRICE).toLocaleString('ko-KR') + '원 (부가세 포함)',
          '',
          '사내 결재를 올리실 때는 아래 기획안 양식을 그대로 고쳐 쓰시면 편합니다.',
          '(교육 목적, 커리큘럼, 예산표, 강사 소개가 들어 있어요)',
          PLAN_URL,
          '',
          '일정과 장소, 진행 방식은 이 메일에 회신하시거나 010-5030-7998로 편하게 문의해 주세요.',
          '견적서 발급만으로 예약이 확정되지는 않습니다.',
          '',
          '엔포크 대표 강사 김은정 드림',
          SITE,
          '',
          '※ 이 메일은 견적서 발급 시 이메일 수신에 동의하셔서 발송되었습니다.'
        ].join('\n'), opts);
        copyMail = opts.attachments ? '발송(PDF 첨부)' : '발송(첨부 없음)';
      } catch (mailErr) {
        console.error(mailErr);
        copyMail = '실패: ' + String(mailErr).slice(0, 80);
      }
    }

    const total = people * PRICE;
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      getSheet_().appendRow([new Date(), cell_(qno), cell_(company), cell_(person), people, cell_(date), total, cell_(page),
        cell_(source), cell_(refHost), cell_(utm.utm_source), cell_(utm.utm_medium), cell_(utm.utm_campaign),
        cell_(utm.utm_term), cell_(utm.utm_content), cell_(landing),
        (firstAt instanceof Date && !isNaN(firstAt)) ? firstAt : '', stay, cell_(device), cell_(browser), cell_(ua),
        cell_(email), cell_(phone), agree ? '동의' : '', copyMail]);
    } finally {
      lock.releaseLock();
    }

    const utmText = ['utm_source', 'utm_medium', 'utm_campaign', 'utm_term', 'utm_content']
      .filter(function (k) { return utm[k]; })
      .map(function (k) { return k + '=' + utm[k]; }).join(', ');

    const subject = (email || phone ? '[엔포크 견적·연락처] ' : '[엔포크 견적] ') + company + ' · ' + people + '명 · ' + date + ' · ' + source;
    const body = [
      '홈페이지에서 견적서가 발급되었습니다.',
      '',
      '견적번호: ' + qno,
      '기업명: ' + company,
      '담당자: ' + person,
      '인원: ' + people + '명',
      '희망 일자: ' + date,
      '예상 합계: ' + total.toLocaleString('ko-KR') + '원 (부가세 포함)',
      '이메일: ' + (email || '-') + (copyMail ? ' (견적서 사본 ' + copyMail + ')' : ''),
      '연락처: ' + (phone || '-'),
      '',
      '■ 유입 정보',
      '유입 경로: ' + source + (refHost ? ' (' + refHost + ')' : ''),
      'UTM: ' + (utmText || '없음'),
      '처음 들어온 페이지: ' + (landing || '-'),
      '처음 방문: ' + ((firstAt instanceof Date && !isNaN(firstAt))
        ? Utilities.formatDate(firstAt, 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : '-'),
      '머문 시간(이번 방문): ' + (stay || '-'),
      '기기: ' + (device || '-') + ' · ' + (browser || '-'),
      '',
      '기록 시트: ' + getSheet_().getParent().getUrl()
    ].join('\n');
    MailApp.sendEmail(notifyTo_(), subject, body);

    return json_({ ok: true });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, error: String(err) });
  }
}

/** 브라우저로 웹 앱 주소를 열었을 때 동작 확인용 */
function doGet() {
  return json_({ ok: true, service: 'nfolk-quote-alert' });
}

/** 유입 경로를 사람이 읽기 쉬운 이름으로 */
function sourceLabel_(ref, utm, browser) {
  if (utm.utm_source) return utm.utm_source + (utm.utm_medium ? ' / ' + utm.utm_medium : '') + ' (UTM)';
  const h = hostOf_(ref).toLowerCase();
  const map = [
    [/search\.naver|m\.search\.naver/, '네이버 검색'],
    [/blog\.naver/, '네이버 블로그'],
    [/cafe\.naver/, '네이버 카페'],
    [/naver/, '네이버'],
    [/google\./, '구글 검색'],
    [/daum\.net|kakao\.com/, '다음/카카오'],
    [/instagram/, '인스타그램'],
    [/facebook|fb\.com/, '페이스북'],
    [/youtube|youtu\.be/, '유튜브'],
    [/bing\./, 'Bing 검색'],
    [/linkedin/, '링크드인'],
    [/tistory/, '티스토리'],
    [/threads/, '스레드']
  ];
  for (let i = 0; i < map.length; i++) if (map[i][0].test(h)) return map[i][1];
  if (h) return '다른 사이트';
  if (/앱 내/.test(browser || '')) return browser.replace(' 앱 내', '') + ' (앱 링크)';
  return '직접 접속/알 수 없음';
}

function hostOf_(url) {
  const m = String(url || '').match(/^https?:\/\/([^\/?#]+)/i);
  return m ? m[1] : '';
}

function formatStay_(sec) {
  if (!(sec >= 0)) return '';
  if (sec < 60) return sec + '초';
  const m = Math.floor(sec / 60), s = sec % 60;
  if (m < 60) return m + '분 ' + s + '초';
  return Math.floor(m / 60) + '시간 ' + (m % 60) + '분';
}

function getSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('SHEET_ID');
  let ss = null;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('엔포크 견적 요청 기록');
    props.setProperty('SHEET_ID', ss.getId());
  }
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.getSheets()[0];
    sh.setName(SHEET_NAME);
  }
  // 머리글: 비어 있으면 만들고, 칸이 늘어났으면 갱신
  const cur = sh.getLastRow() === 0 ? [] : sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
  if (cur.length < HEADERS.length || cur[HEADERS.length - 1] !== HEADERS[HEADERS.length - 1]) {
    sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function notifyTo_() {
  return NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
}

function clip_(v, n) {
  return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n);
}

// 시트에서 수식으로 실행되지 않도록 = + - @ 로 시작하는 값은 글자로 저장
function cell_(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
