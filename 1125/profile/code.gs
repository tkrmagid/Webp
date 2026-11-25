/**
 * 포트폴리오 웹 앱 (Google Apps Script)
 *
 * 배포 방법
 *  1. script.google.com 에서 새 프로젝트를 만들고 이 파일을 Code.gs 에 붙여 넣는다.
 *  2. 파일 추가(+) → HTML → 이름을 index 로 만들고 index.html 내용을 붙여 넣는다.
 *  3. 배포 → 새 배포 → 유형: 웹 앱
 *       - 실행 사용자: 나
 *       - 액세스 권한: 모든 사용자
 *  4. 처음 배포할 때 스프레드시트 권한을 허용한다. (방명록 저장용)
 *
 * 내용 수정은 아래 PROFILE 만 고치면 된다.
 */

const PROFILE = {
  name: '내이름',
  nameEn: 'My Name',
  school: '내대학교',
  headline: '운영체제와 지능형 시스템을 공부하는 개발자',
  intro: '컴퓨터가 자원을 어떻게 나눠 쓰는지(운영체제)와, 기계가 어떻게 스스로 판단하는지(지능형 시스템)에 관심이 많습니다. ' +
         '두 분야 모두 결국 "한정된 자원으로 가장 좋은 선택을 하는 문제"라고 생각합니다.',

  majors: [
    {
      id: 'os',
      title: '운영체제',
      en: 'Operating Systems',
      summary: '하드웨어 위에서 프로그램들이 안전하고 공평하게 실행되도록 자원을 관리하는 소프트웨어를 공부합니다.',
      topics: [
        { name: '프로세스와 스레드', desc: 'PCB, 문맥 교환, 멀티스레딩' },
        { name: 'CPU 스케줄링', desc: 'FCFS, SJF, Round Robin, 우선순위' },
        { name: '동기화와 교착상태', desc: '세마포어, 모니터, 은행원 알고리즘' },
        { name: '메모리 관리', desc: '페이징, 세그멘테이션, 가상 메모리' },
        { name: '파일 시스템', desc: '디렉터리 구조, 할당 방식, 저널링' }
      ]
    },
    {
      id: 'ai',
      title: '지능형 시스템',
      en: 'Intelligent Systems',
      summary: '데이터와 규칙으로부터 스스로 판단하고 행동하는 시스템을 만드는 방법을 공부합니다.',
      topics: [
        { name: '탐색 알고리즘', desc: 'BFS, DFS, A*, 휴리스틱' },
        { name: '지식 표현과 추론', desc: '규칙 기반 시스템, 논리 추론' },
        { name: '머신러닝', desc: '지도·비지도 학습, 결정 트리' },
        { name: '신경망', desc: '퍼셉트론, 다층 신경망, 역전파' },
        { name: '강화학습', desc: '보상, 정책, Q-러닝' }
      ]
    }
  ],

  courses: ['운영체제', '웹프로그래밍', '자바프로그래밍응용', '어셈블리 프로그래밍'],

  hobbies: [
    {
      id: 'ball',
      title: '구기종목',
      text: '축구, 농구, 야구, 배구처럼 공 하나로 팀 전체가 움직이는 운동을 좋아합니다. ' +
            '누가 언제 공을 잡을지 정하는 일은 CPU 스케줄링과 꽤 닮았습니다.'
    },
    {
      id: 'poke',
      title: '포켓몬',
      text: '게임, 카드, 애니메이션까지 오래 즐겨 온 취미입니다. ' +
            '타입 상성을 따져 다음 수를 고르는 과정은 지능형 시스템의 탐색 문제와 같습니다.'
    }
  ],

  links: [
    { label: 'GitHub', url: 'https://github.com/tkrmagid' }
  ]
};

/** 웹 앱 진입점 */
function doGet() {
  const template = HtmlService.createTemplateFromFile('index');
  // </script> 가 섞여도 안전하도록 < 를 이스케이프해서 넘긴다
  template.profileJson = JSON.stringify(PROFILE).replace(/</g, '\\u003c');
  return template.evaluate()
    .setTitle(PROFILE.name + ' · 포트폴리오')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ---------------- 방명록 (스프레드시트에 저장) ---------------- */

const GUESTBOOK_MAX_NAME = 20;
const GUESTBOOK_MAX_MESSAGE = 200;
const GUESTBOOK_SHOW = 20;

/** 방명록 시트를 찾고, 없으면 새로 만든다 */
function getGuestbookSheet_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('GUESTBOOK_SHEET_ID');
  let ss = null;
  if (id) {
    try {
      ss = SpreadsheetApp.openById(id);
    } catch (e) {
      ss = null;
    }
  }
  if (!ss) {
    ss = SpreadsheetApp.create('포트폴리오 방명록');
    ss.getSheets()[0].setName('guestbook').appendRow(['시간', '이름', '메시지']);
    props.setProperty('GUESTBOOK_SHEET_ID', ss.getId());
  }
  return ss.getSheetByName('guestbook') || ss.getSheets()[0];
}

/** 최근 방명록 목록 (최신순) */
function getGuestbook() {
  const sheet = getGuestbookSheet_();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - GUESTBOOK_SHOW + 1);
  const rows = sheet.getRange(start, 1, last - start + 1, 3).getValues();
  return rows.reverse().map(function (r) {
    return {
      time: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      name: String(r[1]),
      message: String(r[2])
    };
  });
}

/** 방명록 남기기. 저장 후 최신 목록을 돌려준다 */
function addGuestbook(name, message) {
  name = String(name || '').trim().slice(0, GUESTBOOK_MAX_NAME);
  message = String(message || '').trim().slice(0, GUESTBOOK_MAX_MESSAGE);
  if (!name || !message) {
    throw new Error('이름과 메시지를 모두 입력해 주세요.');
  }
  // 스프레드시트 수식으로 해석되지 않게 막기
  if (/^[=+\-@]/.test(name)) name = "'" + name;
  if (/^[=+\-@]/.test(message)) message = "'" + message;

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    getGuestbookSheet_().appendRow([new Date(), name, message]);
  } finally {
    lock.releaseLock();
  }
  return getGuestbook();
}
