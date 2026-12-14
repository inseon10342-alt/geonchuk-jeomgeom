/**
 * 법제처 Open API 연결 시험 (편집기에서 testLaw 실행)
 * - 스크립트 속성 LAW_OC 에 법제처 OC 값(가입 아이디의 @ 앞부분)을 넣고 실행하세요.
 * - 결과는 실행 로그에 나옵니다. 앱 기능에는 영향이 없습니다.
 */
function testLaw() {
  const oc = String(PropertiesService.getScriptProperties().getProperty('LAW_OC') || '').trim();
  if (!oc) { Logger.log('스크립트 속성 LAW_OC 가 비어 있습니다.'); return; }
  const tries = [
    ['법령 검색 (건축법)', 'https://www.law.go.kr/DRF/lawSearch.do?OC=' + encodeURIComponent(oc) + '&target=eflaw&type=XML&display=3&query=' + encodeURIComponent('건축법')],
    ['조문 조회 (건축물관리법)', 'https://www.law.go.kr/DRF/lawSearch.do?OC=' + encodeURIComponent(oc) + '&target=law&type=XML&display=1&query=' + encodeURIComponent('건축물관리법')]
  ];
  tries.forEach(function (t) {
    let res;
    try { res = UrlFetchApp.fetch(t[1], { muteHttpExceptions: true, followRedirects: true }); }
    catch (e) { Logger.log(t[0] + ' → 연결 실패: ' + e.message); return; }
    const code = res.getResponseCode(), txt = res.getContentText('UTF-8');
    const ok = /<totalCnt>\s*\d+/.test(txt) || /<법령명한글>|<법령명_한글>|<lawNm>/.test(txt);
    const fail = txt.match(/사용자 정보 검증에 실패[^<]*|<msg>([^<]+)<\/msg>|<result>([^<]+)<\/result>/);
    Logger.log(t[0] + ' → HTTP ' + code + ' · ' + (ok ? '성공' : '실패') + (fail ? ' · ' + fail[0].replace(/<[^>]+>/g, '') : '') + '\n' + txt.slice(0, 300));
  });
}
