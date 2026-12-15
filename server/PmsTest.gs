/**
 * 공공데이터 추가 API 확인용 (한 번 실행해서 로그만 보면 되는 시험 함수)
 * - 국토교통부_건축HUB_건축인허가정보 서비스 (ArchPmsHubService): 증축·용도변경·대수선 이력, 공작물(옹벽 등), 주차장
 * - 건축물대장정보 서비스 중 아직 안 쓰는 항목: 총괄표제부, 기본개요, 오수정화시설
 * 인증키는 Code.gs 와 같은 스크립트 속성 DATA_GO_KR_KEY 를 씁니다. 키 값은 로그에 찍지 않습니다.
 * 실행: 함수 선택 → testPms → 실행 → 실행 로그를 복사해서 전달
 */
function testPms() {
  const PK = '1153011100102770009';   // 센타프라자 (천왕동 277-9)
  const key = String(PropertiesService.getScriptProperties().getProperty('DATA_GO_KR_KEY') || '').trim();
  if (!key) { Logger.log('DATA_GO_KR_KEY 없음'); return; }
  const k = key.indexOf('%') >= 0 ? key : encodeURIComponent(key);
  const d = PK, q = 'sigunguCd=' + d.slice(0, 5) + '&bjdongCd=' + d.slice(5, 10) + '&platGbCd=0&bun=' + d.slice(11, 15) + '&ji=' + d.slice(15, 19);
  const run = function (svc, op) {
    const r = bldFetch_('https://apis.data.go.kr/1613000/' + svc + '/' + op + '?serviceKey=' + k + '&' + q + '&_type=json&numOfRows=50&pageNo=1');
    if (r.msg) { Logger.log(svc + '/' + op + ' → 실패: ' + r.msg); return; }
    Logger.log(svc + '/' + op + ' → ' + r.items.length + '건' + (r.items.length ? ' · 예: ' + JSON.stringify(r.items.slice(0, 3)) : ''));
  };
  ['getApBasisOulnInfo', 'getApDongOulnInfo', 'getApImprprInfo', 'getApHdcrMgmRgstInfo', 'getApPklotInfo', 'getApWclfInfo', 'getApJijiguInfo', 'getApDemolExtngMgmRgstInfo', 'getApTmpBldInfo']
    .forEach(function (op) { run('ArchPmsHubService', op); });
  ['getBrRecapTitleInfo', 'getBrBasisOulnInfo', 'getBrWclfInfo', 'getBrAtchJibunInfo'].forEach(function (op) { run('BldRgstHubService', op); });
}
