/**
 * Oakley Meta 임직원 특가 신청서 자동 생성 스크립트
 *
 * 사용법
 *  1. https://script.google.com 접속 → [새 프로젝트]
 *  2. 기존 코드를 모두 지우고 이 파일 내용을 붙여넣기 → 저장(Ctrl+S)
 *  3. 위쪽 함수 선택이 createStaffSaleForm 인지 확인 → [실행]
 *  4. 권한 요청 창에서 본인 계정 선택 → 허용
 *     ("확인되지 않은 앱" 경고가 나오면: 고급 → 프로젝트로 이동)
 *  5. 아래 [실행 로그]에 나오는 '응답 링크'를 복사해서 전달
 *
 * 만들어지는 것
 *  - 구글 폼 1개 (내 드라이브)
 *  - 응답이 자동으로 쌓이는 구글 시트 1개 (내 드라이브)
 */

// ===== 필요하면 여기만 고치세요 =====
const FORM_TITLE = 'Oakley Meta 임직원 특가 신청서';
const PERIOD = '00.00(월) ~ 00.00(금)';   // 신청 기간
const PRODUCTS = [
  { name: '뱅가드 (OAKLEY META VANGUARD)', price: '판매가 900,000원 → 60% 할인가 360,000원' },
  { name: '뱅가드 블랙 변색 (OAKLEY META VANGUARD EMBER)', price: '판매가 1,020,000원 → 60% 할인가 408,000원' },
  { name: '하우스틴 (OAKLEY META HSTN)',    price: '판매가 840,000원 → 50% 할인가 420,000원' },
];
const QTY = ['0개', '1개'];              // 제품별 수량 선택지 (1인당 제품별 1개까지)
const STORES = ['잠실점', '부산점', '영등포점', '홍대점', '수원점', '제주점', '용산점'];
// =====================================

function createStaffSaleForm() {
  const form = FormApp.create(FORM_TITLE);
  form.setDescription(
    'Oakley Meta 임직원 특가 신청서입니다.\n' +
    '신청 기간: ' + PERIOD + '\n\n' +
    PRODUCTS.map(p => '· ' + p.name + ' : ' + p.price).join('\n') + '\n\n' +
    '신청 후 입금 안내를 개별로 드리며, 입금 확인 순으로 출고됩니다.'
  );
  form.setProgressBar(true);
  form.setConfirmationMessage('신청이 접수되었습니다. 입금 안내는 입력하신 연락처로 드리겠습니다. 감사합니다!');

  // --- 1페이지: 신청자 정보 + 제품 ---
  form.addSectionHeaderItem().setTitle('신청자 정보');
  form.addTextItem().setTitle('이름').setRequired(true);
  form.addTextItem()
    .setTitle('연락처')
    .setHelpText('예: 010-1234-5678')
    .setRequired(true)
    .setValidation(FormApp.createTextValidation()
      .setHelpText('휴대폰 번호 형식으로 입력해 주세요.')
      .requireTextMatchesPattern('^01[016789]-?[0-9]{3,4}-?[0-9]{4}$')
      .build());

  form.addSectionHeaderItem().setTitle('신청 제품');
  form.addGridItem()
    .setTitle('제품별 수량을 선택해 주세요')
    .setHelpText('구매하지 않는 제품은 0개를 선택해 주세요.')
    .setRows(PRODUCTS.map(p => p.name))
    .setColumns(QTY)
    .setRequired(true);
  form.addTextItem().setTitle('입금자명').setHelpText('신청자와 다를 경우 꼭 적어 주세요.').setRequired(true);

  // --- 2페이지: 택배 주소 (매장 수령 없이 모두 택배 배송) ---
  form.addPageBreakItem().setTitle('택배 배송지').setHelpText('모든 제품은 택배로 배송됩니다.');
  form.addTextItem().setTitle('받는 분').setRequired(true);
  form.addTextItem().setTitle('받는 분 연락처').setRequired(true);
  form.addParagraphTextItem().setTitle('주소 (우편번호 포함)').setRequired(true);
  form.addTextItem().setTitle('배송 메모').setRequired(false);

  // --- 3페이지: 동의 ---
  form.addPageBreakItem().setTitle('개인정보 수집·이용 동의');
  form.addMultipleChoiceItem()
    .setTitle('개인정보 수집·이용에 동의하십니까?')
    .setHelpText(
      '수집 항목: 이름, 연락처, 받는 분·주소\n' +
      '이용 목적: 임직원 특가 신청 확인, 입금 안내, 택배 배송\n' +
      '보유 기간: 행사 종료 및 배송 완료 후 3개월 내 파기\n' +
      '동의하지 않으실 수 있으나, 이 경우 신청이 어렵습니다.'
    )
    .setChoiceValues(['동의합니다'])
    .setRequired(true);
  form.addParagraphTextItem().setTitle('요청 사항').setRequired(false);

  // 응답 시트 연결
  const ss = SpreadsheetApp.create(FORM_TITLE + ' (응답)');
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  Logger.log('응답 링크 (임직원에게 보낼 주소): ' + form.getPublishedUrl());
  Logger.log('짧은 링크: ' + form.shortenFormUrl(form.getPublishedUrl()));
  Logger.log('폼 편집 링크: ' + form.getEditUrl());
  Logger.log('응답 시트: ' + ss.getUrl());
}
