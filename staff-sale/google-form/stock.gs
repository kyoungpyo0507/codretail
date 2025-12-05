/**
 * Oakley Meta 임직원 특가 — 선착순 수량 자동 반영
 *
 * 하는 일
 *  - 제품별 수량 질문을 "1개 주문 / 주문 안 함" 질문 2개로 바꿉니다. (1인당 제품별 1개)
 *  - 신청이 들어올 때마다 남은 수량을 다시 계산합니다. 신청자에게는 숫자 없이 "소량 재고",
 *    거의 다 팔리면 "마감 임박"으로 보여줍니다. (실제 남은 수량은 응답 시트 '접수현황' 탭에서 확인)
 *  - 한 제품이 다 팔리면 그 제품은 "품절"만 고를 수 있게 바꿉니다.
 *  - 두 제품이 모두 다 팔리면 폼을 자동으로 마감합니다.
 *  - 응답 시트에 '접수현황' 탭을 만들어 순번과 "정상 / 초과(환불 대상)"를 표시합니다.
 *
 * 사용법 (한 번만)
 *  1. 예전에 폼을 만든 Apps Script 프로젝트 열기 → 왼쪽 [파일] 옆 + → 스크립트 → 이름 stock
 *  2. 이 파일 내용을 전부 붙여넣고 저장(Ctrl+S)
 *  3. 아래 FORM_EDIT_URL 에 '폼 편집 링크'(…/edit 로 끝나는 주소)를 붙여넣고 저장
 *  4. 위쪽 함수 선택에서 setupStock 고르기 → [실행] → 권한 허용
 *  5. 실행 로그에 "설정 완료"가 나오면 끝. 이후로는 자동으로 돌아갑니다.
 *
 * 재고를 바꾸고 싶으면: 아래 STOCK 숫자를 고치고 저장 → refreshStock 실행
 * 테스트 응답을 지운 뒤에도: refreshStock 실행 (남은 수량이 다시 계산됩니다)
 * 계좌·문구를 바꾼 뒤에는: updateForm 실행 (폼 설명·확인 메시지·소속 질문 정리를 한 번에)
 * 미입금 등으로 취소: 응답 시트 '접수현황' 탭에서 그 사람 줄의 '취소(미입금)' 칸을 체크
 *   → 바로 재고가 돌아오고, 품절이었던 제품은 다시 신청할 수 있게 열립니다. 체크를 풀면 원래대로.
 */

// ===== 여기만 고치세요 =====
const FORM_EDIT_URL = 'https://docs.google.com/forms/d/1UPv0QR2IAGQiEUhePMJtQOc-HK7myq3K02awIz4KZcA/edit';
const STOCK = [
  { name: '뱅가드 (화이트 / Prizm Black) · 360,000원',      short: '뱅가드 화이트',    qty: 12 },
  { name: '뱅가드 (블랙 / Ember 변색 렌즈) · 408,000원',     short: '뱅가드 블랙 변색', qty: 12 },
  { name: '하우스틴 (블랙 / 변색 렌즈) · 420,000원',         short: '하우스틴',         qty: 12 },
];
// 무통장 입금 계좌 (실제 정보로 바꾸고 저장 → updateForm 실행)
const BANK = '○○은행 000-000000-00000';
const BANK_HOLDER = '○○○';
// ===========================

const YES = '1개 주문';
const OLD_YES = ['1개 신청']; // 예전 선택지로 들어온 응답도 주문으로 집계
const NO = '주문 안 함';
const SOLD = '품절 (주문 마감)';
const CLOSED_MSG = '준비한 수량이 모두 소진되어 신청이 마감되었습니다. 관심 가져 주셔서 감사합니다.';
const NOTICE = '※ 1인당 제품별 최대 1개, 매장 수령 없이 무료 택배로만 배송합니다.\n' +
  '※ 소량 재고로 선착순 판매합니다. 수량이 모두 소진되면 조기 마감되며, ' +
  '준비 수량을 넘겨 접수된 경우 개별 연락 후 입금하신 금액은 전액 환불해 드립니다.\n' +
  '※ 임직원 특가 제품은 교환 및 환불이 불가하오니, 색상과 사양을 꼼꼼히 확인하신 뒤 신중하게 신청해 주세요.';
const SHIP = ['받는 분', '받는 분 연락처', '주소 (우편번호 포함)', '배송 메모']; // 접수현황 탭에 함께 보여줄 배송지 질문
const HURRY = 3; // 남은 수량이 이 숫자 이하가 되면 "마감 임박" 표시 (숫자는 신청자에게 보이지 않음)
const CANCEL_HEAD = '취소(미입금)'; // 접수현황 탭의 취소 체크 열 이름
// 폼 맨 위 설명 (신청 기간은 SALE_PERIOD, 가격은 아래 문구를 고치고 updateDescription 실행)
const SALE_PERIOD = '00.00(월) ~ 00.00(금)';
const DESCRIPTION = [
  '임직원께만 드리는 Oakley Meta 특가 신청서입니다.',
  '신청 기간 : ' + SALE_PERIOD,
  '',
  '━━━━━━━━  특가 제품  ━━━━━━━━',
  '■ 뱅가드 화이트 (Prizm Black)',
  '    900,000원 → 360,000원  [60% 할인]',
  '■ 뱅가드 블랙 변색 (Prizm Transitions Ember)',
  '    1,020,000원 → 408,000원  [60% 할인]',
  '■ 하우스틴 블랙 변색 (Clear to Amethyst Transitions)',
  '    840,000원 → 420,000원  [50% 할인]',
  '',
  '━━━━━━━━  입금 계좌 (무통장 입금)  ━━━━━━━━',
  '🏦 ' + BANK,
  '    예금주 : ' + BANK_HOLDER,
  '    입금자명은 신청서에 적은 입금자명과 같게 해 주세요.',
  '',
  '━━━━━━━━  진행 순서  ━━━━━━━━',
  '① 신청서 작성  →  ② 위 계좌로 입금  →  ③ 입금 확인 후 확정  →  ④ 무료 택배 발송',
  '',
  '━━━━━━━━  꼭 확인해 주세요  ━━━━━━━━',
  '✔ 1인당 제품별 최대 1개',
  '✔ 무료 배송 · 매장 수령 없이 택배로만 배송',
  '✔ 소량 재고 선착순 판매 · 소진 시 조기 마감',
  '    (준비 수량을 넘겨 접수되면 개별 연락 후 입금액 전액 환불)',
  '✔ 교환·환불 불가 · 색상과 사양을 꼭 확인하고 신청해 주세요',
].join('\n');

const CONFIRM_MSG = '신청이 접수되었습니다. 감사합니다!\n\n' +
  '아래 계좌로 입금해 주시면 확인 후 주문이 확정됩니다.\n' +
  '🏦 ' + BANK + ' (예금주 ' + BANK_HOLDER + ')\n\n' +
  '선착순 수량을 넘겨 접수된 경우에는 입력하신 연락처로 따로 연락드리며, 입금하신 금액은 전액 환불해 드립니다.';

// 폼 설명·확인 메시지를 바꾸고, '소속' 질문을 없앱니다 (여러 번 실행해도 같은 결과)
function updateForm() {
  const form = openForm_();
  form.setDescription(DESCRIPTION);
  form.setConfirmationMessage(CONFIRM_MSG);
  removeAffiliation_(form);
  Logger.log('폼 설명·입금 계좌·확인 메시지를 바꾸고 소속 질문을 정리했습니다.');
}
function updateDescription() { updateForm(); } // 예전 이름으로 실행해도 같은 동작

// '소속' 질문 삭제 + 개인정보 동의 문구에서 '소속' 빼기
function removeAffiliation_(form) {
  form.getItems().filter(i => i.getTitle().indexOf('소속') === 0).forEach(i => form.deleteItem(i));
  const agree = form.getItems(FormApp.ItemType.MULTIPLE_CHOICE).find(i => i.getTitle().indexOf('개인정보') >= 0);
  if (agree) agree.setHelpText(agree.getHelpText().replace(', 소속', '').replace('입금 안내', '입금 확인'));
}
// 예전 질문 제목 → 새 제목 (제목만 바뀌고 응답 기록은 그대로 유지)
const RENAMED = {
  '하우스틴 (블랙 / Prizm Black 편광)': '하우스틴 (블랙 / 변색 렌즈) · 420,000원',
  '하우스틴 (블랙 / 변색 렌즈)':        '하우스틴 (블랙 / 변색 렌즈) · 420,000원',
  '뱅가드 (화이트 / Prizm Black)':      '뱅가드 (화이트 / Prizm Black) · 360,000원',
  '뱅가드 (블랙 / Ember 변색 렌즈)':     '뱅가드 (블랙 / Ember 변색 렌즈) · 408,000원',
};

function setupStock() {
  const form = openForm_();

  // 1) 예전 표 형식 수량 질문(0개/1개)을 제품별 질문 2개로 교체
  const items = form.getItems();
  const grid = items.find(i => i.getType() === FormApp.ItemType.GRID);
  let at = grid ? grid.getIndex() : items.length;
  if (grid) form.deleteItem(grid);
  // 제품 이름이 바뀐 경우 기존 질문의 제목만 바꿉니다 (응답 기록은 그대로 유지)
  Object.keys(RENAMED).forEach(oldName => {
    const it = findChoice_(form, oldName);
    if (it && !findChoice_(form, RENAMED[oldName])) it.setTitle(RENAMED[oldName]);
  });
  STOCK.forEach((s, k) => {
    if (!findChoice_(form, s.name)) {
      const it = form.addMultipleChoiceItem().setTitle(s.name).setChoiceValues([YES, NO]).setRequired(true);
      // 새 제품은 바로 앞 제품 질문 다음 자리에 넣습니다
      const prev = k > 0 ? findChoice_(form, STOCK[k - 1].name) : null;
      form.moveItem(it.getIndex(), prev ? prev.getIndex() + 1 : at + k);
    }
  });

  // 1-2) 매장 수령 없애기: 수령 방법 질문, 매장 수령 페이지, 수령 매장 질문 삭제 → 모두 택배 배송지 페이지로
  form.getItems()
    .filter(i => ['수령 방법', '수령 매장', '매장 수령'].indexOf(i.getTitle()) >= 0)
    .forEach(i => form.deleteItem(i));
  const agree = form.getItems(FormApp.ItemType.MULTIPLE_CHOICE).find(i => i.getTitle().indexOf('개인정보') >= 0);
  if (agree) agree.setHelpText(agree.getHelpText().replace('(택배 시) ', '').replace('상품 배송', '택배 배송'));
  removeAffiliation_(form);

  // 2) 폼 맨 위 설명을 정리된 문구로 통째로 바꿉니다 (여러 번 실행해도 같은 결과)
  form.setDescription(DESCRIPTION);
  form.setConfirmationMessage(CONFIRM_MSG);
  form.setCustomClosedFormMessage(CLOSED_MSG);

  // 3) 신청이 들어올 때마다 refreshStock 자동 실행
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refreshStock')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refreshStock').forForm(form).onFormSubmit().create();

  // 3-2) 접수현황 탭에서 '취소'를 체크하면 바로 재고 복구
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'onSheetEdit')
    .forEach(t => ScriptApp.deleteTrigger(t));
  try {
    ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(form.getDestinationId()).onEdit().create();
  } catch (e) {
    Logger.log('응답 시트가 연결되어 있지 않아 취소 자동 반영은 건너뜁니다. 폼 [응답] 탭에서 시트를 연결한 뒤 다시 실행해 주세요.');
  }

  refreshStock();
  Logger.log('설정 완료. 이제 신청이 들어올 때마다 남은 수량이 자동으로 바뀝니다.');
}

function refreshStock() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const form = openForm_();
    const responses = form.getResponses(); // 접수 시간 순서
    const cancelled = readCancelled_(form); // 접수현황 탭에서 '취소'에 체크한 신청
    const used = STOCK.map(() => 0);
    const rows = [];

    responses.forEach((r, n) => {
      const ans = {};
      r.getItemResponses().forEach(ir => { ans[ir.getItem().getTitle()] = ir.getResponse(); });
      const picks = STOCK.map(s => ans[s.name] === YES || OLD_YES.indexOf(ans[s.name]) >= 0);
      const cancel = !!cancelled[r.getId()];
      let over = false;
      // 취소된 신청은 재고에서 빼지 않습니다 → 그만큼 재고가 다시 늘어납니다
      if (!cancel) picks.forEach((p, k) => { if (p) { used[k]++; if (used[k] > STOCK[k].qty) over = true; } });
      rows.push([
        n + 1,
        r.getTimestamp(),
        ans['이름'] || '',
        ans['연락처'] || '',
        ...picks.map(p => p ? '1' : ''),
        cancel ? '취소 - 재고 복구됨' : !picks.some(Boolean) ? '확인 필요(제품 미선택)' : over ? '초과 - 연락 후 환불' : '정상',
        cancel,
        ...SHIP.map(t => ans[t] || ''),
        r.getId(),
      ]);
    });

    // 폼 화면 갱신: 남은 수량 표시, 품절 처리
    let soldOut = 0;
    STOCK.forEach((s, k) => {
      const item = findChoice_(form, s.name);
      if (!item) return;
      const left = Math.max(0, s.qty - used[k]);
      if (left === 0) {
        soldOut++;
        item.setHelpText('준비한 수량이 모두 소진되었습니다.').setChoiceValues([SOLD]);
      } else {
        item.setHelpText(left <= HURRY ? '마감 임박! 소량 재고 · 선착순 판매' : '소량 재고 · 선착순 판매').setChoiceValues([YES, NO]);
      }
    });
    form.setAcceptingResponses(soldOut < STOCK.length);

    writeSheet_(form, rows, used);
  } finally {
    lock.releaseLock();
  }
}

// 응답 시트에 '접수현황' 탭을 새로 그립니다 (매번 전체 다시 계산)
function writeSheet_(form, rows, used) {
  let id;
  try { id = form.getDestinationId(); } catch (e) { return; }
  const ss = SpreadsheetApp.openById(id);
  const sh = ss.getSheetByName('접수현황') || ss.insertSheet('접수현황');
  sh.clear();
  const head = ['순번', '접수 시각', '이름', '연락처', ...STOCK.map(s => s.short || s.name.split(' ')[0]), '결과', CANCEL_HEAD, ...SHIP, 'ID'];
  const resCol = 5 + STOCK.length; // '결과' 열 번호
  const cancelCol = resCol + 1;    // '취소' 체크 열 번호
  const sum = head.map(() => '');
  sum[3] = '남은 수량';
  STOCK.forEach((s, k) => { sum[4 + k] = Math.max(0, s.qty - used[k]) + ' / ' + s.qty; });
  sum[cancelCol - 1] = '← 미입금 등으로 취소하면 체크';
  sh.getRange(1, 1, 1, head.length).setValues([sum]).setFontWeight('bold').setBackground('#f4f4f4');
  sh.getRange(2, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#0d0d0d').setFontColor('#ffffff');
  if (rows.length) {
    sh.getRange(3, 1, rows.length, head.length).setValues(rows);
    sh.getRange(3, 2, rows.length, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange(3, cancelCol, rows.length, 1).insertCheckboxes();
    const res = sh.getRange(3, resCol, rows.length, 1);
    const whole = sh.getRange(3, 1, rows.length, head.length);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$' + colLetter_(cancelCol) + '3=TRUE')
        .setBackground('#eeeeee').setFontColor('#999999').setStrikethrough(true).setRanges([whole]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('초과').setBackground('#fde2e4').setFontColor('#d0021b').setRanges([res]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('확인').setBackground('#fff4cc').setRanges([res]).build(),
    ]);
  }
  sh.setFrozenRows(2);
  sh.autoResizeColumns(1, head.length);
  sh.hideColumns(head.length); // ID 열(내부용)은 숨김
}

// 접수현황 탭에서 '취소'에 체크된 신청의 ID 목록을 읽습니다 (다시 그리기 전에 체크를 기억하기 위해)
function readCancelled_(form) {
  const out = {};
  let id;
  try { id = form.getDestinationId(); } catch (e) { return out; }
  const sh = SpreadsheetApp.openById(id).getSheetByName('접수현황');
  if (!sh || sh.getLastRow() < 3) return out;
  const head = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0];
  const c = head.indexOf(CANCEL_HEAD), i = head.indexOf('ID');
  if (c < 0 || i < 0) return out;
  sh.getRange(3, 1, sh.getLastRow() - 2, head.length).getValues()
    .forEach(row => { if (row[c] === true && row[i]) out[row[i]] = true; });
  return out;
}

// '취소' 칸을 체크하거나 풀면 바로 재고를 다시 계산합니다 (setupStock 이 연결해 둡니다)
function onSheetEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  if (sh.getName() !== '접수현황' || e.range.getRow() < 3) return;
  const head = sh.getRange(2, 1, 1, sh.getLastColumn()).getValues()[0];
  const c = head.indexOf(CANCEL_HEAD) + 1;
  if (c > 0 && e.range.getColumn() <= c && e.range.getLastColumn() >= c) refreshStock();
}

function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function openForm_() {
  if (FORM_EDIT_URL.indexOf('docs.google.com/forms') < 0) {
    throw new Error('맨 위 FORM_EDIT_URL 에 폼 편집 링크를 붙여넣고 저장한 뒤 다시 실행해 주세요.');
  }
  return FormApp.openByUrl(FORM_EDIT_URL);
}

function findChoice_(form, title) {
  const it = form.getItems(FormApp.ItemType.MULTIPLE_CHOICE).find(i => i.getTitle() === title);
  return it ? it.asMultipleChoiceItem() : null;
}
