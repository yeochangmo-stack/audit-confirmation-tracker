/**
 * 감사 조회서 회수 관리 트래커 (Audit Confirmation Tracker)
 * Google Apps Script - 이벤트 기반 상태 전환, 금액 수정 재검증 및 동적 정렬 컨트롤러
 *
 * [주요 기능]
 * 1. B1 드롭다운('발송일 오래된 순' / '금액 내림차순') 변경 시 해당 시트 자동 정렬
 * 2. 1_조회서리스트에서 회수완료 체크 시 회신금액 누락 검증(Null 차단) 후 차이 유무에 따라 자동 분기 이동
 *    - 차이금액 0원: 4_정상회수리스트로 이동
 *    - 차이금액 발생: 2_미소명리스트로 이동
 * 3. 2_미소명리스트에서 소명완료 체크 시 3_소명완료리스트로 이동
 * 4. 이동된 시트에서 체크 해제 시 직전 단계 시트로 자동 복귀(Rollback)
 * 5. 회수 완료 시트(2·3·4번)에서 장부금액(F열) 또는 회신금액(G열) 수정 시 상태 자동 재검증 및 재분류
 * 6. 12열(1·4번 시트)과 13열(2·3번 시트) 간 스키마 자동 변환 및 수식(XLOOKUP 등) 재바인딩
 */

const QUEUE_SHEETS = [
  '1_조회서리스트',
  '2_미소명리스트',
  '3_소명완료리스트',
  '4_정상회수리스트'
];

// 13열 구조(소명완료 열 포함) 시트 목록
const RESOLUTION_SHEETS = [
  '2_미소명리스트',
  '3_소명완료리스트'
];

// 회수 처리가 완료된 시트 목록 (금액 수정 시 상태 재검증 대상)
const RETURNED_SHEETS = [
  '2_미소명리스트',
  '3_소명완료리스트',
  '4_정상회수리스트'
];

function onEdit(e) {
  if (!e || !e.range) return;
  const range = e.range;
  // 다중 셀 동시 편집 시 오작동 방지
  if (range.getNumRows() > 1 || range.getNumColumns() > 1) return;

  const sheet = range.getSheet();
  const sheetName = sheet.getName();
  if (!QUEUE_SHEETS.includes(sheetName)) return;

  const row = range.getRow();
  const col = range.getColumn();
  const val = e.value;

  // 1. B1 정렬 기준 드롭다운 변경 시 자동 정렬
  if (row === 1 && col === 2) {
    sortQueueSheet(sheet);
    return;
  }

  // 데이터 행(4행 이상) 및 조회서번호(A열)가 존재하는 행만 처리
  if (row < 4) return;
  const confId = sheet.getRange(row, 1).getValue();
  if (!confId) return;

  const ss = e.source;

  // 2. 회수 완료 시트(2·3·4번)에서 장부금액(F열=6) 또는 회신금액(G열=7) 수정 시 상태 재검증
  if (RETURNED_SHEETS.includes(sheetName) && (col === 6 || col === 7)) {
    revalidateAmountEdit(ss, sheet, row, col, confId);
    return;
  }

  // 3. [1_조회서리스트]에서 회수완료(J열=10) 체크 시
  if (sheetName === '1_조회서리스트' && col === 10 && val === 'TRUE') {
    const replyVal = sheet.getRange(row, 7).getValue(); // G열: 회신금액

    // 회신금액이 비어 있거나 숫자가 아니면 체크를 취소하고 경고 메시지 출력
    if (!isValidNumber(replyVal)) {
      range.setValue(false);
      ss.toast('회신금액이 존재해야 회신체크 가능합니다.', '입력 오류', 4);
      SpreadsheetApp.getUi().alert('회신금액이 존재해야 회신체크 가능합니다.');
      return;
    }

    const bookVal = sheet.getRange(row, 6).getValue(); // F열: 장부금액
    const bookAmt = isValidNumber(bookVal) ? Number(bookVal) : 0;
    const diff = bookAmt - Number(replyVal);

    if (diff === 0) {
      moveRowToSheet(sheet, row, '4_정상회수리스트', true, false);
      ss.toast(`${confId} 항목이 4_정상회수리스트로 이동되었습니다.`, '정상 회수', 3);
    } else {
      moveRowToSheet(sheet, row, '2_미소명리스트', true, false);
      ss.toast(`${confId} 항목이 2_미소명리스트로 이동되었습니다.`, '차이 발생', 3);
    }
    return;
  }

  // 4. [2_미소명리스트]에서의 체크박스 동작
  if (sheetName === '2_미소명리스트') {
    // 소명완료(K열=11) 체크 -> 3_소명완료리스트로 이동
    if (col === 11 && val === 'TRUE') {
      moveRowToSheet(sheet, row, '3_소명완료리스트', true, true);
      ss.toast(`${confId} 항목이 3_소명완료리스트로 이동되었습니다.`, '소명 완료', 3);
      return;
    }
    // 회수완료(J열=10) 체크 해제 -> 1_조회서리스트로 복귀
    if (col === 10 && val === 'FALSE') {
      moveRowToSheet(sheet, row, '1_조회서리스트', false, false);
      ss.toast(`${confId} 항목이 1_조회서리스트로 복귀되었습니다.`, '회수 취소', 3);
      return;
    }
  }

  // 5. [3_소명완료리스트]에서의 체크 해제 복귀 동작
  if (sheetName === '3_소명완료리스트') {
    // 소명완료(K열=11) 체크 해제 -> 2_미소명리스트로 복귀
    if (col === 11 && val === 'FALSE') {
      moveRowToSheet(sheet, row, '2_미소명리스트', true, false);
      ss.toast(`${confId} 항목이 2_미소명리스트로 복귀되었습니다.`, '소명 취소', 3);
      return;
    }
    // 회수완료(J열=10) 체크 해제 -> 1_조회서리스트로 복귀
    if (col === 10 && val === 'FALSE') {
      moveRowToSheet(sheet, row, '1_조회서리스트', false, false);
      ss.toast(`${confId} 항목이 1_조회서리스트로 복귀되었습니다.`, '회수 취소', 3);
      return;
    }
  }

  // 6. [4_정상회수리스트]에서 회수완료(J열=10) 체크 해제 -> 1_조회서리스트로 복귀
  if (sheetName === '4_정상회수리스트' && col === 10 && val === 'FALSE') {
    moveRowToSheet(sheet, row, '1_조회서리스트', false, false);
    ss.toast(`${confId} 항목이 1_조회서리스트로 복귀되었습니다.`, '회수 취소', 3);
    return;
  }
}

/**
 * 회수 완료 시트(2·3·4번)에서 장부금액/회신금액 수정 시 상태 자동 재검증 및 재분류
 */
function revalidateAmountEdit(ss, sheet, row, col, confId) {
  const sheetName = sheet.getName();
  const bookVal = sheet.getRange(row, 6).getValue();
  const replyVal = sheet.getRange(row, 7).getValue();

  // 회신금액이 삭제되었거나 유효한 숫자가 아닌 경우 -> 1_조회서리스트로 복귀
  if (!isValidNumber(replyVal)) {
    moveRowToSheet(sheet, row, '1_조회서리스트', false, false);
    ss.toast(`${confId} 회신금액 누락으로 1_조회서리스트로 복귀되었습니다.`, '상태 재검증', 4);
    return;
  }

  // 장부금액이 비어 있거나 숫자가 아닌 경우 오분류 방지
  if (!isValidNumber(bookVal)) {
    ss.toast('장부금액은 숫자로 입력해야 합니다.', '입력 오류', 4);
    return;
  }

  const diff = Number(bookVal) - Number(replyVal);

  // 차이가 0원이 된 경우: 2·3번 시트에 있었다면 4_정상회수리스트로 이동
  if (diff === 0) {
    if (sheetName !== '4_정상회수리스트') {
      moveRowToSheet(sheet, row, '4_정상회수리스트', true, false);
      ss.toast(`${confId} 금액 일치로 4_정상회수리스트로 이동되었습니다.`, '상태 재검증', 3);
      return;
    }
  } else {
    // 차이가 존재하는 경우: 4번(차이 발생) 또는 3번(기존 소명 재검토 필요) -> 2_미소명리스트로 이동
    if (sheetName === '4_정상회수리스트') {
      moveRowToSheet(sheet, row, '2_미소명리스트', true, false);
      ss.toast(`${confId} 금액 차이 발생으로 2_미소명리스트로 이동되었습니다.`, '상태 재검증', 3);
      return;
    }
    if (sheetName === '3_소명완료리스트') {
      moveRowToSheet(sheet, row, '2_미소명리스트', true, false);
      ss.toast(`${confId} 금액 수정으로 재소명이 필요하여 2_미소명리스트로 이동되었습니다.`, '상태 재검증', 4);
      return;
    }
  }

  // 동일 시트에 유지되는 경우, 장부금액 수정 및 금액 내림차순 정렬 상태라면 정렬 갱신
  if (col === 6 && sheet.getRange('B1').getValue() === '금액 내림차순') {
    sortQueueSheet(sheet);
  }
}

/**
 * 12열(1·4번 시트)과 13열(2·3번 시트) 간 스키마를 자동 변환하여 행 이동
 */
function moveRowToSheet(sourceSheet, sourceRow, targetSheetName, isReturned, isResolved) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = ss.getSheetByName(targetSheetName);
  if (!targetSheet) return;

  const isSource13 = RESOLUTION_SHEETS.includes(sourceSheet.getName());
  const isTarget13 = RESOLUTION_SHEETS.includes(targetSheetName);
  const srcCols = isSource13 ? 13 : 12;

  const vals = sourceSheet.getRange(sourceRow, 1, 1, srcCols).getValues()[0];
  const note = isSource13 ? vals[12] : vals[11];

  const targetLastRow = getLastDataRow(targetSheet);
  const targetRow = targetLastRow + 1;

  if (targetRow > targetSheet.getMaxRows()) {
    targetSheet.insertRowAfter(targetSheet.getMaxRows());
  }

  if (isTarget13) {
    const newRow = [
      vals[0], vals[1], '', vals[3], vals[4], vals[5], vals[6],
      '', '', isReturned, isResolved, '', note
    ];
    targetSheet.getRange(targetRow, 1, 1, 13).setValues([newRow]);
    targetSheet.getRange(targetRow, 10, 1, 2).insertCheckboxes();
    targetSheet.getRange(targetRow, 10).setValue(isReturned);
    targetSheet.getRange(targetRow, 11).setValue(isResolved);
  } else {
    const newRow = [
      vals[0], vals[1], '', vals[3], vals[4], vals[5], vals[6],
      '', '', isReturned, '', note
    ];
    targetSheet.getRange(targetRow, 1, 1, 12).setValues([newRow]);
    targetSheet.getRange(targetRow, 10).insertCheckboxes();
    targetSheet.getRange(targetRow, 10).setValue(isReturned);
  }

  applyRowFormulasAndFormats(targetSheet, targetRow);

  sourceSheet.deleteRow(sourceRow);
  sortQueueSheet(targetSheet);
  sortQueueSheet(sourceSheet);
}

/**
 * B1 셀의 정렬 기준('발송일 오래된 순' / '금액 내림차순')에 맞춰 데이터 행 정렬
 */
function sortQueueSheet(sheet) {
  const lastRow = getLastDataRow(sheet);
  if (lastRow <= 4) return;

  const numCols = RESOLUTION_SHEETS.includes(sheet.getName()) ? 13 : 12;
  const sortOption = sheet.getRange('B1').getValue();
  const dataRange = sheet.getRange(4, 1, lastRow - 3, numCols);

  if (sortOption === '금액 내림차순') {
    dataRange.sort({ column: 6, ascending: false });
  } else {
    dataRange.sort({ column: 5, ascending: true });
  }

  for (let r = 4; r <= lastRow; r++) {
    applyRowFormulasAndFormats(sheet, r);
  }
}

/**
 * 시트 구조(12열 vs 13열)에 맞춰 자동 계산 수식 및 표시 형식 적용
 */
function applyRowFormulasAndFormats(sheet, row) {
  const is13 = RESOLUTION_SHEETS.includes(sheet.getName());
  const emailCol = is13 ? 12 : 11;

  sheet.getRange(row, 3).setFormula(`=IF(B${row}="","",XLOOKUP(B${row},'5_거래처마스터'!$A:$A,'5_거래처마스터'!$B:$B,"미등록"))`);
  sheet.getRange(row, 8).setFormula(`=IF(G${row}="","",F${row}-G${row})`);
  sheet.getRange(row, 9).setFormula(`=IF(OR(E${row}="",J${row}=TRUE),"",TODAY()-E${row})`);
  sheet.getRange(row, emailCol).setFormula(`=IF(B${row}="","",XLOOKUP(B${row},'5_거래처마스터'!$A:$A,'5_거래처마스터'!$E:$E,""))`);

  sheet.getRange(row, 5).setNumberFormat('yyyy-mm-dd');
  sheet.getRange(row, 6, 1, 3).setNumberFormat('#,##0');
}

/**
 * 유효한 숫자 입력 여부 확인 (빈 문자열·null·불리언 제외)
 */
function isValidNumber(v) {
  if (v === '' || v === null || v === undefined || typeof v === 'boolean') return false;
  return !isNaN(Number(v)) && isFinite(Number(v));
}

/**
 * A열(조회서번호) 기준 마지막 실제 데이터 행 번호 반환
 */
function getLastDataRow(sheet) {
  const maxRow = sheet.getLastRow();
  if (maxRow < 4) return 3;
  const colA = sheet.getRange(4, 1, maxRow - 3, 1).getValues();
  for (let i = colA.length - 1; i >= 0; i--) {
    if (colA[i][0] !== '' && colA[i][0] !== null) {
      return i + 4;
    }
  }
  return 3;
}
