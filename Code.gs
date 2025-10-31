/**
 * @OnlyCurrentDoc
 *
 * 중요: 이 파일의 handleEditTrigger 함수는 Apps Script 편집기의 '트리거' 메뉴에서
 * 'On edit' 이벤트에 대한 설치형(Installable) 트리거로 직접 설정해야 합니다.
 * 이렇게 해야 MailApp과 같이 사용자 권한이 필요한 서비스가 정상적으로 작동합니다.
 */

/**
 * 시트 수정 이벤트를 처리하는 메인 함수 (설치형 트리거로 등록 필요).
 * 데이터 유효성 검사, 중복 제거, 재고 확인 알림 등의 작업을 수행합니다.
 * @param {Object} e - onEdit 이벤트 객체.
 */
function handleEditTrigger(e) {
  const range = e.range;
  const sheet = range.getSheet();
  const editedCell = sheet.getRange(range.getRow(), range.getColumn());
  let cellValue = editedCell.getValue();

  // --- 7. 데이터 유효성 검사 및 정리 ---

  // 1. 공백 제거 (모든 셀에 적용)
  if (typeof cellValue === 'string') {
    const trimmedValue = cellValue.trim();
    if (cellValue !== trimmedValue) {
      editedCell.setValue(trimmedValue);
      cellValue = trimmedValue; // 공백 제거된 값으로 변수 업데이트
    }
  }

  // 2. 이메일 유효성 검사 ('사용자 정보' 시트의 A열에만 적용)
  if (sheet.getName() === "사용자 정보" && range.getColumn() == 1) {
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
    if (typeof cellValue === 'string' && cellValue.length > 0) {
      if (emailRegex.test(cellValue)) {
        editedCell.setBackground(null); // 유효하면 기본 배경색으로
      } else {
        editedCell.setBackground('#FFC0CB'); // 유효하지 않으면 핑크색으로 변경
      }
    } else {
      editedCell.setBackground(null); // 빈 셀이면 기본 배경색으로
    }
  }

  // 3. 중복 데이터 제거 ('고객 목록' 시트의 C열(고객 ID)을 기준으로 검사)
  if (sheet.getName() === "고객 목록" && range.getColumn() == 3 && cellValue != "") {
    const idColumn = sheet.getRange("C:C");
    const values = idColumn.getValues();
    let duplicate = false;
    // 새로 입력된 값을 제외하고 중복 검사
    for (let i = 0; i < values.length; i++) {
      if (i === (range.getRow() - 1)) continue; // 현재 수정 중인 셀은 건너뜀
      if (values[i][0] == cellValue) {
        duplicate = true;
        break;
      }
    }

    if (duplicate) {
      editedCell.clearContent(); // 중복 값 제거
      SpreadsheetApp.getActiveSpreadsheet().toast("중복된 고객 ID입니다. 다른 ID를 입력해주세요.", "중복 데이터 감지", 5);
    }
  }

  // --- 12. 알림 기능 ---
  checkStockAndSendEmail(e);
}

/**
 * 특정 셀의 값이 임계치 미만으로 변경되면 이메일 알림을 보냅니다.
 * 이 함수는 handleEditTrigger(e) 내에서 호출됩니다.
 * @param {Object} e - onEdit 이벤트 객체.
 */
function checkStockAndSendEmail(e) {
  const sheetName = "재고";    // 모니터링할 시트 이름
  const columnToWatch = 2;   // 모니터링할 열 (B열)
  const threshold = 10;      // 알림을 보낼 임계값
  const recipientEmail = "user@example.com"; // 알림을 받을 이메일 주소

  const range = e.range;
  const sheet = range.getSheet();

  // '재고' 시트의 B열이 수정되었고, 헤더 행(1행)이 아닌 경우에만 실행
  if (sheet.getName() === sheetName && range.getColumn() === columnToWatch && range.getRow() > 1) {
    const stockValue = range.getValue();

    if (typeof stockValue === 'number' && stockValue < threshold) {
      const productName = sheet.getRange(range.getRow(), 1).getValue(); // A열의 제품명
      const subject = `[재고 부족 알림] ${productName} 재고 부족`;
      const body = `${productName}의 재고가 ${stockValue}개로, 설정된 임계값(${threshold}개) 미만입니다. 재고를 확인해주세요.`;

      MailApp.sendEmail(recipientEmail, subject, body);
    }
  }
}

/**
 * 중요 Sheets 파일의 데이터를 주기적으로 Drive의 백업 폴더에 복사하여 기록을 보관합니다.
 */
function createBackup() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const spreadsheetName = spreadsheet.getName();
  const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
  const backupFileName = `${spreadsheetName} - ${timestamp} 백업`;
  const backupFolderName = "스프레드시트 백업";

  const folders = DriveApp.getFoldersByName(backupFolderName);
  const backupFolder = folders.hasNext() ? folders.next() : DriveApp.getRootFolder().createFolder(backupFolderName);

  DriveApp.getFileById(spreadsheet.getId()).makeCopy(backupFileName, backupFolder);
}

/**
 * 공급가액을 기준으로 부가가치세(10%)를 계산합니다.
 * @param {number} amount - 부가세를 계산할 공급가액.
 * @return {number} 계산된 부가세 (10%).
 * @customfunction
 */
function CALCULATE_VAT(amount) {
  if (typeof amount !== 'number') {
    return "유효한 숫자를 입력하세요.";
  }
  return amount * 0.1;
}

/**
 * 외부 API를 호출하여 최신 환율 정보를 가져와 시트에 업데이트합니다.
 */
function updateExchangeRate() {
  const sheetName = "환율정보";
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName) || SpreadsheetApp.getActiveSpreadsheet().insertSheet(sheetName);

  try {
    const response = UrlFetchApp.fetch("https://api.exchangerate-api.com/v4/latest/USD");
    const data = JSON.parse(response.getContentText());
    const krwRate = data.rates.KRW;
    const lastUpdated = new Date(data.time_last_updated * 1000);
    const formattedLastUpdated = Utilities.formatDate(lastUpdated, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");

    sheet.getRange("A1:B2").setValues([
      ["최종 업데이트 시각", formattedLastUpdated],
      ["USD/KRW 환율", krwRate]
    ]);
  } catch (error) {
    sheet.getRange("A1:B1").setValues([["에러 발생", error.toString()]]);
  }
}

/**
 * 대시보드 시트의 특정 셀에 있는 수식을 강제로 새로고침하여 데이터를 업데이트합니다.
 */
function refreshDashboard() {
  const sheetName = "대시보드";
  const cellNotation = "A1";
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);

  if (!sheet) {
    console.log(`'${sheetName}' 시트를 찾을 수 없습니다.`);
    return;
  }

  const cell = sheet.getRange(cellNotation);
  const formula = cell.getFormula();

  if (formula) {
    cell.clearContent();
    SpreadsheetApp.flush();
    cell.setFormula(formula);
    console.log(`'${sheetName}' 시트의 ${cellNotation} 셀이 성공적으로 새로고침되었습니다.`);
  } else {
    console.log(`${cellNotation} 셀에 수식이 없습니다.`);
  }
}

/**
 * Google Forms 제출 데이터를 Sheets에 기록하고 자동으로 처리합니다.
 * @param {Object} e - onFormSubmit 이벤트 객체.
 */
function onFormSubmit(e) {
  const response = e.namedValues;
  const range = e.range;
  const sheet = range.getSheet();
  const responseRow = range.getRow();
  const costQuestion = '비용(원)';
  const statusColumnHeader = '처리 상태';

  if (response[costQuestion]) {
    const cost = parseFloat(response[costQuestion][0].replace(/[^0-9.-]+/g,""));
    const status = (cost >= 100000) ? '관리자 승인 필요' : '자동 승인';

    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    let statusColumnIndex = headers.indexOf(statusColumnHeader) + 1;

    if (statusColumnIndex === 0) {
      statusColumnIndex = sheet.getLastColumn() + 1;
      sheet.getRange(1, statusColumnIndex).setValue(statusColumnHeader);
    }
    sheet.getRange(responseRow, statusColumnIndex).setValue(status);
  }
}
