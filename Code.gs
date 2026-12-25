function doGet(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const params = (e && e.parameter) ? e.parameter : {};

    // =========================================================================
    // 0. PIN 보안 인증 (Apps Script 프로젝트 설정 -> 스크립트 속성 'APP_PIN')
    // =========================================================================
    const savedPin = String(PropertiesService.getScriptProperties().getProperty('APP_PIN') || '').trim();
    if (savedPin) {
      const reqPin = String(params.pin || '').trim();
      if (reqPin !== savedPin) {
        return ContentService.createTextOutput(JSON.stringify({
          status: 'unauthorized',
          code: 'INVALID_PIN',
          message: 'PIN 번호가 올바르지 않습니다.'
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }

    // =========================================================================
    // 1. 웹 앱에서 [내역 입력 / 일괄 입력 / 수정 / 삭제 / 고정지출 체크 / 기준·예산 수정] 요청 처리
    // =========================================================================
    if (
      params.action === 'addTransaction' ||
      params.action === 'addBatchTransactions' ||
      params.action === 'updateTransaction' ||
      params.action === 'deleteTransaction' ||
      params.action === 'toggleFixedChecklist' ||
      params.action === 'updateCardTarget' ||
      params.action === 'updateCategoryBudget'
    ) {
      if (params.action === 'updateCardTarget') {
        const mobSheet = ss.getSheetByName('📱 모바일 요약');
        if (!mobSheet) {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: "'📱 모바일 요약' 시트를 찾을 수 없습니다."
          })).setMimeType(ContentService.MimeType.JSON);
        }

        const targetRow = parseInt(params.row, 10);
        const targetCol = parseInt(params.col, 10);
        const amountVal = Number(params.amount);

        if (!targetRow || !targetCol || isNaN(amountVal) || amountVal < 0) {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: '카드 실적 기준 셀 좌표 또는 금액이 올바르지 않습니다.'
          })).setMimeType(ContentService.MimeType.JSON);
        }

        mobSheet.getRange(targetRow, targetCol).setValue(amountVal);
        SpreadsheetApp.flush();

        return ContentService.createTextOutput(JSON.stringify({
          status: 'ok',
          row: targetRow,
          col: targetCol,
          amount: amountVal
        })).setMimeType(ContentService.MimeType.JSON);
      }

      if (params.action === 'updateCategoryBudget') {
        const dashSheet = ss.getSheets().find(sh => sh.getName().indexOf('월별 대시보드') !== -1 || sh.getName().indexOf('대시보드') !== -1);
        if (!dashSheet) {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: "'월별 대시보드' 시트를 찾을 수 없습니다."
          })).setMimeType(ContentService.MimeType.JSON);
        }

        const targetRow = parseInt(params.row, 10);
        const targetCol = parseInt(params.col, 10);
        const amountVal = Number(params.amount);

        if (!targetRow || !targetCol || isNaN(amountVal) || amountVal < 0) {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: '카테고리 예산 셀 좌표 또는 금액이 올바르지 않습니다.'
          })).setMimeType(ContentService.MimeType.JSON);
        }

        dashSheet.getRange(targetRow, targetCol).setValue(amountVal);
        SpreadsheetApp.flush();

        return ContentService.createTextOutput(JSON.stringify({
          status: 'ok',
          row: targetRow,
          col: targetCol,
          amount: amountVal
        })).setMimeType(ContentService.MimeType.JSON);
      }

      if (params.action === 'toggleFixedChecklist') {
        const dashSheet = ss.getSheets().find(sh => sh.getName().indexOf('월별 대시보드') !== -1 || sh.getName().indexOf('대시보드') !== -1);
        if (!dashSheet) {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: "'월별 대시보드' 시트를 찾을 수 없습니다."
          })).setMimeType(ContentService.MimeType.JSON);
        }

        const targetRow = parseInt(params.row, 10);
        const targetCol = parseInt(params.col, 10);
        const checkedBool = String(params.checked) === 'true';

        if (!targetRow || !targetCol) {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: '체크리스트 셀 좌표(row, col)가 올바르지 않습니다.'
          })).setMimeType(ContentService.MimeType.JSON);
        }

        dashSheet.getRange(targetRow, targetCol).setValue(checkedBool);
        SpreadsheetApp.flush();

        return ContentService.createTextOutput(JSON.stringify({
          status: 'ok',
          row: targetRow,
          col: targetCol,
          checked: checkedBool
        })).setMimeType(ContentService.MimeType.JSON);
      }

      const allSheets = ss.getSheets();
      let txSheet = null;

      for (let s = 0; s < allSheets.length; s++) {
        const sName = allSheets[s].getName();
        if (sName !== '📱 모바일 요약' && (sName.indexOf('거래') !== -1 || sName.indexOf('내역') !== -1 || sName.indexOf('입력') !== -1)) {
          txSheet = allSheets[s];
          break;
        }
      }
      if (!txSheet) {
        txSheet = allSheets.find(sh => sh.getName() !== '📱 모바일 요약') || allSheets[0];
      }

      const disp = txSheet.getDataRange().getDisplayValues();
      let headerRow = 0;
      let colDate = -1, colYm = -1, colType = -1, colCat = -1, colDesc = -1, colAmt = -1, colMethod = -1, colNote = -1;

      for (let r = 0; r < Math.min(10, disp.length); r++) {
        const joined = disp[r].join('|');
        if (joined.indexOf('날짜') !== -1 || joined.indexOf('금액') !== -1) {
          headerRow = r;
          for (let c = 0; c < disp[r].length; c++) {
            const h = String(disp[r][c] || '').replace(/\s+/g, '');
            if (h === '날짜' || h.indexOf('일자') !== -1) colDate = c;
            else if (h.indexOf('년월') !== -1 || h.indexOf('연월') !== -1) colYm = c;
            else if (h.indexOf('구분') !== -1 || h.indexOf('유형') !== -1) colType = c;
            else if (h.indexOf('카테고리') !== -1 || h.indexOf('분류') !== -1) colCat = c;
            else if (h.indexOf('세부내역') !== -1 || h.indexOf('내용') !== -1 || h.indexOf('내역') !== -1 || h.indexOf('사용처') !== -1) colDesc = c;
            else if (h.indexOf('금액') !== -1) colAmt = c;
            else if (h.indexOf('결제') !== -1 || h.indexOf('수단') !== -1 || h.indexOf('카드') !== -1) colMethod = c;
            else if (h.indexOf('비고') !== -1 || h.indexOf('메모') !== -1) colNote = c;
          }
          break;
        }
      }

      if (colDate === -1) colDate = 0;
      if (colYm === -1) colYm = 1;
      if (colType === -1) colType = 2;
      if (colCat === -1) colCat = 3;
      if (colDesc === -1) colDesc = 4;
      if (colAmt === -1) colAmt = 5;
      if (colMethod === -1) colMethod = 6;
      if (colNote === -1) colNote = 7;

      function columnToLetter(colNum) {
        let letter = '';
        let n = colNum;
        while (n > 0) {
          const rem = (n - 1) % 26;
          letter = String.fromCharCode(65 + rem) + letter;
          n = Math.floor((n - 1) / 26);
        }
        return letter;
      }

      const templateRow = (txSheet.getLastRow() >= headerRow + 3) ? (headerRow + 3) : (headerRow + 2);
      const formatColCount = Math.max(8, colDate + 1, colYm + 1, colType + 1, colCat + 1, colDesc + 1, colAmt + 1, colMethod + 1, colNote + 1);
      const dateColLetter = columnToLetter(colDate + 1);

      function applyRowTemplate(targetRow) {
        if (targetRow <= headerRow + 1 || targetRow === templateRow) return;
        const srcRange = txSheet.getRange(templateRow, 1, 1, formatColCount);
        const dstRange = txSheet.getRange(targetRow, 1, 1, formatColCount);
        srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
        srcRange.copyTo(dstRange, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
      }

      function writeItemToRow(targetRow, item) {
        const dateStr = item.date || '';
        const ymMatch = dateStr.match(/^(\d{4})-(\d{2})-(\d{2})/);

        let dateValue = dateStr;

        if (ymMatch) {
          const yearNum = Number(ymMatch[1]);
          const monthNum = Number(ymMatch[2]);
          const dayNum = Number(ymMatch[3]);
          dateValue = new Date(yearNum, monthNum - 1, dayNum);
        }

        // 기준 행의 셀 서식 및 데이터 유효성 검사(드롭다운) 상속
        applyRowTemplate(targetRow);

        txSheet.getRange(targetRow, colDate + 1).setValue(dateValue);

        // B열(년월)은 항상 A열 날짜 연동 수식으로 유지 (대시보드 SUMIFS $C$3 기준과 일치)
        const ymCell = txSheet.getRange(targetRow, colYm + 1);
        const ymFormula = `=IF(${dateColLetter}${targetRow}="","",DATE(YEAR(${dateColLetter}${targetRow}),MONTH(${dateColLetter}${targetRow}),1))`;
        ymCell.setFormula(ymFormula);

        txSheet.getRange(targetRow, colType + 1).setValue(item.type || '지출');
        txSheet.getRange(targetRow, colCat + 1).setValue(item.category || '기타지출');
        txSheet.getRange(targetRow, colDesc + 1).setValue(item.desc || '');
        txSheet.getRange(targetRow, colAmt + 1).setValue(Number(item.amount || 0));
        txSheet.getRange(targetRow, colMethod + 1).setValue(item.method || '');

        if (item.note !== undefined) {
          const noteCell = txSheet.getRange(targetRow, colNote + 1);
          if (!noteCell.getFormula()) {
            noteCell.setValue(item.note || '');
          }
        }
      }

      if (params.action === 'deleteTransaction') {
        const delRow = Number(params.row);
        if (delRow > headerRow + 1) {
          const colsToClear = [colDate, colType, colCat, colDesc, colAmt, colMethod, colNote];
          colsToClear.forEach(cIdx => {
            const cell = txSheet.getRange(delRow, cIdx + 1);
            if (!cell.getFormula()) cell.clearContent();
          });
          const ymCell = txSheet.getRange(delRow, colYm + 1);
          if (!ymCell.getFormula()) ymCell.clearContent();
          SpreadsheetApp.flush();
        }
        return ContentService.createTextOutput(JSON.stringify({
          status: 'ok',
          deletedRow: delRow
        })).setMimeType(ContentService.MimeType.JSON);
      }

      if (params.action === 'addBatchTransactions') {
        const items = JSON.parse(params.items || '[]');
        if (!Array.isArray(items) || items.length === 0) {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: '일괄 반영할 항목이 없습니다.'
          })).setMimeType(ContentService.MimeType.JSON);
        }

        const savedRows = [];
        let scanIdx = headerRow + 1;

        for (let i = 0; i < items.length; i++) {
          let targetRow = -1;
          while (scanIdx < disp.length) {
            const dVal = String(disp[scanIdx][colDate] || '').trim();
            const aVal = String(disp[scanIdx][colAmt] || '').trim();
            const descVal = String(disp[scanIdx][colDesc] || '').trim();
            if (dVal === '' && aVal === '' && descVal === '') {
              targetRow = scanIdx + 1;
              scanIdx++;
              break;
            }
            scanIdx++;
          }
          if (targetRow === -1) {
            targetRow = txSheet.getLastRow() + 1;
          }
          writeItemToRow(targetRow, items[i]);
          savedRows.push(targetRow);
        }

        SpreadsheetApp.flush();
        return ContentService.createTextOutput(JSON.stringify({
          status: 'ok',
          savedSheet: txSheet.getName(),
          savedCount: savedRows.length,
          savedRows: savedRows
        })).setMimeType(ContentService.MimeType.JSON);
      }

      let targetRow = disp.length + 1;
      const reqRow = parseInt(params.row, 10);
      if (params.action === 'updateTransaction') {
        if (!isNaN(reqRow) && reqRow >= 2) {
          targetRow = reqRow;
        } else {
          return ContentService.createTextOutput(JSON.stringify({
            status: 'error',
            message: '수정할 행 번호(row)가 올바르지 않습니다: ' + params.row
          })).setMimeType(ContentService.MimeType.JSON);
        }
      } else {
        for (let r = headerRow + 1; r < disp.length; r++) {
          const dVal = String(disp[r][colDate] || '').trim();
          const aVal = String(disp[r][colAmt] || '').trim();
          const descVal = String(disp[r][colDesc] || '').trim();
          if (dVal === '' && aVal === '' && descVal === '') {
            targetRow = r + 1;
            break;
          }
        }
      }

      writeItemToRow(targetRow, params);
      SpreadsheetApp.flush();

      return ContentService.createTextOutput(JSON.stringify({
        status: 'ok',
        savedSheet: txSheet.getName(),
        savedRow: targetRow
      })).setMimeType(ContentService.MimeType.JSON);
    }

    // =========================================================================
    // 2. 일반 조회 요청: '📱 모바일 요약', '설정', 거래 내역 불러오기
    // =========================================================================
    const sheet = ss.getSheetByName('📱 모바일 요약');
    if (!sheet) {
      return ContentService.createTextOutput(JSON.stringify({
        status: 'error',
        message: "'📱 모바일 요약' 시트를 찾을 수 없습니다."
      })).setMimeType(ContentService.MimeType.JSON);
    }

    if (params.targetYear && params.targetMonth) {
      const reqYear = Number(params.targetYear);
      const reqMonth = Number(params.targetMonth);
      const c3Cell = sheet.getRange('C3');
      const c3Val = c3Cell.getValue();
      if (c3Val instanceof Date) {
        c3Cell.setValue(new Date(reqYear, reqMonth - 1, 1));
      } else {
        c3Cell.setValue(`${reqYear}년 ${reqMonth}월`);
      }
      SpreadsheetApp.flush();
    }

    const range = sheet.getDataRange();
    const rawVals = range.getValues();
    const displayVals = range.getDisplayValues();
    const allSheets = ss.getSheets();

    function toNum(v) {
      if (typeof v === 'number') return isNaN(v) ? 0 : v;
      const cleaned = String(v || '').replace(/[^0-9.-]/g, '');
      return cleaned ? Number(cleaned) : 0;
    }

    function findValueByLabels(keywords) {
      for (let k = 0; k < keywords.length; k++) {
        const kw = keywords[k];
        for (let r = 0; r < displayVals.length; r++) {
          for (let c = 0; c < displayVals[r].length; c++) {
            const cellText = String(displayVals[r][c] || '').replace(/\s+/g, '');
            const cleanKw = kw.replace(/\s+/g, '');
            if (cellText.indexOf(cleanKw) !== -1) {
              if (c + 1 < rawVals[r].length && typeof rawVals[r][c + 1] === 'number') {
                return {
                  val: rawVals[r][c + 1],
                  dispC: String(displayVals[r][c + 1] || ''),
                  dispD: String(displayVals[r][c + 2] || ''),
                  matched: `${r + 1}행 "${displayVals[r][c]}" -> ${rawVals[r][c + 1]}`
                };
              }
              for (let nextC = c + 1; nextC < rawVals[r].length; nextC++) {
                if (typeof rawVals[r][nextC] === 'number') {
                  return {
                    val: rawVals[r][nextC],
                    dispC: String(displayVals[r][nextC] || ''),
                    dispD: String(displayVals[r][nextC + 1] || ''),
                    matched: `${r + 1}행 "${displayVals[r][c]}" -> ${rawVals[r][nextC]}`
                  };
                }
              }
              return {
                val: toNum(rawVals[r][2]),
                dispC: String(displayVals[r][2] || ''),
                dispD: String(displayVals[r][3] || ''),
                matched: `${r + 1}행 "${displayVals[r][c]}" -> C열(${displayVals[r][2]})`
              };
            }
          }
        }
      }
      return null;
    }

    const targetMonth = (displayVals[2] && displayVals[2][2]) ? displayVals[2][2] : '2026년 12월';

    const incObj = findValueByLabels(['총 수입', '당월 수입', '수입 합계']);
    const expObj = findValueByLabels(['총 지출', '당월 지출', '지출 합계']);

    let savObj = null;
    const savKeywords = ['당월저축', '총저축', '저축·투자', '저축투자', '선저축', '저축합계', '저축액', '저축', '투자'];
    for (let k = 0; k < savKeywords.length && !savObj; k++) {
      const kw = savKeywords[k];
      for (let r = 0; r < displayVals.length && !savObj; r++) {
        for (let c = 0; c < displayVals[r].length && !savObj; c++) {
          const cellText = String(displayVals[r][c] || '').replace(/\s+/g, '');
          if (cellText.indexOf(kw) !== -1 && cellText.indexOf('비율') === -1 && cellText.indexOf('목표') === -1 && cellText.indexOf('률') === -1) {
            for (let scanC = 0; scanC < rawVals[r].length; scanC++) {
              if (scanC === c) continue;
              const numVal = toNum(rawVals[r][scanC]);
              const dispStr = String(displayVals[r][scanC] || '');
              if (numVal > 0 && dispStr.indexOf('%') === -1) {
                savObj = {
                  val: numVal,
                  dispC: dispStr,
                  dispD: '',
                  matched: `${r + 1}행 "${displayVals[r][c]}" -> ${scanC + 1}열(${dispStr})`
                };
                break;
              }
            }
          }
        }
      }
    }
    if (!savObj) {
      savObj = findValueByLabels(['총 저축', '당월 저축', '저축']);
    }

    const netObj = findValueByLabels(['순 여유', '순 수지', '잔여 예산', '여유 자금']);
    const budgetObj = findValueByLabels(['목표 예산', '변동지출 목표']);
    const varSpentObj = findValueByLabels(['변동지출 누적']);
    const remDaysObj = findValueByLabels(['남은 일수']);
    const dailyLimitObj = findValueByLabels(['하루 권장']);
    const paceStatusObj = findValueByLabels(['소비 속도']);

    const samsungObj = findValueByLabels(['삼성카드']);
    const wooriObj = findValueByLabels(['DA@카드']);

    const nwObj = findValueByLabels(['현재 순자산', '순자산 (Net', '순자산']);
    const assetObj = findValueByLabels(['총 자산']);
    const liabObj = findValueByLabels(['총 부채']);

    const srPctObj = findValueByLabels(['실제 선저축', '실제 저축', '현재 저축률', '선저축률']);
    const srTargetObj = findValueByLabels(['목표 선저축', '목표 비율']);

    // =========================================================================
    // [개선] '설정' 시트에서 수입·지출·저축 카테고리 및 결제수단 동적 추출
    // =========================================================================
    const settingOptions = {
      categories: {
        '수입': [],
        '지출': [],
        '저축': []
      },
      methods: []
    };
    const settingSheet = allSheets.find(sh => sh.getName().indexOf('설정') !== -1);
    if (settingSheet) {
      const sDisp = settingSheet.getDataRange().getDisplayValues();

      function extractSettingColumn(matcherFn) {
        const list = [];
        let foundRow = -1;
        let foundCol = -1;
        for (let r = 0; r < Math.min(10, sDisp.length); r++) {
          for (let c = 0; c < sDisp[r].length; c++) {
            const h = String(sDisp[r][c] || '').replace(/\s+/g, '');
            if (matcherFn(h)) {
              foundRow = r;
              foundCol = c;
              break;
            }
          }
          if (foundRow !== -1) break;
        }
        if (foundRow === -1 || foundCol === -1) return list;

        for (let r = foundRow + 1; r < sDisp.length; r++) {
          const val = String(sDisp[r][foundCol] || '').trim();
          if (!val) {
            if (list.length > 0) break;
            continue;
          }
          if (val.indexOf('합계') !== -1 || val.indexOf('총계') !== -1) break;
          if (list.indexOf(val) === -1) {
            list.push(val);
          }
        }
        return list;
      }

      settingOptions.categories['수입'] = extractSettingColumn(h => h === '수입카테고리');
      settingOptions.categories['지출'] = extractSettingColumn(h => h === '지출카테고리' || h === '카테고리' || h === '분류명' || h === '카테고리명');
      settingOptions.categories['저축'] = extractSettingColumn(h => h === '저축카테고리' || h === '저축·투자카테고리' || h === '투자카테고리');
      settingOptions.methods = extractSettingColumn(h => h === '결제수단' || h === '결제수단목록');
    }

    const settingCategories = settingOptions.categories['지출'];

    // 기본 카테고리 + '설정' 시트에서 읽은 모든 지출 카테고리 통합 (중복 제거)
    const defaultCatKeywords = [
      '식비', '카페/간식', '주거/통신', '생활/마트', '교통/차량', '문화/여가',
      '쇼핑/패션', '의료/건강', '교육/자기계발', '경조사/회비', '기타지출'
    ];
    const allAllowedCategories = Array.from(new Set([...settingCategories, ...defaultCatKeywords]));

    // '📱 모바일 요약' 시트에서 카테고리별 지출 행 파싱 (카테고리 섹션 내부의 모든 항목 포함)
    const categories = [];
    const seenCats = {};
    let inCategorySection = false;

    for (let r = 0; r < displayVals.length; r++) {
      const colA = String(displayVals[r][0] || '').trim();
      const label = String(displayVals[r][1] || '').trim();
      const rowJoined = displayVals[r].join('|');

      if (rowJoined.indexOf('카테고리별') !== -1) {
        inCategorySection = true;
        continue;
      }

      if (inCategorySection) {
        if (!label || label.indexOf('합계') !== -1 || label.indexOf('총계') !== -1 || colA.indexOf('💳') !== -1 || colA.indexOf('💎') !== -1) {
          if (categories.length > 0 && (!label || label.indexOf('합계') !== -1)) {
            inCategorySection = false;
          }
          continue;
        }
        const amt = toNum(rawVals[r][2]);
        const ratio = String(displayVals[r][3] || '').trim();
        if (amt > 0 && !seenCats[label]) {
          categories.push({ name: label, amount: amt, ratio: ratio });
          seenCats[label] = true;
        }
      } else if (label && allAllowedCategories.indexOf(label) !== -1 && !seenCats[label]) {
        const amt = toNum(rawVals[r][2]);
        const ratio = String(displayVals[r][3] || '').trim();
        if (amt > 0) {
          categories.push({ name: label, amount: amt, ratio: ratio });
          seenCats[label] = true;
        }
      }
    }

    // 거래내역 시트에서 당월 상세 소비 목록 읽어오기
    const transactions = [];
    let txSheet = null;
    for (let s = 0; s < allSheets.length; s++) {
      const sName = allSheets[s].getName();
      if (sName !== '📱 모바일 요약' && (sName.indexOf('거래') !== -1 || sName.indexOf('내역') !== -1 || sName.indexOf('입력') !== -1)) {
        txSheet = allSheets[s];
        break;
      }
    }

    if (txSheet) {
      const txDisp = txSheet.getDataRange().getDisplayValues();
      const txRaw = txSheet.getDataRange().getValues();
      let headerRow = 0;
      let colDate = 0, colType = 2, colCat = 3, colDesc = 4, colAmt = 5, colMethod = 6, colNote = 7;
      for (let r = 0; r < Math.min(10, txDisp.length); r++) {
        const rowJoined = txDisp[r].join('|');
        if (rowJoined.indexOf('날짜') !== -1 || rowJoined.indexOf('금액') !== -1) {
          headerRow = r;
          for (let c = 0; c < txDisp[r].length; c++) {
            const h = String(txDisp[r][c] || '').replace(/\s+/g, '');
            if (h === '날짜' || h.indexOf('일자') !== -1) colDate = c;
            else if (h.indexOf('구분') !== -1 || h.indexOf('유형') !== -1) colType = c;
            else if (h.indexOf('카테고리') !== -1 || h.indexOf('분류') !== -1) colCat = c;
            else if (h.indexOf('세부내역') !== -1 || h.indexOf('내용') !== -1 || h.indexOf('내역') !== -1) colDesc = c;
            else if (h.indexOf('금액') !== -1) colAmt = c;
            else if (h.indexOf('결제') !== -1 || h.indexOf('수단') !== -1 || h.indexOf('카드') !== -1) colMethod = c;
            else if (h.indexOf('비고') !== -1 || h.indexOf('메모') !== -1) colNote = c;
          }
          break;
        }
      }

      const ymMatch = String(targetMonth).match(/(\d{4})\D+(\d{1,2})/);
      const targetYear = ymMatch ? ymMatch[1] : '2026';
      const targetMonNum = ymMatch ? Number(ymMatch[2]) : 12;

      for (let r = headerRow + 1; r < txDisp.length; r++) {
        const rawDate = txRaw[r][colDate];
        const dStr = String(txDisp[r][colDate] || '').trim();
        const amtVal = toNum(txRaw[r][colAmt]);
        if ((!dStr && !(rawDate instanceof Date)) || amtVal <= 0) continue;

        let itemYear = '';
        let itemMonth = 0;
        let formattedDate = '';

        if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
          itemYear = String(rawDate.getFullYear());
          itemMonth = rawDate.getMonth() + 1;
          formattedDate = `${itemYear}-${String(itemMonth).padStart(2, '0')}-${String(rawDate.getDate()).padStart(2, '0')}`;
        } else {
          const dMatch = dStr.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
          if (dMatch) {
            itemYear = dMatch[1];
            itemMonth = Number(dMatch[2]);
            formattedDate = `${dMatch[1]}-${String(dMatch[2]).padStart(2, '0')}-${String(dMatch[3]).padStart(2, '0')}`;
          }
        }

        if (itemYear === targetYear && itemMonth === targetMonNum) {
          const txType = String(txDisp[r][colType] || '지출').trim();
          const txCat = String(txDisp[r][colCat] || '').trim();

          transactions.push({
            row: r + 1,
            date: formattedDate,
            type: txType,
            category: txCat,
            desc: String(txDisp[r][colDesc] || '').trim(),
            amount: amtVal,
            method: String(txDisp[r][colMethod] || '').trim(),
            note: String(txDisp[r][colNote] || '').trim()
          });
        }
      }

      // 모바일 요약 시트에 누락된 거래내역상의 지출 카테고리가 있다면 자동 보완 합산
      const txCatTotals = {};
      transactions.forEach(t => {
        if (t.type === '지출' && t.category) {
          txCatTotals[t.category] = (txCatTotals[t.category] || 0) + t.amount;
        }
      });
      Object.keys(txCatTotals).forEach(cName => {
        if (!seenCats[cName] && txCatTotals[cName] > 0) {
          categories.push({ name: cName, amount: txCatTotals[cName], ratio: '' });
          seenCats[cName] = true;
        }
      });

      transactions.reverse();
    }

    // =========================================================================
    // 2-B. '📱 모바일 요약' 시트의 카드 실적 트래커(목표 기준 + 셀 좌표 포함) 동적 파싱
    // =========================================================================
    const dynamicCards = [];
    const cardTargetDefs = [];
    let inCardTrackerSection = false;
    let inCardListRows = false;
    let cardColName = 1, cardColSpent = 2, cardColStatus = 3;

    for (let r = 0; r < displayVals.length; r++) {
      const rowJoined = displayVals[r].join('|');
      const compactRow = rowJoined.replace(/\s+/g, '');

      if (compactRow.indexOf('카드실적트래커') !== -1 || compactRow.indexOf('주요카드실적') !== -1) {
        inCardTrackerSection = true;
        inCardListRows = false;
        continue;
      }

      if (!inCardTrackerSection) continue;

      if (compactRow.indexOf('카테고리별') !== -1 || compactRow.indexOf('순자산') !== -1 || compactRow.indexOf('선저축') !== -1) {
        break;
      }

      // 1) '🎯 삼성카드 실적 기준' 등 목표 기준 행 수집
      for (let c = 0; c < displayVals[r].length; c++) {
        const cellStr = String(displayVals[r][c] || '').trim();
        const compactCell = cellStr.replace(/\s+/g, '');
        if (compactCell.indexOf('실적기준') !== -1) {
          let valCol = c + 1;
          for (let vc = c + 1; vc < rawVals[r].length; vc++) {
            if (typeof rawVals[r][vc] === 'number' || String(displayVals[r][vc] || '').match(/[0-9]/)) {
              valCol = vc;
              break;
            }
          }
          const keyword = cellStr
            .replace(/🎯/g, '')
            .replace(/실적\s*기준/g, '')
            .trim();
          cardTargetDefs.push({
            keyword: keyword,
            target: toNum(rawVals[r][valCol]),
            targetRow: r + 1,
            targetCol: valCol + 1
          });
          break;
        }
      }

      // 2) '신용카드 | 당월 실적 | 달성 상태' 헤더 감지
      if (compactRow.indexOf('신용카드') !== -1 && compactRow.indexOf('당월실적') !== -1) {
        for (let c = 0; c < displayVals[r].length; c++) {
          const h = String(displayVals[r][c] || '').replace(/\s+/g, '');
          if (h.indexOf('신용카드') !== -1 || h === '카드') cardColName = c;
          else if (h.indexOf('당월실적') !== -1 || h.indexOf('실적') !== -1) cardColSpent = c;
          else if (h.indexOf('달성') !== -1 || h.indexOf('상태') !== -1) cardColStatus = c;
        }
        inCardListRows = true;
        continue;
      }

      // 3) 카드 실적 행 수집
      if (inCardListRows) {
        const cName = String(displayVals[r][cardColName] || '').trim();
        if (!cName || cName.indexOf('합계') !== -1 || cName.indexOf('총계') !== -1) {
          if (dynamicCards.length > 0) break;
          continue;
        }
        const cSpent = toNum(rawVals[r][cardColSpent]);
        const cStatus = String(displayVals[r][cardColStatus] || '').trim();

        let matchedDef = cardTargetDefs.find(def => {
          const kw = def.keyword.replace(/\s+/g, '').toLowerCase();
          return kw && cName.replace(/\s+/g, '').toLowerCase().indexOf(kw) !== -1;
        });
        if (!matchedDef && cardTargetDefs[dynamicCards.length]) {
          matchedDef = cardTargetDefs[dynamicCards.length];
        }

        dynamicCards.push({
          name: cName,
          spent: cSpent,
          target: matchedDef ? matchedDef.target : 300000,
          status: cStatus,
          targetRow: matchedDef ? matchedDef.targetRow : 0,
          targetCol: matchedDef ? matchedDef.targetCol : 0
        });
      }
    }

    if (dynamicCards.length === 0) {
      dynamicCards.push(
        {
          name: '삼성카드 taptap S',
          spent: samsungObj ? samsungObj.val : 0,
          target: 300000,
          status: samsungObj ? samsungObj.dispD : '',
          targetRow: 0,
          targetCol: 0
        },
        {
          name: 'DA@카드의정석(Discount All)+',
          spent: wooriObj ? wooriObj.val : 0,
          target: 300000,
          status: wooriObj ? wooriObj.dispD : '',
          targetRow: 0,
          targetCol: 0
        }
      );
    }

    // =========================================================================
    // 3. '월별 대시보드' 시트의 월별 추이 · 카테고리 예산 · 고정지출 체크리스트 읽어오기
    // =========================================================================
    const fixedChecklist = [];
    const monthlyTrend = [];
    const categoryBudgets = [];
    const dashSheet = allSheets.find(sh => sh.getName().indexOf('월별 대시보드') !== -1 || sh.getName().indexOf('대시보드') !== -1);
    if (dashSheet) {
      const dRaw = dashSheet.getDataRange().getValues();
      const dDisp = dashSheet.getDataRange().getDisplayValues();

      // 3-A. 월별 수입·지출·저축 추이 테이블 파싱
      let trendHeaderRow = -1;
      let tColMonth = -1, tColInc = -1, tColExp = -1, tColSav = -1, tColNet = -1;
      for (let r = 0; r < Math.min(25, dDisp.length); r++) {
        for (let c = 0; c < Math.min(8, dDisp[r].length); c++) {
          const h = String(dDisp[r][c] || '').replace(/\s+/g, '');
          if (h === '월') {
            const nextH1 = String(dDisp[r][c + 1] || '').replace(/\s+/g, '');
            const nextH2 = String(dDisp[r][c + 2] || '').replace(/\s+/g, '');
            if (nextH1.indexOf('수입') !== -1 && nextH2.indexOf('지출') !== -1) {
              trendHeaderRow = r;
              tColMonth = c;
              tColInc = c + 1;
              tColExp = c + 2;
              for (let sc = c + 3; sc < Math.min(c + 6, dDisp[r].length); sc++) {
                const sh = String(dDisp[r][sc] || '').replace(/\s+/g, '');
                if (sh.indexOf('저축') !== -1 || sh.indexOf('투자') !== -1) tColSav = sc;
                else if (sh.indexOf('순수익') !== -1 || sh.indexOf('순수지') !== -1 || sh.indexOf('잔액') !== -1) tColNet = sc;
              }
              break;
            }
          }
        }
        if (trendHeaderRow !== -1) break;
      }

      if (trendHeaderRow !== -1 && tColMonth !== -1) {
        for (let r = trendHeaderRow + 1; r < Math.min(trendHeaderRow + 30, dDisp.length); r++) {
          const mLabel = String(dDisp[r][tColMonth] || '').trim();
          if (!mLabel || mLabel.indexOf('합계') !== -1 || mLabel.indexOf('총계') !== -1) {
            if (monthlyTrend.length > 0) break;
            continue;
          }
          const mMatch = mLabel.match(/(\d{4})\D+(\d{1,2})/);
          if (!mMatch) continue;
          const incV = toNum(dRaw[r][tColInc]);
          const expV = toNum(dRaw[r][tColExp]);
          const savV = tColSav !== -1 ? toNum(dRaw[r][tColSav]) : 0;
          const netV = tColNet !== -1 ? toNum(dRaw[r][tColNet]) : (incV - expV - savV);
          monthlyTrend.push({
            label: mLabel,
            year: Number(mMatch[1]),
            month: Number(mMatch[2]),
            income: incV,
            expense: expV,
            savings: savV,
            netFlow: netV
          });
        }
      }

      // 3-B. 지출 카테고리별 예산 대비 지출 현황 테이블 파싱
      let budgetHeaderRow = -1;
      let bColCat = -1, bColBudget = -1, bColSpent = -1;
      for (let r = 0; r < Math.min(25, dDisp.length); r++) {
        for (let c = 0; c < dDisp[r].length; c++) {
          const h = String(dDisp[r][c] || '').replace(/\s+/g, '');
          if (h === '카테고리') {
            for (let bc = c + 1; bc < Math.min(c + 5, dDisp[r].length); bc++) {
              const bh = String(dDisp[r][bc] || '').replace(/\s+/g, '');
              if (bh.indexOf('목표예산') !== -1 || bh === '예산') bColBudget = bc;
              else if (bh.indexOf('실제지출') !== -1 || bh === '지출') bColSpent = bc;
            }
            if (bColBudget !== -1) {
              budgetHeaderRow = r;
              bColCat = c;
              break;
            }
          }
        }
        if (budgetHeaderRow !== -1) break;
      }

      if (budgetHeaderRow !== -1 && bColCat !== -1 && bColBudget !== -1) {
        for (let r = budgetHeaderRow + 1; r < Math.min(budgetHeaderRow + 30, dDisp.length); r++) {
          const catName = String(dDisp[r][bColCat] || '').trim();
          if (!catName || catName.indexOf('합계') !== -1 || catName.indexOf('총계') !== -1) {
            if (categoryBudgets.length > 0) break;
            continue;
          }
          categoryBudgets.push({
            name: catName,
            budget: toNum(dRaw[r][bColBudget]),
            sheetSpent: bColSpent !== -1 ? toNum(dRaw[r][bColSpent]) : 0,
            budgetRow: r + 1,
            budgetCol: bColBudget + 1
          });
        }
      }

      // 3-C. 월간 고정지출 체크리스트 파싱
      let checkHeaderRow = -1;
      let colTitle = -1, colAmt = -1, colCheck = -1, colDay = -1, colMethod = -1;

      for (let r = 0; r < dDisp.length; r++) {
        for (let c = 0; c < dDisp[r].length; c++) {
          const cellTxt = String(dDisp[r][c] || '').replace(/\s+/g, '');
          if (cellTxt.indexOf('고정지출체크') !== -1 || cellTxt.indexOf('고정지출항목') !== -1 || cellTxt === '고정지출') {
            for (let hr = r; hr <= Math.min(r + 2, dDisp.length - 1); hr++) {
              const rowJoined = dDisp[hr].join('|').replace(/\s+/g, '');
              if (rowJoined.indexOf('항목') !== -1 || rowJoined.indexOf('금액') !== -1 || rowJoined.indexOf('완료') !== -1 || rowJoined.indexOf('납부') !== -1 || rowJoined.indexOf('체크') !== -1) {
                checkHeaderRow = hr;
                for (let hc = Math.max(0, c - 2); hc < Math.min(dDisp[hr].length, c + 8); hc++) {
                  const h = String(dDisp[hr][hc] || '').replace(/\s+/g, '');
                  if (h.indexOf('항목') !== -1 || h.indexOf('내역') !== -1 || h === '고정지출') colTitle = hc;
                  else if (h.indexOf('금액') !== -1 || h.indexOf('예산') !== -1) colAmt = hc;
                  else if (h.indexOf('결제일') !== -1 || h.indexOf('일자') !== -1 || h === '일') colDay = hc;
                  else if (h.indexOf('수단') !== -1 || h.indexOf('카드') !== -1 || h.indexOf('계좌') !== -1) colMethod = hc;
                  else if (h.indexOf('체크') !== -1 || h.indexOf('완료') !== -1 || h.indexOf('납부') !== -1 || h.indexOf('상태') !== -1) colCheck = hc;
                }
                break;
              }
            }
            if (checkHeaderRow !== -1) break;
          }
        }
        if (checkHeaderRow !== -1) break;
      }

      if (checkHeaderRow !== -1 && colTitle !== -1) {
        for (let r = checkHeaderRow + 1; r < Math.min(checkHeaderRow + 60, dRaw.length); r++) {
          const itemName = String(dDisp[r][colTitle] || '').trim();
          if (!itemName || itemName.indexOf('합계') !== -1 || itemName.indexOf('총계') !== -1) {
            if (fixedChecklist.length > 0) break;
            continue;
          }

          let actualCheckCol = colCheck;
          if (actualCheckCol === -1) {
            for (let sc = Math.max(0, colTitle - 1); sc <= Math.min(dRaw[r].length - 1, colTitle + 4); sc++) {
              if (typeof dRaw[r][sc] === 'boolean') {
                actualCheckCol = sc;
                break;
              }
            }
          }

          const rawCheckVal = actualCheckCol !== -1 ? dRaw[r][actualCheckCol] : false;
          const isChecked = rawCheckVal === true || String(rawCheckVal).toUpperCase() === 'TRUE' || String(dDisp[r][actualCheckCol] || '').trim() === '완료';
          const itemAmt = colAmt !== -1 ? toNum(dRaw[r][colAmt]) : 0;
          const itemDay = colDay !== -1 ? String(dDisp[r][colDay] || '').trim() : '';
          const itemMethod = colMethod !== -1 ? String(dDisp[r][colMethod] || '').trim() : '';

          fixedChecklist.push({
            row: r + 1,
            checkCol: actualCheckCol !== -1 ? actualCheckCol + 1 : 0,
            name: itemName,
            amount: itemAmt,
            billingDay: itemDay,
            method: itemMethod,
            checked: isChecked
          });
        }
      }
    }

    const result = {
      status: 'ok',
      pinProtected: Boolean(savedPin),
      updatedAt: Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'),
      targetMonth: targetMonth,
      debugInfo: {
        savingsMatched: savObj ? savObj.matched : '매칭 실패'
      },
      summary: {
        income: incObj ? incObj.val : 0,
        expense: expObj ? expObj.val : 0,
        savings: savObj ? savObj.val : 0,
        netFlow: netObj ? netObj.val : 0
      },
      pace: {
        budget: budgetObj ? budgetObj.val : 800000,
        varSpent: varSpentObj ? varSpentObj.val : 0,
        varRateText: varSpentObj ? varSpentObj.dispD : '',
        remDaysText: remDaysObj ? remDaysObj.dispC : '',
        dailyLimit: dailyLimitObj ? dailyLimitObj.val : 0,
        statusText: paceStatusObj ? paceStatusObj.dispC : ''
      },
      cards: dynamicCards,
      monthlyTrend: monthlyTrend,
      categoryBudgets: categoryBudgets,
      netWorth: {
        net: nwObj ? nwObj.val : 0,
        assets: assetObj ? assetObj.val : 0,
        liabilities: liabObj ? liabObj.val : 0
      },
      savingsRate: {
        actual: srPctObj ? srPctObj.val : 0,
        actualDisp: srPctObj ? srPctObj.dispC : '',
        target: srTargetObj ? srTargetObj.val : 0.4,
        targetDisp: srTargetObj ? srTargetObj.dispC : '40.0%'
      },
      settingCategories: settingCategories,
      settingOptions: settingOptions,
      categories: categories,
      transactions: transactions,
      fixedChecklist: fixedChecklist
    };

    return ContentService
      .createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}