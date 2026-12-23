// Googleドライブ連携設定（スクリプトプロパティ優先、未設定時はフォルダー名で自動検索）
const DRIVE_CONFIG = {
  PROP_SHIFT_FOLDER_ID: 'SHIFT_FOLDER_ID',
  PROP_OVERTIME_FOLDER_ID: 'OVERTIME_FOLDER_ID',
  SHIFT_FOLDER_NAME: 'ShiftFol',
  OVERTIME_FOLDER_NAME: 'OverTimeFol',
  CACHE_TTL_SECONDS: 300
};

// 事業所・部門から「九冷興産」ルールか「その他」ルールかを判定するキーワード
const KYUREI_KEYWORDS = ['九冷'];

// ★追加：スプレッドシートのシート名定義（既存シート名に合わせています）
const SHEET_NAMES = {
  EMPLOYEE_MASTER: '社員マスタ',
  CODE_MASTER: 'シフトコードマスタ',
  AUTH_MASTER: '認証マスタ',
  DIRECTIVE_LOG: '退勤指示ログ'
};

const AUTH_CONFIG = {
  CACHE_PREFIX: 'DASHBOARD_AUTH_',
  TOKEN_TTL_SECONDS: 60 * 60 * 12 // 12時間
};

function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('シフト＆残業ダッシュボード')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 事業所ごとのログインID（＝事業所名）、パスワード、ルール区分（九冷興産／その他）を管理する
 * 「認証マスタ」シートを整備します。
 * ヘッダー：ログインID（事業所）, パスワード, ルール区分（九冷興産／その他）, 有効フラグ
 */
function setupAuthMasterSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = SHEET_NAMES.AUTH_MASTER;
    let sheet = ss.getSheetByName(sheetName);
    const isNewSheet = !sheet;

    if (isNewSheet) {
      sheet = ss.insertSheet(sheetName);
    }

    const headers = ['ログインID（事業所）', 'パスワード', 'ルール区分', '有効'];
    const rows = [
      ['九冷興産（本社・製水）', 'changeme-kyurei', '九冷興産', 'TRUE'],
      ['その他事業所A', 'changeme-other', 'その他', 'TRUE']
    ];

    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
      .setBackground('#0f172a')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');

    sheet.setFrozenRows(1);

    if (isNewSheet || sheet.getLastRow() <= 1) {
      sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    }

    const maxRows = Math.max(sheet.getMaxRows() - 1, 50);
    sheet.getRange(2, 2, maxRows, 1).setNumberFormat('@');
    const ruleValidation = SpreadsheetApp.newDataValidation()
      .requireValueInList(['九冷興産', 'その他'], true)
      .setAllowInvalid(false)
      .build();
    sheet.getRange(2, 3, maxRows, 1).setDataValidation(ruleValidation).setHorizontalAlignment('center');

    sheet.setColumnWidth(1, 280);
    sheet.setColumnWidth(2, 180);
    sheet.setColumnWidth(3, 140);
    sheet.setColumnWidth(4, 90);

    return `・${sheetName}：事業所ログインID・パスワード・ルール区分（九冷興産／その他）を整備しました。`;
  } catch (error) {
    Logger.log('setupAuthMasterSheet error: ' + error.stack);
    throw new Error('認証マスタの作成に失敗しました: ' + error.message);
  }
}

/**
 * ログイン画面のドロップダウン用に「認証マスタ」（未作成時は「社員マスタ」の事業所一覧）を返します。
 */
function getLoginBranches() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const authSheet = ss.getSheetByName(SHEET_NAMES.AUTH_MASTER);
    const list = [];

    if (authSheet && authSheet.getLastRow() > 1) {
      const rows = authSheet.getRange(2, 1, authSheet.getLastRow() - 1, 4).getDisplayValues();
      for (let i = 0; i < rows.length; i++) {
        const branch = String(rows[i][0] || '').trim();
        const ruleRaw = String(rows[i][2] || '').trim();
        const enabledRaw = String(rows[i][3] || 'TRUE').trim().toUpperCase();
        if (!branch) continue;
        if (enabledRaw === 'FALSE' || enabledRaw === '0' || enabledRaw === '無効') continue;
        const codeGroup = ruleRaw.includes('九冷') ? 'kyurei' : 'standard';
        list.push({ branch: branch, codeGroup: codeGroup });
      }
    }

    if (list.length === 0) {
      const employees = loadEmployeeMaster(true);
      const uniqueBranches = Array.from(new Set(employees.map(e => e.branch).filter(Boolean)));
      for (let i = 0; i < uniqueBranches.length; i++) {
        const branch = uniqueBranches[i];
        list.push({
          branch: branch,
          codeGroup: resolveCodeGroup(branch, '')
        });
      }
    }

    return { success: true, branches: list };
  } catch (error) {
    Logger.log('getLoginBranches error: ' + error.stack);
    return { success: false, message: error.message, branches: [] };
  }
}

/**
 * 選択されたログインID（事業所）とパスワードを「認証マスタ」で照合し、
 * セッショントークンとルール区分（kyurei / standard）を返します。
 */
function verifyBranchLogin(payload) {
  try {
    const data = payload || {};
    const loginId = String(data.loginId || '').trim();
    const password = String(data.password || '');

    if (!loginId || !password) {
      return { success: false, message: 'ログインID（事業所）とパスワードを入力してください。' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const authSheet = ss.getSheetByName(SHEET_NAMES.AUTH_MASTER);
    if (!authSheet || authSheet.getLastRow() <= 1) {
      return { success: false, message: 'スプレッドシートに「認証マスタ」シートが未作成です。' };
    }

    const rows = authSheet.getRange(2, 1, authSheet.getLastRow() - 1, 4).getDisplayValues();
    let matchedRow = null;

    for (let i = 0; i < rows.length; i++) {
      const branch = String(rows[i][0] || '').trim();
      const storedPw = String(rows[i][1] || '');
      const ruleRaw = String(rows[i][2] || '').trim();
      const enabledRaw = String(rows[i][3] || 'TRUE').trim().toUpperCase();

      if (branch !== loginId) continue;
      if (enabledRaw === 'FALSE' || enabledRaw === '0' || enabledRaw === '無効') {
        return { success: false, message: 'この事業所アカウントは無効化されています。' };
      }
      if (storedPw && constantTimeEquals_(storedPw, password)) {
        matchedRow = { branch: branch, ruleRaw: ruleRaw };
        break;
      }
    }

    if (!matchedRow) {
      return { success: false, message: 'ログインIDまたはパスワードが一致しません。' };
    }

    const codeGroup = matchedRow.ruleRaw
      ? (matchedRow.ruleRaw.includes('九冷') ? 'kyurei' : 'standard')
      : resolveCodeGroup(matchedRow.branch, '');

    const token = Utilities.getUuid();
    const sessionPayload = JSON.stringify({
      branch: matchedRow.branch,
      codeGroup: codeGroup,
      issuedAt: Date.now()
    });
    CacheService.getScriptCache().put(
      AUTH_CONFIG.CACHE_PREFIX + token,
      sessionPayload,
      AUTH_CONFIG.TOKEN_TTL_SECONDS
    );

    return {
      success: true,
      branch: matchedRow.branch,
      codeGroup: codeGroup,
      authToken: token
    };
  } catch (error) {
    Logger.log('verifyBranchLogin error: ' + error.stack);
    return { success: false, message: '認証処理中にエラーが発生しました: ' + error.message };
  }
}

/**
 * セッショントークンを検証し、認証済みセッション情報を返します。
 */
function verifyAuthToken_(authToken) {
  const token = String(authToken || '').trim();
  if (!token) return null;
  const raw = CacheService.getScriptCache().get(AUTH_CONFIG.CACHE_PREFIX + token);
  if (!raw) return null;
  try {
    return JSON.parse(raw);
  } catch (e) {
    return null;
  }
}

/**
 * 文字列比較（タイミング攻撃を軽減）
 */
function constantTimeEquals_(a, b) {
  const sa = String(a);
  const sb = String(b);
  if (sa.length !== sb.length) return false;
  let diff = 0;
  for (let i = 0; i < sa.length; i++) {
    diff |= sa.charCodeAt(i) ^ sb.charCodeAt(i);
  }
  return diff === 0;
}

/**
 * スクリプトプロパティに ShiftFol / OverTimeFol のフォルダーIDを一括登録するヘルパー関数です。
 * Apps Scriptエディタから一度実行するか、メニューから呼び出して利用できます。
 */
function setupScriptPropertiesFromFolders() {
  try {
    const props = PropertiesService.getScriptProperties();
    const shiftFolder = findFolderByName_(DRIVE_CONFIG.SHIFT_FOLDER_NAME);
    const overtimeFolder = findFolderByName_(DRIVE_CONFIG.OVERTIME_FOLDER_NAME);

    if (!shiftFolder) {
      throw new Error(`Googleドライブ上に「${DRIVE_CONFIG.SHIFT_FOLDER_NAME}」フォルダーが見つかりません。`);
    }
    if (!overtimeFolder) {
      throw new Error(`Googleドライブ上に「${DRIVE_CONFIG.OVERTIME_FOLDER_NAME}」フォルダーが見つかりません。`);
    }

    props.setProperties({
      [DRIVE_CONFIG.PROP_SHIFT_FOLDER_ID]: shiftFolder.getId(),
      [DRIVE_CONFIG.PROP_OVERTIME_FOLDER_ID]: overtimeFolder.getId()
    });

    const msg = [
      'スクリプトプロパティを登録しました。',
      `・${DRIVE_CONFIG.PROP_SHIFT_FOLDER_ID} (${DRIVE_CONFIG.SHIFT_FOLDER_NAME}): ${shiftFolder.getId()}`,
      `・${DRIVE_CONFIG.PROP_OVERTIME_FOLDER_ID} (${DRIVE_CONFIG.OVERTIME_FOLDER_NAME}): ${overtimeFolder.getId()}`
    ].join('\n');

    Logger.log(msg);
    try {
      SpreadsheetApp.getUi().alert('スクリプトプロパティ登録完了', msg, SpreadsheetApp.getUi().ButtonSet.OK);
    } catch (e) {
      // エディタ直接実行時はUIアラートをスキップ
    }
  } catch (error) {
    Logger.log('setupScriptPropertiesFromFolders error: ' + error.stack);
    throw error;
  }
}

/**
 * スクリプトプロパティからフォルダーIDを取得します。
 * 未設定の場合はフォルダー名（ShiftFol / OverTimeFol）で検索し、見つかれば自動保存します。
 */
function resolveFolderId_(propKey, folderName, labelName) {
  const props = PropertiesService.getScriptProperties();
  const savedId = String(props.getProperty(propKey) || '').trim();
  if (savedId) {
    return savedId;
  }

  const folder = findFolderByName_(folderName);
  if (!folder) {
    throw new Error(
      `${labelName}のフォルダーIDがスクリプトプロパティ（${propKey}）に未設定で、` +
      `ドライブ内に「${folderName}」フォルダーも見つかりません。`
    );
  }

  const foundId = folder.getId();
  props.setProperty(propKey, foundId);
  return foundId;
}

/**
 * 指定された名前のGoogleドライブフォルダー（ゴミ箱除外）を1件返します。
 */
function findFolderByName_(folderName) {
  const iter = DriveApp.getFoldersByName(folderName);
  while (iter.hasNext()) {
    const folder = iter.next();
    if (!folder.isTrashed()) {
      return folder;
    }
  }
  return null;
}

/**
 * スプレッドシートを開いた際にカスタムメニューを追加します。
 * メニューから「社員マスタを作成・初期化」を実行できます。
 */
function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu('シフト＆残業管理')
      .addItem('ドライブからシフト＆残業CSVを取込テスト', 'importDriveCsvsAndNotify')
      .addToUi();
  } catch (error) {
    Logger.log('onOpen error: ' + error.message);
  }
}

/**
 * 「社員マスタ」「コードマスタ」「退勤指示ログ」を一括で整備します。
 */
function setupAllSheets() {
  try {
    const masterResult = setupEmployeeMasterSheet();
    const codeResult = setupCodeMasterSheet();
    const logResult = setupDirectiveLogSheet();

    const message = [
      masterResult,
      codeResult,
      logResult
    ].join('\n');

    SpreadsheetApp.getUi().alert('シート整備完了', message, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (error) {
    Logger.log('setupAllSheets error: ' + error.stack);
    throw new Error('シート一括整備に失敗しました: ' + error.message);
  }
}

/**
 * 「社員マスタ」シートを作成（または既存シートを整備）します。
 * ヘッダー：社員No, 氏名, 部門, 部署（事業所）, 担当（現場、事務）, 区分（社員、アルバイト、退職）
 * ※社員Noの先頭ゼロ（例: 000205）が消えないようプレーンテキスト書式（'@'）を適用します。
 */
function setupEmployeeMasterSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw new Error('アクティブなスプレッドシートが見つかりません。');
    }

    const sheetName = SHEET_NAMES.EMPLOYEE_MASTER;
    let sheet = ss.getSheetByName(sheetName);
    const isNewSheet = !sheet;

    if (isNewSheet) {
      sheet = ss.insertSheet(sheetName);
    }

    // ご指定のヘッダー構成（A列〜F列：「区分」を追加）
    const headers = ['社員No', '氏名', '部門', '部署（事業所）', '担当（現場、事務）', '区分'];

    // 初期サンプルデータ（先ほど確認したCSVの社員番号をベースにした見本行）
    // ※実際の運用では、このサンプル行を全社員データに差し替えてください。
    const sampleRows = [
      ['000205', '西 勝弘', '管理部', '福岡中央ロジスティクスセンター（九冷興産）', '事務', '社員'],
      ['000442', '矢野 寿', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['000611', '橋本 忠典', '輸送部', '北九州オペレーション拠点', '現場', '社員'],
      ['000825', '末廣 信之介', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['000905', '後藤 健一', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['003059', '小林 博幸', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['003069', '山﨑 進太', '輸送部', '北九州オペレーション拠点', '現場', '社員'],
      ['003070', '佐藤 清文', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['003093', '吉村 恵里奈', '輸送部', '北九州オペレーション拠点', '現場', '社員'],
      ['003138', '石井 真人', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['003187', '田中 俊弘', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['003188', '後藤 雅士', '港湾物流部', '博多港ディストリビューション', '現場', '社員'],
      ['003191', '村川 公一', '業務部', '福岡中央ロジスティクスセンター（九冷興産）', '現場', '社員'],
      ['003259', '大竹 璃玖', '港湾物流部', '博多港ディストリビューション', '現場', 'アルバイト'],
      ['003280', '三上 恭舞', '管理部', '北九州オペレーション拠点', '事務', '社員'],
      ['032353', '山﨑 加奈子', '輸送部', '北九州オペレーション拠点', '現場', 'アルバイト'],
      ['032374', '近藤 雅也', '港湾物流部', '博多港ディストリビューション', '現場', '社員'],
      ['032432', '大谷 瑞貴', '輸送部', '北九州オペレーション拠点', '現場', 'アルバイト'],
      ['032433', '小江 皐陽', '港湾物流部', '博多港ディストリビューション', '現場', '社員'],
      ['032437', '中本 柊', '管理部', '博多港ディストリビューション', '事務', '社員'],
      ['032466', '藤岡 晴也', '港湾物流部', '博多港ディストリビューション', '現場', '退職']
    ];

    // ヘッダー行の設定
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
      .setBackground('#0f172a')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle');

    sheet.setRowHeight(1, 32);
    sheet.setFrozenRows(1);

    // 新規作成時、またはデータ行が空の場合はサンプル行を投入
    const lastRow = sheet.getLastRow();
    if (isNewSheet || lastRow <= 1) {
      const dataRange = sheet.getRange(2, 1, sampleRows.length, headers.length);
      dataRange.setValues(sampleRows);
    }

    // A列（社員No）は先頭ゼロ保持のためプレーンテキスト書式（'@'）を設定
    const maxDataRows = Math.max(sheet.getMaxRows() - 1, sampleRows.length);
    const empNoColumnRange = sheet.getRange(2, 1, maxDataRows, 1);
    empNoColumnRange.setNumberFormat('@').setHorizontalAlignment('center');

    // E列（担当：現場、事務）のデータ入力規則（プルダウン）を設定
    const dutyColumnRange = sheet.getRange(2, 5, maxDataRows, 1);
    const dutyRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['現場', '事務'], true)
      .setAllowInvalid(false)
      .build();
    dutyColumnRange.setDataValidation(dutyRule).setHorizontalAlignment('center');

    // F列（区分：社員、アルバイト、退職）のデータ入力規則（プルダウン）を設定
    const categoryColumnRange = sheet.getRange(2, 6, maxDataRows, 1);
    const categoryRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(['社員', 'アルバイト', '退職'], true)
      .setAllowInvalid(false)
      .build();
    categoryColumnRange.setDataValidation(categoryRule).setHorizontalAlignment('center');

    // 列幅と体裁の調整
    sheet.setColumnWidth(1, 110); // 社員No
    sheet.setColumnWidth(2, 160); // 氏名
    sheet.setColumnWidth(3, 150); // 部門
    sheet.setColumnWidth(4, 290); // 部署（事業所）
    sheet.setColumnWidth(5, 140); // 担当（現場、事務）
    sheet.setColumnWidth(6, 120); // 区分（社員、アルバイト、退職）

    const currentLastRow = sheet.getLastRow();
    if (currentLastRow >= 2) {
      const allDataRange = sheet.getRange(2, 1, currentLastRow - 1, headers.length);
      allDataRange.setVerticalAlignment('middle');
      // 交互背景色（ゼブラ）で視認性を確保
      allDataRange.applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, false, false);
    }

    return `・${sheetName}：ヘッダー（${headers.join(' / ')}）とA列テキスト書式・プルダウン入力規則を整備しました。`;
  } catch (error) {
    Logger.log('setupEmployeeMasterSheet error: ' + error.stack);
    throw new Error('社員マスタの作成に失敗しました: ' + error.message);
  }
}

/**
 * 九冷興産とそれ以外の事業所で勤務形態・事由1コードを出し分けるための「コードマスタ」シートを整備します。
 */
function setupCodeMasterSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = SHEET_NAMES.CODE_MASTER;
    let sheet = ss.getSheetByName(sheetName);
    const isNewSheet = !sheet;

    if (isNewSheet) {
      sheet = ss.insertSheet(sheetName);
    }

    const headers = ['適用区分', 'コード種別', 'コード', '名称', 'シフト種別', '稼働判定'];
    const rows = [
      // 九冷興産向けルール
      ['九冷興産', '勤務形態', '014', '日勤定時', '定時', '出勤'],
      ['九冷興産', '勤務形態', '112', '遅番シフト', '遅番', '出勤'],
      ['九冷興産', '勤務形態', '120', '定時シフト', '定時', '出勤'],
      ['九冷興産', '勤務形態', '123', '定時シフト', '定時', '出勤'],
      ['九冷興産', '勤務形態', '124', '早番シフト', '早番', '出勤'],
      ['九冷興産', '事由1', '001', '公休', '公休', '休み'],
      ['九冷興産', '事由1', '040', '特別/有給事由', '公休', '休み'],

      // その他事業所（共通）向けルール
      ['その他', '勤務形態', '014', '定時シフト', '定時', '出勤'],
      ['その他', '勤務形態', '112', '早番シフト', '早番', '出勤'],
      ['その他', '勤務形態', '120', '遅番シフト', '遅番', '出勤'],
      ['その他', '勤務形態', '123', '定時シフト', '定時', '出勤'],
      ['その他', '勤務形態', '124', '交替シフト', '遅番', '出勤'],
      ['その他', '事由1', '001', '公休', '公休', '休み'],
      ['その他', '事由1', '040', '休暇・事由', '公休', '休み']
    ];

    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
      .setBackground('#0f172a')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');

    sheet.setFrozenRows(1);

    if (isNewSheet || sheet.getLastRow() <= 1) {
      sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    }

    // コード列（C列）は先頭ゼロ（014, 001等）保持のため文字列書式
    const maxRows = Math.max(sheet.getMaxRows() - 1, rows.length);
    sheet.getRange(2, 3, maxRows, 1).setNumberFormat('@').setHorizontalAlignment('center');

    sheet.setColumnWidth(1, 130);
    sheet.setColumnWidth(2, 120);
    sheet.setColumnWidth(3, 100);
    sheet.setColumnWidth(4, 180);
    sheet.setColumnWidth(5, 120);
    sheet.setColumnWidth(6, 110);

    return `・${sheetName}：「九冷興産」と「その他」のコード解釈ルールを整備しました。`;
  } catch (error) {
    Logger.log('setupCodeMasterSheet error: ' + error.stack);
    throw new Error('コードマスタの作成に失敗しました: ' + error.message);
  }
}

/**
 * 現場指揮者が行った退勤指示の履歴を記録する「退勤指示ログ」シートを整備します。
 */
function setupDirectiveLogSheet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheetName = SHEET_NAMES.DIRECTIVE_LOG;
    let sheet = ss.getSheetByName(sheetName);
    const isNewSheet = !sheet;

    if (isNewSheet) {
      sheet = ss.insertSheet(sheetName);
    }

    const headers = ['指示日時', '対象日', '事業所', '社員No', '氏名', '担当', 'シフト区分', '累計残業(h)', '指示内容', '指示者ID'];
    const headerRange = sheet.getRange(1, 1, 1, headers.length);
    headerRange.setValues([headers]);
    headerRange
      .setBackground('#0f172a')
      .setFontColor('#ffffff')
      .setFontWeight('bold')
      .setHorizontalAlignment('center');

    sheet.setFrozenRows(1);
    sheet.getRange(2, 4, Math.max(sheet.getMaxRows() - 1, 50), 1).setNumberFormat('@');

    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(2, 110);
    sheet.setColumnWidth(3, 240);
    sheet.setColumnWidth(4, 100);
    sheet.setColumnWidth(5, 140);
    sheet.setColumnWidth(6, 90);
    sheet.setColumnWidth(7, 130);
    sheet.setColumnWidth(8, 120);
    sheet.setColumnWidth(9, 140);
    sheet.setColumnWidth(10, 130);

    return `・${sheetName}：現場指揮者の指示記録シートを整備しました。`;
  } catch (error) {
    Logger.log('setupDirectiveLogSheet error: ' + error.stack);
    throw new Error('退勤指示ログの作成に失敗しました: ' + error.message);
  }
}

/**
 * Webアプリ（HTML）から事業所ごとのダッシュボードデータを取得するメイン関数です。
 * @param {Object} params - { branchName, targetDate, dutyFilter, includeRetired }
 * @return {Object} 画面描画用データ
 */
function getDashboardData(params) {
  try {
    const options = params || {};
    const session = verifyAuthToken_(options.authToken);
    if (!session) {
      return {
        success: false,
        requiresLogin: true,
        message: 'セッションが切れているか未ログインです。再度ログインしてください。'
      };
    }

    const dutyFilter = options.dutyFilter || 'ALL';
    const includeRetired = Boolean(options.includeRetired);

    // 対象日（未指定時はJSTの本日 YYYY/MM/DD）
    const targetDateStr = normalizeDateSlash(
      options.targetDate || Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd')
    );
    const nextDateStr = addDaysYmdSlash_(targetDateStr, 1);

    // 1. 社員マスタとコードマスタをスプレッドシートから取得
    const employees = loadEmployeeMaster(includeRetired);
    const codeMaster = loadCodeMaster();

    // 事業所一覧（社員マスタの「部署（事業所）」から重複排除して抽出）
    const branches = Array.from(
      new Set(employees.map(emp => emp.branch).filter(Boolean))
    );

    const selectedBranch = options.branchName && branches.includes(options.branchName)
      ? options.branchName
      : (branches.includes(session.branch) ? session.branch : (branches[0] || ''));

    // 2. Googleドライブから最新のシフトCSV・残業時間CSVを取得してパース
    const shiftData = loadLatestShiftCsvData();
    const overtimeData = loadLatestOvertimeCsvData();
    const directiveData = loadDailyDirectiveData_(targetDateStr, selectedBranch);
    const directiveMap = directiveData.map;

    // 3. 選択された事業所の社員にシフト＆累計残業を結合
    const branchEmployees = employees.filter(emp => {
      if (selectedBranch && emp.branch !== selectedBranch) return false;
      if (dutyFilter === '事務' && emp.duty !== '業務') return false;
      if (dutyFilter === '現場' && emp.duty === '業務') return false;
      return true;
    });

      const staffList = branchEmployees.map(emp => {
      const codeGroup = selectedBranch === session.branch
        ? session.codeGroup
        : resolveCodeGroup(emp.branch, emp.department);
      const dayShiftRaw = shiftData.map.get(`${emp.empNo}__${targetDateStr}`) || {
        workCode: '',
        reasonCode: ''
      };

      const interpretedShift = interpretShift(codeGroup, dayShiftRaw.workCode, dayShiftRaw.reasonCode, codeMaster);

      const nextShiftRaw = (nextDateStr && shiftData.map.get(`${emp.empNo}__${nextDateStr}`)) || {
        workCode: '',
        reasonCode: ''
      };
      const interpretedNextShift = interpretShift(codeGroup, nextShiftRaw.workCode, nextShiftRaw.reasonCode, codeMaster);
      const overtimeInfo = overtimeData.map.get(emp.empNo) || {
        overtimeMinutes: 0,
        overtimeHours: 0,
        formattedOvertime: '0:00'
      };

      // 状態判定：事由1が空白なら「出勤」、事由1があればシフトコードマスタの事由名を表示
      let status = '出勤';
      if (emp.category === '退職') {
        status = '退職済';
      } else if (emp.category === '異動') {
        status = '異動済';
      } else if (dayShiftRaw.reasonCode) {
        const reasonInfo = lookupReasonRule_(codeGroup, dayShiftRaw.reasonCode, codeMaster);
        status = reasonInfo.label;
      }

      return {
        empNo: emp.empNo,
        id: emp.empNo,
        name: emp.name,
        department: emp.department,
        branch: emp.branch,
        duty: emp.duty,
        category: emp.category,
        codeGroup: codeGroup,
        role: buildCodeBadgeText(dayShiftRaw.workCode, dayShiftRaw.reasonCode),
        shiftLabel: interpretedShift.label,
        shiftType: interpretedShift.shiftType,
        nextRole: buildCodeBadgeText(nextShiftRaw.workCode, nextShiftRaw.reasonCode),
        nextShiftLabel: interpretedNextShift.label,
        nextShiftType: interpretedNextShift.shiftType,
        status: status,
        cumulativeOvertime: overtimeInfo.overtimeHours,
        formattedOvertime: overtimeInfo.formattedOvertime,
        directive: directiveMap.get(emp.empNo) || 'none'
      };
    });

    // 累計残業時間の降順（多い順）でソート
    staffList.sort((a, b) => b.cumulativeOvertime - a.cumulativeOvertime);

    const activeCodeGroup = selectedBranch === session.branch
      ? session.codeGroup
      : resolveCodeGroup(selectedBranch, '');

    return {
      success: true,
      targetDate: targetDateStr,
      branches: branches,
      selectedBranch: selectedBranch,
      codeGroup: activeCodeGroup,
      meta: {
        shiftFileName: shiftData.fileName,
        shiftUpdatedAt: shiftData.updatedAt,
        overtimeFileName: overtimeData.fileName,
        overtimeUpdatedAt: overtimeData.updatedAt,
        overtimePeriod: overtimeData.period
      },
      staff: staffList,
      logs: directiveData.logs
    };
  } catch (error) {
    Logger.log('getDashboardData error: ' + error.stack);
    return {
      success: false,
      message: 'ダッシュボードデータの取得に失敗しました: ' + error.message
    };
  }
}
/**
 * 事由1コードをシフトコードマスタから参照します（先頭ゼロ有無の揺れも吸収）。
 */
function lookupReasonRule_(codeGroup, reasonCode, codeMaster) {
  const groupRules = codeMaster[codeGroup] || codeMaster.standard;
  const raw = String(reasonCode || '').trim();
  const padded = /^\d+$/.test(raw) ? raw.padStart(3, '0') : raw;

  const reasonRule =
    groupRules.reason.get(raw) ||
    groupRules.reason.get(padded) ||
    codeMaster.standard.reason.get(raw) ||
    codeMaster.standard.reason.get(padded);

  if (reasonRule) {
    return reasonRule;
  }
  return {
    label: `事由:${raw}`,
    shiftType: 'off',
    isWorking: false
  };
}

/**
 * 勤務体系コード・事由1コードとコードマスタから、本日のシフト区分を判定します。
 * 勤務体系があれば体系をマスタ参照して表示し、無ければ事由1をマスタ参照して表示します。
 */
function interpretShift(codeGroup, workCode, reasonCode, codeMaster) {
  const groupRules = codeMaster[codeGroup] || codeMaster.standard;

  if (workCode) {
    const raw = String(workCode).trim();
    const padded = /^\d+$/.test(raw) ? raw.padStart(3, '0') : raw;
    const workRule =
      groupRules.work.get(raw) ||
      groupRules.work.get(padded) ||
      codeMaster.standard.work.get(raw) ||
      codeMaster.standard.work.get(padded);

    if (workRule) {
      return workRule;
    }
    return {
      label: `勤務体系:${raw}`,
      shiftType: 'regular',
      isWorking: true
    };
  }

  if (reasonCode) {
    return lookupReasonRule_(codeGroup, reasonCode, codeMaster);
  }

  return {
    label: 'シフト未登録',
    shiftType: 'off',
    isWorking: false
  };
}

/**
 * 「社員マスタ」シートを読み込み、配列として返します。
 * ヘッダー：社員No, 氏名, 部門, 部署（事業所）, 担当（現場、事務）, 区分
 */
function loadEmployeeMaster(includeRetired) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.EMPLOYEE_MASTER);
  if (!sheet) {
    throw new Error('「社員マスタ」シートが見つかりません。先に作成してください。');
  }

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return [];
  }

  const values = sheet.getRange(2, 1, lastRow - 1, 6).getDisplayValues();
  const list = [];

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const empNo = padEmpNo(row[0]);
    const name = String(row[1] || '').trim();
    const department = String(row[2] || '').trim();
    const branch = String(row[3] || '').trim();
    const duty = String(row[4] || '').trim() || '未設定';
    const category = String(row[5] || '社員').trim();

    if (!empNo && !name) continue;
    if (!includeRetired && (category === '退職'||category === '異動' )) continue;

    list.push({
      empNo: empNo,
      name: name,
      department: department,
      branch: branch,
      duty: duty,
      category: category
    });
  }

  return list;
}

/**
 * 「シフトコードマスタ」シートを読み込み、適用区分・種別・コード別のルックアップ構造を構築します。
 */
function loadCodeMaster() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAMES.CODE_MASTER);
  const rules = {
    kyurei: { work: new Map(), reason: new Map() },
    standard: { work: new Map(), reason: new Map() }
  };

  if (!sheet || sheet.getLastRow() <= 1) {
    return rules;
  }

  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getDisplayValues();
  for (let i = 0; i < rows.length; i++) {
    const applyGroupRaw = String(rows[i][0] || '').trim();
    const codeType = String(rows[i][1] || '').trim();
    const code = String(rows[i][2] || '').trim();
    const rawName = String(rows[i][3] || '').trim();
    const rawShiftCategory = String(rows[i][4] || '').trim();
    const rawWorkJudge = String(rows[i][5] || '').trim();

    if (!code) continue;

    // 「九冷興産」を含む場合は kyurei、それ以外（「以外」「その他」等）は standard
    const groupKey = applyGroupRaw.includes('九冷') ? 'kyurei' : 'standard';
    const shiftType = mapShiftTypeToInternal(rawShiftCategory || rawName);

    let isWorking = true;
    if (rawWorkJudge === '休み' || rawWorkJudge === '休' || rawWorkJudge === '非稼働') {
      isWorking = false;
    } else if (rawWorkJudge === '出勤' || rawWorkJudge === '稼働') {
      isWorking = true;
    } else {
      isWorking = shiftType !== 'off';
    }

    let displayLabel = rawShiftCategory || rawName || code;
    if (rawShiftCategory && rawName && rawShiftCategory !== rawName) {
      displayLabel = `${rawShiftCategory} (${rawName})`;
    }

    const entry = {
      label: displayLabel,
      rawCategory: rawShiftCategory,
      rawName: rawName,
      shiftType: shiftType,
      isWorking: isWorking
    };

    // 「事由1」「事由１」「事由」などすべて事由として扱う
    const targetMap = codeType.includes('事由')
      ? rules[groupKey].reason
      : rules[groupKey].work;

    // 元のコードに加え、数字なら3桁ゼロ埋め（001）とゼロなし（1）の両方で引けるように登録
    targetMap.set(code, entry);
    if (/^\d+$/.test(code)) {
      targetMap.set(code.padStart(3, '0'), entry);
      targetMap.set(String(parseInt(code, 10)), entry);
    }
  }

  return rules;
}

/**
 * 事業所名・部門名から「九冷興産（kyurei）」か「その他（standard）」かを判定します。
 */
function resolveCodeGroup(branchName, departmentName) {
  const targetText = `${branchName || ''} ${departmentName || ''}`;
  const isKyurei = KYUREI_KEYWORDS.some(keyword => targetText.includes(keyword));
  return isKyurei ? 'kyurei' : 'standard';
}

/**
 * 勤務体系コード・事由1コードとコードマスタから、本日のシフト区分を判定します。
 * 事由1（公休・休暇など）が入力されている場合は事由1を優先します。
 */
function interpretShift(codeGroup, workCode, reasonCode, codeMaster) {
  const groupRules = codeMaster[codeGroup] || codeMaster.standard;

  if (reasonCode) {
    const reasonRule = groupRules.reason.get(reasonCode) || codeMaster.standard.reason.get(reasonCode);
    if (reasonRule) {
      return reasonRule;
    }
    return {
      label: `事由:${reasonCode}`,
      shiftType: 'off',
      isWorking: false
    };
  }

  if (workCode) {
    const workRule = groupRules.work.get(workCode) || codeMaster.standard.work.get(workCode);
    if (workRule) {
      return workRule;
    }
    return {
      label: `勤務体系:${workCode}`,
      shiftType: 'regular',
      isWorking: true
    };
  }

  return {
    label: 'シフト未登録',
    shiftType: 'off',
    isWorking: false
  };
}

/**
* Googleドライブの「シフトフォルダー」内の全CSVを更新日時の古い順に読み込み、合体してパースします。
 * 同じ社員・日付のデータがある場合は、より新しいCSVの内容で上書きされます。
 */
function loadLatestShiftCsvData() {
  const folderId = resolveFolderId_(
    DRIVE_CONFIG.PROP_SHIFT_FOLDER_ID,
    DRIVE_CONFIG.SHIFT_FOLDER_NAME,
    'シフトフォルダー'
  );
  const csvFiles = getAllCsvFilesInFolder(folderId, 'シフトフォルダー');
  const map = new Map();

  for (let f = 0; f < csvFiles.length; f++) {
    const file = csvFiles[f];
    const csvText = decodeCsvBlob(file.getBlob());
    const rows = Utilities.parseCsv(csvText);

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.length < 2) continue;

      const col0 = String(row[0] || '').trim();
      const col1 = String(row[1] || '').trim();

      // ヘッダー行および2行目の内部コード行（HM...）をスキップ
      if (col0 === '社員番号' || col0.startsWith('HM') || col1.startsWith('HM')) {
        continue;
      }

      const empNo = padEmpNo(col0);
      const dateStr = normalizeDateSlash(col1);
      const workCode = String(row[2] || '').trim();
      const reasonCode = String(row[3] || '').trim();

      if (empNo && dateStr) {
        map.set(`${empNo}__${dateStr}`, {
          workCode: workCode,
          reasonCode: reasonCode
        });
      }
    }
  }

  const latestFile = csvFiles[csvFiles.length - 1];
  const fileNameSummary = csvFiles.length === 1
    ? latestFile.getName()
    : `${latestFile.getName()} ほか${csvFiles.length - 1}件`;

  return {
    fileName: fileNameSummary,
    updatedAt: Utilities.formatDate(latestFile.getLastUpdated(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'),
    map: map
  };
}

/**
 * Googleドライブの「残業時間フォルダー」内の全CSVを更新日時の古い順に読み込み、合体してパースします。
 * 1行1社員の集計一覧形式（社員番号 / 氏名 / 普通残業時間 / 深夜残業時間 / 早出残業時間）に対応します。
 */
function loadLatestOvertimeCsvData() {
  const folderId = resolveFolderId_(
    DRIVE_CONFIG.PROP_OVERTIME_FOLDER_ID,
    DRIVE_CONFIG.OVERTIME_FOLDER_NAME,
    '残業時間フォルダー'
  );
  const csvFiles = getAllCsvFilesInFolder(folderId, '残業時間フォルダー');
  const map = new Map();

  let periodText = '';

  for (let f = 0; f < csvFiles.length; f++) {
    const file = csvFiles[f];
    const csvText = decodeCsvBlob(file.getBlob());
    const rows = Utilities.parseCsv(csvText);

    // ヘッダー行から各列の位置を自動検出（デフォルトは B列=社員番号, D=普通, E=深夜, F=早出）
    let idxEmpNo = 1;
    let idxNormal = 3;
    let idxNight = 4;
    let idxEarly = 5;

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      if (!row || row.length === 0) continue;

      const c0 = String(row[0] || '').trim();
      const c1 = String(row[1] || '').trim();

      // 集計対象期間の抽出
      if (c0 === '集計対象' && c1) {
        periodText = c1;
        continue;
      }

      // 合計行・メタ情報行はスキップ
      if (c0.startsWith('合計') || c0 === '集計パターン名' || c0 === '法人名') {
        continue;
      }

      // ヘッダー行の検出
      const empHeaderIdx = row.findIndex(cell => String(cell || '').trim() === '社員番号');
      if (empHeaderIdx !== -1) {
        idxEmpNo = empHeaderIdx;
        const nIdx = row.findIndex(cell => String(cell || '').trim().includes('普通残業'));
        const niIdx = row.findIndex(cell => String(cell || '').trim().includes('深夜残業'));
        const eIdx = row.findIndex(cell => String(cell || '').trim().includes('早出残業'));
        if (nIdx !== -1) idxNormal = nIdx;
        if (niIdx !== -1) idxNight = niIdx;
        if (eIdx !== -1) idxEarly = eIdx;
        continue;
      }

      // 社員データ行の解析（社員番号列が数字の行のみ対象）
      const rawEmpNo = String(row[idxEmpNo] || '').trim();
      if (!/^\d+$/.test(rawEmpNo)) continue;

      const empNo = padEmpNo(rawEmpNo); // 例: "205" → "000205"
      const normalMin = parseHmToMinutes(row[idxNormal]); // "29:34:00" も "14:52" も対応
      const nightMin = parseHmToMinutes(row[idxNight]);
      const earlyOtMin = parseHmToMinutes(row[idxEarly]);

      const totalOtMinutes = normalMin + nightMin + earlyOtMin;
      const hoursDecimal = Math.round((totalOtMinutes / 60) * 10) / 10;

      map.set(empNo, {
        overtimeMinutes: totalOtMinutes,
        overtimeHours: hoursDecimal,
        formattedOvertime: formatMinutesToHm(totalOtMinutes)
      });
    }
  }

  const latestFile = csvFiles[csvFiles.length - 1];
  const fileNameSummary = csvFiles.length === 1
    ? latestFile.getName()
    : `${latestFile.getName()} ほか${csvFiles.length - 1}件`;

  return {
    fileName: fileNameSummary,
    updatedAt: Utilities.formatDate(latestFile.getLastUpdated(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'),
    period: periodText,
    map: map
  };
}

// 指定フォルダー内の全CSVファイルを「更新日時の古い順」に並べて返します。
function getAllCsvFilesInFolder(folderId, labelName) {
  if (!folderId) {
    throw new Error(`${labelName}のフォルダーIDが未設定です。`);
  }

  const folder = DriveApp.getFolderById(folderId);
  const files = folder.getFiles();
  const csvList = [];

  while (files.hasNext()) {
    const file = files.next();
    if (file.isTrashed()) continue;

    const name = file.getName().toLowerCase();
    const mime = file.getMimeType();
    const isCsv = name.endsWith('.csv') || mime === MimeType.CSV || mime === 'text/csv';

    if (!isCsv) continue;
    csvList.push(file);
  }

  if (csvList.length === 0) {
    throw new Error(`${labelName}内にCSVファイルが見つかりません。`);
  }

  // 古い順にソート（新しいファイルのデータで上書きするため）
  csvList.sort((a, b) => a.getLastUpdated().getTime() - b.getLastUpdated().getTime());
  return csvList;
}

// CSVのBlobを文字コード（UTF-8 / Shift_JIS）を自動判別して文字列化します。

function decodeCsvBlob(blob) {
  const bytes = blob.getBytes();
  // UTF-8 BOMチェック（EF BB BF）
  if (bytes.length >= 3 && bytes[0] === -17 && bytes[1] === -69 && bytes[2] === -65) {
    return Utilities.newBlob(bytes, 'text/csv', blob.getName()).getDataAsString('UTF-8');
  }

  try {
    const utf8Text = Utilities.newBlob(bytes, 'text/csv', blob.getName()).getDataAsString('UTF-8');
    // 置換文字（\uFFFD）が含まれる場合はShift_JISとして再デコード
    if (utf8Text.indexOf('\uFFFD') !== -1) {
      return Utilities.newBlob(bytes, 'text/csv', blob.getName()).getDataAsString('Shift_JIS');
    }
    return utf8Text;
  } catch (e) {
    return Utilities.newBlob(bytes, 'text/csv', blob.getName()).getDataAsString('Shift_JIS');
  }
}

/**
 * 現場指揮者の退勤指示を「退勤指示ログ」シートへ記録します。
 */
function recordDirectiveLog(payload) {
  try {
    const data = payload || {};
    const session = verifyAuthToken_(data.authToken);
    if (!session) {
      return { success: false, message: 'セッションが切れているか未ログインです。' };
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAMES.DIRECTIVE_LOG);
    if (!sheet) {
      setupDirectiveLogSheet();
      sheet = ss.getSheetByName(SHEET_NAMES.DIRECTIVE_LOG);
    }

    const nowStr = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    const directiveLabelMap = {
      early_leave: '早期退勤指示',
      on_time_leave: '定時退勤指示',
      completed: '退勤完了',
      none: '指示解除'
    };

    sheet.appendRow([
      nowStr,
      String(data.targetDate || ''),
      String(data.branch || ''),
      String(data.empNo || ''),
      String(data.name || ''),
      String(data.duty || ''),
      String(data.shiftLabel || ''),
      Number(data.cumulativeOvertime || 0),
      directiveLabelMap[data.directive] || String(data.directive || ''),
      String(data.operatorId || Session.getActiveUser().getEmail() || '現場指揮者')
    ]);

    return { success: true, recordedAt: nowStr };
  } catch (error) {
    Logger.log('recordDirectiveLog error: ' + error.stack);
    return { success: false, message: error.message };
  }
}

// --- ユーティリティ関数群 ---

function padEmpNo(rawVal) {
  const cleaned = String(rawVal || '').trim().replace(/^'+/, '');
  if (!cleaned) return '';
  if (/^\d+$/.test(cleaned)) {
    return cleaned.padStart(6, '0');
  }
  return cleaned;
}

function normalizeDateSlash(rawDate) {
  const s = String(rawDate || '').trim();
  if (!s) return '';
  const parts = s.replace(/-/g, '/').split('/');
  if (parts.length === 3) {
    const y = parts[0].padStart(4, '0');
    const m = parts[1].padStart(2, '0');
    const d = parts[2].padStart(2, '0');
    return `${y}/${m}/${d}`;
  }
  return s;
}

function parseHmToMinutes(hmStr) {
  const s = String(hmStr || '').trim();
  if (!s || !s.includes(':')) return 0;
  const parts = s.split(':');
  const h = parseInt(parts[0], 10) || 0;
  const m = parseInt(parts[1], 10) || 0;
  return h * 60 + m;
}

function formatMinutesToHm(totalMinutes) {
  const mins = Math.max(0, Math.round(totalMinutes || 0));
  const h = Math.floor(mins / 60);
  const m = mins % 60;
  return `${h}:${String(m).padStart(2, '0')}`;
}

function buildCodeBadgeText(workCode, reasonCode) {
  const tags = [];
  if (workCode) tags.push(`体系:${workCode}`);
  if (reasonCode) tags.push(`事由:${reasonCode}`);
  return tags.length > 0 ? tags.join(' / ') : 'コードなし';
}

function mapShiftTypeToInternal(label) {
  const s = String(label || '').trim();
  if (!s) return 'regular';
  if (
    s.includes('公休') ||
    s.includes('有給') ||
    s.includes('A有') ||
    s.includes('P有') ||
    s.includes('休') ||
    s === 'off'
  ) {
    return 'off';
  }
  if (s.includes('早番') || s === 'early') return 'early';
  if (s.includes('遅番') || s.includes('夜勤') || s.includes('交替') || s === 'late') return 'late';
  if (s === '定' || s.includes('定時') || s === 'regular') return 'regular';
  return 'regular';
}

function testLoginBranches() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('紐づきスプシ名: ' + ss.getName());
  Logger.log('シート一覧: ' + ss.getSheets().map(s => '[' + s.getName() + ']').join(', '));
  Logger.log('getLoginBranches結果: ' + JSON.stringify(getLoginBranches()));
}
/**
 * 「退勤指示ログ」シートから、指定日かつ指定事業所の
 * 最新ステータス（map）と、直近ログ一覧（logs）を取得します。
 */
function loadDailyDirectiveData_(targetDateStr, branchName) {
  const map = new Map();
  const logs = [];
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName =
    (typeof SHEET_NAMES !== 'undefined' && (SHEET_NAMES.DIRECTIVE_LOG || SHEET_NAMES.LOG)) ||
    '退勤指示ログ';
  const sheet = ss.getSheetByName(sheetName);

  if (!sheet || sheet.getLastRow() <= 1) {
    return { map: map, logs: logs };
  }

  const values = sheet.getDataRange().getDisplayValues();
  const headers = values[0].map(h => String(h || '').trim());

  const idxTargetDate = headers.findIndex(h => h.includes('対象日'));
  const idxTimestamp = headers.findIndex(h =>
    h.includes('記録日時') || h.includes('登録日時') || h.includes('操作日時') || h.includes('タイムスタンプ') || h.includes('日時')
  );

  let idxBranch = headers.findIndex(h => h.includes('事業所'));
  if (idxBranch === -1) idxBranch = headers.findIndex(h => h.includes('拠点'));
  if (idxBranch === -1) idxBranch = headers.findIndex(h => h.includes('部署'));

  const idxEmpNo = headers.findIndex(h =>
    h.includes('社員番号') || h.toLowerCase().includes('社員no')
  );
  const idxName = headers.findIndex(h =>
    h.includes('氏名') || h.includes('社員名') || h.includes('名前')
  );
  const idxOt = headers.findIndex(h => h.includes('残業'));

  // 「指示日時」「指示者」「社員区分」を誤検出しないよう優先順位をつけて判定
  let idxDirective = headers.findIndex(h =>
    h.includes('指示内容') || h.includes('指示コード') || h.includes('指示ステータス') || h.includes('指示区分')
  );
  if (idxDirective === -1) idxDirective = headers.findIndex(h => h.includes('ステータス'));
  if (idxDirective === -1) {
    idxDirective = headers.findIndex(h =>
      h.includes('指示') && !h.includes('日時') && !h.includes('時刻') && !h.includes('者') && !h.includes('ID')
    );
  }

  const dateColIdx = idxTargetDate !== -1 ? idxTargetDate : idxTimestamp;
  if (dateColIdx === -1 || idxEmpNo === -1 || idxDirective === -1) {
    return { map: map, logs: logs };
  }

  const labelMap = {
    early_leave: '早期退勤指示',
    on_time_leave: '定時退勤指示',
    completed: '退勤完了',
    none: '指示解除'
  };

  const targetBranch = String(branchName || '').trim();

  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const rowDate = extractYmdSlash_(row[dateColIdx]);
    if (rowDate !== targetDateStr) continue;

    const rowBranch = idxBranch !== -1 ? String(row[idxBranch] || '').trim() : targetBranch;
    if (idxBranch !== -1 && targetBranch && rowBranch !== targetBranch) continue;

    const rawEmpNo = String(row[idxEmpNo] || '').trim();
    if (!rawEmpNo) continue;

    const empNo = typeof padEmpNo === 'function'
      ? padEmpNo(rawEmpNo)
      : (/^\d+$/.test(rawEmpNo) ? rawEmpNo.padStart(6, '0') : rawEmpNo);

    const code = normalizeDirectiveCode_(row[idxDirective]);
    map.set(empNo, code);

    // 時刻（HH:mm:ss または HH:mm）を抽出
    let timeStr = '';
    if (idxTimestamp !== -1) {
      const m = String(row[idxTimestamp] || '').match(/(\d{1,2}:\d{2}(?::\d{2})?)/);
      if (m) timeStr = m[1];
    }

    const otVal = idxOt !== -1
      ? (parseFloat(String(row[idxOt] || '').replace(/[^\d.\-]/g, '')) || 0)
      : 0;

    logs.push({
      time: timeStr,
      branch: rowBranch,
      empNo: empNo,
      name: idxName !== -1 ? String(row[idxName] || '').trim() : '',
      ot: otVal,
      actionLabel: labelMap[code] || String(row[idxDirective] || '').trim()
    });
  }

  // 新しい操作が上に来るように逆順にする
  logs.reverse();

  return { map: map, logs: logs };
}

/**
 * ログに記録された指示内容を内部コードへ統一します。
 */
function normalizeDirectiveCode_(val) {
  const s = String(val || '').trim();
  if (s === 'early_leave' || s.includes('早期退勤')) return 'early_leave';
  if (s === 'on_time_leave' || s.includes('定時退勤')) return 'on_time_leave';
  if (s === 'completed' || s.includes('退勤済') || s.includes('退勤完了')) return 'completed';
  return 'none';
}

/**
 * 日付・日時文字列から "YYYY/MM/DD" を抽出します。
 */
function extractYmdSlash_(val) {
  const str = String(val || '').trim();
  const m = str.match(/(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  if (!m) return '';
  const y = m[1];
  const mo = m[2].padStart(2, '0');
  const d = m[3].padStart(2, '0');
  return `${y}/${mo}/${d}`;
}

/**
 * ログに記録された指示内容（日本語ラベルまたは内部コード）を内部コードへ統一します。
 */
function normalizeDirectiveCode_(val) {
  const s = String(val || '').trim();
  if (s === 'early_leave' || s.includes('早期退勤')) return 'early_leave';
  if (s === 'on_time_leave' || s.includes('定時退勤')) return 'on_time_leave';
  if (s === 'completed' || s.includes('退勤済')) return 'completed';
  return 'none';
}

/**
 * "YYYY/MM/DD" 形式の日付に指定日数を加算して返します。
 */
function addDaysYmdSlash_(ymdSlash, days) {
  const m = String(ymdSlash || '').trim().match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
  if (!m) return '';
  const dt = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + Number(days)));
  const y = dt.getUTCFullYear();
  const mo = String(dt.getUTCMonth() + 1).padStart(2, '0');
  const d = String(dt.getUTCDate()).padStart(2, '0');
  return `${y}/${mo}/${d}`;
}

/**
 * ログアウト時にサーバー側の認証トークンを無効化します。
 */
function logout(authToken) {
  try {
    const token = String(authToken || '').trim();
    if (!token) return { success: true };

    CacheService.getScriptCache().remove(AUTH_CONFIG.CACHE_PREFIX + token);
    return { success: true };
  } catch (error) {
    Logger.log('logout error: ' + error.stack);
    return { success: false, message: error.message };
  }
}
