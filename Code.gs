/**
 * ============================================================================
 * 團隊專案與例行工作協作儀表板 - Google Apps Script 後端核心 (Code.gs)
 * ============================================================================
 * 架構特色：
 * 1. 全中文 Google Sheets 8 張關聯式資料表，提供 setupDatabase() 一鍵初始化建表。
 * 2. RBAC 三層權限驗證（ADMIN / MANAGER / MEMBER），後端每個寫入 API 皆二次檢核。
 * 3. LockService 全域寫入鎖 + 版本號樂觀鎖（Optimistic Locking）防止多人併發覆寫。
 * 4. 例行工作規則引擎：每日排程自動偵測「週期前 N 天（預設 5 天）」生單上看板。
 * 5. MailApp 最小權限動態排程：支援每日（可排除週末）/ 每週 / 雙週 / 每月（含月底）。
 * 6. 免 GCP 個人待辦同步：透過 GAS 內建「Tasks 進階服務」＋ GmailApp 自動去重拉取與回寫。
 * 7. 預留日曆整合掛鉤：專案主表隱藏維護 `日曆事件ID`，管理員於設定頁啟用即可單向同步。
 *
 * 【建議部署設定（Google Workspace 內部 10 人團隊）】
 * - 執行身分（Execute as）：我（管理員本人，使 Tasks/Gmail 個人同步與 Sheets 寫入權限一致）
 * - 誰可以存取（Who has access）：同網域內的所有人（系統可透過 Session.getActiveUser() 辨識 10 位成員）
 * - 進階服務（免 GCP）：在 GAS 編輯器左側「服務 ＋」新增 `Tasks`（Google Tasks API）即可。
 * ============================================================================
 */

/* ============================================================================
 * 1. 全域常數與中文工作表 Schema 定義
 * ============================================================================ */

/**
 * 若您使用「獨立型 GAS 專案（非綁定於試算表內）」，請於此填入目標 Google Sheets 的 ID；
 * 若是從試算表「擴充功能 → Apps Script」建立的綁定型專案，留空字串即可自動抓取當前試算表。
 */
const SPREADSHEET_ID = '';

/** 對應前端 HTML 檔名（在 GAS 編輯器中請建立名為 Index.html 或 index.html 的檔案） */
const INDEX_HTML_FILENAME = 'Index';

/** 8 張中文工作表名稱常數 */
const SHEETS = {
  PROJECTS: '專案主表',
  TASKS: '子任務表',
  ROUTINES: '例行規則表',
  USERS: '人員權限表',
  CONFIG: '系統設定表',
  ADHOC: '臨時待辦表',
  DAILY_LOGS: '每日成果日誌表',
  AUDIT: '異動稽核表'
};

/** 各工作表中文欄位定義（順序固定，與前端資料物件完全對應） */
const SCHEMAS = {
  [SHEETS.PROJECTS]: [
    '項目ID', '項目名稱', '項目類型', '例行週期', '分類標籤',
    '狀態', '優先級', '負責窗口', '協作成員', '現在待辦人員',
    '預計開始日', '預計完成日', '實際完成日', '進度計算模式', '完成進度',
    '階段進度說明', '進度歷程JSON', '來源規則ID', '週期鍵', '日曆事件ID',
    '版本號', '最後更新時間', '最後更新者'
  ],
  [SHEETS.TASKS]: [
    '子任務ID', '項目ID', '子任務名稱', '狀態', '指派人員',
    '現在待辦人員', '開始日', '截止日', '權重', '排序',
    '現況說明', '版本號'
  ],
  [SHEETS.ROUTINES]: [
    '規則ID', '規則名稱', '例行週期', '基準開始日', '作業天數',
    '提前生成天數', '分類標籤', '優先級', '負責窗口', '協作成員',
    '現在待辦人員', '啟用', '子任務範本JSON'
  ],
  [SHEETS.USERS]: [
    '電子郵件', '姓名', '頭像色碼', '角色', '啟用', '接收通知', '職稱'
  ],
  [SHEETS.CONFIG]: [
    '設定鍵', '設定值', '說明'
  ],
  [SHEETS.ADHOC]: [
    '紀錄ID', '日期', '擁有者Email', '類型', '標題或任務ID',
    '已完成', '完成時間', '備註', '來源', 'Source_ID',
    '來源說明', '來源連結', '升級目標ID', '升級標籤'
  ],
  [SHEETS.DAILY_LOGS]: [
    '紀錄ID', '日期', '擁有者Email', '紀錄類型', '時間',
    '活動分類', '參照ID', '專案ID', '標題', '明細或總結JSON', '明日預計'
  ],
  [SHEETS.AUDIT]: [
    '時間', '操作者', '對象類型', '對象ID', '動作', '說明'
  ]
};

/** 預設系統設定值 */
const DEFAULT_CONFIG = {
  啟用通知: true,
  通知頻率: 'WEEKLY',          // DAILY | WEEKLY | BIWEEKLY | MONTHLY
  通知星期或日期: 'MONDAY',     // MONDAY..SUNDAY 或 1..25 / LAST
  僅工作日寄送: true,
  寄送小時: '9',
  上次寄信日期: '',             // 供 BIWEEKLY 雙週判斷使用
  到期警示天數: 7,
  標籤分類清單: ['系統建置', '薪酬福利', '制度優化', '人才培育', '組織運營', '招募任用', '法規合規'],
  啟用日曆同步: false,
  目標日曆ID: '',
  日曆同步範圍: 'PROJECTS_AND_ROUTINES',
  日曆事件ID欄位名稱: 'Calendar_Event_ID（後端系統自動維護，不顯示於任務表單）',
  啟用Tasks同步: true,
  Tasks清單名稱: '進儀表板',
  完成時回寫Tasks: true,
  啟用Gmail標籤同步: true,
  Gmail同步標籤: '待辦進儀表板',
  外部同步頻率分鐘: 10,
  同步擁有者: ''
};

/* ============================================================================
 * 2. Web App 進入點 (doGet) 與一鍵建表初始化 (setupDatabase)
 * ============================================================================ */

/**
 * Web App HTTP GET 進入點：回傳單頁儀表板 HTML
 * @param {GoogleAppsScript.Events.DoGet} e
 * @return {GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  let template;
  try {
    template = HtmlService.createTemplateFromFile(INDEX_HTML_FILENAME);
  } catch (err) {
    // 相容小寫檔名 index.html
    template = HtmlService.createTemplateFromFile('index');
  }
  return template.evaluate()
    .setTitle('團隊專案與例行工作協作儀表板')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 【首次啟用請手動執行一次】
 * 自動建立 8 張中文工作表、美化標題列、寫入預設系統參數，
 * 並將目前執行此函式的管理員帳號自動註冊為第一位 ADMIN 成員，同時建立每日例行生單觸發器。
 */
function setupDatabase() {
  const ss = getSpreadsheet_();
  const ownerEmail = (Session.getEffectiveUser().getEmail() || Session.getActiveUser().getEmail() || '').trim().toLowerCase();

  Object.keys(SCHEMAS).forEach(function (sheetName) {
    let sheet = ss.getSheetByName(sheetName);
    const headers = SCHEMAS[sheetName];
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.getRange(1, 1, 1, headers.length)
        .setBackground('#ede9fe')
        .setFontColor('#312e81')
        .setFontWeight('bold')
        .setHorizontalAlignment('center');
      sheet.setFrozenRows(1);
    }
  });

  // 初始化人員權限表（若尚無成員，自動將自己設為第一位 ADMIN）
  const userSheet = ss.getSheetByName(SHEETS.USERS);
  if (userSheet.getLastRow() <= 1 && ownerEmail) {
    const defaultName = ownerEmail.split('@')[0];
    userSheet.appendRow([ownerEmail, defaultName, '#7c3aed', 'ADMIN', true, true, '系統管理員']);
  }

  // 初始化系統設定表
  const configSheet = ss.getSheetByName(SHEETS.CONFIG);
  if (configSheet.getLastRow() <= 1) {
    const initCfg = Object.assign({}, DEFAULT_CONFIG, { 同步擁有者: ownerEmail });
    writeConfigObject_(initCfg);
  }

  // 建立每日凌晨 01:00 自動掃描例行規則（週期前 N 天自動生單）觸發器
  rebuildRoutineGeneratorTrigger_();

  appendAuditLog_(ownerEmail || 'SYSTEM', '系統初始化', 'DATABASE', '初始化建表', '完成 8 張中文工作表建置與預設管理員設定');
  Logger.log('✅ 初始化完成！試算表網址：' + ss.getUrl());
  return { ok: true, url: ss.getUrl(), adminEmail: ownerEmail };
}

/* ============================================================================
 * 3. 前端主要呼叫 API（暴露給 google.script.run）
 * ============================================================================ */

/**
 * 載入儀表板初始化所需之全部資料（前端一次批次載入，提供極速切換體驗）
 * @return {Object}
 */
function getInitialData() {
  try {
    const caller = getCallerContext_();
    const users = readUsers_();
    const config = readConfigObject_();
    const projects = readProjects_();
    const tasks = readTasks_();
    const routineRules = readRoutineRules_();
    const auditLogs = readAuditLogs_(150);
    // 規格 3.4 / 5.1：焦點任務、手動臨時事項與每日成果／歷史日誌提供團隊同步檢視；
    // 但外部同步（Gmail / Google Tasks）之個人收件匣項目僅回傳給擁有者本人，避免私密信件標題與連結外流
    const rawAdhocData = readAdhocAndFocus_();
    const filteredAdhocItems = {};
    Object.keys(rawAdhocData.todayAdhocItems).forEach(function (key) {
      const ownerEmail = splitDayUserKey_(key).email;
      const list = rawAdhocData.todayAdhocItems[key] || [];
      if (ownerEmail === caller.email) {
        filteredAdhocItems[key] = list;
      } else {
        const publicManualOnly = list.filter(function (item) {
          return (!item.source || item.source === 'MANUAL') && !item.sourceId && !item.sourceUrl;
        });
        if (publicManualOnly.length > 0) {
          filteredAdhocItems[key] = publicManualOnly;
        }
      }
    });
    const adhocData = {
      todayFocusTaskIds: rawAdhocData.todayFocusTaskIds,
      todayAdhocItems: filteredAdhocItems
    };
    const dailyData = readDailyLogsAndActivities_();

    return {
      ok: true,
      activeUserEmail: caller.email,
      activeUserRole: caller.role,
      users: users,
      projects: projects,
      tasks: tasks,
      routineRules: routineRules,
      config: config,
      auditLogs: auditLogs,
      todayFocusTaskIds: adhocData.todayFocusTaskIds,
      todayAdhocItems: adhocData.todayAdhocItems,
      dailyActivities: dailyData.dailyActivities,
      dailyLogs: dailyData.dailyLogs
    };
  } catch (err) {
    throw new Error('讀取初始化資料失敗：' + err.message);
  }
}

/**
 * 批次新增或更新專案／例行工作與其子任務（含 RBAC、LockService、樂觀鎖版本驗證與日曆同步掛鉤）
 * @param {Array<Object>} projectList 主項目陣列
 * @param {Array<Object>} taskList 子任務陣列
 * @param {boolean} isNew 是否為新增操作
 * @return {Object}
 */
function saveProjectsBatch(projectList, taskList, isNew) {
  return withScriptLock_(function () {
    const caller = getCallerContext_();
    const projects = Array.isArray(projectList) ? projectList : [projectList];
    const shouldReplaceTasks = taskList !== null && taskList !== undefined;
    const tasks = shouldReplaceTasks
      ? (Array.isArray(taskList) ? taskList : []).map(function (task) { return Object.assign({}, task); })
      : [];
    const createdProjectIdMap = {};
    const skippedDuplicateIncomingIds = {};
    const skippedDuplicateExistingIds = {};
    const existingProjects = readProjects_();
    const existingTasks = readTasks_();
    const config = readConfigObject_();
    const nowStr = formatDateTime_(new Date());

    const projMap = {};
    existingProjects.forEach(function (p) { projMap[p.項目ID] = p; });

    const savedProjects = [];

    projects.forEach(function (incoming) {
      if (!incoming || !incoming.項目名稱) {
        throw new Error('項目名稱不可為空');
      }

      const isCreating = isNew || !projMap[incoming.項目ID];

      if (isCreating) {
        // 例行工作生單防重複：同 來源規則ID + 週期鍵 若已存在則直接回傳既有項目
        if (incoming.來源規則ID && incoming.週期鍵) {
          const dup = Object.keys(projMap).map(function (k) { return projMap[k]; }).find(function (p) {
            return p.來源規則ID === incoming.來源規則ID && p.週期鍵 === incoming.週期鍵;
          });
          if (dup) {
            if (incoming.項目ID) skippedDuplicateIncomingIds[incoming.項目ID] = true;
            skippedDuplicateExistingIds[dup.項目ID] = true;
            savedProjects.push(dup);
            return;
          }
        }

        // 僅接受唯一且安全的用戶端 ID；否則由伺服器產生，避免衝突與事件屬性注入。
        const requestedId = String(incoming.項目ID || '');
        const requestedIdIsSafe = /^[A-Za-z0-9_-]{1,80}$/.test(requestedId) && !projMap[requestedId];
        incoming.項目ID = requestedIdIsSafe
          ? requestedId
          : generateId_(incoming.項目類型 === '例行工作' ? 'RTN' : 'PRJ');
        if (requestedId && requestedId !== incoming.項目ID) createdProjectIdMap[requestedId] = incoming.項目ID;
        incoming.版本號 = 1;
        incoming.最後更新時間 = nowStr;
        incoming.最後更新者 = caller.email;
        incoming.日曆事件ID = incoming.日曆事件ID || '';
        projMap[incoming.項目ID] = incoming;
        appendAuditLog_(caller.name, incoming.項目類型 || '專案', incoming.項目ID, '新增項目', '建立「' + incoming.項目名稱 + '」');
      } else {
        const current = projMap[incoming.項目ID];
        // RBAC 驗證：一般成員僅可修改自己參與的項目
        assertCanEditProject_(caller, current, existingTasks);

        // 樂觀鎖版本驗證（防止多人同時開啟同一張卡片後存蓋掉前存）
        const currentVer = toNumberOr_(current.版本號, 1);
        const incomingVer = toNumberOr_(incoming.版本號, 1);
        if (incomingVer < currentVer) {
          throw new Error('資料版本衝突：「' + current.項目名稱 + '」剛才已被 ' + current.最後更新者 + ' 更新（最新版本 v' + currentVer + '），請重新整理後再儲存。');
        }

        incoming.版本號 = currentVer + 1;
        incoming.最後更新時間 = nowStr;
        incoming.最後更新者 = caller.email;
        // 保留後端管理的隱藏日曆事件 ID，避免被前端覆寫清空
        incoming.日曆事件ID = current.日曆事件ID || incoming.日曆事件ID || '';

        if (incoming.狀態 === '已結案' && !incoming.實際完成日) {
          incoming.實際完成日 = formatDate_(new Date());
        }

        projMap[incoming.項目ID] = incoming;
        appendAuditLog_(caller.name, incoming.項目類型 || '專案', incoming.項目ID, '更新項目', '更新「' + incoming.項目名稱 + '」（v' + incoming.版本號 + '，狀態：' + incoming.狀態 + '）');
      }

      savedProjects.push(projMap[incoming.項目ID]);
    });

    // 將新項目的用戶端暫存 ID 映射為伺服器 ID，並限制子任務 ID 字元集；排除被去重略過之暫存任務
    const filteredIncomingTasks = tasks.filter(function (task) {
      return !skippedDuplicateIncomingIds[task.項目ID] && !skippedDuplicateExistingIds[task.項目ID];
    });
    filteredIncomingTasks.forEach(function (task) {
      if (createdProjectIdMap[task.項目ID]) task.項目ID = createdProjectIdMap[task.項目ID];
      const taskId = String(task.子任務ID || '');
      if (!/^[A-Za-z0-9_-]{1,80}$/.test(taskId)) task.子任務ID = generateId_('TSK');
    });

    // 合併子任務並依權重自動重算主專案完成進度（被去重略過的既有項目不列入替換，完整保留既有子任務）
    const targetProjectIds = {};
    savedProjects.forEach(function (p) { targetProjectIds[p.項目ID] = true; });

    let finalTasks = existingTasks;
    if (shouldReplaceTasks) {
      const replaceIds = {};
      savedProjects.forEach(function (p) {
        if (!skippedDuplicateExistingIds[p.項目ID]) replaceIds[p.項目ID] = true;
      });
      const keptTasks = existingTasks.filter(function (t) {
        return !replaceIds[t.項目ID];
      });
      finalTasks = keptTasks.concat(filteredIncomingTasks);
    }

    savedProjects.forEach(function (p) {
      if (p.進度計算模式 === '自動') {
        const pTasks = finalTasks.filter(function (t) { return t.項目ID === p.項目ID; });
        if (pTasks.length === 0) {
          p.完成進度 = p.狀態 === '已結案' ? 100 : 0;
        } else {
          let totalW = 0;
          let doneW = 0;
          pTasks.forEach(function (t) {
            const w = toNumberOr_(t.權重, 1);
            totalW += w;
            if (t.狀態 === '已完成') doneW += w;
          });
          p.完成進度 = totalW > 0 ? Math.round((doneW / totalW) * 100) : 0;
        }
      }

      // 進度重算完成後，再同步至 Google 日曆，確保事件說明呈現最新進度百分比
      if (config.啟用日曆同步 && config.目標日曆ID) {
        p.日曆事件ID = syncProjectToCalendar_(p, config);
      }
    });

    // 寫回工作表
    const finalProjects = Object.keys(projMap).map(function (id) { return projMap[id]; });
    writeProjects_(finalProjects);
    if (shouldReplaceTasks) {
      writeTasks_(finalTasks);
    }

    const savedTasks = finalTasks.filter(function (t) { return !!targetProjectIds[t.項目ID]; });
    return { ok: true, projects: savedProjects, tasks: savedTasks, updatedAt: nowStr };
  });
}

/**
 * 刪除指定主項目與其關聯子任務（含 RBAC 權限與日曆清理）
 * @param {string} projectId
 * @return {Object}
 */
function deleteProject(projectId) {
  return withScriptLock_(function () {
    const caller = getCallerContext_();
    const existingProjects = readProjects_();
    const existingTasks = readTasks_();
    const target = existingProjects.find(function (p) { return p.項目ID === projectId; });

    if (!target) {
      throw new Error('找不到要刪除的項目：' + projectId);
    }
    assertCanEditProject_(caller, target, existingTasks);

    // 若原本有寫入共用日曆，同步刪除日曆行程
    const config = readConfigObject_();
    if (target.日曆事件ID && config.目標日曆ID) {
      deleteCalendarEventSafe_(config.目標日曆ID, target.日曆事件ID);
    }

    const remainProjects = existingProjects.filter(function (p) { return p.項目ID !== projectId; });
    const remainTasks = existingTasks.filter(function (t) { return t.項目ID !== projectId; });
    writeProjects_(remainProjects);
    writeTasks_(remainTasks);

    appendAuditLog_(caller.name, target.項目類型 || '專案', projectId, '刪除項目', '刪除「' + target.項目名稱 + '」與關聯子任務');
    return { ok: true, deletedId: projectId };
  });
}

/**
 * 儲存例行自動生成規則表（並即時執行一次檢核，若首期落於前 N 天內立即生單）
 * @param {Array<Object>} rulesList
 * @return {Object}
 */
function isUserInRuleServer_(rule, email, name) {
  if (!rule) return false;
  const lowEmail = (email || '').toLowerCase();
  if ((rule.負責窗口 || '').toLowerCase() === lowEmail) return true;
  if ((rule.協作成員 || []).some(function (e) { return String(e || '').toLowerCase() === lowEmail; })) return true;
  if (name && (rule.現在待辦人員 || '').indexOf(name) >= 0) return true;
  return (rule.子任務範本 || []).some(function (t) {
    return (t.指派人員 || []).some(function (e) { return String(e || '').toLowerCase() === lowEmail; });
  });
}

function saveRoutineRules(rulesList) {
  return withScriptLock_(function () {
    const caller = getCallerContext_();
    if (!Array.isArray(rulesList)) throw new Error('例行規則資料格式錯誤。');

    const existing = readRoutineRules_();
    const existingMap = {};
    existing.forEach(function (r) { existingMap[r.規則ID] = r; });

    if (caller.role === 'MEMBER') {
      // 規格 5.1：一般成員可自行開立新例行規則，並僅能修改自己參與之規則，不可異動或刪除他人規則
      const incomingMap = {};
      rulesList.forEach(function (r) {
        if (r && r.規則ID) incomingMap[r.規則ID] = r;
      });

      existing.forEach(function (oldRule) {
        if (!isUserInRuleServer_(oldRule, caller.email, caller.name)) {
          const matched = incomingMap[oldRule.規則ID];
          if (!matched) {
            throw new Error('權限不足：一般成員不可刪除他人負責的例行規則（' + oldRule.規則名稱 + '）。');
          }
          if (JSON.stringify(matched) !== JSON.stringify(oldRule)) {
            throw new Error('權限不足：一般成員不可修改他人負責的例行規則（' + oldRule.規則名稱 + '）。');
          }
        }
      });
    }

    // 嚴格驗證／由伺服器配發安全 規則ID（僅允許英數與 _ -），防止持久型 XSS 注入
    const usedRuleIds = {};
    const finalRules = rulesList.map(function (r) {
      const copy = Object.assign({}, r);
      const rawId = String(copy.規則ID || '').trim();
      const isExisting = !!(rawId && existingMap[rawId]);
      if (isExisting && /^[A-Za-z0-9_-]{1,80}$/.test(rawId) && !usedRuleIds[rawId]) {
        copy.規則ID = rawId;
      } else {
        let newRuleId = generateId_('RUL');
        while (usedRuleIds[newRuleId] || existingMap[newRuleId]) {
          newRuleId = generateId_('RUL');
        }
        copy.規則ID = newRuleId;
      }
      usedRuleIds[copy.規則ID] = true;
      if (caller.role === 'MEMBER' && !isExisting && !copy.負責窗口) {
        copy.負責窗口 = caller.email;
      }
      return copy;
    });

    writeRoutineRules_(finalRules);
    appendAuditLog_(caller.name, '例行規則', 'ROUTINES', '更新規則表', '共維護 ' + finalRules.length + ' 條例行自動生成規則');
    const created = runDailyRoutineGeneratorInternal_(caller.email);
    return { ok: true, rules: finalRules, autoGeneratedCount: created.length, autoGenerated: created };
  });
}

/**
 * 供前端啟動檢查或管理員／成員手動點擊「立即檢查並自動生單」呼叫（統一於 ScriptLock 內去重生單）
 * @return {Object}
 */
function triggerRoutineGeneratorNow() {
  return withScriptLock_(function () {
    const caller = getCallerContext_();
    const created = runDailyRoutineGeneratorInternal_(caller.email);
    return {
      ok: true,
      autoGeneratedCount: created.length,
      autoGenerated: created
    };
  });
}

/**
 * 儲存團隊成員與 RBAC 權限名單（僅限 ADMIN 操作，並保護至少保留一位啟用中之 ADMIN）
 * @param {Array<Object>} usersList
 * @return {Object}
 */
function saveTeamUsers(usersList) {
  return withScriptLock_(function () {
    const caller = getCallerContext_();
    if (caller.role !== 'ADMIN') {
      throw new Error('權限不足：僅系統管理員（ADMIN）可維護成員與 RBAC 角色授權。');
    }
    if (!Array.isArray(usersList) || usersList.length === 0) {
      throw new Error('成員名單不可為空');
    }

    const activeAdmins = usersList.filter(function (u) {
      return u.角色 === 'ADMIN' && u.啟用 !== false;
    });
    if (activeAdmins.length === 0) {
      throw new Error('安全保護：系統至少需保留一位啟用中的 ADMIN 帳號。');
    }

    writeUsers_(usersList);
    appendAuditLog_(caller.name, '權限管理', 'USERS', '更新 RBAC 名單', '已同步團隊成員共 ' + usersList.length + ' 人');
    return { ok: true, count: usersList.length };
  });
}

/**
 * 儲存系統參數（MailApp 排程、日曆整合設定、Tasks/Gmail 個人同步設定），並自動重建 GAS 定時觸發器
 * @param {Object} cfg
 * @return {Object}
 */
function saveSystemConfig(cfg) {
  return withScriptLock_(function () {
    const caller = getCallerContext_();
    if (caller.role !== 'ADMIN') {
      throw new Error('權限不足：僅系統管理員（ADMIN）可修改系統與通知排程設定。');
    }

    const current = readConfigObject_();
    const merged = Object.assign({}, current, cfg);
    writeConfigObject_(merged);

    // 依新設定動態重建三個背景觸發器
    rebuildMailDigestTrigger_(merged);
    rebuildInboxSyncTrigger_(merged);
    rebuildRoutineGeneratorTrigger_();

    appendAuditLog_(
      caller.name, '系統設定', 'CONFIG', '更新系統與排程設定',
      '通知：' + (merged.啟用通知 ? merged.通知頻率 : '停用') +
      '｜日曆：' + (merged.啟用日曆同步 ? '啟用' : '停用') +
      '｜Tasks/Gmail同步：每' + (merged.外部同步頻率分鐘 || 10) + '分鐘'
    );
    return { ok: true, config: merged };
  });
}

/**
 * 儲存「☀️ 今日工作台」資料（今日焦點、臨時事項、即時活動紀錄、下班定稿日誌）
 * @param {Object} payload { todayFocusTaskIds, todayAdhocItems, dailyActivities, dailyLogs }
 * @return {Object}
 */
function saveTodayWorkbenchData(payload) {
  return withScriptLock_(function () {
    const caller = getCallerContext_();
    if (!payload || typeof payload !== 'object') return { ok: false };

    const currentAdhoc = readAdhocAndFocus_();
    const focusMap = {};
    const adhocMap = {};
    Object.keys(currentAdhoc.todayFocusTaskIds).forEach(function (key) {
      if (splitDayUserKey_(key).email !== caller.email || !Object.prototype.hasOwnProperty.call(payload, 'todayFocusTaskIds')) {
        focusMap[key] = currentAdhoc.todayFocusTaskIds[key];
      }
    });
    Object.keys(currentAdhoc.todayAdhocItems).forEach(function (key) {
      if (splitDayUserKey_(key).email !== caller.email || !Object.prototype.hasOwnProperty.call(payload, 'todayAdhocItems')) {
        adhocMap[key] = currentAdhoc.todayAdhocItems[key];
      }
    });

    Object.keys(payload.todayFocusTaskIds || {}).forEach(function (key) {
      if (splitDayUserKey_(key).email === caller.email) focusMap[key] = payload.todayFocusTaskIds[key];
    });
    Object.keys(payload.todayAdhocItems || {}).forEach(function (key) {
      if (splitDayUserKey_(key).email === caller.email) adhocMap[key] = payload.todayAdhocItems[key];
    });
    if (Object.prototype.hasOwnProperty.call(payload, 'todayFocusTaskIds') ||
        Object.prototype.hasOwnProperty.call(payload, 'todayAdhocItems')) {
      writeAdhocAndFocus_(focusMap, adhocMap);
    }

    const currentDaily = readDailyLogsAndActivities_();
    let activities = currentDaily.dailyActivities;
    let logs = currentDaily.dailyLogs;
    if (Object.prototype.hasOwnProperty.call(payload, 'dailyActivities')) {
      activities = activities.filter(function (row) { return row.userEmail !== caller.email; })
        .concat((Array.isArray(payload.dailyActivities) ? payload.dailyActivities : []).filter(function (row) {
          return String(row.userEmail || '').trim().toLowerCase() === caller.email;
        }));
    }
    if (Object.prototype.hasOwnProperty.call(payload, 'dailyLogs')) {
      logs = logs.filter(function (row) { return row.userEmail !== caller.email; })
        .concat((Array.isArray(payload.dailyLogs) ? payload.dailyLogs : []).filter(function (row) {
          return String(row.userEmail || '').trim().toLowerCase() === caller.email;
        }));
    }
    if (Object.prototype.hasOwnProperty.call(payload, 'dailyActivities') ||
        Object.prototype.hasOwnProperty.call(payload, 'dailyLogs')) {
      writeDailyLogsAndActivities_(activities, logs);
    }

    appendAuditLog_(caller.name, '今日工作台', formatDate_(new Date()), '同步工作台日誌', '更新今日計畫、臨時事項或定稿工作日誌');
    return { ok: true };
  });
}

/* ============================================================================
 * 4. 免 GCP 個人自動化拉取引擎（Google Tasks 進階服務 + GmailApp）
 * ============================================================================ */

/**
 * 從 Google Tasks（承接 Gmail 與 Google Chat 原生「新增至 Tasks」）與 Gmail 指定標籤自動拉取待辦，
 * 透過 Source_ID 嚴格去重，避免重複匯入。
 * 可由前端按鈕手動呼叫，亦由 GAS 定時觸發器每 N 分鐘背景自動執行。
 *
 * @param {Object=} optionalCfg 前端傳入設定（選填，背景排程執行時自動讀取設定表）
 * @return {Object} { ok, items, addedCount, syncedAt }
 */
function syncExternalTodos(optionalCfg) {
  const caller = getCallerContext_();
  const savedCfg = readConfigObject_();
  const ownerEmail = String(savedCfg.同步擁有者 || '').trim().toLowerCase();
  if (caller.role !== 'ADMIN' || !ownerEmail || caller.email !== ownerEmail) {
    throw new Error('權限不足：僅同步擁有者管理員可手動執行 Gmail／Tasks 同步。');
  }
  const effectiveCfg = Object.assign({}, savedCfg);
  if (optionalCfg && typeof optionalCfg === 'object') {
    ['啟用Tasks同步', 'Tasks清單名稱', '啟用Gmail標籤同步', 'Gmail同步標籤'].forEach(function (k) {
      if (Object.prototype.hasOwnProperty.call(optionalCfg, k)) {
        effectiveCfg[k] = optionalCfg[k];
      }
    });
  }
  return syncExternalTodosInternal_(effectiveCfg);
}

function syncExternalTodosTrigger_() {
  return syncExternalTodosInternal_(readConfigObject_());
}

function syncExternalTodosInternal_(cfg) {
  return withScriptLock_(function () {
    cfg = cfg || readConfigObject_();
    const ownerEmail = (cfg.同步擁有者 || Session.getEffectiveUser().getEmail() || '').trim().toLowerCase();
    const todayStr = formatDate_(new Date());

    // 讀取現有臨時待辦以建立 Source_ID 去重雜湊表
    const adhocData = readAdhocAndFocus_();
    const existingSourceIds = {};
    Object.keys(adhocData.todayAdhocItems).forEach(function (k) {
      (adhocData.todayAdhocItems[k] || []).forEach(function (item) {
        if (item.sourceId) existingSourceIds[item.sourceId] = true;
      });
    });

    const newlyFetched = [];

    // ------------------------------------------------------------------------
    // 管道一：Google Tasks 中繼（同時吃進 Gmail 與 Google Chat 原生一鍵加入之項目）
    // ------------------------------------------------------------------------
    if (cfg.啟用Tasks同步) {
      if (typeof Tasks === 'undefined') {
        Logger.log('⚠️ 尚未開啟 GAS 內建 Tasks 進階服務，請於編輯器左側「服務 ＋」新增 Tasks。');
      } else {
        try {
          const targetListName = (cfg.Tasks清單名稱 || '').trim();
          const taskListId = findOrGetDefaultTaskListId_(targetListName);
          if (taskListId) {
            const resp = Tasks.Tasks.list(taskListId, {
              showCompleted: false,
              showHidden: false,
              maxResults: 50
            });
            const gTasks = (resp && resp.items) ? resp.items : [];
            gTasks.forEach(function (gt) {
              if (!gt.title || gt.status === 'completed') return;
              const srcId = 'GTASK:' + taskListId + ':' + gt.id;
              if (existingSourceIds[srcId]) return;

              // 辨識來源連結（Google Tasks 內建 links 欄位會帶入原 Gmail 或 Chat 連結）
              let sourceUrl = '';
              let sourceType = 'TASKS_GMAIL';
              let sourceLabel = 'Tasks（清單：' + (targetListName || '預設') + '）';

              if (gt.links && gt.links.length > 0) {
                sourceUrl = gt.links[0].link || '';
                const linkType = (gt.links[0].type || '').toLowerCase();
                if (linkType.indexOf('chat') >= 0 || sourceUrl.indexOf('chat.google.com') >= 0) {
                  sourceType = 'TASKS_CHAT';
                  sourceLabel = 'Chat → Tasks（' + (gt.links[0].description || targetListName || '對話交辦') + '）';
                } else if (linkType.indexOf('email') >= 0 || sourceUrl.indexOf('mail.google.com') >= 0) {
                  sourceType = 'TASKS_GMAIL';
                  sourceLabel = 'Gmail → Tasks（' + (gt.links[0].description || targetListName || '信件待辦') + '）';
                }
              }

              existingSourceIds[srcId] = true;
              newlyFetched.push({
                id: generateId_('ADH'),
                title: gt.title.trim(),
                done: false,
                doneAt: '',
                note: gt.notes ? String(gt.notes).slice(0, 200) : '',
                source: sourceType,
                sourceId: srcId,
                sourceMeta: sourceLabel,
                sourceUrl: sourceUrl,
                promotedToId: '',
                promotedToLabel: ''
              });
            });
          }
        } catch (taskErr) {
          Logger.log('Tasks 同步發生錯誤：' + taskErr.message);
        }
      }
    }

    // ------------------------------------------------------------------------
    // 管道二：Gmail 指定標籤直抓（使用內建 GmailApp，免 GCP）
    // ------------------------------------------------------------------------
    if (cfg.啟用Gmail標籤同步 && cfg.Gmail同步標籤) {
      try {
        const label = GmailApp.getUserLabelByName(cfg.Gmail同步標籤.trim());
        if (label) {
          const threads = label.getThreads(0, 25);
          threads.forEach(function (thread) {
            const firstMsg = thread.getMessages()[0];
            if (!firstMsg) return;
            const srcId = 'GMAIL:' + thread.getId();
            if (existingSourceIds[srcId]) return;

            const subject = (thread.getFirstMessageSubject() || '（無主旨信件）').trim();
            const sender = firstMsg.getFrom().replace(/<.*?>/g, '').trim();
            const permalink = thread.getPermalink();

            existingSourceIds[srcId] = true;
            newlyFetched.push({
              id: generateId_('ADH'),
              title: subject,
              done: false,
              doneAt: '',
              note: '',
              source: 'GMAIL_LABEL',
              sourceId: srcId,
              sourceMeta: 'Gmail 標籤：' + cfg.Gmail同步標籤 + '｜寄件者：' + sender,
              sourceUrl: permalink,
              promotedToId: '',
              promotedToLabel: ''
            });
          });
        }
      } catch (gmailErr) {
        Logger.log('Gmail 標籤同步發生錯誤：' + gmailErr.message);
      }
    }

    // 寫入「臨時待辦表」（歸戶至同步擁有者當日）
    if (newlyFetched.length > 0 && ownerEmail) {
      const key = todayStr + '_' + ownerEmail;
      if (!adhocData.todayAdhocItems[key]) adhocData.todayAdhocItems[key] = [];
      adhocData.todayAdhocItems[key] = newlyFetched.concat(adhocData.todayAdhocItems[key]);
      writeAdhocAndFocus_(adhocData.todayFocusTaskIds, adhocData.todayAdhocItems);
      appendAuditLog_('系統自動同步', '外部同步', 'TASKS/GMAIL', '拉取臨時代辦', '自動匯入 ' + newlyFetched.length + ' 筆新待辦（已套用 Source_ID 去重）');
    }

    return {
      ok: true,
      items: newlyFetched,
      addedCount: newlyFetched.length,
      syncedAt: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm')
    };
  });
}

/**
 * 雙向回寫：當使用者在儀表板勾選來自 Google Tasks 的臨時事項完成時，同步更新 Google Tasks 狀態
 * @param {string} sourceId 格式為 "GTASK:{taskListId}:{taskId}"
 * @param {boolean} isDone
 * @return {Object}
 */
function completeExternalTask(sourceId, isDone) {
  try {
    const caller = getCallerContext_();
    const cfg = readConfigObject_();
    const ownerEmail = String(cfg.同步擁有者 || '').trim().toLowerCase();
    if (caller.role !== 'ADMIN' || !ownerEmail || caller.email !== ownerEmail) {
      throw new Error('權限不足：僅同步擁有者管理員可回寫 Google Tasks。');
    }
    if (!sourceId || sourceId.indexOf('GTASK:') !== 0) {
      return { ok: true, skipped: true };
    }
    if (typeof Tasks === 'undefined') {
      return { ok: false, message: '尚未啟用 Tasks 進階服務' };
    }
    const parts = sourceId.split(':');
    if (parts.length < 3) return { ok: false, message: '無效的 Task Source_ID' };
    const taskListId = parts[1];
    const taskId = parts[2];
    const configuredListId = findOrGetDefaultTaskListId_((cfg.Tasks清單名稱 || '').trim());
    const imported = readAdhocAndFocus_().todayAdhocItems;
    const isImportedForOwner = Object.keys(imported).some(function (key) {
      return splitDayUserKey_(key).email === ownerEmail &&
        (imported[key] || []).some(function (item) { return item.sourceId === sourceId; });
    });
    if (!configuredListId || taskListId !== configuredListId || !isImportedForOwner) {
      throw new Error('指定的 Google Task 不屬於目前同步的擁有者或清單。');
    }

    const patchBody = isDone
      ? { status: 'completed' }
      : { status: 'needsAction', completed: null };

    Tasks.Tasks.patch(patchBody, taskListId, taskId);
    return { ok: true };
  } catch (err) {
    Logger.log('回寫 Google Tasks 失敗：' + err.message);
    return { ok: false, message: err.message };
  }
}

/**
 * 依清單名稱尋找對應 Google Tasks 清單 ID；找不到或留空則回傳預設主清單
 * @param {string} targetName
 * @return {string|null}
 */
function findOrGetDefaultTaskListId_(targetName) {
  const listsResp = Tasks.Tasklists.list({ maxResults: 50 });
  const lists = (listsResp && listsResp.items) ? listsResp.items : [];
  if (lists.length === 0) return null;
  if (targetName) {
    const matched = lists.find(function (l) { return (l.title || '').trim() === targetName; });
    if (matched) return matched.id;
  }
  return lists[0].id;
}

/* ============================================================================
 * 5. 例行工作「前 N 天自動生成」定時排程引擎
 * ============================================================================ */

/**
 * 【每日定時觸發器函式】掃描例行規則表，凡進入「週期開始前 N 天」尚未生成卡片者自動生單
 */
function runDailyRoutineGenerator() {
  return withScriptLock_(function () {
    const ownerEmail = Session.getEffectiveUser().getEmail() || 'SYSTEM';
    return runDailyRoutineGeneratorInternal_(ownerEmail);
  });
}

/**
 * 內部實作：需於 ScriptLock 內呼叫
 * @param {string} actorEmail
 * @return {Array<Object>}
 */
function runDailyRoutineGeneratorInternal_(actorEmail) {
  const rules = readRoutineRules_();
  const projects = readProjects_();
  const tasks = readTasks_();
  const config = readConfigObject_();

  const today = stripTime_(new Date());
  const todayStr = formatDate_(today);
  const nowStr = formatDateTime_(new Date());
  const createdProjects = [];
  let hasChanged = false;

  rules.forEach(function (rule) {
    if (!rule.啟用 || !rule.例行週期 || rule.例行週期 === '無' || !rule.基準開始日) return;

    const leadDays = Math.max(0, toNumberOr_(rule.提前生成天數, 5));
    const duration = Math.max(0, toNumberOr_(rule.作業天數, 0));
    const horizonEnd = addDaysStr_(todayStr, leadDays);
    const maxSteps = rule.例行週期 === '每日' ? 90 : 36;

    for (let step = 0; step < maxSteps; step++) {
      const occStart = addCycleStep_(rule.基準開始日, rule.例行週期, step);
      const occEnd = addDaysStr_(occStart, duration);
      if (occStart > horizonEnd) break;
      if (occEnd < todayStr) continue;

      // 檢查該規則在該週期是否已生單（以 來源規則ID + 週期鍵 去重）
      const exists = projects.some(function (p) {
        return p.來源規則ID === rule.規則ID && p.週期鍵 === occStart;
      });
      if (exists) continue;

      const suffix = buildPeriodSuffix_(occStart, occEnd, rule.例行週期);
      const newId = generateId_('RTN');
      const note = '依例行規則「' + rule.規則名稱 + '」（週期前 ' + leadDays + ' 天自動生成）建立本期排程。';

      const newProj = {
        項目ID: newId,
        項目名稱: rule.規則名稱 + '（' + suffix + '）',
        項目類型: '例行工作',
        例行週期: rule.例行週期,
        分類標籤: rule.分類標籤 || '',
        狀態: '待執行',
        優先級: rule.優先級 || '中',
        負責窗口: rule.負責窗口,
        協作成員: rule.協作成員 || [],
        現在待辦人員: rule.現在待辦人員 || '',
        預計開始日: occStart,
        預計完成日: occEnd,
        實際完成日: '',
        進度計算模式: '自動',
        完成進度: 0,
        階段進度說明: note,
        進度歷程: [{
          時間: nowStr,
          記錄者: '系統自動生成',
          狀態: '待執行',
          待辦人員: rule.現在待辦人員 || '',
          內容: note
        }],
        來源規則ID: rule.規則ID,
        週期鍵: occStart,
        日曆事件ID: '',
        版本號: 1,
        最後更新時間: nowStr,
        最後更新者: actorEmail
      };

      if (config.啟用日曆同步 && config.目標日曆ID) {
        newProj.日曆事件ID = syncProjectToCalendar_(newProj, config);
      }

      projects.unshift(newProj);
      createdProjects.push(newProj);

      // 同步展開子任務範本
      (rule.子任務範本 || []).forEach(function (tpl, idx) {
        const tStart = addDaysStr_(occStart, Number(tpl.開始偏移天) || 0);
        const tEndRaw = addDaysStr_(tStart, Math.max(0, Number(tpl.持續天數) || 1));
        tasks.push({
          子任務ID: generateId_('TSK'),
          項目ID: newId,
          子任務名稱: tpl.子任務名稱,
          狀態: '待辦',
          指派人員: tpl.指派人員 || [rule.負責窗口],
          現在待辦人員: tpl.現在待辦人員 || rule.現在待辦人員 || '',
          開始日: tStart,
          截止日: tEndRaw > occEnd ? occEnd : tEndRaw,
          權重: Number(tpl.權重) || 1,
          排序: idx + 1,
          現況說明: '由例行規則自動展開',
          版本號: 1
        });
      });

      appendAuditLog_('系統自動生成', '例行工作', newId, '到期前自動生單', '由規則 ' + rule.規則ID + ' 生成「' + newProj.項目名稱 + '」');
      hasChanged = true;
    }
  });

  if (hasChanged) {
    writeProjects_(projects);
    writeTasks_(tasks);
  }
  return createdProjects;
}

/* ============================================================================
 * 6. MailApp 動態排程定期通知引擎（最小權限・分眾個人化 HTML 信件）
 * ============================================================================ */

/**
 * 【定期觸發器函式】依系統設定判斷今日是否應寄發，並使用 MailApp 寄送個人化摘要信
 * 內容包含：1. 今日待辦與到期警示  2. 進行中專案進度摘要  3. 管理人員附加全團隊總覽
 */
function sendScheduledDigest() {
  const cfg = readConfigObject_();
  if (!cfg.啟用通知) return;

  const today = stripTime_(new Date());
  const todayStr = formatDate_(today);
  const dow = today.getDay(); // 0=日, 6=六

  // 1. 每日模式：若勾選僅工作日寄送，週末直接跳過
  if (cfg.通知頻率 === 'DAILY' && cfg.僅工作日寄送 && (dow === 0 || dow === 6)) {
    return;
  }

  // 2. 雙週模式：確認距離上次寄信日是否已滿 13 天（配合每週觸發器精準達成雙週一次）
  if (cfg.通知頻率 === 'BIWEEKLY' && cfg.上次寄信日期) {
    const lastDate = parseDate_(cfg.上次寄信日期);
    if (lastDate) {
      const diffDays = Math.round((today - lastDate) / 86400000);
      if (diffDays < 13) return;
    }
  }

  // 3. 每月「月底最後一日」模式：判斷明天是否為 1 號
  if (cfg.通知頻率 === 'MONTHLY' && String(cfg.通知星期或日期) === 'LAST') {
    const tomorrow = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 1);
    if (tomorrow.getDate() !== 1) return;
  }

  const users = readUsers_().filter(function (u) { return u.啟用 !== false && u.接收通知; });
  if (users.length === 0) return;

  const projects = readProjects_();
  const tasks = readTasks_();
  const rules = readRoutineRules_();
  const alertDays = toNumberOr_(cfg.到期警示天數, 7);
  const webAppUrl = ScriptApp.getService().getUrl() || '';

  const teamActiveCount = projects.filter(function (p) { return p.狀態 === '執行中'; }).length;
  const teamFollowCount = projects.filter(function (p) { return p.狀態 === '移轉追蹤中'; }).length;
  const teamOverdueTasks = tasks.filter(function (t) {
    return t.狀態 !== '已完成' && getDaysDiff_(t.截止日, today) < 0;
  });

  let sentCount = 0;

  users.forEach(function (user) {
    if (!user.電子郵件) return;

    // 篩選該員「今日執行中、已逾期或警示天數內到期」之未完成子任務
    const myPending = tasks.filter(function (t) {
      const assigned = (t.指派人員 || []).indexOf(user.電子郵件) >= 0;
      const isHolder = (t.現在待辦人員 || '').indexOf(user.姓名) >= 0;
      return (assigned || isHolder) && t.狀態 !== '已完成';
    });

    const urgentTasks = myPending.filter(function (t) {
      const diff = getDaysDiff_(t.截止日, today);
      const inToday = t.開始日 && t.截止日 && todayStr >= t.開始日 && todayStr <= t.截止日;
      return inToday || diff <= alertDays;
    });

    // 篩選該員參與且進行中／移轉追蹤中的專案與例行工作
    const myActiveProjects = projects.filter(function (p) {
      if (p.狀態 !== '執行中' && p.狀態 !== '移轉追蹤中') return false;
      return isUserInProjectServer_(p, user.電子郵件, user.姓名, tasks);
    });

    // 篩選未來 10 天內即將自動生單之例行工作預告
    const upcomingRoutines = getProjectedRoutinesForUserServer_(rules, projects, user.電子郵件, user.姓名, todayStr, 10);

    const htmlBody = buildDigestEmailHtml_(
      user, todayStr, urgentTasks, myActiveProjects, projects,
      { activeCount: teamActiveCount, followCount: teamFollowCount, overdueCount: teamOverdueTasks.length },
      webAppUrl, today, upcomingRoutines
    );

    try {
      MailApp.sendEmail({
        to: user.電子郵件,
        subject: '【專案協作儀表板】' + todayStr + ' 今日待辦與進行中專案進度摘要',
        htmlBody: htmlBody
      });
      sentCount++;
    } catch (mailErr) {
      Logger.log('寄信給 ' + user.電子郵件 + ' 失敗：' + mailErr.message);
    }
  });

  // 記錄本次寄信日（供雙週排程比對，加鎖避免與設定頁併發衝突）
  withScriptLock_(function () {
    const latestCfg = readConfigObject_();
    latestCfg.上次寄信日期 = todayStr;
    writeConfigObject_(latestCfg);
  });
  appendAuditLog_('MailApp 排程', '系統通知', 'MAIL_DIGEST', '定期派送摘要信', '成功寄出 ' + sentCount + ' 封進度摘要通知信');
}

/**
 * 計算指定成員於未來 N 天內「尚未生成」的預排例行工作（供通知信預告區塊使用）
 */
function getProjectedRoutinesForUserServer_(rules, projects, userEmail, userName, todayStr, horizonDays) {
  const endStr = addDaysStr_(todayStr, horizonDays || 10);
  const results = [];
  (rules || []).forEach(function (rule) {
    if (!rule.啟用 || !rule.例行週期 || rule.例行週期 === '無' || !rule.基準開始日) return;
    if (!isUserInRuleServer_(rule, userEmail, userName)) return;
    const duration = Math.max(0, toNumberOr_(rule.作業天數, 0));
    const leadDays = Math.max(0, toNumberOr_(rule.提前生成天數, 5));
    const maxSteps = rule.例行週期 === '每日' ? 90 : 36;
    for (let step = 0; step < maxSteps; step++) {
      const occStart = addCycleStep_(rule.基準開始日, rule.例行週期, step);
      const occEnd = addDaysStr_(occStart, duration);
      if (occStart > endStr) break;
      if (occEnd < todayStr) continue;
      const exists = (projects || []).some(function (p) {
        return p.來源規則ID === rule.規則ID && p.週期鍵 === occStart;
      });
      if (exists) continue;
      const suffix = buildPeriodSuffix_(occStart, occEnd, rule.例行週期);
      results.push({
        項目名稱: rule.規則名稱 + '（' + suffix + '）',
        預計開始日: occStart,
        預計完成日: occEnd,
        預計自動生成日: addDaysStr_(occStart, -leadDays)
      });
    }
  });
  return results;
}

/**
 * 供系統管理員（ADMIN）從前端或編輯器手動觸發「立即測試寄送」給自己（含 60 秒節流保護）
 */
function sendTestDigestToMe() {
  const caller = getCallerContext_();
  if (caller.role !== 'ADMIN') {
    throw new Error('權限不足：僅系統管理員（ADMIN）可寄送測試通知信。');
  }
  const cache = CacheService.getScriptCache();
  const rateKey = 'TEST_MAIL_COOLDOWN_' + caller.email;
  if (cache.get(rateKey)) {
    throw new Error('請勿短時間重複寄送測試信，請稍候 1 分鐘再試。');
  }
  cache.put(rateKey, '1', 60);
  const today = stripTime_(new Date());
  const todayStr = formatDate_(today);
  const projects = readProjects_();
  const tasks = readTasks_();
  const rules = readRoutineRules_();
  const cfg = readConfigObject_();
  const alertDays = toNumberOr_(cfg.到期警示天數, 7);

  const urgentTasks = tasks.filter(function (t) {
    if (t.狀態 === '已完成') return false;
    const assigned = (t.指派人員 || []).indexOf(caller.email) >= 0 || (t.現在待辦人員 || '').indexOf(caller.name) >= 0;
    if (!assigned) return false;
    const diff = getDaysDiff_(t.截止日, today);
    const inToday = t.開始日 && t.截止日 && todayStr >= t.開始日 && todayStr <= t.截止日;
    return inToday || diff <= alertDays;
  });

  const myActiveProjects = projects.filter(function (p) {
    return (p.狀態 === '執行中' || p.狀態 === '移轉追蹤中') &&
      isUserInProjectServer_(p, caller.email, caller.name, tasks);
  });

  const upcomingRoutines = getProjectedRoutinesForUserServer_(rules, projects, caller.email, caller.name, todayStr, 10);

  const htmlBody = buildDigestEmailHtml_(
    { 姓名: caller.name, 角色: caller.role },
    todayStr, urgentTasks, myActiveProjects, projects,
    {
      activeCount: projects.filter(function (p) { return p.狀態 === '執行中'; }).length,
      followCount: projects.filter(function (p) { return p.狀態 === '移轉追蹤中'; }).length,
      overdueCount: tasks.filter(function (t) { return t.狀態 !== '已完成' && getDaysDiff_(t.截止日, today) < 0; }).length
    },
    ScriptApp.getService().getUrl() || '',
    today,
    upcomingRoutines
  );

  MailApp.sendEmail({
    to: caller.email,
    subject: '【測試預覽】' + todayStr + ' 專案協作儀表板進度摘要',
    htmlBody: htmlBody
  });
  return { ok: true, sentTo: caller.email };
}

/**
 * 組裝高質感 HTML 進度通知信版面
 */
function buildDigestEmailHtml_(user, todayStr, urgentTasks, myActiveProjects, allProjects, teamStats, webAppUrl, today, upcomingRoutines) {
  const projNameMap = {};
  allProjects.forEach(function (p) { projNameMap[p.項目ID] = p.項目名稱; });

  const taskRows = urgentTasks.map(function (t) {
    const diff = getDaysDiff_(t.截止日, today);
    const badge = diff < 0
      ? '<span style="color:#dc2626;font-weight:700;">已逾期 ' + Math.abs(diff) + ' 天</span>'
      : (diff === 0 ? '<span style="color:#ea580c;font-weight:700;">今日截止</span>' : '剩 ' + diff + ' 天');
    return '<tr>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;"><strong>' + escapeHtml_(t.子任務名稱) + '</strong>' +
      '<div style="font-size:11px;color:#64748b;margin-top:2px;">所屬：' + escapeHtml_(projNameMap[t.項目ID] || '') + '｜現況：' + escapeHtml_(t.現況說明 || '無') + '</div></td>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;color:#6d28d9;font-weight:600;font-size:12px;">' + escapeHtml_(t.現在待辦人員 || '未指定') + '</td>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;white-space:nowrap;font-size:12px;">' + escapeHtml_(t.截止日 || '') + '<br>' + badge + '</td>' +
      '</tr>';
  }).join('');

  const projectRows = myActiveProjects.map(function (p) {
    const pct = Math.max(0, Math.min(100, Number(p.完成進度) || 0));
    const barColor = p.項目類型 === '例行工作' ? '#14b8a6' : '#7c3aed';
    return '<tr>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;"><strong>[' + escapeHtml_(p.項目類型) + '] ' + escapeHtml_(p.項目名稱) + '</strong>' +
      '<div style="font-size:11px;color:#475569;margin-top:2px;">階段進度：' + escapeHtml_(p.階段進度說明 || '尚無說明') + '</div></td>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;white-space:nowrap;font-weight:700;color:#4f46e5;">' + pct + '%（' + escapeHtml_(p.狀態) + '）' +
      '<div style="width:90px;height:6px;background:#e2e8f0;border-radius:99px;overflow:hidden;margin-top:4px;"><div style="width:' + pct + '%;height:100%;background:' + barColor + ';"></div></div></td>' +
      '<td style="padding:8px;border-bottom:1px solid #e2e8f0;font-size:12px;">待辦：' + escapeHtml_(p.現在待辦人員 || '無') + '<br><span style="color:#64748b;">迄 ' + escapeHtml_(p.預計完成日 || '') + '</span></td>' +
      '</tr>';
  }).join('');

  const routineList = Array.isArray(upcomingRoutines) ? upcomingRoutines : [];
  const routineBlock = routineList.length > 0
    ? '<div style="margin-top:16px;padding:12px;border-radius:10px;background:#f0fdfa;border:1px dashed #5eead4;font-size:12px;color:#0f766e;">' +
      '<strong>🔁 三、近期即將自動生成之例行工作預告：</strong>' +
      '<ul style="margin:6px 0 0 18px;padding:0;">' +
      routineList.map(function (pr) {
        return '<li>' + escapeHtml_(pr.項目名稱) + '（排程 ' + escapeHtml_(pr.預計開始日) + ' ～ ' + escapeHtml_(pr.預計完成日) + '，將於 ' + escapeHtml_(pr.預計自動生成日) + ' 自動生單）</li>';
      }).join('') +
      '</ul></div>'
    : '';

  const managerBlock = user.角色 !== 'MEMBER'
    ? '<div style="margin-top:16px;padding:12px;border-radius:10px;background:#eef2ff;font-size:12px;color:#3730a3;">' +
      '<strong>🧭 管理人員全團隊健康度總覽：</strong>執行中 ' + teamStats.activeCount + ' 件｜移轉追蹤中 ' + teamStats.followCount + ' 件｜已逾期子任務 ' + teamStats.overdueCount + ' 項。</div>'
    : '';

  const btnBlock = webAppUrl
    ? '<div style="margin-top:18px;text-align:center;"><a href="' + webAppUrl + '" style="display:inline-block;padding:10px 22px;background:#6366f1;color:#fff;text-decoration:none;border-radius:10px;font-weight:700;font-size:13px;">開啟團隊專案協作儀表板</a></div>'
    : '';

  return '<div style="max-width:680px;margin:0 auto;font-family:\'Noto Sans TC\',Arial,sans-serif;border:1px solid #e2e8f0;border-radius:14px;overflow:hidden;">' +
    '<div style="background:linear-gradient(135deg,#8b5cf6,#3b82f6);color:#fff;padding:18px 22px;">' +
    '<div style="font-size:11px;opacity:0.9;">團隊專案與例行工作協作系統・定期進度摘要</div>' +
    '<div style="font-size:18px;font-weight:700;margin-top:4px;">' + escapeHtml_(user.姓名) + ' 您好，這是您 ' + todayStr + ' 的待辦與進度總覽</div>' +
    '</div>' +
    '<div style="padding:20px 22px;color:#1e293b;font-size:13px;">' +
    '<h3 style="font-size:14px;margin:0 0 8px;">📅 一、今日待辦與近期到期警示（' + urgentTasks.length + ' 項）</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:12px;margin-bottom:18px;">' +
    '<thead><tr style="background:#f8fafc;text-align:left;"><th style="padding:8px;border-bottom:1px solid #cbd5e1;">子任務與現況</th><th style="padding:8px;border-bottom:1px solid #cbd5e1;">現在待辦</th><th style="padding:8px;border-bottom:1px solid #cbd5e1;">截止警示</th></tr></thead>' +
    '<tbody>' + (taskRows || '<tr><td colspan="3" style="padding:10px;text-align:center;color:#64748b;">今日無急迫或逾期之待辦子任務！</td></tr>') + '</tbody></table>' +
    '<h3 style="font-size:14px;color:#4f46e5;margin:0 0 8px;">🚀 二、目前進行中與移轉追蹤中專案摘要（' + myActiveProjects.length + ' 件）</h3>' +
    '<table style="width:100%;border-collapse:collapse;font-size:12px;">' +
    '<thead><tr style="background:#f8fafc;text-align:left;"><th style="padding:8px;border-bottom:1px solid #cbd5e1;">項目與最新階段說明</th><th style="padding:8px;border-bottom:1px solid #cbd5e1;">進度</th><th style="padding:8px;border-bottom:1px solid #cbd5e1;">待辦與截止</th></tr></thead>' +
    '<tbody>' + (projectRows || '<tr><td colspan="3" style="padding:10px;text-align:center;color:#64748b;">目前無進行中項目</td></tr>') + '</tbody></table>' +
    routineBlock + managerBlock + btnBlock +
    '</div></div>';
}

/* ============================================================================
 * 7. 動態觸發器管理（MailApp 排程 / 例行自動生單 / Tasks+Gmail 同步）
 * ============================================================================ */

function deleteTriggersByHandler_(handlerName) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === handlerName) {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function rebuildMailDigestTrigger_(cfg) {
  deleteTriggersByHandler_('sendScheduledDigest');
  if (!cfg.啟用通知) return;

  const hour = Math.max(0, Math.min(23, Number(cfg.寄送小時) || 9));
  const builder = ScriptApp.newTrigger('sendScheduledDigest').timeBased().atHour(hour);

  if (cfg.通知頻率 === 'DAILY') {
    builder.everyDays(1).create();
  } else if (cfg.通知頻率 === 'WEEKLY' || cfg.通知頻率 === 'BIWEEKLY') {
    const weekdayMap = {
      SUNDAY: ScriptApp.WeekDay.SUNDAY,
      MONDAY: ScriptApp.WeekDay.MONDAY,
      TUESDAY: ScriptApp.WeekDay.TUESDAY,
      WEDNESDAY: ScriptApp.WeekDay.WEDNESDAY,
      THURSDAY: ScriptApp.WeekDay.THURSDAY,
      FRIDAY: ScriptApp.WeekDay.FRIDAY,
      SATURDAY: ScriptApp.WeekDay.SATURDAY
    };
    const wd = weekdayMap[cfg.通知星期或日期] || ScriptApp.WeekDay.MONDAY;
    builder.everyWeeks(1).onWeekDay(wd).create();
  } else if (cfg.通知頻率 === 'MONTHLY') {
    if (String(cfg.通知星期或日期) === 'LAST') {
      // 月底最後一日採每日檢核搭配 sendScheduledDigest 內判斷明天是否為 1 號
      builder.everyDays(1).create();
    } else {
      const dom = Math.max(1, Math.min(28, Number(cfg.通知星期或日期) || 1));
      builder.onMonthDay(dom).create();
    }
  }
}

function rebuildInboxSyncTrigger_(cfg) {
  deleteTriggersByHandler_('syncExternalTodos');
  deleteTriggersByHandler_('syncExternalTodosTrigger_');
  if (!cfg.啟用Tasks同步 && !cfg.啟用Gmail標籤同步) return;
  const mins = [5, 10, 15, 30].indexOf(Number(cfg.外部同步頻率分鐘)) >= 0
    ? Number(cfg.外部同步頻率分鐘)
    : 10;
  ScriptApp.newTrigger('syncExternalTodosTrigger_').timeBased().everyMinutes(mins).create();
}

function rebuildRoutineGeneratorTrigger_() {
  deleteTriggersByHandler_('runDailyRoutineGenerator');
  ScriptApp.newTrigger('runDailyRoutineGenerator').timeBased().everyDays(1).atHour(1).create();
}

/* ============================================================================
 * 8. 預留 Google Calendar 單向同步掛鉤（使用隱藏欄位 日曆事件ID）
 * ============================================================================ */

/**
 * 若管理員於系統設定啟用日曆同步，將專案或例行工作寫入／更新至指定共用 Google 日曆
 * @param {Object} project
 * @param {Object} config
 * @return {string} 日曆事件ID
 */
function syncProjectToCalendar_(project, config) {
  try {
    if (!config.啟用日曆同步 || !config.目標日曆ID) return project.日曆事件ID || '';
    if (config.日曆同步範圍 === 'PROJECTS_ONLY' && project.項目類型 !== '專案') {
      return project.日曆事件ID || '';
    }

    const cal = CalendarApp.getCalendarById(config.目標日曆ID);
    if (!cal) return project.日曆事件ID || '';

    const startDate = parseDate_(project.預計開始日);
    const endDate = parseDate_(project.預計完成日 || project.預計開始日);
    if (!startDate || !endDate) return project.日曆事件ID || '';

    // Google Calendar 全天事件結束日為 exclusive，故 +1 天
    const exclusiveEnd = new Date(endDate.getFullYear(), endDate.getMonth(), endDate.getDate() + 1);
    const title = '[' + project.項目類型 + '｜' + project.狀態 + '] ' + project.項目名稱;
    const desc = '項目ID：' + project.項目ID +
      '\n完成進度：' + (project.完成進度 || 0) + '%' +
      '\n現在待辦：' + (project.現在待辦人員 || '未指定') +
      '\n階段進度說明：' + (project.階段進度說明 || '');

    let event = null;
    if (project.日曆事件ID) {
      event = cal.getEventById(project.日曆事件ID);
    }

    if (event) {
      event.setTitle(title);
      event.setDescription(desc);
      if (config.日曆同步範圍 === 'DEADLINES_ONLY') {
        event.setAllDayDate(endDate);
      } else {
        event.setAllDayDates(startDate, exclusiveEnd);
      }
      return event.getId();
    } else {
      const created = config.日曆同步範圍 === 'DEADLINES_ONLY'
        ? cal.createAllDayEvent(title, endDate, { description: desc })
        : cal.createAllDayEvent(title, startDate, exclusiveEnd, { description: desc });
      return created.getId();
    }
  } catch (err) {
    Logger.log('日曆同步掛鉤異常（不中斷主存檔）：' + err.message);
    return project.日曆事件ID || '';
  }
}

function deleteCalendarEventSafe_(calendarId, eventId) {
  try {
    const cal = CalendarApp.getCalendarById(calendarId);
    if (!cal) return;
    const ev = cal.getEventById(eventId);
    if (ev) ev.deleteEvent();
  } catch (err) {
    Logger.log('刪除日曆事件略過：' + err.message);
  }
}

/* ============================================================================
 * 9. RBAC 身分驗證與 LockService 併發保護核心
 * ============================================================================ */

function withScriptLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('系統忙碌中（多位成員同時存檔），請稍候 2 秒再試。');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function getCallerContext_() {
  // Web App 以擁有者身分執行時，不可用 EffectiveUser 代替訪客身分。
  const activeEmail = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!activeEmail) {
    throw new Error('無法辨識登入帳號，請以已授權的團隊 Google 帳號重新開啟。');
  }
  const users = readUsers_();
  const found = users.find(function (u) {
    return (u.電子郵件 || '').toLowerCase() === activeEmail;
  });

  if (found) {
    if (found.啟用 === false) {
      throw new Error('您的協作帳號已被停用，請聯繫系統管理員。');
    }
    return { email: found.電子郵件, name: found.姓名, role: found.角色 || 'MEMBER' };
  }

  if (users.length === 0) {
    throw new Error('系統尚未初始化，請由管理員先執行 setupDatabase()。');
  }

  throw new Error('此 Google 帳號未列於團隊成員名單，請聯繫系統管理員。');
}

function isUserInProjectServer_(project, email, name, allTasks) {
  const lowEmail = (email || '').toLowerCase();
  if ((project.負責窗口 || '').toLowerCase() === lowEmail) return true;
  if ((project.協作成員 || []).some(function (e) { return e.toLowerCase() === lowEmail; })) return true;
  if (name && (project.現在待辦人員 || '').indexOf(name) >= 0) return true;
  return (allTasks || []).some(function (t) {
    if (t.項目ID !== project.項目ID) return false;
    const inAssignees = (t.指派人員 || []).some(function (e) { return e.toLowerCase() === lowEmail; });
    const inHolder = name && (t.現在待辦人員 || '').indexOf(name) >= 0;
    return inAssignees || inHolder;
  });
}

function assertCanEditProject_(caller, project, allTasks) {
  if (caller.role === 'ADMIN' || caller.role === 'MANAGER') return;
  if (!isUserInProjectServer_(project, caller.email, caller.name, allTasks)) {
    throw new Error('權限不足：一般成員（MEMBER）僅可編輯自己負責或參與協作的項目。');
  }
}

/* ============================================================================
 * 10. Google Sheets 資料表讀寫層（批次讀寫，最大化效能）
 * ============================================================================ */

function getSpreadsheet_() {
  return SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateSheet_(sheetName) {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    const headers = SCHEMAS[sheetName];
    if (headers) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

function readSheetObjects_(sheetName) {
  const sheet = getOrCreateSheet_(sheetName);
  const lastRow = sheet.getLastRow();
  const headers = SCHEMAS[sheetName];
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values
    .filter(function (row) { return row.some(function (cell) { return cell !== '' && cell !== null; }); })
    .map(function (row) {
      const obj = {};
      headers.forEach(function (h, i) {
        obj[h] = row[i] instanceof Date ? formatSheetDateValue_(h, row[i]) : row[i];
      });
      return obj;
    });
}

function overwriteSheetRows_(sheetName, rows2D) {
  const sheet = getOrCreateSheet_(sheetName);
  const headers = SCHEMAS[sheetName];
  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, headers.length).clearContent();
  }
  if (rows2D.length > 0) {
    sheet.getRange(2, 1, rows2D.length, headers.length).setValues(rows2D);
  }
}

/* ---------- 專案主表 ---------- */
function readProjects_() {
  return readSheetObjects_(SHEETS.PROJECTS).map(function (r) {
    return {
      項目ID: String(r.項目ID || ''),
      項目名稱: String(r.項目名稱 || ''),
      項目類型: String(r.項目類型 || '專案'),
      例行週期: String(r.例行週期 || '無'),
      分類標籤: String(r.分類標籤 || ''),
      狀態: String(r.狀態 || '待執行'),
      優先級: String(r.優先級 || '中'),
      負責窗口: String(r.負責窗口 || ''),
      協作成員: splitCsv_(r.協作成員),
      現在待辦人員: String(r.現在待辦人員 || ''),
      預計開始日: String(r.預計開始日 || ''),
      預計完成日: String(r.預計完成日 || ''),
      實際完成日: String(r.實際完成日 || ''),
      進度計算模式: String(r.進度計算模式 || '自動'),
      完成進度: Number(r.完成進度) || 0,
      階段進度說明: String(r.階段進度說明 || ''),
      進度歷程: parseJsonSafe_(r.進度歷程JSON, []),
      來源規則ID: String(r.來源規則ID || ''),
      週期鍵: String(r.週期鍵 || ''),
      日曆事件ID: String(r.日曆事件ID || ''),
      版本號: Number(r.版本號) || 1,
      最後更新時間: String(r.最後更新時間 || ''),
      最後更新者: String(r.最後更新者 || '')
    };
  });
}

function writeProjects_(list) {
  const rows = list.map(function (p) {
    return [
      p.項目ID || '', p.項目名稱 || '', p.項目類型 || '專案', p.例行週期 || '無', p.分類標籤 || '',
      p.狀態 || '待執行', p.優先級 || '中', p.負責窗口 || '', joinCsv_(p.協作成員), p.現在待辦人員 || '',
      p.預計開始日 || '', p.預計完成日 || '', p.實際完成日 || '', p.進度計算模式 || '自動', Number(p.完成進度) || 0,
      p.階段進度說明 || '', JSON.stringify(p.進度歷程 || []), p.來源規則ID || '', p.週期鍵 || '', p.日曆事件ID || '',
      Number(p.版本號) || 1, p.最後更新時間 || '', p.最後更新者 || ''
    ];
  });
  overwriteSheetRows_(SHEETS.PROJECTS, rows);
}

/* ---------- 子任務表 ---------- */
function readTasks_() {
  return readSheetObjects_(SHEETS.TASKS).map(function (r) {
    return {
      子任務ID: String(r.子任務ID || ''),
      項目ID: String(r.項目ID || ''),
      子任務名稱: String(r.子任務名稱 || ''),
      狀態: String(r.狀態 || '待辦'),
      指派人員: splitCsv_(r.指派人員),
      現在待辦人員: String(r.現在待辦人員 || ''),
      開始日: String(r.開始日 || ''),
      截止日: String(r.截止日 || ''),
      權重: Number(r.權重) || 1,
      排序: Number(r.排序) || 1,
      現況說明: String(r.現況說明 || ''),
      版本號: Number(r.版本號) || 1
    };
  });
}

function writeTasks_(list) {
  const rows = list.map(function (t) {
    return [
      t.子任務ID || '', t.項目ID || '', t.子任務名稱 || '', t.狀態 || '待辦', joinCsv_(t.指派人員),
      t.現在待辦人員 || '', t.開始日 || '', t.截止日 || '', Number(t.權重) || 1, Number(t.排序) || 1,
      t.現況說明 || '', Number(t.版本號) || 1
    ];
  });
  overwriteSheetRows_(SHEETS.TASKS, rows);
}

/* ---------- 例行規則表 ---------- */
function readRoutineRules_() {
  return readSheetObjects_(SHEETS.ROUTINES).map(function (r) {
    return {
      規則ID: String(r.規則ID || ''),
      規則名稱: String(r.規則名稱 || ''),
      例行週期: String(r.例行週期 || '每月'),
      基準開始日: String(r.基準開始日 || ''),
      作業天數: toNumberOr_(r.作業天數, 3),
      提前生成天數: toNumberOr_(r.提前生成天數, 5),
      分類標籤: String(r.分類標籤 || ''),
      優先級: String(r.優先級 || '中'),
      負責窗口: String(r.負責窗口 || ''),
      協作成員: splitCsv_(r.協作成員),
      現在待辦人員: String(r.現在待辦人員 || ''),
      啟用: toBool_(r.啟用, true),
      子任務範本: parseJsonSafe_(r.子任務範本JSON, [])
    };
  });
}

function writeRoutineRules_(list) {
  const rows = list.map(function (r) {
    return [
      r.規則ID || generateId_('RUL'), r.規則名稱 || '', r.例行週期 || '每月', r.基準開始日 || '',
      toNumberOr_(r.作業天數, 3), toNumberOr_(r.提前生成天數, 5), r.分類標籤 || '', r.優先級 || '中',
      r.負責窗口 || '', joinCsv_(r.協作成員), r.現在待辦人員 || '', r.啟用 !== false,
      JSON.stringify(r.子任務範本 || [])
    ];
  });
  overwriteSheetRows_(SHEETS.ROUTINES, rows);
}

/* ---------- 人員權限表 ---------- */
function readUsers_() {
  return readSheetObjects_(SHEETS.USERS).map(function (r) {
    return {
      電子郵件: String(r.電子郵件 || '').trim().toLowerCase(),
      姓名: String(r.姓名 || ''),
      頭像色碼: String(r.頭像色碼 || '#7c3aed'),
      角色: String(r.角色 || 'MEMBER'),
      啟用: toBool_(r.啟用, true),
      接收通知: toBool_(r.接收通知, true),
      職稱: String(r.職稱 || '')
    };
  });
}

function writeUsers_(list) {
  const rows = list.map(function (u) {
    return [
      String(u.電子郵件 || '').trim().toLowerCase(),
      u.姓名 || '',
      u.頭像色碼 || '#7c3aed',
      u.角色 || 'MEMBER',
      u.啟用 !== false,
      !!u.接收通知,
      u.職稱 || ''
    ];
  });
  overwriteSheetRows_(SHEETS.USERS, rows);
}

/* ---------- 系統設定表 ---------- */
function readConfigObject_() {
  const cfg = Object.assign({}, DEFAULT_CONFIG);
  const rows = readSheetObjects_(SHEETS.CONFIG);
  rows.forEach(function (r) {
    const k = String(r.設定鍵 || '').trim();
    if (!k) return;
    const raw = r.設定值;
    if (k === '標籤分類清單') {
      cfg[k] = splitCsv_(raw);
    } else if (typeof DEFAULT_CONFIG[k] === 'boolean') {
      cfg[k] = toBool_(raw, DEFAULT_CONFIG[k]);
    } else if (typeof DEFAULT_CONFIG[k] === 'number') {
      cfg[k] = toNumberOr_(raw, DEFAULT_CONFIG[k]);
    } else {
      cfg[k] = String(raw === null || raw === undefined ? '' : raw);
    }
  });
  return cfg;
}

function writeConfigObject_(cfg) {
  const rows = Object.keys(DEFAULT_CONFIG).map(function (k) {
    const val = Array.isArray(cfg[k]) ? joinCsv_(cfg[k]) : (cfg[k] === undefined ? DEFAULT_CONFIG[k] : cfg[k]);
    return [k, val, '系統設定參數'];
  });
  overwriteSheetRows_(SHEETS.CONFIG, rows);
}

/* ---------- 臨時待辦表（今日焦點 + 手記與 Tasks/Gmail 同步項目） ---------- */
function readAdhocAndFocus_() {
  const rows = readSheetObjects_(SHEETS.ADHOC);
  const todayFocusTaskIds = {};
  const todayAdhocItems = {};

  rows.forEach(function (r) {
    const key = String(r.日期 || '') + '_' + String(r.擁有者Email || '').toLowerCase();
    if (r.類型 === 'FOCUS') {
      if (!todayFocusTaskIds[key]) todayFocusTaskIds[key] = [];
      todayFocusTaskIds[key].push(String(r.標題或任務ID || ''));
    } else {
      if (!todayAdhocItems[key]) todayAdhocItems[key] = [];
      todayAdhocItems[key].push({
        id: String(r.紀錄ID || ''),
        title: String(r.標題或任務ID || ''),
        done: toBool_(r.已完成, false),
        doneAt: String(r.完成時間 || ''),
        note: String(r.備註 || ''),
        source: String(r.來源 || 'MANUAL'),
        sourceId: String(r.Source_ID || ''),
        sourceMeta: String(r.來源說明 || ''),
        sourceUrl: String(r.來源連結 || ''),
        promotedToId: String(r.升級目標ID || ''),
        promotedToLabel: String(r.升級標籤 || '')
      });
    }
  });

  return { todayFocusTaskIds: todayFocusTaskIds, todayAdhocItems: todayAdhocItems };
}

function writeAdhocAndFocus_(focusMap, adhocMap) {
  const rows = [];
  Object.keys(focusMap || {}).forEach(function (key) {
    const parts = splitDayUserKey_(key);
    (focusMap[key] || []).forEach(function (taskId) {
      rows.push([generateId_('FOC'), parts.date, parts.email, 'FOCUS', taskId, false, '', '', 'MANUAL', '', '', '', '', '']);
    });
  });
  Object.keys(adhocMap || {}).forEach(function (key) {
    const parts = splitDayUserKey_(key);
    (adhocMap[key] || []).forEach(function (a) {
      rows.push([
        a.id || generateId_('ADH'), parts.date, parts.email, 'ADHOC', a.title || '',
        !!a.done, a.doneAt || '', a.note || '', a.source || 'MANUAL', a.sourceId || '',
        a.sourceMeta || '', a.sourceUrl || '', a.promotedToId || '', a.promotedToLabel || ''
      ]);
    });
  });
  overwriteSheetRows_(SHEETS.ADHOC, rows);
}

/* ---------- 每日成果日誌表（即時活動 + 定稿留存日誌） ---------- */
function readDailyLogsAndActivities_() {
  const rows = readSheetObjects_(SHEETS.DAILY_LOGS);
  const dailyActivities = [];
  const dailyLogs = [];

  rows.forEach(function (r) {
    if (r.紀錄類型 === 'FINAL_LOG') {
      const parsed = parseJsonSafe_(r.明細或總結JSON, { summaryNote: '', items: [] });
      dailyLogs.push({
        id: String(r.紀錄ID || ''),
        date: String(r.日期 || ''),
        userEmail: String(r.擁有者Email || '').toLowerCase(),
        savedAt: String(r.時間 || ''),
        summaryNote: parsed.summaryNote || '',
        tomorrowPlan: String(r.明日預計 || ''),
        items: parsed.items || []
      });
    } else {
      dailyActivities.push({
        id: String(r.紀錄ID || ''),
        date: String(r.日期 || ''),
        time: String(r.時間 || ''),
        userEmail: String(r.擁有者Email || '').toLowerCase(),
        type: String(r.活動分類 || 'PROGRESS_UPDATE'),
        refId: String(r.參照ID || ''),
        projectId: String(r.專案ID || ''),
        title: String(r.標題 || ''),
        detail: String(r.明細或總結JSON || '')
      });
    }
  });

  return { dailyActivities: dailyActivities, dailyLogs: dailyLogs };
}

function writeDailyLogsAndActivities_(activities, logs) {
  const rows = [];
  (activities || []).forEach(function (a) {
    rows.push([
      a.id || generateId_('ACT'), a.date || '', (a.userEmail || '').toLowerCase(), 'ACTIVITY',
      a.time || '', a.type || 'PROGRESS_UPDATE', a.refId || '', a.projectId || '',
      a.title || '', a.detail || '', ''
    ]);
  });
  (logs || []).forEach(function (l) {
    rows.push([
      l.id || ('LOG-' + l.date + '-' + l.userEmail), l.date || '', (l.userEmail || '').toLowerCase(), 'FINAL_LOG',
      l.savedAt || '', 'FINAL', '', '', '定稿工作日誌',
      JSON.stringify({ summaryNote: l.summaryNote || '', items: l.items || [] }),
      l.tomorrowPlan || ''
    ]);
  });
  overwriteSheetRows_(SHEETS.DAILY_LOGS, rows);
}

/* ---------- 異動稽核表 ---------- */
function readAuditLogs_(limit) {
  const all = readSheetObjects_(SHEETS.AUDIT);
  all.reverse(); // 最新紀錄在前
  return limit ? all.slice(0, limit) : all;
}

function appendAuditLog_(actor, targetType, targetId, action, desc) {
  try {
    const sheet = getOrCreateSheet_(SHEETS.AUDIT);
    sheet.appendRow([formatDateTime_(new Date()), actor, targetType, targetId, action, desc]);
  } catch (err) {
    Logger.log('寫入稽核紀錄失敗：' + err.message);
  }
}

/* ============================================================================
 * 11. 通用工具函式（日期計算、字串處理、安全轉型）
 * ============================================================================ */

function generateId_(prefix) {
  return prefix + '-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyMMddHHmmss') +
    '-' + Math.floor(100 + Math.random() * 900);
}

function formatDate_(d) {
  if (!d) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function formatDateTime_(d) {
  if (!d) return '';
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
}

function parseDate_(str) {
  if (!str) return null;
  const parts = String(str).split('-').map(Number);
  if (parts.length !== 3 || parts.some(isNaN)) return null;
  return new Date(parts[0], parts[1] - 1, parts[2]);
}

function stripTime_(d) {
  return new Date(d.getFullYear(), d.getMonth(), d.getDate());
}

function getDaysDiff_(dateStr, baseDate) {
  const target = parseDate_(dateStr);
  if (!target) return 999;
  const base = baseDate ? stripTime_(baseDate) : stripTime_(new Date());
  return Math.round((target - base) / 86400000);
}

function addDaysStr_(dateStr, days) {
  const d = parseDate_(dateStr);
  if (!d) return dateStr;
  return formatDate_(new Date(d.getFullYear(), d.getMonth(), d.getDate() + days));
}

function formatSheetDateValue_(fieldName, d) {
  if (!(d instanceof Date)) return d;
  // Google Sheets 純時間儲存格（如 HH:mm）的年份會落在 1899 年
  if (d.getFullYear() < 1901 || fieldName === '完成時間') {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'HH:mm');
  }
  if (fieldName === '最後更新時間' || fieldName === '時間') {
    return formatDateTime_(d);
  }
  return formatDate_(d);
}

function toNumberOr_(val, fallback) {
  if (val === '' || val === null || val === undefined) return fallback;
  const n = Number(val);
  return isNaN(n) ? fallback : n;
}

function addMonthsClamped_(baseDate, monthsToAdd) {
  const targetYear = baseDate.getFullYear() + Math.floor((baseDate.getMonth() + monthsToAdd) / 12);
  const targetMonth = ((baseDate.getMonth() + monthsToAdd) % 12 + 12) % 12;
  const lastDay = new Date(targetYear, targetMonth + 1, 0).getDate();
  return new Date(targetYear, targetMonth, Math.min(baseDate.getDate(), lastDay));
}

function addCycleStep_(dateStr, cycle, stepIndex) {
  const d = parseDate_(dateStr);
  if (!d || stepIndex === 0) return dateStr;
  let res = new Date(d.getFullYear(), d.getMonth(), d.getDate());
  if (cycle === '每日') res.setDate(res.getDate() + stepIndex);
  else if (cycle === '每週') res.setDate(res.getDate() + stepIndex * 7);
  else if (cycle === '雙週') res.setDate(res.getDate() + stepIndex * 14);
  else if (cycle === '每月') res = addMonthsClamped_(d, stepIndex);
  else if (cycle === '每季') res = addMonthsClamped_(d, stepIndex * 3);
  else if (cycle === '每年') res = addMonthsClamped_(d, stepIndex * 12);
  return formatDate_(res);
}

function buildPeriodSuffix_(startStr, endStr, cycle) {
  const d = parseDate_(endStr || startStr);
  if (!d) return '';
  if (cycle === '每月') return (d.getMonth() + 1) + '月期';
  if (cycle === '每季') return 'Q' + (Math.floor(d.getMonth() / 3) + 1) + '期';
  if (cycle === '每年') return d.getFullYear() + '年期';
  return (d.getMonth() + 1) + '/' + d.getDate() + '期';
}

function splitCsv_(val) {
  if (Array.isArray(val)) return val.filter(Boolean);
  if (!val) return [];
  return String(val).split(',').map(function (s) { return s.trim(); }).filter(Boolean);
}

function joinCsv_(arr) {
  if (!Array.isArray(arr)) return String(arr || '');
  return arr.filter(Boolean).join(',');
}

function toBool_(val, defaultVal) {
  if (val === true || val === 'TRUE' || val === 'true' || val === 1) return true;
  if (val === false || val === 'FALSE' || val === 'false' || val === 0) return false;
  return defaultVal;
}

function parseJsonSafe_(str, fallback) {
  if (!str) return fallback;
  try {
    return JSON.parse(String(str));
  } catch (e) {
    return fallback;
  }
}

function splitDayUserKey_(key) {
  const idx = String(key).indexOf('_');
  if (idx < 0) return { date: key, email: '' };
  return { date: key.slice(0, idx), email: key.slice(idx + 1).toLowerCase() };
}

function escapeHtml_(str) {
  if (str === null || str === undefined) return '';
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}
