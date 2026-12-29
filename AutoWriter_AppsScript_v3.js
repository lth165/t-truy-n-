/**
 * =============================================================================
 * HỆ THỐNG AI TỰ VIẾT TRUYỆN & TỰ ĐẨY LÊN GITHUB PAGES (v3 — CHỐNG LỖI 503)
 * Chạy ngầm 100% trên máy chủ Google Apps Script — Miễn phí, không cần mở máy
 * =============================================================================
 * NÂNG CẤP CHÍNH Ở BẢN v3 (so với v2):
 * 1. Tự động đổi model dự phòng (Fallback Chain) khi gặp HTTP 503 / 429 / 404:
 *    GEMINI_MODEL -> gemini-3.5-flash-lite -> gemini-3.1-flash-lite
 *    -> gemini-3.6-flash -> gemini-3.8-flash.
 * 2. Chờ tăng dần có nhiễu ngẫu nhiên (Exponential Backoff + Jitter) + giới hạn
 *    thời gian an toàn (4,5 phút) để không bị treo quá 6 phút của Apps Script.
 * 3. Lưu mốc từng vòng (Checkpoint): nếu Vòng 0 hoặc Vòng 1 đã chạy xong mà
 *    Vòng 2 gặp 503, lượt chạy sau sẽ nhảy thẳng vào Vòng 2, không chạy lại.
 * 4. Tự động viết lại dòng bị "Lỗi" / "Đang viết" bị kẹt (KHÔNG nhảy cóc chương 2).
 * 5. Tự động hẹn giờ thử lại sau 15 phút (tối đa 3 lần/ngày) nếu cả 4 model đều
 *    quá tải 503 cùng lúc (đặc biệt hữu ích khi chạy ngầm lúc 20:00).
 * 6. Dò trực tiếp từng model trong "Kiểm tra kết nối & dò model sống" để biết
 *    chính xác model nào đang trả HTTP 200 ngay lúc này.
 * 7. Payload chuẩn API Gemini 3.x mới (bỏ temperature/topP đã deprecated).
 * =============================================================================
 */

const SHEET_CONFIG = 'CauHinh';
const SHEET_CHAPTERS = 'DanhSachChuong';
const SHEET_SECRET = 'HoSoBiMat_AI';

// Danh sách model miễn phí dự phòng (đều hỗ trợ Structured JSON / responseSchema)
const DEFAULT_FALLBACK_MODELS = [
  'gemini-3.5-flash-lite',
  'gemini-3.1-flash-lite',
  'gemini-3.6-flash',
  'gemini-3.8-flash'
];

const MAX_RUNTIME_MS = 270000; // 4.5 phút (an toàn trước giới hạn 6 phút của Apps Script)
const MAX_AUTO_RETRIES_PER_DAY = 3;
const RETRY_DELAY_MINUTES = 15;

// Thứ tự cột trong tab DanhSachChuong (1-based)
const COL = {
  SO_CHUONG: 1,  // A: SoChuong
  NHAN_THE: 2,   // B: NhanThe (VD: Chương 1)
  TIEU_DE: 3,    // C: TieuDe
  DAN_Y: 4,      // D: DanYChiTiet
  NOI_DUNG: 5,   // E: NoiDung
  TOM_TAT: 6,    // F: TomTatChuong
  TRANG_THAI: 7, // G: TrangThai (Chờ viết | Đang viết | Đã đăng | Lỗi)
  CAP_NHAT: 8    // H: ThoiGianCapNhat
};

const SECRET_KEYS = {
  BIBLE: 'STORY_BIBLE',
  CHARS: 'NHAN_VAT_VA_DONG_CO',
  CLUES: 'SO_DO_MANH_MOI',
  LAST_BLUEPRINT: 'BAN_THIET_KE_CHUONG_CUOI'
};

/**
 * Tự động thêm menu điều khiển vào thanh công cụ Google Sheets
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('AI Viết Truyện')
    .addItem('Viết & Đăng 1 chương ngay', 'runAutoWriteAndPublish')
    .addItem('Chỉ đồng bộ lại web GitHub', 'menuSyncOnly')
    .addSeparator()
    .addItem('Kiểm tra kết nối & dò model sống', 'testConnections')
    .addItem('Chuẩn bị bộ truyện Hộp mù mới', 'prepareNewBlindBoxBook')
    .addSeparator()
    .addItem('Bật lịch tự chạy 20:00 mỗi ngày', 'installDailyTrigger20h')
    .addItem('Tắt toàn bộ lịch tự chạy', 'removeAllTriggers')
    .addToUi();
}

/**
 * Đọc cấu hình từ tab CauHinh (kèm map số dòng để tự điền tên truyện ở chế độ Hộp mù)
 */
function getConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_CONFIG);
  if (!sheet) throw new Error('Không tìm thấy trang tính "' + SHEET_CONFIG + '".');

  const rows = sheet.getDataRange().getValues();
  const cfg = {};
  const rowMap = {};
  for (let i = 1; i < rows.length; i++) {
    const key = String(rows[i][0] || '').trim();
    const val = String(rows[i][1] || '').trim();
    if (key) {
      cfg[key] = val;
      rowMap[key] = i + 1;
    }
  }

  // Fallback từ Script Properties nếu có
  const props = PropertiesService.getScriptProperties();
  if (isPlaceholder_(cfg.GEMINI_API_KEY)) {
    const pKey = props.getProperty('GEMINI_API_KEY');
    if (pKey) cfg.GEMINI_API_KEY = pKey.trim();
  }
  if (isPlaceholder_(cfg.GITHUB_TOKEN)) {
    const pTok = props.getProperty('GITHUB_TOKEN');
    if (pTok) cfg.GITHUB_TOKEN = pTok.trim();
  }

  cfg.GEMINI_MODEL = cfg.GEMINI_MODEL || 'gemini-3.5-flash-lite';
  cfg.GITHUB_BRANCH = cfg.GITHUB_BRANCH || 'main';
  cfg.GITHUB_FILE_PATH = cfg.GITHUB_FILE_PATH || 'auto_books.json';
  cfg.BOOK_ID = (cfg.BOOK_ID || 'truyen-tu-dong-01').toLowerCase().replace(/[^a-z0-9-_]/g, '-');
  cfg.DO_DAI_CHUONG = cfg.DO_DAI_CHUONG || '2000-2500';
  cfg.SO_CHUONG_TOM_TAT_GAN_NHAT = parseInt(cfg.SO_CHUONG_TOM_TAT_GAN_NHAT, 10) || 5;

  // Cấu hình Chế độ Hộp mù
  cfg.CHE_DO_HOP_MU = isEnabled_(cfg.CHE_DO_HOP_MU, true);
  cfg.TU_DONG_TAO_DONG_MOI = isEnabled_(cfg.TU_DONG_TAO_DONG_MOI, true);
  cfg.GUI_TOM_TAT_QUA_EMAIL = isEnabled_(cfg.GUI_TOM_TAT_QUA_EMAIL, false);
  cfg.TONG_SO_CHUONG_DU_KIEN = Math.max(3, parseInt(cfg.TONG_SO_CHUONG_DU_KIEN, 10) || 20);
  cfg.KHAU_VI_GOC = cfg.KHAU_VI_GOC || 'Chậm nhiệt, nhân vật trưởng thành lý trí, có chiều sâu nghề nghiệp, tương tác tự nhiên có duyên, ít cẩu huyết, kết HE.';

  cfg._rowMap = rowMap;
  return cfg;
}

function buildModelChain_(cfg) {
  const customModels = String(cfg.GEMINI_MODEL || '')
    .split(',')
    .map(function(s) { return s.trim(); })
    .filter(Boolean);
  const raw = customModels.concat(DEFAULT_FALLBACK_MODELS);
  const seen = {};
  const chain = [];
  for (let i = 0; i < raw.length; i++) {
    const m = raw[i];
    if (!seen[m]) {
      seen[m] = true;
      chain.push(m);
    }
  }
  return chain;
}

function setConfigValue_(cfg, key, value) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_CONFIG);
  if (!sheet) return;
  const rowIdx = cfg._rowMap && cfg._rowMap[key];
  if (rowIdx) {
    sheet.getRange(rowIdx, 2).setValue(value);
    cfg[key] = String(value);
  }
}

function isEnabled_(val, defaultVal) {
  const s = String(val || '').trim().toLowerCase();
  if (!s) return defaultVal;
  return ['bật', 'bat', 'true', 'yes', 'có', 'co', 'on', '1'].indexOf(s) !== -1;
}

function isPlaceholder_(val) {
  const s = String(val || '').trim();
  return !s
    || (s.startsWith('(') && s.endsWith(')'))
    || s.indexOf('[Hộp mù') === 0
    || /^chương\s+\d+\s*:\s*\(.*\)$/i.test(s);
}

function nowVnString_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm');
}

function todayVnKey_() {
  return Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
}

function safeAlert_(title, msg) {
  try {
    SpreadsheetApp.getUi().alert(title, msg, SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {
    Logger.log(title + ': ' + msg);
  }
}

function updateProgressNote_(chapSheet, targetRowIdx, msg) {
  if (!chapSheet || targetRowIdx <= 0) return;
  try {
    chapSheet.getRange(targetRowIdx, COL.CAP_NHAT).setValue(String(msg).slice(0, 220));
    SpreadsheetApp.flush();
  } catch (e) {}
}

/* =============================================================================
 * QUẢN LÝ HỒ SƠ BÍ MẬT & CHECKPOINT (TAB HoSoBiMat_AI)
 * ============================================================================= */
function ensureSecretSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_SECRET);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SECRET);
    sheet.getRange(1, 1, 5, 3).setValues([
      ['KhoaDuLieu', 'NoiDungBiMat_KhongXemTruoc', 'CapNhatLuc'],
      [SECRET_KEYS.BIBLE, '', ''],
      [SECRET_KEYS.CHARS, '', ''],
      [SECRET_KEYS.CLUES, '', ''],
      [SECRET_KEYS.LAST_BLUEPRINT, '', '']
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readSecrets_() {
  const sheet = ensureSecretSheet_();
  const rows = sheet.getDataRange().getValues();
  const data = {};
  for (let i = 1; i < rows.length; i++) {
    const k = String(rows[i][0] || '').trim();
    if (k) data[k] = String(rows[i][1] || '').trim();
  }
  return data;
}

function writeSecret_(key, value) {
  const sheet = ensureSecretSheet_();
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === key) {
      sheet.getRange(i + 1, 2).setValue(String(value || ''));
      sheet.getRange(i + 1, 3).setValue(nowVnString_());
      return;
    }
  }
  sheet.appendRow([key, String(value || ''), nowVnString_()]);
}

function loadSavedBlueprintForChapter_(secrets, bookId, chapNum) {
  const raw = secrets[SECRET_KEYS.LAST_BLUEPRINT];
  if (!raw || raw.charAt(0) !== '{') return null;
  try {
    const obj = JSON.parse(raw);
    if (obj && obj.bookId === bookId && Number(obj.chapterNum) === Number(chapNum) && obj.blueprint) {
      return obj;
    }
  } catch (e) {}
  return null;
}

/* =============================================================================
 * QUẢN LÝ TỰ ĐỘNG THỬ LẠI KHI TẤT CẢ MODEL ĐỀU BẬN 503
 * ============================================================================= */
function clearRetryTriggers_() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'runRetryWriteAndPublish') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function resetDailyRetryCounter_() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('RETRY_DATE');
  props.deleteProperty('RETRY_COUNT');
  clearRetryTriggers_();
}

function scheduleRetryIfEligible_() {
  const props = PropertiesService.getScriptProperties();
  const today = todayVnKey_();
  const savedDate = props.getProperty('RETRY_DATE');
  let count = (savedDate === today) ? (parseInt(props.getProperty('RETRY_COUNT'), 10) || 0) : 0;

  if (count >= MAX_AUTO_RETRIES_PER_DAY) {
    return { scheduled: false, count: count };
  }

  count += 1;
  props.setProperty('RETRY_DATE', today);
  props.setProperty('RETRY_COUNT', String(count));

  clearRetryTriggers_();
  ScriptApp.newTrigger('runRetryWriteAndPublish')
    .timeBased()
    .after(RETRY_DELAY_MINUTES * 60 * 1000)
    .create();

  return { scheduled: true, count: count, minutes: RETRY_DELAY_MINUTES };
}

function runRetryWriteAndPublish() {
  clearRetryTriggers_();
  runAutoWriteAndPublish();
}

/* =============================================================================
 * HÀM CHÍNH: TÌM/TẠO CHƯƠNG -> (VÒNG 0/1 BIÊN KỊCH) -> VÒNG 2 VIẾT -> ĐẨY GITHUB
 * ============================================================================= */
function runAutoWriteAndPublish() {
  const startMs = Date.now();
  const deadlineMs = startMs + MAX_RUNTIME_MS;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log('Đang có tiến trình khác chạy, bỏ qua lượt này.');
    return;
  }

  let cfg = null;
  let targetRowIdx = -1;
  let chapSheet = null;

  try {
    cfg = getConfig_();
    validateCoreConfig_(cfg);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    chapSheet = ss.getSheetByName(SHEET_CHAPTERS);
    if (!chapSheet) throw new Error('Không tìm thấy trang tính "' + SHEET_CHAPTERS + '".');

    const data = chapSheet.getDataRange().getValues();
    let targetRow = null;
    const recentCompleted = [];
    let maxSoChuong = 0;

    for (let i = 1; i < data.length; i++) {
      const so = Number(data[i][COL.SO_CHUONG - 1]) || 0;
      if (so > maxSoChuong) maxSoChuong = so;

      const status = String(data[i][COL.TRANG_THAI - 1] || '').trim().toLowerCase();
      if (status === 'đã đăng') {
        recentCompleted.push({
          soChuong: so || (recentCompleted.length + 1),
          nhanThe: String(data[i][COL.NHAN_THE - 1] || '').trim(),
          tieuDe: String(data[i][COL.TIEU_DE - 1] || '').trim(),
          noiDung: String(data[i][COL.NOI_DUNG - 1] || '').trim(),
          tomTat: String(data[i][COL.TOM_TAT - 1] || '').trim()
        });
      } else if (
        targetRow === null &&
        (status === 'chờ viết' || status === 'lỗi' || status === 'đang viết')
      ) {
        // Tự ưu tiên viết lại dòng đầu tiên chưa "Đã đăng" (tránh lỗi nhảy cóc sang chương 2)
        targetRowIdx = i + 1;
        targetRow = {
          soChuong: so || (recentCompleted.length + 1),
          nhanThe: String(data[i][COL.NHAN_THE - 1] || ('Chương ' + (so || (recentCompleted.length + 1)))).trim(),
          tieuDe: String(data[i][COL.TIEU_DE - 1] || '').trim(),
          danY: String(data[i][COL.DAN_Y - 1] || '').trim()
        };
      }
    }

    // Tự động thêm dòng mới nếu bật Hộp mù + Tự tạo dòng mới và chưa đủ tổng số chương
    if (!targetRow && cfg.CHE_DO_HOP_MU && cfg.TU_DONG_TAO_DONG_MOI) {
      const nextNum = Math.max(maxSoChuong, recentCompleted.length) + 1;
      if (nextNum <= cfg.TONG_SO_CHUONG_DU_KIEN) {
        const nextTab = 'Chương ' + nextNum;
        chapSheet.appendRow([nextNum, nextTab, '', '', '', '', 'Chờ viết', '']);
        SpreadsheetApp.flush();
        targetRowIdx = chapSheet.getLastRow();
        targetRow = {
          soChuong: nextNum,
          nhanThe: nextTab,
          tieuDe: '',
          danY: ''
        };
      }
    }

    if (!targetRow) {
      resetDailyRetryCounter_();
      Logger.log('Không còn dòng nào cần viết (đã hết Chờ viết hoặc đã đủ tổng số chương).');
      safeAlert_('Hoàn tất', 'Không còn chương nào ở trạng thái "Chờ viết" (hoặc bộ truyện đã hoàn thành đủ số chương dự kiến).');
      return;
    }

    const hasManualOutline = !isPlaceholder_(targetRow.danY);
    const useBlindBoxForChapter = cfg.CHE_DO_HOP_MU && !hasManualOutline;

    if (!hasManualOutline && !cfg.CHE_DO_HOP_MU) {
      throw new Error('Dòng ' + targetRowIdx + ' chưa có dàn ý ở cột DanYChiTiet (và CHE_DO_HOP_MU đang Tắt).');
    }

    // Đánh dấu trạng thái Đang viết
    chapSheet.getRange(targetRowIdx, COL.TRANG_THAI).setValue('Đang viết');
    updateProgressNote_(chapSheet, targetRowIdx, 'Đang khởi động... ' + nowVnString_());

    const progressCb = function(label) {
      updateProgressNote_(chapSheet, targetRowIdx, label);
    };

    // =========================================================================
    // VÒNG 0 (HỘP MÙ): KHỞI TẠO KINH THÁNH TRUYỆN NẾU CHƯA CÓ
    // =========================================================================
    let secrets = readSecrets_();
    if (cfg.CHE_DO_HOP_MU && !secrets[SECRET_KEYS.BIBLE]) {
      secrets = initializeBlindBoxStoryBible_(cfg, deadlineMs, progressCb);
    }

    // =========================================================================
    // VÒNG 1 (AI BIÊN KỊCH): THIẾT KẾ DÀN Ý SÂU (DÙNG CHECKPOINT NẾU ĐÃ LƯU)
    // =========================================================================
    let chapterBlueprint = '';
    let suggestedTitle = targetRow.tieuDe;

    if (cfg.CHE_DO_HOP_MU) {
      const savedBp = !hasManualOutline
        ? loadSavedBlueprintForChapter_(secrets, cfg.BOOK_ID, targetRow.soChuong)
        : null;

      if (savedBp) {
        chapterBlueprint = savedBp.blueprint;
        if (isPlaceholder_(suggestedTitle) && savedBp.chapterTitle) {
          suggestedTitle = savedBp.chapterTitle;
        }
        updateProgressNote_(chapSheet, targetRowIdx, 'Dùng lại dàn ý Vòng 1 đã lưu... ' + nowVnString_());
      } else {
        const stage1 = runStage1Showrunner_(cfg, targetRow, recentCompleted, secrets, hasManualOutline, deadlineMs, progressCb);
        chapterBlueprint = stage1.blueprint;
        if (isPlaceholder_(suggestedTitle) && stage1.chapterTitle) {
          suggestedTitle = stage1.chapterTitle;
        }
        const checkpointObj = {
          bookId: cfg.BOOK_ID,
          chapterNum: targetRow.soChuong,
          chapterTitle: suggestedTitle,
          blueprint: chapterBlueprint,
          updatedClueTracker: stage1.updatedClueTracker || ''
        };
        writeSecret_(SECRET_KEYS.LAST_BLUEPRINT, JSON.stringify(checkpointObj));
        if (stage1.updatedClueTracker) {
          writeSecret_(SECRET_KEYS.CLUES, stage1.updatedClueTracker);
          secrets[SECRET_KEYS.CLUES] = stage1.updatedClueTracker;
        }
      }
    } else {
      chapterBlueprint = targetRow.danY;
    }

    // =========================================================================
    // VÒNG 2 (AI NHÀ VĂN): VIẾT CHƯƠNG HOÀN CHỈNH + TÓM TẮT BỘ NHỚ
    // =========================================================================
    const writerPrompt = buildStage2WriterPrompt_(cfg, targetRow, suggestedTitle, chapterBlueprint, recentCompleted, secrets);
    const aiResult = callGeminiJson_(cfg, writerPrompt, {
      type: 'OBJECT',
      properties: {
        title: { type: 'STRING', description: 'Tiêu đề đầy đủ của chương truyện' },
        content: { type: 'STRING', description: 'Toàn bộ nội dung văn bản chương truyện, tách đoạn bằng \\n\\n' },
        summary: { type: 'STRING', description: 'Tóm tắt 4-6 câu chi tiết sự kiện, manh mối vừa gieo và trạng thái tình cảm cuối chương' }
      },
      required: ['title', 'content', 'summary']
    }, {
      maxOutputTokens: 16384,
      deadlineMs: deadlineMs,
      stageLabel: 'Vòng 2 (Viết chương)',
      onProgress: progressCb
    });

    const usedModel = aiResult._usedModel || cfg.GEMINI_MODEL;
    const finalContent = String(aiResult.content || '').trim();
    const finalSummary = String(aiResult.summary || '').trim();
    let finalTitle = suggestedTitle;
    if (isPlaceholder_(finalTitle) && aiResult.title) {
      finalTitle = String(aiResult.title).trim();
    }
    if (!finalTitle) finalTitle = targetRow.nhanThe;

    if (!finalContent || finalContent.length < 300) {
      throw new Error('Nội dung Gemini trả về quá ngắn hoặc bị trống.');
    }

    // Tự động chuyển trạng thái bộ truyện sang "Hoàn" nếu đây là chương cuối dự kiến
    if (cfg.CHE_DO_HOP_MU && targetRow.soChuong >= cfg.TONG_SO_CHUONG_DU_KIEN) {
      setConfigValue_(cfg, 'TRANG_THAI_TRUYEN', 'Hoàn');
    }

    // Ghi kết quả vào Sheet (ẩn dàn ý chi tiết ở cột D nếu là Hộp mù để tránh spoil)
    if (useBlindBoxForChapter) {
      chapSheet.getRange(targetRowIdx, COL.DAN_Y).setValue('[Hộp mù - Tự thiết kế bởi AI Biên kịch]');
    }
    chapSheet.getRange(targetRowIdx, COL.TIEU_DE).setValue(finalTitle);
    chapSheet.getRange(targetRowIdx, COL.NOI_DUNG).setValue(finalContent);
    chapSheet.getRange(targetRowIdx, COL.TOM_TAT).setValue(finalSummary);
    chapSheet.getRange(targetRowIdx, COL.TRANG_THAI).setValue('Đã đăng');
    chapSheet.getRange(targetRowIdx, COL.CAP_NHAT).setValue(nowVnString_() + ' (' + usedModel + ')');
    SpreadsheetApp.flush();

    // Đẩy dữ liệu JSON lên GitHub Pages
    const pubInfo = syncPublishedChaptersToGitHub(true);

    // Thành công -> xóa bộ đếm retry tự động
    resetDailyRetryCounter_();

    // Gửi Gmail thông báo (tôn trọng cài đặt chống spoil GUI_TOM_TAT_QUA_EMAIL)
    const emailLines = [
      'Hệ thống AI Viết Truyện vừa hoàn thành và đẩy chương mới lên web thành công!',
      '',
      '• Bộ truyện: ' + pubInfo.title,
      '• Chương mới: ' + finalTitle,
      '• Chế độ: ' + (useBlindBoxForChapter ? 'Hộp mù (2 vòng AI — không spoil)' : 'Theo dàn ý thủ công'),
      '• Model thực tế: ' + usedModel,
      '• Độ dài: ~' + countWords_(finalContent) + ' chữ',
      '• Tổng số chương đã lên web: ' + pubInfo.chapterCount + ' / ' + cfg.TONG_SO_CHUONG_DU_KIEN,
      '• Thời gian: ' + nowVnString_()
    ];
    if (cfg.GUI_TOM_TAT_QUA_EMAIL) {
      emailLines.push('', 'Tóm tắt diễn biến chương:', finalSummary);
    } else {
      emailLines.push('', '(Đã ẩn tóm tắt theo chế độ Hộp mù để bạn đọc bất ngờ hơn.)');
    }
    emailLines.push(
      '',
      'Mở web Tủ Truyện: https://' + cfg.GITHUB_OWNER + '.github.io/' + cfg.GITHUB_REPO + '/',
      '(Chờ khoảng 1 phút rồi bấm nút ↻ trên kệ sách để kéo chương mới về máy.)'
    );

    sendNotificationEmail_(
      cfg,
      'Có chương mới: ' + finalTitle + ' — ' + pubInfo.title,
      emailLines.join('\n')
    );

    safeAlert_(
      'Đăng chương thành công!',
      'Đã viết và đẩy "' + finalTitle + '" (~' + countWords_(finalContent) + ' chữ) lên GitHub.\n'
      + 'Model dùng: ' + usedModel + '\n'
      + 'Chế độ: ' + (useBlindBoxForChapter ? 'Hộp mù 2 vòng AI' : 'Theo dàn ý') + '\n'
      + 'Chờ khoảng 1 phút rồi mở web Tủ Truyện bấm ↻ để đọc!'
    );

  } catch (err) {
    Logger.log('LỖI runAutoWriteAndPublish: ' + err.message);
    const isTemp = !!err.isTemporary;
    let retryMsg = '';

    if (isTemp) {
      const retryInfo = scheduleRetryIfEligible_();
      if (retryInfo.scheduled) {
        retryMsg = ' Đã tự hẹn thử lại lần ' + retryInfo.count + '/' + MAX_AUTO_RETRIES_PER_DAY
          + ' sau ' + retryInfo.minutes + ' phút.';
      } else {
        retryMsg = ' Đã hết ' + MAX_AUTO_RETRIES_PER_DAY + ' lần tự thử lại trong ngày.';
      }
    }

    if (chapSheet && targetRowIdx > 0) {
      // Nếu lỗi tạm thời (503/429), giữ trạng thái "Chờ viết" để lượt retry tự chạy tiếp đúng chương này
      chapSheet.getRange(targetRowIdx, COL.TRANG_THAI).setValue(isTemp ? 'Chờ viết' : 'Lỗi');
      chapSheet.getRange(targetRowIdx, COL.CAP_NHAT).setValue(
        (isTemp ? 'Tạm bận (' : 'Lỗi (') + nowVnString_() + '): ' + err.message.slice(0, 150) + retryMsg
      );
      SpreadsheetApp.flush();
    }

    if (cfg) {
      sendNotificationEmail_(
        cfg,
        isTemp ? 'Tạm hoãn viết chương (Gemini quá tải 503)' : 'Lỗi hệ thống AI Viết Truyện',
        'Lượt chạy lúc ' + nowVnString_() + ' gặp lỗi:\n\n' + err.message + retryMsg + '\n\n'
        + 'Ghi chú: Toàn bộ vòng đã chạy xong (nếu có) đã được lưu tạm ở tab HoSoBiMat_AI nên lượt sau sẽ chạy tiếp từ đúng chỗ dở.'
      );
    }

    safeAlert_(isTemp ? 'Gemini đang quá tải tạm thời' : 'Có lỗi xảy ra', err.message + (retryMsg ? ('\n\n' + retryMsg) : ''));
  } finally {
    lock.releaseLock();
  }
}

/* =============================================================================
 * VÒNG 0: AI BIÊN KỊCH TRƯỞNG TỰ DỰNG KINH THÁNH TRUYỆN HỘP MÙ
 * ============================================================================= */
function initializeBlindBoxStoryBible_(cfg, deadlineMs, onProgress) {
  const existingHints = [];
  if (!isPlaceholder_(cfg.TEN_TRUYEN)) existingHints.push('- Tên truyện người đọc đã chọn: ' + cfg.TEN_TRUYEN);
  if (!isPlaceholder_(cfg.CAP_DOI)) existingHints.push('- Cặp đôi gợi ý: ' + cfg.CAP_DOI);
  if (!isPlaceholder_(cfg.HO_SO_NHAN_VAT)) existingHints.push('- Nhân vật người đọc đã ghi: ' + cfg.HO_SO_NHAN_VAT);
  if (!isPlaceholder_(cfg.COT_TRUYEN_TONG)) existingHints.push('- Ý tưởng cốt truyện người đọc đã ghi: ' + cfg.COT_TRUYEN_TONG);

  const prompt = [
    'Bạn là Tổng Biên kịch tiểu thuyết xuất sắc chuyên sáng tác truyện dài tiếng Việt có chiều sâu tâm lý, cấu trúc cài cắm nhiều tầng (foreshadowing) và plot twist hợp lý.',
    'Người đọc muốn trải nghiệm CHẾ ĐỘ HỘP MÙ — tức là họ CHỈ đưa khẩu vị tổng quát, còn bạn phải tự sáng tạo một câu chuyện hoàn toàn bất ngờ, cuốn hút, nhiều lớp bí mật và tuyệt đối KHÔNG sáo rỗng.',
    '',
    '=== KHẨU VỊ GỐC CỦA NGƯỜI ĐỌC ===',
    '- Gu truyện: ' + cfg.KHAU_VI_GOC,
    '- Phong cách văn chương mong muốn: ' + cfg.PHONG_CACH_VIET,
    '- Tổng số chương dự kiến: ' + cfg.TONG_SO_CHUONG_DU_KIEN + ' chương (kết thúc trọn vẹn HE).',
    existingHints.length ? ('\n=== THÔNG TIN NGƯỜI ĐỌC ĐÃ GỢI Ý SẴN (HÃY TÔN TRỌNG VÀ PHÁT TRIỂN SÂU HƠN) ===\n' + existingHints.join('\n')) : '',
    '',
    '=== YÊU CẦU THIẾT KẾ ===',
    '1. Tránh hoàn toàn mô-típ tổng tài bá đạo sáo rỗng, nữ phụ trà xanh vô não hay hiểu lầm trẻ con. Bám sát bối cảnh nghề nghiệp trong khẩu vị gốc với chi tiết cực kỳ chân thực.',
    '2. Thiết kế ít nhất 3 bí mật/nút thắt chôn sâu (liên quan quá khứ, nghề nghiệp hoặc mối liên hệ không ngờ giữa hai người) chỉ hé lộ dần ở các mốc chương 30%, 60% và 85%.',
    '3. Tạo thêm 3-4 nhân vật phụ có cá tính, đời sống và động cơ riêng (không phải công cụ đẩy tình cảm một chiều).',
    '4. Phần "publicSynopsis" (mô tả hiển thị trên kệ sách) chỉ dài 2-3 câu thật cuốn hút và TUYỆT ĐỐI KHÔNG SPOIL các nút thắt bí mật.',
    '5. Trả về đúng JSON theo schema yêu cầu.'
  ].join('\n');

  const res = callGeminiJson_(cfg, prompt, {
    type: 'OBJECT',
    properties: {
      title: { type: 'STRING', description: 'Tên truyện thật hay, tinh tế, ấn tượng' },
      couple: { type: 'STRING', description: 'Tên cặp đôi chính dạng: Nhân vật A × Nhân vật B' },
      tags: { type: 'STRING', description: '4-5 nhãn thể loại ngắn cách nhau bằng dấu phẩy' },
      accentColor: { type: 'STRING', description: 'Mã màu hex tinh tế hợp không khí truyện (VD: #7c9885, #b5655a, #6b8fa3)' },
      publicSynopsis: { type: 'STRING', description: 'Giới thiệu 2-3 câu hiển thị trên kệ sách, KHÔNG spoil twist' },
      storyBible: { type: 'STRING', description: 'Kinh thánh truyện chi tiết: bối cảnh, xung đột lõi, 3-4 bí mật/nút thắt lớn và lộ trình 4 hồi xuyên suốt tổng số chương' },
      charactersAndMotives: { type: 'STRING', description: 'Hồ sơ sâu sắc của 2 nhân vật chính và 3-4 nhân vật phụ: tuổi, nghề, vết thương cũ, thói quen nhỏ, cách xưng hô, động cơ ẩn' },
      initialClueTracker: { type: 'STRING', description: 'Danh sách các manh mối sẽ gieo trong những chương đầu và danh sách bí mật đang giữ kín' }
    },
    required: ['title', 'couple', 'tags', 'accentColor', 'publicSynopsis', 'storyBible', 'charactersAndMotives', 'initialClueTracker']
  }, {
    maxOutputTokens: 8192,
    deadlineMs: deadlineMs,
    stageLabel: 'Vòng 0 (Tạo Kinh thánh truyện)',
    onProgress: onProgress
  });

  // Tự động điền thông tin công khai vào CauHinh nếu đang để trống/mẫu
  if (isPlaceholder_(cfg.TEN_TRUYEN) && res.title) setConfigValue_(cfg, 'TEN_TRUYEN', res.title);
  if (isPlaceholder_(cfg.CAP_DOI) && res.couple) setConfigValue_(cfg, 'CAP_DOI', res.couple);
  if (isPlaceholder_(cfg.MO_TA_NGAN) && res.publicSynopsis) setConfigValue_(cfg, 'MO_TA_NGAN', res.publicSynopsis);
  if (res.tags && (!cfg.THE_LOAI_TAGS || cfg.THE_LOAI_TAGS === 'Chậm nhiệt, Đời thường, Lý trí, HE')) {
    setConfigValue_(cfg, 'THE_LOAI_TAGS', res.tags);
  }
  if (res.accentColor && /^#[0-9a-fA-F]{6}$/.test(res.accentColor)) setConfigValue_(cfg, 'MAU_THE', res.accentColor);
  setConfigValue_(cfg, 'TRANG_THAI_TRUYEN', 'Đang ra');

  // Lưu hồ sơ bí mật sang tab HoSoBiMat_AI
  writeSecret_(SECRET_KEYS.BIBLE, res.storyBible);
  writeSecret_(SECRET_KEYS.CHARS, res.charactersAndMotives);
  writeSecret_(SECRET_KEYS.CLUES, res.initialClueTracker);

  return readSecrets_();
}

/* =============================================================================
 * VÒNG 1: AI BIÊN KỊCH THIẾT KẾ DÀN Ý CHƯƠNG SÂU & BẤT NGỜ
 * ============================================================================= */
function runStage1Showrunner_(cfg, targetRow, recentCompleted, secrets, hasManualOutline, deadlineMs, onProgress) {
  const totalCh = cfg.TONG_SO_CHUONG_DU_KIEN;
  const curNum = targetRow.soChuong;
  const progressPct = Math.round((curNum / totalCh) * 100);

  let pacingNote = 'Giai đoạn mở đầu: dựng bầu không khí sống động, cho nhân vật chạm trán tự nhiên và gieo manh mối ngầm đầu tiên.';
  if (progressPct > 25 && progressPct <= 55) {
    pacingNote = 'Giai đoạn phát triển & kéo co: đẩy sâu tương tác đời thường/công việc, kích hoạt tuyến nhân vật phụ, bắt đầu lộ một góc nhỏ của bí mật nhưng chưa giải mã hết.';
  } else if (progressPct > 55 && progressPct <= 82) {
    pacingNote = 'Giai đoạn cao trào & lật bài: mâu thuẫn chính nổ ra, hé lộ một nút thắt bất ngờ làm thay đổi cách hai nhân vật nhìn nhau, thử thách lòng tin.';
  } else if (progressPct > 82 && curNum < totalCh) {
    pacingNote = 'Giai đoạn tháo nút & bùng nổ cảm xúc: giải quyết dứt điểm mâu thuẫn cốt lõi, hai nhân vật đối diện thật lòng không còn né tránh.';
  } else if (curNum >= totalCh) {
    pacingNote = 'CHƯƠNG KẾT (HE): khép lại gọn gàng toàn bộ các manh mối đã gieo, dư âm sâu lắng, ấm áp và đời thường.';
  }

  const recentSummaries = recentCompleted.length
    ? recentCompleted.slice(-(cfg.SO_CHUONG_TOM_TAT_GAN_NHAT || 5)).map(function(c) {
        return '- ' + (c.tieuDe || c.nhanThe) + ': ' + (c.tomTat || '(không có tóm tắt)');
      }).join('\n')
    : '(Đây là Chương 1, mở màn toàn bộ câu chuyện.)';

  const prompt = [
    'Bạn là Biên kịch Trưởng thiết kế cấu trúc chi tiết cho chương tiếp theo của một bộ tiểu thuyết dài.',
    'Nhiệm vụ của bạn KHÔNG phải viết văn, mà là lên BẢN THIẾT KẾ CẢNH (Scene Blueprint) có chiều sâu tâm lý, thoại sắc nét, chi tiết bất ngờ và không lặp mô-típ.',
    '',
    '=== KINH THÁNH TRUYỆN (BÍ MẬT) ===',
    secrets[SECRET_KEYS.BIBLE] || cfg.COT_TRUYEN_TONG || '',
    '',
    '=== NHÂN VẬT & ĐỘNG CƠ ẨN ===',
    secrets[SECRET_KEYS.CHARS] || cfg.HO_SO_NHAN_VAT || '',
    '',
    '=== SƠ ĐỒ MANH MỐI & TRẠNG THÁI HIỆN TẠI ===',
    secrets[SECRET_KEYS.CLUES] || '(Chưa có manh mối nào được gieo.)',
    '',
    '=== TÓM TẮT CÁC CHƯƠNG GẦN NHẤT ===',
    recentSummaries,
    '',
    '=== THÔNG TIN CHƯƠNG SẮP VIẾT ===',
    '- Vị trí: Chương ' + curNum + ' / ' + totalCh + ' (' + progressPct + '% tiến độ bộ truyện)',
    '- Định hướng nhịp độ: ' + pacingNote,
    hasManualOutline
      ? ('- YÊU CẦU BẮT BUỘC TỪ NGƯỜI ĐỌC CHO CHƯƠNG NÀY: ' + targetRow.danY + '\n(Hãy tôn trọng ý này nhưng bổ sung thêm tầng phụ, subtext, phản ứng tâm lý tinh tế và 1 chi tiết bất ngờ để không bị dễ đoán.)')
      : '- Chế độ Hộp mù hoàn toàn: hãy tự sáng tạo diễn biến chương này sao cho người đọc không đoán trước được bước ngoặt ở cuối chương.',
    '',
    '=== YÊU CẦU BẢN THIẾT KẾ CHƯƠNG ===',
    '1. Chia chương thành 3–4 cảnh (scenes) rõ ràng: Địa điểm cụ thể, thời gian, mục tiêu bề mặt và ẩn ý (subtext) của nhân vật trong từng cảnh.',
    '2. Phải có ít nhất 1 chi tiết đời thường cực kỳ chân thực (đồ vật, thói quen, bối cảnh công việc) và 1 điểm lệch kỳ vọng / nút thắt nhỏ cuối chương (hook) để kéo người đọc muốn đọc tiếp.',
    '3. Cập nhật lại trường "updatedClueTracker" ghi rõ: manh mối nào vừa được gieo ở chương này, bí mật nào đã mở, bí mật nào vẫn còn giấu, và trạng thái mối quan hệ hiện tại.',
    '4. Trả về đúng JSON theo schema.'
  ].join('\n');

  return callGeminiJson_(cfg, prompt, {
    type: 'OBJECT',
    properties: {
      chapterTitle: { type: 'STRING', description: 'Tiêu đề gợi hình, tinh tế dạng: Chương X: ...' },
      blueprint: { type: 'STRING', description: 'Bản thiết kế 3-4 cảnh chi tiết (bối cảnh, xung đột, subtext, chi tiết cài cắm, hook kết chương)' },
      updatedClueTracker: { type: 'STRING', description: 'Bảng theo dõi cập nhật các manh mối đã gieo, bí mật còn ẩn và tiến triển mối quan hệ sau chương này' }
    },
    required: ['chapterTitle', 'blueprint', 'updatedClueTracker']
  }, {
    maxOutputTokens: 8192,
    deadlineMs: deadlineMs,
    stageLabel: 'Vòng 1 (Biên kịch)',
    onProgress: onProgress
  });
}

/* =============================================================================
 * VÒNG 2: AI NHÀ VĂN VIẾT CHƯƠNG HOÀN CHỈNH TỪ BẢN THIẾT KẾ
 * ============================================================================= */
function buildStage2WriterPrompt_(cfg, targetRow, suggestedTitle, chapterBlueprint, recentCompleted, secrets) {
  const maxSummaries = Math.max(1, cfg.SO_CHUONG_TOM_TAT_GAN_NHAT || 5);
  const recentSlice = recentCompleted.slice(-maxSummaries);

  let memoryBlock = 'Đây là chương mở đầu của bộ truyện, chưa có chương trước.';
  if (recentSlice.length > 0) {
    memoryBlock = recentSlice.map(function(ch) {
      return '- ' + (ch.tieuDe || ch.nhanThe) + ': ' + (ch.tomTat || '(chưa có tóm tắt)');
    }).join('\n');

    const prevChap = recentSlice[recentSlice.length - 1];
    if (prevChap && prevChap.noiDung) {
      const prevWords = prevChap.noiDung.trim().split(/\s+/);
      const tailText = prevWords.slice(-300).join(' ');
      memoryBlock += '\n\n[Đoạn kết của chương ngay trước đó — hãy nối mạch tự nhiên, nhất quán thời gian và xưng hô]:\n"' + tailText + '"';
    }
  }

  return [
    'Bạn là một nhà văn tiểu thuyết chuyên nghiệp viết tiếng Việt xuất sắc, văn phong tự nhiên, tinh tế, có nhịp điệu và giàu sức gợi như sách xuất bản.',
    '',
    '=== THÔNG TIN & VĂN PHONG ===',
    '- Tên truyện: ' + (cfg.TEN_TRUYEN || 'Chưa đặt tên'),
    '- Cặp đôi: ' + (cfg.CAP_DOI || ''),
    '- Phong cách bắt buộc: ' + (cfg.PHONG_CACH_VIET || 'Tự nhiên, mượt mà, giàu chi tiết đời thường.'),
    '- Hồ sơ nhân vật (giữ nhất quán tính cách, nghề nghiệp, cách xưng hô): ' + (secrets[SECRET_KEYS.CHARS] || cfg.HO_SO_NHAN_VAT || ''),
    '',
    '=== BỘ NHỚ CÁC CHƯƠNG GẦN NHẤT ===',
    memoryBlock,
    '',
    '=== BẢN THIẾT KẾ CHƯƠNG HIỆN TẠI ===',
    '- Nhãn chương: ' + targetRow.nhanThe,
    '- Tiêu đề chương: ' + (isPlaceholder_(suggestedTitle) ? ('Hãy đặt tiêu đề tinh tế dạng "' + targetRow.nhanThe + ': ..."') : suggestedTitle),
    '- Bản thiết kế các cảnh cần triển khai:\n' + chapterBlueprint,
    '- Độ dài mục tiêu: khoảng ' + cfg.DO_DAI_CHUONG + ' chữ tiếng Việt (viết đủ dày, triển khai sâu từng cảnh, không lướt nhanh như tóm tắt).',
    '',
    '=== KỶ LUẬT VĂN PHONG (CHỐNG VĂN AI SÁO RỖNG) ===',
    '1. SHOW, DON\'T TELL: Không viết kiểu kể lể khô khan ("cô thấy rất cảm động", "anh thực ra rất thích cô"). Hãy thể hiện qua ánh mắt, nhịp ngừng trong hội thoại, hành động nhỏ và chi tiết không gian.',
    '2. Đối thoại sắc sảo, tự nhiên, có ẩn ý — tránh lời thoại giải thích hộ cốt truyện hay triết lý sáo rỗng.',
    '3. Tuyệt đối KHÔNG mở đầu hay kết thúc chương bằng những câu tổng kết triết lý sến sẩm kiểu "Có lẽ số phận đã sắp đặt...", "Một chương mới lại mở ra...". Hãy kết chương bằng một hành động, một câu thoại hoặc một chi tiết đọng lại.',
    '4. Phân đoạn rõ ràng bằng hai lần xuống dòng (\\n\\n). Không lặp lại tiêu đề chương ở dòng đầu của content.',
    '5. Nếu có tin nhắn điện thoại, đặt mỗi tin nhắn trong ngoặc vuông [...] trên một dòng riêng để web hiển thị bong bóng tin nhắn đẹp mắt. Dùng *in nghiêng* chừng mực cho suy nghĩ hoặc nhấn nhẹ.',
    '6. Trả về duy nhất 1 đối tượng JSON hợp lệ theo schema { "title", "content", "summary" }.'
  ].join('\n');
}

/* =============================================================================
 * GỌI GEMINI API VỚI FALLBACK ĐA MODEL + BACKOFF & JITTER CHỐNG LỖI 503
 * ============================================================================= */
function buildGenerationPayload_(prompt, schema, maxOutputTokens) {
  return {
    contents: [
      {
        role: 'user',
        parts: [{ text: prompt }]
      }
    ],
    generationConfig: {
      maxOutputTokens: maxOutputTokens || 16384,
      responseMimeType: 'application/json',
      responseSchema: schema
    }
  };
}

function callGeminiJson_(cfg, prompt, schema, opts) {
  const options = opts || {};
  const maxOutputTokens = options.maxOutputTokens || 16384;
  const deadlineMs = options.deadlineMs || (Date.now() + 240000);
  const stageLabel = options.stageLabel || 'Gọi Gemini';
  const onProgress = options.onProgress || function() {};

  const chain = buildModelChain_(cfg);
  const payloadStr = JSON.stringify(buildGenerationPayload_(prompt, schema, maxOutputTokens));

  const deadModels = {};
  const errors = [];
  let sawTemporaryError = false;

  for (let round = 1; round <= 2; round++) {
    if (round === 2) {
      if (Date.now() > deadlineMs - 25000) break;
      const waitMs = 7000 + Math.floor(Math.random() * 3000);
      onProgress(stageLabel + ': tất cả model tạm bận, chờ ' + Math.round(waitMs / 1000) + 's thử lại vòng 2...');
      Utilities.sleep(waitMs);
    }

    for (let i = 0; i < chain.length; i++) {
      const model = chain[i];
      if (deadModels[model]) continue;
      if (Date.now() > deadlineMs) break;

      onProgress(stageLabel + ' (lượt ' + round + ', ' + model + ')...');

      const url = 'https://generativelanguage.googleapis.com/v1beta/models/'
        + encodeURIComponent(model)
        + ':generateContent';

      let res;
      try {
        res = UrlFetchApp.fetch(url, {
          method: 'post',
          contentType: 'application/json',
          headers: { 'x-goog-api-key': cfg.GEMINI_API_KEY },
          payload: payloadStr,
          muteHttpExceptions: true
        });
      } catch (netErr) {
        sawTemporaryError = true;
        errors.push(model + ' [mạng]: ' + netErr.message.slice(0, 80));
        Utilities.sleep(2500 + Math.floor(Math.random() * 1200));
        continue;
      }

      const code = res.getResponseCode();
      const body = res.getContentText();

      if (code >= 200 && code < 300) {
        const parsed = JSON.parse(body);
        const parts = parsed.candidates
          && parsed.candidates[0]
          && parsed.candidates[0].content
          && parsed.candidates[0].content.parts;

        let text = '';
        if (Array.isArray(parts)) {
          for (let p = parts.length - 1; p >= 0; p--) {
            if (parts[p] && parts[p].text && !parts[p].thought) {
              text = parts[p].text;
              break;
            }
          }
          if (!text && parts[0] && parts[0].text) text = parts[0].text;
        }

        if (!text) {
          errors.push(model + ' [trống]: bị bộ lọc an toàn chặn hoặc rỗng');
          continue;
        }

        const cleanJson = text.replace(/^```json\s*/i, '').replace(/```\s*$/i, '').trim();
        try {
          const obj = JSON.parse(cleanJson);
          if (obj && typeof obj === 'object') {
            obj._usedModel = model;
            return obj;
          }
        } catch (parseErr) {
          errors.push(model + ' [JSON lỗi]: ' + parseErr.message.slice(0, 80));
          continue;
        }
      } else if (code === 401 || code === 403) {
        throw new Error('API Key không hợp lệ hoặc thiếu quyền (HTTP ' + code + '): ' + body.slice(0, 220));
      } else if (code === 404 || code === 400) {
        deadModels[model] = true;
        errors.push(model + ' [HTTP ' + code + ']');
      } else if (code === 429 || code >= 500) {
        sawTemporaryError = true;
        errors.push(model + ' [HTTP ' + code + ']');
        if (i < chain.length - 1 && Date.now() < deadlineMs - 10000) {
          Utilities.sleep(1500 + Math.floor(Math.random() * 1500));
        }
      } else {
        deadModels[model] = true;
        errors.push(model + ' [HTTP ' + code + ']');
      }
    }
  }

  const finalErr = new Error(
    stageLabel + ' thất bại trên cả ' + chain.length + ' model (' + errors.join(' | ') + ').'
  );
  finalErr.isTemporary = sawTemporaryError;
  throw finalErr;
}

/* =============================================================================
 * ĐỒNG BỘ LÊN GITHUB PAGES (auto_books.json)
 * ============================================================================= */
function menuSyncOnly() {
  try {
    const info = syncPublishedChaptersToGitHub(false);
    safeAlert_(
      'Đồng bộ GitHub thành công!',
      'Đã cập nhật "' + info.title + '" (' + info.chapterCount + ' chương) lên tệp ' + info.filePath + '.\n'
      + 'Chờ khoảng 1 phút rồi bấm ↻ trên web Tủ Truyện.'
    );
  } catch (err) {
    safeAlert_('Lỗi đồng bộ GitHub', err.message);
  }
}

function syncPublishedChaptersToGitHub(silent) {
  const cfg = getConfig_();
  validateGitHubConfig_(cfg);

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const chapSheet = ss.getSheetByName(SHEET_CHAPTERS);
  if (!chapSheet) throw new Error('Không tìm thấy tab "' + SHEET_CHAPTERS + '".');

  const rows = chapSheet.getDataRange().getValues();
  const chapters = [];

  for (let i = 1; i < rows.length; i++) {
    const status = String(rows[i][COL.TRANG_THAI - 1] || '').trim().toLowerCase();
    const content = String(rows[i][COL.NOI_DUNG - 1] || '').trim();
    if (status !== 'đã đăng' || !content) continue;

    const soChuong = Number(rows[i][COL.SO_CHUONG - 1]) || (chapters.length + 1);
    const nhanThe = String(rows[i][COL.NHAN_THE - 1] || ('Chương ' + soChuong)).trim();
    const tieuDe = String(rows[i][COL.TIEU_DE - 1] || nhanThe).trim();

    chapters.push({
      sortKey: soChuong,
      tab: nhanThe,
      title: tieuDe,
      html: plainTextToStoryHtml_(content),
      words: countWords_(content)
    });
  }

  if (chapters.length === 0) {
    throw new Error('Chưa có chương nào ở trạng thái "Đã đăng" để đẩy lên GitHub.');
  }

  chapters.sort(function(a, b) { return a.sortKey - b.sortKey; });
  const cleanChapters = chapters.map(function(ch, idx) {
    return {
      id: idx,
      tab: ch.tab,
      title: ch.title,
      html: ch.html,
      words: ch.words
    };
  });

  const tags = String(cfg.THE_LOAI_TAGS || '')
    .split(',')
    .map(function(s) { return s.trim(); })
    .filter(Boolean);

  const todayIso = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd');
  const bookObj = {
    id: cfg.BOOK_ID,
    title: isPlaceholder_(cfg.TEN_TRUYEN) ? cfg.BOOK_ID : cfg.TEN_TRUYEN,
    author: cfg.TAC_GIA || 'Bản viết tự động',
    couple: isPlaceholder_(cfg.CAP_DOI) ? '' : cfg.CAP_DOI,
    status: cfg.TRANG_THAI_TRUYEN || 'Đang ra',
    tags: tags.length ? tags : ['Hộp mù'],
    accent: cfg.MAU_THE || '#8b7ec8',
    synopsis: isPlaceholder_(cfg.MO_TA_NGAN) ? '' : cfg.MO_TA_NGAN,
    updatedAt: todayIso,
    chapterCount: cleanChapters.length,
    lastModified: Date.now(),
    remoteAuto: true,
    chapters: cleanChapters
  };

  const apiUrl = 'https://api.github.com/repos/'
    + encodeURIComponent(cfg.GITHUB_OWNER) + '/'
    + encodeURIComponent(cfg.GITHUB_REPO) + '/contents/'
    + cfg.GITHUB_FILE_PATH;

  const headers = {
    'Authorization': 'Bearer ' + cfg.GITHUB_TOKEN,
    'Accept': 'application/vnd.github+json',
    'X-GitHub-Api-Version': '2022-11-28',
    'User-Agent': 'TuTruyen-AppsScript-AutoWriter-v3'
  };

  let existingSha = null;
  let allBooks = [];

  const getRes = UrlFetchApp.fetch(apiUrl + '?ref=' + encodeURIComponent(cfg.GITHUB_BRANCH), {
    method: 'get',
    headers: headers,
    muteHttpExceptions: true
  });

  const getCode = getRes.getResponseCode();
  if (getCode === 200) {
    const fileData = JSON.parse(getRes.getContentText());
    existingSha = fileData.sha;
    if (fileData.content) {
      try {
        const cleanedB64 = fileData.content.replace(/\s/g, '');
        const decodedText = Utilities.newBlob(Utilities.base64Decode(cleanedB64)).getDataAsString('UTF-8');
        const parsedBooks = JSON.parse(decodedText);
        if (Array.isArray(parsedBooks)) allBooks = parsedBooks;
      } catch (e) {
        Logger.log('Cảnh báo: Không đọc được auto_books.json cũ, sẽ tạo mảng mới: ' + e.message);
      }
    }
  } else if (getCode !== 404) {
    throw new Error('GitHub GET lỗi HTTP ' + getCode + ': ' + getRes.getContentText().slice(0, 250));
  }

  const filtered = allBooks.filter(function(b) { return b && b.id !== bookObj.id; });
  filtered.unshift(bookObj);

  const finalJsonStr = JSON.stringify(filtered, null, 2);
  const encodedContent = Utilities.base64Encode(
    Utilities.newBlob(finalJsonStr, 'application/json; charset=utf-8').getBytes()
  );

  const latestTab = cleanChapters[cleanChapters.length - 1].tab;
  const putPayload = {
    message: 'Auto-publish: ' + bookObj.title + ' (' + latestTab + ')',
    content: encodedContent,
    branch: cfg.GITHUB_BRANCH
  };
  if (existingSha) putPayload.sha = existingSha;

  const putRes = UrlFetchApp.fetch(apiUrl, {
    method: 'put',
    headers: headers,
    contentType: 'application/json',
    payload: JSON.stringify(putPayload),
    muteHttpExceptions: true
  });

  const putCode = putRes.getResponseCode();
  if (putCode < 200 || putCode >= 300) {
    throw new Error('GitHub PUT lỗi HTTP ' + putCode + ': ' + putRes.getContentText().slice(0, 300));
  }

  return {
    title: bookObj.title,
    chapterCount: cleanChapters.length,
    filePath: cfg.GITHUB_FILE_PATH
  };
}

/**
 * Chuẩn bị nhanh một bộ truyện Hộp mù mới hoàn toàn (giữ nguyên bộ cũ trên web GitHub)
 */
function prepareNewBlindBoxBook() {
  const ui = SpreadsheetApp.getUi();
  const confirm = ui.alert(
    'Khởi tạo bộ truyện Hộp mù mới?',
    'Thao tác này sẽ:\n'
    + '1. Tạo mã BOOK_ID mới (bộ truyện cũ vẫn được giữ nguyên trên web GitHub).\n'
    + '2. Đặt lại tên truyện, mô tả, tab HoSoBiMat_AI và xóa các dòng cũ trong DanhSachChuong.\n'
    + '3. Lượt chạy tiếp theo AI Biên kịch sẽ tự sáng tạo một bộ truyện mới hoàn toàn theo KHAU_VI_GOC.\n\n'
    + 'Bạn chắc chắn muốn bắt đầu bộ mới chứ?',
    ui.ButtonSet.YES_NO
  );
  if (confirm !== ui.Button.YES) return;

  const cfg = getConfig_();
  const newId = 'hop-mu-' + Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyyMMdd-HHmm');
  setConfigValue_(cfg, 'BOOK_ID', newId);
  setConfigValue_(cfg, 'TEN_TRUYEN', '(AI Hộp mù tự đặt)');
  setConfigValue_(cfg, 'CAP_DOI', '(AI Hộp mù tự đặt)');
  setConfigValue_(cfg, 'MO_TA_NGAN', '(AI Hộp mù tự viết không spoil)');
  setConfigValue_(cfg, 'HO_SO_NHAN_VAT', '(AI Hộp mù tự thiết kế)');
  setConfigValue_(cfg, 'COT_TRUYEN_TONG', '(AI Hộp mù tự thiết kế)');
  setConfigValue_(cfg, 'TRANG_THAI_TRUYEN', 'Đang ra');
  setConfigValue_(cfg, 'CHE_DO_HOP_MU', 'Bật');
  setConfigValue_(cfg, 'TU_DONG_TAO_DONG_MOI', 'Bật');

  writeSecret_(SECRET_KEYS.BIBLE, '');
  writeSecret_(SECRET_KEYS.CHARS, '');
  writeSecret_(SECRET_KEYS.CLUES, '');
  writeSecret_(SECRET_KEYS.LAST_BLUEPRINT, '');
  resetDailyRetryCounter_();

  const chapSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CHAPTERS);
  if (chapSheet && chapSheet.getLastRow() > 1) {
    chapSheet.getRange(2, 1, chapSheet.getLastRow() - 1, 8).clearContent();
    chapSheet.getRange(2, 1, 1, 8).setValues([[1, 'Chương 1', '', '', '', '', 'Chờ viết', '']]);
  }

  safeAlert_(
    'Đã sẵn sàng cho bộ truyện Hộp mù mới!',
    'Mã bộ mới: ' + newId + '\n'
    + 'Nếu muốn đổi thể loại, hãy sửa nhanh ô KHAU_VI_GOC ở tab CauHinh, rồi bấm "Viết & Đăng 1 chương ngay" để mở màn Chương 1!'
  );
}

/**
 * Chuyển văn bản thuần sang HTML chuẩn giao diện Tủ Truyện
 */
function plainTextToStoryHtml_(text) {
  const paras = String(text || '')
    .replace(/\r\n/g, '\n')
    .trim()
    .split(/\n\s*\n/)
    .map(function(p) { return p.trim(); })
    .filter(Boolean);

  return paras.map(function(p) {
    let esc = p
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;');
    esc = esc.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
    esc = esc.replace(/\*([^*]+)\*/g, '<em>$1</em>');

    const lines = esc.split('\n');
    const allMsg = lines.every(function(l) {
      const t = l.trim();
      return t.startsWith('[') && t.endsWith(']');
    });
    if (allMsg) {
      const bubbles = lines.map(function(l) {
        return '<div class="msg-bubble">' + l.trim().slice(1, -1) + '</div>';
      }).join('');
      return '<div class="msg-group">' + bubbles + '</div>';
    }
    if (esc.startsWith('(') && esc.endsWith(')') && esc.length < 90) {
      return '<p class="end-mark"><em>' + esc + '</em></p>';
    }
    return '<p>' + esc.replace(/\n/g, '<br>') + '</p>';
  }).join('\n');
}

function countWords_(text) {
  return String(text || '').trim().split(/\s+/).filter(Boolean).length;
}

function validateCoreConfig_(cfg) {
  if (isPlaceholder_(cfg.GEMINI_API_KEY)) {
    throw new Error('Bạn chưa điền GEMINI_API_KEY trong tab CauHinh.');
  }
  validateGitHubConfig_(cfg);
}

function validateGitHubConfig_(cfg) {
  if (isPlaceholder_(cfg.GITHUB_TOKEN)) {
    throw new Error('Bạn chưa điền GITHUB_TOKEN trong tab CauHinh.');
  }
  if (!cfg.GITHUB_OWNER || !cfg.GITHUB_REPO) {
    throw new Error('Thiếu GITHUB_OWNER hoặc GITHUB_REPO trong tab CauHinh.');
  }
}

function sendNotificationEmail_(cfg, subject, body) {
  const to = String(cfg.EMAIL_THONG_BAO || '').trim();
  if (!to || to.indexOf('@') === -1) return;
  try {
    MailApp.sendEmail(to, subject, body);
  } catch (e) {
    Logger.log('Không gửi được email thông báo: ' + e.message);
  }
}

/**
 * Kiểm tra kết nối GitHub & dò trạng thái trực tiếp toàn bộ model Gemini dự phòng
 */
function testConnections() {
  try {
    const cfg = getConfig_();
    validateCoreConfig_(cfg);

    const chain = buildModelChain_(cfg);
    const modelLines = [];
    let anyGeminiOk = false;
    let firstLiveModel = '';

    for (let i = 0; i < chain.length; i++) {
      const m = chain[i];
      const gUrl = 'https://generativelanguage.googleapis.com/v1beta/models/'
        + encodeURIComponent(m)
        + ':generateContent';
      try {
        const gRes = UrlFetchApp.fetch(gUrl, {
          method: 'post',
          contentType: 'application/json',
          headers: { 'x-goog-api-key': cfg.GEMINI_API_KEY },
          payload: JSON.stringify({
            contents: [{ role: 'user', parts: [{ text: 'OK' }] }],
            generationConfig: { maxOutputTokens: 16 }
          }),
          muteHttpExceptions: true
        });
        const code = gRes.getResponseCode();
        if (code >= 200 && code < 300) {
          modelLines.push('  • ' + m + ': OK (200)');
          if (!anyGeminiOk) {
            anyGeminiOk = true;
            firstLiveModel = m;
          }
        } else if (code === 503) {
          modelLines.push('  • ' + m + ': Tạm quá tải (503)');
        } else if (code === 429) {
          modelLines.push('  • ' + m + ': Vượt hạn mức/phút (429)');
        } else if (code === 404) {
          modelLines.push('  • ' + m + ': Không tồn tại/đã tắt (404)');
        } else {
          modelLines.push('  • ' + m + ': Lỗi HTTP ' + code);
        }
      } catch (e) {
        modelLines.push('  • ' + m + ': Lỗi kết nối');
      }
    }

    const ghUrl = 'https://api.github.com/repos/'
      + encodeURIComponent(cfg.GITHUB_OWNER) + '/'
      + encodeURIComponent(cfg.GITHUB_REPO);
    const ghRes = UrlFetchApp.fetch(ghUrl, {
      method: 'get',
      headers: {
        'Authorization': 'Bearer ' + cfg.GITHUB_TOKEN,
        'Accept': 'application/vnd.github+json',
        'User-Agent': 'TuTruyen-AppsScript-AutoWriter-v3'
      },
      muteHttpExceptions: true
    });
    const ghOk = ghRes.getResponseCode() === 200;
    const ghMsg = ghOk ? ('OK (' + cfg.GITHUB_OWNER + '/' + cfg.GITHUB_REPO + ')') : ('Lỗi HTTP ' + ghRes.getResponseCode());

    safeAlert_(
      'Kết quả dò model & kết nối (v3)',
      'Trạng thái từng model Gemini:\n' + modelLines.join('\n') + '\n\n'
      + '• GitHub Repo: ' + ghMsg + '\n'
      + '• Chế độ Hộp mù: ' + (cfg.CHE_DO_HOP_MU ? 'Đang BẬT (tự lưu checkpoint từng vòng)' : 'Đang TẮT') + '\n\n'
      + (anyGeminiOk && ghOk
          ? ('Model phản hồi tốt nhất lúc này: ' + firstLiveModel + '. Bạn có thể bấm "Viết & Đăng 1 chương ngay"!')
          : (!anyGeminiOk
              ? 'Hiện cả 4 model miễn phí đều đang quá tải/lỗi. Nếu tất cả đều 503, đây là sự cố/cao điểm phía Google — hãy thử lại sau 15-30 phút hoặc để lịch 20:00 tự retry.'
              : 'Kiểm tra lại GITHUB_TOKEN trong tab CauHinh.'))
    );
  } catch (err) {
    safeAlert_('Lỗi kiểm tra kết nối', err.message);
  }
}

/**
 * Cài đặt Trigger chạy ngầm tự động mỗi ngày lúc 20:00 (giờ Việt Nam)
 */
function installDailyTrigger20h() {
  removeAllTriggers(true);
  ScriptApp.newTrigger('runAutoWriteAndPublish')
    .timeBased()
    .everyDays(1)
    .atHour(20)
    .inTimezone('Asia/Ho_Chi_Minh')
    .create();
  safeAlert_(
    'Đã bật lịch chạy tự động!',
    'Hệ thống sẽ tự động viết 1 chương (tự chuyển model dự phòng nếu 503, tự thử lại sau 15 phút tối đa 3 lần) và đẩy lên GitHub mỗi ngày lúc 20:00 – 21:00 giờ Việt Nam.'
  );
}

/**
 * Xóa toàn bộ Trigger tự động (kể cả lịch thử lại sau 15 phút)
 */
function removeAllTriggers(silent) {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    const fn = t.getHandlerFunction();
    if (fn === 'runAutoWriteAndPublish' || fn === 'runRetryWriteAndPublish') {
      ScriptApp.deleteTrigger(t);
    }
  });
  if (!silent) {
    safeAlert_('Đã tắt lịch tự chạy', 'Toàn bộ lịch hẹn giờ viết truyện và lịch thử lại tự động đã được gỡ bỏ.');
  }
}
