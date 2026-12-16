// ================= 1. CẤU HÌNH HỆ THỐNG =================
const CONFIG = (() => {
  const p = PropertiesService.getScriptProperties().getProperties();
  return {
    // ── Script Properties (environment-specific) ──────────────
    SLACK_BOT_TOKEN:  p.SLACK_BOT_TOKEN  || '',
    CHANNEL_SUPPORT:  p.CHANNEL_SUPPORT,
    CHANNEL_ADMIN:    p.CHANNEL_ADMIN,
    ISO_MENTION:      p.ISO_MENTION      || '',

    ISO_SHEET_ID:     p.ISO_SHEET_ID,
    ISO_SHEET_NAME:   p.ISO_SHEET_NAME   || 'Personal_Mobile',
    ISO_SHEET_GID:    p.ISO_SHEET_GID,

    INFRA_SHEET_ID:   p.INFRA_SHEET_ID,
    INFRA_SHEET_NAME: p.INFRA_SHEET_NAME || 'Personal_Mobile Management',
    INFRA_SHEET_GID:  p.INFRA_SHEET_GID,

    GUIDE_SHEET_ID:   p.GUIDE_SHEET_ID,

    // ── Static (không đổi theo env) ──────────────────────────
    DB_SHEET_NAME: p.DB_SHEET_NAME || 'Directory',
    CUSTOMER_ID: p.CUSTOMER_ID || '',
    RELAY_SECRET: p.RELAY_SECRET || '',
    ADMIN_USER_IDS: (p.ADMIN_USER_IDS || '').split(',').map(id => id.trim()).filter(Boolean),

    // Cả 2 sheet có cùng cấu trúc cột A→T
    // ISO sheet: chứa cột A-T (dữ liệu gốc từ form + cột P, Q tự ghi)
    //   import từ Infra: O, R, S, T
    // Infra sheet: import từ ISO cột A-N, P, Q  |  tự quản lý O, R, S, T, U, V
    COL_PL_EMAIL:        2,  // B  — email Project Leader / Line Manager
    COL_EMAIL:           3,  // C  — email nhân viên
    COL_OS:              8,  // H  — hệ điều hành
    COL_OS_VER:          9,  // I  — phiên bản OS
    COL_SERIAL:         10,  // J  — serial number thiết bị
    COL_REQ_TYPE:       11,  // K  — loại yêu cầu (New / Change)
    COL_NOTE:           13,  // M  — ghi chú từ user
    COL_ISO_STATUS:     14,  // N  — ISO status: "Approved" | "Reject"
    COL_REQ_COUNT:      16,  // P  — số thứ tự request (tự ghi bởi bot)
    COL_ISO_NOTE:       17,  // Q  — ghi chú ISO

    COL_ISO_STATUS_INFRA: 14, // N — IMPORTRANGE từ ISO (chỉ đọc)
    COL_INFRA_STATUS:     15, // O
    COL_DEVICE_ID:        18, // R
    COL_PIC:              19, // S
    COL_INFRA_NOTE:       20, // T — log lịch sử (APPEND, không ghi đè)
    COL_USER_THREAD:      21, // U
    COL_ADMIN_THREAD:     22, // V

    GUIDE_GIDS: JSON.parse(p.GUIDE_GIDS || '{"iOS":"0","Android":"0"}'),
    GWS_MAX_RESULTS: 100,
    PIC_LIST: JSON.parse(p.PIC_LIST || '["Demo Operator"]'),
    PIC_MAPPING: JSON.parse(p.PIC_MAPPING || '{}'),
  };
})();


// ================= 2. TRIGGER =================
function installRemoteTrigger() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.ISO_SHEET_ID);
    const triggers = ScriptApp.getProjectTriggers();
    for (const t of triggers) {
      if (t.getHandlerFunction() === "handleISOFormSubmit") ScriptApp.deleteTrigger(t);
    }
    ScriptApp.newTrigger("handleISOFormSubmit").forSpreadsheet(ss).onFormSubmit().create();
    Logger.log("✅ Trigger installed.");
  } catch (e) { Logger.log("❌ Trigger error: " + e); }
}

function handleISOFormSubmit(e) {
  if (e && e.range && e.range.getSheet().getName() === CONFIG.ISO_SHEET_NAME) {
    processNewRequest(e.range.getSheet(), e.range.getRow());
  }
}


// ================= 3. DOPOST =================
function _callbackResponse(status, code, retryable = false) {
  return ContentService.createTextOutput(JSON.stringify({ status, code, retryable }))
    .setMimeType(ContentService.MimeType.JSON);
}

// This endpoint accepts an authenticated relay envelope, not raw Slack requests.
function doPost(e) {
  if (!CONFIG.RELAY_SECRET || !CONFIG.CUSTOMER_ID) return _callbackResponse('error', 500);
  let envelope;
  try { envelope = JSON.parse(e.postData.contents); }
  catch (_) { return _callbackResponse('error', 400); }
  if (!envelope || envelope.relay_secret !== CONFIG.RELAY_SECRET) {
    return _callbackResponse('error', 401);
  }
  if (typeof envelope.request_id !== 'string' || !/^[A-Za-z0-9._:-]{16,128}$/.test(envelope.request_id)) {
    return _callbackResponse('error', 400);
  }
  const payload = envelope.payload;
  if (!payload || typeof payload !== 'object' || Array.isArray(payload)) return _callbackResponse('error', 400);

  let action, row, actor, channel;
  if (payload.type === 'block_actions') {
    const item = payload.actions?.[0];
    if (!item || typeof item.action_id !== 'string' || typeof item.value !== 'string') {
      return _callbackResponse('error', 400);
    }
    action = item.action_id.replace(/^pd_/, '');
    // Only allow known action names before constructing or dispatching.
    if (!/^(user_done|user_error|user_cancel|android_select_device|swap_removed_skip|infra_notfound|infra_error_done|infra_done|infra_error_reject|infra_cant_install|infra_delete_skip)$/.test(action)) {
      return _callbackResponse('error', 400);
    }
    const pattern = action === 'android_select_device'
      ? /^android_select_\d+_([1-9]\d*)$/
      : new RegExp('^' + action + '_([1-9]\\d*)$');
    const match = item.value.match(pattern);
    if (!match) return _callbackResponse('error', 400);
    row = Number(match[1]);
    actor = payload.user?.id;
    channel = payload.channel?.id;
    if (!payload.message || typeof payload.message.ts !== 'string' || !Array.isArray(payload.message.blocks)) {
      return _callbackResponse('error', 400);
    }
  } else if (['save_device_id', 'save_reject_reason', 'ios_delete_serial_retry'].includes(payload.type)) {
    if (!/^[1-9]\d*$/.test(String(payload.row))) return _callbackResponse('error', 400);
    row = Number(payload.row);
    action = payload.type === 'save_device_id' ? 'infra_done'
      : payload.type === 'ios_delete_serial_retry' ? 'ios_delete_serial_retry' : payload.action_id;
    if (payload.type === 'save_reject_reason' && !['user_cancel', 'infra_error_reject', 'infra_cant_install'].includes(action)) {
      return _callbackResponse('error', 400);
    }
    if (payload.type === 'save_reject_reason' && typeof payload.reason !== 'string') return _callbackResponse('error', 400);
    if (payload.type === 'ios_delete_serial_retry' && (typeof payload.new_serial !== 'string' || !payload.new_serial.trim())) {
      return _callbackResponse('error', 400);
    }
    if (payload.type === 'save_device_id' && (typeof payload.device_id !== 'string' || !payload.device_id.trim())) {
      return _callbackResponse('error', 400);
    }
    actor = payload.user_id;
    channel = payload.channel;
  } else {
    return _callbackResponse('error', 400);
  }

  let locked = false;
  const lock = LockService.getScriptLock();
  try {
    locked = lock.tryLock(1000);
    if (!locked) return _callbackResponse('error', 503, true);
    if (!_authorizeCallback(row, action, actor, channel)) return _callbackResponse('error', 403);
    const cache = CacheService.getScriptCache();
    const key = 'CALLBACK_' + envelope.request_id;
    if (cache.get(key)) return _callbackResponse('duplicate', 200);

    if (payload.type === 'block_actions') {
      handleLogicSync(payload, action, row);
    } else if (payload.type === 'save_reject_reason') {
      handleSaveRejectReason(payload);
    } else if (payload.type === 'ios_delete_serial_retry') {
      handleIOSDeleteSerialRetry(row, payload.new_serial.trim(), actor);
    } else {
      const sheet = SpreadsheetApp.openById(CONFIG.INFRA_SHEET_ID).getSheetByName(CONFIG.INFRA_SHEET_NAME);
      const resourceId = findResourceIdByDeviceId(
        sheet.getRange(row, CONFIG.COL_EMAIL).getValue(), payload.device_id
      );
      if (!resourceId) return _callbackResponse('error', 400);
      sheet.getRange(row, CONFIG.COL_DEVICE_ID).setValue(payload.device_id.trim());
      handleLogicSync({ user: { id: actor }, channel: { id: channel } }, 'infra_done', row);
    }
    cache.put(key, 'done', 600);
    return _callbackResponse('success', 200);
  } catch (_) {
    Logger.log('Callback failed; inspect configured services and request state');
    return _callbackResponse('error', 502, true);
  } finally {
    if (locked) lock.releaseLock();
  }
}

function _authorizeCallback(row, action, actor, channel) {
  if (!Number.isSafeInteger(row) || row < 2 || typeof actor !== 'string' || !actor) return false;
  const ss = SpreadsheetApp.openById(CONFIG.INFRA_SHEET_ID);
  const sheet = ss.getSheetByName(CONFIG.INFRA_SHEET_NAME);
  if (!sheet || row > sheet.getLastRow()) return false;
  const record = sheet.getRange(row, 1, 1, 22).getValues()[0];
  if (!record || !record[CONFIG.COL_EMAIL - 1]) return false;
  if (['Done', 'Deleted', 'Reject', 'Cancel', "Can't Install"].includes(String(record[CONFIG.COL_INFRA_STATUS - 1]))) return false;
  const requestType = String(record[CONFIG.COL_REQ_TYPE - 1]).trim().toLowerCase();
  const isChange = ['change', 'change device'].includes(requestType);
  const isDelete = ['delete', 'delete device'].includes(requestType);
  if (action === 'swap_removed_skip' && !isChange) return false;
  if (action === 'infra_delete_skip' && !isDelete) return false;
  if (isDelete && ['infra_done', 'infra_error_done', 'infra_notfound'].includes(action)) return false;
  const ownerAction = ['user_done', 'user_error', 'user_cancel', 'android_select_device', 'ios_delete_serial_retry'].includes(action);
  if (ownerAction) {
    if (channel !== CONFIG.CHANNEL_SUPPORT) return false;
    const owner = findSlackID(ss.getSheetByName(CONFIG.DB_SHEET_NAME), record[CONFIG.COL_EMAIL - 1]);
    if (!owner || actor !== owner) return false;
    if (action === 'user_done' || action === 'android_select_device') {
      const type = String(record[CONFIG.COL_REQ_TYPE - 1]).trim().toLowerCase();
      if (!['new', 'new device', 'change', 'change device'].includes(type)) return false;
      if (isChange && PropertiesService.getScriptProperties().getProperty('SWAP_REMOVED_' + row) !== 'true') return false;
    }
    if (action === 'ios_delete_serial_retry') {
      const type = String(record[CONFIG.COL_REQ_TYPE - 1]).trim().toLowerCase();
      if (!['delete', 'delete device'].includes(type)) return false;
    }
    return true;
  }
  return channel === CONFIG.CHANNEL_ADMIN && CONFIG.ADMIN_USER_IDS.includes(actor);
}


// ================= 4. HANDLE BUTTON ACTIONS =================
function handleLogicSync(payload, actionID, row) {
  const ssInfra = SpreadsheetApp.openById(CONFIG.INFRA_SHEET_ID);
  const sheetInfra = ssInfra.getSheetByName(CONFIG.INFRA_SHEET_NAME);
  const dbSheet = ssInfra.getSheetByName(CONFIG.DB_SHEET_NAME);
  let sheetISO = null;
  try { sheetISO = SpreadsheetApp.openById(CONFIG.ISO_SHEET_ID).getSheetByName(CONFIG.ISO_SHEET_NAME); }
  catch (e) { Logger.log("handleLogicSync: ISO sheet open error: " + e); }

  const userClicker = payload.user.id;
  const clickerName = findNameBySlackID(dbSheet, userClicker) || `<@${userClicker}>`;
  const infraRow = sheetInfra.getRange(row, 1, 1, 22).getValues()[0];

  const plEmail = String(infraRow[CONFIG.COL_PL_EMAIL - 1] || "").trim();
  const plDisplay = plEmail || "N/A";
  const email = infraRow[CONFIG.COL_EMAIL - 1];
  const userOS = infraRow[CONFIG.COL_OS - 1];
  const userOSVer = infraRow[CONFIG.COL_OS_VER - 1];
  const realSerial = String(infraRow[CONFIG.COL_SERIAL - 1] || "").trim();
  const picName = String(infraRow[CONFIG.COL_PIC - 1] || "N/A");
  const reqType = String(infraRow[CONFIG.COL_REQ_TYPE - 1] || "").trim().toLowerCase();
  const isDelete = reqType.includes("xóa") || reqType.includes("delete");

  const rawUserThread = infraRow[CONFIG.COL_USER_THREAD - 1];
  const rawAdminThread = infraRow[CONFIG.COL_ADMIN_THREAD - 1];
  const userThreadTS = rawUserThread ? String(rawUserThread).replace(/'/g, "").trim() : "";
  const adminThreadTS = rawAdminThread ? String(rawAdminThread).replace(/'/g, "").trim() : "";

  const ownerID = findSlackID(dbSheet, email);
  const userTag = ownerID ? `<@${ownerID}>` : `\`${email}\``;

  // 🔐 SECURITY: Chỉ chủ nhân mới được bấm nút user_*
  const userButtons = ["user_done", "user_error", "user_cancel", "android_select_device"];
  if (userButtons.includes(actionID) && (!ownerID || userClicker !== ownerID)) {
    callSlackAPI("chat.postEphemeral", {
      channel: payload.channel.id, user: userClicker,
      text: `:no_entry_sign: *Access Denied:* You are not authorized to perform this action.`
    });
    return;
  }

  const isoLink = `https://docs.google.com/spreadsheets/d/${CONFIG.ISO_SHEET_ID}/edit#gid=${CONFIG.ISO_SHEET_GID}&range=A${row}`;
  const infraLink = `https://docs.google.com/spreadsheets/d/${CONFIG.INFRA_SHEET_ID}/edit#gid=${CONFIG.INFRA_SHEET_GID}&range=A${row}`;
  const threadLink = userThreadTS ? `https://slack.com/archives/${CONFIG.CHANNEL_SUPPORT}/p${userThreadTS.replace(".", "")}` : "#";

  const getPicTag = () => CONFIG.PIC_MAPPING[picName] ? `<@${CONFIG.PIC_MAPPING[picName]}>` : (picName || "Infra Team");

  const safeSet = (col, val) => _safeSet(sheetInfra, row, col, val);
  const cleanupProps = () => _cleanupProps(row);
  const updateUserStatus = (icon, text) => _updateUserStatus(userThreadTS, userTag, icon, text);
  const updateMainAdminMessage = (isoIcon, isoText, infraIcon, infraText) => _updateMainAdminMessage(adminThreadTS, isoIcon, isoText, infraIcon, infraText);
  const buildUserActionBlocks = (introText) => _buildUserActionBlocks(row, userTag, introText);

  // ════════════════════════════════════════════════════════
  // FLOW 2 — CHANGE DEVICE: Infra confirm xóa thiết bị cũ
  // ════════════════════════════════════════════════════════

  if (actionID === "swap_removed_skip") {
    const props = PropertiesService.getScriptProperties();
    const conflictRow = parseInt(props.getProperty(`SWAP_CONFLICT_ROW_${row}`) || "0");
    const activeSerial = props.getProperty(`SWAP_SERIAL_${row}`) || "";
    const activeOS = props.getProperty(`SWAP_OS_${row}`) || "";
    const activeOSVer = props.getProperty(`SWAP_OS_VER_${row}`) || "";

    if (conflictRow > 0) {
      sheetInfra.getRange(conflictRow, CONFIG.COL_INFRA_STATUS).setValue("Deleted");
      appendNoteToInfra(sheetInfra, conflictRow, `[Removed] Old device manually deleted from Workspace by ${clickerName}`);
    }
    appendNoteToInfra(sheetInfra, row, `[Swap] Old device${activeSerial ? " (Serial: " + activeSerial + ")" : ""} manually removed from Workspace by ${clickerName}`);
    props.setProperty(`SWAP_REMOVED_${row}`, "true");

    const newAdminBlocks = [
      { type: "section", text: { type: "mrkdwn", text: `:arrows_counterclockwise: *Device Change Request*\n:bust_in_silhouette: *User:* ${userTag}` } },
      { type: "section", fields: [
        { type: "mrkdwn", text: `:e-mail: *Email:* ${email}` },
        { type: "mrkdwn", text: `:iphone: *OS (New):* ${userOS} ${userOSVer}` },
        { type: "mrkdwn", text: `:1234: *Serial (New):* \`${realSerial}\`` },
        { type: "mrkdwn", text: `:open_file_folder: *Infra File:* <${infraLink}|Row ${row}>` }
      ]},
      { type: "divider" },
      { type: "section", text: { type: "mrkdwn", text: `:white_check_mark: *Old Device (Removed manually):*\n• *OS:* ${activeOS} ${activeOSVer}\n• *Serial:* \`${activeSerial || "N/A"}\`` } },
      { type: "divider" },
      { type: "section", fields: [
        { type: "mrkdwn", text: `:white_check_mark: *Infra:* Old device removed by <@${userClicker}>` },
        { type: "mrkdwn", text: `:hourglass_flowing_sand: *Status:* User notified — Waiting for Install` },
        { type: "mrkdwn", text: `:construction_worker: *PIC:* ${picName}` }
      ]},
      { type: "context", elements: [{ type: "mrkdwn", text: `:busts_in_silhouette: <${threadLink}|View User Thread>` }] },
    ];

    callSlackAPI("chat.update", {
      channel: CONFIG.CHANNEL_ADMIN, ts: payload.message.ts,
      text: `Device Change Request — Old device removed`,
      blocks: newAdminBlocks
    });

    const guideLink = getGuideLinkFast(userOS);
    const introText = `:star2: *Great news!* Your old device has been removed.\n:point_right: Please install Work Profile using this guide: <${guideLink}|Instruction Guide>.\n:point_down: *Select your status below when done:*`;
    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `${userTag} Please install Work Profile`,
      blocks: buildUserActionBlocks(introText)
    });
    updateUserStatus(":hourglass_flowing_sand:", "Old device removed — Please install Work Profile");

    // ════════════════════════════════════════════════════════
    // FLOW 3 — USER ACTIONS
    // ════════════════════════════════════════════════════════

  } else if (actionID === "user_done") {
    const nb = freezeMessage(payload.message.blocks, `:white_check_mark: *Installed* — confirmed by ${userTag}`);
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_SUPPORT, ts: payload.message.ts, text: "Installed", blocks: nb });

    // iOS: auto-approve via GWS API using serial number
    const isIOS = String(userOS || "").toLowerCase().includes("ios");
    if (isIOS && realSerial) {
      Logger.log(`user_done: attempting iOS auto-approve | email=${email}, serial=${realSerial}`);
      const autoResult = approveIOSDevice(email, realSerial);
      if (autoResult) {
        sheetInfra.getRange(row, CONFIG.COL_DEVICE_ID).setValue(autoResult.deviceId);
        safeSet(CONFIG.COL_INFRA_STATUS, "Done");
        try { sheetISO && sheetISO.getRange(row, CONFIG.COL_ISO_STATUS).setValue("Approved"); } catch (e) {}
        if (picName === "N/A") _safeSet(sheetInfra, row, CONFIG.COL_PIC, "Auto");
        if (autoResult.alreadyApproved) {
          appendNoteToInfra(sheetInfra, row, `[Auto] iOS device found APPROVED in GWS — possible sync issue`);
          updateMainAdminMessage(":white_check_mark:", "Approved", ":warning:", "Done — device already approved (sync issue?)");
          updateUserStatus(":white_check_mark:", "Device Already Active");
          callSlackAPI("chat.postMessage", {
            channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
            text: `:white_check_mark: ${userTag} Your device is already registered and active in Google Workspace. No further action needed!`
          });
          callSlackAPI("chat.postMessage", {
            channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
            text: `:warning: iOS device for ${userTag} was found *already APPROVED* in GWS (not PENDING). Device marked Done automatically.\n:mag: Please verify GWS and sheet are in sync.`
          });
        } else {
          appendNoteToInfra(sheetInfra, row, `[Auto] iOS device auto-approved via API — Device ID saved`);
          updateMainAdminMessage(":white_check_mark:", "Approved", ":rocket:", "Device: Auto-approved via API");
          updateUserStatus(":tada:", "Verified & Completed");
          callSlackAPI("chat.postMessage", {
            channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
            text: `:tada: ${userTag} *All set!* Your device has been verified and approved automatically. Thank you!`
          });
          callSlackAPI("chat.postMessage", {
            channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
            text: `:tada: iOS device for ${userTag} *auto-approved* via Workspace API. Device ID saved. No action required.`
          });
        }
        cleanupProps();
        return;
      }
      appendNoteToInfra(sheetInfra, row, `[Auto] iOS auto-approve failed — Infra to verify manually`);
      Logger.log(`user_done: iOS auto-approve failed — falling through to manual flow`);
    }

    // Android: auto-approve via PENDING status
    const isAndroid = !isIOS && String(userOS || "").toLowerCase().includes("android");
    if (isAndroid) {
      Logger.log(`user_done: attempting Android auto-approve | email=${email}`);
      const androidResult = approveAndroidDevice(email);
      if (androidResult.count === 1) {
        const autoDeviceId = String(androidResult.deviceId || "").replace(/\s+/g, "");
        sheetInfra.getRange(row, CONFIG.COL_DEVICE_ID).setValue(autoDeviceId);
        appendNoteToInfra(sheetInfra, row, `[Auto] Android device auto-approved via API — Device ID saved`);
        safeSet(CONFIG.COL_INFRA_STATUS, "Done");
        try { sheetISO && sheetISO.getRange(row, CONFIG.COL_ISO_STATUS).setValue("Approved"); } catch (e) {}
        updateMainAdminMessage(":white_check_mark:", "Approved", ":rocket:", "Device: Auto-approved via API");
        updateUserStatus(":tada:", "Verified & Completed");
        callSlackAPI("chat.postMessage", {
          channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
          text: `:tada: ${userTag} *All set!* Your device has been verified and approved automatically. Thank you!`
        });
        callSlackAPI("chat.postMessage", {
          channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
          text: `:tada: Android device for ${userTag} *auto-approved* via Workspace API. Device ID saved. No action required.`
        });
        if (picName === "N/A") _safeSet(sheetInfra, row, CONFIG.COL_PIC, "Auto");
        cleanupProps();
        return;
      }
      if (androidResult.count > 1) {
        const pendingJson = JSON.stringify(androidResult.devices);
        PropertiesService.getScriptProperties().setProperty(`ANDROID_PENDING_${row}`, pendingJson);
        appendNoteToInfra(sheetInfra, row, `[Auto] Android auto-approve: ${androidResult.count} PENDING devices found — asking user to select`);
        callSlackAPI("chat.postMessage", {
          channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
          text: `:iphone: ${userTag} Please select your device`,
          blocks: [
            {
              type: "section", text: {
                type: "mrkdwn", text:
                  `:iphone: Hi ${userTag}, we found *${androidResult.count} pending devices* on your account. Please tap the button that matches your device:`
              }
            },
            {
              type: "actions",
              elements: androidResult.devices.map((d, i) => ({
                type: "button", style: "primary",
                value: `android_select_${i}_${row}`,
                action_id: "pd_android_select_device",
                text: { type: "plain_text", text: d.model || "Unknown device", emoji: true }
              }))
            }
          ]
        });
        return;
      }
      // count === 0: no PENDING device found — ask user to retry setup
      appendNoteToInfra(sheetInfra, row, `[Auto] Android auto-approve: no PENDING device found — asked user to retry Work Profile setup`);
      Logger.log(`user_done: Android auto-approve: 0 pending — asking user to retry`);
      const guideLink = getGuideLinkFast(userOS);
      const retryText = `:warning: Hi ${userTag}, we couldn't find your device on *Google Workspace* yet.\n:point_right: Please make sure Work Profile setup is fully complete, then tap *"Installed (Verify)"* again: <${guideLink}|Instruction Guide>.\n:point_down: *Select your status below when done:*`;
      updateUserStatus(":warning:", "Device Not Found — Please Complete Setup");
      callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
        text: `:warning: ${userTag} Device not found — please complete Work Profile setup`,
        blocks: buildUserActionBlocks(retryText)
      });
      callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
        text: `:warning: Android auto-approve: no PENDING device found for ${userTag} — asked user to retry setup. No action needed yet.`
      });
      return;
    }

    // Normal flow (non-iOS/Android auto-approve failed or 0 pending)
    let effectivePicTag;
    if (picName === "N/A") {
      const assigned = _assignPIC(sheetInfra, row);
      effectivePicTag = assigned.picTag;
    } else {
      effectivePicTag = getPicTag();
    }
    appendNoteToInfra(sheetInfra, row, `[User] Confirmed installed — waiting for Infra verification`);
    updateUserStatus(":rocket:", "Installed — Waiting for Infra Verification");
    updateMainAdminMessage(":white_check_mark:", "Approved", ":mag:", "Verify Pending — User confirmed installed");

    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:pray: ${userTag} Thank you! Infra Team ${effectivePicTag} has been notified to verify your device.`
    });

    const verifyMsgResp = callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
      text: `:rocket: ${userTag} confirmed Installation Done.`,
      blocks: [
        {
          type: "section", text: {
            type: "mrkdwn", text:
              `:rocket: ${userTag} confirmed *Installation Done*.\n:point_right: ${effectivePicTag} please verify on *Google Workspace Admin Console*.\n:id: Copy the *Device ID* from Workspace, then click the button below.`
          }
        },
        { type: "context", elements: [{ type: "mrkdwn", text: `:link: <${threadLink}|Go to User Thread>` }] },
        {
          type: "actions", elements: [
            {
              type: "button", text: { type: "plain_text", text: ":white_check_mark: Verify & Done", emoji: true },
              style: "primary", value: `infra_done_${row}`, action_id: "pd_infra_done"
            },
            {
              type: "button", text: { type: "plain_text", text: ":warning: Device Not Found", emoji: true },
              style: "danger", value: `infra_notfound_${row}`, action_id: "pd_infra_notfound"
            }
          ]
        }
      ]
    });
    if (verifyMsgResp && verifyMsgResp.ok) {
      PropertiesService.getScriptProperties().setProperty(`VERIFY_MSG_TS_${row}`, verifyMsgResp.ts);
    }

  } else if (actionID === "user_error") {
    let errPicTag;
    if (picName === "N/A") {
      const assigned = _assignPIC(sheetInfra, row);
      errPicTag = assigned.picTag;
    } else {
      errPicTag = getPicTag();
    }
    safeSet(CONFIG.COL_INFRA_STATUS, "In Progress");
    appendNoteToInfra(sheetInfra, row, `[User] Reported error — waiting for Infra support`);
    updateUserStatus(":sos:", "Error Reported — Waiting for Support");

    const nb = freezeMessage(payload.message.blocks, `:sos: *Error reported* by ${userTag}`);
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_SUPPORT, ts: payload.message.ts, text: "Error Reported", blocks: nb });
    updateMainAdminMessage(":white_check_mark:", "Approved", ":sos:", "In Progress — User reported error");

    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:worried: ${userTag} Sorry to hear that! Please *post a screenshot of the error* here. Infra Team ${errPicTag} will support you shortly.`
    });

    const respError = callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
      text: `:sos: ${userTag} reported Error.`,
      blocks: [
        {
          type: "section", text: {
            type: "mrkdwn", text:
              `:sos: ${userTag} reported *Error / Failed*.\n:point_right: ${errPicTag} check <${threadLink}|User Thread> for screenshot.\n:point_down: *Action Required:*`
          }
        },
        {
          type: "actions", elements: [
            {
              type: "button", text: { type: "plain_text", text: ":white_check_mark: Fixed", emoji: true },
              style: "primary", value: `infra_error_done_${row}`, action_id: "pd_infra_error_done"
            },
            {
              type: "button", text: { type: "plain_text", text: ":no_entry: Reject", emoji: true },
              style: "danger", value: `infra_error_reject_${row}`, action_id: "pd_infra_error_reject"
            },
            {
              type: "button", text: { type: "plain_text", text: ":x: Can't Install", emoji: true },
              value: `infra_cant_install_${row}`, action_id: "pd_infra_cant_install"
            }
          ]
        }
      ]
    });
    if (respError && respError.ok) {
      PropertiesService.getScriptProperties().setProperty(`ERROR_MSG_TS_${row}`, respError.ts);
    }

  } else if (actionID === "user_cancel") {
    safeSet(CONFIG.COL_INFRA_STATUS, "Cancel");
    appendNoteToInfra(sheetInfra, row, `[User] Cancelled request`);
    updateUserStatus(":no_entry_sign:", "Cancelled by User");

    const nb = freezeMessage(payload.message.blocks, `:no_entry_sign: *Cancelled* by ${userTag}`);
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_SUPPORT, ts: payload.message.ts, text: "Cancelled", blocks: nb });
    updateMainAdminMessage(":white_check_mark:", "Approved", ":no_entry_sign:", "Cancelled by User");

    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:no_entry_sign: ${userTag} Request Cancelled. Submit a new request anytime you need.`
    });

    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
      text: `:no_entry_sign: ${userTag} cancelled the request.`
    });

    // ════════════════════════════════════════════════════════
    // FLOW 3 — INFRA ACTIONS
    // ════════════════════════════════════════════════════════

  } else if (actionID === "infra_notfound") {
    safeSet(CONFIG.COL_INFRA_STATUS, "Not Found");
    appendNoteToInfra(sheetInfra, row, `[Infra] Device Not Found on Workspace — by ${clickerName}`);

    const nb = freezeMessage(payload.message.blocks, null,
      { isoIcon: ":white_check_mark:", isoText: "Approved", infraIcon: ":warning:", infraText: `Device Not Found — by <@${userClicker}>` });
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_ADMIN, ts: payload.message.ts, text: "Device Not Found", blocks: nb });
    updateMainAdminMessage(":white_check_mark:", "Approved", ":warning:", `Device Not Found — by <@${userClicker}>`);

    updateUserStatus(":warning:", "Device Not Found — Please Reinstall");

    const guideLink = getGuideLinkFast(userOS);
    const introText = `:warning: ${userTag} Infra could not find your device on *Google Workspace*.\n:point_right: Please reinstall Work Profile: <${guideLink}|Instruction Guide>.\n:point_down: *Select your status again when done:*`;
    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:warning: ${userTag} Device Not Found — please reinstall`,
      blocks: buildUserActionBlocks(introText)
    });

  } else if (actionID === "infra_error_done") {
    safeSet(CONFIG.COL_INFRA_STATUS, "Done");
    appendNoteToInfra(sheetInfra, row, `[Infra] Fixed & verified by ${clickerName}`);

    const nb = freezeMessage(payload.message.blocks, null,
      { isoIcon: ":white_check_mark:", isoText: "Approved", infraIcon: ":tada:", infraText: `Done — Fixed & Verified by <@${userClicker}>` });
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_ADMIN, ts: payload.message.ts, text: "Fixed & Done", blocks: nb });
    updateMainAdminMessage(":white_check_mark:", "Approved", ":tada:", `Done — Fixed & Verified by <@${userClicker}>`);

    updateUserStatus(":tada:", "Verified & Completed 🎉");

    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:tada: ${userTag} *All set!* Infra has fixed and verified your device. Thank you!`
    });

    cleanupProps();

  } else if (actionID === "infra_done") {
    safeSet(CONFIG.COL_INFRA_STATUS, "Done");
    appendNoteToInfra(sheetInfra, row, `[Infra] Verified & Done by ${clickerName}`);

    let targetMsgTS = null;
    let targetMsgBlocks = [];

    if (payload.message && payload.message.ts) {
      targetMsgTS = payload.message.ts;
      targetMsgBlocks = payload.message.blocks || [];
    } else {
      const storedVerifyTS = PropertiesService.getScriptProperties().getProperty(`VERIFY_MSG_TS_${row}`);
      if (storedVerifyTS) {
        targetMsgTS = storedVerifyTS;
        targetMsgBlocks = [
          {
            type: "section",
            text: { type: "mrkdwn", text: `:rocket: ${userTag} confirmed *Installation Done*.\n:point_right: ${getPicTag()} please verify on *Google Workspace Admin Console*.\n:id: Copy the *Device ID* from Workspace, then click the button below.` }
          },
          { type: "context", elements: [{ type: "mrkdwn", text: `:link: <${threadLink}|Go to User Thread>` }] }
        ];
      }
    }

    if (targetMsgTS && targetMsgBlocks.length) {
      const cleanedBlocks = JSON.parse(JSON.stringify(targetMsgBlocks)).map(b => {
        if (b.type === "section" && b.text && b.text.text) {
          b.text.text = b.text.text.split("\n").filter(line => !line.includes(":id:")).join("\n");
        }
        return b;
      });
      const nb = freezeMessage(cleanedBlocks, null,
        { isoIcon: ":white_check_mark:", isoText: "Approved", infraIcon: ":tada:", infraText: `Done — Verified by <@${userClicker}>` });
      callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_ADMIN, ts: targetMsgTS, text: "Done", blocks: nb });
    }

    updateMainAdminMessage(":white_check_mark:", "Approved", ":tada:", `Done — Verified by <@${userClicker}>`);
    updateUserStatus(":tada:", "Verified & Completed 🎉");

    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:tada: ${userTag} *All set!* Your device is fully verified and approved. Thank you!`
    });

    cleanupProps();

  } else if (actionID === "infra_error_reject" || actionID === "infra_cant_install") {
    const status = actionID === "infra_error_reject" ? "Reject" : "Can't Install";
    const icon = actionID === "infra_error_reject" ? ":no_entry:" : ":x:";
    safeSet(CONFIG.COL_INFRA_STATUS, status);
    appendNoteToInfra(sheetInfra, row, `[Infra] ${status} by ${clickerName}`);

    const nb = freezeMessage(payload.message.blocks, null,
      { isoIcon: ":white_check_mark:", isoText: "Approved", infraIcon: icon, infraText: `${status} — by <@${userClicker}>` });
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_ADMIN, ts: payload.message.ts, text: status, blocks: nb });
    updateMainAdminMessage(":white_check_mark:", "Approved", icon, `${status} — by <@${userClicker}>`);

    updateUserStatus(icon, status);

    const userMsg = actionID === "infra_cant_install"
      ? `:x: ${userTag} *Installation Not Supported.* Your device may be carrier-locked or unsupported. Please contact Infra Team for direct assistance.`
      : `:no_entry: ${userTag} *Support Update:* Infra has closed this request. Please reach out to Infra Team.`;
    callSlackAPI("chat.postMessage", { channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS, text: userMsg });

    cleanupProps();

  } else if (actionID === "android_select_device") {
    const parts = payload.actions[0].value.split("_"); // android_select_INDEX_row
    const deviceIndex = parseInt(parts[2]);
    const pendingJson = PropertiesService.getScriptProperties().getProperty(`ANDROID_PENDING_${row}`);
    if (!pendingJson) {
      Logger.log("android_select_device: no pending data for row " + row);
      return;
    }
    const devices = JSON.parse(pendingJson);
    if (!Number.isInteger(deviceIndex) || deviceIndex < 0 || deviceIndex >= devices.length) {
      Logger.log("android_select_device: invalid index " + deviceIndex);
      return;
    }
    const selected = devices[deviceIndex];
    try {
      const current = _listOwnedMobileDevices(email).filter(d =>
        d.resourceId === selected.resourceId && d.type === 'ANDROID' && d.status === 'PENDING'
        && String(d.deviceId || '').replace(/\s+/g, '') === selected.deviceId);
      if (current.length !== 1) throw new Error('Selected device is stale or no longer owned by requester');
      AdminDirectory.Mobiledevices.action({ action: "approve" }, CONFIG.CUSTOMER_ID, current[0].resourceId);
    } catch (e) {
      Logger.log("android_select_device: approve error: " + e);
      callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
        text: `:warning: ${userTag} Sorry, something went wrong. Infra team will verify manually.`
      });
      callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
        text: `:warning: Android approve API failed after user selected device (model: ${selected.model}). ${getPicTag()} please approve manually.`
      });
      return;
    }
    const autoDeviceId = String(selected.deviceId || "").replace(/\s+/g, "");
    sheetInfra.getRange(row, CONFIG.COL_DEVICE_ID).setValue(autoDeviceId);
    appendNoteToInfra(sheetInfra, row, `[Auto] Android device selected by user (${selected.model}) and approved — Device ID saved`);
    safeSet(CONFIG.COL_INFRA_STATUS, "Done");
    try { sheetISO && sheetISO.getRange(row, CONFIG.COL_ISO_STATUS).setValue("Approved"); } catch (e) {}
    updateMainAdminMessage(":white_check_mark:", "Approved", ":rocket:", "Device: Auto-approved via API");
    updateUserStatus(":tada:", "Verified & Completed");
    const nbSelect = freezeMessage(payload.message.blocks, `:white_check_mark: *${selected.model}* — confirmed by ${userTag}`);
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_SUPPORT, ts: payload.message.ts, text: "Device confirmed", blocks: nbSelect });
    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:tada: ${userTag} *All set!* Your device has been verified and approved. Thank you!`
    });
    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
      text: `:tada: Android device for ${userTag} *auto-approved* (user selected: ${selected.model}). Device ID saved. No action required.`
    });
    if (picName === "N/A") _safeSet(sheetInfra, row, CONFIG.COL_PIC, "Auto");
    cleanupProps();

  } else if (actionID === "infra_delete_skip") {
    // Infra confirmed manual deletion — skip API, proceed
    const deleteConflictRow = parseInt(PropertiesService.getScriptProperties().getProperty(`DELETE_CONFLICT_ROW_${row}`) || "0");

    try { sheetISO && sheetISO.getRange(row, CONFIG.COL_ISO_STATUS).setValue("Approved"); }
    catch (e) { Logger.log("infra_delete_skip: update ISO status error: " + e); }
    safeSet(CONFIG.COL_INFRA_STATUS, "Deleted");
    appendNoteToInfra(sheetInfra, row, `[Infra] Device manually deleted from Workspace by ${clickerName}`);

    if (deleteConflictRow > 0) {
      sheetInfra.getRange(deleteConflictRow, CONFIG.COL_INFRA_STATUS).setValue("Deleted");
      appendNoteToInfra(sheetInfra, deleteConflictRow,
        `[Infra] Device manually deleted from Workspace by ${clickerName} (delete request Row ${row})`);
    }

    const nbSkip = freezeMessage(payload.message.blocks, `:white_check_mark: *Deleted manually* by <@${userClicker}>`);
    callSlackAPI("chat.update", { channel: CONFIG.CHANNEL_ADMIN, ts: payload.message.ts, text: "Deleted", blocks: nbSkip });
    updateMainAdminMessage(":white_check_mark:", "Approved", ":wastebasket:", `Deleted manually — by <@${userClicker}>`);

    updateUserStatus(":tada:", "Done — Device removed from Workspace");
    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS,
      text: `:tada: ${userTag} Your device has been successfully deleted from Google Workspace. Thank you!`
    });
    cleanupProps();

  } else {
    Logger.log("handleLogicSync: Unhandled actionID: " + actionID);
  }
}


// ================= 5. FORM SUBMIT & PHÂN LOẠI =================
function processNewRequest(sheetISO, row) {
  if (!Number.isSafeInteger(row) || row < 2 || row > sheetISO.getLastRow()) return;
  const input = sheetISO.getRange(row, 1, 1, 22).getValues()[0];
  const os = String(input[CONFIG.COL_OS - 1] || '').trim().toLowerCase();
  const kind = String(input[CONFIG.COL_REQ_TYPE - 1] || '').trim().toLowerCase();
  if (!CONFIG.CUSTOMER_ID || !['ios', 'android'].includes(os)
      || !['new', 'new device', 'change', 'change device', 'delete', 'delete device'].includes(kind)
      || !String(input[CONFIG.COL_SERIAL - 1] || '').trim()
      || !/^[^@\s:]+@[^@\s:]+\.[^@\s:]+$/.test(String(input[CONFIG.COL_EMAIL - 1] || ''))) {
    Logger.log('Invalid form request: only supported demo request types and mobile OS are accepted');
    return;
  }
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log("processNewRequest: Could not acquire lock for row " + row);
    return;
  }

  try {
    const ssInfra = SpreadsheetApp.openById(CONFIG.INFRA_SHEET_ID);
    const sheetInfra = ssInfra.getSheetByName(CONFIG.INFRA_SHEET_NAME);
    const dbSheet = ssInfra.getSheetByName(CONFIG.DB_SHEET_NAME);

    const data = sheetISO.getRange(row, 1, 1, 16).getValues()[0];
    const email = data[CONFIG.COL_EMAIL - 1];
    const reqType = String(data[CONFIG.COL_REQ_TYPE - 1] || "");
    const reqTypeEn = reqType.includes("/") ? reqType.split("/").pop().trim() : reqType;
    const serial = String(data[CONFIG.COL_SERIAL - 1] || "").trim();
    const os = data[CONFIG.COL_OS - 1];
    const osVer = data[CONFIG.COL_OS_VER - 1];

    const existingReqCount = data[CONFIG.COL_REQ_COUNT - 1];
    if (Number(existingReqCount) > 0) {
      Logger.log(`processNewRequest: Row ${row} đã xử lý (reqCount=${existingReqCount}), bỏ qua.`);
      return;
    }

    const userID = findSlackID(dbSheet, email);
    const userTag = userID ? `<@${userID}>` : `\`${email}\``;
    if (userID) inviteUserToChannel(CONFIG.CHANNEL_SUPPORT, userID);

    const numRows = row - 2;
    let reqCount = 1, conflictRow = 0, activeSerial = "", activeOS = "", activeOSVer = "";

    if (numRows > 0) {
      const history = sheetISO.getRange(2, 1, numRows, 15).getValues();
      const infraHistory = sheetInfra.getRange(2, 1, numRows, 15).getValues();
      const myEmail = String(email).toLowerCase();

      for (let i = history.length - 1; i >= 0; i--) {
        if (String(history[i][CONFIG.COL_EMAIL - 1]).toLowerCase() !== myEmail) continue;

        const isoSt = String(history[i][CONFIG.COL_ISO_STATUS - 1] || "");
        if (isoSt !== "Reject") reqCount++;

        const infraSt = String(infraHistory[i][CONFIG.COL_INFRA_STATUS - 1] || "");
        const isActive = (isoSt === "Approved" && (infraSt === "Done" || infraSt === "In Progress"));
        if (isActive && !activeSerial) {
          activeSerial = String(history[i][CONFIG.COL_SERIAL - 1] || "").trim();
          activeOS = history[i][CONFIG.COL_OS - 1];
          activeOSVer = history[i][CONFIG.COL_OS_VER - 1];
          conflictRow = i + 2;
          // Không break: tiếp tục vòng lặp để đếm đủ reqCount
        }
      }
    }

    try { sheetISO.getRange(row, CONFIG.COL_REQ_COUNT).setValue(reqCount); }
    catch (e) { Logger.log("Set reqCount error: " + e); }

    const isoLink = `https://docs.google.com/spreadsheets/d/${CONFIG.ISO_SHEET_ID}/edit#gid=${CONFIG.ISO_SHEET_GID}&range=A${row}`;
    const infraLink = `https://docs.google.com/spreadsheets/d/${CONFIG.INFRA_SHEET_ID}/edit#gid=${CONFIG.INFRA_SHEET_GID}&range=A${row}`;

    const reqTypeLower = reqType.toLowerCase();
    const isDeleteDevice = reqTypeLower.includes("xóa") || reqTypeLower.includes("delete");
    let allowRequest = true, rejectReason = "", rejectDetail = "";
    let isChangeDevice = false;
    let isOldIOS = false;
    let swapAutoRemoveSuccess = false;
    let swapOldDeviceId = "";

    if (!isDeleteDevice && activeSerial) {
      if (activeSerial === serial) {
        allowRequest = false;
        rejectReason = "DUPLICATE_SERIAL";
        rejectDetail = `:warning: ${userTag} *Submission Notice:* This device (\`${maskSerial(serial)}\`) is already registered and active. No need to request again.`;
      } else {
        const isNew = reqTypeLower.includes("new") || reqTypeLower.includes("mới");
        const isChange = reqTypeLower.includes("change") || reqTypeLower.includes("thay đổi");

        if (isNew) {
          allowRequest = false;
          rejectReason = "POLICY_VIOLATION";
          rejectDetail = `:octagonal_sign: ${userTag} *Policy Notice:* You already have an active device (\`${maskSerial(activeSerial)}\`).\n:point_right: To switch devices, please submit a new request and select *"Change device"*.`;
        } else if (isChange) {
          allowRequest = true;
          isChangeDevice = true;
          isOldIOS = String(activeOS || "").toLowerCase().includes("ios");
          if (isOldIOS) {
            swapAutoRemoveSuccess = deleteIOSDeviceBySerial(email, activeSerial);
          } else {
            swapOldDeviceId = conflictRow > 0
              ? String(sheetInfra.getRange(conflictRow, CONFIG.COL_DEVICE_ID).getValue() || "").trim()
              : "";
            swapAutoRemoveSuccess = swapOldDeviceId ? deleteDeviceFromGWS(email, swapOldDeviceId) : false;
          }
          if (swapAutoRemoveSuccess) {
            sheetInfra.getRange(conflictRow, CONFIG.COL_INFRA_STATUS).setValue("Deleted");
            appendNoteToInfra(sheetInfra, conflictRow, `[Removed] Old device deleted from Workspace via API (Change request Row ${row})`);
            appendNoteToInfra(sheetInfra, row, `[Swap] Old device${activeSerial ? " (Serial: " + activeSerial + ")" : ""} auto-removed from Workspace via API`);
          }
          PropertiesService.getScriptProperties().setProperties({
            [`SWAP_SERIAL_${row}`]: activeSerial,
            [`SWAP_CONFLICT_ROW_${row}`]: String(conflictRow),
            [`SWAP_OS_${row}`]: String(activeOS || ""),
            [`SWAP_OS_VER_${row}`]: String(activeOSVer || "")
          });
          if (swapAutoRemoveSuccess) {
            PropertiesService.getScriptProperties().setProperty(`SWAP_REMOVED_${row}`, "true");
          }
        } else {
          allowRequest = false;
          rejectReason = "INVALID_TYPE";
          rejectDetail = `:no_entry: ${userTag} *Invalid Request Type.* Please select "New", "Change device", or "Xóa thiết bị/ Delete device".`;
        }
      }
    }

    if (!isDeleteDevice && !activeSerial) {
      const isChangeReq = reqTypeLower.includes("change") || reqTypeLower.includes("thay đổi");
      if (isChangeReq) {
        allowRequest = false;
        rejectReason = "NO_ACTIVE_DEVICE";
        rejectDetail = `:warning: ${userTag} *Submission Notice:* No active registered device found for your account.\n:point_right: Please submit a *New device* request instead.`;
      }
    }

    if (isDeleteDevice) {
      if (conflictRow === 0) {
        allowRequest = false;
        rejectReason = "NO_ACTIVE_DEVICE";
        rejectDetail = `:warning: ${userTag} *Submission Notice:* No active registered device found for your account.`;
      } else if (activeSerial && serial && activeSerial.toUpperCase() !== serial.toUpperCase()) {
        allowRequest = false;
        rejectReason = "SERIAL_MISMATCH";
        rejectDetail = `:warning: ${userTag} *Submission Notice:* Serial number does not match your registered device.\n:point_right: Your active device serial: \`${maskSerial(activeSerial)}\`. Please resubmit with the correct serial.`;
      }
    }

    if (!allowRequest) {
      try {
        sheetISO.getRange(row, CONFIG.COL_ISO_STATUS).setValue("Reject");
        sheetISO.getRange(row, CONFIG.COL_ISO_NOTE).setValue(rejectReason);
      } catch (e) { }
      try {
        sheetInfra.getRange(row, CONFIG.COL_INFRA_STATUS).setValue("Reject");
        _safeSet(sheetInfra, row, CONFIG.COL_PIC, "Auto");
        appendNoteToInfra(sheetInfra, row, `Auto-Rejected: ${rejectReason}`);
      } catch (e) { }

      callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_SUPPORT,
        text: rejectDetail,
        blocks: [{ type: "section", text: { type: "mrkdwn", text: rejectDetail } }]
      });
      callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_ADMIN,
        text: `:robot_face: Auto-Rejected: ${rejectReason}`,
        blocks: [
          {
            type: "section", text: {
              type: "mrkdwn", text:
                `:robot_face: *Auto-Rejected*\n:bust_in_silhouette: *User:* ${userTag}\n:1234: *Serial:* \`${serial}\`\n:no_entry_sign: *Reason:* ${rejectReason}`
            }
          },
          {
            type: "section", fields: [
              { type: "mrkdwn", text: `:open_file_folder: *ISO File:* <${isoLink}|Row ${row}>` },
              { type: "mrkdwn", text: `:open_file_folder: *Infra File:* <${infraLink}|Row ${row}>` }
            ]
          }
        ]
      });
      return;
    }

    // ════════════════════════════════════════════════════════
    // AUTO-DELETE FLOW — không cần ISO approve
    // ════════════════════════════════════════════════════════
    if (isDeleteDevice) {
      PropertiesService.getScriptProperties().setProperty(`DELETE_CONFLICT_ROW_${row}`, String(conflictRow));

      const isIOS = String(os || "").toLowerCase().includes("ios");
      const conflictDeviceId = conflictRow > 0
        ? String(sheetInfra.getRange(conflictRow, CONFIG.COL_DEVICE_ID).getValue() || "").trim()
        : "";

      const plEmailDel = String(sheetInfra.getRange(row, CONFIG.COL_PL_EMAIL).getValue() || "").trim();
      const plDisplayDel = plEmailDel || "N/A";

      const apiSuccess = isIOS
        ? deleteIOSDeviceBySerial(email, serial)
        : (conflictDeviceId ? deleteDeviceFromGWS(email, conflictDeviceId) : false);

      if (apiSuccess) {
        if (!sheetInfra) Logger.log(`ERROR: sheetInfra null — INFRA_SHEET_NAME="${CONFIG.INFRA_SHEET_NAME}"`);
        _safeSet(sheetInfra, row, CONFIG.COL_PIC, "Auto");
        try { sheetISO.getRange(row, CONFIG.COL_ISO_STATUS).setValue("Approved"); } catch (e) { Logger.log("Write ISO_STATUS error: " + e); }
        try { sheetInfra.getRange(row, CONFIG.COL_INFRA_STATUS).setValue("Deleted"); } catch (e) { Logger.log("Write INFRA_STATUS error (row=" + row + "): " + e); }
        appendNoteToInfra(sheetInfra, row, `[Auto] Device deleted from Workspace${isIOS ? " via serial" : " via Device ID"}`);
        if (conflictRow > 0) {
          sheetInfra.getRange(conflictRow, CONFIG.COL_INFRA_STATUS).setValue("Deleted");
          appendNoteToInfra(sheetInfra, conflictRow, `[Auto] Device deleted from Workspace (delete request Row ${row})`);
        }
        PropertiesService.getScriptProperties().deleteProperty(`DELETE_CONFLICT_ROW_${row}`);

        const respUserDelOk = callSlackAPI("chat.postMessage", {
          channel: CONFIG.CHANNEL_SUPPORT,
          text: `:tada: ${userTag} Your device has been removed from Google Workspace.`,
          blocks: [
            { type: "section", text: { type: "mrkdwn", text: `:tada: Hi ${userTag}, your device has been successfully removed from Google Workspace. Thank you!` } }
          ]
        });
        try {
          if (respUserDelOk && respUserDelOk.ok) sheetInfra.getRange(row, CONFIG.COL_USER_THREAD).setValue("'" + respUserDelOk.ts);
        } catch (e) { Logger.log("Save userThread (delete success) error: " + e); }
        const userTSDel = (respUserDelOk && respUserDelOk.ok) ? respUserDelOk.ts : "";
        const threadLinkDel = userTSDel
          ? `https://slack.com/archives/${CONFIG.CHANNEL_SUPPORT}/p${userTSDel.replace(".", "")}`
          : "#";
        callSlackAPI("chat.postMessage", {
          channel: CONFIG.CHANNEL_ADMIN,
          text: `Delete Device — Auto-completed`,
          blocks: [
            { type: "header", text: { type: "plain_text", text: "Delete Device Request", emoji: true } },
            { type: "section", text: { type: "mrkdwn", text: [
              `:small_orange_diamond: *User:* ${userTag} (Req No. ${reqCount})`,
              `:small_orange_diamond: *Email:* ${email}`,
              `:small_orange_diamond: *PL/LM Email:* ${plDisplayDel}`,
              `:small_orange_diamond: *OS:* ${os} ${osVer}`,
              `:small_orange_diamond: *Serial:* \`${serial}\``,
              `:small_orange_diamond: *ISO File:* <${isoLink}|Row ${row}>`,
              `:small_orange_diamond: *Infra File:* <${infraLink}|Row ${row}>`,
            ].join("\n") } },
            { type: "divider" },
            { type: "context", elements: [{ type: "mrkdwn", text:
              `:rocket: Device: Auto-removed via API  |  :busts_in_silhouette: <${threadLinkDel}|View User Thread>`
            }] },
          ]
        });
        return;
      }

      // Fail path — infra has manual work, assign PIC via counter
      const { picName: picNameDel, picTag: picTagDel } = _assignPIC(sheetInfra, row);
      const failReason = isIOS ? "Serial not found" : (!conflictDeviceId ? "Device ID not found" : "API Error");

      let userBlocks;
      if (isIOS) {
        userBlocks = [
          {
            type: "section", text: {
              type: "mrkdwn", text:
                `:warning: Hi ${userTag}, we couldn't find your device on Google Workspace.\n:point_right: Please check *Settings → General → About → Serial Number* and make sure it matches exactly.`
            }
          },
          { type: "divider" },
          {
            type: "actions", elements: [
              {
                type: "button", style: "primary", value: `ios_delete_retry_serial_${row}`, action_id: "pd_ios_delete_retry_serial",
                text: { type: "plain_text", text: ":arrows_counterclockwise: Re-enter Serial", emoji: true }
              }
            ]
          }
        ];
      } else {
        userBlocks = [
          {
            type: "section", text: {
              type: "mrkdwn", text:
                `:white_check_mark: Hi ${userTag}, your removal request has been received. Our Infra team will unregister your device from Google Workspace shortly.`
            }
          }
        ];
      }

      const deviceIdCellLink = !isIOS && conflictRow > 0
        ? `https://docs.google.com/spreadsheets/d/${CONFIG.INFRA_SHEET_ID}/edit?gid=${CONFIG.INFRA_SHEET_GID}#gid=${CONFIG.INFRA_SHEET_GID}&range=R${conflictRow}`
        : null;
      const adminFailNote = isIOS
        ? `:warning: *Auto-delete failed* — ${failReason}. User has been asked to re-enter serial.`
        : `:warning: *Auto-delete failed* — ${failReason}.${deviceIdCellLink ? `\n:id: <${deviceIdCellLink}|Device ID cell>` : ""}`;

      const respUserDel = callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_SUPPORT,
        text: isIOS ? `:warning: ${userTag} Please verify your serial number` : `:white_check_mark: ${userTag} Request received`,
        blocks: userBlocks
      });
      const threadLinkDelFail = (respUserDel && respUserDel.ok)
        ? `https://slack.com/archives/${CONFIG.CHANNEL_SUPPORT}/p${respUserDel.ts.replace(".", "")}`
        : "#";
      const respAdminDel = callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_ADMIN,
        text: `Delete Device Request — auto-delete failed`,
        blocks: [
          { type: "header", text: { type: "plain_text", text: "Delete Device Request", emoji: true } },
          { type: "section", text: { type: "mrkdwn", text: [
            `:small_orange_diamond: *User:* ${userTag} (Req No. ${reqCount})`,
            `:small_orange_diamond: *Email:* ${email}`,
            `:small_orange_diamond: *PL/LM Email:* ${plDisplayDel}`,
            `:small_orange_diamond: *OS:* ${os} ${osVer}`,
            `:small_orange_diamond: *Serial:* \`${serial}\``,
            `:small_orange_diamond: *ISO File:* <${isoLink}|Row ${row}>`,
            `:small_orange_diamond: *Infra File:* <${infraLink}|Row ${row}>`,
          ].join("\n") } },
          { type: "divider" },
          { type: "section", text: { type: "mrkdwn", text: adminFailNote } },
          { type: "divider" },
          { type: "context", elements: [{ type: "mrkdwn", text:
            `:warning: Device: Auto-remove failed — ${failReason}  |  :construction_worker: PIC: ${picNameDel}  |  :busts_in_silhouette: <${threadLinkDelFail}|View User Thread>`
          }] },
        ]
      });
      try {
        if (respUserDel && respUserDel.ok) sheetInfra.getRange(row, CONFIG.COL_USER_THREAD).setValue("'" + respUserDel.ts);
        if (respAdminDel && respAdminDel.ok) sheetInfra.getRange(row, CONFIG.COL_ADMIN_THREAD).setValue("'" + respAdminDel.ts);
      } catch (e) { Logger.log("Save threadTS (delete fail) error: " + e); }
      if (!isIOS && respAdminDel && respAdminDel.ok) {
        callSlackAPI("chat.postMessage", {
          channel: CONFIG.CHANNEL_ADMIN, thread_ts: respAdminDel.ts,
          text: `:point_right: ${picTagDel} please delete from *Workspace Admin Console* manually.`,
          blocks: [
            {
              type: "section", text: {
                type: "mrkdwn", text:
                  `:point_right: ${picTagDel} please delete from *Workspace Admin Console* manually (search by email: ${email}).`
              }
            },
            {
              type: "actions", elements: [
                {
                  type: "button", style: "primary", value: `infra_delete_skip_${row}`, action_id: "pd_infra_delete_skip",
                  text: { type: "plain_text", text: ":white_check_mark: Already deleted manually", emoji: true }
                }
              ]
            }
          ]
        });
      }
      return;
    }

    // Change Device fail: infra có button ngay → assign PIC, advance counter
    // New Device / Change Device success: chưa biết auto hay manual → không assign ở đây
    let picName = "", picTag = "";
    if (isChangeDevice && !swapAutoRemoveSuccess) {
      const assigned = _assignPIC(sheetInfra, row);
      picName = assigned.picName;
      picTag = assigned.picTag;
    }
    const plEmail = String(data[CONFIG.COL_PL_EMAIL - 1] || "").trim();
    const plDisplay = plEmail || "N/A";

    const respUser = callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_SUPPORT,
      text: `${userTag} :wave: Request Received`,
      blocks: [
        { type: "section", text: { type: "mrkdwn", text: `:wave: Hi ${userTag}, we have received your request. Please wait a moment.` } },
        { type: "divider" },
        {
          type: "section", fields: [{
            type: "mrkdwn", text: isChangeDevice
              ? (swapAutoRemoveSuccess
                ? `:hourglass_flowing_sand: *Status:* Please install Work Profile — see instructions below`
                : `:arrows_counterclockwise: *Status:* Infra is removing old device — please wait`)
              : `:hourglass_flowing_sand: *Status:* Please install Work Profile — see instructions below`
          }]
        }
      ]
    });
    if (respUser && !respUser.ok) Logger.log("processNewRequest: postMessage user error: " + respUser.error);

    const userThreadTSNew = (respUser && respUser.ok) ? respUser.ts : "";
    const threadLinkNew = userThreadTSNew
      ? `https://slack.com/archives/${CONFIG.CHANNEL_SUPPORT}/p${userThreadTSNew.replace(".", "")}`
      : "#";

    const _commonInfoText = [
      `:small_orange_diamond: *User:* ${userTag} (Req No. ${reqCount})`,
      `:small_orange_diamond: *Email:* ${email}`,
      `:small_orange_diamond: *PL/LM Email:* ${plDisplay}`,
      `:small_orange_diamond: *OS:* ${os} ${osVer}`,
      `:small_orange_diamond: *Serial:* \`${serial}\``,
      `:small_orange_diamond: *ISO File:* <${isoLink}|Row ${row}>`,
      `:small_orange_diamond: *Infra File:* <${infraLink}|Row ${row}>`,
    ].join("\n");

    let adminBlocks;
    if (isChangeDevice) {
      if (swapAutoRemoveSuccess) {
        adminBlocks = [
          { type: "header", text: { type: "plain_text", text: "Device Change Request", emoji: true } },
          { type: "section", text: { type: "mrkdwn", text: _commonInfoText } },
          { type: "divider" },
          {
            type: "section", text: {
              type: "mrkdwn", text:
                `:white_check_mark: *Old Device (Auto-Removed):*\n:small_orange_diamond: *OS:* ${activeOS} ${activeOSVer}\n:small_orange_diamond: *Serial:* \`${activeSerial}\``
            }
          },
          { type: "divider" },
          {
            type: "context", elements: [{ type: "mrkdwn", text:
              `:rocket: Device: Auto-removed via API  |  :white_circle: Infra: Pending  |  :busts_in_silhouette: <${threadLinkNew}|View User Thread>`
            }]
          },
        ];
      } else {
        const autoRemoveFailReason = isOldIOS
          ? "API Error"
          : (!swapOldDeviceId ? "Device ID not found" : "API Error — possibly incorrect Device ID");
        const deviceIdCellLink = !isOldIOS && conflictRow > 0
          ? `https://docs.google.com/spreadsheets/d/${CONFIG.INFRA_SHEET_ID}/edit?gid=${CONFIG.INFRA_SHEET_GID}#gid=${CONFIG.INFRA_SHEET_GID}&range=R${conflictRow}`
          : null;
        adminBlocks = [
          { type: "header", text: { type: "plain_text", text: "Device Change Request", emoji: true } },
          { type: "section", text: { type: "mrkdwn", text: _commonInfoText } },
          { type: "divider" },
          {
            type: "section", text: {
              type: "mrkdwn", text:
                `:warning: *Auto-remove failed* — ${autoRemoveFailReason}\n:point_right: ${picTag} please remove old device${activeSerial ? ` (\`${activeSerial}\`)` : ""} from *Workspace Admin Console* manually.${deviceIdCellLink ? `\n:id: <${deviceIdCellLink}|Device ID cell>` : ""}`
            }
          },
          { type: "divider" },
          {
            type: "context", elements: [{ type: "mrkdwn", text:
              `:warning: Infra: Manual action required  |  :construction_worker: PIC: ${picName}  |  :warning: Device: Manual removal required  |  :busts_in_silhouette: <${threadLinkNew}|View User Thread>`
            }]
          },
          {
            type: "actions", elements: [
              { type: "button", style: "primary", value: `swap_removed_skip_${row}`, action_id: "pd_swap_removed_skip", text: { type: "plain_text", text: "✅ Already deleted manually", emoji: true } },
            ]
          },
        ];
      }
    } else {
      adminBlocks = [
        { type: "header", text: { type: "plain_text", text: "New Device Request", emoji: true } },
        { type: "section", text: { type: "mrkdwn", text: _commonInfoText } },
        { type: "divider" },
        {
          type: "context", elements: [{ type: "mrkdwn", text:
            `:white_circle: Infra: Pending  |  :busts_in_silhouette: <${threadLinkNew}|View User Thread>`
          }]
        },
      ];
    }

    const respAdmin = callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN,
      text: isChangeDevice ? `:arrows_counterclockwise: Device Change Request`
        : isDeleteDevice ? `:wastebasket: Delete Device Request`
          : `:shield: New Device Request`,
      blocks: adminBlocks
    });
    if (respAdmin && !respAdmin.ok) Logger.log("processNewRequest: postMessage admin error: " + respAdmin.error);

    try {
      if (respUser && respUser.ok) sheetInfra.getRange(row, CONFIG.COL_USER_THREAD).setValue("'" + respUser.ts);
      if (respAdmin && respAdmin.ok) sheetInfra.getRange(row, CONFIG.COL_ADMIN_THREAD).setValue("'" + respAdmin.ts);
    } catch (e) { Logger.log("Save threadTS error: " + e); }

    // Auto-proceed: send user install guide immediately (no ISO approval step)
    if (!isDeleteDevice && userThreadTSNew && (!isChangeDevice || swapAutoRemoveSuccess)) {
      const guideLink = getGuideLinkFast(os);
      const introText = `:star2: *Your request has been received!*\n:point_right: Please install Work Profile using this guide: <${guideLink}|Instruction Guide>.\n:point_down: *Select your status below when done:*`;
      callSlackAPI("chat.postMessage", {
        channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTSNew,
        text: `${userTag} Please install Work Profile`,
        blocks: _buildUserActionBlocks(row, userTag, introText)
      });
    }

  } finally {
    lock.releaseLock();
  }
}


// ================= 6. HÀM PHỤ TRỢ =================

function _safeSet(sheetInfra, row, col, val) {
  try { sheetInfra.getRange(row, col).setValue(typeof val === 'string' && /^[=+@-]/.test(val) ? "'" + val : val); }
  catch (e) { Logger.log(`safeSet(row=${row}, col=${col}): ` + e); }
}

function _assignPIC(sheetInfra, row) {
  const props = PropertiesService.getScriptProperties();
  const rawCounter = Number(props.getProperty('PIC_COUNTER') || '0');
  const counter = Number.isSafeInteger(rawCounter) && rawCounter >= 0 ? rawCounter : 0;
  if (!CONFIG.PIC_LIST.length) throw new Error('PIC_LIST must not be empty');
  const picName = CONFIG.PIC_LIST[counter % CONFIG.PIC_LIST.length];
  props.setProperty('PIC_COUNTER', String(counter + 1));
  _safeSet(sheetInfra, row, CONFIG.COL_PIC, picName);
  const picTag = CONFIG.PIC_MAPPING[picName] ? `<@${CONFIG.PIC_MAPPING[picName]}>` : picName;
  return { picName, picTag };
}

function _cleanupProps(row) {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty(`SWAP_CONFLICT_ROW_${row}`);
  props.deleteProperty(`SWAP_SERIAL_${row}`);
  props.deleteProperty(`SWAP_OS_${row}`);
  props.deleteProperty(`SWAP_OS_VER_${row}`);
  props.deleteProperty(`SWAP_REMOVED_${row}`);
  props.deleteProperty(`SWAP_POSTED_${row}`);
  props.deleteProperty(`VERIFY_MSG_TS_${row}`);
  props.deleteProperty(`DELETE_DEVICE_ID_${row}`);
  props.deleteProperty(`DELETE_CONFLICT_ROW_${row}`);
  props.deleteProperty(`ANDROID_PENDING_${row}`);
  props.deleteProperty(`ERROR_MSG_TS_${row}`);
}

function _updateUserStatus(userThreadTS, userTag, icon, text) {
  if (!userThreadTS) return;
  const resp = callSlackAPI("chat.update", {
    channel: CONFIG.CHANNEL_SUPPORT, ts: userThreadTS, text: "Status Update",
    blocks: [
      { type: "section", text: { type: "mrkdwn", text: `:wave: Hi ${userTag}, here is your request update:` } },
      { type: "divider" },
      { type: "section", fields: [{ type: "mrkdwn", text: `${icon} *Status:* ${text}` }] }
    ]
  });
  if (resp && !resp.ok) Logger.log("updateUserStatus error: " + resp.error);
}

function _updateMainAdminMessage(adminThreadTS, isoIcon, isoText, infraIcon, infraText) {
  if (!adminThreadTS) return;
  const history = callSlackAPI("conversations.history", {
    channel: CONFIG.CHANNEL_ADMIN, latest: adminThreadTS, limit: 1, inclusive: true
  });
  if (!history || !history.ok || !history.messages || !history.messages[0]) return;
  const mainBlocks = history.messages[0].blocks;
  if (!mainBlocks) return;
  const updated = JSON.parse(JSON.stringify(mainBlocks));
  _applyStatusToBlocks(updated, isoIcon, isoText, infraIcon, infraText);
  callSlackAPI("chat.update", {
    channel: CONFIG.CHANNEL_ADMIN, ts: adminThreadTS,
    text: `${infraIcon} Infra: ${infraText}`,
    blocks: updated
  });
}

// Shared helper: update status in blocks — supports both context-block (new) and section-fields (legacy) format
function _applyStatusToBlocks(blocks, isoIcon, isoText, infraIcon, infraText) {
  // New format: context block with plain "ISO:" / "Infra:" text
  for (const block of blocks) {
    if (block.type === "context" && block.elements && block.elements[0]) {
      const txt = block.elements[0].text || "";
      if (txt.includes("ISO:")) {
        const threadMatch = txt.match(/:busts_in_silhouette:[^\n]*/);
        const picMatch    = txt.match(/:construction_worker:[^|]*/);
        let suffix = "";
        if (picMatch)    suffix += "  |  " + picMatch[0].trim();
        if (threadMatch) suffix += "  |  " + threadMatch[0].trim();
        block.elements[0].text = `${isoIcon} ISO: ${isoText}  |  ${infraIcon} ${infraText}${suffix}`;
        return;
      } else if (txt.includes("Infra:")) {
        const threadMatch = txt.match(/:busts_in_silhouette:[^\n]*/);
        const picMatch    = txt.match(/:construction_worker:[^|]*/);
        let suffix = "";
        if (picMatch)    suffix += "  |  " + picMatch[0].trim();
        if (threadMatch) suffix += "  |  " + threadMatch[0].trim();
        block.elements[0].text = `${isoIcon} Infra: ${isoText}  |  ${infraIcon} ${infraText}${suffix}`;
        return;
      }
    }
  }
  // Legacy format: section with fields containing "*ISO:*" / "*Infra:*"
  for (const block of blocks) {
    if (block.type === "section" && Array.isArray(block.fields)) {
      const hasStatus = block.fields.some(f =>
        f.text && (f.text.includes("*ISO:*") || f.text.includes("*Infra:*"))
      );
      if (hasStatus) {
        block.fields = block.fields.map(f => {
          if (f.text && f.text.includes("*ISO:*"))
            return { type: "mrkdwn", text: `${isoIcon} *ISO:* ${isoText}` };
          if (f.text && f.text.includes("*Infra:*"))
            return { type: "mrkdwn", text: `${infraIcon} *Infra:* ${infraText}` };
          return f;
        });
        return;
      }
    }
  }
}

function _buildUserActionBlocks(row, userTag, introText) {
  return [
    { type: "section", text: { type: "mrkdwn", text: introText } },
    {
      type: "actions", elements: [
        {
          type: "button", text: { type: "plain_text", text: ":white_check_mark: Installed (Verify)", emoji: true },
          style: "primary", value: `user_done_${row}`, action_id: "pd_user_done"
        },
        {
          type: "button", text: { type: "plain_text", text: ":warning: Error / Failed", emoji: true },
          style: "danger", value: `user_error_${row}`, action_id: "pd_user_error"
        },
        {
          type: "button", text: { type: "plain_text", text: ":no_entry_sign: Cancel Request", emoji: true },
          value: `user_cancel_${row}`, action_id: "pd_user_cancel"
        }
      ]
    }
  ];
}

// statusFields (optional): { isoIcon, isoText, infraIcon, infraText }
function freezeMessage(originalBlocks, contextText, statusFields) {
  const nb = JSON.parse(JSON.stringify(originalBlocks));
  if (nb.length && nb[nb.length - 1].type === "actions") nb.pop();
  if (statusFields) {
    _applyStatusToBlocks(nb, statusFields.isoIcon, statusFields.isoText, statusFields.infraIcon, statusFields.infraText);
  }
  if (contextText) nb.push({ type: "context", elements: [{ type: "mrkdwn", text: contextText }] });
  return nb;
}

function appendNoteToInfra(sheetInfra, r, text) {
  try {
    const cell = sheetInfra.getRange(r, CONFIG.COL_INFRA_NOTE);
    const existing = cell.getValue();
    const ts = Utilities.formatDate(new Date(), "Asia/Ho_Chi_Minh", "yyyy-MM-dd HH:mm");
    const entry = `[${ts}] ${text}`;
    cell.setValue(existing ? existing + "\n" + entry : entry);
  } catch (e) { Logger.log(`appendNoteToInfra(row=${r}): ` + e); }
}


function maskSerial(serial) {
  if (serial === null || serial === undefined || serial === '') return "Unknown";
  serial = String(serial);
  if (serial.length <= 4) return "****";
  return serial.substring(0, Math.ceil(serial.length / 2)) + "***";
}

function inviteUserToChannel(channelID, userID) {
  try {
    const resp = callSlackAPI("conversations.invite", { channel: channelID, users: userID });
    if (resp && !resp.ok && resp.error !== "already_in_channel") {
      Logger.log("inviteUserToChannel error: " + resp.error);
    }
  } catch (e) { Logger.log("inviteUserToChannel exception: " + e); }
}

function getGuideLinkFast(osName) {
  const gid = CONFIG.GUIDE_GIDS[osName] || "0";
  return `https://docs.google.com/spreadsheets/d/${CONFIG.GUIDE_SHEET_ID}/edit#gid=${gid}`;
}

function findSlackID(dbSheet, email) {
  if (!email) return null;
  const key = "SLACK_ID_" + String(email).trim().toLowerCase()
    .replace(/@/g, "_at_").replace(/\./g, "_dot_");
  const cache = CacheService.getScriptCache();
  const cached = cache.get(key);
  if (cached) return cached === "NOT_FOUND" ? null : cached;

  // 1. DB sheet lookup (fast path)
  if (dbSheet) {
    try {
      const lastRow = dbSheet.getLastRow();
      if (lastRow >= 2) {
        const data = dbSheet.getRange(2, 2, lastRow - 1, 2).getValues();
        for (const row of data) {
          if (String(row[0]).trim().toLowerCase() === String(email).trim().toLowerCase()) {
            const slackID = String(row[1]).trim();
            if (slackID) {
              cache.put(key, slackID, 21600);
              return slackID;
            }
          }
        }
      }
    } catch (e) { Logger.log("findSlackID DB error: " + e); }
  }

  // 2. Fallback: Slack users.lookupByEmail (requires users:read.email scope on bot)
  try {
    const res = UrlFetchApp.fetch(
      "https://slack.com/api/users.lookupByEmail?email=" + encodeURIComponent(String(email).trim()),
      { method: "get", headers: { "Authorization": "Bearer " + CONFIG.SLACK_BOT_TOKEN }, muteHttpExceptions: true }
    );
    const resp = JSON.parse(res.getContentText());
    if (resp && resp.ok && resp.user && resp.user.id) {
      Logger.log("findSlackID: found via Slack API for " + email);
      cache.put(key, resp.user.id, 21600);
      return resp.user.id;
    }
    if (resp && !resp.ok) Logger.log("findSlackID API: " + resp.error + " | " + email);
  } catch (e) { Logger.log("findSlackID API fallback error: " + e); }

  cache.put(key, "NOT_FOUND", 3600);
  return null;
}

function findNameBySlackID(dbSheet, slackID) {
  if (!slackID) return null;
  const key = "SLACK_NAME_" + String(slackID).trim();
  const cache = CacheService.getScriptCache();
  const cached = cache.get(key);
  if (cached) return cached === "NOT_FOUND" ? null : cached;
  if (!dbSheet) return null;
  try {
    const lastRow = dbSheet.getLastRow();
    if (lastRow < 2) return null;
    // Cột A = tên (index 0), Cột B = email (index 1), Cột C = Slack ID (index 2)
    const data = dbSheet.getRange(2, 1, lastRow - 1, 3).getValues();
    for (const row of data) {
      if (String(row[2]).trim() === String(slackID).trim()) {
        const name = String(row[0]).trim();
        if (name) {
          cache.put(key, name, 21600);
          return name;
        }
      }
    }
  } catch (e) { Logger.log("findNameBySlackID error: " + e); }
  cache.put(key, "NOT_FOUND", 3600);
  return null;
}

function handleSaveRejectReason(data) {
  const row = parseInt(data.row);
  const actionId = data.action_id;
  const reason = (data.reason || "").trim();
  const messageTSRaw = String(data.message_ts || "");
  const channelId = String(data.channel || CONFIG.CHANNEL_ADMIN);
  const userClicker = String(data.user_id || "");

  const ssInfra = SpreadsheetApp.openById(CONFIG.INFRA_SHEET_ID);
  const sheetInfra = ssInfra.getSheetByName(CONFIG.INFRA_SHEET_NAME);
  const dbSheet = ssInfra.getSheetByName(CONFIG.DB_SHEET_NAME);

  const clickerName = findNameBySlackID(dbSheet, userClicker) || `<@${userClicker}>`;
  const infraRow = sheetInfra.getRange(row, 1, 1, 22).getValues()[0];

  const email = infraRow[CONFIG.COL_EMAIL - 1];
  const ownerID = findSlackID(dbSheet, email);
  const userTag = ownerID ? `<@${ownerID}>` : `\`${email}\``;

  const rawUserThread = infraRow[CONFIG.COL_USER_THREAD - 1];
  const rawAdminThread = infraRow[CONFIG.COL_ADMIN_THREAD - 1];
  const userThreadTS = rawUserThread ? String(rawUserThread).replace(/'/g, "").trim() : "";
  const adminThreadTS = rawAdminThread ? String(rawAdminThread).replace(/'/g, "").trim() : "";

  const reasonSuffix = reason ? `: ${reason}` : "";
  const reasonBlock = reason ? `\n:speech_balloon: *Reason:* ${reason}` : "";
  const ts = Utilities.formatDate(new Date(), "Asia/Ho_Chi_Minh", "yyyy-MM-dd HH:mm");

  const safeSet = (col, val) => _safeSet(sheetInfra, row, col, val);

  // Get current blocks của message cần freeze
  let currentBlocks = [];
  if (actionId === "user_cancel") {
    const hist = callSlackAPI("conversations.history", {
      channel: channelId, latest: messageTSRaw, limit: 1, inclusive: true
    });
    if (hist && hist.ok && hist.messages && hist.messages[0]) {
      currentBlocks = hist.messages[0].blocks || [];
    }
  } else {
    // Thread reply: tìm trong conversations.replies của admin thread
    if (adminThreadTS) {
      const hist = callSlackAPI("conversations.replies", {
        channel: channelId, ts: adminThreadTS, limit: 200
      });
      if (hist && hist.ok && hist.messages) {
        const msg = hist.messages.find(m => m.ts === messageTSRaw);
        if (msg) currentBlocks = msg.blocks || [];
      }
    }
  }

  const updateUserStatusLocal = (icon, statusText) => _updateUserStatus(userThreadTS, userTag, icon, statusText);
  const updateMainAdminLocal = (isoIcon, isoText, infraIcon, infraText) => _updateMainAdminMessage(adminThreadTS, isoIcon, isoText, infraIcon, infraText);

  if (actionId === "infra_error_reject" || actionId === "infra_cant_install") {
    const status = actionId === "infra_error_reject" ? "Reject" : "Can't Install";
    const icon = actionId === "infra_error_reject" ? ":no_entry:" : ":x:";

    safeSet(CONFIG.COL_INFRA_STATUS, status);
    appendNoteToInfra(sheetInfra, row, `[Infra] ${status} by ${clickerName}${reasonSuffix}`);

    const nb = freezeMessage(currentBlocks, `${icon} Marked *${status}* by <@${userClicker}>${reasonBlock}`,
      { isoIcon: ":white_check_mark:", isoText: "Approved", infraIcon: icon, infraText: `${status} — by <@${userClicker}>` });
    callSlackAPI("chat.update", { channel: channelId, ts: messageTSRaw, text: status, blocks: nb });

    updateMainAdminLocal(":white_check_mark:", "Approved", icon, `${status} — by <@${userClicker}>`);
    updateUserStatusLocal(icon, status);

    const userMsg = actionId === "infra_cant_install"
      ? `:x: ${userTag} *Installation Not Supported.*${reasonBlock}\n:point_right: Your device may be carrier-locked or unsupported. Please contact Infra Team for direct assistance.`
      : `:no_entry: ${userTag} *Support Update:* Infra has closed this request.${reasonBlock}\n:point_right: Please reach out to Infra Team.`;
    callSlackAPI("chat.postMessage", { channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS, text: userMsg });

    _cleanupProps(row);
  } else if (actionId === "user_cancel") {
    if (!ownerID || userClicker !== ownerID) {
      callSlackAPI("chat.postEphemeral", {
        channel: channelId, user: userClicker,
        text: `:no_entry_sign: *Access Denied:* You are not authorized to cancel this request.`
      });
      return;
    }

    safeSet(CONFIG.COL_INFRA_STATUS, "Cancel");
    appendNoteToInfra(sheetInfra, row, `[User] Cancelled request${reasonSuffix}`);

    const nb = freezeMessage(currentBlocks, `:no_entry_sign: *Cancelled* by ${userTag}`);
    callSlackAPI("chat.update", { channel: channelId, ts: messageTSRaw, text: "Cancelled", blocks: nb });

    updateUserStatusLocal(":no_entry_sign:", "Cancelled by User");
    updateMainAdminLocal(":white_check_mark:", "Approved", ":no_entry_sign:", "Cancelled by User");

    const userMsg = reason
      ? `:no_entry_sign: ${userTag} Request Cancelled.\n:speech_balloon: *Reason:* ${reason}\nSubmit a new request anytime you need.`
      : `:no_entry_sign: ${userTag} Request Cancelled. Submit a new request anytime you need.`;
    callSlackAPI("chat.postMessage", { channel: CONFIG.CHANNEL_SUPPORT, thread_ts: userThreadTS, text: userMsg });

    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
      text: `:no_entry_sign: ${userTag} cancelled the request.${reasonBlock}`
    });

  } else {
    Logger.log("handleSaveRejectReason: Unhandled actionId: " + actionId);
  }
}

function _listOwnedMobileDevices(email) {
  if (typeof email !== 'string' || !/^[^@\s:]+@[^@\s:]+\.[^@\s:]+$/.test(email.trim()) || !CONFIG.CUSTOMER_ID) {
    throw new Error('Invalid customer or email');
  }
  const owner = email.trim().toLowerCase();
  const devices = [];
  const seen = new Set();
  let pageToken = '';
  do {
    const result = AdminDirectory.Mobiledevices.list(CONFIG.CUSTOMER_ID, {
      query: 'email:' + owner, projection: 'FULL', maxResults: CONFIG.GWS_MAX_RESULTS,
      ...(pageToken ? { pageToken } : {})
    });
    if (!result || typeof result !== 'object' || Array.isArray(result)
        || result.error || (result.mobiledevices !== undefined && !Array.isArray(result.mobiledevices))) {
      throw new Error('Invalid mobile device response');
    }
    for (const device of (result.mobiledevices || [])) {
      // Never rely on a search query alone to establish ownership.
      if (device && Array.isArray(device.email) && device.email.some(e => typeof e === 'string' && e.trim().toLowerCase() === owner)) {
        devices.push(device);
      }
    }
    if (result.nextPageToken !== undefined && typeof result.nextPageToken !== 'string') throw new Error('Invalid page token');
    pageToken = result.nextPageToken || '';
    if (pageToken && seen.has(pageToken)) throw new Error('Repeated page token');
    if (pageToken) seen.add(pageToken);
    if (seen.size > 100) throw new Error('Too many pages');
  } while (pageToken);
  return devices;
}

function deleteIOSDeviceBySerial(email, serial) {
  if (typeof serial !== 'string' || !serial.trim()) return false;
  try {
    const matches = _listOwnedMobileDevices(email).filter(d =>
      d.type === 'IOS_SYNC' && String(d.serialNumber || '').trim().toUpperCase() === serial.trim().toUpperCase());
    if (matches.length !== 1 || !matches[0].resourceId) return false;
    AdminDirectory.Mobiledevices.remove(CONFIG.CUSTOMER_ID, matches[0].resourceId);
    return true;
  } catch (_) { Logger.log('iOS delete failed; manual review required'); }
  return false;
}

function handleIOSDeleteSerialRetry(row, newSerial, submitterId) {
  if (!Number.isSafeInteger(row) || row < 2 || typeof newSerial !== 'string' || !newSerial.trim()) {
    Logger.log("handleIOSDeleteSerialRetry: missing row or serial");
    return;
  }

  const ssInfra = SpreadsheetApp.openById(CONFIG.INFRA_SHEET_ID);
  const sheetInfra = ssInfra.getSheetByName(CONFIG.INFRA_SHEET_NAME);
  const dbSheet = ssInfra.getSheetByName(CONFIG.DB_SHEET_NAME);

  const infraRow = sheetInfra.getRange(row, 1, 1, 22).getValues()[0];
  const email = String(infraRow[CONFIG.COL_EMAIL - 1] || "").trim();
  const userThreadTS = String(infraRow[CONFIG.COL_USER_THREAD - 1] || "").replace(/'/g, "").trim();
  const adminThreadTS = String(infraRow[CONFIG.COL_ADMIN_THREAD - 1] || "").replace(/'/g, "").trim();
  const picName = String(infraRow[CONFIG.COL_PIC - 1] || "N/A");
  const ownerID = findSlackID(dbSheet, email);
  const userTag = ownerID ? `<@${ownerID}>` : `\`${email}\``;
  const picTag = CONFIG.PIC_MAPPING[picName] ? `<@${CONFIG.PIC_MAPPING[picName]}>` : picName;
  if (!ownerID || submitterId !== ownerID) return;
  const conflictRow = parseInt(PropertiesService.getScriptProperties().getProperty(`DELETE_CONFLICT_ROW_${row}`) || "0");

  // Update serial in ISO sheet for audit trail
  try {
    SpreadsheetApp.openById(CONFIG.ISO_SHEET_ID)
      .getSheetByName(CONFIG.ISO_SHEET_NAME)
      .getRange(row, CONFIG.COL_SERIAL).setValue(newSerial);
  } catch (e) { Logger.log("handleIOSDeleteSerialRetry: update ISO serial error: " + e); }
  appendNoteToInfra(sheetInfra, row, `[User] Serial corrected to ${maskSerial(newSerial)} — retrying delete`);

  const apiSuccess = deleteIOSDeviceBySerial(email, newSerial);

  if (apiSuccess) {
    try {
      SpreadsheetApp.openById(CONFIG.ISO_SHEET_ID)
        .getSheetByName(CONFIG.ISO_SHEET_NAME)
        .getRange(row, CONFIG.COL_ISO_STATUS).setValue("Approved");
    } catch (e) { Logger.log("handleIOSDeleteSerialRetry: update ISO status error: " + e); }
    sheetInfra.getRange(row, CONFIG.COL_INFRA_STATUS).setValue("Deleted");
    appendNoteToInfra(sheetInfra, row, `[Auto] iOS device deleted via API after serial correction`);
    if (conflictRow > 0) {
      sheetInfra.getRange(conflictRow, CONFIG.COL_INFRA_STATUS).setValue("Deleted");
      appendNoteToInfra(sheetInfra, conflictRow, `[Auto] Device deleted via API (delete request Row ${row})`);
    }
    if (userThreadTS) {
      callSlackAPI("chat.update", {
        channel: CONFIG.CHANNEL_SUPPORT, ts: userThreadTS, text: "Done",
        blocks: [
          { type: "section", text: { type: "mrkdwn", text: `:tada: Hi ${userTag}, your device has been successfully removed from Google Workspace. Thank you!` } }
        ]
      });
    }
    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
      text: `:tada: iOS device deleted successfully after user corrected serial.`
    });
    PropertiesService.getScriptProperties().deleteProperty(`DELETE_CONFLICT_ROW_${row}`);

  } else {
    // Still fail — escalate to Infra
    if (userThreadTS) {
      callSlackAPI("chat.update", {
        channel: CONFIG.CHANNEL_SUPPORT, ts: userThreadTS, text: "In Progress",
        blocks: [
          {
            type: "section", text: {
              type: "mrkdwn", text:
                `:white_check_mark: Hi ${userTag}, thank you for confirming. Our Infra team will manually remove your device from Google Workspace.`
            }
          }
        ]
      });
    }
    callSlackAPI("chat.postMessage", {
      channel: CONFIG.CHANNEL_ADMIN, thread_ts: adminThreadTS,
      text: `:warning: iOS delete failed after serial retry — manual action required`,
      blocks: [
        {
          type: "section", text: {
            type: "mrkdwn", text:
              `:warning: *iOS delete failed* after user corrected serial (\`${maskSerial(newSerial)}\`).\n:point_right: ${picTag} please delete from *Workspace Admin Console* manually (search by email: ${email}).`
          }
        },
        {
          type: "actions", elements: [
            {
              type: "button", style: "primary", value: `infra_delete_skip_${row}`, action_id: "pd_infra_delete_skip",
              text: { type: "plain_text", text: ":white_check_mark: Already deleted manually", emoji: true }
            }
          ]
        }
      ]
    });
  }
}

function deleteDeviceFromGWS(email, deviceId) {
  try {
    const resourceId = findResourceIdByDeviceId(email, deviceId);
    if (!resourceId) {
      Logger.log(`deleteDeviceFromGWS: resourceId not found for email=${email}`);
      return false;
    }
    AdminDirectory.Mobiledevices.remove(CONFIG.CUSTOMER_ID, resourceId);
    Logger.log(`deleteDeviceFromGWS: SUCCESS | email=${email}`);
    return true;
  } catch (e) {
    Logger.log("deleteDeviceFromGWS error: " + e);
    return false;
  }
}

function findResourceIdByDeviceId(email, deviceId) {
  if (typeof deviceId !== 'string' || !deviceId.trim()) return null;
  const cleanId = deviceId.replace(/\s+/g, '');
  try {
    const matches = _listOwnedMobileDevices(email).filter(d =>
      ['ANDROID', 'IOS_SYNC'].includes(d.type) && String(d.deviceId || '').replace(/\s+/g, '') === cleanId);
    return matches.length === 1 && matches[0].resourceId ? matches[0].resourceId : null;
  } catch (_) { Logger.log('Device lookup failed; manual review required'); return null; }
}

function approveAndroidDevice(email) {
  try {
    const pending = _listOwnedMobileDevices(email).filter(d => d.type === 'ANDROID' && d.status === 'PENDING');
    if (pending.some(d => !d.resourceId || !d.deviceId)) return { count: 0, error: true };
    if (pending.length > 1) return {
      count: pending.length,
      devices: pending.map(d => ({ resourceId: d.resourceId, deviceId: String(d.deviceId).replace(/\s+/g, ''), model: d.model || 'Unknown' }))
    };
    if (!pending.length) return { count: 0 };
    AdminDirectory.Mobiledevices.action({ action: 'approve' }, CONFIG.CUSTOMER_ID, pending[0].resourceId);
    return { count: 1, deviceId: String(pending[0].deviceId).replace(/\s+/g, '') };
  } catch (_) { Logger.log('Android approve failed; manual review required'); return { count: 0, error: true }; }
}

function approveIOSDevice(email, serial) {
  if (typeof serial !== 'string' || !serial.trim()) return null;
  try {
    const matches = _listOwnedMobileDevices(email).filter(d =>
      d.type === 'IOS_SYNC' && String(d.serialNumber || '').trim().toUpperCase() === serial.trim().toUpperCase());
    if (matches.length !== 1 || !matches[0].resourceId || !matches[0].deviceId) return null;
    const d = matches[0];
    if (!['PENDING', 'APPROVED'].includes(d.status)) return null;
    if (d.status === 'PENDING') AdminDirectory.Mobiledevices.action({ action: 'approve' }, CONFIG.CUSTOMER_ID, d.resourceId);
    return { deviceId: String(d.deviceId).replace(/\s+/g, ''), alreadyApproved: d.status === 'APPROVED' };
  } catch (_) { Logger.log('iOS approve failed; manual review required'); return null; }
}

function replaceActionButton(blocks, newButton) {
  const updated = JSON.parse(JSON.stringify(blocks));
  for (const block of updated) {
    if (block.type === "actions") {
      block.elements = [newButton];
      break;
    }
  }
  return updated;
}

function callSlackAPI(endpoint, payload) {
  try {
    if (endpoint === "chat.postMessage") {
      payload = Object.assign({ unfurl_links: false, unfurl_media: false }, payload);
    }
    const res = UrlFetchApp.fetch(`https://slack.com/api/${endpoint}`, {
      method: "post",
      contentType: "application/json",
      headers: { "Authorization": "Bearer " + CONFIG.SLACK_BOT_TOKEN },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    const result = JSON.parse(res.getContentText());
    if (!result.ok) {
      Logger.log(`callSlackAPI [${endpoint}] failed`);
    }
    return result;
  } catch (e) {
    Logger.log(`callSlackAPI [${endpoint}] EXCEPTION: ${e}`);
    return { ok: false, error: String(e) };
  }
}
