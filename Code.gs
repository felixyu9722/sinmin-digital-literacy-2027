/**
 * 亚罗士打新民独中 · 2027 数字素养必修课
 * 接收学生作答与 Gmail，自动写入 Google 表格 + 自动发送一份作答副本到学生 Gmail！
 *
 * 【升级版：同时兼容「表格内 Apps Script」与「独立 Apps Script」！】
 * - 如果你是从 Google 表格 → 扩展程序 → Apps Script 打开：直接写入当前表格。
 * - 如果你是独立创建的 Apps Script（或未绑定表格）：会自动创建一个名为
 *   「2027 数字素养通关记录表」的 Google 表格并永久记住它的 ID，绝不报错！
 *
 * 更新部署步骤（保持同一个 /exec 网址不变）：
 * 1. 全选替换代码并按 Ctrl + S 保存。
 * 2. 点击右上角「部署 → 管理部署 → 右上角铅笔图标（编辑）」。
 * 3. 版本选择「新版本 (New version)」，点击「部署」。
 * 4. （首次启用发邮件时，建议在上方选择 doPost 或 testEmail 点一次「运行」完成授权。）
 */

const SHEET_NAME = '2027_数字素养提交记录';
const FALLBACK_SPREADSHEET_ID = ''; // 可选：填入你想指定的 Google Sheet ID

function getTargetSpreadsheet() {
  // 1. 优先使用绑定的当前表格
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  // 2. 若手动填了 Sheet ID，直接使用
  if (FALLBACK_SPREADSHEET_ID) {
    return SpreadsheetApp.openById(FALLBACK_SPREADSHEET_ID);
  }

  // 3. 独立脚本模式：自动创建或复用保存在 Script Properties 的表格
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SAVED_SHEET_ID');
  if (savedId) {
    try {
      return SpreadsheetApp.openById(savedId);
    } catch (e) {}
  }
  const created = SpreadsheetApp.create('2027 数字素养通关记录表');
  props.setProperty('SAVED_SHEET_ID', created.getId());
  return created;
}

function doPost(e) {
  let sheetSaved = false;
  let mailSent = false;
  let sheetUrl = '';
  let errors = [];

  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const now = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HH:mm:ss');

    // A. 写入 Google 表格
    try {
      const ss = getTargetSpreadsheet();
      sheetUrl = ss.getUrl();
      let sheet = ss.getSheetByName(SHEET_NAME);
      if (!sheet) {
        sheet = ss.insertSheet(SHEET_NAME);
        sheet.appendRow([
          '提交时间',
          '学生姓名',
          '班级',
          '学号',
          'Gmail 邮箱',
          '获得徽章数',
          '防骗找茬得分(/60)',
          'AI红绿灯得分(/80)',
          '谣言粉碎得分(/50)',
          '高情商应对得分(/30)',
          '游戏总分(/220)',
          '自主力体检(/25)',
          '评估等级',
          '作答明细(JSON)'
        ]);
        sheet.setFrozenRows(1);
      }

      sheet.appendRow([
        now,
        data.name || '',
        data.className || '',
        data.studentId || '',
        data.gmail || '',
        data.badgesCount || 0,
        data.scorePhish || 0,
        data.scoreAI || 0,
        data.scoreFact || 0,
        data.scoreReply || 0,
        data.totalGame || 0,
        data.checkScore || 0,
        data.tier || '',
        data.answersSummary || ''
      ]);
      sheetSaved = true;
    } catch (sheetErr) {
      errors.push('SheetError: ' + sheetErr.toString());
    }

    // B. 自动发送作答与成绩副本至学生 Gmail
    if (data.gmail && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.gmail)) {
      try {
        const subject = `【2027 数字素养必修课】${data.name || '同学'} 的闯关成绩与作答副本`;
        const body = [
          `亲爱的 ${data.name || '同学'}（${data.className || ''}）：`,
          ``,
          `恭喜完成亚罗士打新民独中《2027 数字素养必修课》互动闯关！`,
          `以下是你的个人成绩与作答副本，供复习与留档参考：`,
          ``,
          `• 提交时间：${now}`,
          `• 获得徽章：${data.badgesCount || 0} / 5 枚`,
          `• 🎣 大马防骗找茬王：${data.scorePhish || 0} / 60`,
          `• 🚦 校园 AI 红绿灯快判：${data.scoreAI || 0} / 80`,
          `• 🔍 谣言粉碎机：${data.scoreFact || 0} / 50`,
          `• 💬 高情商群组应对：${data.scoreReply || 0} / 30`,
          `• 🏆 互动游戏总分：${data.totalGame || 0} / 220`,
          `• 🧭 数字自主力体检：${data.checkScore || 0} / 25（${data.tier || ''}）`,
          ``,
          `—— 你的作答明细 ——`,
          `${data.answersPlain || '（已记录）'}`,
          ``,
          `提醒：请在网页上点击「预览并输出 PDF 证书」保存你的《2027 数字公民通关证书》！`,
          ``,
          `Own Your Tech, Don’t Let Tech Own You. · Learn · Build · Ship`,
          `亚罗士打新民独中 · 电脑资讯科 & 电脑资讯社`
        ].join('\n');

        MailApp.sendEmail(data.gmail, subject, body);
        mailSent = true;
      } catch (mailErr) {
        errors.push('MailError: ' + mailErr.toString());
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify({
        ok: sheetSaved && (mailSent || !data.gmail),
        sheetSaved,
        mailSent,
        sheetUrl,
        time: now,
        errors
      }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
