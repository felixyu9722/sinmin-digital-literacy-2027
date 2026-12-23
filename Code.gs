/**
 * 亚罗士打新民独中 · 2027 数字素养必修课
 * 接收学生作答与 Gmail，自动写入 Google 表格 + 自动发送一份作答副本到学生 Gmail！
 *
 * 部署步骤：
 * 1. 新建一份 Google Sheets，在上方菜单点击「扩展程序 → Apps Script」。
 * 2. 清空默认代码，完整粘贴本文件内容并保存。
 * 3. 点击右上角「部署 → 新建部署 → 类型选：Web 应用」。
 *    - 执行身份：我（您的 Google 账号）
 *    - 谁可以访问：所有人（Anyone）
 * 4. 授权后复制生成的「Web 应用 URL」，填入 index.html 顶部的 APPS_SCRIPT_URL。
 */

const SHEET_NAME = '2027_数字素养提交记录';

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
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

    const now = Utilities.formatDate(new Date(), 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HH:mm:ss');
    const row = [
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
    ];
    sheet.appendRow(row);

    // 自动发送一份作答与成绩副本到学生的 Gmail（如果填写了有效邮箱）
    if (data.gmail && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.gmail)) {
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
        `提醒：请在网页上点击「生成并输出 PDF 证书」保存你的《2027 数字公民通关证书》！`,
        ``,
        `Own Your Tech, Don’t Let Tech Own You. · Learn · Build · Ship`,
        `亚罗士打新民独中 · 电脑资讯科 & 电脑资讯社`
      ].join('\n');

      MailApp.sendEmail(data.gmail, subject, body);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, time: now }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
