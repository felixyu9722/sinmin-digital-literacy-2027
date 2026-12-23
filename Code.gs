/**
 * 亚罗士打新民独中 · 2027 数字素养必修课
 * 接收学生作答与 Gmail：
 * 1. 自动写入 Google 表格（兼容表格绑定模式 & 独立脚本模式）
 * 2. 自动发送「漂亮 HTML 邮件 + 作答明细 + PDF 版《2027 数字公民通关证书》附件」到学生 Gmail！
 *
 * 更新部署步骤（保持同一个 /exec 网址不变）：
 * 1. 全选替换代码并按 Ctrl + S 保存。
 * 2. 点击右上角「部署 → 管理部署 → 右上角铅笔图标（编辑）」。
 * 3. 版本选择「新版本 (New version)」，点击「部署」。
 */

const SHEET_NAME = '2027_数字素养提交记录';
const FALLBACK_SPREADSHEET_ID = ''; // 可选：填入你想指定的 Google Sheet ID

function getTargetSpreadsheet() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;

  if (FALLBACK_SPREADSHEET_ID) {
    return SpreadsheetApp.openById(FALLBACK_SPREADSHEET_ID);
  }

  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('SAVED_SHEET_ID');
  if (savedId) {
    try { return SpreadsheetApp.openById(savedId); } catch (e) {}
  }
  const created = SpreadsheetApp.create('2027 数字素养通关记录表');
  props.setProperty('SAVED_SHEET_ID', created.getId());
  return created;
}

function esc(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildCertificateHtml(data, dateOnly, serial) {
  const name = esc(data.name || '新民同学');
  const cls = esc(data.className || '2027 级');
  const sid = data.studentId ? ` ｜ 学号：${esc(data.studentId)}` : '';
  const gmail = data.gmail ? ` ｜ 邮箱：${esc(data.gmail)}` : '';
  const tier = esc(data.tier || '2027 数字素养探索者');
  const badges = Number(data.badgesCount || 0);
  const totalGame = Number(data.totalGame || 0);
  const checkScore = Number(data.checkScore || 0);

  return `<!DOCTYPE html>
<html lang="zh-Hans">
<head>
<meta charset="UTF-8">
<style>
  @page { size: A4 landscape; margin: 0; }
  body {
    margin: 0; padding: 14px;
    font-family: "Noto Sans SC", "Noto Sans CJK SC", "Microsoft YaHei", sans-serif;
    background: #f0fdfa;
    color: #0f172a;
  }
  .outer {
    border: 6px solid #0f3d3e;
    padding: 8px;
    background: #fffef9;
  }
  .inner {
    border: 2.5px solid #c8963e;
    padding: 26px 38px 22px;
    text-align: center;
  }
  .school-zh { font-size: 24px; font-weight: bold; color: #0f3d3e; letter-spacing: 6px; margin-bottom: 4px; }
  .school-en { font-size: 11px; font-weight: bold; color: #b45309; letter-spacing: 2px; margin-bottom: 12px; }
  .divider { height: 2px; width: 55%; margin: 0 auto 14px; background: #c8963e; }
  .title { font-size: 32px; font-weight: bold; color: #0f172a; letter-spacing: 3px; margin: 4px 0; }
  .sub-en { font-size: 11px; font-weight: bold; color: #0f766e; letter-spacing: 2.5px; margin-bottom: 18px; }
  .present { font-size: 13px; color: #475569; margin-bottom: 6px; }
  .recipient {
    display: inline-block; font-size: 34px; font-weight: bold; color: #0f3d3e;
    border-bottom: 2.5px solid #c8963e; padding: 2px 34px 6px; margin-bottom: 8px; letter-spacing: 4px;
  }
  .meta { font-size: 13px; color: #334155; margin-bottom: 14px; }
  .desc {
    font-size: 13.5px; line-height: 1.7; color: #1e293b;
    width: 84%; margin: 0 auto 16px;
  }
  .stats { margin: 8px auto 18px; border-collapse: separate; border-spacing: 10px 0; }
  .pill {
    border: 1.2px solid #0d9488; background: #f0fdfa; color: #0f3d3e;
    padding: 7px 14px; font-size: 12px; font-weight: bold; border-radius: 16px;
  }
  .pill-gold {
    border: 1.2px solid #d97706; background: #fffbeb; color: #92400e;
    padding: 7px 14px; font-size: 12px; font-weight: bold; border-radius: 16px;
  }
  .footer-tbl { width: 100%; margin-top: 22px; border-collapse: collapse; }
  .sig-cell { width: 38%; text-align: center; vertical-align: bottom; }
  .sig-line { border-top: 1.5px solid #334155; width: 72%; margin: 0 auto 6px; }
  .sig-name { font-size: 13px; font-weight: bold; color: #0f172a; }
  .sig-role { font-size: 11px; color: #64748b; }
  .seal-cell { width: 24%; text-align: center; vertical-align: middle; }
  .seal {
    display: inline-block; width: 78px; height: 78px; line-height: 78px;
    border-radius: 50%; border: 3px solid #d4a243; background: #0f3d3e;
    color: #fde68a; font-size: 13px; font-weight: bold; letter-spacing: 1px;
  }
  .serial { text-align: right; font-size: 10px; color: #64748b; margin-top: 10px; font-family: monospace; }
</style>
</head>
<body>
  <div class="outer">
    <div class="inner">
      <div class="school-zh">亚罗士打新民独中</div>
      <div class="school-en">SIN MIN INDEPENDENT HIGH SCHOOL, ALOR SETAR · KEDAH, MALAYSIA</div>
      <div class="divider"></div>
      <div class="title">2027 数字公民素养通关证书</div>
      <div class="sub-en">CERTIFICATE OF DIGITAL LITERACY &amp; AI CITIZENSHIP</div>

      <div class="present">兹证明学生 / This is proudly presented to</div>
      <div class="recipient">${name}</div>
      <div class="meta">班级：${cls}${sid}${gmail}</div>

      <p class="desc">
        已圆满完成本校《<strong>2027 数字素养必修课</strong>》互动学习与四大情境挑战，掌握专注力主权、网络安全防骗、信息核实（S-E-C）、校园 AI 红绿灯规范及网络礼仪核心素养，展现当代青少年的独立思考与负责任科技精神。
      </p>

      <table class="stats">
        <tr>
          <td class="pill-gold">${tier}</td>
          <td class="pill">徽章 ${badges} / 5</td>
          <td class="pill">游戏总分 ${totalGame} / 220</td>
          <td class="pill">自主力体检 ${checkScore} / 25</td>
        </tr>
      </table>

      <table class="footer-tbl">
        <tr>
          <td class="sig-cell">
            <div class="sig-line"></div>
            <div class="sig-name">电脑资讯科 / 电脑资讯社</div>
            <div class="sig-role">主办单位 · YU SIR 指导签发</div>
          </td>
          <td class="seal-cell">
            <div class="seal">2027 认证</div>
          </td>
          <td class="sig-cell">
            <div class="sig-line"></div>
            <div class="sig-name">${esc(dateOnly)}</div>
            <div class="sig-role">签发日期 · Own Your Tech</div>
          </td>
        </tr>
      </table>

      <div class="serial">证书编号：${esc(serial)}</div>
    </div>
  </div>
</body>
</html>`;
}

function doPost(e) {
  let sheetSaved = false;
  let mailSent = false;
  let pdfAttached = false;
  let sheetUrl = '';
  const errors = [];

  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const nowDate = new Date();
    const now = Utilities.formatDate(nowDate, 'Asia/Kuala_Lumpur', 'yyyy-MM-dd HH:mm:ss');
    const dateOnly = Utilities.formatDate(nowDate, 'Asia/Kuala_Lumpur', 'yyyy-MM-dd');
    const serial = data.certSerial || ('CERT-SMAS-2027-' + Math.random().toString(36).slice(2, 6).toUpperCase());

    // A. 写入 Google 表格
    try {
      const ss = getTargetSpreadsheet();
      sheetUrl = ss.getUrl();
      let sheet = ss.getSheetByName(SHEET_NAME);
      if (!sheet) {
        sheet = ss.insertSheet(SHEET_NAME);
        sheet.appendRow([
          '提交时间', '证书编号', '学生姓名', '班级', '学号', 'Gmail 邮箱',
          '获得徽章数', '防骗找茬(/60)', 'AI红绿灯(/80)', '谣言粉碎(/50)',
          '高情商应对(/30)', '游戏总分(/220)', '自主力体检(/25)', '评估等级', '作答明细(JSON)'
        ]);
        sheet.setFrozenRows(1);
      }

      sheet.appendRow([
        now, serial, data.name || '', data.className || '', data.studentId || '',
        data.gmail || '', data.badgesCount || 0, data.scorePhish || 0,
        data.scoreAI || 0, data.scoreFact || 0, data.scoreReply || 0,
        data.totalGame || 0, data.checkScore || 0, data.tier || '', data.answersSummary || ''
      ]);
      sheetSaved = true;
    } catch (sheetErr) {
      errors.push('SheetError: ' + sheetErr.toString());
    }

    // B. 自动发送 HTML 认证卡邮件 + PDF 证书附件 + 作答副本至学生 Gmail
    if (data.gmail && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(data.gmail)) {
      try {
        const subject = `【2027 数字公民认证】${data.name || '同学'} 的通关证书与作答副本`;
        const plainBody = [
          `亲爱的 ${data.name || '同学'}（${data.className || ''}）：`,
          ``,
          `恭喜完成亚罗士打新民独中《2027 数字素养必修课》！`,
          `本邮件已随附你的《2027 数字公民素养通关证书》PDF 附件及完整成绩副本。`,
          ``,
          `• 证书编号：${serial}`,
          `• 签发日期：${now}`,
          `• 获得徽章：${data.badgesCount || 0} / 5 枚`,
          `• 防骗找茬：${data.scorePhish || 0} / 60 ｜ AI 红绿灯：${data.scoreAI || 0} / 80`,
          `• 谣言粉碎：${data.scoreFact || 0} / 50 ｜ 高情商应对：${data.scoreReply || 0} / 30`,
          `• 游戏总分：${data.totalGame || 0} / 220 ｜ 自主力体检：${data.checkScore || 0} / 25（${data.tier || ''}）`,
          ``,
          `—— 你的作答明细 ——`,
          `${data.answersPlain || '（已记录）'}`,
          ``,
          `Own Your Tech, Don’t Let Tech Own You. · Learn · Build · Ship`,
          `亚罗士打新民独中 · 电脑资讯科 & 电脑资讯社`
        ].join('\n');

        const certHtml = buildCertificateHtml(data, dateOnly, serial);

        // 内嵌美观 HTML 电子认证卡 + 成绩明细
        const htmlBody = `
        <div style="font-family:'Microsoft YaHei',Arial,sans-serif;max-width:680px;margin:0 auto;color:#1e293b;">
          <div style="background:#0f3d3e;color:#ffffff;padding:24px 28px;border-radius:14px;border:3px solid #d4a243;text-align:center;">
            <div style="font-size:12px;color:#5eead4;letter-spacing:2px;font-weight:bold;">亚罗士打新民独中 · 2027 DIGITAL CITIZENSHIP</div>
            <div style="font-size:24px;font-weight:bold;margin:8px 0 4px;">2027 数字公民素养通关认证</div>
            <div style="font-size:13px;color:#fde68a;">证书编号：${esc(serial)} ｜ 签发日期：${esc(dateOnly)}</div>
            <div style="margin:18px auto 8px;font-size:28px;font-weight:bold;color:#fde68a;border-bottom:2px solid #d4a243;display:inline-block;padding:0 24px 4px;">
              ${esc(data.name || '新民同学')}
            </div>
            <div style="font-size:13px;color:#e2e8f0;margin-bottom:14px;">班级：${esc(data.className || '2027 级')}${data.studentId ? ' ｜ 学号：' + esc(data.studentId) : ''}</div>
            <div style="background:rgba(255,255,255,0.12);border-radius:10px;padding:10px 14px;font-size:13px;color:#f0fdfa;">
              🏅 <strong>${esc(data.tier || '2027 数字素养探索者')}</strong><br>
              徽章 <strong>${Number(data.badgesCount || 0)}/5</strong> ｜ 游戏总分 <strong>${Number(data.totalGame || 0)}/220</strong> ｜ 自主力体检 <strong>${Number(data.checkScore || 0)}/25</strong>
            </div>
          </div>

          <div style="background:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;padding:16px 20px;margin-top:16px;font-size:13.5px;line-height:1.7;">
            <strong style="color:#0f3d3e;">📎 随信已附上你的《2027 数字公民素养通关证书.pdf》！</strong><br>
            <span style="color:#475569;">以下是你的作答副本，方便复习与留档：</span>
            <pre style="white-space:pre-wrap;font-family:inherit;background:#ffffff;border:1px solid #e2e8f0;border-radius:8px;padding:12px;margin-top:8px;font-size:12.5px;color:#334155;">${esc(data.answersPlain || '（已记录）')}</pre>
          </div>
          <p style="text-align:center;font-size:12px;color:#64748b;margin-top:14px;">
            Own Your Tech, Don’t Let Tech Own You. · 亚罗士打新民独中 电脑资讯科 &amp; 电脑资讯社
          </p>
        </div>`;

        const mailOpts = {
          to: data.gmail,
          subject: subject,
          body: plainBody,
          htmlBody: htmlBody
        };

        try {
          if (data.certPdfBase64 && String(data.certPdfBase64).length > 200) {
            const bytes = Utilities.base64Decode(data.certPdfBase64);
            const pdfBlob = Utilities.newBlob(bytes, 'application/pdf', `2027_数字公民通关证书_${data.name || '学生'}.pdf`);
            mailOpts.attachments = [pdfBlob];
            pdfAttached = true;
          } else {
            const pdfBlob = Utilities.newBlob(certHtml, 'text/html', 'certificate.html')
              .getAs('application/pdf')
              .setName(`2027_数字公民通关证书_${data.name || '学生'}.pdf`);
            mailOpts.attachments = [pdfBlob];
            pdfAttached = true;
          }
        } catch (pdfErr) {
          errors.push('PdfError: ' + pdfErr.toString());
        }

        MailApp.sendEmail(mailOpts);
        mailSent = true;
      } catch (mailErr) {
        errors.push('MailError: ' + mailErr.toString());
      }
    }

    return ContentService
      .createTextOutput(JSON.stringify({
        ok: sheetSaved && (mailSent || !data.gmail),
        sheetSaved, mailSent, pdfAttached, serial, sheetUrl, time: now, errors
      }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
