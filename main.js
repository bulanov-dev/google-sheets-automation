/**
 * ===================================================
 * АВТОМАТИЗАЦИЯ ОБРАБОТКИ ЛИДОВ — GOOGLE SHEETS
 * Версия: 1.0 | Автор: IT Factory
 * ===================================================
 */

// ====== КОНФИГУРАЦИЯ ======
const CONFIG = {
  SHEET_NAME: "Leads",
  LOG_SHEET_NAME: "Log",
  TELEGRAM_BOT_TOKEN: "YOUR_TELEGRAM_BOT_TOKEN",
  TELEGRAM_CHAT_ID: "YOUR_CHAT_ID",
  EMAIL_SUBJECT: "Ваша заявка принята",
  EMAIL_BODY_TEMPLATE: "Здравствуйте, {name}!\n\nВаша заявка получена и принята в обработку.\nНомер сделки: {dealId}\n\nМы свяжемся с вами в ближайшее время.\n\nС уважением, команда.",
  COLUMNS: {
    TIMESTAMP: 1,
    NAME: 2,
    EMAIL: 3,
    PHONE: 4,
    STATUS: 5,
    DEAL_ID: 6,
    NOTIFIED: 7
  }
};

// ====== ТРИГГЕР: onFormSubmit / onEdit ======
function onFormSubmit(e) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
    const row = e.range.getRow();

    // Защита от дублей
    const statusCell = sheet.getRange(row, CONFIG.COLUMNS.STATUS);
    if (statusCell.getValue() !== "") {
      logAction(`Дубль обработки строки ${row}, пропущено`);
      return;
    }

    const name = sheet.getRange(row, CONFIG.COLUMNS.NAME).getValue();
    const email = sheet.getRange(row, CONFIG.COLUMNS.EMAIL).getValue();
    const phone = sheet.getRange(row, CONFIG.COLUMNS.PHONE).getValue();

    // Валидация
    if (!validateEmail(email)) {
      statusCell.setValue("ОШИБКА: неверный email");
      logAction(`Строка ${row}: неверный email — ${email}`);
      return;
    }

    // Генерация ID сделки
    const dealId = generateDealId(row);
    sheet.getRange(row, CONFIG.COLUMNS.DEAL_ID).setValue(dealId);

    // Установка статуса
    statusCell.setValue("Новая заявка");

    // Отправка Email и Telegram
    const emailSent = sendClientEmail(name, email, dealId);
    const telegramSent = sendTelegramNotification(name, email, phone, dealId);

    // Отметка об уведомлении
    sheet.getRange(row, CONFIG.COLUMNS.NOTIFIED)
      .setValue(emailSent && telegramSent ? "✅ Отправлено" : "⚠️ Частично отправлено");

    logAction(`Строка ${row} обработана успешно. DealID: ${dealId}`);

  } catch (err) {
    logAction(`КРИТИЧЕСКАЯ ОШИБКА: ${err.message}`);
  }
}

function generateDealId(row) {
  const date = new Date();
  const dateStr = Utilities.formatDate(date, Session.getScriptTimeZone(), "yyMMdd");
  return `DEAL-${dateStr}-${row}`;
}

function validateEmail(email) {
  const regex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return regex.test(email);
}

function sendClientEmail(name, email, dealId) {
  try {
    const body = CONFIG.EMAIL_BODY_TEMPLATE
      .replace("{name}", name)
      .replace("{dealId}", dealId);

    MailApp.sendEmail({
      to: email,
      subject: CONFIG.EMAIL_SUBJECT,
      body: body
    });
    return true;
  } catch (err) {
    logAction(`Ошибка отправки Email на ${email}: ${err.message}`);
    return false;
  }
}

function sendTelegramNotification(name, email, phone, dealId) {
  try {
    const text = `🔥 *Новый лид!*\n\n*ID:* ${dealId}\n*Имя:* ${name}\n*Email:* ${email}\n*Телефон:* ${phone}`;
    const url = `https://api.telegram.org/bot${CONFIG.TELEGRAM_BOT_TOKEN}/sendMessage`;

    const payload = {
      chat_id: CONFIG.TELEGRAM_CHAT_ID,
      text: text,
      parse_mode: "Markdown"
    };

    const options = {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    UrlFetchApp.fetch(url, options);
    return true;
  } catch (err) {
    logAction(`Ошибка отправки Telegram: ${err.message}`);
    return false;
  }
}

function logAction(message) {
  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!sheet) return;
    sheet.appendRow([new Date(), message]);
  } catch (err) {
    console.error("Ошибка логирования: " + err.message);
  }
}
