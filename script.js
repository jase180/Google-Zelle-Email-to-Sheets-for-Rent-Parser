var RENT_LABEL = 'Rent';
var PROCESSED_LABEL = 'Rent Processed';
var SEARCH_QUERY = 'label:Rent -label:"Rent Processed" newer_than:90d';

// Set to true when you want logs only: no sheet writes and no Gmail labels applied.
var DRY_RUN = false;

var TENANTS_SHEET = 'Tenants';
var PAYMENTS_SHEET = 'Payments';

var TENANT_HEADERS = ['Tenant', 'Unit', 'SenderPatterns', 'Active', 'NeedsReview'];
var PAYMENT_HEADERS = [
  'ReceivedAt',
  'Bank',
  'Sender',
  'Amount',
  'MatchedTenant',
  'Unit',
  'Memo',
  'EmailSubject',
  'GmailMessageId',
  'Status'
];

function runRentProcessor() {
  var debugLines = [];
  logDebug_(debugLines, 'Starting rent processor. DRY_RUN=' + DRY_RUN);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var tenantsSheet = ensureSheet_(ss, TENANTS_SHEET, TENANT_HEADERS);
  var paymentsSheet = ensureSheet_(ss, PAYMENTS_SHEET, PAYMENT_HEADERS);
  var processedLabel = GmailApp.getUserLabelByName(PROCESSED_LABEL) || GmailApp.createLabel(PROCESSED_LABEL);

  var existingMessageIds = getExistingMessageIds_(paymentsSheet);
  var tenants = loadTenants_(tenantsSheet);
  var threads = GmailApp.search(SEARCH_QUERY);

  logDebug_(debugLines, 'Found ' + threads.length + ' thread(s) for query: ' + SEARCH_QUERY);

  for (var i = 0; i < threads.length; i++) {
    var thread = threads[i];
    var messages = thread.getMessages();
    var processedAnyMessage = false;

    for (var j = 0; j < messages.length; j++) {
      var message = messages[j];
      var messageId = message.getId();

      if (existingMessageIds[messageId]) {
        logDebug_(debugLines, 'Skipping duplicate message: ' + messageId);
        continue;
      }

      var parsed = parsePaymentEmail_(message);
      var row = buildPaymentRow_(parsed, message);

      if (parsed.status === 'Parsed') {
        var senderKey = cleanSenderName_(parsed.sender);
        var match = senderKey === 'UNKNOWN' ? null : findTenantMatch_(tenants, senderKey);

        if (match) {
          row[4] = match.tenant;
          row[5] = match.unit;
          row[9] = 'Matched';
        } else if (senderKey === 'UNKNOWN') {
          row[9] = 'Unknown sender, review needed';
        } else {
          var newTenant = {
            tenant: titleCase_(parsed.sender),
            unit: '',
            senderPatterns: senderKey,
            active: true,
            needsReview: true
          };

          if (!DRY_RUN) {
            tenantsSheet.appendRow([
              newTenant.tenant,
              newTenant.unit,
              newTenant.senderPatterns,
              true,
              true
            ]);
          }

          tenants.push(newTenant);
          row[4] = newTenant.tenant;
          row[5] = newTenant.unit;
          row[9] = 'New tenant auto-added, review needed';
        }
      }

      if (DRY_RUN) {
        logDebug_(debugLines, 'DRY RUN row: ' + JSON.stringify(row));
      } else {
        paymentsSheet.appendRow(row);
        existingMessageIds[messageId] = true;
      }

      processedAnyMessage = true;
    }

    if (processedAnyMessage) {
      if (DRY_RUN) {
        logDebug_(debugLines, 'DRY RUN would label thread as processed: ' + thread.getId());
      } else {
        thread.addLabel(processedLabel);
      }
    }
  }

  logDebug_(debugLines, 'Rent processor finished.');
}

function inspectLatestRentEmails() {
  var threads = GmailApp.search('label:' + RENT_LABEL + ' newer_than:90d', 0, 10);
  var messages = [];

  for (var i = 0; i < threads.length; i++) {
    var threadMessages = threads[i].getMessages();
    for (var j = 0; j < threadMessages.length; j++) {
      messages.push(threadMessages[j]);
    }
  }

  messages.sort(function(a, b) {
    return b.getDate().getTime() - a.getDate().getTime();
  });

  var max = Math.min(5, messages.length);
  for (var k = 0; k < max; k++) {
    var message = messages[k];
    var parsed = parsePaymentEmail_(message);
    Logger.log('--- Rent email #' + (k + 1) + ' ---');
    Logger.log('Date: ' + message.getDate());
    Logger.log('From: ' + message.getFrom());
    Logger.log('Subject: ' + message.getSubject());
    Logger.log('Message ID: ' + message.getId());
    Logger.log('Parsed: ' + JSON.stringify(parsed));
    Logger.log('Plain body:\n' + message.getPlainBody());
  }
}

function diagnoseRentProcessor() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log('Active spreadsheet name: ' + ss.getName());
  Logger.log('Active spreadsheet URL: ' + ss.getUrl());
  Logger.log('DRY_RUN: ' + DRY_RUN);
  Logger.log('Search query: ' + SEARCH_QUERY);

  var rentLabel = GmailApp.getUserLabelByName(RENT_LABEL);
  var processedLabel = GmailApp.getUserLabelByName(PROCESSED_LABEL);
  Logger.log('Rent label exists: ' + Boolean(rentLabel));
  Logger.log('Rent Processed label exists: ' + Boolean(processedLabel));

  var threads = GmailApp.search(SEARCH_QUERY);
  Logger.log('Matching unprocessed Rent threads: ' + threads.length);

  if (threads.length > 0) {
    var messages = threads[0].getMessages();
    Logger.log('First matching thread id: ' + threads[0].getId());
    Logger.log('First matching thread message count: ' + messages.length);
    Logger.log('First message subject: ' + messages[0].getSubject());
    Logger.log('First message parsed: ' + JSON.stringify(parsePaymentEmail_(messages[0])));
  }

  var tenantsSheet = ss.getSheetByName(TENANTS_SHEET);
  var paymentsSheet = ss.getSheetByName(PAYMENTS_SHEET);
  Logger.log('Tenants sheet exists: ' + Boolean(tenantsSheet));
  Logger.log('Payments sheet exists: ' + Boolean(paymentsSheet));
  Logger.log('Payments last row: ' + (paymentsSheet ? paymentsSheet.getLastRow() : 'n/a'));
}

function parsePaymentEmail_(message) {
  var from = message.getFrom() || '';
  var subject = message.getSubject() || '';
  var body = message.getPlainBody() || '';
  var text = normalizeText_(body);

  var parsed = null;

  if (/chase/i.test(from) || /chase/i.test(subject)) {
    parsed = parseChase_(text);
  } else if (/u\.?s\.?\s*bank/i.test(from) || /usbank/i.test(from) || /u\.?s\.?\s*bank/i.test(subject)) {
    parsed = parseUsBank_(text);
  } else {
    parsed = parseChase_(text) || parseUsBank_(text);
  }

  if (!parsed) {
    return {
      receivedAt: message.getDate(),
      bank: detectBank_(from, subject, text),
      sender: 'UNKNOWN',
      amount: '',
      memo: '',
      status: 'Could not parse email'
    };
  }

  parsed.sender = cleanSenderName_(parsed.sender || 'UNKNOWN');
  parsed.memo = parsed.memo || '';
  parsed.status = 'Parsed';
  return parsed;
}

function parseChase_(text) {
  var senderMatch = text.match(/(?:^|\n)\s*([A-Z][A-Z .'-]+?)\s+sent you money/i);
  var amountMatch = text.match(/(?:^|\n)\s*Amount\s+\$?([0-9,]+\.\d{2})/i);
  var dateMatch = text.match(/(?:^|\n)\s*Sent on\s+([A-Za-z]+ \d{1,2}, \d{4})/i);
  var memoMatch = text.match(/(?:^|\n)\s*Memo\s+(.+?)(?:\n|$)/i);

  if (!amountMatch && !senderMatch) {
    return null;
  }

  return {
    receivedAt: parseDateOrText_(dateMatch ? dateMatch[1] : ''),
    bank: 'Chase',
    sender: senderMatch ? senderMatch[1] : 'UNKNOWN',
    amount: amountMatch ? parseAmount_(amountMatch[1]) : '',
    memo: memoMatch ? memoMatch[1].trim() : ''
  };
}

function parseUsBank_(text) {
  var oneLine = String(text || '')
    .replace(/\n+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  var amountMatch = oneLine.match(/\$+\s*([0-9,]+(?:\.\d{2})?)/);

  if (!amountMatch) {
    return null;
  }

  var dateMatch = text.match(/Received date:\s*([0-9]{1,2}\/[0-9]{1,2}\/[0-9]{4})/i);
  var memoMatch = text.match(/Message from\s+(.+?)\s*:\s*(.+?)(?:\n|$)/i);
  var sender = extractUsBankSender_(oneLine, memoMatch);
  var memo = memoMatch && memoMatch[2] ? memoMatch[2].trim() : '';

  return {
    receivedAt: parseDateOrText_(dateMatch ? dateMatch[1] : ''),
    bank: 'U.S. Bank',
    sender: sender,
    amount: parseAmount_(amountMatch[1]),
    memo: memo
  };
}

function extractUsBankSender_(oneLine, memoMatch) {
  var senderMatch = oneLine.match(/\bfrom\s+(.+?)\s+(?:was deposited|has been deposited|was credited|was sent|deposited in your account)/i);

  if (senderMatch && senderMatch[1]) {
    return senderMatch[1];
  }

  if (memoMatch && memoMatch[1]) {
    return memoMatch[1];
  }

  // Older U.S. Bank bodies may say "payment ... to Example Recipient"; that is not the payer.
  return 'UNKNOWN';
}

function buildPaymentRow_(parsed, message) {
  return [
    parsed.receivedAt || message.getDate(),
    parsed.bank || '',
    parsed.sender || 'UNKNOWN',
    parsed.amount || '',
    '',
    '',
    parsed.memo || '',
    message.getSubject() || '',
    message.getId(),
    parsed.status
  ];
}

function ensureSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name) || ss.insertSheet(name);
  var existingHeaders = sheet.getLastRow() >= 1
    ? sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), headers.length)).getValues()[0]
    : [];

  var needsHeaders = sheet.getLastRow() === 0 || existingHeaders.slice(0, headers.length).join('|') !== headers.join('|');
  if (needsHeaders) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  }

  return sheet;
}

function getExistingMessageIds_(sheet) {
  var ids = {};
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return ids;
  }

  var values = sheet.getRange(2, 9, lastRow - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    if (values[i][0]) {
      ids[String(values[i][0])] = true;
    }
  }
  return ids;
}

function loadTenants_(sheet) {
  var tenants = [];
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return tenants;
  }

  var values = sheet.getRange(2, 1, lastRow - 1, TENANT_HEADERS.length).getValues();
  for (var i = 0; i < values.length; i++) {
    var row = values[i];
    if (!row[0] && !row[2]) {
      continue;
    }

    tenants.push({
      tenant: row[0],
      unit: row[1],
      senderPatterns: row[2],
      active: row[3] === true || String(row[3]).toUpperCase() === 'TRUE',
      needsReview: row[4] === true || String(row[4]).toUpperCase() === 'TRUE'
    });
  }
  return tenants;
}

function findTenantMatch_(tenants, senderKey) {
  for (var i = 0; i < tenants.length; i++) {
    var tenant = tenants[i];
    if (!tenant.active) {
      continue;
    }

    var patterns = String(tenant.senderPatterns || '').split(/[,;\n]/);
    for (var j = 0; j < patterns.length; j++) {
      var pattern = cleanSenderName_(patterns[j]);
      if (pattern && pattern !== 'UNKNOWN' && (senderKey === pattern || senderKey.indexOf(pattern) !== -1 || pattern.indexOf(senderKey) !== -1)) {
        return tenant;
      }
    }
  }
  return null;
}

function detectBank_(from, subject, text) {
  var haystack = [from, subject, text].join(' ');
  if (/chase/i.test(haystack)) {
    return 'Chase';
  }
  if (/u\.?s\.?\s*bank/i.test(haystack) || /usbank/i.test(haystack)) {
    return 'U.S. Bank';
  }
  return '';
}

function normalizeText_(text) {
  return String(text || '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .replace(/\u00a0/g, ' ')
    .replace(/[ \t]+/g, ' ')
    .trim();
}

function cleanSenderName_(name) {
  var cleaned = String(name || '')
    .replace(/\s+/g, ' ')
    .replace(/[^A-Za-z0-9 .'-]/g, '')
    .trim()
    .toUpperCase();

  return cleaned || 'UNKNOWN';
}

function titleCase_(name) {
  return String(name || '')
    .toLowerCase()
    .replace(/\b([a-z])/g, function(match) {
      return match.toUpperCase();
    });
}

function parseAmount_(amountText) {
  return Number(String(amountText || '').replace(/,/g, ''));
}

function parseDateOrText_(dateText) {
  if (!dateText) {
    return '';
  }

  var parsed = new Date(dateText);
  if (!isNaN(parsed.getTime())) {
    return parsed;
  }

  return dateText;
}

function escapeRegex_(text) {
  return String(text || '').replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function logDebug_(debugLines, line) {
  Logger.log(line);
  debugLines.push(line);
}
