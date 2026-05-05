// ═══════════════════════════════════════
// PROPAI SUITE — BACKEND API v4.0
// Complete protection system
// Deploy: Web App → Execute as "Me" → Anyone
// ═══════════════════════════════════════

const SHEET = SpreadsheetApp.getActiveSpreadsheet();
const LICENSES = SHEET.getSheetByName('Licenses');
const USAGE = SHEET.getSheetByName('Usage');
const MESSAGES = SHEET.getSheetByName('Messages');
const PAYMENTS = SHEET.getSheetByName('Payments');
const ALERTS = SHEET.getSheetByName('Alerts');
const NOTIFICATIONS = SHEET.getSheetByName('Notifications');

// ═══ CONFIGURE ═══
const GEMINI_API_KEY = 'AIzaSyCaqD03ScMtMlhVECZbLgFXEqnGxzfYAoY';
const BACKUP_GEMINI_KEY = ''; // Second key for overflow
const ADMIN_KEY = 'Nalukwago@1';
const SUPPORT_WA = '971582452639';
const YOUR_WA = '971582452639';

// ═══ PRICING ═══
const PLAN_PRICES = { starter: 2500, agency: 7500, enterprise: 15000 };
const PLAN_MONTHLY = { starter: 297, agency: 997, enterprise: 1997 };
const PLAN_LIMITS = { starter: 250, agency: 500, enterprise: 1000 };

// ═══════════════════════════════════════
// MAIN API
// ═══════════════════════════════════════
function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const { action, licenseKey, messageData, listingData } = data;
    
    // Admin actions
    if (action === 'admin_fetch_all') return handleAdmin(licenseKey);
    if (action === 'admin_generate_key') return handleGenerateKey(licenseKey, data);
    if (action === 'admin_revoke_key') return handleRevokeKey(licenseKey, data);
    if (action === 'admin_reactivate_key') return handleReactivateKey(licenseKey, data);
    if (action === 'admin_log_payment') return handleLogPayment(licenseKey, data);
    if (action === 'admin_check_health') return handleHealthCheck(licenseKey);
    
    // Validate license
    const license = validateLicense(licenseKey);
    if (!license) {
      logSecurityEvent(licenseKey, 'invalid_license_attempt', data);
      return json({ error: 'Invalid or expired license', code: 'LICENSE_INVALID', support: SUPPORT_WA }, 403);
    }
    
    // Check auto-expiry
    const expiryCheck = checkLicenseExpiry(licenseKey, license);
    if (expiryCheck.suspended) {
      return json({ error: expiryCheck.message, code: expiryCheck.code, support: SUPPORT_WA }, 403);
    }
    
    if (license.status === 'suspended') {
      return json({ error: 'License suspended. Contact support.', code: 'LICENSE_SUSPENDED', support: SUPPORT_WA }, 403);
    }
    
    if (license.status === 'expired') {
      return json({ error: 'License expired. Renew to continue.', code: 'LICENSE_EXPIRED', support: SUPPORT_WA }, 403);
    }
    
    // Check abuse
    const abuseCheck = checkAbuse(licenseKey, license);
    if (abuseCheck.blocked) {
      return json({ error: abuseCheck.message, code: 'ABUSE_DETECTED', support: SUPPORT_WA }, 429);
    }
    
    // Check daily limit
    const dailyCheck = checkDailyLimit(licenseKey, license);
    if (dailyCheck.exceeded && action === 'generate') {
      return json({ error: dailyCheck.message, code: 'DAILY_LIMIT', limit: dailyCheck.limit, remaining: 0 }, 429);
    }
    
    // Log usage
    logUsage(licenseKey, action, data);
    
    // Route actions
    switch(action) {
      case 'validate':
        return json({ 
          valid: true, 
          agency: license['agency name'] || '', 
          plan: license['plan'] || 'starter', 
          agentName: license['agent name'] || '',
          dailyLimit: PLAN_LIMITS[license['plan']] || 250,
          usageToday: getTodayUsage(licenseKey),
          warnings: dailyCheck.warning ? [dailyCheck.message] : []
        });
        
      case 'generate':
        return handleGenerate(licenseKey, license, messageData);
        
      case 'generate_listing':
        return handleListing(licenseKey, listingData);
        
      case 'log_send':
        logMessage(licenseKey, messageData);
        checkSendVelocity(licenseKey); // Monitor for spam patterns
        return json({ success: true });
        
      case 'report_block':
        logAbuseEvent(licenseKey, 'user_reported_block', data);
        checkAbuseThreshold(licenseKey);
        return json({ success: true });
        
      default:
        return json({ error: 'Unknown action' }, 400);
    }
  } catch(err) {
    logError(err);
    return json({ error: 'Server error', detail: 'Please try again' }, 500);
  }
}

function doGet(e) {
  const key = e?.parameter?.key;
  if (!key) return json({ error: 'License key required' }, 400);
  
  if (key === ADMIN_KEY) {
    return json({
      licenses: getAllLicenses(),
      payments: getAllPayments(),
      activity: getRecentActivity(),
      alerts: getAlerts(),
      health: getSystemHealth()
    });
  }
  
  const license = validateLicense(key);
  
  // Handle generation via GET (CORS workaround)
  if (e?.parameter?.action === 'generate' && license && license.status === 'active') {
    const messageData = JSON.parse(e.parameter.messageData);
    return handleGenerate(key, license, messageData);
  }
  
  if (license && license.status === 'active') {
    return json({ 
      valid: true, 
      agency: license['agency name'] || '', 
      plan: license['plan'] || 'starter', 
      agentName: license['agent name'] || '',
      dailyLimit: PLAN_LIMITS[license['plan']] || 250,
      usageToday: getTodayUsage(key)
    });
  }
  
  return json({ valid: false, error: license ? 'License ' + license.status : 'Invalid license' }, 403);
}

// ═══════════════════════════════════════
// LICENSE MANAGEMENT
// ═══════════════════════════════════════
function validateLicense(key) {
  if (!key) return null;
  const data = LICENSES.getDataRange().getValues();
  const headers = data[0].map(h => h.toString().trim().toLowerCase());
  const now = new Date();
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rowData = {};
    headers.forEach((h, idx) => rowData[h] = row[idx]);
    
    if (rowData['license key'] === key) {
      if (rowData['expires']) {
        const expires = new Date(rowData['expires']);
        if (expires < now) {
          updateLicenseField(key, 'status', 'expired');
          return { ...rowData, status: 'expired' };
        }
      }
      const rawStatus = rowData['status'] || 'active';
return { ...rowData, status: String(rawStatus).toLowerCase().trim() };    }
  }
  return null;
}

function checkLicenseExpiry(key, license) {
  const daysUntilExpiry = license.expires ? Math.ceil((new Date(license.expires) - new Date()) / (1000 * 60 * 60 * 24)) : 999;
  
  // Check payment expiry (35 days since last payment)
  const lastPayment = getLastPayment(key);
  if (lastPayment) {
    const daysSincePayment = Math.ceil((new Date() - new Date(lastPayment.date)) / (1000 * 60 * 60 * 24));
    
    if (daysSincePayment > 35) {
      updateLicenseField(key, 'status', 'suspended');
      createAlert('payment_suspension', key, license['agency name'] || 'Unknown', 'Auto-suspended: ' + daysSincePayment + ' days since last payment');
      sendWhatsAppNotification(license['agent phone'] || '', '⚠️ Your PropAI Suite license has been suspended due to non-payment. Please renew to restore access. Reply to this message.');
      return { suspended: true, code: 'LICENSE_SUSPENDED', message: 'License suspended: Payment overdue by ' + (daysSincePayment - 35) + ' days' };
    }
    
    // Warning at 25 days
    if (daysSincePayment > 25 && daysSincePayment <= 35) {
      return { suspended: false, warning: true, message: 'Payment due in ' + (35 - daysSincePayment) + ' days. Please renew to avoid suspension.' };
    }
  }
  
  // Check date expiry
  if (daysUntilExpiry <= 0) {
    updateLicenseField(key, 'status', 'expired');
    return { suspended: true, code: 'LICENSE_EXPIRED', message: 'License expired' };
  }
  
  // Warning 7 days before expiry
  if (daysUntilExpiry <= 7) {
    return { suspended: false, warning: true, message: 'License expires in ' + daysUntilExpiry + ' days' };
  }
  
  return { suspended: false, warning: false, message: '' };
}

function updateLicenseField(key, field, value) {
  const data = LICENSES.getDataRange().getValues();
  const headers = data[0].map(h => h.toString().trim().toLowerCase());
  const keyCol = headers.indexOf('license key');
  const fieldCol = headers.indexOf(field);
  
  if (keyCol === -1 || fieldCol === -1) return false;
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][keyCol] === key) {
      LICENSES.getRange(i + 1, fieldCol + 1).setValue(value);
      return true;
    }
  }
  return false;
}

// ═══════════════════════════════════════
// ABUSE DETECTION SYSTEM
// ═══════════════════════════════════════
function checkAbuse(key, license) {
  const today = new Date().toDateString();
  const recentUsage = getRecentUsageForKey(key, 60); // Last 60 minutes
  
  // Check 1: Velocity — more than 50 sends in 5 minutes
  const fiveMinAgo = new Date(Date.now() - 5 * 60 * 1000);
  const recentSends = recentUsage.filter(u => new Date(u.timestamp) > fiveMinAgo && u.action === 'log_send').length;
  
  if (recentSends > 50) {
    logAbuseEvent(key, 'velocity_spike', { count: recentSends, window: '5min' });
    return { blocked: true, message: 'Sending too fast. Wait 5 minutes. This protects your WhatsApp account from being banned.' };
  }
  
  // Check 2: Daily spike — more than double normal usage
  const avgDaily = getAverageDailyUsage(key, 7);
  const todayUsage = getTodayUsage(key);
  if (avgDaily > 10 && todayUsage > avgDaily * 3) {
    createAlert('usage_spike', key, license['agency name'] || '', 'Unusual activity: ' + todayUsage + ' vs avg ' + avgDaily);
    return { blocked: false, warning: true, message: 'Unusual sending pattern detected. Reduced speed recommended.' };
  }
  
  // Check 3: Consecutive identical messages (spam pattern)
  const todayMessages = getTodayMessages(key);
  if (todayMessages.length > 20) {
    const duplicates = findDuplicateMessages(todayMessages);
    if (duplicates > todayMessages.length * 0.5) {
      logAbuseEvent(key, 'duplicate_messages', { duplicateCount: duplicates, total: todayMessages.length });
      createAlert('spam_pattern', key, license['agency name'] || '', duplicates + '/' + todayMessages.length + ' messages are identical');
      return { blocked: true, message: 'Duplicate messages detected. Personalize each message to avoid WhatsApp spam filters.' };
    }
  }
  
  // Check 4: Block rate from recipients
  const blockRate = getBlockRate(key);
  if (blockRate > 0.05 && getTodayUsage(key) > 20) {
    logAbuseEvent(key, 'high_block_rate', { rate: blockRate });
    createAlert('high_blocks', key, license['agency name'] || '', 'Block rate: ' + (blockRate * 100).toFixed(1) + '%');
    return { blocked: true, message: 'High block rate detected. Review your message quality. Account at risk of WhatsApp ban.' };
  }
  
  return { blocked: false, warning: false, message: '' };
}

function checkSendVelocity(key) {
  const recentSends = getRecentUsageForKey(key, 10); // Last 10 minutes
  const oneMinAgo = new Date(Date.now() - 60 * 1000);
  const sendsLastMinute = recentSends.filter(u => new Date(u.timestamp) > oneMinAgo).length;
  
  if (sendsLastMinute > 15) {
    createAlert('velocity_warning', key, '', sendsLastMinute + ' sends in 1 minute');
  }
}

function checkAbuseThreshold(key) {
  const blockRate = getBlockRate(key);
  if (blockRate > 0.08) {
    updateLicenseField(key, 'status', 'suspended');
    createAlert('auto_suspended', key, '', 'Auto-suspended: ' + (blockRate * 100).toFixed(1) + '% block rate');
  }
}

function getBlockRate(key) {
  try {
    const data = USAGE.getDataRange().getValues();
    let blocks = 0, total = 0;
    const today = new Date().toDateString();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === key && new Date(data[i][0]).toDateString() === today) {
        total++;
        if (data[i][2] === 'report_block') blocks++;
      }
    }
    return total > 0 ? blocks / total : 0;
  } catch(e) { return 0; }
}

function findDuplicateMessages(messages) {
  const texts = messages.map(m => m.message || '');
  let duplicates = 0;
  const seen = {};
  texts.forEach(t => {
    const hash = t.substring(0, 50);
    if (seen[hash]) duplicates++;
    else seen[hash] = true;
  });
  return duplicates;
}

// ═══════════════════════════════════════
// DAILY LIMIT MANAGEMENT
// ═══════════════════════════════════════
function checkDailyLimit(key, license) {
  const plan = license['plan'] || 'starter';
  const limit = PLAN_LIMITS[plan] || 250;
  const used = getTodayUsage(key);
  const remaining = Math.max(0, limit - used);
  
  if (used >= limit) {
    return { exceeded: true, limit, used, remaining: 0, message: 'Daily limit of ' + limit + ' messages reached. Resets at midnight UTC.' };
  }
  
  if (used >= limit * 0.8) {
    return { exceeded: false, warning: true, limit, used, remaining, message: Math.round(used/limit*100) + '% of daily limit used. ' + remaining + ' remaining.' };
  }
  
  return { exceeded: false, warning: false, limit, used, remaining, message: '' };
}

// ═══════════════════════════════════════
// HEALTH MONITORING
// ═══════════════════════════════════════
function getSystemHealth() {
  const health = {
    status: 'healthy',
    checks: {},
    timestamp: new Date().toISOString()
  };
  
  // Check 1: Sheet accessible
  try {
    LICENSES.getLastRow();
    health.checks.sheet = 'OK';
  } catch(e) {
    health.checks.sheet = 'FAIL: ' + e.toString();
    health.status = 'degraded';
  }
  
  // Check 2: Gemini API
  if (GEMINI_API_KEY) {
    try {
      const res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash?key=' + GEMINI_API_KEY, { muteHttpExceptions: true });
      health.checks.gemini = res.getResponseCode() === 200 ? 'OK' : 'FAIL: HTTP ' + res.getResponseCode();
    } catch(e) {
      health.checks.gemini = 'FAIL: ' + e.toString();
      health.status = 'degraded';
    }
  } else {
    health.checks.gemini = 'NOT_CONFIGURED';
  }
  
  // Check 3: Recent errors
  try {
    const recentErrors = getRecentErrors(60);
    health.checks.recentErrors = recentErrors.length;
    if (recentErrors.length > 10) health.status = 'degraded';
  } catch(e) {
    health.checks.recentErrors = 'unknown';
  }
  
  // Check 4: Quota usage
  const todayRequests = getTodayRequestCount();
  health.checks.dailyRequests = todayRequests;
  if (todayRequests > 15000) {
    health.checks.quotaWarning = 'Approaching 20,000 daily limit';
    health.status = 'warning';
  }
  
  return health;
}

// ═══════════════════════════════════════
// ADMIN FUNCTIONS
// ═══════════════════════════════════════
function handleAdmin(key) {
  if (key !== ADMIN_KEY) return json({ error: 'Unauthorized' }, 403);
  return json({
    licenses: getAllLicenses(),
    payments: getAllPayments(),
    activity: getRecentActivity(),
    alerts: getAlerts(),
    health: getSystemHealth()
  });
}

function handleGenerateKey(key, data) {
  if (key !== ADMIN_KEY) return json({ error: 'Unauthorized' }, 403);
  
  const { agencyName, plan, expires, agentName, email, agentPhone } = data;
  const newKey = generateUniqueKey(agencyName, plan);
  
  LICENSES.appendRow([newKey, agencyName, agentName || '', email || '', 'active', plan, new Date().toISOString().split('T')[0], expires]);
  
  // Create alert
  createAlert('key_generated', newKey, agencyName, 'Plan: ' + plan);
  
  // Auto-send WhatsApp if phone provided
  if (agentPhone) {
    const toolUrl = 'https://propaisuite.com/tools/bulksend.html?key=' + newKey;
    sendWhatsAppNotification(agentPhone, 
      '🎉 Your PropAI Suite License is Ready!\n\n' +
      '🔑 Key: ' + newKey + '\n\n' +
      '🔗 Access: ' + toolUrl + '\n\n' +
      'Plan: ' + plan.toUpperCase() + '\n' +
      'Expires: ' + expires + '\n\n' +
      'Save this key! Reply if you need help. 📲'
    );
  }
  
  return json({ success: true, key: newKey });
}

function handleRevokeKey(key, data) {
  if (key !== ADMIN_KEY) return json({ error: 'Unauthorized' }, 403);
  updateLicenseField(data.targetKey, 'status', 'suspended');
  createAlert('key_revoked', data.targetKey, data.agencyName || '', 'Manually revoked');
  logUsage(data.targetKey, 'revoked', { by: 'admin' });
  return json({ success: true });
}

function handleReactivateKey(key, data) {
  if (key !== ADMIN_KEY) return json({ error: 'Unauthorized' }, 403);
  updateLicenseField(data.targetKey, 'status', 'active');
  createAlert('key_reactivated', data.targetKey, data.agencyName || '', 'Manually reactivated');
  logUsage(data.targetKey, 'reactivated', { by: 'admin' });
  return json({ success: true });
}

function handleLogPayment(key, data) {
  if (key !== ADMIN_KEY) return json({ error: 'Unauthorized' }, 403);
  const { clientKey, clientName, amount, type } = data;
  
  try {
    const sheet = SHEET.getSheetByName('Payments');
    sheet.appendRow([new Date().toISOString().split('T')[0], clientKey, clientName, amount, type || 'monthly']);
    
    // If payment received, ensure license is active
    updateLicenseField(clientKey, 'status', 'active');
    
    createAlert('payment_received', clientKey, clientName, 'AED ' + amount + ' (' + type + ')');
    logUsage(clientKey, 'payment', { amount, type });
    
    return json({ success: true });
  } catch(e) {
    return json({ error: 'Failed to log payment' }, 500);
  }
}

function handleHealthCheck(key) {
  if (key !== ADMIN_KEY) return json({ error: 'Unauthorized' }, 403);
  return json(getSystemHealth());
}

function generateUniqueKey(agencyName, plan) {
  const prefix = 'PROP';
  const year = new Date().getFullYear();
  const planCode = plan.substring(0, 3).toUpperCase();
  const agencyCode = (agencyName || 'AGT').replace(/[^a-zA-Z0-9]/g, '').substring(0, 4).toUpperCase();
  const random = Math.random().toString(36).substring(2, 6).toUpperCase();
  return prefix + '-' + year + '-' + planCode + '-' + agencyCode + random;
}

// ═══════════════════════════════════════
// ALERT SYSTEM
// ═══════════════════════════════════════
function createAlert(type, key, name, detail) {
  try {
    const sheet = SHEET.getSheetByName('Alerts');
    if (!sheet) return;
    sheet.appendRow([new Date().toISOString(), type, key, name, detail, 'unread']);
    
    // Critical alerts — notify you
    const criticalTypes = ['auto_suspended', 'high_blocks', 'spam_pattern', 'payment_suspension'];
    if (criticalTypes.includes(type)) {
      sendWhatsAppNotification(YOUR_WA, '🚨 ALERT: ' + type + ' — ' + name + ' — ' + detail);
    }
  } catch(e) {}
}

function getAlerts() {
  try {
    const sheet = SHEET.getSheetByName('Alerts');
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    const alerts = [];
    for (let i = 1; i < Math.min(data.length, 50); i++) {
      alerts.push({
        timestamp: data[i][0], type: data[i][1], key: data[i][2],
        name: data[i][3], detail: data[i][4], status: data[i][5]
      });
    }
    return alerts.reverse();
  } catch(e) { return []; }
}

// ═══════════════════════════════════════
// WHATSAPP NOTIFICATIONS (Admin)
// ═══════════════════════════════════════
function sendWhatsAppNotification(phone, message) {
  if (!phone || phone === '') return;
  // This logs the notification. For actual sending, use WhatsApp Business API
  // or manually send from your phone based on alerts
  try {
    const sheet = SHEET.getSheetByName('Notifications');
    if (sheet) {
      sheet.appendRow([new Date().toISOString(), phone, message, 'pending']);
    }
  } catch(e) {}
}

// ═══════════════════════════════════════
// MESSAGE GENERATION
// ═══════════════════════════════════════
function handleGenerate(licenseKey, license, data) {
  const { clients, campaignProp, agentName, tone, intent, customIntent, language } = data;
  if (!clients || !clients.length) return json({ error: 'No clients provided' }, 400);
  
  const plan = license['plan'] || 'starter';
  const dailyLimit = PLAN_LIMITS[plan] || 250;
  const used = getTodayUsage(licenseKey);
  
  // Limit batch size based on remaining
  const remaining = Math.max(0, dailyLimit - used);
  const limitedClients = clients.slice(0, Math.min(clients.length, remaining, 50));
  
  const results = [];
  const lang = language || 'english';
  
  for (const client of limitedClients) {
    let message;
    
    if (GEMINI_API_KEY) {
      try {
        message = callGemini(client, campaignProp, agentName, tone, intent, customIntent, lang);
      } catch(e) {
        // Try backup key
        if (BACKUP_GEMINI_KEY) {
          try { message = callGeminiWithKey(client, campaignProp, agentName, tone, intent, customIntent, lang, BACKUP_GEMINI_KEY); }
          catch(e2) { message = fallbackMessage(client, campaignProp, agentName, tone, intent, customIntent, lang); }
        } else {
          message = fallbackMessage(client, campaignProp, agentName, tone, intent, customIntent, lang);
        }
      }
    } else {
      message = fallbackMessage(client, campaignProp, agentName, tone, intent, customIntent, lang);
    }
    
    results.push({ name: client.name, phone: client.phone, message, intent });
  }
  
  logMessage(licenseKey, { recipientCount: limitedClients.length, campaign: campaignProp, intent, language: lang });
  
  const response = { 
    success: true, 
    messages: results,
    usage: { used: used + limitedClients.length, limit: dailyLimit, remaining: dailyLimit - used - limitedClients.length }
  };
  
  if (clients.length > limitedClients.length) {
    response.warning = 'Limited to ' + limitedClients.length + ' messages (daily limit). ' + (clients.length - limitedClients.length) + ' skipped.';
  }
  
  return json(response);
}

function callGemini(client, campaignProp, agentName, tone, intent, customIntent, language) {
  return callGeminiWithKey(client, campaignProp, agentName, tone, intent, customIntent, language, GEMINI_API_KEY);
}

function callGeminiWithKey(client, campaignProp, agentName, tone, intent, customIntent, language, apiKey) {
  const prompt = buildPrompt(client, campaignProp, agentName, tone, intent, customIntent, language);
  
  const res = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=' + apiKey,
    {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { temperature: 0.9, maxOutputTokens: 300 }
      }),
      muteHttpExceptions: true
    }
  );
  
  if (res.getResponseCode() === 429) {
    // Rate limited — log and throw
    logError({ type: 'gemini_rate_limit', timestamp: new Date().toISOString() });
    throw new Error('Gemini rate limit');
  }
  
  const result = JSON.parse(res.getContentText());
  if (result.candidates && result.candidates[0]) {
    return result.candidates[0].content.parts[0].text.trim();
  }
  throw new Error('Gemini API error: ' + JSON.stringify(result).substring(0, 200));
}

function buildPrompt(client, campaignProp, agentName, tone, intent, customIntent, language) {
  const firstName = (client.name || 'Client').split(' ')[0];
  const isArabic = language === 'arabic';
  
  const intentInstructions = {
    'followup': isArabic ? 'متابعة عامة بعد التواصل الأولي. اجعلها عفوية.' : 'General follow-up after initial contact. Keep it casual.',
    'viewing_invite': isArabic ? 'دعوة العميل لمشاهدة العقار. اقترح موعدين محددين.' : 'Invite to view property. Suggest 2 specific times.',
    'price_drop': isArabic ? 'تنبيه بتخفيض السعر. اخلق إلحاحاً دون ضغط.' : 'Alert about price drop. Create urgency without pressure.',
    'new_listing': isArabic ? 'عقار جديد يطابق معاييرهم. اعرض الصور قبل النشر.' : 'New listing matching criteria. Offer photos before public.',
    'check_interest': isArabic ? 'تحقق بضغط منخفض. اسأل إذا كانوا ما زالوا يبحثون.' : 'Low-pressure check-in. Ask if still searching.',
    'reconnect': isArabic ? 'إعادة تواصل مع عميل بارد. اجعلها شخصية.' : 'Reconnect with cold lead. Make it personal.',
    'open_house': isArabic ? 'دعوة لبيت مفتوح. اذكر التاريخ والوقت.' : 'Open house invite. Mention date and time.',
    'custom': customIntent || (isArabic ? 'اسأل إذا كانوا مهتمين' : 'Ask if interested')
  };

  return isArabic
    ? `أنت وكيل عقارات في دبي تكتب رسالة واتساب. العميل: ${client.name}. اهتمامه: ${client.interest || 'عقار في دبي'}. العقار: ${campaignProp || 'عقار مميز'}. الوكيل: ${agentName || 'فريقنا'}. النبرة: ${tone || 'ودية'}. الهدف: ${intentInstructions[intent] || intentInstructions['followup']}. القواعد: استخدم الاسم الأول فقط "${firstName}". ٦٠-٩٠ كلمة. رمز تعبيري واحد كحد أقصى. اختم بسؤال. لا تحيات رسمية. استخدم اللهجة الخليجية. اكتب الرسالة فقط.`
    : `You are a Dubai real estate agent writing a WhatsApp message. Client: ${client.name}. Interest: ${client.interest || 'property in Dubai'}. Property: ${campaignProp || 'a prime property'}. Agent: ${agentName || 'our team'}. Tone: ${tone || 'Friendly'}. Intent: ${intentInstructions[intent] || intentInstructions['followup']}. Rules: First name only "${firstName}". 60-90 words max. Sound like a real WhatsApp message. Max 2 emojis. End with ONE question or CTA. No formal greetings. Output ONLY the message text.`;
}

function fallbackMessage(client, campaignProp, agentName, tone, intent, customIntent, language) {
  const firstName = (client.name || 'Client').split(' ')[0];
  const prop = campaignProp || 'a prime property';
  const isArabic = language === 'arabic';
  
  if (isArabic) {
    const t = {
      'followup': [`مرحباً ${firstName}، فقط أردت المتابعة بعد حديثنا عن ${client.interest || 'العقار'}. هل كان لديك وقت للتفكير؟ لا ضغط 😊`],
      'viewing_invite': [`${firstName}، يمكنني ترتيب معاينة خاصة لـ ${prop}! لدي مواعيد غداً ٤ مساءً أو الخميس ١١ صباحاً. أي وقت يناسبك؟ 🏠`],
      'price_drop': [`${firstName}، تحديث سريع — ${prop} تم تخفيض سعره. البائع متحمس. هل تريد التفاصيل الجديدة؟ 🔥`],
      'new_listing': [`${firstName}، تم إدراجه هذا الصباح — ${prop} يطابق معاييرك. هل تريد صوراً قبل النشر؟ 🆕`],
      'check_interest': [`${firstName}، هل ما زلت تبحث عن ${client.interest || 'عقار'}؟ إذا تغيرت معاييرك، يسعدني تحديث بحثي. 😊`],
      'reconnect': [`${firstName}، مر وقت طويل! تذكرت أنك كنت تبحث عن ${client.interest || 'عقار'} — هناك ${prop} يستحق النظر 👋`],
      'open_house': [`${firstName}، أنت مدعو! 🎉 بيت مفتوح لـ ${prop} السبت ٢-٥ مساءً. هل يمكنني الاعتماد عليك؟`],
      'custom': [`مرحباً ${firstName}، ${customIntent || 'سؤال سريع — هل ما زلت مهتماً؟'} 🙂`]
    };
    return (t[intent] || t['followup'])[0];
  }
  
  const t = {
    'followup': [`Hey ${firstName}, just checking in after our chat about ${client.interest || 'the property'}. Had any time to think? No pressure 😊`],
    'viewing_invite': [`${firstName}, I can get you into ${prop} for a private viewing! Slots tomorrow 4pm or Thursday 11am. Which works? 🏠`],
    'price_drop': [`${firstName}, ${prop} just had a price reduction. Seller is motivated. Want updated details? 🔥`],
    'new_listing': [`${firstName}, just listed — ${prop} matches your criteria. Want photos before portals? 🆕`],
    'check_interest': [`${firstName}, still searching for ${client.interest || 'a property'}? Happy to update my search if criteria changed. Where are you at? 😊`],
    'reconnect': [`${firstName}, been a while! ${prop} worth seeing if you're still looking. No pressure 👋`],
    'open_house': [`${firstName}, open house for ${prop} this Saturday 2-5pm. Refreshments provided. Can I count you in? 🎉`],
    'custom': [`Hey ${firstName}, ${customIntent || 'quick question — still interested?'} Let me know! 🙂`]
  };
  return (t[intent] || t['followup'])[0];
}

// ═══════════════════════════════════════
// LISTING GENERATION
// ═══════════════════════════════════════
function handleListing(licenseKey, data) {
  let listing;
  
  if (GEMINI_API_KEY) {
    try {
      listing = callGeminiForListing(data, GEMINI_API_KEY);
    } catch(e) {
      try { listing = callGeminiForListing(data, BACKUP_GEMINI_KEY); }
      catch(e2) { listing = fallbackListingGen(data); }
    }
  } else {
    listing = fallbackListingGen(data);
  }
  
  logUsage(licenseKey, 'generate_listing', { community: data.community, style: data.style });
  return json({ success: true, listing });
}

function callGeminiForListing(data, apiKey) {
  const prompt = `Write a Dubai real estate listing. Type: ${data.propertyType}. BR: ${data.bedrooms}. BA: ${data.bathrooms}. Size: ${data.sqft} sqft. Price: AED ${data.price}. Community: ${data.community}. Building: ${data.building || 'N/A'}. Landmarks: ${data.landmarks || 'N/A'}. Features: ${data.features || 'N/A'}. USP: ${data.usp || 'N/A'}. Style: ${data.style}. Return JSON: {"title":"...","desc":"...","featuresList":["..."]}. Title: 8-15 words. Desc: 80-150 words, ${data.style} tone. Output ONLY valid JSON.`;
  
  const res = UrlFetchApp.fetch(
    'https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=' + apiKey,
    { method: 'POST', headers: { 'Content-Type': 'application/json' }, payload: JSON.stringify({ contents: [{ parts: [{ text: prompt }] }], generationConfig: { temperature: 0.8, maxOutputTokens: 500 } }), muteHttpExceptions: true }
  );
  
  const result = JSON.parse(res.getContentText());
  const text = result.candidates[0].content.parts[0].text.trim();
  const jsonMatch = text.match(/\{[\s\S]*\}/);
  if (jsonMatch) return JSON.parse(jsonMatch[0]);
  throw new Error('Invalid JSON');
}

function fallbackListingGen(data) {
  const titles = {
    'Luxury': `Exquisite ${data.bedrooms === 'Studio' ? 'Studio' : data.bedrooms + 'BR'} ${data.propertyType} in ${data.community}`,
    'Professional': `${data.bedrooms}BR ${data.propertyType} | ${data.community}`,
    'Investment': `High ROI ${data.bedrooms}BR ${data.propertyType} — ${data.community}`,
    'Family-Friendly': `Spacious ${data.bedrooms}BR ${data.propertyType} in ${data.community}`,
    'Short-Term Rental': `Premium ${data.bedrooms}BR ${data.propertyType} — Holiday Ready`
  };
  
  return {
    title: titles[data.style] || titles['Luxury'],
    desc: `${data.bedrooms}BR ${data.propertyType.toLowerCase()} in ${data.community}. ${data.sqft || 'Generous'} sqft. Features: ${data.features || 'premium finishes'}. ${data.building ? 'In ' + data.building + '. ' : ''}Near ${data.landmarks || 'amenities'}. ${data.usp || 'Excellent value'}.`,
    featuresList: data.features ? data.features.split(',').map(f => f.trim()).slice(0, 6) : ['Modern kitchen', 'Built-in wardrobes', 'Covered parking', 'Pool', 'Gym']
  };
}

// ═══════════════════════════════════════
// DATA HELPERS
// ═══════════════════════════════════════
function getAllLicenses() {
  const data = LICENSES.getDataRange().getValues();
  const headers = data[0].map(h => h.toString().trim().toLowerCase());
  const licenses = [];
  for (let i = 1; i < data.length; i++) {
    const obj = {};
    headers.forEach((h, idx) => obj[h] = data[i][idx] || '');
    licenses.push({
      key: obj['license key'] || '', agencyName: obj['agency name'] || '',
      plan: obj['plan'] || 'starter', status: obj['status'] || 'active',
      created: obj['created'] || '', expires: obj['expires'] || '',
      agentName: obj['agent name'] || '', email: obj['email'] || '',
      agentPhone: obj['agent phone'] || ''
    });
  }
  return licenses;
}

function getAllPayments() {
  try {
    const sheet = SHEET.getSheetByName('Payments');
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    const payments = [];
    for (let i = 1; i < data.length; i++) {
      payments.push({ date: data[i][0] || '', clientKey: data[i][1] || '', clientName: data[i][2] || '', amount: parseInt(data[i][3]) || 0, type: data[i][4] || 'setup' });
    }
    return payments;
  } catch(e) { return []; }
}

function getRecentActivity() {
  try {
    const data = USAGE.getDataRange().getValues();
    const activity = [];
    for (let i = 1; i < Math.min(data.length, 100); i++) {
      activity.push({ timestamp: data[i][0] || '', key: data[i][1] || '', action: data[i][2] || '', detail: (data[i][4] || '').substring(0, 200) });
    }
    return activity.reverse();
  } catch(e) { return []; }
}

function getTodayUsage(key) {
  try {
    const data = USAGE.getDataRange().getValues();
    const today = new Date().toDateString();
    let count = 0;
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === key && new Date(data[i][0]).toDateString() === today && (data[i][2] === 'generate' || data[i][2] === 'log_send')) count++;
    }
    return count;
  } catch(e) { return 0; }
}

function getRecentUsageForKey(key, minutes) {
  try {
    const data = USAGE.getDataRange().getValues();
    const since = new Date(Date.now() - minutes * 60 * 1000);
    const usage = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === key && new Date(data[i][0]) > since) {
        usage.push({ timestamp: data[i][0], action: data[i][2] });
      }
    }
    return usage;
  } catch(e) { return []; }
}

function getAverageDailyUsage(key, days) {
  try {
    const data = USAGE.getDataRange().getValues();
    const since = new Date(Date.now() - days * 24 * 60 * 60 * 1000);
    const dailyCounts = {};
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === key && new Date(data[i][0]) > since) {
        const day = new Date(data[i][0]).toDateString();
        dailyCounts[day] = (dailyCounts[day] || 0) + 1;
      }
    }
    const counts = Object.values(dailyCounts);
    return counts.length ? counts.reduce((a, b) => a + b, 0) / counts.length : 0;
  } catch(e) { return 0; }
}

function getTodayMessages(key) {
  try {
    const data = MESSAGES.getDataRange().getValues();
    const today = new Date().toDateString();
    const messages = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === key && new Date(data[i][0]).toDateString() === today) {
        messages.push({ message: data[i][4] || '' });
      }
    }
    return messages;
  } catch(e) { return []; }
}

function getLastPayment(key) {
  try {
    const sheet = SHEET.getSheetByName('Payments');
    if (!sheet) return null;
    const data = sheet.getDataRange().getValues();
    let last = null;
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === key) {
        const d = new Date(data[i][0]);
        if (!last || d > new Date(last.date)) last = { date: data[i][0], amount: data[i][3] };
      }
    }
    return last;
  } catch(e) { return null; }
}

function getTodayRequestCount() {
  try {
    const data = USAGE.getDataRange().getValues();
    const today = new Date().toDateString();
    let count = 0;
    for (let i = 1; i < data.length; i++) {
      if (new Date(data[i][0]).toDateString() === today) count++;
    }
    return count;
  } catch(e) { return 0; }
}

function getRecentErrors(minutes) {
  try {
    const data = USAGE.getDataRange().getValues();
    const since = new Date(Date.now() - minutes * 60 * 1000);
    const errors = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][2] === 'error' && new Date(data[i][0]) > since) errors.push(data[i]);
    }
    return errors;
  } catch(e) { return []; }
}

// ═══════════════════════════════════════
// LOGGING
// ═══════════════════════════════════════
function logUsage(key, action, data) {
  try {
    USAGE.appendRow([new Date().toISOString(), key || 'unknown', action, '', JSON.stringify(data).substring(0, 500)]);
  } catch(e) {}
}

function logMessage(key, data) {
  try {
    MESSAGES.appendRow([new Date().toISOString(), key, data.recipientCount || 1, data.messageCount || data.recipientCount || 1, data.campaign || '', data.intent || '', data.language || 'english']);
  } catch(e) {}
}

function logAbuseEvent(key, type, data) {
  try {
    USAGE.appendRow([new Date().toISOString(), key, 'abuse_' + type, '', JSON.stringify(data).substring(0, 500)]);
  } catch(e) {}
}

function logSecurityEvent(key, type, data) {
  try {
    USAGE.appendRow([new Date().toISOString(), key || 'unknown', 'security_' + type, '', JSON.stringify(data).substring(0, 300)]);
  } catch(e) {}
}

function logError(err) {
  try {
    USAGE.appendRow([new Date().toISOString(), 'system', 'error', '', JSON.stringify({ message: err.message || err.toString() }).substring(0, 500)]);
  } catch(e) {}
}

// ═══════════════════════════════════════
// UTILS
// ═══════════════════════════════════════
function json(data, code = 200) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}