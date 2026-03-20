/**
 * Google Apps Script - Daily Digest Lead Capture
 *
 * SETUP INSTRUCTIONS:
 * 1. Go to https://script.google.com and create a new project
 * 2. Paste this entire code into the editor
 * 3. Click "Deploy" > "New deployment" > Type: "Web app"
 * 4. Set "Execute as: Me" and "Who has access: Anyone"
 * 5. Copy the Web App URL and paste it into index.html (replace YOUR_GOOGLE_APPS_SCRIPT_URL_HERE)
 * 6. Create a Google Sheet called "Daily Digest Leads" and copy its ID from the URL
 * 7. Replace SPREADSHEET_ID below with your Sheet ID
 * 8. Update YOUR_EMAIL with your email address
 * 9. Re-deploy the script after making changes
 */

const SPREADSHEET_ID = '1zdQ5Bp0wq784sS62JwkNJjSG-DgUqyO5gxRiaTrbLRU';
const SHEET_NAME = 'Leads';
const YOUR_EMAIL = 'gals@equitybee.com'; // For notification

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // 1. Save to Google Sheet
    saveToSheet(data);

    // 2. Send auto-reply email with guide
    sendGuideEmail(data.name, data.email);

    // 3. Notify you (optional)
    notifyOwner(data.name, data.email);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: error.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'Daily Digest Lead Capture is running.' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function saveToSheet(data) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);

  // Create sheet with headers if it doesn't exist
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Timestamp', 'Name', 'Email', 'Source', 'Guide Sent', 'Follow-up']);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  }

  sheet.appendRow([
    data.timestamp || new Date().toISOString(),
    data.name,
    data.email,
    data.source || 'landing-page',
    'Yes',
    ''
  ]);
}

function sendGuideEmail(name, email) {
  const firstName = name.split(' ')[0];

  const subject = 'Your Daily Digest Setup Guide';

  const htmlBody = `
    <div style="font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif; max-width: 600px; margin: 0 auto; color: #1a1a1a;">
      <div style="background: #0a0b0f; padding: 32px; border-radius: 12px;">
        <h1 style="color: #f1f5f9; font-size: 24px; margin-bottom: 8px;">/daily-digest</h1>
        <p style="color: #a78bfa; font-size: 14px; margin-bottom: 24px;">Setup Guide - Zero Code Required</p>

        <p style="color: #e2e8f0; font-size: 15px; line-height: 1.7;">Hi ${firstName},</p>

        <p style="color: #cbd5e1; font-size: 15px; line-height: 1.7;">
          Here's your setup guide for the AI-powered daily digest.
          Follow the 5 steps below - the whole thing takes about 15 minutes.
        </p>

        <div style="background: #1e1b4b; border: 1px solid #4338ca; border-radius: 8px; padding: 20px; margin: 24px 0;">
          <p style="color: #a78bfa; font-size: 13px; font-weight: 700; text-transform: uppercase; letter-spacing: 1px; margin-bottom: 8px;">The 5 steps</p>
          <p style="color: #e2e8f0; font-size: 14px; line-height: 2;">
            1. Install Claude Code (3 min)<br>
            2. Connect your data sources - Gmail, Calendar, Slack, etc. (5 min)<br>
            3. Create the /daily-digest skill file in plain English (3 min)<br>
            4. Test it (2 min)<br>
            5. Automate it to run at 06:30 every morning (2 min)
          </p>
        </div>

        <p style="color: #cbd5e1; font-size: 15px; line-height: 1.7;">
          The full interactive guide with code snippets, connector details, and extension examples is attached below.
        </p>

        <p style="color: #cbd5e1; font-size: 15px; line-height: 1.7;">
          The key insight: the skill file is plain English. No code, no syntax. You describe what you want, and Claude builds the logic.
          Want to add a feature? Add a sentence. That's it.
        </p>

        <div style="text-align: center; margin: 32px 0;">
          <a href="https://gals413.github.io/daily-digest-guide/guide.html"
             style="background: #6366f1; color: #fff; padding: 14px 32px; border-radius: 8px; font-weight: 700; font-size: 15px; text-decoration: none; display: inline-block;">
            Open the Full Setup Guide
          </a>
        </div>

        <p style="color: #cbd5e1; font-size: 15px; line-height: 1.7;">
          If you get stuck on any step, reply to this email. I read every message.
        </p>

        <p style="color: #cbd5e1; font-size: 15px; line-height: 1.7;">
          - Gal
        </p>

        <div style="border-top: 1px solid #1e293b; margin-top: 24px; padding-top: 16px;">
          <p style="color: #64748b; font-size: 12px;">
            Gal Steinman, CPA | Head of Finance<br>
            Built by a CPA who types English, not Python.
          </p>
        </div>
      </div>
    </div>
  `;

  GmailApp.sendEmail(email, subject,
    // Plain text fallback
    `Hi ${firstName},\n\nHere's your daily digest setup guide: https://gals413.github.io/daily-digest-guide/guide.html\n\n5 steps, 15 minutes, zero code.\n\nIf you get stuck, reply to this email.\n\n- Gal`,
    {
      htmlBody: htmlBody,
      name: 'Gal Steinman',
      replyTo: 'gals@equitybee.com'
    }
  );
}

function notifyOwner(name, email) {
  GmailApp.sendEmail(
    YOUR_EMAIL,
    'New Daily Digest Lead: ' + name,
    'Name: ' + name + '\nEmail: ' + email + '\nTime: ' + new Date().toISOString() + '\n\nGuide sent automatically.',
    { name: 'Lead Capture Bot' }
  );
}
