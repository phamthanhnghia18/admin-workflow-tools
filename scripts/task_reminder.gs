/**
 * Automated Task Deadline Reminder for Google Sheets
 * Scans a master task-tracking sheet and sends email alerts for upcoming or overdue items.
 *
 * Expected columns in 'Tasks' sheet:
 * A: Task ID | B: Task Name | C: Assigned Unit | D: Email | E: Deadline (Date) | F: Status
 */

const CONFIG = {
  SHEET_NAME: 'Tasks',
  DAYS_BEFORE_WARNING: 3,
  COMPLETED_STATUS: 'Completed',
  EMAIL_SUBJECT_PREFIX: '[Task Reminder] '
};

function sendDeadlineReminders() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    Logger.log('Sheet not found: ' + CONFIG.SHEET_NAME);
    return;
  }

  const data = sheet.getDataRange().getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  for (let i = 1; i < data.length; i++) {
    const [taskId, taskName, unit, email, deadlineRaw, status] = data[i];

    if (!email || !deadlineRaw || status === CONFIG.COMPLETED_STATUS) {
      continue;
    }

    const deadline = new Date(deadlineRaw);
    deadline.setHours(0, 0, 0, 0);
    const diffDays = Math.ceil((deadline - today) / (1000 * 60 * 60 * 24));

    if (diffDays <= CONFIG.DAYS_BEFORE_WARNING) {
      const urgency = diffDays < 0
        ? `OVERDUE by ${Math.abs(diffDays)} day(s)`
        : diffDays === 0
          ? 'DUE TODAY'
          : `Due in ${diffDays} day(s)`;

      const subject = `${CONFIG.EMAIL_SUBJECT_PREFIX}${urgency} - ${taskId}: ${taskName}`;
      const body = [
        `Hello ${unit},`,
        '',
        `This is an automated reminder for the following assigned task:`,
        `- Task ID: ${taskId}`,
        `- Description: ${taskName}`,
        `- Deadline: ${Utilities.formatDate(deadline, Session.getScriptTimeZone(), 'yyyy-MM-dd')}`,
        `- Current Status: ${status || 'In Progress'} (${urgency})`,
        '',
        'Please update the tracking sheet once completed.'
      ].join('\n');

      MailApp.sendEmail(email, subject, body);
    }
  }
}
