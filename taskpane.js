
echo "" && \
echo "--- src/taskpane.html ---" && cat /workspace/outlook-missed-call-plugin/src/taskpane.html && \
echo "" && echo "--- src/taskpane.js ---" && cat /workspace/outlook-missed-call-plugin/src/taskpane.js (using tool: shell)
Purpose: Display the files that need to be hosted

=== Files you need to upload ===

--- src/taskpane.html ---
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8"/>
  <meta name="viewport" content="width=device-width, initial-scale=1.0"/>
  <title>Missed Call Follow-Up</title>
  <script src="https://appsforoffice.microsoft.com/lib/1.1/hosted/office.js"></script>
  <style>
    body {
      font-family: "Segoe UI", Tahoma, Geneva, Verdana, sans-serif;
      margin: 16px;
      color: #333;
    }
    h2 { font-size: 16px; margin-bottom: 12px; }
    .info { font-size: 13px; color: #666; margin-bottom: 16px; }
    .field { margin-bottom: 12px; }
    .field label { display: block; font-size: 12px; font-weight: 600; margin-bottom: 4px; }
    .field input, .field textarea {
      width: 100%; padding: 6px 8px; font-size: 13px;
      border: 1px solid #ccc; border-radius: 4px; box-sizing: border-box;
    }
    .field textarea { height: 180px; resize: vertical; }
    button {
      background: #0078d4; color: #fff; border: none; padding: 8px 20px;
      border-radius: 4px; font-size: 13px; cursor: pointer; margin-right: 8px;
    }
    button:hover { background: #106ebe; }
    button:disabled { background: #ccc; cursor: default; }
    #status { margin-top: 12px; font-size: 13px; }
    .success { color: #107c10; }
    .error { color: #d13438; }
  </style>
</head>
<body>
  <h2>📞 Missed Call Follow-Up</h2>
  <div class="info" id="meetingInfo">Loading meeting details...</div>

  <div class="field">
    <label for="recipientEmail">Candidate Email</label>
    <input type="email" id="recipientEmail" placeholder="candidate@example.com"/>
  </div>

  <div class="field">
    <label for="candidateName">Candidate Name</label>
    <input type="text" id="candidateName" placeholder="Candidate's first name"/>
  </div>

  <div class="field">
    <label for="emailBody">Email Body (editable)</label>
    <textarea id="emailBody"></textarea>
  </div>

  <button id="sendBtn" onclick="sendFollowUp()">Send Follow-Up</button>
  <button id="previewBtn" onclick="previewEmail()" style="background:#605e5c;">Preview</button>
  <div id="status"></div>

  <script src="taskpane.js"></script>
</body>
</html>

--- src/taskpane.js ---
/* global Office */

const RESCHEDULE_LINK =
  "https://scheduling.amazon.jobs/?linkId=e8d6ac86-6bcc-4406-93f3-eec27ad0556d";

let meetingSubject = "";
let meetingDate = "";

Office.onReady(function (info) {
  if (info.host === Office.HostType.Outlook) {
    loadMeetingDetails();
  }
});

function loadMeetingDetails() {
  const item = Office.context.mailbox.item;
  meetingSubject = item.subject || "your scheduled interview";

  const start = item.start;
  if (start) {
    meetingDate = new Date(start).toLocaleDateString("en-US", {
      weekday: "long",
      year: "numeric",
      month: "long",
      day: "numeric",
    });
  }

  document.getElementById("meetingInfo").textContent =
    "Meeting: " + meetingSubject + (meetingDate ? " — " + meetingDate : "");

  // Pre-fill candidate email from required attendees
  if (item.requiredAttendees) {
    item.requiredAttendees.getAsync(function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded && result.value.length > 0) {
        const candidate = result.value[0];
        document.getElementById("recipientEmail").value = candidate.emailAddress || "";
        document.getElementById("candidateName").value =
          candidate.displayName ? candidate.displayName.split(" ")[0] : "";
        refreshEmailBody();
      }
    });
  }

  refreshEmailBody();
}

function refreshEmailBody() {
  const name = document.getElementById("candidateName").value.trim() || "there";
  document.getElementById("emailBody").value = buildEmailBody(name);
}

function buildEmailBody(candidateName) {
  return (
    "Dear " + candidateName + ",\n\n" +
    "Thank you for your interest in the opportunity at Amazon. " +
    "I wanted to reach out because we were unable to connect during " +
    (meetingSubject ? "\"" + meetingSubject + "\"" : "our scheduled call") +
    (meetingDate ? " on " + meetingDate : "") + ".\n\n" +
    "We understand that scheduling conflicts happen, and we would love " +
    "to find a time that works better for you. Please use the link below " +
    "to select a new time at your convenience:\n\n" +
    RESCHEDULE_LINK + "\n\n" +
    "If you have any questions or need further assistance, please don't " +
    "hesitate to reply to this email.\n\n" +
    "We look forward to speaking with you soon!\n\n" +
    "Best regards"
  );
}

// Update email body when candidate name changes
document.getElementById("candidateName").addEventListener("input", refreshEmailBody);

function sendFollowUp() {
  var recipient = document.getElementById("recipientEmail").value.trim();
  var body = document.getElementById("emailBody").value.trim();
  var statusEl = document.getElementById("status");

  if (!recipient) {
    statusEl.className = "error";
    statusEl.textContent = "Please enter the candidate's email address.";
    return;
  }

  var subject = "Following Up — " + (meetingSubject || "Missed Call") + " Reschedule";

  // Convert plain text body to HTML for the email
  var htmlBody =
    "<html><body style='font-family:Segoe UI,sans-serif;font-size:14px;color:#333;'>" +
    body
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(new RegExp(RESCHEDULE_LINK.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "g"),
        "<a href='" + RESCHEDULE_LINK + "'>Reschedule Your Interview</a>")
      .replace(/\n/g, "<br/>") +
    "</body></html>";

  Office.context.mailbox.displayNewMessageFormAsync(
    {
      toRecipients: [recipient],
      subject: subject,
      htmlBody: htmlBody,
    },
    function (result) {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        statusEl.className = "success";
        statusEl.textContent = "✓ Follow-up email composed! Review and hit Send.";
      } else {
        statusEl.className = "error";
        statusEl.textContent = "Error composing email: " + result.error.message;
      }
    }
  );
}

function previewEmail() {
  var body = document.getElementById("emailBody").value;
  var recipient = document.getElementById("recipientEmail").value || "(no recipient)";
  var subject = "Following Up — " + (meetingSubject || "Missed Call") + " Reschedule";

  alert("TO: " + recipient + "\nSUBJECT: " + subject + "\n\n" + body);
}
