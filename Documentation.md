Technical Documentation: AI Proofreading Feedback Loop (Word Add-in + Google Sheets)
1. Executive Summary
This document outlines the architecture, implementation, and deployment of a zero-cost, human-in-the-loop (HITL) feedback system for an Arabic AI Proofreading workflow in Microsoft Word.
Problem Statement
An AI pipeline processes Arabic .docx files by enabling Track Changes (insertions/deletions) and adding Comments. Human proofreaders then review these documents offline using Microsoft Word Desktop. Previously, when a proofreader rejected an AI edit or deleted an AI comment, that feedback was lost.
Solution
A lightweight Microsoft Word Web Add-in (Office.js) that opens as a side task pane inside Word Desktop. It lists all AI Tracked Changes and Comments, allows the proofreader to navigate to, accept, or reject them, and requires a short rejection reason whenever an item is rejected or deleted. Upon confirmation, the Add-in automatically removes the edit/comment from the document and logs the document name, original paragraph context, AI edit/comment, reviewer name, and rejection reason to an online Google Sheet in real time.
2. System Architecture & Data Flow
The architecture relies on a 100% free, serverless stack requiring zero backend maintenance:
Text
+-------------------------------------------------------+
|             Proofreader's PC (Word Desktop)           |
|                                                       |
|  [ .docx Document ] <---> [ Word Add-in Task Pane ]   |
|  (Track Changes &         (HTML/JS + Office.js API)   |
|   Comments)                        |                  |
+------------------------------------|------------------+
                                     |
          1. Loads UI (HTTPS)        | 2. HTTP POST (JSON payload
             from Static CDN         |    as text/plain)
                     |               v
                     |    +----------------------------------+
+--------------------+--+ |    Google Apps Script Web App    |
|     GitHub Pages      | |  (doPost + LockService Queue)    |
| (index.html, icon.png)| +----------------|-----------------+
+-----------------------+                  |
                                           | 3. Appends Row
                                           v
                          +----------------------------------+
                          |          Google Sheets           |
                          | (Central Feedback & RLHF Dataset)|
                          +----------------------------------+
Key Components
Frontend (Word Add-in): Single-file static web app (index.html) using Microsoft's Office.js library, hosted over HTTPS on GitHub Pages.
Manifest (manifest.xml): XML configuration file installed once on each proofreader's machine to register the Add-in button in Word's Ribbon (Home tab).
Backend Webhook (Google Apps Script): Serverless doPost(e) endpoint protected with LockService to safely handle concurrent writes.
Database (Google Sheets): Stores structured rejection logs for prompt engineering, model evaluation, and fine-tuning.
3. Prerequisites & System Requirements
Software & Compatibility
Microsoft Word Desktop Version:
Recommended: Microsoft 365, Word 2021, or Word 2024 (Windows/macOS).
API Requirement Note:
Comments API requires WordApi 1.4+ (supported in Word 2019, 2021, 2024, M365).
Tracked Changes API requires WordApi 1.6+ (supported in Microsoft 365, Word 2021+, and Word on the Web). Older perpetual licenses (e.g., Office 2016/2019) will only display Comments.
Internet Access: Required on the proofreader's machine to load the Add-in UI from GitHub Pages and transmit rejection logs to Google Sheets.
Accounts Needed:
A Google Account (for Google Sheets & Apps Script).
A GitHub Account (a Public repository is required for free GitHub Pages hosting).
4. Step-by-Step Implementation Guide
Phase 1: Backend Setup (Google Sheets + Apps Script)
Step 1.1: Create the Spreadsheet
Create a new Google Sheet (e.g., AI Proofreading Feedback Log).
Populate Row 1 with the following exact column headers:
A1: Timestamp
B1: Document Name
C1: Reviewer Name
D1: Item Type
E1: Original Context
F1: AI Suggestion / Comment
G1: Rejection Reason
Step 1.2: Deploy the Webhook Script
In the Google Sheet menu, go to Extensions > Apps Script.
Delete any default code in Code.gs and paste the following concurrency-safe script:
JavaScript
/**
 * Receives POST requests from the Word Add-in and appends feedback rows safely.
 * Uses LockService to prevent race conditions during concurrent submissions.
 */
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    // Wait up to 15 seconds for other concurrent executions to finish writing
    lock.waitLock(15000);

    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = JSON.parse(e.postData.contents);

    sheet.appendRow([
      new Date(),
      data.docName || "Unknown Document",
      data.reviewer || "Unspecified",
      data.type || "",
      data.originalContext || "",
      data.aiText || "",
      data.reason || ""
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}
Click Save (Ctrl+S).
Click Deploy > New deployment.
Click the gear icon next to Select type and choose Web app.
Configure the deployment:
Description: v1 - Initial Webhook
Execute as: Me
Who has access: Anyone (Required so the Word Add-in can POST without OAuth login prompts).
Click Deploy, authorize permissions when prompted (click Advanced > Go to [Project Name] (unsafe) if shown the unverified app warning).
Copy the generated Web App URL (https://script.google.com/macros/s/.../exec). You will need it in Phase 2.
Updating the Script Later: Always use Deploy > Manage deployments > Edit (Pencil icon) > Version: New version > Deploy. This keeps the Web App URL unchanged.
Phase 2: Frontend Add-in Setup & Hosting (GitHub Pages)
Step 2.1: Create the GitHub Repository
Create a new Public repository on GitHub (e.g., word-ai-reviewer).
Prepare two files to upload to the repository root:
index.html (source code below).
icon.png (any square PNG logo/icon, recommended 80x80 px; Word Desktop requires a valid reachable icon URL).
Step 2.2: Create index.html
Replace YOUR_GOOGLE_SCRIPT_URL_HERE with the Web App URL copied from Phase 1.
Html
Previewing generated HTML could leak the contents of this chat via outbound network requests. Do NOT do this if this chat is sensitive.

<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>مراجع تعديلات الذكاء الاصطناعي</title>
  <!-- Official Microsoft Office.js Library -->
  <script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>
  <style>
    body {
      font-family: 'Segoe UI', Tahoma, Arial, sans-serif;
      padding: 12px;
      margin: 0;
      background-color: #f7f9fc;
      color: #222;
    }
    h3 { margin: 0 0 10px 0; color: #0f4c81; font-size: 16px; }
    label { font-size: 12px; font-weight: bold; display: block; margin-bottom: 4px; }
    input, textarea {
      width: 100%;
      box-sizing: border-box;
      padding: 8px;
      margin-bottom: 10px;
      border: 1px solid #ccc;
      border-radius: 6px;
      font-family: inherit;
      font-size: 13px;
    }
    button {
      padding: 7px 10px;
      border: none;
      border-radius: 5px;
      cursor: pointer;
      font-weight: bold;
      font-family: inherit;
      font-size: 12px;
    }
    button:disabled { opacity: 0.6; cursor: not-allowed; }
    .btn-primary { background: #0f4c81; color: #fff; width: 100%; margin-bottom: 10px; }
    .btn-accept { background: #2e7d32; color: #fff; }
    .btn-reject { background: #c62828; color: #fff; }
    .btn-locate { background: #e0e0e0; color: #333; }
    .warning-banner {
      display: none;
      background: #fff3cd;
      color: #856404;
      padding: 8px;
      border-radius: 6px;
      font-size: 12px;
      margin-bottom: 10px;
      border: 1px solid #ffeeba;
    }
    .card {
      background: #fff;
      border: 1px solid #ddd;
      border-radius: 8px;
      padding: 10px;
      margin-bottom: 10px;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
    }
    .badge {
      display: inline-block;
      font-size: 11px;
      padding: 2px 6px;
      border-radius: 4px;
      margin-bottom: 6px;
      font-weight: bold;
    }
    .badge-comment { background: #fff3cd; color: #856404; }
    .badge-change { background: #d1ecf1; color: #0c5460; }
    .context-text {
      font-size: 12px;
      color: #555;
      background: #f1f1f1;
      padding: 6px;
      border-radius: 4px;
      margin: 6px 0;
      line-height: 1.5;
    }
    .ai-text { font-weight: bold; margin: 4px 0; color: #111; font-size: 13px; }
    .actions { display: flex; gap: 6px; margin-top: 8px; flex-wrap: wrap; }
    #status { font-size: 12px; color: #555; margin-bottom: 10px; }
    /* Rejection Modal */
    #modal {
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(0, 0, 0, 0.55);
      padding: 16px;
      z-index: 1000;
    }
    .modal-content {
      background: #fff;
      padding: 15px;
      border-radius: 8px;
      margin-top: 30px;
      box-shadow: 0 4px 12px rgba(0,0,0,0.2);
    }
  </style>
</head>
<body>
  <h3>مراجعة تعديلات الذكاء الاصطناعي</h3>

  <div id="apiWarning" class="warning-banner">
    تنبيه: إصدار الوورد الحالي قديم ولا يدعم قراءة Track Changes برمجياً (يتم عرض التعليقات فقط). يُنصح باستخدام Office 2021 أو Microsoft 365.
  </div>

  <label for="reviewerName">اسم المدقق:</label>
  <input type="text" id="reviewerName" placeholder="اكتب اسمك هنا..." />

  <button class="btn-primary" id="refreshBtn" onclick="loadItems()">🔄 تحديث قائمة التعديلات والتعليقات</button>

  <div id="status">جاري التهيئة...</div>
  <div id="list"></div>

  <!-- Rejection Reason Modal -->
  <div id="modal">
    <div class="modal-content">
      <h4 style="margin: 0 0 8px 0;">سبب رفض التعديل / حذف التعليق</h4>
      <textarea id="rejectReason" rows="3" placeholder="اشرح باختصار لماذا تعديل الذكاء الاصطناعي غير صحيح..."></textarea>
      <div class="actions">
        <button class="btn-reject" id="confirmRejectBtn" onclick="confirmReject()">تأكيد الرفض وإرسال</button>
        <button class="btn-locate" onclick="closeModal()">إلغاء</button>
      </div>
    </div>
  </div>

  <script>
    // =========================================================================
    // CONFIGURATION: Paste your Google Apps Script Web App URL below
    // =========================================================================
    const GOOGLE_SHEET_URL = "YOUR_GOOGLE_SCRIPT_URL_HERE";

    let currentItems = [];
    let pendingRejectItem = null;

    Office.onReady((info) => {
      if (info.host === Office.HostType.Word) {
        // Restore saved reviewer name from browser localStorage
        document.getElementById("reviewerName").value = localStorage.getItem("reviewerName") || "";

        // Check WordApi 1.6 support for Tracked Changes
        if (!Office.context.requirements.isSetSupported("WordApi", "1.6")) {
          document.getElementById("apiWarning").style.display = "block";
        }
        loadItems();
      }
    });

    /**
     * Extracts the active Word document filename cleanly.
     */
    function getDocumentName() {
      try {
        const url = Office.context.document.url;
        if (url) {
          return decodeURIComponent(url.split(/[\\/]/).pop());
        }
      } catch (e) {
        console.warn("Could not read document URL:", e);
      }
      return "Unsaved Document";
    }

    /**
     * Reads all Comments and Tracked Changes from the active Word document.
     */
    async function loadItems() {
      const listDiv = document.getElementById("list");
      const statusDiv = document.getElementById("status");
      listDiv.innerHTML = "";
      currentItems = [];
      statusDiv.innerText = "جاري قراءة الملف...";

      try {
        await Word.run(async (context) => {
          // 1. Load Comments (WordApi 1.4+)
          const comments = context.document.body.getComments();
          comments.load("items");
          await context.sync();

          const commentMeta = comments.items.map((c, idx) => {
            c.load("content, authorName");
            const para = c.getRange().paragraphs.getFirstOrNullObject();
            para.load("text");
            return { c, para, idx };
          });

          // 2. Load Tracked Changes (WordApi 1.6+)
          let changeMeta = [];
          if (Office.context.requirements.isSetSupported("WordApi", "1.6")) {
            const changes = context.document.body.getTrackedChanges();
            changes.load("items");
            await context.sync();

            changeMeta = changes.items.map((ch, idx) => {
              ch.load("text, author, type");
              const para = ch.getRange().paragraphs.getFirstOrNullObject();
              para.load("text");
              return { ch, para, idx };
            });
          }

          await context.sync();

          // Map Comments
          commentMeta.forEach((item) => {
            currentItems.push({
              kind: "comment",
              index: item.idx,
              typeLabel: "Comment",
              aiText: item.c.content,
              originalContext: item.para.isNullObject ? "" : item.para.text
            });
          });

          // Map Tracked Changes
          changeMeta.forEach((item) => {
            currentItems.push({
              kind: "change",
              index: item.idx,
              typeLabel: `TrackChange (${item.ch.type})`,
              aiText: item.ch.text,
              originalContext: item.para.isNullObject ? "" : item.para.text
            });
          });
        });

        renderList();
        statusDiv.innerText = `تم العثور على ${currentItems.length} عنصر للمراجعة.`;
      } catch (error) {
        statusDiv.innerText = "حدث خطأ: " + error.message;
        console.error(error);
      }
    }

    /**
     * Renders cards in the Task Pane UI.
     */
    function renderList() {
      const listDiv = document.getElementById("list");
      if (currentItems.length === 0) {
        listDiv.innerHTML = "<p style='text-align:center; color:#777; font-size:13px;'>لا توجد تعديلات أو تعليقات حالياً 🎉</p>";
        return;
      }

      currentItems.forEach((item, i) => {
        const badgeClass = item.kind === "comment" ? "badge-comment" : "badge-change";
        const snippet = item.originalContext.length > 160
          ? item.originalContext.substring(0, 160) + "..."
          : item.originalContext;

        const card = document.createElement("div");
        card.className = "card";
        card.innerHTML = `
          <span class="badge ${badgeClass}">${escapeHtml(item.typeLabel)}</span>
          <div class="ai-text">${escapeHtml(item.aiText)}</div>
          <div class="context-text"><strong>السياق:</strong> ${escapeHtml(snippet)}</div>
          <div class="actions">
            <button class="btn-locate" onclick="locateItem(${i})">👁️ عرض</button>
            ${item.kind === "change" ? `<button class="btn-accept" onclick="acceptItem(${i})">✅ قبول</button>` : ""}
            <button class="btn-reject" onclick="openRejectModal(${i})">❌ رفض وحذف</button>
          </div>
        `;
        listDiv.appendChild(card);
      });
    }

    /**
     * Scrolls Word to and highlights the selected comment or tracked change.
     */
    async function locateItem(i) {
      const item = currentItems[i];
      await Word.run(async (context) => {
        if (item.kind === "comment") {
          const comments = context.document.body.getComments();
          comments.load("items");
          await context.sync();
          comments.items[item.index].getRange().select();
        } else {
          const changes = context.document.body.getTrackedChanges();
          changes.load("items");
          await context.sync();
          changes.items[item.index].getRange().select();
        }
        await context.sync();
      });
    }

    /**
     * Accepts a Tracked Change in Word without logging a rejection.
     */
    async function acceptItem(i) {
      const item = currentItems[i];
      await Word.run(async (context) => {
        const changes = context.document.body.getTrackedChanges();
        changes.load("items");
        await context.sync();
        changes.items[item.index].accept();
        await context.sync();
      });
      loadItems();
    }

    function openRejectModal(i) {
      pendingRejectItem = currentItems[i];
      document.getElementById("rejectReason").value = "";
      document.getElementById("modal").style.display = "block";
      document.getElementById("rejectReason").focus();
    }

    function closeModal() {
      document.getElementById("modal").style.display = "none";
      pendingRejectItem = null;
    }

    /**
     * Rejects/Deletes the item in Word and sends the feedback payload to Google Sheets.
     */
    async function confirmReject() {
      const reason = document.getElementById("rejectReason").value.trim();
      if (!reason) {
        alert("من فضلك اكتب سبب الرفض أولاً.");
        return;
      }

      const reviewer = document.getElementById("reviewerName").value.trim() || "مدقق";
      localStorage.setItem("reviewerName", reviewer);

      const confirmBtn = document.getElementById("confirmRejectBtn");
      confirmBtn.disabled = true;
      confirmBtn.innerText = "جاري الإرسال...";

      const item = pendingRejectItem;

      try {
        // 1. Apply Rejection / Deletion inside the Word document
        await Word.run(async (context) => {
          if (item.kind === "comment") {
            const comments = context.document.body.getComments();
            comments.load("items");
            await context.sync();
            comments.items[item.index].delete();
          } else {
            const changes = context.document.body.getTrackedChanges();
            changes.load("items");
            await context.sync();
            changes.items[item.index].reject();
          }
          await context.sync();
        });

        // 2. POST feedback to Google Sheets
        // NOTE: 'text/plain' is intentionally used to avoid CORS preflight (OPTIONS) failures on Google Apps Script.
        await fetch(GOOGLE_SHEET_URL, {
          method: "POST",
          headers: { "Content-Type": "text/plain;charset=utf-8" },
          body: JSON.stringify({
            docName: getDocumentName(),
            reviewer: reviewer,
            type: item.typeLabel,
            originalContext: item.originalContext,
            aiText: item.aiText,
            reason: reason
          })
        });

        closeModal();
        loadItems();
      } catch (err) {
        alert("حدث خطأ أثناء التنفيذ: " + err.message);
        console.error(err);
      } finally {
        confirmBtn.disabled = false;
        confirmBtn.innerText = "تأكيد الرفض وإرسال";
      }
    }

    /**
     * Escapes HTML characters to prevent XSS or rendering issues.
     */
    function escapeHtml(text) {
      const div = document.createElement("div");
      div.innerText = text || "";
      return div.innerHTML;
    }
  </script>
</body>
</html>

Step 2.3: Enable GitHub Pages
Upload index.html and icon.png to your repository's main branch.
Go to repository Settings > Pages.
Under Build and deployment > Branch, select main and / (root), then click Save.
Wait ~1–2 minutes and verify your site is live at:
https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/index.html
https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/icon.png
Phase 3: Create the Add-in Manifest (manifest.xml)
Create a UTF-8 encoded file named manifest.xml. Replace all instances of <GITHUB_USERNAME> and <REPO_NAME> with your actual GitHub values.
Xml
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">

  <!-- Unique GUID identifying this Add-in -->
  <Id>d8a3f921-4c7b-4e1a-9b2d-8f5e6a1c3d90</Id>
  <Version>1.0.0.0</Version>
  <ProviderName>AI Proofreader</ProviderName>
  <DefaultLocale>en-US</DefaultLocale>
  <DisplayName DefaultValue="مراجع تعديلات AI"/>
  <Description DefaultValue="مراجعة تعديلات وتعليقات الذكاء الاصطناعي وتسجيل أسباب الرفض"/>
  <IconUrl DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/icon.png"/>
  <HighResolutionIconUrl DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/icon.png"/>
  <SupportUrl DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/"/>

  <Hosts>
    <Host Name="Document"/>
  </Hosts>

  <DefaultSettings>
    <SourceLocation DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/index.html"/>
  </DefaultSettings>

  <Permissions>ReadWriteDocument</Permissions>

  <VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
    <Hosts>
      <Host xsi:type="Document">
        <DesktopFormFactor>
          <ExtensionPoint xsi:type="PrimaryCommandSurface">
            <OfficeTab id="TabHome">
              <Group id="AIProofreadGroup">
                <Label resid="GroupLabel"/>
                <Icon>
                  <bt:Image size="16" resid="Icon.16x16"/>
                  <bt:Image size="32" resid="Icon.32x32"/>
                  <bt:Image size="80" resid="Icon.80x80"/>
                </Icon>
                <Control xsi:type="Button" id="OpenTaskpaneBtn">
                  <Label resid="BtnLabel"/>
                  <Supertip>
                    <Title resid="BtnLabel"/>
                    <Description resid="BtnTooltip"/>
                  </Supertip>
                  <Icon>
                    <bt:Image size="16" resid="Icon.16x16"/>
                    <bt:Image size="32" resid="Icon.32x32"/>
                    <bt:Image size="80" resid="Icon.80x80"/>
                  </Icon>
                  <Action xsi:type="ShowTaskpane">
                    <TaskpaneId>AIReviewerPane</TaskpaneId>
                    <SourceLocation resid="TaskpaneUrl"/>
                  </Action>
                </Control>
              </Group>
            </OfficeTab>
          </ExtensionPoint>
        </DesktopFormFactor>
      </Host>
    </Hosts>

    <Resources>
      <bt:Images>
        <bt:Image id="Icon.16x16" DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/icon.png"/>
        <bt:Image id="Icon.32x32" DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/icon.png"/>
        <bt:Image id="Icon.80x80" DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/icon.png"/>
      </bt:Images>
      <bt:Urls>
        <bt:Url id="TaskpaneUrl" DefaultValue="https://<GITHUB_USERNAME>.github.io/<REPO_NAME>/index.html"/>
      </bt:Urls>
      <bt:ShortStrings>
        <bt:String id="GroupLabel" DefaultValue="تدقيق AI"/>
        <bt:String id="BtnLabel" DefaultValue="مراجعة AI"/>
      </bt:ShortStrings>
      <bt:LongStrings>
        <bt:String id="BtnTooltip" DefaultValue="فتح لوحة مراجعة تعديلات وتعليقات الذكاء الاصطناعي"/>
      </bt:LongStrings>
    </Resources>
  </VersionOverrides>
</OfficeApp>
Phase 4: Client Deployment (Sideloading on Word Desktop)
Option A: Windows Desktop (Free — Shared Folder Catalog)
Perform these steps once on each proofreader's Windows PC:
Create a local folder: C:\WordAddins and copy manifest.xml into it.
Right-click C:\WordAddins > Properties > Sharing tab > Share... > click Share > Done.
Copy the resulting Network Path (e.g., \\DESKTOP-PC01\WordAddins).
Open Microsoft Word and navigate to:
File > Options > Trust Center > Trust Center Settings... > Trusted Add-in Catalogs
Paste the Network Path into Catalog Url, click Add catalog, check Show in Menu, and click OK twice.
Restart Microsoft Word completely.
Open any document, go to Home (or Insert) > Add-ins > More Add-ins > SHARED FOLDER.
Select مراجع تعديلات AI and click Add. The ribbon button will now appear permanently in the Home tab.
Option B: macOS Desktop (Free — Local Sideloading)
Copy manifest.xml into:
~/Library/Containers/com.microsoft.Word/Data/Documents/wef (create the wef folder if it does not exist).
Restart Word and load the Add-in via Insert > Add-ins > My Add-ins.
Option C: Enterprise Distribution (If using Microsoft 365 Business)
Admins can upload manifest.xml once via Microsoft 365 Admin Center > Settings > Integrated apps to push the Add-in automatically to all team members without local setup.
5. API Contract & Technical Notes
JSON Payload Structure
The Add-in sends an HTTP POST request to the Google Apps Script Web App URL with the following body:
JSON
{
  "docName": "article_042.docx",
  "reviewer": "أحمد محمد",
  "type": "TrackChange (Added)",
  "originalContext": "الفقرة الكاملة التي تحتوي على التعديل...",
  "aiText": "النص المعدل أو نص التعليق",
  "reason": "السياق اللغوي الأصلي أصح بلاغياً"
}
Why Content-Type: text/plain;charset=utf-8 is Used
Google Apps Script Web Apps do not natively respond to CORS preflight OPTIONS requests triggered by Content-Type: application/json. Sending the JSON string with text/plain classifies the request as a CORS "simple request," bypassing the preflight while still allowing Apps Script to parse JSON.parse(e.postData.contents) cleanly.
6. Scalability, Quotas & Performance Limits
Component	Free Tier Limit	Practical Capacity
Word Add-in (Office.js)	Runs 100% locally on client PC	Unlimited concurrent users
GitHub Pages (Frontend)	100 GB bandwidth / month (~15 KB/load)	Millions of sessions / month
Google Apps Script (Concurrency)	Max 30 simultaneous executions	Supports 100–300+ active proofreaders simultaneously (assuming ~1 rejection/min/user)
Google Apps Script (Daily Runtime)	90 min/day (Free Gmail) / 6 hrs/day (Workspace)	~4,000–5,000 rejections/day (Free) / ~20,000/day (Workspace)
Google Sheets Storage	10,000,000 cells per spreadsheet	~1.4 million rows (recommend archiving every 30,000–50,000 rows to keep sheet UI fast)
7. Troubleshooting Guide
Issue	Probable Cause	Fix
Add-in does not appear in Shared Folder	Invalid XML syntax, broken icon.png URL, or missing UTF-8 encoding.	Verify both index.html and icon.png open in a browser over HTTPS without 404 errors. Ensure manifest.xml is saved as UTF-8.
Comments appear, but Track Changes do not	Word Desktop version does not support WordApi 1.6.	Upgrade to Microsoft 365 or Office 2021+. Check version via File > Account > About Word.
Rejections delete from Word but don't appear in Google Sheets	Apps Script access not set to Anyone, or wrong Web App URL.	Redeploy Apps Script with Execute as: Me and Who has access: Anyone. Confirm GOOGLE_SHEET_URL ends with /exec.
Frontend updates on GitHub don't appear in Word	Office WebView aggressive caching.	Right-click inside the Add-in Task Pane and click Reload (or clear %LOCALAPPDATA%\Microsoft\Office\16.0\Wef\ on Windows).
8. Maintenance & Future Scaling Roadmap
Zero-Touch Updates: Any edits pushed to index.html on GitHub automatically propagate to all proofreaders—no need to redistribute manifest.xml unless ribbon labels/icons change.
Security Hardening (Optional): Since GitHub Pages is public, you can add a simple shared secret key (e.g., apiKey: "your-internal-token") to the payload and validate it inside doPost(e) to reject unauthorized posts.
Migrating Beyond Google Sheets: If daily rejections exceed 5,000/day, replace the GOOGLE_SHEET_URL endpoint in index.html with a dedicated REST API (e.g., Supabase, FastAPI + PostgreSQL, or Firebase) without changing any client installations.
Recommended UX Enhancements:
Add quick-select rejection tags (e.g., خطأ نحوي, تغيير المعنى, مصطلح صحيح) above the textarea to speed up proofreader workflow.
Filter items by authorName (e.g., only display Tracked Changes/Comments authored by "AI Proofreader").