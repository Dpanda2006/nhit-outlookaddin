Office.onReady(() => {
  console.log('Add-in ready');
});

// Called from ExecuteFunction in manifest
async function saveToSharePoint(event) {
  try {
    const item = Office.context.mailbox.item;
    const messageId = item.itemId; // Outlook REST id format

    // Flow endpoint (replace with your flow URL)
    const flowUrl = "https://prod-xx.../workflows/xxxx/triggers/manual/paths/invoke?api-version=2016-10-01&sp=...&sig=...";

    const resp = await fetch(flowUrl, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ messageId })
    });

    if (!resp.ok) {
      const text = await resp.text();
      console.error("Flow returned non-OK:", text);
      showResultToUser("error", "Server error while saving. See console.");
      event.completed();
      return;
    }

    const json = await resp.json();
    // json example: { status: 'completed', results: [ {fileName, status, fileUrl, ...}, ... ] }
    if (json.status === "no_attachments") {
      showResultToUser("info", "No attachments found on the email.");
    } else {
      // build user message from results
      const messages = (json.results || []).map(r => {
        if (r.status === "duplicate") return `Duplicate: ${r.fileName} — already saved by ${r.savedBy} on ${r.savedOn}`;
        if (r.status === "saved") return `Saved: ${r.fileName} → ${r.fileUrl}`;
        return `${r.fileName} : ${r.status}`;
      }).join("\n");
      showResultToUser("success", messages || "Done");
    }
  } catch (err) {
    console.error(err);
    showResultToUser("error", "Unexpected error. Check console.");
  } finally {
    event.completed();
  }
}

// Simple UI via notification message in Outlook
function showResultToUser(type, message) {
  // type: 'success' | 'info' | 'error'
  if (Office.context.mailbox.item) {
    Office.context.mailbox.item.notificationMessages.replaceAsync("saveStatus", {
      type: "informationalMessage",
      message: message,
      icon: "iconid", // optional if configured
      persistent: false
    });
  } else {
    alert(message);
  }
}

// Expose globally (manifest ExecuteFunction needs global)
if (typeof window !== "undefined") {
  window.saveToSharePoint = saveToSharePoint;
}
