Office.onReady(info => {
    console.log("Add-in loaded");
});

async function saveAttachments() {
    const item = Office.context.mailbox.item;
    const attachments = item.attachments;

    if (!attachments || attachments.length === 0) {
        console.error("No attachments found.");
        return;
    }

    for (const att of attachments) {
        await new Promise((resolve) => {
            item.getAttachmentContentAsync(att.id, async (result) => {
                if (result.status === Office.AsyncResultStatus.Succeeded) {

                    const base64 = result.value.content;
                    console.log("Uploading:", att.name);

                    await fetch("https://YOUR-BACKEND.azurewebsites.net/upload", {
                        method: "POST",
                        headers: { "Content-Type": "application/json" },
                        body: JSON.stringify({
                            fileName: att.name,
                            fileBase64: base64
                        })
                    });

                } else {
                    console.error("Failed", result.error);
                }
                resolve();
            });
        });
    }

    console.log("Done");
}


// Required by manifest for command button
function onMessageSaveButton(event) {
    saveAttachments();
    event.completed();
}
