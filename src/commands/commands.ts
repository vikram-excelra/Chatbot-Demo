/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Office */

Office.onReady(() => {
  // If needed, Office.js is ready to be called.
});

/**
 * Shows a notification when the add-in command is executed.
 * @param event
 */
function action(event: Office.AddinCommands.Event) {
  const message: Office.NotificationMessageDetails = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: "Performed action.",
    icon: "Icon.80x80",
    persistent: true,
  };

  // Show a notification message.
  Office.context.mailbox.item?.notificationMessages.replaceAsync(
    "ActionPerformanceNotification",
    message
  );

  // Be sure to indicate when the add-in command function is complete.
  event.completed();
}

// Called from manifest <FunctionName>
async function onNewOptionClicked(event) {
  try {
    await Word.run(async (context) => {
      const selection = context.document.getSelection();
      selection.load("text");
      await context.sync();

      const selectedText = selection.text || "";
      console.log("Selected text:", selectedText);

      // Preferred: BroadcastChannel (fast & simple)
      if (typeof BroadcastChannel !== "undefined") {
        const bc = new BroadcastChannel("contoso-copy-text");
        bc.postMessage({ text: selectedText, from: "commands" });
        bc.close();
      } else {
        // Fallback: localStorage (use timestamp to force change)
        const payload = { text: selectedText, ts: Date.now() };
        try {
          localStorage.setItem("contoso-copy-text", JSON.stringify(payload));
        } catch (err) {
          console.error("localStorage set failed:", err);
        }
      }
    });
  } catch (err) {
    console.error("onNewOptionClicked error:", err);
  } finally {
    // always signal completion to Office
    try { event.completed(); } catch (e) { /* ignore */ }
  }
}
// Register the function with Office.
Office.actions.associate("action", action);

if (typeof window !== "undefined") {
  (window as any).onNewOptionClicked = onNewOptionClicked;
}