/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Office */

Office.onReady(() => {
  // If needed, Office.js is ready to be called.
});

// Global variables for recording
let mediaRecorder;
let audioChunks = [];
let isRecording = false;

/**
 * Shows a notification when the add-in command is executed.
 * @param event {Office.AddinCommands.Event}
 */
function performAction(event) {
    debugger;
  const message = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: "Performed action.",
    icon: "Icon.80x80",
    persistent: true,
  };

  //Shows a notification message.
  Office.context.mailbox.item.notificationMessages.replaceAsync(
    "ActionPerformanceNotification",
    message
  );

  // Be sure to indicate when the add-in command function is complete.
  event.completed();
}

/**
 * Opens a popup window when the corresponding add-in command is executed.
 */
async function openDialog(event) {


    const item = Office.context.mailbox.item;
    // Get data from item
    const payload = {
      itemId: item.itemId || null,          
      subject: item.subject || "",
      from: item.from ? item.from.emailAddress : "",
      to: (item.to || []).map(r => r.emailAddress),
      date: item.dateTimeCreated || item.dateTimeReceived || null,
      itemClass: item.itemClass || ""
    };

    
    Office.context.ui.displayDialogAsync(
        window.location.origin + "/dialog.html",
        { height: 50, width: 40, displayInIframe: true },
        (result) => {
            if (result.status === Office.AsyncResultStatus.Succeeded) {
                const dialog = result.value;

                // When dialog is ready, send the data (wait for a "ready" message from the dialog)
                const sendPayload = () => dialog.messageChild(JSON.stringify({ type: "itemData", data: payload }));

                // Handle message received from dialog (user clicked button)
                dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg) => {
                  try {
                    const msg = JSON.parse(arg.message);
                    if (msg && msg.status === "ready") {
                      sendPayload();
                    }
                    // If the dialog sends a "done" message, we can close and complete
                    if (msg && msg.status === "done") {
                      
                      dialog.close();
                      
                      event.completed();

                    }
                  } catch (e) {
                    // non-JSON messages or other errors
                    console.error("Error parsing dialog message:", e);
                  }
                });

                // Security: send anyway after a short delay if no "ready" message arrives
                //setTimeout(sendPayload, 300);

                // Handle dialog closed event (user closed window with X or other means)
                dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
                    // DialogEventReceived fires when dialog is closed by user (e.g., clicking X)
                    // arg.error is 12006 when user closes the dialog
                    event.completed();
                });
            } else {
                console.error(result.error);
                event.completed();
            }
        }
    );
}


/**
 * Starts or stops microphone recording.
 * @param event {Office.AddinCommands.Event}
 */
async function recordAudio(event) {
  try {
    if (!isRecording) {
      await startRecording();
      showNotification("Recording started...", "Icon.80x80");
    } else {
      await stopRecording();
      showNotification("Recording stopped and saved.", "Icon.80x80");
    }
  } catch (error) {
    showNotification(`Error: ${error.message}`, "Icon.80x80");
    console.error("Recording error:", error);
  }

  event.completed();
}

/**
 * Starts recording audio from the microphone.
 */
async function startRecording() {
  // Request microphone access
  const stream = await navigator.mediaDevices.getUserMedia({ audio: true });
  
  // Create MediaRecorder instance
  mediaRecorder = new MediaRecorder(stream);
  audioChunks = [];

  // Collect audio data
  mediaRecorder.ondataavailable = (event) => {
    if (event.data.size > 0) {
      audioChunks.push(event.data);
    }
  };

  // Handle recording stop
  mediaRecorder.onstop = () => {
    const audioBlob = new Blob(audioChunks, { type: "audio/webm" });
    const audioUrl = URL.createObjectURL(audioBlob);
    
    // Download the recorded audio
    downloadAudio(audioUrl);
    
    // Stop all tracks to release microphone
    stream.getTracks().forEach(track => track.stop());
  };

  // Start recording
  mediaRecorder.start();
  isRecording = true;
}

/**
 * Stops the current recording.
 */
async function stopRecording() {
  if (mediaRecorder && mediaRecorder.state !== "inactive") {
    mediaRecorder.stop();
    isRecording = false;
  }
}

/**
 * Downloads the recorded audio file.
 * @param {string} audioUrl - The URL of the audio blob
 */
function downloadAudio(audioUrl) {
  const timestamp = new Date().toISOString().replace(/[:.]/g, "-");
  const link = document.createElement("a");
  link.href = audioUrl;
  link.download = `recording-${timestamp}.webm`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

/**
 * Shows a notification message.
 * @param {string} message - The message to display
 * @param {string} icon - The icon to display
 */
function showNotification(message, icon) {
  const notificationMessage = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: message,
    icon: icon,
    persistent: true,
  };

  Office.context.mailbox.item.notificationMessages.replaceAsync(
    "RecordingNotification",
    notificationMessage
  );
}

/**
 * Writes sample text into the current email body.
 * @param event {Office.AddinCommands.Event}
 */
function performWriteAction(event) {
  const sampleText = "This is a sample text inserted by the Outlook add-in.";

  // Insert the text at the current cursor position in the email body
  Office.context.mailbox.item.body.setSelectedDataAsync(
    sampleText,
    { coercionType: Office.CoercionType.Text },
    (asyncResult) => {
      if (asyncResult.status === Office.AsyncResultStatus.Succeeded) {
        showNotification("Sample text inserted successfully.", "Icon.80x80");
      } else {
        showNotification(`Error: ${asyncResult.error.message}`, "Icon.80x80");
        console.error("Write error:", asyncResult.error);
      }

      event.completed();
    }
  );
}

// Register the functions with Office.
Office.actions.associate("performAction", performAction);
Office.actions.associate("recordAudio", recordAudio);
Office.actions.associate("openDialog", openDialog);
Office.actions.associate("performWriteAction", performWriteAction);