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
function action(event) {
    debugger;
  const message = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: "Performed action.",
    icon: "Icon.80x80",
    persistent: true,
  };

  // Show a notification message.
  Office.context.mailbox.item.notificationMessages.replaceAsync(
    "ActionPerformanceNotification",
    message
  );

  // Be sure to indicate when the add-in command function is complete.
  event.completed();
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

// Register the functions with Office.
Office.actions.associate("action", action);
Office.actions.associate("recordAudio", recordAudio);
