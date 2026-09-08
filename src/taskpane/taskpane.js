/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global document, Office, DOMParser */

let dialog;
let userAccount = null;
let accessToken = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById("sideload-msg").style.display = "none";
    document.getElementById("app-body").style.display = "flex";
    document.getElementById("run").onclick = run;
    document.getElementById("get-user-info").onclick = getUserInfo;
    document.getElementById("get-department").onclick = getDepartment;

    // Check if we're in compose mode
    const item = Office.context.mailbox.item;
    const isComposeMode = item.itemType === Office.MailboxEnums.ItemType.Message && 
                          item.displayReplyForm === undefined;

    if (isComposeMode) {
      // Show compose features, hide read features
      document.getElementById("compose-features").style.display = "block";
      //document.getElementById("read-features").style.display = "none";

      // Set up compose mode buttons
      document.getElementById("insert-text").onclick = insertSampleText;
    } else {
      // Show read features, hide compose features
      document.getElementById("compose-features").style.display = "none";
      document.getElementById("read-features").style.display = "block";
    }

    // Check if user is already authenticated
    const cachedToken = getCachedToken();
    if (cachedToken) {
      accessToken = cachedToken;
      // Optionally, you could decode the token to get user info or just display a generic message
      document.getElementById("username").textContent = "User authenticated (cached token)";
      console.log("Using cached access token.");
    } else {
      // Authenticate user on load
      authenticateUser();
    }
  }
});

function authenticateUser() {
  const url = window.location.origin + "/auth.html";
  
  const dialogOptions = {
    height: 60,
    width: 30,
    displayInIframe: false
  };

  Office.context.ui.displayDialogAsync(url, dialogOptions, (asyncResult) => {
    if (asyncResult.status === Office.AsyncResultStatus.Failed) {
      console.error("Dialog failed to open:", asyncResult.error.message);
      document.getElementById("username").textContent = "Authentication failed";
      return;
    }

    dialog = asyncResult.value;

    // Listen for messages from the dialog
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, processDialogMessage);
    
    // Handle dialog errors
    dialog.addEventHandler(Office.EventType.DialogEventReceived, (arg) => {
      console.error("Dialog event:", arg);
      if (arg.error === 12006) {
        // Dialog closed by user
        document.getElementById("username").textContent = "Authentication cancelled";
      }
      dialog = null;
    });
  });
}

function processDialogMessage(arg) {
  try {
    const message = JSON.parse(arg.message);
    
    if (message.status === "success") {
      userAccount = message.account;
      accessToken = message.accessToken;
      
      // Cache account info
      cacheToken(accessToken);
      
      // Display username
      displayUsername(userAccount);
      
      console.log("Authentication successful:", userAccount.name);
      
      // Close dialog only on success
      if (dialog) {
        dialog.close();
        dialog = null;
      }
    } else if (message.status === "error") {
      console.error("Authentication error:", message.error);
      document.getElementById("username").textContent = "Authentication failed: " + message.error;
      
      // Close dialog on error
      // if (dialog) {
      //   dialog.close();
      //   dialog = null;
      // }
    }
    // Don't close dialog for other message types (e.g., status updates)
  } catch (error) {
    console.error("Error processing dialog message:", error);
    // Don't close dialog on parse errors - might be a progress update
  }
}

function displayUsername(account) {
  if (account) {
    document.getElementById("username").textContent = account.name || account.username;
  }
}

function cacheToken(token) {
  try {
    localStorage.setItem("accessToken", token);
  } catch (error) {
    console.error("Error caching token:", error);
  }
}

function getCachedToken() {
  try {
    const cached = localStorage.getItem("accessToken");
    if (!cached) {
      return null;
    }
    
    // Decode JWT and check expiration
    try {
      const payload = JSON.parse(atob(cached.split('.')[1]));
      const expirationTime = payload.exp * 1000; // Convert to milliseconds
      const currentTime = Date.now();
      
      if (currentTime >= expirationTime) {
        console.log("Cached token has expired");
        localStorage.removeItem("accessToken");
        return null;
      }
      
      console.log(`Token valid for ${Math.floor((expirationTime - currentTime) / 1000 / 60)} more minutes`);
      return cached;
    } catch (decodeError) {
      console.error("Error decoding token:", decodeError);
      localStorage.removeItem("accessToken");
      return null;
    }
  } catch (error) {
    console.error("Error retrieving cached token:", error);
    return null;
  }
}

async function getUserInfo() {
  if (!accessToken) {
    document.getElementById("user-details").innerHTML = "<p style='color: red;'>No access token available. Please authenticate first.</p>";
    return;
  }

  try {
    document.getElementById("user-details").innerHTML = "<p>Loading user information...</p>";
    
    const response = await fetch('https://graph.microsoft.com/v1.0/me', {
      headers: {
        'Authorization': `Bearer ${accessToken}`,
        'Content-Type': 'application/json'
      }
    });
    
    if (!response.ok) {
      throw new Error(`HTTP error! status: ${response.status}`);
    }
    
    const userData = await response.json();
    console.log("User data from Microsoft Graph:", userData);
    
    // Display user information
    const userInfoHtml = `
      <div style="text-align: left; padding: 10px; background: #f3f2f1; border-radius: 4px;">
        <p><b>Display Name:</b> ${userData.displayName || 'N/A'}</p>
        <p><b>Email:</b> ${userData.mail || userData.userPrincipalName || 'N/A'}</p>
        <p><b>Job Title:</b> ${userData.jobTitle || 'N/A'}</p>
        <p><b>Office Location:</b> ${userData.officeLocation || 'N/A'}</p>
        <p><b>Mobile Phone:</b> ${userData.mobilePhone || 'N/A'}</p>
        <p><b>User ID:</b> ${userData.id || 'N/A'}</p>
      </div>
    `;
    document.getElementById("user-details").innerHTML = userInfoHtml;
    
  } catch (error) {
    console.error("Error fetching user data:", error);
    document.getElementById("user-details").innerHTML = `<p style='color: red;'>Error: ${error.message}</p>`;
  }
}

/**
 * Calls the EWS ResolveNames operation for the current user and displays the
 * resolved Department. ReturnFullContactData is set so the contact details
 * (including Department) are included in the response.
 */
function getDepartment(event) {
  if (event) {
    event.preventDefault();
  }

  const departmentInfo = document.getElementById("department-info");
  departmentInfo.innerHTML = "<p>Resolving names via EWS...</p>";

  const userEmail = Office.context.mailbox.userProfile.emailAddress;
  const ewsRequest = buildResolveNamesRequest(userEmail);

  Office.context.mailbox.makeEwsRequestAsync(ewsRequest, (asyncResult) => {
    if (asyncResult.status === Office.AsyncResultStatus.Failed) {
      console.error("EWS request failed:", asyncResult.error.message);
      departmentInfo.innerHTML = `<p style='color: red;'>EWS request failed: ${asyncResult.error.message}</p>`;
      return;
    }

    const department = parseDepartmentFromResponse(asyncResult.value);
    if (department) {
      departmentInfo.innerHTML = `
        <div style="text-align: left; padding: 10px; background: #f3f2f1; border-radius: 4px;">
          <p><b>User:</b> ${userEmail}</p>
          <p><b>Department:</b> ${department}</p>
        </div>
      `;
    } else {
      departmentInfo.innerHTML = "<p style='color: red;'>Department not found in the EWS response.</p>";
    }
  });
}

/**
 * Builds the SOAP XML for the EWS ResolveNames operation.
 * ReturnFullContactData="true" ensures the Department (and other contact
 * details) are returned for the resolved user.
 */
function buildResolveNamesRequest(emailAddress) {
  return `<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
               xmlns:xsd="http://www.w3.org/2001/XMLSchema"
               xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"
               xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">
  <soap:Header>
    <t:RequestServerVersion Version="Exchange2013" />
  </soap:Header>
  <soap:Body>
    <m:ResolveNames xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"
                    ReturnFullContactData="true">
      <m:UnresolvedEntry>${emailAddress}</m:UnresolvedEntry>
    </m:ResolveNames>
  </soap:Body>
</soap:Envelope>`;
}

/**
 * Parses the Department value from an EWS ResolveNames SOAP response.
 */
function parseDepartmentFromResponse(xmlResponse) {
  try {
    const parser = new DOMParser();
    const xmlDoc = parser.parseFromString(xmlResponse, "text/xml");

    const typesNamespace = "http://schemas.microsoft.com/exchange/services/2006/types";
    const departmentNodes = xmlDoc.getElementsByTagNameNS(typesNamespace, "Department");

    if (departmentNodes && departmentNodes.length > 0) {
      return departmentNodes[0].textContent;
    }
    return null;
  } catch (error) {
    console.error("Error parsing EWS response:", error);
    return null;
  }
}

export function run() {
  const subjectContainer = document.getElementById("item-subject");
  document.getElementById("item-body").replaceChildren();

  const displaySubjects = (subjects) => {
    subjectContainer.replaceChildren();

    const subjectLabel = document.createElement("b");
    subjectLabel.textContent = subjects.length > 1 ? "Subjects:" : "Subject:";
    subjectContainer.appendChild(subjectLabel);

    subjects.forEach((subject) => {
      subjectContainer.appendChild(document.createElement("br"));
      subjectContainer.appendChild(document.createTextNode(subject || "(No subject)"));
    });
  };

  Office.context.mailbox.getSelectedItemsAsync((result) => {
    if (result.status === Office.AsyncResultStatus.Succeeded && result.value.length > 0) {
      displaySubjects(result.value.map((item) => item.subject));
      return;
    }

    displaySubjects([Office.context.mailbox.item.subject]);
  });
}

/**
 * Inserts sample text into the email body (compose mode)
 */
function insertSampleText() {
  const item = Office.context.mailbox.item;

  const sampleText = "Hello,\n\nThis is sample text inserted by the add-in.";

  item.body.setSelectedDataAsync(
    sampleText,
    { coercionType: Office.CoercionType.Text },
    (asyncResult) => {
      if (asyncResult.status === Office.AsyncResultStatus.Failed) {
        console.error("Failed to insert text:", asyncResult.error.message);
        showNotification("Error", "Failed to insert text: " + asyncResult.error.message);
      } else {
        console.log("Sample text inserted successfully");
        showNotification("Success", "Sample text inserted into email body");
      }
    }
  );
}



/**
 * Shows a notification message to the user
 */
function showNotification(title, message) {
  const item = Office.context.mailbox.item;

  // Try to show notification if available
  if (item.notificationMessages) {
    item.notificationMessages.replaceAsync(
      "insert-text-notification",
      {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: message,
        icon: "Icon.80x80",
        persistent: false
      }
    );
  }

  // Also log to console
  console.log(`${title}: ${message}`);
}
