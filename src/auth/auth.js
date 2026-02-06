/*
 * Copyright (c) Microsoft Corporation. All rights reserved. Licensed under the MIT license.
 * See LICENSE in the project root for license information.
 */

/* global Office, msal */

// MSAL Configuration
const msalConfig = {
  auth: {
    clientId: "b856367e-872e-4fcd-935e-0161e4b7ed14",
    authority: "https://login.microsoftonline.com/2ffc3011-bc04-4341-a606-96287dd51227",
    redirectUri: window.location.origin + "/auth.html"
  },
  cache: {
    cacheLocation: "localStorage", // Use localStorage instead of sessionStorage
    storeAuthStateInCookie: false
  }
};

const loginRequest = {
  scopes: ["User.Read"]
};

let msalInstance;

Office.onReady(() => {
  authenticateUser();
});

async function authenticateUser() {
  try {
    const statusElement = document.getElementById("status");
    statusElement.textContent = "Starting authentication...";

    msalInstance = new msal.PublicClientApplication(msalConfig);
    await msalInstance.initialize();

    // Check for ongoing interaction
    const inProgress = msalInstance.getActiveAccount();
    if (inProgress) {
      statusElement.textContent = "Checking existing session...";
    }

    // Check if there's already an account in cache
    const accounts = msalInstance.getAllAccounts();
    
    if (accounts.length > 0) {
      // User already logged in, try silent token acquisition
      statusElement.textContent = "Already logged in, acquiring token...";
      const silentRequest = {
        ...loginRequest,
        account: accounts[0]
      };
      
      try {
        const silentResponse = await msalInstance.acquireTokenSilent(silentRequest);
        statusElement.textContent = "Authentication successful!";
        sendTokenToParent(silentResponse);
        return;
      } catch (silentError) {
        console.log("Silent token acquisition failed:", silentError);
        // If interaction_in_progress, wait and retry
        if (silentError.errorCode === "interaction_in_progress") {
          statusElement.textContent = "Please wait, authentication in progress...";
          await new Promise(resolve => setTimeout(resolve, 2000));
          // Retry once
          try {
            const retryResponse = await msalInstance.acquireTokenSilent(silentRequest);
            statusElement.textContent = "Authentication successful!";
            sendTokenToParent(retryResponse);
            return;
          } catch (retryError) {
            console.log("Retry failed:", retryError);
          }
        }
        
        // Silent acquisition failed, use popup
        statusElement.textContent = "Opening login popup...";
        const popupResponse = await msalInstance.loginPopup(loginRequest);
        statusElement.textContent = "Authentication successful!";
        sendTokenToParent(popupResponse);
      }
    } else {
      // No cached account, use popup for login
      statusElement.textContent = "Opening login popup...";
      const popupResponse = await msalInstance.loginPopup(loginRequest);
      statusElement.textContent = "Authentication successful!";
      sendTokenToParent(popupResponse);
    }
  } catch (error) {
    console.error("Authentication error:", error);
    const statusElement = document.getElementById("status");
    
    // Handle interaction_in_progress specifically
    if (error.errorCode === "interaction_in_progress") {
      statusElement.textContent = "Another login is in progress. Please close any other authentication windows and try again.";
    } else {
      statusElement.textContent = "Authentication failed: " + error.message;
    }
    statusElement.classList.add("error");
    
    // Send error to parent
    sendErrorToParent(error);
  }
}

function sendTokenToParent(authResponse) {
  const message = {
    status: "success",
    account: {
      name: authResponse.account.name,
      username: authResponse.account.username,
      homeAccountId: authResponse.account.homeAccountId
    },
    accessToken: authResponse.accessToken
  };

  // Send message to parent taskpane and close dialog
  Office.context.ui.messageParent(JSON.stringify(message));
}

function sendErrorToParent(error) {
  const message = {
    status: "error",
    error: error.message || "Authentication failed"
  };

  Office.context.ui.messageParent(JSON.stringify(message));
}
