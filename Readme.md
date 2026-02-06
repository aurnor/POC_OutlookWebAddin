Add-in created with yeoman generator: https://learn.microsoft.com/en-us/office/dev/add-ins/develop/yeoman-generator-overview

After cloning this repo: npm install  

To sart the add-in (sideloading), open a cmd prompt and run: npm start

To stop and uninstall the add-in: npm stop
  
This add-in: 
- Authenticates user from auth.html page on Entra ID using msal.js (when opening the task pane)
- Once authenticated, user can call Microsoft Graph from the task pane
- allow user record his voice and download the audio file