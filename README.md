# PO Manager fixes

## Contents
- login.html              Fixed login page. Signs in against the server (needs the new Code.gs).
- backend/Code.gs         Complete secure Apps Script backend (hashed passwords, login tokens, roles).
- patches/main-js-patches.js        Functions to replace/delete in main.js, and where to add the token.
- patches/add-po-script-block.html  Replacement for the last <script> block of pages/add-po.html.

## Install order (do it in this order, or the app will stop loading)
1. Backend: paste backend/Code.gs into Apps Script. Rename the old "Users" tab to "Users_old".
   Run migrateOldUsers() (or edit + run setupFirstAdmin()), delete "Users_old", run setupSheets(),
   then Deploy > Manage deployments > Edit > New version (Execute as: Me, Access: Anyone).
2. main.js: apply patches/main-js-patches.js (remove fetchAppUsers/saveAppUsers, add token to every request).
3. login.html: replace your current file with the one here.
4. pages/add-po.html: replace the last script block with patches/add-po-script-block.html.
5. Delete users.json from the website. Have every user set a new password.

## Not included
- Full main.js, add-po.html, analytics.html and user-management.html (only part of main.js was shared).
- user-management.html still uses the removed save_users action and needs a rewrite
  for list_users / save_user / delete_user.
- The analytics.html fixes (date handling, drafts, filter panel) were given as patches in the chat.
