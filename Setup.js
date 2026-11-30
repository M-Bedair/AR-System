function setupSystemEndpoint_(){ return setupSuite(); }

function seedSettings_() {
  const sh = getSheet_(APP_CONFIG.SHEETS.SETTINGS);
  const rows = [
    ['REPORT_EMAIL_RECIPIENT','Acc@retacalarish.com','Monthly AR report recipient',currentUser_(),new Date()],
    ['REPORT_EMAIL_SUBJECT_PREFIX','Bedair AR Report','Email subject prefix',currentUser_(),new Date()],
    ['CURRENCY','EGP','System currency',currentUser_(),new Date()],
    ['AGING_MODE','MONTHLY','Current / 1M / 2M / 3M / 4M / 5M+',currentUser_(),new Date()]
  ];
  sh.getRange(2,1,rows.length,rows[0].length).setValues(rows);
}

function seedCurrentUser_() {
  const sh = getSheet_(APP_CONFIG.SHEETS.USERS);
  const email = currentUser_();
  sh.getRange(2,1,1,6).setValues([[
    Utilities.getUuid(), email, 'System Admin', 'Admin', true, new Date()
  ]]);
}
