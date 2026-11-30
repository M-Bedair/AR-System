/* =====================================================
   FOLLOW UPS MODULE - V3.7
   ===================================================== */

// Verified against the user-supplied old RETAC and new Bedair workbooks.
var VERIFIED_FOLLOWUP_IDENTITIES = {
  "daf028b7-3421-4e68-8641-f6b5088b4d0c": {
    "Customer_Code": "6",
    "Customer_Name": "Gasco Meals"
  },
  "094313cc-c4bd-4f69-a6b2-69aaf26f17d3": {
    "Customer_Code": "12",
    "Customer_Name": "Petrojet"
  },
  "186e31e5-8ecf-4b39-b8a7-b455c2b48a82": {
    "Customer_Code": "16",
    "Customer_Name": "Egy.Red Crescent"
  },
  "79d351b5-fccf-47ff-87a3-7f14ca4ed48c": {
    "Customer_Code": "18",
    "Customer_Name": "Lucky Tours"
  },
  "f5abd6e0-2013-4aad-9221-e9cccbcf62e5": {
    "Customer_Code": "20",
    "Customer_Name": "Gasco"
  },
  "2de3ae10-4c9b-4667-ac5d-432d22193fe7": {
    "Customer_Code": "25",
    "Customer_Name": "Al Akhbar Sector"
  },
  "0c266b30-8b39-4fc8-a2ba-e24a92e3a769": {
    "Customer_Code": "37",
    "Customer_Name": "Car Gas"
  },
  "06c19650-7bd8-4353-a6ff-7516bedadabb": {
    "Customer_Code": "41",
    "Customer_Name": "Ministry of Health"
  },
  "0aa50760-2274-4779-8b8c-17008583979b": {
    "Customer_Code": "48",
    "Customer_Name": "Travco Travel"
  },
  "2fc3615e-cb2f-43da-89f4-6aac8adf745c": {
    "Customer_Code": "55",
    "Customer_Name": "Misr Petroleum"
  },
  "0b0d64dc-da3e-4cb1-98f7-f11da0a8b09c": {
    "Customer_Code": "57",
    "Customer_Name": "Sinai Governorate"
  },
  "5e16f8cd-e8ce-4f59-8f80-aca5d5d3f411": {
    "Customer_Code": "59",
    "Customer_Name": "Youth&sports Departm"
  },
  "e99ebbea-d3bd-4fac-8bd7-38ef382f92f2": {
    "Customer_Code": "62",
    "Customer_Name": "Egy.Food Bank"
  },
  "fd4aeeed-fb1e-4609-9972-25c1b980d4f5": {
    "Customer_Code": "63",
    "Customer_Name": "Al Azhar University"
  },
  "987e1156-4c8e-46e3-abdb-15ab31f03fff": {
    "Customer_Code": "68",
    "Customer_Name": "Directorate Of Healt"
  },
  "bf092185-9c30-454a-a6b9-a41d61727fd8": {
    "Customer_Code": "100",
    "Customer_Name": "صحة الام والطفل"
  },
  "173491a0-ce31-4551-b37d-985343166f14": {
    "Customer_Code": "182",
    "Customer_Name": "North Sinai Petroleum co(Nospco)"
  },
  "84fbd427-7722-4579-a1d4-11c48d2a37d9": {
    "Customer_Code": "187",
    "Customer_Name": "Ministry Of Culture"
  }
};
function resolveFollowUpRow_(source, records) {
  const norm = v => { const s = String(v || '').trim(); return /^\d+$/.test(s) ? s.replace(/^0+(?=\d)/, '') : s; };
  const id = String(source.Customer_ID || '').trim();
  let matches = records.filter(r => id && String(r.Customer_ID || '').trim() === id);
  if (matches.length) return matches.length === 1 ? matches[0] : null;
  const code = norm(source.Customer_Code || source.Customer_ID);
  matches = records.filter(r => code && norm(r.Customer_Code) === code);
  if (matches.length) return matches.length === 1 ? matches[0] : null;
  const name = String(source.Customer_Name || '').trim().replace(/\s+/g, ' ').toLowerCase();
  matches = records.filter(r => name && String(r.Customer_Name || '').trim().replace(/\s+/g, ' ').toLowerCase() === name);
  return matches.length === 1 ? matches[0] : null;
}

function resolveVerifiedFollowUp_(identity, records) {
  if (!identity) return null;
  const code = v => String(v == null ? '' : v).trim().replace(/^0+(?=\d)/, '');
  const name = v => String(v || '').trim().replace(/\s+/g, ' ').toLowerCase();
  const matches = records.filter(r => code(r.Customer_Code) === code(identity.Customer_Code) &&
    name(r.Customer_Name) === name(identity.Customer_Name));
  return matches.length === 1 ? matches[0] : null;
}

function getFollowUpsEndpoint_() {

  ensureFollowUpStatusColumn_();
  ensureFollowUpEntrySourceColumn_();

  const rows =
    tableToObjects_(
      APP_CONFIG.SHEETS.FOLLOWUPS
    );

  const aging =
    tableToObjects_(
      APP_CONFIG.SHEETS.AR_AGING
    );

  const customers =
    tableToObjects_(
      APP_CONFIG.SHEETS.CUSTOMERS
    );

  const customerMap = {};

  customers.forEach(
    function (row) {
      customerMap[
        String(row.Customer_ID || '')
      ] = row;
    }
  );

  const agingMap = {};

  aging.forEach(
    function (row) {
      agingMap[
        String(row.Customer_ID || '')
      ] = row;
    }
  );

  return rows
    .filter(
      function (row) {
        return String(
          row.Entry_Source || ''
        ).trim() === 'WebApp';
      }
    )
    .map(
      function (row) {

        // Preserve the original working ID lookup before trying legacy code/name bridges.
        const originalId = String(row.Customer_ID || '');
        const verified = VERIFIED_FOLLOWUP_IDENTITIES[originalId];
        const customer = verified ? (resolveVerifiedFollowUp_(verified, customers) || {}) :
          (customerMap[originalId] || resolveFollowUpRow_(row, customers) || {});
        const master = RETAC_MASTER_CUSTOMERS_V44.find(r =>
          String(r[0]).replace(/^0+(?=\d)/, '') === String(row.Customer_ID || '').replace(/^0+(?=\d)/, ''));
        const reference = Object.assign({}, row, customer);
        if (!reference.Customer_Name && master) reference.Customer_Name = master[1];
        const currentAging = verified ? (resolveVerifiedFollowUp_(verified, aging) || {}) :
          (agingMap[originalId] || resolveFollowUpRow_(reference, aging) || {});

        return {
          FollowUp_ID:
            String(
              row.FollowUp_ID || ''
            ),

          Customer_ID:
            String(
              currentAging.Customer_ID || customer.Customer_ID || row.Customer_ID || ''
            ),

          Customer_Name:
            String(
              customer.Customer_Name ||
              currentAging.Customer_Name ||
              (verified && verified.Customer_Name) || reference.Customer_Name || 'عميل غير مرتبط'
            ),

          Customer_Code:
            String(
              customer.Customer_Code ||
              currentAging.Customer_Code ||
              ''
            ),

          Balance_Available: Object.prototype.hasOwnProperty.call(currentAging, 'Total_Balance'),
          Total_Balance:
            Number(
              currentAging.Total_Balance || 0
            ),

          FollowUp_Date:
            browserSafeFollowUpDate_(
              row.FollowUp_Date
            ),

          Contact_Person:
            String(
              row.Contact_Person || ''
            ),

          Contact_Method:
            String(
              row.Contact_Method || ''
            ),

          Notes:
            String(
              row.Notes || ''
            ),

          Customer_Response:
            String(
              row.Customer_Response || ''
            ),

          Expected_Payment:
            Number(
              row.Expected_Payment || 0
            ),

          Next_Action:
            String(
              row.Next_Action || ''
            ),

          Next_FollowUp_Date:
            browserSafeFollowUpDate_(
              row.Next_FollowUp_Date
            ),

          AR_Status:
            String(
              row.AR_Status ||
              currentAging.Status ||
              'Normal'
            ),

          Entry_Source:
            String(
              row.Entry_Source || ''
            ),

          Created_By:
            String(
              row.Created_By || ''
            ),

          Created_At:
            browserSafeFollowUpDate_(
              row.Created_At
            )
        };
      }
    )
    .sort(
      function (a, b) {

        const da =
          String(
            a.FollowUp_Date || ''
          );

        const db =
          String(
            b.FollowUp_Date || ''
          );

        return db.localeCompare(da);
      }
    );
}


function saveFollowUpEndpoint_(payload) {

  requireWritePermission_();

  if (!payload) {
    throw new Error(
      'بيانات المتابعة غير موجودة.'
    );
  }

  ensureFollowUpStatusColumn_();
  ensureFollowUpEntrySourceColumn_();

  const customerId =
    String(
      payload.Customer_ID || ''
    ).trim();

  if (!customerId) {
    throw new Error(
      'اختر العميل أولًا.'
    );
  }

  const followUpDate =
    parseFollowUpDate_(
      payload.FollowUp_Date
    ) || new Date();

  const nextFollowUpDate =
    parseFollowUpDate_(
      payload.Next_FollowUp_Date
    );

  const status =
    normalizeARStatus_(
      payload.AR_Status
    );

  const expectedPayment =
    Number(
      payload.Expected_Payment || 0
    ) || 0;

  const record = {
    FollowUp_ID:
      Utilities.getUuid(),

    Customer_ID:
      customerId,

    FollowUp_Date:
      followUpDate,

    Contact_Person:
      String(
        payload.Contact_Person || ''
      ).trim(),

    Contact_Method:
      String(
        payload.Contact_Method || ''
      ).trim(),

    Notes:
      String(
        payload.Notes || ''
      ).trim(),

    Customer_Response:
      String(
        payload.Customer_Response || ''
      ).trim(),

    Expected_Payment:
      expectedPayment,

    Next_Action:
      String(
        payload.Next_Action || ''
      ).trim(),

    Next_FollowUp_Date:
      nextFollowUpDate || '',

    AR_Status:
      status,

    Entry_Source:
      'WebApp',

    Created_By:
      currentUser_(),

    Created_At:
      new Date()
  };

  appendObject_(
    APP_CONFIG.SHEETS.FOLLOWUPS,
    record
  );

  updateAgingFromFollowUp_(
    customerId,
    record
  );

  logActivity_(
    'CREATE',
    'FollowUps',
    'Follow-up added for Customer_ID: ' +
      customerId
  );

  clearAppCache_();
  SpreadsheetApp.flush();

  return {
    success: true,
    followUps: getFollowUpsEndpoint_(),
    agingRows: getARAgingRowsEndpoint_(),
    dashboard: getDashboardDataEndpoint_()
  };
}


function deleteFollowUpEndpoint_(
  followUpId
) {

  requireWritePermission_();

  const deleted =
    deleteById_(
      APP_CONFIG.SHEETS.FOLLOWUPS,
      'FollowUp_ID',
      followUpId
    );

  if (deleted) {

    logActivity_(
      'DELETE',
      'FollowUps',
      'Follow-up deleted: ' +
        followUpId
    );
  }

  clearAppCache_();
  SpreadsheetApp.flush();

  return {
    success: deleted,
    followUps: getFollowUpsEndpoint_()
  };
}


function getFollowUpCustomersEndpoint_() {

  const aging =
    tableToObjects_(
      APP_CONFIG.SHEETS.AR_AGING
    );

  return aging
    .filter(
      function (row) {
        return (
          String(
            row.Customer_ID || ''
          ).trim() &&
          Number(
            row.Total_Balance || 0
          ) !== 0
        );
      }
    )
    .map(
      function (row) {
        return {
          Customer_ID:
            String(
              row.Customer_ID || ''
            ),

          Customer_Name:
            String(
              row.Customer_Name || ''
            ),

          Customer_Code:
            String(
              row.Customer_Code || ''
            ),

          Total_Balance:
            Number(
              row.Total_Balance || 0
            ),

          Status:
            String(
              row.Status || 'Normal'
            ),

          Last_Contact:
            browserSafeFollowUpDate_(
              row.Last_Contact
            )
        };
      }
    );
}


function updateAgingFromFollowUp_(
  customerId,
  record
) {

  const sh =
    getSheet_(
      APP_CONFIG.SHEETS.AR_AGING
    );

  const data =
    sh.getDataRange().getValues();

  if (data.length < 2) {
    return;
  }

  const headers = data[0];

  const idCol =
    headers.indexOf(
      'Customer_ID'
    );

  if (idCol === -1) {
    return;
  }

  const statusCol =
    headers.indexOf(
      'Status'
    );

  const lastContactCol =
    headers.indexOf(
      'Last_Contact'
    );

  const daysCol =
    headers.indexOf(
      'Days_Since_Contact'
    );

  const notesCol =
    headers.indexOf(
      'Notes'
    );

  for (
    let r = 1;
    r < data.length;
    r++
  ) {

    if (
      String(
        data[r][idCol] || ''
      ) !== String(customerId)
    ) {
      continue;
    }

    if (statusCol !== -1) {
      data[r][statusCol] =
        record.AR_Status;
    }

    if (lastContactCol !== -1) {
      data[r][lastContactCol] =
        record.FollowUp_Date;
    }

    if (daysCol !== -1) {
      data[r][daysCol] = 0;
    }

    if (
      notesCol !== -1 &&
      record.Notes
    ) {

      const oldNotes =
        String(
          data[r][notesCol] || ''
        ).trim();

      const stamp =
        Utilities.formatDate(
          record.FollowUp_Date,
          APP_CONFIG.TZ,
          'dd/MM/yyyy'
        );

      const newNote =
        '[' +
        stamp +
        '] ' +
        record.Notes;

      data[r][notesCol] =
        oldNotes
          ? newNote +
            '\n' +
            oldNotes
          : newNote;
    }

    sh.getRange(
      r + 1,
      1,
      1,
      headers.length
    ).setValues([
      data[r]
    ]);

    break;
  }
}


function ensureFollowUpStatusColumn_() {

  const sh =
    getSheet_(
      APP_CONFIG.SHEETS.FOLLOWUPS
    );

  let lastCol =
    sh.getLastColumn();

  if (lastCol < 1) {
    return;
  }

  const headers =
    sh.getRange(
      1,
      1,
      1,
      lastCol
    ).getValues()[0];

  if (
    headers.indexOf(
      'AR_Status'
    ) !== -1
  ) {
    return;
  }

  sh.getRange(
    1,
    lastCol + 1
  ).setValue(
    'AR_Status'
  );
}



function ensureFollowUpEntrySourceColumn_() {

  const sh =
    getSheet_(
      APP_CONFIG.SHEETS.FOLLOWUPS
    );

  const lastCol =
    sh.getLastColumn();

  if (lastCol < 1) {
    return;
  }

  const headers =
    sh.getRange(
      1,
      1,
      1,
      lastCol
    ).getValues()[0];

  if (
    headers.indexOf(
      'Entry_Source'
    ) !== -1
  ) {
    return;
  }

  sh.getRange(
    1,
    lastCol + 1
  ).setValue(
    'Entry_Source'
  );
}


function normalizeARStatus_(
  value
) {

  const text =
    String(
      value || ''
    ).trim().toLowerCase();

  if (text === 'urgent') {
    return 'Urgent';
  }

  if (text === 'critical') {
    return 'Critical';
  }

  return 'Normal';
}


function parseFollowUpDate_(
  value
) {

  if (!value) {
    return null;
  }

  if (
    Object.prototype.toString.call(value) ===
    '[object Date]'
  ) {
    return value;
  }

  const text =
    String(value).trim();

  const match =
    text.match(
      /^(\d{4})-(\d{2})-(\d{2})$/
    );

  if (match) {

    return new Date(
      Number(match[1]),
      Number(match[2]) - 1,
      Number(match[3]),
      12,
      0,
      0
    );
  }

  const date =
    new Date(text);

  return isNaN(
    date.getTime()
  )
    ? null
    : date;
}


function browserSafeFollowUpDate_(
  value
) {

  if (!value) {
    return '';
  }

  if (
    Object.prototype.toString.call(value) ===
    '[object Date]'
  ) {

    return Utilities.formatDate(
      value,
      APP_CONFIG.TZ,
      'yyyy-MM-dd'
    );
  }

  return String(value);
}
