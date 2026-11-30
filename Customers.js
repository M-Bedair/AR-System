function getCustomersEndpoint_() {
  return getCached_('customers_list_v1', getCustomers_, APP_CACHE_TTL_SECONDS);
}

function getCustomers_() {

  return tableToObjects_(
    APP_CONFIG.SHEETS.CUSTOMERS
  )
    .map(function (row) {

      const safe = {};

      Object.keys(row).forEach(
        function (key) {

          const value = row[key];

          if (value instanceof Date) {

            safe[key] =
              Utilities.formatDate(
                value,
                APP_CONFIG.TZ,
                "yyyy-MM-dd'T'HH:mm:ss"
              );

          } else {

            safe[key] = value;

          }

        }
      );

      return safe;

    })
    .sort(
      function (a, b) {

        return String(
          a.Customer_Name || ''
        ).localeCompare(
          String(
            b.Customer_Name || ''
          )
        );

      }
    );
}

function saveCustomerEndpoint_(payload) {
  requireWritePermission_();

  if (!payload || !String(payload.Customer_Name || '').trim()) {
    throw new Error('اسم العميل مطلوب.');
  }

  const now = new Date();
  const user = currentUser_();

  if (payload.Customer_ID) {
    updateObjectById_(APP_CONFIG.SHEETS.CUSTOMERS, 'Customer_ID', payload.Customer_ID, {
      Customer_Name: String(payload.Customer_Name || '').trim(),
      Customer_Code: String(payload.Customer_Code || '').trim(),
      Contact_Person: payload.Contact_Person || '',
      Phone: payload.Phone || '',
      Email: payload.Email || '',
      WhatsApp: payload.WhatsApp || '',
      Notes: payload.Notes || '',
      Status: payload.Status || 'Active',
      Updated_At: now,
      Updated_By: user
    });
    logActivity_('Update Customer','Customers', payload.Customer_Name);
    clearAppCache_();
    return {ok:true, id:payload.Customer_ID};
  }

  const id = Utilities.getUuid();
  appendObject_(APP_CONFIG.SHEETS.CUSTOMERS, {
    Customer_ID: id,
    Customer_Name: String(payload.Customer_Name || '').trim(),
    Customer_Code: String(payload.Customer_Code || '').trim(),
    Contact_Person: payload.Contact_Person || '',
    Phone: payload.Phone || '',
    Email: payload.Email || '',
    WhatsApp: payload.WhatsApp || '',
    Notes: payload.Notes || '',
    Status: payload.Status || 'Active',
    Created_At: now,
    Created_By: user,
    Updated_At: now,
    Updated_By: user
  });
  logActivity_('Create Customer','Customers', payload.Customer_Name);
  clearAppCache_();
  return {ok:true, id:id};
}

// New customers use the same sheet as imported customers and survive reloads.
function createCustomerFromAppEndpoint_(payload) {
  requireWritePermission_();
  const lock = suiteWriteLock_();
  lock.waitLock(30000);
  try {
    if (!payload || payload.Customer_ID) throw new Error('بيانات إضافة العميل غير صحيحة.');
    const name = String(payload.Customer_Name || '').trim().replace(/\s+/g, ' ');
    const code = String(payload.Customer_Code || '').trim();
    if (!name || !code) throw new Error('اكتب اسم العميل وكود حسابه أولًا.');
    const normalizeName = value => String(value || '').trim().replace(/\s+/g, ' ').toLowerCase();
    const existing = tableToObjects_(APP_CONFIG.SHEETS.CUSTOMERS).map(r => [r.Customer_Code, r.Customer_Name])
      .concat(RETAC_MASTER_CUSTOMERS_V44);
    if (existing.some(r => normalizeCustomerAccountCode_(r[0]) === normalizeCustomerAccountCode_(code))) {
      throw new Error('كود الحساب موجود بالفعل؛ استخدم العميل الموجود.');
    }
    if (existing.some(r => normalizeName(r[1]) === normalizeName(name))) {
      throw new Error('اسم العميل موجود بالفعل؛ راجع العميل الموجود لتجنب التكرار.');
    }
    const result = saveCustomerEndpoint_(Object.assign({}, payload, {Customer_Name:name, Customer_Code:code}));
    return {ok:true, id:result.id, customer:{Customer_ID:result.id, Customer_Code:code,
      Customer_Name:name, Contact_Person:payload.Contact_Person || '', Phone:payload.Phone || '',
      Email:payload.Email || '', WhatsApp:payload.WhatsApp || '', Notes:payload.Notes || '', Status:'Active'}};
  } finally { lock.releaseLock(); }
}

function removeCustomerEndpoint_(customerId) {
  const user = getCurrentUserProfile_();
  suiteAssert_(AR_AUTH_CONTEXT&&AR_AUTH_CONTEXT.actor,'ar','customers','delete');
  const ok = deleteById_(APP_CONFIG.SHEETS.CUSTOMERS,'Customer_ID',customerId);
  if (ok) logActivity_('Delete Customer','Customers',customerId);
  clearAppCache_();
  return {ok};
}
