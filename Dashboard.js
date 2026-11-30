function getDashboardDataEndpoint_() {
  return getCached_('dashboard_data_v1', getDashboardData_, APP_CACHE_TTL_SECONDS);
}

function getDashboardData_() {

  const aging = tableToObjects_(APP_CONFIG.SHEETS.AR_AGING);
  const payments = tableToObjects_(APP_CONFIG.SHEETS.PAYMENTS);
  const deposits = tableToObjects_(APP_CONFIG.SHEETS.DEPOSITS);

  const num = function (value) {
    return Number(value) || 0;
  };

  const totalAR = aging.reduce(
    function (sum, row) {
      return sum + num(row.Total_Balance);
    },
    0
  );

  const onHold = aging.reduce(
    function (sum, row) {
      return sum + num(row.On_Hold_Balance);
    },
    0
  );

  const m1 = aging.reduce(
    function (sum, row) {
      return sum + num(row.Month_1);
    },
    0
  );

  const m2 = aging.reduce(
    function (sum, row) {
      return sum + num(row.Month_2);
    },
    0
  );

  const m3 = aging.reduce(
    function (sum, row) {
      return sum + num(row.Month_3);
    },
    0
  );

  const m4 = aging.reduce(
    function (sum, row) {
      return sum + num(row.Month_4);
    },
    0
  );

  const m5 = aging.reduce(
    function (sum, row) {
      return sum + num(row.Month_5_Plus);
    },
    0
  );

  const overdue = m1 + m2 + m3 + m4 + m5;

  const now = new Date();

  const monthPayments = payments.reduce(
    function (sum, row) {

      const date = new Date(row.Payment_Date);

      if (
        !isNaN(date.getTime()) &&
        date.getFullYear() === now.getFullYear() &&
        date.getMonth() === now.getMonth() &&
        String(row.Payment_Type || 'Customer Collection') === 'Customer Collection'
      ) {
        const allocation = String(row.Allocation_Status || '');
        if (allocation === 'Deposit') return sum;
        if (allocation === 'Paid' || allocation === 'Split') {
          return sum + num(row.Paid_Amount);
        }
        return sum + num(row.Amount);
      }

      return sum;

    },
    0
  );

  const unmatchedDeposits = deposits.filter(
    function (row) {
      const status = String(row.Status || '').toLowerCase();
      const remaining = row.Remaining_Amount === '' || row.Remaining_Amount === null
        ? num(row.Amount)
        : num(row.Remaining_Amount);
      return (status === 'deposit' || status === 'partial') && remaining > 0;
    }
  );

  const critical = aging.filter(
    function (row) {
      return num(row.Month_5_Plus) > 0;
    }
  ).length;

  const topCustomers = aging
    .filter(function (row) {
      return num(row.Total_Balance) > 0;
    })
    .sort(function (a, b) {
      return num(b.Total_Balance) - num(a.Total_Balance);
    })
    .slice(0, 10)
    .map(function (row) {

      return {
        name: row.Customer_Name,
        code: row.Customer_Code,
        total: num(row.Total_Balance),
        status: row.Status
      };

    });

  return {

    cards: {
      totalAR: totalAR,
      overdue: overdue,
      month5Plus: m5,
      monthPayments: monthPayments,
      customersWithAR: aging.filter(
        function (row) {
          return num(row.Total_Balance) > 0;
        }
      ).length,
      unmatchedDeposits: unmatchedDeposits.length,
      critical: critical
    },

    aging: {
      onHold: onHold,
      month1: m1,
      month2: m2,
      month3: m3,
      month4: m4,
      month5Plus: m5
    },

    topCustomers: topCustomers
  };
}
