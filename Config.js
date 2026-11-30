const APP_CONFIG = {
  APP_NAME: 'RETAC AR Management System',
  TZ: 'Africa/Cairo',

  SHEETS: {
    CUSTOMERS: 'Customers',
    INVOICES: 'Invoices',
    PAYMENTS: 'Payments',
    DEPOSITS: 'Deposits',
    FOLLOWUPS: 'FollowUps',
    AR_AGING: 'AR_Aging',
    AR_HISTORY: 'AR_History',
    EXCLUSIONS: 'Exclusions',
    USERS: 'Users',
    SETTINGS: 'Settings',
    ACTIVITY: 'Activity_Log'
  },

  ROLES: [
    'Admin',
    'AR Manager',
    'AR Accountant',
    'Viewer'
  ]
};


const DB_SCHEMA = {

  Customers: [
    'Customer_ID',
    'Customer_Name',
    'Customer_Code',
    'Contact_Person',
    'Phone',
    'Email',
    'WhatsApp',
    'Notes',
    'Status',
    'Created_At',
    'Created_By',
    'Updated_At',
    'Updated_By'
  ],

  Invoices: [
    'Invoice_ID',
    'Customer_ID',
    'Invoice_No',
    'Invoice_Date',
    'Due_Date',
    'Amount',
    'Paid_Amount',
    'Balance',
    'Status',
    'Description',
    'Sent_Date',
    'Notes',
    'Created_At',
    'Created_By',
    'Updated_At',
    'Updated_By'
  ],

  /*
   * Customer_Name is intentionally included here.
   * Bank statements are imported with this field blank,
   * then the AR user fills the customer name manually.
   */
  Payments: [
    'Payment_ID',
    'Customer_Name',
    'Customer_ID',
    'Amount',
    'Allocation_Status',
    'Paid_Amount',
    'Deposit_Amount',
    'Payment_Date',
    'Description',
    'Payment_Type',
    'Status',
    'Comment',
    'Reference_No',
    'Import_Batch_ID',
    'Source_File',
    'Created_At',
    'Created_By'
  ],

  Deposits: [
    'Deposit_ID',
    'Customer_ID',
    'Customer_Name',
    'Amount',
    'Original_Amount',
    'Remaining_Amount',
    'Applied_Amount',
    'Deposit_Date',
    'Description',
    'Status',
    'Source_Payment_ID',
    'Matched_Payment_ID',
    'Reference_No',
    'Notes',
    'Created_At',
    'Created_By',
    'Updated_At',
    'Updated_By'
  ],

  FollowUps: [
    'FollowUp_ID',
    'Customer_ID',
    'FollowUp_Date',
    'Contact_Person',
    'Contact_Method',
    'Notes',
    'Customer_Response',
    'Expected_Payment',
    'Next_Action',
    'Next_FollowUp_Date',
    'AR_Status',
    'Entry_Source',
    'Created_By',
    'Created_At'
  ],

  /*
   * AR Aging is a DAILY SNAPSHOT imported from the company system.
   * Only the fields used by the AR workflow are stored.
   */
  AR_Aging: [
    'Customer_ID',
    'Customer_Code',
    'Customer_Name',
    'On_Hold_Balance',
    'Month_1',
    'Month_2',
    'Month_3',
    'Month_4',
    'Month_5_Plus',
    'Total_Balance',
    'Status',
    'Last_Contact',
    'Days_Since_Contact',
    'Notes',
    'As_Of_Date',
    'Import_Batch_ID',
    'Source_File'
  ],

  AR_History: [
    'Snapshot_ID',
    'Snapshot_Date',
    'Total_AR',
    'On_Hold_Balance',
    'Month_1',
    'Month_2',
    'Month_3',
    'Month_4',
    'Month_5_Plus',
    'Collected_Today'
  ],

  Exclusions: [
    'Exclusion_ID',
    'Keyword',
    'Note',
    'Active',
    'Created_At',
    'Created_By'
  ],

  Users: [
    'User_ID',
    'Email',
    'Display_Name',
    'Role',
    'Active',
    'Created_At'
  ],

  Settings: [
    'Setting_Key',
    'Setting_Value',
    'Description',
    'Modified_By',
    'Modified_At'
  ],

  Activity_Log: [
    'Log_ID',
    'Timestamp',
    'Action',
    'Module',
    'Details',
    'User'
  ]
};
