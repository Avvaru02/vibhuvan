
/**
 * VIBHUVAN TECHNOLOGIES
 * Member Registration and Basic Member Lookup
 *
 * Spreadsheet ID:
 * 1jRAl-gUXEbEkl3i1PrKIYWPN9wJBiL2g5QwKKBsj2hY
 *
 * IMPORTANT:
 * Email + mobile matching is not secure authentication.
 * Add OTP verification before using this for private member information.
 */

const SPREADSHEET_ID =
  '1jRAl-gUXEbEkl3i1PrKIYWPN9wJBiL2g5QwKKBsj2hY';

const SHEET_NAME = 'Member Registrations';

const PORTAL_TITLE =
  'Vibhuvan Technologies Member Portal';

const HEADERS = [
  'Registration ID',
  'Registered At',
  'Full Name',
  'Email',
  'Mobile',
  'Member Category',
  'Status'
];


/**
 * Opens the Portal.html page.
 */
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('Portal')
    .setTitle(PORTAL_TITLE)
    .setXFrameOptionsMode(
      HtmlService.XFrameOptionsMode.ALLOWALL
    );
}


/**
 * Portal configuration.
 */
function getPortalConfig() {
  return {
    title: PORTAL_TITLE,
    categories: [
      'Student',
      'Professional',
      'Job Seeker',
      'Other'
    ]
  };
}


/**
 * MEMBER REGISTRATION
 *
 * Expected data from Portal.html:
 * {
 *   fullName: '',
 *   email: '',
 *   mobile: '',
 *   category: ''
 * }
 */
function registerMember(formData) {
  try {
    const data = normalizeMemberData_(formData);

    validateMemberData_(data);

    const sheet = getMemberSheet_();

    // Check whether email or mobile already exists.
    const existing = findMember_(
      sheet,
      data.email,
      data.mobile
    );

    if (existing) {
      if (existing.email === data.email) {
        return {
          ok: false,
          message:
            'This email is already registered. Please log in.'
        };
      }

      return {
        ok: false,
        message:
          'This mobile number is already registered.'
      };
    }

    // Generate a unique registration ID.
    const registrationId =
      'VBT-' +
      Utilities.formatDate(
        new Date(),
        'Asia/Kolkata',
        'yyyyMMdd-HHmmss'
      ) +
      '-' +
      Math.floor(
        1000 + Math.random() * 9000
      );

    // Save registration in Google Sheet.
    sheet.appendRow([
      registrationId,
      new Date(),
      data.fullName,
      data.email,
      data.mobile,
      data.category,
      'Active'
    ]);

    return {
      ok: true,
      message:
        'Registration successful! Your Registration ID is ' +
        registrationId,
      registrationId: registrationId,
      name: data.fullName,
      category: data.category
    };

  } catch (error) {
    console.error(
      'Registration error:',
      error
    );

    return {
      ok: false,
      message:
        error.message ||
        'Registration failed. Please try again.'
    };
  }
}


/**
 * BASIC MEMBER LOGIN LOOKUP
 *
 * Expected data from Portal.html:
 * {
 *   email: '',
 *   mobile: ''
 * }
 *
 * This only checks whether the details match.
 * It does not verify ownership of the email or phone.
 */
function loginMember(formData) {
  try {
    formData = formData || {};

    const email = normalizeEmail_(
      formData.email
    );

    const mobile = normalizeMobile_(
      formData.mobile
    );

    if (!isValidEmail_(email)) {
      return {
        ok: false,
        message:
          'Please enter a valid email address.'
      };
    }

    if (!isValidMobile_(mobile)) {
      return {
        ok: false,
        message:
          'Please enter a valid 10-digit mobile number.'
      };
    }

    const sheet = getMemberSheet_();

    const member = findMember_(
      sheet,
      email,
      mobile
    );

    if (!member) {
      return {
        ok: false,
        message:
          'Member not found. Please register first or check your details.'
      };
    }

    if (
      member.status.toLowerCase() !== 'active'
    ) {
      return {
        ok: false,
        message:
          'Your membership is not active. Please contact Vibhuvan Technologies.'
      };
    }

    return {
      ok: true,
      message: 'Member details matched.',
      registrationId: member.registrationId,
      name: member.fullName,
      category: member.category,
      status: member.status
    };

  } catch (error) {
    console.error(
      'Login lookup error:',
      error
    );

    return {
      ok: false,
      message:
        error.message ||
        'Login lookup failed. Please try again.'
    };
  }
}


/**
 * ADMIN HELPER
 *
 * Run this manually from Apps Script
 * to check the number of registrations.
 *
 * Do not display this function's result
 * to public website visitors.
 */
function getMemberCountForAdmin() {
  const sheet = getMemberSheet_();

  return Math.max(
    sheet.getLastRow() - 1,
    0
  );
}


/* =========================================
   INTERNAL FUNCTIONS
========================================= */


/**
 * Opens the spreadsheet and creates
 * the registration tab if necessary.
 */
function getMemberSheet_() {
  const spreadsheet =
    SpreadsheetApp.openById(
      SPREADSHEET_ID
    );

  let sheet =
    spreadsheet.getSheetByName(
      SHEET_NAME
    );

  if (!sheet) {
    sheet =
      spreadsheet.insertSheet(
        SHEET_NAME
      );
  }

  // Create headers if the tab is empty.
  if (sheet.getLastRow() === 0) {
    sheet
      .getRange(
        1,
        1,
        1,
        HEADERS.length
      )
      .setValues([HEADERS]);

    sheet.setFrozenRows(1);

    sheet
      .getRange(
        1,
        1,
        1,
        HEADERS.length
      )
      .setFontWeight('bold')
      .setBackground('#0b1b33')
      .setFontColor('#e8be5c');

    sheet.autoResizeColumns(
      1,
      HEADERS.length
    );

  } else {
    // Check whether the first header is correct.
    const firstHeader =
      String(
        sheet
          .getRange(1, 1)
          .getDisplayValue()
      ).trim();

    if (
      firstHeader !== HEADERS[0]
    ) {
      throw new Error(
        'The first row of "' +
        SHEET_NAME +
        '" does not contain the expected headers. ' +
        'Please use a blank tab named "' +
        SHEET_NAME +
        '".'
      );
    }
  }

  return sheet;
}


/**
 * Clean up registration form data.
 */
function normalizeMemberData_(formData) {
  formData = formData || {};

  return {
    fullName: String(
      formData.fullName ||
      formData.name ||
      ''
    )
      .trim()
      .replace(/\s+/g, ' '),

    email: normalizeEmail_(
      formData.email
    ),

    mobile: normalizeMobile_(
      formData.mobile
    ),

    category: String(
      formData.category ||
      formData.memberCategory ||
      ''
    ).trim()
  };
}


/**
 * Validate registration details.
 */
function validateMemberData_(data) {
  if (
    data.fullName.length < 2 ||
    data.fullName.length > 100
  ) {
    throw new Error(
      'Please enter your full name.'
    );
  }

  if (
    !isValidEmail_(data.email)
  ) {
    throw new Error(
      'Please enter a valid email address.'
    );
  }

  if (
    !isValidMobile_(data.mobile)
  ) {
    throw new Error(
      'Please enter a valid 10-digit mobile number.'
    );
  }

  const allowedCategories = [
    'Student',
    'Professional',
    'Job Seeker',
    'Other'
  ];

  if (
    allowedCategories.indexOf(
      data.category
    ) === -1
  ) {
    throw new Error(
      'Please select a valid member category.'
    );
  }
}


/**
 * Normalize email.
 */
function normalizeEmail_(value) {
  return String(
    value || ''
  )
    .trim()
    .toLowerCase();
}


/**
 * Normalize mobile number.
 *
 * Supports:
 * 9876543210
 * +91 9876543210
 * 091-9876543210
 */
function normalizeMobile_(value) {
  let digits = String(
    value || ''
  ).replace(/\D/g, '');

  if (
    digits.length === 12 &&
    digits.startsWith('91')
  ) {
    digits =
      digits.substring(2);
  }

  if (
    digits.length === 11 &&
    digits.startsWith('0')
  ) {
    digits =
      digits.substring(1);
  }

  return digits;
}


/**
 * Email validation.
 */
function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/
    .test(email);
}


/**
 * Indian mobile number validation.
 */
function isValidMobile_(mobile) {
  return /^[6-9]\d{9}$/
    .test(mobile);
}


/**
 * Find a member by email and mobile.
 */
function findMember_(
  sheet,
  email,
  mobile
) {
  const lastRow =
    sheet.getLastRow();

  if (lastRow < 2) {
    return null;
  }

  const rows =
    sheet
      .getRange(
        2,
        1,
        lastRow - 1,
        HEADERS.length
      )
      .getValues();

  for (
    let i = 0;
    i < rows.length;
    i++
  ) {
    const row = rows[i];

    const rowEmail =
      normalizeEmail_(row[3]);

    const rowMobile =
      normalizeMobile_(row[4]);

    if (
      rowEmail === email &&
      rowMobile === mobile
    ) {
      return {
        registrationId:
          String(row[0] || ''),

        registeredAt:
          row[1],

        fullName:
          String(row[2] || ''),

        email:
          rowEmail,

        mobile:
          rowMobile,

        category:
          String(row[5] || ''),

        status:
          String(row[6] || 'Active')
      };
    }
  }

  return null;
}
