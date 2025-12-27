// redact.js
// Word Web safe, priority-based redaction engine
//
// NOTES:
// ------------------------------------------------------------
// 1. Track Changes (document.trackRevisions) is supported ONLY
//    in Word Desktop (Word API requirement set 1.5).
//    Word on the Web throws ApiNotFound EVEN IF conditionally accessed.
//    → Therefore this code is currently COMMENTED OUT.
//
// 2. Headers (sections.getHeader) are ALSO Desktop-only.
//    Word on the Web throws ApiNotFound.
//    → Therefore this code is currently COMMENTED OUT.
// ------------------------------------------------------------

(function () {

  const MASK = {
    PHONE: "[REDACTED_PHONE]",
    CREDIT: "[REDACTED_CREDIT_CARD]",
    SSN: "[REDACTED_SSN]",
    EMAIL: "[REDACTED_EMAIL]",
    ORDER: "[REDACTED_ORDER_ID]",
    EMP: "[REDACTED_EMPLOYEE_ID]",
    MRN: "[REDACTED_MRN]",
    INS: "[REDACTED_INSURANCE]",
    DOB: "[REDACTED_DOB]",
    DATE: "[REDACTED_DATE]",
    ADDR: "[REDACTED_ADDRESS]",
    NAME: "[REDACTED_NAME]",
    AGE: "[REDACTED_AGE]",
    GENDER: "[REDACTED_GENDER]"
  };

  // ------------------------------------------------------------
  // PHONE — MUST BE HANDLED FIRST, IN ISOLATION
  // (555) 123-4567
  // 555-123-4567
  // 555 123 4567
  // ------------------------------------------------------------
  const PHONE_REGEX =
    /\(\d{3}\)\s*\d{3}-\d{4}|\b\d{3}[-.\s]\d{3}[-.\s]\d{4}\b/g;

  // ------------------------------------------------------------
  // OTHER RULES (after phones are removed)
  // ------------------------------------------------------------
  const OTHER_RULES = [

    // Credit cards (13–19 digits, spaces/hyphens allowed)
    { mask: MASK.CREDIT, regex: /\b(?:\d[ -]*?){13,19}\b/g },

    // Full SSN
    { mask: MASK.SSN, regex: /\b\d{3}-\d{2}-\d{4}\b/g },

    // SSN last-4 ONLY with SSN-context (replaces whole phrase chunk)
    { mask: MASK.SSN, regex: /\b(?:SSN|Social Security)\b[^\n\r]{0,40}\b\d{4}\b/gi },
    { mask: MASK.SSN, regex: /\b(?:last\s*4|last\s*four|ending\s*in)\b[^\n\r]{0,25}\b\d{4}\b/gi },

    // Email
    { mask: MASK.EMAIL, regex: /\b[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}\b/gi },

    // Order ID
    { mask: MASK.ORDER, regex: /\border\s*#?\s*\d+\b/gi },

    // Employee ID — IMPORTANT: match hyphenated IDs fully
    // EMP-123
    // EMP-123-5567
    // Employee ID: 123-5567
    // Employee ID is 123-5567
    { mask: MASK.EMP, regex: /\bEMP-\d+(?:-\d+)*\b/gi },
    { mask: MASK.EMP, regex: /\bEmployee\s*ID\b\s*(?:is|:|#|-)?\s*\d+(?:-\d+)*\b/gi },
    { mask: MASK.EMP, regex: /\bEID\b\s*(?:is|:|#|-)?\s*\d+(?:-\d+)*\b/gi },

    // MRN
    { mask: MASK.MRN, regex: /\bMRN\b\s*(?:is|:|#|-)?\s*\d+(?:-\d+)*\b/gi },

    // Insurance
    { mask: MASK.INS, regex: /\bINS-\d+(?:-\d+)*\b/gi },
    { mask: MASK.INS, regex: /\bInsurance\s*(?:Policy)?\s*(?:No\.?|Number)?\b\s*(?:is|:|#|-)?\s*[A-Z0-9-]{6,}\b/gi },

    // DOB
    { mask: MASK.DOB, regex: /\b(?:DOB|Date\s*of\s*Birth)\b\s*(?:is|:|-)?\s*\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}\b/gi },

    // Dates
    {
      mask: MASK.DATE,
      regex:
        /\b(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2}(?:st|nd|rd|th)?,?\s+\d{4}\b|\b\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}\b/gi
    },

    // Address (label-based first)
    { mask: MASK.ADDR, regex: /\bAddress\b\s*(?:is|:|-)?\s*[^\n\r]{6,120}\b/gi },

    // Address (pattern-based)
    {
      mask: MASK.ADDR,
      regex:
        /\b\d{1,6}\s+(?:[NSEW]\s+)?[A-Z0-9][A-Za-z0-9.'-]*(?:\s+[A-Z0-9][A-Za-z0-9.'-]*)*\s+(?:Street|St|Avenue|Ave|Road|Rd|Boulevard|Blvd|Lane|Ln|Drive|Dr|Court|Ct|Way|Parkway|Pkwy|Circle|Cir)\b/gi
    },

    // AGE — now covers BOTH label and “years old”
    { mask: MASK.AGE, regex: /\bAge\b\s*(?:is|:|-)?\s*\d{1,3}\b/gi },
    { mask: MASK.AGE, regex: /\b\d{1,3}\s*(?:years?\s*old|yrs?\b|yo\b)\b/gi },

    // GENDER — supports full words anywhere + labeled M/F safely
    { mask: MASK.GENDER, regex: /\b(Male|Female)\b/gi },
    { mask: MASK.GENDER, regex: /\b(?:Gender|Sex)\b\s*(?:is|:|-)?\s*(?:M|F)\b/gi },

    // NAME — label-based + safe fallback that blocks address/table words
    { mask: MASK.NAME, regex: /\b(?:Patient\s+Name|Name|Employee\s+Name)\b\s*(?:is|:|-)?\s*[A-Z][a-z]{1,}(?:\s+[A-Z][a-z]{1,})+\b/g },
    {
      mask: MASK.NAME,
      regex:
        /\b[A-Z][a-z]{2,}\s+(?!Table\b|Street\b|St\b|Avenue\b|Ave\b|Road\b|Rd\b|Boulevard\b|Blvd\b|Lane\b|Ln\b|Drive\b|Dr\b|Court\b|Ct\b|Way\b|Parkway\b|Pkwy\b|Circle\b|Cir\b)[A-Z][a-z]{2,}\b/g
    }
  ];

  function unique(arr) {
    return Array.from(new Set(arr));
  }

  function findMatches(text, regex) {
    const out = [];
    let m;
    const r = new RegExp(regex.source, regex.flags);
    while ((m = r.exec(text)) !== null) out.push(m[0]); // always full match
    return unique(out).filter(Boolean);
  }

  async function replaceAll(context, body, value, mask) {
    const ranges = body.search(value, { matchCase: false });
    ranges.load("items");
    await context.sync();

    for (const r of ranges.items) {
      r.insertText(mask, Word.InsertLocation.replace);
    }
    await context.sync();
  }

  // ------------------------------------------------------------
  // DESKTOP-ONLY FEATURES (DISABLED IN WEB)
  // ------------------------------------------------------------
  /*
  async function tryEnableTrackChanges(context) {
    context.document.trackRevisions = true;
    await context.sync();
  }

  async function tryAddConfidentialHeader(context) {
    const section = context.document.sections.getFirst();
    section.getHeader("Primary")
      .insertParagraph("CONFIDENTIAL DOCUMENT", Word.InsertLocation.start);
    await context.sync();
  }
  */

  // MAIN ENTRY
  window.redactDocument = async function () {
    await Word.run(async (context) => {
      const body = context.document.body;

      // STEP 1 — PHONE REDACTION (ISOLATED PASS)
      body.load("text");
      await context.sync();

      let text = body.text || "";
      if (!text.trim()) return;

      const phones = findMatches(text, PHONE_REGEX);
      for (const phone of phones) {
        await replaceAll(context, body, phone, MASK.PHONE);
      }

      // STEP 2 — RELOAD TEXT AFTER PHONE REMOVAL
      body.load("text");
      await context.sync();
      text = body.text || "";

      // STEP 3 — OTHER RULES
      for (const rule of OTHER_RULES) {
        const values = findMatches(text, rule.regex);
        for (const value of values) {
          await replaceAll(context, body, value, rule.mask);
        }

        // refresh after each rule (prevents collisions)
        body.load("text");
        await context.sync();
        text = body.text || "";
      }

      // STEP 4 — CLEANUP (fix leftover "-5567" after EMP redaction)
      // If anything like "[REDACTED_EMPLOYEE_ID]-5567" exists, replace whole token.
      body.load("text");
      await context.sync();
      text = body.text || "";

      const leftoverEmp = findMatches(text, /\[REDACTED_EMPLOYEE_ID\]-\d+\b/g);
      for (const tok of leftoverEmp) {
        await replaceAll(context, body, tok, MASK.EMP);
      }
    });
  };

})();
