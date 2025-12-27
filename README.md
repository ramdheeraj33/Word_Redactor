Document Redactor – Word Add-in

Author: Ram Dheeraj Kamarajugadda

Overview:

This project is a Microsoft Word Add-in that automatically redacts sensitive information from Word documents.
It is designed to work safely in Word on the Web, without triggering ApiNotFound errors.

All redactions preserve document structure, including tables and paragraphs.


What Gets Redacted:

Phone numbers (all common formats)

Email addresses

Social Security Numbers (full + contextual last-4)

Employee IDs (entire token)

Order IDs

Insurance & MRN numbers

Date of Birth and dates

Addresses

Names (label-based only)

Age and gender (contextual only)

Redactions appear as:

[REDACTED_PHONE]
[REDACTED_EMAIL]
[REDACTED_SSN]

Design Notes

Phone numbers are always redacted first to avoid partial collisions

Redaction runs in strict priority order

Uses only document.body.search() (Word Web safe)

Tables are preserved automatically


The following APIs are Desktop-only and cause errors in Word Web, so they are intentionally commented:

Track Changes (document.trackRevisions)

CONFIDENTIAL header (sections.getHeader())

The comments remain to show correct Desktop usage while keeping Word Web stable.


Supported Environment:

✅ Word on the Web (primary target)

⚠️ Word Desktop (redaction works; advanced features documented but disabled)


Deployment:

Hosted on Netlify

Loaded via custom Word Add-in manifest
