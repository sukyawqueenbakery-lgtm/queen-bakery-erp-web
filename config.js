/* Queen Bakery ERP web app.
 * Pages host: Supabase Storage (public) / Netlify when available.
 * Data API: Supabase Edge Function qb-erp-api (login/session on Supabase;
 * daily screen actions still bridge to Apps Script until full cutover).
 */
window.QB_ERP_SHEET_ID = '1QY8yyYVl8EZKIrGhDtxgzVX4QQvamYxlqMdDXhKFHOA';
window.QB_ERP_TEST_SHEET_ID = window.QB_ERP_SHEET_ID;
window.QB_ERP_API_URL = window.QB_ERP_API_URL || 'https://cvpzjlpuwscoqcxrctpq.supabase.co/functions/v1/qb-erp-api';
window.QB_MEMORY_DAYS = 60;
window.QB_GOOGLE_CLIENT_ID = window.QB_GOOGLE_CLIENT_ID || '1064858817912-pjmauvp7j7k9m5hr532hpetm99n22hqq.apps.googleusercontent.com';
window.QB_GOOGLE_API_KEY = window.QB_GOOGLE_API_KEY || '';
