/**
 * ============================================================================
 * تطبيق الويب المتكامل لإدارة عيادات تقويم الأسنان — د. محمود عزمي (الإصدار V6 — الثوري المتكامل)
 * يعمل كمشروع مستقل فوق الشيت الحالي بدون تعديل أي معادلات أو Triggers قائمة.
 * الجديد في V5:
 *  - إخفاء فوري للمريض من «لسه ما حجزش» بمجرد ظهوره على الكالندر
 *  - إلغاء ميعاد واحد فقط بالـ eventId بدون مسح المواعيد المكررة
 *  - تبديل مدة الميعاد 15د ↔ 30د بضغطة واحدة (مع حماية التداخل)
 *  - رادار الحجز المكرر (⚠️ مكرر) في المراجعة والمواعيد
 *  - خط زمني للعلاج (الشهر الكام + آخر 4 خطوات إكلينيكية)
 *  - رادار متابعة ما بعد الفك — المثبّت (3 شهور / 6 شهور / سنة)
 *  - قائمة الانتظار الذكية (Waitlist) مع تنبيه فوري عند إلغاء أي ميعاد
 *  - نسبة إشغال كل عيادة (Occupancy %) لآخر 30 يوم والـ 30 يوم القادمة
 *  - تقرير مسائي تلقائي الساعة 9 مساءً لليلة كل عيادة فقط (مع تفعيل بضغطة واحدة)
 * ============================================================================
 */
const APP_CONFIG = {
  // 1) رابط شيت المتابعات:
  SHEET_URL: 'https://docs.google.com/spreadsheets/d/13MBZxDwJe2_Gczu8PoQ1PoYMhtX2tYsaZsGPUh0FDag/edit',

  // 2) اسم التقويم على Google Calendar وبريد الدكتور:
  CALENDAR_NAME: 'Clinics System',
  DOCTOR_EMAIL: 'donazmone@gmail.com',

  // 3) أرقام الدخول السرية (يمكنك تغييرها في أي وقت):
  DOCTOR_PIN: '2026',
  ESRAA_PIN: '1111',

  // إعدادات الدورة والمزامنة:
  LOOKAHEAD_DAYS: 90,
  CYCLE_DAYS: 28,
  MIN_CYCLE_DAYS_FOR_ROLLOVER: 18,
  COLOR_FOLLOWUP_GREEN: CalendarApp.EventColor.GREEN,
  COLOR_30MIN_RED: CalendarApp.EventColor.RED,
  COLOR_BLOCK_GRAY: CalendarApp.EventColor.GRAY,

  // أسماء التبويبات:
  ESRAA_SHEET: '✅ مهام إسراء اليوم',
  PATIENTS_SHEET: 'سجل المرضى',
  REVIEW_SHEET: 'حجوزات تحتاج مراجعة',
  DASHBOARD_SHEET: 'تذكيرات النهارده',
  CLINICS_SHEET: 'العيادات والروابط',
  MORNING_REPORT_SHEET: 'تقرير الصباح',
  WAITLIST_SHEET: 'قائمة الانتظار',
  PHOTOS_SHEET: 'صور المرضى',
  CLINICAL_MAP_SHEET: 'خريطة العلاج',
  PORTAL_SHEET: 'بوابة المرضى',
  EMERGENCY_SHEET: 'بلاغات الطوارئ',
  FINANCE_SHEET: 'الحسابات والدفعات',
  FINANCE_CONFIG_SHEET: 'إعدادات النسب والأقساط',
  PHOTOS_ROOT_FOLDER: 'Dr.Mahmoud Azmy - Ortho Photos',
  ALIGNER_LEADS_SHEET: '🎯 تقييمات الألاينر',
  ALIGNER_DRIVE_FOLDER: 'Dr.Mahmoud Azmy - Aligner Leads',
  ELASTICS_LOG_SHEET: '🔗 التزام المطاط',
  INQUIRIES_SHEET: '💬 استفسارات المرضى',
  REFERRALS_SHEET: '🎁 ترشيحات الـ VIP',
  ALIGNER_PLANS_SHEET: '😁 خطط الألاينر',
  ALIGNER_CHECKINS_SHEET: '📸 فحص قوالب الألاينر',
  FEEDBACK_SHEET: '⭐ ملاحظات الجودة',
  LOYALTY_SHEET: '👑 نادي Black VIP والالتزام',
  CARE_KIT_SHEET: '🪥 طلبات مستلزمات الكرسي',
  PREVISIT_SHEET: '⚡ فحص ما قبل الجلسة',
  RETAINER_LAB_SHEET: '🧪 طلبات معمل المثبّت',
  // فولدر أرشيف صور المرضى الرئيسي على Google Drive (My MacBook Pro / Orthodontics)
  ORTHO_ARCHIVE_FOLDER_ID: '1-01vPzosqELH8AVSDZC2DrhBdLEPt1Oi',
  // فولدر تصميم كارت المريض VIP على Google Drive (يقرأ vip_design.json و vip_custom.css تلقائياً)
  VIP_DESIGN_FOLDER_ID: '1HsO1rRdDTM0Q2hqJRqAbJAB5iw6Og2Qi',
  // اختياري: مفتاح Gemini API لتحليل الأوامر الصوتية بالذكاء الاصطناعي (لو فارغ يعمل المحلل الذكي المدمج تلقائياً)
  GEMINI_API_KEY: '',
  // مفتاح Cal.com API (يُحفظ تلقائياً من داخل التطبيق في PropertiesService، ويمكن أيضاً لصقه هنا)
  CAL_API_KEY: '',
  VIP_PORTAL_BASE_URL: 'https://drmahmoudazmy.github.io/',
  NEW_SITE_BASE_URL: 'https://drmahmoudazmy.github.io/site.html',
  TZ: 'Africa/Cairo'
};

// دالة تفعيل كل الصلاحيات مرة واحدة (شغّلها من زر Run بعد تحديث Code.gs)
function authorizeV6Permissions() {
  getSS_();
  getClinicsCalendar_();
  DriveApp.getRootFolder().getName();
  ScriptApp.getProjectTriggers();
  return '✅ تم تفعيل جميع صلاحيات الإصدار V10.7 (فتح فوري لكارت المتابعة بدون باسورد + تسريع السيرفر) بنجاح!';
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Dr.Mahmoud Azmy')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

// =========================================================================
// بوابة API لتطبيق الـ PWA المستقل
// =========================================================================
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const req = JSON.parse(raw);
    const action = String(req.action || '').trim();
    const args = Array.isArray(req.args) ? req.args : [];
    const pin = String(req.pin || '').trim();

    if (!action) {
      return jsonOut_({ ok: false, error: 'Missing action' });
    }

    if (action === 'verifyPin') {
      return jsonOut_({ ok: true, result: verifyPin(args[0]) });
    }
    // بوابة المريض الشخصية (Magic Link — عامة ومقيّدة برمز فريد للمريض فقط)
    if (action === 'getPatientPortal') {
      return jsonOut_({ ok: true, result: getPatientPortal(args[0], args[1]) });
    }
    if (action === 'submitPatientEmergency') {
      return jsonOut_({ ok: true, result: submitPatientEmergency(args[0]) });
    }
    // بيانات الموقع الرسمي العامة (العيادات والروابط والثيم الفاخر فقط — بدون أي بيانات مرضى)
    if (action === 'getPublicSiteData') {
      return jsonOut_({ ok: true, result: getPublicSiteData() });
    }
    if (action === 'submitPublicWaitlist') {
      return jsonOut_({ ok: true, result: submitPublicWaitlist(args[0]) });
    }
    // V6.7: بوابة التقييم الرقمي المجاني للتقويم الشفاف (Clear Aligners — عامة للمرضى الجدد)
    if (action === 'submitAlignerLead') {
      return jsonOut_({ ok: true, result: submitAlignerLead(args[0]) });
    }
    if (action === 'getAlignerReport') {
      return jsonOut_({ ok: true, result: getAlignerReport(args[0]) });
    }
    // V7.0: عدّاد المطاط + المساعد الذكي + الدعوة الذهبية (مؤمّنة برمز المريض الفريد فقط)
    if (action === 'logElasticsCheckin') {
      return jsonOut_({ ok: true, result: logElasticsCheckin(args[0]) });
    }
    if (action === 'askVipConcierge') {
      return jsonOut_({ ok: true, result: askVipConcierge(args[0]) });
    }
    if (action === 'getReferralPassInfo') {
      return jsonOut_({ ok: true, result: getReferralPassInfo(args[0]) });
    }
    if (action === 'submitVipReferral') {
      return jsonOut_({ ok: true, result: submitVipReferral(args[0]) });
    }
    // V7.1: متابعة الألاينر عن بُعد + صور فيديو رحلة الابتسامة (مؤمّنة برمز المريض الفريد)
    if (action === 'submitAlignerCheckin') {
      return jsonOut_({ ok: true, result: submitAlignerCheckin(args[0]) });
    }
    if (action === 'getPortalPhotosForStory') {
      return jsonOut_({ ok: true, result: getPortalPhotosForStory(args[0]) });
    }
    // V7.2: بوابة التقييم الذكية (ملاحظات الجودة الخاصة — مؤمّنة برمز المريض)
    if (action === 'submitPrivateFeedback') {
      return jsonOut_({ ok: true, result: submitPrivateFeedback(args[0]) });
    }
    // V7.3: اختيار لون الاستك + طلب مستلزمات الكرسي + فحص الـ 5 ثواني قبل الجلسة (مؤمّنة برمز المريض)
    if (action === 'saveVipBracesColor') {
      return jsonOut_({ ok: true, result: saveVipBracesColor(args[0]) });
    }
    if (action === 'submitCareKitOrder') {
      return jsonOut_({ ok: true, result: submitCareKitOrder(args[0]) });
    }
    if (action === 'submitPreVisitCheckin') {
      return jsonOut_({ ok: true, result: submitPreVisitCheckin(args[0]) });
    }
    // V10: الحجز والتعديل والاعتذار وإيصالات السداد من داخل كارت المتابعة (مؤمّنة برمز المريض) + دخول المريض برقم الموبايل
    if (action === 'getPortalBookingOptions') {
      return jsonOut_({ ok: true, result: getPortalBookingOptions(args[0]) });
    }
    if (action === 'submitPortalBooking') {
      return jsonOut_({ ok: true, result: submitPortalBooking(args[0]) });
    }
    if (action === 'submitPortalApology') {
      return jsonOut_({ ok: true, result: submitPortalApology(args[0]) });
    }
    if (action === 'submitPortalWaitlist') {
      return jsonOut_({ ok: true, result: submitPortalWaitlist(args[0]) });
    }
    if (action === 'submitPortalPaymentProof') {
      return jsonOut_({ ok: true, result: submitPortalPaymentProof(args[0]) });
    }
    if (action === 'lookupPatientPortalByPhone') {
      return jsonOut_({ ok: true, result: lookupPatientPortalByPhone(args[0]) });
    }
    if (action === 'savePortalPatientProfile') {
      return jsonOut_({ ok: true, result: savePortalPatientProfile(args[0]) });
    }
    // V10.2: لوحة الريسبشن المباشرة لكل عيادة (مؤمّنة برمز مشفّر خاص بالعيادة فقط)
    if (action === 'getClinicDeskData') {
      return jsonOut_({ ok: true, result: getClinicDeskData(args[0]) });
    }
    if (action === 'submitDeskPatientApology') {
      return jsonOut_({ ok: true, result: submitDeskPatientApology(args[0]) });
    }

    const lockState = getPinLockState_();
    if (lockState.locked) {
      return jsonOut_({ ok: false, authError: true, error: lockState.message });
    }

    let verifiedRole = null;
    if (pin === v103_getDoctorPin_()) verifiedRole = 'doctor';
    else if (pin === v103_getEsraaPin_()) verifiedRole = 'esraa';

    if (!verifiedRole) {
      const failInfo = recordPinFailure_('API:' + action);
      return jsonOut_({ ok: false, authError: true, error: failInfo.message });
    }
    clearPinFailures_();

    const doctorOnly = {
      createTimeBlock: true,
      deleteSingleCalendarEvent: true,
      sendMorningReportNow: true,
      closeClinicDayBatch: true,
      sendEveningPrepNow: true,
      installEveningPrepTrigger: true,
      deletePatientPhoto: true,
      recordPayment: true,
      deletePayment: true,
      saveFinanceSettings: true,
      saveClinicReviewLink: true,
      saveHarmonyRatio: true,
      saveCalApiKey: true,
      refreshCalAvailabilityNow: true,
      saveGeminiApiKey: true,
      syncDrivePatientPhotos: true,
      linkDriveFolderToPatient: true,
      saveVipDesignConfig: true,
      refreshVipDesignFromDrive: true,
      deleteAlignerLead: true,
      saveWaCloudConfig: true,
      sendBulkVipCardsAuto: true,
      savePatientAlignerPlan: true,
      reviewAlignerCheckin: true,
      getPatientPhotosForStoryDoc: true,
      resolvePrivateFeedback: true,
      updatePatientLoyalty: true,
      resolveEmergencyReport: true,
      resolvePatientInquiry: true,
      resolveCareKitOrder: true,
      resolvePreVisitCheckin: true,
      updateReferralStatus: true,
      updateAlignerLead: true,
      scanBracesBoxColors: true,
      getHeavyStatsData: true,
      migrateSheetLinksToNewSite: true,
      saveRetainerLabConfig: true,
      updateRetainerLabOrder: true,
      markLabOrdersPaid: true,
      // V8.8 Endpoints
      savePatientPaymentPlan: true,
      togglePatientNextDue: true,
      confirmPendingPayment: true,
      cancelPendingPayment: true,
      // V9.0 Cal.com Direct Schedule Control
      getCalClinicScheduleDetails: true,
      setCalDateOverride: true,
      saveCalWeeklyAvailability: true,
      // V9.3 Smart Booking Guardian (Deterministic + Gemini)
      runBookingGuardianNow: true,
      setupBookingGuardianTrigger: true,
      disableBookingGuardianTrigger: true,
      dismissGuardianAlert: true,
      // V10 Patient Booking Rules (Emergency Override / Payment Lock / Proof Review)
      setPatientBookingRules: true,
      reviewPortalPaymentProof: true,
      // V10.2 Live Clinic Desk Token Management
      regenerateClinicDeskToken: true,
      // V10.3 Hardening: Auto Backup, Apology Log, PIN Migration
      runSheetBackupNow: true,
      setupWeeklyBackupTrigger: true,
      dismissApologyLogEntry: true,
      updateStaffPinsSecure: true,
      // V10.4 Sheet Sort/Delete Warning Protection
      protectPatientsSheetSafe: true
    };
    if (doctorOnly[action] && verifiedRole !== 'doctor') {
      return jsonOut_({ ok: false, error: 'هذه الصلاحية مخصصة لدكتور محمود فقط.' });
    }

    const handlers = {
      getAppData: function() { return getAppData(verifiedRole, Boolean(args[1])); },
      getHeavyStatsData: function() { return getHeavyStatsData(); },
      getPatientPhotos: function() { return getPatientPhotos(args[0]); },
      getDaySlots: function() { return getDaySlots(args[0], args[1]); },
      runCalSyncNow: function() { return runCalSyncNow(); },
      toggleBendaryTask: function() { return toggleBendaryTask(args[0], args[1]); },
      markSecretarySent: function() { return markSecretarySent(args[0]); },
      updatePatientRecord: function() { return updatePatientRecord(args[0]); },
      bookPatientDirect: function() { return bookPatientDirect(args[0]); },
      completeChairsideVisit: function() { return completeChairsideVisit(args[0]); },
      closeClinicDayBatch: function() { return closeClinicDayBatch(args[0]); },
      createTimeBlock: function() { return createTimeBlock(args[0]); },
      deleteSingleCalendarEvent: function() { return deleteSingleCalendarEvent(args[0], args[1], args[2]); },
      sendMorningReportNow: function() { return sendMorningReportNow(); },
      addNewPatient: function() { return addNewPatient(args[0]); },
      resolveReviewBooking: function() { return resolveReviewBooking(args[0]); },
      // V5 New Endpoints
      toggleEventDuration: function() { return toggleEventDuration(args[0]); },
      cancelSpecificEvent: function() { return cancelSpecificEvent(args[0]); },
      saveTreatmentStartDate: function() { return saveTreatmentStartDate(args[0]); },
      markRetainerChecked: function() { return markRetainerChecked(args[0]); },
      addToWaitlist: function() { return addToWaitlist(args[0]); },
      updateWaitlistStatus: function() { return updateWaitlistStatus(args[0], args[1]); },
      dismissFreedSlot: function() { return dismissFreedSlot(args[0]); },
      sendEveningPrepNow: function() { return sendEveningPrepEmail(true); },
      installEveningPrepTrigger: function() { return setupEveningPrepTrigger(); },
      // V6 Revolutionary Endpoints
      parseVoiceCommand: function() { return parseVoiceCommand(args[0], verifiedRole); },
      executeVoiceAction: function() { return executeVoiceAction(args[0], verifiedRole); },
      uploadPatientPhoto: function() { return uploadPatientPhoto(args[0]); },
      deletePatientPhoto: function() { return deletePatientPhoto(args[0]); },
      saveClinicalMap: function() { return saveClinicalMap(args[0]); },
      getOrCreatePatientPortalToken: function() { return getOrCreatePatientPortalToken(args[0]); },
      resolveEmergencyReport: function() { return resolveEmergencyReport(args[0], args[1]); },
      recordPayment: function() { return recordPayment(args[0]); },
      deletePayment: function() { return deletePayment(args[0]); },
      saveFinanceSettings: function() { return saveFinanceSettings(args[0]); },
      saveClinicReviewLink: function() { return saveClinicReviewLink(args[0], args[1]); },
      saveHarmonyRatio: function() { return saveHarmonyRatio(args[0]); },
      saveCalApiKey: function() { return saveCalApiKey(args[0]); },
      refreshCalAvailabilityNow: function() { return refreshCalAvailabilityNow(); },
      saveGeminiApiKey: function() { return saveGeminiApiKey(args[0]); },
      parseVoiceAudio: function() { return parseVoiceAudio(args[0], verifiedRole); },
      syncDrivePatientPhotos: function() { return syncDrivePatientPhotos(args[0]); },
      linkDriveFolderToPatient: function() { return linkDriveFolderToPatient(args[0], args[1]); },
      saveVipDesignConfig: function() { return saveVipDesignConfig(args[0]); },
      refreshVipDesignFromDrive: function() { return refreshVipDesignFromDrive(); },
      updateAlignerLead: function() { return updateAlignerLead(args[0], verifiedRole); },
      deleteAlignerLead: function() { return deleteAlignerLead(args[0]); },
      generateAllPatientPortalTokens: function() { return generateAllPatientPortalTokens(args[0]); },
      markPortalCardSent: function() { return markPortalCardSent(args[0], args[1]); },
      saveWaCloudConfig: function() { return saveWaCloudConfig(args[0]); },
      sendBulkVipCardsAuto: function() { return sendBulkVipCardsAuto(args[0]); },
      // V7.0 Handlers
      resolvePatientInquiry: function() { return resolvePatientInquiry(args[0], args[1]); },
      updateReferralStatus: function() { return updateReferralStatus(args[0], verifiedRole); },
      // V7.1 Handlers
      savePatientAlignerPlan: function() { return savePatientAlignerPlan(args[0]); },
      reviewAlignerCheckin: function() { return reviewAlignerCheckin(args[0]); },
      getPatientPhotosForStoryDoc: function() { return getPatientPhotosForStoryDoc(args[0]); },
      // V7.2 Handlers
      resolvePrivateFeedback: function() { return resolvePrivateFeedback(args[0], args[1]); },
      // V7.3 Handlers
      updatePatientLoyalty: function() { return updatePatientLoyalty(args[0]); },
      resolveCareKitOrder: function() { return resolveCareKitOrder(args[0], args[1]); },
      resolvePreVisitCheckin: function() { return resolvePreVisitCheckin(args[0], args[1]); },
      // V7.4 Handlers
      scanBracesBoxColors: function() { return scanBracesBoxColors(args[0]); },
      // V8.4 Handlers
      migrateSheetLinksToNewSite: function() { return migrateSheetLinksToNewSite(); },
      // V8.6 Retainer Lab Handlers
      saveRetainerLabConfig: function() { return saveRetainerLabConfig(args[0]); },
      updateRetainerLabOrder: function() { return updateRetainerLabOrder(args[0], args[1]); },
      markLabOrdersPaid: function() { return markLabOrdersPaid(args[0]); },
      // V8.8 Handlers
      savePatientPaymentPlan: function() { return savePatientPaymentPlan(args[0]); },
      togglePatientNextDue: function() { return togglePatientNextDue(args[0]); },
      confirmPendingPayment: function() { return confirmPendingPayment(args[0]); },
      cancelPendingPayment: function() { return cancelPendingPayment(args[0]); },
      // V9.0 Cal.com Direct Schedule Control
      getCalClinicScheduleDetails: function() { return getCalClinicScheduleDetails(args[0]); },
      setCalDateOverride: function() { return setCalDateOverride(args[0]); },
      saveCalWeeklyAvailability: function() { return saveCalWeeklyAvailability(args[0]); },
      // V9.2 Patient Freeze / Snooze
      setPatientFreeze: function() { return setPatientFreeze(args[0]); },
      // V9.3 Smart Booking Guardian
      runBookingGuardianNow: function() { return runBookingGuardianNow(args[0]); },
      setupBookingGuardianTrigger: function() { return setupBookingGuardianTrigger(); },
      disableBookingGuardianTrigger: function() { return disableBookingGuardianTrigger(); },
      dismissGuardianAlert: function() { return dismissGuardianAlert(args[0]); },
      // V9.5 3-Stage Auto Tasks + Patient Apology Deferral (متاح للدكتور وإسراء)
      markClinicStageDone: function() { return markClinicStageDone(args[0]); },
      toggleBendaryStageTask: function() { return toggleBendaryStageTask(args[0]); },
      deferPatientVisit: function() { return deferPatientVisit(args[0]); },
      // V10 Booking Rules & Payment Proof Review
      setPatientBookingRules: function() { return setPatientBookingRules(args[0]); },
      reviewPortalPaymentProof: function() { return reviewPortalPaymentProof(args[0]); },
      // V10.2 Live Clinic Desk Token Management
      regenerateClinicDeskToken: function() { return regenerateClinicDeskToken(args[0]); },
      // V10.3 Hardening
      runSheetBackupNow: function() { return runSheetBackupNow(); },
      setupWeeklyBackupTrigger: function() { return setupWeeklyBackupTrigger(); },
      dismissApologyLogEntry: function() { return dismissApologyLogEntry(args[0]); },
      updateStaffPinsSecure: function() { return updateStaffPinsSecure(args[0]); },
      // V10.4 Sheet Sort/Delete Warning Protection
      protectPatientsSheetSafe: function() { return protectPatientsSheetSafe(); }
    };

    if (!handlers[action]) {
      return jsonOut_({ ok: false, error: 'Unsupported action: ' + action });
    }

    const result = handlers[action]();
    const readOnlyApiActions = {
      getAppData: true,
      getHeavyStatsData: true,
      getPatientPhotos: true,
      getDaySlots: true,
      parseVoiceCommand: true,
      parseVoiceAudio: true,
      getPatientPhotosForStoryDoc: true,
      scanBracesBoxColors: true,
      getCalClinicScheduleDetails: true
    };
    if (!readOnlyApiActions[action]) {
      invalidateAppDataCache_();
    }
    return jsonOut_({ ok: true, result: result });
  } catch (err) {
    return jsonOut_({ ok: false, error: (err && err.message) ? err.message : String(err) });
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSS_() {
  if (!APP_CONFIG.SHEET_URL || APP_CONFIG.SHEET_URL.indexOf('http') !== 0) {
    throw new Error('يرجى لصق رابط شيت جوجل داخل APP_CONFIG.SHEET_URL في ملف Code.gs أولاً.');
  }
  return SpreadsheetApp.openByUrl(APP_CONFIG.SHEET_URL);
}

function getClinicsCalendar_() {
  const cals = CalendarApp.getCalendarsByName(APP_CONFIG.CALENDAR_NAME);
  if (cals.length) return cals[0];
  return CalendarApp.getDefaultCalendar();
}

function verifyPin(pin) {
  const lockState = getPinLockState_();
  if (lockState.locked) {
    return { ok: false, locked: true, message: lockState.message };
  }
  const clean = String(pin || '').trim();
  if (clean === v103_getDoctorPin_()) {
    clearPinFailures_();
    return { ok: true, role: 'doctor', name: 'د. محمود عزمي' };
  }
  if (clean === v103_getEsraaPin_()) {
    clearPinFailures_();
    return { ok: true, role: 'esraa', name: 'إسراء — منسقة العيادات' };
  }
  const failInfo = recordPinFailure_('LOGIN');
  return { ok: false, locked: failInfo.locked, message: failInfo.message };
}

// =========================================================================
// جلب كل بيانات الأبلكيشن في طلب واحد سريع
// =========================================================================
function getCachedAppData_(role) {
  try {
    const cache = CacheService.getScriptCache();
    const prefix = 'APPDATA_V88_' + String(role || 'esraa') + '_';
    const meta = cache.get(prefix + 'N');
    if (!meta) return null;
    const n = Number(meta);
    if (!n || n < 1 || n > 6) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(prefix + i);
    const map = cache.getAll(keys);
    let b64 = '';
    for (let i = 0; i < n; i++) {
      if (!map[keys[i]]) return null;
      b64 += map[keys[i]];
    }
    const gzBytes = Utilities.base64Decode(b64);
    const jsonStr = Utilities.ungzip(Utilities.newBlob(gzBytes, 'application/x-gzip')).getDataAsString('UTF-8');
    return JSON.parse(jsonStr);
  } catch (e) {
    return null;
  }
}

function setCachedAppData_(role, dataObj) {
  try {
    const jsonStr = JSON.stringify(dataObj);
    const gzBlob = Utilities.gzip(Utilities.newBlob(jsonStr, 'application/json'));
    const b64 = Utilities.base64Encode(gzBlob.getBytes());
    const chunkSize = 85000;
    const chunks = Math.ceil(b64.length / chunkSize);
    if (chunks > 6) return;
    const cache = CacheService.getScriptCache();
    const prefix = 'APPDATA_V88_' + String(role || 'esraa') + '_';
    const putMap = {};
    putMap[prefix + 'N'] = String(chunks);
    for (let i = 0; i < chunks; i++) {
      putMap[prefix + i] = b64.slice(i * chunkSize, (i + 1) * chunkSize);
    }
    cache.putAll(putMap, 120);
  } catch (e) {}
}

function v107_bumpPortalCacheVer_() {
  try {
    CacheService.getScriptCache().put('VIP_PORTAL_VER_V107', String(Date.now()), 21600);
  } catch (e) {}
}

function invalidateAppDataCache_() {
  try {
    const cache = CacheService.getScriptCache();
    cache.removeAll([
      'APPDATA_V86_doctor_N',
      'APPDATA_V86_esraa_N',
      'APPDATA_V88_doctor_N',
      'APPDATA_V88_esraa_N',
      'HEAVY_STATS_V86',
      'VIP_STATIC_CLINICS_V107'
    ]);
    cache.put('VIP_PORTAL_VER_V107', String(Date.now()), 21600);
  } catch (e) {}
}

function getClinicScheduleDaysMap_(forceRefresh) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'CLINIC_DATES_180D_V86';
  if (!forceRefresh) {
    try {
      const cached = cache.get(cacheKey);
      if (cached) return JSON.parse(cached);
    } catch (e) {}
  }

  const map = {};
  try {
    const cal = getClinicsCalendar_();
    if (cal) {
      const now = new Date();
      const tStart = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 28, 0, 0, 0);
      const tEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 180, 23, 59, 59);
      const evs = cal.getEvents(tStart, tEnd, { search: 'عيادة' });
      const seen = {};
      evs.forEach(function(ev) {
        const title = ev.getTitle() || '';
        if (title.indexOf('عيادة ') !== 0) return;
        const cl = detectClinic_(title, ev.getDescription() || '', ev.getLocation() || '');
        if (!cl || cl === 'غير محدد') return;
        const dStr = Utilities.formatDate(ev.getStartTime(), APP_CONFIG.TZ, 'yyyy-MM-dd');
        const k = cl + '|' + dStr;
        if (seen[k]) return;
        seen[k] = true;
        if (!map[cl]) map[cl] = [];
        map[cl].push(dStr);
      });
      Object.keys(map).forEach(function(cl) {
        map[cl].sort();
      });
    }
  } catch (e) {}

  try {
    const s = JSON.stringify(map);
    if (s.length < 90000) cache.put(cacheKey, s, 21600);
  } catch (e) {}
  return map;
}

function addDaysToDateStr_(dateStr, days) {
  if (!dateStr) return '';
  const p = String(dateStr).split('-');
  if (p.length !== 3) return '';
  const dt = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + Number(days || 0), 12, 0, 0);
  return Utilities.formatDate(dt, APP_CONFIG.TZ, 'yyyy-MM-dd');
}

function snapRetainerDateToClinic_(clinicName, baseDate, todayStr, clinicDaysMap) {
  if (!baseDate) return '';
  const idealDate = addMonthsToDateStr_(baseDate, 3);
  if (!idealDate) return '';

  const dates = (clinicDaysMap && clinicName && Array.isArray(clinicDaysMap[clinicName]))
    ? clinicDaysMap[clinicName]
    : [];

  // 1) إذا كان الموعد المثالي فات بالفعل (مريض متأخر عن متابعة الـ 3 شهور): نختار أقرب يوم عيادة قادم فعلي
  if (idealDate < todayStr) {
    for (let i = 0; i < dates.length; i++) {
      if (dates[i] >= todayStr) return dates[i];
    }
    if (dates.length > 0) {
      let bestOver = '';
      dates.forEach(function(d) {
        let cur = d;
        let guard = 0;
        while (cur < todayStr && guard < 20) {
          cur = addDaysToDateStr_(cur, APP_CONFIG.CYCLE_DAYS);
          guard++;
        }
        if (cur >= todayStr && (!bestOver || cur < bestOver)) bestOver = cur;
      });
      if (bestOver) return bestOver;
    }
    let fallbackOver = addDaysToDateStr_(baseDate, APP_CONFIG.CYCLE_DAYS * 3);
    let g0 = 0;
    while (fallbackOver < todayStr && g0 < 20) {
      fallbackOver = addDaysToDateStr_(fallbackOver, APP_CONFIG.CYCLE_DAYS);
      g0++;
    }
    return fallbackOver;
  }

  // 2) البحث في أيام العيادة الفعلية المسجلة على Google Calendar ضمن نافذة (-18 إلى +21 يوم) حول الـ 3 شهور
  let bestActual = '';
  let bestActualDist = 9999;
  for (let i = 0; i < dates.length; i++) {
    const d = dates[i];
    if (d < todayStr) continue;
    const diff = daysBetween_(idealDate, d); // سالب = قبل 3 شهور، موجب = بعد 3 شهور
    if (diff >= -18 && diff <= 21) {
      const dist = Math.abs(diff);
      if (dist < bestActualDist) {
        bestActualDist = dist;
        bestActual = d;
      }
    }
  }
  if (bestActual) return bestActual;

  // 3) لو الكالندر مش متضاف عليه أيام لحد بعد 3 شهور: نسقط أيام العيادة المعروفة بمضاعفات دورة الـ 28 يوم
  if (dates.length > 0) {
    let bestProj = '';
    let bestProjDist = 9999;
    dates.forEach(function(d) {
      let cur = d;
      let guard = 0;
      while (daysBetween_(idealDate, cur) < -18 && guard < 24) {
        cur = addDaysToDateStr_(cur, APP_CONFIG.CYCLE_DAYS);
        guard++;
      }
      if (cur >= todayStr) {
        const diff = daysBetween_(idealDate, cur);
        if (diff >= -18 && diff <= 21) {
          const dist = Math.abs(diff);
          if (dist < bestProjDist) {
            bestProjDist = dist;
            bestProj = cur;
          }
        }
      }
    });
    if (bestProj) return bestProj;
  }

  // 4) ملاذ أخير: 3 دورات × 28 يوم (84 يوم) للحفاظ على نفس يوم العيادة الأسبوعي
  return addDaysToDateStr_(baseDate, APP_CONFIG.CYCLE_DAYS * 3);
}

function getAppData(role, forceFresh) {
  if (!forceFresh) {
    const cachedRes = getCachedAppData_(role);
    if (cachedRes) return cachedRes;
  }
  const ss = getSS_();
  const esraaSheet = ss.getSheetByName(APP_CONFIG.ESRAA_SHEET);
  const patientsSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const reviewSheet = ss.getSheetByName(APP_CONFIG.REVIEW_SHEET);
  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);

  const now = new Date();
  const todayStr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy-MM-dd');
  const todayDisplay = formatArabicDayDate_(now);

  // 1) بيانات العيادات والروابط + الروابط المرجعية
  const clinics = [];
  const clinicsMap = {};
  const generalLinks = [];
  let afterBondingUrl = getNewSiteBaseUrl_() + '?g=after-bonding';
  let retainerUrl = getNewSiteBaseUrl_() + '?g=retainer';

  if (clinicsSheet) {
    const lastClinicRow = Math.max(clinicsSheet.getLastRow(), 2);
    const cRows = clinicsSheet.getRange(2, 1, lastClinicRow - 1, 9).getValues();
    cRows.forEach(function(r, idx) {
      const colA = String(r[0] || '').trim();
      if (!colA || colA === 'الخدمة / المرجع' || colA.indexOf('روابط') === 0 || colA.indexOf('معلومات عامة') !== -1) return;

      if (
        colA.indexOf('الموقع') === 0 ||
        colA.indexOf('تعليمات') === 0 ||
        colA.indexOf('دليل') === 0 ||
        colA.indexOf('واتساب') === 0
      ) {
        const linkUrl = rewriteLegacySiteUrlsInText_(String(r[2] || '').trim());
        if (linkUrl) {
          generalLinks.push({ title: colA, desc: String(r[1] || '').trim(), url: linkUrl });
          if (colA.indexOf('تعليمات') === 0) afterBondingUrl = linkUrl;
          if (colA.indexOf('دليل') === 0) retainerUrl = linkUrl;
        }
        return;
      }

      // تخطي أي صف عنوان فاصل ليس له منطقة ولا رابط لوكيشن ولا رابط حجز
      if (!String(r[1] || '').trim() && !String(r[4] || '').trim() && !String(r[5] || '').trim()) return;

      const obj = {
        row: idx + 2,
        name: colA,
        area: String(r[1] || '').trim(),
        calFollowUrl: String(r[2] || '').trim(),
        calNewUrl: String(r[3] || '').trim(),
        mapsUrl: String(r[4] || '').trim(),
        bookingUrl: normalizeToNewSiteUrl_(r[5], colA),
        contactMode: String(r[6] || '').trim(),
        secretaryPhone: String(r[7] || '').trim(),
        lastSent: toDateStr_(r[8])
      };
      clinics.push(obj);
      clinicsMap[colA] = obj;
    });
  }

  // V10.2: إنشاء/قراءة روابط لوحة الريسبشن المشفرة لكل عيادة
  v102_attachDeskTokensToClinics_(clinics);

  const bendaryInfo = clinicsMap['Bendary Dental Clinic'] || {
    mapsUrl: 'https://maps.app.goo.gl/2nPY6YQvwrh2Buy57?g_st=ic',
    bookingUrl: getNewSiteBaseUrl_() + '?c=bendary'
  };

  // جدول أيام العيادات القادمة من Google Calendar (لتحديد التاريخ الفعلي في كل الرسائل)
  const clinicScheduleDaysMap = getClinicScheduleDaysMap_(Boolean(forceFresh));

  // 2) مهام إسراء اليوم — تُقرأ مباشرة من تبويب «✅ مهام إسراء اليوم» للحفاظ على نفس الرسايل المعتمدة 100%
  let lastSyncText = '';
  const bendaryTasks = [];
  const secretaryTasks = [];

  if (esraaSheet) {
    lastSyncText = String(esraaSheet.getRange('C3').getDisplayValue() || '').trim();

    const bVis = esraaSheet.getRange('A7:F26').getValues();
    const bHelp = esraaSheet.getRange('AA7:AE26').getValues();
    for (let i = 0; i < bVis.length; i++) {
      const name = String(bHelp[i][0] || '').trim();
      if (!name) continue;
      const phone = String(bHelp[i][1] || '').trim();
      const visitType = String(bHelp[i][2] || '').trim();
      const taskType = String(bHelp[i][3] || '').trim();
      const targetDateStr = toDateStr_(bHelp[i][4]);
      const isDone = bVis[i][5] === true;
      const is30 = visitType.indexOf('30') !== -1;

      const msg = buildApprovedBendaryMessage_(name, taskType, is30, targetDateStr, todayStr, bendaryInfo, clinicScheduleDaysMap);
      const waPhone = normalizePhoneForWa_(phone);

      bendaryTasks.push({
        sheetRow: 7 + i,
        name: name,
        phone: phone,
        waPhone: waPhone,
        visitType: visitType,
        is30: is30,
        taskType: taskType,
        dateDisplay: targetDateStr ? targetDateStr.replace(/-/g, '/') : '',
        done: isDone,
        message: msg,
        waUrl: waPhone ? 'https://wa.me/' + waPhone + '?text=' + encodeURIComponent(msg) : ''
      });
    }

    const sHelp = esraaSheet.getRange('AG30:AR37').getValues();
    for (let i = 0; i < sHelp.length; i++) {
      const clinicName = String(sHelp[i][0] || '').trim();
      if (!clinicName) continue;
      const greenCount = Number(sHelp[i][1]) || 0;
      const redCount = Number(sHelp[i][2]) || 0;
      const totalCount = Number(sHelp[i][3]) || 0;
      const statusLabel = String(sHelp[i][4] || '').trim();
      const waPhone = normalizePhoneForWa_(sHelp[i][6]);
      const bookingUrl = normalizeToNewSiteUrl_(sHelp[i][7], clinicName);
      const targetLabel = String(sHelp[i][8] || '').trim();
      const nextDayPhrase = v93_findNextClinicDateLabel_(clinicName, todayStr, clinicScheduleDaysMap);
      const msg1 = v93_replaceNearestSlotWithDate_(
        stripUnifiedBookingLinkFromSecretaryMsg_(rewriteLegacySiteUrlsInText_(String(sHelp[i][9] || '').trim())),
        nextDayPhrase
      );
      const msg2 = v93_replaceNearestSlotWithDate_(
        v93_ensureBookingUrlInPatientMsg_(rewriteLegacySiteUrlsInText_(String(sHelp[i][10] || '').trim()), bookingUrl),
        nextDayPhrase
      );
      const msg3 = v93_replaceNearestSlotWithDate_(
        v93_ensureBookingUrlInPatientMsg_(rewriteLegacySiteUrlsInText_(String(sHelp[i][11] || '').trim()), bookingUrl),
        nextDayPhrase
      );

      secretaryTasks.push({
        sheetRow: 30 + i,
        clinic: clinicName,
        greenCount: greenCount,
        redCount: redCount,
        totalCount: totalCount,
        status: statusLabel,
        waPhone: waPhone,
        bookingUrl: bookingUrl,
        targetLabel: targetLabel,
        msg1: msg1,
        msg2: msg2,
        msg3: msg3,
        wa1: (waPhone && msg1) ? 'https://wa.me/' + waPhone + '?text=' + encodeURIComponent(msg1) : '',
        wa2: (waPhone && greenCount > 0 && msg2) ? 'https://wa.me/' + waPhone + '?text=' + encodeURIComponent(msg2) : '',
        wa3: (waPhone && redCount > 0 && msg3) ? 'https://wa.me/' + waPhone + '?text=' + encodeURIComponent(msg3) : ''
      });
    }
  }

  // 3) حجوزات تحتاج مراجعة + كشف التكرار داخل المراجعة
  const reviews = [];
  const revDupCounter = {};
  if (reviewSheet && reviewSheet.getLastRow() >= 4) {
    const rRows = reviewSheet.getRange(4, 1, reviewSheet.getLastRow() - 3, 10).getValues();
    rRows.forEach(function(r, idx) {
      const status = String(r[7] || '').trim();
      if (!r[4] || status !== 'بانتظار المراجعة') return;
      const rDate = toDateStr_(r[0]);
      const rName = String(r[4] || '').trim();
      const rPhone = String(r[5] || '').replace(/^'/, '').trim();
      const pNorm = normalizePhoneForWa_(rPhone);
      const dupKey = rDate + '|' + (pNorm.length >= 9 ? pNorm.slice(-9) : normalizeName_(rName));
      revDupCounter[dupKey] = (revDupCounter[dupKey] || 0) + 1;
      reviews.push({
        sheetRow: idx + 4,
        date: rDate,
        time: String(r[1] || '').trim(),
        clinic: String(r[2] || '').trim(),
        visitType: String(r[3] || '').trim(),
        name: rName,
        phone: rPhone,
        email: String(r[6] || '').trim(),
        bookingUrl: String(r[8] || '').trim(),
        dupKey: dupKey,
        isDuplicate: false
      });
    });
    reviews.forEach(function(r) {
      r.isDuplicate = revDupCounter[r.dupKey] > 1;
    });
  }

  // 3.5) قراءة بيانات V6 الإضافية (خرائط الأسلاك + الصور + روابط بوابة المرضى + الحسابات للدكتور + روابط التقييم)
  const clinicalMapsByRow = readAllClinicalMaps_(ss);
  const photoCountsByRow = readPatientPhotoCounts_(ss);
  const portalMeta = readAllPortalMeta_(ss);
  const portalTokensByRow = portalMeta.tokensByRow;
  const portalSentByRow = portalMeta.sentByRow;
  const portalActivatedByRow = portalMeta.activatedByRow || {};
  const v10BookingRulesMap = v10_readAllBookingRules_();
  const isDoctorRole = (role === 'doctor');
  const openEmergencies = isDoctorRole ? readOpenEmergencies_(ss) : [];
  const elasticsStatsByRow = readAllElasticsStats_(ss, todayStr);
  const openInquiries = isDoctorRole ? readOpenInquiries_(ss) : [];
  const allReferrals = isDoctorRole ? readAllReferrals_(ss) : [];
  const alignerPlansByRow = readAllAlignerPlans_(ss, todayStr);
  const openAlignerCheckins = isDoctorRole ? readOpenAlignerCheckins_(ss) : [];
  const openFeedbacks = isDoctorRole ? readOpenFeedbacks_(ss) : [];
  const loyaltyByRow = readAllPatientLoyalty_(ss);
  const openCareKitOrders = isDoctorRole ? readOpenCareKitOrders_(ss) : [];
  const preVisitBundle = isDoctorRole ? readPreVisitCheckinsBundle_(ss, todayStr) : { openList: [], latestByRow: {} };
  const reviewLinksByClinic = readClinicReviewLinks_(ss);
  const harmonyRatio = readHarmonyRatio_(ss);
  const calAvailBundle = fetchCalAvailabilityBundle_(clinics, false, true);
  const financeData = (role === 'doctor') ? buildFinanceSummary_(ss, clinics, todayStr) : null;

  // إلحاق رابط تقييم Google Maps بكل عيادة
  clinics.forEach(function(c) {
    c.reviewUrl = reviewLinksByClinic[c.name] || c.mapsUrl || '';
  });

  // 4) دليل المرضى الكامل + خط العلاج + رادار المثبّت + مؤشر خطورة الغياب + إحصائيات تنفيذية
  const patients = [];
  const retainerRadar = [];
  const stats = {
    activeCount: 0,
    frozenCount: 0,
    retainerCount: 0,
    finishedCount: 0,
    redCount: 0,
    noPhoneCount: 0,
    bookedUpcomingCount: 0,
    overdueList: [],
    delayedList: [],
    clinicCounts: {}
  };

  if (patientsSheet && patientsSheet.getLastRow() >= 2) {
    const pRows = patientsSheet.getRange(2, 1, patientsSheet.getLastRow() - 1, 18).getValues();
    pRows.forEach(function(r, idx) {
      const name = String(r[0] || '').trim();
      if (!name) return;
      const clinicName = String(r[2] || '').trim();
      const cInfo = clinicsMap[clinicName] || {};
      const phone = String(r[1] || '').replace(/^'/, '').trim();
      let status = String(r[7] || '').trim();
      const visitType = String(r[3] || '').trim();
      const lastVisit = toDateStr_(r[5]);
      const bookedDate = toDateStr_(r[6]);
      let rawNotes = String(r[13] || '').trim();
      const rowNumForWake = idx + 2;
      let freezeInfo = v92_parseFreezeTag_(rawNotes);
      if (isFrozenStatus_(status) && freezeInfo.until && daysBetween_(todayStr, freezeInfo.until) <= 7) {
        status = 'نشط';
        const cleanedNote = v92_stripFreezeTag_(rawNotes);
        const wakeTag = '▶️ انتهى التجميد (' + todayStr + ')';
        rawNotes = cleanedNote ? (cleanedNote + ' | ' + wakeTag) : wakeTag;
        freezeInfo = { until: '', reason: '' };
        try {
          patientsSheet.getRange(rowNumForWake, 8).setValue('نشط');
          patientsSheet.getRange(rowNumForWake, 14).setValue(rawNotes);
        } catch (e) {}
      }
      const isFrozenNow = isFrozenStatus_(status);
      const targetDate = computeEffectiveTargetDate_(status, lastVisit, toDateStr_(r[9]), rawNotes, clinicName, todayStr, clinicScheduleDaysMap);
      const followStatus = String(r[10] || '').trim();
      const totalDelay = Number(r[16]) || 0;
      const delaySummary = String(r[17] || '').trim();

      const startMatch = rawNotes.match(/\[بداية:\s*(\d{4}-\d{2}-\d{2})\]/);
      const startDate = startMatch ? startMatch[1] : '';
      const treatmentMonth = startDate ? Math.max(1, Math.floor(daysBetween_(startDate, todayStr) / 30) + 1) : 0;
      const clinicalSteps = extractClinicalSteps_(rawNotes);
      const waPhone = normalizePhoneForWa_(phone);
      const delayCount = Number(r[15]) || 0;
      const riskInfo = computeNoShowRisk_(rawNotes, totalDelay, delayCount);
      const rowNumHere = idx + 2;
      const patFin = (financeData && financeData.byRow[rowNumHere]) ? financeData.byRow[rowNumHere] : null;

      const pObj = {
        row: rowNumHere,
        name: name,
        phone: phone,
        waPhone: waPhone,
        clinic: clinicName,
        bookingUrl: cInfo.bookingUrl || '',
        mapsUrl: cInfo.mapsUrl || '',
        reviewUrl: reviewLinksByClinic[clinicName] || cInfo.mapsUrl || '',
        visitType: visitType,
        email: String(r[4] || '').trim(),
        lastVisit: lastVisit,
        bookedDate: bookedDate,
        status: status,
        isFrozen: isFrozenNow,
        freezeUntil: isFrozenNow ? freezeInfo.until : '',
        freezeReason: isFrozenNow ? freezeInfo.reason : '',
        targetDate: targetDate,
        followStatus: followStatus,
        notes: rawNotes,
        startDate: startDate,
        treatmentMonth: treatmentMonth,
        clinicalSteps: clinicalSteps,
        totalDelay: totalDelay,
        delaySummary: delaySummary,
        // V6 fields
        riskLevel: riskInfo.level,
        riskReason: riskInfo.reason,
        clinicalMap: clinicalMapsByRow[rowNumHere] || null,
        photoCount: photoCountsByRow[rowNumHere] || 0,
        photos: null,
        portalToken: portalTokensByRow[rowNumHere] || '',
        portalSentAt: portalSentByRow[rowNumHere] || '',
        portalActivatedAt: portalActivatedByRow[rowNumHere] || '',
        bookingRules: v10BookingRulesMap[String(rowNumHere)] || null,
        finance: patFin,
        elasticsStats: elasticsStatsByRow[rowNumHere] || null,
        alignerPlan: alignerPlansByRow[rowNumHere] || null,
        loyalty: loyaltyByRow[rowNumHere] || defaultLoyaltyObj_(),
        preVisit: preVisitBundle.latestByRow[rowNumHere] || null,
        pendingCareKit: openCareKitOrders.find(function(ck) { return ck.patientRow === rowNumHere; }) || null
      };
      patients.push(pObj);

      if (status === 'نشط') {
        stats.activeCount++;
        if (visitType.indexOf('30') !== -1) stats.redCount++;
        if (!phone) stats.noPhoneCount++;
        if (bookedDate && bookedDate >= todayStr) stats.bookedUpcomingCount++;
        stats.clinicCounts[clinicName] = (stats.clinicCounts[clinicName] || 0) + 1;

        if (!bookedDate && lastVisit) {
          const elapsed = daysBetween_(lastVisit, todayStr);
          if (elapsed >= 35) {
            stats.overdueList.push({
              row: pObj.row,
              name: pObj.name,
              clinic: pObj.clinic,
              daysSince: elapsed,
              phone: pObj.phone,
              waPhone: pObj.waPhone
            });
          }
        }
        if (totalDelay >= 14) {
          stats.delayedList.push({
            row: pObj.row,
            name: pObj.name,
            clinic: pObj.clinic,
            totalDelay: totalDelay,
            delaySummary: delaySummary
          });
        }
      } else if (isRetainerStatus_(status)) {
        stats.retainerCount++;
        // رادار متابعة ما بعد الفك (كل 3 شهور: 3 / 6 / 9 / 12 شهر)
        if (lastVisit) {
          const daysSinceRet = daysBetween_(lastVisit, todayStr);
          const milestones = [
            { key: '3m', days: 90, label: '3 شهور' },
            { key: '6m', days: 180, label: '6 شهور' },
            { key: '9m', days: 270, label: '9 شهور' },
            { key: '12m', days: 365, label: 'سنة' }
          ];
          for (let mIdx = 0; mIdx < milestones.length; mIdx++) {
            const ms = milestones[mIdx];
            if (rawNotes.indexOf('متابعة مثبّت ' + ms.label) === -1) {
              const daysUntil = ms.days - daysSinceRet;
              const checkMsg = 'أهلاً يا ' + name + ' 👋 بنطمن عليك بعد ' + ms.label + ' من فك التقويم! يا رب تكون أمورك تمام والمثبّت مريح معاك — لو محتاج أي مراجعة سريعة تنورنا في عيادة ' + clinicName + ' 🦷';
              retainerRadar.push({
                row: pObj.row,
                name: name,
                clinic: clinicName,
                phone: phone,
                waPhone: waPhone,
                retainerDate: lastVisit,
                daysSince: daysSinceRet,
                milestoneKey: ms.key,
                milestoneLabel: ms.label,
                daysUntil: daysUntil,
                isDue: daysUntil <= 0,
                isSoon: daysUntil > 0 && daysUntil <= 14,
                waUrl: waPhone ? 'https://wa.me/' + waPhone + '?text=' + encodeURIComponent(checkMsg) : ''
              });
              break;
            }
          }
        }
      } else if (isFrozenStatus_(status)) {
        stats.frozenCount++;
      } else if (status === 'منتهي') {
        stats.finishedCount++;
      }
    });
  }

  stats.overdueList.sort(function(a, b) { return b.daysSince - a.daysSince; });
  stats.delayedList.sort(function(a, b) { return b.totalDelay - a.totalDelay; });
  retainerRadar.sort(function(a, b) { return a.daysUntil - b.daysUntil; });

  // V8.0: دمج رابط كارت الـ VIP الشخصي تلقائياً داخل رسائل تذكير وتأكيد مرضى بنداري
  if (bendaryTasks.length && patients.length) {
    const bPatByTail = {};
    const bPatByName = {};
    patients.forEach(function(p) {
      if (p.waPhone && p.waPhone.length >= 9) bPatByTail[p.waPhone.slice(-9)] = p;
      const nk = normalizeName_(p.name);
      if (nk) bPatByName[nk] = p;
    });
    bendaryTasks.forEach(function(bt) {
      const tail = (bt.waPhone && bt.waPhone.length >= 9) ? bt.waPhone.slice(-9) : '';
      const mp = (tail && bPatByTail[tail]) || bPatByName[normalizeName_(bt.name)] || null;
      if (mp && mp.portalToken) {
        bt.portalToken = mp.portalToken;
        bt.message = appendVipCardLine_(bt.message, mp.portalToken, Boolean(mp.alignerPlan));
        if (bt.waPhone) {
          bt.waUrl = 'https://wa.me/' + bt.waPhone + '?text=' + encodeURIComponent(bt.message);
        }
      }
    });
  }

  // 5) قراءة التقويم مرة واحدة من -30 يوم إلى +60 يوم (لجداول العيادات + نسبة الإشغال + رادار التكرار)
  const calendarDays = { today: [], tomorrow: [], week: [] };
  const clinicUpcomingDays = {};
  const upcomingClinicsRadar = [];
  const upcomingSchedule = [];
  const blockedSlots = [];
  const duplicateBookings = [];

  // فهرس سريع لمطابقة أحداث الكالندر مع سجل المرضى (بالموبايل ثم الإيميل ثم الاسم فقط)
  const patientByPhoneTail = {};
  const patientByEmail = {};
  patients.forEach(function(p) {
    if (p.waPhone && p.waPhone.length >= 9) {
      patientByPhoneTail[p.waPhone.slice(-9)] = p;
    }
    if (p.email) {
      patientByEmail[p.email.toLowerCase()] = p;
    }
  });

  function matchPatientForCalEvent_(title, desc, clinicHint) {
    const descStr = String(desc || '');
    const titleStr = String(title || '');

    const labeledPhone = descStr.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
    if (labeledPhone) {
      const pNorm = normalizePhoneForWa_(labeledPhone[1]);
      if (pNorm.length >= 9 && patientByPhoneTail[pNorm.slice(-9)]) {
        return patientByPhoneTail[pNorm.slice(-9)];
      }
    }
    const standalonePhone = (titleStr + ' ' + descStr).match(/(?:^|[^\d])(?:\+?20|0)?(1[0125]\d{8})(?:[^\d]|$)/);
    if (standalonePhone) {
      const tail = standalonePhone[1].slice(-9);
      if (patientByPhoneTail[tail]) return patientByPhoneTail[tail];
    }

    // تم إلغاء المطابقة بالإيميل لمنع تداخل المرضى عند استخدام نفس الإيميل (مثل السكرتارية أو ولي الأمر)

    const titleNorm = normalizeName_(titleStr);
    const guest = normalizeName_(extractGuestName_(titleStr, descStr));
    const guestToks = guest ? guest.split(/[\s|\-_،,:()]+/).filter(Boolean) : [];
    const nameHay = (guest + ' ' + titleNorm).trim();
    const hasClinicHint = Boolean(clinicHint && clinicHint !== 'غير محدد');
    let best = null;
    for (let i = 0; i < patients.length; i++) {
      const p = patients[i];
      const pClean = normalizeName_(p.name);
      if (!pClean || pClean.length < 3) continue;

      const isSingleWord = pClean.indexOf(' ') === -1;
      const sameClinic = !hasClinicHint || p.clinic === clinicHint;

      // حماية ضد التداخل: الأسماء ذات الكلمة الواحدة (مثل hassan) لا تُطابق عيادة أخرى ولا تُطابق كاسم أب داخل اسم ثنائي
      if (isSingleWord) {
        if (!sameClinic) continue;
        let singleMatch = false;
        if (guest) {
          singleMatch = (guest === pClean) || (guestToks.length === 1 && guestToks[0] === pClean);
        } else {
          const tToks = titleNorm.split(/[\s|\-_،,:()]+/).filter(Boolean);
          singleMatch = (tToks.length > 0 && tToks[0] === pClean);
        }
        if (singleMatch) return p;
        continue;
      }

      let matched = false;
      if (guest && (guest === pClean || guest.indexOf(pClean) !== -1)) {
        matched = true;
      } else {
        matched = nameHay.indexOf(pClean) !== -1;
      }
      if (matched) {
        if (sameClinic) return p;
        if (!best) best = p;
      }
    }
    return best;
  }

  const cal = getClinicsCalendar_();
  const scheduleByKey = {};
  const patientEventsByDate = {};
  const blocksByDate = {};
  const headersByDate = {};
  const tmrStr = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const weekEndStr = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() + 7), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const radarEndStr = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() + 14), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const scheduleEndStr = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() + 35), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const past30Str = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() - 30), APP_CONFIG.TZ, 'yyyy-MM-dd');

  const occPastMap = {};
  const occUpcomingMap = {};
  const chairCurMonthMap = {};
  const chairLast30Map = {};
  const curMonthPrefixCal = todayStr.slice(0, 7);

  if (cal) {
    const tStartFast = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
    const tEndFast = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 38, 23, 59, 59);

    const allEvents = cal.getEvents(tStartFast, tEndFast);
    const bookedCountByDate = {};

    // تمريرة 1: جمع الحجوزات والبلوكات وعناوين العيادات
    allEvents.forEach(function(ev) {
      const title = ev.getTitle() || '';
      const st = ev.getStartTime();
      const en = ev.getEndTime();
      const dateStr = Utilities.formatDate(st, APP_CONFIG.TZ, 'yyyy-MM-dd');
      const sMin = st.getHours() * 60 + st.getMinutes();
      const eMin = en.getHours() * 60 + en.getMinutes();

      if (title.indexOf('مغلق -') === 0) {
        if (!blocksByDate[dateStr]) blocksByDate[dateStr] = [];
        blocksByDate[dateStr].push({ startMin: sMin, endMin: eMin });
        if (role === 'doctor' && dateStr >= todayStr && dateStr <= scheduleEndStr) {
          blockedSlots.push({
            eventId: ev.getId(),
            startMs: st.getTime(),
            title: title,
            dateStr: dateStr,
            dayLabel: formatArabicDayDate_(st),
            time: formatTimeAr_(st),
            endTime: formatTimeAr_(en)
          });
        }
        return;
      }

      if (title.indexOf('عيادة ') === 0) {
        const mappedClinic = detectClinic_(title, ev.getDescription() || '', ev.getLocation() || '');
        const hrs = parseClinicHours_(title, ev.getDescription() || '');
        if (!headersByDate[dateStr]) headersByDate[dateStr] = [];
        headersByDate[dateStr].push({
          clinic: mappedClinic !== 'غير محدد' ? mappedClinic : title,
          title: title,
          startMin: hrs.startMin,
          endMin: hrs.endMin,
          hoursLabel: hrs.label
        });
        return;
      }

      // حدث مريض فعلي
      const dur = Math.max(15, Math.round((en - st) / 60000));
      if (dateStr >= todayStr) {
        bookedCountByDate[dateStr] = (bookedCountByDate[dateStr] || 0) + 1;
      }
      if (dateStr >= past30Str && dateStr <= scheduleEndStr) {
        const desc = ev.getDescription() || '';
        const loc = ev.getLocation() || '';
        const phMatch = desc.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
        const rawPh = phMatch ? phMatch[1].trim() : '';
        if (!patientEventsByDate[dateStr]) patientEventsByDate[dateStr] = [];
        patientEventsByDate[dateStr].push({
          eventId: ev.getId(),
          startMs: st.getTime(),
          title: title,
          desc: desc,
          location: loc,
          rawPhone: rawPh,
          clinicDetected: detectClinic_(title, desc, loc),
          time: formatTimeAr_(st),
          endTime: formatTimeAr_(en),
          duration: dur,
          is30: dur >= 25,
          isCalBooking: desc.indexOf('cal.com/booking/') !== -1
        });
      }
    });

    // حساب ساعات الكرسي الفعلية لآخر 30 يوم وللشهر الحالي (لبوصلة ربحية الساعة)
    if (role === 'doctor') {
      Object.keys(patientEventsByDate).forEach(function(dStr) {
        if (dStr > todayStr) return;
        const inLast30 = dStr >= past30Str && dStr <= todayStr;
        const inCurMonth = dStr.indexOf(curMonthPrefixCal) === 0 && dStr <= todayStr;
        if (!inLast30 && !inCurMonth) return;

        const dayHds = headersByDate[dStr] || [];
        const fallbackClinic = dayHds.length === 1 ? dayHds[0].clinic : '';
        const dayPts = patientEventsByDate[dStr] || [];
        const seenDayLast30 = {};
        const seenDayCur = {};

        dayPts.forEach(function(pe) {
          const cl = (pe.clinicDetected && pe.clinicDetected !== 'غير محدد') ? pe.clinicDetected : fallbackClinic;
          if (!cl || cl === 'غير محدد') return;
          if (inLast30) {
            if (!chairLast30Map[cl]) chairLast30Map[cl] = { bookedMin: 0, patientsCount: 0, daysCount: 0 };
            chairLast30Map[cl].bookedMin += pe.duration;
            chairLast30Map[cl].patientsCount++;
            if (!seenDayLast30[cl]) { seenDayLast30[cl] = true; chairLast30Map[cl].daysCount++; }
          }
          if (inCurMonth) {
            if (!chairCurMonthMap[cl]) chairCurMonthMap[cl] = { bookedMin: 0, patientsCount: 0, daysCount: 0 };
            chairCurMonthMap[cl].bookedMin += pe.duration;
            chairCurMonthMap[cl].patientsCount++;
            if (!seenDayCur[cl]) { seenDayCur[cl] = true; chairCurMonthMap[cl].daysCount++; }
          }
        });
      });
    }

    // حساب نسبة إشغال كل عيادة (آخر 30 يوم والـ 30 يوم القادمة)
    if (role === 'doctor') {
      Object.keys(headersByDate).forEach(function(dStr) {
        const isPast = dStr >= past30Str && dStr < todayStr;
        const isUp = dStr >= todayStr && dStr <= scheduleEndStr;
        if (!isPast && !isUp) return;

        const targetMap = isPast ? occPastMap : occUpcomingMap;
        const dayHeaders = headersByDate[dStr];
        const dayBlocks = blocksByDate[dStr] || [];
        const dayPts = patientEventsByDate[dStr] || [];

        dayHeaders.forEach(function(hd) {
          let openMin = Math.max(30, hd.endMin - hd.startMin);
          const calDayOcc = isUp ? resolveCalHoursForDate_(calAvailBundle, hd.clinic, dStr) : null;
          if (calDayOcc) {
            openMin = calcEffectiveCalOpenMin_(calDayOcc, dayBlocks);
          } else {
            dayBlocks.forEach(function(bl) {
              const ov = Math.max(0, Math.min(hd.endMin, bl.endMin) - Math.max(hd.startMin, bl.startMin));
              openMin = Math.max(0, openMin - ov);
            });
          }
          let bookedMin = 0;
          let ptsCount = 0;
          dayPts.forEach(function(pe) {
            if (dayHeaders.length > 1 && pe.clinicDetected !== 'غير محدد' && pe.clinicDetected !== hd.clinic) return;
            bookedMin += pe.duration;
            ptsCount++;
          });
          if (!targetMap[hd.clinic]) {
            targetMap[hd.clinic] = { clinic: hd.clinic, daysCount: 0, patientsCount: 0, bookedMin: 0, openMin: 0 };
          }
          targetMap[hd.clinic].daysCount++;
          targetMap[hd.clinic].patientsCount += ptsCount;
          targetMap[hd.clinic].bookedMin += bookedMin;
          targetMap[hd.clinic].openMin += openMin;
        });
      });
    }

    // تمريرة 2: بناء جداول اليوم/بكرة/الأسبوع + أيام كل عيادة القادمة + رادار الـ 30 يوم
    allEvents.forEach(function(ev) {
      const title = ev.getTitle() || '';
      if (title.indexOf('مغلق -') === 0) return;

      const st = ev.getStartTime();
      const en = ev.getEndTime();
      const dateStr = Utilities.formatDate(st, APP_CONFIG.TZ, 'yyyy-MM-dd');
      if (dateStr < todayStr) return;

      const isClinicHeader = title.indexOf('عيادة ') === 0;

      if (isClinicHeader) {
        const mappedClinic = detectClinic_(title, ev.getDescription() || '', ev.getLocation() || '');
        const hrs = parseClinicHours_(title, ev.getDescription() || '');
        const dayObj = {
          dateStr: dateStr,
          dayLabel: formatArabicDayDate_(st),
          shortLabel: formatShortArabicDay_(st),
          daysFromNow: daysBetween_(todayStr, dateStr),
          clinic: mappedClinic,
          title: title,
          startMin: hrs.startMin,
          endMin: hrs.endMin,
          hoursLabel: hrs.label,
          bookedCount: bookedCountByDate[dateStr] || 0
        };
        if (mappedClinic !== 'غير محدد') {
          if (!clinicUpcomingDays[mappedClinic]) clinicUpcomingDays[mappedClinic] = [];
          if (clinicUpcomingDays[mappedClinic].length < 5) {
            clinicUpcomingDays[mappedClinic].push(dayObj);
          }
        }
        if (role === 'doctor' && dateStr <= radarEndStr) {
          upcomingClinicsRadar.push(dayObj);
        }
        if (dateStr <= scheduleEndStr) {
          const schedKey = dateStr + '|' + (mappedClinic !== 'غير محدد' ? mappedClinic : title);
          if (!scheduleByKey[schedKey]) {
            const cInfo = clinicsMap[mappedClinic] || {};
            const secWa = (cInfo.secretaryPhone && cInfo.secretaryPhone !== '—') ? normalizePhoneForWa_(cInfo.secretaryPhone) : '';
            const dayBlocksForOpen = blocksByDate[dateStr] || [];
            let effOpenMin = Math.max(30, hrs.endMin - hrs.startMin);
            dayBlocksForOpen.forEach(function(bl) {
              const ov = Math.max(0, Math.min(hrs.endMin, bl.endMin) - Math.max(hrs.startMin, bl.startMin));
              effOpenMin = Math.max(0, effOpenMin - ov);
            });
            scheduleByKey[schedKey] = {
              dateStr: dateStr,
              dayLabel: dayObj.dayLabel,
              shortLabel: dayObj.shortLabel,
              daysFromNow: dayObj.daysFromNow,
              clinic: mappedClinic !== 'غير محدد' ? mappedClinic : title,
              title: title,
              hoursLabel: hrs.label,
              startMin: hrs.startMin,
              endMin: hrs.endMin,
              rawOpenMin: Math.max(30, hrs.endMin - hrs.startMin),
              openMin: effOpenMin,
              area: cInfo.area || '',
              bookingUrl: cInfo.bookingUrl || '',
              mapsUrl: cInfo.mapsUrl || '',
              secretaryPhone: cInfo.secretaryPhone || '',
              secretaryWa: secWa,
              confirmed: [],
              pending: []
            };
          }
        }
      }

      if (dateStr <= weekEndStr) {
        const dur = Math.round((en - st) / 60000);
        const desc = ev.getDescription() || '';
        const mp = isClinicHeader ? null : matchPatientForCalEvent_(title, desc, detectClinic_(title, desc, ev.getLocation() || ''));
        const evObj = {
          eventId: ev.getId(),
          startMs: st.getTime(),
          title: title,
          time: formatTimeAr_(st),
          endTime: formatTimeAr_(en),
          dateStr: dateStr,
          dayLabel: formatArabicDayDate_(st),
          duration: dur,
          is30: dur >= 25,
          isClinicHeader: isClinicHeader,
          isCalBooking: desc.indexOf('cal.com/booking/') !== -1,
          location: ev.getLocation() || '',
          patientRow: mp ? mp.row : null,
          patientName: mp ? mp.name : '',
          patientPhone: mp ? mp.phone : '',
          riskLevel: mp ? mp.riskLevel : 'low',
          riskReason: mp ? mp.riskReason : ''
        };
        calendarDays.week.push(evObj);
        if (dateStr === todayStr) calendarDays.today.push(evObj);
        if (dateStr === tmrStr) calendarDays.tomorrow.push(evObj);
      }
    });
  }

  // تحويل خرائط الإشغال إلى قوائم مرتبة
  function finalizeOcc_(mapObj) {
    return Object.keys(mapObj).map(function(k) {
      const o = mapObj[k];
      o.pct = o.openMin > 0 ? Math.min(100, Math.round((o.bookedMin / o.openMin) * 100)) : 0;
      return o;
    }).sort(function(a, b) { return b.pct - a.pct; });
  }
  const occupancy = {
    upcoming30: finalizeOcc_(occUpcomingMap),
    past30: finalizeOcc_(occPastMap)
  };

  // إضافة أي يوم عيادة موجود في سجل المرضى خلال الـ 30 يوم القادمة حتى لو لم يكن له عنوان متكرر على الكالندر
  patients.forEach(function(p) {
    if (p.status !== 'نشط' || !p.clinic) return;
    [p.bookedDate, p.targetDate].forEach(function(dStr) {
      if (!dStr || dStr < todayStr || dStr > scheduleEndStr) return;
      const schedKey = dStr + '|' + p.clinic;
      if (scheduleByKey[schedKey]) return;
      const existingSameClinic = Object.keys(scheduleByKey).some(function(k) {
        const s = scheduleByKey[k];
        return s.clinic === p.clinic && Math.abs(daysBetween_(s.dateStr, dStr)) <= 2;
      });
      if (existingSameClinic) return;

      const dp = dStr.split('-');
      const dt = new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]));
      const cInfo = clinicsMap[p.clinic] || {};
      const secWa = (cInfo.secretaryPhone && cInfo.secretaryPhone !== '—') ? normalizePhoneForWa_(cInfo.secretaryPhone) : '';
      scheduleByKey[schedKey] = {
        dateStr: dStr,
        dayLabel: formatArabicDayDate_(dt),
        shortLabel: formatShortArabicDay_(dt),
        daysFromNow: daysBetween_(todayStr, dStr),
        clinic: p.clinic,
        title: 'عيادة ' + p.clinic.replace(' Dental Clinic', ''),
        hoursLabel: cInfo.area || '',
        startMin: 15 * 60,
        endMin: 18 * 60,
        rawOpenMin: 180,
        openMin: 180,
        area: cInfo.area || '',
        bookingUrl: cInfo.bookingUrl || '',
        mapsUrl: cInfo.mapsUrl || '',
        secretaryPhone: cInfo.secretaryPhone || '',
        secretaryWa: secWa,
        confirmed: [],
        pending: []
      };
    });
  });

  const scheduleKeys = Object.keys(scheduleByKey).sort(function(a, b) {
    return scheduleByKey[a].dateStr.localeCompare(scheduleByKey[b].dateStr);
  });
  scheduleKeys.forEach(function(k) {
    const dayEntry = scheduleByKey[k];
    dayEntry.hoursSource = 'gcal';
    dayEntry.calUnavailable = false;
    const calDay = resolveCalHoursForDate_(calAvailBundle, dayEntry.clinic, dayEntry.dateStr);
    if (calDay) {
      const dayBlocks = blocksByDate[dayEntry.dateStr] || [];
      dayEntry.hoursSource = calDay.source;
      dayEntry.calUnavailable = (calDay.source === 'cal_unavailable');
      dayEntry.rawOpenMin = calDay.rawOpenMin;
      dayEntry.openMin = calcEffectiveCalOpenMin_(calDay, dayBlocks);
      dayEntry.calHoursLabel = calDay.label;
      if (calDay.windows && calDay.windows.length > 0) {
        dayEntry.startMin = calDay.startMin;
        dayEntry.endMin = calDay.endMin;
        dayEntry.hoursLabel = calDay.label;
        dayEntry._openWindows = calDay.windows;
      }
    }
    if (!dayEntry._openWindows) {
      dayEntry._openWindows = [{ startMin: dayEntry.startMin, endMin: dayEntry.endMin }];
    }
    upcomingSchedule.push(dayEntry);
  });

  // ملء قائمة «✅ جاي أكيد» + تتبّع الحاجزين على الكالندر لحظياً + رادار الحجز المكرر
  const scheduleByClinic = {};
  const globallyConfirmedRows = {}; // لإخفاء المريض لحظياً من «لسه ما حجزش» بمجرد نزوله على الكالندر!

  upcomingSchedule.forEach(function(day) {
    if (!scheduleByClinic[day.clinic]) scheduleByClinic[day.clinic] = [];
    scheduleByClinic[day.clinic].push(day);

    const matchedRowsOnDay = {};
    const calList = patientEventsByDate[day.dateStr] || [];
    const sameDateCount = upcomingSchedule.filter(function(x) { return x.dateStr === day.dateStr; }).length;
    const dupTracker = {};

    calList.forEach(function(ev) {
      if (sameDateCount > 1 && ev.clinicDetected !== 'غير محدد' && ev.clinicDetected !== day.clinic) return;
      const mp = matchPatientForCalEvent_(ev.title, ev.desc, day.clinic);
      if (mp) {
        matchedRowsOnDay[mp.row] = true;
        globallyConfirmedRows[mp.row] = true;
      }
      const displayName = mp ? mp.name : extractGuestName_(ev.title, ev.desc);
      const pNorm = normalizePhoneForWa_(mp ? mp.phone : ev.rawPhone);
      const idKey = mp ? ('r:' + mp.row) : (pNorm.length >= 9 ? ('p:' + pNorm.slice(-9)) : ('n:' + normalizeName_(displayName)));

      const itemObj = {
        eventId: ev.eventId,
        startMs: ev.startMs,
        dateStr: day.dateStr,
        name: displayName,
        title: ev.title,
        time: ev.time,
        endTime: ev.endTime,
        duration: ev.duration,
        is30: ev.is30,
        source: ev.isCalBooking ? 'Cal.com' : 'كالندر',
        patientRow: mp ? mp.row : null,
        phone: mp ? mp.phone : ev.rawPhone,
        waPhone: pNorm,
        clinicalStep: (mp && mp.clinicalSteps && mp.clinicalSteps.length) ? mp.clinicalSteps[mp.clinicalSteps.length - 1] : '',
        riskLevel: mp ? mp.riskLevel : 'low',
        riskReason: mp ? mp.riskReason : '',
        unmatched: !mp,
        isDuplicate: false
      };

      if (!dupTracker[idKey]) dupTracker[idKey] = [];
      dupTracker[idKey].push(itemObj);
      day.confirmed.push(itemObj);
    });

    // تعليم أي مريض له أكثر من ميعاد في نفس اليوم كـ «⚠️ مكرر»
    Object.keys(dupTracker).forEach(function(k) {
      if (dupTracker[k].length > 1) {
        dupTracker[k].forEach(function(it) { it.isDuplicate = true; });
        duplicateBookings.push({
          dateStr: day.dateStr,
          dayLabel: day.dayLabel,
          clinic: day.clinic,
          name: dupTracker[k][0].name,
          count: dupTracker[k].length,
          times: dupTracker[k].map(function(it) { return it.time; }).join(' + ')
        });
      }
    });

    // إضافة المرضى المسجّل لهم ميعاد محجوز في الشيت لهذا اليوم ولم يظهروا على الكالندر
    patients.forEach(function(p) {
      if (p.status !== 'نشط' || p.clinic !== day.clinic || p.bookedDate !== day.dateStr) return;
      if (matchedRowsOnDay[p.row]) return;
      globallyConfirmedRows[p.row] = true;
      day.confirmed.push({
        eventId: '',
        startMs: 0,
        dateStr: day.dateStr,
        name: p.name,
        title: p.name,
        time: 'بالشيت',
        endTime: '',
        duration: p.visitType.indexOf('30') !== -1 ? 30 : 15,
        is30: p.visitType.indexOf('30') !== -1,
        source: 'الشيت',
        patientRow: p.row,
        phone: p.phone,
        waPhone: p.waPhone,
        clinicalStep: (p.clinicalSteps && p.clinicalSteps.length) ? p.clinicalSteps[p.clinicalSteps.length - 1] : '',
        riskLevel: p.riskLevel || 'low',
        riskReason: p.riskReason || '',
        unmatched: false,
        isDuplicate: false
      });
    });
  });

  // ملء قائمة «⏳ لسه ما حجزش» لكل يوم عيادة (مع استبعاد أي مريض ظهر بالفعل على الكالندر لحظياً!)
  patients.forEach(function(p) {
    if (p.status !== 'نشط') return;
    if ((p.bookedDate && p.bookedDate >= todayStr) || globallyConfirmedRows[p.row]) return;
    const clinicDays = scheduleByClinic[p.clinic];
    if (!clinicDays || !clinicDays.length) return;

    let assignedDay = null;
    if (!p.targetDate || p.targetDate <= clinicDays[0].dateStr) {
      assignedDay = clinicDays[0];
    } else {
      for (let i = 0; i < clinicDays.length; i++) {
        const diff = daysBetween_(p.targetDate, clinicDays[i].dateStr);
        if (diff >= -3 && diff <= 5) {
          assignedDay = clinicDays[i];
          break;
        }
      }
    }
    if (!assignedDay) return;

    const is30 = p.visitType.indexOf('30') !== -1;
    const isOverdue = Boolean(p.targetDate && p.targetDate < todayStr);
    const daysLate = isOverdue ? daysBetween_(p.targetDate, todayStr) : 0;

    let reminderUrl = '';
    if (p.waPhone) {
      let msg = '';
      if (p.clinic === 'Bendary Dental Clinic') {
        msg = buildApprovedBendaryMessage_(p.name, 'تذكير حجز', is30, assignedDay.dateStr || p.targetDate, todayStr, bendaryInfo, clinicScheduleDaysMap);
      } else {
        const datePhrase = (assignedDay && assignedDay.dayLabel)
          ? 'يوم ' + assignedDay.dayLabel
          : ((p.targetDate && p.targetDate > todayStr) ? 'يوم ' + formatArabicDayDate_(new Date(Number(p.targetDate.split('-')[0]), Number(p.targetDate.split('-')[1]) - 1, Number(p.targetDate.split('-')[2]))) : 'في أقرب ميعاد متاح');
        msg = is30
          ? 'أهلاً يا ' + p.name + ' 👋 ميعاد جلسة التقويم ' + datePhrase + ' في عيادة ' + p.clinic + '. تقدر تختار وتأكد ميعادك من صفحة العيادة: ' + (p.bookingUrl || '') + ' — وبرجاء اختيار «تركيب تقويم» الجلسة دي عند الحجز. (لو حجزت ميعادك بالفعل برجاء تجاهل الرسالة)'
          : 'أهلاً يا ' + p.name + ' 👋 ميعاد متابعة التقويم ' + datePhrase + ' في عيادة ' + p.clinic + '. تقدر تختار وتأكد ميعادك من صفحة العيادة: ' + (p.bookingUrl || '') + ' (لو حجزت ميعادك بالفعل برجاء تجاهل الرسالة)';
      }
      if (p.portalToken) {
        msg = appendVipCardLine_(msg, p.portalToken, Boolean(p.alignerPlan));
      }
      reminderUrl = 'https://wa.me/' + p.waPhone + '?text=' + encodeURIComponent(msg);
    }

    assignedDay.pending.push({
      row: p.row,
      name: p.name,
      phone: p.phone,
      waPhone: p.waPhone,
      visitType: p.visitType,
      is30: is30,
      targetDate: p.targetDate,
      isOverdue: isOverdue,
      daysLate: daysLate,
      notes: p.notes,
      waReminderUrl: reminderUrl
    });
  });

  upcomingSchedule.forEach(function(day) {
    day.confirmed.sort(function(a, b) {
      const ma = Number(a.startMs) || 9999999999999;
      const mb = Number(b.startMs) || 9999999999999;
      if (ma !== mb) return ma - mb;
      return String(a.name || '').localeCompare(String(b.name || ''));
    });
    day.pending.sort(function(a, b) {
      if (a.isOverdue !== b.isOverdue) return a.isOverdue ? -1 : 1;
      if (a.is30 !== b.is30) return a.is30 ? -1 : 1;
      return a.name.localeCompare(b.name);
    });
    let wConf = 0;
    let cGreen = 0;
    let cRed = 0;
    day.confirmed.forEach(function(item) {
      const dur = Number(item.duration) || (item.is30 ? 30 : 15);
      wConf += dur;
      if (item.is30 || dur >= 25) cRed++;
      else cGreen++;
    });
    let wPend = 0;
    let pGreen = 0;
    let pRed = 0;
    day.pending.forEach(function(pt) {
      wPend += pt.is30 ? 30 : 15;
      if (pt.is30) pRed++;
      else pGreen++;
    });
    day.workMinConfirmed = wConf;
    day.workMinPending = wPend;
    day.expectedWorkMin = wConf + wPend;
    day.confirmedGreenCount = cGreen;
    day.confirmedRedCount = cRed;
    day.pendingGreenCount = pGreen;
    day.pendingRedCount = pRed;
    day.expectedCasesCount = day.confirmed.length + day.pending.length;

    // V9.4: حساب الدقائق المتبقية الفعلية للحجز لكل يوم عيادة (رادار الامتلاء الفوري ≤ 30 د)
    const nowMinLive = v93_dtToCairoMin_(now);
    const busyForCap = [];
    (blocksByDate[day.dateStr] || []).forEach(function(bl) {
      busyForCap.push({ startMin: bl.startMin, endMin: bl.endMin });
    });
    day.confirmed.forEach(function(item) {
      if (!item.startMs) return;
      const sm = v93_dtToCairoMin_(new Date(item.startMs));
      const dur = Math.max(15, Number(item.duration) || (item.is30 ? 30 : 15));
      busyForCap.push({ startMin: sm, endMin: sm + dur });
    });
    const capWins = day.calUnavailable ? [] : (day._openWindows || [{ startMin: day.startMin, endMin: day.endMin }]);
    const capLive = v93_calcRemainingBookableSlots_(capWins, busyForCap, day.dateStr === todayStr ? nowMinLive : 0);
    day.freeMin = day.calUnavailable ? 0 : capLive.freeMin;
    day.freeSlotsLabels = capLive.freeSlots.slice(0, 4).map(formatMinArServer_);
    day.capMinStart = capLive.minStart;
    day.capMaxEnd = capLive.maxEnd;
    day.capStartHHMM = v93_minToHHMM_(capLive.minStart);
    day.capExtEndMin = Math.min(23 * 60 + 45, capLive.maxEnd + 60);
    day.capExtEndHHMM = v93_minToHHMM_(day.capExtEndMin);
    day.capExtEndAr = formatMinArServer_(day.capExtEndMin);
    day.capAlmostFull = Boolean(
      !day.calUnavailable &&
      capWins.length > 0 &&
      day.confirmed.length > 0 &&
      capLive.freeMin <= 30 &&
      !(day.dateStr === todayStr && nowMinLive >= capLive.maxEnd)
    );
    delete day._openWindows;
  });

  // بناء مخطط متوسط الساعات لكل عيادة (دورة 28 يوم)
  const cycleEnd28Str = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() + 27), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const defaultDaysPerCycle = {
    'Bendary Dental Clinic': 3,
    'Kerdasa Dental Clinic': 2,
    'سرور لطب الأسنان • SDC': 2,
    'Eterna Dental Clinic': 2,
    'Perla Dental Clinic': 2,
    'Dar Eldawaa': 1,
    'Dr. Smile': 1,
    'Paradise Dental Clinic': 1,
    'Alaa Eldin Dental Clinic': 1
  };
  const clinicCyclePlanner = clinics.map(function(c) {
    const cPts = patients.filter(function(p) { return p.status === 'نشط' && p.clinic === c.name; });
    let cnt15 = 0;
    let cnt30 = 0;
    cPts.forEach(function(p) {
      if (p.visitType.indexOf('30') !== -1) cnt30++;
      else cnt15++;
    });
    const cycleWorkMin = cnt15 * 15 + cnt30 * 30;

    // عدّ أيام العيادة خلال دورة 28 يوم من الكالندر
    let calDaysIn28 = 0;
    let typicalStartMin = 15 * 60;
    let typicalEndMin = 18 * 60;
    let typicalOpenMin = 180;
    let foundHeader = false;
    Object.keys(headersByDate).sort().forEach(function(dStr) {
      const hList = headersByDate[dStr] || [];
      hList.forEach(function(hd) {
        if (hd.clinic !== c.name) return;
        if (!foundHeader && dStr >= todayStr) {
          foundHeader = true;
          typicalStartMin = hd.startMin;
          typicalEndMin = hd.endMin;
          typicalOpenMin = Math.max(30, hd.endMin - hd.startMin);
        }
        if (dStr >= todayStr && dStr <= cycleEnd28Str) {
          calDaysIn28++;
        }
      });
    });

    const daysPerCycle = calDaysIn28 > 0 ? calDaysIn28 : (defaultDaysPerCycle[c.name] || 1);
    const avgCasesPerDay = Math.round((cPts.length / daysPerCycle) * 10) / 10;
    const avgWorkMinPerDay = Math.round(cycleWorkMin / daysPerCycle);

    // إذا كان Cal.com API مربوطاً، نحسب متوسط الساعات المفتوحة الفعلية في Cal.com خلال الـ 28 يوم القادمة
    let typicalSource = 'gcal';
    const calClinicDays = upcomingSchedule.filter(function(d) {
      return d.clinic === c.name && d.dateStr <= cycleEnd28Str && (d.hoursSource === 'cal_override' || d.hoursSource === 'cal_weekly') && d.openMin > 0;
    });
    if (calClinicDays.length > 0) {
      typicalSource = 'cal';
      typicalStartMin = calClinicDays[0].startMin;
      typicalEndMin = calClinicDays[0].endMin;
      const sumOpen = calClinicDays.reduce(function(acc, d) { return acc + d.openMin; }, 0);
      typicalOpenMin = Math.round(sumOpen / calClinicDays.length / 15) * 15;
    }

    return {
      clinic: c.name,
      area: c.area || '',
      activeCount: cPts.length,
      cnt15: cnt15,
      cnt30: cnt30,
      daysPerCycle: daysPerCycle,
      cycleWorkMin: cycleWorkMin,
      avgCasesPerDay: avgCasesPerDay,
      avgWorkMinPerDay: avgWorkMinPerDay,
      typicalStartMin: typicalStartMin,
      typicalEndMin: typicalEndMin,
      typicalOpenMin: typicalOpenMin,
      typicalSource: typicalSource
    };
  });

  // 6) قائمة الانتظار الذكية + الأماكن التي فضيت مؤخراً
  const waitlist = readActiveWaitlist_(ss);
  const freedSlots = getRecentFreedSlots_(todayStr);
  const waitlistMatches = [];
  freedSlots.forEach(function(fs) {
    const matching = waitlist.filter(function(w) { return w.clinic === fs.clinic; });
    if (matching.length > 0) {
      waitlistMatches.push({
        id: fs.id,
        clinic: fs.clinic,
        dateStr: fs.dateStr,
        timeStr: fs.timeStr || '',
        cancelledName: fs.cancelledName || '',
        candidates: matching
      });
    }
  });

  // 7) حالة التقرير المسائي التلقائي (9 م) — مخزنة في الكاش 6 ساعات لتسريع الفتح
  let eveningTriggerActive = false;
  if (role === 'doctor') {
    try {
      const trigCache = CacheService.getScriptCache();
      const cachedTrig = trigCache.get('EVENING_TRIG_V81');
      if (cachedTrig !== null) {
        eveningTriggerActive = (cachedTrig === '1');
      } else {
        eveningTriggerActive = ScriptApp.getProjectTriggers().some(function(tr) {
          return tr.getHandlerFunction() === 'sendEveningPrepEmail';
        });
        trigCache.put('EVENING_TRIG_V81', eveningTriggerActive ? '1' : '0', 21600);
      }
    } catch (e) {}
  }

  const appDataResult = {
    todayStr: todayStr,
    todayDisplay: todayDisplay,
    lastSyncText: lastSyncText,
    clinics: clinics,
    generalLinks: generalLinks,
    afterBondingUrl: afterBondingUrl,
    retainerUrl: retainerUrl,
    bendaryTasks: bendaryTasks,
    secretaryTasks: secretaryTasks,
    reviews: reviews,
    patients: patients,
    stats: stats,
    calendarDays: calendarDays,
    blockedSlots: blockedSlots,
    clinicUpcomingDays: clinicUpcomingDays,
    upcomingClinicsRadar: upcomingClinicsRadar,
    upcomingSchedule: upcomingSchedule,
    // V5 Data
    duplicateBookings: duplicateBookings,
    retainerRadar: retainerRadar,
    occupancy: occupancy,
    waitlist: waitlist,
    waitlistMatches: waitlistMatches,
    eveningTriggerActive: eveningTriggerActive,
    bookingGuardian: (role === 'doctor') ? v93_getBookingGuardianPayload_() : null,
    portalPaymentProofs: (role === 'doctor') ? v10_readPendingPaymentProofs_() : [],
    apologyLogs: (role === 'doctor') ? v103_readOpenApologyLogs_() : [],
    unclosedTodayCount: (role === 'doctor') ? v103_countUnclosedToday_(upcomingSchedule, patients, todayStr, now) : 0,
    backupTriggerActive: (role === 'doctor') ? v103_isBackupTriggerActive_() : false,
    // V6 Data
    emergencies: openEmergencies,
    inquiries: openInquiries,
    referrals: allReferrals,
    alignerCheckins: openAlignerCheckins,
    privateFeedbacks: openFeedbacks,
    careKitOrders: openCareKitOrders,
    preVisitCheckins: preVisitBundle.openList,
    finance: financeData ? {
      todaySummary: financeData.todaySummary,
      monthSummary: financeData.monthSummary,
      prevMonthSummary: financeData.prevMonthSummary,
      last30Summary: financeData.last30Summary,
      clinicShares: financeData.clinicShares,
      balancesList: financeData.balancesList,
      profitabilityCompass: buildProfitabilityCompass_(clinics, financeData, chairCurMonthMap, chairLast30Map)
    } : null,
    hasGeminiKey: Boolean(getGeminiApiKey_().length > 10),
    harmonyRatio: harmonyRatio,
    vipDesign: getVipDesignConfig_(ss, false),
    alignerLeads: isDoctorRole ? readAllAlignerLeads_(ss, todayStr) : [],
    waCloudConfig: (role === 'doctor') ? getWaCloudConfigPublic_() : null,
    retainerLabConfig: isDoctorRole ? readRetainerLabConfig_(ss) : null,
    retainerLab: isDoctorRole ? readRetainerLabBundle_(ss, clinicsMap, todayStr) : null,
    clinicCyclePlanner: clinicCyclePlanner,
    calApiStatus: {
      configured: Boolean(calAvailBundle && calAvailBundle.configured),
      connected: Boolean(calAvailBundle && calAvailBundle.connected),
      apiVersion: (calAvailBundle && calAvailBundle.apiVersion) || '',
      error: (calAvailBundle && calAvailBundle.error) || '',
      mappedCount: (calAvailBundle && calAvailBundle.mappedCount) || 0,
      totalClinics: clinics.length,
      mappedDetails: (calAvailBundle && calAvailBundle.mappedDetails) || []
    }
  };
  v95_buildThreeStageTasks_(appDataResult, bendaryInfo, todayStr, now);
  v88_enrichAppData_(ss, appDataResult, role, todayStr);
  setCachedAppData_(role, appDataResult);
  return appDataResult;
}

// =========================================================================
// V8.1: التحميل عند الطلب (Lazy Loading) للتحليلات الثقيلة (آخر 30 يوم + بوصلة الربحية + Cal.com API)
// =========================================================================
function getHeavyStatsData() {
  const cache = CacheService.getScriptCache();
  try {
    const cached = cache.get('HEAVY_STATS_V86');
    if (cached) return JSON.parse(cached);
  } catch (e) {}

  const ss = getSS_();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy-MM-dd');
  const past30Str = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() - 30), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const curMonthPrefixCal = todayStr.slice(0, 7);

  const clinics = readClinicsQuickForCal_(ss);
  const calAvailBundle = fetchCalAvailabilityBundle_(clinics, false, false);
  const financeData = buildFinanceSummary_(ss, clinics, todayStr);

  const occPastMap = {};
  const chairCurMonthMap = {};
  const chairLast30Map = {};
  const headersByDate = {};
  const blocksByDate = {};
  const patientEventsByDate = {};

  const cal = getClinicsCalendar_();
  if (cal) {
    const tMinus30 = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 30, 0, 0, 0);
    const tTodayEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59);
    const pastEvents = cal.getEvents(tMinus30, tTodayEnd);

    pastEvents.forEach(function(ev) {
      const title = ev.getTitle() || '';
      const st = ev.getStartTime();
      const en = ev.getEndTime();
      const dateStr = Utilities.formatDate(st, APP_CONFIG.TZ, 'yyyy-MM-dd');
      const sMin = st.getHours() * 60 + st.getMinutes();
      const eMin = en.getHours() * 60 + en.getMinutes();

      if (title.indexOf('مغلق -') === 0) {
        if (!blocksByDate[dateStr]) blocksByDate[dateStr] = [];
        blocksByDate[dateStr].push({ startMin: sMin, endMin: eMin });
        return;
      }
      if (title.indexOf('عيادة ') === 0) {
        const mappedClinic = detectClinic_(title, ev.getDescription() || '', ev.getLocation() || '');
        const hrs = parseClinicHours_(title, ev.getDescription() || '');
        if (!headersByDate[dateStr]) headersByDate[dateStr] = [];
        headersByDate[dateStr].push({
          clinic: mappedClinic !== 'غير محدد' ? mappedClinic : title,
          startMin: hrs.startMin,
          endMin: hrs.endMin
        });
        return;
      }
      const dur = Math.max(15, Math.round((en - st) / 60000));
      const desc = ev.getDescription() || '';
      const loc = ev.getLocation() || '';
      if (!patientEventsByDate[dateStr]) patientEventsByDate[dateStr] = [];
      patientEventsByDate[dateStr].push({
        clinicDetected: detectClinic_(title, desc, loc),
        duration: dur
      });
    });

    Object.keys(patientEventsByDate).forEach(function(dStr) {
      if (dStr > todayStr) return;
      const inLast30 = dStr >= past30Str && dStr <= todayStr;
      const inCurMonth = dStr.indexOf(curMonthPrefixCal) === 0 && dStr <= todayStr;
      if (!inLast30 && !inCurMonth) return;

      const dayHds = headersByDate[dStr] || [];
      const fallbackClinic = dayHds.length === 1 ? dayHds[0].clinic : '';
      const dayPts = patientEventsByDate[dStr] || [];
      const seenDayLast30 = {};
      const seenDayCur = {};

      dayPts.forEach(function(pe) {
        const cl = (pe.clinicDetected && pe.clinicDetected !== 'غير محدد') ? pe.clinicDetected : fallbackClinic;
        if (!cl || cl === 'غير محدد') return;
        if (inLast30) {
          if (!chairLast30Map[cl]) chairLast30Map[cl] = { bookedMin: 0, patientsCount: 0, daysCount: 0 };
          chairLast30Map[cl].bookedMin += pe.duration;
          chairLast30Map[cl].patientsCount++;
          if (!seenDayLast30[cl]) { seenDayLast30[cl] = true; chairLast30Map[cl].daysCount++; }
        }
        if (inCurMonth) {
          if (!chairCurMonthMap[cl]) chairCurMonthMap[cl] = { bookedMin: 0, patientsCount: 0, daysCount: 0 };
          chairCurMonthMap[cl].bookedMin += pe.duration;
          chairCurMonthMap[cl].patientsCount++;
          if (!seenDayCur[cl]) { seenDayCur[cl] = true; chairCurMonthMap[cl].daysCount++; }
        }
      });
    });

    Object.keys(headersByDate).forEach(function(dStr) {
      if (dStr < past30Str || dStr >= todayStr) return;
      const dayHeaders = headersByDate[dStr];
      const dayBlocks = blocksByDate[dStr] || [];
      const dayPts = patientEventsByDate[dStr] || [];

      dayHeaders.forEach(function(hd) {
        let openMin = Math.max(30, hd.endMin - hd.startMin);
        dayBlocks.forEach(function(bl) {
          const ov = Math.max(0, Math.min(hd.endMin, bl.endMin) - Math.max(hd.startMin, bl.startMin));
          openMin = Math.max(0, openMin - ov);
        });
        let bookedMin = 0;
        let ptsCount = 0;
        dayPts.forEach(function(pe) {
          if (dayHeaders.length > 1 && pe.clinicDetected !== 'غير محدد' && pe.clinicDetected !== hd.clinic) return;
          bookedMin += pe.duration;
          ptsCount++;
        });
        if (!occPastMap[hd.clinic]) {
          occPastMap[hd.clinic] = { clinic: hd.clinic, daysCount: 0, patientsCount: 0, bookedMin: 0, openMin: 0 };
        }
        occPastMap[hd.clinic].daysCount++;
        occPastMap[hd.clinic].patientsCount += ptsCount;
        occPastMap[hd.clinic].bookedMin += bookedMin;
        occPastMap[hd.clinic].openMin += openMin;
      });
    });
  }

  const past30Occ = Object.keys(occPastMap).map(function(k) {
    const o = occPastMap[k];
    o.pct = o.openMin > 0 ? Math.min(100, Math.round((o.bookedMin / o.openMin) * 100)) : 0;
    return o;
  }).sort(function(a, b) { return b.pct - a.pct; });

  const out = {
    ok: true,
    past30Occupancy: past30Occ,
    profitabilityCompass: buildProfitabilityCompass_(clinics, financeData, chairCurMonthMap, chairLast30Map),
    calApiStatus: {
      configured: Boolean(calAvailBundle && calAvailBundle.configured),
      connected: Boolean(calAvailBundle && calAvailBundle.connected),
      apiVersion: (calAvailBundle && calAvailBundle.apiVersion) || '',
      error: (calAvailBundle && calAvailBundle.error) || '',
      mappedCount: (calAvailBundle && calAvailBundle.mappedCount) || 0,
      totalClinics: clinics.length,
      mappedDetails: (calAvailBundle && calAvailBundle.mappedDetails) || []
    }
  };

  try {
    const s = JSON.stringify(out);
    if (s.length < 90000) cache.put('HEAVY_STATS_V86', s, 120);
  } catch (e) {}
  return out;
}

// =========================================================================
// V5: تبديل مدة الميعاد 15د ↔ 30د بضغطة واحدة (مع حماية التداخل)
// =========================================================================
function toggleEventDuration(payload) {
  return v88_toggleEventDuration_(payload);
}

// =========================================================================
// V5: إلغاء ميعاد محدد واحد فقط بالـ eventId (لا يمسح المواعيد المكررة الأخرى)
// =========================================================================
function cancelSpecificEvent(payload) {
  return v88_cancelSpecificEvent_(payload);
}

// =========================================================================
// V5: حفظ تاريخ بداية التقويم (لحساب الشهر الكام) + تعليم متابعة المثبّت
// =========================================================================
function saveTreatmentStartDate(payload) {
  const row = Number(payload.row);
  const startDate = String(payload.startDate || '').trim();
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sheet || row < 2) throw new Error('صف المريض غير صالح');

  const noteCell = sheet.getRange(row, 14);
  let oldNote = String(noteCell.getValue() || '').trim();
  oldNote = oldNote.replace(/\s*\|\s*\[بداية:\s*\d{4}-\d{2}-\d{2}\]/g, '').replace(/\[بداية:\s*\d{4}-\d{2}-\d{2}\]\s*\|?\s*/g, '').trim();

  if (startDate) {
    const tag = '[بداية: ' + startDate + ']';
    noteCell.setValue(oldNote ? tag + ' | ' + oldNote : tag);
  } else {
    noteCell.setValue(oldNote);
  }
  SpreadsheetApp.flush();
  return { ok: true };
}

function markRetainerChecked(payload) {
  const row = Number(payload.row);
  const label = String(payload.milestoneLabel || '3 شهور').trim();
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sheet || row < 2) throw new Error('صف المريض غير صالح');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const noteCell = sheet.getRange(row, 14);
  const oldNote = String(noteCell.getValue() || '').trim();
  const tag = '✅ متابعة مثبّت ' + label + ' (' + todayStr + ')';
  if (oldNote.indexOf('متابعة مثبّت ' + label) === -1) {
    noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
  }
  SpreadsheetApp.flush();
  return { ok: true };
}

// =========================================================================
// V5: قائمة الانتظار الذكية (Waitlist) + الأماكن التي فضيت
// =========================================================================
function getOrCreateWaitlistSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.WAITLIST_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.WAITLIST_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['ID', 'تاريخ الإضافة', 'اسم المريض', 'رقم الموبايل', 'العيادة', 'المدة المطلوبة', 'السبب / الأولوية', 'الحالة', 'صف المريض']);
    sh.getRange('A1:I1').setFontWeight('bold').setBackground('#006a61').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readActiveWaitlist_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.WAITLIST_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  const list = [];
  rows.forEach(function(r, idx) {
    const status = String(r[7] || '').trim();
    if (!r[2] || status !== 'في الانتظار') return;
    const phone = String(r[3] || '').replace(/^'/, '').trim();
    list.push({
      sheetRow: idx + 2,
      id: String(r[0] || '').trim(),
      addedDate: toDateStr_(r[1]),
      name: String(r[2] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      clinic: String(r[4] || '').trim(),
      visitType: String(r[5] || '🟢 متابعة (15 د)').trim(),
      reason: String(r[6] || '').trim(),
      status: status,
      patientRow: Number(r[8]) || null
    });
  });
  return list;
}

function addToWaitlist(payload) {
  const name = String(payload.name || '').trim();
  const clinic = String(payload.clinic || '').trim();
  if (!name || !clinic) throw new Error('الاسم والعيادة مطلوبان');

  const ss = getSS_();
  const sh = getOrCreateWaitlistSheet_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const id = 'WL_' + new Date().getTime();
  const phone = String(payload.phone || '').trim();
  const visitType = String(payload.visitType || '🟢 متابعة (15 د)').trim();
  const reason = String(payload.reason || 'مستعجل').trim();
  const patientRow = Number(payload.patientRow) || '';

  sh.appendRow([id, todayStr, name, phone ? "'" + phone : '', clinic, visitType, reason, 'في الانتظار', patientRow]);
  SpreadsheetApp.flush();
  return { ok: true, id: id };
}

function updateWaitlistStatus(id, newStatus) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.WAITLIST_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(id)) {
      sh.getRange(i + 2, 8).setValue(String(newStatus || 'تم الحجز'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function recordFreedSlot_(clinic, dateStr, cancelledName, timeStr) {
  try {
    const props = PropertiesService.getScriptProperties();
    let arr = [];
    try { arr = JSON.parse(props.getProperty('RECENT_FREED_SLOTS') || '[]'); } catch (e) { arr = []; }
    const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
    arr = arr.filter(function(x) { return x && x.dateStr >= todayStr; });
    arr.unshift({
      id: 'FS_' + new Date().getTime() + '_' + Math.floor(Math.random() * 999),
      clinic: clinic,
      dateStr: dateStr,
      timeStr: timeStr || '',
      cancelledName: cancelledName || ''
    });
    if (arr.length > 15) arr = arr.slice(0, 15);
    props.setProperty('RECENT_FREED_SLOTS', JSON.stringify(arr));
  } catch (e) {}
}

function getRecentFreedSlots_(todayStr) {
  try {
    const props = PropertiesService.getScriptProperties();
    const arr = JSON.parse(props.getProperty('RECENT_FREED_SLOTS') || '[]');
    return arr.filter(function(x) { return x && x.dateStr >= todayStr; });
  } catch (e) { return []; }
}

function dismissFreedSlot(slotId) {
  try {
    const props = PropertiesService.getScriptProperties();
    const arr = JSON.parse(props.getProperty('RECENT_FREED_SLOTS') || '[]');
    const kept = arr.filter(function(x) { return x && x.id !== String(slotId); });
    props.setProperty('RECENT_FREED_SLOTS', JSON.stringify(kept));
  } catch (e) {}
  return { ok: true };
}

// =========================================================================
// V5: التقرير المسائي التلقائي لليلة كل عيادة (9 مساءً) + تثبيت الـ Trigger
// =========================================================================
function sendEveningPrepEmail(manualTest) {
  const cal = getClinicsCalendar_();
  if (!cal) return { ok: false, message: 'لم يتم العثور على التقويم' };

  const now = new Date();
  const tmr = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);
  const tmrStart = new Date(tmr.getFullYear(), tmr.getMonth(), tmr.getDate(), 0, 0, 0);
  const tmrEnd = new Date(tmr.getFullYear(), tmr.getMonth(), tmr.getDate(), 23, 59, 59);
  const tmrDisplay = formatArabicDayDate_(tmr);

  const events = cal.getEvents(tmrStart, tmrEnd).filter(function(ev) {
    return (ev.getTitle() || '').indexOf('مغلق -') !== 0;
  });

  const headers = events.filter(function(ev) { return (ev.getTitle() || '').indexOf('عيادة ') === 0; });
  const pts = events.filter(function(ev) { return (ev.getTitle() || '').indexOf('عيادة ') !== 0; });

  // ليلة بدون عيادة ولا حجوزات: لا نرسل إيميل مزعج!
  if (!headers.length && !pts.length) {
    return { ok: true, sent: false, message: 'لا توجد عيادة أو حجوزات غداً (' + tmrDisplay + ') — لم يتم إرسال إيميل.' };
  }

  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const phoneMap = {};
  const nameMap = {};
  if (pSheet && pSheet.getLastRow() >= 2) {
    const rows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 14).getValues();
    rows.forEach(function(r) {
      const n = String(r[0] || '').trim();
      if (!n) return;
      const ph = normalizePhoneForWa_(r[1]);
      const notes = String(r[13] || '').trim();
      const steps = extractClinicalSteps_(notes);
      const lastStep = steps.length ? steps[steps.length - 1] : '';
      const obj = { name: n, lastStep: lastStep };
      if (ph.length >= 9) phoneMap[ph.slice(-9)] = obj;
      nameMap[normalizeName_(n)] = obj;
    });
  }

  const clinicTitle = headers.length ? headers.map(function(h) { return h.getTitle(); }).join(' + ') : 'عيادة الغد';
  const c30 = pts.filter(function(e) { return Math.round((e.getEndTime() - e.getStartTime()) / 60000) >= 25; }).length;
  const c15 = pts.length - c30;
  const totalMin = pts.reduce(function(acc, e) { return acc + Math.max(15, Math.round((e.getEndTime() - e.getStartTime()) / 60000)); }, 0);
  const hrsStr = Math.floor(totalMin / 60) + ' ساعة' + (totalMin % 60 ? ' و ' + (totalMin % 60) + ' دقيقة' : '');

  const lines = pts.length ? pts.map(function(ev, i) {
    const dur = Math.max(15, Math.round((ev.getEndTime() - ev.getStartTime()) / 60000));
    const dot = dur >= 25 ? '🔴' : '🟢';
    const desc = ev.getDescription() || '';
    const pm = desc.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
    const pn = pm ? normalizePhoneForWa_(pm[1]) : '';
    const guest = extractGuestName_(ev.getTitle() || '', desc);
    const matched = (pn.length >= 9 && phoneMap[pn.slice(-9)]) || nameMap[normalizeName_(guest)] || null;
    const stepNote = (matched && matched.lastStep) ? ' — 📝 ' + matched.lastStep : '';
    return (i + 1) + '- ' + dot + ' ' + formatTimeAr_(ev.getStartTime()) + ' (' + dur + ' د) | ' + (matched ? matched.name : guest) + stepNote;
  }).join('\n') : '• لا توجد حجوزات مسجلة حتى الآن.';

  const body =
    'مساء الخير د. محمود 👋\n' +
    'تحضير عيادة بكرة: ' + clinicTitle + '\n' +
    '📅 ' + tmrDisplay + '\n\n' +
    '📊 الإجمالي: ' + pts.length + ' حالة (🟢 ' + c15 + ' متابعة | 🔴 ' + c30 + ' نص ساعة)\n' +
    '⏱️ إجمالي وقت الكرسي: ' + hrsStr + '\n\n' +
    '📋 جدول الحالات والملاحظات:\n' + lines + '\n\n' +
    'بالتوفيق في عيادة بكرة 🦷';

  MailApp.sendEmail({
    to: APP_CONFIG.DOCTOR_EMAIL,
    subject: '🌙 تحضير عيادة بكرة: ' + clinicTitle + ' (' + pts.length + ' حالة)',
    body: body
  });

  return { ok: true, sent: true, message: 'تم إرسال تقرير تحضير عيادة بكرة (' + pts.length + ' حالة) إلى بريدك!' };
}

function setupEveningPrepTrigger() {
  const existing = ScriptApp.getProjectTriggers().filter(function(tr) {
    return tr.getHandlerFunction() === 'sendEveningPrepEmail';
  });
  if (existing.length > 0) {
    return { ok: true, alreadyActive: true, message: 'التقرير المسائي التلقائي (9 مساءً) مفعّل بالفعل 👍' };
  }
  ScriptApp.newTrigger('sendEveningPrepEmail')
    .timeBased()
    .everyDays(1)
    .atHour(21)
    .create();
  try { CacheService.getScriptCache().put('EVENING_TRIG_V81', '1', 21600); } catch (e) {}
  return { ok: true, alreadyActive: false, message: '✅ تم تفعيل التقرير المسائي التلقائي (الساعة 9 مساءً ليلة كل عيادة فقط)!' };
}

// =========================================================================
// الحجز الذكي: فحص الخانات المتاحة والمشغولة ليوم محدد (Visual Slot Picker)
// =========================================================================
function getDaySlots(dateStr, clinicName) {
  if (!dateStr) throw new Error('التاريخ مطلوب');
  const bounds = v88_cairoDayBounds_(dateStr);
  const dayStart = bounds.start;
  const dayEnd = bounds.end;
  const d = dateStr.split('-');

  const cal = getClinicsCalendar_();
  const events = cal ? cal.getEvents(dayStart, dayEnd) : [];

  let scheduledClinic = '';
  let headerTitle = '';
  let workStartMin = 15 * 60;
  let workEndMin = 21 * 60;
  let hoursLabel = '3:00 م - 9:00 م';

  const busyIntervals = [];
  const bookedList = [];

  events.forEach(function(ev) {
    const title = ev.getTitle() || '';
    const st = ev.getStartTime();
    const en = ev.getEndTime();
    const sMin = st.getHours() * 60 + st.getMinutes();
    const eMin = en.getHours() * 60 + en.getMinutes();

    if (title.indexOf('عيادة ') === 0) {
      headerTitle = title;
      scheduledClinic = detectClinic_(title, ev.getDescription() || '', ev.getLocation() || '');
      const hrs = parseClinicHours_(title, ev.getDescription() || '');
      workStartMin = hrs.startMin;
      workEndMin = hrs.endMin;
      hoursLabel = hrs.label;
      return;
    }

    const isBlock = title.indexOf('مغلق -') === 0;
    busyIntervals.push({
      startMin: sMin,
      endMin: eMin,
      title: title,
      isBlock: isBlock,
      time: formatTimeAr_(st),
      endTime: formatTimeAr_(en)
    });
    if (!isBlock) {
      bookedList.push({
        title: title,
        time: formatTimeAr_(st),
        endTime: formatTimeAr_(en),
        duration: Math.max(15, eMin - sMin)
      });
    }
  });

  // توسيع شبكة الخانات تلقائياً لو كان فيه حجوزات Cal.com خارج الساعات المسجلة بالعنوان
  busyIntervals.forEach(function(iv) {
    if (!iv.isBlock) {
      if (iv.startMin < workStartMin) workStartMin = iv.startMin;
      if (iv.endMin > workEndMin) workEndMin = iv.endMin;
    }
  });

  const slots = [];
  for (let m = workStartMin; m < workEndMin; m += 15) {
    const hh = ('0' + Math.floor(m / 60)).slice(-2);
    const mm = ('0' + (m % 60)).slice(-2);
    const value = hh + ':' + mm;
    const dt = new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), Math.floor(m / 60), m % 60, 0);

    let status = 'free';
    let conflictTitle = '';
    for (let j = 0; j < busyIntervals.length; j++) {
      const iv = busyIntervals[j];
      if (m < iv.endMin && (m + 15) > iv.startMin) {
        status = iv.isBlock ? 'blocked' : 'busy';
        conflictTitle = iv.title;
        break;
      }
    }

    slots.push({
      min: m,
      value: value,
      label: formatTimeAr_(dt),
      status: status,
      conflictTitle: conflictTitle
    });
  }

  const wrongClinicDay = Boolean(
    clinicName &&
    scheduledClinic &&
    scheduledClinic !== 'غير محدد' &&
    scheduledClinic !== clinicName
  );
  const noClinicScheduled = Boolean(clinicName && !headerTitle);

  return {
    dateStr: dateStr,
    dayLabel: formatArabicDayDate_(dayStart),
    headerTitle: headerTitle,
    scheduledClinic: scheduledClinic,
    hoursLabel: hoursLabel,
    workStartMin: workStartMin,
    workEndMin: workEndMin,
    wrongClinicDay: wrongClinicDay,
    noClinicScheduled: noClinicScheduled,
    slots: slots,
    busyIntervals: busyIntervals,
    bookedList: bookedList
  };
}

// =========================================================================
// حجز مباشر أو نقل ميعاد ذكي (مع حماية التداخل الاختيارية + مسح القديم تلقائياً)
// =========================================================================
function bookPatientDirect(payload) {
  return v88_bookPatientDirect_(payload);
}

// =========================================================================
// معالج إنهاء الجلسة على الكرسي (Chairside Post-Visit Wizard)
// =========================================================================
function completeChairsideVisit(payload) {
  return v88_completeChairsideVisit_(payload);
}

// =========================================================================
// تقفيل يوم العيادة دفعة واحدة (End-of-Day Closer & No-Show Guard)
// =========================================================================
function closeClinicDayBatch(payload) {
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sheet) throw new Error('تبويب سجل المرضى غير موجود');

  const dateStr = String(payload.dateStr || '').trim();
  const items = payload.items || [];
  let attendedCount = 0;
  let noShowCount = 0;

  items.forEach(function(item) {
    const row = Number(item.row);
    if (!row || row < 2) return;
    const rowVals = sheet.getRange(row, 1, 1, 16).getValues()[0];
    const lastVisitStr = toDateStr_(rowVals[5]);
    const bookedStr = toDateStr_(rowVals[6]);

    if (item.attended) {
      const diffDays = lastVisitStr ? daysBetween_(lastVisitStr, dateStr) : 999;
      if (diffDays >= APP_CONFIG.MIN_CYCLE_DAYS_FOR_ROLLOVER) {
        const cycleDelay = lastVisitStr ? Math.max(0, diffDays - APP_CONFIG.CYCLE_DAYS) : 0;
        if (cycleDelay > 0) {
          sheet.getRange(row, 15).setValue((Number(rowVals[14]) || 0) + cycleDelay);
          sheet.getRange(row, 16).setValue((Number(rowVals[15]) || 0) + 1);
        }
        sheet.getRange(row, 6).setValue(dateStr);
      }
      if (bookedStr === dateStr) sheet.getRange(row, 7).setValue('');
      attendedCount++;
    } else {
      if (bookedStr === dateStr) sheet.getRange(row, 7).setValue('');
      const noteCell = sheet.getRange(row, 14);
      const oldNote = String(noteCell.getValue() || '').trim();
      const tag = 'لم يحضر (No-Show ' + dateStr + ')';
      if (oldNote.indexOf(tag) === -1) {
        noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
      }
      noShowCount++;
    }
  });

  SpreadsheetApp.flush();
  return { ok: true, attendedCount: attendedCount, noShowCount: noShowCount };
}

// =========================================================================
// مزامنة فورية ذكية مع Cal.com والكالندر (تشمل كشف الإلغاءات وتنبيه قائمة الانتظار)
// =========================================================================
function runCalSyncNow() {
  return v88_runCalSyncNow_();
}

// =========================================================================
// عمليات الكتابة والتعديل والربط الثنائي مع الكالندر
// =========================================================================
function toggleBendaryTask(sheetRow, isDone) {
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.ESRAA_SHEET);
  if (!sheet) throw new Error('تبويب مهام إسراء غير موجود');
  sheet.getRange(Number(sheetRow), 6).setValue(Boolean(isDone));
  SpreadsheetApp.flush();
  return { ok: true };
}

function markSecretarySent(clinicName) {
  const ss = getSS_();
  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  if (!clinicsSheet) throw new Error('تبويب العيادات والروابط غير موجود');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const lastRow = Math.max(clinicsSheet.getLastRow(), 2);
  const names = clinicsSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const target = String(clinicName || '').trim().toLowerCase();

  for (let i = 0; i < names.length; i++) {
    if (String(names[i][0] || '').trim().toLowerCase() === target) {
      clinicsSheet.getRange(i + 2, 9).setValue(todayStr);
      SpreadsheetApp.flush();
      return { ok: true, date: todayStr };
    }
  }
  throw new Error('لم يتم العثور على العيادة: ' + clinicName);
}

function updatePatientRecord(payload) {
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const row = Number(payload.row);
  if (!sheet || row < 2) throw new Error('صف المريض غير صالح');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  let calDeleted = 0;

  if (payload.visitType) sheet.getRange(row, 4).setValue(payload.visitType);
  if (payload.status) sheet.getRange(row, 8).setValue(payload.status);
  if (payload.phone !== undefined) {
    sheet.getRange(row, 2).setNumberFormat('@').setValue(String(payload.phone || '').trim());
  }
  if (payload.lastVisit !== undefined && payload.lastVisit !== '') {
    sheet.getRange(row, 6).setValue(String(payload.lastVisit).trim());
  }

  if (payload.action === 'visited_today') {
    sheet.getRange(row, 6).setValue(todayStr);
    sheet.getRange(row, 7).setValue('');
  } else if (payload.action === 'cancel_booked') {
    const rowVals = sheet.getRange(row, 1, 1, 7).getValues()[0];
    const patientName = String(rowVals[0] || '').trim();
    const patientPhone = String(rowVals[1] || '').trim();
    const patientClinic = String(rowVals[2] || '').trim();
    const oldBookedDate = toDateStr_(rowVals[6]) || String(payload.cancelDateFallback || '');

    sheet.getRange(row, 7).setValue('');

    if (oldBookedDate) {
      calDeleted = deletePatientEventsOnDate_(patientName, patientPhone, oldBookedDate);
      recordFreedSlot_(patientClinic, oldBookedDate, patientName, '');
    }

    try {
      const props = PropertiesService.getScriptProperties();
      const tracked = JSON.parse(props.getProperty('CAL_TRACKED_BOOKINGS') || '{}');
      delete tracked[String(row)];
      props.setProperty('CAL_TRACKED_BOOKINGS', JSON.stringify(tracked));
    } catch (e) {}

    if (oldBookedDate) {
      const noteCell = sheet.getRange(row, 14);
      const oldNote = String(noteCell.getValue() || '').trim();
      const tag = 'تم إلغاء ميعاد ' + oldBookedDate;
      if (oldNote.indexOf(tag) === -1) {
        noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
      }
    }
  } else if (payload.bookedDate !== undefined) {
    sheet.getRange(row, 7).setValue(String(payload.bookedDate || '').trim());
  }

  if (payload.noteAppend) {
    const noteCell = sheet.getRange(row, 14);
    const oldNote = String(noteCell.getValue() || '').trim();
    noteCell.setValue(oldNote ? oldNote + ' | ' + payload.noteAppend : payload.noteAppend);
  }

  SpreadsheetApp.flush();
  return { ok: true, calDeleted: calDeleted };
}

function createTimeBlock(payload) {
  const dateStr = String(payload.date || '').trim();
  const startStr = String(payload.startTime || '').trim();
  const endStr = String(payload.endTime || '').trim();
  const label = String(payload.label || 'وقت مغلق').trim();
  if (!dateStr || !startStr || !endStr) throw new Error('يرجى تحديد التاريخ ووقت البداية والنهاية');

  const startDt = v88_parseCairoDateTime_(dateStr, startStr);
  const endDt = v88_parseCairoDateTime_(dateStr, endStr);
  if (endDt <= startDt) throw new Error('وقت النهاية يجب أن يكون بعد وقت البداية');

  const cal = getClinicsCalendar_();
  const title = label.indexOf('مغلق -') === 0 ? label : 'مغلق - ' + label;
  const ev = cal.createEvent(title, startDt, endDt, {
    description: 'بلوك إغلاق فوري من تطبيق د. محمود عزمي — لإيقاف الحجز على Cal.com خلال هذه الفترة.'
  });
  ev.setColor(APP_CONFIG.COLOR_BLOCK_GRAY);
  return { ok: true };
}

function deleteSingleCalendarEvent(eventId, startMs, dateStr) {
  return v88_deleteSingleCalendarEvent_(eventId, startMs, dateStr);
}

function sendMorningReportNow() {
  const ss = getSS_();
  const reportSheet = ss.getSheetByName(APP_CONFIG.MORNING_REPORT_SHEET);
  const patientsSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const now = new Date();
  const todayDisplay = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy/MM/dd');
  const todayStart = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
  const todayEnd = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59);

  let summaryLines = '';
  if (reportSheet) {
    const kpis = reportSheet.getRange('A5:F6').getValues();
    summaryLines = kpis[0].map(function(h, i) { return '• ' + String(h).trim() + ': ' + kpis[1][i]; }).join('\n');
  }

  let todayEventsText = '• لا توجد مواعيد مسجلة اليوم على التقويم.';
  const cal = getClinicsCalendar_();
  if (cal) {
    const evs = cal.getEvents(todayStart, todayEnd).filter(function(ev) {
      return (ev.getTitle() || '').indexOf('مغلق -') !== 0;
    });
    if (evs.length) {
      todayEventsText = evs.map(function(ev) {
        const dur = Math.round((ev.getEndTime() - ev.getStartTime()) / 60000);
        const dot = dur >= 25 ? '🔴' : '🟢';
        return dot + ' ' + formatTimeAr_(ev.getStartTime()) + ' — ' + ev.getTitle();
      }).join('\n');
    }
  }

  const lastRow = Math.max(patientsSheet.getLastRow(), 2);
  const rows = patientsSheet.getRange(2, 1, lastRow - 1, 18).getValues();
  const delayed = rows
    .filter(function(r) { return r[0] && String(r[7]).trim() === 'نشط' && Number(r[16]) >= 14; })
    .sort(function(a, b) { return Number(b[16]) - Number(a[16]); })
    .slice(0, 10);

  const delaySection = delayed.length
    ? delayed.map(function(r, i) { return (i + 1) + '- ' + r[0] + ' (' + r[2] + ') — ' + r[17]; }).join('\n')
    : '• لا يوجد مرضى متأخرون أكثر من أسبوعين تراكمياً 👍';

  const body =
    'صباح الخير د. محمود 👋\n' +
    'تقرير متابعات تقويم الأسنان (' + todayDisplay + ')\n\n' +
    (summaryLines ? '📊 ملخص اليوم:\n' + summaryLines + '\n\n' : '') +
    '📅 جدول اليوم على Clinics System:\n' + todayEventsText + '\n\n' +
    '⏱️ أعلى حالات التأخير التراكمي (+14 يوم):\n' + delaySection + '\n\n' +
    '🔗 فتح الشيت:\n' + ss.getUrl();

  MailApp.sendEmail({
    to: APP_CONFIG.DOCTOR_EMAIL,
    subject: '🦷 تقرير عيادات التقويم (' + todayDisplay + ')',
    body: body
  });
  return { ok: true };
}

function addNewPatient(payload) {
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sheet) throw new Error('تبويب سجل المرضى غير موجود');

  const name = String(payload.name || '').trim();
  const clinic = String(payload.clinic || '').trim();
  if (!name || !clinic) throw new Error('الاسم والعيادة مطلوبان');

  const maxRows = Math.max(sheet.getLastRow(), 300);
  const names = sheet.getRange(2, 1, maxRows - 1, 1).getValues();
  let newRow = 2;
  for (let i = 0; i < names.length; i++) {
    if (String(names[i][0] || '').trim() !== '') newRow = i + 3;
  }

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const visitType = payload.visitType || '🟢 متابعة (15 د)';
  const lastVisit = payload.lastVisit !== undefined ? payload.lastVisit : todayStr;
  const bookedDate = payload.bookedDate || '';
  const phone = String(payload.phone || '').trim();
  const email = String(payload.email || '').trim();
  const startDate = String(payload.startDate || '').trim();
  let notes = String(payload.notes || '').trim();
  if (startDate) {
    notes = '[بداية: ' + startDate + ']' + (notes ? ' | ' + notes : '');
  }

  sheet.getRange(newRow, 1).setValue(name);
  sheet.getRange(newRow, 2).setNumberFormat('@').setValue(phone);
  sheet.getRange(newRow, 3).setValue(clinic);
  sheet.getRange(newRow, 4).setValue(visitType);
  sheet.getRange(newRow, 5).setValue(email);
  sheet.getRange(newRow, 6).setValue(lastVisit);
  sheet.getRange(newRow, 7).setValue(bookedDate);
  sheet.getRange(newRow, 8).setValue('نشط');
  sheet.getRange(newRow, 14).setValue(notes);
  sheet.getRange(newRow, 15).setValue(0);
  sheet.getRange(newRow, 16).setValue(0);

  if (newRow > 2) {
    if (!sheet.getRange(newRow, 9).getFormula()) {
      sheet.getRange(newRow - 1, 9, 1, 5).copyTo(sheet.getRange(newRow, 9, 1, 5));
    }
    if (!sheet.getRange(newRow, 17).getFormula()) {
      sheet.getRange(newRow - 1, 17, 1, 2).copyTo(sheet.getRange(newRow, 17, 1, 2));
    }
  }

  SpreadsheetApp.flush();
  return { ok: true, row: newRow };
}

function resolveReviewBooking(payload) {
  const ss = getSS_();
  const reviewSheet = ss.getSheetByName(APP_CONFIG.REVIEW_SHEET);
  const revRow = Number(payload.reviewRow);
  if (!reviewSheet || revRow < 4) throw new Error('صف المراجعة غير صالح');

  if (payload.mode === 'add_new') {
    addNewPatient({
      name: payload.name,
      phone: payload.phone,
      clinic: payload.clinic,
      visitType: payload.visitType,
      email: payload.email,
      lastVisit: '',
      bookedDate: payload.date,
      notes: 'مريض جديد من Cal.com (' + (payload.time || '') + ')'
    });
    reviewSheet.getRange(revRow, 8).setValue('تمت الإضافة');
  } else if (payload.mode === 'link_existing') {
    updatePatientRecord({
      row: payload.existingRow,
      phone: payload.phone || undefined,
      bookedDate: payload.date,
      noteAppend: 'تم الربط من المراجعة (' + (payload.time || '') + ')'
    });
    reviewSheet.getRange(revRow, 8).setValue('تمت الإضافة');
  } else if (payload.mode === 'ignore') {
    reviewSheet.getRange(revRow, 8).setValue('تم التجاهل');
  }

  SpreadsheetApp.flush();
  return { ok: true };
}

// =========================================================================
// دوال مساعدة
// =========================================================================
function extractClinicalSteps_(rawNotes) {
  if (!rawNotes) return [];
  const parts = String(rawNotes).split('|').map(function(s) { return s.trim(); }).filter(Boolean);
  const noisePrefixes = [
    'محجوز Cal.com',
    'الاسم القديم:',
    'منتظر حجز',
    'منتظر الحجز',
    'تم الربط',
    'تم إلغاء',
    'حجز مباشر',
    'نقل ميعاد',
    'أُلغي من Cal.com',
    'إلغاء مكرر تلقائياً',
    'تأخير ',
    'مريض جديد من Cal.com',
    '[بداية:',
    '[تجميد',
    '▶️ انتهى التجميد',
    '[اعتذار عن:',
    '✅ متابعة مثبّت'
  ];
  const steps = parts.filter(function(p) {
    return !noisePrefixes.some(function(pref) { return p.indexOf(pref) === 0; });
  });
  return steps.slice(-4);
}

function parseClinicHours_(title, desc) {
  const text = (title || '') + ' ' + (desc || '');
  const m = text.match(/(\d{1,2}):(\d{2})\s*([مص])\s*[-–]\s*(\d{1,2}):(\d{2})\s*([مص])/);
  if (!m) {
    return { startMin: 15 * 60, endMin: 21 * 60, label: '3:00 م - 9:00 م' };
  }
  const sH = to24Hour_(Number(m[1]), m[3]);
  const sM = Number(m[2]);
  const eH = to24Hour_(Number(m[4]), m[6]);
  const eM = Number(m[5]);
  return {
    startMin: sH * 60 + sM,
    endMin: eH * 60 + eM,
    label: m[1] + ':' + m[2] + ' ' + m[3] + ' - ' + m[4] + ':' + m[5] + ' ' + m[6]
  };
}

function to24Hour_(h, period) {
  if (period === 'م') return h === 12 ? 12 : h + 12;
  return h === 12 ? 0 : h;
}

function deletePatientEventsOnDate_(patientName, patientPhone, dateStr) {
  const d = String(dateStr || '').split('-');
  if (d.length !== 3) return 0;
  const bounds = v88_cairoDayBounds_(dateStr);
  const dayStart = bounds.start;
  const dayEnd = bounds.end;

  const cleanName = normalizeName_(patientName);
  const normPhone = normalizePhoneForWa_(patientPhone);
  const shortPhone = normPhone.length >= 9 ? normPhone.slice(-9) : '';

  const cals = [];
  const named = CalendarApp.getCalendarsByName(APP_CONFIG.CALENDAR_NAME);
  if (named.length) cals.push(named[0]);
  const defCal = CalendarApp.getDefaultCalendar();
  if (defCal && (!named.length || defCal.getId() !== named[0].getId())) cals.push(defCal);

  let deleted = 0;
  cals.forEach(function(cal) {
    const events = cal.getEvents(dayStart, dayEnd);
    events.forEach(function(ev) {
      const title = ev.getTitle() || '';
      if (title.indexOf('عيادة ') === 0 || title.indexOf('مغلق -') === 0) return;
      const desc = ev.getDescription() || '';
      const hayNorm = normalizeName_(title + ' ' + desc);
      const digitsHay = (title + ' ' + desc).replace(/[^\d]/g, '');

      const matchesPhone = shortPhone && digitsHay.indexOf(shortPhone) !== -1;
      let matchesName = false;
      if (cleanName && cleanName.length >= 3) {
        if (cleanName.length <= 4 && cleanName.indexOf(' ') === -1) {
          const tokens = hayNorm.split(/[\s|\-_،,:()]+/);
          matchesName = tokens.indexOf(cleanName) !== -1;
        } else {
          matchesName = hayNorm.indexOf(cleanName) !== -1;
        }
      }

      if (matchesPhone || matchesName) {
        const uidHere = v88_extractCalBookingUid_(desc);
        if (uidHere && getCalApiKey_()) {
          v88_cancelCalBookingByUid_(uidHere, 'تم تعديل أو إلغاء الميعاد من تطبيق د. محمود عزمي');
        }
        try { ev.deleteEvent(); } catch (e) {}
        deleted++;
      }
    });
  });
  return deleted;
}

function buildApprovedBendaryMessage_(name, taskType, is30, targetDateStr, todayStr, bendaryInfo, clinicScheduleDaysMap) {
  const isConfirm = taskType.indexOf('تأكيد') !== -1;
  if (isConfirm) {
    return 'أهلاً يا ' + name + ' 👋 بنأكد على حضرتك ميعاد متابعة التقويم غداً في عيادة Bendary Dental Clinic. لوكيشن العيادة: ' +
      bendaryInfo.mapsUrl + ' — في انتظارك!';
  }

  let datePhrase = 'في أقرب ميعاد متاح';
  if (targetDateStr && targetDateStr > todayStr) {
    const parts = targetDateStr.split('-');
    const dt = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
    datePhrase = 'يوم ' + formatArabicDayDate_(dt);
  } else if (clinicScheduleDaysMap) {
    const nextBendary = v93_findNextClinicDateLabel_('Bendary Dental Clinic', todayStr, clinicScheduleDaysMap);
    if (nextBendary) datePhrase = nextBendary;
  }

  if (is30) {
    return 'أهلاً يا ' + name + ' 👋 ميعاد جلسة التقويم ' + datePhrase +
      ' في عيادة Bendary Dental Clinic. تقدر تختار وتأكد ميعادك من صفحة العيادة: ' +
      bendaryInfo.bookingUrl + ' — وبرجاء اختيار «تركيب تقويم» الجلسة دي عند الحجز. (لو حجزت ميعادك بالفعل برجاء تجاهل الرسالة)';
  }
  return 'أهلاً يا ' + name + ' 👋 ميعاد متابعة التقويم ' + datePhrase +
    ' في عيادة Bendary Dental Clinic. تقدر تختار وتأكد ميعادك من صفحة العيادة: ' +
    bendaryInfo.bookingUrl + ' (لو حجزت ميعادك بالفعل برجاء تجاهل الرسالة)';
}

function getNewSiteBaseUrl_() {
  return String(APP_CONFIG.NEW_SITE_BASE_URL || 'https://drmahmoudazmy.github.io/site.html').trim().replace(/\/+$/, '');
}

function rewriteLegacySiteUrlsInText_(text) {
  const s = String(text || '');
  if (!s || s.indexOf('sites.google.com/view/drmahmoudazmy') === -1) return s;
  const base = getNewSiteBaseUrl_();
  return s.replace(/https?:\/\/sites\.google\.com\/view\/drmahmoudazmy(?:\/([a-zA-Z0-9_-]+))?\/?(?![a-zA-Z0-9_?&=/-])/gi, function(_, seg) {
    const slug = String(seg || '').toLowerCase().trim();
    if (!slug || slug === 'home') return base;
    if (slug === 'after-bonding' || slug === 'afterbonding') return base + '?g=after-bonding';
    if (slug === 'retainer' || slug === 'retainers') return base + '?g=retainer';
    const validClinics = {
      bendary: true, sdc: true, perla: true, eldawaa: true,
      eterna: true, smile: true, alaa: true, paradise: true, kerdasa: true
    };
    if (validClinics[slug]) return base + '?c=' + slug;
    return base;
  });
}

function normalizeToNewSiteUrl_(rawUrl, clinicName) {
  const rewritten = rewriteLegacySiteUrlsInText_(String(rawUrl || '').trim());
  if (rewritten) return rewritten;
  const base = getNewSiteBaseUrl_();
  if (clinicName) {
    const sl = clinicNameToSlug_(clinicName);
    if (sl) return base + '?c=' + sl;
  }
  return base;
}

function migrateSheetLinksToNewSite() {
  const ss = getSS_();
  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  if (!clinicsSheet) throw new Error('تبويب العيادات والروابط غير موجود');

  const lastRow = Math.max(clinicsSheet.getLastRow(), 2);
  const lastCol = Math.min(Math.max(clinicsSheet.getLastColumn(), 9), 12);
  const range = clinicsSheet.getRange(2, 1, lastRow - 1, lastCol);
  const values = range.getValues();
  const formulas = range.getFormulas();
  let updatedCount = 0;

  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      if (formulas[r][c]) continue;
      const cellVal = String(values[r][c] || '');
      if (cellVal.indexOf('sites.google.com/view/drmahmoudazmy') !== -1) {
        const nextVal = rewriteLegacySiteUrlsInText_(cellVal);
        if (nextVal !== cellVal) {
          clinicsSheet.getRange(r + 2, c + 1).setValue(nextVal);
          updatedCount++;
        }
      }
    }
  }

  SpreadsheetApp.flush();
  invalidateAppDataCache_();
  return {
    ok: true,
    updatedCount: updatedCount,
    message: updatedCount > 0
      ? ('✅ تم تحديث ' + updatedCount + ' رابط في شيت «العيادات والروابط» إلى روابط الموقع الجديد!')
      : '✅ جميع الروابط في شيت «العيادات والروابط» محدّثة بالفعل للموقع الجديد 👍'
  };
}

function buildVipPortalUrl_(token) {
  const tk = String(token || '').trim();
  if (!tk) return '';
  const base = String(APP_CONFIG.VIP_PORTAL_BASE_URL || 'https://drmahmoudazmy.github.io/').trim();
  const sep = base.indexOf('?') !== -1 ? '&' : '?';
  return base + sep + 'p=' + encodeURIComponent(tk);
}

function appendVipCardLine_(msg, token, isAligner) {
  const url = buildVipPortalUrl_(token);
  if (!url || !msg || msg.indexOf('?p=') !== -1) return msg;
  const line = isAligner
    ? ('\n🌟 تابع قوالبك وأكّد ميعادك من كارتك الشخصي: ' + url)
    : ('\n🌟 اختار لون الأستك وأكّد جلستك من كارتك الشخصي: ' + url);
  return msg + line;
}

function formatArabicDayDate_(dt) {
  const days = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
  return days[dt.getDay()] + ' ' + Utilities.formatDate(dt, APP_CONFIG.TZ, 'yyyy/MM/dd');
}

function formatShortArabicDay_(dt) {
  const days = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
  return days[dt.getDay()] + ' ' + Utilities.formatDate(dt, APP_CONFIG.TZ, 'd/M');
}

function formatTimeAr_(dt) {
  return Utilities.formatDate(dt, APP_CONFIG.TZ, 'hh:mm a').replace('AM', 'ص').replace('PM', 'م');
}

function toDateStr_(val) {
  if (!val && val !== 0) return '';
  if (val instanceof Date) return Utilities.formatDate(val, APP_CONFIG.TZ, 'yyyy-MM-dd');
  if (typeof val === 'number' && val > 30000) {
    const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
    return Utilities.formatDate(dt, 'UTC', 'yyyy-MM-dd');
  }
  const s = String(val).trim();
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const dt = new Date(Math.round((Number(s) - 25569) * 86400 * 1000));
    return Utilities.formatDate(dt, 'UTC', 'yyyy-MM-dd');
  }
  const norm = s.replace(/\//g, '-');
  const m = norm.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  return '';
}

function isRetainerStatus_(status) {
  const s = String(status || '').trim();
  return s === 'مثبّت' || s === 'مثبت';
}

function isDebondedStatus_(status) {
  const s = String(status || '').trim();
  return s === 'مثبّت' || s === 'مثبت' || s === 'منتهي';
}

function addMonthsToDateStr_(dateStr, months) {
  if (!dateStr) return '';
  const p = String(dateStr).split('-');
  if (p.length !== 3) return '';
  const y = Number(p[0]);
  const m = Number(p[1]) - 1;
  const d = Number(p[2]);
  if (isNaN(y) || isNaN(m) || isNaN(d)) return '';
  const dt = new Date(y, m + Number(months || 0), 1, 12, 0, 0);
  const maxDay = new Date(dt.getFullYear(), dt.getMonth() + 1, 0, 12, 0, 0).getDate();
  dt.setDate(Math.min(d, maxDay));
  return Utilities.formatDate(dt, APP_CONFIG.TZ, 'yyyy-MM-dd');
}

function computeEffectiveTargetDate_(status, lastVisit, rawTargetDate, rawNotes, clinicName, todayStr, clinicDaysMap) {
  const st = String(status || '').trim();
  if (isRetainerStatus_(st)) {
    let baseDate = lastVisit || '';
    const notesStr = String(rawNotes || '');
    const rx = /متابعة\s*مثبّ?ت[^()]*\((\d{4}-\d{2}-\d{2})\)/g;
    let m;
    while ((m = rx.exec(notesStr)) !== null) {
      if (m[1] && (!baseDate || m[1] > baseDate)) {
        baseDate = m[1];
      }
    }
    if (!baseDate) return '';
    return snapRetainerDateToClinic_(clinicName, baseDate, todayStr || Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd'), clinicDaysMap);
  }
  if (st === 'منتهي' || st === 'متوقف' || isFrozenStatus_(st)) {
    return '';
  }
  const apInfo = v95_parseApologyTag_(rawNotes);
  if (apInfo.nextDate && (!lastVisit || apInfo.skipDate > lastVisit)) {
    if (!rawTargetDate || apInfo.nextDate > rawTargetDate) {
      return apInfo.nextDate;
    }
  }
  return rawTargetDate || '';
}

function daysBetween_(d1Str, d2Str) {
  const a = new Date(d1Str + 'T00:00:00');
  const b = new Date(d2Str + 'T00:00:00');
  return Math.round((b - a) / 86400000);
}

function normalizePhoneForWa_(val) {
  let digits = String(val || '').replace(/[^\d]/g, '').replace(/^00/, '');
  if (!digits) return '';
  if (digits.indexOf('0') === 0 && digits.length === 11) return '2' + digits;
  if (digits.indexOf('1') === 0 && digits.length === 10) return '20' + digits;
  return digits;
}

function formatDisplayPhone_(normPhone, fallback) {
  if (!normPhone) return fallback || '';
  if (normPhone.indexOf('201') === 0 && normPhone.length === 12) return '0' + normPhone.slice(2);
  return '+' + normPhone;
}

function normalizeName_(name) {
  return String(name || '')
    .toLowerCase()
    .replace(/[🟢🔴]/g, '')
    .replace(/\(.*?\)/g, '')
    .replace(/\s+/g, ' ')
    .trim();
}

function extractGuestName_(title, desc) {
  const whoMatch = desc.match(/Organizer\s*\n\s*([^\n]+)/i);
  if (whoMatch && whoMatch[1].trim() && whoMatch[1].indexOf('@') === -1) {
    return whoMatch[1].trim();
  }
  const betweenMatch = desc.match(/between Mahmoud Azmy and ([^\n]+)/i);
  if (betweenMatch) return betweenMatch[1].trim();
  return title.replace(/[🟢🔴]/g, '').split('-')[0].trim();
}

function detectClinic_(title, desc, loc) {
  const hay = (title + ' ' + desc + ' ' + loc).toLowerCase();
  if (hay.indexOf('bendary') !== -1 || hay.indexOf('بنداري') !== -1) return 'Bendary Dental Clinic';
  if (hay.indexOf('sdc') !== -1 || hay.indexOf('سرور') !== -1) return 'سرور لطب الأسنان • SDC';
  if (hay.indexOf('perla') !== -1 || hay.indexOf('بيرلا') !== -1) return 'Perla Dental Clinic';
  if (hay.indexOf('eldawaa') !== -1 || hay.indexOf('الدواء') !== -1) return 'Dar Eldawaa';
  if (hay.indexOf('eterna') !== -1 || hay.indexOf('إيتيرنا') !== -1 || hay.indexOf('ايتيرنا') !== -1) return 'Eterna Dental Clinic';
  if (hay.indexOf('smile') !== -1 || hay.indexOf('سمايل') !== -1) return 'Dr. Smile';
  if (hay.indexOf('alaa') !== -1 || hay.indexOf('علاء') !== -1) return 'Alaa Eldin Dental Clinic';
  if (hay.indexOf('paradise') !== -1 || hay.indexOf('بارادايس') !== -1) return 'Paradise Dental Clinic';
  if (hay.indexOf('kerdasa') !== -1 || hay.indexOf('كرداسة') !== -1) return 'Kerdasa Dental Clinic';
  return 'غير محدد';
}


// =========================================================================
// V6: مؤشر خطورة الغياب (No-Show Predictor)
// =========================================================================
function computeNoShowRisk_(rawNotes, totalDelay, delayCount) {
  const n = String(rawNotes || '');
  const noShowMatches = n.match(/لم يحضر|no-show/gi) || [];
  const cancelMatches = n.match(/أُلغي من Cal\.com|تم إلغاء ميعاد/gi) || [];
  const nsCount = noShowMatches.length;
  const cnCount = cancelMatches.length;

  let score = nsCount * 3 + cnCount * 2;
  if (totalDelay >= 28) score += 2;
  else if (totalDelay >= 14) score += 1;
  if (delayCount >= 2) score += 1;

  const reasons = [];
  if (nsCount > 0) reasons.push('غاب ' + nsCount + ' مرة');
  if (cnCount > 0) reasons.push('ألغى ' + cnCount + ' مرة');
  if (totalDelay >= 14) reasons.push('تأخير +' + totalDelay + ' ي');

  let level = 'low';
  if (score >= 3) level = 'high';
  else if (score === 2) level = 'med';

  return { level: level, score: score, reason: reasons.join(' • ') };
}

// =========================================================================
// V6: المساعد الصوتي الذكي (Voice-to-Action — Gemini AI + محلل عربي مدمج فوري)
// =========================================================================
function getGeminiApiKey_() {
  try {
    const saved = String(PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '').trim();
    if (saved) return saved;
  } catch (e) {}
  return String(APP_CONFIG.GEMINI_API_KEY || '').trim();
}

function saveGeminiApiKey(apiKey) {
  const clean = String(apiKey || '').trim();
  const props = PropertiesService.getScriptProperties();
  try { CacheService.getScriptCache().remove('GEMINI_MODELS_LIST_V1'); } catch (e) {}
  if (!clean) {
    props.deleteProperty('GEMINI_API_KEY');
    props.deleteProperty('GEMINI_ACTIVE_MODEL');
    return { ok: true, connected: false, message: 'تم حذف مفتاح Gemini والعودة للمحلل المدمج.' };
  }
  props.deleteProperty('GEMINI_ACTIVE_MODEL');
  // اختبار المفتاح واكتشاف أنسب موديل فعّال على حسابك تلقائياً
  const testRes = callGeminiModels_(clean, [{ text: 'Return JSON: {"ok":true}' }], true);
  if (!testRes.ok) {
    return { ok: true, connected: false, error: testRes.error || 'مفتاح Gemini غير صالح — تأكد من نسخه بشكل كامل.' };
  }
  props.setProperty('GEMINI_API_KEY', clean);
  props.setProperty('GEMINI_ACTIVE_MODEL', testRes.model);
  return { ok: true, connected: true, model: testRes.model, message: '✅ تم تفعيل Gemini Voice بنجاح (' + testRes.model + ')!' };
}

function discoverGeminiModels_(apiKey) {
  const cache = CacheService.getScriptCache();
  try {
    const cached = cache.get('GEMINI_MODELS_LIST_V1');
    if (cached) {
      const arr = JSON.parse(cached);
      if (Array.isArray(arr) && arr.length) return { ok: true, models: arr };
    }
  } catch (e) {}

  try {
    const url = 'https://generativelanguage.googleapis.com/v1beta/models?key=' + encodeURIComponent(apiKey);
    const resp = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true });
    const code = resp.getResponseCode();
    const txt = resp.getContentText() || '{}';
    if (code !== 200) {
      let msg = 'HTTP ' + code;
      try {
        const ej = JSON.parse(txt);
        if (ej.error && ej.error.message) msg = ej.error.message;
      } catch (e) {}
      return { ok: false, fatal: (code === 400 || code === 401 || code === 403), error: msg };
    }

    const data = JSON.parse(txt);
    const raw = Array.isArray(data.models) ? data.models : [];
    const usable = [];
    raw.forEach(function(m) {
      const methods = Array.isArray(m.supportedGenerationMethods) ? m.supportedGenerationMethods : [];
      if (methods.indexOf('generateContent') === -1) return;
      const id = String(m.name || '').replace(/^models\//, '').trim();
      if (!id || id.indexOf('gemini') !== 0) return;
      if (/embedding|imagen|veo|tts|image|aqa|robotics|computer-use|vision-only|deep-research|1\.0|1\.5/i.test(id)) return;
      usable.push(id);
    });

    function rankModel_(id) {
      const s = id.toLowerCase();
      if (s === 'gemini-2.5-flash') return 1;
      if (s === 'gemini-flash-latest') return 2;
      if (s === 'gemini-2.5-flash-lite') return 3;
      if (s === 'gemini-2.0-flash') return 4;
      if (s.indexOf('gemini-3') === 0 && s.indexOf('flash') !== -1) return 5;
      if (s.indexOf('gemini-2.5-flash') === 0) return 6;
      if (s.indexOf('flash') !== -1 && s.indexOf('exp') === -1) return 7;
      if (s.indexOf('flash') !== -1) return 8;
      if (s.indexOf('pro') !== -1) return 9;
      return 10;
    }

    usable.sort(function(a, b) {
      const ra = rankModel_(a);
      const rb = rankModel_(b);
      return ra !== rb ? (ra - rb) : a.localeCompare(b);
    });

    const top = usable.slice(0, 6);
    if (top.length) {
      try { cache.put('GEMINI_MODELS_LIST_V1', JSON.stringify(top), 21600); } catch (e) {}
      return { ok: true, models: top };
    }
  } catch (e) {}

  return {
    ok: true,
    models: ['gemini-2.5-flash', 'gemini-flash-latest', 'gemini-2.5-flash-lite', 'gemini-2.0-flash']
  };
}

function callGeminiModels_(apiKey, parts, wantJson) {
  const props = PropertiesService.getScriptProperties();
  const savedModel = String(props.getProperty('GEMINI_ACTIVE_MODEL') || '').trim();
  const disc = discoverGeminiModels_(apiKey);
  if (!disc.ok && disc.fatal) {
    return { ok: false, error: 'مفتاح Gemini غير مقبول: ' + disc.error };
  }

  const models = [];
  if (savedModel) models.push(savedModel);
  (disc.models || []).forEach(function(m) {
    if (models.indexOf(m) === -1) models.push(m);
  });
  if (!models.length) {
    models.push('gemini-2.5-flash', 'gemini-flash-latest', 'gemini-2.5-flash-lite', 'gemini-2.0-flash');
  }

  let bestErr = '';
  let bestErrPriority = 0; // 3 = auth/key error, 2 = quota/429, 1 = other/404

  for (let i = 0; i < models.length; i++) {
    const model = models[i];
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent?key=' + encodeURIComponent(apiKey);
    try {
      const payload = {
        contents: [{ parts: parts }],
        generationConfig: { temperature: 0.1 }
      };
      if (wantJson) payload.generationConfig.responseMimeType = 'application/json';
      const resp = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        payload: JSON.stringify(payload)
      });
      const code = resp.getResponseCode();
      const bodyTxt = resp.getContentText() || '{}';
      if (code === 200) {
        const body = JSON.parse(bodyTxt);
        const outText = body.candidates && body.candidates[0] && body.candidates[0].content &&
          body.candidates[0].content.parts && body.candidates[0].content.parts[0] &&
          body.candidates[0].content.parts[0].text;
        if (outText) {
          if (savedModel !== model) {
            try { props.setProperty('GEMINI_ACTIVE_MODEL', model); } catch (e) {}
          }
          return { ok: true, text: outText, model: model };
        }
      } else {
        let errMsg = 'HTTP ' + code;
        try {
          const errObj = JSON.parse(bodyTxt);
          if (errObj.error && errObj.error.message) errMsg = errObj.error.message;
        } catch (e) {}

        const isKeyErr = (code === 401 || code === 403 || /api[_\s-]?key/i.test(errMsg));
        const prio = isKeyErr ? 3 : (code === 429 ? 2 : 1);
        if (prio > bestErrPriority || !bestErr) {
          bestErrPriority = prio;
          bestErr = model + ': ' + errMsg;
        }
        if (isKeyErr) break;
      }
    } catch (e) {
      const em = String(e && e.message ? e.message : e);
      if (!bestErr) bestErr = em;
    }
  }

  return { ok: false, error: bestErr || 'تعذر الاتصال بـ Gemini API' };
}

function readPatientsForVoice_() {
  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const pRows = (pSheet && pSheet.getLastRow() >= 2)
    ? pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 8).getValues()
    : [];
  const activePatients = [];
  pRows.forEach(function(r, idx) {
    const nm = String(r[0] || '').trim();
    if (!nm) return;
    activePatients.push({
      row: idx + 2,
      name: nm,
      clinic: String(r[2] || '').trim(),
      visitType: String(r[3] || '').trim(),
      status: String(r[7] || '').trim()
    });
  });
  return activePatients;
}

function buildVoicePrompt_(transcriptOrHint, patients) {
  const listStr = patients.slice(0, 220).map(function(p) {
    return p.row + ':' + p.name + ' (' + p.clinic + ')';
  }).join('\n');

  return 'أنت مساعد ذكي متخصص في تقويم الأسنان تعمل مع د. محمود عزمي (مصر).\n' +
    'استمع للصوت أو اقرأ الجملة بالعامية المصرية المختلطة بمصطلحات التقويم الإنجليزية (مثل: 14 NiTi, 16 NiTi, 16x22 NiTi, 17x25 NiTi, 19x25 SS, Upper Bonding, Lower Bonding, Space Closure, Power Chain, Class II/III Elastics, Debonding, Bracket fallen).\n' +
    (transcriptOrHint ? ('الجملة المنطوقة: "' + transcriptOrHint + '"\n\n') : 'قم أولاً بتفريغ ما قاله الدكتور بدقة في حقل transcript ثم استخرج البيانات.\n\n') +
    'قائمة المرضى المسجلين (row:name (clinic)):\n' + listStr + '\n\n' +
    'أرجع JSON فقط بهذه الحقول بالضبط بدون أي نص إضافي:\n' +
    '{\n' +
    '  "transcript": "النص الكامل لما قاله الدكتور بالعربي ومصطلحات التقويم",\n' +
    '  "summaryAr": "ملخص قصير ودود من سطر واحد للعملية التي ستُنفذ",\n' +
    '  "patientRow": number_or_0,\n' +
    '  "stepDone": "Alignment|Leveling|Upper Bonding|Lower Bonding|Space Closure|Finishing|Debonding|Bracket/Wire Emergency",\n' +
    '  "isEmergency": boolean,\n' +
    '  "nextVisitType": "🟢 متابعة (15 د)|🔴 نص ساعة (30 د)",\n' +
    '  "nextStepNote": "ملاحظة مختصرة واضحة للجلسة والمرة الجاية",\n' +
    '  "upperWire": "12 NiTi|14 NiTi|16 NiTi|18 NiTi|16x22 NiTi|17x25 NiTi|19x25 SS|Retainer|",\n' +
    '  "lowerWire": "12 NiTi|14 NiTi|16 NiTi|18 NiTi|16x22 NiTi|17x25 NiTi|19x25 SS|Retainer|",\n' +
    '  "elastics": "Class II|Class III|Box|Triangle|Crossbite|",\n' +
    '  "paymentAmount": number_or_0,\n' +
    '  "paymentMethod": "كاش|إنستاباي|فودافون كاش|فيزا"\n' +
    '}';
}

function parseVoiceCommand(transcript, role) {
  const text = String(transcript || '').trim();
  if (!text) throw new Error('لم يتم التقاط أي كلام');

  const activePatients = readPatientsForVoice_();
  const apiKey = getGeminiApiKey_();
  if (apiKey.length > 10) {
    try {
      const aiRes = parseVoiceWithGemini_(text, activePatients, role, apiKey);
      if (aiRes) return aiRes;
    } catch (e) {}
  }
  return parseVoiceBuiltIn_(text, activePatients, role);
}

function parseVoiceAudio(payload, role) {
  const apiKey = getGeminiApiKey_();
  if (apiKey.length <= 10) {
    throw new Error('للتسجيل الصوتي المباشر بـ Gemini Voice يرجى إدخال مفتاح Gemini API أولاً (مجاني من Google AI Studio).');
  }
  const b64 = String((payload && payload.audioBase64) || '').replace(/^data:[^;]+;base64,/, '').trim();
  const mime = String((payload && payload.mimeType) || 'audio/webm').split(';')[0].trim() || 'audio/webm';
  if (!b64) throw new Error('لم يتم تسجيل صوت واضح — حاول مرة أخرى.');

  const activePatients = readPatientsForVoice_();
  const prompt = buildVoicePrompt_('', activePatients);
  const res = callGeminiModels_(apiKey, [
    { text: prompt },
    { inlineData: { mimeType: mime, data: b64 } }
  ], true);

  if (!res.ok) {
    throw new Error('تعذر تحليل الصوت عبر Gemini: ' + (res.error || 'خطأ غير معروف'));
  }

  let parsed = null;
  try {
    parsed = JSON.parse(String(res.text || '').replace(/^```json\s*/i, '').replace(/```$/i, '').trim());
  } catch (e) {
    throw new Error('تعذر قراءة رد Gemini — حاول تسجيل جملة أوضح.');
  }

  const p = activePatients.find(function(x) { return x.row === Number(parsed.patientRow); }) || null;
  return {
    source: 'Gemini Voice (' + res.model + ')',
    transcript: String(parsed.transcript || '').trim(),
    summaryAr: String(parsed.summaryAr || '').trim(),
    patientRow: p ? p.row : 0,
    patientName: p ? p.name : '',
    clinic: p ? p.clinic : '',
    stepDone: parsed.stepDone || 'Alignment',
    isEmergency: Boolean(parsed.isEmergency),
    nextVisitType: parsed.nextVisitType || (p ? p.visitType : '🟢 متابعة (15 د)'),
    nextStepNote: String(parsed.nextStepNote || '').trim(),
    upperWire: String(parsed.upperWire || '').trim(),
    lowerWire: String(parsed.lowerWire || '').trim(),
    elastics: String(parsed.elastics || '').trim(),
    paymentAmount: (role === 'doctor') ? (Number(parsed.paymentAmount) || 0) : 0,
    paymentMethod: String(parsed.paymentMethod || 'كاش')
  };
}

function parseVoiceWithGemini_(text, patients, role, apiKey) {
  const clinicHint = detectClinic_(text, '', '');
  let candidates = patients;
  if (clinicHint !== 'غير محدد') {
    const sub = patients.filter(function(p) { return p.clinic === clinicHint; });
    if (sub.length) candidates = sub;
  }
  const prompt = buildVoicePrompt_(text, candidates);
  const res = callGeminiModels_(apiKey, [{ text: prompt }], true);
  if (!res.ok) return null;

  const parsed = JSON.parse(String(res.text || '').replace(/^```json\s*/i, '').replace(/```$/i, '').trim());
  const p = patients.find(function(x) { return x.row === Number(parsed.patientRow); }) || null;
  return {
    source: 'Gemini AI (' + res.model + ')',
    transcript: String(parsed.transcript || text).trim(),
    summaryAr: String(parsed.summaryAr || '').trim(),
    patientRow: p ? p.row : 0,
    patientName: p ? p.name : '',
    clinic: p ? p.clinic : (clinicHint !== 'غير محدد' ? clinicHint : ''),
    stepDone: parsed.stepDone || 'Alignment',
    isEmergency: Boolean(parsed.isEmergency),
    nextVisitType: parsed.nextVisitType || (p ? p.visitType : '🟢 متابعة (15 د)'),
    nextStepNote: String(parsed.nextStepNote || '').trim(),
    upperWire: String(parsed.upperWire || '').trim(),
    lowerWire: String(parsed.lowerWire || '').trim(),
    elastics: String(parsed.elastics || '').trim(),
    paymentAmount: (role === 'doctor') ? (Number(parsed.paymentAmount) || 0) : 0,
    paymentMethod: String(parsed.paymentMethod || 'كاش')
  };
}

function parseVoiceBuiltIn_(text, patients, role) {
  const norm = normalizeArabicSpeech_(text);
  const clinicHint = detectClinic_(text, norm, '');

  // 1) مطابقة المريض (بالتطابق مع العيادة إن ذُكرت)
  let bestP = null;
  let bestScore = 0;
  patients.forEach(function(p) {
    const pNorm = normalizeArabicSpeech_(p.name);
    if (!pNorm || pNorm.length < 2) return;
    let sc = 0;
    if (norm.indexOf(pNorm) !== -1) {
      sc += 10 + pNorm.length;
    } else {
      const pWords = pNorm.split(' ').filter(function(w) { return w.length >= 3; });
      pWords.forEach(function(w) {
        if (norm.indexOf(w) !== -1) sc += 5;
      });
    }
    if (sc > 0 && clinicHint !== 'غير محدد' && p.clinic === clinicHint) sc += 8;
    if (sc > 0 && p.status === 'نشط') sc += 2;
    if (sc > bestScore) {
      bestScore = sc;
      bestP = p;
    }
  });

  // 2) استنتاج الخطوة
  let isEmergency = /طوارئ|براكت وقع|براكت مقطوع|سلك بيشك|سلك طالع|emergency|broken/i.test(norm);
  let stepDone = 'Alignment';
  if (isEmergency) stepDone = 'Bracket/Wire Emergency';
  else if (/فك تقويم|فكيت|ديبوند|debond/i.test(norm)) stepDone = 'Debonding';
  else if (/تركيب سفلي|سفلي بوند|lower bond/i.test(norm)) stepDone = 'Lower Bonding';
  else if (/تركيب علوي|علوي بوند|upper bond|ركبت تقويم/i.test(norm)) stepDone = 'Upper Bonding';
  else if (/قفل مساف|سبيس|space closure|باور تشين|power chain/i.test(norm)) stepDone = 'Space Closure';
  else if (/فينش|finishing|تفنيش/i.test(norm)) stepDone = 'Finishing';
  else if (/ليفل|leveling/i.test(norm)) stepDone = 'Leveling';

  // 3) استنتاج مدة الزيارة الجاية
  let nextVisitType = bestP ? (bestP.visitType || '🟢 متابعة (15 د)') : '🟢 متابعة (15 د)';
  if (/نص ساعه|نصف ساعه|30 د|٣٠ د|تركيب|فك|bonding|debond/i.test(norm) && /الجاي|المره الجاي|الشهر الجاي|القادم|نص ساعه|30|٣٠/i.test(norm)) {
    nextVisitType = '🔴 نص ساعة (30 د)';
  } else if (/متابعه عاديه|ربع ساعه|15 د|١٥ د/i.test(norm)) {
    nextVisitType = '🟢 متابعة (15 د)';
  }

  // 4) استنتاج السلك (Wire) والـ Elastics
  let wireFound = '';
  const wireMatch = norm.match(/(14|16|18|16x22|16\*22|16×22|17x25|17\*25|17×25|19x25|19\*25|19×25)\s*(niti|ss|نايتي|ستانلس|ستينلس)?/i);
  if (wireMatch) {
    const sz = wireMatch[1].replace(/[*×]/g, 'x');
    const mat = wireMatch[2] ? (/ss|ستانلس|ستينلس/i.test(wireMatch[2]) ? 'SS' : 'NiTi') : (sz === '19x25' ? 'SS' : 'NiTi');
    wireFound = sz + ' ' + mat;
  }

  let upperWire = '';
  let lowerWire = '';
  if (wireFound) {
    const isUp = /فوق|علوي|upper/i.test(norm);
    const isLo = /تحت|سفلي|lower/i.test(norm);
    if (isUp && !isLo) upperWire = wireFound;
    else if (isLo && !isUp) lowerWire = wireFound;
    else { upperWire = wireFound; lowerWire = wireFound; }
  }

  let elastics = '';
  if (/كلاس 2|class 2|class ii|كلاس تو/i.test(norm)) elastics = 'Class II';
  else if (/كلاس 3|class 3|class iii|كلاس ثري/i.test(norm)) elastics = 'Class III';
  else if (/بوكس|box/i.test(norm)) elastics = 'Box';
  else if (/تراينجل|مثلث|triangle/i.test(norm)) elastics = 'Triangle';
  else if (/كروس|crossbite/i.test(norm)) elastics = 'Crossbite';

  // 5) استنتاج المبلغ المدفوع (للدكتور فقط)
  let paymentAmount = 0;
  let paymentMethod = 'كاش';
  if (role === 'doctor') {
    const payMatch = norm.match(/(?:دفع|دفعت|تحصيل|حساب|قبض|كاش|انستاباي|إنستاباي|فودافون|فيزا)\s*(\d{2,6})|(\d{3,6})\s*(?:جنيه|ج|كاش|انستاباي|إنستاباي)/i);
    if (payMatch) paymentAmount = Number(payMatch[1] || payMatch[2]) || 0;
    if (/انستاباي|إنستاباي|instapay/i.test(norm)) paymentMethod = 'إنستاباي';
    else if (/فودافون|vodafone/i.test(norm)) paymentMethod = 'فودافون كاش';
    else if (/فيزا|visa|كارت/i.test(norm)) paymentMethod = 'فيزا';
  }

  const noteBits = [];
  if (wireFound) noteBits.push(wireFound);
  if (elastics) noteBits.push('Elastics: ' + elastics);
  if (/باور تشين|power chain/i.test(norm)) noteBits.push('Power Chain');
  if (/سفلي/i.test(norm) && /الجاي|المره/i.test(norm)) noteBits.push('Lower Bonding المرة الجاية');

  return {
    source: 'المحلل الذكي المدمج',
    transcript: text,
    patientRow: bestP ? bestP.row : 0,
    patientName: bestP ? bestP.name : '',
    clinic: bestP ? bestP.clinic : (clinicHint !== 'غير محدد' ? clinicHint : ''),
    stepDone: stepDone,
    isEmergency: isEmergency,
    nextVisitType: nextVisitType,
    nextStepNote: noteBits.length ? noteBits.join(' + ') : text,
    upperWire: upperWire,
    lowerWire: lowerWire,
    elastics: elastics,
    paymentAmount: paymentAmount,
    paymentMethod: paymentMethod
  };
}

function normalizeArabicSpeech_(s) {
  return String(s || '')
    .replace(/[٠-٩]/g, function(d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); })
    .replace(/[أإآ]/g, 'ا')
    .replace(/ة/g, 'ه')
    .replace(/ى/g, 'ي')
    .replace(/[\u064B-\u0652]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

function executeVoiceAction(payload, role) {
  const row = Number(payload.patientRow);
  if (!row || row < 2) throw new Error('اختر المريض أولاً');

  completeChairsideVisit({
    row: row,
    isEmergency: Boolean(payload.isEmergency),
    stepDone: payload.stepDone || 'Alignment',
    nextVisitType: payload.nextVisitType || '',
    nextStepNote: payload.nextStepNote || '',
    newStatus: (payload.stepDone === 'Debonding' && !payload.isEmergency) ? 'مثبّت' : '',
    paymentAmount: (role === 'doctor') ? (Number(payload.paymentAmount) || 0) : 0,
    paymentMethod: payload.paymentMethod || 'كاش'
  });

  if (payload.upperWire || payload.lowerWire || payload.elastics) {
    const ss = getSS_();
    const existing = readAllClinicalMaps_(ss)[row] || {};
    saveClinicalMap({
      row: row,
      upperWire: payload.upperWire || existing.upperWire || '',
      lowerWire: payload.lowerWire || existing.lowerWire || '',
      elastics: payload.elastics || existing.elastics || '',
      elasticsSide: existing.elasticsSide || 'الجهتين',
      flaggedTeeth: existing.flaggedTeeth || [],
      mapNote: existing.mapNote || ''
    });
  }

  return { ok: true };
}

// =========================================================================
// V6: ألبوم صور التطور (Before / Progress / After) على Google Drive
// =========================================================================
function getOrCreatePhotosSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.PHOTOS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.PHOTOS_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['PhotoID', 'صف المريض', 'اسم المريض', 'العيادة', 'التاريخ', 'التصنيف', 'وصف', 'DriveFileID', 'رابط الصورة']);
    sh.getRange('A1:I1').setFontWeight('bold').setBackground('#006a61').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readAllPatientPhotos_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.PHOTOS_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  rows.forEach(function(r) {
    const rowNum = Number(r[1]);
    const fileId = String(r[7] || '').trim();
    if (!rowNum || !fileId) return;
    if (!map[rowNum]) map[rowNum] = [];
    map[rowNum].push({
      id: String(r[0] || '').trim(),
      date: toDateStr_(r[4]),
      category: String(r[5] || 'أثناء').trim(),
      caption: String(r[6] || '').trim(),
      fileId: fileId,
      thumbUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000',
      viewUrl: String(r[8] || ('https://drive.google.com/file/d/' + fileId + '/view')).trim()
    });
  });
  return map;
}

function readPatientPhotoCounts_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.PHOTOS_SHEET);
  const counts = {};
  if (!sh || sh.getLastRow() < 2) return counts;
  const rows = sh.getRange(2, 2, sh.getLastRow() - 1, 7).getValues();
  rows.forEach(function(r) {
    const rn = Number(r[0]);
    const fid = String(r[6] || '').trim();
    if (rn && fid) counts[rn] = (counts[rn] || 0) + 1;
  });
  return counts;
}

function getPatientPhotos(patientRow) {
  const targetRow = Number(patientRow);
  if (!targetRow || targetRow < 2) return { ok: true, photos: [] };
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.PHOTOS_SHEET);
  const list = [];
  if (!sh || sh.getLastRow() < 2) return { ok: true, photos: list };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  rows.forEach(function(r) {
    const rn = Number(r[1]);
    const fileId = String(r[7] || '').trim();
    if (rn !== targetRow || !fileId) return;
    list.push({
      id: String(r[0] || '').trim(),
      date: toDateStr_(r[4]),
      category: String(r[5] || 'أثناء').trim(),
      caption: String(r[6] || '').trim(),
      fileId: fileId,
      thumbUrl: 'https://drive.google.com/thumbnail?id=' + fileId + '&sz=w1000',
      viewUrl: String(r[8] || ('https://drive.google.com/file/d/' + fileId + '/view')).trim()
    });
  });
  return { ok: true, photos: list };
}

function getOrCreateSubFolder_(parent, name) {
  const clean = String(name || 'General').replace(/[\/\\:*?"<>|]/g, '-').trim() || 'General';
  const it = parent.getFoldersByName(clean);
  return it.hasNext() ? it.next() : parent.createFolder(clean);
}

function saveBase64PhotoToDrive_(clinicName, patientName, filePrefix, base64Data, mimeType) {
  const root = getOrCreateSubFolder_(DriveApp.getRootFolder(), APP_CONFIG.PHOTOS_ROOT_FOLDER);
  const clinicFolder = getOrCreateSubFolder_(root, clinicName || 'General');
  const patFolder = getOrCreateSubFolder_(clinicFolder, patientName || 'Patient');

  const cleanB64 = String(base64Data || '').replace(/^data:[^;]+;base64,/, '');
  const bytes = Utilities.base64Decode(cleanB64);
  const ext = (mimeType && mimeType.indexOf('png') !== -1) ? 'png' : 'jpg';
  const fileName = filePrefix + '_' + Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyyMMdd_HHmmss') + '.' + ext;
  const blob = Utilities.newBlob(bytes, mimeType || 'image/jpeg', fileName);
  const file = patFolder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}
  return { fileId: file.getId(), viewUrl: file.getUrl() };
}

function uploadPatientPhoto(payload) {
  const row = Number(payload.row);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  if (!payload.base64Data) throw new Error('يرجى اختيار صورة أولاً');

  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = pSheet.getRange(row, 1, 1, 3).getValues()[0];
  const name = String(vals[0] || '').trim();
  const clinic = String(vals[2] || '').trim();
  const category = String(payload.category || 'أثناء').trim();
  const caption = String(payload.caption || '').trim();

  const saved = saveBase64PhotoToDrive_(clinic, name, category, payload.base64Data, payload.mimeType);
  const sh = getOrCreatePhotosSheet_(ss);
  const id = 'PH_' + new Date().getTime();
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  sh.appendRow([id, row, name, clinic, todayStr, category, caption, saved.fileId, saved.viewUrl]);
  SpreadsheetApp.flush();

  return {
    ok: true,
    photo: {
      id: id,
      date: todayStr,
      category: category,
      caption: caption,
      fileId: saved.fileId,
      thumbUrl: 'https://drive.google.com/thumbnail?id=' + saved.fileId + '&sz=w1000',
      viewUrl: saved.viewUrl
    }
  };
}

function deletePatientPhoto(photoId) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.PHOTOS_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === String(photoId)) {
      const fileId = String(rows[i][7] || '').trim();
      if (fileId) {
        try { DriveApp.getFileById(fileId).setTrashed(true); } catch (e) {}
      }
      sh.deleteRow(i + 2);
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

// =========================================================================
// V6: خريطة الأسلاك والـ Elastics التفاعلية (Clinical Archwire Map)
// =========================================================================
function getOrCreateClinicalMapSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.CLINICAL_MAP_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.CLINICAL_MAP_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['صف المريض', 'اسم المريض', 'السلك العلوي', 'السلك السفلي', 'Elastics', 'جهة المطاط', 'الأسنان المعلّمة (Reposition)', 'ملاحظة الخريطة', 'آخر تحديث']);
    sh.getRange('A1:I1').setFontWeight('bold').setBackground('#006a61').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readAllClinicalMaps_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.CLINICAL_MAP_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  rows.forEach(function(r) {
    const rowNum = Number(r[0]);
    if (!rowNum) return;
    let teeth = [];
    try { teeth = JSON.parse(String(r[6] || '[]')); } catch (e) { teeth = []; }
    map[rowNum] = {
      upperWire: String(r[2] || '').trim(),
      lowerWire: String(r[3] || '').trim(),
      elastics: String(r[4] || '').trim(),
      elasticsSide: String(r[5] || 'الجهتين').trim(),
      flaggedTeeth: Array.isArray(teeth) ? teeth : [],
      mapNote: String(r[7] || '').trim(),
      updatedAt: toDateStr_(r[8])
    };
  });
  return map;
}

function saveClinicalMap(payload) {
  const row = Number(payload.row);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const name = String(pSheet.getRange(row, 1).getValue() || '').trim();
  const sh = getOrCreateClinicalMapSheet_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const teethJson = JSON.stringify(Array.isArray(payload.flaggedTeeth) ? payload.flaggedTeeth : []);

  const rowData = [
    row,
    name,
    String(payload.upperWire || '').trim(),
    String(payload.lowerWire || '').trim(),
    String(payload.elastics || '').trim(),
    String(payload.elasticsSide || 'الجهتين').trim(),
    teethJson,
    String(payload.mapNote || '').trim(),
    todayStr
  ];

  let foundRow = -1;
  if (sh.getLastRow() >= 2) {
    const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (Number(ids[i][0]) === row) { foundRow = i + 2; break; }
    }
  }
  if (foundRow > 0) sh.getRange(foundRow, 1, 1, 9).setValues([rowData]);
  else sh.appendRow(rowData);

  SpreadsheetApp.flush();
  return { ok: true };
}

// =========================================================================
// V6: كارت المريض الشخصي (VIP Magic Link) + بلاغات الطوارئ بالصور
// =========================================================================
function getOrCreatePortalSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.PORTAL_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.PORTAL_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['Token', 'صف المريض', 'اسم المريض', 'تاريخ الإنشاء', 'آخر إرسال للكارت', 'آخر فتح للكارت']);
    sh.getRange('A1:F1').setFontWeight('bold').setBackground('#006a61').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  } else {
    if (sh.getLastColumn() < 5 || !String(sh.getRange(1, 5).getValue() || '').trim()) {
      sh.getRange(1, 5).setValue('آخر إرسال للكارت').setFontWeight('bold').setBackground('#006a61').setFontColor('#ffffff');
    }
    if (sh.getLastColumn() < 6 || !String(sh.getRange(1, 6).getValue() || '').trim()) {
      sh.getRange(1, 6).setValue('آخر فتح للكارت').setFontWeight('bold').setBackground('#006a61').setFontColor('#ffffff');
    }
  }
  return sh;
}

function readAllPortalTokens_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.PORTAL_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  rows.forEach(function(r) {
    const tk = String(r[0] || '').trim();
    const rn = Number(r[1]);
    if (tk && rn) map[rn] = tk;
  });
  return map;
}

function getOrCreatePatientPortalToken(patientRow) {
  const row = Number(patientRow);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  const ss = getSS_();
  const sh = getOrCreatePortalSheet_(ss);
  if (sh.getLastRow() >= 2) {
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (Number(rows[i][1]) === row && rows[i][0]) {
        return { ok: true, token: String(rows[i][0]).trim() };
      }
    }
  }
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const name = String(pSheet.getRange(row, 1).getValue() || '').trim();
  const token = Utilities.getUuid().replace(/-/g, '').slice(0, 14);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  sh.appendRow([token, row, name, todayStr]);
  SpreadsheetApp.flush();
  return { ok: true, token: token };
}

function v107_getCachedStaticClinicsAndReviews_(ss) {
  const cache = CacheService.getScriptCache();
  const cKey = 'VIP_STATIC_CLINICS_V107';
  try {
    const raw = cache.get(cKey);
    if (raw) return JSON.parse(raw);
  } catch (e) {}

  const clinicsByName = {};
  let afterBondingUrl = getNewSiteBaseUrl_() + '?g=after-bonding';
  let retainerUrl = getNewSiteBaseUrl_() + '?g=retainer';

  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  if (clinicsSheet && clinicsSheet.getLastRow() >= 2) {
    const cRows = clinicsSheet.getRange(2, 1, clinicsSheet.getLastRow() - 1, 9).getValues();
    cRows.forEach(function(cr) {
      const ca = String(cr[0] || '').trim();
      if (!ca) return;
      if (ca.indexOf('تعليمات') === 0 && cr[2]) {
        afterBondingUrl = rewriteLegacySiteUrlsInText_(String(cr[2]).trim());
      } else if (ca.indexOf('دليل') === 0 && cr[2]) {
        retainerUrl = rewriteLegacySiteUrlsInText_(String(cr[2]).trim());
      } else {
        const sp = String(cr[7] || '').trim();
        clinicsByName[ca] = {
          area: String(cr[1] || '').trim(),
          mapsUrl: String(cr[4] || '').trim(),
          bookingUrl: normalizeToNewSiteUrl_(cr[5], ca),
          clinicSecWa: (sp && sp !== '—') ? normalizePhoneForWa_(sp) : ''
        };
      }
    });
  }

  const reviewLinksMap = readClinicReviewLinks_(ss);
  const bundle = {
    clinicsByName: clinicsByName,
    reviewLinksMap: reviewLinksMap,
    afterBondingUrl: afterBondingUrl,
    retainerUrl: retainerUrl
  };
  try { cache.put(cKey, JSON.stringify(bundle), 900); } catch (e) {}
  return bundle;
}

function v107_readV10StoreBundle_() {
  const rules = {};
  const proofs = [];
  try {
    const sh = v103_getOrCreateStoreSheet_();
    if (sh && sh.getLastRow() >= 2) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      rows.forEach(function(r) {
        const t = String(r[0] || '').trim();
        const k = String(r[1] || '').trim();
        if (!r[2]) return;
        try {
          if (t === 'BOOKING_RULE' && k) rules[k] = JSON.parse(String(r[2]));
          else if (t === 'PAYMENT_PROOF') proofs.push(JSON.parse(String(r[2])));
        } catch (e) {}
      });
    }
  } catch (e) {}
  return { rules: rules, proofs: proofs };
}

function getPatientPortal(token, phoneLast4) {
  const cleanTk = String(token || '').trim();
  if (!cleanTk) throw new Error('رابط الكارت غير صالح');

  // V10.7: كاش فائق السرعة على السيرفر (يرد في ~150 مللي ثانية ويُبطَل تلقائياً مع أي تعديل أو حجز!)
  const cache = CacheService.getScriptCache();
  const ver = cache.get('VIP_PORTAL_VER_V107') || '0';
  const todayStrFast = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const portalCacheKey = 'VIP_P107_' + ver + '_' + todayStrFast + '_' + cleanTk;
  try {
    const cachedPortal = cache.get(portalCacheKey);
    if (cachedPortal) {
      return JSON.parse(cachedPortal);
    }
  } catch (e) {}

  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.PORTAL_SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('الكارت غير موجود');

  let patientRow = 0;
  let portalSheetRow = 0;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === cleanTk) {
      patientRow = Number(rows[i][1]);
      portalSheetRow = i + 2;
      break;
    }
  }
  if (!patientRow || patientRow < 2) throw new Error('رابط الكارت غير صالح أو منتهي');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const r = pSheet.getRange(patientRow, 1, 1, 18).getValues()[0];
  const totalDelay = Number(r[16]) || 0;
  const name = String(r[0] || '').trim();
  const clinicName = String(r[2] || '').trim();
  const visitType = String(r[3] || '').trim();
  const lastVisit = toDateStr_(r[5]);
  const bookedDate = toDateStr_(r[6]);
  const status = String(r[7] || '').trim();
  const rawNotes = String(r[13] || '').trim();
  const todayStr = todayStrFast;

  // V10.7: فتح فوري مباشر عبر الرابط الفريد الخاص بالمريض بدون أي شاشة باسورد أو تحقق معقّد
  const vipDesign = getVipDesignConfig_(ss, false);

  const portalClinicDaysMap = isRetainerStatus_(status) ? getClinicScheduleDaysMap_(false) : null;
  const targetDate = computeEffectiveTargetDate_(status, lastVisit, toDateStr_(r[9]), rawNotes, clinicName, todayStr, portalClinicDaysMap);
  const startMatch = rawNotes.match(/\[بداية:\s*(\d{4}-\d{2}-\d{2})\]/);
  const startDate = startMatch ? startMatch[1] : '';
  const treatmentMonth = startDate ? Math.max(1, Math.floor(daysBetween_(startDate, todayStr) / 30) + 1) : 0;

  // بيانات العيادة وروابط التعليمات والتقييم من الكاش السريع (بدل قراءة 3 شيتات كل مرة)
  const staticBundle = v107_getCachedStaticClinicsAndReviews_(ss);
  const cMeta = (staticBundle.clinicsByName && staticBundle.clinicsByName[clinicName]) || {};
  const bookingUrl = cMeta.bookingUrl || normalizeToNewSiteUrl_('', clinicName);
  const mapsUrl = cMeta.mapsUrl || '';
  const area = cMeta.area || '';
  const clinicSecWa = cMeta.clinicSecWa || '';
  const afterBondingUrl = staticBundle.afterBondingUrl || (getNewSiteBaseUrl_() + '?g=after-bonding');
  const retainerUrl = staticBundle.retainerUrl || (getNewSiteBaseUrl_() + '?g=retainer');
  const reviewUrl = (staticBundle.reviewLinksMap && staticBundle.reviewLinksMap[clinicName]) || mapsUrl || '';

  const cMap = readAllClinicalMaps_(ss)[patientRow] || null;
  const nextDate = (bookedDate && bookedDate >= todayStr) ? bookedDate : targetDate;
  let nextDateArabic = '';
  let daysLeft = null;
  if (nextDate) {
    const dp = nextDate.split('-');
    nextDateArabic = formatArabicDayDate_(new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2])));
    daysLeft = daysBetween_(todayStr, nextDate);
  }

  const allPhotosMap = readAllPatientPhotos_(ss);
  const patientPhotos = (allPhotosMap[patientRow] || []).map(function(ph) {
    return { date: ph.date, category: ph.category, caption: ph.caption, thumbUrl: ph.thumbUrl, viewUrl: ph.viewUrl };
  });

  const isBookedNow = Boolean(bookedDate && bookedDate >= todayStr);
  const bookedSlotInfo = isBookedNow ? findPatientBookedTimeOnCalendar_(name, String(r[1] || ''), bookedDate) : null;
  const elasticsStats = readPatientElasticsStats_(ss, patientRow, todayStr);
  const refStats = readPatientReferralStats_(ss, patientRow);
  const alignerPlan = readPatientAlignerPlan_(ss, patientRow, todayStr);
  const loyalty = readPatientLoyalty_(ss, patientRow);
  const debondCountdown = computeDebondCountdown_(startDate, todayStr, loyalty.plannedMonths || 18, totalDelay, status);
  const preVisit = readPatientPreVisitForDate_(ss, patientRow, nextDate);
  const pendingCareKit = readPatientPendingCareKit_(ss, patientRow);
  const financeCard = (vipDesign.showInstallments) ? readPatientFinanceCardSafe_(ss, patientRow) : null;

  // تسجيل تفعيل/فتح الكارت مرة واحدة يومياً فقط (مع حارس كاش لمنع الكتابة المتكررة في الشيت)
  if (portalSheetRow >= 2) {
    const actGuardKey = 'VIP_ACT_' + todayStr + '_' + cleanTk;
    if (!cache.get(actGuardKey)) {
      try {
        const pShEns = getOrCreatePortalSheet_(ss);
        const curAct = toDateStr_(pShEns.getRange(portalSheetRow, 6).getValue());
        if (curAct !== todayStr) {
          pShEns.getRange(portalSheetRow, 6).setValue(todayStr);
        }
        cache.put(actGuardKey, '1', 21600);
      } catch (e) {}
    }
  }

  // قراءة شيت قواعد V10 والإيصالات في قراءة واحدة مجمّعة (توفير قراءة شيت كاملة)
  const storeBundle = v107_readV10StoreBundle_();
  const v10Booking = v10_buildPortalBookingSummary_(ss, patientRow, r, todayStr, bookedSlotInfo, vipDesign, storeBundle);

  const resultObj = {
    ok: true,
    name: name,
    clinic: clinicName,
    area: area,
    status: status,
    is30: visitType.indexOf('30') !== -1,
    isBooked: isBookedNow,
    nextDate: nextDate,
    nextDateArabic: nextDateArabic,
    bookedTimeAr: bookedSlotInfo ? bookedSlotInfo.timeAr : '',
    bookedStartIso: bookedSlotInfo ? bookedSlotInfo.startIso : '',
    bookedEndIso: bookedSlotInfo ? bookedSlotInfo.endIso : '',
    bookedDurationMin: bookedSlotInfo ? bookedSlotInfo.durationMin : (visitType.indexOf('30') !== -1 ? 30 : 15),
    daysLeft: daysLeft,
    lastVisit: lastVisit,
    startDate: startDate,
    treatmentMonth: treatmentMonth,
    totalDelay: totalDelay,
    debondCountdown: debondCountdown,
    loyalty: loyalty,
    preVisit: preVisit,
    pendingCareKit: pendingCareKit,
    financeCard: financeCard,
    elastics: cMap ? cMap.elastics : '',
    elasticsSide: cMap ? cMap.elasticsSide : '',
    elasticsStats: elasticsStats,
    referralStats: refStats,
    alignerPlan: alignerPlan,
    bookingUrl: bookingUrl,
    mapsUrl: mapsUrl,
    reviewUrl: reviewUrl,
    clinicSecWa: clinicSecWa,
    photos: patientPhotos,
    afterBondingUrl: afterBondingUrl,
    retainerUrl: retainerUrl,
    vipDesign: vipDesign,
    v10Booking: v10Booking
  };

  try {
    const serialized = JSON.stringify(resultObj);
    if (serialized.length < 95000) {
      cache.put(portalCacheKey, serialized, 180);
    }
  } catch (e) {}

  return resultObj;
}

function getOrCreateEmergencySheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.EMERGENCY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.EMERGENCY_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['ID', 'التاريخ والوقت', 'صف المريض', 'اسم المريض', 'الموبايل', 'العيادة', 'نوع الطوارئ', 'التفاصيل', 'DriveFileID', 'الحالة', 'أولوية الفرز (AI)', 'تحليل الفرز الذكي', 'رد واتساب مقترح']);
    sh.getRange('A1:M1').setFontWeight('bold').setBackground('#dc2626').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < 13) {
    sh.getRange(1, 11, 1, 3).setValues([['أولوية الفرز (AI)', 'تحليل الفرز الذكي', 'رد واتساب مقترح']]).setFontWeight('bold').setBackground('#dc2626').setFontColor('#ffffff');
  }
  return sh;
}

function readOpenEmergencies_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.EMERGENCY_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const cols = Math.max(sh.getLastColumn(), 13);
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues();
  const list = [];
  rows.forEach(function(r) {
    const st = String(r[9] || '').trim();
    if (!r[0] || st !== 'جديد') return;
    const phone = String(r[4] || '').replace(/^'/, '').trim();
    const fid = String(r[8] || '').trim();
    list.push({
      id: String(r[0]).trim(),
      timestamp: String(r[1] || '').trim(),
      patientRow: Number(r[2]) || 0,
      name: String(r[3] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      clinic: String(r[5] || '').trim(),
      issueType: String(r[6] || '').trim(),
      note: String(r[7] || '').trim(),
      photoThumb: fid ? ('https://drive.google.com/thumbnail?id=' + fid + '&sz=w800') : '',
      photoView: fid ? ('https://drive.google.com/file/d/' + fid + '/view') : '',
      triageUrgency: String(r[10] || '').trim(),
      triageSummary: String(r[11] || '').trim(),
      suggestedWaReply: String(r[12] || '').trim()
    });
  });
  return list.reverse();
}

function submitPatientEmergency(payload) {
  const cleanTk = String(payload.token || '').trim();
  if (!cleanTk) throw new Error('رمز غير صالح');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const patSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = patSheet.getRange(patientRow, 1, 1, 3).getValues()[0];
  const name = String(vals[0] || '').trim();
  const phone = String(vals[1] || '').trim();
  const clinic = String(vals[2] || '').trim();
  const issueType = String(payload.issueType || 'براكت وقعت').trim();
  const note = String(payload.note || '').trim();

  let fileId = '';
  if (payload.photoBase64) {
    const saved = saveBase64PhotoToDrive_(clinic, name, 'Emergency', payload.photoBase64, payload.photoMime || 'image/jpeg');
    fileId = saved.fileId;
  }

  const todayStrEm = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const alignerPlanEm = readPatientAlignerPlan_(ss, patientRow, todayStrEm);

  // V7.0 / V7.9: الفرز البصري الذكي للطوارئ (يدعم التقويم الثابت والتقويم الشفاف Clear Aligners)
  const triage = triageEmergencySmart_(issueType, note, payload.photoBase64 || '', payload.photoMime || 'image/jpeg', name, clinic, alignerPlanEm);

  const emSh = getOrCreateEmergencySheet_(ss);
  const id = 'EM_' + new Date().getTime();
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
  emSh.appendRow([
    id, stamp, patientRow, name, phone ? "'" + phone : '', clinic, issueType, note, fileId, 'جديد',
    triage.urgencyLabel, triage.doctorSummary, triage.suggestedWaReply
  ]);
  SpreadsheetApp.flush();

  try {
    const urgencyEmoji = triage.urgencyLevel === 'high' ? '🔴' : (triage.urgencyLevel === 'med' ? '🟡' : '🟢');
    MailApp.sendEmail({
      to: APP_CONFIG.DOCTOR_EMAIL,
      subject: urgencyEmoji + ' طوارئ تقويم [' + triage.urgencyLabel + ']: ' + name + ' (' + clinic + ')',
      body: 'وصل بلاغ طوارئ جديد من كارت المريض VIP:\n\n' +
        '👤 المريض: ' + name + '\n' +
        '🏥 العيادة: ' + clinic + '\n' +
        '📱 الموبايل: ' + phone + '\n' +
        '⚠️ المشكلة: ' + issueType + '\n' +
        (note ? '📝 تفاصيل المريض: ' + note + '\n' : '') +
        '\n🧠 الفرز الذكي (' + triage.source + '):\n' +
        '• الأولوية: ' + urgencyEmoji + ' ' + triage.urgencyLabel + '\n' +
        '• الملاحظة الإكلينيكية: ' + triage.doctorSummary + '\n' +
        (fileId ? '\n📸 صورة مرفقة: https://drive.google.com/file/d/' + fileId + '/view\n' : '') +
        '\n💬 رد واتساب مقترح:\n' + triage.suggestedWaReply + '\n\nافتح التطبيق للرد بضغطة أو حجز ميعاد طوارئ.'
    });
  } catch (e) {}

  return { ok: true, id: id, triage: triage };
}

function resolveEmergencyReport(emId, newStatus) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.EMERGENCY_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(emId)) {
      sh.getRange(i + 2, 10).setValue(String(newStatus || 'تم التعامل'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

// =========================================================================
// V6: العقل المالي — الحسابات والنِسَب وتقفيل اليوم (مخفي لـ PIN الدكتور فقط)
// =========================================================================
function getOrCreateFinanceSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.FINANCE_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['PayID', 'التاريخ', 'صف المريض', 'اسم المريض', 'العيادة', 'المبلغ المدفوع', 'طريقة الدفع', 'نسبة الدكتور %', 'نصيب الدكتور', 'نصيب العيادة', 'ملاحظات']);
    sh.getRange('A1:K1').setFontWeight('bold').setBackground('#004d46').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreateFinanceConfigSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.FINANCE_CONFIG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.FINANCE_CONFIG_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['النوع', 'المفتاح', 'القيمة', 'ملاحظة']);
    sh.getRange('A1:D1').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readClinicReviewLinks_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.FINANCE_CONFIG_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  rows.forEach(function(r) {
    if (String(r[0] || '').trim() === 'REVIEW_URL') {
      map[String(r[1] || '').trim()] = String(r[2] || '').trim();
    }
  });
  return map;
}

function saveClinicReviewLink(clinicName, reviewUrl) {
  const ss = getSS_();
  const sh = getOrCreateFinanceConfigSheet_(ss);
  upsertConfigRow_(sh, 'REVIEW_URL', String(clinicName || '').trim(), String(reviewUrl || '').trim(), 'رابط تقييم Google Maps');
  SpreadsheetApp.flush();
  return { ok: true };
}

function upsertConfigRow_(sh, typeKey, itemKey, val, note) {
  if (sh.getLastRow() >= 2) {
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === typeKey && String(rows[i][1] || '').trim() === itemKey) {
        sh.getRange(i + 2, 3, 1, 2).setValues([[val, note || '']]);
        return;
      }
    }
  }
  sh.appendRow([typeKey, itemKey, val, note || '']);
}

function buildFinanceSummary_(ss, clinics, todayStr) {
  return v88_buildFinanceSummary_(ss, clinics, todayStr);
}

function recordPayment(payload) {
  return v88_recordPayment_(payload);
}

function deletePayment(payId) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(payId)) {
      sh.deleteRow(i + 2);
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function saveFinanceSettings(payload) {
  const ss = getSS_();
  const cfgSh = getOrCreateFinanceConfigSheet_(ss);
  const shares = payload.clinicShares || {};
  Object.keys(shares).forEach(function(cName) {
    if (!cName || cName.indexOf('روابط') === 0 || cName.indexOf('معلومات عامة') !== -1) return;
    const v = Number(shares[cName]);
    if (!isNaN(v) && v >= 0 && v <= 100) {
      upsertConfigRow_(cfgSh, 'CLINIC_SHARE', cName, v, 'نسبة الدكتور %');
    }
  });
  SpreadsheetApp.flush();
  return { ok: true };
}

// =========================================================================
// V6.2: قراءة وحفظ نسبة الهارموني (85/15، 80/20، أو أي نسبة يختارها الدكتور)
// =========================================================================
function readHarmonyRatio_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.FINANCE_CONFIG_SHEET);
  if (!sh || sh.getLastRow() < 2) return 85;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === 'APP_SETTING' && String(rows[i][1] || '').trim() === 'HARMONY_RATIO') {
      const v = Number(rows[i][2]);
      if (!isNaN(v) && v >= 50 && v <= 95) return Math.round(v);
    }
  }
  return 85;
}

function saveHarmonyRatio(ratioVal) {
  const v = Math.round(Number(ratioVal));
  if (isNaN(v) || v < 50 || v > 95) {
    throw new Error('النسبة يجب أن تكون بين 50% و 95%');
  }
  const ss = getSS_();
  const cfgSh = getOrCreateFinanceConfigSheet_(ss);
  upsertConfigRow_(cfgSh, 'APP_SETTING', 'HARMONY_RATIO', v, 'نسبة الشغل الفعلي % (مخطط ساعات Cal.com)');
  SpreadsheetApp.flush();
  return { ok: true, ratio: v };
}


// =========================================================================
// V6.3: الربط المباشر بـ Cal.com API لقراءة الساعات الفعلية والـ Date Overrides
// =========================================================================
function getCalApiKey_() {
  try {
    const saved = String(PropertiesService.getScriptProperties().getProperty('CAL_API_KEY') || '').trim();
    if (saved) return saved;
  } catch (e) {}
  return String(APP_CONFIG.CAL_API_KEY || '').trim();
}

function extractCalBookingUid_(desc) {
  const m = String(desc || '').match(/https?:\/\/(?:app\.)?cal\.com\/booking\/([^\s?\/]+)/i);
  return m ? String(m[1]).trim() : '';
}

function cancelCalBookingByUid_(bookingUid, reason) {
  const uid = String(bookingUid || '').trim();
  const apiKey = getCalApiKey_();
  if (!uid || !apiKey) return { ok: false, skipped: true };

  const cancelReason = String(reason || 'تم تعديل أو إلغاء الميعاد من عيادة د. محمود عزمي').trim();

  // 1) Cal.com API v2
  try {
    const resp = UrlFetchApp.fetch('https://api.cal.com/v2/bookings/' + encodeURIComponent(uid) + '/cancel', {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      headers: {
        Authorization: 'Bearer ' + apiKey,
        'cal-api-version': '2024-08-13'
      },
      payload: JSON.stringify({ cancellationReason: cancelReason })
    });
    const code = resp.getResponseCode();
    if (code >= 200 && code < 300) {
      return { ok: true, apiVersion: 'v2' };
    }
  } catch (e) {}

  // 2) Fallback: Cal.com API v1
  try {
    const url1 = 'https://api.cal.com/v1/bookings/' + encodeURIComponent(uid) + '/cancel?apiKey=' + encodeURIComponent(apiKey) + '&cancellationReason=' + encodeURIComponent(cancelReason);
    const resp1 = UrlFetchApp.fetch(url1, { method: 'delete', muteHttpExceptions: true });
    const code1 = resp1.getResponseCode();
    if (code1 >= 200 && code1 < 300) {
      return { ok: true, apiVersion: 'v1' };
    }
  } catch (e) {}

  return { ok: false, skipped: false };
}

function getCalEventTypesMap_(forceRefresh) {
  const apiKey = getCalApiKey_();
  if (!apiKey) return {};

  const cache = CacheService.getScriptCache();
  const cacheKey = 'CAL_EVENT_TYPES_MAP_V85';
  if (!forceRefresh) {
    try {
      const cached = cache.get(cacheKey);
      if (cached) return JSON.parse(cached);
    } catch (e) {}
  }

  const bySlug = {};
  let found = false;

  // v2 event-types
  try {
    const resp = UrlFetchApp.fetch('https://api.cal.com/v2/event-types', {
      method: 'get',
      muteHttpExceptions: true,
      headers: {
        Authorization: 'Bearer ' + apiKey,
        'cal-api-version': '2024-06-14'
      }
    });
    if (resp.getResponseCode() === 200) {
      const json = JSON.parse(resp.getContentText() || '{}');
      let list = [];
      if (Array.isArray(json.data)) list = json.data;
      else if (json.data && Array.isArray(json.data.eventTypeGroups)) {
        json.data.eventTypeGroups.forEach(function(g) {
          if (Array.isArray(g.eventTypes)) list = list.concat(g.eventTypes);
        });
      }
      list.forEach(function(et) {
        const sl = String(et.slug || '').toLowerCase().trim();
        if (sl && et.id) {
          bySlug[sl] = { id: Number(et.id), length: Number(et.lengthInMinutes || et.length || 15) };
          found = true;
        }
      });
    }
  } catch (e) {}

  // v1 fallback
  if (!found) {
    try {
      const resp1 = UrlFetchApp.fetch('https://api.cal.com/v1/event-types?apiKey=' + encodeURIComponent(apiKey), {
        method: 'get',
        muteHttpExceptions: true
      });
      if (resp1.getResponseCode() === 200) {
        const json1 = JSON.parse(resp1.getContentText() || '{}');
        const list1 = Array.isArray(json1.event_types) ? json1.event_types : [];
        list1.forEach(function(et) {
          const sl = String(et.slug || '').toLowerCase().trim();
          if (sl && et.id) {
            bySlug[sl] = { id: Number(et.id), length: Number(et.length || 15) };
          }
        });
      }
    } catch (e) {}
  }

  try {
    const s = JSON.stringify(bySlug);
    if (s.length < 80000) cache.put(cacheKey, s, 3600);
  } catch (e) {}
  return bySlug;
}

function findClinicCalEventTypeId_(ss, clinicName, want30) {
  if (!clinicName || clinicName === 'غير محدد') return 0;
  const clinics = readClinicsQuickForCal_(ss);
  const cObj = clinics.find(function(c) { return c.name === clinicName; });
  if (!cObj) return 0;
  const slug = extractCalSlug_(want30 ? cObj.calNewUrl : cObj.calFollowUrl);
  if (!slug) return 0;
  const map = getCalEventTypesMap_(false);
  const info = map[slug];
  if (!info || !info.id) return 0;
  const etLen = Number(info.length) || 0;
  if (etLen > 0) {
    if (want30 && etLen < 25) return 0;
    if (!want30 && etLen >= 25) return 0;
  }
  return Number(info.id);
}

function createCalBookingV2_(eventTypeId, startDt, guestName, guestEmail) {
  const apiKey = getCalApiKey_();
  if (!apiKey || !eventTypeId || !startDt || !guestEmail || guestEmail.indexOf('@') === -1) {
    return { ok: false, skipped: true };
  }
  try {
    const resp = UrlFetchApp.fetch('https://api.cal.com/v2/bookings', {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      headers: {
        Authorization: 'Bearer ' + apiKey,
        'cal-api-version': '2024-08-13'
      },
      payload: JSON.stringify({
        start: startDt.toISOString(),
        eventTypeId: Number(eventTypeId),
        attendee: {
          name: String(guestName || 'Patient').trim(),
          email: String(guestEmail).trim(),
          timeZone: APP_CONFIG.TZ,
          language: 'ar'
        }
      })
    });
    const code = resp.getResponseCode();
    if (code >= 200 && code < 300) {
      return { ok: true };
    }
    return { ok: false, code: code, body: resp.getContentText() };
  } catch (e) {
    return { ok: false, error: String(e && e.message ? e.message : e) };
  }
}

function saveCalApiKey(apiKey) {
  const clean = String(apiKey || '').trim();
  const props = PropertiesService.getScriptProperties();
  try { CacheService.getScriptCache().remove('CAL_AVAIL_BUNDLE_V63'); } catch (e) {}

  if (!clean) {
    props.deleteProperty('CAL_API_KEY');
    return { ok: true, configured: false, connected: false, message: 'تم فصل ربط Cal.com API والعودة لساعات Google Calendar.' };
  }

  props.setProperty('CAL_API_KEY', clean);
  const ss = getSS_();
  const clinics = readClinicsQuickForCal_(ss);
  const bundle = fetchCalAvailabilityBundle_(clinics, true);

  if (!bundle.connected) {
    return {
      ok: true,
      configured: true,
      connected: false,
      error: bundle.error || 'تعذر الاتصال بـ Cal.com — تأكد من صحة المفتاح',
      mappedCount: 0,
      totalClinics: clinics.length
    };
  }

  return {
    ok: true,
    configured: true,
    connected: true,
    apiVersion: bundle.apiVersion,
    mappedCount: bundle.mappedCount,
    totalClinics: clinics.length,
    mappedDetails: bundle.mappedDetails
  };
}

function refreshCalAvailabilityNow() {
  try { CacheService.getScriptCache().remove('CAL_AVAIL_BUNDLE_V63'); } catch (e) {}
  const ss = getSS_();
  const clinics = readClinicsQuickForCal_(ss);
  const bundle = fetchCalAvailabilityBundle_(clinics, true);
  return {
    ok: true,
    configured: bundle.configured,
    connected: bundle.connected,
    apiVersion: bundle.apiVersion || '',
    error: bundle.error || '',
    mappedCount: bundle.mappedCount || 0,
    totalClinics: clinics.length
  };
}

function readClinicsQuickForCal_(ss) {
  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  const out = [];
  if (!clinicsSheet) return out;
  const lastRow = Math.max(clinicsSheet.getLastRow(), 2);
  const rows = clinicsSheet.getRange(2, 1, lastRow - 1, 6).getValues();
  rows.forEach(function(r) {
    const colA = String(r[0] || '').trim();
    if (!colA || colA === 'الخدمة / المرجع' || colA.indexOf('روابط') === 0 || colA.indexOf('معلومات عامة') !== -1) return;
    if (colA.indexOf('الموقع') === 0 || colA.indexOf('تعليمات') === 0 || colA.indexOf('دليل') === 0 || colA.indexOf('واتساب') === 0) return;
    if (!String(r[1] || '').trim() && !String(r[4] || '').trim() && !String(r[5] || '').trim()) return;
    out.push({
      name: colA,
      calFollowUrl: String(r[2] || '').trim(),
      calNewUrl: String(r[3] || '').trim()
    });
  });
  return out;
}

function extractCalSlug_(urlStr) {
  const s = String(urlStr || '').trim().replace(/\?.*$/, '').replace(/\/+$/, '');
  if (!s || s.indexOf('cal.com') === -1) return '';
  const parts = s.split('/');
  return String(parts[parts.length - 1] || '').toLowerCase().trim();
}

function parseCalTimeToMin_(val) {
  if (val === null || val === undefined) return -1;
  const s = String(val).trim();
  const isoM = s.match(/T(\d{1,2}):(\d{2})/);
  if (isoM) return Number(isoM[1]) * 60 + Number(isoM[2]);
  const plainM = s.match(/^(\d{1,2}):(\d{2})/);
  if (plainM) return Number(plainM[1]) * 60 + Number(plainM[2]);
  return -1;
}

function parseCalDateStr_(val) {
  if (!val) return '';
  const m = String(val).trim().match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : '';
}

function parseCalDayIndex_(d) {
  if (typeof d === 'number' && d >= 0 && d <= 6) return d;
  const s = String(d || '').trim().toLowerCase();
  if (/^[0-6]$/.test(s)) return Number(s);
  const map = {
    sunday: 0, sun: 0,
    monday: 1, mon: 1,
    tuesday: 2, tue: 2,
    wednesday: 3, wed: 3,
    thursday: 4, thu: 4,
    friday: 5, fri: 5,
    saturday: 6, sat: 6
  };
  return map.hasOwnProperty(s) ? map[s] : -1;
}

function formatMinArServer_(mins) {
  const norm = ((Math.round(Number(mins) || 0) % 1440) + 1440) % 1440;
  const h24 = Math.floor(norm / 60);
  const mm = ('0' + (norm % 60)).slice(-2);
  const period = h24 >= 12 ? 'م' : 'ص';
  let h12 = h24 % 12;
  if (h12 === 0) h12 = 12;
  return h12 + ':' + mm + ' ' + period;
}

function fetchCalAvailabilityBundle_(clinics, forceRefresh, cacheOnly) {
  const apiKey = getCalApiKey_();
  if (!apiKey) {
    return { configured: false, connected: false, byClinic: {}, mappedCount: 0, mappedDetails: [] };
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'CAL_AVAIL_BUNDLE_V63';
  if (!forceRefresh) {
    try {
      const cached = cache.get(cacheKey);
      if (cached) {
        const parsed = JSON.parse(cached);
        if (parsed && parsed.connected) return parsed;
      }
    } catch (e) {}
    if (cacheOnly) {
      return { configured: true, connected: false, deferred: true, byClinic: {}, mappedCount: 0, mappedDetails: [] };
    }
  }

  let apiVersion = '';
  let rawSchedules = [];
  let rawEventTypes = [];
  let lastError = '';

  // 1) محاولة Cal.com API v2 أولاً (الأحدث والأدق)
  try {
    const sResp = UrlFetchApp.fetch('https://api.cal.com/v2/schedules', {
      method: 'get',
      muteHttpExceptions: true,
      headers: {
        Authorization: 'Bearer ' + apiKey,
        'cal-api-version': '2024-06-11'
      }
    });
    const sCode = sResp.getResponseCode();
    if (sCode === 200) {
      const sJson = JSON.parse(sResp.getContentText() || '{}');
      rawSchedules = Array.isArray(sJson.data) ? sJson.data : [];
      apiVersion = 'v2';

      // جلب أنواع المواعيد لربط كل عيادة بالـ scheduleId الدقيق بتاعها
      try {
        const eResp = UrlFetchApp.fetch('https://api.cal.com/v2/event-types', {
          method: 'get',
          muteHttpExceptions: true,
          headers: {
            Authorization: 'Bearer ' + apiKey,
            'cal-api-version': '2024-06-14'
          }
        });
        if (eResp.getResponseCode() === 200) {
          const eJson = JSON.parse(eResp.getContentText() || '{}');
          if (Array.isArray(eJson.data)) {
            rawEventTypes = eJson.data;
          } else if (eJson.data && Array.isArray(eJson.data.eventTypeGroups)) {
            eJson.data.eventTypeGroups.forEach(function(g) {
              if (Array.isArray(g.eventTypes)) rawEventTypes = rawEventTypes.concat(g.eventTypes);
            });
          }
        }
      } catch (e) {}
    } else {
      lastError = 'v2 HTTP ' + sCode;
    }
  } catch (e) {
    lastError = String(e && e.message ? e.message : e);
  }

  // 2) fallback تلقائي لـ Cal.com API v1 لو المفتاح من الإصدار القديم
  if (!apiVersion) {
    try {
      const sResp1 = UrlFetchApp.fetch('https://api.cal.com/v1/schedules?apiKey=' + encodeURIComponent(apiKey), {
        method: 'get',
        muteHttpExceptions: true
      });
      const sCode1 = sResp1.getResponseCode();
      if (sCode1 === 200) {
        const sJson1 = JSON.parse(sResp1.getContentText() || '{}');
        rawSchedules = Array.isArray(sJson1.schedules) ? sJson1.schedules : [];
        apiVersion = 'v1';

        try {
          const eResp1 = UrlFetchApp.fetch('https://api.cal.com/v1/event-types?apiKey=' + encodeURIComponent(apiKey), {
            method: 'get',
            muteHttpExceptions: true
          });
          if (eResp1.getResponseCode() === 200) {
            const eJson1 = JSON.parse(eResp1.getContentText() || '{}');
            rawEventTypes = Array.isArray(eJson1.event_types) ? eJson1.event_types : [];
          }
        } catch (e) {}
      } else {
        lastError = 'فشل الاتصال بـ Cal.com (كود ' + sCode1 + ') — تأكد من صحة الـ API Key.';
      }
    } catch (e) {
      lastError = 'تعذر الاتصال بخادم Cal.com: ' + (e && e.message ? e.message : String(e));
    }
  }

  if (!apiVersion) {
    return {
      configured: true,
      connected: false,
      apiVersion: '',
      error: lastError || 'مفتاح Cal.com غير صالح أو منتهي الصلاحية.',
      byClinic: {},
      mappedCount: 0,
      mappedDetails: []
    };
  }

  // 3) تحليل الجداول (Schedules) بصيغة موحّدة لـ v2 و v1
  const schedulesById = {};
  const schedulesList = [];
  let defaultScheduleId = null;

  rawSchedules.forEach(function(sc) {
    const id = String(sc.id);
    const weekly = { 0: [], 1: [], 2: [], 3: [], 4: [], 5: [], 6: [] };
    const overrides = {};
    const unavailableDates = {};

    const avArr = Array.isArray(sc.availability) ? sc.availability : [];
    avArr.forEach(function(av) {
      const sMin = parseCalTimeToMin_(av.startTime);
      const eMin = parseCalTimeToMin_(av.endTime);
      const dStr = parseCalDateStr_(av.date);
      if (dStr) {
        if (sMin >= 0 && eMin > sMin) {
          if (!overrides[dStr]) overrides[dStr] = [];
          overrides[dStr].push({ startMin: sMin, endMin: eMin });
        } else {
          unavailableDates[dStr] = true;
        }
      } else if (Array.isArray(av.days) && sMin >= 0 && eMin > sMin) {
        av.days.forEach(function(dayVal) {
          const di = parseCalDayIndex_(dayVal);
          if (di >= 0) weekly[di].push({ startMin: sMin, endMin: eMin });
        });
      }
    });

    const ovArr = Array.isArray(sc.overrides) ? sc.overrides : [];
    ovArr.forEach(function(ov) {
      const dStr = parseCalDateStr_(ov.date);
      if (!dStr) return;
      const sMin = parseCalTimeToMin_(ov.startTime);
      const eMin = parseCalTimeToMin_(ov.endTime);
      if (ov.unavailable === true || sMin < 0 || eMin <= sMin || (sMin === 0 && eMin === 0)) {
        unavailableDates[dStr] = true;
      } else {
        if (!overrides[dStr]) overrides[dStr] = [];
        overrides[dStr].push({ startMin: sMin, endMin: eMin });
      }
    });

    // لو فيه أي يوم له نافذة مفتوحة، نشيله من unavailableDates
    Object.keys(overrides).forEach(function(dStr) {
      if (overrides[dStr] && overrides[dStr].length > 0) {
        delete unavailableDates[dStr];
        overrides[dStr].sort(function(a, b) { return a.startMin - b.startMin; });
      }
    });

    const parsedSched = {
      id: id,
      name: String(sc.name || '').trim(),
      isDefault: Boolean(sc.isDefault),
      weekly: weekly,
      overrides: overrides,
      unavailableDates: unavailableDates
    };
    if (parsedSched.isDefault && !defaultScheduleId) defaultScheduleId = id;
    schedulesById[id] = parsedSched;
    schedulesList.push(parsedSched);
  });

  // 4) بناء فهرس ربط Event Types -> scheduleId بالـ slug وباسم العيادة
  const scheduleIdBySlug = {};
  const scheduleIdByDetectedClinic = {};
  rawEventTypes.forEach(function(et) {
    const slug = String(et.slug || '').toLowerCase().trim();
    const title = String(et.title || '').trim();
    const sid = (et.scheduleId !== null && et.scheduleId !== undefined) ? String(et.scheduleId) : defaultScheduleId;
    if (!sid || !schedulesById[sid]) return;
    if (slug) scheduleIdBySlug[slug] = sid;
    const det = detectClinic_(title + ' ' + slug, '', '');
    if (det !== 'غير محدد' && !scheduleIdByDetectedClinic[det]) {
      scheduleIdByDetectedClinic[det] = sid;
    }
  });

  // 5) ربط كل عيادة بالجدول بتاعها في Cal.com
  const byClinic = {};
  const mappedDetails = [];
  (clinics || []).forEach(function(c) {
    const slug1 = extractCalSlug_(c.calFollowUrl);
    const slug2 = extractCalSlug_(c.calNewUrl);
    let sid = (slug1 && scheduleIdBySlug[slug1]) || (slug2 && scheduleIdBySlug[slug2]) || scheduleIdByDetectedClinic[c.name] || null;

    if (!sid) {
      for (let i = 0; i < schedulesList.length; i++) {
        if (detectClinic_(schedulesList[i].name, '', '') === c.name) {
          sid = schedulesList[i].id;
          break;
        }
      }
    }

    if (sid && schedulesById[sid]) {
      byClinic[c.name] = schedulesById[sid];
      mappedDetails.push({ clinic: c.name, scheduleName: schedulesById[sid].name || ('#' + sid) });
    }
  });

  const result = {
    configured: true,
    connected: true,
    apiVersion: apiVersion,
    error: '',
    byClinic: byClinic,
    mappedCount: mappedDetails.length,
    mappedDetails: mappedDetails
  };

  try {
    const serialized = JSON.stringify(result);
    if (serialized.length < 95000) {
      cache.put(cacheKey, serialized, 900);
    }
  } catch (e) {}

  return result;
}

function resolveCalHoursForDate_(calBundle, clinicName, dateStr) {
  if (!calBundle || !calBundle.connected || !calBundle.byClinic) return null;
  const sched = calBundle.byClinic[clinicName];
  if (!sched || !dateStr) return null;

  let windows = null;
  let source = '';

  if (sched.overrides && sched.overrides[dateStr] && sched.overrides[dateStr].length > 0) {
    windows = sched.overrides[dateStr];
    source = 'cal_override';
  } else if (sched.unavailableDates && sched.unavailableDates[dateStr]) {
    return {
      source: 'cal_unavailable',
      windows: [],
      startMin: 15 * 60,
      endMin: 15 * 60,
      rawOpenMin: 0,
      label: 'مغلق في Cal.com'
    };
  } else {
    const dt = new Date(dateStr + 'T12:00:00Z');
    const dow = dt.getUTCDay();
    const wList = (sched.weekly && sched.weekly[dow]) ? sched.weekly[dow] : [];
    if (wList.length > 0) {
      windows = wList;
      source = 'cal_weekly';
    } else {
      return {
        source: 'cal_unavailable',
        windows: [],
        startMin: 15 * 60,
        endMin: 15 * 60,
        rawOpenMin: 0,
        label: 'غير مفتوح في Cal.com'
      };
    }
  }

  let totalMin = 0;
  let minStart = windows[0].startMin;
  let maxEnd = windows[0].endMin;
  const parts = [];
  windows.forEach(function(w) {
    const dur = Math.max(0, w.endMin - w.startMin);
    totalMin += dur;
    if (w.startMin < minStart) minStart = w.startMin;
    if (w.endMin > maxEnd) maxEnd = w.endMin;
    parts.push(formatMinArServer_(w.startMin) + ' - ' + formatMinArServer_(w.endMin));
  });

  return {
    source: source,
    windows: windows,
    startMin: minStart,
    endMin: maxEnd,
    rawOpenMin: totalMin,
    label: parts.join(' + ')
  };
}

function calcEffectiveCalOpenMin_(calDay, dayBlocks) {
  if (!calDay || !calDay.windows || !calDay.windows.length) return 0;
  let eff = 0;
  calDay.windows.forEach(function(w) {
    let wDur = Math.max(0, w.endMin - w.startMin);
    (dayBlocks || []).forEach(function(bl) {
      const ov = Math.max(0, Math.min(w.endMin, bl.endMin) - Math.max(w.startMin, bl.startMin));
      wDur = Math.max(0, wDur - ov);
    });
    eff += wDur;
  });
  return eff;
}


// =========================================================================
// V6.4: المزامنة التلقائية لصور المرضى من فولدر Orthodontics على Google Drive
// =========================================================================
function detectClinicFromFolderName_(folderName) {
  const hay = String(folderName || '').toLowerCase();
  if (hay.indexOf('bendary') !== -1 || hay.indexOf('بنداري') !== -1) return 'Bendary Dental Clinic';
  if (hay.indexOf('sdc') !== -1 || hay.indexOf('سرور') !== -1) return 'سرور لطب الأسنان • SDC';
  if (hay.indexOf('perla') !== -1 || hay.indexOf('بيرلا') !== -1) return 'Perla Dental Clinic';
  if (hay.indexOf('eldawaa') !== -1 || hay.indexOf('el dawaa') !== -1 || hay.indexOf('dawaa') !== -1 || hay.indexOf('الدواء') !== -1) return 'Dar Eldawaa';
  if (hay.indexOf('eterna') !== -1 || hay.indexOf('إيتيرنا') !== -1 || hay.indexOf('ايتيرنا') !== -1 || hay.indexOf('zayed') !== -1) return 'Eterna Dental Clinic';
  if (hay.indexOf('smile') !== -1 || hay.indexOf('mokattam') !== -1 || hay.indexOf('moqattam') !== -1 || hay.indexOf('المقطم') !== -1 || hay.indexOf('سمايل') !== -1) return 'Dr. Smile';
  if (hay.indexOf('alaa') !== -1 || hay.indexOf('علاء') !== -1 || hay.indexOf('nasr') !== -1) return 'Alaa Eldin Dental Clinic';
  if (hay.indexOf('paradise') !== -1 || hay.indexOf('بارادايس') !== -1 || hay.indexOf('october') !== -1) return 'Paradise Dental Clinic';
  if (hay.indexOf('kerdasa') !== -1 || hay.indexOf('كرداسة') !== -1) return 'Kerdasa Dental Clinic';
  // عيادات أخرى خارج الـ 9 (تُعلَّم عشان ما تتطابقش بالغلط مع عيادة تانية)
  if (hay.indexOf('cornerstone') !== -1 || hay.indexOf('maadi') !== -1 || hay.indexOf('forigners') !== -1 || hay.indexOf('foreigners') !== -1 || hay.indexOf('glowy') !== -1 || hay.indexOf('salam') !== -1) {
    return '__OTHER_CLINIC__';
  }
  return '';
}

function stripClinicWordsFromFolder_(folderName) {
  return String(folderName || '')
    .replace(/\b(bendary|sdc|perladent|perla|dar\s*el\s*dawaa|eldawaa|el\s*dawaa|dawaa|eterna|dr\.?\s*smile|smile|mokattam|moqattam|alaa\s*el\s*din|alaaeldin|paradise|kerdasa|cornerstone|maadi|forigners|foreigners|clinic|dental|ortho|orthodontics)\b/gi, ' ')
    .replace(/[\(\)\[\]\-_•|]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function arabicToLatinPhonetic_(str) {
  const s = String(str || '').trim();
  if (!/[\u0600-\u06FF]/.test(s)) return s;
  // خريطة أسماء شائعة أولاً لضمان دقة عالية
  const wordDict = {
    'محمد': 'mohamed', 'احمد': 'ahmed', 'محمود': 'mahmoud', 'عبدالله': 'abdallah',
    'عبدالرحمن': 'abdelrahman', 'خالد': 'khaled', 'عمر': 'omar', 'يوسف': 'youssef',
    'شريف': 'sherif', 'طارق': 'tarek', 'مهند': 'mohanad', 'حسن': 'hassan',
    'حمزة': 'hamza', 'حمزه': 'hamza', 'كريم': 'karim', 'علي': 'ali', 'براء': 'baraa',
    'جنى': 'jana', 'جني': 'jana', 'سارة': 'sara', 'ساره': 'sara', 'فرح': 'farah',
    'يمنى': 'yomna', 'يمني': 'yomna', 'نيفين': 'neveen', 'مارينا': 'marina',
    'كنزي': 'kenzy', 'جودي': 'joudy', 'مريم': 'maryem', 'فاطمة': 'fatma', 'فاطمه': 'fatma',
    'هايدي': 'haidy', 'سما': 'sama', 'اميرة': 'amira', 'اميره': 'amira', 'ندى': 'nada',
    'ندي': 'nada', 'اسراء': 'esraa', 'منة': 'menna', 'منه': 'menna', 'علا': 'ola',
    'نور': 'nour', 'روان': 'rawan', 'مى': 'mai', 'مي': 'mai', 'نسمة': 'nesma', 'نسمه': 'nesma',
    'عائشة': 'aesha', 'عائشه': 'aesha', 'صفية': 'safia', 'صفيه': 'safia', 'رحمة': 'rahma',
    'رحمه': 'rahma', 'رانيا': 'rania', 'كريمة': 'karima', 'كريمه': 'karima', 'دعاء': 'doaa',
    'هدير': 'hadeer', 'دنيا': 'donia', 'رقية': 'rokaia', 'رقيه': 'rokaia', 'مرام': 'maram',
    'رنيم': 'raneem', 'هدى': 'huda', 'هدي': 'huda', 'رميساء': 'romaisaa', 'سلمى': 'salma',
    'سلمي': 'salma', 'سليمة': 'salima', 'سليمه': 'salima', 'حلا': 'hala', 'هالة': 'hala',
    'ايه': 'aya', 'اية': 'aya', 'هاجر': 'hager', 'ايمان': 'iman', 'سمر': 'samar',
    'يارا': 'yara', 'لينا': 'lina', 'ليان': 'lian', 'لجين': 'lojain', 'ملك': 'malak',
    'ملاك': 'malak', 'شهد': 'shahd', 'امنية': 'omnia', 'امنيه': 'omnia', 'داليا': 'dalia',
    'حنين': 'haneen', 'مروان': 'marwan', 'انس': 'anas', 'ياسين': 'yassin', 'اسر': 'aser',
    'فريدة': 'farida', 'فريده': 'farida', 'جوري': 'joury', 'روني': 'rony', 'مصطفى': 'mostafa',
    'مصطفي': 'mostafa', 'ايهاب': 'ehab', 'عز': 'ezz', 'ابراهيم': 'ibrahim', 'سامي': 'samy',
    'يحيى': 'yehya', 'يحيي': 'yehya', 'اماني': 'amany', 'جاسم': 'jasim', 'كادي': 'kady',
    'كندة': 'kenda', 'كنده': 'kenda', 'حمدي': 'hamdy', 'ادهم': 'adham', 'سليم': 'selim',
    'طلعت': 'talaat', 'حماد': 'hammad', 'اسامة': 'osama', 'اسامه': 'osama', 'سمير': 'samir'
  };
  const charMap = {
    'ا': 'a', 'أ': 'a', 'إ': 'i', 'آ': 'a', 'ب': 'b', 'ت': 't', 'ث': 's', 'ج': 'g',
    'ح': 'h', 'خ': 'kh', 'د': 'd', 'ذ': 'z', 'ر': 'r', 'ز': 'z', 'س': 's', 'ش': 'sh',
    'ص': 's', 'ض': 'd', 'ط': 't', 'ظ': 'z', 'ع': 'a', 'غ': 'g', 'ف': 'f', 'ق': 'k',
    'ك': 'k', 'ل': 'l', 'م': 'm', 'ن': 'n', 'ه': 'h', 'ة': 'a', 'و': 'o', 'ي': 'y',
    'ى': 'a', 'ئ': 'e', 'ؤ': 'o', 'ء': ''
  };
  const cleanAr = s.replace(/[أإآ]/g, 'ا').replace(/[\u064B-\u0652]/g, '');
  return cleanAr.split(/\s+/).map(function(w) {
    if (wordDict[w]) return wordDict[w];
    if (!/[\u0600-\u06FF]/.test(w)) return w;
    let out = '';
    for (let i = 0; i < w.length; i++) {
      out += charMap.hasOwnProperty(w[i]) ? charMap[w[i]] : w[i];
    }
    return out;
  }).join(' ');
}

function phoneticKey_(name) {
  let s = arabicToLatinPhonetic_(String(name || ''))
    .toLowerCase()
    .replace(/\(.*?\)/g, ' ')
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!s) return '';
  s = s
    .replace(/ph/g, 'f')
    .replace(/kh/g, 'k')
    .replace(/sh/g, 's')
    .replace(/ou/g, 'u')
    .replace(/oo/g, 'u')
    .replace(/ee/g, 'i')
    .replace(/ae/g, 'a')
    .replace(/ai/g, 'a')
    .replace(/ei/g, 'i')
    .replace(/y/g, 'i')
    .replace(/e/g, 'i')
    .replace(/o/g, 'u')
    .replace(/q/g, 'k')
    .replace(/c/g, 'k')
    .replace(/j/g, 'g')
    .replace(/(.)\1+/g, '$1');
  return s.trim();
}

function levenshtein_(a, b) {
  if (a === b) return 0;
  if (!a) return b.length;
  if (!b) return a.length;
  const m = a.length;
  const n = b.length;
  if (Math.abs(m - n) > 3) return 99;
  const dp = [];
  for (let i = 0; i <= m; i++) {
    dp[i] = [i];
  }
  for (let j = 0; j <= n; j++) {
    dp[0][j] = j;
  }
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
    }
  }
  return dp[m][n];
}

function matchDriveFolderToPatient_(folderName, patients) {
  const clinicHint = detectClinicFromFolderName_(folderName);
  if (clinicHint === '__OTHER_CLINIC__') return null;

  const fullKey = phoneticKey_(folderName);
  const stripped = stripClinicWordsFromFolder_(folderName);
  const nameKey = phoneticKey_(stripped || folderName);
  if (!nameKey || nameKey.length < 2) return null;

  const fTokens = nameKey.split(' ').filter(function(w) { return w.length >= 2; });
  const firstToken = fTokens[0] || '';

  let best = null;
  let bestScore = 0;
  let secondScore = 0;

  patients.forEach(function(p) {
    // إذا كان اسم الفولدر يحتوي على اسم عيادة محدد، نقصر التطابق على نفس العيادة لمنع تداخل الأسماء المتشابهة
    if (clinicHint && p.clinic !== clinicHint) {
      // استثناء وحيد: لو الاسم الكامل قبل حذف اسم العيادة مطابق 100% (مثل: Safia Alaa Eldin)
      if (!p.phonetic || p.phonetic !== fullKey || fTokens.length < 2) return;
    }

    const pKey = p.phonetic;
    if (!pKey) return;
    const pTokens = p.phoneticTokens;
    let sc = 0;

    if (pKey === nameKey || pKey === fullKey) {
      sc = 100;
    } else if (fTokens.length >= 2 && pTokens.length >= 2) {
      let matchedToks = 0;
      fTokens.forEach(function(ft) {
        for (let k = 0; k < pTokens.length; k++) {
          const d = levenshtein_(ft, pTokens[k]);
          if (d === 0 || (ft.length >= 4 && d <= 1)) { matchedToks++; break; }
        }
      });
      if (matchedToks >= 2) sc = 85 + matchedToks * 4;
      else if (matchedToks === 1 && pTokens.length === 1 && clinicHint && p.clinic === clinicHint) sc = 72;
    } else if (firstToken && firstToken.length >= 3) {
      const pFirst = pTokens[0] || '';
      const d = levenshtein_(firstToken, pFirst);
      if (d === 0) {
        sc = (pTokens.length === 1) ? 92 : 76;
      } else if (firstToken.length >= 4 && d === 1) {
        sc = (pTokens.length === 1) ? 80 : 66;
      }
    }

    if (sc > 0 && clinicHint && p.clinic === clinicHint) sc += 15;
    if (sc > 0 && p.status === 'نشط') sc += 3;

    if (sc > bestScore) {
      secondScore = bestScore;
      bestScore = sc;
      best = p;
    } else if (sc > secondScore) {
      secondScore = sc;
    }
  });

  // لا نربط تلقائياً إلا لو الثقة عالية ولا يوجد تعادل غامض بين مريضين
  if (!best || bestScore < 72) return null;
  if (!clinicHint && fTokens.length === 1 && secondScore >= bestScore - 4) return null;
  return best;
}

function isCategoryOrSkipFolder_(name) {
  const n = String(name || '').toLowerCase().trim();
  const skip = { work: true, dismissed: true };
  if (skip[n]) return 'skip';
  const cats = {
    'new waiting': true, 'aligners': true, 'growth': true, 'dental': true,
    'twin block': true, 'bimax': true, 'spacing': true, 'impacted canine': true,
    'div 1': true, 'div 2': true, 'crowding': true, 'class iii': true,
    'class ii': true, 'class ii sub': true, 'open bite': true, 'deep bite': true,
    'e to e': true, 'retreatment': true, 'transposition': true,
    'untitled folder': true, 'new folder with items': true, 'cases': true, 'patients': true
  };
  if (cats[n]) return 'category';
  return 'patient_candidate';
}

function isStageSubfolder_(name) {
  const n = String(name || '').toLowerCase().trim();
  if (/debond|after|final|post|retainer/.test(n)) return 'بعد (After)';
  if (/before|pre|initial|start/.test(n)) return 'قبل (Before)';
  if (/progress|follow|edited|mid|new folder/.test(n)) return 'أثناء (Progress)';
  return '';
}

function collectPatientFoldersRecursive_(folder, depth, outList) {
  if (depth > 3) return;
  const subIt = folder.getFolders();
  while (subIt.hasNext()) {
    const sub = subIt.next();
    const sName = sub.getName() || '';
    const kind = isCategoryOrSkipFolder_(sName);
    if (kind === 'skip') continue;
    if (kind === 'category') {
      collectPatientFoldersRecursive_(sub, depth + 1, outList);
    } else {
      outList.push({ id: sub.getId(), name: sName, folder: sub });
    }
  }
}

function collectImagesInPatientFolder_(folder, stageOverride, depth, outImages) {
  if (depth > 2) return;
  const filesIt = folder.getFiles();
  while (filesIt.hasNext()) {
    const f = filesIt.next();
    const mime = String(f.getMimeType() || '').toLowerCase();
    const fname = String(f.getName() || '');
    if (mime.indexOf('image/') === 0 || /\.(jpg|jpeg|png|webp|heic)$/i.test(fname)) {
      if (fname.indexOf('._') === 0 || fname.indexOf('.') === 0) continue;
      outImages.push({
        file: f,
        id: f.getId(),
        name: fname,
        dateMs: (f.getLastUpdated() || f.getDateCreated() || new Date()).getTime(),
        stageHint: stageOverride || ''
      });
    }
  }
  const subIt = folder.getFolders();
  while (subIt.hasNext()) {
    const sub = subIt.next();
    const stage = isStageSubfolder_(sub.getName()) || stageOverride || 'أثناء (Progress)';
    collectImagesInPatientFolder_(sub, stage, depth + 1, outImages);
  }
}

function getOrthoArchiveFolder_() {
  if (APP_CONFIG.ORTHO_ARCHIVE_FOLDER_ID) {
    try {
      return DriveApp.getFolderById(APP_CONFIG.ORTHO_ARCHIVE_FOLDER_ID);
    } catch (e) {}
  }
  const it = DriveApp.getFoldersByName('Orthodontics');
  while (it.hasNext()) {
    const f = it.next();
    try {
      if (f.getOwner() && f.getOwner().getEmail() === APP_CONFIG.DOCTOR_EMAIL) return f;
    } catch (e) {
      return f;
    }
  }
  throw new Error('لم يتم العثور على فولدر Orthodontics على Google Drive.');
}

function importFolderImagesForPatient_(folder, patient, existingFileIds, photosSheet, deadlineMs) {
  const imgs = [];
  collectImagesInPatientFolder_(folder, '', 0, imgs);
  if (!imgs.length) return { added: 0, timedOut: false, totalFound: 0 };

  imgs.sort(function(a, b) { return a.dateMs - b.dateMs; });
  const minMs = imgs[0].dateMs;
  const maxMs = imgs[imgs.length - 1].dateMs;
  const spanDays = (maxMs - minMs) / 86400000;

  const newRows = [];
  let timedOut = false;

  for (let i = 0; i < imgs.length; i++) {
    if (deadlineMs && new Date().getTime() > deadlineMs) {
      timedOut = true;
      break;
    }
    const im = imgs[i];
    if (existingFileIds[im.id]) continue;

    // تأكيد صلاحية العرض عشان الصور تفتح مباشرة على آيفون PWA بدون الحاجة لتسجيل جوجل
    try {
      if (im.file.getSharingAccess() !== DriveApp.Access.ANYONE_WITH_LINK) {
        im.file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      }
    } catch (e) {}

    let cat = im.stageHint;
    if (!cat) {
      if (spanDays < 20) {
        cat = 'قبل (Before)';
      } else if ((im.dateMs - minMs) / 86400000 <= 15) {
        cat = 'قبل (Before)';
      } else if ((maxMs - im.dateMs) / 86400000 <= 15 && isDebondedStatus_(patient.status)) {
        cat = 'بعد (After)';
      } else {
        cat = 'أثناء (Progress)';
      }
    }

    const dtStr = Utilities.formatDate(new Date(im.dateMs), APP_CONFIG.TZ, 'yyyy-MM-dd');
    const phId = 'DRV_' + im.id.slice(-10) + '_' + i;
    const viewUrl = 'https://drive.google.com/file/d/' + im.id + '/view';
    newRows.push([phId, patient.row, patient.name, patient.clinic, dtStr, cat, 'مزامنة تلقائية من Drive', im.id, viewUrl]);
    existingFileIds[im.id] = true;
  }

  if (newRows.length > 0) {
    const startRow = photosSheet.getLastRow() + 1;
    photosSheet.getRange(startRow, 1, newRows.length, 9).setValues(newRows);
    SpreadsheetApp.flush();
  }

  return { added: newRows.length, timedOut: timedOut, totalFound: imgs.length };
}

function syncDrivePatientPhotos(options) {
  const opts = options || {};
  const maxSeconds = Number(opts.maxSeconds) || 35;
  const deadlineMs = new Date().getTime() + maxSeconds * 1000;

  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const photosSheet = getOrCreatePhotosSheet_(ss);

  // قراءة كل المرضى وبناء الفهرس الصوتي
  const patients = [];
  if (pSheet && pSheet.getLastRow() >= 2) {
    const rows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 8).getValues();
    rows.forEach(function(r, idx) {
      const nm = String(r[0] || '').trim();
      if (!nm) return;
      const pk = phoneticKey_(nm);
      patients.push({
        row: idx + 2,
        name: nm,
        clinic: String(r[2] || '').trim(),
        status: String(r[7] || '').trim(),
        phonetic: pk,
        phoneticTokens: pk ? pk.split(' ').filter(function(w) { return w.length >= 2; }) : []
      });
    });
  }

  // قراءة الصور المسجلة مسبقاً لمنع التكرار
  const existingFileIds = {};
  if (photosSheet.getLastRow() >= 2) {
    photosSheet.getRange(2, 8, photosSheet.getLastRow() - 1, 1).getValues().forEach(function(r) {
      const fid = String(r[0] || '').trim();
      if (fid) existingFileIds[fid] = true;
    });
  }

  const rootFolder = getOrthoArchiveFolder_();
  const candidateFolders = [];
  collectPatientFoldersRecursive_(rootFolder, 0, candidateFolders);

  let matchedFoldersCount = 0;
  let totalAddedPhotos = 0;
  let processedMatched = 0;
  let remainingMatched = 0;
  const matchedSummary = [];
  const unmatchedFolders = [];
  let hitTimeout = false;

  for (let i = 0; i < candidateFolders.length; i++) {
    const cf = candidateFolders[i];
    const pat = matchDriveFolderToPatient_(cf.name, patients);
    if (!pat) {
      unmatchedFolders.push({ folderId: cf.id, folderName: cf.name });
      continue;
    }
    matchedFoldersCount++;
    if (hitTimeout) {
      remainingMatched++;
      continue;
    }
    const res = importFolderImagesForPatient_(cf.folder, pat, existingFileIds, photosSheet, deadlineMs);
    processedMatched++;
    totalAddedPhotos += res.added;
    if (res.added > 0) {
      matchedSummary.push({ patientName: pat.name, clinic: pat.clinic, folderName: cf.name, added: res.added });
    }
    if (res.timedOut) {
      hitTimeout = true;
      remainingMatched++;
    }
  }

  return {
    ok: true,
    done: !hitTimeout,
    totalCandidateFolders: candidateFolders.length,
    matchedFoldersCount: matchedFoldersCount,
    processedMatched: processedMatched,
    remainingFolders: remainingMatched,
    addedPhotos: totalAddedPhotos,
    matchedSummary: matchedSummary.slice(0, 30),
    unmatchedFolders: unmatchedFolders.slice(0, 40),
    unmatchedTotal: unmatchedFolders.length
  };
}

function linkDriveFolderToPatient(folderId, patientRow) {
  const row = Number(patientRow);
  const fid = String(folderId || '').trim();
  if (!fid || !row || row < 2) throw new Error('اختر الفولدر والمريض أولاً');

  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = pSheet.getRange(row, 1, 1, 8).getValues()[0];
  const pat = {
    row: row,
    name: String(vals[0] || '').trim(),
    clinic: String(vals[2] || '').trim(),
    status: String(vals[7] || '').trim()
  };
  if (!pat.name) throw new Error('المريض غير موجود');

  const photosSheet = getOrCreatePhotosSheet_(ss);
  const existingFileIds = {};
  if (photosSheet.getLastRow() >= 2) {
    photosSheet.getRange(2, 8, photosSheet.getLastRow() - 1, 1).getValues().forEach(function(r) {
      const id = String(r[0] || '').trim();
      if (id) existingFileIds[id] = true;
    });
  }

  const folder = DriveApp.getFolderById(fid);
  const res = importFolderImagesForPatient_(folder, pat, existingFileIds, photosSheet, new Date().getTime() + 40000);
  return { ok: true, added: res.added, totalFound: res.totalFound, patientName: pat.name };
}


// =========================================================================
// V6.5: استوديو تخصيص كارت المريض الفاخر (VIP Luxury Pass) + المزامنة مع Drive
// =========================================================================
function defaultVipDesignConfig_() {
  return {
    theme: 'champagne',
    finish: 'royal',
    layoutMode: 'top_pills',
    logoMode: 'full',
    welcomeSub: 'Orthodontics VIP Patient Pass',
    announcement: '',
    whatsappNumber: '',
    showJourney: true,
    showElastics: true,
    showPhotos: true,
    showGuides: true,
    showWhatsapp: true,
    showReview: true,
    showEmergency: true,
    showConcierge: true,
    showReferral: true,
    showPreVisit: true,
    showBlackVip: true,
    showColorPicker: true,
    showCareKit: true,
    showVipOffers: true,
    showMilestoneStory: false,
    requirePhoneLast4: false,
    showInstallments: false,
    instaPayHandle: '',
    prepayDiscountPct: 5,
    installmentAmountEgp: 1500,
    prepayOfferText: 'سدّد 3 أقساط مقدماً واحصل على خصم 5% أو تنظيف وتلميع مجاني ✨',
    bracesColors: defaultBracesColorsList_(),
    careKitItems: defaultCareKitItems_(),
    customCss: '',
    source: 'default',
    updatedMs: 0
  };
}

function mergeVipDesign_(base, over) {
  const res = {};
  Object.keys(base).forEach(function(k) { res[k] = base[k]; });
  if (!over || typeof over !== 'object') return res;
  const allowedThemes = {
    champagne: true, obsidian_gold: true, emerald_signature: true,
    royal_navy: true, pearl_minimal: true, rose_marble: true
  };
  const allowedFinishes = { royal: true, glass: true, minimal: true };
  const allowedLayouts = { top_pills: true, bottom_tabs: true, hub_grid: true, accordion_flow: true };
  const allowedLogos = { full: true, emblem: true };

  if (over.theme && allowedThemes[String(over.theme)]) res.theme = String(over.theme);
  if (over.finish && allowedFinishes[String(over.finish)]) res.finish = String(over.finish);
  if (over.layoutMode && allowedLayouts[String(over.layoutMode)]) res.layoutMode = String(over.layoutMode);
  if (over.logoMode && allowedLogos[String(over.logoMode)]) res.logoMode = String(over.logoMode);
  if (over.welcomeSub !== undefined) res.welcomeSub = String(over.welcomeSub || '').trim();
  if (over.announcement !== undefined) res.announcement = String(over.announcement || '').trim();
  if (over.whatsappNumber !== undefined) res.whatsappNumber = String(over.whatsappNumber || '').trim();
  if (over.instaPayHandle !== undefined) res.instaPayHandle = String(over.instaPayHandle || '').trim();
  if (over.prepayOfferText !== undefined) res.prepayOfferText = String(over.prepayOfferText || '').trim();
  if (over.prepayDiscountPct !== undefined) {
    const dp = Math.max(1, Math.min(30, Math.round(Number(over.prepayDiscountPct) || 5)));
    res.prepayDiscountPct = dp;
  }
  if (over.installmentAmountEgp !== undefined) {
    const ia = Math.max(0, Math.round(Number(over.installmentAmountEgp) || 0));
    res.installmentAmountEgp = ia;
  }

  ['showJourney', 'showElastics', 'showPhotos', 'showGuides', 'showWhatsapp', 'showReview', 'showEmergency', 'showConcierge', 'showReferral', 'showPreVisit', 'showBlackVip', 'showColorPicker', 'showCareKit', 'showVipOffers', 'showMilestoneStory', 'requirePhoneLast4', 'showInstallments'].forEach(function(bk) {
    if (typeof over[bk] === 'boolean') res[bk] = over[bk];
  });
  if (over.customCss !== undefined) res.customCss = String(over.customCss || '');
  if (Array.isArray(over.bracesColors)) {
    const cleanCols = [];
    over.bracesColors.forEach(function(c) {
      if (!c || !c.name) return;
      const hx = String(c.hex || '').trim();
      if (!/^#[0-9a-fA-F]{6}$/.test(hx)) return;
      cleanCols.push({
        name: String(c.name).trim().slice(0, 40),
        hex: hx.toLowerCase(),
        active: c.active !== false
      });
    });
    if (cleanCols.length > 0) res.bracesColors = cleanCols;
  }
  if (Array.isArray(over.careKitItems)) {
    const cleanKit = [];
    over.careKitItems.forEach(function(it) {
      if (!it || !it.name) return;
      const nm = String(it.name).trim().slice(0, 60);
      if (!nm) return;
      const pr = Math.max(0, Math.round(Number(it.price) || 0));
      cleanKit.push({
        ico: String(it.ico || '🪥').trim().slice(0, 8) || '🪥',
        name: nm,
        price: pr,
        active: it.active !== false
      });
    });
    if (cleanKit.length > 0) res.careKitItems = cleanKit;
  }
  return res;
}

function getVipDesignFolder_() {
  if (APP_CONFIG.VIP_DESIGN_FOLDER_ID) {
    try { return DriveApp.getFolderById(APP_CONFIG.VIP_DESIGN_FOLDER_ID); } catch (e) {}
  }
  const it = DriveApp.getFoldersByName('VIP Card Design');
  if (it.hasNext()) return it.next();
  return null;
}

function getLatestFileByNameInFolder_(folder, fileName) {
  if (!folder) return null;
  const it = folder.getFilesByName(fileName);
  let best = null;
  let bestMs = -1;
  while (it.hasNext()) {
    const f = it.next();
    if (f.isTrashed()) continue;
    const ms = (f.getLastUpdated() || f.getDateCreated() || new Date(0)).getTime();
    if (ms > bestMs) { bestMs = ms; best = f; }
  }
  return best;
}

function getVipDesignConfig_(ss, forceRefresh) {
  const cache = CacheService.getScriptCache();
  const cacheKey = 'VIP_DESIGN_CFG_V65';
  if (!forceRefresh) {
    try {
      const cached = cache.get(cacheKey);
      if (cached) return JSON.parse(cached);
    } catch (e) {}
  }

  let cfg = defaultVipDesignConfig_();
  let sheetUpdatedMs = 0;

  // 1) قراءة الإعداد المحفوظ في الشيت
  try {
    const sh = ss.getSheetByName(APP_CONFIG.FINANCE_CONFIG_SHEET);
    if (sh && sh.getLastRow() >= 2) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      rows.forEach(function(r) {
        if (String(r[0] || '').trim() !== 'APP_SETTING') return;
        const k = String(r[1] || '').trim();
        if (k === 'VIP_DESIGN_JSON' && r[2]) {
          try {
            cfg = mergeVipDesign_(cfg, JSON.parse(String(r[2])));
            cfg.source = 'sheet';
          } catch (e) {}
        } else if (k === 'VIP_DESIGN_UPDATED_MS' && r[2]) {
          sheetUpdatedMs = Number(r[2]) || 0;
        }
      });
    }
  } catch (e) {}

  // 2) فحص Google Drive فقط عند التحديث اليدوي (forceRefresh) لتجنب بطء DriveApp في كل فتحة!
  if (forceRefresh) {
  try {
    const folder = getVipDesignFolder_();
    if (folder) {
      const jsonFile = getLatestFileByNameInFolder_(folder, 'vip_design.json');
      if (jsonFile) {
        const driveMs = jsonFile.getLastUpdated().getTime();
        if (driveMs > sheetUpdatedMs + 2000 || cfg.source === 'default') {
          try {
            const parsed = JSON.parse(jsonFile.getBlob().getDataAsString('UTF-8') || '{}');
            cfg = mergeVipDesign_(cfg, parsed);
            cfg.source = 'drive';
            cfg.updatedMs = driveMs;
          } catch (e) {}
        }
      }
      const cssFile = getLatestFileByNameInFolder_(folder, 'vip_custom.css');
      if (cssFile) {
        const cssText = String(cssFile.getBlob().getDataAsString('UTF-8') || '').trim();
        if (cssText) cfg.customCss = cssText;
      }
    }
  } catch (e) {}
  }

  if (!cfg.updatedMs) cfg.updatedMs = sheetUpdatedMs || new Date().getTime();

  try {
    const serialized = JSON.stringify(cfg);
    if (serialized.length < 90000) cache.put(cacheKey, serialized, 21600);
  } catch (e) {}

  return cfg;
}

function saveVipDesignConfig(payload) {
  const ss = getSS_();
  const cfgSh = getOrCreateFinanceConfigSheet_(ss);
  const current = getVipDesignConfig_(ss, true);
  const merged = mergeVipDesign_(current, payload || {});
  const nowMs = new Date().getTime();
  merged.updatedMs = nowMs;
  merged.source = 'sheet';

  const toStore = {};
  Object.keys(merged).forEach(function(k) {
    if (k !== 'customCss' && k !== 'source') toStore[k] = merged[k];
  });
  const jsonStr = JSON.stringify(toStore, null, 2);

  upsertConfigRow_(cfgSh, 'APP_SETTING', 'VIP_DESIGN_JSON', jsonStr, 'إعدادات تصميم كارت المريض VIP');
  upsertConfigRow_(cfgSh, 'APP_SETTING', 'VIP_DESIGN_UPDATED_MS', nowMs, 'آخر تحديث لتصميم كارت المريض');
  SpreadsheetApp.flush();

  // مزامنة نفس الملف في فولدر VIP Card Design على Google Drive
  try {
    const folder = getVipDesignFolder_();
    if (folder) {
      const existing = getLatestFileByNameInFolder_(folder, 'vip_design.json');
      if (existing) {
        existing.setContent(jsonStr);
      } else {
        folder.createFile('vip_design.json', jsonStr, MimeType.PLAIN_TEXT);
      }
    }
  } catch (e) {}

  try { CacheService.getScriptCache().remove('VIP_DESIGN_CFG_V65'); } catch (e) {}
  return { ok: true, vipDesign: merged };
}

function refreshVipDesignFromDrive() {
  const ss = getSS_();
  try { CacheService.getScriptCache().remove('VIP_DESIGN_CFG_V65'); } catch (e) {}
  // تصفير التوقيت في الشيت مؤقتاً لفرض قراءة أحدث ملف من Drive لو موجود
  const folder = getVipDesignFolder_();
  const jsonFile = folder ? getLatestFileByNameInFolder_(folder, 'vip_design.json') : null;
  if (jsonFile) {
    const parsed = JSON.parse(jsonFile.getBlob().getDataAsString('UTF-8') || '{}');
    const merged = mergeVipDesign_(defaultVipDesignConfig_(), parsed);
    const nowMs = jsonFile.getLastUpdated().getTime();
    const cfgSh = getOrCreateFinanceConfigSheet_(ss);
    upsertConfigRow_(cfgSh, 'APP_SETTING', 'VIP_DESIGN_JSON', JSON.stringify(merged), 'مسحوب من Drive');
    upsertConfigRow_(cfgSh, 'APP_SETTING', 'VIP_DESIGN_UPDATED_MS', nowMs, 'توقيت Drive');
    SpreadsheetApp.flush();
  }
  const latest = getVipDesignConfig_(ss, true);
  return { ok: true, vipDesign: latest };
}


// =========================================================================
// V6.6: بوابة الموقع الرسمي الفاخر (بيانات عامة للعيادات والروابط والثيم فقط)
// =========================================================================
function clinicNameToSlug_(name) {
  const s = String(name || '').toLowerCase();
  if (s.indexOf('bendary') !== -1 || s.indexOf('بنداري') !== -1) return 'bendary';
  if (s.indexOf('sdc') !== -1 || s.indexOf('سرور') !== -1) return 'sdc';
  if (s.indexOf('perla') !== -1 || s.indexOf('بيرلا') !== -1) return 'perla';
  if (s.indexOf('eterna') !== -1 || s.indexOf('إيتيرنا') !== -1 || s.indexOf('ايتيرنا') !== -1) return 'eterna';
  if (s.indexOf('kerdasa') !== -1 || s.indexOf('كرداسة') !== -1) return 'kerdasa';
  if (s.indexOf('eldawaa') !== -1 || s.indexOf('الدواء') !== -1) return 'eldawaa';
  if (s.indexOf('smile') !== -1 || s.indexOf('سمايل') !== -1) return 'smile';
  if (s.indexOf('paradise') !== -1 || s.indexOf('بارادايس') !== -1) return 'paradise';
  if (s.indexOf('alaa') !== -1 || s.indexOf('علاء') !== -1) return 'alaa';
  return s.replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
}

function getPublicSiteData() {
  const ss = getSS_();
  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  const reviewLinksByClinic = readClinicReviewLinks_(ss);
  const vipDesign = getVipDesignConfig_(ss, false);

  const clinics = [];
  let afterBondingUrl = getNewSiteBaseUrl_() + '?g=after-bonding';
  let retainerUrl = getNewSiteBaseUrl_() + '?g=retainer';
  let mainWhatsappUrl = '';

  if (clinicsSheet && clinicsSheet.getLastRow() >= 2) {
    const rows = clinicsSheet.getRange(2, 1, clinicsSheet.getLastRow() - 1, 9).getValues();
    rows.forEach(function(r) {
      const colA = String(r[0] || '').trim();
      if (!colA || colA === 'الخدمة / المرجع' || colA.indexOf('روابط') === 0 || colA.indexOf('معلومات عامة') !== -1) return;

      if (
        colA.indexOf('الموقع') === 0 ||
        colA.indexOf('تعليمات') === 0 ||
        colA.indexOf('دليل') === 0 ||
        colA.indexOf('واتساب') === 0
      ) {
        const linkUrl = rewriteLegacySiteUrlsInText_(String(r[2] || '').trim());
        if (linkUrl) {
          if (colA.indexOf('تعليمات') === 0) afterBondingUrl = linkUrl;
          else if (colA.indexOf('دليل') === 0) retainerUrl = linkUrl;
          else if (colA.indexOf('واتساب') === 0) mainWhatsappUrl = linkUrl;
        }
        return;
      }

      if (!String(r[1] || '').trim() && !String(r[4] || '').trim() && !String(r[5] || '').trim()) return;

      const secPhone = String(r[7] || '').trim();
      const secWa = (secPhone && secPhone !== '—') ? normalizePhoneForWa_(secPhone) : '';
      const mapsUrl = String(r[4] || '').trim();

      clinics.push({
        name: colA,
        slug: clinicNameToSlug_(colA),
        area: String(r[1] || '').trim(),
        calFollowUrl: String(r[2] || '').trim(),
        calNewUrl: String(r[3] || '').trim(),
        mapsUrl: mapsUrl,
        bookingUrl: normalizeToNewSiteUrl_(r[5], colA),
        reviewUrl: reviewLinksByClinic[colA] || mapsUrl || '',
        secretaryWa: secWa
      });
    });
  }

  return {
    ok: true,
    brandName: 'Dr.Mahmoud Azmy',
    clinics: clinics,
    afterBondingUrl: afterBondingUrl,
    retainerUrl: retainerUrl,
    mainWhatsappUrl: mainWhatsappUrl,
    vipDesign: vipDesign
  };
}


// =========================================================================
// V6.7: منظومة التقييم الرقمي المجاني للتقويم الشفاف (Clear Aligners Leads)
// =========================================================================
function getOrCreateAlignerLeadsSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.ALIGNER_LEADS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.ALIGNER_LEADS_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow([
      'LeadID', 'Token', 'تاريخ الطلب', 'اسم المريض', 'الموبايل', 'المنطقة',
      'المسار', 'مركز الأشعة', 'المشكلة / الهدف', 'رابط ملفات Drive', 'رابط خارجي للمريض',
      'الحالة', 'الملاءمة للألاينر', 'المدة التقديرية', 'العيادة المقترحة', 'ملاحظة الدكتور', 'آخر متابعة'
    ]);
    sh.getRange('A1:Q1').setFontWeight('bold').setBackground('#14120e').setFontColor('#f3dc98');
    sh.setFrozenRows(1);
  }
  return sh;
}

function suggestClinicForArea_(areaStr) {
  const a = String(areaStr || '').toLowerCase();
  if (a.indexOf('تجمع') !== -1 || a.indexOf('قاهرة جديدة') !== -1 || a.indexOf('perla') !== -1) return 'Perla Dental Clinic';
  if (a.indexOf('زايد') !== -1 || a.indexOf('zayed') !== -1 || a.indexOf('eterna') !== -1) return 'Eterna Dental Clinic';
  if (a.indexOf('منيل') !== -1 || a.indexOf('روضة') !== -1 || a.indexOf('معادي') !== -1) return 'Bendary Dental Clinic';
  if (a.indexOf('مقطم') !== -1) return 'Dr. Smile';
  if (a.indexOf('مدينة نصر') !== -1 || a.indexOf('نصر') !== -1) return 'Alaa Eldin Dental Clinic';
  if (a.indexOf('كرداسة') !== -1 || a.indexOf('هرم') !== -1 || a.indexOf('فيصل') !== -1) return 'Kerdasa Dental Clinic';
  if (a.indexOf('أكتوبر') !== -1 || a.indexOf('اكتوبر') !== -1) return 'Paradise Dental Clinic';
  return 'Perla Dental Clinic';
}

function submitAlignerLead(payload) {
  const p = payload || {};
  const name = String(p.name || '').trim();
  const phone = String(p.phone || '').trim();
  const area = String(p.area || '').trim();
  const mode = String(p.mode || 'upload').trim(); // 'upload' or 'referral'
  const center = String(p.center || '').trim();
  const concern = String(p.concern || '').trim();
  const externalLink = String(p.externalLink || '').trim();
  const files = Array.isArray(p.files) ? p.files : [];

  if (!name) throw new Error('يرجى كتابة الاسم الكامل');
  if (!phone) throw new Error('يرجى كتابة رقم الواتساب للتواصل وإرسال التقييم');

  const ss = getSS_();
  const sh = getOrCreateAlignerLeadsSheet_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');

  let folderUrl = '';
  let uploadedCount = 0;

  if (files.length > 0) {
    const root = getOrCreateSubFolder_(DriveApp.getRootFolder(), APP_CONFIG.ALIGNER_DRIVE_FOLDER);
    const folderName = todayStr + ' - ' + name + (area ? ' (' + area + ')' : '');
    const leadFolder = getOrCreateSubFolder_(root, folderName);
    folderUrl = leadFolder.getUrl();

    files.slice(0, 12).forEach(function(fl, idx) {
      if (!fl || !fl.base64Data) return;
      const cleanB64 = String(fl.base64Data).replace(/^data:[^;]+;base64,/, '');
      const bytes = Utilities.base64Decode(cleanB64);
      const mime = String(fl.mimeType || 'image/jpeg');
      const rawName = String(fl.fileName || ('file_' + (idx + 1) + '.jpg')).replace(/[\/\\:*?"<>|]/g, '_');
      const blob = Utilities.newBlob(bytes, mime, rawName);
      const created = leadFolder.createFile(blob);
      try {
        created.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (e) {}
      uploadedCount++;
    });
  }

  // التحقق لو نفس المريض كان مطلّع روشتة قبل كده ورجع يرفع الملف الآن (نحدّث نفس الصف بدل التكرار)
  const normPh = normalizePhoneForWa_(phone);
  const phTail = normPh.length >= 9 ? normPh.slice(-9) : '';
  let updatedExistingRow = -1;
  let leadId = '';
  let token = '';

  if (mode === 'upload' && phTail && sh.getLastRow() >= 2) {
    const existingRows = sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues();
    for (let i = existingRows.length - 1; i >= 0; i--) {
      const ePh = normalizePhoneForWa_(existingRows[i][4]);
      const eStatus = String(existingRows[i][11] || '').trim();
      if (ePh.length >= 9 && ePh.slice(-9) === phTail && eStatus === 'بانتظار الأشعة') {
        updatedExistingRow = i + 2;
        leadId = String(existingRows[i][0] || '').trim();
        token = String(existingRows[i][1] || '').trim();
        break;
      }
    }
  }

  const suggestedClinic = suggestClinicForArea_(area);
  const initialStatus = (mode === 'upload') ? 'بانتظار تقييم الدكتور' : 'بانتظار الأشعة';
  const modeLabel = (mode === 'upload') ? 'رفع Ortho File (' + uploadedCount + ' ملف)' : 'روشتة أشعة (' + (center || 'مركز معتمد') + ')';

  if (updatedExistingRow > 0) {
    sh.getRange(updatedExistingRow, 7).setValue(modeLabel);
    if (center) sh.getRange(updatedExistingRow, 8).setValue(center);
    if (concern) sh.getRange(updatedExistingRow, 9).setValue(concern);
    if (folderUrl) sh.getRange(updatedExistingRow, 10).setValue(folderUrl);
    if (externalLink) sh.getRange(updatedExistingRow, 11).setValue(externalLink);
    sh.getRange(updatedExistingRow, 12).setValue('بانتظار تقييم الدكتور');
    sh.getRange(updatedExistingRow, 17).setValue(todayStr);
  } else {
    leadId = 'AL_' + new Date().getTime();
    token = Utilities.getUuid().replace(/-/g, '').slice(0, 14);
    sh.appendRow([
      leadId,
      token,
      todayStr,
      name,
      phone ? "'" + phone : '',
      area,
      modeLabel,
      center,
      concern,
      folderUrl,
      externalLink,
      initialStatus,
      '',
      '',
      suggestedClinic,
      '',
      todayStr
    ]);
  }
  SpreadsheetApp.flush();

  // إشعار إيميل فوري للدكتور لما مريض يرفع Ortho File جديد
  if (mode === 'upload') {
    try {
      MailApp.sendEmail({
        to: APP_CONFIG.DOCTOR_EMAIL,
        subject: '✨ Ortho File جديد للتقييم (Clear Aligners): ' + name + (area ? ' — ' + area : ''),
        body: 'وصل ملف تقويم شفاف (Ortho File) جديد للتقييم خلال 48–72 ساعة:\n\n' +
          '👤 الاسم: ' + name + '\n' +
          '📱 الموبايل: ' + phone + '\n' +
          '📍 المنطقة: ' + (area || 'غير محددة') + '\n' +
          '🏥 العيادة المقترحة: ' + suggestedClinic + '\n' +
          (center ? '🩻 مركز الأشعة: ' + center + '\n' : '') +
          (concern ? '🦷 الهدف / المشكلة: ' + concern + '\n' : '') +
          (folderUrl ? '📂 فولدر الملفات على Drive:\n' + folderUrl + '\n' : '') +
          (externalLink ? '🔗 رابط خارجي مرفق:\n' + externalLink + '\n' : '') +
          '\n🕒 وقت الإرسال: ' + stamp + '\n\nافتح التطبيق ← ⚡ ← ✨ تقييمات الألاينر لكتابة التقييم وإرساله بضغطة.'
      });
    } catch (e) {}
  }

  return {
    ok: true,
    leadId: leadId,
    token: token,
    mode: mode,
    uploadedCount: uploadedCount,
    suggestedClinic: suggestedClinic,
    dateDisplay: todayStr
  };
}

function readAllAlignerLeads_(ss, todayStr) {
  const sh = ss.getSheetByName(APP_CONFIG.ALIGNER_LEADS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 17).getValues();
  const list = [];
  rows.forEach(function(r, idx) {
    const id = String(r[0] || '').trim();
    if (!id) return;
    const status = String(r[11] || '').trim();
    if (status === 'مغلق' || status === 'ملغي') return;
    const createdDate = toDateStr_(r[2]);
    const phone = String(r[4] || '').replace(/^'/, '').trim();
    const lastFollow = toDateStr_(r[16]) || createdDate;
    const daysWaiting = createdDate ? daysBetween_(createdDate, todayStr) : 0;
    const daysSinceFollow = lastFollow ? daysBetween_(lastFollow, todayStr) : 0;

    list.push({
      sheetRow: idx + 2,
      id: id,
      token: String(r[1] || '').trim(),
      createdDate: createdDate,
      name: String(r[3] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      area: String(r[5] || '').trim(),
      modeLabel: String(r[6] || '').trim(),
      center: String(r[7] || '').trim(),
      concern: String(r[8] || '').trim(),
      driveFolderUrl: String(r[9] || '').trim(),
      externalLink: String(r[10] || '').trim(),
      status: status || 'بانتظار تقييم الدكتور',
      suitability: String(r[12] || '').trim(),
      estDuration: String(r[13] || '').trim(),
      recommendedClinic: String(r[14] || '').trim(),
      doctorNote: String(r[15] || '').trim(),
      lastFollowDate: lastFollow,
      daysWaiting: daysWaiting,
      needsFollowUp: (status === 'بانتظار الأشعة' && daysSinceFollow >= 3) || (status === 'تم التقييم' && daysSinceFollow >= 3)
    });
  });
  return list.reverse();
}

function updateAlignerLead(payload, role) {
  const p = payload || {};
  const leadId = String(p.id || '').trim();
  if (!leadId) throw new Error('معرف الطلب غير صالح');

  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.ALIGNER_LEADS_SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('سجل التقييمات غير موجود');

  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  let targetRow = -1;
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === leadId) {
      targetRow = i + 2;
      break;
    }
  }
  if (targetRow < 2) throw new Error('لم يتم العثور على الطلب');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  if (p.status !== undefined) sh.getRange(targetRow, 12).setValue(String(p.status).trim());
  if (role === 'doctor') {
    if (p.suitability !== undefined) sh.getRange(targetRow, 13).setValue(String(p.suitability).trim());
    if (p.estDuration !== undefined) sh.getRange(targetRow, 14).setValue(String(p.estDuration).trim());
    if (p.recommendedClinic !== undefined) sh.getRange(targetRow, 15).setValue(String(p.recommendedClinic).trim());
    if (p.doctorNote !== undefined) sh.getRange(targetRow, 16).setValue(String(p.doctorNote).trim());
  }
  sh.getRange(targetRow, 17).setValue(todayStr);
  SpreadsheetApp.flush();

  const rowVals = sh.getRange(targetRow, 1, 1, 17).getValues()[0];
  return {
    ok: true,
    token: String(rowVals[1] || '').trim(),
    status: String(rowVals[11] || '').trim()
  };
}

function deleteAlignerLead(leadId) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.ALIGNER_LEADS_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(leadId)) {
      sh.deleteRow(i + 2);
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function getAlignerReport(token) {
  const cleanTk = String(token || '').trim();
  if (!cleanTk) throw new Error('رابط التقييم غير صالح');

  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.ALIGNER_LEADS_SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('التقييم غير موجود');

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 17).getValues();
  let found = null;
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][1] || '').trim() === cleanTk) {
      found = rows[i];
      break;
    }
  }
  if (!found) throw new Error('رابط التقييم غير صالح أو غير موجود');

  const clinicName = String(found[14] || '').trim() || suggestClinicForArea_(found[5]);
  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  let bookingUrl = normalizeToNewSiteUrl_('', clinicName);
  let cal30Url = '';
  let mapsUrl = '';
  let clinicArea = String(found[5] || '').trim();
  let secWa = '';

  if (clinicsSheet && clinicsSheet.getLastRow() >= 2) {
    const cRows = clinicsSheet.getRange(2, 1, clinicsSheet.getLastRow() - 1, 9).getValues();
    for (let j = 0; j < cRows.length; j++) {
      if (String(cRows[j][0] || '').trim() === clinicName) {
        clinicArea = String(cRows[j][1] || '').trim() || clinicArea;
        cal30Url = String(cRows[j][3] || '').trim();
        mapsUrl = String(cRows[j][4] || '').trim();
        bookingUrl = normalizeToNewSiteUrl_(cRows[j][5], clinicName) || bookingUrl;
        const sp = String(cRows[j][7] || '').trim();
        if (sp && sp !== '—') secWa = normalizePhoneForWa_(sp);
        break;
      }
    }
  }

  return {
    ok: true,
    name: String(found[3] || '').trim(),
    createdDate: toDateStr_(found[2]),
    area: clinicArea,
    center: String(found[7] || '').trim(),
    concern: String(found[8] || '').trim(),
    status: String(found[11] || '').trim(),
    suitability: String(found[12] || '').trim(),
    estDuration: String(found[13] || '').trim(),
    recommendedClinic: clinicName,
    doctorNote: String(found[15] || '').trim(),
    bookingUrl: cal30Url || bookingUrl,
    clinicPageUrl: bookingUrl,
    mapsUrl: mapsUrl,
    secWa: secWa
  };
}


// =========================================================================
// V6.8: الإرسال الجماعي لكارت المريض VIP (توليد الكل + واتساب API + إيميل + متابعة الإرسال)
// =========================================================================
function readAllPortalMeta_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.PORTAL_SHEET);
  const tokensByRow = {};
  const sentByRow = {};
  const activatedByRow = {};
  const sheetRowByPatientRow = {};
  if (!sh || sh.getLastRow() < 2) {
    return { tokensByRow: tokensByRow, sentByRow: sentByRow, activatedByRow: activatedByRow, sheetRowByPatientRow: sheetRowByPatientRow };
  }
  const cols = Math.max(sh.getLastColumn(), 6);
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues();
  rows.forEach(function(r, idx) {
    const tk = String(r[0] || '').trim();
    const rn = Number(r[1]);
    if (tk && rn) {
      tokensByRow[rn] = tk;
      sheetRowByPatientRow[rn] = idx + 2;
      const sentVal = r[4];
      if (sentVal) {
        sentByRow[rn] = (sentVal instanceof Date)
          ? Utilities.formatDate(sentVal, APP_CONFIG.TZ, 'yyyy-MM-dd')
          : String(sentVal).trim();
      }
      const actVal = cols >= 6 ? r[5] : '';
      if (actVal) {
        activatedByRow[rn] = (actVal instanceof Date)
          ? Utilities.formatDate(actVal, APP_CONFIG.TZ, 'yyyy-MM-dd')
          : String(actVal).trim();
      }
    }
  });
  return { tokensByRow: tokensByRow, sentByRow: sentByRow, activatedByRow: activatedByRow, sheetRowByPatientRow: sheetRowByPatientRow };
}

function generateAllPatientPortalTokens(payload) {
  const p = payload || {};
  const clinicFilter = String(p.clinic || 'الكل').trim();
  const onlyActive = p.onlyActive !== false;

  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const sh = getOrCreatePortalSheet_(ss);
  const meta = readAllPortalMeta_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  const newRows = [];
  let totalTarget = 0;

  if (pSheet && pSheet.getLastRow() >= 2) {
    const pRows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 8).getValues();
    pRows.forEach(function(r, idx) {
      const name = String(r[0] || '').trim();
      if (!name) return;
      const clinic = String(r[2] || '').trim();
      const status = String(r[7] || '').trim();
      if (onlyActive && status !== 'نشط') return;
      if (clinicFilter && clinicFilter !== 'الكل' && clinic !== clinicFilter) return;

      const rowNum = idx + 2;
      totalTarget++;
      if (!meta.tokensByRow[rowNum]) {
        const tk = Utilities.getUuid().replace(/-/g, '').slice(0, 14);
        meta.tokensByRow[rowNum] = tk;
        newRows.push([tk, rowNum, name, todayStr, '']);
      }
    });
  }

  if (newRows.length > 0) {
    sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 5).setValues(newRows);
    SpreadsheetApp.flush();
  }

  return {
    ok: true,
    createdCount: newRows.length,
    totalTarget: totalTarget,
    tokensByRow: meta.tokensByRow
  };
}

function markPortalCardSent(patientRow, channel) {
  const row = Number(patientRow);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  const ss = getSS_();
  const sh = getOrCreatePortalSheet_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const label = todayStr + (channel ? ' (' + String(channel).trim() + ')' : '');

  let portalRow = -1;
  if (sh.getLastRow() >= 2) {
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (Number(rows[i][1]) === row) {
        portalRow = i + 2;
        break;
      }
    }
  }

  if (portalRow < 2) {
    const res = getOrCreatePatientPortalToken(row);
    const meta = readAllPortalMeta_(ss);
    portalRow = meta.sheetRowByPatientRow[row] || sh.getLastRow();
  }

  sh.getRange(portalRow, 5).setValue(label);
  SpreadsheetApp.flush();
  return { ok: true, sentAt: label };
}

function getWaCloudConfigInternal_() {
  const props = PropertiesService.getScriptProperties();
  return {
    phoneNumberId: String(props.getProperty('WA_PHONE_NUMBER_ID') || '').trim(),
    accessToken: String(props.getProperty('WA_ACCESS_TOKEN') || '').trim(),
    templateName: String(props.getProperty('WA_VIP_TEMPLATE_NAME') || 'vip_card_pass').trim(),
    templateLang: String(props.getProperty('WA_VIP_TEMPLATE_LANG') || 'ar').trim()
  };
}

function getWaCloudConfigPublic_() {
  const cfg = getWaCloudConfigInternal_();
  return {
    configured: Boolean(cfg.phoneNumberId && cfg.accessToken),
    phoneNumberId: cfg.phoneNumberId,
    templateName: cfg.templateName,
    templateLang: cfg.templateLang
  };
}

function saveWaCloudConfig(payload) {
  const p = payload || {};
  const props = PropertiesService.getScriptProperties();
  if (p.clear) {
    props.deleteProperty('WA_PHONE_NUMBER_ID');
    props.deleteProperty('WA_ACCESS_TOKEN');
    props.deleteProperty('WA_VIP_TEMPLATE_NAME');
    props.deleteProperty('WA_VIP_TEMPLATE_LANG');
    return { ok: true, config: getWaCloudConfigPublic_() };
  }

  const pid = String(p.phoneNumberId || '').trim();
  const tok = String(p.accessToken || '').trim();
  const tpl = String(p.templateName || 'vip_card_pass').trim();
  const lang = String(p.templateLang || 'ar').trim();

  if (pid) props.setProperty('WA_PHONE_NUMBER_ID', pid);
  if (tok) props.setProperty('WA_ACCESS_TOKEN', tok);
  props.setProperty('WA_VIP_TEMPLATE_NAME', tpl || 'vip_card_pass');
  props.setProperty('WA_VIP_TEMPLATE_LANG', lang || 'ar');

  return { ok: true, config: getWaCloudConfigPublic_() };
}

function sendBulkVipCardsAuto(payload) {
  const p = payload || {};
  const channel = String(p.channel || 'whatsapp_api').trim(); // 'whatsapp_api' | 'email'
  const clinicFilter = String(p.clinic || 'الكل').trim();
  const onlyUnsent = p.onlyUnsent !== false;
  const onlyActive = p.onlyActive !== false;
  const baseUrl = String(p.baseUrl || '').trim();
  const maxBatch = Math.min(45, Math.max(1, Number(p.maxBatch) || 35));
  const useFreeText = Boolean(p.useFreeText);
  const customGreeting = String(p.customGreeting || '').trim();

  if (!baseUrl) throw new Error('رابط التطبيق (baseUrl) مطلوب لتوليد روابط الكروت.');

  // توليد أي كروت ناقصة أولاً دفعة واحدة
  generateAllPatientPortalTokens({ clinic: clinicFilter, onlyActive: onlyActive });

  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const portalSh = getOrCreatePortalSheet_(ss);
  const meta = readAllPortalMeta_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  const targets = [];
  if (pSheet && pSheet.getLastRow() >= 2) {
    const rows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 8).getValues();
    rows.forEach(function(r, idx) {
      const name = String(r[0] || '').trim();
      if (!name) return;
      const rowNum = idx + 2;
      const clinic = String(r[2] || '').trim();
      const status = String(r[7] || '').trim();
      if (onlyActive && status !== 'نشط') return;
      if (clinicFilter && clinicFilter !== 'الكل' && clinic !== clinicFilter) return;
      if (onlyUnsent && meta.sentByRow[rowNum]) return;

      const tk = meta.tokensByRow[rowNum];
      if (!tk) return;
      const phone = String(r[1] || '').replace(/^'/, '').trim();
      const waPhone = normalizePhoneForWa_(phone);
      const email = String(r[4] || '').trim();

      targets.push({
        row: rowNum,
        portalRow: meta.sheetRowByPatientRow[rowNum],
        name: name,
        clinic: clinic,
        waPhone: waPhone,
        email: email,
        magicUrl: baseUrl + '?p=' + encodeURIComponent(tk)
      });
    });
  }

  let sentCount = 0;
  let failedCount = 0;
  let skippedMissingContact = 0;
  const errors = [];

  if (channel === 'whatsapp_api') {
    const waCfg = getWaCloudConfigInternal_();
    if (!waCfg.phoneNumberId || !waCfg.accessToken) {
      throw new Error('يرجى إدخال بيانات WhatsApp Cloud API (Phone Number ID + Access Token) من زر الإعدادات أولاً.');
    }

    const withPhone = targets.filter(function(t) {
      if (!t.waPhone) { skippedMissingContact++; return false; }
      return true;
    });
    const batch = withPhone.slice(0, maxBatch);
    const remainingCount = Math.max(0, withPhone.length - batch.length);
    const apiEndpoint = 'https://graph.facebook.com/v21.0/' + waCfg.phoneNumberId + '/messages';

    batch.forEach(function(t) {
      let bodyObj = null;
      if (useFreeText) {
        const msgTxt = customGreeting
          ? customGreeting.replace(/\{name\}/g, t.name).replace(/\{clinic\}/g, t.clinic).replace(/\{link\}/g, t.magicUrl)
          : ('أهلاً يا ' + t.name + ' 👋 ده كارت متابعة التقويم الشخصي الخاص بك مع د. محمود عزمي 🦷✨\n' +
             'تقدر منه تشوف ميعادك الجاي، عداد رحلتك، اللوكيشن، وتعليمات التقويم — وكمان تبلّغنا فوراً لو فيه أي طوارئ:\n' + t.magicUrl);
        bodyObj = {
          messaging_product: 'whatsapp',
          to: t.waPhone,
          type: 'text',
          text: { preview_url: true, body: msgTxt }
        };
      } else {
        bodyObj = {
          messaging_product: 'whatsapp',
          to: t.waPhone,
          type: 'template',
          template: {
            name: waCfg.templateName,
            language: { code: waCfg.templateLang || 'ar' },
            components: [
              {
                type: 'body',
                parameters: [
                  { type: 'text', text: t.name },
                  { type: 'text', text: t.magicUrl }
                ]
              }
            ]
          }
        };
      }

      try {
        const resp = UrlFetchApp.fetch(apiEndpoint, {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + waCfg.accessToken },
          payload: JSON.stringify(bodyObj),
          muteHttpExceptions: true
        });
        const code = resp.getResponseCode();
        if (code >= 200 && code < 300) {
          sentCount++;
          if (t.portalRow >= 2) {
            portalSh.getRange(t.portalRow, 5).setValue(todayStr + ' (WA API)');
          }
        } else {
          failedCount++;
          let errText = 'HTTP ' + code;
          try {
            const ej = JSON.parse(resp.getContentText() || '{}');
            if (ej.error && ej.error.message) errText = ej.error.message;
          } catch (e) {}
          if (errors.length < 5) errors.push(t.name + ': ' + errText);
        }
      } catch (e) {
        failedCount++;
        if (errors.length < 5) errors.push(t.name + ': ' + (e && e.message ? e.message : String(e)));
      }
      Utilities.sleep(220);
    });

    SpreadsheetApp.flush();
    return {
      ok: true,
      channel: 'whatsapp_api',
      sentCount: sentCount,
      failedCount: failedCount,
      skippedMissingContact: skippedMissingContact,
      remainingCount: remainingCount,
      errors: errors
    };
  }

  if (channel === 'email') {
    const quota = MailApp.getRemainingDailyQuota();
    const withEmail = targets.filter(function(t) {
      if (!t.email || t.email.indexOf('@') === -1) { skippedMissingContact++; return false; }
      return true;
    });
    const limit = Math.min(maxBatch, Math.max(0, quota - 5));
    const batch = withEmail.slice(0, limit);
    const remainingCount = Math.max(0, withEmail.length - batch.length);

    batch.forEach(function(t) {
      const htmlBody =
        '<div dir="rtl" style="font-family:Tahoma,Arial,sans-serif;background:#0b0b0e;color:#f5efe4;padding:24px;border-radius:16px;max-width:520px;margin:0 auto;border:1px solid #d4af37;">' +
        '<div style="text-align:center;border-bottom:1px solid rgba(212,175,55,0.35);padding-bottom:14px;margin-bottom:16px;">' +
        '<div style="font-size:24px;font-weight:700;color:#faf5ea;direction:ltr;">Dr.Mahmoud Azmy</div>' +
        '<div style="font-size:11px;letter-spacing:2px;color:#d4af37;direction:ltr;">ORTHODONTICS VIP PATIENT PASS</div>' +
        '</div>' +
        '<p style="font-size:16px;font-weight:bold;color:#ffffff;">أهلاً يا ' + t.name + ' 👋</p>' +
        '<p style="font-size:14px;line-height:1.7;color:#d6cebe;">جهّزنالك <b>كارت متابعة التقويم الشخصي (VIP Pass)</b> الخاص بك في عيادة <b>' + t.clinic + '</b>. تقدر منه في أي وقت تشوف ميعادك القادم، عداد رحلة التقويم، اللوكيشن، تعليمات العناية، وكمان تبلّغنا فوراً لو حصلت أي طوارئ.</p>' +
        '<div style="text-align:center;margin:22px 0;">' +
        '<a href="' + t.magicUrl + '" style="display:inline-block;background:#d4af37;color:#120f08;text-decoration:none;font-weight:bold;font-size:15px;padding:12px 28px;border-radius:999px;">🌟 افتح كارت الـ VIP الخاص بك</a>' +
        '</div>' +
        '<p style="font-size:11.5px;color:#9e9586;text-align:center;">يمكنك حفظ الرابط على شاشة موبايلك لسهولة الوصول في أي وقت.</p>' +
        '</div>';

      try {
        MailApp.sendEmail({
          to: t.email,
          subject: '🌟 كارت متابعة التقويم الشخصي (VIP) — Dr.Mahmoud Azmy',
          body: 'أهلاً يا ' + t.name + '\nافتح كارت متابعة التقويم الشخصي الخاص بك مع د. محمود عزمي من هنا:\n' + t.magicUrl,
          htmlBody: htmlBody
        });
        sentCount++;
        if (t.portalRow >= 2) {
          portalSh.getRange(t.portalRow, 5).setValue(todayStr + ' (إيميل)');
        }
      } catch (e) {
        failedCount++;
        if (errors.length < 5) errors.push(t.name + ': ' + (e && e.message ? e.message : String(e)));
      }
    });

    SpreadsheetApp.flush();
    return {
      ok: true,
      channel: 'email',
      sentCount: sentCount,
      failedCount: failedCount,
      skippedMissingContact: skippedMissingContact,
      remainingCount: remainingCount,
      remainingQuota: MailApp.getRemainingDailyQuota(),
      errors: errors
    };
  }

  throw new Error('قناة الإرسال غير معروفة');
}


// =========================================================================
// V7.0: منظومة التفاعل النفسي والذكي (الفرز البصري + المساعد الذكي + المطاط + الدعوة الذهبية)
// =========================================================================
function resolvePatientRowByToken_(ss, token) {
  const cleanTk = String(token || '').trim();
  if (!cleanTk) return 0;
  const pSh = ss.getSheetByName(APP_CONFIG.PORTAL_SHEET);
  if (!pSh || pSh.getLastRow() < 2) return 0;
  const rows = pSh.getRange(2, 1, pSh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === cleanTk) {
      return Number(rows[i][1]) || 0;
    }
  }
  return 0;
}

function findPatientBookedTimeOnCalendar_(patientName, patientPhone, dateStr) {
  try {
    if (!dateStr) return null;
    const d = dateStr.split('-');
    if (d.length !== 3) return null;
    const cal = getClinicsCalendar_();
    if (!cal) return null;
    const dayStart = new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), 0, 0, 0);
    const dayEnd = new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), 23, 59, 59);
    const events = cal.getEvents(dayStart, dayEnd);
    const cleanName = normalizeName_(patientName);
    const normPhone = normalizePhoneForWa_(patientPhone);
    const pTail = normPhone.length >= 9 ? normPhone.slice(-9) : '';

    for (let i = 0; i < events.length; i++) {
      const ev = events[i];
      const title = ev.getTitle() || '';
      if (title.indexOf('عيادة ') === 0 || title.indexOf('مغلق -') === 0) continue;
      const desc = ev.getDescription() || '';
      const digits = (title + ' ' + desc).replace(/[^\d]/g, '');
      const hay = normalizeName_(title + ' ' + desc);
      const matchPhone = pTail && digits.indexOf(pTail) !== -1;
      const matchName = cleanName.length >= 3 && hay.indexOf(cleanName) !== -1;
      if (matchPhone || matchName) {
        const st = ev.getStartTime();
        const en = ev.getEndTime();
        return {
          eventId: ev.getId(),
          startMs: st.getTime(),
          timeAr: formatTimeAr_(st),
          startIso: Utilities.formatDate(st, APP_CONFIG.TZ, "yyyyMMdd'T'HHmmss"),
          endIso: Utilities.formatDate(en, APP_CONFIG.TZ, "yyyyMMdd'T'HHmmss"),
          durationMin: Math.max(15, Math.round((en - st) / 60000))
        };
      }
    }
  } catch (e) {}
  return null;
}

// -------------------------------------------------------------------------
// 1) الفرز البصري الذكي للطوارئ (Gemini Vision Triage + Fallback إكلينيكي)
// -------------------------------------------------------------------------
function triageEmergencySmart_(issueType, note, photoBase64, photoMime, patientName, clinic, alignerPlan) {
  const isAligner = Boolean(alignerPlan);
  const defaultRes = buildRuleBasedEmergencyTriage_(issueType, note, patientName, clinic, alignerPlan);
  const apiKey = getGeminiApiKey_();
  if (apiKey.length <= 10) return defaultRes;

  try {
    const treatmentLine = isAligner
      ? ('نوع التقويم: تقويم شفاف (Clear Aligners) — القالب الحالي #' + alignerPlan.currentTray + ' من ' + alignerPlan.totalTrays + ' (ممنوع ذكر أسلاك أو براكتس معدنية).')
      : 'نوع التقويم: تقويم ثابت (Braces).';
    const prompt =
      'أنت مساعد طبي ذكي متخصص في تقويم الأسنان تعمل مع د. محمود عزمي (مصر).\n' +
      'حلل بلاغ الطوارئ التالي (والصورة المرفقة إن وجدت) وأعطِ فرزاً مبدئياً دقيقاً وهادئاً:\n' +
      'المريض: ' + patientName + ' | العيادة: ' + clinic + '\n' +
      treatmentLine + '\n' +
      'نوع البلاغ: ' + issueType + '\n' +
      'وصف المريض: ' + (note || 'بدون تفاصيل إضافية') + '\n\n' +
      'أرجع JSON فقط بهذه الحقول بالضبط بدون أي نص خارج الـ JSON:\n' +
      '{\n' +
      '  "urgencyLevel": "high" | "med" | "low",\n' +
      '  "urgencyLabel": "عاجل (خلال 48 ساعة)" | "متوسط (يحتاج مراجعة)" | "ينتظر الميعاد القادم",\n' +
      '  "doctorSummary": "ملاحظة إكلينيكية مختصرة من سطر واحد للدكتور تصف ما يظهر في الصورة أو البلاغ",\n' +
      '  "patientTip": "نصيحة إسعاف أولي هادئة ومطمئنة جداً بالعامية المصرية (سطرين) يستريح بيها المريض فوراً بدون أي تشخيص قاطع أو أدوية",\n' +
      '  "suggestedWaReply": "رسالة واتساب جاهزة ومهذبة يبعتها الدكتور للمريض باسمه"\n' +
      '}';

    const parts = [{ text: prompt }];
    const cleanB64 = String(photoBase64 || '').replace(/^data:[^;]+;base64,/, '').trim();
    if (cleanB64) {
      parts.push({ inlineData: { mimeType: photoMime || 'image/jpeg', data: cleanB64 } });
    }

    const res = callGeminiModels_(apiKey, parts, true);
    if (res.ok && res.text) {
      const parsed = JSON.parse(String(res.text).replace(/^```json\s*/i, '').replace(/```$/i, '').trim());
      if (parsed && parsed.patientTip && parsed.doctorSummary) {
        return {
          source: cleanB64 ? ('Gemini Vision (' + res.model + ')') : ('Gemini AI (' + res.model + ')'),
          urgencyLevel: (parsed.urgencyLevel === 'high' || parsed.urgencyLevel === 'low') ? parsed.urgencyLevel : 'med',
          urgencyLabel: String(parsed.urgencyLabel || defaultRes.urgencyLabel),
          doctorSummary: String(parsed.doctorSummary),
          patientTip: String(parsed.patientTip),
          suggestedWaReply: String(parsed.suggestedWaReply || defaultRes.suggestedWaReply)
        };
      }
    }
  } catch (e) {}

  return defaultRes;
}

function buildRuleBasedEmergencyTriage_(issueType, note, patientName, clinic, alignerPlan) {
  const hay = (String(issueType || '') + ' ' + String(note || '')).toLowerCase();
  const isAligner = Boolean(alignerPlan) || /قالب|ألاينر|الاينر|attachment|اتاتشمنت|بروز|air gap|فراغ|حرف القالب/.test(hay);

  if (isAligner) {
    if (/ضاع|مفقود|اتكسر|مكسور|انكسر|lost|broken|crack/.test(hay)) {
      return {
        source: 'الفرز الإكلينيكي للألاينر',
        urgencyLevel: 'high',
        urgencyLabel: 'عاجل (خلال 48 ساعة)',
        doctorSummary: 'فقدان أو كسر قالب ألاينر' + (alignerPlan ? (' (القالب #' + alignerPlan.currentTray + '/' + alignerPlan.totalTrays + ')') : '') + ' — يحتاج قرار: الانتقال للتالي أم طباعة بديل.',
        patientTip: 'ولا يهمك خالص يا ' + patientName + ' 🤍 أهم حاجة ماتسيبش أسنانك بدون قالب عشان ماترجعش تتحرك: البس القالب اللي قبله مؤقتاً فوراً، ولو كان فاضلك يومين بس على القالب الجديد د. محمود هيقولك تنقله ولا نجهزلك بديل سريعاً.',
        suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 ولا يهمك بخصوص القالب — البس القالب السابق مؤقتاً لحد ما أراجع مرحلتك وأبلغك حالاً هل تنقل للقالب التالي ولا نجهز بديل 🦷'
      };
    }
    if (/attachment|اتاتشمنت|بروز|تثبيت/.test(hay)) {
      return {
        source: 'الفرز الإكلينيكي للألاينر',
        urgencyLevel: 'med',
        urgencyLabel: 'متوسط (يحتاج مراجعة)',
        doctorSummary: 'سقوط Attachment (بروز التثبيت) — يحتاج إعادة تركيب في أقرب زيارة مناسبة.',
        patientTip: 'اطمئن تماماً يا ' + patientName + ' 🤍 وقوع الـ Attachment حاجة بسيطة ومش خطيرة خالص — استمر في لبس القالب بتاعك عادي جداً 22 ساعة يومياً، ود. محمود استلم البلاغ وهيقولك هل تيجي نركّبه بدري ولا في ميعادك الجاي.',
        suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 اطمئن خالص بخصوص الـ Attachment، استمر في لبس القالب عادي وهنرتبلك زيارة سريعة في عيادة ' + clinic + ' نركّبه تاني 🦷'
      };
    }
    if (/فراغ|air gap|مش راكب|مرفوع|tracking/.test(hay)) {
      return {
        source: 'الفرز الإكلينيكي للألاينر',
        urgencyLevel: 'med',
        urgencyLabel: 'متوسط (يحتاج مراجعة)',
        doctorSummary: 'عدم انطباق كامل للقالب (Air Gap / Tracking) — يحتاج مراجعة الصور وزيادة Chewies أو تمديد أيام القالب.',
        patientTip: 'كويس إنك لاحظتها بدري يا ' + patientName + ' 👍 استخدم الـ Chewies وعض عليها 15–20 دقيقة يومياً عشان تساعد القالب ينطبق تماماً، وخليك على نفس القالب لحد ما د. محمود يراجع بلاغك ويرد عليك.',
        suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 وصلنا بلاغك بخصوص انطباق القالب — استمر على نفس القالب مع الـ Chewies 15 دقيقة يومياً وهراجع الصور وأرد عليك بالخطوة الجاية 🦷'
      };
    }
    if (/حرف|بيعور|يعور|حامي|جرح|لثة|لسان|sharp|edge/.test(hay)) {
      return {
        source: 'الفرز الإكلينيكي للألاينر',
        urgencyLevel: 'med',
        urgencyLabel: 'متوسط (يحتاج مراجعة)',
        doctorSummary: 'حرف قالب حاد يسبب احتكاك باللثة أو اللسان — يمكن تنعيمه أو تعديله سريعاً.',
        patientTip: 'سلامتك يا ' + patientName + ' 🤍 لو حرف القالب حامي شوية تقدر تنعّمه برفق جداً بمبرد أظافر ناعم، أو تحط عليه نقطة صغيرة من شمع التقويم (Ortho Wax) عشان يريحك فوراً — ود. محمود استلم البلاغ وهيطمّن عليك.',
        suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 سلامتك، بخصوص حرف القالب تقدر تحط نقطة شمع تقويم مؤقتاً أو تعدّي علينا في عيادة ' + clinic + ' ننعّمهولك في دقيقة 🦷'
      };
    }
    return {
      source: 'الفرز الإكلينيكي للألاينر',
      urgencyLevel: 'med',
      urgencyLabel: 'متوسط (يحتاج مراجعة)',
      doctorSummary: 'بلاغ طوارئ من مريض تقويم شفاف (Clear Aligners) يحتاج مراجعة سريعة.',
      patientTip: 'اطمئن يا ' + patientName + ' 🤍 استمر في لبس القالب لو مش بيسبب ألم شديد أو جرح، ود. محمود استلم بلاغك وهيتواصل معاك في أقرب وقت.',
      suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 وصلنا بلاغك بخصوص التقويم الشفاف وهنتواصل معاك حالاً نطمن عليك ونظبطلك كل حاجة 🦷'
    };
  }

  if (/سلك|بيشك|جرح|دم|مكسور|اتكسر|ألم شديد|وجع شديد|wire|poke|pain/.test(hay)) {
    return {
      source: 'الفرز الإكلينيكي الذكي',
      urgencyLevel: 'high',
      urgencyLabel: 'عاجل (خلال 48 ساعة)',
      doctorSummary: 'احتمال سلك بارز أو احتكاك مزعج يحتاج قص/تعديل سريع في أقرب شفت.',
      patientTip: 'ولا يهمك خالص يا ' + patientName + ' 🤍 لو في طرف سلك بيشك، حط عليه قطعة صغيرة من «شمع التقويم» (Ortho Wax) بعد تنشيف المنطقة بقطنة عشان يريحك فوراً، وماتحاولش تشد السلك بإيدك. د. محمود استلم البلاغ وهنظبطلك أقرب وقت سريعاً.',
      suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 سلامتك، وصلنا بلاغك بخصوص (' + issueType + '). حط قطعة شمع تقويم على المكان مؤقتاً لحد ما نشوفك — وهنرتبلك أقرب ميعاد طوارئ سريع في عيادة ' + clinic + ' 🦷'
    };
  }
  if (/مثبّت|مثبت|retainer/.test(hay)) {
    return {
      source: 'الفرز الإكلينيكي الذكي',
      urgencyLevel: 'high',
      urgencyLabel: 'عاجل (خلال 48 ساعة)',
      doctorSummary: 'مشكلة في المثبّت — مهم التدخل السريع لمنع أي تحرك بسيط في الأسنان.',
      patientTip: 'كويس إنك بلّغتنا بدري يا ' + patientName + ' 👍 لو المثبّت مشروخ بسيط ولسه ثابت خليه لابسه لحد ما نشوفك، ولو مكسور ومش بيدخل ماتضغطش عليه بالقوة — د. محمود استلم البلاغ وهنتواصل معاك سريعاً للحفاظ على نتيجتك.',
      suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 وصلنا بلاغك بخصوص المثبّت — مهم نشوفك في أقرب عيادة في ' + clinic + ' عشان نحافظ على النتيجة، هات المثبّت معاك حتى لو مكسور 🦷'
    };
  }
  return {
    source: 'الفرز الإكلينيكي الذكي',
    urgencyLevel: 'med',
    urgencyLabel: 'متوسط (يحتاج مراجعة)',
    doctorSummary: 'براكت مفكوكة أو حالة متابعة — غالباً آمنة لو مش بتسبب جرح ويمكن تثبيتها في أقرب ميعاد.',
    patientTip: 'اطمئن تماماً يا ' + patientName + ' 🤍 البراكت اللي بتفك حاجة شائعة وبسيطة جداً — لو لسه ماسكة في السلك ومش بتشكك سيبها زي ما هي وكُل أكل طري، ولو بتضايقك غطّيها بقطعة شمع تقويم. د. محمود استلم بلاغك وهيقولك هل تيجي بدري ولا تنتظر ميعادك.',
    suggestedWaReply: 'أهلاً يا ' + patientName + ' 👋 اطمئن خالص بخصوص (' + issueType + ')، الموضوع بسيط ومش مقلق — هنراجع أقرب ميعاد مناسب في عيادة ' + clinic + ' عشان نثبّتها تاني 🦷'
  };
}

// -------------------------------------------------------------------------
// 2) عدّاد الالتزام اليومي بالمطاط (Elastics Daily Streak Tracker)
// -------------------------------------------------------------------------
function getOrCreateElasticsSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.ELASTICS_LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.ELASTICS_LOG_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['صف المريض', 'اسم المريض', 'التاريخ', 'نوع المطاط', 'وقت التسجيل']);
    sh.getRange('A1:E1').setFontWeight('bold').setBackground('#006a61').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function computeElasticsMetrics_(datesSet, todayStr) {
  const checkedToday = Boolean(datesSet[todayStr]);
  const baseDate = new Date(todayStr + 'T12:00:00');
  const dayNames = ['أحد', 'اثنين', 'ثلاثاء', 'أربعاء', 'خميس', 'جمعة', 'سبت'];

  // حساب السلسلة المتواصلة (Streak)
  let streak = 0;
  let cursor = new Date(baseDate.getTime());
  if (!checkedToday) {
    cursor.setDate(cursor.getDate() - 1);
  }
  for (let i = 0; i < 180; i++) {
    const dStr = Utilities.formatDate(cursor, APP_CONFIG.TZ, 'yyyy-MM-dd');
    if (datesSet[dStr]) {
      streak++;
      cursor.setDate(cursor.getDate() - 1);
    } else {
      break;
    }
  }

  // آخر 7 أيام للعرض البصري
  const last7 = [];
  for (let j = 6; j >= 0; j--) {
    const dt = new Date(baseDate.getTime());
    dt.setDate(dt.getDate() - j);
    const dStr = Utilities.formatDate(dt, APP_CONFIG.TZ, 'yyyy-MM-dd');
    last7.push({
      date: dStr,
      label: dayNames[dt.getDay()],
      done: Boolean(datesSet[dStr]),
      isToday: dStr === todayStr
    });
  }

  // نسبة الالتزام في آخر 30 يوم (أو منذ أول تسجيل لو أقل من 30 يوم)
  const allDates = Object.keys(datesSet).sort();
  let count30 = 0;
  for (let k = 0; k < 30; k++) {
    const dt = new Date(baseDate.getTime());
    dt.setDate(dt.getDate() - k);
    const dStr = Utilities.formatDate(dt, APP_CONFIG.TZ, 'yyyy-MM-dd');
    if (datesSet[dStr]) count30++;
  }
  let denom = 30;
  if (allDates.length > 0) {
    const span = Math.max(1, daysBetween_(allDates[0], todayStr) + 1);
    denom = Math.min(30, span);
  }
  const compliancePct = allDates.length > 0 ? Math.min(100, Math.round((count30 / denom) * 100)) : 0;

  return {
    checkedToday: checkedToday,
    streak: streak,
    totalDays: allDates.length,
    compliancePct: compliancePct,
    last7: last7
  };
}

function readAllElasticsStats_(ss, todayStr) {
  const sh = ss.getSheetByName(APP_CONFIG.ELASTICS_LOG_SHEET);
  const byRowDates = {};
  if (!sh || sh.getLastRow() < 2) return {};
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
  rows.forEach(function(r) {
    const rn = Number(r[0]);
    const ds = toDateStr_(r[2]);
    if (!rn || !ds) return;
    if (!byRowDates[rn]) byRowDates[rn] = {};
    byRowDates[rn][ds] = true;
  });
  const out = {};
  Object.keys(byRowDates).forEach(function(k) {
    out[Number(k)] = computeElasticsMetrics_(byRowDates[k], todayStr);
  });
  return out;
}

function readPatientElasticsStats_(ss, patientRow, todayStr) {
  const all = readAllElasticsStats_(ss, todayStr);
  return all[patientRow] || computeElasticsMetrics_({}, todayStr);
}

function logElasticsCheckin(payload) {
  const cleanTk = String((payload && payload.token) || '').trim();
  if (!cleanTk) throw new Error('رمز غير صالح');
  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const sh = getOrCreateElasticsSheet_(ss);

  // منع التكرار في نفس اليوم
  let already = false;
  if (sh.getLastRow() >= 2) {
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (Number(rows[i][0]) === patientRow && toDateStr_(rows[i][2]) === todayStr) {
        already = true;
        break;
      }
    }
  }

  if (!already) {
    const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
    const name = String(pSheet.getRange(patientRow, 1).getValue() || '').trim();
    const cMap = readAllClinicalMaps_(ss)[patientRow] || {};
    const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'hh:mm a').replace('AM', 'ص').replace('PM', 'م');
    sh.appendRow([patientRow, name, todayStr, cMap.elastics || 'Elastics', stamp]);
    SpreadsheetApp.flush();
  }

  return {
    ok: true,
    alreadyChecked: already,
    stats: readPatientElasticsStats_(ss, patientRow, todayStr)
  };
}

// -------------------------------------------------------------------------
// 3) مساعد التقويم الشخصي الذكي + التحويل الفوري لإيميل د. محمود
// -------------------------------------------------------------------------
function getOrCreateInquiriesSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.INQUIRIES_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.INQUIRIES_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['ID', 'التاريخ والوقت', 'صف المريض', 'اسم المريض', 'الموبايل', 'العيادة', 'السؤال', 'رد المساعد (إن وجد)', 'الحالة']);
    sh.getRange('A1:I1').setFontWeight('bold').setBackground('#1e3a8a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readOpenInquiries_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.INQUIRIES_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  const list = [];
  rows.forEach(function(r) {
    const st = String(r[8] || '').trim();
    if (!r[0] || st !== 'بانتظار رد الدكتور') return;
    const phone = String(r[4] || '').replace(/^'/, '').trim();
    list.push({
      id: String(r[0]).trim(),
      timestamp: String(r[1] || '').trim(),
      patientRow: Number(r[2]) || 0,
      name: String(r[3] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      clinic: String(r[5] || '').trim(),
      question: String(r[6] || '').trim(),
      aiNote: String(r[7] || '').trim()
    });
  });
  return list.reverse();
}

function resolvePatientInquiry(inqId, newStatus) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.INQUIRIES_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(inqId)) {
      sh.getRange(i + 2, 9).setValue(String(newStatus || 'تم الرد'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function escalateInquiryToDoctor_(ss, pat, question, aiNote) {
  const sh = getOrCreateInquiriesSheet_(ss);
  const id = 'INQ_' + new Date().getTime();
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
  sh.appendRow([id, stamp, pat.row, pat.name, pat.phone ? "'" + pat.phone : '', pat.clinic, question, aiNote || '', 'بانتظار رد الدكتور']);
  SpreadsheetApp.flush();

  try {
    const waReply = 'أهلاً يا ' + pat.name + ' 👋 وصلني سؤالك من كارت المتابعة بخصوص: "' + question.slice(0, 70) + '" — ';
    const waLink = pat.waPhone ? ('https://wa.me/' + pat.waPhone + '?text=' + encodeURIComponent(waReply)) : '';
    MailApp.sendEmail({
      to: APP_CONFIG.DOCTOR_EMAIL,
      subject: '💬 سؤال مريض من كارت الـ VIP: ' + pat.name + ' (' + pat.clinic + ')',
      body: 'وصل سؤال جديد من كارت المريض الشخصي ويحتاج ردك:\n\n' +
        '👤 المريض: ' + pat.name + '\n' +
        '🏥 العيادة: ' + pat.clinic + '\n' +
        '📱 الموبايل: ' + (pat.phone || 'غير مسجل') + '\n' +
        (pat.elastics ? '🔗 المطاط الحالي: ' + pat.elastics + '\n' : '') +
        (pat.upperWire || pat.lowerWire ? '🦷 الأسلاك: علوي ' + (pat.upperWire || '—') + ' | سفلي ' + (pat.lowerWire || '—') + '\n' : '') +
        '\n❓ سؤال المريض:\n' + question + '\n' +
        (waLink ? '\n📲 رد عليه فوراً على واتساب:\n' + waLink + '\n' : '') +
        '\n🕒 وقت الإرسال: ' + stamp
    });
  } catch (e) {}

  return id;
}

function askVipConcierge(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const question = String(p.question || '').trim();
  const escalateDirect = Boolean(p.escalateDirect);

  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  if (!question) throw new Error('اكتب سؤالك أولاً');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const r = pSheet.getRange(patientRow, 1, 1, 14).getValues()[0];
  const cMap = readAllClinicalMaps_(ss)[patientRow] || {};
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const bookedDate = toDateStr_(r[6]);
  const targetDate = toDateStr_(r[9]);
  const nextDate = (bookedDate && bookedDate >= todayStr) ? bookedDate : targetDate;
  const rawPhone = String(r[1] || '').replace(/^'/, '').trim();

  const alignerPlan = readPatientAlignerPlan_(ss, patientRow, todayStr);
  const pat = {
    row: patientRow,
    name: String(r[0] || '').trim(),
    phone: rawPhone,
    waPhone: normalizePhoneForWa_(rawPhone),
    clinic: String(r[2] || '').trim(),
    status: String(r[7] || '').trim(),
    nextDate: nextDate,
    isBooked: Boolean(bookedDate && bookedDate >= todayStr),
    elastics: cMap.elastics || '',
    elasticsSide: cMap.elasticsSide || '',
    upperWire: cMap.upperWire || '',
    lowerWire: cMap.lowerWire || '',
    alignerPlan: alignerPlan
  };

  // وضع التحويل المباشر لإيميل د. محمود
  if (escalateDirect) {
    escalateInquiryToDoctor_(ss, pat, question, 'تحويل مباشر من المريض');
    return {
      ok: true,
      escalated: true,
      source: 'إيميل مباشر لدكتور محمود',
      answer: 'تم تحويل سؤالك مباشرة إلى د. محمود عزمي 📩 — هيراجعه ويرد عليك على واتساب في أقرب وقت إن شاء الله 🤍'
    };
  }

  // فحص الأسئلة الحساسة (أسعار / دفع / تغيير خطة / ألم شديد) -> تحويل تلقائي لإيميل د. محمود
  const qNorm = normalizeArabicSpeech_(question);
  if (/سعر|بكام|تكلف|قسط|فلوس|خصم|مدفوع|حساب|خلع|جراح|تغيير خطه/.test(qNorm)) {
    escalateInquiryToDoctor_(ss, pat, question, 'سؤال مالي أو خطة علاجية — تحويل تلقائي');
    return {
      ok: true,
      escalated: true,
      source: 'تم التحويل لدكتور محمود',
      answer: 'بخصوص الأمور المالية أو تفاصيل خطة العلاج الخاصة بيك يا ' + pat.name + '، حوّلنا سؤالك فوراً لدكتور محمود بإيميل مباشر عشان يرد عليك بدقة 📩🤍'
    };
  }

  // محاولة الرد الذكي عبر Gemini AI لو المفتاح مفعّل
  const apiKey = getGeminiApiKey_();
  if (apiKey.length > 10) {
    try {
      const prompt =
        'أنت مساعد التقويم الشخصي الودود في عيادة د. محمود عزمي (Dr.Mahmoud Azmy) في مصر.\n' +
        'بيانات المريض الحالية:\n' +
        '- الاسم: ' + pat.name + '\n' +
        '- العيادة: ' + pat.clinic + '\n' +
        '- الميعاد القادم: ' + (pat.nextDate ? (pat.nextDate + (pat.isBooked ? ' (مؤكد)' : ' (مستهدف — يحتاج حجز)')) : 'غير محدد') + '\n' +
        (pat.alignerPlan
          ? ('- نوع التقويم: تقويم شفاف (Clear Aligners) — القالب الحالي #' + pat.alignerPlan.currentTray + ' من ' + pat.alignerPlan.totalTrays + ' (متبقي ' + pat.alignerPlan.daysLeft + ' يوم للقالب التالي). ممنوع ذكر براكتس أو أسلاك معدنية.\n\n')
          : ('- نوع التقويم: تقويم ثابت (Braces) — المطاط الحالي: ' + (pat.elastics ? (pat.elastics + ' — ' + pat.elasticsSide) : 'لا يوجد حالياً') + '\n\n')) +
        'قواعد صارمة:\n' +
        '1- رد بالعامية المصرية الراقية والمطمئنة في 2–4 سطور كحد أقصى.\n' +
        '2- ممنوع ذكر أي أسعار أو وصف أدوية أو مضادات حيوية.\n' +
        '3- لو السؤال فيه حالة طوارئ (' + (pat.alignerPlan ? 'قالب ضاع أو اتكسر، Attachment وقع، ألم شديد' : 'سلك بيشك، براكت واقعة، ألم شديد') + ') أو يحتاج قرار طبي شخصي من الدكتور، اجعل needsDoctor=true.\n\n' +
        'سؤال المريض: "' + question + '"\n\n' +
        'أرجع JSON فقط: {"answer": "...", "needsDoctor": boolean, "openEmergency": boolean}';

      const res = callGeminiModels_(apiKey, [{ text: prompt }], true);
      if (res.ok && res.text) {
        const parsed = JSON.parse(String(res.text).replace(/^```json\s*/i, '').replace(/```$/i, '').trim());
        if (parsed && parsed.answer) {
          let escalated = false;
          if (parsed.needsDoctor) {
            escalateInquiryToDoctor_(ss, pat, question, 'رد مبدئي + تحويل تلقائي من Gemini');
            escalated = true;
          }
          return {
            ok: true,
            escalated: escalated,
            openEmergency: Boolean(parsed.openEmergency),
            source: 'مساعد العيادة الذكي (Gemini)',
            answer: String(parsed.answer)
          };
        }
      }
    } catch (e) {}
  }

  // ردود إكلينيكية فورية ذكية (بدون Gemini) — مخصصة للألاينر أو التقويم الثابت
  if (pat.alignerPlan) {
    const ap = pat.alignerPlan;
    if (/ساعات|ساعه|لبس|22|20|انام|نوم/.test(qNorm)) {
      return {
        ok: true,
        escalated: false,
        source: 'دليل د. محمود للتقويم الشفاف',
        answer: 'لأفضل وأسرع نتيجة يا ' + pat.name + ' 😁 لازم تلبس القالب من 20 إلى 22 ساعة يومياً (بما فيها وقت النوم) — يتشال بس وقت الأكل والمشروبات غير المية وتنظيف الأسنان ✨'
      };
    }
    if (/انضف|تنضيف|تنظيف|اغسل|غسيل|ريحه|اصفر|لون/.test(qNorm)) {
      return {
        ok: true,
        escalated: false,
        source: 'دليل د. محمود للتقويم الشفاف',
        answer: 'لتنظيف القالب يا ' + pat.name + ' 🫧 اغسله بماء بارد أو فاتر وفرشة أسنان ناعمة أو أقراص تنظيف القوالب — وممنوع تماماً المية السخنة أو معجون الأسنان الخشن عشان ما يغيّرش شكل القالب أو شفافيته!'
      };
    }
    if (/اكل|شرب|اشرب|قهوه|شاي|عصير|ميه|ماء|ممنوع|مسموح/.test(qNorm)) {
      return {
        ok: true,
        escalated: false,
        source: 'دليل د. محمود للتقويم الشفاف',
        answer: 'مع التقويم الشفاف مفيش أكل ممنوع يا ' + pat.name + ' 🎉 بس لازم تشيل القالب قبل أي أكل أو مشروب غير المية العادية (خاصة القهوة والشاي والمشروبات السخنة)، وتغسل أسنانك أو تتمضمض كويس قبل ما ترجّعه.'
      };
    }
    if (/ضاع|اتكسر|مكسور|انكسر|فقد|وقع/.test(qNorm)) {
      return {
        ok: true,
        escalated: false,
        openEmergency: true,
        source: 'دليل د. محمود للتقويم الشفاف',
        answer: 'ولا يهمك يا ' + pat.name + ' 🤍 لو القالب ضاع أو اتكسر، البس القالب اللي قبله مؤقتاً فوراً عشان الأسنان ماتتحركش، وابعتلنا بلاغ من «خط الطوارئ السريع» فوق عشان د. محمود يبلغك تنقل للقالب رقم ' + ap.nextTray + ' ولا نجهزلك بديل.'
      };
    }
    if (/انقل|تغيير القالب|القالب الجاي|القالب التالي|امتي اغير|chewies|تشيويز/.test(qNorm)) {
      return {
        ok: true,
        escalated: false,
        source: 'خطة الألاينر الخاصة بك',
        answer: 'أنت حالياً في القالب رقم ' + ap.currentTray + ' من ' + ap.totalTrays + '، ' +
          (ap.isFinalTray
            ? 'وده القالب الأخير في الخطة 🎉'
            : (ap.daysLeft <= 1
              ? ('وحان وقت فحص القالب! ابعتلنا الـ 3 صور من قسم «جلستي» عشان د. محمود يأكدلك الانتقال للقالب ' + ap.nextTray + ' 📸')
              : ('ومتبقي ' + ap.daysLeft + ' يوم قبل فحص الانتقال للقالب رقم ' + ap.nextTray + ' — والتزم بالـ Chewies عشان الانطباق يطلع مثالي ✨')))
      };
    }
    if (/شد|الم|وجع|ضغط/.test(qNorm)) {
      return {
        ok: true,
        escalated: false,
        source: 'دليل د. محمود للتقويم الشفاف',
        answer: 'إحساس الضغط الخفيف أول يومين مع كل قالب جديد طبيعي جداً يا ' + pat.name + ' 👍 معناه إن القالب شغال وبيحرّك الأسنان صح — ولو فيه حرف حامي أو ألم شديد ابعتلنا من خط الطوارئ فوق.'
      };
    }
    if (/ميعاد|معاد|حجز|امتي|متي/.test(qNorm)) {
      return {
        ok: true,
        escalated: false,
        source: 'ملفك الشخصي',
        answer: pat.nextDate
          ? ('ميعادك القادم في عيادة ' + pat.clinic + ' هو يوم ' + pat.nextDate + (pat.isBooked ? ' (مؤكد ✅)' : ' — وتقدر تحجز ساعتك من زرار «احجز الآن» في الرئيسية 📅'))
          : ('متابعتك الأساسية حالياً أونلاين عبر إرسال صور القالب من قسم «جلستي»، ولو حابب تزورنا تقدر تحجز من زرار «احجز الآن» في الرئيسية 📅')
      };
    }
  }

  if (/اكل|أكل|ممنوع|مسموح|مكسرات|لبان|شيبسي|تفاح/.test(qNorm)) {
    return {
      ok: true,
      escalated: false,
      source: 'دليل د. محمود للعناية',
      answer: 'يا ' + pat.name + ' 🦷 أهم قاعدة مع التقويم نبعد عن الأكل الناشف واللازق (زي المكسرات، اللبان، العيش المحمص، المقرمشات، وعضّ التفاح والجزر مباشر) ونقطّع أي أكل ناشف قطع صغيرة عشان البراكت تفضل ثابتة ورحلتك تخلص في ميعادها ✨'
    };
  }
  if (/شد|الم|ألم|وجع|تعب|مشدود/.test(qNorm)) {
    return {
      ok: true,
      escalated: false,
      source: 'دليل د. محمود للعناية',
      answer: 'إحساس الشد البسيط أول 2–3 أيام بعد الجلسة طبيعي جداً ومعناه إن الأسنان بدأت تتحرك في اتجاهها الصح يا ' + pat.name + ' 👍 خلّي أكلك طري يومين واشرب حاجات باردة — ولو الألم شديد أو مستمر اضغط تحويل لدكتور محمود فوراً.'
    };
  }
  if (/مطاط|استك|أستك|الاستك|elastics|خلص/.test(qNorm)) {
    return {
      ok: true,
      escalated: false,
      source: 'دليل د. محمود للعناية',
      answer: (pat.elastics
        ? ('المطاط المسجل لحضرتك حالياً هو (' + pat.elastics + ' — ' + (pat.elasticsSide || 'الجهتين') + '). ')
        : '') + 'لو الكيس قرب يخلص تقدر تعدّي على ريسبشن عيادة ' + pat.clinic + ' تستلم كيس بديل بسهولة، أو ابعتلنا هنا عشان نجهّزهولك!'
    };
  }
  if (/ميعاد|معاد|حجز|امتي|إمتى|متى/.test(qNorm)) {
    return {
      ok: true,
      escalated: false,
      source: 'ملفك الشخصي',
      answer: pat.nextDate
        ? ('ميعادك القادم في عيادة ' + pat.clinic + ' هو يوم ' + pat.nextDate + (pat.isBooked ? ' (مؤكد ✅)' : ' — وتقدر تحجز وتختار ساعتك من زرار «احجز ميعادك الآن» فوق في الكارت 📅'))
        : ('تقدر تختار أقرب ميعاد مناسب لحضرتك في عيادة ' + pat.clinic + ' من زرار «احجز ميعادك الآن» الموجود في أعلى الكارت 📅')
    };
  }

  // أي سؤال غير نمطي -> يتحوّل أوتوماتيك بإيميل لدكتور محمود
  escalateInquiryToDoctor_(ss, pat, question, 'سؤال مخصص — تحويل تلقائي لإيميل الدكتور');
  return {
    ok: true,
    escalated: true,
    source: 'تم التحويل لدكتور محمود',
    answer: 'وصل سؤالك يا ' + pat.name + ' وحوّلناه فوراً لإيميل د. محمود عزمي 📩 عشان يرد عليك الإجابة الأدق لحالتك على واتساب في أقرب وقت 🤍'
  };
}

// -------------------------------------------------------------------------
// 4) كارت «الدعوة الذهبية» — VIP Golden Referral Pass (خصم قسطين + 10% مقدم)
// -------------------------------------------------------------------------
function getOrCreateReferralsSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.REFERRALS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.REFERRALS_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow([
      'RefID', 'تاريخ الطلب', 'صف صاحب الدعوة', 'اسم صاحب الدعوة', 'عيادة صاحب الدعوة',
      'اسم الحالة الجديدة', 'موبايل الحالة الجديدة', 'العيادة المختارة', 'ملاحظة',
      'كود الخصم', 'الحالة', 'العرض'
    ]);
    sh.getRange('A1:L1').setFontWeight('bold').setBackground('#191612').setFontColor('#f3dc98');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getAmbassadorTierInfo_(earnedCount) {
  const n = Math.max(0, Number(earnedCount) || 0);
  if (n >= 3) {
    return {
      level: 3,
      label: 'المستوى 3 👑: خصم 3 أقساط تقويم + تنظيف وتلميع مجاني بعد الفك',
      shortReward: 'خصم 3 أقساط تقويم + تنظيف وتلميع مجاني بعد الفك'
    };
  }
  if (n === 2) {
    return {
      level: 2,
      label: 'المستوى 2 ⭐: خصم 2 قسط تقويم',
      shortReward: 'خصم 2 قسط تقويم'
    };
  }
  if (n === 1) {
    return {
      level: 1,
      label: 'المستوى 1 🎁: خصم قسط تقويم',
      shortReward: 'خصم قسط تقويم'
    };
  }
  return { level: 0, label: 'ابدأ بأول دعوة لفتح المستوى الأول', shortReward: '' };
}

function isReferralEarnedStatus_(statusStr) {
  const s = String(statusStr || '').trim();
  return s === 'بدأ التقويم (دعوة ناجحة)' || s === 'بدأ التقويم (استحق القسطين)' || s.indexOf('بدأ التقويم') === 0;
}

function readPatientReferralStats_(ss, patientRow) {
  const sh = ss.getSheetByName(APP_CONFIG.REFERRALS_SHEET);
  let total = 0;
  let earned = 0;
  if (sh && sh.getLastRow() >= 2) {
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
    rows.forEach(function(r) {
      if (Number(r[2]) === Number(patientRow)) {
        total++;
        if (isReferralEarnedStatus_(r[10])) earned++;
      }
    });
  }
  const tier = getAmbassadorTierInfo_(earned);
  return { total: total, earned: earned, level: tier.level, rewardLabel: tier.label, shortReward: tier.shortReward };
}

function readAllReferrals_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.REFERRALS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const phoneByRow = {};
  const statusByRow = {};
  if (pSheet && pSheet.getLastRow() >= 2) {
    pSheet.getRange(2, 2, pSheet.getLastRow() - 1, 7).getValues().forEach(function(v, idx) {
      phoneByRow[idx + 2] = normalizePhoneForWa_(v[0]);
      statusByRow[idx + 2] = String(v[6] || '').trim();
    });
  }
  const todayStrRef = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const alignerPlansRef = readAllAlignerPlans_(ss, todayStrRef);
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues();
  const list = [];
  rows.forEach(function(r) {
    const id = String(r[0] || '').trim();
    if (!id) return;
    const status = String(r[10] || '').trim();
    if (status === 'ملغي') return;
    const refRow = Number(r[2]) || 0;
    const fPhone = String(r[6] || '').replace(/^'/, '').trim();
    const voucherCode = String(r[9] || '').trim();
    const offerStr = String(r[11] || '').trim();
    const isDebondedRef = Boolean(isDebondedStatus_(statusByRow[refRow]) || voucherCode.indexOf('VIP15-') === 0 || offerStr.indexOf('15%') !== -1);
    const discountPct = isDebondedRef ? 15 : 10;
    list.push({
      id: id,
      date: toDateStr_(r[1]),
      referrerRow: refRow,
      referrerName: String(r[3] || '').trim(),
      referrerClinic: String(r[4] || '').trim(),
      referrerWa: phoneByRow[refRow] || '',
      isDebondedReferrer: isDebondedRef,
      discountPct: discountPct,
      isAlignerReferrer: !isDebondedRef && Boolean(alignerPlansRef[refRow] || offerStr.indexOf('ألاينر') !== -1 || offerStr.indexOf('المثبّت هدية') !== -1),
      friendName: String(r[5] || '').trim(),
      friendPhone: fPhone,
      friendWa: normalizePhoneForWa_(fPhone),
      preferredClinic: String(r[7] || '').trim(),
      note: String(r[8] || '').trim(),
      voucherCode: voucherCode,
      status: status || 'جديد'
    });
  });
  return list.reverse();
}

function getReferralPassInfo(refToken) {
  const cleanTk = String(refToken || '').trim();
  if (!cleanTk) throw new Error('رابط الدعوة غير صالح');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رابط الدعوة الذهبية غير صالح أو منتهي');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const r = pSheet.getRange(patientRow, 1, 1, 8).getValues()[0];
  const referrerName = String(r[0] || '').trim();
  const referrerClinic = String(r[2] || '').trim();
  const referrerStatus = String(r[7] || '').trim();
  const isDebondedReferrer = isDebondedStatus_(referrerStatus);
  const discountPct = isDebondedReferrer ? 15 : 10;
  const siteData = getPublicSiteData();

  return {
    ok: true,
    refToken: cleanTk,
    referrerName: referrerName,
    referrerClinic: referrerClinic,
    isDebondedReferrer: isDebondedReferrer,
    discountPct: discountPct,
    clinics: siteData.clinics || [],
    vipDesign: siteData.vipDesign || defaultVipDesignConfig_()
  };
}

function submitVipReferral(payload) {
  const p = payload || {};
  const cleanTk = String(p.refToken || '').trim();
  const friendName = String(p.friendName || '').trim();
  const friendPhone = String(p.friendPhone || '').trim();
  const preferredClinic = String(p.preferredClinic || '').trim();
  const note = String(p.note || '').trim();

  if (!cleanTk) throw new Error('رابط الدعوة غير صالح');
  if (!friendName) throw new Error('يرجى كتابة اسمك الكامل');
  if (!friendPhone) throw new Error('يرجى كتابة رقم الواتساب لتفعيل الخصم');

  const ss = getSS_();
  const referrerRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!referrerRow) throw new Error('رابط الدعوة غير صالح');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const refVals = pSheet.getRange(referrerRow, 1, 1, 8).getValues()[0];
  const referrerName = String(refVals[0] || '').trim();
  const referrerClinic = String(refVals[2] || '').trim();
  const referrerStatus = String(refVals[7] || '').trim();
  const isDebondedRef = isDebondedStatus_(referrerStatus);
  const discountPct = isDebondedRef ? 15 : 10;
  const chosenClinic = preferredClinic || referrerClinic || 'Bendary Dental Clinic';

  const sh = getOrCreateReferralsSheet_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
  const id = 'REF_' + new Date().getTime();
  const voucherCode = 'VIP' + discountPct + '-' + String(new Date().getTime()).slice(-4);
  const refAlignerPlan = !isDebondedRef ? readPatientAlignerPlan_(ss, referrerRow, todayStr) : null;
  const isAlignerRef = Boolean(refAlignerPlan);
  const offerLabel = isDebondedRef
    ? '15% خصم مقدم للحالة الجديدة (دعوة حصرية من حالة مثبّت/منتهية)'
    : (isAlignerRef
      ? '10% خصم مقدم للحالة الجديدة + المثبّت الشفاف (Retainer) هدية مجاناً لصاحب الدعوة (ألاينر)'
      : '10% خصم مقدم للحالة الجديدة + هدايا دعوة الأصدقاء (دعوة1: قسط | دعوتين: قسطين | 3 دعوات: 3 أقساط + تنظيف وتلميع مجاني بعد الفك)');

  sh.appendRow([
    id, todayStr, referrerRow, referrerName, referrerClinic,
    friendName, "'" + friendPhone, chosenClinic, note,
    voucherCode, 'جديد', offerLabel
  ]);
  SpreadsheetApp.flush();

  // إيجاد رابط حجز العيادة المختارة
  const siteData = getPublicSiteData();
  const cObj = (siteData.clinics || []).find(function(c) { return c.name === chosenClinic; }) || {};
  const bookingUrl = cObj.calNewUrl || normalizeToNewSiteUrl_(cObj.bookingUrl, chosenClinic);
  const friendWa = normalizePhoneForWa_(friendPhone);

  // إيميل فوري لدكتور محمود بتفاصيل الدعوة الجديدة
  try {
    const waGreet = 'أهلاً يا ' + friendName + ' 👋 منورنا بترشيح خاص من ' + referrerName + '! تم تفعيل كود خصم الـ ' + discountPct + '% على مقدم التقويم (' + voucherCode + ') لعيادة ' + chosenClinic + ' — تقدر تحجز ميعاد الكشف من هنا: ' + bookingUrl;
    const rewardBlock = isDebondedRef
      ? '\n💎 تفاصيل الدعوة (خريج / مثبّت):\n• خصم حصري 15% على مقدم الحالة الجديدة فقط (صاحب الدعوة أنهى علاجه)\n'
      : (isAlignerRef
        ? '\n💎 تفاصيل مكافأة الدعوة (حالة ألاينر):\n• خصم 10% على مقدم الحالة الجديدة\n• لصاحب الدعوة: المثبّت الشفاف (Retainer) هدية مجاناً بعد انتهاء القوالب 🎁\n'
        : '\n💎 تفاصيل مكافأة الدعوة:\n• خصم 10% على مقدم الحالة الجديدة\n• دعوة 1: خصم قسط تقويم\n• دعوتين: خصم 2 قسط تقويم\n• 3 دعوات: خصم 3 أقساط تقويم + تنظيف وتلميع مجاني بعد الفك\n');
    MailApp.sendEmail({
      to: APP_CONFIG.DOCTOR_EMAIL,
      subject: '🎁 دعوة صديق VIP جديدة (خصم ' + discountPct + '% مقدم): ' + friendName + ' — من طرف ' + referrerName,
      body: 'وصل طلب حجز جديد عبر «الدعوة الذهبية» من كارت مريضك!\n\n' +
        '🌟 صاحب الدعوة: ' + referrerName + ' (' + referrerClinic + (isDebondedRef ? ' — مثبّت/منتهي' : '') + ')\n' +
        '👤 الحالة الجديدة: ' + friendName + '\n' +
        '📱 رقم الموبايل: ' + friendPhone + '\n' +
        '🏥 العيادة المختارة: ' + chosenClinic + '\n' +
        '🎟️ كود الخصم: ' + voucherCode + '\n' +
        (note ? '📝 ملاحظة: ' + note + '\n' : '') +
        rewardBlock +
        (friendWa ? '\n📲 تواصل فوراً مع الحالة الجديدة على واتساب:\nhttps://wa.me/' + friendWa + '?text=' + encodeURIComponent(waGreet) + '\n' : '') +
        '\n🕒 وقت الطلب: ' + stamp
    });
  } catch (e) {}

  return {
    ok: true,
    id: id,
    voucherCode: voucherCode,
    discountPct: discountPct,
    isDebondedReferrer: isDebondedRef,
    chosenClinic: chosenClinic,
    bookingUrl: bookingUrl,
    mapsUrl: cObj.mapsUrl || '',
    referrerName: referrerName
  };
}

function updateReferralStatus(payload, role) {
  const p = payload || {};
  const refId = String(p.id || '').trim();
  const newStatus = String(p.status || '').trim();
  if (!refId || !newStatus) throw new Error('بيانات غير مكتملة');

  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.REFERRALS_SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('سجل الترشيحات غير موجود');

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === refId) {
      sh.getRange(i + 2, 11).setValue(newStatus);
      let earnedNow = 0;
      let tierObj = getAmbassadorTierInfo_(0);
      if (isReferralEarnedStatus_(newStatus)) {
        const refRow = Number(rows[i][2]) || 0;
        const friendName = String(rows[i][5] || '').trim();
        rows[i][10] = newStatus;
        rows.forEach(function(rr) {
          if (Number(rr[2]) === refRow && isReferralEarnedStatus_(rr[10])) earnedNow++;
        });
        const todayStrUp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
        const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
        const refStatusUp = (refRow >= 2 && pSheet) ? String(pSheet.getRange(refRow, 8).getValue() || '').trim() : '';
        const isDebondedUp = isDebondedStatus_(refStatusUp) || String(rows[i][9] || '').indexOf('VIP15-') === 0;
        const isAlignerUp = !isDebondedUp && Boolean(refRow >= 2 && readPatientAlignerPlan_(ss, refRow, todayStrUp));
        tierObj = isDebondedUp
          ? { level: 0, label: '👑 دعوة خريج VIP ناجحة (خصم 15% للمدعو)', shortReward: 'خصم 15% للمدعو' }
          : (isAlignerUp
            ? { level: 1, label: '🎁 المثبّت الشفاف (Retainer) هدية مجاناً بعد انتهاء القوالب', shortReward: 'المثبّت الشفاف (Retainer) هدية مجاناً' }
            : getAmbassadorTierInfo_(earnedNow));
        if (refRow >= 2 && pSheet) {
          const noteCell = pSheet.getRange(refRow, 14);
          const oldNote = String(noteCell.getValue() || '').trim();
          const tag = isDebondedUp
            ? ('🎁 دعوة خريج VIP ناجحة — خصم 15% مقدم للمدعو: ' + friendName)
            : ('🎁 مكافأة دعوة صديق' + (isAlignerUp ? ' (ألاينر)' : '') + ' — ' + tierObj.label + ' (دعوة: ' + friendName + ')');
          if (oldNote.indexOf(tag) === -1) {
            noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
          }
        }
      }
      SpreadsheetApp.flush();
      return { ok: true, earnedCount: earnedNow, tierLevel: tierObj.level, rewardLabel: tierObj.label, shortReward: tierObj.shortReward };
    }
  }
  return { ok: false };
}


// =========================================================================
// V7.1: المتابعة الرقمية للـ Clear Aligners + صانع فيديو الستوري + بوصلة ربحية الساعة
// =========================================================================

// -------------------------------------------------------------------------
// 1) خطط وفحوصات التقويم الشفاف عن بُعد (Remote Aligner Monitoring)
// -------------------------------------------------------------------------
function getOrCreateAlignerPlansSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.ALIGNER_PLANS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.ALIGNER_PLANS_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow([
      'صف المريض', 'اسم المريض', 'العيادة', 'إجمالي القوالب', 'القالب الحالي',
      'أيام لكل قالب', 'بداية القالب الحالي', 'ملاحظة الخطة', 'آخر قرار للدكتور', 'تاريخ آخر قرار', 'الحالة'
    ]);
    sh.getRange('A1:K1').setFontWeight('bold').setBackground('#0b3b36').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOrCreateAlignerCheckinsSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.ALIGNER_CHECKINS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.ALIGNER_CHECKINS_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow([
      'CheckID', 'التاريخ والوقت', 'صف المريض', 'اسم المريض', 'الموبايل', 'العيادة',
      'القالب المفحوص', 'إجمالي القوالب', 'صورة 1 ID', 'صورة 2 ID', 'صورة 3 ID',
      'ملاحظة المريض', 'تحليل الفحص الذكي (AI)', 'الحالة', 'قرار الدكتور', 'تاريخ القرار'
    ]);
    sh.getRange('A1:P1').setFontWeight('bold').setBackground('#112a36').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function computeAlignerPlanObj_(r, todayStr) {
  const totalTrays = Math.max(1, Number(r[3]) || 14);
  const currentTray = Math.min(totalTrays, Math.max(1, Number(r[4]) || 1));
  const daysPerTray = Math.max(3, Number(r[5]) || 14);
  const trayStartDate = toDateStr_(r[6]) || todayStr;
  const elapsed = Math.max(0, daysBetween_(trayStartDate, todayStr));
  const daysLeft = Math.max(0, daysPerTray - elapsed);
  const pct = Math.min(100, Math.round((currentTray / totalTrays) * 100));
  return {
    patientRow: Number(r[0]) || 0,
    totalTrays: totalTrays,
    currentTray: currentTray,
    nextTray: Math.min(totalTrays, currentTray + 1),
    isFinalTray: currentTray >= totalTrays,
    daysPerTray: daysPerTray,
    trayStartDate: trayStartDate,
    daysElapsed: elapsed,
    daysLeft: daysLeft,
    dueForCheckin: daysLeft <= 2 && currentTray < totalTrays,
    progressPct: pct,
    note: String(r[7] || '').trim(),
    lastDecision: String(r[8] || '').trim(),
    lastDecisionDate: toDateStr_(r[9]),
    active: String(r[10] || 'نشط').trim() !== 'موقوف'
  };
}

function readAllAlignerPlans_(ss, todayStr) {
  const sh = ss.getSheetByName(APP_CONFIG.ALIGNER_PLANS_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
  rows.forEach(function(r) {
    const rn = Number(r[0]);
    if (!rn) return;
    const plan = computeAlignerPlanObj_(r, todayStr);
    if (plan.active) map[rn] = plan;
  });
  return map;
}

function readPatientAlignerPlan_(ss, patientRow, todayStr) {
  const all = readAllAlignerPlans_(ss, todayStr);
  const plan = all[patientRow] || null;
  if (!plan) return null;
  // التحقق لو فيه فحص مفتوح بانتظار قرار الدكتور
  const cSh = ss.getSheetByName(APP_CONFIG.ALIGNER_CHECKINS_SHEET);
  let hasPending = false;
  if (cSh && cSh.getLastRow() >= 2) {
    const rows = cSh.getRange(2, 1, cSh.getLastRow() - 1, 14).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (Number(rows[i][2]) === Number(patientRow) && String(rows[i][13] || '').trim() === 'بانتظار قرار الدكتور') {
        hasPending = true;
        break;
      }
    }
  }
  plan.hasPendingCheckin = hasPending;
  return plan;
}

function savePatientAlignerPlan(payload) {
  const p = payload || {};
  const row = Number(p.row);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');

  const ss = getSS_();
  const sh = getOrCreateAlignerPlansSheet_(ss);
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = pSheet.getRange(row, 1, 1, 3).getValues()[0];
  const name = String(vals[0] || '').trim();
  const clinic = String(vals[2] || '').trim();
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  let foundRow = -1;
  if (sh.getLastRow() >= 2) {
    const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (Number(ids[i][0]) === row) { foundRow = i + 2; break; }
    }
  }

  if (p.deactivate) {
    if (foundRow >= 2) {
      sh.getRange(foundRow, 11).setValue('موقوف');
      SpreadsheetApp.flush();
    }
    return { ok: true, active: false };
  }

  const totalTrays = Math.max(1, Math.min(120, Number(p.totalTrays) || 20));
  const currentTray = Math.max(1, Math.min(totalTrays, Number(p.currentTray) || 1));
  const daysPerTray = Math.max(3, Math.min(30, Number(p.daysPerTray) || 14));
  const trayStartDate = String(p.trayStartDate || '').trim() || todayStr;
  const note = String(p.note || '').trim();

  if (foundRow >= 2) {
    const existing = sh.getRange(foundRow, 1, 1, 11).getValues()[0];
    sh.getRange(foundRow, 1, 1, 11).setValues([[
      row, name, clinic, totalTrays, currentTray, daysPerTray, trayStartDate, note,
      existing[8] || '', existing[9] || '', 'نشط'
    ]]);
  } else {
    sh.appendRow([row, name, clinic, totalTrays, currentTray, daysPerTray, trayStartDate, note, '', '', 'نشط']);
  }
  SpreadsheetApp.flush();
  return { ok: true, plan: readPatientAlignerPlan_(ss, row, todayStr) };
}

function readOpenAlignerCheckins_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.ALIGNER_CHECKINS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 16).getValues();
  const list = [];
  rows.forEach(function(r) {
    const st = String(r[13] || '').trim();
    if (!r[0] || st !== 'بانتظار قرار الدكتور') return;
    const phone = String(r[4] || '').replace(/^'/, '').trim();
    const photos = [];
    [r[8], r[9], r[10]].forEach(function(fid, idx) {
      const cleanId = String(fid || '').trim();
      if (cleanId) {
        const lbls = ['أمامي بالعضّة', 'الجانب الأيمن', 'الجانب الأيسر'];
        photos.push({
          label: lbls[idx] || ('صورة ' + (idx + 1)),
          fileId: cleanId,
          thumbUrl: 'https://drive.google.com/thumbnail?id=' + cleanId + '&sz=w800',
          viewUrl: 'https://drive.google.com/file/d/' + cleanId + '/view'
        });
      }
    });
    list.push({
      id: String(r[0]).trim(),
      timestamp: String(r[1] || '').trim(),
      patientRow: Number(r[2]) || 0,
      name: String(r[3] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      clinic: String(r[5] || '').trim(),
      currentTray: Number(r[6]) || 1,
      totalTrays: Number(r[7]) || 20,
      photos: photos,
      patientNote: String(r[11] || '').trim(),
      aiNote: String(r[12] || '').trim()
    });
  });
  return list.reverse();
}

function analyzeAlignerFitVision_(photoBase64, photoMime, currentTray, totalTrays, note) {
  const apiKey = getGeminiApiKey_();
  const cleanB64 = String(photoBase64 || '').replace(/^data:[^;]+;base64,/, '').trim();
  if (apiKey.length <= 10 || !cleanB64) {
    return 'صور فحص القالب ' + currentTray + '/' + totalTrays + ' جاهزة لمراجعة د. محمود (تأكد من انطباق الحواف وعدم وجود Air Gaps).';
  }
  try {
    const prompt =
      'أنت مساعد تقويم أسنان متخصص في الـ Clear Aligners تساعد د. محمود عزمي.\n' +
      'انظر لصورة فحص القالب رقم ' + currentTray + ' من ' + totalTrays + (note ? (' — ملاحظة المريض: "' + note + '"') : '') + '.\n' +
      'اكتب ملاحظة إكلينيكية مختصرة جداً (سطر واحد بالعربي) للدكتور حول انطباق القالب (Seating / Air Gaps / Tracking) بدون إصدار قرار نهائي.';
    const res = callGeminiModels_(apiKey, [
      { text: prompt },
      { inlineData: { mimeType: photoMime || 'image/jpeg', data: cleanB64 } }
    ], false);
    if (res.ok && res.text) {
      return String(res.text).replace(/\s+/g, ' ').trim().slice(0, 220);
    }
  } catch (e) {}
  return 'صور فحص القالب ' + currentTray + '/' + totalTrays + ' جاهزة لمراجعة د. محمود.';
}

function submitAlignerCheckin(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');

  const photosArr = Array.isArray(p.photos) ? p.photos.filter(function(x) { return x && x.base64Data; }) : [];
  if (!photosArr.length) throw new Error('يرجى إرفاق صورة واحدة على الأقل لفحص القالب');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const plan = readPatientAlignerPlan_(ss, patientRow, todayStr);
  const currentTray = plan ? plan.currentTray : 1;
  const totalTrays = plan ? plan.totalTrays : 20;

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = pSheet.getRange(patientRow, 1, 1, 3).getValues()[0];
  const name = String(vals[0] || '').trim();
  const phone = String(vals[1] || '').trim();
  const clinic = String(vals[2] || '').trim();
  const note = String(p.note || '').trim();

  const fileIds = ['', '', ''];
  const viewUrls = [];
  photosArr.slice(0, 3).forEach(function(ph, idx) {
    const saved = saveBase64PhotoToDrive_(clinic, name, 'Aligner_Tray' + currentTray + '_' + (idx + 1), ph.base64Data, ph.mimeType || 'image/jpeg');
    fileIds[idx] = saved.fileId;
    viewUrls.push(saved.viewUrl);
  });

  const aiNote = analyzeAlignerFitVision_(photosArr[0].base64Data, photosArr[0].mimeType || 'image/jpeg', currentTray, totalTrays, note);
  const sh = getOrCreateAlignerCheckinsSheet_(ss);
  const id = 'AC_' + new Date().getTime();
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');

  sh.appendRow([
    id, stamp, patientRow, name, phone ? "'" + phone : '', clinic,
    currentTray, totalTrays, fileIds[0], fileIds[1], fileIds[2],
    note, aiNote, 'بانتظار قرار الدكتور', '', ''
  ]);
  SpreadsheetApp.flush();

  try {
    MailApp.sendEmail({
      to: APP_CONFIG.DOCTOR_EMAIL,
      subject: '😁 فحص قالب ألاينر #' + currentTray + '/' + totalTrays + ': ' + name + ' (' + clinic + ')',
      body: 'وصل فحص عن بُعد لقالب التقويم الشفاف من كارت المريض VIP:\n\n' +
        '👤 المريض: ' + name + '\n' +
        '🏥 العيادة: ' + clinic + '\n' +
        '😁 القالب الحالي: #' + currentTray + ' من ' + totalTrays + '\n' +
        (note ? '📝 ملاحظة المريض: ' + note + '\n' : '') +
        '🧠 ملاحظة مبدئية: ' + aiNote + '\n\n' +
        '📸 روابط الصور على Drive:\n' + viewUrls.join('\n') + '\n\n' +
        'افتح التطبيق ← 📸 فحص قوالب الألاينر لإصدار القرار بضغطة (انقل للقالب التالي أو زوّد 4 أيام).'
    });
  } catch (e) {}

  return { ok: true, id: id, currentTray: currentTray, nextTray: Math.min(totalTrays, currentTray + 1) };
}

function reviewAlignerCheckin(payload) {
  const p = payload || {};
  const checkId = String(p.id || '').trim();
  const decision = String(p.decision || 'advance').trim(); // 'advance' | 'extend' | 'visit'
  const extraDays = Math.max(1, Math.min(14, Number(p.extraDays) || 4));
  const customNote = String(p.doctorNote || '').trim();

  if (!checkId) throw new Error('معرف الفحص غير صالح');
  const ss = getSS_();
  const sh = getOrCreateAlignerCheckinsSheet_(ss);
  if (sh.getLastRow() < 2) throw new Error('سجل الفحوصات فارغ');

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 16).getValues();
  let targetIdx = -1;
  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === checkId) { targetIdx = i; break; }
  }
  if (targetIdx < 0) throw new Error('لم يتم العثور على الفحص');

  const r = rows[targetIdx];
  const patientRow = Number(r[2]) || 0;
  const name = String(r[3] || '').trim();
  const phone = String(r[4] || '').replace(/^'/, '').trim();
  const clinic = String(r[5] || '').trim();
  const curTray = Number(r[6]) || 1;
  const totTrays = Number(r[7]) || 20;
  const nextTray = Math.min(totTrays, curTray + 1);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  let decisionText = '';
  let waMessage = '';
  if (decision === 'advance') {
    decisionText = '✅ معتمد — انتقل للقالب رقم ' + nextTray + (customNote ? (' • ' + customNote) : '');
    waMessage = 'أهلاً يا ' + name + ' 👋 د. محمود عزمي راجع صور فحص القالب رقم ' + curTray + ' والنتيجة ممتازة جداً ✨\nتقدر تنقل دلوقتي للقالب رقم *' + nextTray + '* (من ' + totTrays + ') — والتزم بلبسه 22 ساعة يومياً 🦷' + (customNote ? ('\n📝 ملاحظة د. محمود: ' + customNote) : '');
  } else if (decision === 'extend') {
    decisionText = '⏳ استمر على القالب ' + curTray + ' لمدة ' + extraDays + ' أيام إضافية' + (customNote ? (' • ' + customNote) : '');
    waMessage = 'أهلاً يا ' + name + ' 👋 د. محمود عزمي راجع صور القالب رقم ' + curTray + '، وعشان النتيجة تطلع مثالية 100% خليك لابس نفس القالب *' + curTray + '* كمان *' + extraDays + ' أيام إضافية* مع استخدام الـ Chewies كويس، وابعتلنا صور تاني بعدها 🦷' + (customNote ? ('\n📝 ملاحظة د. محمود: ' + customNote) : '');
  } else {
    decisionText = '🏥 يفضّل مراجعة سريعة في العيادة قبل التغيير' + (customNote ? (' • ' + customNote) : '');
    waMessage = 'أهلاً يا ' + name + ' 👋 د. محمود راجع صور القالب رقم ' + curTray + ' ويفضّل نشوفك مراجعة سريعة في عيادة ' + clinic + ' عشان نظبط انطباق القالب قبل ما تنقل للقالب ' + nextTray + ' 🦷' + (customNote ? ('\n📝 ملاحظة د. محمود: ' + customNote) : '');
  }

  // تحديث صف الفحص
  sh.getRange(targetIdx + 2, 14, 1, 3).setValues([['تمت المراجعة', decisionText, todayStr]]);

  // تحديث خطة الألاينر للمريض أوتوماتيك
  const planSh = getOrCreateAlignerPlansSheet_(ss);
  if (planSh.getLastRow() >= 2 && patientRow >= 2) {
    const pRows = planSh.getRange(2, 1, planSh.getLastRow() - 1, 11).getValues();
    for (let j = 0; j < pRows.length; j++) {
      if (Number(pRows[j][0]) === patientRow) {
        const prRow = j + 2;
        if (decision === 'advance') {
          planSh.getRange(prRow, 5).setValue(nextTray);
          planSh.getRange(prRow, 7).setValue(todayStr);
        } else if (decision === 'extend') {
          const curDays = Number(pRows[j][5]) || 14;
          const elapsed = Math.max(0, daysBetween_(toDateStr_(pRows[j][6]) || todayStr, todayStr));
          const neededDays = Math.max(curDays, elapsed + extraDays);
          planSh.getRange(prRow, 6).setValue(neededDays);
        }
        planSh.getRange(prRow, 9, 1, 2).setValues([[decisionText, todayStr]]);
        break;
      }
    }
  }
  SpreadsheetApp.flush();

  return {
    ok: true,
    decisionText: decisionText,
    waPhone: normalizePhoneForWa_(phone),
    waMessage: waMessage
  };
}

// -------------------------------------------------------------------------
// 2) جلب صور مصغّرة نظيفة (Base64 بدون CORS) لصانع فيديو رحلة الابتسامة (Stories)
// -------------------------------------------------------------------------
function fetchDriveThumbAsDataUrl_(fileId) {
  const cleanId = String(fileId || '').trim();
  if (!cleanId) return '';
  try {
    const token = ScriptApp.getOAuthToken();
    const url = 'https://drive.google.com/thumbnail?id=' + encodeURIComponent(cleanId) + '&sz=w900';
    const resp = UrlFetchApp.fetch(url, {
      method: 'get',
      headers: { Authorization: 'Bearer ' + token },
      followRedirects: true,
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() === 200) {
      const blob = resp.getBlob();
      const ct = String(blob.getContentType() || 'image/jpeg');
      if (ct.indexOf('image/') === 0) {
        return 'data:' + ct + ';base64,' + Utilities.base64Encode(blob.getBytes());
      }
    }
  } catch (e) {}

  try {
    const file = DriveApp.getFileById(cleanId);
    const thumb = file.getThumbnail();
    if (thumb) {
      return 'data:' + (thumb.getContentType() || 'image/png') + ';base64,' + Utilities.base64Encode(thumb.getBytes());
    }
    if (file.getSize() < 1600000) {
      const blob = file.getBlob();
      return 'data:' + (blob.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(blob.getBytes());
    }
  } catch (e) {}

  return '';
}

function selectStoryPhotosForRow_(ss, patientRow) {
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const pVals = pSheet.getRange(patientRow, 1, 1, 14).getValues()[0];
  const name = String(pVals[0] || '').trim();
  const clinic = String(pVals[2] || '').trim();
  const rawNotes = String(pVals[13] || '').trim();
  const startMatch = rawNotes.match(/\[بداية:\s*(\d{4}-\d{2}-\d{2})\]/);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const treatmentMonth = startMatch ? Math.max(1, Math.floor(daysBetween_(startMatch[1], todayStr) / 30) + 1) : 0;

  const photos = readAllPatientPhotos_(ss)[patientRow] || [];
  if (photos.length < 2) {
    throw new Error('يلزم وجود صورتين على الأقل (قبل وبعد/أثناء) لصناعة فيديو رحلة الابتسامة.');
  }

  // اختيار حتى 4 صور متباعدة زمنياً (أول صورة + وسط + أحدث صورة)
  const sorted = photos.slice().sort(function(a, b) {
    return String(a.date || '').localeCompare(String(b.date || ''));
  });
  let chosen = [];
  if (sorted.length <= 4) {
    chosen = sorted;
  } else {
    const i1 = 0;
    const i2 = Math.floor(sorted.length / 3);
    const i3 = Math.floor((sorted.length * 2) / 3);
    const i4 = sorted.length - 1;
    const idxs = [i1, i2, i3, i4].filter(function(v, idx, arr) { return arr.indexOf(v) === idx; });
    chosen = idxs.map(function(i) { return sorted[i]; });
  }

  function toEnglishStoryStage_(rawCat, idx, total) {
    const s = String(rawCat || '').toLowerCase();
    if (s.indexOf('before') !== -1 || s.indexOf('قبل') !== -1) return 'BEFORE';
    if (s.indexOf('after') !== -1 || s.indexOf('بعد') !== -1) return 'AFTER';
    if (s.indexOf('progress') !== -1 || s.indexOf('أثناء') !== -1) return (idx === total - 1) ? 'LATEST PROGRESS' : 'PROGRESS';
    if (idx === 0) return 'BEFORE';
    if (idx === total - 1) return 'LATEST PROGRESS';
    return 'PROGRESS';
  }

  function toEnglishStoryClinic_(rawClinic) {
    const c = String(rawClinic || '').trim();
    if (!c) return 'VIP Smile Journey';
    if (c.indexOf('سرور') !== -1 || c.toLowerCase().indexOf('sdc') !== -1) return 'SDC Dental Clinic';
    return c.replace(/[\u0600-\u06FF•]+/g, '').replace(/\s+/g, ' ').trim() || 'VIP Smile Journey';
  }

  const outFrames = [];
  chosen.forEach(function(ph, i) {
    const dataUrl = fetchDriveThumbAsDataUrl_(ph.fileId);
    if (dataUrl) {
      const stageLbl = toEnglishStoryStage_(ph.category, i, chosen.length);
      outFrames.push({
        label: stageLbl,
        date: ph.date || '',
        dataUrl: dataUrl
      });
    }
  });

  if (outFrames.length < 2) {
    throw new Error('تعذر تجهيز الصور للفيديو — تأكد من صلاحيات الصور على Drive.');
  }

  const portalMetaStory = readAllPortalMeta_(ss);
  const patTokenStory = (portalMetaStory && portalMetaStory.tokensByRow && portalMetaStory.tokensByRow[patientRow]) || '';
  const basePortalUrl = String(APP_CONFIG.VIP_PORTAL_BASE_URL || 'https://drmahmoudazmy.github.io/').trim();
  const qrTargetUrl = patTokenStory
    ? (basePortalUrl + '?ref=' + encodeURIComponent(patTokenStory))
    : (basePortalUrl + 'site.html');
  const qrDataUrl = fetchQrPngDataUrl_(qrTargetUrl);

  return {
    ok: true,
    name: name,
    clinic: toEnglishStoryClinic_(clinic),
    treatmentMonth: treatmentMonth,
    frames: outFrames,
    qrDataUrl: qrDataUrl,
    qrCaption: patTokenStory ? (isDebondedStatus_(pVals[7]) ? 'SCAN FOR 15% OFF' : 'SCAN FOR 10% OFF') : 'SCAN TO BOOK'
  };
}

function fetchQrPngDataUrl_(targetUrl) {
  if (!targetUrl) return '';
  const urls = [
    'https://quickchart.io/qr?size=220&margin=2&format=png&text=' + encodeURIComponent(targetUrl),
    'https://api.qrserver.com/v1/create-qr-code/?size=220x220&margin=8&data=' + encodeURIComponent(targetUrl)
  ];
  for (let i = 0; i < urls.length; i++) {
    try {
      const resp = UrlFetchApp.fetch(urls[i], { method: 'get', muteHttpExceptions: true });
      if (resp.getResponseCode() === 200) {
        const blob = resp.getBlob();
        const bytes = blob.getBytes();
        if (bytes && bytes.length > 200) {
          return 'data:image/png;base64,' + Utilities.base64Encode(bytes);
        }
      }
    } catch (e) {}
  }
  return '';
}

function getPortalPhotosForStory(token) {
  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, token);
  if (!patientRow) throw new Error('رابط الكارت غير صالح');
  return selectStoryPhotosForRow_(ss, patientRow);
}

function getPatientPhotosForStoryDoc(patientRow) {
  const row = Number(patientRow);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  const ss = getSS_();
  return selectStoryPhotosForRow_(ss, row);
}

// -------------------------------------------------------------------------
// 3) بوصلة ربحية الساعة (Profit Per Chair-Hour Compass — صافي بدون تعقيد المواصلات)
// -------------------------------------------------------------------------
function buildProfitabilityCompass_(clinics, financeData, chairCurMonthMap, chairLast30Map) {
  function buildPeriod_(finByClinic, chairMap) {
    const allNames = {};
    (clinics || []).forEach(function(c) { allNames[c.name] = true; });
    Object.keys(finByClinic || {}).forEach(function(k) { allNames[k] = true; });
    Object.keys(chairMap || {}).forEach(function(k) { allNames[k] = true; });

    const list = [];
    Object.keys(allNames).forEach(function(cName) {
      const f = (finByClinic && finByClinic[cName]) || { totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0 };
      const ch = (chairMap && chairMap[cName]) || { bookedMin: 0, patientsCount: 0, daysCount: 0 };
      if (f.doctorShare <= 0 && ch.bookedMin <= 0) return;

      const chairHours = Math.round((ch.bookedMin / 60) * 10) / 10;
      const profitPerHour = chairHours > 0 ? Math.round(f.doctorShare / chairHours) : 0;
      const denomPts = ch.patientsCount > 0 ? ch.patientsCount : f.count;
      const avgPerPatient = denomPts > 0 ? Math.round(f.doctorShare / denomPts) : 0;
      const avgPerDay = ch.daysCount > 0 ? Math.round(f.doctorShare / ch.daysCount) : (f.doctorShare > 0 ? f.doctorShare : 0);

      list.push({
        clinic: cName,
        doctorShare: f.doctorShare,
        totalPaid: f.totalPaid,
        paymentsCount: f.count,
        chairMin: ch.bookedMin,
        chairHours: chairHours,
        daysCount: ch.daysCount,
        patientsCount: ch.patientsCount,
        profitPerHour: profitPerHour,
        avgPerPatient: avgPerPatient,
        avgPerDay: avgPerDay
      });
    });

    list.sort(function(a, b) {
      if (b.profitPerHour !== a.profitPerHour) return b.profitPerHour - a.profitPerHour;
      return b.doctorShare - a.doctorShare;
    });
    return list;
  }

  return {
    last30: buildPeriod_(financeData.last30Summary ? financeData.last30Summary.byClinic : {}, chairLast30Map),
    curMonth: buildPeriod_(financeData.monthSummary ? financeData.monthSummary.byClinic : {}, chairCurMonthMap)
  };
}


// =========================================================================
// V7.2: بوابة التقييم الذكية (Smart 5-Star Review Gate — حفظ ملاحظات 1-4 نجوم سراً وإرسال إيميل فوري)
// =========================================================================
function getOrCreateFeedbackSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.FEEDBACK_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.FEEDBACK_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['FBID', 'التاريخ والوقت', 'صف المريض', 'اسم المريض', 'الموبايل', 'العيادة', 'التقييم (نجوم)', 'ملاحظة المريض الخاصة', 'الحالة']);
    sh.getRange('A1:I1').setFontWeight('bold').setBackground('#92400e').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readOpenFeedbacks_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.FEEDBACK_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  const list = [];
  rows.forEach(function(r) {
    const st = String(r[8] || '').trim();
    if (!r[0] || st !== 'جديد') return;
    const phone = String(r[4] || '').replace(/^'/, '').trim();
    list.push({
      id: String(r[0]).trim(),
      timestamp: String(r[1] || '').trim(),
      patientRow: Number(r[2]) || 0,
      name: String(r[3] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      clinic: String(r[5] || '').trim(),
      stars: Number(r[6]) || 4,
      comment: String(r[7] || '').trim()
    });
  });
  return list.reverse();
}

function submitPrivateFeedback(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const stars = Math.max(1, Math.min(5, Number(p.stars) || 4));
  const comment = String(p.comment || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  if (!comment) throw new Error('اكتب ملاحظتك المختصرة عشان نقدر نحلها فوراً');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = pSheet.getRange(patientRow, 1, 1, 3).getValues()[0];
  const name = String(vals[0] || '').trim();
  const phone = String(vals[1] || '').replace(/^'/, '').trim();
  const clinic = String(vals[2] || '').trim();
  const waPhone = normalizePhoneForWa_(phone);

  const sh = getOrCreateFeedbackSheet_(ss);
  const id = 'FB_' + new Date().getTime();
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
  sh.appendRow([id, stamp, patientRow, name, phone ? "'" + phone : '', clinic, stars, comment, 'جديد']);
  SpreadsheetApp.flush();

  try {
    const waFollow = 'أهلاً يا ' + name + ' 👋 شكراً لصراحتك وملاحظتك الغالية — يهمني جداً تكون تجربتك معانا 10/10، حابب أطمن منك بنفسي عشان نحل النقطة دي فوراً 🤍';
    MailApp.sendEmail({
      to: APP_CONFIG.DOCTOR_EMAIL,
      subject: '⭐ ملاحظة جودة خاصة (' + stars + '/5 نجوم): ' + name + ' (' + clinic + ')',
      body: 'وصلت ملاحظة خاصة من بوابة التقييم الذكية (تم تحويلها لك سراً بدل Google Maps):\n\n' +
        '👤 المريض: ' + name + '\n' +
        '🏥 العيادة: ' + clinic + '\n' +
        '⭐ التقييم المختار: ' + stars + ' من 5\n' +
        '📝 الملاحظة:\n' + comment + '\n' +
        (waPhone ? ('\n📲 تواصل معاه فوراً على واتساب:\nhttps://wa.me/' + waPhone + '?text=' + encodeURIComponent(waFollow) + '\n') : '') +
        '\n🕒 وقت الإرسال: ' + stamp
    });
  } catch (e) {}

  return { ok: true, id: id };
}

function resolvePrivateFeedback(fbId, newStatus) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.FEEDBACK_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(fbId)) {
      sh.getRange(i + 2, 9).setValue(String(newStatus || 'تم التواصل'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}


// =========================================================================
// V7.3: نادي Black VIP (كل 6 زيارات بدون كسر براكت = خصم نص قسط) + عدّاد يوم الفك
//       + اختيار لون الاستك + طلب مستلزمات الكرسي + فحص الـ 5 ثواني قبل الجلسة + عدّاد الأقساط
// =========================================================================
function defaultLoyaltyObj_() {
  return {
    cleanStreak: 0,
    cycleProgress: 0,
    visitsToHalfDiscount: 6,
    totalCleanVisits: 0,
    halfInstallmentsEarned: 0,
    isBlackVip: false,
    plannedMonths: 18,
    nextColor: '',
    nextColorHex1: '',
    nextColorHex2: '',
    updatedAt: ''
  };
}

function formatLoyaltyObj_(cleanStreak, totalClean, halfEarned, plannedMonths, nextColorRaw, updatedAt) {
  const cs = Math.max(0, Number(cleanStreak) || 0);
  const tc = Math.max(0, Number(totalClean) || 0);
  const he = Math.max(0, Number(halfEarned) || 0);
  const pm = Math.max(4, Math.min(48, Number(plannedMonths) || 18));
  const cParts = String(nextColorRaw || '').split('|');
  const cycleProg = cs > 0 ? (cs % 6 === 0 ? 6 : (cs % 6)) : 0;
  const toNext = cs % 6 === 0 ? 6 : (6 - (cs % 6));
  return {
    cleanStreak: cs,
    cycleProgress: cycleProg,
    visitsToHalfDiscount: toNext,
    totalCleanVisits: tc,
    halfInstallmentsEarned: he,
    isBlackVip: cs >= 3,
    plannedMonths: pm,
    nextColor: String(cParts[0] || '').trim(),
    nextColorHex1: String(cParts[1] || '').trim(),
    nextColorHex2: String(cParts[2] || '').trim(),
    updatedAt: toDateStr_(updatedAt)
  };
}

function getOrCreateLoyaltySheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.LOYALTY_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.LOYALTY_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow([
      'صف المريض', 'اسم المريض', 'العيادة', 'زيارات متتالية بدون كسر',
      'إجمالي الزيارات النظيفة', 'خصومات نص قسط مستحقة', 'مدة العلاج المتوقعة (شهور)',
      'لون الاستك للجلسة الجاية', 'آخر تحديث'
    ]);
    sh.getRange('A1:I1').setFontWeight('bold').setBackground('#14120e').setFontColor('#f3dc98');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readAllPatientLoyalty_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.LOYALTY_SHEET);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  rows.forEach(function(r) {
    const rn = Number(r[0]);
    if (!rn) return;
    map[rn] = formatLoyaltyObj_(r[3], r[4], r[5], r[6], r[7], r[8]);
  });
  return map;
}

function readPatientLoyalty_(ss, patientRow) {
  const all = readAllPatientLoyalty_(ss);
  return all[patientRow] || defaultLoyaltyObj_();
}

function upsertLoyaltyRow_(ss, patientRow, patch) {
  const sh = getOrCreateLoyaltySheet_(ss);
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const pVals = pSheet.getRange(patientRow, 1, 1, 3).getValues()[0];
  const name = String(pVals[0] || '').trim();
  const clinic = String(pVals[2] || '').trim();
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  let foundRow = -1;
  let cur = [patientRow, name, clinic, 0, 0, 0, 18, '', todayStr];
  if (sh.getLastRow() >= 2) {
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (Number(rows[i][0]) === Number(patientRow)) {
        foundRow = i + 2;
        cur = rows[i].slice();
        break;
      }
    }
  }

  cur[0] = patientRow;
  cur[1] = name;
  cur[2] = clinic;
  if (patch.cleanStreak !== undefined) cur[3] = Math.max(0, Number(patch.cleanStreak) || 0);
  if (patch.totalCleanVisits !== undefined) cur[4] = Math.max(0, Number(patch.totalCleanVisits) || 0);
  if (patch.halfInstallmentsEarned !== undefined) cur[5] = Math.max(0, Number(patch.halfInstallmentsEarned) || 0);
  if (patch.plannedMonths !== undefined) cur[6] = Math.max(4, Math.min(48, Number(patch.plannedMonths) || 18));
  if (patch.nextColorRaw !== undefined) cur[7] = String(patch.nextColorRaw || '').trim();
  cur[8] = todayStr;

  if (foundRow >= 2) sh.getRange(foundRow, 1, 1, 9).setValues([cur]);
  else sh.appendRow(cur);
  SpreadsheetApp.flush();

  return formatLoyaltyObj_(cur[3], cur[4], cur[5], cur[6], cur[7], cur[8]);
}

function recordChairsideLoyalty_(ss, patientRow, bracketIntact) {
  const cur = readPatientLoyalty_(ss, patientRow);
  let newStreak = cur.cleanStreak;
  let newTotal = cur.totalCleanVisits;
  let newHalf = cur.halfInstallmentsEarned;
  let unlockedHalfNow = false;
  let unlockedBlackVipNow = false;

  if (bracketIntact) {
    newStreak = cur.cleanStreak + 1;
    newTotal = cur.totalCleanVisits + 1;
    if (cur.cleanStreak < 3 && newStreak >= 3) unlockedBlackVipNow = true;
    if (newStreak > 0 && newStreak % 6 === 0) {
      newHalf = cur.halfInstallmentsEarned + 1;
      unlockedHalfNow = true;
      const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
      const noteCell = pSheet.getRange(patientRow, 14);
      const oldNote = String(noteCell.getValue() || '').trim();
      const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
      const tag = '👑 استحق خصم نص قسط (6 زيارات بدون كسر براكت — ' + todayStr + ')';
      noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
    }
  } else {
    newStreak = 0;
  }

  const updated = upsertLoyaltyRow_(ss, patientRow, {
    cleanStreak: newStreak,
    totalCleanVisits: newTotal,
    halfInstallmentsEarned: newHalf,
    nextColorRaw: ''
  });
  updated.unlockedHalfNow = unlockedHalfNow;
  updated.unlockedBlackVipNow = unlockedBlackVipNow;
  return updated;
}

function updatePatientLoyalty(payload) {
  const p = payload || {};
  const row = Number(p.row);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  const ss = getSS_();
  const mode = String(p.mode || '').trim();

  if (mode === 'clean_visit') {
    return { ok: true, loyalty: recordChairsideLoyalty_(ss, row, true) };
  }
  if (mode === 'broken_bracket') {
    return { ok: true, loyalty: recordChairsideLoyalty_(ss, row, false) };
  }
  if (mode === 'redeem_half') {
    const cur = readPatientLoyalty_(ss, row);
    const left = Math.max(0, cur.halfInstallmentsEarned - 1);
    const updated = upsertLoyaltyRow_(ss, row, { halfInstallmentsEarned: left });
    const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
    const noteCell = pSheet.getRange(row, 14);
    const oldNote = String(noteCell.getValue() || '').trim();
    const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
    const tag = '✅ تم صرف خصم نص قسط الالتزام (' + todayStr + ')';
    noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
    SpreadsheetApp.flush();
    return { ok: true, loyalty: updated };
  }
  if (mode === 'set_planned_months') {
    const updated = upsertLoyaltyRow_(ss, row, { plannedMonths: Number(p.plannedMonths) || 18 });
    return { ok: true, loyalty: updated };
  }
  throw new Error('عملية غير معروفة');
}

function computeDebondCountdown_(startDate, todayStr, plannedMonths, totalDelay, status) {
  if (!startDate || isDebondedStatus_(status)) return null;
  const pm = Math.max(4, Math.min(48, Number(plannedMonths) || 18));
  const plannedDays = pm * 30;
  const elapsed = Math.max(0, daysBetween_(startDate, todayStr));
  const delay = Math.max(0, Number(totalDelay) || 0);
  const totalEstimatedDays = plannedDays + delay;
  const daysRemaining = Math.max(0, totalEstimatedDays - elapsed);
  const pct = totalEstimatedDays > 0 ? Math.min(99, Math.max(5, Math.round((elapsed / totalEstimatedDays) * 100))) : 5;

  const baseDt = new Date(startDate + 'T12:00:00');
  baseDt.setDate(baseDt.getDate() + totalEstimatedDays);
  const expectedDateStr = Utilities.formatDate(baseDt, APP_CONFIG.TZ, 'yyyy/MM/dd');
  const monthsNames = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
  const expectedMonthAr = monthsNames[baseDt.getMonth()] + ' ' + baseDt.getFullYear();

  return {
    plannedMonths: pm,
    elapsedDays: elapsed,
    delayDays: delay,
    daysRemaining: daysRemaining,
    pct: pct,
    expectedDateStr: expectedDateStr,
    expectedMonthAr: expectedMonthAr,
    onTrack: delay === 0
  };
}

function saveVipBracesColor(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const label = String(p.colorLabel || '').trim();
  const hex1 = String(p.hex1 || '').trim();
  const hex2 = String(p.hex2 || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  if (!label) throw new Error('اختر لوناً أولاً');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const packed = label + '|' + hex1 + '|' + hex2;
  const updated = upsertLoyaltyRow_(ss, patientRow, { nextColorRaw: packed });
  return { ok: true, loyalty: updated };
}

function getOrCreateCareKitSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.CARE_KIT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.CARE_KIT_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['OrderID', 'التاريخ والوقت', 'صف المريض', 'اسم المريض', 'الموبايل', 'العيادة', 'المستلزمات المطلوبة', 'ملاحظة', 'الحالة']);
    sh.getRange('A1:I1').setFontWeight('bold').setBackground('#004d46').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readOpenCareKitOrders_(ss) {
  const sh = ss.getSheetByName(APP_CONFIG.CARE_KIT_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  const list = [];
  rows.forEach(function(r) {
    if (!r[0] || String(r[8] || '').trim() !== 'بانتظار التسليم') return;
    const phone = String(r[4] || '').replace(/^'/, '').trim();
    list.push({
      id: String(r[0]).trim(),
      timestamp: String(r[1] || '').trim(),
      patientRow: Number(r[2]) || 0,
      name: String(r[3] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      clinic: String(r[5] || '').trim(),
      itemsText: String(r[6] || '').trim(),
      note: String(r[7] || '').trim()
    });
  });
  return list.reverse();
}

function readPatientPendingCareKit_(ss, patientRow) {
  const open = readOpenCareKitOrders_(ss);
  return open.find(function(o) { return o.patientRow === Number(patientRow); }) || null;
}

function submitCareKitOrder(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const rawItems = Array.isArray(p.items) ? p.items : [];
  const note = String(p.note || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  if (!rawItems.length) throw new Error('اختر منتجاً واحداً على الأقل لإتمام الطلب');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const cfg = getVipDesignConfig_(ss, false);
  const catalog = (cfg && Array.isArray(cfg.careKitItems) && cfg.careKitItems.length) ? cfg.careKitItems : defaultCareKitItems_();
  const priceByName = {};
  catalog.forEach(function(ci) {
    if (ci && ci.name) priceByName[String(ci.name).trim()] = Math.max(0, Math.round(Number(ci.price) || 0));
  });

  let totalPrice = 0;
  const formattedParts = [];
  rawItems.forEach(function(x) {
    const nm = (typeof x === 'object' && x !== null) ? String(x.name || '').trim() : String(x || '').trim();
    if (!nm) return;
    const pr = priceByName.hasOwnProperty(nm)
      ? priceByName[nm]
      : ((typeof x === 'object' && x !== null) ? Math.max(0, Math.round(Number(x.price) || 0)) : 0);
    totalPrice += pr;
    formattedParts.push(pr > 0 ? (nm + ' (' + pr + ' ج)') : nm);
  });
  if (!formattedParts.length) throw new Error('اختر منتجاً واحداً على الأقل لإتمام الطلب');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = pSheet.getRange(patientRow, 1, 1, 3).getValues()[0];
  const name = String(vals[0] || '').trim();
  const phone = String(vals[1] || '').replace(/^'/, '').trim();
  const clinic = String(vals[2] || '').trim();
  const itemsText = formattedParts.join(' + ') + (totalPrice > 0 ? (' — الإجمالي: ' + totalPrice + ' ج.م') : '');

  const sh = getOrCreateCareKitSheet_(ss);
  const id = 'CK_' + new Date().getTime();
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
  sh.appendRow([id, stamp, patientRow, name, phone ? "'" + phone : '', clinic, itemsText, note, 'بانتظار التسليم']);
  SpreadsheetApp.flush();

  try {
    MailApp.sendEmail({
      to: APP_CONFIG.DOCTOR_EMAIL,
      subject: '🛒 طلب مستلزمات تقويم (استلام بالعيادة): ' + name + ' (' + clinic + ')',
      body: 'طلب مريضك المستلزمات التالية للاستلام في العيادة خلال الجلسة القادمة:\n\n' +
        '👤 المريض: ' + name + '\n' +
        '🏥 العيادة: ' + clinic + '\n' +
        '🛒 الطلب: ' + itemsText + '\n' +
        (totalPrice > 0 ? '💰 الإجمالي: ' + totalPrice + ' ج.م\n' : '') +
        (note ? '📝 ملاحظة: ' + note + '\n' : '') +
        '\n🕒 وقت الطلب: ' + stamp
    });
  } catch (e) {}

  v107_bumpPortalCacheVer_();
  return { ok: true, id: id, itemsText: itemsText, totalPrice: totalPrice };
}

function resolveCareKitOrder(orderId, newStatus) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.CARE_KIT_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(orderId)) {
      sh.getRange(i + 2, 9).setValue(String(newStatus || 'تم التسليم'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function getOrCreatePreVisitSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.PREVISIT_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.PREVISIT_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow(['CheckID', 'التاريخ والوقت', 'صف المريض', 'اسم المريض', 'الموبايل', 'العيادة', 'تاريخ الميعاد', 'الحضور', 'حالة البراكتس', 'ملاحظة', 'الحالة']);
    sh.getRange('A1:K1').setFontWeight('bold').setBackground('#1d4ed8').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readPreVisitCheckinsBundle_(ss, todayStr) {
  const sh = ss.getSheetByName(APP_CONFIG.PREVISIT_SHEET);
  const openList = [];
  const latestByRow = {};
  if (!sh || sh.getLastRow() < 2) return { openList: openList, latestByRow: latestByRow };
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
  rows.forEach(function(r) {
    if (!r[0]) return;
    const rn = Number(r[2]) || 0;
    const apptDate = toDateStr_(r[6]);
    const attendance = String(r[7] || '').trim();
    const brackets = String(r[8] || '').trim();
    const st = String(r[10] || '').trim();
    const phone = String(r[4] || '').replace(/^'/, '').trim();
    const hasAlert = (attendance.indexOf('نقل') !== -1 || brackets.indexOf('واقعة') !== -1 || brackets.indexOf('سلك') !== -1);
    const obj = {
      id: String(r[0]).trim(),
      timestamp: String(r[1] || '').trim(),
      patientRow: rn,
      name: String(r[3] || '').trim(),
      phone: phone,
      waPhone: normalizePhoneForWa_(phone),
      clinic: String(r[5] || '').trim(),
      apptDate: apptDate,
      attendance: attendance,
      brackets: brackets,
      note: String(r[9] || '').trim(),
      hasAlert: hasAlert,
      status: st
    };
    if (rn && (!apptDate || apptDate >= todayStr)) {
      latestByRow[rn] = obj;
    }
    if (st === 'جديد' && hasAlert) {
      openList.push(obj);
    }
  });
  return { openList: openList.reverse(), latestByRow: latestByRow };
}

function readPatientPreVisitForDate_(ss, patientRow, nextDate) {
  if (!nextDate) return null;
  const sh = ss.getSheetByName(APP_CONFIG.PREVISIT_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (Number(rows[i][2]) === Number(patientRow) && toDateStr_(rows[i][6]) === String(nextDate)) {
      return {
        id: String(rows[i][0]).trim(),
        apptDate: String(nextDate),
        attendance: String(rows[i][7] || '').trim(),
        brackets: String(rows[i][8] || '').trim(),
        note: String(rows[i][9] || '').trim()
      };
    }
  }
  return null;
}

function submitPreVisitCheckin(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const attendance = String(p.attendance || 'جاي في ميعادي').trim();
  const brackets = String(p.brackets || 'كل البراكتس سليمة').trim();
  const note = String(p.note || '').trim();
  const apptDate = String(p.apptDate || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('رمز المريض غير صالح');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const vals = pSheet.getRange(patientRow, 1, 1, 7).getValues()[0];
  const name = String(vals[0] || '').trim();
  const phone = String(vals[1] || '').replace(/^'/, '').trim();
  const clinic = String(vals[2] || '').trim();
  const targetAppt = apptDate || toDateStr_(vals[6]) || Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  const hasAlert = (attendance.indexOf('نقل') !== -1 || brackets.indexOf('واقعة') !== -1 || brackets.indexOf('سلك') !== -1);
  const sh = getOrCreatePreVisitSheet_(ss);
  const id = 'PV_' + new Date().getTime();
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
  sh.appendRow([id, stamp, patientRow, name, phone ? "'" + phone : '', clinic, targetAppt, attendance, brackets, note, hasAlert ? 'جديد' : 'مؤكد']);
  SpreadsheetApp.flush();

  if (hasAlert) {
    try {
      MailApp.sendEmail({
        to: APP_CONFIG.DOCTOR_EMAIL,
        subject: '⚡ تنبيه فحص ما قبل الجلسة: ' + name + ' (' + clinic + ' — ' + targetAppt + ')',
        body: 'وصل تنبيه مبكر من فحص الـ 5 ثواني قبل الجلسة:\n\n' +
          '👤 المريض: ' + name + '\n' +
          '🏥 العيادة: ' + clinic + ' (ميعاد: ' + targetAppt + ')\n' +
          '📌 الحضور: ' + attendance + '\n' +
          '🦷 حالة البراكتس: ' + brackets + '\n' +
          (note ? '📝 ملاحظة: ' + note + '\n' : '') +
          '\n💡 افتح التطبيق لو محتاج تحوّل الجلسة 30 دقيقة أو تنقل الميعاد وتسكّن من قائمة الانتظار.'
      });
    } catch (e) {}
  }

  return { ok: true, id: id, apptDate: targetAppt, attendance: attendance, brackets: brackets, note: note };
}

function resolvePreVisitCheckin(checkId, newStatus) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.PREVISIT_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(checkId)) {
      sh.getRange(i + 2, 11).setValue(String(newStatus || 'تمت المراجعة'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function readPatientFinanceCardSafe_(ss, patientRow) {
  return v88_readPatientFinanceCardSafe_(ss, patientRow);
}


// =========================================================================
// V7.4: ستوك ألوان الأستك الديناميكي + تصوير علبة الأستك بـ Gemini Vision
// =========================================================================
function defaultBracesColorsList_() {
  return [
    { name: 'سيلفر (Silver)', hex: '#cbd5e1', active: true },
    { name: 'بيرل (Pearl)', hex: '#f1f5f9', active: true },
    { name: 'مينت (Mint)', hex: '#2dd4bf', active: true },
    { name: 'بيبي بلو (Sky)', hex: '#38bdf8', active: true },
    { name: 'كحلي (Navy)', hex: '#1d4ed8', active: true },
    { name: 'لافندر (Lavender)', hex: '#a78bfa', active: true },
    { name: 'روز (Rose)', hex: '#fb7185', active: true },
    { name: 'برجاندي (Burgundy)', hex: '#881337', active: true },
    { name: 'زمردي (Emerald)', hex: '#10b981', active: true },
    { name: 'ذهبي (Gold)', hex: '#d4af37', active: true },
    { name: 'سموك (Smoke)', hex: '#64748b', active: true },
    { name: 'أسود (Black)', hex: '#18181b', active: true }
  ];
}

function scanBracesBoxColors(payload) {
  const apiKey = getGeminiApiKey_();
  if (apiKey.length <= 10) {
    throw new Error('فعّل مفتاح Gemini API المجاني أولاً من زر المايك (🎙️ ← 🔑 ربط Gemini) لتشغيل قراءة ألوان العلبة بالذكاء الاصطناعي.');
  }
  const p = payload || {};
  const b64 = String(p.photoBase64 || '').replace(/^data:[^;]+;base64,/, '').trim();
  const mime = String(p.photoMime || 'image/jpeg').split(';')[0].trim() || 'image/jpeg';
  if (!b64) throw new Error('يرجى التقاط أو اختيار صورة واضحة لعلبة الأستك أولاً.');

  const prompt =
    'أنت مساعد تقويم أسنان دقيق جداً. هذه صورة لعلبة أو عجلة أستك تقويم أسنان (Orthodontic elastomeric ligature ties / O-ties).\n' +
    'استخرج فقط الألوان الموجودة فعلياً في العلبة (تجاهل الخانات الفاضية تماماً أو الظلال أو لون العلبة البلاستيك).\n' +
    'لكل لون موجود، أعطِ اسماً مختصراً واضحاً بالعربي والإنجليزي مثل "مينت (Mint)" أو "لافندر (Lavender)" أو "نبيتي (Burgundy)"، مع أقرب كود لون Hex دقيق (#RRGGBB) يعبر عن لون الاستك الحقيقي تحت إضاءة طبيعية.\n' +
    'لا تكرر نفس الدرجة مرتين. أرجع JSON فقط بهذا الشكل بدون أي نص إضافي:\n' +
    '{"colors": [{"name": "مينت (Mint)", "hex": "#2dd4bf"}]}';

  const res = callGeminiModels_(apiKey, [
    { text: prompt },
    { inlineData: { mimeType: mime, data: b64 } }
  ], true);

  if (!res.ok || !res.text) {
    throw new Error('تعذر تحليل الصورة عبر Gemini: ' + (res.error || 'حاول التصوير في إضاءة أوضح'));
  }

  let parsed = null;
  try {
    parsed = JSON.parse(String(res.text).replace(/^```json\s*/i, '').replace(/```$/i, '').trim());
  } catch (e) {
    throw new Error('لم يتمكن الذكاء الاصطناعي من قراءة الألوان — جرّب صورة أقرب وفي إضاءة بيضاء.');
  }

  const rawList = (parsed && Array.isArray(parsed.colors)) ? parsed.colors : [];
  const seen = {};
  const colors = [];
  rawList.forEach(function(item) {
    if (!item || !item.name || !item.hex) return;
    const hx = String(item.hex).trim().toLowerCase();
    if (!/^#[0-9a-f]{6}$/.test(hx)) return;
    if (seen[hx]) return;
    seen[hx] = true;
    colors.push({
      name: String(item.name).trim().slice(0, 40),
      hex: hx,
      active: true
    });
  });

  if (!colors.length) {
    throw new Error('لم يتم اكتشاف ألوان أستك واضحة في الصورة — جرّب التقاط صورة مباشرة من فوق العلبة.');
  }

  return { ok: true, colors: colors.slice(0, 30), model: res.model || 'Gemini Vision' };
}


// =========================================================================
// V7.7: قائمة وأسعار مستلزمات التقويم القابلة للتعديل من التطبيق مباشرة
// =========================================================================
function defaultCareKitItems_() {
  return [
    { ico: '🕯️', name: 'شمع تقويم (Ortho Wax)', price: 0, active: true },
    { ico: '🪥', name: 'فرشة تقويم (Ortho Brush)', price: 0, active: true },
    { ico: '✨', name: 'فرشاة ما بين الأسنان', price: 0, active: true },
    { ico: '🫧', name: 'أقراص تنظيف المثبّت/الألاينر', price: 0, active: true },
    { ico: '💎', name: 'علبة مثبّت/ألاينر فاخرة', price: 0, active: true },
    { ico: '🧵', name: 'خيط تقويم (Superfloss)', price: 0, active: true },
    { ico: '🎁', name: 'باقة العناية الكاملة (Full Ortho Kit)', price: 0, active: true },
    { ico: '💧', name: 'جهاز تنظيف مائي (Water Flosser)', price: 0, active: true },
    { ico: '🦷', name: 'جلسة تنظيف جير وتلميع (خصم VIP)', price: 0, active: true },
    { ico: '😁', name: 'باقة التبييض بعد الفك (Post-Ortho Whitening)', price: 0, active: true },
    { ico: '🛡️', name: 'مثبّت إضافي احتياطي (Backup Retainer)', price: 0, active: true }
  ];
}


// =========================================================================
// V7.8: حماية شاشة الدخول وقفل الخصوصية ضد المحاولات العشوائية (Rate Limiting)
// =========================================================================
function getPinLockState_() {
  try {
    const raw = CacheService.getScriptCache().get('PIN_GUARD_V78');
    if (!raw) return { locked: false, fails: 0 };
    const st = JSON.parse(raw);
    const now = new Date().getTime();
    if (st.lockedUntil && now < st.lockedUntil) {
      const minsLeft = Math.max(1, Math.ceil((st.lockedUntil - now) / 60000));
      return {
        locked: true,
        fails: st.fails || 5,
        message: '🔒 تم إيقاف الدخول مؤقتاً لمدة ' + minsLeft + ' دقيقة بسبب 5 محاولات خاطئة متتالية.'
      };
    }
    return { locked: false, fails: st.fails || 0 };
  } catch (e) {
    return { locked: false, fails: 0 };
  }
}

function recordPinFailure_(sourceLabel) {
  const cache = CacheService.getScriptCache();
  let st = { fails: 0, lockedUntil: 0, alerted: false };
  try {
    const raw = cache.get('PIN_GUARD_V78');
    if (raw) st = JSON.parse(raw);
  } catch (e) {}

  const now = new Date().getTime();
  if (st.lockedUntil && now >= st.lockedUntil) {
    st = { fails: 0, lockedUntil: 0, alerted: false };
  }

  st.fails = (Number(st.fails) || 0) + 1;
  const maxAttempts = 5;
  const lockMinutes = 15;

  if (st.fails >= maxAttempts) {
    st.lockedUntil = now + lockMinutes * 60 * 1000;
    if (!st.alerted) {
      st.alerted = true;
      try {
        const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
        MailApp.sendEmail({
          to: APP_CONFIG.DOCTOR_EMAIL,
          subject: '🛡️ تنبيه أمان: تم قفل الدخول 15 دقيقة بعد 5 محاولات خاطئة',
          body: 'رصد نظام الحماية 5 محاولات إدخال رقم سري خاطئ متتالية وتم تفعيل القفل التلقائي لمدة 15 دقيقة.\n\n' +
            '• المصدر: ' + String(sourceLabel || 'LOGIN') + '\n' +
            '• الوقت: ' + stamp + '\n\n' +
            'لو كنت أنت أو إسراء من أخطأ في الرقم، انتظر 15 دقيقة وحاول مرة أخرى.'
        });
      } catch (e) {}
    }
    try { cache.put('PIN_GUARD_V78', JSON.stringify(st), 1800); } catch (e) {}
    return {
      locked: true,
      message: '🔒 تم قفل الدخول لمدة ' + lockMinutes + ' دقيقة بعد 5 محاولات خاطئة متتالية.'
    };
  }

  try { cache.put('PIN_GUARD_V78', JSON.stringify(st), 1800); } catch (e) {}
  const remaining = maxAttempts - st.fails;
  return {
    locked: false,
    message: 'الرقم السري غير صحيح (متبقي ' + remaining + ' محاولات قبل القفل المؤقت)'
  };
}

function clearPinFailures_() {
  try { CacheService.getScriptCache().remove('PIN_GUARD_V78'); } catch (e) {}
}

function getPortalVerifyLockState_(token) {
  try {
    const raw = CacheService.getScriptCache().get('PORTAL_GUARD_' + token);
    if (!raw) return { locked: false };
    const st = JSON.parse(raw);
    const now = new Date().getTime();
    if (st.lockedUntil && now < st.lockedUntil) {
      const minsLeft = Math.max(1, Math.ceil((st.lockedUntil - now) / 60000));
      return { locked: true, message: '🔒 محاولات خاطئة كثيرة — حاول مرة أخرى بعد ' + minsLeft + ' دقيقة.' };
    }
    return { locked: false };
  } catch (e) {
    return { locked: false };
  }
}

function recordPortalVerifyFailure_(token) {
  const cache = CacheService.getScriptCache();
  const key = 'PORTAL_GUARD_' + token;
  let st = { fails: 0, lockedUntil: 0 };
  try {
    const raw = cache.get(key);
    if (raw) st = JSON.parse(raw);
  } catch (e) {}
  const now = new Date().getTime();
  if (st.lockedUntil && now >= st.lockedUntil) st = { fails: 0, lockedUntil: 0 };
  st.fails = (Number(st.fails) || 0) + 1;
  if (st.fails >= 6) {
    st.lockedUntil = now + 15 * 60 * 1000;
    try { cache.put(key, JSON.stringify(st), 1800); } catch (e) {}
    return { locked: true, message: '🔒 تم قفل التحقق مؤقتاً لمدة 15 دقيقة بعد عدة محاولات خاطئة.' };
  }
  try { cache.put(key, JSON.stringify(st), 1800); } catch (e) {}
  return { locked: false, message: '⚠️ آخر 4 أرقام غير مطابقة للرقم المسجّل في العيادة — حاول مرة أخرى.' };
}

function clearPortalVerifyFailures_(token) {
  try { CacheService.getScriptCache().remove('PORTAL_GUARD_' + token); } catch (e) {}
}


// =========================================================================
// V8.6: منظومة معمل المثبّت (Retainer Lab) + خصم المعمل قبل 50/50 + رادار الـ 3 أيام
// =========================================================================
function defaultRetainerLabConfig_() {
  return {
    labName: 'معمل المثبّت',
    labPhone: '',
    priceOneArch: 350,
    priceTwoArches: 700,
    deliveryDays: 3
  };
}

function readRetainerLabConfig_(ss) {
  const cfg = defaultRetainerLabConfig_();
  try {
    const sh = ss.getSheetByName(APP_CONFIG.FINANCE_CONFIG_SHEET);
    if (sh && sh.getLastRow() >= 2) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0] || '').trim() === 'APP_SETTING' && String(rows[i][1] || '').trim() === 'RETAINER_LAB_JSON' && rows[i][2]) {
          const parsed = JSON.parse(String(rows[i][2]));
          if (parsed.labName) cfg.labName = String(parsed.labName).trim();
          if (parsed.labPhone !== undefined) cfg.labPhone = String(parsed.labPhone).trim();
          if (Number(parsed.priceOneArch) > 0) cfg.priceOneArch = Math.round(Number(parsed.priceOneArch));
          if (Number(parsed.priceTwoArches) > 0) cfg.priceTwoArches = Math.round(Number(parsed.priceTwoArches));
          if (Number(parsed.deliveryDays) > 0) cfg.deliveryDays = Math.max(1, Math.min(14, Math.round(Number(parsed.deliveryDays))));
          break;
        }
      }
    }
  } catch (e) {}
  cfg.labWa = normalizePhoneForWa_(cfg.labPhone);
  return cfg;
}

function saveRetainerLabConfig(payload) {
  const p = payload || {};
  const ss = getSS_();
  const cfgSh = getOrCreateFinanceConfigSheet_(ss);
  const cur = readRetainerLabConfig_(ss);
  const next = {
    labName: String(p.labName || cur.labName || 'معمل المثبّت').trim(),
    labPhone: String(p.labPhone !== undefined ? p.labPhone : cur.labPhone).trim(),
    priceOneArch: Math.max(0, Math.round(Number(p.priceOneArch !== undefined ? p.priceOneArch : cur.priceOneArch) || 350)),
    priceTwoArches: Math.max(0, Math.round(Number(p.priceTwoArches !== undefined ? p.priceTwoArches : cur.priceTwoArches) || 700)),
    deliveryDays: Math.max(1, Math.min(14, Math.round(Number(p.deliveryDays !== undefined ? p.deliveryDays : cur.deliveryDays) || 3)))
  };
  upsertConfigRow_(cfgSh, 'APP_SETTING', 'RETAINER_LAB_JSON', JSON.stringify(next), 'إعدادات معمل المثبّت (الرقم والأسعار)');
  SpreadsheetApp.flush();
  next.labWa = normalizePhoneForWa_(next.labPhone);
  return { ok: true, config: next };
}

function getOrCreateRetainerLabSheet_(ss) {
  let sh = ss.getSheetByName(APP_CONFIG.RETAINER_LAB_SHEET);
  if (!sh) {
    sh = ss.insertSheet(APP_CONFIG.RETAINER_LAB_SHEET);
    sh.setRightToLeft(true);
    sh.appendRow([
      'OrderID', 'تاريخ المقاس', 'تاريخ التسليم المستهدف', 'صف المريض', 'اسم المريض',
      'العيادة', 'عدد الفكوك', 'تكلفة المعمل', 'حالة التسليم', 'حالة حساب المعمل', 'ملاحظات'
    ]);
    sh.getRange('A1:K1').setFontWeight('bold').setBackground('#0b3b36').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
  return sh;
}

function createRetainerLabOrder_(ss, patientRow, archesCount, todayStr) {
  const cfg = readRetainerLabConfig_(ss);
  const arches = (Number(archesCount) === 1) ? 1 : 2;
  const archesLabel = arches === 1 ? 'فك واحد' : 'فكين';
  const labCost = arches === 1 ? cfg.priceOneArch : cfg.priceTwoArches;
  const dueDate = addDaysToDateStr_(todayStr, cfg.deliveryDays || 3);
  const dueParts = dueDate.split('-');
  const dueDateAr = formatArabicDayDate_(new Date(Number(dueParts[0]), Number(dueParts[1]) - 1, Number(dueParts[2]), 12, 0, 0));

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const pVals = pSheet.getRange(patientRow, 1, 1, 3).getValues()[0];
  const name = String(pVals[0] || '').trim();
  const clinic = String(pVals[2] || '').trim();

  // لوكيشن العيادة
  let mapsUrl = '';
  const cSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  if (cSheet && cSheet.getLastRow() >= 2) {
    const cRows = cSheet.getRange(2, 1, cSheet.getLastRow() - 1, 5).getValues();
    for (let i = 0; i < cRows.length; i++) {
      if (String(cRows[i][0] || '').trim() === clinic) {
        mapsUrl = String(cRows[i][4] || '').trim();
        break;
      }
    }
  }

  const sh = getOrCreateRetainerLabSheet_(ss);
  const id = 'LAB_' + new Date().getTime();
  sh.appendRow([id, todayStr, dueDate, patientRow, name, clinic, archesLabel, labCost, 'بانتظار الاستلام', 'غير مسدد', '']);
  SpreadsheetApp.flush();

  return {
    id: id,
    orderDate: todayStr,
    dueDate: dueDate,
    dueDateAr: dueDateAr,
    patientRow: patientRow,
    patientName: name,
    clinic: clinic,
    arches: arches,
    archesLabel: archesLabel,
    labCost: labCost,
    mapsUrl: mapsUrl,
    labName: cfg.labName,
    labWa: cfg.labWa
  };
}

function readRetainerLabBundle_(ss, clinicsMap, todayStr) {
  const cfg = readRetainerLabConfig_(ss);
  const sh = ss.getSheetByName(APP_CONFIG.RETAINER_LAB_SHEET);
  const openOrders = [];
  const unpaidOrders = [];
  let unpaidTotal = 0;

  if (sh && sh.getLastRow() >= 2) {
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 11).getValues();
    rows.forEach(function(r) {
      const id = String(r[0] || '').trim();
      if (!id) return;
      const orderDate = toDateStr_(r[1]);
      const dueDate = toDateStr_(r[2]);
      const patientRow = Number(r[3]) || 0;
      const name = String(r[4] || '').trim();
      const clinic = String(r[5] || '').trim();
      const archesLabel = String(r[6] || 'فكين').trim();
      const labCost = Number(r[7]) || 0;
      const deliveryStatus = String(r[8] || 'بانتظار الاستلام').trim();
      const payStatus = String(r[9] || 'غير مسدد').trim();

      const cInfo = (clinicsMap && clinicsMap[clinic]) || {};
      const secWa = (cInfo.secretaryPhone && cInfo.secretaryPhone !== '—') ? normalizePhoneForWa_(cInfo.secretaryPhone) : '';
      const daysUntilDue = dueDate ? daysBetween_(todayStr, dueDate) : 0;

      const obj = {
        id: id,
        orderDate: orderDate,
        dueDate: dueDate,
        patientRow: patientRow,
        name: name,
        clinic: clinic,
        archesLabel: archesLabel,
        labCost: labCost,
        deliveryStatus: deliveryStatus,
        payStatus: payStatus,
        daysUntilDue: daysUntilDue,
        isDueOrOverdue: daysUntilDue <= 0,
        mapsUrl: cInfo.mapsUrl || '',
        clinicSecWa: secWa,
        labWa: cfg.labWa
      };

      if (deliveryStatus !== 'تم التسليم' && deliveryStatus !== 'ملغي') {
        openOrders.push(obj);
      }
      if (payStatus !== 'تم السداد' && deliveryStatus !== 'ملغي') {
        unpaidTotal += labCost;
        unpaidOrders.push(obj);
      }
    });
  }

  openOrders.sort(function(a, b) { return a.daysUntilDue - b.daysUntilDue; });
  return {
    openOrders: openOrders,
    unpaidOrders: unpaidOrders,
    unpaidCount: unpaidOrders.length,
    unpaidTotal: unpaidTotal
  };
}

function updateRetainerLabOrder(orderId, newDeliveryStatus) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.RETAINER_LAB_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === String(orderId)) {
      sh.getRange(i + 2, 9).setValue(String(newDeliveryStatus || 'تم التسليم'));
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function markLabOrdersPaid(orderIds) {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.RETAINER_LAB_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true, count: 0 };
  const targetSet = Array.isArray(orderIds) && orderIds.length ? orderIds.reduce(function(acc, id) { acc[String(id)] = true; return acc; }, {}) : null;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues();
  let count = 0;
  for (let i = 0; i < rows.length; i++) {
    const id = String(rows[i][0] || '').trim();
    if (!id) continue;
    if (String(rows[i][8] || '').trim() === 'ملغي') continue;
    if (String(rows[i][9] || '').trim() === 'تم السداد') continue;
    if (!targetSet || targetSet[id]) {
      sh.getRange(i + 2, 10).setValue('تم السداد');
      count++;
    }
  }
  SpreadsheetApp.flush();
  return { ok: true, count: count };
}


/**
 * ============================================================================
 * ترقية V8.8 المتكاملة — د. محمود عزمي
 * الحل الجذري للمشاكل الثلاثة بدون كسر أي ميزة قائمة في V8.6:
 *   1) منع حجز ميعادين (تنظيف تلقائي آمن للأقدم + حماية الأخوات ودورة الشهر القادم + رادار تكرار عابر للأيام)
 *   2) ربط سلس في الاتجاهين مع Cal.com API v2 (إلغاء + Reschedule حقيقي + تقصير 30د↔15د + توقيت القاهرة DST)
 *   3) نظام الحسابات الكامل:
 *      - «هدفع لما أروّح» (وعد بالدفع Pending + متابعة إسراء والدكتور + تأكيد الاستلام بضغطة)
 *      - جهة التحصيل (خزنة العيادة vs حساب الدكتور الشخصي) وصافي التسوية الحقيقي للـ 50/50
 *      - التكلفة الإجمالية + المدفوع سابقاً (Opening Paid) + خطة الدفع (كل زيارة / كل زيارتين / مخصص / بدون خطة)
 *      - أوبشن مستقل «💰 عليه قسط المرة الجاية» (يعمل حتى بدون خطة دفع!) مع تذكير تلقائي في واتساب والمواعيد
 * ============================================================================
 */

// =========================================================================
// 1) دوال التوقيت (حماية التوقيت الصيفي لمصر Africa/Cairo) ومعرّفات Cal.com
// =========================================================================
function v88_parseCairoDateTime_(dateStr, timeStr) {
  const dStr = String(dateStr || '').trim();
  const tStr = String(timeStr || '15:00').trim().slice(0, 5);
  try {
    return Utilities.parseDate(dStr + ' ' + tStr, APP_CONFIG.TZ, 'yyyy-MM-dd HH:mm');
  } catch (e) {
    const d = dStr.split('-');
    const t = tStr.split(':');
    return new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), Number(t[0]) || 0, Number(t[1]) || 0, 0);
  }
}

function v88_cairoDayBounds_(dateStr) {
  const dStr = String(dateStr || '').trim();
  try {
    return {
      start: Utilities.parseDate(dStr + ' 00:00:00', APP_CONFIG.TZ, 'yyyy-MM-dd HH:mm:ss'),
      end: Utilities.parseDate(dStr + ' 23:59:59', APP_CONFIG.TZ, 'yyyy-MM-dd HH:mm:ss')
    };
  } catch (e) {
    const d = dStr.split('-');
    return {
      start: new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), 0, 0, 0),
      end: new Date(Number(d[0]), Number(d[1]) - 1, Number(d[2]), 23, 59, 59)
    };
  }
}

// إصلاح جذري لاستخراج bookingUid بدون التقاط علامات HTML أو أقواس (كان سبب فشل الإلغاء الصامت)
function v88_extractCalBookingUid_(desc) {
  const s = String(desc || '');
  const m = s.match(/https?:\/\/(?:app\.)?cal\.com\/(?:booking|reschedule)\/([a-zA-Z0-9_-]{6,})/i);
  return m ? String(m[1]).trim() : '';
}

function v88_cancelCalBookingByUid_(bookingUid, reason) {
  const uid = String(bookingUid || '').trim();
  const apiKey = getCalApiKey_();
  if (!uid || !apiKey) {
    return { ok: false, skipped: true, error: !apiKey ? 'مفتاح Cal.com API غير مربوط' : 'لا يوجد Booking UID' };
  }

  const cancelReason = String(reason || 'تم تعديل أو إلغاء الميعاد من عيادة د. محمود عزمي').trim();
  let lastCode = 0;
  let lastError = '';

  // 1) Cal.com API v2
  try {
    const resp = UrlFetchApp.fetch('https://api.cal.com/v2/bookings/' + encodeURIComponent(uid) + '/cancel', {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      headers: {
        Authorization: 'Bearer ' + apiKey,
        'cal-api-version': '2024-08-13'
      },
      payload: JSON.stringify({ cancellationReason: cancelReason })
    });
    const code = resp.getResponseCode();
    const txt = resp.getContentText() || '';
    if (code >= 200 && code < 300) {
      return { ok: true, apiVersion: 'v2' };
    }
    if (/already\s+cancel|not\s+found|cancelled/i.test(txt)) {
      return { ok: true, alreadyCancelled: true, apiVersion: 'v2' };
    }
    lastCode = code;
    lastError = 'v2 HTTP ' + code;
    try {
      const ej = JSON.parse(txt);
      if (ej.error && ej.error.message) lastError = ej.error.message;
      else if (ej.message) lastError = ej.message;
    } catch (e) {}
  } catch (e) {
    lastError = String(e && e.message ? e.message : e);
  }

  // 2) Fallback: Cal.com API v1
  try {
    const url1 = 'https://api.cal.com/v1/bookings/' + encodeURIComponent(uid) + '/cancel?apiKey=' + encodeURIComponent(apiKey) + '&cancellationReason=' + encodeURIComponent(cancelReason);
    const resp1 = UrlFetchApp.fetch(url1, { method: 'delete', muteHttpExceptions: true });
    const code1 = resp1.getResponseCode();
    const txt1 = resp1.getContentText() || '';
    if (code1 >= 200 && code1 < 300) {
      return { ok: true, apiVersion: 'v1' };
    }
    if (/already\s+cancel|not\s+found|cancelled/i.test(txt1)) {
      return { ok: true, alreadyCancelled: true, apiVersion: 'v1' };
    }
    if (!lastError) {
      lastCode = code1;
      lastError = 'v1 HTTP ' + code1;
    }
  } catch (e) {
    if (!lastError) lastError = String(e && e.message ? e.message : e);
  }

  return { ok: false, skipped: false, code: lastCode, error: lastError || 'تعذر الإلغاء في Cal.com' };
}

// تعديل ميعاد الحجز مباشرة على Cal.com API v2 (Reschedule حقيقي بدون رسالة إلغاء مخيفة للمريض)
function v88_rescheduleCalBookingByUid_(bookingUid, newStartDt, reason) {
  const uid = String(bookingUid || '').trim();
  const apiKey = getCalApiKey_();
  if (!uid || !apiKey || !newStartDt) {
    return { ok: false, skipped: true, error: !apiKey ? 'مفتاح Cal.com API غير مربوط' : 'بيانات ناقصة' };
  }

  const reschReason = String(reason || 'تم تعديل الموعد من عيادة د. محمود عزمي').trim();
  const payloads = [
    { start: newStartDt.toISOString(), reschedulingReason: reschReason, rescheduledBy: APP_CONFIG.DOCTOR_EMAIL },
    { start: newStartDt.toISOString(), reschedulingReason: reschReason }
  ];

  let lastCode = 0;
  let lastErr = '';
  for (let i = 0; i < payloads.length; i++) {
    try {
      const resp = UrlFetchApp.fetch('https://api.cal.com/v2/bookings/' + encodeURIComponent(uid) + '/reschedule', {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        headers: {
          Authorization: 'Bearer ' + apiKey,
          'cal-api-version': '2024-08-13'
        },
        payload: JSON.stringify(payloads[i])
      });
      const code = resp.getResponseCode();
      const txt = resp.getContentText() || '{}';
      if (code >= 200 && code < 300) {
        let newUid = uid;
        try {
          const j = JSON.parse(txt);
          if (j.data && j.data.uid) newUid = String(j.data.uid);
        } catch (e) {}
        return { ok: true, newUid: newUid, apiVersion: 'v2' };
      }
      lastCode = code;
      lastErr = 'HTTP ' + code;
      try {
        const ej = JSON.parse(txt);
        if (ej.error && ej.error.message) lastErr = ej.error.message;
        else if (ej.message) lastErr = ej.message;
      } catch (e) {}
      if (code !== 400 && code !== 422) break;
    } catch (e) {
      lastErr = String(e && e.message ? e.message : e);
      break;
    }
  }
  return { ok: false, code: lastCode, error: lastErr || 'تعذر النقل في Cal.com' };
}

function v89_getEventTypeBookingFields_(eventTypeId) {
  const apiKey = getCalApiKey_();
  const etId = Number(eventTypeId);
  if (!apiKey || !etId) return [];

  const cache = CacheService.getScriptCache();
  const cacheKey = 'CAL_ET_FIELDS_V89_' + etId;
  try {
    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);
  } catch (e) {}

  let fields = [];
  try {
    const resp = UrlFetchApp.fetch('https://api.cal.com/v2/event-types/' + etId, {
      method: 'get',
      muteHttpExceptions: true,
      headers: {
        Authorization: 'Bearer ' + apiKey,
        'cal-api-version': '2024-06-14'
      }
    });
    if (resp.getResponseCode() === 200) {
      const j = JSON.parse(resp.getContentText() || '{}');
      const d = j.data || j;
      if (d && Array.isArray(d.bookingFields)) {
        fields = d.bookingFields;
      }
    }
  } catch (e) {}

  try {
    const s = JSON.stringify(fields);
    if (s.length < 40000) cache.put(cacheKey, s, 3600);
  } catch (e) {}
  return fields;
}

function v89_makeSafeBookingEmail_(rawEmail, guestPhone, rowNum) {
  const clean = String(rawEmail || '').trim();
  if (clean && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(clean)) return clean;
  const docMail = String(APP_CONFIG.DOCTOR_EMAIL || 'donazmone@gmail.com').trim();
  const parts = docMail.split('@');
  const digits = normalizePhoneForWa_(guestPhone || '').slice(-9) || ('r' + (Number(rowNum) || new Date().getTime().toString().slice(-6)));
  if (parts.length === 2) {
    return parts[0] + '+p' + digits + '@' + parts[1];
  }
  return 'patient.' + digits + '@drmahmoudazmy.com';
}

function v89_createCalBookingSmart_(eventTypeId, startDt, guestName, guestEmail, guestPhone, clinicName, rowNum) {
  const apiKey = getCalApiKey_();
  const etId = Number(eventTypeId);
  if (!apiKey || !etId || !startDt) {
    return { ok: false, skipped: true, error: !apiKey ? 'مفتاح Cal.com API غير مربوط' : 'لم يتم العثور على EventTypeId للعيادة' };
  }

  const normWa = normalizePhoneForWa_(guestPhone || '');
  const e164Phone = normWa ? ('+' + normWa) : '+201000000000';
  const localPhone = normWa
    ? (normWa.indexOf('201') === 0 && normWa.length === 12 ? ('0' + normWa.slice(2)) : ('+' + normWa))
    : '01000000000';
  const safeEmail = v89_makeSafeBookingEmail_(guestEmail, guestPhone, rowNum);

  const fields = v89_getEventTypeBookingFields_(etId);
  const responses = {};
  const defaultSlugs = {
    name: true, email: true, attendeephonenumber: true, location: true,
    title: true, guests: true, reschedulereason: true, notes: true
  };

  fields.forEach(function(bf) {
    if (!bf || bf.hidden) return;
    const slug = String(bf.slug || bf.name || '').trim();
    if (!slug) return;
    const slLow = slug.toLowerCase();
    if (bf.isDefault || defaultSlugs[slLow]) return;

    const lbl = String(bf.label || '').toLowerCase();
    const isPhoneField = (bf.type === 'phone') || /phone|mobile|tel|whatsapp|01x|رقم|موبايل|تليفون|واتس/.test(slLow + ' ' + lbl);
    if (!bf.required && !isPhoneField) return;

    if (bf.type === 'phone') {
      responses[slug] = e164Phone;
    } else if (isPhoneField) {
      responses[slug] = localPhone;
    } else if (bf.type === 'boolean' || bf.type === 'checkbox') {
      responses[slug] = true;
    } else if (bf.type === 'number') {
      responses[slug] = 1;
    } else if ((bf.type === 'select' || bf.type === 'radio') && Array.isArray(bf.options) && bf.options.length) {
      responses[slug] = typeof bf.options[0] === 'object' ? (bf.options[0].value || bf.options[0].label || '') : String(bf.options[0]);
    } else if (bf.type === 'multiselect' && Array.isArray(bf.options) && bf.options.length) {
      const firstOpt = typeof bf.options[0] === 'object' ? (bf.options[0].value || bf.options[0].label || '') : String(bf.options[0]);
      responses[slug] = [firstOpt];
    } else {
      responses[slug] = String(clinicName || 'متابعة تقويم').trim();
    }
  });

  const baseAttendee = {
    name: String(guestName || 'Patient').trim(),
    email: safeEmail,
    timeZone: APP_CONFIG.TZ,
    language: 'ar'
  };
  const attendeeWithPhone = {
    name: baseAttendee.name,
    email: baseAttendee.email,
    timeZone: baseAttendee.timeZone,
    language: baseAttendee.language,
    phoneNumber: e164Phone
  };

  const body1 = { start: startDt.toISOString(), eventTypeId: etId, attendee: attendeeWithPhone };
  if (Object.keys(responses).length > 0) body1.bookingFieldsResponses = responses;

  const body2 = { start: startDt.toISOString(), eventTypeId: etId, attendee: baseAttendee };
  if (Object.keys(responses).length > 0) body2.bookingFieldsResponses = responses;

  const attempts = [body1, body2];
  let lastCode = 0;
  let lastErr = '';

  for (let i = 0; i < attempts.length; i++) {
    try {
      const resp = UrlFetchApp.fetch('https://api.cal.com/v2/bookings', {
        method: 'post',
        contentType: 'application/json',
        muteHttpExceptions: true,
        headers: {
          Authorization: 'Bearer ' + apiKey,
          'cal-api-version': '2024-08-13'
        },
        payload: JSON.stringify(attempts[i])
      });
      const code = resp.getResponseCode();
      const txt = resp.getContentText() || '{}';
      if (code >= 200 && code < 300) {
        let uid = '';
        try {
          const j = JSON.parse(txt);
          if (j.data && j.data.uid) uid = String(j.data.uid);
        } catch (e) {}
        return { ok: true, uid: uid, apiVersion: 'v2' };
      }
      lastCode = code;
      lastErr = 'HTTP ' + code;
      try {
        const ej = JSON.parse(txt);
        if (ej.error && ej.error.message) lastErr = ej.error.message;
        else if (ej.message) lastErr = ej.message;
        else lastErr = txt.slice(0, 180);
      } catch (e) {}
      if (code !== 400 && code !== 422) break;
    } catch (e) {
      lastErr = String(e && e.message ? e.message : e);
      break;
    }
  }

  return { ok: false, code: lastCode, error: lastErr || 'تعذر إنشاء الحجز في Cal.com' };
}

// =========================================================================
// 2) حل مشكلة حجز ميعادين (تنظيف تلقائي آمن + حماية الأخوات + رادار عابر للأيام)
// =========================================================================
function v88_isSamePersonName_(nameA, nameB) {
  const a = phoneticKey_(nameA || '');
  const b = phoneticKey_(nameB || '');
  if (!a || !b) return true; // لو أحد الاسمين فارغ لا نمنع
  if (a === b) return true;
  const tokA = a.split(' ').filter(function(w) { return w.length >= 2; });
  const tokB = b.split(' ').filter(function(w) { return w.length >= 2; });
  if (!tokA.length || !tokB.length) return true;
  // لو الاسم الأول متطابق أو الفرق حرف/حرفين (مثلاً Menna / منة) -> نفس الشخص
  const dFirst = levenshtein_(tokA[0], tokB[0]);
  if (dFirst === 0 || (Math.min(tokA[0].length, tokB[0].length) >= 4 && dFirst <= 2)) {
    return true;
  }
  // لو اسم واحد داخل التاني
  if (a.indexOf(tokB[0]) !== -1 || b.indexOf(tokA[0]) !== -1) return true;
  // غير كده: احتمال أخوات حاجزين بنفس رقم ولي الأمر -> ممنوع الإلغاء التلقائي!
  return false;
}

function v88_runCalSyncNow_() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('المزامنة تعمل الآن بالفعل، حاول مرة أخرى بعد ثوانٍ.');
  }
  try {
    const ss = getSS_();
    const patientsSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
    const reviewSheet = ss.getSheetByName(APP_CONFIG.REVIEW_SHEET);
    const dashSheet = ss.getSheetByName(APP_CONFIG.DASHBOARD_SHEET);
    const esraaSheet = ss.getSheetByName(APP_CONFIG.ESRAA_SHEET);

    const now = new Date();
    const todayStr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy-MM-dd');
    const todayMidnight = v88_cairoDayBounds_(todayStr).start;

    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('APP_LAST_RESET_DATE') !== todayStr && esraaSheet) {
      esraaSheet.getRange('F7:F26').setValue(false);
      props.setProperty('APP_LAST_RESET_DATE', todayStr);
    }

    const lastRow = Math.max(patientsSheet.getLastRow(), 2);
    const numCols = Math.max(patientsSheet.getLastColumn(), 18);
    const patientRows = patientsSheet.getRange(2, 1, lastRow - 1, numCols).getValues();

    let rolledOverCount = 0;
    patientRows.forEach(function(row, idx) {
      const rowNum = idx + 2;
      const status = String(row[7] || '').trim();
      if (status !== 'نشط') return;

      const bookedStr = toDateStr_(row[6]);
      if (!bookedStr || bookedStr >= todayStr) return;

      const lastVisitStr = toDateStr_(row[5]);
      const diffDays = lastVisitStr ? daysBetween_(lastVisitStr, bookedStr) : 999;

      if (diffDays >= APP_CONFIG.MIN_CYCLE_DAYS_FOR_ROLLOVER) {
        const cycleDelay = lastVisitStr ? Math.max(0, diffDays - APP_CONFIG.CYCLE_DAYS) : 0;
        if (cycleDelay > 0) {
          const prevDelay = Number(row[14]) || 0;
          const prevCount = Number(row[15]) || 0;
          patientsSheet.getRange(rowNum, 15).setValue(prevDelay + cycleDelay);
          patientsSheet.getRange(rowNum, 16).setValue(prevCount + 1);
          row[14] = prevDelay + cycleDelay;
          row[15] = prevCount + 1;

          const noteCell = patientsSheet.getRange(rowNum, 14);
          const oldNote = String(row[13] || '');
          const delayTag = 'تأخير ' + bookedStr + ': +' + cycleDelay + ' يوم';
          if (oldNote.indexOf(delayTag) === -1) {
            const updatedNote = oldNote ? oldNote + ' | ' + delayTag : delayTag;
            noteCell.setValue(updatedNote);
            row[13] = updatedNote;
          }
        }
        patientsSheet.getRange(rowNum, 6).setValue(bookedStr);
        patientsSheet.getRange(rowNum, 7).setValue('');
        row[5] = bookedStr;
        row[6] = '';
        rolledOverCount++;
      } else {
        patientsSheet.getRange(rowNum, 7).setValue('');
        row[6] = '';
        const noteCell = patientsSheet.getRange(rowNum, 14);
        const oldNote = String(row[13] || '');
        const emTag = 'زيارة طوارئ ' + bookedStr;
        if (oldNote.indexOf(emTag) === -1) {
          const updatedNote = oldNote ? oldNote + ' | ' + emTag : emTag;
          noteCell.setValue(updatedNote);
          row[13] = updatedNote;
        }
      }
    });

    const calendarsToScan = [];
    const namedCals = CalendarApp.getCalendarsByName(APP_CONFIG.CALENDAR_NAME);
    if (namedCals.length) calendarsToScan.push(namedCals[0]);
    const defaultCal = CalendarApp.getDefaultCalendar();
    if (defaultCal && (!namedCals.length || defaultCal.getId() !== namedCals[0].getId())) {
      calendarsToScan.push(defaultCal);
    }

    const end = new Date(now.getFullYear(), now.getMonth(), now.getDate() + APP_CONFIG.LOOKAHEAD_DAYS);
    const phoneIndex = {};
    const nameIndex = {};
    patientRows.forEach(function(row, idx) {
      const rowNum = idx + 2;
      const pNorm = normalizePhoneForWa_(row[1]);
      const nNorm = normalizeName_(row[0]);
      if (pNorm) {
        phoneIndex[pNorm] = rowNum;
        if (pNorm.length >= 10) phoneIndex[pNorm.slice(-10)] = rowNum;
      }
      if (nNorm) nameIndex[nNorm] = rowNum;
    });

    const revLastRow = Math.max(reviewSheet.getLastRow(), 3);
    const existingReviewIds = {};
    if (revLastRow > 3) {
      reviewSheet.getRange(4, 10, revLastRow - 3, 1).getValues().forEach(function(r) {
        if (r[0]) existingReviewIds[String(r[0]).trim()] = true;
      });
    }

    const seenBookingKeys = {};
    const allBookingsByRow = {};
    const unmatchedCalBookings = [];
    let updatedCount = 0;
    let newReviewCount = 0;
    let autoCancelledCount = 0;
    let autoDedupCount = 0;

    calendarsToScan.forEach(function(cal) {
      const events = cal.getEvents(todayMidnight, end);
      events.forEach(function(ev) {
        const desc = ev.getDescription() || '';
        const title = ev.getTitle() || '';
        if (desc.indexOf('cal.com/booking/') === -1) return;

        const startTime = ev.getStartTime();
        const durationMin = Math.round((ev.getEndTime() - startTime) / 60000);
        const is30Min = durationMin >= 25;

        const bookingCode = v88_extractCalBookingUid_(desc) || ev.getId();
        const bookingUrlMatch = desc.match(/https?:\/\/(?:app\.)?cal\.com\/booking\/[a-zA-Z0-9_-]+/i);
        const bookingUrl = bookingUrlMatch ? bookingUrlMatch[0] : '';
        const dateStr = Utilities.formatDate(startTime, APP_CONFIG.TZ, 'yyyy-MM-dd');
        const syncId = bookingCode + '_' + dateStr;
        if (seenBookingKeys[syncId]) return;
        seenBookingKeys[syncId] = true;

        const targetColor = is30Min ? APP_CONFIG.COLOR_30MIN_RED : APP_CONFIG.COLOR_FOLLOWUP_GREEN;
        if (ev.getColor() !== String(targetColor)) ev.setColor(targetColor);

        const phoneMatch = desc.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
        const rawPhone = phoneMatch ? phoneMatch[1].trim() : '';
        const normPhone = normalizePhoneForWa_(rawPhone);

        const emailMatch = desc.match(/[\w.\-+]+@[\w.\-]+\.\w+/);
        const email = emailMatch ? emailMatch[0].trim() : '';

        const guestName = extractGuestName_(title, desc);
        const clinicName = detectClinic_(title, desc, ev.getLocation() || '');
        const visitType = is30Min ? '🔴 نص ساعة (30 د)' : '🟢 متابعة (15 د)';
        const timeStr = formatTimeAr_(startTime);
        let createdMs = 0;
        try {
          const cd = ev.getDateCreated();
          createdMs = cd ? cd.getTime() : 0;
        } catch (e) {}

        let matchedRow = normPhone ? (phoneIndex[normPhone] || (normPhone.length >= 10 ? phoneIndex[normPhone.slice(-10)] : null)) : null;
        if (!matchedRow && guestName) {
          matchedRow = nameIndex[normalizeName_(guestName)] || null;
        }

        const item = {
          ev: ev,
          startTime: startTime,
          createdMs: createdMs,
          dateStr: dateStr,
          timeStr: timeStr,
          durationMin: durationMin,
          is30Min: is30Min,
          visitType: visitType,
          bookingCode: v88_extractCalBookingUid_(desc),
          bookingUrl: bookingUrl,
          syncId: syncId,
          clinicName: clinicName,
          guestName: guestName || title,
          rawPhone: rawPhone,
          normPhone: normPhone,
          email: email
        };

        if (matchedRow) {
          if (!allBookingsByRow[matchedRow]) allBookingsByRow[matchedRow] = [];
          allBookingsByRow[matchedRow].push(item);
        } else {
          unmatchedCalBookings.push(item);
        }
      });
    });

    // -----------------------------------------------------------------------
    // التنظيف التلقائي الآمن للمواعيد المكررة (الإبقاء على الحجز الأحدث إنشاءً)
    // -----------------------------------------------------------------------
    const hasCalApi = Boolean(getCalApiKey_());
    const survivingBookingByRow = {};

    Object.keys(allBookingsByRow).forEach(function(rowKey) {
      const rowNum = Number(rowKey);
      const list = allBookingsByRow[rowKey];
      if (list.length === 1) {
        survivingBookingByRow[rowKey] = list[0];
        return;
      }

      // ترتيب من الأحدث إنشاءً للأقدم (المريض غيّر رأيه وحجز الجديد مؤخراً)
      list.sort(function(a, b) {
        if (b.createdMs !== a.createdMs) return b.createdMs - a.createdMs;
        return b.startTime.getTime() - a.startTime.getTime();
      });

      const kept = [list[0]];
      const primary = list[0];

      for (let i = 1; i < list.length; i++) {
        const other = list[i];
        const gapDays = Math.abs(daysBetween_(primary.dateStr, other.dateStr));
        const sameClinic = (primary.clinicName === other.clinicName) || primary.clinicName === 'غير محدد' || other.clinicName === 'غير محدد';
        const sameTierOrDay = (primary.is30Min === other.is30Min) || (primary.dateStr === other.dateStr);
        const samePerson = v88_isSamePersonName_(primary.guestName, other.guestName);

        // شروط الأمان الخمسة قبل الإلغاء التلقائي (حماية الأخوات + دورة الشهر الجاي + الطوارئ)
        if (hasCalApi && other.bookingCode && gapDays <= 21 && sameClinic && sameTierOrDay && samePerson) {
          const reason = 'تم تثبيت موعدك الأحدث يوم ' + primary.dateStr + ' الساعة ' + primary.timeStr + ' وإلغاء الموعد القديم تلقائياً لمنع التكرار';
          const cRes = v88_cancelCalBookingByUid_(other.bookingCode, reason);
          if (cRes && cRes.ok) {
            try { other.ev.deleteEvent(); } catch (e) {}
            if (other.clinicName && other.clinicName !== 'غير محدد') {
              recordFreedSlot_(other.clinicName, other.dateStr, other.guestName, other.timeStr);
            }
            const noteCell = patientsSheet.getRange(rowNum, 14);
            const oldNote = String(noteCell.getValue() || '');
            const dupTag = 'إلغاء مكرر تلقائياً (' + other.dateStr + ' ' + other.timeStr + ')';
            if (oldNote.indexOf(dupTag) === -1) {
              noteCell.setValue(oldNote ? oldNote + ' | ' + dupTag : dupTag);
            }
            autoDedupCount++;
            continue;
          }
        }
        kept.push(other);
      }

      // اختيار الموعد المعتمد لخانة الشيت: لو تبقى موعدان متباعدان (+21 يوم مثل هذا الشهر والشهر القادم) نعرض الأقرب؛ وإلا الأحدث
      kept.sort(function(a, b) { return a.startTime.getTime() - b.startTime.getTime(); });
      survivingBookingByRow[rowKey] = kept[0];
    });

    // إضافة الحجوزات غير المطابقة إلى شيت المراجعة (مع منع المكرر التلقائي لنفس الرقم والاسم الجديد)
    const unmatchedByKey = {};
    unmatchedCalBookings.forEach(function(it) {
      const k = (it.normPhone.length >= 10 ? it.normPhone.slice(-10) : normalizeName_(it.guestName)) + '|' + it.clinicName;
      if (!unmatchedByKey[k]) unmatchedByKey[k] = [];
      unmatchedByKey[k].push(it);
    });
    Object.keys(unmatchedByKey).forEach(function(k) {
      const grp = unmatchedByKey[k];
      grp.sort(function(a, b) {
        if (b.createdMs !== a.createdMs) return b.createdMs - a.createdMs;
        return b.startTime.getTime() - a.startTime.getTime();
      });
      const primary = grp[0];
      for (let i = 1; i < grp.length; i++) {
        const other = grp[i];
        const gapDays = Math.abs(daysBetween_(primary.dateStr, other.dateStr));
        const samePerson = v88_isSamePersonName_(primary.guestName, other.guestName);
        if (hasCalApi && other.bookingCode && gapDays <= 21 && (primary.is30Min === other.is30Min || primary.dateStr === other.dateStr) && samePerson) {
          const reason = 'تم تثبيت موعدك الأحدث يوم ' + primary.dateStr + ' الساعة ' + primary.timeStr + ' وإلغاء الموعد القديم تلقائياً لمنع التكرار';
          const cRes = v88_cancelCalBookingByUid_(other.bookingCode, reason);
          if (cRes && cRes.ok) {
            try { other.ev.deleteEvent(); } catch (e) {}
            autoDedupCount++;
            other._autoCancelled = true;
          }
        }
      }
      grp.forEach(function(it) {
        if (it._autoCancelled) return;
        if (!existingReviewIds[it.syncId]) {
          const displayPhone = formatDisplayPhone_(it.normPhone, it.rawPhone);
          reviewSheet.appendRow([
            it.dateStr,
            it.timeStr,
            it.clinicName,
            it.visitType,
            it.guestName,
            displayPhone ? "'" + displayPhone : '',
            it.email,
            'بانتظار المراجعة',
            it.bookingUrl,
            it.syncId
          ]);
          existingReviewIds[it.syncId] = true;
          newReviewCount++;
        }
      });
    });

    // تتبّع الإلغاءات التي حدثت من جانب المريض على Cal.com
    let tracked = {};
    try {
      tracked = JSON.parse(props.getProperty('CAL_TRACKED_BOOKINGS') || '{}');
    } catch (e) { tracked = {}; }

    Object.keys(tracked).forEach(function(rowKey) {
      const trackedDate = tracked[rowKey];
      if (!trackedDate || trackedDate < todayStr) {
        delete tracked[rowKey];
        return;
      }
      if (!survivingBookingByRow[rowKey]) {
        const rowNum = Number(rowKey);
        const pInfo = patientsSheet.getRange(rowNum, 1, 1, 7).getValues()[0];
        const currentBookedStr = toDateStr_(pInfo[6]);
        if (currentBookedStr === trackedDate) {
          patientsSheet.getRange(rowNum, 7).setValue('');
          const noteCell = patientsSheet.getRange(rowNum, 14);
          const oldNote = String(noteCell.getValue() || '');
          const cancelTag = 'أُلغي من Cal.com (' + trackedDate + ')';
          if (oldNote.indexOf(cancelTag) === -1) {
            noteCell.setValue(oldNote ? oldNote + ' | ' + cancelTag : cancelTag);
          }
          recordFreedSlot_(String(pInfo[2] || '').trim(), trackedDate, String(pInfo[0] || '').trim(), '');
          autoCancelledCount++;
        }
        delete tracked[rowKey];
      }
    });

    Object.keys(survivingBookingByRow).forEach(function(rowKey) {
      const rowNum = Number(rowKey);
      const info = survivingBookingByRow[rowKey];
      const currentBookedStr = toDateStr_(patientsSheet.getRange(rowNum, 7).getValue());

      if (currentBookedStr !== info.dateStr) {
        patientsSheet.getRange(rowNum, 7).setValue(info.dateStr);
        updatedCount++;
      }
      if (isFrozenStatus_(patientsSheet.getRange(rowNum, 8).getValue())) {
        patientsSheet.getRange(rowNum, 8).setValue('نشط');
        const fnCell = patientsSheet.getRange(rowNum, 14);
        fnCell.setValue(v92_stripFreezeTag_(String(fnCell.getValue() || '')));
      }
      tracked[rowKey] = info.dateStr;

      if (info.normPhone && !patientsSheet.getRange(rowNum, 2).getValue()) {
        patientsSheet.getRange(rowNum, 2).setNumberFormat('@').setValue(formatDisplayPhone_(info.normPhone, ''));
      }
      if (info.email && !patientsSheet.getRange(rowNum, 5).getValue()) {
        patientsSheet.getRange(rowNum, 5).setValue(info.email);
      }
      const noteCell = patientsSheet.getRange(rowNum, 14);
      const oldNote = String(noteCell.getValue() || '');
      const tag = 'محجوز Cal.com ' + info.timeStr;
      if (oldNote.indexOf(tag) === -1) {
        noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
      }
    });

    props.setProperty('CAL_TRACKED_BOOKINGS', JSON.stringify(tracked));

    const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd - hh:mm a')
      .replace('AM', 'ص')
      .replace('PM', 'م');
    const summary = '✅ آخر تحديث: ' + stamp +
      ' (حجز: ' + updatedCount +
      ' | مكرر أُلغي: ' + autoDedupCount +
      ' | ترحيل: ' + rolledOverCount +
      ' | إلغاء: ' + autoCancelledCount +
      ' | مراجعة: ' + newReviewCount + ')';
    if (dashSheet) dashSheet.getRange('D3').setValue(summary);
    try { CacheService.getScriptCache().removeAll(['CAL_AVAIL_BUNDLE_V63', 'CLINIC_DATES_180D_V86']); } catch (e) {}
    SpreadsheetApp.flush();

    return { ok: true, summary: summary, autoDedupCount: autoDedupCount };
  } finally {
    lock.releaseLock();
  }
}

// =========================================================================
// 3) الربط السلس في الاتجاهين مع Cal.com عند النقل والإلغاء وتغيير المدة
// =========================================================================
function v88_findCalEventOnDate_(cal, dateStr, eventId, startMs, patientName, patientPhone) {
  if (!cal || !dateStr) return null;
  const bounds = v88_cairoDayBounds_(dateStr);
  const events = cal.getEvents(bounds.start, bounds.end);

  if (eventId) {
    for (let i = 0; i < events.length; i++) {
      if (events[i].getId() === eventId && (!startMs || Math.abs(events[i].getStartTime().getTime() - Number(startMs)) < 60000)) {
        return events[i];
      }
    }
  }

  const cleanName = normalizeName_(patientName || '');
  const normPhone = normalizePhoneForWa_(patientPhone || '');
  const shortPhone = normPhone.length >= 9 ? normPhone.slice(-9) : '';

  for (let i = 0; i < events.length; i++) {
    const ev = events[i];
    const title = ev.getTitle() || '';
    if (title.indexOf('عيادة ') === 0 || title.indexOf('مغلق -') === 0) continue;
    const desc = ev.getDescription() || '';
    const digitsHay = (title + ' ' + desc).replace(/[^\d]/g, '');
    if (shortPhone && digitsHay.indexOf(shortPhone) !== -1) return ev;
    if (cleanName.length >= 3 && normalizeName_(title + ' ' + desc).indexOf(cleanName) !== -1) return ev;
  }
  return null;
}

function v88_bookPatientDirect_(payload) {
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const row = Number(payload.row);
  if (!sheet || row < 2) throw new Error('صف المريض غير صالح');

  const dateStr = String(payload.date || '').trim();
  const timeStr = String(payload.startTime || '').trim();
  const durationMin = Number(payload.durationMin) >= 25 ? 30 : 15;
  const forceOverride = Boolean(payload.forceOverride);
  const isReschedule = Boolean(payload.isReschedule);
  const sourceEventId = String(payload.sourceEventId || '').trim();
  const sourceStartMs = Number(payload.sourceStartMs) || 0;
  if (!dateStr || !timeStr) throw new Error('التاريخ والساعة مطلوبان');

  const rowVals = sheet.getRange(row, 1, 1, 7).getValues()[0];
  const name = String(rowVals[0] || '').trim();
  let phone = String(rowVals[1] || '').replace(/^'/, '').trim();
  const clinic = String(rowVals[2] || '').trim();
  let email = String(rowVals[4] || '').trim();
  const oldBookedDate = toDateStr_(rowVals[6]) || String(payload.oldDateFallback || '');
  const is30 = durationMin >= 25;

  const startDt = v88_parseCairoDateTime_(dateStr, timeStr);
  const endDt = new Date(startDt.getTime() + durationMin * 60000);
  const cal = getClinicsCalendar_();

  if (!forceOverride && cal) {
    const conflicts = cal.getEvents(startDt, endDt).filter(function(ev) {
      const t = ev.getTitle() || '';
      if (t.indexOf('عيادة ') === 0) return false;
      if (sourceEventId && ev.getId() === sourceEventId) return false;
      if (isReschedule && normalizeName_(t).indexOf(normalizeName_(name)) !== -1) return false;
      return true;
    });
    if (conflicts.length > 0) {
      return {
        ok: false,
        conflict: true,
        conflictTitles: conflicts.map(function(c) {
          return c.getTitle() + ' (' + formatTimeAr_(c.getStartTime()) + ')';
        })
      };
    }
  }

  let oldDeleted = 0;
  let calSynced = false;
  let calAction = 'local_calendar';
  let calNote = '';
  let calError = '';

  // 1) عند النقل: نحاول العثور على الحدث القديم على الكالندر لاستخراج UID والإيميل والموبايل منه
  if (isReschedule && oldBookedDate && cal) {
    const existingEv = v88_findCalEventOnDate_(cal, oldBookedDate, sourceEventId, sourceStartMs, name, phone);
    if (existingEv) {
      const existingDesc = existingEv.getDescription() || '';
      const existingUid = v88_extractCalBookingUid_(existingDesc);
      const existingDur = Math.round((existingEv.getEndTime() - existingEv.getStartTime()) / 60000);
      const existingIs30 = existingDur >= 25;

      // استخراج الإيميل والموبايل من وصف حدث Cal.com القديم لو مش موجودين في الشيت
      if (!email || email.indexOf('@') === -1) {
        const emMatch = existingDesc.match(/[\w.\-+]+@[\w.\-]+\.\w+/);
        if (emMatch) email = emMatch[0].trim();
      }
      if (!phone) {
        const phMatch = existingDesc.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
        if (phMatch) phone = phMatch[1].trim();
      }

      if (existingUid && getCalApiKey_() && existingIs30 === is30 && !forceOverride) {
        const reschRes = v88_rescheduleCalBookingByUid_(
          existingUid,
          startDt,
          'تم تعديل الموعد من تطبيق د. محمود عزمي'
        );
        if (reschRes && reschRes.ok) {
          calSynced = true;
          calAction = 'cal_rescheduled';
          calNote = 'تم نقل الميعاد مباشرة داخل Cal.com (الوقت القديم اتفتح والجديد اتثبّت أوتوماتيك)';
          oldDeleted = 1;
          recordFreedSlot_(clinic, oldBookedDate, name, formatTimeAr_(existingEv.getStartTime()));
          Utilities.sleep(1500);
        } else {
          calError = (reschRes && reschRes.error) ? ('فشل Reschedule: ' + reschRes.error) : '';
          // إلغاء القديم في Cal.com ومحاولة إنشاء حجز جديد بالوقت الجديد داخل Cal.com
          const cRes = v88_cancelCalBookingByUid_(
            existingUid,
            'تم نقل موعدك إلى يوم ' + dateStr + ' الساعة ' + formatTimeAr_(startDt) + ' من عيادة د. محمود عزمي'
          );
          try { existingEv.deleteEvent(); } catch (e) {}
          oldDeleted = 1;
          if (cRes && cRes.ok) {
            Utilities.sleep(1200);
          }
          recordFreedSlot_(clinic, oldBookedDate, name, '');
        }
      } else {
        // المدة اتغيرت (مثلاً 15د ↔ 30د) أو الميعاد يدوي -> نمسح القديم (ويلغيه من Cal.com لو ليه UID)
        oldDeleted = deletePatientEventsOnDate_(name, phone, oldBookedDate);
        if (oldDeleted > 0) {
          recordFreedSlot_(clinic, oldBookedDate, name, '');
          Utilities.sleep(1200);
        }
      }
    }
  }

  // 2) لو ماتعملش Cal.com Reschedule مباشر: ننشئ الحجز الجديد داخل Cal.com بملء الحقول المطلوبة تلقائياً
  if (calAction !== 'cal_rescheduled') {
    let createdOnCal = false;
    if (!forceOverride && getCalApiKey_()) {
      const etId = findClinicCalEventTypeId_(ss, clinic, is30);
      if (etId) {
        const cbRes = v89_createCalBookingSmart_(etId, startDt, name, email, phone, clinic, row);
        if (cbRes && cbRes.ok) {
          createdOnCal = true;
          calSynced = true;
          calAction = 'cal_created';
          calNote = 'تم تثبيت الحجز الجديد مباشرة داخل Cal.com والكالندر!';
          calError = '';
          Utilities.sleep(1200);
        } else if (cbRes && cbRes.error) {
          calError = (calError ? (calError + ' | ') : '') + 'فشل الحجز في Cal.com: ' + cbRes.error;
        }
      } else {
        calError = (calError ? (calError + ' | ') : '') + 'لم يتم العثور على رابط Cal.com للعيادة (' + clinic + ')';
      }
    }

    if (!createdOnCal) {
      const dot = is30 ? '🔴' : '🟢';
      const clinicShort = clinic.replace(' Dental Clinic', '').replace('سرور لطب الأسنان • ', '');
      const title = dot + ' ' + name + ' - ' + clinicShort;
      const desc = 'العيادة: ' + clinic +
        '\nالمريض: ' + name +
        (phone ? '\nالموبايل: ' + phone : '') +
        '\nالمدة: ' + durationMin + ' دقيقة' +
        (payload.stepNote ? '\nالخطوة: ' + payload.stepNote : '') +
        '\n(' + (isReschedule ? 'تم نقله' : 'حجز مباشر') + ' من تطبيق د. محمود عزمي)';

      const ev = cal.createEvent(title, startDt, endDt, { description: desc, location: clinic });
      ev.setColor(is30 ? APP_CONFIG.COLOR_30MIN_RED : APP_CONFIG.COLOR_FOLLOWUP_GREEN);
      if (calError) {
        calNote = 'تم التثبيت على Google Calendar فقط — Cal.com رفض التعديل (' + calError + ')';
      }
    }
  }

  sheet.getRange(row, 7).setValue(dateStr);
  try {
    const props = PropertiesService.getScriptProperties();
    const tracked = JSON.parse(props.getProperty('CAL_TRACKED_BOOKINGS') || '{}');
    if (calAction === 'cal_rescheduled' || calAction === 'cal_created') {
      tracked[String(row)] = dateStr;
    } else if (tracked[String(row)]) {
      delete tracked[String(row)];
    }
    props.setProperty('CAL_TRACKED_BOOKINGS', JSON.stringify(tracked));
  } catch (e) {}

  const noteCell = sheet.getRange(row, 14);
  const oldNote = String(noteCell.getValue() || '').trim();
  const tag = (isReschedule ? 'نقل ميعاد ' : 'حجز مباشر ') + dateStr + ' ' + formatTimeAr_(startDt) + (payload.stepNote ? ' (' + payload.stepNote + ')' : '');
  noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
  SpreadsheetApp.flush();

  return {
    ok: true,
    conflict: false,
    oldDeleted: oldDeleted,
    calSynced: calSynced,
    calAction: calAction,
    calNote: calNote,
    calError: calError,
    dayLabel: formatArabicDayDate_(startDt),
    timeDisplay: formatTimeAr_(startDt),
    clinic: clinic,
    name: name,
    phone: phone,
    waPhone: normalizePhoneForWa_(phone)
  };
}

function v88_cancelSpecificEvent_(payload) {
  const eventId = String(payload.eventId || '').trim();
  const startMs = Number(payload.startMs) || 0;
  const dateStr = String(payload.dateStr || '').trim();
  const patientRow = Number(payload.patientRow) || 0;

  if (!eventId || !dateStr) throw new Error('بيانات الحدث غير مكتملة');
  const cal = getClinicsCalendar_();
  const bounds = v88_cairoDayBounds_(dateStr);
  const events = cal.getEvents(bounds.start, bounds.end);

  let targetEv = null;
  for (let i = 0; i < events.length; i++) {
    if (events[i].getId() === eventId && (!startMs || Math.abs(events[i].getStartTime().getTime() - startMs) < 60000)) {
      targetEv = events[i];
      break;
    }
  }
  if (!targetEv) throw new Error('لم يتم العثور على هذا الميعاد (ربما تم حذفه مسبقاً)');

  const evTitle = targetEv.getTitle() || '';
  const evDesc = targetEv.getDescription() || '';
  const evLoc = targetEv.getLocation() || '';
  const evTimeStr = formatTimeAr_(targetEv.getStartTime());
  const clinicDetected = detectClinic_(evTitle, evDesc, evLoc);

  const calUid = v88_extractCalBookingUid_(evDesc);
  let calCancelled = false;
  let calError = '';
  if (calUid) {
    const cRes = v88_cancelCalBookingByUid_(calUid, 'تم إلغاء الميعاد من تطبيق د. محمود عزمي');
    calCancelled = Boolean(cRes && cRes.ok);
    if (!calCancelled) calError = (cRes && cRes.error) ? cRes.error : 'تأكد من ربط Cal.com API';
  }
  try { targetEv.deleteEvent(); } catch (e) {}

  if (clinicDetected && clinicDetected !== 'غير محدد') {
    recordFreedSlot_(clinicDetected, dateStr, extractGuestName_(evTitle, evDesc), evTimeStr);
  }

  let clearedSheet = false;
  if (patientRow >= 2) {
    const ss = getSS_();
    const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
    if (sheet) {
      const rowVals = sheet.getRange(patientRow, 1, 1, 7).getValues()[0];
      const pName = normalizeName_(rowVals[0]);
      const pPhone = normalizePhoneForWa_(rowVals[1]);
      const pTail = pPhone.length >= 9 ? pPhone.slice(-9) : '';
      const remaining = cal.getEvents(bounds.start, bounds.end).filter(function(ev) {
        const t = ev.getTitle() || '';
        if (t.indexOf('عيادة ') === 0 || t.indexOf('مغلق -') === 0) return false;
        const desc = ev.getDescription() || '';
        const digits = (t + ' ' + desc).replace(/[^\d]/g, '');
        if (pTail && digits.indexOf(pTail) !== -1) return true;
        return pName.length >= 3 && normalizeName_(t + ' ' + desc).indexOf(pName) !== -1;
      });

      if (remaining.length === 0 && toDateStr_(rowVals[6]) === dateStr) {
        sheet.getRange(patientRow, 7).setValue('');
        const noteCell = sheet.getRange(patientRow, 14);
        const oldNote = String(noteCell.getValue() || '').trim();
        const tag = 'تم إلغاء ميعاد ' + dateStr;
        if (oldNote.indexOf(tag) === -1) {
          noteCell.setValue(oldNote ? oldNote + ' | ' + tag : tag);
        }
        clearedSheet = true;
      }
      SpreadsheetApp.flush();
    }
  }

  return {
    ok: true,
    clearedSheet: clearedSheet,
    calFoundUid: Boolean(calUid),
    calCancelled: calCancelled,
    calError: calError
  };
}

function v88_deleteSingleCalendarEvent_(eventId, startMs, dateStr) {
  const cal = getClinicsCalendar_();
  if (!cal || !dateStr) throw new Error('بيانات الحدث غير مكتملة');
  const bounds = v88_cairoDayBounds_(dateStr);
  const events = cal.getEvents(bounds.start, bounds.end);

  for (let i = 0; i < events.length; i++) {
    const ev = events[i];
    if (ev.getId() === eventId && Math.abs(ev.getStartTime().getTime() - Number(startMs)) < 60000) {
      const uid = v88_extractCalBookingUid_(ev.getDescription() || '');
      if (uid && getCalApiKey_()) {
        v88_cancelCalBookingByUid_(uid, 'تم إلغاء الميعاد من تطبيق د. محمود عزمي');
      }
      ev.deleteEvent();
      return { ok: true };
    }
  }
  throw new Error('لم يتم العثور على الحدث على التقويم (ربما تم حذفه مسبقاً)');
}

function v88_toggleEventDuration_(payload) {
  const eventId = String(payload.eventId || '').trim();
  const startMs = Number(payload.startMs) || 0;
  const dateStr = String(payload.dateStr || '').trim();
  const newDur = Number(payload.newDurationMin) >= 25 ? 30 : 15;
  const want30 = newDur >= 25;
  const forceOverride = Boolean(payload.forceOverride);
  const patientRow = Number(payload.patientRow) || 0;

  if (!eventId || !dateStr) throw new Error('بيانات الحدث غير مكتملة');
  const cal = getClinicsCalendar_();
  const bounds = v88_cairoDayBounds_(dateStr);
  const events = cal.getEvents(bounds.start, bounds.end);

  let targetEv = null;
  for (let i = 0; i < events.length; i++) {
    if (events[i].getId() === eventId && Math.abs(events[i].getStartTime().getTime() - startMs) < 60000) {
      targetEv = events[i];
      break;
    }
  }
  if (!targetEv) throw new Error('لم يتم العثور على الميعاد على الكالندر');

  const st = targetEv.getStartTime();
  const newEnd = new Date(st.getTime() + newDur * 60000);

  if (want30 && !forceOverride) {
    const conflicts = cal.getEvents(st, newEnd).filter(function(ev) {
      if (ev.getId() === targetEv.getId() && Math.abs(ev.getStartTime().getTime() - st.getTime()) < 60000) return false;
      const t = ev.getTitle() || '';
      if (t.indexOf('عيادة ') === 0) return false;
      return true;
    });
    if (conflicts.length > 0) {
      return {
        ok: false,
        conflict: true,
        conflictTitles: conflicts.map(function(c) { return c.getTitle() + ' (' + formatTimeAr_(c.getStartTime()) + ')'; })
      };
    }
  }

  const evDesc = targetEv.getDescription() || '';
  const evTitle = targetEv.getTitle() || '';
  const evLoc = targetEv.getLocation() || '';
  const bookingUid = v88_extractCalBookingUid_(evDesc);

  // التعديل المباشر داخل Cal.com في الاتجاهين (30د -> 15د وكذلك 15د -> 30د)
  if (bookingUid && getCalApiKey_() && (!want30 || !forceOverride)) {
    const ss = getSS_();
    const clinicDetected = detectClinic_(evTitle, evDesc, evLoc);
    let guestName = extractGuestName_(evTitle, evDesc);
    const emailMatch = evDesc.match(/[\w.\-+]+@[\w.\-]+\.\w+/);
    let guestEmail = emailMatch ? emailMatch[0].trim() : '';
    const phoneMatch = evDesc.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
    let guestPhone = phoneMatch ? phoneMatch[1].trim() : '';
    let clinicFinal = clinicDetected !== 'غير محدد' ? clinicDetected : '';

    if (patientRow >= 2) {
      const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
      if (pSheet) {
        const pVals = pSheet.getRange(patientRow, 1, 1, 5).getValues()[0];
        if (pVals[0]) guestName = String(pVals[0]).trim();
        if (pVals[1]) guestPhone = String(pVals[1]).replace(/^'/, '').trim();
        if (pVals[2]) clinicFinal = String(pVals[2]).trim();
        if (!guestEmail && pVals[4]) guestEmail = String(pVals[4]).trim();
      }
    }

    const targetTypeId = findClinicCalEventTypeId_(ss, clinicFinal, want30);
    // عند التطويل لـ 30 د: نلغي القديم ونعمل 30 د في Cal.com فقط لو العيادة ليها EventType 30 د فعلاً
    // عند التقصير لـ 15 د: نلغي الـ 30 د دائماً عشان الربع ساعة التانية تتفتح فوراً
    if (!want30 || targetTypeId) {
      const reasonTxt = want30
        ? 'تعديل مدة الجلسة إلى 30 دقيقة — ميعادك ثابت في نفس الساعة'
        : 'تعديل مدة الجلسة إلى متابعة 15 دقيقة — ميعادك ثابت في نفس الساعة';
      const cancelRes = v88_cancelCalBookingByUid_(bookingUid, reasonTxt);
      if (cancelRes && cancelRes.ok) {
        try { targetEv.deleteEvent(); } catch (e) {}
        Utilities.sleep(1000);

        let rebookedInCal = false;
        let calErr = '';
        if (targetTypeId) {
          const rebookRes = v89_createCalBookingSmart_(targetTypeId, st, guestName, guestEmail, guestPhone, clinicFinal, patientRow);
          if (rebookRes && rebookRes.ok) {
            rebookedInCal = true;
            Utilities.sleep(1200);
          } else if (rebookRes && rebookRes.error) {
            calErr = rebookRes.error;
          }
        }

        if (!rebookedInCal) {
          const clinicShort = (clinicFinal || 'العيادة').replace(' Dental Clinic', '').replace('سرور لطب الأسنان • ', '');
          const dot = want30 ? '🔴' : '🟢';
          const cleanTitle = dot + ' ' + guestName + ' - ' + clinicShort;
          const cleanDesc = 'العيادة: ' + (clinicFinal || 'غير محدد') +
            '\nالمريض: ' + guestName +
            (guestPhone ? '\nالموبايل: ' + guestPhone : '') +
            '\nالمدة: ' + newDur + ' دقيقة\n(تم تعديل المدة تلقائياً من تطبيق د. محمود عزمي)';
          const freshEv = cal.createEvent(cleanTitle, st, newEnd, { description: cleanDesc, location: clinicFinal || evLoc });
          freshEv.setColor(want30 ? APP_CONFIG.COLOR_30MIN_RED : APP_CONFIG.COLOR_FOLLOWUP_GREEN);
        }

        invalidateAppDataCache_();
        return {
          ok: true,
          newDurationMin: newDur,
          endTime: formatTimeAr_(newEnd),
          patientRow: patientRow,
          calSynced: rebookedInCal || !want30,
          rebookedInCal: rebookedInCal,
          message: rebookedInCal
            ? (want30
              ? '✅ تم تحويل الحجز داخل Cal.com إلى 30 د وقفل الربع ساعة الإضافية فوراً!'
              : '✅ تم تحويل الحجز داخل Cal.com إلى 15 د وفتح الربع ساعة التانية فوراً!')
            : (want30
              ? ('⚠️ تم التثبيت 30 د على الكالندر فقط (Cal.com رفض الحجز: ' + (calErr || 'خارج الساعات المتاحة') + ')')
              : '✅ تم إلغاء الـ 30 د من Cal.com وتثبيت 15 د على الكالندر (الربع ساعة التانية اتفتحت على Cal.com)!')
        };
      }
    }
  }

  targetEv.setTime(st, newEnd);
  targetEv.setColor(want30 ? APP_CONFIG.COLOR_30MIN_RED : APP_CONFIG.COLOR_FOLLOWUP_GREEN);
  let newTitle = evTitle;
  if (want30 && evTitle.indexOf('🟢') !== -1) newTitle = evTitle.replace('🟢', '🔴');
  else if (!want30 && evTitle.indexOf('🔴') !== -1) newTitle = evTitle.replace('🔴', '🟢');
  if (newTitle !== evTitle) targetEv.setTitle(newTitle);
  invalidateAppDataCache_();

  return {
    ok: true,
    newDurationMin: newDur,
    endTime: formatTimeAr_(newEnd),
    patientRow: patientRow,
    calSynced: want30,
    message: want30
      ? '✅ تم تطويل الميعاد إلى 30 دقيقة على الكالندر'
      : (bookingUid && !getCalApiKey_()
        ? '✅ تم تقصير الميعاد على الكالندر — اربط مفتاح Cal.com API ليسمّع التقصير في Cal.com أوتوماتيك.'
        : '✅ تم تعديل المدة إلى 15 دقيقة بنجاح')
  };
}

// =========================================================================
// 4) منظومة الحسابات الكاملة: خطط الدفع + «هدفع لما أروّح» + جهة التحصيل + «عليه قسط المرة دي»
// =========================================================================
function v88_ensureFinanceColumns_(sh) {
  if (!sh) return;
  if (sh.getLastColumn() < 15 || !String(sh.getRange(1, 12).getValue() || '').trim()) {
    sh.getRange(1, 12, 1, 4)
      .setValues([['حالة التحصيل', 'جهة التحصيل', 'تاريخ المتابعة', 'تاريخ تأكيد الاستلام']])
      .setFontWeight('bold')
      .setBackground('#004d46')
      .setFontColor('#ffffff');
  }
}

function v88_defaultPatientPlan_(legacyTotalFee) {
  return {
    totalFee: Math.max(0, Number(legacyTotalFee) || 0),
    openingPaid: 0,
    installmentAmount: 0,
    planMode: 'none', // 'none' | 'every_visit' | 'every_2_visits' | 'custom'
    dueNextVisit: false,
    dueNextAmount: 0,
    dueNextReason: '',
    visitsSinceLastPay: 0
  };
}

function v88_readAllPatientPlans_(ss) {
  const cfgSh = ss.getSheetByName(APP_CONFIG.FINANCE_CONFIG_SHEET);
  const legacyFees = {};
  const plans = {};
  if (!cfgSh || cfgSh.getLastRow() < 2) return plans;

  const rows = cfgSh.getRange(2, 1, cfgSh.getLastRow() - 1, 3).getValues();
  rows.forEach(function(r) {
    const t = String(r[0] || '').trim();
    const k = Number(r[1]);
    if (!k || k < 2) return;
    if (t === 'PATIENT_FEE') {
      const v = Number(r[2]);
      if (!isNaN(v) && v >= 0) legacyFees[k] = v;
    } else if (t === 'PATIENT_PLAN' && r[2]) {
      try {
        const parsed = JSON.parse(String(r[2]));
        if (parsed && typeof parsed === 'object') {
          plans[k] = Object.assign(v88_defaultPatientPlan_(0), parsed);
        }
      } catch (e) {}
    }
  });

  Object.keys(legacyFees).forEach(function(rk) {
    const rn = Number(rk);
    if (!plans[rn]) {
      plans[rn] = v88_defaultPatientPlan_(legacyFees[rn]);
    } else if (!plans[rn].totalFee && legacyFees[rn] > 0) {
      plans[rn].totalFee = legacyFees[rn];
    }
  });

  return plans;
}

function v88_savePatientPlanInternal_(ss, row, patch) {
  const cfgSh = getOrCreateFinanceConfigSheet_(ss);
  const allPlans = v88_readAllPatientPlans_(ss);
  const cur = allPlans[row] ? Object.assign(v88_defaultPatientPlan_(0), allPlans[row]) : v88_defaultPatientPlan_(0);

  if (patch.totalFee !== undefined && patch.totalFee !== '' && !isNaN(Number(patch.totalFee))) {
    cur.totalFee = Math.max(0, Math.round(Number(patch.totalFee)));
    upsertConfigRow_(cfgSh, 'PATIENT_FEE', String(row), cur.totalFee, 'إجمالي تكلفة العلاج');
  }
  if (patch.openingPaid !== undefined && patch.openingPaid !== '' && !isNaN(Number(patch.openingPaid))) {
    cur.openingPaid = Math.max(0, Math.round(Number(patch.openingPaid)));
  }
  if (patch.installmentAmount !== undefined && patch.installmentAmount !== '' && !isNaN(Number(patch.installmentAmount))) {
    cur.installmentAmount = Math.max(0, Math.round(Number(patch.installmentAmount)));
  }
  if (patch.planMode !== undefined) {
    const allowed = { none: true, every_visit: true, every_2_visits: true, custom: true };
    if (allowed[String(patch.planMode)]) cur.planMode = String(patch.planMode);
  }
  if (patch.dueNextVisit !== undefined) {
    cur.dueNextVisit = Boolean(patch.dueNextVisit);
  }
  if (patch.dueNextAmount !== undefined && patch.dueNextAmount !== '' && !isNaN(Number(patch.dueNextAmount))) {
    cur.dueNextAmount = Math.max(0, Math.round(Number(patch.dueNextAmount)));
  }
  if (patch.dueNextReason !== undefined) {
    cur.dueNextReason = String(patch.dueNextReason || '').trim().slice(0, 80);
  }
  if (patch.visitsSinceLastPay !== undefined && !isNaN(Number(patch.visitsSinceLastPay))) {
    cur.visitsSinceLastPay = Math.max(0, Math.round(Number(patch.visitsSinceLastPay)));
  }

  upsertConfigRow_(cfgSh, 'PATIENT_PLAN', String(row), JSON.stringify(cur), 'خطة الدفع والأقساط');
  SpreadsheetApp.flush();
  return cur;
}

function savePatientPaymentPlan(payload) {
  const p = payload || {};
  const row = Number(p.row);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  const ss = getSS_();
  const saved = v88_savePatientPlanInternal_(ss, row, p);
  return { ok: true, plan: saved };
}

function togglePatientNextDue(payload) {
  const p = payload || {};
  const row = Number(p.row);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  const ss = getSS_();
  const saved = v88_savePatientPlanInternal_(ss, row, {
    dueNextVisit: Boolean(p.dueNextVisit),
    dueNextAmount: p.dueNextAmount !== undefined ? (Number(p.dueNextAmount) || 0) : undefined,
    dueNextReason: p.dueNextReason !== undefined ? String(p.dueNextReason || '').trim() : undefined
  });
  return { ok: true, plan: saved };
}

function v88_computePaymentReminder_(plan, totalPaidAll, pendingPromisesForPatient) {
  const pl = plan || v88_defaultPatientPlan_(0);
  const totalFee = Number(pl.totalFee) || 0;
  const remaining = totalFee > 0 ? Math.max(0, totalFee - (Number(totalPaidAll) || 0)) : 0;
  const hasBalanceOrOpen = (totalFee === 0) || (remaining > 0);

  let isDueNextVisit = Boolean(pl.dueNextVisit);
  let dueSource = pl.dueNextVisit ? 'manual' : '';
  if (!isDueNextVisit && hasBalanceOrOpen) {
    if (pl.planMode === 'every_visit') {
      isDueNextVisit = true;
      dueSource = 'every_visit';
    } else if (pl.planMode === 'every_2_visits' && (Number(pl.visitsSinceLastPay) || 0) >= 1) {
      isDueNextVisit = true;
      dueSource = 'every_2_visits';
    }
  }

  let dueAmount = 0;
  if (isDueNextVisit) {
    if (Number(pl.dueNextAmount) > 0) {
      dueAmount = Number(pl.dueNextAmount);
    } else if (Number(pl.installmentAmount) > 0) {
      dueAmount = (totalFee > 0 && remaining > 0) ? Math.min(Number(pl.installmentAmount), remaining) : Number(pl.installmentAmount);
    }
  }

  let dueReason = String(pl.dueNextReason || '').trim();
  if (!dueReason && isDueNextVisit) {
    if (dueSource === 'every_visit') dueReason = 'قسط المتابعة الشهري';
    else if (dueSource === 'every_2_visits') dueReason = 'قسط كل زيارتين';
    else dueReason = 'قسط مستحق المرة دي';
  }

  const pendList = Array.isArray(pendingPromisesForPatient) ? pendingPromisesForPatient : [];
  const pendingTotal = pendList.reduce(function(acc, x) { return acc + (Number(x.amount) || 0); }, 0);
  const firstPend = pendList.length ? pendList[0] : null;

  return {
    isDueNextVisit: isDueNextVisit,
    dueSource: dueSource,
    dueAmount: dueAmount,
    dueReason: dueReason,
    hasPendingPromise: pendList.length > 0,
    pendingCount: pendList.length,
    pendingAmount: pendingTotal,
    pendingPromiseId: firstPend ? firstPend.id : '',
    pendingPromiseDate: firstPend ? firstPend.date : '',
    pendingFollowUpDate: firstPend ? firstPend.followUpDate : ''
  };
}

function v88_appendPaymentReminderLine_(msg, paymentReminder) {
  if (!msg || !paymentReminder || !paymentReminder.isDueNextVisit) return msg;
  if (msg.indexOf('القسط المستحق') !== -1 || msg.indexOf('قسط المتابعة') !== -1) return msg;
  const amt = Number(paymentReminder.dueAmount) || 0;
  const line = amt > 0
    ? ('\n💰 نذكّر حضرتك بأن هذه الزيارة تشمل القسط المستحق (' + amt.toLocaleString() + ' ج.م).')
    : '\n💰 نذكّر حضرتك بأن هذه الزيارة تشمل القسط المستحق للمتابعة.';
  return msg + line;
}

function v88_buildPendingPromiseWaMsg_(name, clinic, amount, visitDate, instaPayHandle) {
  const amtStr = (Number(amount) || 0).toLocaleString();
  return 'أهلاً بحضرتك يا ' + name + ' 👋 بنطمن عليك بعد جلسة التقويم' +
    (visitDate ? (' (' + visitDate + ')') : '') +
    ' وبنذكّر حضرتك بتحويل دفعة الجلسة (' + amtStr + ' ج.م)' +
    (instaPayHandle ? (' على إنستاباي: ' + instaPayHandle) : ' على إنستاباي') +
    '، ولما التحويل يتم ابعتلنا السكرين شوت عشان نسجّلها في ملفك 🦷✨';
}

function v88_buildSecretaryPendingPromiseWaMsg_(name, clinic, amount, visitDate, patientPhone) {
  const amtStr = (Number(amount) || 0).toLocaleString();
  return 'مساء الخير 👋 بخصوص الحالة *' + name + '*' +
    (patientPhone ? (' (' + patientPhone + ')') : '') +
    ' في عيادة ' + clinic +
    (visitDate ? (' — جلسة يوم ' + visitDate) : '') +
    '، يا ريت تفكّروا المريض بتحويل دفعة الجلسة (' + amtStr + ' ج.م) وتبعتولنا تأكيد أول ما يتم السداد. شكراً جزيلاً 🦷';
}

function v88_buildFinanceSummary_(ss, clinics, todayStr) {
  const cfgSh = ss.getSheetByName(APP_CONFIG.FINANCE_CONFIG_SHEET);
  const clinicShares = {};
  const clinicSecWaMap = {};
  (clinics || []).forEach(function(c) {
    clinicShares[c.name] = 50;
    const sp = String(c.secretaryPhone || '').trim();
    if (sp && sp !== '—') clinicSecWaMap[c.name] = normalizePhoneForWa_(sp);
  });

  if (cfgSh && cfgSh.getLastRow() >= 2) {
    const cRows = cfgSh.getRange(2, 1, cfgSh.getLastRow() - 1, 3).getValues();
    cRows.forEach(function(r) {
      const t = String(r[0] || '').trim();
      const k = String(r[1] || '').trim();
      const v = Number(r[2]);
      if (t === 'CLINIC_SHARE' && k && clinicShares.hasOwnProperty(k) && !isNaN(v)) {
        clinicShares[k] = v;
      }
    });
  }

  const allPlans = v88_readAllPatientPlans_(ss);
  const vipCfg = getVipDesignConfig_(ss, false);
  const instaPayHandle = (vipCfg && vipCfg.instaPayHandle) ? String(vipCfg.instaPayHandle).trim() : '';

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const pMeta = {};
  if (pSheet && pSheet.getLastRow() >= 2) {
    const pVals = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 3).getValues();
    pVals.forEach(function(pv, idx) {
      if (pv[0]) {
        const ph = String(pv[1] || '').replace(/^'/, '').trim();
        pMeta[idx + 2] = {
          name: String(pv[0]).trim(),
          phone: ph,
          waPhone: normalizePhoneForWa_(ph),
          clinic: String(pv[2] || '').trim()
        };
      }
    });
  }

  const now = new Date();
  const curMonthPrefix = todayStr.slice(0, 7);
  const prevMonthDt = new Date(now.getFullYear(), now.getMonth() - 1, 1);
  const prevMonthPrefix = Utilities.formatDate(prevMonthDt, APP_CONFIG.TZ, 'yyyy-MM');
  const past30FinStr = Utilities.formatDate(new Date(now.getFullYear(), now.getMonth(), now.getDate() - 30), APP_CONFIG.TZ, 'yyyy-MM-dd');

  const todaySummary = {
    totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0,
    clinicSafeTotal: 0, doctorAccountTotal: 0, netDueToDoctor: 0,
    byClinic: {}, byMethod: {}, items: []
  };
  const monthSummary = {
    monthLabel: curMonthPrefix, totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0,
    clinicSafeTotal: 0, doctorAccountTotal: 0, netDueToDoctor: 0,
    byClinic: {}
  };
  const prevMonthSummary = { monthLabel: prevMonthPrefix, totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0 };
  const last30Summary = { totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0, byClinic: {} };
  const byRow = {};
  const pendingPromises = [];
  let pendingTotal = 0;

  function ensureRowFin_(rn) {
    if (!byRow[rn]) {
      const pl = allPlans[rn] || v88_defaultPatientPlan_(0);
      byRow[rn] = {
        totalFee: pl.totalFee || 0,
        openingPaid: pl.openingPaid || 0,
        totalPaidSystem: 0,
        totalPaid: pl.openingPaid || 0,
        remaining: 0,
        plan: pl,
        payments: [],
        pendingPromises: []
      };
    }
    return byRow[rn];
  }

  Object.keys(allPlans).forEach(function(rk) { ensureRowFin_(Number(rk)); });

  const finSh = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
  if (finSh && finSh.getLastRow() >= 2) {
    const numCols = Math.max(finSh.getLastColumn(), 11);
    const fRows = finSh.getRange(2, 1, finSh.getLastRow() - 1, Math.min(numCols, 15)).getValues();
    fRows.forEach(function(r) {
      const id = String(r[0] || '').trim();
      if (!id) return;
      const dtStr = toDateStr_(r[1]);
      const pRow = Number(r[2]) || 0;
      const pName = String(r[3] || '').trim();
      const clinic = String(r[4] || '').trim();
      const amt = Number(r[5]) || 0;
      const method = String(r[6] || 'كاش').trim();
      const pct = (r[7] !== '' && r[7] !== null && r[7] !== undefined) ? Number(r[7]) : (clinicShares[clinic] !== undefined ? clinicShares[clinic] : 50);
      const docAmt = (r[8] !== '' && r[8] !== null && r[8] !== undefined) ? Number(r[8]) : Math.round(amt * pct / 100);
      const clnAmt = (r[9] !== '' && r[9] !== null && r[9] !== undefined) ? Number(r[9]) : (amt - docAmt);
      const note = String(r[10] || '').trim();
      const payStatus = (numCols >= 12 && String(r[11] || '').trim()) ? String(r[11]).trim() : 'مدفوع';
      const collectedBy = (numCols >= 13 && String(r[12] || '').trim()) ? String(r[12]).trim() : 'خزنة العيادة';
      const followUpDate = (numCols >= 14) ? toDateStr_(r[13]) : '';
      const confirmedDate = (numCols >= 15) ? toDateStr_(r[14]) : '';

      if (payStatus === 'ملغي') return;

      // حالة «وعد بالدفع» (هدفع لما أروّح) -> لا يدخل في الدخل الفعلي حتى تأكيد الاستلام!
      if (payStatus === 'وعد بالدفع') {
        const pm = pMeta[pRow] || { phone: '', waPhone: '' };
        const isBendaryClinic = (String(clinic || '').toLowerCase().indexOf('bendary') !== -1 || String(clinic || '').indexOf('بنداري') !== -1);
        const secWa = clinicSecWaMap[clinic] || '';
        const waTargetType = isBendaryClinic ? 'patient' : 'secretary';
        const waMsg = isBendaryClinic
          ? v88_buildPendingPromiseWaMsg_(pName, clinic, amt, dtStr, instaPayHandle)
          : v88_buildSecretaryPendingPromiseWaMsg_(pName, clinic, amt, dtStr, pm.phone || '');
        const waReminderUrl = isBendaryClinic
          ? (pm.waPhone ? ('https://wa.me/' + pm.waPhone + '?text=' + encodeURIComponent(waMsg)) : '')
          : (secWa ? ('https://wa.me/' + secWa + '?text=' + encodeURIComponent(waMsg)) : ('https://wa.me/?text=' + encodeURIComponent(waMsg)));
        const isOverdue = Boolean(followUpDate && followUpDate <= todayStr) || Boolean(dtStr && dtStr < todayStr);
        const pObj = {
          id: id,
          date: dtStr,
          followUpDate: followUpDate || addDaysToDateStr_(dtStr || todayStr, 1),
          isOverdue: isOverdue,
          patientRow: pRow,
          name: pName,
          clinic: clinic,
          amount: amt,
          method: method,
          collectedBy: collectedBy,
          note: note,
          phone: pm.phone || '',
          waPhone: pm.waPhone || '',
          waTargetType: waTargetType,
          waReminderUrl: waReminderUrl,
          canConfirm: true
        };
        pendingPromises.push(pObj);
        pendingTotal += amt;
        if (pRow >= 2) {
          ensureRowFin_(pRow).pendingPromises.push(pObj);
        }
        return;
      }

      // حالة «مدفوع» فعلياً
      const effectiveDate = confirmedDate || dtStr;
      const isDocPersonal = (collectedBy === 'حساب الدكتور الشخصي');
      const netDelta = isDocPersonal ? (-clnAmt) : (+docAmt);

      if (pRow >= 2) {
        const rf = ensureRowFin_(pRow);
        rf.totalPaidSystem += amt;
        rf.totalPaid = rf.openingPaid + rf.totalPaidSystem;
        rf.payments.push({
          id: id, date: effectiveDate, amount: amt, method: method,
          collectedBy: collectedBy, docAmt: docAmt, clnAmt: clnAmt, note: note
        });
      }

      if (effectiveDate === todayStr) {
        todaySummary.totalPaid += amt;
        todaySummary.doctorShare += docAmt;
        todaySummary.clinicShare += clnAmt;
        todaySummary.count++;
        if (isDocPersonal) todaySummary.doctorAccountTotal += amt;
        else todaySummary.clinicSafeTotal += amt;
        todaySummary.netDueToDoctor += netDelta;

        todaySummary.byMethod[method] = (todaySummary.byMethod[method] || 0) + amt;
        if (!todaySummary.byClinic[clinic]) {
          todaySummary.byClinic[clinic] = {
            totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0,
            clinicSafeTotal: 0, doctorAccountTotal: 0, netDueToDoctor: 0
          };
        }
        todaySummary.byClinic[clinic].totalPaid += amt;
        todaySummary.byClinic[clinic].doctorShare += docAmt;
        todaySummary.byClinic[clinic].clinicShare += clnAmt;
        todaySummary.byClinic[clinic].count++;
        if (isDocPersonal) todaySummary.byClinic[clinic].doctorAccountTotal += amt;
        else todaySummary.byClinic[clinic].clinicSafeTotal += amt;
        todaySummary.byClinic[clinic].netDueToDoctor += netDelta;

        todaySummary.items.push({
          id: id, name: pName, clinic: clinic, amount: amt, method: method,
          collectedBy: collectedBy, docAmt: docAmt, clnAmt: clnAmt, note: note
        });
      }

      if (effectiveDate && effectiveDate.indexOf(curMonthPrefix) === 0) {
        monthSummary.totalPaid += amt;
        monthSummary.doctorShare += docAmt;
        monthSummary.clinicShare += clnAmt;
        monthSummary.count++;
        if (isDocPersonal) monthSummary.doctorAccountTotal += amt;
        else monthSummary.clinicSafeTotal += amt;
        monthSummary.netDueToDoctor += netDelta;

        if (!monthSummary.byClinic[clinic]) {
          monthSummary.byClinic[clinic] = {
            totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0,
            clinicSafeTotal: 0, doctorAccountTotal: 0, netDueToDoctor: 0
          };
        }
        monthSummary.byClinic[clinic].totalPaid += amt;
        monthSummary.byClinic[clinic].doctorShare += docAmt;
        monthSummary.byClinic[clinic].clinicShare += clnAmt;
        monthSummary.byClinic[clinic].count++;
        if (isDocPersonal) monthSummary.byClinic[clinic].doctorAccountTotal += amt;
        else monthSummary.byClinic[clinic].clinicSafeTotal += amt;
        monthSummary.byClinic[clinic].netDueToDoctor += netDelta;
      } else if (effectiveDate && effectiveDate.indexOf(prevMonthPrefix) === 0) {
        prevMonthSummary.totalPaid += amt;
        prevMonthSummary.doctorShare += docAmt;
        prevMonthSummary.clinicShare += clnAmt;
        prevMonthSummary.count++;
      }

      if (effectiveDate && effectiveDate >= past30FinStr && effectiveDate <= todayStr) {
        last30Summary.totalPaid += amt;
        last30Summary.doctorShare += docAmt;
        last30Summary.clinicShare += clnAmt;
        last30Summary.count++;
        if (!last30Summary.byClinic[clinic]) {
          last30Summary.byClinic[clinic] = { totalPaid: 0, doctorShare: 0, clinicShare: 0, count: 0 };
        }
        last30Summary.byClinic[clinic].totalPaid += amt;
        last30Summary.byClinic[clinic].doctorShare += docAmt;
        last30Summary.byClinic[clinic].clinicShare += clnAmt;
        last30Summary.byClinic[clinic].count++;
      }
    });
  }

  pendingPromises.sort(function(a, b) {
    if (a.isOverdue !== b.isOverdue) return a.isOverdue ? -1 : 1;
    return String(a.followUpDate || '').localeCompare(String(b.followUpDate || ''));
  });

  const balancesList = [];
  Object.keys(byRow).forEach(function(rk) {
    const rn = Number(rk);
    const b = byRow[rn];
    b.totalPaid = (b.openingPaid || 0) + (b.totalPaidSystem || 0);
    b.remaining = b.totalFee > 0 ? Math.max(0, b.totalFee - b.totalPaid) : 0;
    b.payments = b.payments.slice(-6).reverse();
    b.paymentReminder = v88_computePaymentReminder_(b.plan, b.totalPaid, b.pendingPromises);
    if (b.remaining > 0 && pMeta[rn]) {
      balancesList.push({
        row: rn,
        name: pMeta[rn].name,
        clinic: pMeta[rn].clinic,
        totalFee: b.totalFee,
        openingPaid: b.openingPaid,
        totalPaid: b.totalPaid,
        remaining: b.remaining,
        installmentAmount: b.plan.installmentAmount || 0,
        planMode: b.plan.planMode || 'none',
        isDueNextVisit: b.paymentReminder.isDueNextVisit
      });
    }
  });
  balancesList.sort(function(a, b) { return b.remaining - a.remaining; });

  return {
    todaySummary: todaySummary,
    monthSummary: monthSummary,
    prevMonthSummary: prevMonthSummary,
    last30Summary: last30Summary,
    clinicShares: clinicShares,
    byRow: byRow,
    balancesList: balancesList,
    pendingPromises: pendingPromises,
    pendingTotal: pendingTotal
  };
}

function v88_recordPayment_(payload) {
  const p = payload || {};
  const row = Number(p.row);
  const amount = Number(p.amount) || 0;
  const hasPlanPatch = (
    p.totalFee !== undefined ||
    p.openingPaid !== undefined ||
    p.installmentAmount !== undefined ||
    p.planMode !== undefined ||
    p.dueNextVisit !== undefined ||
    p.dueNextAmount !== undefined ||
    p.dueNextReason !== undefined
  );
  if (!row || row < 2) throw new Error('صف المريض غير صالح');
  if (amount <= 0 && !hasPlanPatch) throw new Error('أدخل المبلغ أو عدّل بيانات خطة الدفع');

  const ss = getSS_();
  const cfgSh = getOrCreateFinanceConfigSheet_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  if (hasPlanPatch) {
    v88_savePatientPlanInternal_(ss, row, p);
  }

  let createdPayId = '';
  if (amount > 0) {
    const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
    const vals = pSheet.getRange(row, 1, 1, 3).getValues()[0];
    const name = String(vals[0] || '').trim();
    const clinic = String(vals[2] || '').trim();

    let pct = 50;
    if (cfgSh.getLastRow() >= 2) {
      const cRows = cfgSh.getRange(2, 1, cfgSh.getLastRow() - 1, 3).getValues();
      for (let i = 0; i < cRows.length; i++) {
        if (String(cRows[i][0]).trim() === 'CLINIC_SHARE' && String(cRows[i][1]).trim() === clinic) {
          pct = Number(cRows[i][2]);
          break;
        }
      }
    }

    const labCost = Math.max(0, Number(p.labCost) || 0);
    const netAmount = Math.max(0, amount - labCost);
    const docAmt = Math.round(netAmount * pct / 100);
    const clnAmt = netAmount - docAmt;
    const method = String(p.method || 'كاش').trim();
    const payStatus = (String(p.status || '').trim() === 'وعد بالدفع') ? 'وعد بالدفع' : 'مدفوع';
    const defaultCollectedBy = (method === 'كاش' || method === 'فيزا') ? 'خزنة العيادة' : (payStatus === 'وعد بالدفع' ? 'حساب الدكتور الشخصي' : 'خزنة العيادة');
    const collectedBy = (String(p.collectedBy || '').trim() === 'حساب الدكتور الشخصي')
      ? 'حساب الدكتور الشخصي'
      : (String(p.collectedBy || '').trim() === 'خزنة العيادة' ? 'خزنة العيادة' : defaultCollectedBy);
    const baseNote = String(p.note || '').trim();
    const note = labCost > 0
      ? (baseNote ? (baseNote + ' (خصم معمل: ' + labCost + ' ج)') : ('خصم معمل: ' + labCost + ' ج'))
      : baseNote;
    const dateStr = String(p.date || '').trim() || todayStr;
    const followUpDate = (payStatus === 'وعد بالدفع')
      ? (String(p.followUpDate || '').trim() || addDaysToDateStr_(dateStr, 1))
      : '';
    const confirmedDate = (payStatus === 'مدفوع') ? dateStr : '';
    createdPayId = 'PAY_' + new Date().getTime();

    const finSh = getOrCreateFinanceSheet_(ss);
    v88_ensureFinanceColumns_(finSh);
    finSh.appendRow([
      createdPayId, dateStr, row, name, clinic, amount, method, pct, docAmt, clnAmt, note,
      payStatus, collectedBy, followUpDate, confirmedDate
    ]);

    // عند تسجيل دفعة مدفوعة فعلياً: تصفير عدّاد «كل زيارتين» وإطفاء السويتش اليدوي ما لم يطلب الدكتور خلاف ذلك
    if (payStatus === 'مدفوع') {
      const planPatch = { visitsSinceLastPay: 0 };
      if (p.dueNextVisit === undefined) {
        planPatch.dueNextVisit = false;
        planPatch.dueNextAmount = 0;
        planPatch.dueNextReason = '';
      }
      v88_savePatientPlanInternal_(ss, row, planPatch);
    }
  }

  SpreadsheetApp.flush();
  return { ok: true, id: createdPayId };
}

function confirmPendingPayment(payload) {
  const p = payload || {};
  const payId = String(p.id || '').trim();
  if (!payId) throw new Error('معرّف الدفعة غير صالح');

  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
  if (!sh || sh.getLastRow() < 2) throw new Error('سجل الحسابات فارغ');
  v88_ensureFinanceColumns_(sh);

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 15).getValues();
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  for (let i = 0; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() === payId) {
      const rNum = i + 2;
      const patientRow = Number(rows[i][2]) || 0;
      const amt = (p.amount !== undefined && Number(p.amount) > 0) ? Math.round(Number(p.amount)) : (Number(rows[i][5]) || 0);
      const method = String(p.method || rows[i][6] || 'إنستاباي').trim();
      const pct = Number(rows[i][7]) || 50;
      const docAmt = Math.round(amt * pct / 100);
      const clnAmt = amt - docAmt;
      const collectedBy = (String(p.collectedBy || '').trim() === 'خزنة العيادة')
        ? 'خزنة العيادة'
        : (String(p.collectedBy || '').trim() === 'حساب الدكتور الشخصي' ? 'حساب الدكتور الشخصي' : (method === 'كاش' || method === 'فيزا' ? 'خزنة العيادة' : 'حساب الدكتور الشخصي'));

      sh.getRange(rNum, 6, 1, 5).setValues([[amt, method, pct, docAmt, clnAmt]]);
      sh.getRange(rNum, 12, 1, 4).setValues([['مدفوع', collectedBy, rows[i][13] || '', todayStr]]);

      if (patientRow >= 2) {
        v88_savePatientPlanInternal_(ss, patientRow, { visitsSinceLastPay: 0 });
      }
      SpreadsheetApp.flush();
      return { ok: true, id: payId, amount: amt, collectedBy: collectedBy, confirmedDate: todayStr };
    }
  }
  throw new Error('لم يتم العثور على الوعد بالدفع');
}

function cancelPendingPayment(payId) {
  const id = String(payId || '').trim();
  if (!id) throw new Error('معرّف غير صالح');
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
  if (!sh || sh.getLastRow() < 2) return { ok: true };
  v88_ensureFinanceColumns_(sh);
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === id) {
      sh.getRange(i + 2, 12).setValue('ملغي');
      SpreadsheetApp.flush();
      return { ok: true };
    }
  }
  return { ok: false };
}

function v88_readPatientFinanceCardSafe_(ss, patientRow) {
  const plans = v88_readAllPatientPlans_(ss);
  const pl = plans[patientRow];
  if (!pl || !pl.totalFee || pl.totalFee <= 0) return null;

  let systemPaid = 0;
  const finSh = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
  if (finSh && finSh.getLastRow() >= 2) {
    const cols = Math.min(Math.max(finSh.getLastColumn(), 6), 12);
    const fRows = finSh.getRange(2, 1, finSh.getLastRow() - 1, cols).getValues();
    fRows.forEach(function(fr) {
      if (Number(fr[2]) !== Number(patientRow)) return;
      const st = (cols >= 12 && String(fr[11] || '').trim()) ? String(fr[11]).trim() : 'مدفوع';
      if (st !== 'مدفوع') return;
      systemPaid += Number(fr[5]) || 0;
    });
  }
  const totalPaid = (pl.openingPaid || 0) + systemPaid;
  const remaining = Math.max(0, pl.totalFee - totalPaid);
  const paidPct = Math.min(100, Math.round((totalPaid / pl.totalFee) * 100));
  return { totalFee: pl.totalFee, totalPaid: totalPaid, remaining: remaining, paidPct: paidPct };
}

function v88_completeChairsideVisit_(payload) {
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const row = Number(payload.row);
  if (!sheet || row < 2) throw new Error('صف المريض غير صالح');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const isEmergency = Boolean(payload.isEmergency);
  const stepDone = String(payload.stepDone || '').trim();
  const nextVisitType = String(payload.nextVisitType || '').trim();
  const nextStepNote = String(payload.nextStepNote || '').trim();
  const newStatus = String(payload.newStatus || '').trim();

  const rowVals = sheet.getRange(row, 1, 1, 16).getValues()[0];
  const lastVisitStr = toDateStr_(rowVals[5]);
  const prevDelay = Number(rowVals[14]) || 0;
  const prevCount = Number(rowVals[15]) || 0;

  if (!isEmergency) {
    if (lastVisitStr && lastVisitStr < todayStr) {
      const diffDays = daysBetween_(lastVisitStr, todayStr);
      if (diffDays >= APP_CONFIG.MIN_CYCLE_DAYS_FOR_ROLLOVER) {
        const cycleDelay = Math.max(0, diffDays - APP_CONFIG.CYCLE_DAYS);
        if (cycleDelay > 0) {
          sheet.getRange(row, 15).setValue(prevDelay + cycleDelay);
          sheet.getRange(row, 16).setValue(prevCount + 1);
        }
      }
    }
    sheet.getRange(row, 6).setValue(todayStr);
    sheet.getRange(row, 7).setValue('');
  } else {
    if (toDateStr_(rowVals[6]) === todayStr) {
      sheet.getRange(row, 7).setValue('');
    }
  }

  if (nextVisitType) sheet.getRange(row, 4).setValue(nextVisitType);
  if (newStatus) sheet.getRange(row, 8).setValue(newStatus);

  const noteParts = [];
  if (isEmergency) {
    noteParts.push('⚡ طوارئ ' + todayStr + (stepDone ? ': ' + stepDone : ''));
  } else if (stepDone) {
    noteParts.push(todayStr + ': ' + stepDone);
  }
  if (nextStepNote) noteParts.push('الجاية: ' + nextStepNote);

  if (noteParts.length) {
    const noteCell = sheet.getRange(row, 14);
    const oldNote = String(noteCell.getValue() || '').trim();
    const appended = noteParts.join(' — ');
    noteCell.setValue(oldNote ? oldNote + ' | ' + appended : appended);
  }
  SpreadsheetApp.flush();

  let loyaltyRes = null;
  if (!isEmergency && payload.bracketIntact !== undefined) {
    try {
      loyaltyRes = recordChairsideLoyalty_(ss, row, Boolean(payload.bracketIntact));
    } catch (e) {}
  }

  let labOrder = null;
  let labCostToDeduct = 0;
  const labArches = Number(payload.labArches) || 0;
  if (!isEmergency && (labArches === 1 || labArches === 2)) {
    try {
      labOrder = createRetainerLabOrder_(ss, row, labArches, todayStr);
      labCostToDeduct = labOrder ? (Number(labOrder.labCost) || 0) : 0;
    } catch (e) {}
  }

  // تسوية أي وعد دفع قديم اختار الدكتور إغلاقه الآن
  if (payload.settlePendingId) {
    try {
      confirmPendingPayment({
        id: payload.settlePendingId,
        method: payload.paymentMethod || 'كاش',
        collectedBy: payload.collectedBy || 'خزنة العيادة'
      });
    } catch (e) {}
  }

  // معالجة دفع الجلسة (دفع الآن | وعد بالدفع «هدفع لما أروّح» | تأجيل للزيارة الجاية | بدون)
  const payMode = String(payload.paymentMode || (Number(payload.paymentAmount) > 0 ? 'paid' : 'none')).trim();
  const payAmt = Number(payload.paymentAmount) || 0;
  const curPlans = v88_readAllPatientPlans_(ss);
  const curPlan = curPlans[row] || v88_defaultPatientPlan_(0);

  if (payMode === 'paid' && payAmt > 0) {
    try {
      v88_recordPayment_({
        row: row,
        amount: payAmt,
        labCost: labCostToDeduct,
        method: payload.paymentMethod || 'كاش',
        collectedBy: payload.collectedBy || 'خزنة العيادة',
        status: 'مدفوع',
        note: stepDone || 'دفعة جلسة',
        dueNextVisit: payload.dueNextVisit !== undefined ? Boolean(payload.dueNextVisit) : false,
        dueNextAmount: payload.dueNextVisit ? (Number(payload.dueNextAmount) || curPlan.installmentAmount || 0) : 0,
        dueNextReason: payload.dueNextVisit ? (String(payload.dueNextReason || '').trim() || 'قسط مستحق المرة الجاية') : ''
      });
    } catch (e) {}
  } else if (payMode === 'promise' && payAmt > 0) {
    try {
      v88_recordPayment_({
        row: row,
        amount: payAmt,
        labCost: labCostToDeduct,
        method: payload.paymentMethod || 'إنستاباي',
        collectedBy: payload.collectedBy || 'حساب الدكتور الشخصي',
        status: 'وعد بالدفع',
        followUpDate: payload.followUpDate || addDaysToDateStr_(todayStr, 1),
        note: 'وعد بالدفع (هدفع لما أروّح) — ' + (stepDone || 'جلسة ' + todayStr)
      });
    } catch (e) {}
  } else if (payMode === 'defer_next') {
    try {
      v88_savePatientPlanInternal_(ss, row, {
        dueNextVisit: true,
        dueNextAmount: Number(payload.dueNextAmount) || payAmt || curPlan.installmentAmount || 0,
        dueNextReason: String(payload.dueNextReason || '').trim() || ('تأجيل من زيارة ' + todayStr),
        visitsSinceLastPay: (curPlan.visitsSinceLastPay || 0) + 1
      });
    } catch (e) {}
  } else if (!isEmergency) {
    const patch = { visitsSinceLastPay: (curPlan.visitsSinceLastPay || 0) + 1 };
    if (payload.dueNextVisit !== undefined) {
      patch.dueNextVisit = Boolean(payload.dueNextVisit);
      if (patch.dueNextVisit) {
        patch.dueNextAmount = Number(payload.dueNextAmount) || curPlan.installmentAmount || 0;
        patch.dueNextReason = String(payload.dueNextReason || '').trim() || 'قسط مستحق المرة الجاية';
      } else {
        patch.dueNextAmount = 0;
        patch.dueNextReason = '';
      }
    }
    try { v88_savePatientPlanInternal_(ss, row, patch); } catch (e) {}
  }

  try { v10_clearEarlyOverride_(row); } catch (e) {}
  return { ok: true, isEmergency: isEmergency, loyalty: loyaltyRes, labOrder: labOrder, paymentMode: payMode };
}

// =========================================================================
// 5) إثراء getAppData لحظياً (رادار التكرار العابر للأيام + تذكيرات الأقساط + الوعود المعلّقة)
// =========================================================================
function v88_enrichAppData_(ss, appData, role, todayStr) {
  if (!appData) return appData;
  const isDoc = (role === 'doctor');

  // أ) إعادة بناء رادار الحجز المكرر ليكشف التكرار في نفس اليوم + عبر الأيام (خلال 21 يوم) مع أزرار إلغاء فورية
  try {
    const sched = appData.upcomingSchedule || [];
    const globalClusters = {};
    sched.forEach(function(day) {
      (day.confirmed || []).forEach(function(item) {
        if (!item.eventId) return; // الحجوزات الفعلية على الكالندر
        const key = item.patientRow
          ? ('r:' + item.patientRow)
          : (item.waPhone && item.waPhone.length >= 9 ? ('p:' + item.waPhone.slice(-9)) : ('n:' + normalizeName_(item.name)));
        if (!globalClusters[key]) globalClusters[key] = [];
        globalClusters[key].push({ day: day, item: item });
      });
    });

    const richDups = [];
    Object.keys(globalClusters).forEach(function(k) {
      const entries = globalClusters[k];
      if (entries.length < 2) return;
      entries.sort(function(a, b) {
        const msA = Number(a.item.startMs) || 0;
        const msB = Number(b.item.startMs) || 0;
        return msA - msB;
      });

      // تجميع أي حجوزات متقاربة خلال 21 يوم كتكرار فعلي (حماية حجز الشهر الجاي بعد 28 يوم)
      const cluster = [entries[0]];
      for (let i = 1; i < entries.length; i++) {
        const prev = cluster[cluster.length - 1];
        const cur = entries[i];
        const gap = Math.abs(daysBetween_(prev.day.dateStr, cur.day.dateStr));
        if (gap <= 21) {
          cluster.push(cur);
        }
      }
      if (cluster.length < 2) return;

      const uniqueDates = {};
      cluster.forEach(function(e) {
        e.item.isDuplicate = true;
        uniqueDates[e.day.dateStr] = true;
      });
      const isCrossDay = Object.keys(uniqueDates).length > 1;
      const first = cluster[0];
      richDups.push({
        name: first.item.name,
        clinic: first.day.clinic,
        dateStr: first.day.dateStr,
        dayLabel: isCrossDay ? 'أيام مختلفة خلال 21 يوم' : first.day.dayLabel,
        isCrossDay: isCrossDay,
        count: cluster.length,
        times: cluster.map(function(e) { return e.day.shortLabel + ' ' + e.item.time; }).join(' + '),
        slots: cluster.map(function(e) {
          return {
            eventId: e.item.eventId,
            startMs: e.item.startMs,
            dateStr: e.day.dateStr,
            dayLabel: e.day.shortLabel || e.day.dateStr,
            time: e.item.time,
            duration: e.item.duration,
            is30: e.item.is30,
            clinic: e.day.clinic,
            patientRow: e.item.patientRow || 0,
            name: e.item.name,
            source: e.item.source
          };
        })
      });
    });

    appData.duplicateBookings = richDups;
  } catch (e) {}

  // ب) تذكيرات الأقساط ووعود الدفع المعلّقة (محترمة لخصوصية دور إسراء vs الدكتور)
  try {
    const fullFin = v88_buildFinanceSummary_(ss, appData.clinics || [], todayStr);
    const byRow = fullFin.byRow || {};

    if (isDoc && appData.finance) {
      appData.finance.todaySummary = fullFin.todaySummary;
      appData.finance.monthSummary = fullFin.monthSummary;
      appData.finance.prevMonthSummary = fullFin.prevMonthSummary;
      appData.finance.last30Summary = fullFin.last30Summary;
      appData.finance.balancesList = fullFin.balancesList;
      appData.finance.pendingPromises = fullFin.pendingPromises;
      appData.finance.pendingTotal = fullFin.pendingTotal;
    }

    // تمرير قائمة الوعود المعلّقة (للدكتور كاملة مع تأكيد الاستلام؛ ولإسراء واتساب تذكير فقط بدون كشف نسب أو إيرادات)
    appData.pendingPromises = (fullFin.pendingPromises || []).map(function(pr) {
      return {
        id: pr.id,
        date: pr.date,
        followUpDate: pr.followUpDate,
        isOverdue: pr.isOverdue,
        patientRow: pr.patientRow,
        name: pr.name,
        clinic: pr.clinic,
        amount: pr.amount,
        method: pr.method,
        collectedBy: isDoc ? pr.collectedBy : '',
        note: pr.note,
        phone: pr.phone,
        waPhone: pr.waPhone,
        waTargetType: pr.waTargetType || 'patient',
        waReminderUrl: pr.waReminderUrl,
        canConfirm: isDoc
      };
    });

    const reminderByRow = {};
    const reminderByTail = {};
    const reminderByName = {};

    (appData.patients || []).forEach(function(p) {
      const rowFin = byRow[p.row];
      const rem = rowFin ? rowFin.paymentReminder : v88_computePaymentReminder_(null, 0, []);
      p.paymentReminder = rem;
      if (isDoc) {
        p.finance = rowFin || {
          totalFee: 0, openingPaid: 0, totalPaidSystem: 0, totalPaid: 0, remaining: 0,
          plan: v88_defaultPatientPlan_(0), payments: [], pendingPromises: [], paymentReminder: rem
        };
      }
      reminderByRow[p.row] = rem;
      if (p.waPhone && p.waPhone.length >= 9) reminderByTail[p.waPhone.slice(-9)] = rem;
      const nk = normalizeName_(p.name);
      if (nk) reminderByName[nk] = rem;
    });

    // دمج تذكير القسط تلقائياً في رسائل بنداري اليوم
    (appData.bendaryTasks || []).forEach(function(bt) {
      const tail = (bt.waPhone && bt.waPhone.length >= 9) ? bt.waPhone.slice(-9) : '';
      const rem = (tail && reminderByTail[tail]) || reminderByName[normalizeName_(bt.name)] || null;
      if (rem && (rem.isDueNextVisit || rem.hasPendingPromise)) {
        bt.paymentReminder = rem;
        if (rem.isDueNextVisit) {
          bt.message = v88_appendPaymentReminderLine_(bt.message, rem);
          if (bt.waPhone) bt.waUrl = 'https://wa.me/' + bt.waPhone + '?text=' + encodeURIComponent(bt.message);
        }
      }
    });

    // دمج تذكير القسط تلقائياً في رسائل تذكير العيادات القادمة (اللي لسه ما حجزش)
    (appData.upcomingSchedule || []).forEach(function(day) {
      (day.pending || []).forEach(function(pt) {
        const rem = reminderByRow[pt.row] || null;
        if (rem && (rem.isDueNextVisit || rem.hasPendingPromise)) {
          pt.paymentReminder = rem;
          if (rem.isDueNextVisit && pt.waReminderUrl && pt.waReminderUrl.indexOf('?text=') !== -1) {
            try {
              const parts = pt.waReminderUrl.split('?text=');
              const decoded = decodeURIComponent(parts[1]);
              const updated = v88_appendPaymentReminderLine_(decoded, rem);
              pt.waReminderUrl = parts[0] + '?text=' + encodeURIComponent(updated);
            } catch (e) {}
          }
        }
      });
    });
  } catch (e) {}

  return appData;
}
// =========================================================================
// V9.0: التحكم المباشر في Cal.com Date Overrides والـ Weekly Availability
// =========================================================================
function v90_normHHMM_(val) {
  if (val === null || val === undefined) return '';
  const s = String(val).trim();
  const isoM = s.match(/T(\d{1,2}):(\d{2})/);
  if (isoM) return ('0' + Number(isoM[1])).slice(-2) + ':' + ('0' + Number(isoM[2])).slice(-2);
  const plainM = s.match(/^(\d{1,2}):(\d{2})/);
  if (plainM) return ('0' + Number(plainM[1])).slice(-2) + ':' + ('0' + Number(plainM[2])).slice(-2);
  return '';
}

function v90_hhmmToMin_(hhmm) {
  const m = String(hhmm || '').match(/^(\d{2}):(\d{2})$/);
  if (!m) return -1;
  return Number(m[1]) * 60 + Number(m[2]);
}

function v90_resolveClinicSchedule_(ss, clinicName) {
  const target = String(clinicName || '').trim();
  if (!target) throw new Error('يرجى تحديد العيادة أولاً');
  if (!getCalApiKey_()) throw new Error('يرجى ربط مفتاح Cal.com API أولاً من مخطط الساعات.');

  const clinics = readClinicsQuickForCal_(ss);
  let bundle = fetchCalAvailabilityBundle_(clinics, false, false);
  if (!bundle || !bundle.connected || !bundle.byClinic || !bundle.byClinic[target]) {
    bundle = fetchCalAvailabilityBundle_(clinics, true, false);
  }
  if (!bundle || !bundle.connected) {
    throw new Error((bundle && bundle.error) ? bundle.error : 'تعذر الاتصال بـ Cal.com API');
  }
  const sched = bundle.byClinic && bundle.byClinic[target];
  if (!sched || !sched.id) {
    throw new Error('لم يتم العثور على جدول (Schedule) مربوط بعيادة ' + target + ' في Cal.com');
  }

  const sharedClinics = [];
  Object.keys(bundle.byClinic || {}).forEach(function(cn) {
    if (bundle.byClinic[cn] && String(bundle.byClinic[cn].id) === String(sched.id)) {
      sharedClinics.push(cn);
    }
  });

  return {
    scheduleId: String(sched.id),
    scheduleName: String(sched.name || ('#' + sched.id)),
    apiVersion: bundle.apiVersion || 'v2',
    sharedClinics: sharedClinics,
    clinics: clinics
  };
}

function v90_fetchCalScheduleRawV2_(scheduleId) {
  const apiKey = getCalApiKey_();
  if (!apiKey) throw new Error('مفتاح Cal.com API غير مربوط');
  const resp = UrlFetchApp.fetch('https://api.cal.com/v2/schedules/' + encodeURIComponent(String(scheduleId)), {
    method: 'get',
    muteHttpExceptions: true,
    headers: {
      Authorization: 'Bearer ' + apiKey,
      'cal-api-version': '2024-06-11'
    }
  });
  const code = resp.getResponseCode();
  const txt = resp.getContentText() || '{}';
  if (code !== 200) {
    let errMsg = 'HTTP ' + code;
    try {
      const ej = JSON.parse(txt);
      if (ej.error && ej.error.message) errMsg = ej.error.message;
      else if (ej.message) errMsg = ej.message;
    } catch (e) {}
    throw new Error('تعذر قراءة جدول Cal.com (' + errMsg + ')');
  }
  const json = JSON.parse(txt);
  return json.data || json;
}

function v90_patchCalScheduleV2_(scheduleId, patchBody) {
  const apiKey = getCalApiKey_();
  if (!apiKey) return { ok: false, error: 'مفتاح Cal.com API غير مربوط' };
  const resp = UrlFetchApp.fetch('https://api.cal.com/v2/schedules/' + encodeURIComponent(String(scheduleId)), {
    method: 'patch',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      Authorization: 'Bearer ' + apiKey,
      'cal-api-version': '2024-06-11'
    },
    payload: JSON.stringify(patchBody)
  });
  const code = resp.getResponseCode();
  const txt = resp.getContentText() || '{}';
  if (code >= 200 && code < 300) {
    let data = null;
    try { data = JSON.parse(txt).data || null; } catch (e) {}
    return { ok: true, code: code, data: data };
  }
  let errMsg = 'HTTP ' + code;
  try {
    const ej = JSON.parse(txt);
    if (ej.error && ej.error.message) errMsg = ej.error.message;
    else if (ej.message) errMsg = ej.message;
    else errMsg = txt.slice(0, 180);
  } catch (e) {}
  return { ok: false, code: code, error: errMsg };
}

function getCalClinicScheduleDetails(clinicName) {
  const ss = getSS_();
  const resolved = v90_resolveClinicSchedule_(ss, clinicName);
  const raw = v90_fetchCalScheduleRawV2_(resolved.scheduleId);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  const dayMeta = [
    { key: 'Saturday', idx: 6, ar: 'السبت' },
    { key: 'Sunday', idx: 0, ar: 'الأحد' },
    { key: 'Monday', idx: 1, ar: 'الاثنين' },
    { key: 'Tuesday', idx: 2, ar: 'الثلاثاء' },
    { key: 'Wednesday', idx: 3, ar: 'الأربعاء' },
    { key: 'Thursday', idx: 4, ar: 'الخميس' },
    { key: 'Friday', idx: 5, ar: 'الجمعة' }
  ];
  const dayByIdx = {};
  dayMeta.forEach(function(dm) {
    dayByIdx[dm.idx] = {
      dayKey: dm.key,
      dayAr: dm.ar,
      enabled: false,
      startTime: '15:00',
      endTime: '21:00',
      extraWindows: []
    };
  });

  const rawAv = Array.isArray(raw.availability) ? raw.availability : [];
  rawAv.forEach(function(av) {
    const st = v90_normHHMM_(av.startTime);
    const en = v90_normHHMM_(av.endTime);
    if (!st || !en || !Array.isArray(av.days)) return;
    av.days.forEach(function(dVal) {
      const di = parseCalDayIndex_(dVal);
      if (di < 0 || !dayByIdx[di]) return;
      if (!dayByIdx[di].enabled) {
        dayByIdx[di].enabled = true;
        dayByIdx[di].startTime = st;
        dayByIdx[di].endTime = en;
      } else {
        dayByIdx[di].extraWindows.push({ startTime: st, endTime: en });
      }
    });
  });

  const weeklyDays = dayMeta.map(function(dm) { return dayByIdx[dm.idx]; });

  const upcomingOverrides = [];
  const rawOv = Array.isArray(raw.overrides) ? raw.overrides : [];
  rawOv.forEach(function(ov) {
    const dStr = parseCalDateStr_(ov.date);
    if (!dStr || dStr < todayStr) return;
    const st = v90_normHHMM_(ov.startTime) || '00:00';
    const en = v90_normHHMM_(ov.endTime) || '00:00';
    const isUnavail = Boolean(ov.unavailable) || (st === '00:00' && en === '00:00') || (v90_hhmmToMin_(en) <= v90_hhmmToMin_(st));
    const dp = dStr.split('-');
    const dt = new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]), 12, 0, 0);
    upcomingOverrides.push({
      date: dStr,
      dayLabel: formatArabicDayDate_(dt),
      isUnavailable: isUnavail,
      startTime: st,
      endTime: en,
      labelAr: isUnavail
        ? '🚫 مغلق بالكامل (إجازة)'
        : (formatMinArServer_(v90_hhmmToMin_(st)) + ' ← ' + formatMinArServer_(v90_hhmmToMin_(en)))
    });
  });
  upcomingOverrides.sort(function(a, b) { return a.date.localeCompare(b.date); });

  return {
    ok: true,
    clinic: clinicName,
    scheduleId: resolved.scheduleId,
    scheduleName: raw.name || resolved.scheduleName,
    timeZone: raw.timeZone || APP_CONFIG.TZ,
    sharedClinics: resolved.sharedClinics,
    weeklyDays: weeklyDays,
    upcomingOverrides: upcomingOverrides
  };
}

function setCalDateOverride(payload) {
  const p = payload || {};
  const clinicName = String(p.clinic || '').trim();
  const dateStr = parseCalDateStr_(p.dateStr || p.date);
  const mode = String(p.mode || 'open').trim(); // 'open' | 'close' | 'reset'
  const startTime = v90_normHHMM_(p.startTime);
  const endTime = v90_normHHMM_(p.endTime);

  if (!clinicName || !dateStr) throw new Error('العيادة والتاريخ مطلوبان');
  if (mode === 'open') {
    if (!startTime || !endTime) throw new Error('حدد وقت البداية والنهاية بشكل صحيح');
    if (v90_hhmmToMin_(endTime) <= v90_hhmmToMin_(startTime)) {
      throw new Error('وقت النهاية يجب أن يكون بعد وقت البداية');
    }
  }

  const ss = getSS_();
  const resolved = v90_resolveClinicSchedule_(ss, clinicName);
  const raw = v90_fetchCalScheduleRawV2_(resolved.scheduleId);

  // الحفاظ على جميع الـ Overrides الأخرى كما هي تماماً واستبدال هذا التاريخ فقط
  const nextOverrides = [];
  const rawOv = Array.isArray(raw.overrides) ? raw.overrides : [];
  rawOv.forEach(function(ov) {
    const dStr = parseCalDateStr_(ov.date);
    if (!dStr || dStr === dateStr) return;
    const st = v90_normHHMM_(ov.startTime) || '00:00';
    const en = v90_normHHMM_(ov.endTime) || '00:00';
    nextOverrides.push({ date: dStr, startTime: st, endTime: en });
  });

  if (mode === 'open') {
    nextOverrides.push({ date: dateStr, startTime: startTime, endTime: endTime });
  } else if (mode === 'close') {
    nextOverrides.push({ date: dateStr, startTime: '00:00', endTime: '00:00' });
  }

  let patchRes = v90_patchCalScheduleV2_(resolved.scheduleId, { overrides: nextOverrides });
  if (!patchRes.ok && mode === 'close' && (patchRes.code === 400 || patchRes.code === 422)) {
    // محاولة بديلة لبعض إصدارات Cal.com لو رفضت 00:00-00:00 بدون حقل unavailable
    const altOverrides = nextOverrides.map(function(o) {
      return (o.date === dateStr) ? { date: dateStr, startTime: '00:00', endTime: '00:00', unavailable: true } : o;
    });
    const retryRes = v90_patchCalScheduleV2_(resolved.scheduleId, { overrides: altOverrides });
    if (retryRes.ok) patchRes = retryRes;
  }

  if (!patchRes.ok) {
    throw new Error('رفض Cal.com التعديل: ' + (patchRes.error || 'خطأ غير معروف'));
  }

  // مسح الكاش وإعادة تحميل ساعات Cal.com فوراً ليظهر التحديث لحظياً
  try { CacheService.getScriptCache().removeAll(['CAL_AVAIL_BUNDLE_V63', 'HEAVY_STATS_V86']); } catch (e) {}
  invalidateAppDataCache_();
  try { fetchCalAvailabilityBundle_(resolved.clinics, true, false); } catch (e) {}

  let msg = '';
  if (mode === 'open') {
    msg = '✅ تم تحديث ساعات ' + dateStr + ' في Cal.com (' + formatMinArServer_(v90_hhmmToMin_(startTime)) + ' ← ' + formatMinArServer_(v90_hhmmToMin_(endTime)) + ')!';
  } else if (mode === 'close') {
    msg = '🚫 تم قفل يوم ' + dateStr + ' بالكامل في Cal.com!';
  } else {
    msg = '↩️ تم حذف الاستثناء ليوم ' + dateStr + ' والرجوع للجدول الأسبوعي في Cal.com!';
  }

  return {
    ok: true,
    scheduleId: resolved.scheduleId,
    scheduleName: resolved.scheduleName,
    sharedClinics: resolved.sharedClinics,
    dateStr: dateStr,
    mode: mode,
    startTime: startTime,
    endTime: endTime,
    message: msg
  };
}

function saveCalWeeklyAvailability(payload) {
  const p = payload || {};
  const clinicName = String(p.clinic || '').trim();
  const days = Array.isArray(p.days) ? p.days : [];
  if (!clinicName) throw new Error('العيادة مطلوبة');

  const ss = getSS_();
  const resolved = v90_resolveClinicSchedule_(ss, clinicName);
  const validDays = {
    Sunday: true, Monday: true, Tuesday: true, Wednesday: true,
    Thursday: true, Friday: true, Saturday: true
  };

  const groups = {};
  const extraEntries = [];
  days.forEach(function(d) {
    if (!d || !d.enabled || !validDays[d.dayKey]) return;
    const st = v90_normHHMM_(d.startTime);
    const en = v90_normHHMM_(d.endTime);
    if (!st || !en || v90_hhmmToMin_(en) <= v90_hhmmToMin_(st)) {
      throw new Error('تأكد أن وقت النهاية بعد البداية ليوم ' + (d.dayAr || d.dayKey));
    }
    const gKey = st + '|' + en;
    if (!groups[gKey]) groups[gKey] = { days: [], startTime: st, endTime: en };
    groups[gKey].days.push(d.dayKey);

    if (Array.isArray(d.extraWindows)) {
      d.extraWindows.forEach(function(ew) {
        const est = v90_normHHMM_(ew && ew.startTime);
        const een = v90_normHHMM_(ew && ew.endTime);
        if (est && een && v90_hhmmToMin_(een) > v90_hhmmToMin_(est)) {
          extraEntries.push({ days: [d.dayKey], startTime: est, endTime: een });
        }
      });
    }
  });

  const nextAvailability = Object.keys(groups).map(function(k) { return groups[k]; }).concat(extraEntries);
  const patchRes = v90_patchCalScheduleV2_(resolved.scheduleId, { availability: nextAvailability });
  if (!patchRes.ok) {
    throw new Error('رفض Cal.com حفظ الجدول الأسبوعي: ' + (patchRes.error || 'خطأ غير معروف'));
  }

  try { CacheService.getScriptCache().removeAll(['CAL_AVAIL_BUNDLE_V63', 'HEAVY_STATS_V86']); } catch (e) {}
  invalidateAppDataCache_();
  try { fetchCalAvailabilityBundle_(resolved.clinics, true, false); } catch (e) {}

  return {
    ok: true,
    scheduleId: resolved.scheduleId,
    scheduleName: resolved.scheduleName,
    sharedClinics: resolved.sharedClinics,
    message: '✅ تم حفظ الجدول الأسبوعي لعيادة ' + clinicName.replace(' Dental Clinic', '') + ' مباشرة في Cal.com!'
  };
}
// =========================================================================
// V9.1: استقبال طلبات قائمة الانتظار من موقع الحجز مباشرة (بدون PIN وبحماية Spam)
// =========================================================================
function submitPublicWaitlist(payload) {
  const p = payload || {};
  if (String(p.website || '').trim()) {
    return { ok: true }; // Honeypot silent drop
  }
  const name = String(p.name || '').trim().slice(0, 80);
  const clinic = String(p.clinic || '').trim().slice(0, 80);
  const phoneRaw = String(p.phone || '').trim().slice(0, 30);
  const note = String(p.note || '').trim().slice(0, 140);
  const visitType = String(p.visitType || '🟢 متابعة (15 د)').indexOf('30') !== -1
    ? '🔴 نص ساعة (30 د)'
    : '🟢 متابعة (15 د)';

  if (name.length < 2 || !clinic) throw new Error('الاسم والعيادة مطلوبان');
  const normPhone = normalizePhoneForWa_(phoneRaw);
  if (normPhone.length < 10) throw new Error('يرجى إدخال رقم موبايل صحيح');

  // منع التكرار السريع لنفس الرقم خلال 30 دقيقة
  const tail = normPhone.slice(-9);
  const cache = CacheService.getScriptCache();
  const guardKey = 'PUB_WL_' + tail;
  if (cache.get(guardKey)) {
    throw new Error('تم تسجيل طلبك بالفعل مؤخراً — سنتواصل معك فور توفر ميعاد.');
  }

  const ss = getSS_();
  let matchedRow = '';
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (pSheet && pSheet.getLastRow() >= 2) {
    const pVals = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 2).getValues();
    for (let i = 0; i < pVals.length; i++) {
      const pNorm = normalizePhoneForWa_(pVals[i][1]);
      if (pNorm.length >= 9 && pNorm.slice(-9) === tail) {
        matchedRow = i + 2;
        break;
      }
    }
  }

  const sh = getOrCreateWaitlistSheet_(ss);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const id = 'WL_' + new Date().getTime();
  const displayPhone = formatDisplayPhone_(normPhone, phoneRaw);
  const reason = 'من موقع الحجز' + (note ? (' — ' + note) : '');

  sh.appendRow([id, todayStr, name, displayPhone ? "'" + displayPhone : '', clinic, visitType, reason, 'في الانتظار', matchedRow]);
  SpreadsheetApp.flush();
  invalidateAppDataCache_();
  try { cache.put(guardKey, '1', 1800); } catch (e) {}

  return { ok: true, id: id };
}
// =========================================================================
// V9.2: خاصية التجميد المؤقت للمريض (Snooze / مسافر) + عودة تلقائية قبلها بأسبوع
// =========================================================================
function isFrozenStatus_(status) {
  const s = String(status || '').trim();
  return s === 'مجمّد' || s === 'مجمد';
}

function v92_parseFreezeTag_(rawNotes) {
  const s = String(rawNotes || '');
  const m = s.match(/\[تجميد حتى:\s*(\d{4}-\d{2}-\d{2})(?:\s*-\s*([^\]]+))?\]/);
  if (!m) return { until: '', reason: '' };
  return {
    until: String(m[1] || '').trim(),
    reason: String(m[2] || '').trim()
  };
}

function v92_stripFreezeTag_(rawNotes) {
  return String(rawNotes || '')
    .replace(/\s*\|\s*\[تجميد حتى:[^\]]*\]/g, '')
    .replace(/\[تجميد حتى:[^\]]*\]\s*\|\s*/g, '')
    .replace(/\[تجميد حتى:[^\]]*\]/g, '')
    .trim();
}

function setPatientFreeze(payload) {
  const p = payload || {};
  const row = Number(p.row);
  const freeze = Boolean(p.freeze);
  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sheet || row < 2) throw new Error('صف المريض غير صالح');

  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const rowVals = sheet.getRange(row, 1, 1, 14).getValues()[0];
  const name = String(rowVals[0] || '').trim();
  const phone = String(rowVals[1] || '').replace(/^'/, '').trim();
  const clinic = String(rowVals[2] || '').trim();
  const oldBookedDate = toDateStr_(rowVals[6]);
  const baseNote = v92_stripFreezeTag_(String(rowVals[13] || '').trim());

  let calDeleted = 0;
  if (freeze) {
    const untilDate = toDateStr_(p.untilDate) || addDaysToDateStr_(todayStr, 30);
    if (untilDate <= todayStr) throw new Error('تاريخ انتهاء التجميد يجب أن يكون بعد اليوم');
    const reason = String(p.reason || '').replace(/[\[\]|]/g, ' ').trim().slice(0, 60);
    const tag = '[تجميد حتى: ' + untilDate + (reason ? (' - ' + reason) : '') + ']';

    sheet.getRange(row, 8).setValue('مجمّد');
    sheet.getRange(row, 14).setValue(baseNote ? (tag + ' | ' + baseNote) : tag);

    if (p.cancelBooked && oldBookedDate) {
      sheet.getRange(row, 7).setValue('');
      calDeleted = deletePatientEventsOnDate_(name, phone, oldBookedDate);
      if (clinic) recordFreedSlot_(clinic, oldBookedDate, name, '');
    }

    SpreadsheetApp.flush();
    return {
      ok: true,
      frozen: true,
      untilDate: untilDate,
      reason: reason,
      calDeleted: calDeleted,
      message: '❄️ تم تجميد ' + name + ' حتى ' + untilDate + ' (سيعود نشطاً تلقائياً قبلها بأسبوع)'
    };
  } else {
    sheet.getRange(row, 8).setValue('نشط');
    sheet.getRange(row, 14).setValue(baseNote);
    SpreadsheetApp.flush();
    return {
      ok: true,
      frozen: false,
      message: '▶️ تم فك التجميد عن ' + name + ' وعاد نشطاً في النظام!'
    };
  }
}
function stripUnifiedBookingLinkFromSecretaryMsg_(txt) {
  let s = String(txt || '');
  if (!s) return '';
  // إزالة سطر رابط الحجز الموحّد للعيادة مع الرابط اللي بعده من اللستة فقط
  s = s.replace(/\n*\s*🔗?\s*رابط الحجز(?:\s+الموحّ?د)?[^\n]*\n*\s*https?:\/\/[^\s]+/gi, '');
  s = s.replace(/\n*\s*🔗?\s*رابط الحجز(?:\s+الموحّ?د)?[^\n]*/gi, '');
  s = s.replace(/\n*\s*https?:\/\/(?:drmahmoudazmy\.github\.io\/site\.html|sites\.google\.com\/view\/drmahmoudazmy)[^\s]*/gi, '');
  // تنظيف جملة التنبيه في آخر اللستة عشان ما تشيرش لرابط محذوف
  s = s.replace(/⚠️\s*كل المرضى هيحجزوا من نفس الرابط ده[،,]?\s*بس\s*/gi, '⚠️ ');
  s = s.replace(/«تركيب تقويم»/g, '«تركيب/فك تقويم»');
  s = s.replace(/\s*\(والرسائل الجاهزة للمرضى تحت[^)]*\)/g, '');
  return s.replace(/\n{3,}/g, '\n\n').trim();
}

function v93_findNextClinicDateLabel_(clinicName, todayStr, clinicScheduleDaysMap) {
  if (!clinicName || !clinicScheduleDaysMap) return '';
  let dates = clinicScheduleDaysMap[clinicName];
  if (!dates || !dates.length) {
    const targetLow = String(clinicName).toLowerCase();
    const keys = Object.keys(clinicScheduleDaysMap);
    for (let i = 0; i < keys.length; i++) {
      if (keys[i].toLowerCase() === targetLow) {
        dates = clinicScheduleDaysMap[keys[i]];
        break;
      }
    }
  }
  if (!dates || !dates.length) return '';
  let chosen = '';
  for (let i = 0; i < dates.length; i++) {
    if (dates[i] > todayStr) {
      chosen = dates[i];
      break;
    }
  }
  if (!chosen) {
    for (let i = 0; i < dates.length; i++) {
      if (dates[i] >= todayStr) {
        chosen = dates[i];
        break;
      }
    }
  }
  if (!chosen) return '';
  const p = chosen.split('-');
  if (p.length !== 3) return '';
  const dt = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0);
  return 'يوم ' + formatArabicDayDate_(dt);
}

function v93_replaceNearestSlotWithDate_(txt, nextDayPhrase) {
  let s = String(txt || '');
  if (!s || !nextDayPhrase) return s;
  s = s.replace(/في\s+أقرب\s+ميعاد\s+متاح/g, nextDayPhrase);
  s = s.replace(/أقرب\s+ميعاد\s+متاح/g, nextDayPhrase);
  return s;
}

function v93_ensureBookingUrlInPatientMsg_(txt, bookingUrl) {
  const s = String(txt || '').trim();
  const url = String(bookingUrl || '').trim();
  if (!s || !url) return s;
  if (/https?:\/\/[^\s]+/i.test(s)) return s;
  if (s.indexOf('صفحة العيادة:') !== -1) {
    return s.replace(/صفحة العيادة:\s*/, 'صفحة العيادة: ' + url + ' ');
  }
  return s + '\n' + url;
}
// =========================================================================
// V9.3: الحارس الذكي للحجوزات (طبقة برمجية حتمية 100% + طبقة ذكاء Gemini)
// =========================================================================
const V93_GUARDIAN_REPORT_PROP = 'BOOKING_GUARDIAN_REPORT_V93';
const V93_GUARDIAN_DISMISSED_PROP = 'BOOKING_GUARDIAN_DISMISSED_V93';
const V93_GUARDIAN_EMAILED_PROP = 'BOOKING_GUARDIAN_EMAILED_V93';
const V93_GUARDIAN_TRIG_CACHE = 'GUARDIAN_TRIG_V93';

function v93_isGuardianTriggerActive_() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get(V93_GUARDIAN_TRIG_CACHE);
    if (cached !== null) return cached === '1';
    const active = ScriptApp.getProjectTriggers().some(function(tr) {
      return tr.getHandlerFunction() === 'runBookingGuardianCron';
    });
    cache.put(V93_GUARDIAN_TRIG_CACHE, active ? '1' : '0', 21600);
    return active;
  } catch (e) {
    return false;
  }
}

function setupBookingGuardianTrigger() {
  const existing = ScriptApp.getProjectTriggers().filter(function(tr) {
    return tr.getHandlerFunction() === 'runBookingGuardianCron';
  });
  if (existing.length > 0) {
    try { CacheService.getScriptCache().put(V93_GUARDIAN_TRIG_CACHE, '1', 21600); } catch (e) {}
    return { ok: true, active: true, alreadyActive: true, message: '🛡️ الحارس الذكي مفعّل بالفعل (يعمل كل ساعة في الخلفية).' };
  }
  ScriptApp.newTrigger('runBookingGuardianCron')
    .timeBased()
    .everyHours(1)
    .create();
  try { CacheService.getScriptCache().put(V93_GUARDIAN_TRIG_CACHE, '1', 21600); } catch (e) {}
  return { ok: true, active: true, alreadyActive: false, message: '✅ تم تفعيل الحارس الذكي (يراجع الحجوزات تلقائياً كل ساعة + تنبيه فوري لأي تعارض)!' };
}

function disableBookingGuardianTrigger() {
  const existing = ScriptApp.getProjectTriggers().filter(function(tr) {
    return tr.getHandlerFunction() === 'runBookingGuardianCron';
  });
  existing.forEach(function(tr) {
    try { ScriptApp.deleteTrigger(tr); } catch (e) {}
  });
  try { CacheService.getScriptCache().put(V93_GUARDIAN_TRIG_CACHE, '0', 21600); } catch (e) {}
  return { ok: true, active: false, message: '⏸️ تم إيقاف تشغيل الحارس الذكي التلقائي.' };
}

function v93_getDismissedMap_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(V93_GUARDIAN_DISMISSED_PROP);
    if (!raw) return {};
    const parsed = JSON.parse(raw) || {};
    const nowMs = Date.now();
    const clean = {};
    Object.keys(parsed).forEach(function(k) {
      if (Number(parsed[k]) > nowMs - 14 * 86400000) clean[k] = parsed[k];
    });
    return clean;
  } catch (e) {
    return {};
  }
}

function dismissGuardianAlert(alertId) {
  const id = String(alertId || '').trim();
  if (!id) throw new Error('معرّف التنبيه غير صالح');
  const props = PropertiesService.getScriptProperties();
  const dis = v93_getDismissedMap_();
  if (id === '__CLEAR_AUTOFIX__') {
    const raw = props.getProperty(V93_GUARDIAN_REPORT_PROP);
    if (raw) {
      try {
        const rep = JSON.parse(raw);
        rep.autoFixed = [];
        props.setProperty(V93_GUARDIAN_REPORT_PROP, JSON.stringify(rep));
      } catch (e) {}
    }
    invalidateAppDataCache_();
    return { ok: true };
  }
  dis[id] = Date.now();
  try { props.setProperty(V93_GUARDIAN_DISMISSED_PROP, JSON.stringify(dis)); } catch (e) {}

  // إزالة التنبيه فوراً من التقرير المحفوظ
  const raw = props.getProperty(V93_GUARDIAN_REPORT_PROP);
  if (raw) {
    try {
      const rep = JSON.parse(raw);
      if (Array.isArray(rep.alerts)) {
        rep.alerts = rep.alerts.filter(function(a) { return a.id !== id; });
      }
      props.setProperty(V93_GUARDIAN_REPORT_PROP, JSON.stringify(rep));
    } catch (e) {}
  }
  invalidateAppDataCache_();
  return { ok: true };
}

function v93_getBookingGuardianPayload_() {
  const triggerActive = v93_isGuardianTriggerActive_();
  const hasGeminiKey = Boolean(getGeminiApiKey_());
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const dis = v93_getDismissedMap_();
  let report = null;
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(V93_GUARDIAN_REPORT_PROP);
    if (raw) report = JSON.parse(raw);
  } catch (e) {}

  if (!report) {
    return {
      triggerActive: triggerActive,
      hasGeminiKey: hasGeminiKey,
      lastRunDisplay: '',
      usedGemini: false,
      summary: '',
      alerts: [],
      autoFixed: []
    };
  }

  const alerts = (Array.isArray(report.alerts) ? report.alerts : []).filter(function(a) {
    if (!a || !a.id) return false;
    if (dis[a.id]) return false;
    if (a.dateStr && a.dateStr < todayStr) return false;
    return true;
  });

  return {
    triggerActive: triggerActive,
    hasGeminiKey: hasGeminiKey,
    lastRunDisplay: report.lastRunDisplay || '',
    usedGemini: Boolean(report.usedGemini),
    summary: report.summary || '',
    alerts: alerts,
    autoFixed: Array.isArray(report.autoFixed) ? report.autoFixed.slice(0, 8) : []
  };
}

function v93_extractPatientNoteFromCalDesc_(desc) {
  const s = String(desc || '');
  if (!s) return '';
  // Cal.com typically puts notes under "Additional Notes:" or "Notes:" or "ملاحظات:"
  const patterns = [
    /(?:Additional Notes|Additional notes|ملاحظات إضافية|ملاحظات المريض|Notes)\s*:\s*\n?([^\n]{3,220})/i
  ];
  for (let i = 0; i < patterns.length; i++) {
    const m = s.match(patterns[i]);
    if (m && m[1]) {
      const cleaned = String(m[1]).trim();
      if (cleaned && !/^(none|no|لا يوجد|-|\.|n\/a)$/i.test(cleaned)) {
        return cleaned;
      }
    }
  }
  return '';
}

function v93_dtToCairoMin_(dt) {
  const hm = Utilities.formatDate(dt, APP_CONFIG.TZ, 'HH:mm').split(':');
  return (Number(hm[0]) || 0) * 60 + (Number(hm[1]) || 0);
}

function v93_minToHHMM_(mins) {
  const norm = ((Math.round(Number(mins) || 0) % 1440) + 1440) % 1440;
  return ('0' + Math.floor(norm / 60)).slice(-2) + ':' + ('0' + (norm % 60)).slice(-2);
}

function v93_calcRemainingBookableSlots_(openWindows, busyIntervals, minCutoffMin) {
  const wins = Array.isArray(openWindows) ? openWindows : [];
  if (!wins.length) {
    return { freeSlots: [], freeMin: 0, totalOpenMin: 0, minStart: 15 * 60, maxEnd: 21 * 60 };
  }
  const cutoff = Number(minCutoffMin) || 0;
  let minStart = wins[0].startMin;
  let maxEnd = wins[0].endMin;
  let totalOpenMin = 0;
  const freeSlots = [];
  const seenSlot = {};

  wins.forEach(function(w) {
    const ws = Number(w.startMin);
    const we = Number(w.endMin);
    if (isNaN(ws) || isNaN(we) || we <= ws) return;
    if (ws < minStart) minStart = ws;
    if (we > maxEnd) maxEnd = we;
    totalOpenMin += (we - ws);

    for (let m = ws; m + 15 <= we; m += 15) {
      if (seenSlot[m]) continue;
      seenSlot[m] = true;
      if (cutoff > 0 && m <= cutoff) continue;
      const mEnd = m + 15;
      let busy = false;
      for (let i = 0; i < busyIntervals.length; i++) {
        const bi = busyIntervals[i];
        if (m < bi.endMin && mEnd > bi.startMin) {
          busy = true;
          break;
        }
      }
      if (!busy) freeSlots.push(m);
    }
  });

  freeSlots.sort(function(a, b) { return a - b; });
  return {
    freeSlots: freeSlots,
    freeMin: freeSlots.length * 15,
    totalOpenMin: totalOpenMin,
    minStart: minStart,
    maxEnd: maxEnd
  };
}

function v93_findNearestFreeSlot_(busyIntervals, workStartMin, workEndMin, neededDur, preferredMin, excludeIdx) {
  const dur = Number(neededDur) >= 25 ? 30 : 15;
  const startBound = Math.max(8 * 60, Number(workStartMin) || 15 * 60);
  const endBound = Math.min(23 * 60 + 45, Number(workEndMin) || 21 * 60);
  const candidates = [];

  for (let m = startBound; m + dur <= endBound; m += 15) {
    const mEnd = m + dur;
    let clash = false;
    for (let i = 0; i < busyIntervals.length; i++) {
      if (i === excludeIdx) continue;
      const bi = busyIntervals[i];
      if (m < bi.endMin && mEnd > bi.startMin) {
        clash = true;
        break;
      }
    }
    if (!clash) {
      candidates.push({
        startMin: m,
        dist: Math.abs(m - (Number(preferredMin) || startBound))
      });
    }
  }
  if (!candidates.length) return null;
  candidates.sort(function(a, b) {
    if (a.dist !== b.dist) return a.dist - b.dist;
    return a.startMin - b.startMin;
  });
  const best = candidates[0].startMin;
  const hh = ('0' + Math.floor(best / 60)).slice(-2);
  const mm = ('0' + (best % 60)).slice(-2);
  return {
    startMin: best,
    time24: hh + ':' + mm,
    timeAr: formatMinArServer_(best)
  };
}

function v93_buildGuardianWaUrl_(clinicName, secWaMap, patientWa, msgText) {
  const msg = String(msgText || '').trim();
  if (!msg) return '';
  const isBendary = (String(clinicName || '').toLowerCase().indexOf('bendary') !== -1 || String(clinicName || '').indexOf('بنداري') !== -1);
  if (isBendary) {
    return patientWa ? ('https://wa.me/' + patientWa + '?text=' + encodeURIComponent(msg)) : ('https://wa.me/?text=' + encodeURIComponent(msg));
  }
  const secWa = secWaMap[clinicName] || '';
  return secWa ? ('https://wa.me/' + secWa + '?text=' + encodeURIComponent(msg)) : ('https://wa.me/?text=' + encodeURIComponent(msg));
}

function runBookingGuardianCron() {
  return runBookingGuardianNow({ autoFixSafe: true, sendEmail: true, runSyncFirst: true });
}

function runBookingGuardianNow(opts) {
  const options = opts || {};
  const autoFixSafe = (options.autoFixSafe !== false);
  const sendEmail = Boolean(options.sendEmail);
  const runSyncFirst = (options.runSyncFirst !== false);

  // 0) تنظيف المواعيد المكررة ومزامنة Cal.com أولاً (خارج القفل الداخلي لتجنب التداخل)
  if (runSyncFirst) {
    try { v88_runCalSyncNow_(); } catch (e) {}
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    throw new Error('الحارس الذكي يعمل الآن بالفعل، انتظر ثوانٍ وحاول مرة أخرى.');
  }

  try {
    const ss = getSS_();
    const cal = getClinicsCalendar_();
    if (!cal) throw new Error('لم يتم العثور على تقويم العيادات');

    const now = new Date();
    const todayStr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy-MM-dd');
    const lastRunDisplay = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy/MM/dd HH:mm');
    const scanEndStr = addDaysToDateStr_(todayStr, 14);
    const dis = v93_getDismissedMap_();

    // 1) قراءة العيادات (أرقام السكرتارية + ساعات Cal.com إن وجدت)
    const clinics = readClinicsQuickForCal_(ss);
    const secWaMap = {};
    const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
    if (clinicsSheet && clinicsSheet.getLastRow() >= 2) {
      const cRows = clinicsSheet.getRange(2, 1, clinicsSheet.getLastRow() - 1, 9).getValues();
      cRows.forEach(function(r) {
        const cn = String(r[0] || '').trim();
        const sp = String(r[3] || '').replace(/^'/, '').trim();
        if (cn && sp && sp !== '—') secWaMap[cn] = normalizePhoneForWa_(sp);
      });
    }
    let calBundle = null;
    try { calBundle = fetchCalAvailabilityBundle_(clinics, false, false); } catch (e) {}

    // 2) قراءة سجل المرضى لفهرسة المطابقة السريعة
    const patientsSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
    const patByTail = {};
    const patByNormName = {};
    const activePatientsByClinic = {};
    if (patientsSheet && patientsSheet.getLastRow() >= 2) {
      const pRows = patientsSheet.getRange(2, 1, patientsSheet.getLastRow() - 1, 14).getValues();
      pRows.forEach(function(r, idx) {
        const name = String(r[0] || '').trim();
        if (!name) return;
        const phone = String(r[1] || '').replace(/^'/, '').trim();
        const waPhone = normalizePhoneForWa_(phone);
        const clinic = String(r[2] || '').trim();
        const visitType = String(r[3] || '').trim();
        const status = String(r[7] || '').trim();
        const pInfo = {
          row: idx + 2,
          name: name,
          phone: phone,
          waPhone: waPhone,
          clinic: clinic,
          is30: visitType.indexOf('30') !== -1,
          lastVisit: toDateStr_(r[5]),
          status: status,
          notes: String(r[13] || '').trim()
        };
        if (waPhone.length >= 9) {
          const tail = waPhone.slice(-9);
          if (!patByTail[tail]) patByTail[tail] = pInfo;
        }
        const nn = normalizeName_(name);
        if (nn) {
          patByNormName[nn + '|' + clinic] = pInfo;
          if (!patByNormName[nn]) patByNormName[nn] = pInfo;
        }
        if (status === 'نشط' || isRetainerStatus_(status)) {
          if (!activePatientsByClinic[clinic]) activePatientsByClinic[clinic] = [];
          activePatientsByClinic[clinic].push({ row: pInfo.row, name: pInfo.name, phone: pInfo.phone });
        }
      });
    }

    // V10.4: تحميل قواعد السداد والوعود المعلّقة لكشف أي تجاوز عبر الرابط العام
    const v104RulesMap = v10_readAllBookingRules_();
    const v104PendingPromiseByRow = {};
    try {
      const finShG = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
      if (finShG && finShG.getLastRow() >= 2) {
        const fCols = Math.min(Math.max(finShG.getLastColumn(), 12), 15);
        finShG.getRange(2, 1, finShG.getLastRow() - 1, fCols).getValues().forEach(function(fr) {
          const st = (fCols >= 12 && String(fr[11] || '').trim()) ? String(fr[11]).trim() : 'مدفوع';
          if (st !== 'وعد بالدفع') return;
          const rn = Number(fr[2]) || 0;
          if (!rn) return;
          v104PendingPromiseByRow[rn] = (v104PendingPromiseByRow[rn] || 0) + (Number(fr[5]) || 0);
        });
      }
    } catch (e) {}

    // 3) فحص أحداث الـ 14 يوم الجايين على Clinics System (طبقة برمجية حتمية 100%)
    const rangeStart = v88_cairoDayBounds_(todayStr).start;
    const rangeEnd = v88_cairoDayBounds_(scanEndStr).end;
    const allEvents = cal.getEvents(rangeStart, rangeEnd);

    const byDay = {};
    allEvents.forEach(function(ev) {
      const st = ev.getStartTime();
      const dStr = Utilities.formatDate(st, APP_CONFIG.TZ, 'yyyy-MM-dd');
      if (!byDay[dStr]) byDay[dStr] = { headers: [], blocks: [], pts: [] };
      const title = ev.getTitle() || '';
      if (title.indexOf('عيادة ') === 0) {
        byDay[dStr].headers.push(ev);
      } else if (title.indexOf('مغلق -') === 0) {
        byDay[dStr].blocks.push(ev);
      } else {
        byDay[dStr].pts.push(ev);
      }
    });

    const alerts = [];
    const autoFixed = [];
    const notesForGemini = [];

    Object.keys(byDay).sort().forEach(function(dStr) {
      const dayBucket = byDay[dStr];
      if (!dayBucket.pts.length) return;

      let dayClinic = '';
      let workStartMin = 15 * 60;
      let workEndMin = 21 * 60;
      if (dayBucket.headers.length) {
        const hEv = dayBucket.headers[0];
        dayClinic = detectClinic_(hEv.getTitle() || '', hEv.getDescription() || '', hEv.getLocation() || '');
        const hrs = parseClinicHours_(hEv.getTitle() || '', hEv.getDescription() || '');
        workStartMin = hrs.startMin;
        workEndMin = hrs.endMin;
      }

      // دمج ساعات Cal.com الحية لو متاحة (مع حفظ الفترات المفتوحة لحساب المتبقي بدقة)
      let openWindows = [{ startMin: workStartMin, endMin: workEndMin }];
      let hoursSourceLabel = 'الكالندر';
      let isCalClosedDay = false;
      if (calBundle && calBundle.connected && dayClinic && dayClinic !== 'غير محدد') {
        const calHrs = resolveCalHoursForDate_(calBundle, dayClinic, dStr);
        if (calHrs) {
          if (calHrs.source === 'cal_unavailable' || !calHrs.windows || !calHrs.windows.length) {
            isCalClosedDay = true;
            openWindows = [];
          } else {
            openWindows = calHrs.windows;
            workStartMin = calHrs.startMin;
            workEndMin = calHrs.endMin;
            hoursSourceLabel = 'Cal.com';
          }
        }
      }

      const dp = dStr.split('-');
      const dayLabel = formatArabicDayDate_(new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]), 12, 0, 0));

      const parsedPts = [];
      const busyIntervals = [];

      dayBucket.blocks.forEach(function(bEv) {
        const bs = bEv.getStartTime();
        const be = bEv.getEndTime();
        busyIntervals.push({
          startMin: v93_dtToCairoMin_(bs),
          endMin: v93_dtToCairoMin_(be)
        });
      });

      dayBucket.pts.sort(function(a, b) { return a.getStartTime().getTime() - b.getStartTime().getTime(); });

      dayBucket.pts.forEach(function(ev) {
        const title = ev.getTitle() || '';
        const desc = ev.getDescription() || '';
        const loc = ev.getLocation() || '';
        const st = ev.getStartTime();
        const en = ev.getEndTime();
        const sMin = v93_dtToCairoMin_(st);
        const eMin = Math.max(sMin + 15, v93_dtToCairoMin_(en));
        const durMin = Math.round((en.getTime() - st.getTime()) / 60000) || 15;
        const evClinic = detectClinic_(title, desc, loc);
        const clinicFinal = (evClinic !== 'غير محدد') ? evClinic : (dayClinic || 'غير محدد');
        const guestName = extractGuestName_(title, desc);
        const phoneMatch = desc.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
        const evPhone = phoneMatch ? phoneMatch[1].trim() : '';
        const evWa = normalizePhoneForWa_(evPhone);

        let pat = null;
        if (evWa.length >= 9 && patByTail[evWa.slice(-9)]) {
          pat = patByTail[evWa.slice(-9)];
        } else {
          const nn = normalizeName_(guestName);
          if (nn) pat = patByNormName[nn + '|' + clinicFinal] || patByNormName[nn] || null;
        }

        const item = {
          ev: ev,
          eventId: ev.getId(),
          startMs: st.getTime(),
          endMs: en.getTime(),
          startMin: sMin,
          endMin: eMin,
          durMin: durMin,
          timeAr: formatTimeAr_(st),
          endTimeAr: formatTimeAr_(en),
          clinic: clinicFinal,
          name: pat ? pat.name : guestName,
          phone: pat ? pat.phone : evPhone,
          waPhone: pat ? pat.waPhone : evWa,
          patientRow: pat ? pat.row : 0,
          sheetIs30: pat ? pat.is30 : null,
          lastVisit: pat ? pat.lastVisit : '',
          patStatus: pat ? pat.status : '',
          isCal: Boolean(v88_extractCalBookingUid_(desc)),
          patientNote: v93_extractPatientNoteFromCalDesc_(desc),
          busyIdx: busyIntervals.length
        };
        busyIntervals.push({ startMin: sMin, endMin: eMin });
        parsedPts.push(item);
      });

      // (أ) كشف تداخل الوقت (Time Overlaps)
      const overlappedIndices = {};
      for (let i = 0; i < parsedPts.length; i++) {
        for (let j = i + 1; j < parsedPts.length; j++) {
          const a = parsedPts[i];
          const b = parsedPts[j];
          if (a.startMs < b.endMs && b.startMs < a.endMs) {
            overlappedIndices[i] = true;
            overlappedIndices[j] = true;
            // نختار الأحدث/الأقصر لنقله لأقرب خانة فاضية
            const toMove = (b.durMin <= a.durMin) ? b : a;
            const stay = (toMove === b) ? a : b;
            const freeSlot = v93_findNearestFreeSlot_(busyIntervals, workStartMin, workEndMin, toMove.durMin, toMove.startMin, toMove.busyIdx);
            const alertId = 'OV|' + dStr + '|' + a.startMin + '|' + b.startMin + '|' + normalizeName_(a.name) + '|' + normalizeName_(b.name);
            if (dis[alertId]) continue;

            const isBendary = (toMove.clinic.toLowerCase().indexOf('bendary') !== -1 || toMove.clinic.indexOf('بنداري') !== -1);
            const defaultWaMsg = isBendary
              ? ('أهلاً يا ' + toMove.name + ' 👋 بخصوص ميعاد التقويم يوم ' + dayLabel + ' في ' + toMove.clinic + (freeSlot ? ('، ممكن نخلّي ميعادك الساعة ' + freeSlot.timeAr + ' بدل ' + toMove.timeAr + '؟') : '، محتاجين ننسّق تعديل بسيط في الساعة عشان ميعادك يكون مريح بدون انتظار.'))
              : ('مساء الخير 👋 في تداخل بسيط يوم ' + dayLabel + ' في ' + toMove.clinic + ' بين ' + stay.name + ' (' + stay.timeAr + ') و ' + toMove.name + ' (' + toMove.timeAr + ').' + (freeSlot ? (' يا ريت تبلغوا ' + toMove.name + (toMove.phone ? (' (' + toMove.phone + ')') : '') + ' إن ميعاده اتنقل للساعة ' + freeSlot.timeAr + '.') : ' يا ريت ننسق نقل ميعاد ' + toMove.name + '.'));

            alerts.push({
              id: alertId,
              type: 'overlap',
              severity: 'critical',
              dateStr: dStr,
              dayLabel: dayLabel,
              clinic: toMove.clinic,
              title: '🚨 تداخل وقت: ' + stay.name + ' ↔ ' + toMove.name,
              detail: stay.name + ' (' + stay.timeAr + '–' + stay.endTimeAr + ') متداخل مع ' + toMove.name + ' (' + toMove.timeAr + '–' + toMove.endTimeAr + ')',
              aiDiagnosis: freeSlot
                ? ('أقرب خانة فاضية مؤكدة لـ ' + toMove.name + ' في نفس اليوم: الساعة ' + freeSlot.timeAr)
                : 'اليوم ممتلئ — يُنصح بتوسيع ساعات Cal.com أو نقل الميعاد ليوم العيادة القادم.',
              actionType: (freeSlot && toMove.patientRow) ? 'move_slot' : 'none',
              actionLabel: freeSlot ? ('⚡ انقل ' + toMove.name + ' إلى ' + freeSlot.timeAr) : '',
              actionPayload: (freeSlot && toMove.patientRow) ? {
                row: toMove.patientRow,
                date: dStr,
                startTime: freeSlot.time24,
                durationMin: toMove.durMin >= 25 ? 30 : 15,
                isReschedule: true,
                sourceEventId: toMove.eventId,
                sourceStartMs: toMove.startMs
              } : null,
              waTargetType: isBendary ? 'patient' : 'secretary',
              waMsg: defaultWaMsg,
              waUrl: v93_buildGuardianWaUrl_(toMove.clinic, secWaMap, toMove.waPhone, defaultWaMsg),
              _ctx: { stayName: stay.name, stayTime: stay.timeAr, moveName: toMove.name, moveTime: toMove.timeAr, freeSlotAr: freeSlot ? freeSlot.timeAr : '', isBendary: isBendary, phone: toMove.phone }
            });
          }
        }
      }

      // (ب) كشف أخطاء المدة (مريض 30 د حاجز 15 د — تدخل تلقائي لو الربع ساعة اللي بعدها فاضية!)
      parsedPts.forEach(function(pt, idx) {
        if (overlappedIndices[idx] || pt.sheetIs30 === null) return;
        const bookedIs30 = pt.durMin >= 25;

        if (pt.sheetIs30 && !bookedIs30) {
          // فحص هل الربع ساعة اللي بعدها فاضية فعلاً وداخل ساعات العيادة؟
          const extStart = pt.endMin;
          const extEnd = pt.startMin + 30;
          let blocked = (extEnd > workEndMin + 15);
          if (!blocked) {
            for (let k = 0; k < busyIntervals.length; k++) {
              if (k === pt.busyIdx) continue;
              if (extStart < busyIntervals[k].endMin && extEnd > busyIntervals[k].startMin) {
                blocked = true;
                break;
              }
            }
          }

          if (!blocked && autoFixSafe) {
            try {
              const extRes = v88_toggleEventDuration_({
                eventId: pt.eventId,
                startMs: pt.startMs,
                dateStr: dStr,
                newDurationMin: 30,
                patientRow: pt.patientRow,
                forceOverride: false
              });
              if (extRes && extRes.ok) {
                busyIntervals[pt.busyIdx].endMin = extEnd;
                autoFixed.push({
                  dateStr: dStr,
                  dayLabel: dayLabel,
                  clinic: pt.clinic,
                  text: '✅ ' + pt.name + ' (' + pt.clinic.replace(' Dental Clinic', '') + ' ' + pt.timeAr + '): كان حاجز 15 د وهو 🔴 30 د — تم التطويل تلقائياً إلى 30 د' + (extRes.rebookedInCal ? ' داخل Cal.com' : ' على الكالندر')
                });
                return;
              }
            } catch (e) {}
          }

          const alertId = 'DUR30|' + dStr + '|' + pt.startMin + '|' + pt.patientRow;
          if (dis[alertId]) return;
          const free30 = v93_findNearestFreeSlot_(busyIntervals, workStartMin, workEndMin, 30, pt.startMin, pt.busyIdx);
          const isBendary = (pt.clinic.toLowerCase().indexOf('bendary') !== -1 || pt.clinic.indexOf('بنداري') !== -1);
          const defaultWaMsg = isBendary
            ? ('أهلاً يا ' + pt.name + ' 👋 جلستك يوم ' + dayLabel + ' محتاجة نص ساعة (30 د) مش ربع ساعة' + (free30 ? ('، ممكن نخليها الساعة ' + free30.timeAr + ' بدل ' + pt.timeAr + '؟') : '، هننسّقلك أنسب ساعة متاحة في نفس اليوم.'))
            : ('مساء الخير 👋 الحالة ' + pt.name + (pt.phone ? (' (' + pt.phone + ')') : '') + ' يوم ' + dayLabel + ' في ' + pt.clinic + ' محتاجة 30 دقيقة وحاجزة 15 د الساعة ' + pt.timeAr + (free30 ? (' — والربع ساعة اللي بعدها مشغولة. يا ريت نبلغه ننقلها الساعة ' + free30.timeAr + ' (نص ساعة).') : ' — يا ريت ننسّق ميعاد نص ساعة مناسب.'));

          alerts.push({
            id: alertId,
            type: 'duration_mismatch',
            severity: 'critical',
            dateStr: dStr,
            dayLabel: dayLabel,
            clinic: pt.clinic,
            title: '⏱️ حجز 15 د وهو 🔴 30 د: ' + pt.name,
            detail: 'حاجز ' + pt.timeAr + ' (15 د) والربع ساعة اللي بعدها ' + (blocked ? 'مشغولة' : 'متاحة للتطويل'),
            aiDiagnosis: blocked
              ? (free30 ? ('الربع ساعة التالية مشغولة — أقرب خانة 30 د فاضية: ' + free30.timeAr) : 'لا توجد خانة 30 د متصلة فاضية في هذا اليوم.')
              : 'الربع ساعة التالية فاضية — يمكنك التطويل لـ 30 د بضغطة واحدة.',
            actionType: blocked ? ((free30 && pt.patientRow) ? 'move_slot' : 'none') : 'toggle_duration',
            actionLabel: blocked
              ? (free30 ? ('⚡ انقل لـ ' + free30.timeAr + ' (30 د)') : '')
              : '↔30د (تطويل في Cal.com)',
            actionPayload: blocked
              ? ((free30 && pt.patientRow) ? {
                  row: pt.patientRow, date: dStr, startTime: free30.time24, durationMin: 30,
                  isReschedule: true, sourceEventId: pt.eventId, sourceStartMs: pt.startMs
                } : null)
              : { eventId: pt.eventId, startMs: pt.startMs, dateStr: dStr, newDurationMin: 30, patientRow: pt.patientRow },
            waTargetType: isBendary ? 'patient' : 'secretary',
            waMsg: defaultWaMsg,
            waUrl: v93_buildGuardianWaUrl_(pt.clinic, secWaMap, pt.waPhone, defaultWaMsg),
            _ctx: { moveName: pt.name, moveTime: pt.timeAr, freeSlotAr: free30 ? free30.timeAr : '', isBendary: isBendary, phone: pt.phone }
          });
        } else if (!pt.sheetIs30 && bookedIs30) {
          const alertId = 'DUR15|' + dStr + '|' + pt.startMin + '|' + pt.patientRow;
          if (dis[alertId]) return;
          alerts.push({
            id: alertId,
            type: 'duration_overbooked',
            severity: 'medium',
            dateStr: dStr,
            dayLabel: dayLabel,
            clinic: pt.clinic,
            title: '🟢 متابعة 15 د وحجز 30 د: ' + pt.name,
            detail: 'حاجز ' + pt.timeAr + '–' + pt.endTimeAr + ' (30 د) بينما ملفه 🟢 متابعة 15 د — تقدر تفتح ربع ساعة فاضية.',
            aiDiagnosis: 'تقصير الميعاد لـ 15 د يفتح خانة إضافية على Cal.com بنفس ساعة المريض.',
            actionType: 'toggle_duration',
            actionLabel: '↔15د (افتح الربع ساعة)',
            actionPayload: { eventId: pt.eventId, startMs: pt.startMs, dateStr: dStr, newDurationMin: 15, patientRow: pt.patientRow },
            waTargetType: '',
            waMsg: '',
            waUrl: ''
          });
        }

        // (ب-2) V10.4: كشف تجاوز قفل السداد أو قاعدة الـ 28 يوم عبر الرابط العام القديم
        if (pt.patientRow) {
          const rk = String(pt.patientRow);
          const pRule = v104RulesMap[rk] || {};
          const hasPayLock = Boolean(pRule.payLock && pRule.payLock.active);
          const pendAmt = Number(v104PendingPromiseByRow[pt.patientRow]) || 0;
          const totalOwed = Math.max(pendAmt, hasPayLock ? (Number(pRule.payLock.amount) || 0) : 0);

          if (hasPayLock || pendAmt > 0) {
            const bpId = 'BYPASS_PAY|' + dStr + '|' + pt.patientRow;
            if (!dis[bpId]) {
              const pWaMsg = 'أهلاً بحضرتك يا ' + pt.name + ' 👋 لاحظنا حجز ميعادك يوم ' + dayLabel +
                ' في عيادة ' + pt.clinic + ' — بنفكّرك بس بتسوية الدفعة المستحقة' +
                (totalOwed > 0 ? (' (' + totalOwed.toLocaleString() + ' ج.م)') : '') +
                ' قبل الجلسة 🦷✨';
              alerts.push({
                id: bpId,
                type: 'bypass_paylock',
                severity: 'critical',
                dateStr: dStr,
                dayLabel: dayLabel,
                clinic: pt.clinic,
                title: '🔒 حجز رغم وجود قفل سداد/وعد معلّق: ' + pt.name,
                detail: 'حجز يوم ' + dayLabel + ' (' + pt.timeAr + ') عبر الرابط العام رغم وجود مستحق' + (totalOwed > 0 ? (' (' + totalOwed.toLocaleString() + ' ج.م)') : '') + '.',
                aiDiagnosis: 'تواصل مع المريض لتسوية المبلغ عبر إنستاباي أو إلغاء الميعاد حتى السداد.',
                actionType: '',
                actionLabel: '',
                actionPayload: null,
                waTargetType: pt.waPhone ? 'patient' : '',
                waMsg: pWaMsg,
                waUrl: pt.waPhone ? ('https://wa.me/' + pt.waPhone + '?text=' + encodeURIComponent(pWaMsg)) : ''
              });
            }
          }

          const hasEarlyOv = Boolean(pRule.earlyOverride && pRule.earlyOverride.active);
          if (!hasEarlyOv && pt.lastVisit && pt.patStatus === 'نشط' && dStr > pt.lastVisit) {
            const gapDays = daysBetween_(pt.lastVisit, dStr);
            if (gapDays > 0 && gapDays < APP_CONFIG.CYCLE_DAYS) {
              const b28Id = 'BYPASS_28D|' + dStr + '|' + pt.patientRow;
              if (!dis[b28Id]) {
                const eWaMsg = 'أهلاً بحضرتك يا ' + pt.name + ' 👋 لاحظنا إنك حجزت يوم ' + dayLabel +
                  ' (بعد ' + gapDays + ' يوم بس من آخر جلسة ' + pt.lastVisit + ') — متابعة التقويم بتكون كل 28 يوم، هل عندك مشكلة طارئة ولا تحب ننقل الميعاد لميعادك الطبيعي؟ 🦷';
                alerts.push({
                  id: b28Id,
                  type: 'bypass_28days',
                  severity: 'medium',
                  dateStr: dStr,
                  dayLabel: dayLabel,
                  clinic: pt.clinic,
                  title: '⏱️ حجز مبكر قبل 28 يوم (' + gapDays + ' يوم): ' + pt.name,
                  detail: 'آخر جلسة: ' + pt.lastVisit + ' • حجز يوم ' + dayLabel + ' (' + pt.timeAr + ') بدون استثناء طوارئ.',
                  aiDiagnosis: 'تأكد لو كانت حالة طوارئ، وإلا انقله لدورته الطبيعية بعد 28 يوم.',
                  actionType: '',
                  actionLabel: '',
                  actionPayload: null,
                  waTargetType: pt.waPhone ? 'patient' : '',
                  waMsg: eWaMsg,
                  waUrl: pt.waPhone ? ('https://wa.me/' + pt.waPhone + '?text=' + encodeURIComponent(eWaMsg)) : ''
                });
              }
            }
          }
        }

        // (ج) جمع ملاحظات المرضى من Cal.com لتحليلها بـ Gemini
        if (pt.patientNote && pt.patientNote.length >= 3) {
          const noteId = 'NOTE|' + dStr + '|' + pt.startMin + '|' + normalizeName_(pt.name);
          if (!dis[noteId]) {
            notesForGemini.push({
              id: noteId,
              dateStr: dStr,
              dayLabel: dayLabel,
              clinic: pt.clinic,
              name: pt.name,
              timeAr: pt.timeAr,
              durMin: pt.durMin,
              patientRow: pt.patientRow,
              eventId: pt.eventId,
              startMs: pt.startMs,
              waPhone: pt.waPhone,
              phone: pt.phone,
              note: pt.patientNote
            });
          }
        }
      });

      // (ج-2) V9.4: رادار امتلاء العيادة (لو المتبقي للحجز ≤ 30 دقيقة: 0 د / 15 د / 30 د)
      const capClinic = (dayClinic && dayClinic !== 'غير محدد')
        ? dayClinic
        : (parsedPts.length && parsedPts[0].clinic !== 'غير محدد' ? parsedPts[0].clinic : '');
      const nowMinCron = v93_dtToCairoMin_(now);
      if (capClinic && !isCalClosedDay && openWindows.length > 0 && parsedPts.length > 0) {
        const capInfo = v93_calcRemainingBookableSlots_(openWindows, busyIntervals, dStr === todayStr ? nowMinCron : 0);
        const shiftAlreadyEnded = (dStr === todayStr && nowMinCron >= capInfo.maxEnd);
        if (!shiftAlreadyEnded && capInfo.freeMin <= 30) {
          const capAlertId = 'CAP|' + dStr + '|' + capClinic + '|' + capInfo.maxEnd + '|' + capInfo.freeMin;
          const capMailKey = 'CAP_MAIL|' + dStr + '|' + capClinic + '|' + capInfo.maxEnd;
          if (!dis[capAlertId]) {
            const shortClinic = capClinic.replace(' Dental Clinic', '').replace('سرور لطب الأسنان • ', 'سرور ');
            const curStartHHMM = v93_minToHHMM_(capInfo.minStart);
            const extEndMin = Math.min(23 * 60 + 45, capInfo.maxEnd + 60);
            const extEndHHMM = v93_minToHHMM_(extEndMin);
            const canExtend = extEndMin > capInfo.maxEnd;
            const curRangeAr = formatMinArServer_(capInfo.minStart) + ' – ' + formatMinArServer_(capInfo.maxEnd);
            const remLabel = capInfo.freeMin === 0
              ? '🔥 العيادة اكتملت بالكامل (0 د متاحة): ' + shortClinic
              : (capInfo.freeMin <= 15
                ? '⏳ فاضل ربع ساعة فقط (15 د): ' + shortClinic
                : '⏳ فاضل نص ساعة فقط (30 د): ' + shortClinic);
            const slotsTxt = capInfo.freeSlots.length
              ? (' • الخانة المتبقية: ' + capInfo.freeSlots.map(formatMinArServer_).join(' ، '))
              : ' • مفيش أي خانة فاضية متبقية للحجز';

            alerts.push({
              id: capAlertId,
              emailDedupKey: capMailKey,
              emailAnyHorizon: true,
              type: 'low_capacity',
              severity: 'critical',
              dateStr: dStr,
              dayLabel: dayLabel,
              clinic: capClinic,
              freeMin: capInfo.freeMin,
              title: remLabel,
              detail: 'الساعات المفتوحة (' + hoursSourceLabel + '): ' + curRangeAr + ' • محجوز ' + parsedPts.length + ' حالة' + slotsTxt,
              aiDiagnosis: canExtend
                ? ('تقدر تفتح +1 ساعة إضافية مباشرة على Cal.com حتى ' + formatMinArServer_(extEndMin) + ' بضغطة واحدة، أو تختار وقت مخصص.')
                : 'وصلت لأقصى ساعة متأخرة في اليوم — تقدر تفتح ساعة أبكر من تعديل الساعات.',
              actionType: 'extend_cal_hours',
              actionLabel: canExtend ? ('⚡ افتح +1 ساعة (حتى ' + formatMinArServer_(extEndMin) + ')') : '',
              actionPayload: canExtend ? {
                clinic: capClinic,
                dateStr: dStr,
                mode: 'open',
                startTime: curStartHHMM,
                endTime: extEndHHMM
              } : null,
              customExtend: {
                clinic: capClinic,
                dateStr: dStr,
                startTime: curStartHHMM,
                endTime: extEndHHMM,
                dayLabel: dayLabel
              },
              waTargetType: '',
              waMsg: '',
              waUrl: ''
            });
          }
        }
      }
    });

    // (د) جمع حالات «بانتظار المراجعة» لمطابقة الأسماء عبر Gemini
    const reviewSheet = ss.getSheetByName(APP_CONFIG.REVIEW_SHEET);
    const unmatchedForGemini = [];
    if (reviewSheet && reviewSheet.getLastRow() >= 4) {
      const rRows = reviewSheet.getRange(4, 1, reviewSheet.getLastRow() - 3, 10).getValues();
      rRows.forEach(function(r, idx) {
        if (String(r[7] || '').trim() !== 'بانتظار المراجعة' || !r[4]) return;
        const rDate = toDateStr_(r[0]);
        if (rDate && rDate < todayStr) return;
        const revRow = idx + 4;
        const revId = 'REV|' + revRow + '|' + rDate;
        if (dis[revId]) return;
        const rClinic = String(r[2] || '').trim();
        unmatchedForGemini.push({
          id: revId,
          reviewRow: revRow,
          dateStr: rDate,
          time: String(r[1] || '').trim(),
          clinic: rClinic,
          name: String(r[4] || '').trim(),
          phone: String(r[5] || '').replace(/^'/, '').trim(),
          candidates: (activePatientsByClinic[rClinic] || []).slice(0, 45)
        });
      });
    }

    // 4) الطبقة الثانية: عقل Gemini (يشتغل فقط لو فيه تنبيهات أو ملاحظات مرضى أو أسماء غير مطابقة)
    let usedGemini = false;
    let aiSummary = '';
    const apiKey = getGeminiApiKey_();

    const hasWorkForGemini = Boolean(apiKey && (alerts.length > 0 || notesForGemini.length > 0 || unmatchedForGemini.length > 0));
    if (hasWorkForGemini) {
      try {
        const compactPayload = {
          alerts: alerts.filter(function(a) { return a.type === 'overlap' || a.type === 'duration_mismatch'; }).slice(0, 8).map(function(a) {
            return {
              id: a.id, type: a.type, dayLabel: a.dayLabel, clinic: a.clinic,
              detail: a.detail, ctx: a._ctx || {}
            };
          }),
          patientNotes: notesForGemini.slice(0, 10).map(function(n) {
            return { id: n.id, name: n.name, clinic: n.clinic, dayLabel: n.dayLabel, timeAr: n.timeAr, durMin: n.durMin, note: n.note };
          }),
          unmatchedBookings: unmatchedForGemini.slice(0, 6).map(function(u) {
            return { id: u.id, bookingName: u.name, clinic: u.clinic, phone: u.phone, candidates: u.candidates };
          })
        };

        const prompt =
          'أنت المساعد الذكي لعيادات تقويم الأسنان د. محمود عزمي (مصر).\n' +
          'راجع البيانات التالية بدقة شديدة وأرجع JSON صالح فقط بدون markdown:\n' +
          '1) alertUpdates: لكل عنصر في alerts اكتب diagnosis (سطر عربي واحد عملي للدكتور) و waMsg (رسالة واتساب مهذبة بالعامية المصرية الراقية؛ لو ctx.isBendary=true فوجهها للمريض مباشرة، ولو ctx.isBendary=false فوجهها لسكرتيرة العيادة لتبلغ المريض ولا توجهها للمريض مباشر).\n' +
          '2) noteAlerts: لكل عنصر في patientNotes، أضفه هنا فقط لو الملاحظة تحتوي على طلب طبي أو طوارئ أو تركيب/فك/كسر براكت/مثبّت/تأخير مهم يحتاج انتباه الدكتور أو مدة 30 د (تجاهل الملاحظات العادية زي "شكراً"). حدد needs30Min (boolean)، urgency ("critical"|"medium")، و summary (سطر عربي مختصر).\n' +
          '3) nameMatches: لكل عنصر في unmatchedBookings، لو وجدت مطابقة قوية (confidence >= 75) مع أحد candidates (اختلاف إملاء عربي/إنجليزي أو لقب)، أرجع {id, matchedRow, matchedName, confidence, reason}.\n' +
          '4) overallSummary: جملة عربية واحدة مختصرة تلخص حالة جدول الـ 14 يوم الجايين.\n\n' +
          'البيانات:\n' + JSON.stringify(compactPayload) + '\n\n' +
          'الصيغة المطلوبة:\n' +
          '{"overallSummary":"...","alertUpdates":[{"id":"...","diagnosis":"...","waMsg":"..."}],"noteAlerts":[{"id":"...","needs30Min":false,"urgency":"medium","summary":"..."}],"nameMatches":[{"id":"...","matchedRow":0,"matchedName":"...","confidence":90,"reason":"..."}]}';

        const gRes = callGeminiModels_(apiKey, [{ text: prompt }], true);
        if (gRes && gRes.ok && gRes.text) {
          const parsed = JSON.parse(String(gRes.text).replace(/^```json\s*/i, '').replace(/```$/i, '').trim());
          usedGemini = true;
          if (parsed.overallSummary) aiSummary = String(parsed.overallSummary).trim();

          if (Array.isArray(parsed.alertUpdates)) {
            parsed.alertUpdates.forEach(function(upd) {
              const target = alerts.find(function(a) { return a.id === upd.id; });
              if (!target) return;
              if (upd.diagnosis) target.aiDiagnosis = String(upd.diagnosis).trim();
              if (upd.waMsg) {
                target.waMsg = String(upd.waMsg).trim();
                const patWa = (target._ctx && target._ctx.isBendary && target.actionPayload && target.actionPayload.row)
                  ? (function() {
                      for (const tk in patByTail) { if (patByTail[tk].row === target.actionPayload.row) return patByTail[tk].waPhone; }
                      return '';
                    })()
                  : '';
                target.waUrl = v93_buildGuardianWaUrl_(target.clinic, secWaMap, patWa, target.waMsg);
              }
            });
          }

          if (Array.isArray(parsed.noteAlerts)) {
            parsed.noteAlerts.forEach(function(na) {
              const src = notesForGemini.find(function(n) { return n.id === na.id; });
              if (!src) return;
              const want30 = Boolean(na.needs30Min) && src.durMin < 25;
              alerts.push({
                id: src.id,
                type: 'note_intent',
                severity: (na.urgency === 'critical' || want30) ? 'critical' : 'medium',
                dateStr: src.dateStr,
                dayLabel: src.dayLabel,
                clinic: src.clinic,
                title: '📝 ملاحظة مهمة من ' + src.name + (want30 ? ' (يحتاج 30 د)' : ''),
                detail: 'كتب في الحجز (' + src.timeAr + '): "' + src.note + '"',
                aiDiagnosis: '🤖 Gemini: ' + String(na.summary || 'ملاحظة تحتاج مراجعة قبل الجلسة'),
                actionType: want30 ? 'toggle_duration' : 'none',
                actionLabel: want30 ? '↔30د (تطويل في Cal.com)' : '',
                actionPayload: want30 ? { eventId: src.eventId, startMs: src.startMs, dateStr: src.dateStr, newDurationMin: 30, patientRow: src.patientRow } : null,
                waTargetType: '',
                waMsg: '',
                waUrl: ''
              });
            });
          }

          if (Array.isArray(parsed.nameMatches)) {
            parsed.nameMatches.forEach(function(nm) {
              const src = unmatchedForGemini.find(function(u) { return u.id === nm.id; });
              if (!src || !nm.matchedRow || Number(nm.confidence) < 75) return;
              alerts.push({
                id: src.id,
                type: 'name_match',
                severity: 'medium',
                dateStr: src.dateStr,
                dayLabel: src.dateStr,
                clinic: src.clinic,
                title: '🔗 تطابق ذكي للاسم: ' + src.name + ' ← ' + nm.matchedName,
                detail: 'حجز يوم ' + src.dateStr + ' (' + src.time + ') في ' + src.clinic + ' — ثقة ' + nm.confidence + '%',
                aiDiagnosis: '🤖 Gemini: ' + String(nm.reason || 'اسم متطابق مع مريض مسجل في نفس العيادة'),
                actionType: 'link_review',
                actionLabel: '🔗 اربط بـ ' + nm.matchedName,
                actionPayload: {
                  reviewRow: src.reviewRow,
                  mode: 'link_existing',
                  existingRow: Number(nm.matchedRow),
                  phone: src.phone,
                  date: src.dateStr,
                  time: src.time
                },
                waTargetType: '',
                waMsg: '',
                waUrl: ''
              });
            });
          }
        }
      } catch (e) {}
    }

    // تنظيف الحقول المؤقتة قبل الحفظ
    const cleanAlerts = alerts.map(function(a) {
      const copy = Object.assign({}, a);
      delete copy._ctx;
      return copy;
    });
    cleanAlerts.sort(function(a, b) {
      const sMap = { critical: 0, medium: 1, low: 2 };
      const sa = sMap[a.severity] !== undefined ? sMap[a.severity] : 2;
      const sb = sMap[b.severity] !== undefined ? sMap[b.severity] : 2;
      if (sa !== sb) return sa - sb;
      return String(a.dateStr || '').localeCompare(String(b.dateStr || ''));
    });

    if (!aiSummary) {
      aiSummary = cleanAlerts.length
        ? ('تم رصد ' + cleanAlerts.length + ' ملاحظة في جدول الـ 14 يوم القادمة تحتاج مراجعتك.')
        : ('✅ جدول الـ 14 يوم القادمة سليم 100% بدون أي تداخلات أو أخطاء مدة.');
    }

    const reportObj = {
      lastRunDisplay: lastRunDisplay,
      usedGemini: usedGemini,
      summary: aiSummary,
      alerts: cleanAlerts.slice(0, 18),
      autoFixed: autoFixed.slice(0, 10)
    };

    const props = PropertiesService.getScriptProperties();
    try { props.setProperty(V93_GUARDIAN_REPORT_PROP, JSON.stringify(reportObj)); } catch (e) {}

    // 5) إرسال إيميل تنبيه فوري فقط للحالات الحرجة خلال 72 ساعة القادمة (وبدون تكرار لنفس التنبيه)
    let emailedCount = 0;
    if (sendEmail && cleanAlerts.length && APP_CONFIG.DOCTOR_EMAIL) {
      try {
        const limit72 = addDaysToDateStr_(todayStr, 3);
        let emailedMap = {};
        try { emailedMap = JSON.parse(props.getProperty(V93_GUARDIAN_EMAILED_PROP) || '{}') || {}; } catch (e) {}
        const nowMs = Date.now();
        Object.keys(emailedMap).forEach(function(k) {
          if (Number(emailedMap[k]) < nowMs - 10 * 86400000) delete emailedMap[k];
        });

        const freshCriticals = cleanAlerts.filter(function(a) {
          const mKey = a.emailDedupKey || a.id;
          if (emailedMap[mKey]) return false;
          if (a.emailAnyHorizon || a.type === 'low_capacity') return true;
          return a.severity === 'critical' && a.dateStr && a.dateStr <= limit72;
        });

        if (freshCriticals.length && MailApp.getRemainingDailyQuota() > 15) {
          const capAlertsOnly = freshCriticals.filter(function(a) { return a.type === 'low_capacity'; });
          let mailSubject = '🛡️ الحارس الذكي: ' + freshCriticals.length + ' تنبيه مهم يحتاج انتباهك';
          if (capAlertsOnly.length === 1 && freshCriticals.length === 1) {
            mailSubject = capAlertsOnly[0].title + ' (' + capAlertsOnly[0].dayLabel + ')';
          } else if (capAlertsOnly.length > 0 && capAlertsOnly.length === freshCriticals.length) {
            mailSubject = '🔥 تنبيه امتلاء: ' + capAlertsOnly.length + ' عيادة فاضل فيها ≤30 د للحجز';
          }

          let body = '🛡️ تنبيه فوري من الحارس الذكي للحجوزات (' + lastRunDisplay + ')\n\n';
          body += aiSummary + '\n\n';
          freshCriticals.forEach(function(a, i) {
            body += (i + 1) + ') ' + a.title + ' — ' + a.clinic + ' (' + a.dayLabel + ')\n';
            body += '   • التفاصيل: ' + a.detail + '\n';
            if (a.aiDiagnosis) body += '   • الاقتراح: ' + a.aiDiagnosis + '\n';
            body += '\n';
            emailedMap[a.emailDedupKey || a.id] = nowMs;
          });
          if (autoFixed.length) {
            body += '✅ إصلاحات نفذها الحارس تلقائياً:\n';
            autoFixed.forEach(function(af) { body += '• ' + af.text + '\n'; });
          }
          body += '\nافتح تطبيق العيادات (https://drmahmoudazmy.github.io) لتوسيع الساعات في Cal.com أو تنفيذ الاقتراح بضغطة واحدة.';
          MailApp.sendEmail({
            to: APP_CONFIG.DOCTOR_EMAIL,
            subject: mailSubject,
            body: body
          });
          emailedCount = freshCriticals.length;
          props.setProperty(V93_GUARDIAN_EMAILED_PROP, JSON.stringify(emailedMap));
        }
      } catch (e) {}
    }

    invalidateAppDataCache_();
    return {
      ok: true,
      report: reportObj,
      emailedCount: emailedCount,
      message: cleanAlerts.length
        ? ('🛡️ انتهى الفحص: ' + cleanAlerts.length + ' تنبيه' + (autoFixed.length ? (' + ' + autoFixed.length + ' إصلاح تلقائي') : '') + (usedGemini ? ' (Gemini ✨)' : ''))
        : ('✅ الجدول سليم 100%!' + (autoFixed.length ? (' (تم إصلاح ' + autoFixed.length + ' تلقائياً)') : ''))
    };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}
// =========================================================================
// V9.5: نظام المهام الأوتوماتيك الـ 3 مراحل (قبلها بأسبوع • قبلها بـ 3 أيام • ليلة العيادة)
//       + تسجيل اعتذار المريض وتأجيله للعيادة القادمة بدون كسر معادلات الشيت
// =========================================================================
const V95_CLINIC_STAGE_DONE_PROP = 'CLINIC_STAGE_DONE_V95';
const V95_BENDARY_DONE_PROP = 'BENDARY_STAGE_DONE_V95';

function v95_parseApologyTag_(rawNotes) {
  const s = String(rawNotes || '');
  const m = s.match(/\[اعتذار عن:\s*(\d{4}-\d{2}-\d{2})\s*->\s*القادم:\s*(\d{4}-\d{2}-\d{2})(?:\s*-\s*([^\]]+))?\]/);
  if (!m) return { skipDate: '', nextDate: '', reason: '' };
  return {
    skipDate: String(m[1] || '').trim(),
    nextDate: String(m[2] || '').trim(),
    reason: String(m[3] || '').trim()
  };
}

function v95_stripApologyTag_(rawNotes) {
  return String(rawNotes || '')
    .replace(/\s*\|\s*\[اعتذار عن:[^\]]*\]/g, '')
    .replace(/\[اعتذار عن:[^\]]*\]\s*\|\s*/g, '')
    .replace(/\[اعتذار عن:[^\]]*\]/g, '')
    .trim();
}

function v95_readPrunedDoneMap_(propKey) {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(propKey);
    if (!raw) return {};
    const parsed = JSON.parse(raw) || {};
    const cutoff = Date.now() - 25 * 86400000;
    const clean = {};
    Object.keys(parsed).forEach(function(k) {
      if (Number(parsed[k]) >= cutoff) clean[k] = parsed[k];
    });
    return clean;
  } catch (e) {
    return {};
  }
}

function v95_saveDoneMap_(propKey, mapObj) {
  try {
    PropertiesService.getScriptProperties().setProperty(propKey, JSON.stringify(mapObj || {}));
  } catch (e) {}
}

function markClinicStageDone(payload) {
  const p = payload || {};
  const clinic = String(p.clinic || '').trim();
  const dateStr = String(p.dateStr || '').trim();
  const stage = String(p.stage || 'w7').trim(); // 'w7' | 'w3' | 'w1'
  const isDone = (p.done !== false);
  if (!clinic || !dateStr) throw new Error('العيادة والتاريخ مطلوبان');

  const key = clinic + '|' + dateStr + '|' + stage;
  const map = v95_readPrunedDoneMap_(V95_CLINIC_STAGE_DONE_PROP);
  if (isDone) map[key] = Date.now();
  else delete map[key];
  v95_saveDoneMap_(V95_CLINIC_STAGE_DONE_PROP, map);

  if (isDone && (stage === 'w7' || stage === 'w3')) {
    try { markSecretarySent(clinic); } catch (e) {}
  }

  invalidateAppDataCache_();
  const stageAr = stage === 'w1' ? 'الكشف النهائي' : (stage === 'w3' ? 'متابعة الـ 3 أيام' : 'دعوة قبلها بأسبوع');
  return {
    ok: true,
    key: key,
    done: isDone,
    message: isDone
      ? ('✅ تم تسجيل إرسال ' + stageAr + ' لعيادة ' + clinic.replace(' Dental Clinic', ''))
      : ('↩️ تم إعادة فتح مهمة ' + stageAr + ' لعيادة ' + clinic.replace(' Dental Clinic', ''))
  };
}

function toggleBendaryStageTask(payload) {
  const p = payload || {};
  const taskKey = String(p.taskKey || '').trim();
  const sheetRow = Number(p.sheetRow) || 0;
  const isDone = Boolean(p.done);

  if (taskKey) {
    const map = v95_readPrunedDoneMap_(V95_BENDARY_DONE_PROP);
    if (isDone) map[taskKey] = Date.now();
    else delete map[taskKey];
    v95_saveDoneMap_(V95_BENDARY_DONE_PROP, map);
  }
  if (sheetRow >= 7) {
    try { toggleBendaryTask(sheetRow, isDone); } catch (e) {}
  }
  invalidateAppDataCache_();
  return { ok: true, done: isDone };
}

function deferPatientVisit(payload) {
  const p = payload || {};
  const row = Number(p.row);
  const skipDateStr = toDateStr_(p.skipDateStr) || Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const reason = String(p.reason || 'اعتذار عن الميعاد').replace(/[\[\]|]/g, ' ').trim().slice(0, 60);
  const cancelBooked = (p.cancelBooked !== false);

  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sheet || row < 2) throw new Error('صف المريض غير صالح');

  const rowVals = sheet.getRange(row, 1, 1, 14).getValues()[0];
  const name = String(rowVals[0] || '').trim();
  const phone = String(rowVals[1] || '').replace(/^'/, '').trim();
  const clinic = String(rowVals[2] || '').trim();
  const oldBookedDate = toDateStr_(rowVals[6]);
  const baseNote = v95_stripApologyTag_(String(rowVals[13] || '').trim());

  const schedMap = getClinicScheduleDaysMap_(false);
  let dates = (schedMap && clinic) ? schedMap[clinic] : null;
  if ((!dates || !dates.length) && schedMap && clinic) {
    const low = clinic.toLowerCase();
    const ks = Object.keys(schedMap);
    for (let i = 0; i < ks.length; i++) {
      if (ks[i].toLowerCase() === low) { dates = schedMap[ks[i]]; break; }
    }
  }

  let nextClinicDate = '';
  if (dates && dates.length) {
    for (let i = 0; i < dates.length; i++) {
      if (dates[i] > skipDateStr) {
        nextClinicDate = dates[i];
        break;
      }
    }
  }
  if (!nextClinicDate) {
    nextClinicDate = addDaysToDateStr_(skipDateStr, 14);
  }

  const tag = '[اعتذار عن: ' + skipDateStr + ' -> القادم: ' + nextClinicDate + (reason ? (' - ' + reason) : '') + ']';
  sheet.getRange(row, 14).setValue(baseNote ? (tag + ' | ' + baseNote) : tag);

  let calDeleted = 0;
  if (cancelBooked && oldBookedDate && oldBookedDate <= skipDateStr) {
    sheet.getRange(row, 7).setValue('');
    calDeleted = deletePatientEventsOnDate_(name, phone, oldBookedDate);
    if (clinic) recordFreedSlot_(clinic, oldBookedDate, name, '');
  } else if (cancelBooked) {
    calDeleted = deletePatientEventsOnDate_(name, phone, skipDateStr);
    if (calDeleted > 0 && clinic) recordFreedSlot_(clinic, skipDateStr, name, '');
  }

  SpreadsheetApp.flush();
  invalidateAppDataCache_();

  const np = nextClinicDate.split('-');
  const nextLabel = (np.length === 3)
    ? formatArabicDayDate_(new Date(Number(np[0]), Number(np[1]) - 1, Number(np[2]), 12, 0, 0))
    : nextClinicDate;

  return {
    ok: true,
    nextDate: nextClinicDate,
    nextLabel: nextLabel,
    calDeleted: calDeleted,
    message: '✅ تم تسجيل اعتذار ' + name + ' وترحيله تلقائياً للعيادة القادمة (' + nextLabel + ')' + (calDeleted > 0 ? ' + إلغاء حجزه وفتح الخانة على Cal.com!' : '')
  };
}

function v95_buildPatientTemplateMsg_(clinicName, dayLabel, bookingUrl, is30, isFollowup3d) {
  const url = String(bookingUrl || '').trim();
  const datePhrase = dayLabel ? ('يوم ' + dayLabel) : 'في أقرب ميعاد متاح';
  if (isFollowup3d) {
    if (is30) {
      return 'أهلاً بحضرتك 👋 بنفكّرك إن ميعاد جلسة التقويم ' + datePhrase + ' في عيادة ' + clinicName +
        ' قرب ولسه ميعادك ما اتأكدش. لو معاك كارت المتابعة على موبايلك احجز منه مباشرة، أو اختار ميعادك من هنا: ' + url +
        ' — وبرجاء اختيار «تركيب/فك تقويم» الجلسة دي. ولو في أي ظروف ومش هتقدر تشرفنا المرة دي يا ريت تبلغنا عشان نرتبلك الميعاد الجاي 🦷';
    }
    return 'أهلاً بحضرتك 👋 بنفكّرك إن ميعاد متابعة التقويم ' + datePhrase + ' في عيادة ' + clinicName +
      ' قرب ولسه ميعادك ما اتأكدش. لو معاك كارت المتابعة على موبايلك احجز منه مباشرة، أو اختار ميعادك من هنا: ' + url +
      ' — ولو في أي ظروف ومش هتقدر تشرفنا المرة دي يا ريت تبلغنا عشان نرتبلك الميعاد الجاي 🦷';
  }
  if (is30) {
    return 'أهلاً بحضرتك 👋 ميعاد جلسة التقويم ' + datePhrase + ' في عيادة ' + clinicName +
      '. لو معاك كارت المتابعة على موبايلك افتحه واحجز ساعتك مباشرة، أو احجز من صفحة العيادة: ' + url +
      ' — وبرجاء اختيار «تركيب/فك تقويم» الجلسة دي. (لو حجزت بالفعل برجاء تجاهل الرسالة)';
  }
  return 'أهلاً بحضرتك 👋 ميعاد متابعة التقويم ' + datePhrase + ' في عيادة ' + clinicName +
    '. لو معاك كارت المتابعة على موبايلك افتحه واحجز ساعتك مباشرة، أو احجز من صفحة العيادة: ' + url +
    ' (لو حجزت بالفعل برجاء تجاهل الرسالة)';
}

function v95_buildFinalRosterText_(day) {
  const conf = day.confirmed || [];
  const pend = day.pending || [];
  const cGreen = conf.filter(function(x) { return !x.is30; }).length;
  const cRed = conf.filter(function(x) { return x.is30; }).length;

  let msg = 'مساء الخير، ده الكشف النهائي المؤكد لعيادة ' + day.clinic + ' — يوم ' + day.dayLabel +
    ' (الإجمالي: ' + conf.length + ' حالة | 🟢 ' + cGreen + ' متابعة • 🔴 ' + cRed + ' نص ساعة):\n\n';

  if (conf.length) {
    msg += conf.map(function(it, idx) {
      const tRange = it.time + (it.endTime ? (' – ' + it.endTime) : '');
      const durBadge = it.is30 ? '🔴 30 د' : '🟢 15 د';
      const stepNote = it.clinicalStep ? (' • ' + it.clinicalStep) : '';
      return (idx + 1) + '- ' + tRange + ' | ' + it.name + ' (' + durBadge + ')' + stepNote;
    }).join('\n');
  } else {
    msg += '⚠️ لا توجد حجوزات مؤكدة على الجدول حتى الآن.';
  }

  if (pend.length) {
    msg += '\n\n⏳ حالات لم تؤكد الحجز حتى الآن (' + pend.length + '):\n';
    msg += pend.map(function(pt, idx) {
      return (idx + 1) + '- ' + pt.name + (pt.is30 ? ' (🔴 30 د)' : ' (🟢 15 د)');
    }).join('\n');
    msg += '\n\n⚠️ لو حد من القائمة دي مش هيحضر أو اعتذر، يا ريت تبلغونا عشان نحدّث ملفه.';
  } else if (conf.length) {
    msg += '\n\n✅ كل الحالات المستحقة حجزت بالفعل — بالتوفيق!';
  }
  return msg;
}

function v95_buildThreeStageTasks_(appData, bendaryInfo, todayStr, nowDt) {
  const sched = (appData && appData.upcomingSchedule) || [];
  const patients = (appData && appData.patients) || [];
  const nowMin = v93_dtToCairoMin_(nowDt || new Date());

  const clinicDoneMap = v95_readPrunedDoneMap_(V95_CLINIC_STAGE_DONE_PROP);
  const bendaryDoneMap = v95_readPrunedDoneMap_(V95_BENDARY_DONE_PROP);

  const patByRow = {};
  patients.forEach(function(p) { patByRow[p.row] = p; });

  const autoSecretaryActive = [];
  const autoSecretaryDone = [];
  const autoBendaryTasks = [];
  const bendaryFinalRosters = [];
  let hasBendaryUpcomingInWindow = false;

  sched.forEach(function(day) {
    if (day.daysFromNow < 0 || day.daysFromNow > 8) return;
    const conf = day.confirmed || [];
    const pend = day.pending || [];
    const totalExp = conf.length + pend.length;
    if (totalExp === 0) return;

    const isBendary = (day.clinic === 'Bendary Dental Clinic');
    const shiftFinishedToday = (day.daysFromNow === 0 && nowMin >= (Number(day.endMin) || 22 * 60));

    // =========================================================================
    // 1) عيادة Bendary Dental Clinic (تواصل مباشر مع المرضى في الـ 3 مراحل)
    // =========================================================================
    if (isBendary) {
      hasBendaryUpcomingInWindow = true;
      const bUrl = day.bookingUrl || (bendaryInfo && bendaryInfo.bookingUrl) || (getNewSiteBaseUrl_() + '?c=bendary');
      const bMaps = day.mapsUrl || (bendaryInfo && bendaryInfo.mapsUrl) || 'https://maps.app.goo.gl/2nPY6YQvwrh2Buy57?g_st=ic';

      if (day.daysFromNow <= 1 && !shiftFinishedToday) {
        if (conf.length > 0) {
          const finalTxt = v95_buildFinalRosterText_(day);
          bendaryFinalRosters.push({
            clinic: day.clinic,
            dateStr: day.dateStr,
            dayLabel: day.dayLabel,
            daysFromNow: day.daysFromNow,
            confirmedCount: conf.length,
            pendingCount: pend.length,
            text: finalTxt,
            waUrl: day.secretaryWa ? ('https://wa.me/' + day.secretaryWa + '?text=' + encodeURIComponent(finalTxt)) : ''
          });

          conf.forEach(function(it) {
            const pObj = it.patientRow ? patByRow[it.patientRow] : null;
            const pKey = it.patientRow ? ('r' + it.patientRow) : ('n' + normalizeName_(it.name));
            const taskKey = 'B|' + day.dateStr + '|w1|' + pKey;
            const isDone = Boolean(bendaryDoneMap[taskKey]);
            const dayWord = day.daysFromNow === 0 ? 'النهارده' : 'بكرة';
            let msg = 'أهلاً يا ' + it.name + ' 👋 بنأكد على حضرتك ميعاد التقويم ' + dayWord +
              ' يوم ' + day.dayLabel + (it.time && it.time !== 'بالشيت' ? (' الساعة ' + it.time) : '') +
              ' في عيادة Bendary Dental Clinic. لوكيشن العيادة: ' + bMaps +
              ' — ولو في أي ظروف تمنع حضورك يا ريت تبلغنا فوراً عشان نرتبلك ميعاد بديل 🦷✨';
            if (pObj && pObj.portalToken) {
              msg = appendVipCardLine_(msg, pObj.portalToken, Boolean(pObj.alignerPlan));
            }
            autoBendaryTasks.push({
              taskKey: taskKey,
              sheetRow: 0,
              patientRow: it.patientRow || 0,
              dateStr: day.dateStr,
              stage: 'w1',
              stageOrder: 1,
              name: it.name,
              phone: it.phone || '',
              waPhone: it.waPhone || '',
              visitType: it.is30 ? '🔴 نص ساعة (30 د)' : '🟢 متابعة (15 د)',
              is30: Boolean(it.is30),
              taskType: day.daysFromNow === 0 ? '✅ تأكيد حضور النهارده' : '✅ تأكيد حضور بكرة',
              dateDisplay: day.dayLabel + (it.time && it.time !== 'بالشيت' ? (' • ' + it.time) : ''),
              isBookedForDay: true,
              done: isDone,
              portalToken: (pObj && pObj.portalToken) ? pObj.portalToken : '',
              message: msg,
              waUrl: it.waPhone ? ('https://wa.me/' + it.waPhone + '?text=' + encodeURIComponent(msg)) : ''
            });
          });
        }

        pend.forEach(function(pt) {
          const pObj = pt.row ? patByRow[pt.row] : null;
          const taskKey = 'B|' + day.dateStr + '|w1p|r' + pt.row;
          const isDone = Boolean(bendaryDoneMap[taskKey]);
          const hasActiveCard = Boolean(pObj && pObj.portalActivatedAt);
          const pCardUrl = (pObj && pObj.portalToken) ? buildVipPortalUrl_(pObj.portalToken) : '';
          let msg = '';
          if (hasActiveCard) {
            msg = 'أهلاً يا ' + pt.name + ' 👋 عيادة Bendary Dental Clinic ' + (day.daysFromNow === 0 ? 'النهارده' : 'بكرة') +
              ' يوم ' + day.dayLabel + ' ولسه ميعادك ما اتأكدش. افتح كارت المتابعة على موبايلك واحجز ساعتك بضغطة — ولو مش هتقدر تحضر المرة دي يا ريت تبلغنا عشان نرتبلك العيادة الجاية 🦷';
          } else if (pCardUrl) {
            msg = 'أهلاً يا ' + pt.name + ' 👋 عيادة Bendary Dental Clinic ' + (day.daysFromNow === 0 ? 'النهارده' : 'بكرة') +
              ' يوم ' + day.dayLabel + ' ولسه ميعادك ما اتأكدش. افتح كارت المتابعة الخاص بك وثبّته على موبايلك عشان تحجز ساعتك منه مباشرة: ' + pCardUrl +
              ' — ولو مش هتقدر تحضر المرة دي يا ريت تبلغنا عشان نرتبلك العيادة الجاية 🦷';
          } else {
            msg = 'أهلاً يا ' + pt.name + ' 👋 عيادة Bendary Dental Clinic ' + (day.daysFromNow === 0 ? 'النهارده' : 'بكرة') +
              ' يوم ' + day.dayLabel + ' ولسه ميعادك ما اتأكدش. لو هتشرفنا احجز من هنا: ' + bUrl +
              (pt.is30 ? ' (وبرجاء اختيار «تركيب/فك تقويم»)' : '') +
              ' — ولو مش هتقدر تحضر المرة دي يا ريت تبلغنا عشان نرتبلك العيادة الجاية 🦷';
          }
          autoBendaryTasks.push({
            taskKey: taskKey,
            sheetRow: 0,
            patientRow: pt.row || 0,
            dateStr: day.dateStr,
            stage: 'w1p',
            stageOrder: 2,
            name: pt.name,
            phone: pt.phone || '',
            waPhone: pt.waPhone || '',
            visitType: pt.visitType || '',
            is30: Boolean(pt.is30),
            taskType: '🚨 لم يحجز (ليلة العيادة — تأكد هييجي ولا لأ)',
            dateDisplay: day.dayLabel,
            isBookedForDay: false,
            done: isDone,
            portalToken: (pObj && pObj.portalToken) ? pObj.portalToken : '',
            message: msg,
            waUrl: pt.waPhone ? ('https://wa.me/' + pt.waPhone + '?text=' + encodeURIComponent(msg)) : ''
          });
        });
      } else if (day.daysFromNow >= 2 && day.daysFromNow <= 3) {
        pend.forEach(function(pt) {
          const pObj = pt.row ? patByRow[pt.row] : null;
          const taskKey = 'B|' + day.dateStr + '|w3|r' + pt.row;
          const isDone = Boolean(bendaryDoneMap[taskKey]);
          const hasActiveCard = Boolean(pObj && pObj.portalActivatedAt);
          const pCardUrl = (pObj && pObj.portalToken) ? buildVipPortalUrl_(pObj.portalToken) : '';
          let msg = '';
          if (hasActiveCard) {
            msg = 'أهلاً يا ' + pt.name + ' 👋 بنفكّرك إن عيادة Bendary Dental Clinic يوم ' + day.dayLabel +
              ' قربت ولسه ميعادك ما اتأكدش. افتح كارت المتابعة على موبايلك واختار ساعتك المناسبة بضغطة واحدة — ولو في أي ظروف ومش هتقدر تشرفنا المرة دي تقدر تعتذر من الكارت أو تبلغنا عشان نرتبلك الميعاد الجاي 🦷';
          } else if (pCardUrl) {
            msg = 'أهلاً يا ' + pt.name + ' 👋 بنفكّرك إن عيادة Bendary Dental Clinic يوم ' + day.dayLabel +
              ' قربت ولسه ميعادك ما اتأكدش. افتح كارت المتابعة الخاص بك وثبّته على موبايلك عشان تحجز منه مباشرة: ' + pCardUrl +
              ' — ولو في أي ظروف ومش هتقدر تشرفنا المرة دي يا ريت تبلغنا عشان نرتبلك الميعاد الجاي 🦷';
          } else {
            msg = 'أهلاً يا ' + pt.name + ' 👋 بنفكّرك إن عيادة Bendary Dental Clinic يوم ' + day.dayLabel +
              ' قربت ولسه ميعادك ما اتأكدش. تقدر تختار ميعادك من هنا: ' + bUrl +
              (pt.is30 ? ' — وبرجاء اختيار «تركيب/فك تقويم» الجلسة دي عند الحجز.' : '.') +
              ' ولو في أي ظروف ومش هتقدر تشرفنا المرة دي يا ريت تبلغنا عشان نرتبلك الميعاد الجاي 🦷';
          }
          autoBendaryTasks.push({
            taskKey: taskKey,
            sheetRow: 0,
            patientRow: pt.row || 0,
            dateStr: day.dateStr,
            stage: 'w3',
            stageOrder: 3,
            name: pt.name,
            phone: pt.phone || '',
            waPhone: pt.waPhone || '',
            visitType: pt.visitType || '',
            is30: Boolean(pt.is30),
            taskType: '🔔 متابعة 3 أيام (لسه ما حجزش)',
            dateDisplay: day.dayLabel,
            isBookedForDay: false,
            done: isDone,
            portalToken: (pObj && pObj.portalToken) ? pObj.portalToken : '',
            message: msg,
            waUrl: pt.waPhone ? ('https://wa.me/' + pt.waPhone + '?text=' + encodeURIComponent(msg)) : ''
          });
        });
      } else if (day.daysFromNow >= 4 && day.daysFromNow <= 8) {
        pend.forEach(function(pt) {
          const pObj = pt.row ? patByRow[pt.row] : null;
          const taskKey = 'B|' + day.dateStr + '|w7|r' + pt.row;
          const isDone = Boolean(bendaryDoneMap[taskKey]);
          const hasActiveCard = Boolean(pObj && pObj.portalActivatedAt);
          const pCardUrl = (pObj && pObj.portalToken) ? buildVipPortalUrl_(pObj.portalToken) : '';
          let msg = '';
          if (hasActiveCard) {
            msg = 'أهلاً يا ' + pt.name + ' 👋 ميعاد متابعة التقويم يوم ' + day.dayLabel +
              ' في عيادة Bendary Dental Clinic. افتح كارت المتابعة على موبايلك واختار وأكّد ساعتك المناسبة بضغطة واحدة 🦷✨ (لو حجزت بالفعل برجاء تجاهل الرسالة)';
          } else if (pCardUrl) {
            msg = 'أهلاً يا ' + pt.name + ' 👋 ميعاد جلسة التقويم يوم ' + day.dayLabel +
              ' في عيادة Bendary Dental Clinic. افتح كارت المتابعة الخاص بك وثبّته على موبايلك عشان تحجز منه ميعادك مباشرة: ' + pCardUrl +
              ' (لو حجزت بالفعل برجاء تجاهل الرسالة)';
          } else {
            msg = buildApprovedBendaryMessage_(pt.name, 'تذكير حجز', Boolean(pt.is30), day.dateStr, todayStr, bendaryInfo, null);
          }
          autoBendaryTasks.push({
            taskKey: taskKey,
            sheetRow: 0,
            patientRow: pt.row || 0,
            dateStr: day.dateStr,
            stage: 'w7',
            stageOrder: 4,
            name: pt.name,
            phone: pt.phone || '',
            waPhone: pt.waPhone || '',
            visitType: pt.visitType || '',
            is30: Boolean(pt.is30),
            taskType: '📅 تذكير حجز (قبلها بأسبوع)',
            dateDisplay: day.dayLabel,
            isBookedForDay: false,
            done: isDone,
            portalToken: (pObj && pObj.portalToken) ? pObj.portalToken : '',
            message: msg,
            waUrl: pt.waPhone ? ('https://wa.me/' + pt.waPhone + '?text=' + encodeURIComponent(msg)) : ''
          });
        });
      }
      return;
    }

    // =========================================================================
    // 2) باقي الـ 8 عيادات (الـ 3 مراحل التلقائية لسكرتارية العيادات)
    // =========================================================================
    let stage = '';
    let stageOrder = 9;
    let stageTitle = '';
    let statusBadge = '';
    let badgeClass = 'b-amber';
    let msg1 = '';
    let msg2 = '';
    let msg3 = '';

    const pendGreens = pend.filter(function(p) { return !p.is30; });
    const pendReds = pend.filter(function(p) { return p.is30; });
    const confGreens = conf.filter(function(c) { return !c.is30; });
    const confReds = conf.filter(function(c) { return c.is30; });

    if (day.daysFromNow <= 1) {
      if (shiftFinishedToday) return;
      stage = 'w1';
      stageOrder = 1;
      stageTitle = '📋 المرحلة 3 — الكشف النهائي';
      statusBadge = day.daysFromNow === 0 ? '🚨 الكشف النهائي (النهارده!)' : '📋 الكشف النهائي (بكرة)';
      badgeClass = 'b-red';
      msg1 = v95_buildFinalRosterText_(day);
      if (pendGreens.length > 0) msg2 = v95_buildPatientTemplateMsg_(day.clinic, day.dayLabel, day.bookingUrl, false, true);
      if (pendReds.length > 0) msg3 = v95_buildPatientTemplateMsg_(day.clinic, day.dayLabel, day.bookingUrl, true, true);
    } else if (day.daysFromNow >= 2 && day.daysFromNow <= 3) {
      stage = 'w3';
      stageOrder = 2;
      stageTitle = '🔔 المرحلة 2 — متابعة مين حجز ومين محجزش';
      statusBadge = '🔔 متابعة 3 أيام (باقي ' + day.daysFromNow + ' أيام)';
      badgeClass = 'b-amber';

      msg1 = 'مساء الخير، متابعة عيادة ' + day.clinic + ' — يوم ' + day.dayLabel + ':\n\n';
      msg1 += '✅ الحالات اللي حجزت بالفعل (' + conf.length + '):\n';
      if (conf.length) {
        msg1 += conf.map(function(it, idx) {
          return (idx + 1) + '- ' + it.time + ' — ' + it.name + (it.is30 ? ' (🔴 30 د)' : ' (🟢 15 د)');
        }).join('\n');
      } else {
        msg1 += 'لا يوجد حجوزات حتى الآن';
      }

      if (pend.length) {
        msg1 += '\n\n⏳ الحالات اللي لسه ما حجزتش حتى الآن (' + pend.length + '):';
        if (pendGreens.length) {
          msg1 += '\n🟢 متابعة — 15 دقيقة (' + pendGreens.length + '):\n' +
            pendGreens.map(function(pt, i) { return (i + 1) + '- ' + pt.name; }).join('\n');
        }
        if (pendReds.length) {
          msg1 += '\n\n🔴 جلسة نص ساعة — تركيب/فك تقويم (' + pendReds.length + '):\n' +
            pendReds.map(function(pt, i) { return (i + 1) + '- ' + pt.name; }).join('\n');
        }
        msg1 += '\n\n⚠️ يا ريت تتواصلوا مع اللي لسه ما حجزوش عشان يلحقوا يحجزوا — ولو في أي حالة مش هتقدر تحضر المرة دي يا ريت نعرف منها شخصياً ونبلغنا عشان نلغي انتظارها أو نرتبلها الميعاد الجاي.';
        if (pendGreens.length > 0) msg2 = v95_buildPatientTemplateMsg_(day.clinic, day.dayLabel, day.bookingUrl, false, true);
        if (pendReds.length > 0) msg3 = v95_buildPatientTemplateMsg_(day.clinic, day.dayLabel, day.bookingUrl, true, true);
      } else {
        msg1 += '\n\n🎉 كل الحالات المستحقة حجزت بالفعل — لا توجد حالات متبقية بدون حجز!';
      }
    } else if (day.daysFromNow >= 4 && day.daysFromNow <= 8) {
      if (pend.length === 0) return;
      stage = 'w7';
      stageOrder = 3;
      stageTitle = '📅 المرحلة 1 — دعوة الحجز (قبلها بأسبوع)';
      statusBadge = '📅 قبلها بأسبوع (باقي ' + day.daysFromNow + ' أيام)';
      badgeClass = 'b-green';

      msg1 = 'مساء الخير، دول حالات التقويم المطلوب تذكيرهم لحجز يوم ' + day.dayLabel + ' في عيادة ' + day.clinic + ' (الإجمالي: ' + pend.length + ' حالة):\n\n';
      msg1 += '🟢 متابعة — 15 دقيقة (' + pendGreens.length + '):\n';
      msg1 += pendGreens.length ? pendGreens.map(function(pt, i) { return (i + 1) + '- ' + pt.name; }).join('\n') : 'لا يوجد';
      msg1 += '\n\n🔴 جلسة نص ساعة — تركيب/فك تقويم (' + pendReds.length + '):\n';
      msg1 += pendReds.length ? pendReds.map(function(pt, i) { return (i + 1) + '- ' + pt.name; }).join('\n') : 'لا يوجد';
      if (pendReds.length > 0) {
        msg1 += '\n\n⚠️ بلّغي مرضى القائمة الحمراء 🔴 يختاروا «تركيب/فك تقويم» الجلسة دي عند الحجز';
      }
      if (pendGreens.length > 0) msg2 = v95_buildPatientTemplateMsg_(day.clinic, day.dayLabel, day.bookingUrl, false, false);
      if (pendReds.length > 0) msg3 = v95_buildPatientTemplateMsg_(day.clinic, day.dayLabel, day.bookingUrl, true, false);
    } else {
      return;
    }

    const doneKey = day.clinic + '|' + day.dateStr + '|' + stage;
    const isDone = Boolean(clinicDoneMap[doneKey]);
    const waPhone = day.secretaryWa || '';

    const taskObj = {
      taskKey: doneKey,
      clinic: day.clinic,
      dateStr: day.dateStr,
      dayLabel: day.dayLabel,
      daysFromNow: day.daysFromNow,
      stage: stage,
      stageOrder: stageOrder,
      stageTitle: stageTitle,
      status: statusBadge,
      badgeClass: badgeClass,
      done: isDone,
      confirmedCount: conf.length,
      confirmedGreenCount: confGreens.length,
      confirmedRedCount: confReds.length,
      greenCount: pendGreens.length,
      redCount: pendReds.length,
      totalCount: stage === 'w1' ? conf.length : pend.length,
      waPhone: waPhone,
      bookingUrl: day.bookingUrl || '',
      msg1: msg1,
      msg2: msg2,
      msg3: msg3,
      wa1: msg1 ? ('https://wa.me/' + waPhone + '?text=' + encodeURIComponent(msg1)) : '',
      wa2: (pendGreens.length > 0 && msg2) ? ('https://wa.me/' + waPhone + '?text=' + encodeURIComponent(msg2)) : '',
      wa3: (pendReds.length > 0 && msg3) ? ('https://wa.me/' + waPhone + '?text=' + encodeURIComponent(msg3)) : '',
      pendingPatients: pend.map(function(pt) {
        return { row: pt.row, name: pt.name, is30: Boolean(pt.is30), isBooked: false };
      }),
      confirmedPatients: conf.filter(function(c) { return c.patientRow; }).map(function(c) {
        return { row: c.patientRow, name: c.name, time: c.time, is30: Boolean(c.is30), isBooked: true };
      })
    };

    if (isDone) autoSecretaryDone.push(taskObj);
    else autoSecretaryActive.push(taskObj);
  });

  const sortFn = function(a, b) {
    if (a.stageOrder !== b.stageOrder) return a.stageOrder - b.stageOrder;
    return String(a.dateStr || '').localeCompare(String(b.dateStr || ''));
  };
  autoSecretaryActive.sort(sortFn);
  autoSecretaryDone.sort(sortFn);
  autoBendaryTasks.sort(function(a, b) {
    if (a.done !== b.done) return a.done ? 1 : -1;
    if (a.stageOrder !== b.stageOrder) return a.stageOrder - b.stageOrder;
    return String(a.name || '').localeCompare(String(b.name || ''));
  });

  appData.secretaryTasks = autoSecretaryActive;
  appData.completedClinicStages = autoSecretaryDone;
  appData.bendaryFinalRosters = bendaryFinalRosters;
  if (hasBendaryUpcomingInWindow) {
    appData.bendaryTasks = autoBendaryTasks;
  }
}
// =========================================================================
// V10: محرك الحجز الذاتي داخل كارت المتابعة VIP Pass
//      (قاعدة 28 يوم الصارمة + استثناء الطوارئ + قفل السداد بإنستاباي +
//       تعديل/اعتذار متناسق 100% مع Cal.com + دخول المريض برقم الموبايل)
// =========================================================================
const V10_BOOKING_RULES_PROP = 'PATIENT_BOOKING_RULES_V10';
const V10_RESCHED_COUNT_PROP = 'PATIENT_RESCHED_COUNT_V10';
const V10_PAYMENT_PROOFS_PROP = 'PORTAL_PAYMENT_PROOFS_V10';

function v10_readAllBookingRules_() {
  return v103_readKvMapFromSheet_('BOOKING_RULE', V10_BOOKING_RULES_PROP);
}

function v10_saveAllBookingRules_(mapObj) {
  v103_saveKvMapToSheet_('BOOKING_RULE', mapObj || {}, V10_BOOKING_RULES_PROP);
}

function v10_clearEarlyOverride_(patientRow) {
  const rk = String(Number(patientRow) || '');
  if (!rk) return;
  const rules = v10_readAllBookingRules_();
  if (rules[rk] && rules[rk].earlyOverride && rules[rk].earlyOverride.active) {
    delete rules[rk].earlyOverride;
    if (!rules[rk].payLock || !rules[rk].payLock.active) delete rules[rk];
    v10_saveAllBookingRules_(rules);
  }
}

function v10_readAllPaymentProofs_() {
  return v103_readListFromSheet_('PAYMENT_PROOF', V10_PAYMENT_PROOFS_PROP);
}

function v10_saveAllPaymentProofs_(list) {
  v103_saveListToSheet_('PAYMENT_PROOF', (list || []).slice(0, 120), V10_PAYMENT_PROOFS_PROP);
}

function v10_readPendingPaymentProofs_() {
  return v10_readAllPaymentProofs_().filter(function(x) { return x && x.status === 'pending'; });
}

function v10_getPatientPendingPromises_(ss, patientRow) {
  const out = { totalAmount: 0, items: [] };
  try {
    const finSh = ss.getSheetByName(APP_CONFIG.FINANCE_SHEET);
    if (!finSh || finSh.getLastRow() < 2) return out;
    const cols = Math.min(Math.max(finSh.getLastColumn(), 12), 15);
    const rows = finSh.getRange(2, 1, finSh.getLastRow() - 1, cols).getValues();
    rows.forEach(function(r) {
      if (Number(r[2]) !== Number(patientRow)) return;
      const st = (cols >= 12 && String(r[11] || '').trim()) ? String(r[11]).trim() : 'مدفوع';
      if (st !== 'وعد بالدفع') return;
      const amt = Number(r[5]) || 0;
      out.totalAmount += amt;
      out.items.push({
        id: String(r[0] || '').trim(),
        date: toDateStr_(r[1]),
        amount: amt,
        note: String(r[10] || '').trim()
      });
    });
  } catch (e) {}
  return out;
}

function v10_getRescheduleCount_(patientRow, lastVisitStr) {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(V10_RESCHED_COUNT_PROP);
    const map = raw ? (JSON.parse(raw) || {}) : {};
    const k = String(patientRow) + '|' + String(lastVisitStr || 'init');
    return Number(map[k] && map[k].count) || 0;
  } catch (e) {
    return 0;
  }
}

function v10_incrementRescheduleCount_(patientRow, lastVisitStr) {
  try {
    const props = PropertiesService.getScriptProperties();
    const raw = props.getProperty(V10_RESCHED_COUNT_PROP);
    const map = raw ? (JSON.parse(raw) || {}) : {};
    const nowMs = Date.now();
    Object.keys(map).forEach(function(key) {
      if (!map[key] || Number(map[key].ts || 0) < nowMs - 60 * 86400000) delete map[key];
    });
    const k = String(patientRow) + '|' + String(lastVisitStr || 'init');
    const prev = (map[k] && Number(map[k].count)) || 0;
    map[k] = { count: prev + 1, ts: nowMs };
    props.setProperty(V10_RESCHED_COUNT_PROP, JSON.stringify(map));
  } catch (e) {}
}

function v10_findClinicDaysFromMap_(clinicName, clinicDaysMap) {
  if (!clinicName || !clinicDaysMap) return [];
  if (clinicDaysMap[clinicName] && clinicDaysMap[clinicName].length) return clinicDaysMap[clinicName];
  const low = String(clinicName).toLowerCase();
  const keys = Object.keys(clinicDaysMap);
  for (let i = 0; i < keys.length; i++) {
    if (keys[i].toLowerCase() === low) return clinicDaysMap[keys[i]] || [];
  }
  return [];
}

function v10_computeBookableSlotsForDay_(cal, calBundle, clinicName, dateStr, durationMin, excludeEventId, excludeStartMs, todayStr, nowMin) {
  const dur = Number(durationMin) >= 25 ? 30 : 15;
  const bounds = v88_cairoDayBounds_(dateStr);
  const events = cal ? cal.getEvents(bounds.start, bounds.end) : [];

  let workStartMin = 15 * 60;
  let workEndMin = 21 * 60;
  let hoursLabel = '3:00 م - 9:00 م';
  let hasClinicHeader = false;
  const busyIntervals = [];

  events.forEach(function(ev) {
    const title = ev.getTitle() || '';
    const st = ev.getStartTime();
    const en = ev.getEndTime();
    if (title.indexOf('عيادة ') === 0) {
      const evCl = detectClinic_(title, ev.getDescription() || '', ev.getLocation() || '');
      if (evCl === clinicName || !hasClinicHeader) {
        hasClinicHeader = true;
        const hrs = parseClinicHours_(title, ev.getDescription() || '');
        workStartMin = hrs.startMin;
        workEndMin = hrs.endMin;
        hoursLabel = hrs.label;
      }
      return;
    }
    if (excludeEventId && ev.getId() === excludeEventId && (!excludeStartMs || Math.abs(st.getTime() - excludeStartMs) < 60000)) {
      return;
    }
    const sMin = v93_dtToCairoMin_(st);
    const eMin = Math.max(sMin + 15, v93_dtToCairoMin_(en));
    busyIntervals.push({ startMin: sMin, endMin: eMin });
  });

  let openWindows = [{ startMin: workStartMin, endMin: workEndMin }];
  if (calBundle && calBundle.connected) {
    const calDay = resolveCalHoursForDate_(calBundle, clinicName, dateStr);
    if (calDay) {
      if (calDay.source === 'cal_unavailable' || !calDay.windows || !calDay.windows.length) {
        return { dateStr: dateStr, hoursLabel: calDay.label || 'مغلق', isFull: true, closedInCal: true, slots: [] };
      }
      openWindows = calDay.windows;
      hoursLabel = calDay.label || hoursLabel;
    }
  }

  // لا نسمح للمريض بالحجز قبل بداية الميعاد بأقل من 60 دقيقة لو اليوم هو النهارده
  const cutoffMin = (dateStr === todayStr) ? (nowMin + 60) : 0;
  const slots = [];
  const seen = {};

  openWindows.forEach(function(w) {
    const ws = Number(w.startMin);
    const we = Number(w.endMin);
    if (isNaN(ws) || isNaN(we) || we <= ws) return;
    for (let m = ws; m + dur <= we; m += 15) {
      if (seen[m]) continue;
      seen[m] = true;
      if (cutoffMin > 0 && m < cutoffMin) continue;
      const mEnd = m + dur;
      let clash = false;
      for (let i = 0; i < busyIntervals.length; i++) {
        if (m < busyIntervals[i].endMin && mEnd > busyIntervals[i].startMin) {
          clash = true;
          break;
        }
      }
      if (!clash) {
        slots.push({
          startMin: m,
          time24: v93_minToHHMM_(m),
          timeAr: formatMinArServer_(m)
        });
      }
    }
  });

  slots.sort(function(a, b) { return a.startMin - b.startMin; });
  return {
    dateStr: dateStr,
    hoursLabel: hoursLabel,
    isFull: slots.length === 0,
    closedInCal: false,
    slots: slots
  };
}

function v10_buildPortalBookingSummary_(ss, patientRow, pRowVals, todayStr, bookedSlotInfo, vipDesign, storeBundle) {
  const clinicName = String(pRowVals[2] || '').trim();
  const visitType = String(pRowVals[3] || '').trim();
  const lastVisit = toDateStr_(pRowVals[5]);
  const bookedDate = toDateStr_(pRowVals[6]);
  const status = String(pRowVals[7] || '').trim();
  const rawTargetDate = toDateStr_(pRowVals[9]);
  const rawNotes = String(pRowVals[13] || '').trim();

  const rulesAll = (storeBundle && storeBundle.rules) ? storeBundle.rules : v10_readAllBookingRules_();
  const pRule = rulesAll[String(patientRow)] || {};
  const earlyOverride = (pRule.earlyOverride && pRule.earlyOverride.active) ? pRule.earlyOverride : null;
  const payLock = (pRule.payLock && pRule.payLock.active) ? pRule.payLock : null;

  const isFinished = (status === 'منتهي' || status === 'متوقف');
  const isFrozen = isFrozenStatus_(status);
  const isRetainer = isRetainerStatus_(status);
  const isBookedNow = Boolean(bookedDate && bookedDate >= todayStr);

  // 1) تحديد مدة الجلسة المسموحة إجبارياً من السيرفر (لا يُخيَّر المريض أبداً)
  const durationMin = earlyOverride
    ? (Number(earlyOverride.durationMin) >= 25 ? 30 : 15)
    : (visitType.indexOf('30') !== -1 ? 30 : 15);
  const sessionLabel = earlyOverride
    ? ('🚨 جلسة طوارئ استثنائية (' + durationMin + ' دقيقة)')
    : (isRetainer
      ? '😁 متابعة المثبّت (15 دقيقة)'
      : (durationMin >= 25 ? '🔴 جلسة تركيب / فك تقويم (30 دقيقة)' : '🟢 متابعة تقويم (15 دقيقة)'));

  // 2) قاعدة الـ 28 يوم الصارمة (إلا في حالة استثناء الطوارئ من الدكتور)
  const clinicDaysMap = getClinicScheduleDaysMap_(false);
  let earliestAllowedDate = todayStr;
  if (earlyOverride) {
    earliestAllowedDate = todayStr;
  } else if (isRetainer) {
    const retTarget = computeEffectiveTargetDate_(status, lastVisit, rawTargetDate, rawNotes, clinicName, todayStr, clinicDaysMap);
    earliestAllowedDate = (retTarget && retTarget > todayStr) ? retTarget : todayStr;
  } else {
    const cycle28Date = lastVisit ? addDaysToDateStr_(lastVisit, APP_CONFIG.CYCLE_DAYS) : '';
    const effTarget = computeEffectiveTargetDate_(status, lastVisit, rawTargetDate, rawNotes, clinicName, todayStr, clinicDaysMap);
    let computed = cycle28Date || effTarget || todayStr;
    if (effTarget && effTarget > computed) computed = effTarget;
    earliestAllowedDate = computed > todayStr ? computed : todayStr;
  }

  let earliestAllowedArabic = '';
  if (earliestAllowedDate) {
    const ep = earliestAllowedDate.split('-');
    if (ep.length === 3) {
      earliestAllowedArabic = formatArabicDayDate_(new Date(Number(ep[0]), Number(ep[1]) - 1, Number(ep[2]), 12, 0, 0));
    }
  }

  const allClinicDates = v10_findClinicDaysFromMap_(clinicName, clinicDaysMap);
  const eligibleDates = allClinicDates.filter(function(d) { return d >= earliestAllowedDate && d >= todayStr; }).slice(0, 4);

  // 3) قفل السداد قبل الحجز (أوتوماتيك على وعود الدفع المعلّقة + اختياري من الدكتور)
  const promises = v10_getPatientPendingPromises_(ss, patientRow);
  const allProofs = (storeBundle && Array.isArray(storeBundle.proofs)) ? storeBundle.proofs : v10_readAllPaymentProofs_();
  const pendingProof = allProofs.find(function(pr) { return Number(pr.patientRow) === Number(patientRow) && pr.status === 'pending'; }) || null;
  const rejectedProof = allProofs.find(function(pr) { return Number(pr.patientRow) === Number(patientRow) && pr.status === 'rejected'; }) || null;

  let paymentBlocked = false;
  let paymentAmount = 0;
  let paymentReason = '';
  if (promises.totalAmount > 0) {
    paymentBlocked = true;
    paymentAmount = promises.totalAmount;
    paymentReason = 'دفعة معلّقة من الجلسة السابقة';
  }
  if (payLock) {
    paymentBlocked = true;
    if (Number(payLock.amount) > 0) paymentAmount = Math.max(paymentAmount, Number(payLock.amount));
    if (payLock.reason) paymentReason = payLock.reason;
  }

  // 4) سياسة تعديل الميعاد الذاتي (أكتر من 24 ساعة قبل الميعاد + حد أقصى مرتين لنفس الدورة)
  let canReschedule = false;
  let rescheduleLockedReason = '';
  const rescheduleCount = v10_getRescheduleCount_(patientRow, lastVisit);
  const maxReschedules = 2;

  if (isBookedNow) {
    let hoursLeft = 48;
    if (bookedSlotInfo && bookedSlotInfo.startMs) {
      hoursLeft = (Number(bookedSlotInfo.startMs) - Date.now()) / 3600000;
    } else if (bookedDate) {
      const bDt = v88_parseCairoDateTime_(bookedDate, '15:00');
      hoursLeft = (bDt.getTime() - Date.now()) / 3600000;
    }
    if (paymentBlocked) {
      rescheduleLockedReason = 'يُرجى تسوية الدفعة المستحقة أولاً لتعديل الموعد.';
    } else if (hoursLeft < 24) {
      rescheduleLockedReason = 'التعديل الذاتي متاح قبل الموعد بـ 24 ساعة على الأقل — تواصل مع العيادة للتعديل العاجل.';
    } else if (rescheduleCount >= maxReschedules) {
      rescheduleLockedReason = 'تم استخدام الحد الأقصى للتعديل الذاتي (مرتين لهذه الجلسة) — تواصل مع العيادة لأي تغيير إضافي.';
    } else {
      canReschedule = true;
    }
  }

  return {
    canBookSelf: Boolean(!isFinished && !isFrozen && !isBookedNow && !paymentBlocked),
    isFinished: isFinished,
    isFrozen: isFrozen,
    durationMin: durationMin,
    sessionLabel: sessionLabel,
    earlyOverride: earlyOverride,
    earliestAllowedDate: earliestAllowedDate,
    earliestAllowedArabic: earliestAllowedArabic,
    eligibleDatesCount: eligibleDates.length,
    nextEligibleDateArabic: eligibleDates.length ? (function(ds) {
      const p = ds.split('-');
      return formatArabicDayDate_(new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 12, 0, 0));
    })(eligibleDates[0]) : '',
    paymentBlocked: paymentBlocked,
    paymentAmount: paymentAmount,
    paymentReason: paymentReason,
    instaPayHandle: (vipDesign && vipDesign.instaPayHandle) ? String(vipDesign.instaPayHandle).trim() : '',
    pendingProof: pendingProof ? { id: pendingProof.id, amount: pendingProof.amount, dateDisplay: pendingProof.dateDisplay } : null,
    rejectedProofNote: (!pendingProof && rejectedProof) ? (rejectedProof.rejectReason || '') : '',
    canReschedule: canReschedule,
    rescheduleLockedReason: rescheduleLockedReason,
    rescheduleCount: rescheduleCount,
    maxReschedules: maxReschedules,
    canApologize: Boolean(!isFinished && !isFrozen && (!isBookedNow || canReschedule)),
    profileStatus: v10_computeProfileStatus_(patientRow, pRowVals)
  };
}

function getPortalBookingOptions(token) {
  const cleanTk = String(token || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('لم يتم العثور على ملف المريض');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const r = pSheet.getRange(patientRow, 1, 1, 18).getValues()[0];
  const name = String(r[0] || '').trim();
  const phone = String(r[1] || '').replace(/^'/, '').trim();
  const clinicName = String(r[2] || '').trim();
  const bookedDate = toDateStr_(r[6]);
  const now = new Date();
  const todayStr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy-MM-dd');
  const nowMin = v93_dtToCairoMin_(now);
  const vipDesign = getVipDesignConfig_(ss, false);
  const isBookedNow = Boolean(bookedDate && bookedDate >= todayStr);
  const bookedSlotInfo = isBookedNow ? findPatientBookedTimeOnCalendar_(name, phone, bookedDate) : null;

  const summary = v10_buildPortalBookingSummary_(ss, patientRow, r, todayStr, bookedSlotInfo, vipDesign);
  if (summary.isFinished || summary.isFrozen) {
    return { ok: true, blocked: true, reason: summary.isFrozen ? 'ملفك في وضع التجميد المؤقت حالياً.' : 'علاجك منتهي حالياً.', summary: summary, days: [] };
  }
  if (summary.paymentBlocked) {
    return { ok: true, blocked: true, paymentBlocked: true, reason: 'يُرجى تسوية المستحق أولاً لفتح الحجز.', summary: summary, days: [] };
  }
  if (isBookedNow && !summary.canReschedule) {
    return { ok: true, blocked: true, reason: summary.rescheduleLockedReason, summary: summary, days: [] };
  }

  const clinicDaysMap = getClinicScheduleDaysMap_(false);
  const allClinicDates = v10_findClinicDaysFromMap_(clinicName, clinicDaysMap);
  const eligibleDates = allClinicDates.filter(function(d) {
    return d >= summary.earliestAllowedDate && d >= todayStr;
  }).slice(0, 3);

  const cal = getClinicsCalendar_();
  const clinics = readClinicsQuickForCal_(ss);
  let calBundle = null;
  try { calBundle = fetchCalAvailabilityBundle_(clinics, false, false); } catch (e) {}

  const excludeEventId = (isBookedNow && bookedSlotInfo) ? bookedSlotInfo.eventId : '';
  const excludeStartMs = (isBookedNow && bookedSlotInfo) ? bookedSlotInfo.startMs : 0;

  const days = [];
  eligibleDates.forEach(function(dStr) {
    const dp = dStr.split('-');
    const dayLabel = formatArabicDayDate_(new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]), 12, 0, 0));
    const slotRes = v10_computeBookableSlotsForDay_(
      cal, calBundle, clinicName, dStr, summary.durationMin,
      (dStr === bookedDate ? excludeEventId : ''),
      (dStr === bookedDate ? excludeStartMs : 0),
      todayStr, nowMin
    );
    if (slotRes.closedInCal) return;
    days.push({
      dateStr: dStr,
      dayLabel: dayLabel,
      hoursLabel: slotRes.hoursLabel,
      isFull: slotRes.isFull,
      slots: slotRes.slots
    });
  });

  return {
    ok: true,
    blocked: false,
    isReschedule: isBookedNow,
    clinic: clinicName,
    summary: summary,
    days: days
  };
}

function submitPortalBooking(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const dateStr = String(p.dateStr || '').trim();
  const startTime = String(p.startTime || '').trim();
  if (!cleanTk || !dateStr || !startTime) throw new Error('بيانات الحجز غير مكتملة');

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) throw new Error('النظام مشغول حالياً — حاول مرة أخرى بعد ثوانٍ.');

  try {
    const ss = getSS_();
    const patientRow = resolvePatientRowByToken_(ss, cleanTk);
    if (!patientRow) throw new Error('رابط الكارت غير صالح');

    const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
    const r = pSheet.getRange(patientRow, 1, 1, 18).getValues()[0];
    const name = String(r[0] || '').trim();
    const phone = String(r[1] || '').replace(/^'/, '').trim();
    const clinicName = String(r[2] || '').trim();
    const lastVisit = toDateStr_(r[5]);
    const bookedDate = toDateStr_(r[6]);
    const now = new Date();
    const todayStr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy-MM-dd');
    const nowMin = v93_dtToCairoMin_(now);
    const vipDesign = getVipDesignConfig_(ss, false);
    const isBookedNow = Boolean(bookedDate && bookedDate >= todayStr);
    const bookedSlotInfo = isBookedNow ? findPatientBookedTimeOnCalendar_(name, phone, bookedDate) : null;

    const summary = v10_buildPortalBookingSummary_(ss, patientRow, r, todayStr, bookedSlotInfo, vipDesign);
    if (summary.isFinished || summary.isFrozen) throw new Error('الحجز غير متاح لملفك حالياً.');
    if (summary.paymentBlocked) throw new Error('يُرجى تسوية المبلغ المستحق وتأكيده أولاً قبل الحجز.');
    if (isBookedNow && !summary.canReschedule) throw new Error(summary.rescheduleLockedReason || 'لا يمكن تعديل الموعد حالياً.');

    // التحقق الصارم على السيرفر: اليوم لازم يكون من أيام عيادة المريض و >= earliestAllowedDate (28 يوم)
    const clinicDaysMap = getClinicScheduleDaysMap_(false);
    const allClinicDates = v10_findClinicDaysFromMap_(clinicName, clinicDaysMap);
    if (dateStr < summary.earliestAllowedDate || dateStr < todayStr) {
      throw new Error('الموعد المختار قبل ميعاد المتابعة المسموح (' + (summary.earliestAllowedArabic || summary.earliestAllowedDate) + ').');
    }
    if (allClinicDates.length && allClinicDates.indexOf(dateStr) === -1) {
      throw new Error('هذا اليوم غير مجدول لعيادتك (' + clinicName + ').');
    }

    // التحقق من توفر الساعة فعلياً داخل ساعات العيادة وخلوّها من التداخل
    const cal = getClinicsCalendar_();
    const clinics = readClinicsQuickForCal_(ss);
    let calBundle = null;
    try { calBundle = fetchCalAvailabilityBundle_(clinics, false, false); } catch (e) {}
    const dayCheck = v10_computeBookableSlotsForDay_(
      cal, calBundle, clinicName, dateStr, summary.durationMin,
      (isBookedNow && dateStr === bookedDate && bookedSlotInfo) ? bookedSlotInfo.eventId : '',
      (isBookedNow && dateStr === bookedDate && bookedSlotInfo) ? bookedSlotInfo.startMs : 0,
      todayStr, nowMin
    );
    const slotValid = dayCheck.slots.some(function(sl) { return sl.time24 === startTime; });
    if (!slotValid) {
      throw new Error('عذراً، هذه الساعة تم حجزها للتو — يرجى اختيار ساعة أخرى متاحة.');
    }

    const res = v88_bookPatientDirect_({
      row: patientRow,
      date: dateStr,
      startTime: startTime,
      durationMin: summary.durationMin,
      forceOverride: false,
      isReschedule: isBookedNow,
      sourceEventId: (isBookedNow && bookedSlotInfo) ? bookedSlotInfo.eventId : '',
      sourceStartMs: (isBookedNow && bookedSlotInfo) ? bookedSlotInfo.startMs : 0,
      oldDateFallback: bookedDate,
      stepNote: isBookedNow ? 'تعديل ذاتي من كارت المتابعة' : (summary.earlyOverride ? 'حجز طوارئ من كارت المتابعة' : 'حجز ذاتي من كارت المتابعة')
    });

    if (res && res.conflict) {
      throw new Error('عذراً، هذه الساعة تم حجزها للتو — يرجى اختيار ساعة أخرى.');
    }

    if (summary.earlyOverride) {
      v10_clearEarlyOverride_(patientRow);
    }
    if (isBookedNow) {
      v10_incrementRescheduleCount_(patientRow, lastVisit);
    }
    invalidateAppDataCache_();

    return {
      ok: true,
      isReschedule: isBookedNow,
      dayLabel: res.dayLabel,
      timeDisplay: res.timeDisplay,
      durationMin: summary.durationMin,
      message: isBookedNow
        ? ('✅ تم تعديل ميعادك بنجاح إلى ' + res.dayLabel + ' الساعة ' + res.timeDisplay + '!')
        : ('🎉 تم تأكيد حجزك بنجاح يوم ' + res.dayLabel + ' الساعة ' + res.timeDisplay + '!')
    };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function submitPortalApology(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('ملف المريض غير موجود');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const r = pSheet.getRange(patientRow, 1, 1, 18).getValues()[0];
  const name = String(r[0] || '').trim();
  const phone = String(r[1] || '').replace(/^'/, '').trim();
  const bookedDate = toDateStr_(r[6]);
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const isBookedNow = Boolean(bookedDate && bookedDate >= todayStr);

  if (isBookedNow) {
    const bookedSlotInfo = findPatientBookedTimeOnCalendar_(name, phone, bookedDate);
    let hoursLeft = 48;
    if (bookedSlotInfo && bookedSlotInfo.startMs) {
      hoursLeft = (Number(bookedSlotInfo.startMs) - Date.now()) / 3600000;
    }
    if (hoursLeft < 24) {
      throw new Error('باقي أقل من 24 ساعة على الموعد — يُرجى إبلاغ العيادة عبر واتساب مباشرة.');
    }
  }

  const skipDate = isBookedNow ? bookedDate : (toDateStr_(r[9]) || todayStr);
  const reason = String(p.reason || 'اعتذار ذاتي من كارت المتابعة').trim().slice(0, 60);
  const defRes = deferPatientVisit({
    row: patientRow,
    skipDateStr: skipDate,
    reason: reason,
    cancelBooked: true
  });
  try {
    v103_logApologyEntry_(patientRow, name, String(r[2] || '').trim(), skipDate, defRes.nextDate || '', reason, 'المريض (من الكارت)', Boolean(defRes.calDeleted > 0));
  } catch (e) {}
  return {
    ok: true,
    nextLabel: defRes.nextLabel,
    message: '✅ تم تسجيل اعتذارك وإلغاء الميعاد — تم ترحيل متابعتك للعيادة القادمة (' + defRes.nextLabel + ').'
  };
}

function submitPortalWaitlist(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const dateStr = String(p.dateStr || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('ملف المريض غير موجود');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const r = pSheet.getRange(patientRow, 1, 1, 5).getValues()[0];
  const name = String(r[0] || '').trim();
  const phone = String(r[1] || '').replace(/^'/, '').trim();
  const clinic = String(r[2] || '').trim();
  const visitType = String(r[3] || '🟢 متابعة (15 د)').trim();

  addToWaitlist({
    name: name,
    phone: phone,
    clinic: clinic,
    visitType: visitType,
    reason: 'طلب من كارت المتابعة (يوم مكتمل ' + dateStr + ')',
    patientRow: patientRow
  });
  invalidateAppDataCache_();
  return { ok: true, message: '🔔 تم تسجيلك في قائمة الانتظار ليوم ' + dateStr + ' — هنبلّغك فوراً لو فضيت خانة!' };
}

function submitPortalPaymentProof(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  const photoB64 = String(p.photoBase64 || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');
  if (!photoB64) throw new Error('يرجى إرفاق صورة إيصال التحويل أولاً');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('ملف المريض غير موجود');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const r = pSheet.getRange(patientRow, 1, 1, 4).getValues()[0];
  const name = String(r[0] || '').trim();
  const phone = String(r[1] || '').replace(/^'/, '').trim();
  const clinic = String(r[2] || '').trim();
  const amount = Math.max(0, Number(p.amount) || 0);
  const note = String(p.note || '').trim().slice(0, 140);

  const saved = saveBase64PhotoToDrive_(clinic, name, 'InstaPayProof', photoB64, p.photoMime || 'image/jpeg');
  const fileId = saved && saved.fileId ? saved.fileId : '';
  const now = new Date();
  const dateDisplay = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy/MM/dd HH:mm');
  const id = 'PP_' + now.getTime();

  const list = v10_readAllPaymentProofs_().filter(function(x) {
    return !(Number(x.patientRow) === Number(patientRow) && x.status === 'pending');
  });
  list.unshift({
    id: id,
    patientRow: patientRow,
    name: name,
    phone: phone,
    waPhone: normalizePhoneForWa_(phone),
    clinic: clinic,
    amount: amount,
    note: note,
    fileId: fileId,
    photoThumb: fileId ? ('https://drive.google.com/thumbnail?id=' + fileId + '&sz=w400') : '',
    photoView: fileId ? ('https://drive.google.com/file/d/' + fileId + '/view') : '',
    dateDisplay: dateDisplay,
    status: 'pending'
  });
  v10_saveAllPaymentProofs_(list);
  invalidateAppDataCache_();

  return {
    ok: true,
    id: id,
    message: '✅ تم استلام صورة التحويل بنجاح — سيتم مراجعتها وفتح الحجز لحضرتك في أقرب وقت ✨'
  };
}

function lookupPatientPortalByPhone(phoneRaw) {
  const norm = normalizePhoneForWa_(String(phoneRaw || '').replace(/[٠-٩]/g, function(d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }));
  if (!norm || norm.length < 10) {
    throw new Error('يرجى كتابة رقم الموبايل المسجل بالعيادة كاملاً (11 رقم).');
  }
  const tail9 = norm.slice(-9);

  // حماية ضد التخمين العشوائي (Rate Limiting عبر CacheService)
  const cache = CacheService.getScriptCache();
  const rlKey = 'V10_PHONE_LOOKUP_RL';
  let hits = Number(cache.get(rlKey) || '0') || 0;
  if (hits >= 35) {
    throw new Error('محاولات كثيرة جداً — يرجى المحاولة مرة أخرى بعد 10 دقائق.');
  }
  cache.put(rlKey, String(hits + 1), 600);

  const ss = getSS_();
  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!pSheet || pSheet.getLastRow() < 2) throw new Error('لم يتم العثور على هذا الرقم في سجل العيادات.');

  const rows = pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 8).getValues();
  const matches = [];
  for (let i = 0; i < rows.length; i++) {
    const rPhone = normalizePhoneForWa_(String(rows[i][1] || ''));
    if (rPhone.length >= 9 && rPhone.slice(-9) === tail9) {
      const name = String(rows[i][0] || '').trim();
      const clinic = String(rows[i][2] || '').trim();
      const status = String(rows[i][7] || '').trim();
      if (!name) continue;
      matches.push({
        row: i + 2,
        name: name,
        clinic: clinic.replace(' Dental Clinic', ''),
        status: status,
        isActive: (status === 'نشط' || isRetainerStatus_(status))
      });
    }
  }
  if (!matches.length) {
    throw new Error('لم يتم العثور على ملف متابعة مرتبط بهذا الرقم — إذا كنت مريضاً جديداً لأول مرة يمكنك حجز كشفك مباشرة.');
  }

  // ترتيب النشطين أولاً
  matches.sort(function(a, b) {
    if (a.isActive !== b.isActive) return a.isActive ? -1 : 1;
    return a.name.localeCompare(b.name);
  });

  // إذا كان هناك مريض واحد فقط: نفتح كارته مباشرة
  if (matches.length === 1) {
    const tokRes = getOrCreatePatientPortalToken(matches[0].row);
    return { ok: true, multiple: false, token: tokRes.token };
  }

  // V10.3: دعم الأخين / الأبناء المسجلين على رقم موبايل واحد!
  const profiles = matches.map(function(m) {
    const tokRes = getOrCreatePatientPortalToken(m.row);
    return {
      name: m.name,
      clinic: m.clinic,
      status: m.status,
      token: tokRes.token
    };
  });
  return { ok: true, multiple: true, profiles: profiles };
}

function setPatientBookingRules(payload) {
  const p = payload || {};
  const row = Number(p.row);
  if (!row || row < 2) throw new Error('صف المريض غير صالح');

  const rules = v10_readAllBookingRules_();
  const rk = String(row);
  if (!rules[rk]) rules[rk] = {};
  const todayStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');

  if (p.earlyOverride !== undefined) {
    if (p.earlyOverride && p.earlyOverride.active) {
      rules[rk].earlyOverride = {
        active: true,
        durationMin: Number(p.earlyOverride.durationMin) >= 25 ? 30 : 15,
        reason: String(p.earlyOverride.reason || 'طوارئ / استثناء من الدكتور').trim().slice(0, 80),
        grantedAt: todayStr
      };
    } else {
      delete rules[rk].earlyOverride;
    }
  }

  if (p.payLock !== undefined) {
    if (p.payLock && p.payLock.active) {
      rules[rk].payLock = {
        active: true,
        amount: Math.max(0, Number(p.payLock.amount) || 0),
        reason: String(p.payLock.reason || 'دفعة مستحقة قبل تأكيد الموعد القادم').trim().slice(0, 100),
        setAt: todayStr
      };
    } else {
      delete rules[rk].payLock;
    }
  }

  if (!rules[rk].earlyOverride && !rules[rk].payLock) delete rules[rk];
  v10_saveAllBookingRules_(rules);
  invalidateAppDataCache_();

  return {
    ok: true,
    rules: rules[rk] || null,
    message: '✅ تم تحديث قواعد الحجز في كارت المريض بنجاح!'
  };
}

function reviewPortalPaymentProof(payload) {
  const p = payload || {};
  const proofId = String(p.proofId || '').trim();
  const approve = Boolean(p.approve);
  const rejectReason = String(p.rejectReason || 'لم يتم التأكد من التحويل — يرجى إعادة إرسال صورة واضحة').trim().slice(0, 120);
  if (!proofId) throw new Error('معرّف الإيصال غير صالح');

  const list = v10_readAllPaymentProofs_();
  const target = list.find(function(x) { return x && x.id === proofId; });
  if (!target) throw new Error('لم يتم العثور على الإيصال');

  const ss = getSS_();
  const patientRow = Number(target.patientRow) || 0;

  if (approve) {
    target.status = 'approved';
    target.reviewedAt = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd HH:mm');

    // 1) تأكيد أي وعود دفع معلّقة لهذا المريض تلقائياً في شيت الحسابات
    const promises = v10_getPatientPendingPromises_(ss, patientRow);
    promises.items.forEach(function(pr) {
      try {
        confirmPendingPayment({ id: pr.id, method: 'إنستاباي', collectedBy: 'حسابي (الدكتور)' });
      } catch (e) {}
    });

    // 2) فتح قفل السداد اليدوي من كارت المريض فوراً
    const rules = v10_readAllBookingRules_();
    const rk = String(patientRow);
    if (rules[rk] && rules[rk].payLock) {
      delete rules[rk].payLock;
      if (!rules[rk].earlyOverride) delete rules[rk];
      v10_saveAllBookingRules_(rules);
    }
  } else {
    target.status = 'rejected';
    target.rejectReason = rejectReason;
    target.reviewedAt = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy/MM/dd HH:mm');
  }

  v10_saveAllPaymentProofs_(list);
  invalidateAppDataCache_();

  return {
    ok: true,
    message: approve
      ? ('✅ تم تأكيد استلام التحويل من ' + target.name + ' وفتح الحجز في كارت المتابعة فوراً!')
      : ('❌ تم رفض الإيصال وإشعار ' + target.name + ' داخل الكارت.')
  };
}
// =========================================================================
// V10.1: استكمال بيانات المريض لمرة واحدة فقط (الاسم / الموبايل / الإيميل)
//        إذا كانت مسجلة بالفعل في سجل المرضى لا يُطلب إدخالها أبداً!
// =========================================================================
const V10_PROFILE_SKIPS_PROP = 'PORTAL_PROFILE_SKIPS_V10';

function v10_readProfileSkips_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(V10_PROFILE_SKIPS_PROP);
    return raw ? (JSON.parse(raw) || {}) : {};
  } catch (e) {
    return {};
  }
}

function v10_markEmailSkipped_(patientRow) {
  try {
    const map = v10_readProfileSkips_();
    map[String(Number(patientRow) || '')] = true;
    PropertiesService.getScriptProperties().setProperty(V10_PROFILE_SKIPS_PROP, JSON.stringify(map));
  } catch (e) {}
}

function v10_computeProfileStatus_(patientRow, pRowVals) {
  const name = String(pRowVals[0] || '').trim();
  const phone = String(pRowVals[1] || '').replace(/^'/, '').trim();
  const email = String(pRowVals[4] || '').trim();

  const normPhone = normalizePhoneForWa_(phone);
  const missingName = (name.length < 2);
  const missingPhone = (normPhone.length < 10);
  const isRealEmail = Boolean(email && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) && email.indexOf('+p') === -1);
  const skips = v10_readProfileSkips_();
  const emailSkipped = Boolean(skips[String(Number(patientRow) || '')]);
  const missingEmail = (!isRealEmail && !emailSkipped);

  return {
    name: name,
    phone: phone,
    email: isRealEmail ? email : '',
    missingName: missingName,
    missingPhone: missingPhone,
    missingEmail: missingEmail,
    needsCompletion: Boolean(missingName || missingPhone || missingEmail)
  };
}

function savePortalPatientProfile(payload) {
  const p = payload || {};
  const cleanTk = String(p.token || '').trim();
  if (!cleanTk) throw new Error('رمز الكارت غير صالح');

  const ss = getSS_();
  const patientRow = resolvePatientRowByToken_(ss, cleanTk);
  if (!patientRow) throw new Error('لم يتم العثور على ملف المريض');

  const pSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  const curVals = pSheet.getRange(patientRow, 1, 1, 5).getValues()[0];
  const curStatus = v10_computeProfileStatus_(patientRow, curVals);

  if (curStatus.missingName) {
    const newName = String(p.name || '').trim().slice(0, 80);
    if (newName.length < 2) throw new Error('يرجى كتابة الاسم بشكل صحيح.');
    pSheet.getRange(patientRow, 1).setValue(newName);
  }

  if (curStatus.missingPhone) {
    const rawPhone = String(p.phone || '').replace(/[٠-٩]/g, function(d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }).trim();
    const normWa = normalizePhoneForWa_(rawPhone);
    if (!normWa || normWa.length < 10) {
      throw new Error('يرجى كتابة رقم الموبايل بشكل صحيح (11 رقم).');
    }
    const cleanLocal = (normWa.indexOf('201') === 0 && normWa.length === 12) ? ('0' + normWa.slice(2)) : rawPhone;
    pSheet.getRange(patientRow, 2).setNumberFormat('@').setValue(cleanLocal);
  }

  if (curStatus.missingEmail) {
    if (p.skipEmail) {
      v10_markEmailSkipped_(patientRow);
    } else {
      const cleanEmail = String(p.email || '').trim().toLowerCase();
      if (!cleanEmail || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(cleanEmail)) {
        throw new Error('يرجى كتابة بريد إلكتروني صحيح (أو الضغط على تخطي إذا لم يكن لديك إيميل).');
      }
      pSheet.getRange(patientRow, 5).setValue(cleanEmail);
    }
  }

  SpreadsheetApp.flush();
  invalidateAppDataCache_();

  const updatedVals = pSheet.getRange(patientRow, 1, 1, 5).getValues()[0];
  return {
    ok: true,
    profileStatus: v10_computeProfileStatus_(patientRow, updatedVals),
    message: '✅ تم حفظ بياناتك بنجاح — مش هتحتاج تدخلها تاني!'
  };
}
// =========================================================================
// V10.2: لوحة الريسبشن المباشرة لكل عيادة (Live Clinic Desk — ?desk=TOKEN)
//        معزولة 100% لكل عيادة: ساعات الشفت + وقت الشغل الفعلي + مين حجز +
//        مين لسه ما حجزش (مع الموبايل وزر واتساب) + تسجيل اعتذار فوري
// =========================================================================
const V102_DESK_TOKENS_PROP = 'CLINIC_DESK_TOKENS_V102';

function v102_readDeskTokens_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty(V102_DESK_TOKENS_PROP);
    return raw ? (JSON.parse(raw) || {}) : {};
  } catch (e) {
    return {};
  }
}

function v102_saveDeskTokens_(mapObj) {
  try {
    PropertiesService.getScriptProperties().setProperty(V102_DESK_TOKENS_PROP, JSON.stringify(mapObj || {}));
  } catch (e) {}
}

function v102_generateDeskToken_() {
  return 'dk_' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
}

function v102_buildDeskUrl_(token) {
  const tk = String(token || '').trim();
  if (!tk) return '';
  const base = String(APP_CONFIG.VIP_PORTAL_BASE_URL || 'https://drmahmoudazmy.github.io/').trim();
  const sep = base.indexOf('?') !== -1 ? '&' : '?';
  return base + sep + 'desk=' + encodeURIComponent(tk);
}

function v102_attachDeskTokensToClinics_(clinics) {
  if (!Array.isArray(clinics) || !clinics.length) return;
  const map = v102_readDeskTokens_();
  let changed = false;
  clinics.forEach(function(c) {
    if (!c || !c.name) return;
    if (!map[c.name]) {
      map[c.name] = v102_generateDeskToken_();
      changed = true;
    }
    c.deskToken = map[c.name];
    c.deskUrl = v102_buildDeskUrl_(map[c.name]);
  });
  if (changed) v102_saveDeskTokens_(map);
}

function v102_resolveClinicByDeskToken_(token) {
  const cleanTk = String(token || '').trim();
  if (!cleanTk || cleanTk.length < 8) return '';
  const map = v102_readDeskTokens_();
  const keys = Object.keys(map);
  for (let i = 0; i < keys.length; i++) {
    if (String(map[keys[i]] || '').trim() === cleanTk) {
      return keys[i];
    }
  }
  return '';
}

function regenerateClinicDeskToken(clinicName) {
  const cname = String(clinicName || '').trim();
  if (!cname) throw new Error('اسم العيادة مطلوب');
  const map = v102_readDeskTokens_();
  const newTok = v102_generateDeskToken_();
  map[cname] = newTok;
  v102_saveDeskTokens_(map);
  invalidateAppDataCache_();
  return {
    ok: true,
    clinic: cname,
    deskToken: newTok,
    deskUrl: v102_buildDeskUrl_(newTok),
    message: '✅ تم تحديث رابط لوحة عيادة ' + cname.replace(' Dental Clinic', '') + ' وإلغاء الرابط القديم فوراً!'
  };
}

function getClinicDeskData(token) {
  const clinicName = v102_resolveClinicByDeskToken_(token);
  if (!clinicName) {
    throw new Error('رابط لوحة العيادة غير صالح أو تم تحديثه — يرجى التواصل مع د. محمود للحصول على الرابط الجديد.');
  }

  const ss = getSS_();
  const cal = getClinicsCalendar_();
  const now = new Date();
  const todayStr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy-MM-dd');
  const nowMin = v93_dtToCairoMin_(now);
  const lastUpdatedAr = Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy/MM/dd hh:mm a').replace('AM', 'ص').replace('PM', 'م');
  const endScanStr = addDaysToDateStr_(todayStr, 30);

  // 1) بيانات العيادة فقط (من تبويب العيادات والروابط)
  let area = '';
  let bookingUrl = normalizeToNewSiteUrl_('', clinicName);
  let mapsUrl = '';
  let calNewUrl = '';
  const clinicsSheet = ss.getSheetByName(APP_CONFIG.CLINICS_SHEET);
  const allClinicsQuick = readClinicsQuickForCal_(ss);
  if (clinicsSheet && clinicsSheet.getLastRow() >= 2) {
    const cRows = clinicsSheet.getRange(2, 1, clinicsSheet.getLastRow() - 1, 9).getValues();
    for (let i = 0; i < cRows.length; i++) {
      if (String(cRows[i][0] || '').trim() === clinicName) {
        area = String(cRows[i][1] || '').trim();
        calNewUrl = String(cRows[i][3] || '').trim();
        mapsUrl = String(cRows[i][4] || '').trim();
        bookingUrl = normalizeToNewSiteUrl_(cRows[i][5], clinicName) || bookingUrl;
        break;
      }
    }
  }

  let calBundle = null;
  try { calBundle = fetchCalAvailabilityBundle_(allClinicsQuick, false, false); } catch (e) {}

  // 2) قراءة مرضى هذه العيادة فقط (عزل تام عن باقي العيادات — بدون أي بيانات مالية أو ملاحظات إكلينيكية)
  const portalMeta = readAllPortalMeta_(ss);
  const portalTokensByRow = portalMeta.tokensByRow || {};
  const portalActivatedByRow = portalMeta.activatedByRow || {};
  const clinicDaysMap = getClinicScheduleDaysMap_(false);

  const clinicPatients = [];
  const patByPhoneTail = {};
  const patByEmail = {};
  const patByNormName = {};

  const patientsSheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (patientsSheet && patientsSheet.getLastRow() >= 2) {
    const pRows = patientsSheet.getRange(2, 1, patientsSheet.getLastRow() - 1, 14).getValues();
    pRows.forEach(function(r, idx) {
      const pClinic = String(r[2] || '').trim();
      if (pClinic !== clinicName) return;
      const name = String(r[0] || '').trim();
      if (!name) return;
      const rowNum = idx + 2;
      const phone = String(r[1] || '').replace(/^'/, '').trim();
      const waPhone = normalizePhoneForWa_(phone);
      const visitType = String(r[3] || '').trim();
      const email = String(r[4] || '').trim().toLowerCase();
      const lastVisit = toDateStr_(r[5]);
      const bookedDate = toDateStr_(r[6]);
      const status = String(r[7] || '').trim();
      const rawNotes = String(r[13] || '').trim();
      const targetDate = computeEffectiveTargetDate_(status, lastVisit, toDateStr_(r[9]), rawNotes, clinicName, todayStr, clinicDaysMap);

      const pObj = {
        row: rowNum,
        name: name,
        phone: phone,
        waPhone: waPhone,
        email: email,
        is30: visitType.indexOf('30') !== -1,
        status: status,
        bookedDate: bookedDate,
        targetDate: targetDate,
        portalToken: portalTokensByRow[rowNum] || '',
        portalActivatedAt: portalActivatedByRow[rowNum] || ''
      };
      clinicPatients.push(pObj);
      if (waPhone.length >= 9 && !patByPhoneTail[waPhone.slice(-9)]) {
        patByPhoneTail[waPhone.slice(-9)] = pObj;
      }
      if (email && !patByEmail[email]) patByEmail[email] = pObj;
      const nn = normalizeName_(name);
      if (nn && !patByNormName[nn]) patByNormName[nn] = pObj;
    });
  }

  function matchClinicPatient_(title, desc) {
    const descStr = String(desc || '');
    const titleStr = String(title || '');
    const labeledPhone = descStr.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
    if (labeledPhone) {
      const pn = normalizePhoneForWa_(labeledPhone[1]);
      if (pn.length >= 9 && patByPhoneTail[pn.slice(-9)]) return patByPhoneTail[pn.slice(-9)];
    }
    const standPhone = (titleStr + ' ' + descStr).match(/(?:^|[^\d])(?:\+?20|0)?(1[0125]\d{8})(?:[^\d]|$)/);
    if (standPhone && patByPhoneTail[standPhone[1].slice(-9)]) return patByPhoneTail[standPhone[1].slice(-9)];
    const emMatch = descStr.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
    if (emMatch && patByEmail[emMatch[0].toLowerCase()]) return patByEmail[emMatch[0].toLowerCase()];
    const gName = normalizeName_(extractGuestName_(titleStr, descStr));
    if (gName && patByNormName[gName]) return patByNormName[gName];
    const tNorm = normalizeName_(titleStr);
    if (tNorm && patByNormName[tNorm]) return patByNormName[tNorm];
    return null;
  }

  // 3) قراءة أيام هذه العيادة القادمة خلال 30 يوم من Google Calendar
  const rangeStart = v88_cairoDayBounds_(todayStr).start;
  const rangeEnd = v88_cairoDayBounds_(endScanStr).end;
  const allEvents = cal ? cal.getEvents(rangeStart, rangeEnd) : [];

  const headersByDate = {};
  const blocksByDate = {};
  const ptEventsByDate = {};

  allEvents.forEach(function(ev) {
    const title = ev.getTitle() || '';
    const desc = ev.getDescription() || '';
    const loc = ev.getLocation() || '';
    const st = ev.getStartTime();
    const en = ev.getEndTime();
    const dStr = Utilities.formatDate(st, APP_CONFIG.TZ, 'yyyy-MM-dd');
    if (dStr < todayStr) return;

    if (title.indexOf('عيادة ') === 0) {
      const cl = detectClinic_(title, desc, loc);
      if (!headersByDate[dStr]) headersByDate[dStr] = [];
      headersByDate[dStr].push({
        clinic: cl,
        title: title,
        hrs: parseClinicHours_(title, desc)
      });
    } else if (title.indexOf('مغلق -') === 0) {
      if (!blocksByDate[dStr]) blocksByDate[dStr] = [];
      blocksByDate[dStr].push({
        startMin: v93_dtToCairoMin_(st),
        endMin: v93_dtToCairoMin_(en)
      });
    } else {
      if (!ptEventsByDate[dStr]) ptEventsByDate[dStr] = [];
      ptEventsByDate[dStr].push({
        eventId: ev.getId(),
        title: title,
        desc: desc,
        loc: loc,
        st: st,
        en: en,
        startMs: st.getTime(),
        endMs: en.getTime(),
        startMin: v93_dtToCairoMin_(st),
        endMin: Math.max(v93_dtToCairoMin_(st) + 15, v93_dtToCairoMin_(en)),
        duration: Math.max(15, Math.round((en.getTime() - st.getTime()) / 60000) || 15),
        clinicDetected: detectClinic_(title, desc, loc)
      });
    }
  });

  const days = [];
  const globallyConfirmedRows = {};

  Object.keys(headersByDate).sort().forEach(function(dStr) {
    const dayHeaders = headersByDate[dStr] || [];
    const myHeader = dayHeaders.find(function(h) { return h.clinic === clinicName; });
    if (!myHeader) return;

    const multiClinicDay = (dayHeaders.length > 1);
    const dp = dStr.split('-');
    const dayDt = new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]), 12, 0, 0);
    const dayLabel = formatArabicDayDate_(dayDt);
    const shortLabel = formatShortArabicDay_(dayDt);
    const daysFromNow = daysBetween_(todayStr, dStr);

    let startMin = myHeader.hrs.startMin;
    let endMin = myHeader.hrs.endMin;
    let hoursLabel = myHeader.hrs.label;
    let hoursSource = 'الجدول';
    let openWindows = [{ startMin: startMin, endMin: endMin }];
    let calUnavailable = false;

    if (calBundle && calBundle.connected) {
      const calDay = resolveCalHoursForDate_(calBundle, clinicName, dStr);
      if (calDay) {
        if (calDay.source === 'cal_unavailable' || !calDay.windows || !calDay.windows.length) {
          calUnavailable = true;
          openWindows = [];
          hoursLabel = calDay.label || 'مغلق في Cal.com';
          hoursSource = 'Cal.com';
        } else {
          openWindows = calDay.windows;
          startMin = calDay.startMin;
          endMin = calDay.endMin;
          hoursLabel = calDay.label || hoursLabel;
          hoursSource = 'Cal.com مباشر';
        }
      }
    }

    const dayEvs = (ptEventsByDate[dStr] || []).slice().sort(function(a, b) { return a.startMs - b.startMs; });
    const confirmed = [];
    const matchedRowsOnDay = {};
    const busyForCap = [];

    (blocksByDate[dStr] || []).forEach(function(bl) {
      busyForCap.push({ startMin: bl.startMin, endMin: bl.endMin });
    });

    dayEvs.forEach(function(ev) {
      const mp = matchClinicPatient_(ev.title, ev.desc);
      if (multiClinicDay) {
        if (ev.clinicDetected !== 'غير محدد' && ev.clinicDetected !== clinicName) return;
        if (ev.clinicDetected === 'غير محدد' && !mp) {
          // في يوم مشترك بين عيادتين: نتحقق من وقوع الحدث داخل ساعات هذه العيادة
          if (ev.startMin < startMin - 30 || ev.startMin > endMin + 30) return;
        }
      }

      if (mp) {
        matchedRowsOnDay[mp.row] = true;
        globallyConfirmedRows[mp.row] = true;
      }

      const displayName = mp ? mp.name : extractGuestName_(ev.title, ev.desc);
      const rawPhoneMatch = ev.desc.match(/(?:Phone Number|01x+|Mobile|Phone|رقم الموبايل|الموبايل|تليفون)\s*:+\s*([+\d\s\-()]+)/i);
      const phone = mp ? mp.phone : (rawPhoneMatch ? rawPhoneMatch[1].trim() : '');
      const waPhone = normalizePhoneForWa_(phone);
      const is30 = (ev.duration >= 25) || (mp ? mp.is30 : false);
      const timeAr = formatTimeAr_(ev.st);
      const endTimeAr = formatTimeAr_(ev.en);

      const confirmWaMsg = 'أهلاً بحضرتك يا ' + displayName + ' 👋 بنأكد على ميعاد التقويم يوم ' + dayLabel +
        ' الساعة ' + timeAr + ' في عيادة ' + clinicName + ' — ولو في أي ظروف تمنع حضورك يا ريت تبلغنا 🦷✨';

      confirmed.push({
        name: displayName,
        phone: phone,
        waPhone: waPhone,
        time: timeAr,
        endTime: endTimeAr,
        startMin: ev.startMin,
        endMin: ev.endMin,
        duration: ev.duration,
        is30: is30,
        patientRow: mp ? mp.row : 0,
        isNewOrUnmatched: !mp,
        waConfirmUrl: waPhone ? ('https://wa.me/' + waPhone + '?text=' + encodeURIComponent(confirmWaMsg)) : ''
      });
      busyForCap.push({ startMin: ev.startMin, endMin: ev.endMin });
    });

    // إضافة مرضى الشيت المسجّل لهم ميعاد هذا اليوم ولم ينزلوا على الكالندر بعد
    clinicPatients.forEach(function(p) {
      if ((p.status !== 'نشط' && !isRetainerStatus_(p.status)) || p.bookedDate !== dStr) return;
      if (matchedRowsOnDay[p.row]) return;
      globallyConfirmedRows[p.row] = true;
      const confirmWaMsg = 'أهلاً بحضرتك يا ' + p.name + ' 👋 بنأكد على ميعاد التقويم يوم ' + dayLabel +
        ' في عيادة ' + clinicName + ' — في انتظارك 🦷✨';
      confirmed.push({
        name: p.name,
        phone: p.phone,
        waPhone: p.waPhone,
        time: 'مسجّل بالملف',
        endTime: '',
        startMin: 9999,
        endMin: 9999,
        duration: p.is30 ? 30 : 15,
        is30: p.is30,
        patientRow: p.row,
        isNewOrUnmatched: false,
        waConfirmUrl: p.waPhone ? ('https://wa.me/' + p.waPhone + '?text=' + encodeURIComponent(confirmWaMsg)) : ''
      });
    });

    // حساب وقت الشغل الفعلي للدكتور (من أول ميعاد محجوز لآخر ميعاد محجوز)
    const timedBookings = confirmed.filter(function(c) { return c.startMin < 9000; });
    let actualStartAr = '';
    let actualEndAr = '';
    let actualWorkLabel = 'لم تبدأ الحجوزات بعد';
    let bookedMinTotal = 0;
    confirmed.forEach(function(c) { bookedMinTotal += (Number(c.duration) || 15); });
    if (timedBookings.length > 0) {
      let minS = timedBookings[0].startMin;
      let maxE = timedBookings[0].endMin;
      timedBookings.forEach(function(tb) {
        if (tb.startMin < minS) minS = tb.startMin;
        if (tb.endMin > maxE) maxE = tb.endMin;
      });
      actualStartAr = formatMinArServer_(minS);
      actualEndAr = formatMinArServer_(maxE);
      actualWorkLabel = 'من ' + actualStartAr + ' إلى ' + actualEndAr;
    }

    const capInfo = calUnavailable
      ? { freeSlots: [], freeMin: 0, totalOpenMin: 0 }
      : v93_calcRemainingBookableSlots_(openWindows, busyForCap, dStr === todayStr ? nowMin : 0);
    const occupancyPct = capInfo.totalOpenMin > 0
      ? Math.min(100, Math.round((bookedMinTotal / capInfo.totalOpenMin) * 100))
      : 0;

    days.push({
      dateStr: dStr,
      dayLabel: dayLabel,
      shortLabel: shortLabel,
      daysFromNow: daysFromNow,
      hoursLabel: hoursLabel,
      hoursSource: hoursSource,
      calUnavailable: calUnavailable,
      actualStartAr: actualStartAr,
      actualEndAr: actualEndAr,
      actualWorkLabel: actualWorkLabel,
      bookedMinTotal: bookedMinTotal,
      freeMin: capInfo.freeMin,
      freeSlotsPreview: capInfo.freeSlots.slice(0, 6).map(formatMinArServer_),
      isFull: Boolean(calUnavailable || (capInfo.totalOpenMin > 0 && capInfo.freeMin === 0)),
      occupancyPct: occupancyPct,
      confirmed: confirmed,
      pending: []
    });
  });

  // 4) توزيع مرضى «⏳ لسه ما حجزش» لهذه العيادة فقط على أيام العيادة القادمة
  if (days.length > 0) {
    clinicPatients.forEach(function(p) {
      if (p.status !== 'نشط' && !isRetainerStatus_(p.status)) return;
      if ((p.bookedDate && p.bookedDate >= todayStr) || globallyConfirmedRows[p.row]) return;

      let assignedDay = null;
      if (!p.targetDate || p.targetDate <= days[0].dateStr) {
        assignedDay = days[0];
      } else {
        for (let i = 0; i < days.length; i++) {
          const diff = daysBetween_(p.targetDate, days[i].dateStr);
          if (diff >= -3 && diff <= 5) {
            assignedDay = days[i];
            break;
          }
        }
      }
      if (!assignedDay) return;

      const isOverdue = Boolean(p.targetDate && p.targetDate < todayStr);
      const daysLate = isOverdue ? daysBetween_(p.targetDate, todayStr) : 0;
      const hasActiveCard = Boolean(p.portalActivatedAt);
      const cardUrl = p.portalToken ? buildVipPortalUrl_(p.portalToken) : '';

      let remMsg = '';
      if (hasActiveCard) {
        remMsg = 'أهلاً بحضرتك يا ' + p.name + ' 👋 ميعاد متابعة التقويم يوم ' + assignedDay.dayLabel +
          ' في عيادة ' + clinicName + '. افتح كارت المتابعة على موبايلك واختار ساعتك المناسبة بضغطة — ولو في أي ظروف ومش هتقدر تحضر يا ريت تبلغنا 🦷✨';
      } else if (cardUrl) {
        remMsg = 'أهلاً بحضرتك يا ' + p.name + ' 👋 ميعاد ' + (p.is30 ? 'جلسة التقويم' : 'متابعة التقويم') +
          ' يوم ' + assignedDay.dayLabel + ' في عيادة ' + clinicName +
          '. افتح كارت المتابعة الشخصي وثبّته على موبايلك عشان تحجز ساعتك مباشرة: ' + cardUrl +
          ' — ولو مش هتقدر تحضر المرة دي يا ريت تبلغنا 🦷';
      } else {
        remMsg = 'أهلاً بحضرتك يا ' + p.name + ' 👋 ميعاد ' + (p.is30 ? 'جلسة التقويم' : 'متابعة التقويم') +
          ' يوم ' + assignedDay.dayLabel + ' في عيادة ' + clinicName +
          '. تقدر تحجز ميعادك من صفحة العيادة: ' + bookingUrl +
          (p.is30 ? ' — وبرجاء اختيار «تركيب/فك تقويم» الجلسة دي.' : '.') +
          ' ولو مش هتقدر تحضر يا ريت تبلغنا 🦷';
      }

      assignedDay.pending.push({
        row: p.row,
        name: p.name,
        phone: p.phone,
        waPhone: p.waPhone,
        is30: p.is30,
        isOverdue: isOverdue,
        daysLate: daysLate,
        hasActiveCard: hasActiveCard,
        waReminderUrl: p.waPhone ? ('https://wa.me/' + p.waPhone + '?text=' + encodeURIComponent(remMsg)) : ''
      });
    });
  }

  // 5) تجهيز نصوص النسخ السريعة والإحصاءات لكل يوم
  days.forEach(function(day) {
    day.pending.sort(function(a, b) {
      if (a.isOverdue !== b.isOverdue) return a.isOverdue ? -1 : 1;
      if (a.is30 !== b.is30) return a.is30 ? -1 : 1;
      return a.name.localeCompare(b.name);
    });
    const cGreen = day.confirmed.filter(function(x) { return !x.is30; }).length;
    const cRed = day.confirmed.filter(function(x) { return x.is30; }).length;
    const pGreen = day.pending.filter(function(x) { return !x.is30; }).length;
    const pRed = day.pending.filter(function(x) { return x.is30; }).length;
    day.confirmedGreenCount = cGreen;
    day.confirmedRedCount = cRed;
    day.pendingGreenCount = pGreen;
    day.pendingRedCount = pRed;

    let confTxt = '📋 كشف عيادة ' + clinicName + ' — يوم ' + day.dayLabel + '\n';
    confTxt += '🕒 الدوام المتاح: ' + day.hoursLabel + '\n';
    if (day.actualStartAr) {
      confTxt += '⚡ الشغل الفعلي للدكتور: ' + day.actualWorkLabel + '\n';
    }
    confTxt += '✅ المؤكد: ' + day.confirmed.length + ' حالة (🟢 ' + cGreen + ' متابعة | 🔴 ' + cRed + ' نص ساعة)\n\n';
    if (day.confirmed.length) {
      confTxt += day.confirmed.map(function(it, i) {
        const tr = it.time + (it.endTime ? (' – ' + it.endTime) : '');
        return (i + 1) + '- ' + tr + ' | ' + it.name + (it.is30 ? ' (🔴 30 د)' : ' (🟢 15 د)') + (it.phone ? (' • ' + it.phone) : '');
      }).join('\n');
    } else {
      confTxt += 'لا توجد حجوزات مؤكدة حتى الآن.';
    }
    day.confirmedCopyText = confTxt;

    let pendTxt = '⏳ حالات لسه ما حجزتش — ' + clinicName + ' (يوم ' + day.dayLabel + '):\n';
    if (day.pending.length) {
      const gList = day.pending.filter(function(x) { return !x.is30; });
      const rList = day.pending.filter(function(x) { return x.is30; });
      if (gList.length) {
        pendTxt += '\n🟢 متابعة 15 د (' + gList.length + '):\n' +
          gList.map(function(pt, i) { return (i + 1) + '- ' + pt.name + (pt.phone ? (' • ' + pt.phone) : ''); }).join('\n');
      }
      if (rList.length) {
        pendTxt += '\n\n🔴 نص ساعة 30 د (' + rList.length + '):\n' +
          rList.map(function(pt, i) { return (i + 1) + '- ' + pt.name + (pt.phone ? (' • ' + pt.phone) : ''); }).join('\n');
      }
    } else {
      pendTxt += '🎉 جميع الحالات المستحقة حجزت بالفعل!';
    }
    day.pendingCopyText = pendTxt;
  });

  return {
    ok: true,
    clinic: clinicName,
    area: area,
    bookingUrl: bookingUrl,
    calNewUrl: calNewUrl,
    mapsUrl: mapsUrl,
    todayStr: todayStr,
    lastUpdatedAr: lastUpdatedAr,
    days: days
  };
}

function submitDeskPatientApology(payload) {
  const p = payload || {};
  const clinicName = v102_resolveClinicByDeskToken_(p.token);
  if (!clinicName) {
    throw new Error('رابط لوحة العيادة غير صالح أو تم تحديثه.');
  }
  const row = Number(p.patientRow);
  const dateStr = toDateStr_(p.dateStr) || Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd');
  const reasonRaw = String(p.reason || 'ظروف شخصية').replace(/[\[\]|]/g, ' ').trim().slice(0, 50);
  const cancelBooked = (p.cancelBooked !== false);

  const ss = getSS_();
  const sheet = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sheet || row < 2) throw new Error('ملف المريض غير صالح');

  // تحقق أمني صارم: المريض لازم يكون تابع لنفس العيادة صاحبة الرابط فقط!
  const pClinic = String(sheet.getRange(row, 3).getValue() || '').trim();
  if (pClinic !== clinicName) {
    throw new Error('غير مصرح بتعديل ملف مريض لا ينتمي لهذه العيادة.');
  }

  const shortCl = clinicName.replace(' Dental Clinic', '').replace('سرور لطب الأسنان • ', 'سرور ');
  const fullReason = 'اعتذار عبر ريسبشن ' + shortCl + (reasonRaw ? (': ' + reasonRaw) : '');
  const pName = String(sheet.getRange(row, 1).getValue() || '').trim();
  const res = deferPatientVisit({
    row: row,
    skipDateStr: dateStr,
    reason: fullReason,
    cancelBooked: cancelBooked
  });
  try {
    v103_logApologyEntry_(row, pName, clinicName, dateStr, res.nextDate || '', reasonRaw || 'ظروف شخصية', 'ريسبشن العيادة', Boolean(res.calDeleted > 0));
  } catch (e) {}
  return res;
}
// =========================================================================
// V10.3: حزمة التحصين الشامل
//   1) تخزين غير محدود لقواعد الحجز والإيصالات في شيت مخفي (بدون حد 9KB في PropertiesService)
//   2) نقل الـ PINs لـ PropertiesService مع إمكانية تغييرهم من داخل التطبيق
//   3) نسخ احتياطي أسبوعي أوتوماتيك للشيت بالكامل على Google Drive
//   4) سجل اعتذارات الريسبشن والمرضى (Audit Log) يظهر للدكتور في المهام
//   5) تنبيه بعدد حجوزات اليوم غير المقفولة (لضمان عدم كسر قاعدة الـ 28 يوم)
// =========================================================================
const V103_STORE_SHEET_NAME = '⚙️ إعدادات النظام V10';
const V103_APOLOGY_LOG_PROP = 'APOLOGY_AUDIT_LOG_V103';
const V103_BACKUP_FOLDER_NAME = 'Dr.Mahmoud Azmy - Auto Backups';
const V103_BACKUP_TRIG_CACHE = 'WEEKLY_BACKUP_TRIG_V103';

function v103_getDoctorPin_() {
  try {
    const saved = String(PropertiesService.getScriptProperties().getProperty('SEC_DOCTOR_PIN') || '').trim();
    if (saved) return saved;
  } catch (e) {}
  return String(APP_CONFIG.DOCTOR_PIN || '2026').trim();
}

function v103_getEsraaPin_() {
  try {
    const saved = String(PropertiesService.getScriptProperties().getProperty('SEC_ESRAA_PIN') || '').trim();
    if (saved) return saved;
  } catch (e) {}
  return String(APP_CONFIG.ESRAA_PIN || '1111').trim();
}

function updateStaffPinsSecure(payload) {
  const p = payload || {};
  const newDoc = String(p.doctorPin || '').trim();
  const newSec = String(p.esraaPin || '').trim();
  const props = PropertiesService.getScriptProperties();
  if (newDoc) {
    if (newDoc.length < 4 || newDoc.length > 12) throw new Error('رقم دخول الدكتور يجب أن يكون بين 4 و 12 خانة.');
    props.setProperty('SEC_DOCTOR_PIN', newDoc);
  }
  if (newSec) {
    if (newSec.length < 4 || newSec.length > 12) throw new Error('رقم دخول السكرتيرة يجب أن يكون بين 4 و 12 خانة.');
    props.setProperty('SEC_ESRAA_PIN', newSec);
  }
  return { ok: true, message: '✅ تم حفظ أرقام الدخول السرية في Script Properties المشفرة بنجاح! (ستعمل على الأرقام الجديدة في الدخول القادم)' };
}

function v103_getOrCreateStoreSheet_() {
  const ss = getSS_();
  let sh = ss.getSheetByName(V103_STORE_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(V103_STORE_SHEET_NAME);
    sh.setRightToLeft(true);
    sh.appendRow(['النوع', 'المفتاح', 'القيمة JSON', 'آخر تحديث']);
    sh.getRange('A1:D1').setFontWeight('bold').setBackground('#0f172a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    try { sh.hideSheet(); } catch (e) {}
  }
  return sh;
}

function v103_readKvMapFromSheet_(typeTag, legacyPropKey) {
  try {
    const sh = v103_getOrCreateStoreSheet_();
    const out = {};
    if (sh.getLastRow() >= 2) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      rows.forEach(function(r) {
        if (String(r[0] || '').trim() !== typeTag) return;
        const k = String(r[1] || '').trim();
        if (!k || !r[2]) return;
        try { out[k] = JSON.parse(String(r[2])); } catch (e) {}
      });
    }
    // هجرة تلقائية لمرة واحدة من PropertiesService القديم لو الشيت لسه فاضي
    if (!Object.keys(out).length && legacyPropKey) {
      const raw = PropertiesService.getScriptProperties().getProperty(legacyPropKey);
      if (raw) {
        const legacy = JSON.parse(raw) || {};
        if (Object.keys(legacy).length) {
          v103_saveKvMapToSheet_(typeTag, legacy, legacyPropKey);
          return legacy;
        }
      }
    }
    return out;
  } catch (e) {
    return {};
  }
}

function v103_saveKvMapToSheet_(typeTag, mapObj, legacyPropKey) {
  try {
    const sh = v103_getOrCreateStoreSheet_();
    const keepRows = [];
    if (sh.getLastRow() >= 2) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
      rows.forEach(function(r) {
        if (String(r[0] || '').trim() !== typeTag) keepRows.push(r);
      });
    }
    const nowStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd HH:mm');
    Object.keys(mapObj || {}).forEach(function(k) {
      keepRows.push([typeTag, String(k), JSON.stringify(mapObj[k]), nowStr]);
    });
    if (sh.getLastRow() >= 2) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
    }
    if (keepRows.length) {
      sh.getRange(2, 1, keepRows.length, 4).setValues(keepRows);
    }
    SpreadsheetApp.flush();
    if (legacyPropKey) {
      try { PropertiesService.getScriptProperties().deleteProperty(legacyPropKey); } catch (e) {}
    }
  } catch (e) {}
}

function v103_readListFromSheet_(typeTag, legacyPropKey) {
  try {
    const sh = v103_getOrCreateStoreSheet_();
    const out = [];
    if (sh.getLastRow() >= 2) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues();
      rows.forEach(function(r) {
        if (String(r[0] || '').trim() !== typeTag || !r[2]) return;
        try { out.push(JSON.parse(String(r[2]))); } catch (e) {}
      });
    }
    if (!out.length && legacyPropKey) {
      const raw = PropertiesService.getScriptProperties().getProperty(legacyPropKey);
      if (raw) {
        const legacy = JSON.parse(raw) || [];
        if (Array.isArray(legacy) && legacy.length) {
          v103_saveListToSheet_(typeTag, legacy, legacyPropKey);
          return legacy;
        }
      }
    }
    return out;
  } catch (e) {
    return [];
  }
}

function v103_saveListToSheet_(typeTag, listArr, legacyPropKey) {
  try {
    const sh = v103_getOrCreateStoreSheet_();
    const keepRows = [];
    if (sh.getLastRow() >= 2) {
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
      rows.forEach(function(r) {
        if (String(r[0] || '').trim() !== typeTag) keepRows.push(r);
      });
    }
    const nowStr = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd HH:mm');
    (listArr || []).forEach(function(item, idx) {
      const key = (item && item.id) ? String(item.id) : String(idx + 1);
      keepRows.push([typeTag, key, JSON.stringify(item), nowStr]);
    });
    if (sh.getLastRow() >= 2) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent();
    }
    if (keepRows.length) {
      sh.getRange(2, 1, keepRows.length, 4).setValues(keepRows);
    }
    SpreadsheetApp.flush();
    if (legacyPropKey) {
      try { PropertiesService.getScriptProperties().deleteProperty(legacyPropKey); } catch (e) {}
    }
  } catch (e) {}
}

// --- سجل اعتذارات الريسبشن والمرضى (Audit Log) ---
function v103_readOpenApologyLogs_() {
  return v103_readListFromSheet_('APOLOGY_LOG', V103_APOLOGY_LOG_PROP).filter(function(x) {
    return x && !x.dismissed;
  }).slice(0, 15);
}

function v103_logApologyEntry_(patientRow, name, clinic, skipDate, nextDate, reason, source, wasBooked) {
  const list = v103_readListFromSheet_('APOLOGY_LOG', V103_APOLOGY_LOG_PROP);
  const now = new Date();
  list.unshift({
    id: 'AP_' + now.getTime(),
    patientRow: Number(patientRow) || 0,
    name: String(name || '').trim(),
    clinic: String(clinic || '').trim(),
    skipDate: String(skipDate || '').trim(),
    nextDate: String(nextDate || '').trim(),
    reason: String(reason || '').trim(),
    source: String(source || '').trim(),
    wasBooked: Boolean(wasBooked),
    timestamp: Utilities.formatDate(now, APP_CONFIG.TZ, 'yyyy/MM/dd HH:mm'),
    dismissed: false
  });
  v103_saveListToSheet_('APOLOGY_LOG', list.slice(0, 60), V103_APOLOGY_LOG_PROP);
}

function dismissApologyLogEntry(apId) {
  const id = String(apId || '').trim();
  const list = v103_readListFromSheet_('APOLOGY_LOG', V103_APOLOGY_LOG_PROP);
  if (id === '__ALL__') {
    list.forEach(function(x) { if (x) x.dismissed = true; });
  } else {
    const t = list.find(function(x) { return x && x.id === id; });
    if (t) t.dismissed = true;
  }
  v103_saveListToSheet_('APOLOGY_LOG', list, V103_APOLOGY_LOG_PROP);
  invalidateAppDataCache_();
  return { ok: true };
}

// --- عدّاد حجوزات اليوم غير المقفولة (عشان قاعدة 28 يوم ما تنكسرش لو نسينا تقفيل اليوم) ---
function v103_countUnclosedToday_(upcomingSchedule, patients, todayStr, nowDt) {
  try {
    const nowMin = v93_dtToCairoMin_(nowDt || new Date());
    const patByRow = {};
    (patients || []).forEach(function(p) {
      if (p && p.row) patByRow[p.row] = p;
    });
    let cnt = 0;
    (upcomingSchedule || []).forEach(function(day) {
      if (day.dateStr !== todayStr) return;
      // يظهر فقط بعد الساعة 6 مساءً أو قبل نهاية الشفت بساعة
      if (nowMin < Math.max(18 * 60, (Number(day.endMin) || 21 * 60) - 60)) return;
      (day.confirmed || []).forEach(function(it) {
        if (!it.patientRow) return;
        const p = patByRow[it.patientRow];
        if (p && p.lastVisit === todayStr) return; // تم تقفيل حضوره بالفعل اليوم
        cnt++;
      });
    });
    return cnt;
  } catch (e) {
    return 0;
  }
}

// --- النسخ الاحتياطي الأسبوعي الأوتوماتيك للشيت بالكامل على Google Drive ---
function v103_isBackupTriggerActive_() {
  try {
    const cache = CacheService.getScriptCache();
    const cached = cache.get(V103_BACKUP_TRIG_CACHE);
    if (cached !== null) return cached === '1';
    const active = ScriptApp.getProjectTriggers().some(function(tr) {
      return tr.getHandlerFunction() === 'runWeeklySheetBackupCron';
    });
    cache.put(V103_BACKUP_TRIG_CACHE, active ? '1' : '0', 21600);
    return active;
  } catch (e) {
    return false;
  }
}

function setupWeeklyBackupTrigger() {
  const existing = ScriptApp.getProjectTriggers().filter(function(tr) {
    return tr.getHandlerFunction() === 'runWeeklySheetBackupCron';
  });
  if (existing.length > 0) {
    try { CacheService.getScriptCache().put(V103_BACKUP_TRIG_CACHE, '1', 21600); } catch (e) {}
    return { ok: true, active: true, message: '💾 النسخ الاحتياطي الأسبوعي مفعّل بالفعل (كل جمعة 3 صباحاً).' };
  }
  ScriptApp.newTrigger('runWeeklySheetBackupCron')
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.FRIDAY)
    .atHour(3)
    .create();
  try { CacheService.getScriptCache().put(V103_BACKUP_TRIG_CACHE, '1', 21600); } catch (e) {}
  return { ok: true, active: true, message: '✅ تم تفعيل النسخ الاحتياطي الأسبوعي التلقائي (كل جمعة 3 ص على Google Drive)!' };
}

function runWeeklySheetBackupCron() {
  return runSheetBackupNow();
}

function runSheetBackupNow() {
  const ss = getSS_();
  const ssFile = DriveApp.getFileById(ss.getId());
  const folder = getOrCreateSubFolder_(DriveApp.getRootFolder(), V103_BACKUP_FOLDER_NAME);
  const stamp = Utilities.formatDate(new Date(), APP_CONFIG.TZ, 'yyyy-MM-dd_HHmm');
  const backupName = 'Backup_DrMahmoudAzmy_' + stamp;
  const copyFile = ssFile.makeCopy(backupName, folder);

  // الاحتفاظ بآخر 8 نسخ احتياطية فقط حتى لا تمتلئ المساحة
  try {
    const files = [];
    const it = folder.getFiles();
    while (it.hasNext()) {
      const f = it.next();
      if (f.getName().indexOf('Backup_DrMahmoudAzmy_') === 0) files.push(f);
    }
    files.sort(function(a, b) { return b.getDateCreated().getTime() - a.getDateCreated().getTime(); });
    for (let i = 8; i < files.length; i++) {
      try { files[i].setTrashed(true); } catch (e) {}
    }
  } catch (e) {}

  return {
    ok: true,
    backupName: backupName,
    url: copyFile.getUrl(),
    message: '💾 تم إنشاء نسخة احتياطية كاملة على Drive باسم: ' + backupName
  };
}
// =========================================================================
// V10.4: تفعيل حماية تحذيرية على تبويب «سجل المرضى» ضد الترتيب أو حذف الصفوف بالخطأ
// =========================================================================
function protectPatientsSheetSafe() {
  const ss = getSS_();
  const sh = ss.getSheetByName(APP_CONFIG.PATIENTS_SHEET);
  if (!sh) throw new Error('تبويب سجل المرضى غير موجود');

  const existing = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
  let found = false;
  existing.forEach(function(pr) {
    if (String(pr.getDescription() || '').indexOf('V10.4') !== -1) {
      found = true;
    }
  });
  if (!found) {
    const prot = sh.protect().setDescription('V10.4: تحذير — ممنوع حذف صف أو عمل Sort يدوياً حتى لا تتغير أرقام ملفات وكروت المرضى');
    prot.setWarningOnly(true);
  }
  return {
    ok: true,
    message: '🛡️ تم تفعيل الحماية التحذيرية على تبويب «سجل المرضى» — أي محاولة حذف صف أو Sort ستُظهر تحذيراً قبل التنفيذ!'
  };
}
