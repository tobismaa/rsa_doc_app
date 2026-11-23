import { auth, db } from './firebase-config.js';
import { EMAIL_API_BASE_URL } from './email-api-config.js';
import { formatAppDateTime } from './shared/app-time.js';
import { performAppLogout } from './shared/logout.js?v=20260625b';
import {
    collection,
    addDoc,
    doc,
    getDoc,
    getDocs,
    getCountFromServer,
    onSnapshot,
    orderBy,
    limit,
    query,
    deleteField,
    serverTimestamp,
    setDoc,
    updateDoc,
    writeBatch,
    where
} from "https://www.gstatic.com/firebasejs/9.22.0/firebase-firestore.js";
import {
    clearCommissionSettingsCache,
    formatCommissionRateLabel,
    getCommissionSettings,
    getDefaultCommissionSettings,
    getSubmissionCommissionAmount,
    resolveCommissionRateForTimestamp,
    resolveSubmissionCommissionRate
} from './shared/commission-config.js?v=20260507a';
import {
    getSubmissionReviewEntryAt,
    getSubmissionApprovalEntryAt,
    getSubmissionRsaEntryAt,
    getSubmissionFinalSubmissionEntryAt,
    getSubmissionPaymentEntryAt,
    getSubmissionPaidEntryAt,
    getSubmissionClearedEntryAt,
    getSubmissionOriginalUploadAt
} from './shared/submission-stage.js?v=20261007d';
import { clearSystemSettingsCache, getDefaultSystemSettings, getSystemSettings, normalizeAgentBankOptions } from './shared/system-settings.js?v=20260724a';
import { getCurrentUserProfile as getCurrentUserProfileShared } from './shared/user-directory.js?v=20261123a';

let currentUser = null;
let currentUserData = null;
let allUsers = [];
let allSubmissions = [];
let allAudits = [];
let allRoutingRules = [];
let allAgents = [];
let globalSubmissionStats = null;
let globalUsersCount = null;
let globalSubmissionsUnsubscribe = null;
let submissionsUnsubscribe = null;
let currentTab = 'global';
let currentAgentSubTab = 'application-agents';
let currentRoutingSubTab = 'normal';
let selectedSuperUserId = '';
let selectedSuperAgentId = '';
let currentSettingsSubTab = 'system';
let currentAgentBankOptions = [];
let currentPfaOptions = [];
let currentPfaAddresses = {};
let currentDocumentRequirements = [];
let currentDocumentRequirementRoles = {};
let currentWorkflowLabels = {};
let currentPropertyRules = [];
let currentRolePermissions = {};
let currentRoutingPolicies = {};
let currentNotificationTemplates = {};
let currentHouseNumberRules = [];
let settingsCardsInitialized = false;
let settingsFormLoaded = false;
let settingsFormDirty = false;
let activeSettingsModalPanelId = '';
let currentAccessUserSearch = '';
let activeSettingsDropdownTab = '';
let settingsModalSourceDropdownTab = '';
let currentScheduledReportPreview = null;
let scheduledReportConfirmResolver = null;
let transferConfirmResolver = null;
let stageRerouteConfirmResolver = null;
let lastScheduledReportLogSnapshot = null;
let currentScheduledReportSendTab = 'daily';
let currentScheduledReportDownloadTab = 'daily';
let currentApplicationControlSubTab = 'backdate';
let usersListenerStarted = false;
let usersUnsubscribe = null;
let submissionsListenerStarted = false;
let auditsListenerStarted = false;
let routingRulesListenerStarted = false;
let agentsListenerStarted = false;
let currentBackdateSubmissionId = '';
let currentBackdateSubmission = null;
let currentCustomerEditSubmissionId = '';
let currentCustomerEditSubmission = null;
let currentCustomerEditSearchMatches = [];
let currentMarkPaidSubmissionId = '';
let currentMarkPaidSubmission = null;
let markPaidSaveInProgress = false;
let currentStatusChangeSubmissionId = '';
let currentStatusChangeSubmission = null;
let currentStatusChangeSearchMatches = [];
let statusChangeSaveInProgress = false;
let currentStageRerouteSubmissionId = '';
let currentStageRerouteSubmission = null;
let currentStageRerouteSearchMatches = [];
let stageRerouteSaveInProgress = false;
let selectedTransferSubmissionIds = new Set();
const pendingApplicationAgentSelections = new Map();
const pendingApplicationAgentRerouteSelections = new Map();
let customerEditHouseNumberPreviewSequence = 0;
const SUPER_ADMIN_DASHBOARD_TABS = [
    'global',
    'admins',
    'routing-rules',
    'agents',
    'application-controls',
    'transfer',
    'backdate-report',
    'audit',
    'security',
    'round-robin',
    'settings',
    'help'
];

function getInitialSuperAdminTab() {
    const hashTab = decodeURIComponent(String(window.location.hash || '').replace(/^#/, '')).trim();
    return SUPER_ADMIN_DASHBOARD_TABS.includes(hashTab) ? hashTab : 'global';
}

function rememberSuperAdminTab(tabId) {
    if (!SUPER_ADMIN_DASHBOARD_TABS.includes(tabId)) return;
    if (window.location.hash === `#${tabId}`) return;
    history.replaceState(null, '', `#${tabId}`);
}

const OUTSTANDING_REPORT_OPTIONS = [
    { id: 'all', label: 'All Dashboards' },
    { id: 'uploader', label: 'Uploader' },
    { id: 'reviewer', label: 'Reviewer' },
    { id: 'rsa', label: 'RSA' },
    { id: 'payment', label: 'Payment' }
];
const ANNOUNCEMENT_TEXT_COLORS = {
    info: '#1d4ed8',
    warning: '#9a3412',
    success: '#065f46'
};
function normalizeAnnouncementTarget(value = '') {
    const text = String(value || '').trim().toLowerCase();
    if (['reports_monitoring', 'reports-monitoring', 'reporting_monitoring', 'reporting-monitoring'].includes(text)) return 'audit';
    return text;
}
const REPORT_INCEPTION_START_DATE = '1900-01-01';
const REPORT_INCEPTION_LABEL = 'From Inception';

function parseForceLogoutDurationInput(value) {
    const text = String(value || '').trim().toLowerCase();
    if (/^\d+\s*[smh]$/.test(text)) return text.replace(/\s+/g, '');
    if (/^\d+(\.\d+)?$/.test(text)) return `${text}m`;
    return '';
}

function forceLogoutDurationToSeconds(value) {
    const normalized = parseForceLogoutDurationInput(value);
    const match = normalized.match(/^(\d+(?:\.\d+)?)([smh])$/);
    if (!match) return 0;
    const amount = Number(match[1]);
    const unit = match[2];
    if (!Number.isFinite(amount) || amount <= 0) return 0;
    if (unit === 's') return amount;
    if (unit === 'm') return amount * 60;
    if (unit === 'h') return amount * 3600;
    return 0;
}

function describeForceLogoutDuration(value) {
    const normalized = parseForceLogoutDurationInput(value);
    const match = normalized.match(/^(\d+(?:\.\d+)?)([smh])$/);
    if (!match) return normalized || '11m';
    const amount = Number(match[1]);
    const unit = match[2];
    if (unit === 's') return `${amount} second${amount === 1 ? '' : 's'}`;
    if (unit === 'm') return `${amount} minute${amount === 1 ? '' : 's'}`;
    return `${amount} hour${amount === 1 ? '' : 's'}`;
}

function getEmailApiBaseUrl() {
    const runtime = String(window.__EMAIL_API_BASE_URL__ || '').trim();
    const configured = runtime || String(EMAIL_API_BASE_URL || '').trim();
    if (!configured || configured.includes('YOUR-RENDER-URL')) return '';
    return configured.replace(/\/+$/, '');
}

function humanizeScheduledReportTrigger(trigger = '') {
    const text = String(trigger || '').trim();
    if (!text) return 'Unknown';
    if (text === 'auto') return 'Automatic daily send';
    if (text === 'auto_weekend_rollup') return 'Automatic weekend rollup';
    if (text.startsWith('manual:')) return `Manual send by ${text.slice(7) || 'admin'}`;
    if (text.startsWith('manual_custom')) return 'Manual custom send';
    return text.replace(/_/g, ' ');
}

function buildScheduledReportMiniReport(status = {}) {
    if (!status || typeof status !== 'object') return '';
    const summary = status.todaySummary || {};
    const lastRun = status.lastRun || null;
    const todayRuns = Array.isArray(status.todayRuns) ? status.todayRuns : [];
    const statusTone = summary.hasSentForReportDate ? '#166534' : '#92400e';
    const statusText = summary.hasSentForReportDate
        ? `Yes, ${String(status.reportDateKey || '').trim() || 'today'} has been sent.`
        : `No successful send yet for ${String(status.reportDateKey || '').trim() || 'today'}.`;
    const summaryCards = [
        ['Report day sent', statusText],
        ['Today runs', String(Number(summary.totalRuns || 0))],
        ['Manual runs', String(Number(summary.manualRuns || 0))],
        ['Auto runs', String(Number(summary.autoRuns || 0))],
        ['Resends', String(Number(summary.resendRuns || 0))]
    ];
    const recentRunsMarkup = todayRuns.length
        ? todayRuns.slice(0, 6).map((run) => `
            <div style="padding:10px 12px;border:1px solid #dbe6f2;border-radius:10px;background:#fff;">
                <div style="display:flex;justify-content:space-between;gap:12px;align-items:flex-start;">
                    <strong style="color:#0f3b67;">${escapeHtml(run.reportLabel || run.reportDateKey || run.runKey || 'Scheduled report')}</strong>
                    <span style="font-size:12px;color:#64748b;">${escapeHtml(run.eventTime || '-')}</span>
                </div>
                <div style="margin-top:6px;font-size:12px;color:#334155;">${escapeHtml(humanizeScheduledReportTrigger(run.trigger))}</div>
                <div style="margin-top:4px;font-size:12px;color:#475569;">Status: ${escapeHtml(run.status || '-')} | Sent: ${Number(run.sentCount || 0)} | Failed: ${Number(run.failedCount || 0)}</div>
                ${run.attachmentFileName ? `<div style="margin-top:4px;font-size:12px;color:#475569;">Excel: ${escapeHtml(run.attachmentFileName)}</div>` : ''}
                ${run.error ? `<div style="margin-top:4px;font-size:12px;color:#991b1b;">Error: ${escapeHtml(run.error)}</div>` : ''}
            </div>
        `).join('')
        : '<div style="padding:10px 12px;border:1px dashed #cbd5e1;border-radius:10px;background:#fff;color:#64748b;">No send activity logged yet for today.</div>';

    return `
        <div style="margin-top:12px;padding-top:12px;border-top:1px solid rgba(148,163,184,0.3);">
            <div style="font-weight:700;color:#0f3b67;margin-bottom:8px;">Daily Send Report</div>
            <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:8px;margin-bottom:10px;">
                ${summaryCards.map(([label, value], index) => `
                    <div style="padding:10px 12px;border:1px solid #dbe6f2;border-radius:10px;background:#fff;">
                        <div style="font-size:11px;text-transform:uppercase;letter-spacing:0.04em;color:#64748b;">${escapeHtml(label)}</div>
                        <div style="margin-top:4px;font-size:${index === 0 ? '13px' : '18px'};font-weight:700;color:${index === 0 ? statusTone : '#0f172a'};">${escapeHtml(value)}</div>
                    </div>
                `).join('')}
            </div>
            ${lastRun ? `
                <div style="padding:10px 12px;border:1px solid #dbe6f2;border-radius:10px;background:#ffffff;margin-bottom:10px;">
                    <div style="font-weight:700;color:#0f3b67;margin-bottom:6px;">Latest report event</div>
                    <div style="font-size:12px;color:#334155;">Trigger: ${escapeHtml(humanizeScheduledReportTrigger(lastRun.trigger))}</div>
                    <div style="font-size:12px;color:#334155;">Configured send time: ${escapeHtml(lastRun.sendTime || status.sendTime || '-')}</div>
                    <div style="font-size:12px;color:#334155;">Excel file: ${escapeHtml(lastRun.attachmentFileName || 'Not recorded')}</div>
                    <div style="font-size:12px;color:#334155;">Completed: ${escapeHtml(lastRun.eventTime || '-')}</div>
                    ${lastRun.error ? `<div style="font-size:12px;color:#991b1b;">Error: ${escapeHtml(lastRun.error)}</div>` : ''}
                </div>
            ` : ''}
            <div style="font-weight:700;color:#0f3b67;margin-bottom:8px;">Today's activity</div>
            <div style="display:grid;gap:8px;">${recentRunsMarkup}</div>
        </div>
    `;
}

function setScheduledReportSendStatus(message = '', type = 'info', details = [], status = null) {
    const host = document.getElementById('scheduledReportSendStatus');
    if (!host) return;
    const safeType = ['success', 'error', 'warning', 'info'].includes(type) ? type : 'info';
    const toneMap = {
        success: { border: '#86efac', background: '#f0fdf4', color: '#166534', title: 'Sender Ready' },
        error: { border: '#fca5a5', background: '#fef2f2', color: '#991b1b', title: 'Sender Error' },
        warning: { border: '#fcd34d', background: '#fffbeb', color: '#92400e', title: 'Sender Attention' },
        info: { border: '#bfdbfe', background: '#eff6ff', color: '#1d4ed8', title: 'Sender Info' }
    };
    if (!String(message || '').trim() && (!Array.isArray(details) || !details.length) && !status) {
        host.style.display = 'none';
        host.innerHTML = '';
        return;
    }
    const tone = toneMap[safeType];
    host.style.display = 'block';
    host.style.borderColor = tone.border;
    host.style.background = tone.background;
    host.style.color = tone.color;
    host.innerHTML = `
        <div style="font-weight:700;margin-bottom:${details.length ? '6px' : '0'};">${escapeHtml(tone.title)}</div>
        <div>${escapeHtml(message)}</div>
        ${details.length ? `<div style="margin-top:8px;">${details.map((line) => `<div>${escapeHtml(line)}</div>`).join('')}</div>` : ''}
        ${status ? buildScheduledReportMiniReport(status) : ''}
    `;
}

function setScheduledReportSendModalStatus(message = '', type = 'info', details = []) {
    const host = document.getElementById('scheduledReportSendModalStatus');
    if (!host) return;
    const safeType = ['success', 'error', 'warning', 'info'].includes(type) ? type : 'info';
    const toneMap = {
        success: { border: '#86efac', background: '#f0fdf4', color: '#166534', title: 'Report Ready' },
        error: { border: '#fca5a5', background: '#fef2f2', color: '#991b1b', title: 'Report Error' },
        warning: { border: '#fcd34d', background: '#fffbeb', color: '#92400e', title: 'Report Attention' },
        info: { border: '#bfdbfe', background: '#eff6ff', color: '#1d4ed8', title: 'Report Info' }
    };
    if (!String(message || '').trim() && (!Array.isArray(details) || !details.length)) {
        host.style.display = 'none';
        host.innerHTML = '';
        return;
    }
    const tone = toneMap[safeType];
    host.style.display = 'block';
    host.style.borderColor = tone.border;
    host.style.background = tone.background;
    host.style.color = tone.color;
    host.innerHTML = `
        <div style="font-weight:700;margin-bottom:${details.length ? '6px' : '0'};">${escapeHtml(tone.title)}</div>
        <div>${escapeHtml(message)}</div>
        ${details.length ? `<div style="margin-top:8px;">${details.map((line) => `<div>${escapeHtml(line)}</div>`).join('')}</div>` : ''}
    `;
}

function setOutstandingReportDownloadStatus(message = '', type = 'info', details = []) {
    const host = document.getElementById('scheduledOutstandingDownloadStatus');
    if (!host) return;
    const safeType = ['success', 'error', 'warning', 'info'].includes(type) ? type : 'info';
    const toneMap = {
        success: { border: '#86efac', background: '#f0fdf4', color: '#166534', title: 'Outstanding Report Ready' },
        error: { border: '#fca5a5', background: '#fef2f2', color: '#991b1b', title: 'Outstanding Report Error' },
        warning: { border: '#fcd34d', background: '#fffbeb', color: '#92400e', title: 'Outstanding Report Attention' },
        info: { border: '#bfdbfe', background: '#eff6ff', color: '#1d4ed8', title: 'Outstanding Report Info' }
    };
    if (!String(message || '').trim() && (!Array.isArray(details) || !details.length)) {
        host.style.display = 'none';
        host.innerHTML = '';
        return;
    }
    const tone = toneMap[safeType];
    host.style.display = 'block';
    host.style.borderColor = tone.border;
    host.style.background = tone.background;
    host.style.color = tone.color;
    host.innerHTML = `
        <div style="font-weight:700;margin-bottom:${details.length ? '6px' : '0'};">${escapeHtml(tone.title)}</div>
        <div>${escapeHtml(message)}</div>
        ${details.length ? `<div style="margin-top:8px;">${details.map((line) => `<div>${escapeHtml(line)}</div>`).join('')}</div>` : ''}
    `;
}

function openScheduledReportSendModal() {
    const modal = document.getElementById('scheduledReportSendModal');
    if (!modal) return;
    modal.classList.add('active');
    const previousDay = getPreviousScheduledReportDateKey();
    const manualDate = document.getElementById('scheduledReportManualDate');
    const rangeStart = document.getElementById('scheduledReportRangeStartDate');
    const rangeEnd = document.getElementById('scheduledReportRangeEndDate');
    const inceptionEnd = document.getElementById('scheduledReportInceptionEndDate');
    const mode = document.getElementById('scheduledReportSendMode');
    const outstandingDate = document.getElementById('scheduledOutstandingReportDate');
    const outstandingRangeStart = document.getElementById('scheduledOutstandingRangeStartDate');
    const outstandingRangeEnd = document.getElementById('scheduledOutstandingRangeEndDate');
    const outstandingInceptionEnd = document.getElementById('scheduledOutstandingInceptionEndDate');
    const outstandingMode = document.getElementById('scheduledOutstandingSendMode');
    if (manualDate && !manualDate.value) manualDate.value = previousDay;
    if (rangeStart && !rangeStart.value) rangeStart.value = previousDay;
    if (rangeEnd && !rangeEnd.value) rangeEnd.value = previousDay;
    if (inceptionEnd && !inceptionEnd.value) inceptionEnd.value = previousDay;
    if (outstandingDate && !outstandingDate.value) outstandingDate.value = previousDay;
    if (outstandingRangeStart && !outstandingRangeStart.value) outstandingRangeStart.value = previousDay;
    if (outstandingRangeEnd && !outstandingRangeEnd.value) outstandingRangeEnd.value = previousDay;
    if (outstandingInceptionEnd && !outstandingInceptionEnd.value) outstandingInceptionEnd.value = previousDay;
    if (mode && !mode.value) mode.value = 'single_day';
    if (outstandingMode && !outstandingMode.value) outstandingMode.value = 'single_day';
    currentScheduledReportSendTab = 'daily';
    renderScheduledReportSendTabState();
    updateScheduledReportSendModeVisibility();
    updateOutstandingReportSendModeVisibility();
    setScheduledReportSendModalStatus();
}

function closeScheduledReportSendModal() {
    document.getElementById('scheduledReportSendModal')?.classList.remove('active');
    setScheduledReportSendModalStatus();
}

function openScheduledReportLogsModal() {
    document.getElementById('scheduledReportLogsModal')?.classList.add('active');
    renderScheduledReportLogs(Boolean(lastScheduledReportLogSnapshot)).catch(() => {});
}

function closeScheduledReportLogsModal() {
    document.getElementById('scheduledReportLogsModal')?.classList.remove('active');
}

function openScheduledReportConfirmModal({
    title = 'Confirm Action',
    heroTitle = 'Please confirm',
    message = 'Do you want to continue?',
    note = 'This action will continue with the selected report operation.',
    confirmLabel = 'Continue'
} = {}) {
    const modal = document.getElementById('scheduledReportConfirmModal');
    if (!modal) return Promise.resolve(false);
    document.getElementById('scheduledReportConfirmModalTitle').innerHTML = `<i class="fas fa-circle-question"></i> ${escapeHtml(title)}`;
    const heroTitleEl = document.getElementById('scheduledReportConfirmModalHeroTitle');
    const messageEl = document.getElementById('scheduledReportConfirmModalMessage');
    const noteEl = document.getElementById('scheduledReportConfirmModalNote');
    const confirmBtn = document.getElementById('confirmScheduledReportConfirmModalBtn');
    if (heroTitleEl) heroTitleEl.textContent = heroTitle;
    if (messageEl) messageEl.textContent = message;
    if (noteEl) noteEl.textContent = note;
    if (confirmBtn) confirmBtn.innerHTML = `<i class="fas fa-paper-plane"></i> ${escapeHtml(confirmLabel)}`;
    modal.classList.add('active');
    return new Promise((resolve) => {
        scheduledReportConfirmResolver = resolve;
    });
}

function closeScheduledReportConfirmModal(confirmed = false) {
    document.getElementById('scheduledReportConfirmModal')?.classList.remove('active');
    const resolver = scheduledReportConfirmResolver;
    scheduledReportConfirmResolver = null;
    if (typeof resolver === 'function') resolver(confirmed === true);
}

function openTransferConfirmModal({
    count = 0,
    fromEmail = '',
    toEmail = '',
    toLabel = '',
    reason = ''
} = {}) {
    const modal = document.getElementById('transferConfirmModal');
    if (!modal) return Promise.resolve(false);
    const countEl = document.getElementById('transferConfirmCount');
    const fromEl = document.getElementById('transferConfirmFrom');
    const toEl = document.getElementById('transferConfirmTo');
    const reasonEl = document.getElementById('transferConfirmReason');
    if (countEl) countEl.textContent = `${count} application${count === 1 ? '' : 's'}`;
    if (fromEl) fromEl.textContent = getTransferUserOptionLabel(fromEmail);
    if (toEl) toEl.textContent = toLabel || getTransferUserOptionLabel(toEmail);
    if (reasonEl) reasonEl.textContent = reason || '-';
    modal.classList.add('active');
    return new Promise((resolve) => {
        transferConfirmResolver = resolve;
    });
}

function closeTransferConfirmModal(confirmed = false) {
    document.getElementById('transferConfirmModal')?.classList.remove('active');
    const resolver = transferConfirmResolver;
    transferConfirmResolver = null;
    if (typeof resolver === 'function') resolver(confirmed === true);
}

function openStageRerouteConfirmModal({
    applicationLabel = '',
    stageLabel = '',
    fromEmail = '',
    toEmail = '',
    reason = ''
} = {}) {
    const modal = document.getElementById('stageRerouteConfirmModal');
    if (!modal) return Promise.resolve(false);
    const applicationEl = document.getElementById('stageRerouteConfirmApplication');
    const stageEl = document.getElementById('stageRerouteConfirmStage');
    const fromEl = document.getElementById('stageRerouteConfirmFrom');
    const toEl = document.getElementById('stageRerouteConfirmTo');
    const reasonEl = document.getElementById('stageRerouteConfirmReason');
    if (applicationEl) applicationEl.textContent = applicationLabel || '-';
    if (stageEl) stageEl.textContent = stageLabel || '-';
    if (fromEl) fromEl.textContent = fromEmail ? getTransferUserOptionLabel(fromEmail) : 'Unassigned';
    if (toEl) toEl.textContent = toEmail ? getTransferUserOptionLabel(toEmail) : '-';
    if (reasonEl) reasonEl.textContent = reason || '-';
    modal.classList.add('active');
    return new Promise((resolve) => {
        stageRerouteConfirmResolver = resolve;
    });
}

function closeStageRerouteConfirmModal(confirmed = false) {
    document.getElementById('stageRerouteConfirmModal')?.classList.remove('active');
    const resolver = stageRerouteConfirmResolver;
    stageRerouteConfirmResolver = null;
    if (typeof resolver === 'function') resolver(confirmed === true);
}

function updateScheduledReportSendModeVisibility() {
    const mode = String(document.getElementById('scheduledReportSendMode')?.value || 'single_day').trim();
    const singleWrap = document.getElementById('scheduledReportSingleDateWrap');
    const rangeWrap = document.getElementById('scheduledReportRangeWrap');
    const inceptionWrap = document.getElementById('scheduledReportInceptionWrap');
    if (singleWrap) singleWrap.style.display = mode === 'single_day' ? '' : 'none';
    if (rangeWrap) rangeWrap.style.display = mode === 'date_range' ? 'grid' : 'none';
    if (inceptionWrap) inceptionWrap.style.display = mode === 'from_inception' ? 'grid' : 'none';
}

function updateOutstandingReportSendModeVisibility() {
    const mode = String(document.getElementById('scheduledOutstandingSendMode')?.value || 'single_day').trim();
    const singleWrap = document.getElementById('scheduledOutstandingSingleDateWrap');
    const rangeWrap = document.getElementById('scheduledOutstandingRangeWrap');
    const inceptionWrap = document.getElementById('scheduledOutstandingInceptionWrap');
    if (singleWrap) singleWrap.style.display = mode === 'single_day' ? '' : 'none';
    if (rangeWrap) rangeWrap.style.display = mode === 'date_range' ? 'grid' : 'none';
    if (inceptionWrap) inceptionWrap.style.display = mode === 'from_inception' ? 'grid' : 'none';
}

function updateOutstandingReportDownloadModeVisibility() {
    const mode = String(document.getElementById('scheduledOutstandingDownloadMode')?.value || 'single_day').trim();
    const singleWrap = document.getElementById('scheduledOutstandingDownloadSingleDateWrap');
    const rangeWrap = document.getElementById('scheduledOutstandingDownloadRangeWrap');
    const inceptionWrap = document.getElementById('scheduledOutstandingDownloadInceptionWrap');
    if (singleWrap) singleWrap.style.display = mode === 'single_day' ? '' : 'none';
    if (rangeWrap) rangeWrap.style.display = mode === 'date_range' ? 'grid' : 'none';
    if (inceptionWrap) inceptionWrap.style.display = mode === 'from_inception' ? 'grid' : 'none';
}

function renderScheduledReportSendTabState() {
    const dailyBtn = document.getElementById('scheduledReportSendDailyTabBtn');
    const outstandingBtn = document.getElementById('scheduledReportSendOutstandingTabBtn');
    const dailySection = document.getElementById('scheduledReportSendDailySection');
    const outstandingSection = document.getElementById('scheduledReportSendOutstandingSection');
    const isOutstanding = currentScheduledReportSendTab === 'outstanding';
    if (dailyBtn) {
        dailyBtn.style.background = isOutstanding ? '' : '#003366';
        dailyBtn.style.color = isOutstanding ? '' : '#fff';
        dailyBtn.style.border = isOutstanding ? '' : 'none';
    }
    if (outstandingBtn) {
        outstandingBtn.style.background = isOutstanding ? '#003366' : '';
        outstandingBtn.style.color = isOutstanding ? '#fff' : '';
        outstandingBtn.style.border = isOutstanding ? 'none' : '';
    }
    if (dailySection) dailySection.style.display = isOutstanding ? 'none' : '';
    if (outstandingSection) outstandingSection.style.display = isOutstanding ? '' : 'none';
}

function renderScheduledReportDownloadTabState() {
    const dailyBtn = document.getElementById('scheduledReportDownloadDailyTabBtn');
    const outstandingBtn = document.getElementById('scheduledReportDownloadOutstandingTabBtn');
    const dailySection = document.getElementById('scheduledReportDownloadDailySection');
    const outstandingSection = document.getElementById('scheduledReportDownloadOutstandingSection');
    const isOutstanding = currentScheduledReportDownloadTab === 'outstanding';
    if (dailyBtn) {
        dailyBtn.style.background = isOutstanding ? '' : '#003366';
        dailyBtn.style.color = isOutstanding ? '' : '#fff';
        dailyBtn.style.border = isOutstanding ? '' : 'none';
    }
    if (outstandingBtn) {
        outstandingBtn.style.background = isOutstanding ? '#003366' : '';
        outstandingBtn.style.color = isOutstanding ? '#fff' : '';
        outstandingBtn.style.border = isOutstanding ? 'none' : '';
    }
    if (dailySection) dailySection.style.display = isOutstanding ? 'none' : '';
    if (outstandingSection) outstandingSection.style.display = isOutstanding ? '' : 'none';
}

function buildManualScheduledReportPayload() {
    if (currentScheduledReportSendTab === 'outstanding') {
        return buildOutstandingReportSelection({
            dashboardElementId: 'scheduledOutstandingDashboardSelect',
            modeElementId: 'scheduledOutstandingSendMode',
            singleDateElementId: 'scheduledOutstandingReportDate',
            rangeStartElementId: 'scheduledOutstandingRangeStartDate',
            rangeEndElementId: 'scheduledOutstandingRangeEndDate',
            inceptionEndElementId: 'scheduledOutstandingInceptionEndDate'
        });
    }
    const mode = String(document.getElementById('scheduledReportSendMode')?.value || 'single_day').trim();
    if (mode === 'date_range') {
        const rangeStartDateKey = String(document.getElementById('scheduledReportRangeStartDate')?.value || '').trim();
        const rangeEndDateKey = String(document.getElementById('scheduledReportRangeEndDate')?.value || '').trim();
        if (!rangeStartDateKey || !rangeEndDateKey) {
            throw new Error('Choose both start date and end date for the report range.');
        }
        return {
            mode: 'date_range',
            payload: { rangeStartDateKey, rangeEndDateKey },
            label: `${rangeStartDateKey} to ${rangeEndDateKey}`
        };
    }
    if (mode === 'from_inception') {
        const rangeEndDateKey = String(document.getElementById('scheduledReportInceptionEndDate')?.value || '').trim();
        if (!rangeEndDateKey) {
            throw new Error('Choose the end date for the inception report.');
        }
        return {
            mode: 'from_inception',
            payload: { rangeStartDateKey: REPORT_INCEPTION_START_DATE, rangeEndDateKey },
            label: `${REPORT_INCEPTION_LABEL} to ${rangeEndDateKey}`
        };
    }
    const reportDateKey = String(document.getElementById('scheduledReportManualDate')?.value || '').trim();
    if (!reportDateKey) {
        throw new Error('Choose the report date you want to send.');
    }
    return {
        mode: 'single_day',
        payload: { reportDateKey },
        label: reportDateKey
    };
}

function buildOutstandingReportSelection({
    dashboardElementId,
    modeElementId,
    singleDateElementId,
    rangeStartElementId,
    rangeEndElementId,
    inceptionEndElementId
} = {}) {
    const dashboard = String(document.getElementById(dashboardElementId)?.value || 'all').trim().toLowerCase() || 'all';
    const option = OUTSTANDING_REPORT_OPTIONS.find((item) => item.id === dashboard) || OUTSTANDING_REPORT_OPTIONS[0];
    const mode = String(document.getElementById(modeElementId)?.value || 'single_day').trim();
    if (mode === 'date_range') {
        const rangeStartDateKey = String(document.getElementById(rangeStartElementId)?.value || '').trim() || getPreviousScheduledReportDateKey();
        const rangeEndDateKey = String(document.getElementById(rangeEndElementId)?.value || '').trim() || getPreviousScheduledReportDateKey();
        return {
            mode: 'outstanding_range',
            payload: { rangeStartDateKey, rangeEndDateKey, outstandingDashboard: dashboard },
            label: `${option.label} Outstanding - ${rangeStartDateKey} to ${rangeEndDateKey}`,
            reportOptions: {
                reportDateKey: '',
                rangeStartDateKey,
                rangeEndDateKey,
                dashboard
            }
        };
    }
    if (mode === 'from_inception') {
        const rangeEndDateKey = String(document.getElementById(inceptionEndElementId)?.value || '').trim() || getPreviousScheduledReportDateKey();
        return {
            mode: 'outstanding_inception',
            payload: { rangeStartDateKey: REPORT_INCEPTION_START_DATE, rangeEndDateKey, outstandingDashboard: dashboard },
            label: `${option.label} Outstanding - ${REPORT_INCEPTION_LABEL} to ${rangeEndDateKey}`,
            reportOptions: {
                reportDateKey: '',
                rangeStartDateKey: REPORT_INCEPTION_START_DATE,
                rangeEndDateKey,
                dashboard
            }
        };
    }
    const reportDateKey = String(document.getElementById(singleDateElementId)?.value || '').trim() || getPreviousScheduledReportDateKey();
    return {
        mode: 'outstanding',
        payload: { reportDateKey, outstandingDashboard: dashboard },
        label: `${option.label} Outstanding - ${reportDateKey}`,
        reportOptions: {
            reportDateKey,
            rangeStartDateKey: '',
            rangeEndDateKey: '',
            dashboard
        }
    };
}

function buildOutstandingDownloadSelection() {
    return buildOutstandingReportSelection({
        dashboardElementId: 'scheduledOutstandingDownloadDashboardSelect',
        modeElementId: 'scheduledOutstandingDownloadMode',
        singleDateElementId: 'scheduledOutstandingDownloadDate',
        rangeStartElementId: 'scheduledOutstandingDownloadRangeStartDate',
        rangeEndElementId: 'scheduledOutstandingDownloadRangeEndDate',
        inceptionEndElementId: 'scheduledOutstandingDownloadInceptionEndDate'
    });
}

async function sendSelectedScheduledReport(selection, {
    setStatus = () => {},
    successMessage = 'Selected report sent successfully.',
    busyMessage = null
} = {}) {
    const status = await getScheduledReportBackendStatus();
    if (status.enabled !== true) {
        setStatus('Daily report email is disabled in settings.', 'warning', describeScheduledReportStatus(status));
        return { ok: false, skipped: true, reason: 'scheduled-report-disabled' };
    }
    if (!Array.isArray(status.recipients) || !status.recipients.length) {
        setStatus('No recipients are configured for scheduled report emails.', 'warning', describeScheduledReportStatus(status));
        return { ok: false, skipped: true, reason: 'no-recipients' };
    }

    const apiBaseUrl = getEmailApiBaseUrl();
    const idToken = await currentUser.getIdToken(true);
    setStatus(busyMessage || `Sending report for ${selection.label}...`, 'info', describeScheduledReportStatus(status));

    let requestResult = await fetchJsonWithTimeout(`${apiBaseUrl}/api/scheduled-report/send-now`, {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'Authorization': `Bearer ${idToken}`
        },
        body: JSON.stringify(selection.payload)
    }, 45000);

    if (requestResult.response.status === 409 || String(requestResult.data?.error || '').trim() === 'already-sent') {
        const confirmed = await openScheduledReportConfirmModal({
            title: 'Report Already Sent',
            heroTitle: 'Custom report was already sent',
            message: `A report for ${selection.label} has already been sent. Do you still want to resend it?`,
            note: 'Continuing will resend this same report to the configured recipient list.',
            confirmLabel: 'Resend Report'
        });
        if (!confirmed) {
            setStatus(`Manual resend cancelled for ${selection.label}.`, 'info', describeScheduledReportStatus(status));
            return { ok: false, skipped: true, reason: 'cancelled' };
        }
        requestResult = await fetchJsonWithTimeout(`${apiBaseUrl}/api/scheduled-report/send-now`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${idToken}`
            },
            body: JSON.stringify({ ...selection.payload, forceResend: true })
        }, 45000);
    }

    const result = requestResult.data || {};
    if (!requestResult.response.ok || result?.ok === false) {
        throw new Error(String(result?.error || 'Failed to send selected report.'));
    }

    const details = [
        `Report sent: ${String(result?.reportLabel || selection.label).trim() || selection.label}`,
        `Excel file: ${String(result?.attachmentFileName || '-').trim() || '-'}`,
        `Sent count: ${Number(result?.sentCount || 0)}`,
        `Failed count: ${Number(result?.failedCount || 0)}`
    ];
    const refreshedStatus = await getScheduledReportBackendStatus().catch(() => null);
    setStatus(successMessage, 'success', details);
    setScheduledReportSendStatus(successMessage, 'success', details, refreshedStatus);
    return { ok: true, result, details, status: refreshedStatus };
}

async function sendPrebuiltScheduledWorkbook({
    report,
    reportLabel,
    setStatus = () => {},
    successMessage = 'Selected report sent successfully.',
    busyMessage = null,
    forceResend = false
} = {}) {
    const artifact = await buildDailyReportWorkbookArtifact(report);
    if (!artifact) return { ok: false, skipped: true, reason: 'no-artifact' };

    const status = await getScheduledReportBackendStatus();
    if (status.enabled !== true) {
        setStatus('Daily report email is disabled in settings.', 'warning', describeScheduledReportStatus(status));
        return { ok: false, skipped: true, reason: 'scheduled-report-disabled' };
    }
    if (!Array.isArray(status.recipients) || !status.recipients.length) {
        setStatus('No recipients are configured for scheduled report emails.', 'warning', describeScheduledReportStatus(status));
        return { ok: false, skipped: true, reason: 'no-recipients' };
    }

    const apiBaseUrl = getEmailApiBaseUrl();
    const idToken = await currentUser.getIdToken(true);
    const normalizedLabel = String(reportLabel || artifact.report?.reportLabel || '').trim() || 'Outstanding Report';
    setStatus(busyMessage || `Sending report for ${normalizedLabel}...`, 'info', describeScheduledReportStatus(status));

    const bodyPayload = {
        reportLabel: normalizedLabel,
        attachmentFileName: artifact.fileName,
        attachmentDataUri: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${arrayBufferToBase64(artifact.buffer)}`,
        reportType: artifact.isOutstanding ? 'outstanding' : 'daily',
        outstandingDashboard: artifact.report?.selectedDashboard || '',
        reportDateKey: String(artifact.report?.dateKey || '').trim(),
        rangeStartDateKey: String(artifact.report?.rangeStartDateKey || '').trim(),
        rangeEndDateKey: String(artifact.report?.rangeEndDateKey || '').trim(),
        forceResend: forceResend === true
    };

    let requestResult = await fetchJsonWithTimeout(`${apiBaseUrl}/api/scheduled-report/send-workbook`, {
        method: 'POST',
        headers: {
            'Content-Type': 'application/json',
            'Authorization': `Bearer ${idToken}`
        },
        body: JSON.stringify(bodyPayload)
    }, 60000);

    if (requestResult.response.status === 409 || String(requestResult.data?.error || '').trim() === 'already-sent') {
        const confirmed = await openScheduledReportConfirmModal({
            title: 'Report Already Sent',
            heroTitle: 'Custom report was already sent',
            message: `A report for ${normalizedLabel} has already been sent. Do you still want to resend it?`,
            note: 'Continuing will resend this exact workbook to the configured recipient list.',
            confirmLabel: 'Resend Report'
        });
        if (!confirmed) {
            setStatus(`Manual resend cancelled for ${normalizedLabel}.`, 'info', describeScheduledReportStatus(status));
            return { ok: false, skipped: true, reason: 'cancelled' };
        }
        bodyPayload.forceResend = true;
        requestResult = await fetchJsonWithTimeout(`${apiBaseUrl}/api/scheduled-report/send-workbook`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${idToken}`
            },
            body: JSON.stringify(bodyPayload)
        }, 60000);
    }

    const result = requestResult.data || {};
    if (!requestResult.response.ok || result?.ok === false) {
        throw new Error(String(result?.error || 'Failed to send selected report.'));
    }

    const details = [
        `Report sent: ${String(result?.reportLabel || normalizedLabel).trim() || normalizedLabel}`,
        `Excel file: ${String(result?.attachmentFileName || artifact.fileName).trim() || artifact.fileName}`,
        `Sent count: ${Number(result?.sentCount || 0)}`,
        `Failed count: ${Number(result?.failedCount || 0)}`
    ];
    const refreshedStatus = await getScheduledReportBackendStatus().catch(() => null);
    setStatus(successMessage, 'success', details);
    setScheduledReportSendStatus(successMessage, 'success', details, refreshedStatus);
    return { ok: true, result, details, status: refreshedStatus };
}

function arrayBufferToBase64(buffer) {
    const bytes = new Uint8Array(buffer);
    const chunkSize = 0x8000;
    let binary = '';
    for (let index = 0; index < bytes.length; index += chunkSize) {
        const chunk = bytes.subarray(index, index + chunkSize);
        binary += String.fromCharCode.apply(null, Array.from(chunk));
    }
    return btoa(binary);
}

async function fetchJsonWithTimeout(url, options = {}, timeoutMs = 20000) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);
    try {
        const response = await fetch(url, { ...options, signal: controller.signal });
        const data = await response.json().catch(() => ({}));
        return { response, data };
    } finally {
        clearTimeout(timer);
    }
}

async function getScheduledReportBackendStatus() {
    const apiBaseUrl = getEmailApiBaseUrl();
    if (!apiBaseUrl) {
        throw new Error('Scheduled report sender backend URL is not configured.');
    }
    if (!currentUser) {
        throw new Error('You must be signed in to verify sender status.');
    }
    const idToken = await currentUser.getIdToken(true);
    const { response, data } = await fetchJsonWithTimeout(`${apiBaseUrl}/api/scheduled-report/status`, {
        method: 'GET',
        headers: {
            'Authorization': `Bearer ${idToken}`
        }
    }, 15000);
    if (!response.ok || data?.ok === false) {
        throw new Error(String(data?.error || 'Failed to check scheduled report sender status.'));
    }
    return data;
}

function describeScheduledReportStatus(status = {}) {
    const details = [
        `Report date: ${String(status.reportDateKey || '-').trim() || '-'}`,
        `Lagos time now: ${String(status.currentLagosTime || '-').trim() || '-'}`,
        `Configured send time: ${String(status.sendTime || '-').trim() || '-'}`,
        `Recipients loaded: ${Array.isArray(status.recipients) ? status.recipients.length : 0}`,
        `EmailJS backend config: ${status.emailJsConfigured === true ? 'Ready' : 'Missing or incomplete'}`
    ];
    const lastRun = status.lastRun || null;
    if (lastRun) {
        details.push(`Last run status: ${String(lastRun.status || '-').trim() || '-'}`);
        if (lastRun.trigger) details.push(`Last run trigger: ${String(lastRun.trigger || '-').trim() || '-'}`);
        if (lastRun.sendTime) details.push(`Last run configured time: ${String(lastRun.sendTime || '-').trim() || '-'}`);
        if (lastRun.sentCount !== undefined) details.push(`Last run sent count: ${Number(lastRun.sentCount || 0)}`);
        if (lastRun.failedCount !== undefined) details.push(`Last run failed count: ${Number(lastRun.failedCount || 0)}`);
    }
    return details;
}

function getScheduledReportLogTone(type = 'info') {
    const tones = {
        success: { border: '#86efac', background: '#f0fdf4', color: '#166534', title: 'Report Logs Ready' },
        error: { border: '#fca5a5', background: '#fef2f2', color: '#991b1b', title: 'Report Logs Error' },
        warning: { border: '#fcd34d', background: '#fffbeb', color: '#92400e', title: 'Report Logs Attention' },
        info: { border: '#bfdbfe', background: '#eff6ff', color: '#1d4ed8', title: 'Report Logs Info' }
    };
    return tones[type] || tones.info;
}

function setScheduledReportLogsBanner(message = '', type = 'info', details = []) {
    const host = document.getElementById('scheduledReportLogsBanner');
    if (!host) return;
    const text = String(message || '').trim();
    if (!text && (!Array.isArray(details) || !details.length)) {
        host.style.display = 'none';
        host.innerHTML = '';
        return;
    }
    const tone = getScheduledReportLogTone(type);
    host.style.display = 'block';
    host.style.borderColor = tone.border;
    host.style.background = tone.background;
    host.style.color = tone.color;
    host.innerHTML = `
        <div style="font-weight:700;margin-bottom:${details.length ? '6px' : '0'};">${escapeHtml(tone.title)}</div>
        <div>${escapeHtml(text)}</div>
        ${details.length ? `<div style="margin-top:8px;">${details.map((line) => `<div>${escapeHtml(line)}</div>`).join('')}</div>` : ''}
    `;
}

function setScheduledReportLogsInlineStatus(message = '', type = 'info') {
    const host = document.getElementById('scheduledReportLogsInlineStatus');
    if (!host) return;
    const text = String(message || '').trim();
    if (!text && !lastScheduledReportLogSnapshot) {
        host.style.display = 'none';
        host.innerHTML = '';
        return;
    }
    const tone = getScheduledReportLogTone(type);
    const snapshotMarkup = lastScheduledReportLogSnapshot ? buildScheduledReportMiniReport(lastScheduledReportLogSnapshot) : '';
    host.style.display = 'block';
    host.innerHTML = `
        <div style="padding:12px 14px;border-radius:12px;border:1px solid ${tone.border};background:${tone.background};color:${tone.color};font-size:13px;line-height:1.6;">
            ${text ? `<div style="font-weight:700;margin-bottom:6px;">${escapeHtml(text)}</div>` : ''}
            ${snapshotMarkup || '<div style="color:#64748b;">No scheduled report log snapshot available yet.</div>'}
        </div>
    `;
}

function buildScheduledReportLogSummaryCards(status = {}) {
    const summary = status.todaySummary || {};
    const lastRun = status.lastRun || null;
    const cards = [
        {
            tone: summary.hasSentForReportDate ? 'approved' : 'pending',
            label: 'Report Day Status',
            value: summary.hasSentForReportDate ? 'Sent' : 'Not Sent',
            icon: summary.hasSentForReportDate ? 'fa-circle-check' : 'fa-clock'
        },
        {
            tone: 'pending',
            label: 'Today Runs',
            value: String(Number(summary.totalRuns || 0)),
            icon: 'fa-list-check'
        },
        {
            tone: 'approved',
            label: 'Manual Runs',
            value: String(Number(summary.manualRuns || 0)),
            icon: 'fa-hand-pointer'
        },
        {
            tone: 'approved',
            label: 'Auto Runs',
            value: String(Number(summary.autoRuns || 0)),
            icon: 'fa-robot'
        },
        {
            tone: Number(summary.failedRuns || 0) > 0 ? 'rejected' : 'approved',
            label: 'Failed Runs',
            value: String(Number(summary.failedRuns || 0)),
            icon: Number(summary.failedRuns || 0) > 0 ? 'fa-triangle-exclamation' : 'fa-circle-check'
        },
        {
            tone: 'pending',
            label: 'Last Event',
            value: lastRun?.eventTime || '-',
            icon: 'fa-calendar-check'
        }
    ];
    return cards.map((card) => `
        <div class="stat-card ${card.tone}">
            <div class="stat-content">
                <div>
                    <div class="stat-label">${escapeHtml(card.label)}</div>
                    <div class="stat-value" style="font-size:${card.label === 'Last Event' ? '18px' : '28px'};">${escapeHtml(card.value)}</div>
                </div>
                <i class="fas ${card.icon} stat-icon"></i>
            </div>
        </div>
    `).join('');
}

function buildScheduledReportLogRows(runs = []) {
    if (!Array.isArray(runs) || !runs.length) {
        return '<tr><td colspan="7" class="no-data">No scheduled report activity has been logged yet.</td></tr>';
    }
    return runs.map((run) => {
        const statusText = String(run.status || '-').trim() || '-';
        const statusLower = statusText.toLowerCase();
        const badgeClass = statusLower === 'sent' || statusLower === 'partial'
            ? 'approved'
            : (statusLower === 'failed' ? 'rejected' : 'pending');
        const reportWindow = run.rangeStartDateKey && run.rangeEndDateKey && run.rangeStartDateKey !== run.rangeEndDateKey
            ? `${run.rangeStartDateKey} to ${run.rangeEndDateKey}`
            : (run.reportDateKey || '-');
        const recipientsText = `${Number(run.sentCount || 0)}/${Number(run.recipientsCount || 0)}`;
        return `
            <tr>
                <td>${escapeHtml(run.eventTime || '-')}</td>
                <td>
                    <strong>${escapeHtml(run.reportLabel || reportWindow)}</strong>
                    <div style="font-size:12px;color:#64748b;margin-top:4px;">Key: ${escapeHtml(run.runKey || run.reportDateKey || '-')}</div>
                </td>
                <td>
                    <div>${escapeHtml(humanizeScheduledReportTrigger(run.trigger))}</div>
                    ${run.resendRequested ? '<div style="font-size:12px;color:#b45309;margin-top:4px;">Resend requested</div>' : ''}
                </td>
                <td><span class="status-badge ${badgeClass}">${escapeHtml(statusText)}</span></td>
                <td>
                    <div>Sent: ${Number(run.sentCount || 0)}</div>
                    <div style="font-size:12px;color:#64748b;margin-top:4px;">Failed: ${Number(run.failedCount || 0)} | Total: ${escapeHtml(recipientsText)}</div>
                    ${run.error ? `<div style="font-size:12px;color:#991b1b;margin-top:4px;">${escapeHtml(run.error)}</div>` : ''}
                </td>
                <td>${escapeHtml(run.attachmentFileName || '-')}</td>
                <td>${escapeHtml(run.sendTime || '-')}</td>
            </tr>
        `;
    }).join('');
}

function renderScheduledReportLogsFromStatus(status = {}) {
    const summaryHost = document.getElementById('scheduledReportLogsSummary');
    const body = document.getElementById('scheduledReportLogsTableBody');
    const updatedAt = document.getElementById('scheduledReportLogsUpdatedAt');
    if (summaryHost) summaryHost.innerHTML = buildScheduledReportLogSummaryCards(status);
    const runs = Array.isArray(status.recentRuns) && status.recentRuns.length
        ? status.recentRuns
        : (Array.isArray(status.todayRuns) ? status.todayRuns : []);
    if (body) body.innerHTML = buildScheduledReportLogRows(runs);
    if (updatedAt) updatedAt.textContent = `Last checked: ${status.currentLagosTime || '-'}`;
}

async function renderScheduledReportLogs(forceRefresh = false) {
    if (!forceRefresh && lastScheduledReportLogSnapshot) {
        renderScheduledReportLogsFromStatus(lastScheduledReportLogSnapshot);
        return;
    }
    const summaryHost = document.getElementById('scheduledReportLogsSummary');
    const body = document.getElementById('scheduledReportLogsTableBody');
    const updatedAt = document.getElementById('scheduledReportLogsUpdatedAt');
    if (summaryHost) summaryHost.innerHTML = '';
    if (body) body.innerHTML = '<tr><td colspan="7" class="no-data">Loading scheduled report logs...</td></tr>';
    if (updatedAt) updatedAt.textContent = 'Checking sender activity...';
    setScheduledReportLogsBanner('Checking scheduled report log history...', 'info');
    try {
        const status = await getScheduledReportBackendStatus();
        lastScheduledReportLogSnapshot = status;
        renderScheduledReportLogsFromStatus(status);
        setScheduledReportLogsInlineStatus('Report log snapshot updated.', 'success');
        const detailLines = [
            `Report day in focus: ${String(status.reportDateKey || '-').trim() || '-'}`,
            `Configured send time: ${String(status.sendTime || '-').trim() || '-'}`,
            `Recipients configured: ${Array.isArray(status.recipients) ? status.recipients.length : 0}`
        ];
        if (status.enabled !== true) {
            setScheduledReportLogsInlineStatus('Scheduled daily report email is disabled right now.', 'warning');
            setScheduledReportLogsBanner('Scheduled daily report email is currently disabled in settings.', 'warning', detailLines);
            return;
        }
        setScheduledReportLogsBanner('Scheduled report logs loaded successfully.', 'success', detailLines);
    } catch (error) {
        const message = String(error?.name === 'AbortError' ? 'Timed out while loading scheduled report logs.' : (error?.message || 'Failed to load scheduled report logs.'));
        if (body) body.innerHTML = `<tr><td colspan="7" class="no-data">${escapeHtml(message)}</td></tr>`;
        if (updatedAt) updatedAt.textContent = 'Last checked: failed';
        setScheduledReportLogsInlineStatus(message, 'error');
        setScheduledReportLogsBanner(message, 'error');
    }
}

const ROLE_PERMISSION_FIELDS = [
    { key: 'uploaderCanUpload', label: 'Uploader Can Upload' },
    { key: 'reviewerReviewAccessEnabled', label: 'Reviewer Review Access' },
    { key: 'reviewerCanApprove', label: 'Reviewer Can Approve' },
    { key: 'reviewerCanReject', label: 'Reviewer Can Reject' },
    { key: 'rsaCanApprove', label: 'RSA Can Approve' },
    { key: 'rsaCanReject', label: 'RSA Can Reject' },
    { key: 'superAdminCanEditAgentRecords', label: 'Super Admin Can Edit Agent Records' },
    { key: 'superAdminCanClearCache', label: 'Super Admin Can Clear Cache' }
];

const DOCUMENT_REQUIREMENT_ROLE_FIELDS = [
    { key: 'uploader_level_1', label: 'Uploader Level 1' },
    { key: 'uploader_level_2', label: 'Uploader Level 2' },
    { key: 'reviewer', label: 'Reviewer' },
    { key: 'rsa_level_1', label: 'RSA Level 1' },
    { key: 'rsa_level_2', label: 'RSA Level 2' },
    { key: 'admin', label: 'Admin' },
    { key: 'super_admin', label: 'Super Admin' },
    { key: 'payment', label: 'Payment' }
];

const NOTIFICATION_TEMPLATE_FIELDS = [
    { key: 'submissionReceived', label: 'Submission Received' },
    { key: 'reviewerApproved', label: 'Reviewer Approved' },
    { key: 'reviewerRejected', label: 'Reviewer Rejected' },
    { key: 'rsaRejected', label: 'RSA Rejected' },
    { key: 'sentToPfa', label: 'Sent To PFA' },
    { key: 'paid', label: 'Paid' }
];

const SETTINGS_SUBTAB_META = {
    system: {
        title: 'General Settings',
        description: 'Open a section from General to manage system availability, announcements, and upload limits in a focused modal workspace.'
    },
    workflow: {
        title: 'Workflow Settings',
        description: 'Open a workflow section to manage round robin, routing, review rules, and workflow wording.'
    },
    commission: {
        title: 'Data Rules Settings',
        description: 'Open a data rules section to manage PFAs, banks, document boxes, pricing, import columns, and house number setup.'
    },
    notifications: {
        title: 'Notifications Settings',
        description: 'Open a notifications section to control alert channels and edit notification copy without crowding the page.'
    },
    access: {
        title: 'Access Settings',
        description: 'Open an access section to manage user levels, RSA round robin inclusion, and workflow permissions.'
    },
    security: {
        title: 'Security Settings',
        description: 'Open a security section to manage session timing, audit retention, cache refresh, and forced sign-outs.'
    }
};

const SETTINGS_DROPDOWN_TABS = [
    { id: 'system', label: 'General', icon: 'fa-sliders' },
    { id: 'workflow', label: 'Workflow', icon: 'fa-gears' },
    { id: 'commission', label: 'Data Rules', icon: 'fa-database' },
    { id: 'notifications', label: 'Notifications', icon: 'fa-bell' },
    { id: 'access', label: 'Access', icon: 'fa-key' },
    { id: 'security', label: 'Security', icon: 'fa-lock' }
];

const SETTINGS_CARD_ICON_MAP = {
    'General Controls': 'fa-sliders',
    'Upload Limits': 'fa-cloud-arrow-up',
    'Bank Management': 'fa-building-columns',
    'PFA List': 'fa-list-check',
    'Round Robin Controls': 'fa-rotate',
    'Review Rules': 'fa-list-check',
    'Document Requirements Manager': 'fa-folder-tree',
    'Bulk Import Required Columns': 'fa-file-arrow-up',
    'Routing Policy Settings': 'fa-route',
    'Status / Workflow Labels': 'fa-tag',
    'Commission and Pricing': 'fa-percent',
    'Property Type Amount Range': 'fa-chart-column',
    'House Number Rules': 'fa-house-circle-check',
    'Messages and Alerts': 'fa-bell',
    'Scheduled Report Emails': 'fa-paper-plane',
    'Notification Templates': 'fa-envelope-open-text',
    'Access Levels': 'fa-user-shield',
    'RSA Round Robin Control': 'fa-user-check',
    'Role Permissions': 'fa-key',
    'Security and Audit': 'fa-lock',
    'Cache and Session Control': 'fa-shield-halved'
};

const superAdminName = document.getElementById('superAdminName');
const pageTitle = document.getElementById('pageTitle');
const notification = document.getElementById('notification');
const settingsSectionModal = document.getElementById('settingsSectionModal');
const settingsSectionModalTitle = document.getElementById('settingsSectionModalTitle');
const settingsSectionModalHeroTitle = document.getElementById('settingsSectionModalHeroTitle');
const settingsSectionModalDescription = document.getElementById('settingsSectionModalDescription');
const settingsSectionModalIcon = document.getElementById('settingsSectionModalIcon');
const settingsSectionModalContentHost = document.getElementById('settingsSectionModalContentHost');
const settingsModalStorage = document.getElementById('settingsModalStorage');
const settingsDropdownNav = document.getElementById('settingsDropdownNav');

function setCountBadge(id, count) {
    const badge = document.getElementById(id);
    if (!badge) return;
    badge.textContent = String(count);
    badge.style.display = 'inline-block';
}

function updateNavigationCounts() {
    const securityUsers = allUsers.filter((u) => {
        const role = String(u.role || '').toLowerCase();
        const status = String(u.status || 'active').toLowerCase();
        return ['super_admin', 'admin', 'reports_monitoring', 'reviewer', 'rsa', 'payment'].includes(role) && status !== 'active';
    }).length;
    setCountBadge('globalNavCount', currentTab === 'global' && globalSubmissionStats
        ? globalSubmissionStats.total
        : allSubmissions.length);
    setCountBadge('adminsNavCount', currentTab === 'global' && globalUsersCount !== null
        ? globalUsersCount
        : allUsers.length);
    setCountBadge('routingRulesNavCount', allRoutingRules.length);
    setCountBadge('auditNavCount', allAudits.length);
    setCountBadge('securityNavCount', securityUsers);
}

function showNotification(message, type = 'info') {
    if (!notification) return;
    const iconMap = {
        success: 'fa-circle-check',
        error: 'fa-circle-xmark',
        warning: 'fa-triangle-exclamation',
        info: 'fa-circle-info'
    };
    const titleMap = {
        success: 'Success',
        error: 'Action Failed',
        warning: 'Attention',
        info: 'Notice'
    };
    const safeType = ['success', 'error', 'warning', 'info'].includes(type) ? type : 'info';
    notification.innerHTML = `
        <div class="notification-icon"><i class="fas ${iconMap[safeType]}"></i></div>
        <div class="notification-copy">
            <strong>${titleMap[safeType]}</strong>
            <span>${escapeHtml(message)}</span>
        </div>
    `;
    notification.className = `notification ${safeType}`;
    notification.style.display = 'block';
    requestAnimationFrame(() => notification.classList.add('show'));
    clearTimeout(showNotification._timer);
    showNotification._timer = setTimeout(() => {
        notification.classList.remove('show');
        setTimeout(() => { notification.style.display = 'none'; }, 220);
    }, 3200);
}

function normalizeAccessUserSearch(value = '') {
    return String(value || '').trim().toLowerCase();
}

function updateAccessSearchInputs() {
    const normalized = currentAccessUserSearch;
    const accessInput = document.getElementById('accessUserSearchInput');
    const rsaInput = document.getElementById('rsaRoundRobinSearchInput');
    if (accessInput && accessInput.value !== normalized) accessInput.value = normalized;
    if (rsaInput && rsaInput.value !== normalized) rsaInput.value = normalized;
}

function getAccessSearchMatch(user = {}) {
    const query = currentAccessUserSearch;
    if (!query) return true;
    const haystacks = [
        user.fullName,
        user.email,
        user.role,
        `level ${getUserRoleLevel(user)}`
    ].map((item) => String(item || '').toLowerCase());
    return haystacks.some((item) => item.includes(query));
}

function escapeHtml(text) {
    if (!text) return '';
    const div = document.createElement('div');
    div.textContent = String(text);
    return div.innerHTML;
}

function normalizeEmail(email) {
    return String(email || '').trim().toLowerCase();
}

function prettyJson(value) {
    try {
        return JSON.stringify(value, null, 2);
    } catch (_) {
        return '';
    }
}

function parseJsonTextarea(id, fallback) {
    const raw = String(document.getElementById(id)?.value || '').trim();
    if (!raw) return fallback;
    try {
        return JSON.parse(raw);
    } catch (_) {
        throw new Error(`Invalid JSON in ${id}`);
    }
}

function parseLinesTextarea(id) {
    return String(document.getElementById(id)?.value || '')
        .split(/\r?\n/)
        .map((line) => line.trim())
        .filter(Boolean);
}

function normalizeEmailList(values = []) {
    const seen = new Set();
    const emails = [];
    values.forEach((value) => {
        const email = normalizeEmail(value);
        if (!email || seen.has(email)) return;
        seen.add(email);
        emails.push(email);
    });
    return emails;
}

function getScheduledReportRecipients() {
    return normalizeEmailList(parseLinesTextarea('settingScheduledReportRecipients'));
}

function syncScheduledReportRecipientsTextarea(emails = []) {
    const field = document.getElementById('settingScheduledReportRecipients');
    if (!field) return;
    field.value = normalizeEmailList(emails).join('\n');
}

function getScheduledReportSelectableUsers(searchTerm = '') {
    const term = String(searchTerm || '').trim().toLowerCase();
    return allUsers
        .filter((user) => normalizeEmail(user?.email))
        .filter((user) => {
            if (!term) return true;
            const haystack = [
                user?.fullName,
                user?.email,
                user?.role,
                user?.department,
                user?.location
            ].map((value) => String(value || '').toLowerCase()).join(' ');
            return haystack.includes(term);
        })
        .sort((a, b) => {
            const emailCompare = normalizeEmail(a?.email).localeCompare(normalizeEmail(b?.email));
            if (emailCompare !== 0) return emailCompare;
            return String(a?.fullName || '').localeCompare(String(b?.fullName || ''));
        });
}

function renderScheduledReportAvailableUsers(searchTerm = '') {
    const select = document.getElementById('scheduledReportAvailableUsers');
    if (!select) return;
    const selectedRecipients = new Set(getScheduledReportRecipients());
    const users = getScheduledReportSelectableUsers(searchTerm);
    if (!users.length) {
        select.innerHTML = '<option value="">No matching users found</option>';
        return;
    }
    select.innerHTML = users.map((user) => {
        const email = normalizeEmail(user?.email);
        const fullName = String(user?.fullName || email.split('@')[0] || 'User').trim();
        const role = String(user?.role || 'user').trim() || 'user';
        const selectedTag = selectedRecipients.has(email) ? ' [Added]' : '';
        return `<option value="${escapeHtml(email)}">${escapeHtml(fullName)} - ${escapeHtml(email)} - ${escapeHtml(role)}${escapeHtml(selectedTag)}</option>`;
    }).join('');
}

function renderScheduledReportSelectedRecipients() {
    const host = document.getElementById('scheduledReportSelectedRecipients');
    if (!host) return;
    const recipients = getScheduledReportRecipients();
    if (!recipients.length) {
        host.innerHTML = '<div style="color:#94a3b8;font-size:13px;">No recipients selected yet.</div>';
        return;
    }
    host.innerHTML = recipients.map((email) => {
        const user = allUsers.find((entry) => normalizeEmail(entry?.email) === email);
        const label = String(user?.fullName || email).trim();
        return `
            <span style="display:inline-flex;align-items:center;gap:8px;padding:8px 10px;border-radius:999px;background:#eff6ff;border:1px solid #bfdbfe;color:#1e3a8a;font-size:13px;">
                <span><strong>${escapeHtml(label)}</strong><br><span style="font-size:11px;color:#64748b;">${escapeHtml(email)}</span></span>
                <button type="button" data-scheduled-report-remove="${escapeHtml(email)}" style="border:none;background:transparent;color:#b91c1c;font-weight:700;cursor:pointer;">x</button>
            </span>
        `;
    }).join('');
    host.querySelectorAll('[data-scheduled-report-remove]').forEach((btn) => {
        btn.addEventListener('click', () => {
            const email = normalizeEmail(btn.getAttribute('data-scheduled-report-remove'));
            if (!email) return;
            removeScheduledReportRecipients([email]);
        });
    });
}

function refreshScheduledReportRecipientPicker() {
    const searchInput = document.getElementById('scheduledReportRecipientSearch');
    renderScheduledReportAvailableUsers(searchInput?.value || '');
    renderScheduledReportSelectedRecipients();
}

function addScheduledReportRecipients(emails = []) {
    const recipients = normalizeEmailList([...getScheduledReportRecipients(), ...emails]);
    syncScheduledReportRecipientsTextarea(recipients);
    refreshScheduledReportRecipientPicker();
}

function removeScheduledReportRecipients(emails = []) {
    const blocked = new Set(normalizeEmailList(emails));
    const recipients = getScheduledReportRecipients().filter((email) => !blocked.has(email));
    syncScheduledReportRecipientsTextarea(recipients);
    refreshScheduledReportRecipientPicker();
}

function slugifyDocumentRequirementId(value) {
    return String(value || '')
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 80);
}

function formatSettingLabel(value) {
    return String(value || '')
        .replaceAll('_', ' ')
        .replace(/\b\w/g, (char) => char.toUpperCase());
}

function normalizeHouseNumberRulesForUi(value) {
    const source = value && typeof value === 'object' && !Array.isArray(value) ? value : {};
    return Object.entries(source).map(([propertyType, rule]) => ({
        propertyType,
        mode: String(rule?.mode || 'alpha_suffix').trim() || 'alpha_suffix',
        prefix: String(rule?.prefix || '').trim(),
        startNumber: Number(rule?.startNumber || 0),
        startLetter: String(rule?.startLetter || '').trim(),
        startPrefix: String(rule?.startPrefix || '').trim()
    }));
}

function getRoleLabel(role) {
    const normalized = String(role || 'uploader').toLowerCase();
    if (normalized === 'super_admin') return 'Super Admin';
    if (normalized === 'admin') return 'Admin';
    if (normalized === 'reports_monitoring') return 'Audit';
    if (normalized === 'reviewer' || normalized === 'viewer') return 'Reviewer';
    if (normalized === 'rsa') return 'RSA';
    if (normalized === 'payment') return 'Payment';
    return 'Uploader';
}

function getUserWhatsApp(user = {}) {
    return String(user.whatsappNumber || user.whatsapp || user.phone || user.phoneNumber || '').trim();
}

function splitWhatsApp(user = {}) {
    const code = String(user.whatsappCode || '').trim();
    const local = String(user.whatsappLocalNumber || '').replace(/\D/g, '');
    if (code || local) return { code, local };

    const whatsapp = getUserWhatsApp(user);
    if (!whatsapp) return { code: '+234', local: '' };
    const digits = whatsapp.replace(/\D/g, '');
    return {
        code: whatsapp.startsWith('+') && digits.length > 10 ? `+${digits.slice(0, digits.length - 10)}` : '+234',
        local: digits.slice(-10)
    };
}

async function ensureCurrentUserProfileAtUid(user, profileDocSnap) {
    if (!user?.uid || !profileDocSnap?.exists()) return profileDocSnap;
    if (profileDocSnap.id === user.uid) return profileDocSnap;

    const profileData = profileDocSnap.data() || {};
    const normalizedEmail = normalizeEmail(user.email);
    const profileEmail = normalizeEmail(profileData.email);

    if (!normalizedEmail || profileEmail !== normalizedEmail) return profileDocSnap;
    if (String(profileData.uid || '').trim() !== user.uid) return profileDocSnap;

    const uidRef = doc(db, 'users', user.uid);
    const uidSnap = await getDoc(uidRef);
    if (uidSnap.exists()) return uidSnap;

    await setDoc(uidRef, {
        ...profileData,
        uid: user.uid,
        email: normalizedEmail,
        updatedAt: serverTimestamp(),
        migratedFromDocId: profileDocSnap.id
    }, { merge: true });

    return await getDoc(uidRef);
}

async function ensureCurrentSuperAdminWritableProfile() {
    if (!currentUser?.uid || !currentUser?.email) return null;

    const uidRef = doc(db, 'users', currentUser.uid);
    const uidSnap = await getDoc(uidRef);
    if (uidSnap.exists()) return uidSnap;

    const normalizedEmail = normalizeEmail(currentUser.email);
    const normalizedRole = String(currentUserData?.role || 'super_admin').trim().toLowerCase();
    const normalizedStatus = String(currentUserData?.status || 'active').trim().toLowerCase();
    const allowedRoles = new Set(['uploader', 'admin', 'super_admin', 'reviewer', 'rsa', 'payment', 'reports_monitoring']);
    const allowedStatuses = new Set(['pending', 'active', 'deactivated']);

    await setDoc(uidRef, {
        ...(currentUserData || {}),
        uid: currentUser.uid,
        email: normalizedEmail,
        role: allowedRoles.has(normalizedRole) ? normalizedRole : 'super_admin',
        status: allowedStatuses.has(normalizedStatus) ? normalizedStatus : 'active',
        updatedAt: serverTimestamp()
    }, { merge: true });

    return await getDoc(uidRef);
}

function formatDate(ts) {
    return formatAppDateTime(ts, '-');
}

const ONLINE_STALE_MS = 3 * 60 * 1000;

function timestampToMillis(value) {
    if (!value) return 0;
    if (typeof value.toMillis === 'function') return value.toMillis();
    if (typeof value.toDate === 'function') return value.toDate().getTime();
    const parsed = new Date(value).getTime();
    return Number.isFinite(parsed) ? parsed : 0;
}

function isRecentlyOnline(user = {}) {
    const lastSeenMs = timestampToMillis(user.lastSeenAt || user.lastLoginAt);
    return user.isOnline === true && lastSeenMs > 0 && Date.now() - lastSeenMs <= ONLINE_STALE_MS;
}

function formatUserLastLogin(u = {}) {
    return isRecentlyOnline(u)
        ? '<span class="status-badge approved">Online</span>'
        : escapeHtml(formatDate(u.lastLogoutAt || u.lastSeenAt || u.lastLoginAt));
}

const reportDateKeyFormatter = new Intl.DateTimeFormat('en-CA', {
    timeZone: 'Africa/Lagos',
    year: 'numeric',
    month: '2-digit',
    day: '2-digit'
});

function getLagosDateKey(date = new Date()) {
    return reportDateKeyFormatter.format(date);
}

function getPreviousScheduledReportDateKey(baseDate = new Date()) {
    const prior = new Date(baseDate);
    prior.setDate(prior.getDate() - 1);
    return getLagosDateKey(prior);
}

function getTimestampMillis(value) {
    if (!value) return 0;
    try {
        if (typeof value.toMillis === 'function') return value.toMillis();
        if (typeof value.seconds === 'number') return value.seconds * 1000;
        if (typeof value.toDate === 'function') return value.toDate().getTime();
    } catch (_) {}
    const parsed = new Date(value).getTime();
    return Number.isFinite(parsed) ? parsed : 0;
}

function getDateKey(value) {
    const ms = getTimestampMillis(value);
    if (!ms) return '';
    return getLagosDateKey(new Date(ms));
}

function isSameReportDate(value, dateKey) {
    return getDateKey(value) === String(dateKey || '').trim();
}

function isDateKeyWithinRange(value, startDateKey, endDateKey) {
    const dateKey = getDateKey(value);
    if (!dateKey) return false;
    const start = String(startDateKey || '').trim();
    const end = String(endDateKey || '').trim();
    if (!start || !end) return false;
    return dateKey >= start && dateKey <= end;
}

function parseMoneyValue(value) {
    const num = Number(String(value ?? '').replace(/[^0-9.\-]/g, ''));
    return Number.isFinite(num) ? num : 0;
}

function roundDownToThousand(value) {
    return Math.max(0, Math.floor(Number(value || 0) / 1000) * 1000);
}

function roundDownToNearestThousand(value) {
    const num = Number(value || 0);
    return Math.max(0, Math.floor(num / 1000) * 1000);
}

function roundUpToNearestThousand(value) {
    const num = Number(value || 0);
    return Math.max(0, Math.ceil(num / 1000) * 1000);
}

function calculateTenorFromDob(dobString = '') {
    if (!dobString) return '';
    const birthDate = new Date(dobString);
    if (Number.isNaN(birthDate.getTime())) return '';
    const today = new Date();
    let age = today.getFullYear() - birthDate.getFullYear();
    const monthDiff = today.getMonth() - birthDate.getMonth();
    if (monthDiff < 0 || (monthDiff === 0 && today.getDate() < birthDate.getDate())) age -= 1;
    const tenor = 60 - age;
    return Number.isFinite(tenor) ? String(Math.max(0, tenor)) : '';
}

async function ensureCustomerEditPropertyConfigLoaded() {
    if (currentPropertyRules.length && currentHouseNumberRules.length) return;
    try {
        const defaults = getDefaultSystemSettings();
        const settings = await getSystemSettings(db, { force: false });
        currentPropertyRules = Array.isArray(settings.propertyRules) && settings.propertyRules.length
            ? settings.propertyRules.map((rule) => ({ ...rule }))
            : (defaults.propertyRules || []).map((rule) => ({ ...rule }));
        currentHouseNumberRules = normalizeHouseNumberRulesForUi(settings.houseNumberRules || defaults.houseNumberRules || {});
    } catch (_) {
        const defaults = getDefaultSystemSettings();
        currentPropertyRules = (defaults.propertyRules || []).map((rule) => ({ ...rule }));
        currentHouseNumberRules = normalizeHouseNumberRulesForUi(defaults.houseNumberRules || {});
    }
}

function determineCustomerEditPropertyByRsa(rsaAmount) {
    const amount = Number(rsaAmount || 0);
    if (!amount) return null;
    const rules = currentPropertyRules.length ? currentPropertyRules : (getDefaultSystemSettings().propertyRules || []);
    return rules.find((rule) => amount >= Number(rule.min || 0) && amount <= Number(rule.max || 0)) || null;
}

function getCustomerEditHouseNumberRule(propertyType = '') {
    const normalizedType = String(propertyType || '').trim();
    if (!normalizedType) return null;
    const rules = currentHouseNumberRules.length
        ? currentHouseNumberRules
        : normalizeHouseNumberRulesForUi(getDefaultSystemSettings().houseNumberRules || {});
    return rules.find((rule) => String(rule.propertyType || '').trim().toLowerCase() === normalizedType.toLowerCase()) || null;
}

function customerEditHouseCounterDocId(propertyType = '') {
    const key = String(propertyType || '')
        .trim()
        .toLowerCase()
        .replace(/[^a-z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '');
    return key ? `house_${key}` : '';
}

function customerEditLettersToIndex(value = '') {
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
    const text = String(value || '').trim().toUpperCase();
    if (!text) return 0;
    let result = 0;
    for (const char of text) {
        const pos = alphabet.indexOf(char);
        if (pos < 0) continue;
        result = (result * 26) + pos + 1;
    }
    return Math.max(0, result - 1);
}

function customerEditIndexToLetters(index = 0) {
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ';
    let value = Number(index);
    if (!Number.isFinite(value) || value < 0) value = 0;
    let text = '';
    let current = Math.floor(value);
    do {
        text = alphabet[current % 26] + text;
        current = Math.floor(current / 26) - 1;
    } while (current >= 0);
    return text;
}

function formatCustomerEditGeneratedHouseNumber(rule = {}, index = 0) {
    const safeIndex = Math.max(0, Number(index) || 0);
    if (!rule) return '';
    if (rule.mode === 'alpha_suffix') {
        const startLetterIndex = customerEditLettersToIndex(rule.startLetter);
        const firstSpan = 26 - startLetterIndex;
        if (safeIndex < firstSpan) {
            return `${rule.prefix}${rule.startNumber}${customerEditIndexToLetters(startLetterIndex + safeIndex)}`;
        }
        const remainder = safeIndex - firstSpan;
        const numberOffset = Math.floor(remainder / 26) + 1;
        const suffixIndex = remainder % 26;
        return `${rule.prefix}${Number(rule.startNumber || 0) + numberOffset}${customerEditIndexToLetters(suffixIndex)}`;
    }
    if (rule.mode === 'block_100') {
        const firstSpan = 101 - Number(rule.startNumber || 0);
        if (safeIndex < firstSpan) {
            return `${rule.startPrefix}${Number(rule.startNumber || 0) + safeIndex}`;
        }
        const remainder = safeIndex - firstSpan;
        const prefixOffset = Math.floor(remainder / 100) + 1;
        const numberValue = (remainder % 100) + 1;
        return `${customerEditIndexToLetters(customerEditLettersToIndex(rule.startPrefix) + prefixOffset)}${numberValue}`;
    }
    if (rule.mode === 'house_infinite') {
        return `House ${Number(rule.startNumber || 0) + safeIndex}`;
    }
    if (rule.mode === 'house_block_100') {
        const firstSpan = 101 - Number(rule.startNumber || 0);
        if (safeIndex < firstSpan) {
            return `House ${rule.startPrefix}${Number(rule.startNumber || 0) + safeIndex}`;
        }
        const remainder = safeIndex - firstSpan;
        const prefixOffset = Math.floor(remainder / 100) + 1;
        const numberValue = (remainder % 100) + 1;
        return `House ${customerEditIndexToLetters(customerEditLettersToIndex(rule.startPrefix) + prefixOffset)}${numberValue}`;
    }
    return '';
}

async function getCustomerEditNextHouseNumberPreview(propertyType = '') {
    const rule = getCustomerEditHouseNumberRule(propertyType);
    const counterId = customerEditHouseCounterDocId(propertyType);
    if (!rule || !counterId) return '';
    try {
        const counterSnap = await getDoc(doc(db, 'houseNumberCounters', counterId));
        const lastIndex = counterSnap.exists() ? Number(counterSnap.data()?.lastIndex) : -1;
        return formatCustomerEditGeneratedHouseNumber(rule, Number.isFinite(lastIndex) ? lastIndex + 1 : 0);
    } catch (_) {
        return '';
    }
}

function shouldReplaceCustomerEditHouseNumber(nextPropertyType = '') {
    const existingPropertyType = String(getCustomerDetailValue(currentCustomerEditSubmission || {}, 'propertyType') || '').trim();
    const existingHouseNumber = String(getCustomerDetailValue(currentCustomerEditSubmission || {}, 'houseNumber') || '').trim();
    const currentHouseNumber = String(document.getElementById('customer-edit-houseNumber')?.value || '').trim();
    if (!currentHouseNumber) return true;
    if (nextPropertyType && existingPropertyType && nextPropertyType.toLowerCase() !== existingPropertyType.toLowerCase()) return true;
    return !existingHouseNumber;
}

async function syncCustomerEditDerivedPropertyFields() {
    await ensureCustomerEditPropertyConfigLoaded();
    const sequence = ++customerEditHouseNumberPreviewSequence;
    const rsaBalanceInput = document.getElementById('customer-edit-rsaBalance') || document.getElementById('customerEditRsaBalance');
    const rsa25PercentInput = document.getElementById('customer-edit-rsa25') || document.getElementById('customerEditRsa25Percent');
    if (!rsaBalanceInput || !rsa25PercentInput) return;

    const rsaBalance = parseMoneyValue(rsaBalanceInput.value);
    const rsa25Percent = parseMoneyValue(rsa25PercentInput.value);
    const rule = determineCustomerEditPropertyByRsa(rsaBalance);
    const propertyTypeInput = document.getElementById('customer-edit-propertyType');
    const propertyValueInput = document.getElementById('customer-edit-propertyValue');
    const facilityFeeInput = document.getElementById('customer-edit-facilityFee');
    const loanAmountInput = document.getElementById('customer-edit-loanAmount');
    const houseNumberInput = document.getElementById('customer-edit-houseNumber');
    const tenorInput = document.getElementById('customer-edit-tenor');
    const dobInput = document.getElementById('customer-edit-dob');

    if (!rule) {
        if (!rsaBalance) {
            if (propertyTypeInput) propertyTypeInput.value = '';
            if (propertyValueInput) propertyValueInput.value = '';
            if (facilityFeeInput) facilityFeeInput.value = '';
            if (loanAmountInput) loanAmountInput.value = '';
            if (houseNumberInput && shouldReplaceCustomerEditHouseNumber('')) houseNumberInput.value = '';
        }
        if (tenorInput && dobInput?.value) tenorInput.value = calculateTenorFromDob(dobInput.value);
        return;
    }

    const rounded25 = rsa25Percent || roundDownToNearestThousand(rsaBalance * 0.25);
    if (propertyTypeInput) propertyTypeInput.value = String(rule.name || '');
    if (propertyValueInput) propertyValueInput.value = String(rule.value || '');
    if (facilityFeeInput) facilityFeeInput.value = String(rule.fee || '');
    if (loanAmountInput) loanAmountInput.value = String(roundUpToNearestThousand(Number(rule.value || 0) - rounded25));
    if (tenorInput && dobInput?.value) tenorInput.value = calculateTenorFromDob(dobInput.value);

    if (houseNumberInput && shouldReplaceCustomerEditHouseNumber(rule.name)) {
        const preview = await getCustomerEditNextHouseNumberPreview(rule.name);
        if (sequence === customerEditHouseNumberPreviewSequence && preview) {
            houseNumberInput.value = preview;
        }
    }
}

async function handleRsaBalanceChangeForCustomerEdit() {
    const rsaBalanceInput = document.getElementById('customer-edit-rsaBalance') || document.getElementById('customerEditRsaBalance');
    const rsa25PercentInput = document.getElementById('customer-edit-rsa25') || document.getElementById('customerEditRsa25Percent');
    if (!rsaBalanceInput || !rsa25PercentInput) return;
    const rsaBalance = parseMoneyValue(rsaBalanceInput.value);
    if (rsaBalance > 0) {
        const rsa25Percent = roundDownToNearestThousand(rsaBalance * 0.25);
        rsa25PercentInput.value = String(rsa25Percent);
    } else if (!String(rsaBalanceInput.value || '').trim()) {
        rsa25PercentInput.value = '';
    }
    await syncCustomerEditDerivedPropertyFields();
}

async function handleRsaTwentyFiveChangeForCustomerEdit() {
    const rsaBalanceInput = document.getElementById('customer-edit-rsaBalance') || document.getElementById('customerEditRsaBalance');
    const rsa25PercentInput = document.getElementById('customer-edit-rsa25') || document.getElementById('customerEditRsa25Percent');
    if (!rsaBalanceInput || !rsa25PercentInput) return;
    const rsa25Percent = parseMoneyValue(rsa25PercentInput.value);
    if (rsa25Percent > 0) {
        rsaBalanceInput.value = String(rsa25Percent * 4);
    } else if (!String(rsa25PercentInput.value || '').trim()) {
        rsaBalanceInput.value = '';
    }
    await syncCustomerEditDerivedPropertyFields();
}

function getSubmissionRsaBalance(sub = {}) {
    return parseMoneyValue(sub?.customerDetails?.rsaBalance || sub?.rsaBalance || 0);
}

function getSubmissionTwentyFivePercent(sub = {}) {
    const stored = parseMoneyValue(sub?.customerDetails?.rsa25Percent || sub?.rsa25Percent || 0);
    if (stored > 0) return roundDownToThousand(stored);
    return roundDownToThousand(getSubmissionRsaBalance(sub) * 0.25);
}

function getSubmissionCommissionOnePercent(sub = {}) {
    const base = getSubmissionTwentyFivePercent(sub);
    return Number((base * 0.01).toFixed(2));
}

function getSubmissionCommissionAmountForDisplay(sub = {}) {
    const base = getSubmissionTwentyFivePercent(sub);
    return getSubmissionCommissionAmount(sub, base);
}

function getUserDisplayNameByEmail(email = '') {
    const normalized = normalizeEmail(email);
    if (!normalized) return 'Unassigned';
    const user = allUsers.find((entry) => normalizeEmail(entry.email) === normalized);
    return String(user?.fullName || normalized).trim();
}

const BACKDATE_STAGE_DEFINITIONS = [
    {
        key: 'upload',
        label: 'Application Uploaded',
        description: 'Uploader dashboard ownership',
        timestampField: 'uploadedAt',
        timestampGetter: getSubmissionOriginalUploadAt,
        // Keep every legacy upload-date alias aligned so older and newer dashboards
        // all display the exact date and time entered in the backdate editor.
        mirrorTimestampFields: ['effectiveUploadedAt', 'originalUploadedAt', 'firstUploadedAt', 'initialUploadedAt', 'submittedAt'],
        personField: 'uploadedBy',
        roles: ['uploader', 'reviewer', 'rsa', 'admin', 'super_admin']
    },
    {
        key: 'reviewer',
        label: 'Reviewer Stage',
        description: 'Reviewer tab assignment',
        timestampField: 'reviewedAt',
        timestampGetter: getSubmissionApprovalEntryAt,
        personField: 'assignedTo',
        mirrorPersonFields: ['reviewedBy'],
        roles: ['reviewer']
    },
    {
        key: 'rsa',
        label: 'RSA Stage',
        description: 'RSA tab assignment',
        timestampField: 'rsaAssignedAt',
        timestampGetter: getSubmissionRsaEntryAt,
        personField: 'assignedToRSA',
        roles: ['rsa']
    },
    {
        key: 'final_submission',
        label: 'Processing to PFA',
        description: 'RSA officer who submitted to PFA',
        timestampField: 'finalSubmittedAt',
        timestampGetter: getSubmissionFinalSubmissionEntryAt,
        mirrorTimestampFields: ['effectiveFinalSubmittedAt', 'rsaSubmittedAt', 'finalSubmissionAt', 'rsaSubmissionAt'],
        personField: 'assignedToRSA',
        mirrorPersonFields: ['finalSubmittedBy', 'rsaSubmittedBy'],
        roles: ['rsa']
    },
    {
        key: 'payment',
        label: 'Payment Stage',
        description: 'Payment tab assignment',
        timestampField: 'paymentAssignedAt',
        timestampGetter: getSubmissionPaymentEntryAt,
        personField: 'assignedToPayment',
        roles: ['payment']
    },
    {
        key: 'paid',
        label: 'Paid',
        description: 'Payment officer for paid record',
        timestampField: 'paidAt',
        timestampGetter: getSubmissionPaidEntryAt,
        personField: 'assignedToPayment',
        mirrorPersonFields: ['paidBy'],
        roles: ['payment']
    },
    {
        key: 'cleared',
        label: 'Cleared',
        description: 'Payment officer for cleared record',
        timestampField: 'clearedAt',
        timestampGetter: getSubmissionClearedEntryAt,
        personField: 'assignedToPayment',
        mirrorPersonFields: ['clearedBy'],
        roles: ['payment']
    }
];

const BACKDATE_RESTORABLE_FIELDS = new Set([
    ...BACKDATE_STAGE_DEFINITIONS.flatMap((stage) => [
        stage.timestampField,
        ...(stage.mirrorTimestampFields || []),
        stage.personField,
        ...(stage.mirrorPersonFields || [])
    ]),
    'commissionRate'
]);

const BACKDATE_ASSIGNMENT_FIELDS = new Set([
    'uploadedBy',
    'assignedTo',
    'reviewedBy',
    'assignedToRSA',
    'finalSubmittedBy',
    'rsaSubmittedBy',
    'assignedToPayment',
    'paidBy',
    'clearedBy'
]);

function createBackdateRestoreSnapshot(submission = {}, changes = []) {
    const storedSnapshot = submission?.backdateRestoreStatus === 'available'
        && submission?.backdateRestoreSnapshot?.values
        ? submission.backdateRestoreSnapshot
        : null;
    const existing = storedSnapshot || getLegacyBackdateRestoreSnapshot(submission.id || '');
    const values = { ...(existing?.values || {}) };

    changes.forEach((change) => {
        const field = String(change?.field || '').trim();
        if (!BACKDATE_RESTORABLE_FIELDS.has(field) || Object.prototype.hasOwnProperty.call(values, field)) return;
        const exists = Object.prototype.hasOwnProperty.call(submission, field);
        values[field] = {
            exists,
            value: exists ? (submission[field] ?? null) : null
        };
    });

    return {
        version: 1,
        capturedAtIso: existing?.capturedAtIso || new Date().toISOString(),
        capturedBy: existing?.capturedBy || currentUser?.email || '',
        values
    };
}

function getLegacyBackdateRestoreSnapshot(submissionId = '', auditEntries = allAudits) {
    const entries = auditEntries
        .filter((entry) => entry.action === 'application_backdated' && entry.submissionId === submissionId)
        .sort((a, b) => getTimestampMillis(a.timestamp) - getTimestampMillis(b.timestamp));
    const values = {};

    entries.forEach((entry) => {
        (Array.isArray(entry.changes) ? entry.changes : []).forEach((change) => {
            const field = String(change?.field || '').trim();
            if (!BACKDATE_RESTORABLE_FIELDS.has(field) || Object.prototype.hasOwnProperty.call(values, field)) return;
            const oldValue = change?.oldValue;
            if (!String(oldValue || '').trim()) {
                values[field] = { exists: false, value: null };
                return;
            }
            const stage = BACKDATE_STAGE_DEFINITIONS.find((item) => item.timestampField === field);
            if (stage) {
                const date = new Date(oldValue);
                if (Number.isFinite(date.getTime())) values[field] = { exists: true, value: date };
                return;
            }
            if (field === 'commissionRate') {
                const percent = Number.parseFloat(String(oldValue).replace('%', ''));
                if (Number.isFinite(percent)) values[field] = { exists: true, value: percent / 100 };
                return;
            }
            values[field] = { exists: true, value: String(oldValue) };
        });
    });

    return Object.keys(values).length
        ? { version: 1, capturedAtIso: '', capturedBy: '', values, legacy: true }
        : null;
}

async function fetchLegacyBackdateRestoreSnapshot(submissionId = '') {
    if (!submissionId) return null;
    const snap = await getDocs(query(
        collection(db, 'audit'),
        where('submissionId', '==', submissionId)
    ));
    const entries = snap.docs.map((entry) => ({ id: entry.id, ...entry.data() }));
    return getLegacyBackdateRestoreSnapshot(submissionId, entries);
}

function getBackdateRestoreSnapshot(submission = {}) {
    if (submission?.backdateRestoreStatus === 'restored') return null;
    if (submission?.backdateRestoreSnapshot?.values && Object.keys(submission.backdateRestoreSnapshot.values).length) {
        return submission.backdateRestoreSnapshot;
    }
    return getLegacyBackdateRestoreSnapshot(submission.id || '');
}

const CUSTOMER_EDIT_FIELDS = [
    { key: 'name', label: 'Customer Name', type: 'text' },
    { key: 'dob', label: 'Date of Birth', type: 'date' },
    { key: 'email', label: 'Email', type: 'email' },
    { key: 'phone', label: 'Phone', type: 'text' },
    { key: 'nin', label: 'NIN', type: 'text' },
    { key: 'address', label: 'Address', type: 'text', wide: true },
    { key: 'accountNo', label: 'Account Number', type: 'text' },
    { key: 'accountBank', label: 'Account Bank', type: 'text' },
    { key: 'accountName', label: 'Account Name', type: 'text' },
    { key: 'employer', label: 'Employer', type: 'text' },
    { key: 'originatingTP', label: 'Originating TP', type: 'text' },
    { key: 'mortgageLoanApplicationFormDate', label: 'Mortgage Loan Application Form Date', type: 'date' },
    { key: 'pfa', label: 'PFA', type: 'text' },
    { key: 'penNo', label: 'PEN Number', type: 'text' },
    { key: 'rsaStatementDate', label: 'RSA Statement Date', type: 'date' },
    { key: 'rsaBalance', label: 'RSA Balance', type: 'number', step: '0.01' },
    { key: 'rsa25', label: '25% RSA Balance', type: 'number', step: '0.01' },
    { key: 'propertyType', label: 'Property Type', type: 'text' },
    { key: 'propertyValue', label: 'Property Value', type: 'number', step: '0.01' },
    { key: 'facilityFee', label: 'Facility Fee', type: 'number', step: '0.01' },
    { key: 'loanAmount', label: 'Loan Amount', type: 'number', step: '0.01' },
    { key: 'houseNumber', label: 'House Number', type: 'text' },
    { key: 'tenor', label: 'Tenor', type: 'text' }
];

function getRejectionReason(sub = {}) {
    return String(sub?.latestRejectionReason || sub?.previousRejectionReason || sub?.comment || '').trim();
}

function getRejectionOfficerName(sub = {}) {
    if (getRejectionCount(sub) <= 0 && !getRejectionReason(sub)) return '';
    const rejectedBy = String(sub?.latestRejectedBy || sub?.previousRejectedBy || '').trim();
    if (rejectedBy) return getUserDisplayNameByEmail(rejectedBy);
    const stage = String(sub?.latestRejectedStage || '').trim().toLowerCase();
    if (stage === 'rsa') return getUserDisplayNameByEmail(sub?.assignedToRSA || '');
    if (stage === 'payment') return getUserDisplayNameByEmail(sub?.assignedToPayment || '');
    return getUserDisplayNameByEmail(sub?.reviewedBy || sub?.assignedTo || '');
}

function getRejectionCount(sub = {}) {
    const history = Array.isArray(sub?.rejectionHistory) ? sub.rejectionHistory.filter((entry) => {
        if (typeof entry === 'string') return String(entry).trim();
        return String(entry?.reason || '').trim();
    }) : [];
    if (history.length) return history.length;
    return getRejectionReason(sub) ? 1 : 0;
}

function formatMoneyForSheet(value) {
    const num = Number(value || 0);
    return num ? num : '';
}

function formatMoneyPreview(value) {
    const num = Number(value || 0);
    if (!Number.isFinite(num) || num === 0) return '-';
    return num.toLocaleString('en-NG', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function getPreviewStatus(sub = {}) {
    return String(sub.status || '').replace(/_/g, ' ');
}

function compareGroupedRows(a = {}, b = {}) {
    const ownerA = String(a.owner || '').toLowerCase();
    const ownerB = String(b.owner || '').toLowerCase();
    if (ownerA !== ownerB) return ownerA.localeCompare(ownerB);

    const assignedA = String(a.assignedAt || a.uploadedAt || '').toLowerCase();
    const assignedB = String(b.assignedAt || b.uploadedAt || '').toLowerCase();
    if (assignedA !== assignedB) return assignedA.localeCompare(assignedB);

    const stageA = String(a.stageTime || a.paidAt || a.clearedAt || '').toLowerCase();
    const stageB = String(b.stageTime || b.paidAt || b.clearedAt || '').toLowerCase();
    if (stageA !== stageB) return stageA.localeCompare(stageB);

    return String(a.customerName || '').toLowerCase().localeCompare(String(b.customerName || '').toLowerCase());
}

function buildUploaderSheetRows(records = []) {
    return records.map((sub) => ({
        owner: getUserDisplayNameByEmail(sub.uploadedBy),
        customerName: sub.customerName || '',
        rsaBalance: formatMoneyForSheet(getSubmissionRsaBalance(sub)),
        rsa25: formatMoneyForSheet(getSubmissionTwentyFivePercent(sub)),
        commission: formatMoneyForSheet(getSubmissionCommissionOnePercent(sub)),
        status: String(sub.status || '').replace(/_/g, ' '),
        uploadedAt: formatDate(getSubmissionOriginalUploadAt(sub)),
        rejectionReason: getRejectionReason(sub),
        rejectionOfficer: getRejectionOfficerName(sub),
        rejectionCount: getRejectionCount(sub)
    }));
}

function buildReviewerSheetRows(records = []) {
    return records
        .filter((sub) => normalizeEmail(sub.assignedTo))
        .map((sub) => ({
            owner: getUserDisplayNameByEmail(sub.assignedTo),
            customerName: sub.customerName || '',
            uploaderName: getUserDisplayNameByEmail(sub.uploadedBy),
            rsaBalance: formatMoneyForSheet(getSubmissionRsaBalance(sub)),
            rsa25: formatMoneyForSheet(getSubmissionTwentyFivePercent(sub)),
            commission: formatMoneyForSheet(getSubmissionCommissionOnePercent(sub)),
            status: String(sub.status || '').replace(/_/g, ' '),
            assignedAt: formatDate(getSubmissionReviewEntryAt(sub)),
            rejectionReason: getRejectionReason(sub),
            rejectionCount: getRejectionCount(sub)
        }));
}

function buildRsaSheetRows(records = []) {
    return records
        .filter((sub) => normalizeEmail(sub.assignedToRSA))
        .map((sub) => ({
            owner: getUserDisplayNameByEmail(sub.assignedToRSA),
            customerName: sub.customerName || '',
            uploaderName: getUserDisplayNameByEmail(sub.uploadedBy),
            reviewerName: getUserDisplayNameByEmail(sub.assignedTo || sub.reviewedBy),
            rsaBalance: formatMoneyForSheet(getSubmissionRsaBalance(sub)),
            rsa25: formatMoneyForSheet(getSubmissionTwentyFivePercent(sub)),
            commission: formatMoneyForSheet(getSubmissionCommissionOnePercent(sub)),
            status: String(sub.status || '').replace(/_/g, ' '),
            assignedAt: formatDate(getSubmissionRsaEntryAt(sub)),
            stageTime: formatDate(getSubmissionFinalSubmissionEntryAt(sub)),
            rejectionReason: getRejectionReason(sub),
            rejectionCount: getRejectionCount(sub)
        }));
}

function buildPaymentSheetRows(records = []) {
    return records
        .filter((sub) => normalizeEmail(sub.assignedToPayment))
        .map((sub) => ({
            owner: getUserDisplayNameByEmail(sub.assignedToPayment),
            customerName: sub.customerName || '',
            uploaderName: getUserDisplayNameByEmail(sub.uploadedBy),
            rsaOfficerName: getUserDisplayNameByEmail(sub.assignedToRSA),
            rsaBalance: formatMoneyForSheet(getSubmissionRsaBalance(sub)),
            rsa25: formatMoneyForSheet(getSubmissionTwentyFivePercent(sub)),
            commission: formatMoneyForSheet(getSubmissionCommissionOnePercent(sub)),
            status: String(sub.status || '').replace(/_/g, ' '),
            assignedAt: formatDate(getSubmissionPaymentEntryAt(sub)),
        }));
}

function normalizeOutstandingRowForStage(row = {}, stageId = '') {
    const normalizedStage = String(stageId || '').trim().toLowerCase();
    return row;
}

function normalizeRsaReportRow(row = {}) {
    const normalized = {
        owner: row.owner || '',
        customerName: row.customerName || '',
        uploaderName: row.uploaderName || '',
        reviewerName: row.reviewerName || '',
        rsaBalance: row.rsaBalance ?? '',
        rsa25: row.rsa25 ?? '',
        commission: row.commission ?? '',
        status: row.status || '',
        assignedAt: row.assignedAt || '-'
    };
    if (Object.prototype.hasOwnProperty.call(row, 'reportDate')) {
        return { owner: normalized.owner, reportDate: row.reportDate || '-', ...Object.fromEntries(Object.entries(normalized).filter(([key]) => key !== 'owner')) };
    }
    return normalized;
}

function applySheetHeaderStyle(row) {
    row.eachCell((cell) => {
        cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F3B67' } };
        cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
        cell.border = {
            top: { style: 'thin', color: { argb: 'FFD1D5DB' } },
            left: { style: 'thin', color: { argb: 'FFD1D5DB' } },
            bottom: { style: 'thin', color: { argb: 'FFD1D5DB' } },
            right: { style: 'thin', color: { argb: 'FFD1D5DB' } }
        };
    });
}

function applySheetBodyStyle(row) {
    row.eachCell((cell) => {
        cell.font = { name: 'Calibri', size: 11 };
        cell.alignment = { vertical: 'middle', wrapText: true };
        cell.border = {
            top: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            left: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            bottom: { style: 'thin', color: { argb: 'FFE5E7EB' } },
            right: { style: 'thin', color: { argb: 'FFE5E7EB' } }
        };
    });
}

function renderGroupedSheet({ worksheet, reportTitle, summaryRows = [], groupRows = [], tableHeaders = [], columns = [], decimalColumns = [], integerColumns = [] }) {
    worksheet.columns = columns;
    const titleRow = worksheet.addRow([reportTitle]);
    worksheet.mergeCells(`A${titleRow.number}:${String.fromCharCode(64 + tableHeaders.length)}${titleRow.number}`);
    titleRow.getCell(1).font = { name: 'Calibri', size: 14, bold: true, color: { argb: 'FF0F3B67' } };

    summaryRows.forEach(([label, value]) => {
        const row = worksheet.addRow([label, value]);
        row.getCell(1).font = { bold: true };
    });

    worksheet.addRow([]);

    if (!groupRows.length) {
        worksheet.addRow(['No records found for the selected date.']);
        return;
    }

    let currentOwner = '';
    groupRows.forEach((item) => {
        if (item.owner !== currentOwner) {
            if (currentOwner) worksheet.addRow([]);
            currentOwner = item.owner;
            const ownerRow = worksheet.addRow([currentOwner]);
            worksheet.mergeCells(`A${ownerRow.number}:${String.fromCharCode(64 + tableHeaders.length)}${ownerRow.number}`);
            ownerRow.getCell(1).font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FF166534' } };
            ownerRow.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8F5E9' } };

            const headerRow = worksheet.addRow(tableHeaders);
            applySheetHeaderStyle(headerRow);
        }

        const dataRow = worksheet.addRow(Object.values(item).slice(1));
        applySheetBodyStyle(dataRow);
        dataRow.eachCell((cell, colNumber) => {
            if (decimalColumns.includes(colNumber) && typeof cell.value === 'number') {
                cell.numFmt = '#,##0.00';
            }
            if (integerColumns.includes(colNumber) && typeof cell.value === 'number') {
                cell.numFmt = '0';
            }
        });
    });
}

function buildDailyReportPreviewTable(sheet = {}) {
    const rows = Array.isArray(sheet.previewRows) ? sheet.previewRows : [];
    const headers = Array.isArray(sheet.previewHeaders) ? sheet.previewHeaders : [];
    if (!rows.length) {
        return '<div style="padding:18px;color:#64748b;">No records found for this sheet.</div>';
    }
    let currentOwner = '';
    const parts = [];
    rows.forEach((row) => {
        if (row.owner !== currentOwner) {
            if (currentOwner) parts.push('</tbody></table></div><div style="height:12px;"></div>');
            currentOwner = row.owner;
            parts.push(`
                <div style="padding:10px 12px;border:1px solid #dbe6f2;border-bottom:none;border-radius:12px 12px 0 0;background:#eefbf3;font-weight:700;color:#166534;">
                    ${escapeHtml(currentOwner)}
                </div>
                <div class="table-container" style="margin-bottom:0;">
                    <table class="documents-table">
                        <thead><tr>${headers.map((header) => `<th>${escapeHtml(header)}</th>`).join('')}</tr></thead>
                        <tbody>
            `);
        }
        parts.push(`
            <tr>
                ${row.previewValues.map((value) => `<td>${escapeHtml(String(value ?? '-'))}</td>`).join('')}
            </tr>
        `);
    });
    parts.push('</tbody></table></div>');
    return parts.join('');
}

function renderScheduledReportPreviewTab(tabId) {
    if (!currentScheduledReportPreview) return;
    const tabsHost = document.getElementById('scheduledReportPreviewTabs');
    const summaryHost = document.getElementById('scheduledReportPreviewSummary');
    const contentHost = document.getElementById('scheduledReportPreviewContent');
    const titleEl = document.getElementById('scheduledReportPreviewTitle');
    const sheet = currentScheduledReportPreview.sheets.find((item) => item.id === tabId) || currentScheduledReportPreview.sheets[0];
    if (!sheet || !tabsHost || !summaryHost || !contentHost) return;

    currentScheduledReportPreview.activeTab = sheet.id;
    if (titleEl) titleEl.innerHTML = `<i class="fas fa-file-excel"></i> ${escapeHtml(sheet.title)}`;

    tabsHost.innerHTML = currentScheduledReportPreview.sheets.map((item) => `
        <button
            type="button"
            class="action-btn"
            data-report-tab="${escapeHtml(item.id)}"
            style="${item.id === sheet.id ? 'background:#003366;color:#fff;border:none;' : 'background:#e2e8f0;color:#0f172a;border:none;'}"
        >
            ${escapeHtml(item.tabLabel)}
        </button>
    `).join('');
    tabsHost.querySelectorAll('[data-report-tab]').forEach((button) => {
        button.addEventListener('click', () => renderScheduledReportPreviewTab(button.getAttribute('data-report-tab')));
    });

    summaryHost.innerHTML = sheet.summaryRows.map(([label, value]) => `
        <div style="padding:12px 14px;border:1px solid #dbe6f2;border-radius:12px;background:#f8fbff;">
            <div style="font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.04em;">${escapeHtml(label)}</div>
            <div style="font-size:22px;font-weight:800;color:#0f3b67;margin-top:4px;">${escapeHtml(String(value))}</div>
        </div>
    `).join('');

    contentHost.innerHTML = buildDailyReportPreviewTable(sheet);
}

function openScheduledReportPreviewModal() {
    document.getElementById('scheduledReportPreviewModal')?.classList.add('active');
}

function closeScheduledReportPreviewModal() {
    document.getElementById('scheduledReportPreviewModal')?.classList.remove('active');
}

function buildDailyReportDefinition(reportDate) {
    const dateKey = String(reportDate || '').trim();
    if (!dateKey) {
        return null;
    }

    const submittedRecords = allSubmissions.filter((sub) => String(sub.status || '').toLowerCase() !== 'draft');
    const reviewerOutstandingRecords = submittedRecords.filter((sub) => String(sub.status || '').toLowerCase() === 'pending');
    const rsaOutstandingRecords = submittedRecords.filter((sub) => {
        const status = String(sub.status || '').toLowerCase();
        return ['approved', 'processing_to_pfa'].includes(status) && !sub.finalSubmitted && !sub.rsaSubmitted;
    });
    const paymentOutstandingRecords = submittedRecords.filter((sub) => {
        const status = String(sub.status || '').toLowerCase();
        return ['sent_to_pfa', 'rsa_submitted'].includes(status);
    });
    const uploaderRecords = submittedRecords.filter((sub) => isSameReportDate(getSubmissionReviewEntryAt(sub), dateKey));
    const reviewerRecords = submittedRecords.filter((sub) => normalizeEmail(sub.assignedTo) && isSameReportDate(getSubmissionReviewEntryAt(sub), dateKey));
    const rsaRecords = submittedRecords.filter((sub) => normalizeEmail(sub.assignedToRSA) && isSameReportDate(getSubmissionRsaEntryAt(sub), dateKey));
    const paymentRecords = submittedRecords.filter((sub) => normalizeEmail(sub.assignedToPayment) && isSameReportDate(getSubmissionPaymentEntryAt(sub), dateKey));
    const reviewerAttendedRecords = reviewerRecords.filter((sub) => !!tsToMillis(getSubmissionApprovalEntryAt(sub)));
    const rsaAttendedRecords = rsaRecords.filter((sub) => !!tsToMillis(getSubmissionFinalSubmissionEntryAt(sub)) || String(sub.status || '').toLowerCase() === 'rejected_by_rsa');
    const paymentAttendedRecords = paymentRecords.filter((sub) => !!tsToMillis(getSubmissionPaidEntryAt(sub)) || !!tsToMillis(getSubmissionClearedEntryAt(sub)) || String(sub.status || '').toLowerCase() === 'cleared');

    const uploaderRows = buildUploaderSheetRows(uploaderRecords).sort(compareGroupedRows);
    const reviewerRows = buildReviewerSheetRows(reviewerRecords).sort(compareGroupedRows);
    const rsaRows = buildRsaSheetRows(rsaRecords).map(normalizeRsaReportRow).sort(compareGroupedRows);
    const paymentRows = buildPaymentSheetRows(paymentRecords).sort(compareGroupedRows);

    return {
        dateKey,
        activeTab: 'uploader',
        sheets: [
            {
                id: 'uploader',
                tabLabel: 'Uploader',
                title: `Uploader Report - ${dateKey}`,
                summaryRows: [
                    ['Total Uploaded', uploaderRecords.length],
                    ['Pending', uploaderRecords.filter((sub) => String(sub.status || '').toLowerCase() === 'pending').length]
                ],
                rows: uploaderRows,
                excelHeaders: ['Customer Name', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'Uploaded Time', 'Reject Reason', 'Rejected By', 'Reject Count'],
                previewHeaders: ['Customer', 'RSA Bal', '25%', '1% Comm', 'Status', 'Uploaded', 'Rejected By', 'Reject Count'],
                previewRows: uploaderRows.map((row) => ({
                    owner: row.owner,
                    previewValues: [row.customerName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.uploadedAt, row.rejectionOfficer, String(row.rejectionCount || 0)]
                })),
                columns: [{ width: 28 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }, { width: 28 }, { width: 24 }, { width: 14 }],
                decimalColumns: [2, 3, 4],
                integerColumns: [9]
            },
            {
                id: 'reviewer',
                tabLabel: 'Reviewer',
                title: `Reviewer Report - ${dateKey}`,
                summaryRows: [
                    ['Total Received', reviewerRecords.length],
                    ['Attended To', reviewerAttendedRecords.length],
                    ['Pending', reviewerRecords.filter((sub) => String(sub.status || '').toLowerCase() === 'pending').length],
                    ['Total Outstanding', reviewerOutstandingRecords.length]
                ],
                rows: reviewerRows,
                excelHeaders: ['Customer Name', 'Uploader Name', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'Assigned Time', 'Reject Reason', 'Reject Count'],
                previewHeaders: ['Customer', 'Uploader', 'RSA Bal', '25%', '1% Comm', 'Status', 'Assigned', 'Reject Count'],
                previewRows: reviewerRows.map((row) => ({
                    owner: row.owner,
                    previewValues: [row.customerName, row.uploaderName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.assignedAt, String(row.rejectionCount || 0)]
                })),
                columns: [{ width: 28 }, { width: 24 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }, { width: 28 }, { width: 14 }],
                decimalColumns: [3, 4, 5],
                integerColumns: [9]
            },
            {
                id: 'rsa',
                tabLabel: 'RSA',
                title: `RSA Report - ${dateKey}`,
                summaryRows: [
                    ['Total Received', rsaRecords.length],
                    ['Attended To', rsaAttendedRecords.length],
                    ['Pending', rsaRecords.filter((sub) => ['approved', 'processing_to_pfa'].includes(String(sub.status || '').toLowerCase()) && !sub.finalSubmitted && !sub.rsaSubmitted).length],
                    ['Total Outstanding', rsaOutstandingRecords.length]
                ],
                rows: rsaRows,
                excelHeaders: ['Customer Name', 'Uploader Name', 'Reviewer Name', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'RSA Assigned Time'],
                previewHeaders: ['Customer', 'Uploader', 'Reviewer', 'RSA Bal', '25%', '1% Comm', 'Status', 'Assigned'],
                previewRows: rsaRows.map((row) => ({
                    owner: row.owner,
                    previewValues: [row.customerName, row.uploaderName, row.reviewerName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.assignedAt]
                })),
                columns: [{ width: 28 }, { width: 24 }, { width: 24 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }],
                decimalColumns: [4, 5, 6],
                integerColumns: []
            },
            {
                id: 'payment',
                tabLabel: 'Payment',
                title: `Payment Report - ${dateKey}`,
                summaryRows: [
                    ['Total Received', paymentRecords.length],
                    ['Attended To', paymentAttendedRecords.length],
                    ['Pending', paymentRecords.filter((sub) => ['sent_to_pfa', 'rsa_submitted'].includes(String(sub.status || '').toLowerCase())).length],
                    ['Total Outstanding', paymentOutstandingRecords.length]
                ],
                rows: paymentRows,
                excelHeaders: ['Customer Name', 'Uploader Name', 'RSA Officer', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'Payment Assigned Time'],
                previewHeaders: ['Customer', 'Uploader', 'RSA Officer', 'RSA Bal', '25%', '1% Comm', 'Status', 'Assigned'],
                previewRows: paymentRows.map((row) => ({
                    owner: row.owner,
                    previewValues: [row.customerName, row.uploaderName, row.rsaOfficerName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.assignedAt]
                })),
                columns: [{ width: 28 }, { width: 24 }, { width: 24 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }],
                decimalColumns: [4, 5, 6],
                integerColumns: []
            }
        ]
    };
}

function buildOutstandingReportDefinition({ reportDateKey = '', rangeStartDateKey = '', rangeEndDateKey = '', dashboard = 'all' } = {}) {
    const singleDateKey = String(reportDateKey || '').trim();
    const rangeStart = String(rangeStartDateKey || '').trim();
    const rangeEnd = String(rangeEndDateKey || '').trim();
    const hasRange = !!(rangeStart && rangeEnd);
    const startDateKey = hasRange ? (rangeStart <= rangeEnd ? rangeStart : rangeEnd) : '';
    const endDateKey = hasRange ? (rangeStart <= rangeEnd ? rangeEnd : rangeStart) : '';
    const dateKey = hasRange
        ? (startDateKey === REPORT_INCEPTION_START_DATE
            ? `${REPORT_INCEPTION_LABEL} to ${endDateKey}`
            : `${startDateKey} to ${endDateKey}`)
        : singleDateKey;
    if (!dateKey) return null;

    const submittedRecords = allSubmissions.filter((sub) => String(sub.status || '').toLowerCase() !== 'draft');
    const normalizedDashboard = String(dashboard || 'all').trim().toLowerCase() || 'all';
    const uploaderOutstandingRecords = submittedRecords.filter((sub) => (
        String(sub.status || '').toLowerCase() === 'pending'
    ));
    const reviewerOutstandingRecords = submittedRecords.filter((sub) => (
        String(sub.status || '').toLowerCase() === 'pending'
        && normalizeEmail(sub.assignedTo)
    ));
    const rsaOutstandingRecords = submittedRecords.filter((sub) => {
        const status = String(sub.status || '').toLowerCase();
        return ['approved', 'processing_to_pfa'].includes(status)
            && !sub.finalSubmitted
            && !sub.rsaSubmitted
            && normalizeEmail(sub.assignedToRSA);
    });
    const paymentOutstandingRecords = submittedRecords.filter((sub) => {
        const status = String(sub.status || '').toLowerCase();
        return ['sent_to_pfa', 'rsa_submitted'].includes(status)
            && normalizeEmail(sub.assignedToPayment);
    });

    const outstandingConfigs = [
        {
            id: 'uploader',
            tabLabel: 'Uploader',
            title: `Uploader Outstanding - ${dateKey}`,
            summaryRows: (records) => [
                ['Total Outstanding', records.length],
                ['Pending', records.filter((sub) => String(sub.status || '').toLowerCase() === 'pending').length]
            ],
            records: uploaderOutstandingRecords,
            rowsBuilder: buildUploaderSheetRows,
            excelHeaders: ['Customer Name', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'Uploaded Time', 'Reject Reason', 'Rejected By', 'Reject Count'],
            previewHeaders: ['Customer', 'RSA Bal', '25%', '1% Comm', 'Status', 'Uploaded', 'Rejected By', 'Reject Count'],
            previewValues: (row) => [row.customerName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.uploadedAt, row.rejectionOfficer, String(row.rejectionCount || 0)],
            columns: [{ width: 28 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }, { width: 28 }, { width: 24 }, { width: 14 }],
            decimalColumns: [2, 3, 4],
            integerColumns: [9]
        },
        {
            id: 'reviewer',
            tabLabel: 'Reviewer',
            title: `Reviewer Outstanding - ${dateKey}`,
            summaryRows: (records) => [
                ['Total Outstanding', records.length],
                ['Pending', records.length]
            ],
            records: reviewerOutstandingRecords,
            rowsBuilder: buildReviewerSheetRows,
            excelHeaders: ['Customer Name', 'Uploader Name', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'Assigned Time', 'Reject Reason', 'Reject Count'],
            previewHeaders: ['Customer', 'Uploader', 'RSA Bal', '25%', '1% Comm', 'Status', 'Assigned', 'Reject Count'],
            previewValues: (row) => [row.customerName, row.uploaderName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.assignedAt, String(row.rejectionCount || 0)],
            columns: [{ width: 28 }, { width: 24 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }, { width: 28 }, { width: 14 }],
            decimalColumns: [3, 4, 5],
            integerColumns: [9]
        },
        {
            id: 'rsa',
            tabLabel: 'RSA',
            title: `RSA Outstanding - ${dateKey}`,
            summaryRows: (records) => [
                ['Total Outstanding', records.length],
                ['Pending', records.length]
            ],
            records: rsaOutstandingRecords,
            rowsBuilder: buildRsaSheetRows,
            excelHeaders: ['Customer Name', 'Uploader Name', 'Reviewer Name', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'RSA Assigned Time'],
            previewHeaders: ['Customer', 'Uploader', 'Reviewer', 'RSA Bal', '25%', '1% Comm', 'Status', 'Assigned'],
            previewValues: (row) => [row.customerName, row.uploaderName, row.reviewerName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.assignedAt],
            columns: [{ width: 28 }, { width: 24 }, { width: 24 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }],
            decimalColumns: [4, 5, 6],
            integerColumns: []
        },
        {
            id: 'payment',
            tabLabel: 'Payment',
            title: `Payment Outstanding - ${dateKey}`,
            summaryRows: (records) => [
                ['Total Outstanding', records.length],
                ['Pending', records.length]
            ],
            records: paymentOutstandingRecords,
            rowsBuilder: buildPaymentSheetRows,
            excelHeaders: ['Customer Name', 'Uploader Name', 'RSA Officer', 'RSA Balance', '25% RSA Balance', '1% Commission', 'Status', 'Payment Assigned Time'],
            previewHeaders: ['Customer', 'Uploader', 'RSA Officer', 'RSA Bal', '25%', '1% Comm', 'Status', 'Assigned'],
            previewValues: (row) => [row.customerName, row.uploaderName, row.rsaOfficerName, formatMoneyPreview(row.rsaBalance), formatMoneyPreview(row.rsa25), formatMoneyPreview(row.commission), row.status, row.assignedAt],
            columns: [{ width: 28 }, { width: 24 }, { width: 24 }, { width: 16 }, { width: 16 }, { width: 14 }, { width: 18 }, { width: 22 }],
            decimalColumns: [4, 5, 6],
            integerColumns: []
        }
    ];

    const selectedConfigs = normalizedDashboard === 'all'
        ? outstandingConfigs
        : outstandingConfigs.filter((config) => config.id === normalizedDashboard);
    if (!selectedConfigs.length) return null;

    const sheets = selectedConfigs.map((config) => {
        const rows = config.rowsBuilder(config.records)
            .map((row) => normalizeOutstandingRowForStage(row, config.id))
            .map((row) => (config.id === 'rsa' ? normalizeRsaReportRow(row) : row))
            .sort(compareGroupedRows);
        return {
            id: config.id,
            tabLabel: config.tabLabel,
            title: config.title,
            summaryRows: config.summaryRows(config.records),
            rows,
            excelHeaders: config.excelHeaders,
            previewHeaders: config.previewHeaders,
            previewRows: rows.map((row) => ({
                owner: row.owner,
                previewValues: config.previewValues(row)
            })),
            columns: config.columns,
            decimalColumns: config.decimalColumns,
            integerColumns: config.integerColumns
        };
    });

    return {
        dateKey: hasRange ? startDateKey : singleDateKey,
        reportLabel: dateKey,
        activeTab: sheets[0]?.id || 'uploader',
        type: 'outstanding',
        selectedDashboard: normalizedDashboard,
        rangeStartDateKey: startDateKey,
        rangeEndDateKey: endDateKey,
        sheets
    };
}

async function downloadDailyReportWorkbook(reportInput) {
    const artifact = await buildDailyReportWorkbookArtifact(reportInput);
    if (!artifact) return;
    const { buffer, fileName, isOutstanding } = artifact;
    const blob = new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = fileName;
    link.click();
    URL.revokeObjectURL(url);
    showNotification(isOutstanding ? 'Outstanding report Excel downloaded.' : 'Daily report Excel downloaded.', 'success');
}

async function buildDailyReportWorkbookArtifact(reportInput) {
    if (!window.ExcelJS) {
        showNotification('Excel export library is not available right now.', 'error');
        return null;
    }

    const report = typeof reportInput === 'string' ? buildDailyReportDefinition(reportInput) : reportInput;
    if (!report) {
        showNotification('Choose a report date first.', 'warning');
        return null;
    }

    const workbook = new window.ExcelJS.Workbook();
    workbook.creator = 'CMBank RSA Super Admin';
    workbook.created = new Date();

    report.sheets.forEach((sheet) => {
        renderGroupedSheet({
            worksheet: workbook.addWorksheet(sheet.tabLabel + ' Report'),
            reportTitle: sheet.title,
            summaryRows: sheet.summaryRows,
            groupRows: sheet.rows,
            tableHeaders: sheet.excelHeaders,
            columns: sheet.columns,
            decimalColumns: sheet.decimalColumns,
            integerColumns: sheet.integerColumns
        });
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const isOutstanding = report.type === 'outstanding';
    const dashboardSuffix = isOutstanding && report.selectedDashboard && report.selectedDashboard !== 'all'
        ? `_${report.selectedDashboard}`
        : '';
    const reportSuffix = String(report.reportLabel || report.dateKey || '')
        .replace(/\s+to\s+/gi, '_to_')
        .replace(/[^\w-]/g, '_');
    const fileName = isOutstanding
        ? `cmbank_outstanding_report${dashboardSuffix}_${reportSuffix}.xlsx`
        : `cmbank_daily_report_${report.dateKey}.xlsx`;

    return { report, buffer, fileName, isOutstanding };
}

function roleHome(role) {
    const r = String(role || '').toLowerCase();
    if (r === 'super_admin') return 'super-admin-dashboard.html';
    if (r === 'admin') return 'admin-dashboard.html';
    if (r === 'reports_monitoring') return 'reports-monitoring-dashboard.html';
    if (r === 'reviewer') return 'reviewer-dashboard.html';
    if (r === 'rsa') return 'rsa-dashboard.html';
    if (r === 'payment') return 'payment-dashboard.html';
    return 'dashboard.html';
}

function switchTab(tabId) {
    tabId = SUPER_ADMIN_DASHBOARD_TABS.includes(tabId) ? tabId : 'global';
    currentTab = tabId;
    rememberSuperAdminTab(tabId);
    if (tabId !== 'settings') closeSettingsSectionModal();
    ensureRealtimeDataForTab(tabId);
    document.querySelectorAll('.nav-item').forEach((n) => n.classList.remove('active'));
    document.querySelector(`[data-tab="${tabId}"]`)?.classList.add('active');
    document.querySelectorAll('.tab-content').forEach((t) => t.classList.remove('active'));
    document.getElementById(`${tabId}Tab`)?.classList.add('active');

    const titles = {
        global: 'Global View',
        admins: 'User Management',
        'routing-rules': 'Uploader Routing',
        agents: 'Agent',
        'application-controls': 'Application Controls',
        transfer: 'Transfer Applications',
        'backdate-report': 'Backdate Report',
        audit: 'Audit',
        security: 'Security',
        'round-robin': 'Round Robin',
        settings: 'Settings',
        help: 'Help & SOP'
    };
    if (pageTitle) pageTitle.textContent = titles[tabId] || 'Super Admin';
    renderCurrentTab();
    if (tabId === 'backdate-report') renderBackdateReport();
}

function renderApplicationControlsSubTabState() {
    const active = String(currentApplicationControlSubTab || 'backdate');
    const configs = [
        ['backdate', 'applicationControlsBackdateBtn', 'applicationControlBackdateSection'],
        ['customer-edit', 'applicationControlsCustomerEditBtn', 'applicationControlCustomerEditSection'],
        ['mark-paid', 'applicationControlsMarkPaidBtn', 'applicationControlMarkPaidSection'],
        ['status-change', 'applicationControlsStatusChangeBtn', 'applicationControlStatusChangeSection'],
        ['stage-reroute', 'applicationControlsStageRerouteBtn', 'applicationControlStageRerouteSection']
    ];
    configs.forEach(([key, buttonId, sectionId]) => {
        const isActive = key === active;
        const button = document.getElementById(buttonId);
        const section = document.getElementById(sectionId);
        if (button) {
            button.classList.toggle('active', isActive);
            button.style.background = isActive ? '#003366' : '';
            button.style.color = isActive ? '#fff' : '';
            button.style.border = isActive ? 'none' : '';
        }
        if (section) section.style.display = isActive ? '' : 'none';
    });
}

function openApplicationControlSearchForSubTab(subTab = currentApplicationControlSubTab) {
    const openers = {
        backdate: openBackdateSearchModal,
        'customer-edit': openCustomerEditSearchModal,
        'mark-paid': openMarkPaidSearchModal,
        'status-change': openStatusChangeSearchModal,
        'stage-reroute': openStageRerouteSearchModal
    };
    const opener = openers[String(subTab || '')];
    if (typeof opener === 'function') setTimeout(opener, 0);
}

window.switchApplicationControlSubTab = (subTab) => {
    const allowed = ['backdate', 'customer-edit', 'mark-paid', 'status-change', 'stage-reroute'];
    const requested = String(subTab || 'backdate');
    currentApplicationControlSubTab = allowed.includes(requested) ? requested : 'backdate';
    renderApplicationControlsSubTabState();
    openApplicationControlSearchForSubTab(currentApplicationControlSubTab);
};

function renderAgentSubTabState() {
    const isApplication = currentAgentSubTab === 'application-agents';
    const isRecords = currentAgentSubTab === 'agent-records';
    const isReroute = currentAgentSubTab === 'agent-reroute';

    const setButtonState = (id, active) => {
        const button = document.getElementById(id);
        if (!button) return;
        button.style.background = active ? '#003366' : '';
        button.style.color = active ? '#fff' : '';
        button.style.border = active ? 'none' : '';
    };

    const setSectionState = (id, active) => {
        const section = document.getElementById(id);
        if (section) section.style.display = active ? '' : 'none';
    };

    setButtonState('agentApplicationSubTabBtn', isApplication);
    setButtonState('agentRecordsSubTabBtn', isRecords);
    setButtonState('agentRerouteSubTabBtn', isReroute);
    setSectionState('agentApplicationSection', isApplication);
    setSectionState('agentRecordsSection', isRecords);
    setSectionState('agentRerouteSection', isReroute);
}

window.switchAgentSubTab = (tabId) => {
    const allowedTabs = ['application-agents', 'agent-records', 'agent-reroute'];
    currentAgentSubTab = allowedTabs.includes(String(tabId || '').trim()) ? String(tabId).trim() : 'application-agents';
    renderAgentSubTabState();
    renderCurrentTab();
};

function renderGlobalView() {
    const usersCount = globalUsersCount ?? allUsers.length;
    const submissionsCount = globalSubmissionStats?.total ?? allSubmissions.length;
    const paidCount = globalSubmissionStats?.paid ?? allSubmissions.filter((s) => String(s.status || '').toLowerCase() === 'paid').length;
    const pendingCount = globalSubmissionStats?.pending ?? allSubmissions.filter((s) => String(s.status || '').toLowerCase() === 'pending').length;

    const elUsers = document.getElementById('globalUsersCount');
    const elSubs = document.getElementById('globalSubmissionsCount');
    const elPaid = document.getElementById('globalPaidCount');
    const elPending = document.getElementById('globalPendingCount');
    if (elUsers) elUsers.textContent = String(usersCount);
    if (elSubs) elSubs.textContent = String(submissionsCount);
    if (elPaid) elPaid.textContent = String(paidCount);
    if (elPending) elPending.textContent = String(pendingCount);

    const statuses = ['pending', 'processing_to_pfa', 'approved', 'rejected', 'sent_to_pfa', 'paid', 'cleared'];
    const pipelineBody = document.getElementById('pipelineTableBody');
    if (!pipelineBody) return;
    pipelineBody.innerHTML = statuses.map((status) => {
        const count = globalSubmissionStats?.byStatus?.[status]
            ?? allSubmissions.filter((s) => String(s.status || '').toLowerCase() === status).length;
        const label = status.replaceAll('_', ' ').replace(/\b\w/g, (c) => c.toUpperCase());
        return `<tr><td>${label}</td><td><strong>${count}</strong></td></tr>`;
    }).join('');
}

function renderAdminManagement() {
    const body = document.getElementById('adminManagersTableBody');
    if (!body) return;

    const search = String(document.getElementById('superUserSearch')?.value || '').trim().toLowerCase();
    const roleFilter = String(document.getElementById('superUserRoleFilter')?.value || '').trim().toLowerCase();
    const statusFilter = String(document.getElementById('superUserStatusFilter')?.value || '').trim().toLowerCase();
    const onlineFilter = String(document.getElementById('superUserOnlineFilter')?.value || '').trim().toLowerCase();

    const filteredUsers = allUsers
        .filter((u) => {
            const role = String(u.role || 'uploader').toLowerCase();
            const status = String(u.status || 'active').toLowerCase();
            const presence = isRecentlyOnline(u) ? 'online' : 'offline';
            const whatsapp = getUserWhatsApp(u);
            const searchable = [
                u.fullName || '',
                u.displayName || '',
                u.email || '',
                whatsapp,
                getRoleLabel(role),
                status,
                presence
            ].join(' ').toLowerCase();
            return (!search || searchable.includes(search))
                && (!roleFilter || role === roleFilter)
                && (!statusFilter || status === statusFilter)
                && (!onlineFilter || presence === onlineFilter);
        })
        .sort((a, b) => String(a.fullName || a.email || '').localeCompare(String(b.fullName || b.email || '')));

    if (!filteredUsers.length) {
        body.innerHTML = '<tr><td colspan="8" class="no-data">No users found</td></tr>';
        return;
    }

    body.innerHTML = filteredUsers.map((u) => {
        const storedRole = String(u.role || 'uploader').toLowerCase();
        const role = storedRole === 'viewer' ? 'reviewer' : storedRole;
        const status = String(u.status || 'active').toLowerCase();
        const whatsapp = getUserWhatsApp(u);
        return `
            <tr data-search="${escapeHtml([u.fullName || '', u.email || '', whatsapp, role, status].join(' '))}">
                <td><strong>${escapeHtml(u.fullName || u.email || 'Unknown')}</strong></td>
                <td>${escapeHtml(u.email || '-')}</td>
                <td>${escapeHtml(whatsapp || '-')}</td>
                <td>
                    <select id="sa-role-${u.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;">
                        <option value="uploader" ${role === 'uploader' ? 'selected' : ''}>Uploader</option>
                        <option value="reports_monitoring" ${role === 'reports_monitoring' ? 'selected' : ''}>Audit</option>
                        <option value="reviewer" ${role === 'reviewer' ? 'selected' : ''}>Reviewer</option>
                        <option value="rsa" ${role === 'rsa' ? 'selected' : ''}>RSA</option>
                        <option value="payment" ${role === 'payment' ? 'selected' : ''}>Payment</option>
                        <option value="admin" ${role === 'admin' ? 'selected' : ''}>Admin</option>
                        <option value="super_admin" ${role === 'super_admin' ? 'selected' : ''}>Super Admin</option>
                    </select>
                </td>
                <td>
                    <select id="sa-status-${u.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;">
                        <option value="active" ${status === 'active' ? 'selected' : ''}>Active</option>
                        <option value="pending" ${status === 'pending' ? 'selected' : ''}>Pending</option>
                        <option value="deactivated" ${status === 'deactivated' ? 'selected' : ''}>Deactivated</option>
                    </select>
                </td>
                <td>${formatDate(u.createdAt)}</td>
                <td>${formatUserLastLogin(u)}</td>
                <td>
                    <button class="action-btn" style="background:#003366;color:#fff;border:none;" onclick="window.saveAdminManager('${u.id}')">
                        <i class="fas fa-save"></i> Save
                    </button>
                    <button class="action-btn edit-btn" onclick="window.editSuperUser('${u.id}')" title="Edit user">
                        <i class="fas fa-edit"></i> Edit
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

function getUsersByRole(role) {
    const r = String(role || '').trim().toLowerCase();
    return allUsers.filter((u) => {
        const userRole = String(u.role || '').trim().toLowerCase();
        const status = String(u.status || 'active').trim().toLowerCase();
        const leaveStatus = String(u.leaveStatus || '').trim().toLowerCase();
        return userRole === r && status !== 'deactivated' && leaveStatus !== 'on_leave';
    });
}

function getRoutingUploaderUsers() {
    const uploadCapableRoles = new Set(['uploader', 'reviewer', 'rsa', 'reports_monitoring']);
    return allUsers
        .filter((u) => {
            const role = String(u.role || '').trim().toLowerCase();
            const status = String(u.status || 'active').trim().toLowerCase();
            const leaveStatus = String(u.leaveStatus || '').trim().toLowerCase();
            return uploadCapableRoles.has(role) && status !== 'deactivated' && leaveStatus !== 'on_leave' && normalizeEmail(u.email);
        })
        .sort((a, b) => normalizeEmail(a.email).localeCompare(normalizeEmail(b.email)));
}

function getActiveUsersByRoles(roles = []) {
    const set = new Set(roles.map((r) => String(r || '').trim().toLowerCase()));
    return allUsers.filter((u) => {
        const role = String(u.role || '').trim().toLowerCase();
        const status = String(u.status || 'active').trim().toLowerCase();
        const leaveStatus = String(u.leaveStatus || '').trim().toLowerCase();
        return set.has(role) && status !== 'deactivated' && leaveStatus !== 'on_leave';
    });
}

function findRoutingRuleForUploader(uploaderEmail) {
    const normalized = normalizeEmail(uploaderEmail);
    return allRoutingRules.find((r) => normalizeEmail(r.uploaderEmail) === normalized) || null;
}

function getRoutingRsaEmails(rule = {}) {
    const values = Array.isArray(rule.rsaEmails) ? rule.rsaEmails : [rule.rsaEmail];
    return [...new Set(values.map(normalizeEmail).filter(Boolean))];
}

function renderRoutingRsaPicker(uploaderId, pickerType, rsaUsers, selectedEmails) {
    const pickerId = `route-${pickerType}-rsa-${uploaderId}`;
    const selected = new Set(selectedEmails);
    const pickedNames = rsaUsers.filter((user) => selected.has(normalizeEmail(user.email)))
        .map((user) => user.fullName || user.displayName || user.email);
    const fullSummary = pickedNames.length ? pickedNames.join(', ') : 'Choose RSA officers';
    const summary = escapeHtml(fullSummary);
    const options = rsaUsers.map((user) => {
        const email = normalizeEmail(user.email);
        const label = `${user.fullName || user.displayName || email} (${email})`;
        return `<label style="display:flex;align-items:center;gap:8px;padding:7px 9px;cursor:pointer;border-bottom:1px solid #f1f5f9;"><input type="checkbox" value="${escapeHtml(email)}" ${selected.has(email) ? 'checked' : ''} onchange="window.updateRoutingRsaPicker('${uploaderId}','${pickerType}')" onclick="event.stopPropagation()"><span>${escapeHtml(label)}</span></label>`;
    }).join('');
    return `<div style="width:220px;position:relative;"><details><summary id="${pickerId}-summary" title="${summary}" style="cursor:pointer;padding:8px 10px;border:1px solid #cbd5e1;border-radius:8px;background:#fff;color:#0f172a;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:220px;">${summary}</summary><div id="${pickerId}-options" style="position:absolute;z-index:20;top:40px;left:0;width:280px;max-height:240px;overflow:auto;background:#fff;border:1px solid #cbd5e1;border-radius:8px;box-shadow:0 8px 24px #0f172a22;">${options || '<div style="padding:10px;color:#64748b;">No active RSAs found</div>'}</div></details></div>`;
}

window.updateRoutingRsaPicker = (uploaderId, pickerType) => {
    const options = document.getElementById(`route-${pickerType}-rsa-${uploaderId}-options`);
    const summary = document.getElementById(`route-${pickerType}-rsa-${uploaderId}-summary`);
    if (!options || !summary) return;
    const labels = Array.from(options.querySelectorAll('input[type="checkbox"]:checked'))
        .map((checkbox) => checkbox.parentElement?.querySelector('span')?.textContent?.replace(/\s+\([^)]*\)$/, '').trim())
        .filter(Boolean);
    const fullSummary = labels.length ? labels.join(', ') : 'Choose RSA officers';
    summary.textContent = fullSummary;
    summary.title = fullSummary;
};

function getRoutingRuleMode(rule = {}) {
    return String(rule?.routeMode || 'normal').toLowerCase() === 'skip_reviewer' ? 'skip_reviewer' : 'normal';
}

function optionsForUsers(users, currentValue) {
    const current = new Set((Array.isArray(currentValue) ? currentValue : [currentValue]).map((value) => String(value || '').toLowerCase()));
    const opts = ['<option value="">Unassigned</option>'];
    for (const user of users) {
        const email = String(user.email || '').toLowerCase();
        const label = `${user.fullName || email} (${email})`;
        opts.push(`<option value="${escapeHtml(email)}" ${current.has(email) ? 'selected' : ''}>${escapeHtml(label)}</option>`);
    }
    return opts.join('');
}

function getUserSearchText(email) {
    const normalized = normalizeEmail(email);
    if (!normalized) return '';
    const user = allUsers.find((u) => normalizeEmail(u.email) === normalized);
    return [normalized, user?.fullName || '', user?.displayName || '', user?.role || ''].join(' ');
}

function getRoutingRulesSearchTerm() {
    return String(document.getElementById('routingRulesSearch')?.value || '').trim().toLowerCase();
}

function renderRedirectTable() {
    const body = document.getElementById('redirectTableBody');
    if (!body) return;
    const reviewerUsers = getUsersByRole('reviewer');
    const rsaUsers = getUsersByRole('rsa');
    const paymentUsers = getUsersByRole('payment');

    const rows = allSubmissions.slice(0, 200);
    if (!rows.length) {
        body.innerHTML = '<tr><td colspan="7" class="no-data">No submissions found</td></tr>';
        return;
    }

    body.innerHTML = rows.map((s) => `
        <tr>
            <td><strong>${escapeHtml(s.customerName || 'Unknown')}</strong></td>
            <td>${escapeHtml(String(s.status || '-'))}</td>
            <td><select id="rd-reviewer-${s.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">${optionsForUsers(reviewerUsers, s.assignedTo)}</select></td>
            <td><select id="rd-rsa-${s.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">${optionsForUsers(rsaUsers, s.assignedToRSA)}</select></td>
            <td><select id="rd-payment-${s.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">${optionsForUsers(paymentUsers, s.assignedToPayment)}</select></td>
            <td><input id="rd-reason-${s.id}" placeholder="Reason (optional)" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;"></td>
            <td><button class="action-btn" style="background:#003366;color:#fff;border:none;" onclick="window.redirectSubmission('${s.id}')"><i class="fas fa-random"></i> Apply</button></td>
        </tr>
    `).join('');
}

function normalizePenNumber(value = '') {
    return String(value || '').trim().toLowerCase().replace(/\s+/g, '');
}

function getSubmissionPenNumber(sub = {}) {
    return String(
        sub?.customerDetails?.penNo ||
        sub?.customerDetails?.penNumber ||
        sub?.penNo ||
        sub?.penNumber ||
        ''
    ).trim();
}

function getPenNumberQueryVariants(value = '') {
    const raw = String(value || '').trim();
    const compact = raw.replace(/\s+/g, '');
    return [...new Set([raw, compact, compact.toLowerCase(), compact.toUpperCase()].filter(Boolean))].slice(0, 10);
}

function normalizeCustomerName(value = '') {
    return String(value || '').trim().toLowerCase().replace(/\s+/g, ' ');
}

function getSubmissionCustomerName(sub = {}) {
    return String(sub?.customerName || sub?.customerDetails?.name || sub?.customerDetails?.customerName || '').trim();
}

const TRANSFER_OWNER_FIELDS = [
    { label: 'Uploader', field: 'uploadedBy', previousField: 'previousUploader' },
    { label: 'Reviewer', field: 'assignedTo', previousField: 'previousReviewer' },
    { label: 'RSA', field: 'assignedToRSA', previousField: 'previousRSA' },
    { label: 'Payment', field: 'assignedToPayment', previousField: 'previousPayment' }
];
const TRANSFER_FIELD_TARGET_ROLES = {
    uploadedBy: ['uploader', 'reviewer', 'rsa', 'reports_monitoring'],
    assignedTo: ['reviewer'],
    assignedToRSA: ['rsa'],
    assignedToPayment: ['payment']
};

function getTransferMode() {
    const mode = String(document.getElementById('transferMode')?.value || 'single_user').trim();
    return mode === 'rsa_round_robin' ? 'rsa_round_robin' : 'single_user';
}

function isTransferRsaRoundRobinMode() {
    return getTransferMode() === 'rsa_round_robin';
}

function getTransferMatchedOwnerFields(sub = {}, email = '') {
    const normalized = normalizeEmail(email);
    if (!normalized) return [];
    return TRANSFER_OWNER_FIELDS.filter((item) => normalizeEmail(sub?.[item.field]) === normalized);
}

function getTransferMatchedOwnerFieldsForMode(sub = {}, email = '') {
    const matchedFields = getTransferMatchedOwnerFields(sub, email);
    if (!isTransferRsaRoundRobinMode()) return matchedFields;
    if (!isRsaTransferPendingFinalSubmission(sub)) return [];
    return matchedFields.filter((item) => item.field === 'assignedToRSA');
}

function isRsaTransferPendingFinalSubmission(sub = {}) {
    const status = String(sub.status || sub.workflowStatus || '').trim().toLowerCase();
    if (!['approved', 'processing_to_pfa'].includes(status)) return false;
    if (sub.finalSubmitted === true || sub.rsaSubmitted === true) return false;
    if (getTimestampMillis(sub.finalSubmittedAt) > 0 || getTimestampMillis(sub.rsaSubmittedAt) > 0) return false;
    return true;
}

function getTransferEligibleRsaUsers(fromEmail = '') {
    const sourceEmail = normalizeEmail(fromEmail);
    return getUsersByRole('rsa')
        .filter((user) => normalizeEmail(user.email))
        .filter((user) => normalizeEmail(user.email) !== sourceEmail)
        .filter((user) => !Boolean(user.skipRsaRoundRobin))
        .sort((a, b) => getTransferUserOptionLabel(a.email).localeCompare(getTransferUserOptionLabel(b.email)));
}

function getTransferTargetUsersForFields(matchedFields = [], fromEmail = '') {
    const sourceEmail = normalizeEmail(fromEmail);
    const fields = [...new Set(matchedFields.map((item) => item.field).filter(Boolean))];
    if (fields.length === 1) {
        const roles = TRANSFER_FIELD_TARGET_ROLES[fields[0]] || [];
        if (roles.length) {
            return getActiveUsersByRoles(roles)
                .filter((user) => normalizeEmail(user.email))
                .filter((user) => normalizeEmail(user.email) !== sourceEmail)
                .sort((a, b) => getTransferUserOptionLabel(a.email).localeCompare(getTransferUserOptionLabel(b.email)));
        }
    }
    return getTransferSelectableUsers().filter((user) => normalizeEmail(user.email) !== sourceEmail);
}

function getTransferAgentName(sub = {}) {
    return String(
        sub.agentName ||
        sub.agentFullName ||
        sub.agent?.fullName ||
        sub.agent?.name ||
        sub.agentDetails?.fullName ||
        sub.agentDetails?.name ||
        ''
    ).trim();
}

function getTransferUserOptionLabel(email = '') {
    const normalized = normalizeEmail(email);
    if (!normalized) return 'Unassigned';
    const user = allUsers.find((entry) => normalizeEmail(entry.email) === normalized);
    const name = String(user?.fullName || user?.displayName || '').trim();
    return name && normalizeEmail(name) !== normalized ? `${name} (${normalized})` : normalized;
}

function buildTransferOptions(items = [], selectedValue = '', placeholder = 'Select user') {
    const selected = normalizeEmail(selectedValue);
    const seen = new Set();
    const options = [`<option value="">${escapeHtml(placeholder)}</option>`];
    for (const item of items) {
        const email = normalizeEmail(item?.email || item);
        if (!email || seen.has(email)) continue;
        seen.add(email);
        const label = item?.label || getTransferUserOptionLabel(email);
        options.push(`<option value="${escapeHtml(email)}" ${email === selected ? 'selected' : ''}>${escapeHtml(label)}</option>`);
    }
    return options.join('');
}

function buildTransferDatalistOptions(items = []) {
    const seen = new Set();
    return items.map((item) => {
        const email = normalizeEmail(item?.email || item);
        if (!email || seen.has(email)) return '';
        seen.add(email);
        return `<option value="${escapeHtml(getTransferUserOptionLabel(email))}"></option>`;
    }).join('');
}

function getTransferUserSearchText(user = {}) {
    return [
        user.fullName,
        user.displayName,
        user.email,
        user.role,
        user.status,
        getTransferUserOptionLabel(user.email)
    ].map((value) => String(value || '').toLowerCase()).join(' ');
}

function filterTransferUsersBySearch(users = [], searchText = '', selectedValue = '') {
    const selected = normalizeEmail(selectedValue);
    const terms = String(searchText || '').trim().toLowerCase().split(/\s+/).filter(Boolean);
    if (!terms.length) return users;
    return users.filter((user) => {
        const email = normalizeEmail(user.email);
        if (selected && email === selected) return true;
        const haystack = getTransferUserSearchText(user);
        return terms.every((term) => haystack.includes(term));
    });
}

function findTransferUserFromLookupValue(value = '') {
    const raw = String(value || '').trim();
    const normalizedRaw = normalizeEmail(raw);
    if (!raw) return null;
    return allUsers.find((user) => {
        const email = normalizeEmail(user.email);
        if (!email) return false;
        return email === normalizedRaw || getTransferUserOptionLabel(email).toLowerCase() === raw.toLowerCase();
    }) || null;
}

function syncTransferLookupDisplay(input, selectedEmail = '') {
    if (!input || document.activeElement === input) return;
    input.value = selectedEmail ? getTransferUserOptionLabel(selectedEmail) : '';
}

function handleTransferUserLookupInput(kind = 'from') {
    const isFrom = kind === 'from';
    const input = document.getElementById(isFrom ? 'transferFromUserSearch' : 'transferToUserSearch');
    const select = document.getElementById(isFrom ? 'transferFromUser' : 'transferToUser');
    if (!input || !select || select.disabled) return;

    const value = String(input.value || '').trim();
    if (!value) {
        if (select.value) {
            select.value = '';
            if (isFrom) selectedTransferSubmissionIds.clear();
            renderTransferApplications();
        }
        return;
    }

    const user = findTransferUserFromLookupValue(value);
    const email = normalizeEmail(user?.email || '');
    if (!email || normalizeEmail(select.value) === email) return;

    select.value = email;
    input.value = getTransferUserOptionLabel(email);
    if (isFrom) selectedTransferSubmissionIds.clear();
    renderTransferApplications();
}

function cleanTransferUserLookupInput(kind = 'from') {
    const isFrom = kind === 'from';
    const input = document.getElementById(isFrom ? 'transferFromUserSearch' : 'transferToUserSearch');
    const select = document.getElementById(isFrom ? 'transferFromUser' : 'transferToUser');
    if (!input || !select || select.disabled) return;

    const user = findTransferUserFromLookupValue(input.value);
    if (user) {
        const email = normalizeEmail(user.email);
        if (normalizeEmail(select.value) !== email) {
            select.value = email;
            if (isFrom) selectedTransferSubmissionIds.clear();
            renderTransferApplications();
        }
        input.value = getTransferUserOptionLabel(email);
        return;
    }

    input.value = select.value ? getTransferUserOptionLabel(select.value) : '';
}

function getTransferSelectableUsers() {
    return allUsers
        .filter((user) => normalizeEmail(user.email))
        .sort((a, b) => getTransferUserOptionLabel(a.email).localeCompare(getTransferUserOptionLabel(b.email)));
}

function renderTransferSelectOptions() {
    const fromSelect = document.getElementById('transferFromUser');
    const toSelect = document.getElementById('transferToUser');
    const fromSearch = document.getElementById('transferFromUserSearch');
    const toSearch = document.getElementById('transferToUserSearch');
    const fromOptions = document.getElementById('transferFromUserOptions');
    const toOptions = document.getElementById('transferToUserOptions');
    const toLabel = document.getElementById('transferToUserLabel');
    const help = document.getElementById('transferModeHelp');
    if (!fromSelect || !toSelect) return;

    const previousFrom = normalizeEmail(fromSelect.value);
    const previousTo = normalizeEmail(toSelect.value);
    const users = getTransferSelectableUsers();
    const isRsaRoundRobin = isTransferRsaRoundRobinMode();

    fromSelect.innerHTML = buildTransferOptions(users, previousFrom, 'Choose source user');
    if (fromOptions) fromOptions.innerHTML = buildTransferDatalistOptions(users);
    syncTransferLookupDisplay(fromSearch, previousFrom);
    if (isRsaRoundRobin) {
        const eligibleCount = getTransferEligibleRsaUsers(previousFrom).length;
        toSelect.innerHTML = `<option value="">Round robin across ${eligibleCount} other RSA user${eligibleCount === 1 ? '' : 's'}</option>`;
        toSelect.value = '';
        toSelect.disabled = true;
        if (toOptions) toOptions.innerHTML = '';
        if (toSearch) {
            toSearch.value = '';
            toSearch.disabled = true;
            toSearch.placeholder = 'Not needed for round robin batch';
        }
        if (toLabel) toLabel.firstChild.textContent = 'Batch Target ';
        if (help) {
            help.textContent = 'RSA round robin mode shows only applications currently assigned to the source RSA user that are not finally submitted yet. Select all or selected rows to share them across other active RSA users included in round robin. Use the row action to move one application to one RSA user.';
        }
    } else {
        toSelect.innerHTML = buildTransferOptions(users, previousTo, 'Choose target user');
        if (toOptions) toOptions.innerHTML = buildTransferDatalistOptions(users);
        syncTransferLookupDisplay(toSearch, previousTo);
        toSelect.disabled = false;
        if (toSearch) {
            toSearch.disabled = false;
            toSearch.placeholder = 'Type or select target staff...';
        }
        if (toLabel) toLabel.firstChild.textContent = 'To User ';
        if (help) {
            help.textContent = 'Select a source and target user, then transfer selected applications together or use the row action for one-by-one transfer.';
        }
    }

    if (previousFrom && [...fromSelect.options].some((option) => normalizeEmail(option.value) === previousFrom)) {
        fromSelect.value = previousFrom;
    }
    if (!isRsaRoundRobin && previousTo && [...toSelect.options].some((option) => normalizeEmail(option.value) === previousTo)) {
        toSelect.value = previousTo;
    }
}

function getTransferFilteredSubmissions() {
    const fromEmail = normalizeEmail(document.getElementById('transferFromUser')?.value || '');
    const queryText = String(document.getElementById('transferApplicationSearch')?.value || '').trim().toLowerCase();
    if (!fromEmail) return [];

    return allSubmissions.filter((sub) => {
        if (!getTransferMatchedOwnerFieldsForMode(sub, fromEmail).length) return false;
        if (!queryText) return true;
        const haystack = [
            getSubmissionCustomerName(sub),
            getSubmissionPenNumber(sub),
            sub.status,
            sub.workflowStatus,
            sub.uploadedBy,
            sub.assignedTo,
            sub.assignedToRSA,
            sub.assignedToPayment
        ].map((value) => String(value || '').toLowerCase()).join(' ');
        return haystack.includes(queryText);
    });
}

function getTransferRowHtml(sub = {}) {
    const fromEmail = normalizeEmail(document.getElementById('transferFromUser')?.value || '');
    const matchedFields = getTransferMatchedOwnerFieldsForMode(sub, fromEmail);
    const checked = selectedTransferSubmissionIds.has(sub.id) ? 'checked' : '';
    const customerName = getSubmissionCustomerName(sub) || 'Unknown';
    const penNumber = getSubmissionPenNumber(sub) || '-';
    const agentName = getTransferAgentName(sub) || '-';
    const status = String(sub.status || sub.workflowStatus || '-');
    const rsaBalance = getSubmissionRsaBalance(sub);
    const twentyFive = getSubmissionTwentyFivePercent(sub);
    const commission = getSubmissionCommissionAmountForDisplay(sub);
    const rowTargetUsers = getTransferTargetUsersForFields(matchedFields, fromEmail);
    const rowTargetDisabled = rowTargetUsers.length ? '' : 'disabled';
    const rowTargetOptions = buildTransferOptions(rowTargetUsers, '', rowTargetUsers.length ? 'Choose target' : 'No eligible target');
    return `
        <tr>
            <td><input type="checkbox" class="transfer-row-check" data-id="${escapeHtml(sub.id)}" ${checked} aria-label="Select application"></td>
            <td><strong>${escapeHtml(customerName)}</strong></td>
            <td>${escapeHtml(formatMoneyPreview(rsaBalance))}</td>
            <td>${escapeHtml(formatMoneyPreview(twentyFive))}</td>
            <td>${escapeHtml(formatMoneyPreview(commission))}</td>
            <td>${escapeHtml(status)}</td>
            <td>${escapeHtml(penNumber)}</td>
            <td>${escapeHtml(agentName)}</td>
            <td>
                <strong>${escapeHtml(getTransferUserOptionLabel(fromEmail))}</strong>
                <div style="font-size:12px;color:#64748b;margin-top:4px;">${escapeHtml(matchedFields.map((item) => item.label).join(', ') || 'Owner')}</div>
            </td>
            <td>${getSuperAdminApplicationDetailsButtonHtml(sub.id)}</td>
            <td>
                <div style="display:grid;grid-template-columns:minmax(160px,1fr) auto;gap:8px;align-items:center;min-width:270px;">
                    <select id="transfer-row-target-${escapeHtml(sub.id)}" ${rowTargetDisabled} style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">${rowTargetOptions}</select>
                    <button type="button" class="action-btn transfer-row-btn" data-id="${escapeHtml(sub.id)}" ${rowTargetDisabled} style="background:#003366;color:#fff;border:none;padding:8px 10px;">
                        <i class="fas fa-right-left"></i>
                    </button>
                </div>
            </td>
            <td>${escapeHtml(formatDate(sub.updatedAt || sub.submittedAt || sub.uploadedAt))}</td>
        </tr>
    `;
}

function renderTransferApplications() {
    const body = document.getElementById('transferApplicationsTableBody');
    const summary = document.getElementById('transferSummaryText');
    const selectAllCheckbox = document.getElementById('transferSelectAllCheckbox');
    const transferButton = document.getElementById('transferSelectedApplicationsBtn');
    if (!body) return;

    renderTransferSelectOptions();

    const fromEmail = normalizeEmail(document.getElementById('transferFromUser')?.value || '');
    const toEmail = normalizeEmail(document.getElementById('transferToUser')?.value || '');
    const isRsaRoundRobin = isTransferRsaRoundRobinMode();
    const eligibleRsaUsers = getTransferEligibleRsaUsers(fromEmail);
    const rows = getTransferFilteredSubmissions();
    const visibleIds = new Set(rows.map((sub) => sub.id));
    selectedTransferSubmissionIds = new Set([...selectedTransferSubmissionIds].filter((id) => visibleIds.has(id)));

    if (!fromEmail) {
        body.innerHTML = '<tr><td colspan="12" class="no-data">Choose a source user to view applications.</td></tr>';
        if (summary) summary.textContent = 'Choose a source user to view applications.';
    } else if (!rows.length) {
        body.innerHTML = '<tr><td colspan="12" class="no-data">No applications found for this selection.</td></tr>';
        if (summary) summary.textContent = `0 applications found for ${getTransferUserOptionLabel(fromEmail)}.`;
    } else {
        body.innerHTML = rows.map((sub) => getTransferRowHtml(sub)).join('');
        if (summary) {
            const targetText = isRsaRoundRobin
                ? ` ${eligibleRsaUsers.length} other RSA user${eligibleRsaUsers.length === 1 ? '' : 's'} eligible for round robin.`
                : '';
            summary.textContent = `${rows.length} application${rows.length === 1 ? '' : 's'} found. ${selectedTransferSubmissionIds.size} selected.${targetText}`;
        }
    }

    if (selectAllCheckbox) {
        selectAllCheckbox.checked = rows.length > 0 && selectedTransferSubmissionIds.size === rows.length;
        selectAllCheckbox.indeterminate = selectedTransferSubmissionIds.size > 0 && selectedTransferSubmissionIds.size < rows.length;
        selectAllCheckbox.disabled = !rows.length;
    }
    if (transferButton) {
        const canBatch = isRsaRoundRobin
            ? Boolean(fromEmail && eligibleRsaUsers.length && selectedTransferSubmissionIds.size)
            : Boolean(fromEmail && toEmail && fromEmail !== toEmail && selectedTransferSubmissionIds.size);
        transferButton.disabled = !canBatch;
        transferButton.innerHTML = isRsaRoundRobin
            ? '<i class="fas fa-rotate"></i> Round Robin Selected'
            : '<i class="fas fa-right-left"></i> Transfer Selected';
    }
}

function getRoundRobinAssignmentPlan(submissions = [], eligibleUsers = [], startingIndex = -1) {
    const users = eligibleUsers
        .map((user) => normalizeEmail(user.email))
        .filter(Boolean);
    if (!submissions.length || !users.length) return { assignments: [], lastIndex: startingIndex };

    const start = Number.isFinite(Number(startingIndex)) ? Number(startingIndex) : -1;
    const assignments = submissions.map((sub, index) => {
        const userIndex = (start + 1 + index) % users.length;
        return {
            submission: sub,
            assignedToRSA: users[userIndex],
            userIndex
        };
    });
    return {
        assignments,
        lastIndex: assignments[assignments.length - 1]?.userIndex ?? start
    };
}

async function writeRsaTransferHistory(sub = {}, assignedToRSA = '', assignmentMethod = 'manual_transfer') {
    const assigned = normalizeEmail(assignedToRSA);
    if (!sub?.id || !assigned) return;
    try {
        await addDoc(collection(db, 'roundRobinAssignmentsRSA'), {
            submissionId: sub.id,
            customerName: getSubmissionCustomerName(sub) || 'N/A',
            assignedToRSA: assigned,
            assignedBy: currentUser?.email || 'System',
            assignedAt: serverTimestamp(),
            reviewedBy: sub.reviewedBy || sub.reviewerSkippedBy || currentUser?.email || 'N/A',
            assignmentMethod
        });
    } catch (_) {}
}

async function transferSelectedApplicationsByRsaRoundRobin({ fromEmail, reason, button }) {
    const selectedIds = [...selectedTransferSubmissionIds];
    const submissionsToTransfer = allSubmissions.filter((sub) => (
        selectedIds.includes(sub.id) && normalizeEmail(sub.assignedToRSA) === fromEmail && isRsaTransferPendingFinalSubmission(sub)
    ));
    if (!submissionsToTransfer.length) {
        selectedTransferSubmissionIds.clear();
        renderTransferApplications();
        return showNotification('No selected applications are still assigned to the source RSA user.', 'warning');
    }

    const eligibleRsaUsers = getTransferEligibleRsaUsers(fromEmail);
    if (!eligibleRsaUsers.length) {
        return showNotification('No other RSA user is eligible for round robin transfer.', 'warning');
    }

    const targetLabel = `RSA round robin across ${eligibleRsaUsers.length} user${eligibleRsaUsers.length === 1 ? '' : 's'}`;
    const confirmed = await openTransferConfirmModal({
        count: submissionsToTransfer.length,
        fromEmail,
        toLabel: targetLabel,
        reason
    });
    if (!confirmed) return;

    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sharing...';
        }

        const counterRef = doc(db, 'counters', 'roundRobinRSA');
        const counterSnap = await getDoc(counterRef);
        const counterData = counterSnap.exists() ? (counterSnap.data() || {}) : {};
        const { assignments, lastIndex } = getRoundRobinAssignmentPlan(submissionsToTransfer, eligibleRsaUsers, Number(counterData.lastIndex ?? -1));
        const performedBy = currentUser?.email || '';

        await Promise.all(assignments.map(({ submission, assignedToRSA }) => updateDoc(doc(db, 'submissions', submission.id), {
            assignedToRSA,
            previousRSA: fromEmail,
            rsaAssignedAt: serverTimestamp(),
            rsaAssignmentMode: 'super_admin_round_robin_transfer',
            applicationTransferredAt: serverTimestamp(),
            applicationTransferredBy: performedBy,
            applicationTransferType: 'rsa_round_robin',
            applicationTransferReason: reason,
            applicationTransferFrom: fromEmail,
            applicationTransferTo: assignedToRSA,
            applicationTransferFields: ['assignedToRSA'],
            reassignedAt: serverTimestamp(),
            reassignedBy: performedBy,
            reassignmentReason: reason,
            updatedAt: serverTimestamp()
        })));

        await Promise.all(assignments.map(({ submission, assignedToRSA }) => (
            writeRsaTransferHistory(submission, assignedToRSA, 'super_admin_round_robin_transfer')
        )));

        await setDoc(counterRef, {
            lastIndex,
            lastDate: getLagosDateKey(),
            updatedAt: serverTimestamp(),
            updatedBy: performedBy
        }, { merge: true });

        await addDoc(collection(db, 'audit'), {
            action: 'applications_transferred',
            transferType: 'rsa_round_robin',
            transferLabel: 'RSA Round Robin',
            applicationCount: submissionsToTransfer.length,
            applicationIds: submissionsToTransfer.map((sub) => sub.id).slice(0, 200),
            applicationIdsTruncated: submissionsToTransfer.length > 200,
            fromUser: fromEmail,
            toUsers: [...new Set(assignments.map((item) => item.assignedToRSA))],
            reason,
            performedBy,
            timestamp: serverTimestamp()
        });

        selectedTransferSubmissionIds.clear();
        const reasonInput = document.getElementById('transferReasonInput');
        if (reasonInput) reasonInput.value = '';
        showNotification(`${submissionsToTransfer.length} RSA application${submissionsToTransfer.length === 1 ? '' : 's'} shared by round robin.`, 'success');
        renderTransferApplications();
    } catch (error) {
        showNotification('Failed to round-robin selected RSA applications.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml || '<i class="fas fa-rotate"></i> Round Robin Selected';
        }
    }
}

async function transferSingleApplication(submissionId = '') {
    const sub = allSubmissions.find((item) => item.id === submissionId);
    if (!sub) return showNotification('Application not found.', 'error');

    const fromEmail = normalizeEmail(document.getElementById('transferFromUser')?.value || '');
    const targetEmail = normalizeEmail(document.getElementById(`transfer-row-target-${submissionId}`)?.value || '');
    const reason = String(document.getElementById('transferReasonInput')?.value || '').trim();
    const matchedFields = getTransferMatchedOwnerFieldsForMode(sub, fromEmail);

    if (!fromEmail) return showNotification('Choose the user you are transferring from.', 'warning');
    if (!targetEmail) return showNotification('Choose a target user for this application.', 'warning');
    if (fromEmail === targetEmail) return showNotification('Source and target user cannot be the same.', 'warning');
    if (!reason) return showNotification('Enter a reason for this transfer.', 'warning');
    if (!matchedFields.length) return showNotification('This application is no longer assigned to the source user.', 'warning');

    const customerName = getSubmissionCustomerName(sub) || 'this application';
    const confirmed = window.confirm(`Transfer ${customerName} from ${getTransferUserOptionLabel(fromEmail)} to ${getTransferUserOptionLabel(targetEmail)}?`);
    if (!confirmed) return;

    const performedBy = currentUser?.email || '';
    const updates = {
        applicationTransferredAt: serverTimestamp(),
        applicationTransferredBy: performedBy,
        applicationTransferType: 'single_application',
        applicationTransferReason: reason,
        applicationTransferFrom: fromEmail,
        applicationTransferTo: targetEmail,
        applicationTransferFields: matchedFields.map((item) => item.field),
        reassignedAt: serverTimestamp(),
        reassignedBy: performedBy,
        reassignmentReason: reason,
        updatedAt: serverTimestamp()
    };
    matchedFields.forEach((item) => {
        updates[item.field] = targetEmail;
        updates[item.previousField] = fromEmail;
        if (item.field === 'assignedToRSA') {
            updates.rsaAssignedAt = serverTimestamp();
            updates.rsaAssignmentMode = 'super_admin_single_transfer';
        }
    });

    try {
        await updateDoc(doc(db, 'submissions', sub.id), updates);
        if (matchedFields.some((item) => item.field === 'assignedToRSA')) {
            await writeRsaTransferHistory(sub, targetEmail, 'super_admin_single_transfer');
        }
        await addDoc(collection(db, 'audit'), {
            action: 'application_transferred',
            transferType: 'single_application',
            submissionId: sub.id,
            customerName,
            fromUser: fromEmail,
            toUser: targetEmail,
            transferFields: matchedFields.map((item) => item.field),
            reason,
            performedBy,
            timestamp: serverTimestamp()
        });
        selectedTransferSubmissionIds.delete(sub.id);
        showNotification('Application transferred successfully.', 'success');
        renderTransferApplications();
    } catch (error) {
        showNotification('Failed to transfer application.', 'error');
    }
}

async function transferSelectedApplications() {
    const fromEmail = normalizeEmail(document.getElementById('transferFromUser')?.value || '');
    const toEmail = normalizeEmail(document.getElementById('transferToUser')?.value || '');
    const reason = String(document.getElementById('transferReasonInput')?.value || '').trim();
    const button = document.getElementById('transferSelectedApplicationsBtn');
    const originalHtml = button?.innerHTML || '';

    if (!fromEmail) return showNotification('Choose the user you are transferring from.', 'warning');
    if (!reason) return showNotification('Enter a reason for this transfer.', 'warning');

    if (isTransferRsaRoundRobinMode()) {
        return transferSelectedApplicationsByRsaRoundRobin({ fromEmail, reason, button });
    }

    if (!toEmail) return showNotification('Choose the user you are transferring to.', 'warning');
    if (fromEmail === toEmail) return showNotification('Source and target user cannot be the same.', 'warning');

    const selectedIds = [...selectedTransferSubmissionIds];
    const submissionsToTransfer = allSubmissions.filter((sub) => (
        selectedIds.includes(sub.id) && getTransferMatchedOwnerFieldsForMode(sub, fromEmail).length > 0
    ));

    if (!submissionsToTransfer.length) {
        selectedTransferSubmissionIds.clear();
        renderTransferApplications();
        return showNotification('No selected applications are still assigned to the source user.', 'warning');
    }

    const confirmed = await openTransferConfirmModal({
        count: submissionsToTransfer.length,
        fromEmail,
        toEmail,
        reason
    });
    if (!confirmed) return;

    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Transferring...';
        }

        const performedBy = currentUser?.email || '';
        await Promise.all(submissionsToTransfer.map((sub) => {
            const matchedFields = getTransferMatchedOwnerFieldsForMode(sub, fromEmail);
            const updates = {
                applicationTransferredAt: serverTimestamp(),
                applicationTransferredBy: performedBy,
                applicationTransferType: 'user',
                applicationTransferReason: reason,
                applicationTransferFrom: fromEmail,
                applicationTransferTo: toEmail,
                applicationTransferFields: matchedFields.map((item) => item.field),
                updatedAt: serverTimestamp()
            };
            matchedFields.forEach((item) => {
                updates[item.field] = toEmail;
                updates[item.previousField] = fromEmail;
                if (item.field === 'assignedToRSA') {
                    updates.rsaAssignedAt = serverTimestamp();
                    updates.rsaAssignmentMode = 'super_admin_batch_transfer';
                }
            });
            return updateDoc(doc(db, 'submissions', sub.id), updates);
        }));

        await Promise.all(submissionsToTransfer.map((sub) => {
            const matchedFields = getTransferMatchedOwnerFieldsForMode(sub, fromEmail);
            if (!matchedFields.some((item) => item.field === 'assignedToRSA')) return Promise.resolve();
            return writeRsaTransferHistory(sub, toEmail, 'super_admin_batch_transfer');
        }));

        await addDoc(collection(db, 'audit'), {
            action: 'applications_transferred',
            transferType: 'user',
            transferLabel: 'User',
            applicationCount: submissionsToTransfer.length,
            applicationIds: submissionsToTransfer.map((sub) => sub.id).slice(0, 200),
            applicationIdsTruncated: submissionsToTransfer.length > 200,
            fromUser: fromEmail,
            toUser: toEmail,
            reason,
            performedBy,
            timestamp: serverTimestamp()
        });

        selectedTransferSubmissionIds.clear();
        const reasonInput = document.getElementById('transferReasonInput');
        if (reasonInput) reasonInput.value = '';
        showNotification(`${submissionsToTransfer.length} application${submissionsToTransfer.length === 1 ? '' : 's'} transferred successfully.`, 'success');
        renderTransferApplications();
    } catch (error) {
        showNotification('Failed to transfer selected applications.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

async function ensureLookupDataLoaded() {
    await ensureBackdateUsersLoaded();
    if (allSubmissions.length) return;
    const snap = await getDocs(query(collection(db, 'submissions'), orderBy('uploadedAt', 'desc')));
    allSubmissions = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
}

function setBackdateSearchStatus(message = '', type = 'info') {
    const status = document.getElementById('backdateSearchStatus');
    if (!status) return;
    if (!String(message || '').trim()) {
        status.style.display = 'none';
        status.textContent = '';
        return;
    }
    const styles = {
        info: ['#bfdbfe', '#eff6ff', '#1d4ed8'],
        warning: ['#fcd34d', '#fffbeb', '#92400e'],
        error: ['#fecaca', '#fef2f2', '#991b1b']
    };
    const [border, background, color] = styles[type] || styles.info;
    status.style.display = 'block';
    status.style.borderColor = border;
    status.style.background = background;
    status.style.color = color;
    status.textContent = message;
}

function openBackdateSearchModal() {
    const modal = document.getElementById('backdateSearchModal');
    if (!modal) return;
    setBackdateSearchStatus('');
    const input = document.getElementById('backdatePenInput');
    if (input) input.value = '';
    modal.classList.add('active');
    setTimeout(() => input?.focus(), 50);
}

function closeBackdateSearchModal() {
    document.getElementById('backdateSearchModal')?.classList.remove('active');
}

function openBackdateEditorModal() {
    document.getElementById('backdateEditorModal')?.classList.add('active');
}

function closeBackdateEditorModal() {
    document.getElementById('backdateEditorModal')?.classList.remove('active');
}

async function ensureBackdateUsersLoaded() {
    if (allUsers.length) return;
    const snap = await getDocs(query(collection(db, 'users')));
    allUsers = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
}

async function findSubmissionByPenNumber(penNo = '') {
    const normalized = normalizePenNumber(penNo);
    if (!normalized) return null;
    const variants = getPenNumberQueryVariants(penNo);
    const submissionsRef = collection(db, 'submissions');
    const queries = [
        query(submissionsRef, where('customerDetails.penNoNormalized', '==', normalized)),
        query(submissionsRef, where('penNoNormalized', '==', normalized))
    ];
    if (variants.length) {
        queries.push(
            query(submissionsRef, where('customerDetails.penNo', 'in', variants)),
            query(submissionsRef, where('penNo', 'in', variants))
        );
    }

    const snapshots = await Promise.all(queries.map((q) => getDocs(q).catch(() => null)));
    const found = new Map();
    snapshots.forEach((snap) => {
        snap?.docs?.forEach((d) => found.set(d.id, { id: d.id, ...d.data() }));
    });
    allSubmissions.forEach((sub) => {
        const subPen = normalizePenNumber(getSubmissionPenNumber(sub));
        const subPenNormalized = normalizePenNumber(sub?.customerDetails?.penNoNormalized || sub?.penNoNormalized || '');
        if (subPen === normalized || subPenNormalized === normalized) found.set(sub.id, sub);
    });
    return Array.from(found.values())[0] || null;
}

async function findSubmissionsByApplicationLookup(value = '') {
    const raw = String(value || '').trim();
    if (!raw) return [];
    await ensureLookupDataLoaded();

    const found = new Map();
    const penMatch = await findSubmissionByPenNumber(raw);
    if (penMatch?.id) found.set(penMatch.id, penMatch);

    const normalizedName = normalizeCustomerName(raw);
    const nameMatches = allSubmissions
        .filter((sub) => {
            const customerName = normalizeCustomerName(getSubmissionCustomerName(sub));
            if (!customerName) return false;
            return customerName === normalizedName
                || customerName.startsWith(normalizedName)
                || customerName.includes(normalizedName);
        })
        .sort((a, b) => getTimestampMillis(b.updatedAt || b.uploadedAt || b.createdAt) - getTimestampMillis(a.updatedAt || a.uploadedAt || a.createdAt));

    nameMatches.forEach((sub) => found.set(sub.id, sub));
    return Array.from(found.values());
}

function getFirstLookupMatch(matches = []) {
    return Array.isArray(matches) && matches.length ? matches[0] : null;
}

function timestampToDateTimeLocal(value) {
    const ms = getTimestampMillis(value);
    if (!ms) return '';
    const date = new Date(ms);
    const pad = (num) => String(num).padStart(2, '0');
    return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}T${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

function parseDateTimeLocalInput(value = '') {
    const raw = String(value || '').trim();
    if (!raw) return null;
    const parsed = new Date(raw);
    return Number.isFinite(parsed.getTime()) ? parsed : null;
}

function hasBackdateAssignmentChange(changes = []) {
    return changes.some((change) => {
        const field = String(change?.field || '').trim();
        return BACKDATE_ASSIGNMENT_FIELDS.has(field);
    });
}

async function syncBackdateChatAssignmentMeta(submissionId = '', submission = {}, updates = {}) {
    if (!submissionId) return;
    const nextSubmission = { ...submission, ...updates };
    const uploadedBy = normalizeEmail(nextSubmission.uploadedBy || '');
    const assignedTo = normalizeEmail(nextSubmission.assignedTo || '');
    const reviewedBy = normalizeEmail(nextSubmission.reviewedBy || '');
    const assignedToRSA = normalizeEmail(nextSubmission.assignedToRSA || '');
    const assignedToPayment = normalizeEmail(nextSubmission.assignedToPayment || '');
    const participants = [uploadedBy, assignedTo, reviewedBy, assignedToRSA, assignedToPayment].filter(Boolean);
    const uniqueParticipants = Array.from(new Set(participants));

    await setDoc(doc(db, 'applicationChats', submissionId), {
        submissionId,
        customerName: nextSubmission.customerName || nextSubmission.customerDetails?.customerName || '',
        uploadedBy,
        assignedTo,
        reviewedBy,
        assignedToRSA,
        assignedToPayment,
        participants: uniqueParticipants,
        stageSummaries: {
            review: { handlerEmail: assignedTo || reviewedBy },
            rsa: { handlerEmail: assignedToRSA },
            payment: { handlerEmail: assignedToPayment }
        },
        updatedAt: serverTimestamp()
    }, { merge: true });
}

function getBackdateUsersForStage(stage = {}, currentEmail = '') {
    const users = getActiveUsersByRoles(stage.roles || []);
    const normalizedCurrent = normalizeEmail(currentEmail);
    if (normalizedCurrent && !users.some((user) => normalizeEmail(user.email) === normalizedCurrent)) {
        const existing = allUsers.find((user) => normalizeEmail(user.email) === normalizedCurrent);
        users.unshift(existing || { email: normalizedCurrent, fullName: normalizedCurrent, role: 'user' });
    }
    return users.sort((a, b) => String(a.fullName || a.email || '').localeCompare(String(b.fullName || b.email || '')));
}

function renderBackdateEditor(submission = {}) {
    currentBackdateSubmissionId = submission.id || '';
    currentBackdateSubmission = { ...submission };
    const summary = document.getElementById('backdateEditorSummary');
    if (summary) {
        const items = [
            ['Customer', submission.customerName || submission.customerDetails?.customerName || 'Unknown'],
            ['PEN Number', getSubmissionPenNumber(submission) || '-'],
            ['Application ID', submission.id || '-'],
            ['Status', String(submission.status || '-').replaceAll('_', ' ')]
        ];
        summary.innerHTML = items.map(([label, value]) => `
            <div class="backdate-summary-item">
                <span>${escapeHtml(label)}</span>
                <strong>${escapeHtml(value)}</strong>
            </div>
        `).join('');
    }

    const body = document.getElementById('backdateStageTableBody');
    if (!body) return;
    body.innerHTML = BACKDATE_STAGE_DEFINITIONS.map((stage) => {
        const timestampValue = stage.timestampGetter(submission);
        const selectedPerson = normalizeEmail(submission?.[stage.personField] || submission?.[stage.mirrorPersonFields?.[0]] || '');
        return `
            <tr data-backdate-stage="${escapeHtml(stage.key)}">
                <td>
                    <div class="backdate-stage-title">
                        <strong>${escapeHtml(stage.label)}</strong>
                        <span>${escapeHtml(stage.description)}</span>
                    </div>
                </td>
                <td>${escapeHtml(formatDate(timestampValue))}</td>
                <td><input type="datetime-local" id="backdate-time-${escapeHtml(stage.key)}" value="${escapeHtml(timestampToDateTimeLocal(timestampValue))}"></td>
                <td><select id="backdate-person-${escapeHtml(stage.key)}">${optionsForUsers(getBackdateUsersForStage(stage, selectedPerson), selectedPerson)}</select></td>
            </tr>
        `;
    }).join('');
    const reason = document.getElementById('backdateReasonInput');
    if (reason) reason.value = '';
}

async function searchBackdatePenNumber() {
    const input = document.getElementById('backdatePenInput');
    const button = document.getElementById('searchBackdatePenBtn');
    const searchValue = String(input?.value || '').trim();
    if (!searchValue) {
        setBackdateSearchStatus('Enter a customer PEN number or name.', 'warning');
        return;
    }
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Searching...';
        }
        setBackdateSearchStatus('Searching applications...', 'info');
        const matches = await findSubmissionsByApplicationLookup(searchValue);
        const submission = getFirstLookupMatch(matches);
        if (!submission) {
            setBackdateSearchStatus('No application found for that PEN number or customer name.', 'error');
            return;
        }
        if (matches.length > 1) {
            showNotification(`${matches.length} matches found. Opening the newest match: ${getSubmissionCustomerName(submission) || getSubmissionPenNumber(submission) || submission.id}.`, 'info');
        }
        renderBackdateEditor(submission);
        closeBackdateSearchModal();
        openBackdateEditorModal();
    } catch (error) {
        console.error('Backdate search failed:', error);
        setBackdateSearchStatus('Failed to search for this PEN number or customer name.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

async function saveBackdateChanges() {
    const submissionId = currentBackdateSubmissionId;
    const submission = allSubmissions.find((sub) => sub.id === submissionId) || currentBackdateSubmission || {};
    if (!submissionId) return showNotification('No application is open for backdating.', 'warning');
    const reason = String(document.getElementById('backdateReasonInput')?.value || '').trim();

    const updates = {
        backdatedAt: serverTimestamp(),
        backdatedBy: currentUser?.email || '',
        backdateReason: reason,
        updatedAt: serverTimestamp(),
        updatedBy: currentUser?.email || ''
    };
    const changes = [];

    BACKDATE_STAGE_DEFINITIONS.forEach((stage) => {
        const timeInput = document.getElementById(`backdate-time-${stage.key}`);
        const personInput = document.getElementById(`backdate-person-${stage.key}`);
        const newDate = parseDateTimeLocalInput(timeInput?.value || '');
        const oldTimeMs = getTimestampMillis(stage.timestampGetter(submission));
        if (newDate && newDate.getTime() !== oldTimeMs) {
            updates[stage.timestampField] = newDate;
            changes.push({
                stage: stage.key,
                field: stage.timestampField,
                oldValue: oldTimeMs ? new Date(oldTimeMs).toISOString() : '',
                newValue: newDate.toISOString()
            });
            (stage.mirrorTimestampFields || []).forEach((field) => {
                const oldMirrorTimeMs = getTimestampMillis(submission?.[field]);
                updates[field] = newDate;
                changes.push({
                    stage: stage.key,
                    field,
                    oldValue: oldMirrorTimeMs ? new Date(oldMirrorTimeMs).toISOString() : '',
                    newValue: newDate.toISOString()
                });
            });
        }

        const newPerson = normalizeEmail(personInput?.value || '');
        const oldPerson = normalizeEmail(submission?.[stage.personField] || '');
        if (newPerson !== oldPerson) {
            updates[stage.personField] = newPerson;
            changes.push({
                stage: stage.key,
                field: stage.personField,
                oldValue: oldPerson,
                newValue: newPerson
            });
        }
        (stage.mirrorPersonFields || []).forEach((field) => {
            const oldMirror = normalizeEmail(submission?.[field] || '');
            if (newPerson !== oldMirror) {
                updates[field] = newPerson;
                changes.push({
                    stage: stage.key,
                    field,
                    oldValue: oldMirror,
                    newValue: newPerson
                });
            }
        });
    });

    const uploadDateInput = document.getElementById('backdate-time-upload');
    const commissionBaseDate = parseDateTimeLocalInput(uploadDateInput?.value || '');
    if (commissionBaseDate) {
        const commissionSettings = await getCommissionSettings(db);
        const nextRate = resolveCommissionRateForTimestamp(commissionBaseDate.getTime(), commissionSettings);
        const oldRate = resolveSubmissionCommissionRate(submission, commissionSettings);
        updates.commissionRate = nextRate;
        updates.commissionRatePercent = Number((nextRate * 100).toFixed(4));
        updates.commissionRateLabel = formatCommissionRateLabel(nextRate);
        updates.commissionRateEffectiveFrom = commissionSettings.effectiveFromIso || getDefaultCommissionSettings().effectiveFromIso;
        updates.commissionRateAssignedAtIso = new Date().toISOString();
        if (nextRate !== oldRate) {
            changes.push({
                stage: 'commission',
                field: 'commissionRate',
                oldValue: formatCommissionRateLabel(oldRate),
                newValue: formatCommissionRateLabel(nextRate)
            });
        }
    }

    if (!changes.length) {
        showNotification('No backdate changes to save.', 'info');
        return;
    }

    updates.backdateRestoreSnapshot = createBackdateRestoreSnapshot(submission, changes);
    updates.backdateRestoreStatus = 'available';
    updates.backdateRestoredAt = deleteField();
    updates.backdateRestoredBy = deleteField();

    const button = document.getElementById('saveBackdateChangesBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }
        await updateDoc(doc(db, 'submissions', submissionId), updates);
        if (hasBackdateAssignmentChange(changes)) {
            try {
                await syncBackdateChatAssignmentMeta(submissionId, submission, updates);
            } catch (chatError) {
                console.warn('Backdate chat assignment sync failed:', chatError);
            }
        }
        await addDoc(collection(db, 'audit'), {
            action: 'application_backdated',
            submissionId,
            customerName: submission.customerName || submission.customerDetails?.customerName || '',
            penNo: getSubmissionPenNumber(submission),
            reason,
            changes,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification('Backdate changes saved successfully', 'success');
        closeBackdateEditorModal();
        setTimeout(openBackdateSearchModal, 80);
    } catch (error) {
        console.error('Backdate save failed:', error);
        showNotification('Failed to save backdate changes', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

window.restoreBackdatedApplication = async (submissionId) => {
    const cachedSubmission = allSubmissions.find((sub) => sub.id === submissionId);
    if (!cachedSubmission) {
        showNotification('Backdated application not found.', 'error');
        return;
    }

    const confirmed = window.confirm(
        `Restore the original date, time, and handler values for ${getSubmissionCustomerName(cachedSubmission) || 'this application'}?`
    );
    if (!confirmed) return;

    const button = document.querySelector(`[data-restore-backdate="${CSS.escape(submissionId)}"]`);
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Restoring...';
        }

        const latestSnap = await getDoc(doc(db, 'submissions', submissionId));
        if (!latestSnap.exists()) throw new Error('Application no longer exists.');
        const submission = { id: latestSnap.id, ...latestSnap.data() };
        if (submission.backdateRestoreStatus === 'restored') {
            showNotification('This application has already been restored.', 'info');
            return;
        }

        const snapshot = getBackdateRestoreSnapshot(submission)
            || await fetchLegacyBackdateRestoreSnapshot(submissionId);
        const values = snapshot?.values || {};
        const restoreUpdates = {};
        const restoredChanges = [];

        Object.entries(values).forEach(([field, original]) => {
            if (!BACKDATE_RESTORABLE_FIELDS.has(field)) return;
            const exists = original?.exists === true;
            restoreUpdates[field] = exists ? original.value : deleteField();
            restoredChanges.push({
                field,
                backdatedValue: Object.prototype.hasOwnProperty.call(submission, field) ? submission[field] : null,
                restoredValue: exists ? original.value : null,
                restoredAsMissing: !exists
            });
        });

        if (!restoredChanges.length) {
            showNotification('The original values are unavailable for this backdate record.', 'warning');
            return;
        }

        if (Object.prototype.hasOwnProperty.call(values, 'commissionRate')) {
            const originalRate = values.commissionRate?.exists === true ? Number(values.commissionRate.value || 0) : 0;
            restoreUpdates.commissionRatePercent = originalRate > 0
                ? Number((originalRate * 100).toFixed(4))
                : deleteField();
            restoreUpdates.commissionRateLabel = originalRate > 0
                ? formatCommissionRateLabel(originalRate)
                : deleteField();
        }

        restoreUpdates.backdateRestoreStatus = 'restored';
        restoreUpdates.backdateRestoredAt = serverTimestamp();
        restoreUpdates.backdateRestoredBy = currentUser?.email || '';
        restoreUpdates.updatedAt = serverTimestamp();
        restoreUpdates.updatedBy = currentUser?.email || '';

        await updateDoc(doc(db, 'submissions', submissionId), restoreUpdates);
        const restoredAssignmentFields = restoredChanges.filter((change) => BACKDATE_ASSIGNMENT_FIELDS.has(String(change?.field || '').trim()));
        if (restoredAssignmentFields.length) {
            try {
                const restoredSubmission = { ...submission };
                restoredAssignmentFields.forEach((change) => {
                    const field = String(change?.field || '').trim();
                    if (change.restoredAsMissing) {
                        delete restoredSubmission[field];
                    } else {
                        restoredSubmission[field] = change.restoredValue || '';
                    }
                });
                await syncBackdateChatAssignmentMeta(submissionId, restoredSubmission, {});
            } catch (chatError) {
                console.warn('Backdate restore chat assignment sync failed:', chatError);
            }
        }
        await addDoc(collection(db, 'audit'), {
            action: 'application_backdate_restored',
            submissionId,
            customerName: getSubmissionCustomerName(submission),
            penNo: getSubmissionPenNumber(submission),
            restoredChanges,
            source: snapshot?.legacy ? 'audit_history' : 'stored_snapshot',
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification('Original application date and time restored successfully.', 'success');
    } catch (error) {
        console.error('Backdate restore failed:', error);
        showNotification(error?.message || 'Failed to restore original application date and time.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
};

function setCustomerEditSearchStatus(message = '', type = 'info') {
    const status = document.getElementById('customerEditSearchStatus');
    if (!status) return;
    if (!String(message || '').trim()) {
        status.style.display = 'none';
        status.textContent = '';
        return;
    }
    const styles = {
        info: ['#bfdbfe', '#eff6ff', '#1d4ed8'],
        warning: ['#fcd34d', '#fffbeb', '#92400e'],
        error: ['#fecaca', '#fef2f2', '#991b1b']
    };
    const [border, background, color] = styles[type] || styles.info;
    status.style.display = 'block';
    status.style.borderColor = border;
    status.style.background = background;
    status.style.color = color;
    status.textContent = message;
}

function openCustomerEditSearchModal() {
    const modal = document.getElementById('customerEditSearchModal');
    if (!modal) return;
    setCustomerEditSearchStatus('');
    renderCustomerEditSearchMatches([]);
    const input = document.getElementById('customerEditPenInput');
    if (input) input.value = '';
    modal.classList.add('active');
    setTimeout(() => input?.focus(), 50);
}

function closeCustomerEditSearchModal() {
    document.getElementById('customerEditSearchModal')?.classList.remove('active');
    renderCustomerEditSearchMatches([]);
}

function openCustomerEditModal() {
    document.getElementById('customerEditModal')?.classList.add('active');
}

function closeCustomerEditModal() {
    document.getElementById('customerEditModal')?.classList.remove('active');
}

function formatCustomerEditInputValue(value, type = 'text') {
    if (value === undefined || value === null) return '';
    if (type === 'date') {
        const raw = String(value || '').trim();
        if (/^\d{4}-\d{2}-\d{2}/.test(raw)) return raw.slice(0, 10);
        const ms = getTimestampMillis(value);
        if (!ms) return '';
        const date = new Date(ms);
        const pad = (num) => String(num).padStart(2, '0');
        return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
    }
    return String(value || '').trim();
}

function getCustomerDetailValue(submission = {}, key = '') {
    const details = submission?.customerDetails && typeof submission.customerDetails === 'object' ? submission.customerDetails : {};
    const topLevelMap = {
        name: submission.customerName,
        penNo: submission.penNo,
        rsaBalance: submission.rsaBalance,
        rsa25: submission.rsa25Percent || submission.rsa25,
        houseNumber: submission.houseNumber,
        propertyType: submission.propertyType,
        propertyValue: submission.propertyValue,
        loanAmount: submission.loanAmount,
        tenor: submission.tenor,
        accountNo: submission.accountNo
    };
    return details[key] ?? topLevelMap[key] ?? '';
}

function getSuperAdminApplicationDetailsButtonHtml(submissionId = '', label = 'App Details') {
    return `
        <button type="button" class="action-btn" onclick="window.openSuperAdminApplicationDetails('${escapeHtml(submissionId)}')">
            <i class="fas fa-circle-info"></i> ${escapeHtml(label)}
        </button>
    `;
}

function renderSuperAdminDetailsGrid(fields = []) {
    return `
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:10px;">
            ${fields.map(([label, value]) => `
                <div style="border:1px solid #e2e8f0;border-radius:8px;background:#f8fafc;padding:10px;">
                    <div style="font-size:11px;font-weight:800;color:#64748b;text-transform:uppercase;margin-bottom:5px;">${escapeHtml(label)}</div>
                    <div style="font-size:14px;font-weight:700;color:#0f172a;">${escapeHtml(value || '-')}</div>
                </div>
            `).join('')}
        </div>
    `;
}

window.openSuperAdminApplicationDetails = (submissionId = '') => {
    const submission = allSubmissions.find((sub) => sub.id === submissionId);
    if (!submission) {
        showNotification('Application details not found', 'error');
        return;
    }
    const sections = [
        {
            title: 'Customer Details',
            fields: [
                ['Customer Name', getSubmissionCustomerName(submission) || 'Unknown'],
                ['PEN Number', getSubmissionPenNumber(submission) || '-'],
                ['Email', getCustomerDetailValue(submission, 'email') || '-'],
                ['Phone', getCustomerDetailValue(submission, 'phone') || '-'],
                ['Address', getCustomerDetailValue(submission, 'address') || '-'],
                ['PFA', getCustomerDetailValue(submission, 'pfa') || '-']
            ]
        },
        {
            title: 'Amounts',
            fields: [
                ['RSA Balance', formatMoneyPreview(getSubmissionRsaBalance(submission))],
                ['25% RSA Balance', formatMoneyPreview(getSubmissionTwentyFivePercent(submission))],
                ['Commission', formatMoneyPreview(getSubmissionCommissionAmountForDisplay(submission))],
                ['Property Value', formatMoneyPreview(getCustomerDetailValue(submission, 'propertyValue'))],
                ['Loan Amount', formatMoneyPreview(getCustomerDetailValue(submission, 'loanAmount'))],
                ['Commission Rate', formatCommissionRateLabel(Number(submission.commissionRate || 0)) || '-']
            ]
        },
        {
            title: 'Workflow',
            fields: [
                ['Status', String(submission.status || '-').replaceAll('_', ' ')],
                ['Uploader', getUserDisplayNameByEmail(submission.uploadedBy || '')],
                ['Reviewer', getUserDisplayNameByEmail(submission.assignedTo || submission.reviewedBy || '')],
                ['RSA Officer', getUserDisplayNameByEmail(submission.assignedToRSA || '')],
                ['Payment Officer', getUserDisplayNameByEmail(submission.assignedToPayment || submission.paidBy || '')],
                ['Application ID', submission.id || '-']
            ]
        }
    ];

    const modal = document.createElement('div');
    modal.className = 'modal active';
    modal.innerHTML = `
        <div class="modal-content" style="max-width:980px;max-height:90vh;overflow-y:auto;">
            <div class="modal-header">
                <h2><i class="fas fa-circle-info"></i> Application Details</h2>
                <button class="close-btn" type="button">&times;</button>
            </div>
            <div class="modal-body">
                <div class="document-info" style="margin-bottom:16px;">
                    <h3>${escapeHtml(getSubmissionCustomerName(submission) || 'Unknown Customer')}</h3>
                    <p>Application ID: ${escapeHtml(submission.id || '-')} | Status: ${escapeHtml(String(submission.status || '-').replaceAll('_', ' '))}</p>
                </div>
                ${sections.map((section) => `
                    <section style="margin-bottom:16px;">
                        <h3 style="margin:0 0 10px;color:#0f3b67;font-size:16px;">${escapeHtml(section.title)}</h3>
                        ${renderSuperAdminDetailsGrid(section.fields)}
                    </section>
                `).join('')}
            </div>
            <div class="modal-footer">
                <button class="cancel-btn" type="button">Close</button>
            </div>
        </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('button').forEach((button) => button.addEventListener('click', close));
    modal.addEventListener('click', (event) => {
        if (event.target === modal) close();
    });
};

function renderCustomerEditSearchMatches(matches = []) {
    currentCustomerEditSearchMatches = Array.isArray(matches) ? matches : [];
    const host = document.getElementById('customerEditSearchResults');
    if (!host) return;
    if (!currentCustomerEditSearchMatches.length) {
        host.innerHTML = '';
        host.style.display = 'none';
        return;
    }
    host.style.display = 'grid';
    host.innerHTML = currentCustomerEditSearchMatches.map((submission, index) => {
        const customerName = getSubmissionCustomerName(submission) || 'Unknown';
        const penNo = getSubmissionPenNumber(submission) || '-';
        const status = String(submission.status || '-').replaceAll('_', ' ');
        const uploadedAt = formatDate(getSubmissionOriginalUploadAt(submission));
        return `
            <button type="button" class="status-change-match-btn" data-customer-edit-match-index="${index}">
                <strong>${escapeHtml(customerName)}</strong>
                <span>PEN: ${escapeHtml(penNo)} | Status: ${escapeHtml(status)} | Date: ${escapeHtml(uploadedAt)}</span>
            </button>
        `;
    }).join('');
    host.querySelectorAll('[data-customer-edit-match-index]').forEach((button) => {
        button.addEventListener('click', async () => {
            const index = Number(button.getAttribute('data-customer-edit-match-index'));
            const submission = currentCustomerEditSearchMatches[index];
            if (!submission) return;
            await renderCustomerEditModal(submission);
            closeCustomerEditSearchModal();
            openCustomerEditModal();
        });
    });
}

async function renderCustomerEditModal(submission = {}) {
    await ensureCustomerEditPropertyConfigLoaded();
    currentCustomerEditSubmissionId = submission.id || '';
    currentCustomerEditSubmission = { ...submission };

    const summary = document.getElementById('customerEditSummary');
    if (summary) {
        const items = [
            ['Customer', submission.customerName || submission.customerDetails?.name || 'Unknown'],
            ['PEN Number', getSubmissionPenNumber(submission) || '-'],
            ['Application ID', submission.id || '-'],
            ['Status', String(submission.status || '-').replaceAll('_', ' ')]
        ];
        summary.innerHTML = items.map(([label, value]) => `
            <div class="customer-edit-summary-item">
                <span>${escapeHtml(label)}</span>
                <strong>${escapeHtml(value)}</strong>
            </div>
        `).join('');
    }

    const grid = document.getElementById('customerEditFormGrid');
    if (grid) {
        grid.innerHTML = CUSTOMER_EDIT_FIELDS.map((field) => {
            const value = formatCustomerEditInputValue(getCustomerDetailValue(submission, field.key), field.type);
            const style = field.wide ? ' style="grid-column:1/-1;"' : '';
            return `
                <label${style}>${escapeHtml(field.label)}
                    <input
                        type="${escapeHtml(field.type || 'text')}"
                        id="customer-edit-${escapeHtml(field.key)}"
                        value="${escapeHtml(value)}"
                        ${field.step ? `step="${escapeHtml(field.step)}"` : ''}
                    >
                </label>
            `;
        }).join('');
    }

    const rsaBalanceInput = document.getElementById('customer-edit-rsaBalance');
    if (rsaBalanceInput) {
        rsaBalanceInput.addEventListener('input', handleRsaBalanceChangeForCustomerEdit);
    }
    const rsa25Input = document.getElementById('customer-edit-rsa25');
    if (rsa25Input) {
        rsa25Input.addEventListener('input', handleRsaTwentyFiveChangeForCustomerEdit);
    }
    const dobInput = document.getElementById('customer-edit-dob');
    if (dobInput) {
        dobInput.addEventListener('input', () => {
            const tenorInput = document.getElementById('customer-edit-tenor');
            if (tenorInput) tenorInput.value = calculateTenorFromDob(dobInput.value);
        });
    }

    const reason = document.getElementById('customerEditReasonInput');
    if (reason) reason.value = '';

    await syncCustomerEditDerivedPropertyFields();
}

async function searchCustomerEditPenNumber() {
    const input = document.getElementById('customerEditPenInput');
    const button = document.getElementById('searchCustomerEditPenBtn');
    const searchValue = String(input?.value || '').trim();
    if (!searchValue) {
        setCustomerEditSearchStatus('Enter a customer PEN number or name.', 'warning');
        return;
    }
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Searching...';
        }
        renderCustomerEditSearchMatches([]);
        setCustomerEditSearchStatus('Searching applications...', 'info');
        const matches = await findSubmissionsByApplicationLookup(searchValue);
        const submission = getFirstLookupMatch(matches);
        if (!submission) {
            setCustomerEditSearchStatus('No application found for that PEN number or customer name.', 'error');
            return;
        }
        if (matches.length > 1) {
            setCustomerEditSearchStatus(`${matches.length} matching applications found. Select the exact customer below.`, 'warning');
            renderCustomerEditSearchMatches(matches);
            return;
        }
        await renderCustomerEditModal(submission);
        closeCustomerEditSearchModal();
        openCustomerEditModal();
    } catch (error) {
        console.error('Customer edit search failed:', error);
        setCustomerEditSearchStatus('Failed to search for this PEN number or customer name.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

function getCustomerEditFieldValue(key = '') {
    return String(document.getElementById(`customer-edit-${key}`)?.value || '').trim();
}

async function saveCustomerEditDetails() {
    const submissionId = currentCustomerEditSubmissionId;
    const submission = allSubmissions.find((sub) => sub.id === submissionId) || currentCustomerEditSubmission || {};
    if (!submissionId) return showNotification('No application is open for editing.', 'warning');

    await syncCustomerEditDerivedPropertyFields();

    const oldDetails = submission?.customerDetails && typeof submission.customerDetails === 'object' ? submission.customerDetails : {};
    const nextDetails = { ...oldDetails };
    const changes = [];

    CUSTOMER_EDIT_FIELDS.forEach((field) => {
        const oldValue = String(getCustomerDetailValue(submission, field.key) || '').trim();
        const newValue = getCustomerEditFieldValue(field.key);
        nextDetails[field.key] = newValue;
        if (newValue !== oldValue) {
            changes.push({
                field: field.key,
                label: field.label,
                oldValue,
                newValue
            });
        }
    });

    const nextCustomerName = String(nextDetails.name || '').trim();
    if (!nextCustomerName) {
        showNotification('Customer name is required.', 'warning');
        return;
    }

    const nextPen = String(nextDetails.penNo || '').trim();
    const oldPenNormalized = normalizePenNumber(getSubmissionPenNumber(submission));
    const nextPenNormalized = normalizePenNumber(nextPen);
    if (nextPenNormalized && nextPenNormalized !== oldPenNormalized) {
        const duplicate = await findSubmissionByPenNumber(nextPen);
        if (duplicate?.id && duplicate.id !== submissionId) {
            showNotification('Another application already uses this PEN number.', 'error');
            return;
        }
    }

    if (!String(nextDetails.rsa25 || '').trim()) {
        const rsaBalance = parseMoneyValue(nextDetails.rsaBalance);
        nextDetails.rsa25 = rsaBalance ? String(roundDownToThousand(rsaBalance * 0.25)) : '';
    }
    if (!String(nextDetails.rsaBalance || '').trim()) {
        const rsa25 = parseMoneyValue(nextDetails.rsa25);
        nextDetails.rsaBalance = rsa25 ? String(rsa25 * 4) : '';
    }
    nextDetails.customerName = nextCustomerName;
    nextDetails.rsa25Percent = String(nextDetails.rsa25 || '').trim();
    nextDetails.penNoNormalized = nextPenNormalized;

    const updates = {
        customerName: nextCustomerName,
        customerDetails: nextDetails,
        customerEmail: String(nextDetails.email || '').trim(),
        customerPhone: String(nextDetails.phone || '').trim(),
        customerNIN: String(nextDetails.nin || '').trim(),
        penNo: nextPen,
        penNoNormalized: nextPenNormalized,
        houseNumber: String(nextDetails.houseNumber || '').trim(),
        rsaBalance: String(nextDetails.rsaBalance || '').trim(),
        rsa25Percent: String(nextDetails.rsa25 || '').trim(),
        propertyType: String(nextDetails.propertyType || '').trim(),
        propertyValue: String(nextDetails.propertyValue || '').trim(),
        facilityFee: String(nextDetails.facilityFee || '').trim(),
        loanAmount: String(nextDetails.loanAmount || '').trim(),
        tenor: String(nextDetails.tenor || '').trim(),
        accountNo: String(nextDetails.accountNo || '').trim(),
        customerDetailsEditedAt: serverTimestamp(),
        customerDetailsEditedBy: currentUser?.email || '',
        customerDetailsEditReason: String(document.getElementById('customerEditReasonInput')?.value || '').trim(),
        updatedAt: serverTimestamp(),
        updatedBy: currentUser?.email || ''
    };

    if (!changes.length) {
        showNotification('No customer detail changes to save.', 'info');
        return;
    }

    const button = document.getElementById('saveCustomerEditBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }
        await updateDoc(doc(db, 'submissions', submissionId), updates);
        await addDoc(collection(db, 'audit'), {
            action: 'customer_details_updated',
            submissionId,
            customerName: nextCustomerName,
            oldCustomerName: submission.customerName || oldDetails.name || '',
            penNo: nextPen,
            oldPenNo: getSubmissionPenNumber(submission),
            reason: updates.customerDetailsEditReason,
            changes,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification('Customer details updated successfully', 'success');
        closeCustomerEditModal();
        setTimeout(openCustomerEditSearchModal, 80);
    } catch (error) {
        console.error('Customer detail save failed:', error);
        showNotification('Failed to save customer details', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

function setMarkPaidSearchStatus(message = '', type = 'info') {
    const status = document.getElementById('markPaidSearchStatus');
    if (!status) return;
    if (!String(message || '').trim()) {
        status.style.display = 'none';
        status.textContent = '';
        return;
    }
    const styles = {
        info: ['#bfdbfe', '#eff6ff', '#1d4ed8'],
        warning: ['#fcd34d', '#fffbeb', '#92400e'],
        error: ['#fecaca', '#fef2f2', '#991b1b']
    };
    const [border, background, color] = styles[type] || styles.info;
    status.style.display = 'block';
    status.style.borderColor = border;
    status.style.background = background;
    status.style.color = color;
    status.textContent = message;
}

function openMarkPaidSearchModal() {
    const modal = document.getElementById('markPaidSearchModal');
    if (!modal) return;
    setMarkPaidSearchStatus('');
    const input = document.getElementById('markPaidPenInput');
    if (input) input.value = '';
    modal.classList.add('active');
    setTimeout(() => input?.focus(), 50);
}

function closeMarkPaidSearchModal() {
    document.getElementById('markPaidSearchModal')?.classList.remove('active');
}

function openMarkPaidModal() {
    document.getElementById('markPaidModal')?.classList.add('active');
}

function closeMarkPaidModal() {
    document.getElementById('markPaidModal')?.classList.remove('active');
}

function getMarkPaidPaymentUsers(currentEmail = '') {
    const normalizedCurrent = normalizeEmail(currentEmail);
    const users = getUsersByRole('payment');
    if (normalizedCurrent && !users.some((user) => normalizeEmail(user.email) === normalizedCurrent)) {
        const existing = allUsers.find((user) => normalizeEmail(user.email) === normalizedCurrent);
        users.unshift(existing || { email: normalizedCurrent, fullName: normalizedCurrent, role: 'payment' });
    }
    return users.sort((a, b) => String(a.fullName || a.email || '').localeCompare(String(b.fullName || b.email || '')));
}

function renderMarkPaidModal(submission = {}) {
    currentMarkPaidSubmissionId = submission.id || '';
    currentMarkPaidSubmission = { ...submission };
    const selectedPaymentUser = normalizeEmail(submission.paidBy || submission.assignedToPayment || '');

    const summary = document.getElementById('markPaidSummary');
    if (summary) {
        const items = [
            ['Customer', submission.customerName || submission.customerDetails?.name || submission.customerDetails?.customerName || 'Unknown'],
            ['PEN Number', getSubmissionPenNumber(submission) || '-'],
            ['Status', String(submission.status || '-').replaceAll('_', ' ')],
            ['Current Payment User', getUserDisplayNameByEmail(submission.assignedToPayment || '') || '-'],
            ['Paid By', getUserDisplayNameByEmail(submission.paidBy || '') || '-'],
            ['Paid Date', formatDate(submission.paidAt)]
        ];
        summary.innerHTML = items.map(([label, value]) => `
            <div class="mark-paid-summary-item">
                <span>${escapeHtml(label)}</span>
                <strong>${escapeHtml(value)}</strong>
            </div>
        `).join('');
    }

    const paymentSelect = document.getElementById('markPaidPaymentUserSelect');
    if (paymentSelect) {
        const paymentUsers = getMarkPaidPaymentUsers(selectedPaymentUser);
        paymentSelect.innerHTML = optionsForUsers(paymentUsers, selectedPaymentUser);
        if (!paymentUsers.length) {
            paymentSelect.innerHTML = '<option value="">No active payment users found</option>';
        }
    }

    const reason = document.getElementById('markPaidReasonInput');
    if (reason) reason.value = '';
}

async function searchMarkPaidPenNumber() {
    const input = document.getElementById('markPaidPenInput');
    const button = document.getElementById('searchMarkPaidPenBtn');
    const searchValue = String(input?.value || '').trim();
    if (!searchValue) {
        setMarkPaidSearchStatus('Enter a customer PEN number or name.', 'warning');
        return;
    }
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Searching...';
        }
        setMarkPaidSearchStatus('Searching applications...', 'info');
        const matches = await findSubmissionsByApplicationLookup(searchValue);
        const submission = getFirstLookupMatch(matches);
        if (!submission) {
            setMarkPaidSearchStatus('No application found for that PEN number or customer name.', 'error');
            return;
        }
        if (matches.length > 1) {
            showNotification(`${matches.length} matches found. Opening the newest match: ${getSubmissionCustomerName(submission) || getSubmissionPenNumber(submission) || submission.id}.`, 'info');
        }
        renderMarkPaidModal(submission);
        closeMarkPaidSearchModal();
        openMarkPaidModal();
    } catch (error) {
        console.error('Mark paid search failed:', error);
        setMarkPaidSearchStatus('Failed to search for this PEN number or customer name.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

async function saveMarkPaidFromSuperAdmin() {
    if (markPaidSaveInProgress) {
        showNotification('Payment update is already saving. Please wait.', 'info');
        return;
    }
    const submissionId = currentMarkPaidSubmissionId;
    const submission = allSubmissions.find((sub) => sub.id === submissionId) || currentMarkPaidSubmission || {};
    if (!submissionId) return showNotification('No application is open for payment update.', 'warning');

    const selectedPaymentUser = normalizeEmail(document.getElementById('markPaidPaymentUserSelect')?.value || '');
    if (!selectedPaymentUser) {
        showNotification('Select the payment user who should reflect on this paid record.', 'warning');
        return;
    }

    const reason = String(document.getElementById('markPaidReasonInput')?.value || '').trim();
    const updates = {
        status: 'paid',
        paidAt: serverTimestamp(),
        paidBy: selectedPaymentUser,
        assignedToPayment: selectedPaymentUser,
        superAdminMarkedPaidAt: serverTimestamp(),
        superAdminMarkedPaidBy: currentUser?.email || '',
        superAdminMarkPaidReason: reason,
        updatedAt: serverTimestamp(),
        updatedBy: currentUser?.email || ''
    };
    if (!getTimestampMillis(submission.paymentAssignedAt)) {
        updates.paymentAssignedAt = serverTimestamp();
    }

    const button = document.getElementById('confirmMarkPaidBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        markPaidSaveInProgress = true;
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }
        await updateDoc(doc(db, 'submissions', submissionId), updates);
        await addDoc(collection(db, 'audit'), {
            action: 'super_admin_marked_paid',
            submissionId,
            customerName: submission.customerName || submission.customerDetails?.name || submission.customerDetails?.customerName || '',
            penNo: getSubmissionPenNumber(submission),
            previousStatus: submission.status || '',
            previousPaidBy: normalizeEmail(submission.paidBy || ''),
            newPaidBy: selectedPaymentUser,
            previousPaymentOfficer: normalizeEmail(submission.assignedToPayment || ''),
            newPaymentOfficer: selectedPaymentUser,
            reason,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification('Customer marked as paid successfully', 'success');
        closeMarkPaidModal();
        setTimeout(openMarkPaidSearchModal, 80);
    } catch (error) {
        console.error('Super admin mark paid failed:', error);
        showNotification('Failed to mark customer as paid', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
        markPaidSaveInProgress = false;
    }
}

function setStatusChangeSearchStatus(message = '', type = 'info') {
    const status = document.getElementById('statusChangeSearchStatus');
    if (!status) return;
    if (!String(message || '').trim()) {
        status.style.display = 'none';
        status.textContent = '';
        return;
    }
    const styles = {
        info: ['#bfdbfe', '#eff6ff', '#1d4ed8'],
        warning: ['#fcd34d', '#fffbeb', '#92400e'],
        error: ['#fecaca', '#fef2f2', '#991b1b']
    };
    const [border, background, color] = styles[type] || styles.info;
    status.style.display = 'block';
    status.style.borderColor = border;
    status.style.background = background;
    status.style.color = color;
    status.textContent = message;
}

function openStatusChangeSearchModal() {
    const modal = document.getElementById('statusChangeSearchModal');
    if (!modal) return;
    setStatusChangeSearchStatus('');
    renderStatusChangeSearchMatches([]);
    const input = document.getElementById('statusChangePenInput');
    if (input) input.value = '';
    modal.classList.add('active');
    setTimeout(() => input?.focus(), 50);
}

function closeStatusChangeSearchModal() {
    document.getElementById('statusChangeSearchModal')?.classList.remove('active');
    renderStatusChangeSearchMatches([]);
}

function openStatusChangeModal() {
    document.getElementById('statusChangeModal')?.classList.add('active');
}

function closeStatusChangeModal() {
    document.getElementById('statusChangeModal')?.classList.remove('active');
}

function isAuditCommissionPending(submission = {}) {
    return submission.paymentMadeByUploader === true
        && String(submission.auditCommissionStatus || '').trim().toLowerCase() === 'pending'
        && isFinalSubmissionStatus(submission);
}

function getStatusChangeOptions(currentStatus = '', submission = {}) {
    const normalized = String(currentStatus || '').trim().toLowerCase();
    const selected = isAuditCommissionPending(submission) ? 'audit_pending' : normalized;
    const options = [
        ['pending', 'Pending / Reviewer Queue'],
        ['approved', 'Approved / RSA Queue'],
        ['processing_to_pfa', 'Processing to PFA / Reopen to RSA'],
        ['rejected_by_rsa', 'Rejected by RSA'],
        ['sent_to_pfa', 'Sent to PFA'],
        ['audit_pending', 'Audit Queue / Commission Payable'],
        ['paid', 'Paid'],
        ['cleared', 'Cleared']
    ];
    if (normalized && !options.some(([value]) => value === normalized)) {
        options.unshift([normalized, normalized.replaceAll('_', ' ').replace(/\b\w/g, (c) => c.toUpperCase())]);
    }
    return options.map(([value, label]) => (
        `<option value="${escapeHtml(value)}" ${value === selected ? 'selected' : ''}>${escapeHtml(label)}</option>`
    )).join('');
}

function getStageRerouteConfig(submission = {}) {
    const status = String(submission.status || submission.workflowStatus || '').trim().toLowerCase();
    const auditStatus = String(submission.auditCommissionStatus || '').trim().toLowerCase();
    if (status === 'draft') {
        return { key: 'draft', label: 'Draft', reroutable: false, reason: 'Draft applications are not in a workflow queue yet.' };
    }
    if (status === 'deleted') {
        return { key: 'deleted', label: 'Deleted', reroutable: false, reason: 'Deleted applications cannot be rerouted.' };
    }
    if (status === 'cleared') {
        return { key: 'cleared', label: 'Cleared', reroutable: false, reason: 'Cleared applications are closed.' };
    }
    if (status === 'audit_pending' || auditStatus === 'pending') {
        return { key: 'audit', label: 'Audit Queue', reroutable: false, reason: 'Audit queue records are handled by the Audit dashboard and do not have a single assigned officer field.' };
    }
    if (status === 'paid') {
        return {
            key: 'payment',
            label: 'Payment Stage',
            field: 'assignedToPayment',
            previousField: 'previousPayment',
            roles: ['payment'],
            currentEmail: normalizeEmail(submission.assignedToPayment || submission.paidBy || ''),
            timestampField: 'paymentAssignedAt',
            assignmentMethodField: 'paymentAssignmentMethod',
            assignmentMethod: 'super_admin_stage_reroute',
            reroutable: true
        };
    }
    if (
        status === 'sent_to_pfa' ||
        status === 'rsa_submitted' ||
        submission.finalSubmitted === true ||
        submission.rsaSubmitted === true ||
        getTimestampMillis(submission.finalSubmittedAt) > 0 ||
        getTimestampMillis(submission.rsaSubmittedAt) > 0
    ) {
        return {
            key: 'payment',
            label: 'Payment Stage',
            field: 'assignedToPayment',
            previousField: 'previousPayment',
            roles: ['payment'],
            currentEmail: normalizeEmail(submission.assignedToPayment || ''),
            timestampField: 'paymentAssignedAt',
            assignmentMethodField: 'paymentAssignmentMethod',
            assignmentMethod: 'super_admin_stage_reroute',
            reroutable: true
        };
    }
    if (status === 'processing_to_pfa' || status === 'approved' || status === 'rejected_by_rsa' || normalizeEmail(submission.assignedToRSA)) {
        return {
            key: 'rsa',
            label: status === 'rejected_by_rsa' ? 'RSA Rejected Stage' : 'RSA Stage',
            field: 'assignedToRSA',
            previousField: 'previousRSA',
            roles: ['rsa'],
            currentEmail: normalizeEmail(submission.assignedToRSA || ''),
            timestampField: 'rsaAssignedAt',
            assignmentMethodField: 'rsaAssignmentMode',
            assignmentMethod: 'super_admin_stage_reroute',
            reroutable: true
        };
    }
    return {
        key: 'review',
        label: status === 'rejected' || status === 'rejected_by_reviewer' ? 'Reviewer Rejected Stage' : 'Reviewer Stage',
        field: 'assignedTo',
        previousField: 'previousReviewer',
        roles: ['reviewer'],
        currentEmail: normalizeEmail(submission.assignedTo || submission.reviewedBy || ''),
        assignmentMethodField: 'assignmentMode',
        assignmentMethod: 'super_admin_stage_reroute',
        reroutable: true
    };
}

function getStageRerouteUsers(config = {}) {
    if (!config?.reroutable) return [];
    const users = getActiveUsersByRoles(config.roles || []);
    const currentEmail = normalizeEmail(config.currentEmail || '');
    if (currentEmail && !users.some((user) => normalizeEmail(user.email) === currentEmail)) {
        const existing = allUsers.find((user) => normalizeEmail(user.email) === currentEmail);
        users.unshift(existing || { email: currentEmail, fullName: currentEmail, role: config.roles?.[0] || 'user' });
    }
    return users.sort((a, b) => getTransferUserOptionLabel(a.email).localeCompare(getTransferUserOptionLabel(b.email)));
}

function setStageRerouteSearchStatus(message = '', type = 'info') {
    const status = document.getElementById('stageRerouteSearchStatus');
    if (!status) return;
    if (!String(message || '').trim()) {
        status.style.display = 'none';
        status.textContent = '';
        return;
    }
    const styles = {
        info: ['#bfdbfe', '#eff6ff', '#1d4ed8'],
        warning: ['#fcd34d', '#fffbeb', '#92400e'],
        error: ['#fecaca', '#fef2f2', '#991b1b']
    };
    const [border, background, color] = styles[type] || styles.info;
    status.style.display = 'block';
    status.style.borderColor = border;
    status.style.background = background;
    status.style.color = color;
    status.textContent = message;
}

function openStageRerouteSearchModal() {
    const modal = document.getElementById('stageRerouteSearchModal');
    if (!modal) return;
    setStageRerouteSearchStatus('');
    renderStageRerouteSearchMatches([]);
    const input = document.getElementById('stageReroutePenInput');
    if (input) input.value = '';
    modal.classList.add('active');
    setTimeout(() => input?.focus(), 50);
}

function closeStageRerouteSearchModal() {
    document.getElementById('stageRerouteSearchModal')?.classList.remove('active');
    renderStageRerouteSearchMatches([]);
}

function openStageRerouteModal() {
    document.getElementById('stageRerouteModal')?.classList.add('active');
}

function closeStageRerouteModal() {
    document.getElementById('stageRerouteModal')?.classList.remove('active');
}

function renderStageRerouteSearchMatches(matches = []) {
    currentStageRerouteSearchMatches = Array.isArray(matches) ? matches : [];
    const host = document.getElementById('stageRerouteSearchResults');
    if (!host) return;
    if (!currentStageRerouteSearchMatches.length) {
        host.innerHTML = '';
        host.style.display = 'none';
        return;
    }
    host.style.display = 'grid';
    host.innerHTML = currentStageRerouteSearchMatches.map((submission, index) => {
        const config = getStageRerouteConfig(submission);
        const customerName = getSubmissionCustomerName(submission) || 'Unknown';
        const penNo = getSubmissionPenNumber(submission) || '-';
        const status = String(submission.status || '-').replaceAll('_', ' ');
        return `
            <button type="button" class="status-change-match-btn" data-stage-reroute-match-index="${index}">
                <strong>${escapeHtml(customerName)}</strong>
                <span>PEN: ${escapeHtml(penNo)} | Status: ${escapeHtml(status)} | Stage: ${escapeHtml(config.label || '-')}</span>
            </button>
        `;
    }).join('');
    host.querySelectorAll('[data-stage-reroute-match-index]').forEach((button) => {
        button.addEventListener('click', () => {
            const index = Number(button.getAttribute('data-stage-reroute-match-index'));
            const submission = currentStageRerouteSearchMatches[index];
            if (!submission) return;
            renderStageRerouteModal(submission);
            closeStageRerouteSearchModal();
            openStageRerouteModal();
        });
    });
}

function renderStageRerouteModal(submission = {}) {
    currentStageRerouteSubmissionId = submission.id || '';
    currentStageRerouteSubmission = { ...submission };
    const config = getStageRerouteConfig(submission);
    const summary = document.getElementById('stageRerouteSummary');
    const notice = document.getElementById('stageRerouteNotice');
    const select = document.getElementById('stageRerouteTargetUserSelect');
    const reason = document.getElementById('stageRerouteReasonInput');
    const saveBtn = document.getElementById('confirmStageRerouteBtn');
    const currentEmail = normalizeEmail(config.currentEmail || '');
    if (reason) reason.value = '';
    if (summary) {
        const items = [
            ['Customer', getSubmissionCustomerName(submission) || 'Unknown'],
            ['PEN Number', getSubmissionPenNumber(submission) || '-'],
            ['Current Status', String(submission.status || '-').replaceAll('_', ' ')],
            ['Detected Stage', config.label || '-'],
            ['Current Officer', currentEmail ? getTransferUserOptionLabel(currentEmail) : 'Unassigned'],
            ['Field To Update', config.field || '-']
        ];
        summary.innerHTML = items.map(([label, value]) => `
            <div class="mark-paid-summary-item">
                <span>${escapeHtml(label)}</span>
                <strong>${escapeHtml(value)}</strong>
            </div>
        `).join('');
    }

    if (!config.reroutable) {
        if (select) {
            select.innerHTML = '<option value="">Not available</option>';
            select.disabled = true;
        }
        if (notice) {
            notice.style.display = 'block';
            notice.style.borderColor = '#fcd34d';
            notice.style.background = '#fffbeb';
            notice.style.color = '#92400e';
            notice.textContent = config.reason || 'This application cannot be rerouted at its current stage.';
        }
        if (saveBtn) saveBtn.disabled = true;
        return;
    }

    const users = getStageRerouteUsers(config);
    if (select) {
        select.disabled = !users.length;
        select.innerHTML = optionsForUsers(users, currentEmail);
    }
    if (notice) {
        notice.style.display = 'block';
        notice.style.borderColor = '#bfdbfe';
        notice.style.background = '#eff6ff';
        notice.style.color = '#1d4ed8';
        notice.textContent = `Only ${config.label} ownership will change. Status and other stage officers will remain the same.`;
    }
    if (saveBtn) saveBtn.disabled = !users.length;
}

async function searchStageReroutePenNumber() {
    const input = document.getElementById('stageReroutePenInput');
    const button = document.getElementById('searchStageReroutePenBtn');
    const searchValue = String(input?.value || '').trim();
    if (!searchValue) {
        setStageRerouteSearchStatus('Enter a customer PEN number or name.', 'warning');
        return;
    }
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Searching...';
        }
        renderStageRerouteSearchMatches([]);
        setStageRerouteSearchStatus('Searching applications...', 'info');
        const matches = await findSubmissionsByApplicationLookup(searchValue);
        const submission = getFirstLookupMatch(matches);
        if (!submission) {
            setStageRerouteSearchStatus('No application found for that PEN number or customer name.', 'error');
            return;
        }
        if (matches.length > 1) {
            setStageRerouteSearchStatus(`${matches.length} matching applications found. Select the exact customer below.`, 'warning');
            renderStageRerouteSearchMatches(matches);
            return;
        }
        renderStageRerouteModal(submission);
        closeStageRerouteSearchModal();
        openStageRerouteModal();
    } catch (error) {
        console.error('Stage reroute search failed:', error);
        setStageRerouteSearchStatus('Failed to search for this application.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

function isFinalSubmissionStatus(submission = {}) {
    const status = String(submission.status || '').trim().toLowerCase();
    return status === 'sent_to_pfa'
        || status === 'rsa_submitted'
        || submission.finalSubmitted === true
        || submission.rsaSubmitted === true;
}

function renderStatusChangeModal(submission = {}) {
    currentStatusChangeSubmissionId = submission.id || '';
    currentStatusChangeSubmission = { ...submission };
    const currentStatus = String(submission.status || '').trim().toLowerCase();
    const summary = document.getElementById('statusChangeSummary');
    if (summary) {
        const items = [
            ['Customer', submission.customerName || submission.customerDetails?.name || submission.customerDetails?.customerName || 'Unknown'],
            ['PEN Number', getSubmissionPenNumber(submission) || '-'],
            ['Current Status', currentStatus ? currentStatus.replaceAll('_', ' ') : '-'],
            ['Audit Status', isAuditCommissionPending(submission) ? 'Commission payable' : (submission.auditCommissionStatus ? String(submission.auditCommissionStatus).replaceAll('_', ' ') : '-')],
            ['Assigned RSA', getUserDisplayNameByEmail(submission.assignedToRSA || '') || submission.assignedToRSA || '-'],
            ['Sent to PFA At', formatDate(submission.finalSubmittedAt || submission.rsaSubmittedAt)],
            ['Payment User', getUserDisplayNameByEmail(submission.assignedToPayment || '') || submission.assignedToPayment || '-']
        ];
        summary.innerHTML = items.map(([label, value]) => `
            <div class="mark-paid-summary-item">
                <span>${escapeHtml(label)}</span>
                <strong>${escapeHtml(value)}</strong>
            </div>
        `).join('');
    }

    const select = document.getElementById('statusChangeTargetStatus');
    if (select) select.innerHTML = getStatusChangeOptions(currentStatus, submission);
    updateStatusChangeNotice();
}

function renderStatusChangeSearchMatches(matches = []) {
    currentStatusChangeSearchMatches = Array.isArray(matches) ? matches : [];
    const host = document.getElementById('statusChangeSearchResults');
    if (!host) return;
    if (!currentStatusChangeSearchMatches.length) {
        host.innerHTML = '';
        host.style.display = 'none';
        return;
    }
    host.style.display = 'grid';
    host.innerHTML = currentStatusChangeSearchMatches.map((submission, index) => {
        const customerName = getSubmissionCustomerName(submission) || 'Unknown';
        const penNo = getSubmissionPenNumber(submission) || '-';
        const status = String(submission.status || '-').replaceAll('_', ' ');
        const submittedAt = formatDate(getSubmissionOriginalUploadAt(submission));
        return `
            <button type="button" class="status-change-match-btn" data-status-change-match-index="${index}">
                <strong>${escapeHtml(customerName)}</strong>
                <span>PEN: ${escapeHtml(penNo)} | Status: ${escapeHtml(status)} | Date: ${escapeHtml(submittedAt)}</span>
            </button>
        `;
    }).join('');
    host.querySelectorAll('[data-status-change-match-index]').forEach((button) => {
        button.addEventListener('click', () => {
            const index = Number(button.getAttribute('data-status-change-match-index'));
            const submission = currentStatusChangeSearchMatches[index];
            if (!submission) return;
            renderStatusChangeModal(submission);
            closeStatusChangeSearchModal();
            openStatusChangeModal();
        });
    });
}

function updateStatusChangeNotice() {
    const notice = document.getElementById('statusChangeNotice');
    if (!notice) return;
    const targetStatus = String(document.getElementById('statusChangeTargetStatus')?.value || '').trim().toLowerCase();
    const statusForLifecycle = targetStatus === 'audit_pending' ? 'sent_to_pfa' : targetStatus;
    const willReopenFinal = isFinalSubmissionStatus(currentStatusChangeSubmission || {}) && ['approved', 'processing_to_pfa'].includes(statusForLifecycle);
    if (willReopenFinal) {
        notice.style.display = 'block';
        notice.textContent = 'This will reopen the application to RSA and clear the previous Sent to PFA timestamps so a new final submission can record fresh timestamps.';
    } else if (targetStatus === 'audit_pending') {
        notice.style.display = 'block';
        notice.textContent = 'This will move the application to Audit as commission payable and make it visible in the Audit dashboard queue.';
    } else if (targetStatus === 'paid') {
        notice.style.display = 'block';
        notice.textContent = 'This will mark the application as paid and save the commission amount for Audit reports.';
    } else if (targetStatus === 'cleared') {
        notice.style.display = 'block';
        notice.textContent = 'This will mark the application as cleared and include the cleared amount in Audit totals.';
    } else {
        notice.style.display = 'none';
        notice.textContent = '';
    }
}

async function searchStatusChangePenNumber() {
    const input = document.getElementById('statusChangePenInput');
    const button = document.getElementById('searchStatusChangePenBtn');
    const searchValue = String(input?.value || '').trim();
    if (!searchValue) {
        setStatusChangeSearchStatus('Enter a customer PEN number or name.', 'warning');
        return;
    }
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Searching...';
        }
        renderStatusChangeSearchMatches([]);
        setStatusChangeSearchStatus('Searching applications...', 'info');
        const matches = await findSubmissionsByApplicationLookup(searchValue);
        const submission = getFirstLookupMatch(matches);
        if (!submission) {
            setStatusChangeSearchStatus('No application found for that PEN number or customer name.', 'error');
            return;
        }
        if (matches.length > 1) {
            setStatusChangeSearchStatus(`${matches.length} matching applications found. Select the exact customer below.`, 'warning');
            renderStatusChangeSearchMatches(matches);
            return;
        }
        renderStatusChangeModal(submission);
        closeStatusChangeSearchModal();
        openStatusChangeModal();
    } catch (error) {
        console.error('Status change search failed:', error);
        setStatusChangeSearchStatus('Failed to search for this PEN number or customer name.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
}

async function saveApplicationStatusChange() {
    if (statusChangeSaveInProgress) {
        showNotification('Status update is already saving. Please wait.', 'info');
        return;
    }
    const submissionId = currentStatusChangeSubmissionId;
    const submission = allSubmissions.find((sub) => sub.id === submissionId) || currentStatusChangeSubmission || {};
    if (!submissionId) return showNotification('No application is open for status change.', 'warning');

    const selectedStatus = String(document.getElementById('statusChangeTargetStatus')?.value || '').trim().toLowerCase();
    if (!selectedStatus) return showNotification('Select the new application status.', 'warning');

    const previousStatus = String(submission.status || '').trim().toLowerCase();
    const targetStatus = selectedStatus === 'audit_pending' ? 'sent_to_pfa' : selectedStatus;
    const movingToAuditQueue = selectedStatus === 'audit_pending';
    const reopeningFinalSubmission = isFinalSubmissionStatus(submission) && ['approved', 'processing_to_pfa'].includes(targetStatus);
    const updates = {
        status: targetStatus,
        statusUpdatedAt: serverTimestamp(),
        superAdminStatusChangedAt: serverTimestamp(),
        superAdminStatusChangedBy: currentUser?.email || '',
        updatedAt: serverTimestamp(),
        updatedBy: currentUser?.email || ''
    };

    if (reopeningFinalSubmission) {
        updates.finalSubmitted = false;
        updates.rsaSubmitted = false;
        updates.finalSubmittedAt = deleteField();
        updates.finalSubmittedBy = deleteField();
        updates.rsaSubmittedAt = deleteField();
        updates.rsaSubmittedBy = deleteField();
        updates.paymentAssignedAt = deleteField();
        updates.paymentAssignmentMethod = deleteField();
        updates.assignedToPayment = deleteField();
        updates.paymentMadeByUploader = false;
        updates.paymentMadeAt = deleteField();
        updates.paymentMadeBy = deleteField();
        updates.auditCommissionStatus = deleteField();
        updates.auditCommissionRejectionReason = deleteField();
        updates.auditCommissionSubmittedAt = deleteField();
        updates.auditCommissionSubmittedBy = deleteField();
    }

    if (targetStatus === 'sent_to_pfa' && !isFinalSubmissionStatus(submission)) {
        updates.finalSubmitted = true;
        updates.rsaSubmitted = true;
        updates.finalSubmittedAt = serverTimestamp();
        updates.finalSubmittedBy = currentUser?.email || '';
        updates.rsaSubmittedAt = serverTimestamp();
        updates.rsaSubmittedBy = currentUser?.email || '';
    }

    if (movingToAuditQueue) {
        updates.finalSubmitted = true;
        updates.rsaSubmitted = true;
        if (!submission.finalSubmittedAt) updates.finalSubmittedAt = serverTimestamp();
        if (!submission.finalSubmittedBy) updates.finalSubmittedBy = currentUser?.email || '';
        if (!submission.rsaSubmittedAt) updates.rsaSubmittedAt = serverTimestamp();
        if (!submission.rsaSubmittedBy) updates.rsaSubmittedBy = currentUser?.email || '';
        updates.paymentMadeByUploader = true;
        updates.paymentMadeAt = serverTimestamp();
        updates.paymentMadeBy = currentUser?.email || submission.paymentMadeBy || submission.uploadedBy || '';
        updates.auditCommissionStatus = 'pending';
        updates.auditCommissionRejectionReason = '';
        updates.auditCommissionSubmittedAt = serverTimestamp();
        updates.auditCommissionSubmittedBy = currentUser?.email || '';
    }

    if (targetStatus === 'paid' || targetStatus === 'cleared') {
        const commission = getSubmissionCommissionAmountForDisplay(submission);
        const rsaBalance = getSubmissionRsaBalance(submission);
        const twentyFive = getSubmissionTwentyFivePercent(submission);
        updates.commissionPaid = true;
        updates.commissionPaidAt = serverTimestamp();
        updates.commissionPaidBy = currentUser?.email || '';
        updates.auditCommissionStatus = 'accepted';
        updates.auditCommissionAcceptedAt = serverTimestamp();
        updates.auditCommissionAcceptedBy = currentUser?.email || '';
        updates.auditCommissionAmount = commission;
        updates.auditRsaBalance = rsaBalance;
        updates.auditRsaTwentyFivePercent = twentyFive;
        if (targetStatus === 'paid') {
            updates.paidAt = serverTimestamp();
            updates.paidBy = currentUser?.email || '';
        } else {
            updates.paidAt = submission.paidAt || serverTimestamp();
            updates.paidBy = submission.paidBy || currentUser?.email || '';
            updates.clearedAt = serverTimestamp();
            updates.clearedBy = currentUser?.email || '';
            updates.auditClearedAt = serverTimestamp();
            updates.auditClearedBy = currentUser?.email || '';
        }
    }

    const button = document.getElementById('confirmStatusChangeBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        statusChangeSaveInProgress = true;
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }
        await updateDoc(doc(db, 'submissions', submissionId), updates);
        await addDoc(collection(db, 'audit'), {
            action: reopeningFinalSubmission ? 'super_admin_reopened_final_submission' : 'super_admin_application_status_changed',
            submissionId,
            customerName: submission.customerName || submission.customerDetails?.name || submission.customerDetails?.customerName || '',
            penNo: getSubmissionPenNumber(submission),
            previousStatus,
            newStatus: targetStatus,
            selectedStatus,
            clearedFinalSubmissionTimestamps: reopeningFinalSubmission,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        const statusMessage = movingToAuditQueue
            ? 'Application moved to Audit queue successfully.'
            : reopeningFinalSubmission
                ? 'Application reopened to RSA successfully.'
                : 'Application status updated successfully.';
        showNotification(statusMessage, 'success');
        closeStatusChangeModal();
        setTimeout(openStatusChangeSearchModal, 80);
    } catch (error) {
        console.error('Super admin status change failed:', error);
        showNotification('Failed to update application status', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
        statusChangeSaveInProgress = false;
    }
}

async function saveStageReroute() {
    if (stageRerouteSaveInProgress) {
        showNotification('Stage reroute is already saving. Please wait.', 'info');
        return;
    }
    const submissionId = currentStageRerouteSubmissionId;
    const submission = allSubmissions.find((sub) => sub.id === submissionId) || currentStageRerouteSubmission || {};
    if (!submissionId) return showNotification('No application is open for stage reroute.', 'warning');

    const config = getStageRerouteConfig(submission);
    if (!config.reroutable || !config.field) {
        return showNotification(config.reason || 'This application cannot be rerouted at its current stage.', 'warning');
    }

    const targetEmail = normalizeEmail(document.getElementById('stageRerouteTargetUserSelect')?.value || '');
    const reason = String(document.getElementById('stageRerouteReasonInput')?.value || '').trim();
    const currentEmail = normalizeEmail(submission?.[config.field] || config.currentEmail || '');
    if (!targetEmail) return showNotification('Select the new stage officer.', 'warning');
    if (targetEmail === currentEmail) return showNotification('Select a different officer for this stage.', 'warning');

    const allowedUsers = getStageRerouteUsers(config);
    if (!allowedUsers.some((user) => normalizeEmail(user.email) === targetEmail)) {
        return showNotification(`Selected user is not eligible for ${config.label}.`, 'warning');
    }

    const button = document.getElementById('confirmStageRerouteBtn');
    const originalHtml = button?.innerHTML || '';
    const performedBy = currentUser?.email || '';
    const updates = {
        [config.field]: targetEmail,
        [config.previousField || `previous_${config.field}`]: currentEmail,
        stageReroutedAt: serverTimestamp(),
        stageReroutedBy: performedBy,
        stageRerouteReason: reason,
        stageRerouteStage: config.key,
        stageRerouteField: config.field,
        stageRerouteFrom: currentEmail,
        stageRerouteTo: targetEmail,
        reassignedAt: serverTimestamp(),
        reassignedBy: performedBy,
        reassignmentReason: reason,
        updatedAt: serverTimestamp(),
        updatedBy: performedBy
    };
    if (config.timestampField) updates[config.timestampField] = serverTimestamp();
    if (config.assignmentMethodField) updates[config.assignmentMethodField] = config.assignmentMethod || 'super_admin_stage_reroute';
    if (config.key === 'rsa') updates.rsaReady = true;

    const customerName = getSubmissionCustomerName(submission) || 'this application';
    const confirmed = await openStageRerouteConfirmModal({
        applicationLabel: customerName,
        stageLabel: config.label,
        fromEmail: currentEmail,
        toEmail: targetEmail,
        reason
    });
    if (!confirmed) return;

    try {
        stageRerouteSaveInProgress = true;
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Rerouting...';
        }
        await updateDoc(doc(db, 'submissions', submissionId), updates);
        await syncBackdateChatAssignmentMeta(submissionId, submission, { [config.field]: targetEmail });
        if (config.key === 'rsa') {
            await writeRsaTransferHistory(submission, targetEmail, 'super_admin_stage_reroute');
        }
        await addDoc(collection(db, 'audit'), {
            action: 'super_admin_stage_rerouted',
            submissionId,
            customerName,
            penNo: getSubmissionPenNumber(submission),
            status: String(submission.status || '').trim().toLowerCase(),
            stage: config.key,
            stageLabel: config.label,
            field: config.field,
            fromUser: currentEmail,
            toUser: targetEmail,
            reason,
            performedBy,
            timestamp: serverTimestamp()
        });
        showNotification(`${config.label} rerouted successfully.`, 'success');
        closeStageRerouteModal();
        setTimeout(openStageRerouteSearchModal, 80);
    } catch (error) {
        console.error('Stage reroute failed:', error);
        showNotification('Failed to reroute this application stage.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
        stageRerouteSaveInProgress = false;
    }
}

function getBackdatedSubmissionsForReport() {
    const search = String(document.getElementById('backdateReportSearch')?.value || '').trim().toLowerCase();
    const startDate = String(document.getElementById('backdateReportStartDate')?.value || '').trim();
    const endDate = String(document.getElementById('backdateReportEndDate')?.value || '').trim();

    return allSubmissions
        .filter((sub) => sub?.backdatedAt || sub?.backdateReason || sub?.backdatedBy)
        .filter((sub) => {
            const backdatedDateKey = getDateKey(sub.backdatedAt);
            if (startDate && (!backdatedDateKey || backdatedDateKey < startDate)) return false;
            if (endDate && (!backdatedDateKey || backdatedDateKey > endDate)) return false;
            if (!search) return true;
            const searchable = [
                getSubmissionCustomerName(sub),
                getSubmissionPenNumber(sub),
                sub.status || '',
                sub.backdateReason || '',
                sub.backdatedBy || '',
                sub.uploadedBy || '',
                sub.assignedTo || '',
                sub.assignedToRSA || '',
                sub.assignedToPayment || '',
                getUserDisplayNameByEmail(sub.backdatedBy || ''),
                getUserDisplayNameByEmail(sub.assignedTo || ''),
                getUserDisplayNameByEmail(sub.assignedToRSA || ''),
                getUserDisplayNameByEmail(sub.assignedToPayment || '')
            ].join(' ').toLowerCase();
            return searchable.includes(search);
        })
        .sort((a, b) => getTimestampMillis(b.backdatedAt || b.updatedAt) - getTimestampMillis(a.backdatedAt || a.updatedAt));
}

function buildBackdateReportRow(sub = {}) {
    const commissionRate = Number(sub.commissionRate || 0);
    const restoreSnapshot = getBackdateRestoreSnapshot(sub);
    const isRestored = sub.backdateRestoreStatus === 'restored';
    return {
        submissionId: sub.id || '',
        backdatedAt: formatDate(sub.backdatedAt),
        customerName: getSubmissionCustomerName(sub) || 'Unknown',
        uploader: getUserDisplayNameByEmail(sub.uploadedBy || ''),
        penNo: getSubmissionPenNumber(sub) || '-',
        status: String(sub.status || '-').replaceAll('_', ' '),
        uploadedAt: formatDate(getSubmissionOriginalUploadAt(sub)),
        backdatedBy: getUserDisplayNameByEmail(sub.backdatedBy || ''),
        reason: String(sub.backdateReason || '').trim() || '-',
        reviewer: getUserDisplayNameByEmail(sub.assignedTo || ''),
        rsa: getUserDisplayNameByEmail(sub.assignedToRSA || ''),
        payment: getUserDisplayNameByEmail(sub.assignedToPayment || ''),
        commissionRate: commissionRate ? formatCommissionRateLabel(commissionRate) : String(sub.commissionRateLabel || '-'),
        canRestore: !isRestored,
        restoreStatus: isRestored
            ? `Restored ${formatDate(sub.backdateRestoredAt)}`
            : (restoreSnapshot ? 'Available' : 'History lookup')
    };
}

function renderBackdateReport() {
    const body = document.getElementById('backdateReportTableBody');
    const summary = document.getElementById('backdateReportSummary');
    if (!body) return;

    const rows = getBackdatedSubmissionsForReport().map(buildBackdateReportRow);
    if (summary) {
        summary.textContent = `${rows.length} backdated application${rows.length === 1 ? '' : 's'} found`;
    }
    if (!rows.length) {
        body.innerHTML = '<tr><td colspan="14" class="no-data">No backdated applications found</td></tr>';
        return;
    }

    body.innerHTML = rows.map((row) => `
        <tr>
            <td>
                ${row.canRestore
                    ? `<button type="button" class="action-btn backdate-restore-btn" data-restore-backdate="${escapeHtml(row.submissionId)}" onclick="window.restoreBackdatedApplication('${escapeHtml(row.submissionId)}')"><i class="fas fa-clock-rotate-left"></i> Restore Original</button>`
                    : `<span class="backdate-restore-state ${row.restoreStatus.startsWith('Restored') ? 'restored' : 'unavailable'}">${escapeHtml(row.restoreStatus)}</span>`}
            </td>
            <td>${escapeHtml(row.backdatedAt)}</td>
            <td><strong>${escapeHtml(row.customerName)}</strong></td>
            <td>${escapeHtml(row.uploader)}</td>
            <td>${escapeHtml(row.penNo)}</td>
            <td>${escapeHtml(row.status)}</td>
            <td>${escapeHtml(row.uploadedAt)}</td>
            <td>${escapeHtml(row.backdatedBy)}</td>
            <td>${escapeHtml(row.reason)}</td>
            <td>${escapeHtml(row.reviewer)}</td>
            <td>${escapeHtml(row.rsa)}</td>
            <td>${escapeHtml(row.payment)}</td>
            <td>${escapeHtml(row.commissionRate)}</td>
            <td>${getSuperAdminApplicationDetailsButtonHtml(row.submissionId)}</td>
        </tr>
    `).join('');
}

async function downloadBackdateReportWorkbook() {
    const submissions = getBackdatedSubmissionsForReport();
    if (!submissions.length) {
        showNotification('No backdated applications to generate.', 'warning');
        return;
    }
    if (!window.ExcelJS) {
        showNotification('Excel export library is not available right now.', 'error');
        return;
    }

    const workbook = new window.ExcelJS.Workbook();
    workbook.creator = 'CMBank RSA Super Admin';
    workbook.created = new Date();
    const worksheet = workbook.addWorksheet('Backdate Report');
    worksheet.columns = [
        { header: 'Backdated At', key: 'backdatedAt', width: 24 },
        { header: 'Customer Name', key: 'customerName', width: 28 },
        { header: 'Uploader', key: 'uploader', width: 28 },
        { header: 'PEN', key: 'penNo', width: 22 },
        { header: 'Status', key: 'status', width: 18 },
        { header: 'Uploaded At', key: 'uploadedAt', width: 24 },
        { header: 'Backdated By', key: 'backdatedBy', width: 28 },
        { header: 'Reason', key: 'reason', width: 40 },
        { header: 'Reviewer', key: 'reviewer', width: 28 },
        { header: 'RSA', key: 'rsa', width: 28 },
        { header: 'Payment', key: 'payment', width: 28 },
        { header: 'Commission Rate', key: 'commissionRate', width: 18 },
        { header: 'Restore Status', key: 'restoreStatus', width: 24 }
    ];
    worksheet.getRow(1).font = { bold: true, color: { argb: 'FFFFFFFF' } };
    worksheet.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF003366' } };
    worksheet.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };
    submissions.map(buildBackdateReportRow).forEach((row) => worksheet.addRow(row));
    worksheet.eachRow((row) => {
        row.eachCell((cell) => {
            cell.border = {
                top: { style: 'thin', color: { argb: 'FFE2E8F0' } },
                left: { style: 'thin', color: { argb: 'FFE2E8F0' } },
                bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } },
                right: { style: 'thin', color: { argb: 'FFE2E8F0' } }
            };
            cell.alignment = { vertical: 'top', wrapText: true };
        });
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    const startDate = String(document.getElementById('backdateReportStartDate')?.value || '').trim();
    const endDate = String(document.getElementById('backdateReportEndDate')?.value || '').trim();
    const suffix = startDate || endDate ? `${startDate || 'start'}_to_${endDate || 'end'}` : getLagosDateKey(new Date());
    link.href = url;
    link.download = `cmbank_backdate_report_${suffix}.xlsx`;
    link.click();
    URL.revokeObjectURL(url);
    showNotification('Backdate report Excel generated.', 'success');
}

function renderRoutingRules() {
    renderRoutingRulesSubTabState();
    if (currentRoutingSubTab === 'skip-reviewer') return renderSkipReviewerRoutingRules();

    const body = document.getElementById('routingRulesTableBody');
    if (!body) return;

    const uploaderUsers = getRoutingUploaderUsers();
    const reviewerUsers = getActiveUsersByRoles(['reviewer']);
    const rsaUsers = getUsersByRole('rsa');
    const paymentUsers = getUsersByRole('payment');
    const searchTerm = getRoutingRulesSearchTerm();

    if (!uploaderUsers.length) {
        body.innerHTML = '<tr><td colspan="7" class="no-data">No upload-capable users found</td></tr>';
        return;
    }

    const filteredUsers = uploaderUsers.filter((uploader) => {
        const uploaderEmail = normalizeEmail(uploader.email);
        const uploaderRole = String(uploader.role || 'uploader').toLowerCase();
        const rule = findRoutingRuleForUploader(uploaderEmail) || {};
        const searchableText = [
            uploader.fullName || '',
            uploader.displayName || '',
            uploaderEmail,
            uploaderRole,
            getUserSearchText(rule.reviewerEmail),
            getUserSearchText(rule.rsaEmail),
            getUserSearchText(rule.paymentEmail),
            formatDate(rule.updatedAt || rule.createdAt)
        ].join(' ').toLowerCase();
        return !searchTerm || searchableText.includes(searchTerm);
    });

    if (!filteredUsers.length) {
        body.innerHTML = '<tr><td colspan="7" class="no-data">No matching routing rules found</td></tr>';
        return;
    }

    body.innerHTML = filteredUsers.map((uploader) => {
        const uploaderEmail = normalizeEmail(uploader.email);
        const uploaderRole = String(uploader.role || 'uploader').toLowerCase();
        const rule = findRoutingRuleForUploader(uploaderEmail) || {};
        const selectedReviewer = normalizeEmail(rule.reviewerEmail);
        const selectedRsa = getRoutingRsaEmails(rule);
        const selectedPayment = normalizeEmail(rule.paymentEmail);
        const updatedAt = formatDate(rule.updatedAt || rule.createdAt);
        const searchableText = [
            uploader.fullName || '',
            uploader.displayName || '',
            uploaderEmail,
            uploaderRole,
            getUserSearchText(selectedReviewer),
            getUserSearchText(selectedRsa),
            getUserSearchText(selectedPayment),
            updatedAt
        ].join(' ');

        return `
            <tr data-search="${escapeHtml(searchableText)}">
                <td>
                    <strong>${escapeHtml(uploader.fullName || uploaderEmail || 'Unknown')}</strong>
                    <div style="font-size:12px;color:#64748b;margin-top:4px;">Primary role: ${escapeHtml(uploaderRole)}</div>
                </td>
                <td>${escapeHtml(uploaderEmail || '-')}</td>
                <td>
                    <select id="route-reviewer-${uploader.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">
                        ${optionsForUsers(reviewerUsers, selectedReviewer)}
                    </select>
                </td>
                <td>
                    ${renderRoutingRsaPicker(uploader.id, 'normal', rsaUsers, selectedRsa)}
                </td>
                <td>
                    <select id="route-payment-${uploader.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">
                        ${optionsForUsers(paymentUsers, selectedPayment)}
                    </select>
                </td>
                <td>${escapeHtml(updatedAt)}</td>
                <td>
                    <button id="route-save-${uploader.id}" class="action-btn" style="background:#003366;color:#fff;border:none;" onclick="window.saveUploaderRoutingRule('${uploader.id}')">
                        <i class="fas fa-save"></i> Save
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

function renderSkipReviewerRoutingRules() {
    const body = document.getElementById('routingRulesSkipReviewerTableBody');
    if (!body) return;

    const uploaderUsers = getRoutingUploaderUsers();
    const rsaUsers = getUsersByRole('rsa');
    const paymentUsers = getUsersByRole('payment');
    const searchTerm = getRoutingRulesSearchTerm();

    if (!uploaderUsers.length) {
        body.innerHTML = '<tr><td colspan="6" class="no-data">No upload-capable users found</td></tr>';
        return;
    }

    const filteredUsers = uploaderUsers.filter((uploader) => {
        const uploaderEmail = normalizeEmail(uploader.email);
        const rule = findRoutingRuleForUploader(uploaderEmail) || {};
        const searchableText = [
            uploader.fullName || '',
            uploader.displayName || '',
            uploaderEmail,
            getUserSearchText(rule.rsaEmail),
            getUserSearchText(rule.paymentEmail),
            getRoutingRuleMode(rule),
            formatDate(rule.updatedAt || rule.createdAt)
        ].join(' ').toLowerCase();
        return !searchTerm || searchableText.includes(searchTerm);
    });

    if (!filteredUsers.length) {
        body.innerHTML = '<tr><td colspan="6" class="no-data">No matching skip-reviewer routes found</td></tr>';
        return;
    }

    body.innerHTML = filteredUsers.map((uploader) => {
        const uploaderEmail = normalizeEmail(uploader.email);
        const rule = findRoutingRuleForUploader(uploaderEmail) || {};
        const selectedRsa = getRoutingRsaEmails(rule);
        const selectedPayment = normalizeEmail(rule.paymentEmail);
        const updatedAt = formatDate(rule.updatedAt || rule.createdAt);
        const searchableText = [
            uploader.fullName || '',
            uploader.displayName || '',
            uploaderEmail,
            getUserSearchText(selectedRsa),
            getUserSearchText(selectedPayment),
            getRoutingRuleMode(rule),
            updatedAt
        ].join(' ');

        return `
            <tr data-search="${escapeHtml(searchableText)}">
                <td>
                    <strong>${escapeHtml(uploader.fullName || uploaderEmail || 'Unknown')}</strong>
                    <div style="font-size:12px;color:#64748b;margin-top:4px;">Mode: ${getRoutingRuleMode(rule) === 'skip_reviewer' ? 'Skip Reviewer' : 'Normal'}</div>
                </td>
                <td>${escapeHtml(uploaderEmail || '-')}</td>
                <td>
                    ${renderRoutingRsaPicker(uploader.id, 'skip', rsaUsers, selectedRsa)}
                </td>
                <td>
                    <select id="route-skip-payment-${uploader.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">
                        ${optionsForUsers(paymentUsers, selectedPayment)}
                    </select>
                </td>
                <td>${escapeHtml(updatedAt)}</td>
                <td>
                    <button id="route-skip-save-${uploader.id}" class="action-btn" style="background:#003366;color:#fff;border:none;" onclick="window.saveSkipReviewerRoutingRule('${uploader.id}')">
                        <i class="fas fa-save"></i> Save
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

function renderRoutingRulesSubTabState() {
    const normalSection = document.getElementById('routingNormalSection');
    const skipSection = document.getElementById('routingSkipReviewerSection');
    const normalBtn = document.getElementById('routingNormalTabBtn');
    const skipBtn = document.getElementById('routingSkipReviewerTabBtn');
    const isSkip = currentRoutingSubTab === 'skip-reviewer';

    if (normalSection) normalSection.style.display = isSkip ? 'none' : '';
    if (skipSection) skipSection.style.display = isSkip ? '' : 'none';

    if (normalBtn) {
        normalBtn.style.background = isSkip ? '' : '#003366';
        normalBtn.style.color = isSkip ? '' : '#fff';
        normalBtn.style.border = isSkip ? '' : 'none';
    }
    if (skipBtn) {
        skipBtn.style.background = isSkip ? '#003366' : '';
        skipBtn.style.color = isSkip ? '#fff' : '';
        skipBtn.style.border = isSkip ? 'none' : '';
    }
}

async function renderAudit() {
    const body = document.getElementById('superAuditTableBody');
    if (!body) return;
    const systemSettings = await getSystemSettings(db, { force: true });
    const retentionDays = Number(systemSettings.auditControls?.retentionDays || 30);
    const cutoffMs = Date.now() - (Math.max(1, retentionDays) * 24 * 60 * 60 * 1000);
    const visibleAudits = allAudits.filter((entry) => {
        const raw = entry.timestamp || entry.createdAt || null;
        try {
            const ms = typeof raw?.toMillis === 'function' ? raw.toMillis() : (raw?.toDate ? raw.toDate().getTime() : new Date(raw).getTime());
            return Number.isFinite(ms) ? ms >= cutoffMs : true;
        } catch (_) {
            return true;
        }
    });
    if (!visibleAudits.length) {
        body.innerHTML = '<tr><td colspan="4" class="no-data">No audit records</td></tr>';
        return;
    }
    body.innerHTML = visibleAudits.slice(0, 200).map((a) => `
        <tr>
            <td>${formatDate(a.timestamp || a.createdAt)}</td>
            <td>${escapeHtml(a.action || '-')}</td>
            <td>${escapeHtml(a.customerName || a.submissionId || a.details || '-')}</td>
            <td>${escapeHtml(a.performedBy || a.userEmail || '-')}</td>
        </tr>
    `).join('');
}

function renderSecurity() {
    const privileged = allUsers.filter((u) => ['super_admin', 'admin', 'reports_monitoring', 'reviewer', 'rsa', 'payment'].includes(String(u.role || '').toLowerCase()));
    const activePrivileged = privileged.filter((u) => String(u.status || 'active').toLowerCase() === 'active').length;
    const deactivated = allUsers.filter((u) => String(u.status || '').toLowerCase() === 'deactivated').length;
    const c1 = document.getElementById('securityPrivilegedCount');
    const c2 = document.getElementById('securityDeactivatedCount');
    if (c1) c1.textContent = String(activePrivileged);
    if (c2) c2.textContent = String(deactivated);

    const body = document.getElementById('securityUsersBody');
    if (!body) return;
    body.innerHTML = privileged.map((u) => `
        <tr>
            <td>${escapeHtml(u.fullName || '-')}</td>
            <td>${escapeHtml(u.email || '-')}</td>
            <td>${escapeHtml(String(u.role || '-'))}</td>
            <td>${escapeHtml(String(u.status || 'active'))}</td>
        </tr>
    `).join('');
}

async function renderRoundRobin() {
    const body = document.getElementById('rrCountersBody');
    if (!body) return;
    const queues = [
        { label: 'Reviewer', docId: 'roundRobin' },
        { label: 'RSA', docId: 'roundRobinRSA' },
        { label: 'Payment', docId: 'roundRobinPayment' }
    ];
    const rows = [];
    for (const q of queues) {
        const snap = await getDoc(doc(db, 'counters', q.docId));
        const data = snap.exists() ? (snap.data() || {}) : {};
        rows.push(`
            <tr>
                <td>${q.label}</td>
                <td>${q.docId}</td>
                <td>${data.lastIndex ?? -1}</td>
                <td>${data.lastDate || 'Never'}</td>
                <td><button class="action-btn" style="background:#ef4444;color:#fff;border:none;" onclick="window.resetRoundRobinCounter('${q.docId}')"><i class="fas fa-redo"></i> Reset</button></td>
            </tr>
        `);
    }
    body.innerHTML = rows.join('');
}

async function loadSettings() {
    if (settingsFormLoaded && settingsFormDirty) {
        renderSettingsSubTabState();
        return;
    }

    const snap = await getDoc(doc(db, 'settings', 'system'));
    const data = snap.exists() ? (snap.data() || {}) : {};
    const defaultCommissionSettings = getDefaultCommissionSettings();
    const defaultSystemSettings = getDefaultSystemSettings();
    const systemSettings = await getSystemSettings(db, { force: true });
    const maintenance = document.getElementById('settingMaintenanceMode');
    const maintenanceMessage = document.getElementById('settingMaintenanceMessage');
    const commissionRate = document.getElementById('settingCommissionRate');
    const commissionEffectiveFrom = document.getElementById('settingCommissionEffectiveFrom');
    const maxImageUploadMb = document.getElementById('settingMaxImageUploadMb');
    const maxPdfUploadMb = document.getElementById('settingMaxPdfUploadMb');
    const simulateStorageCapFullFailure = document.getElementById('settingSimulateStorageCapFullFailure');
    const reviewerRoundRobinEnabled = document.getElementById('settingReviewerRoundRobinEnabled');
    const rsaRoundRobinEnabled = document.getElementById('settingRsaRoundRobinEnabled');
    const paymentRoundRobinEnabled = document.getElementById('settingPaymentRoundRobinEnabled');
    const agentEditSyncEnabled = document.getElementById('settingAgentEditSyncEnabled');
    const notificationsEmailEnabled = document.getElementById('settingNotificationsEmailEnabled');
    const notificationsPushEnabled = document.getElementById('settingNotificationsPushEnabled');
    const scheduledReportEmailEnabled = document.getElementById('settingScheduledReportEmailEnabled');
    const scheduledReportSendTime = document.getElementById('settingScheduledReportSendTime');
    const scheduledReportSubject = document.getElementById('settingScheduledReportSubject');
    const scheduledReportRecipients = document.getElementById('settingScheduledReportRecipients');
    const scheduledReportBody = document.getElementById('settingScheduledReportBody');
    const scheduledReportDownloadDate = document.getElementById('scheduledReportDownloadDate');
    const scheduledOutstandingDownloadDate = document.getElementById('scheduledOutstandingDownloadDate');
    const scheduledOutstandingDownloadRangeStartDate = document.getElementById('scheduledOutstandingDownloadRangeStartDate');
    const scheduledOutstandingDownloadRangeEndDate = document.getElementById('scheduledOutstandingDownloadRangeEndDate');
    const scheduledOutstandingDownloadInceptionEndDate = document.getElementById('scheduledOutstandingDownloadInceptionEndDate');
    const announcementEnabled = document.getElementById('settingAnnouncementEnabled');
    const announcementTone = document.getElementById('settingAnnouncementTone');
    const announcementSpeed = document.getElementById('settingAnnouncementSpeed');
    const announcementTextColor = document.getElementById('settingAnnouncementTextColor');
    const announcementFontSize = document.getElementById('settingAnnouncementFontSize');
    const announcementFontStyle = document.getElementById('settingAnnouncementFontStyle');
    const announcementFontFamily = document.getElementById('settingAnnouncementFontFamily');
    const announcementMessage = document.getElementById('settingAnnouncementMessage');
    const globalReadOnlyMode = document.getElementById('settingGlobalReadOnlyMode');
    const globalReadOnlyMessage = document.getElementById('settingGlobalReadOnlyMessage');
    const fallbackAssignmentMode = document.getElementById('settingFallbackAssignmentMode');
    const rejectionMinLength = document.getElementById('settingRejectionMinLength');
    const reviewerRejectRequired = document.getElementById('settingReviewerRejectRequired');
    const rsaRejectRequired = document.getElementById('settingRsaRejectRequired');
    const agentRegistrationApprovalRequired = document.getElementById('settingAgentRegistrationApprovalRequired');
    const bulkImportRequiredColumns = document.getElementById('settingBulkImportRequiredColumns');
    const sessionTimeoutMinutes = document.getElementById('settingSessionTimeoutMinutes');
    const forceLogoutCountdown = document.getElementById('settingForceLogoutCountdown');
    const auditRetentionDays = document.getElementById('settingAuditRetentionDays');
    const defaultRouteMode = document.getElementById('settingDefaultRouteMode');
    if (maintenance) maintenance.value = data.maintenanceMode ? 'true' : 'false';
    if (maintenanceMessage) maintenanceMessage.value = String(data.maintenanceMessage || defaultSystemSettings.maintenanceMessage);
    if (commissionRate) commissionRate.value = String(Number(data.commissionRate ?? defaultCommissionSettings.rate) * 100);
    if (commissionEffectiveFrom) {
        const rawDate = String(data.commissionRateEffectiveFrom || defaultCommissionSettings.effectiveFromIso).trim();
        commissionEffectiveFrom.value = rawDate ? rawDate.slice(0, 10) : '2026-05-07';
    }
    if (maxImageUploadMb) maxImageUploadMb.value = String(Number(data.maxImageUploadMb ?? defaultSystemSettings.maxImageUploadMb));
    if (maxPdfUploadMb) maxPdfUploadMb.value = String(Number(data.maxPdfUploadMb ?? defaultSystemSettings.maxPdfUploadMb));
    if (simulateStorageCapFullFailure) {
        simulateStorageCapFullFailure.checked = systemSettings.uploadControls?.simulateStorageCapFullFailure === true;
    }
    if (reviewerRoundRobinEnabled) reviewerRoundRobinEnabled.value = String((data.reviewerRoundRobinEnabled ?? defaultSystemSettings.reviewerRoundRobinEnabled) ? 'true' : 'false');
    if (rsaRoundRobinEnabled) rsaRoundRobinEnabled.value = String((data.rsaRoundRobinEnabled ?? defaultSystemSettings.rsaRoundRobinEnabled) ? 'true' : 'false');
    if (paymentRoundRobinEnabled) paymentRoundRobinEnabled.value = String((data.paymentRoundRobinEnabled ?? defaultSystemSettings.paymentRoundRobinEnabled) ? 'true' : 'false');
    if (agentEditSyncEnabled) agentEditSyncEnabled.value = String((data.agentEditSyncEnabled ?? defaultSystemSettings.agentEditSyncEnabled) ? 'true' : 'false');
    if (notificationsEmailEnabled) notificationsEmailEnabled.value = String((data.notificationsEmailEnabled ?? defaultSystemSettings.notificationsEmailEnabled) ? 'true' : 'false');
    if (notificationsPushEnabled) notificationsPushEnabled.value = String((data.notificationsPushEnabled ?? defaultSystemSettings.notificationsPushEnabled) ? 'true' : 'false');
    if (scheduledReportEmailEnabled) scheduledReportEmailEnabled.value = String(systemSettings.scheduledReportEmail?.enabled ? 'true' : 'false');
    if (scheduledReportSendTime) scheduledReportSendTime.value = String(systemSettings.scheduledReportEmail?.sendTime || defaultSystemSettings.scheduledReportEmail.sendTime || '08:00');
    if (scheduledReportSubject) scheduledReportSubject.value = String(systemSettings.scheduledReportEmail?.subject || defaultSystemSettings.scheduledReportEmail.subject || '');
    if (scheduledReportRecipients) scheduledReportRecipients.value = Array.isArray(systemSettings.scheduledReportEmail?.recipients) ? systemSettings.scheduledReportEmail.recipients.join('\n') : '';
    if (scheduledReportBody) scheduledReportBody.value = String(systemSettings.scheduledReportEmail?.body || defaultSystemSettings.scheduledReportEmail.body || '');
    if (scheduledReportDownloadDate && !scheduledReportDownloadDate.value) scheduledReportDownloadDate.value = getPreviousScheduledReportDateKey();
    if (scheduledOutstandingDownloadDate && !scheduledOutstandingDownloadDate.value) scheduledOutstandingDownloadDate.value = getPreviousScheduledReportDateKey();
    if (scheduledOutstandingDownloadRangeStartDate && !scheduledOutstandingDownloadRangeStartDate.value) scheduledOutstandingDownloadRangeStartDate.value = getPreviousScheduledReportDateKey();
    if (scheduledOutstandingDownloadRangeEndDate && !scheduledOutstandingDownloadRangeEndDate.value) scheduledOutstandingDownloadRangeEndDate.value = getPreviousScheduledReportDateKey();
    if (scheduledOutstandingDownloadInceptionEndDate && !scheduledOutstandingDownloadInceptionEndDate.value) scheduledOutstandingDownloadInceptionEndDate.value = getPreviousScheduledReportDateKey();
    renderScheduledReportDownloadTabState();
    updateOutstandingReportDownloadModeVisibility();
    refreshScheduledReportRecipientPicker();
    if (announcementEnabled) announcementEnabled.value = String(systemSettings.dashboardAnnouncement.enabled ? 'true' : 'false');
    if (announcementTone) announcementTone.value = String(systemSettings.dashboardAnnouncement.tone || 'info');
    if (announcementSpeed) announcementSpeed.value = String(systemSettings.dashboardAnnouncement.speed || getDefaultSystemSettings().dashboardAnnouncement.speed || 30);
    if (announcementTextColor) {
        const tone = String(systemSettings.dashboardAnnouncement.tone || 'info').trim().toLowerCase();
        announcementTextColor.value = String(systemSettings.dashboardAnnouncement.textColor || ANNOUNCEMENT_TEXT_COLORS[tone] || ANNOUNCEMENT_TEXT_COLORS.info);
    }
    if (announcementFontSize) announcementFontSize.value = String(systemSettings.dashboardAnnouncement.fontSize || getDefaultSystemSettings().dashboardAnnouncement.fontSize || 15);
    if (announcementFontStyle) announcementFontStyle.value = String(systemSettings.dashboardAnnouncement.fontStyle || getDefaultSystemSettings().dashboardAnnouncement.fontStyle || 'bold');
    if (announcementFontFamily) announcementFontFamily.value = String(systemSettings.dashboardAnnouncement.fontFamily || getDefaultSystemSettings().dashboardAnnouncement.fontFamily || 'system');
    if (announcementMessage) announcementMessage.value = String(systemSettings.dashboardAnnouncement.message || '');
    const selectedAnnouncementTargets = Array.isArray(systemSettings.dashboardAnnouncement.targetDashboards)
        ? systemSettings.dashboardAnnouncement.targetDashboards.map(normalizeAnnouncementTarget).filter(Boolean)
        : [];
    document.querySelectorAll('.settingAnnouncementTarget').forEach((checkbox) => {
        const checkboxTarget = normalizeAnnouncementTarget(checkbox.value);
        checkbox.checked = selectedAnnouncementTargets.length
            ? selectedAnnouncementTargets.includes(checkboxTarget)
            : true;
    });
    if (globalReadOnlyMode) globalReadOnlyMode.value = String(systemSettings.globalReadOnlyMode ? 'true' : 'false');
    if (globalReadOnlyMessage) globalReadOnlyMessage.value = String(systemSettings.globalReadOnlyMessage || defaultSystemSettings.globalReadOnlyMessage || '');
    currentPfaOptions = Array.isArray(systemSettings.pfaOptions) ? [...systemSettings.pfaOptions] : [];
    currentPfaAddresses = { ...(systemSettings.pfaAddresses || {}) };
    renderPfaManagement();
    currentDocumentRequirements = Array.isArray(systemSettings.documentRequirements) ? systemSettings.documentRequirements.map((doc) => ({ ...doc })) : [];
    renderDocumentRequirementsManager();
    currentDocumentRequirementRoles = { ...(systemSettings.documentRequirementRoles || defaultSystemSettings.documentRequirementRoles || {}) };
    renderDocumentRequirementRoleManager();
    currentRoutingPolicies = { ...(systemSettings.routingPolicies || {}) };
    if (fallbackAssignmentMode) fallbackAssignmentMode.value = String(systemSettings.routingPolicies?.fallbackAssignmentMode || defaultSystemSettings.routingPolicies.fallbackAssignmentMode || 'round_robin');
    currentWorkflowLabels = { ...(systemSettings.workflowLabels || {}) };
    renderWorkflowLabelsManager();
    if (rejectionMinLength) rejectionMinLength.value = String(systemSettings.rejectionRules.minLength ?? 10);
    if (reviewerRejectRequired) reviewerRejectRequired.value = String(systemSettings.rejectionRules.reviewerRequired ? 'true' : 'false');
    if (rsaRejectRequired) rsaRejectRequired.value = String(systemSettings.rejectionRules.rsaRequired ? 'true' : 'false');
    if (agentRegistrationApprovalRequired) agentRegistrationApprovalRequired.value = String(systemSettings.agentRegistrationRules.approvalRequired ? 'true' : 'false');
    if (bulkImportRequiredColumns) bulkImportRequiredColumns.value = (systemSettings.bulkImportRules.requiredColumns || []).join('\n');
    currentNotificationTemplates = { ...(systemSettings.notificationTemplates || {}) };
    renderNotificationTemplatesManager();
    if (sessionTimeoutMinutes) sessionTimeoutMinutes.value = String(systemSettings.securityControls.sessionTimeoutMinutes ?? 60);
    if (forceLogoutCountdown) forceLogoutCountdown.value = String(systemSettings.securityControls.forceLogoutCountdown || '11m');
    if (auditRetentionDays) auditRetentionDays.value = String(systemSettings.auditControls.retentionDays ?? 30);
    currentRolePermissions = { ...(systemSettings.rolePermissions || {}) };
    renderRolePermissionsManager();
    renderAccessLevelManager();
    currentPropertyRules = Array.isArray(systemSettings.propertyRules) ? systemSettings.propertyRules.map((rule) => ({ ...rule })) : [];
    renderPropertyRulesManager();
    currentHouseNumberRules = normalizeHouseNumberRulesForUi(systemSettings.houseNumberRules);
    renderHouseNumberRulesManager();
    if (defaultRouteMode) defaultRouteMode.value = String(systemSettings.routingPolicies.defaultRouteMode || 'normal');
    syncReviewerAccessControlUI();
    currentAgentBankOptions = Array.isArray(systemSettings.agentBankOptions) ? [...systemSettings.agentBankOptions] : [...defaultSystemSettings.agentBankOptions];
    renderAgentBankManagement();
    if (!settingsCardsInitialized) initializeSettingsCardLayout();
    renderSettingsDropdownNav();
    renderSettingsSubTabState();
    renderScheduledReportLogs(false).catch(() => {});
    settingsFormLoaded = true;
}

function renderCurrentTab() {
    if (currentTab === 'global') return renderGlobalView();
    if (currentTab === 'admins') return renderAdminManagement();
    if (currentTab === 'routing-rules') return renderRoutingRules();
    if (currentTab === 'agents') {
        renderAgentSubTabState();
        if (currentAgentSubTab === 'agent-records') return renderAgentRecords();
        if (currentAgentSubTab === 'agent-reroute') return renderApplicationAgentRerouteModule();
        return renderApplicationAgentModule();
    }
    if (currentTab === 'application-controls') return renderApplicationControlsSubTabState();
    if (currentTab === 'transfer') return renderTransferApplications();
    if (currentTab === 'backdate-report') return renderBackdateReport();
    if (currentTab === 'audit') return renderAudit();
    if (currentTab === 'security') return renderSecurity();
    if (currentTab === 'round-robin') return renderRoundRobin();
    if (currentTab === 'settings') return loadSettings();
}

window.saveUserAccessLevel = async (userId) => {
    const user = allUsers.find((item) => item.id === userId);
    if (!user) return showNotification('User not found', 'error');

    const select = document.getElementById(`access-level-${userId}`);
    const rsaRoundRobinSelect = document.getElementById(`access-rsa-rr-${userId}`) || document.getElementById(`rsa-rr-${userId}`);
    const saveBtn = document.getElementById(`save-access-level-${userId}`);
    const originalHtml = saveBtn?.innerHTML || '';
    const roleLevel = Number(select?.value || 1) === 2 ? 2 : 1;
    const role = String(user?.role || '').trim().toLowerCase();
    const skipRsaRoundRobin = role === 'rsa'
        ? String(rsaRoundRobinSelect?.value || 'include') === 'skip'
        : Boolean(user?.skipRsaRoundRobin);

    try {
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.classList.add('loading');
            saveBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }

        await updateDoc(doc(db, 'users', userId), {
            roleLevel,
            skipRsaRoundRobin,
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        });

        await addDoc(collection(db, 'audit'), {
            action: 'user_role_level_updated',
            userId,
            userEmail: user.email || '',
            userRole: user.role || '',
            newRoleLevel: roleLevel,
            skipRsaRoundRobin,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });

        const targetIndex = allUsers.findIndex((item) => item.id === userId);
        if (targetIndex >= 0) {
            allUsers[targetIndex] = { ...allUsers[targetIndex], roleLevel, skipRsaRoundRobin };
        }
        renderAccessLevelManager();
        showNotification('Access level updated successfully.', 'success');
    } catch (error) {
        showNotification('Failed to update access level', 'error');
    } finally {
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.classList.remove('loading');
            saveBtn.innerHTML = originalHtml;
        }
    }
};

window.saveRsaRoundRobinSetting = async (userId) => {
    const user = allUsers.find((item) => item.id === userId);
    if (!user) return showNotification('RSA user not found', 'error');

    const role = String(user?.role || '').trim().toLowerCase();
    if (role !== 'rsa') return showNotification('Only RSA users can use this setting', 'error');

    const rsaRoundRobinSelect = document.getElementById(`rsa-rr-${userId}`) || document.getElementById(`access-rsa-rr-${userId}`);
    const saveBtn = document.getElementById(`save-rsa-rr-${userId}`);
    const originalHtml = saveBtn?.innerHTML || '';
    const skipRsaRoundRobin = String(rsaRoundRobinSelect?.value || 'include') === 'skip';

    try {
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.classList.add('loading');
            saveBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }

        await updateDoc(doc(db, 'users', userId), {
            skipRsaRoundRobin,
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        });

        await addDoc(collection(db, 'audit'), {
            action: 'rsa_round_robin_setting_updated',
            userId,
            userEmail: user.email || '',
            userRole: user.role || '',
            skipRsaRoundRobin,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });

        const targetIndex = allUsers.findIndex((item) => item.id === userId);
        if (targetIndex >= 0) {
            allUsers[targetIndex] = { ...allUsers[targetIndex], skipRsaRoundRobin };
        }

        renderAccessLevelManager();
        renderRsaRoundRobinManager();
        showNotification('RSA round robin setting updated successfully.', 'success');
    } catch (error) {
        showNotification('Failed to update RSA round robin setting', 'error');
    } finally {
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.classList.remove('loading');
            saveBtn.innerHTML = originalHtml;
        }
    }
};

window.updateAccessUserSearch = (value) => {
    currentAccessUserSearch = normalizeAccessUserSearch(value);
    updateAccessSearchInputs();
    renderAccessLevelManager();
};

async function saveUploaderRoutingRuleForMode(uploaderUserId, mode = 'normal') {
    const uploader = allUsers.find((u) => u.id === uploaderUserId);
    if (!uploader) return showNotification('Uploader not found', 'error');

    const uploaderEmail = normalizeEmail(uploader.email);
    if (!uploaderEmail) return showNotification('Uploader email is missing', 'error');

    const isSkipReviewer = mode === 'skip_reviewer';
    const saveBtn = document.getElementById(`${isSkipReviewer ? 'route-skip-save' : 'route-save'}-${uploaderUserId}`);
    const originalHtml = saveBtn?.innerHTML || '';
    const reviewerEmail = isSkipReviewer ? '' : normalizeEmail(document.getElementById(`route-reviewer-${uploaderUserId}`)?.value);
    const rsaPicker = document.getElementById(`route-${isSkipReviewer ? 'skip' : 'normal'}-rsa-${uploaderUserId}-options`);
    const rsaEmails = [...new Set(Array.from(rsaPicker?.querySelectorAll('input[type="checkbox"]:checked') || []).map((option) => normalizeEmail(option.value)).filter(Boolean))];
    const rsaEmail = rsaEmails[0] || '';
    const paymentEmail = normalizeEmail(document.getElementById(`${isSkipReviewer ? 'route-skip-payment' : 'route-payment'}-${uploaderUserId}`)?.value);
    if (isSkipReviewer && !rsaEmail) return showNotification('RSA is required for Skip Reviewer routing', 'error');
    const enabled = Boolean(reviewerEmail || rsaEmail || paymentEmail);
    const existingRule = findRoutingRuleForUploader(uploaderEmail);

    try {
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.classList.add('loading');
            saveBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }
        const payload = {
            uploaderEmail,
            routeMode: isSkipReviewer ? 'skip_reviewer' : 'normal',
            reviewerEmail: reviewerEmail || '',
            rsaEmail: rsaEmail || '',
            rsaEmails,
            paymentEmail: paymentEmail || '',
            enabled,
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        };
        if (!existingRule) payload.createdAt = serverTimestamp();

        await setDoc(doc(db, 'uploaderRoutingRules', encodeURIComponent(uploaderEmail)), payload, { merge: true });

        await addDoc(collection(db, 'audit'), {
            action: 'uploader_routing_rule_updated',
            uploaderEmail,
            routeMode: isSkipReviewer ? 'skip_reviewer' : 'normal',
            reviewerEmail: reviewerEmail || '',
            rsaEmail: rsaEmail || '',
            paymentEmail: paymentEmail || '',
            enabled,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });

        showNotification(isSkipReviewer ? 'Skip Reviewer routing rule saved' : 'Uploader routing rule saved', 'success');
    } catch (error) {
        showNotification('Failed to save routing rule', 'error');
    } finally {
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.classList.remove('loading');
            saveBtn.innerHTML = originalHtml;
        }
    }
}

function renderSettingsSubTabState() {
    SETTINGS_DROPDOWN_TABS.forEach(({ id }) => {
        const dropdown = document.querySelector(`[data-settings-dropdown="${id}"]`);
        const button = document.querySelector(`[data-settings-dropdown-btn="${id}"]`);
        const active = activeSettingsDropdownTab === id;
        if (dropdown) dropdown.classList.toggle('active', active);
        if (button) {
            button.classList.toggle('active', active);
            button.setAttribute('aria-expanded', active ? 'true' : 'false');
        }
        const section = document.getElementById(`settings${id.charAt(0).toUpperCase()}${id.slice(1)}Section`);
        if (section) section.style.display = 'none';
    });
}

function getSettingsCardIcon(title = '') {
    return SETTINGS_CARD_ICON_MAP[title] || 'fa-sliders';
}

function initializeSettingsCardLayout() {
    if (!settingsModalStorage) return;
    SETTINGS_DROPDOWN_TABS.forEach(({ id: tabId }) => {
        const section = document.getElementById(`settings${tabId.charAt(0).toUpperCase()}${tabId.slice(1)}Section`);
        if (!section || section.dataset.cardified === 'true') return;

        const panels = Array.from(section.children).filter((child) => child instanceof HTMLElement && child.tagName === 'DIV');

        panels.forEach((panel, index) => {
            const title = String(panel.querySelector('h3')?.textContent || `${SETTINGS_SUBTAB_META[tabId]?.title || 'Settings'} ${index + 1}`).trim();
            const description = Array.from(panel.querySelectorAll('p'))
                .map((item) => String(item.textContent || '').trim())
                .find(Boolean) || 'Open this settings section in a larger workspace.';
            const panelId = `${tabId}-settings-panel-${index + 1}`;
            panel.dataset.settingsPanelId = panelId;
            panel.dataset.settingsPanelTitle = title;
            panel.dataset.settingsPanelDescription = description;
            panel.dataset.settingsPanelIcon = getSettingsCardIcon(title);
            panel.classList.add('settings-modal-panel');
            settingsModalStorage.appendChild(panel);
        });

        section.innerHTML = '';
        section.style.display = 'none';
        section.dataset.cardified = 'true';
    });
    renderSettingsDropdownNav();
    settingsCardsInitialized = true;
}

function getSettingsPanelsForTab(tabId) {
    return Array.from(document.querySelectorAll(`[data-settings-panel-id^="${tabId}-settings-panel-"]`))
        .filter((panel) => panel instanceof HTMLElement)
        .sort((a, b) => String(a.dataset.settingsPanelId || '').localeCompare(String(b.dataset.settingsPanelId || '')));
}

function renderSettingsDropdownNav() {
    if (!settingsDropdownNav) return;
    settingsDropdownNav.innerHTML = SETTINGS_DROPDOWN_TABS.map(({ id, label, icon }) => {
        const panels = getSettingsPanelsForTab(id);
        const menuItems = panels.map((panel) => {
            const panelId = String(panel.dataset.settingsPanelId || '').trim();
            const title = String(panel.dataset.settingsPanelTitle || 'Settings Section').trim();
            const description = String(panel.dataset.settingsPanelDescription || '').trim();
            const itemIcon = String(panel.dataset.settingsPanelIcon || getSettingsCardIcon(title)).trim();
            return `
                <button
                    type="button"
                    class="settings-dropdown-item"
                    data-settings-panel-open="${escapeHtml(panelId)}"
                    title="${escapeHtml(description)}"
                >
                    <span class="settings-dropdown-item-icon"><i class="fas ${itemIcon}"></i></span>
                    <span class="settings-dropdown-item-copy">
                        <strong>${escapeHtml(title)}</strong>
                        <small>${escapeHtml(description)}</small>
                    </span>
                </button>
            `;
        }).join('');

        return `
            <div class="settings-dropdown-group">
                <button
                    type="button"
                    class="admin-subtab-btn settings-dropdown-trigger ${currentSettingsSubTab === id ? 'active' : ''}"
                    data-settings-dropdown-btn="${id}"
                    aria-expanded="${activeSettingsDropdownTab === id ? 'true' : 'false'}"
                >
                    <i class="fas ${icon}"></i>
                    <span>${escapeHtml(label)}</span>
                    <i class="fas fa-chevron-down settings-dropdown-caret"></i>
                </button>
                <div class="settings-dropdown-menu ${activeSettingsDropdownTab === id ? 'active' : ''}" data-settings-dropdown="${id}">
                    ${menuItems || '<div class="settings-dropdown-empty">No subtabs available</div>'}
                </div>
            </div>
        `;
    }).join('');

    settingsDropdownNav.querySelectorAll('[data-settings-dropdown-btn]').forEach((button) => {
        button.addEventListener('click', (event) => {
            event.stopPropagation();
            const tabId = String(button.getAttribute('data-settings-dropdown-btn') || '').trim();
            window.switchSettingsSubTab(tabId);
        });
    });

    settingsDropdownNav.querySelectorAll('[data-settings-panel-open]').forEach((button) => {
        button.addEventListener('click', (event) => {
            event.stopPropagation();
            const panelId = String(button.getAttribute('data-settings-panel-open') || '').trim();
            openSettingsSectionModal(panelId);
        });
    });
}

function returnActiveSettingsPanelToStorage() {
    if (!activeSettingsModalPanelId || !settingsModalStorage || !settingsSectionModalContentHost) return;
    const panel = document.querySelector(`[data-settings-panel-id="${activeSettingsModalPanelId}"]`);
    if (panel) settingsModalStorage.appendChild(panel);
    activeSettingsModalPanelId = '';
    settingsSectionModalContentHost.innerHTML = '';
}

function closeSettingsSectionModal() {
    returnActiveSettingsPanelToStorage();
    settingsSectionModal?.classList.remove('active');
    if (settingsModalSourceDropdownTab) {
        activeSettingsDropdownTab = settingsModalSourceDropdownTab;
        settingsModalSourceDropdownTab = '';
        if (currentTab === 'settings') renderSettingsSubTabState();
    }
}

function openSettingsSectionModal(panelId) {
    const panel = document.querySelector(`[data-settings-panel-id="${panelId}"]`);
    if (!panel || !settingsSectionModalContentHost) return;

    returnActiveSettingsPanelToStorage();
    settingsModalSourceDropdownTab = activeSettingsDropdownTab || currentSettingsSubTab || '';
    activeSettingsModalPanelId = panelId;
    const title = String(panel.dataset.settingsPanelTitle || 'Settings Section').trim();
    const description = String(panel.dataset.settingsPanelDescription || 'Manage this settings section in a larger workspace, then save your changes.').trim();
    const icon = String(panel.dataset.settingsPanelIcon || 'fa-sliders').trim();

    if (settingsSectionModalTitle) {
        settingsSectionModalTitle.innerHTML = `<i class="fas ${icon}"></i> ${escapeHtml(title)}`;
    }
    if (settingsSectionModalHeroTitle) settingsSectionModalHeroTitle.textContent = title;
    if (settingsSectionModalDescription) settingsSectionModalDescription.textContent = description;
    if (settingsSectionModalIcon) settingsSectionModalIcon.innerHTML = `<i class="fas ${icon}"></i>`;

    settingsSectionModalContentHost.innerHTML = '';
    settingsSectionModalContentHost.appendChild(panel);
    settingsSectionModal?.classList.add('active');
}

function renderAgentBankManagement() {
    const body = document.getElementById('agentBankTableBody');
    if (!body) return;

    if (!currentAgentBankOptions.length) {
        body.innerHTML = '<tr><td colspan="3" class="no-data">No banks configured yet</td></tr>';
        return;
    }

    body.innerHTML = currentAgentBankOptions.map((bank) => {
        const encodedName = encodeURIComponent(bank.name);
        return `
            <tr>
                <td><strong>${escapeHtml(bank.name)}</strong></td>
                <td>${bank.active ? '<span class="status-badge approved">Active</span>' : '<span class="status-badge pending">Inactive</span>'}</td>
                <td style="display:flex;gap:8px;flex-wrap:wrap;">
                    <button class="action-btn" type="button" onclick="window.toggleAgentBankOption('${encodedName}')" style="background:${bank.active ? '#b45309' : '#0f766e'};color:#fff;border:none;">
                        <i class="fas ${bank.active ? 'fa-ban' : 'fa-check'}"></i> ${bank.active ? 'Deactivate' : 'Activate'}
                    </button>
                    <button class="action-btn" type="button" onclick="window.removeAgentBankOption('${encodedName}')" style="background:#b91c1c;color:#fff;border:none;">
                        <i class="fas fa-trash"></i> Remove
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

function renderPfaManagement() {
    const body = document.getElementById('pfaTableBody');
    if (!body) return;
    if (!currentPfaOptions.length) {
        body.innerHTML = '<tr><td colspan="5" class="no-data">No PFAs configured yet</td></tr>';
        return;
    }
    body.innerHTML = currentPfaOptions.map((name) => {
        const encodedName = encodeURIComponent(name);
        const addressInfo = normalizePfaAddressEntry(currentPfaAddresses?.[name]);
        return `
        <tr>
            <td><strong>${escapeHtml(name)}</strong></td>
            <td>
                <input
                    type="text"
                    placeholder="Address line"
                    value="${escapeHtml(addressInfo.address)}"
                    oninput="window.updatePfaAddressField('${encodedName}', 'address', this.value)"
                    style="width:100%;min-width:220px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"
                >
            </td>
            <td>
                <input
                    type="text"
                    placeholder="Landmark / City"
                    value="${escapeHtml(addressInfo.landmark)}"
                    oninput="window.updatePfaAddressField('${encodedName}', 'landmark', this.value)"
                    style="width:100%;min-width:170px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"
                >
            </td>
            <td>
                <input
                    type="text"
                    placeholder="State"
                    value="${escapeHtml(addressInfo.state)}"
                    oninput="window.updatePfaAddressField('${encodedName}', 'state', this.value)"
                    style="width:100%;min-width:130px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"
                >
            </td>
            <td><button class="action-btn" type="button" onclick="window.removePfaOption('${encodedName}')" style="background:#b91c1c;color:#fff;border:none;"><i class="fas fa-trash"></i> Remove</button></td>
        </tr>
    `;
    }).join('');
}

function renderDocumentRequirementsManager() {
    const body = document.getElementById('documentRequirementsTableBody');
    if (!body) return;
    if (!currentDocumentRequirements.length) {
        body.innerHTML = '<tr><td colspan="5" class="no-data">No document boxes configured</td></tr>';
        return;
    }
    body.innerHTML = currentDocumentRequirements.map((doc, index) => `
        <tr>
            <td><code>${escapeHtml(doc.id)}</code></td>
            <td>
                <input
                    type="text"
                    value="${escapeHtml(doc.name)}"
                    oninput="window.updateDocumentRequirementName(${index}, this.value)"
                    style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"
                >
            </td>
            <td>
                <select onchange="window.updateDocumentRequirementField(${index},'required',this.value)" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;">
                    <option value="true" ${doc.required ? 'selected' : ''}>Required</option>
                    <option value="false" ${!doc.required ? 'selected' : ''}>Optional</option>
                </select>
            </td>
            <td>
                <select onchange="window.updateDocumentRequirementField(${index},'active',this.value)" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;">
                    <option value="true" ${doc.active !== false ? 'selected' : ''}>Active</option>
                    <option value="false" ${doc.active === false ? 'selected' : ''}>Inactive</option>
                </select>
            </td>
            <td>
                <button class="action-btn" type="button" onclick="window.removeDocumentRequirement(${index})" style="background:#b91c1c;color:#fff;border:none;">
                    <i class="fas fa-trash"></i> Remove
                </button>
            </td>
        </tr>
    `).join('');
}

function renderWorkflowLabelsManager() {
    const grid = document.getElementById('workflowLabelsGrid');
    if (!grid) return;
    const entries = Object.entries(currentWorkflowLabels || {});
    grid.innerHTML = entries.map(([key, value]) => `
        <label>${escapeHtml(formatSettingLabel(key))}
            <input type="text" value="${escapeHtml(String(value || ''))}" oninput="window.updateWorkflowLabel('${escapeHtml(key)}', this.value)" style="width:100%;margin-top:6px;padding:10px;border:1px solid #e2e8f0;border-radius:8px;">
        </label>
    `).join('');
}

function renderPropertyRulesManager() {
    const body = document.getElementById('propertyRulesTableBody');
    if (!body) return;
    if (!currentPropertyRules.length) {
        body.innerHTML = '<tr><td colspan="6" class="no-data">No property rules configured</td></tr>';
        return;
    }
    body.innerHTML = currentPropertyRules.map((rule, index) => `
        <tr>
            <td><input type="text" value="${escapeHtml(rule.name || '')}" oninput="window.updatePropertyRule(${index},'name',this.value)" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><input type="number" value="${Number(rule.min || 0)}" oninput="window.updatePropertyRule(${index},'min',this.value)" style="width:120px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><input type="number" value="${Number(rule.max || 0)}" oninput="window.updatePropertyRule(${index},'max',this.value)" style="width:120px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><input type="number" value="${Number(rule.value || 0)}" oninput="window.updatePropertyRule(${index},'value',this.value)" style="width:120px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><input type="number" value="${Number(rule.fee || 0)}" oninput="window.updatePropertyRule(${index},'fee',this.value)" style="width:100px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><button class="action-btn" type="button" onclick="window.removePropertyRule(${index})" style="background:#b91c1c;color:#fff;border:none;"><i class="fas fa-trash"></i> Remove</button></td>
        </tr>
    `).join('');
}

function getUserRoleLevel(user = {}) {
    const rawLevel = user?.roleLevel ?? user?.accessLevel ?? 1;
    const normalized = String(rawLevel || '').trim().toLowerCase();
    if (Number(rawLevel) === 2 || normalized === '2' || normalized === 'level 2' || normalized === 'level2') {
        return 2;
    }
    return 1;
}

function getRoleLevelCapability(user = {}) {
    const role = String(user?.role || '').trim().toLowerCase();
    const level = getUserRoleLevel(user);
    if (role === 'uploader') {
        return 'Document requirement follows Workflow settings';
    }
    if (role === 'rsa') {
        const exportScope = level === 2 ? 'Can export Excel records across all RSA users' : 'Can export only current RSA records';
        return user?.skipRsaRoundRobin ? `${exportScope}; skipped in RSA round robin` : exportScope;
    }
    return '-';
}

function renderAccessLevelManager() {
    const body = document.getElementById('accessLevelsTableBody');
    if (!body) return;
    updateAccessSearchInputs();

    const rows = allUsers
        .filter((user) => ['uploader', 'rsa'].includes(String(user.role || '').trim().toLowerCase()))
        .filter((user) => getAccessSearchMatch(user))
        .sort((a, b) => String(a.fullName || a.email || '').localeCompare(String(b.fullName || b.email || '')));

    if (!rows.length) {
        body.innerHTML = `<tr><td colspan="6" class="no-data">${currentAccessUserSearch ? 'No matching uploader or RSA users found' : 'No uploader or RSA users found'}</td></tr>`;
        renderRsaRoundRobinManager();
        return;
    }

    body.innerHTML = rows.map((user) => {
        const role = String(user.role || '').trim().toLowerCase();
        const level = getUserRoleLevel(user);
        return `
            <tr>
                <td><strong>${escapeHtml(user.fullName || user.email || 'Unknown')}</strong></td>
                <td>${escapeHtml(user.email || '-')}</td>
                <td>${escapeHtml(formatSettingLabel(role))}</td>
                <td>
                    <select id="access-level-${user.id}" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;">
                        <option value="1" ${level === 1 ? 'selected' : ''}>Level 1</option>
                        <option value="2" ${level === 2 ? 'selected' : ''}>Level 2</option>
                    </select>
                </td>
                <td>${escapeHtml(getRoleLevelCapability(user))}</td>
                <td>
                    <button id="save-access-level-${user.id}" class="action-btn" type="button" style="background:#003366;color:#fff;border:none;" onclick="window.saveUserAccessLevel('${user.id}')">
                        <i class="fas fa-save"></i> Save
                    </button>
                </td>
            </tr>
        `;
    }).join('');

    renderRsaRoundRobinManager();
}

function renderRsaRoundRobinManager() {
    const grid = document.getElementById('rsaRoundRobinAccessGrid');
    if (!grid) return;
    updateAccessSearchInputs();

    const rsaUsers = allUsers
        .filter((user) => String(user?.role || '').trim().toLowerCase() === 'rsa')
        .filter((user) => getAccessSearchMatch(user))
        .sort((a, b) => String(a.fullName || a.email || '').localeCompare(String(b.fullName || b.email || '')));

    if (!rsaUsers.length) {
        grid.innerHTML = `<div class="no-data" style="padding:16px;border:1px dashed #cbd5e1;border-radius:12px;background:#fff;">${currentAccessUserSearch ? 'No matching RSA users found' : 'No RSA users found'}</div>`;
        return;
    }

    grid.innerHTML = rsaUsers.map((user) => {
        const skipRsaRoundRobin = Boolean(user?.skipRsaRoundRobin);
        const level = getUserRoleLevel(user);
        return `
            <div style="padding:16px;border:1px solid #dbe6f2;border-radius:14px;background:#fff;box-shadow:0 8px 20px rgba(15,59,103,0.06);">
                <div style="display:flex;justify-content:space-between;align-items:flex-start;gap:12px;margin-bottom:10px;">
                    <div>
                        <div style="font-weight:700;color:#0f172a;">${escapeHtml(user.fullName || user.email || 'Unknown')}</div>
                        <div style="font-size:13px;color:#64748b;">${escapeHtml(user.email || '-')}</div>
                    </div>
                    <span style="display:inline-flex;align-items:center;padding:6px 10px;border-radius:999px;background:#e0f2fe;color:#075985;font-size:12px;font-weight:700;">Level ${level}</span>
                </div>
                <label style="display:block;color:#334155;font-size:13px;font-weight:600;margin-bottom:8px;">RSA Round Robin</label>
                <select id="rsa-rr-${user.id}" style="width:100%;padding:10px;border:1px solid #e2e8f0;border-radius:10px;">
                    <option value="include" ${!skipRsaRoundRobin ? 'selected' : ''}>Include in round robin</option>
                    <option value="skip" ${skipRsaRoundRobin ? 'selected' : ''}>Skip this RSA user</option>
                </select>
                <p style="margin:10px 0 14px;color:#64748b;font-size:13px;">${escapeHtml(getRoleLevelCapability(user))}</p>
                <button id="save-rsa-rr-${user.id}" class="action-btn" type="button" style="background:#003366;color:#fff;border:none;" onclick="window.saveRsaRoundRobinSetting('${user.id}')">
                    <i class="fas fa-save"></i> Save RSA Setting
                </button>
            </div>
        `;
    }).join('');
}

function renderRolePermissionsManager() {
    const grid = document.getElementById('rolePermissionsGrid');
    if (!grid) return;
    grid.innerHTML = ROLE_PERMISSION_FIELDS.map(({ key, label }) => `
        <label>${escapeHtml(label)}
            <select onchange="window.updateRolePermission('${key}', this.value)" style="width:100%;margin-top:6px;padding:10px;border:1px solid #e2e8f0;border-radius:8px;">
                <option value="true" ${currentRolePermissions[key] !== false ? 'selected' : ''}>Enabled</option>
                <option value="false" ${currentRolePermissions[key] === false ? 'selected' : ''}>Disabled</option>
            </select>
        </label>
    `).join('');
}

function isReviewerReviewAccessEnabled() {
    const routeMode = String(
        document.getElementById('settingDefaultRouteMode')?.value
        || currentRoutingPolicies.defaultRouteMode
        || 'normal'
    ).trim().toLowerCase();
    return routeMode !== 'skip_reviewer' && currentRolePermissions.reviewerReviewAccessEnabled !== false;
}

function setReviewerReviewAccessState(enabled) {
    const isEnabled = enabled === true;
    const routeMode = isEnabled ? 'normal' : 'skip_reviewer';
    currentRoutingPolicies = {
        ...currentRoutingPolicies,
        defaultRouteMode: routeMode
    };
    currentRolePermissions = {
        ...currentRolePermissions,
        reviewerReviewAccessEnabled: isEnabled,
        reviewerCanApprove: isEnabled,
        reviewerCanReject: isEnabled
    };
    const defaultRouteMode = document.getElementById('settingDefaultRouteMode');
    if (defaultRouteMode) defaultRouteMode.value = routeMode;
    renderRolePermissionsManager();
    syncReviewerAccessControlUI();
}

function syncReviewerAccessControlUI() {
    const statusEl = document.getElementById('reviewerAccessStatus');
    const button = document.getElementById('toggleReviewerAccessBtn');
    const enabled = isReviewerReviewAccessEnabled();
    if (statusEl) {
        statusEl.textContent = enabled
            ? 'Enabled: new applications go Uploader -> Reviewer -> RSA.'
            : 'Disabled: new applications go Uploader -> RSA, and reviewer review actions are blocked.';
        statusEl.style.color = enabled ? '#166534' : '#991b1b';
    }
    if (button) {
        button.dataset.nextReviewerAccess = enabled ? 'disable' : 'enable';
        button.style.background = enabled ? '#b91c1c' : '#166534';
        button.innerHTML = enabled
            ? '<i class="fas fa-user-slash"></i> Disable Reviewer Review'
            : '<i class="fas fa-user-check"></i> Enable Reviewer Review';
    }
}

function renderDocumentRequirementRoleManager() {
    const grid = document.getElementById('documentRequirementRoleGrid');
    if (!grid) return;
    const defaults = getDefaultSystemSettings().documentRequirementRoles || {};
    grid.innerHTML = DOCUMENT_REQUIREMENT_ROLE_FIELDS.map(({ key, label }) => {
        const enforced = (key in currentDocumentRequirementRoles)
            ? currentDocumentRequirementRoles[key] !== false
            : defaults[key] !== false;
        return `
        <label>${escapeHtml(label)}
            <select onchange="window.updateDocumentRequirementRole('${key}', this.value)" style="width:100%;margin-top:6px;padding:10px;border:1px solid #e2e8f0;border-radius:8px;">
                <option value="true" ${enforced ? 'selected' : ''}>Required Before Submit</option>
                <option value="false" ${!enforced ? 'selected' : ''}>Exempt</option>
            </select>
        </label>
    `;
    }).join('');
}

function renderNotificationTemplatesManager() {
    const grid = document.getElementById('notificationTemplatesGrid');
    if (!grid) return;
    grid.innerHTML = NOTIFICATION_TEMPLATE_FIELDS.map(({ key, label }) => `
        <label>${escapeHtml(label)}
            <textarea rows="4" oninput="window.updateNotificationTemplate('${key}', this.value)" style="width:100%;margin-top:6px;padding:10px;border:1px solid #e2e8f0;border-radius:8px;resize:vertical;">${escapeHtml(String(currentNotificationTemplates[key] || ''))}</textarea>
        </label>
    `).join('');
}

function renderHouseNumberRulesManager() {
    const body = document.getElementById('houseNumberRulesTableBody');
    if (!body) return;
    if (!currentHouseNumberRules.length) {
        body.innerHTML = '<tr><td colspan="7" class="no-data">No house number rules configured</td></tr>';
        return;
    }
    body.innerHTML = currentHouseNumberRules.map((rule, index) => `
        <tr>
            <td><input type="text" value="${escapeHtml(rule.propertyType || '')}" oninput="window.updateHouseNumberRule(${index},'propertyType',this.value)" style="width:100%;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td>
                <select onchange="window.updateHouseNumberRule(${index},'mode',this.value)" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;">
                    <option value="alpha_suffix" ${rule.mode === 'alpha_suffix' ? 'selected' : ''}>Alpha Suffix</option>
                    <option value="block_100" ${rule.mode === 'block_100' ? 'selected' : ''}>Block 100</option>
                    <option value="house_infinite" ${rule.mode === 'house_infinite' ? 'selected' : ''}>House Infinite</option>
                    <option value="house_block_100" ${rule.mode === 'house_block_100' ? 'selected' : ''}>House Block 100</option>
                </select>
            </td>
            <td><input type="text" value="${escapeHtml(rule.prefix || '')}" oninput="window.updateHouseNumberRule(${index},'prefix',this.value)" style="width:100px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><input type="number" value="${Number(rule.startNumber || 0)}" oninput="window.updateHouseNumberRule(${index},'startNumber',this.value)" style="width:120px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><input type="text" value="${escapeHtml(rule.startLetter || '')}" oninput="window.updateHouseNumberRule(${index},'startLetter',this.value)" style="width:100px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><input type="text" value="${escapeHtml(rule.startPrefix || '')}" oninput="window.updateHouseNumberRule(${index},'startPrefix',this.value)" style="width:120px;padding:8px;border:1px solid #e2e8f0;border-radius:8px;"></td>
            <td><button class="action-btn" type="button" onclick="window.removeHouseNumberRule(${index})" style="background:#b91c1c;color:#fff;border:none;"><i class="fas fa-trash"></i> Remove</button></td>
        </tr>
    `).join('');
}

async function persistAgentBankOptions(actionLabel) {
    const normalizedOptions = normalizeAgentBankOptions(currentAgentBankOptions, []);
    currentAgentBankOptions = normalizedOptions;

    await setDoc(doc(db, 'settings', 'system'), {
        agentBankOptions: normalizedOptions,
        updatedAt: serverTimestamp(),
        updatedBy: currentUser?.email || ''
    }, { merge: true });

    clearSystemSettingsCache();
    renderAgentBankManagement();

    await addDoc(collection(db, 'audit'), {
        action: actionLabel,
        bankCount: normalizedOptions.length,
        activeBankCount: normalizedOptions.filter((bank) => bank.active).length,
        performedBy: currentUser?.email || '',
        timestamp: serverTimestamp()
    });
}

function getUploaderOwnedApprovedAgents(uploaderEmail = '') {
    const normalizedUploaderEmail = normalizeEmail(uploaderEmail);
    return allAgents.filter((agent) => {
        if (String(agent.status || '').toLowerCase() !== 'approved') return false;
        const createdByUid = String(agent.createdByUid || '').trim();
        const uploader = allUsers.find((user) => normalizeEmail(user.email) === normalizedUploaderEmail);
        if (uploader && createdByUid && createdByUid === String(uploader.uid || uploader.id || '').trim()) return true;
        return normalizeEmail(agent.createdBy) === normalizedUploaderEmail;
    });
}

function getAgentTransferOptionLabel(agent = {}) {
    const agentName = String(agent.fullName || agent.agentName || '').trim() || 'Unnamed Agent';
    const accountName = String(agent.accountName || agent.agentAccountName || '').trim() || '-';
    const bank = String(agent.accountBank || agent.agentAccountBank || '').trim() || '-';
    return `${agentName} | ${accountName} | ${bank}`;
}

function renderAgentSelectOptions(options = [], selectedAgentId = '', emptyMessage = 'No registered approved agents for this uploader') {
    if (!options.length) return `<option value="">${escapeHtml(emptyMessage)}</option>`;
    const normalizedSelection = String(selectedAgentId || '').trim();
    return options.map((agent) => {
        const agentId = String(agent.id || '').trim();
        const selectedAttr = agentId && agentId === normalizedSelection ? ' selected' : '';
        return `<option value="${escapeHtml(agentId)}"${selectedAttr}>${escapeHtml(getAgentTransferOptionLabel(agent))}</option>`;
    }).join('');
}

function renderApplicationAgentModule() {
    const body = document.getElementById('superApplicationAgentTableBody');
    if (!body) return;

    const rows = allSubmissions
        .filter((sub) => String(sub.status || '').toLowerCase() !== 'draft')
        .filter((sub) => !String(sub.agentId || '').trim())
        .slice(0, 300);

    if (!rows.length) {
        body.innerHTML = '<tr><td colspan="6" class="no-data">No applications are missing agent assignment</td></tr>';
        return;
    }

    body.innerHTML = rows.map((sub) => {
        const uploaderEmail = normalizeEmail(sub.uploadedBy);
        const options = getUploaderOwnedApprovedAgents(uploaderEmail);
        const rawPendingSelection = String(pendingApplicationAgentSelections.get(sub.id) || '').trim();
        const pendingSelection = options.some((agent) => String(agent.id || '').trim() === rawPendingSelection) ? rawPendingSelection : '';
        if (rawPendingSelection && !pendingSelection) pendingApplicationAgentSelections.delete(sub.id);
        const selectOptions = renderAgentSelectOptions(options, pendingSelection, 'No registered approved agents for this uploader');
        return `
            <tr>
                <td><strong>${escapeHtml(sub.customerName || 'Unknown')}</strong></td>
                <td>${escapeHtml(uploaderEmail || '-')}</td>
                <td>${escapeHtml(String(sub.status || '-'))}</td>
                <td>No Agent</td>
                <td>
                    <select id="sa-app-agent-${sub.id}" onchange="window.rememberApplicationAgentSelection('${sub.id}', this.value)" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">
                        <option value="" ${pendingSelection ? '' : 'selected'}>Select registered agent...</option>
                        ${selectOptions}
                    </select>
                </td>
                <td>
                    ${getSuperAdminApplicationDetailsButtonHtml(sub.id, 'App Details')}
                    <button class="action-btn" style="background:#003366;color:#fff;border:none;" onclick="window.assignApplicationAgent('${sub.id}')">
                        <i class="fas fa-save"></i> Update Agent
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

function getApplicationLinkedAgentLabel(sub = {}) {
    if (!String(sub.agentId || '').trim()) return 'No Agent';
    return String(sub.agentName || '').trim() || 'Unknown Agent';
}

function renderApplicationAgentRerouteModule() {
    const body = document.getElementById('superAgentRerouteTableBody');
    if (!body) return;

    const search = String(document.getElementById('superAgentRerouteSearch')?.value || '').trim().toLowerCase();
    const rows = allSubmissions
        .filter((sub) => String(sub.status || '').toLowerCase() !== 'draft')
        .filter((sub) => String(sub.status || '').toLowerCase() !== 'cleared')
        .filter((sub) => String(sub.agentId || '').trim())
        .filter((sub) => {
            const currentAgentLabel = getApplicationLinkedAgentLabel(sub);
            const searchable = [
                sub.customerName || '',
                sub.uploadedBy || '',
                currentAgentLabel,
                sub.status || ''
            ].join(' ').toLowerCase();
            return !search || searchable.includes(search);
        })
        .slice(0, 300);

    if (!rows.length) {
        body.innerHTML = '<tr><td colspan="6" class="no-data">No linked applications match this search</td></tr>';
        return;
    }

    body.innerHTML = rows.map((sub) => {
        const uploaderEmail = normalizeEmail(sub.uploadedBy);
        const options = getUploaderOwnedApprovedAgents(uploaderEmail)
            .filter((agent) => String(agent.id || '').trim() !== String(sub.agentId || '').trim());
        const rawPendingSelection = String(pendingApplicationAgentRerouteSelections.get(sub.id) || '').trim();
        const pendingSelection = options.some((agent) => String(agent.id || '').trim() === rawPendingSelection) ? rawPendingSelection : '';
        if (rawPendingSelection && !pendingSelection) pendingApplicationAgentRerouteSelections.delete(sub.id);
        const selectOptions = renderAgentSelectOptions(options, pendingSelection, 'No other approved agents for this uploader');
        return `
            <tr>
                <td><strong>${escapeHtml(sub.customerName || 'Unknown')}</strong></td>
                <td>${escapeHtml(uploaderEmail || '-')}</td>
                <td>${escapeHtml(String(sub.status || '-'))}</td>
                <td>${escapeHtml(getApplicationLinkedAgentLabel(sub))}</td>
                <td>
                    <select id="sa-reroute-agent-${sub.id}" onchange="window.rememberApplicationAgentRerouteSelection('${sub.id}', this.value)" style="padding:8px;border:1px solid #e2e8f0;border-radius:8px;width:100%;">
                        <option value="" ${pendingSelection ? '' : 'selected'}>Select replacement agent...</option>
                        ${selectOptions}
                    </select>
                </td>
                <td>
                    ${getSuperAdminApplicationDetailsButtonHtml(sub.id, 'App Details')}
                    <button class="action-btn" style="background:#0f766e;color:#fff;border:none;" onclick="window.rerouteApplicationAgent('${sub.id}')">
                        <i class="fas fa-right-left"></i> Re-route
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

function getAgentLinkedSubmissionCount(agentId) {
    const normalizedId = String(agentId || '').trim();
    if (!normalizedId) return 0;
    return allSubmissions.filter((sub) => String(sub.agentId || '').trim() === normalizedId).length;
}

function getAgentRegisteredByLabel(agent = {}) {
    const email = normalizeEmail(agent.createdBy);
    if (!email) return '-';
    const user = allUsers.find((item) => normalizeEmail(item.email) === email);
    if (!user) return email;
    return `${user.fullName || email} (${email})`;
}

function renderAgentRecords() {
    const body = document.getElementById('superAgentRecordsTableBody');
    if (!body) return;

    const search = String(document.getElementById('superAgentSearch')?.value || '').trim().toLowerCase();
    const statusFilter = String(document.getElementById('superAgentStatusFilter')?.value || '').trim().toLowerCase();

    const rows = allAgents
        .filter((agent) => {
            const status = String(agent.status || 'pending').toLowerCase();
            if (statusFilter && status !== statusFilter) return false;
            const searchable = [
                agent.fullName || '',
                agent.contactNumber || '',
                agent.accountBank || '',
                agent.accountNumber || '',
                agent.createdBy || '',
                getAgentRegisteredByLabel(agent)
            ].join(' ').toLowerCase();
            return !search || searchable.includes(search);
        })
        .sort((a, b) => String(a.fullName || '').localeCompare(String(b.fullName || '')));

    if (!rows.length) {
        body.innerHTML = '<tr><td colspan="8" class="no-data">No agent records found</td></tr>';
        return;
    }

    body.innerHTML = rows.map((agent) => {
        const status = String(agent.status || 'pending').toLowerCase();
        const linkedApps = getAgentLinkedSubmissionCount(agent.id);
        const badgeClass = status === 'approved' ? 'status-active' : status === 'rejected' ? 'status-deactivated' : 'status-pending';
        return `
            <tr>
                <td><strong>${escapeHtml(agent.fullName || 'Unnamed Agent')}</strong></td>
                <td>${escapeHtml(agent.contactNumber || '-')}</td>
                <td>${escapeHtml(agent.accountBank || '-')}</td>
                <td>${escapeHtml(agent.accountNumber || '-')}</td>
                <td>${escapeHtml(getAgentRegisteredByLabel(agent))}</td>
                <td><span class="status-badge ${badgeClass}">${escapeHtml(status)}</span></td>
                <td>${linkedApps}</td>
                <td>
                    <button class="action-btn edit-btn" onclick="window.editSuperAgent('${agent.id}')">
                        <i class="fas fa-edit"></i> Edit
                    </button>
                </td>
            </tr>
        `;
    }).join('');
}

window.saveUploaderRoutingRule = async (uploaderUserId) => saveUploaderRoutingRuleForMode(uploaderUserId, 'normal');
window.saveSkipReviewerRoutingRule = async (uploaderUserId) => saveUploaderRoutingRuleForMode(uploaderUserId, 'skip_reviewer');
window.switchRoutingRulesSubTab = (tabId) => {
    currentRoutingSubTab = tabId === 'skip-reviewer' ? 'skip-reviewer' : 'normal';
    if (currentTab === 'routing-rules') renderRoutingRules();
};
window.switchSettingsSubTab = (tabId) => {
    currentSettingsSubTab = SETTINGS_DROPDOWN_TABS.some((item) => item.id === String(tabId || '').trim()) ? String(tabId).trim() : 'system';
    activeSettingsDropdownTab = activeSettingsDropdownTab === currentSettingsSubTab ? '' : currentSettingsSubTab;
    closeSettingsSectionModal();
    if (currentTab === 'settings') renderSettingsSubTabState();
};

window.addAgentBankOption = async () => {
    const input = document.getElementById('agentBankNameInput');
    const bankName = String(input?.value || '').trim();
    if (!bankName) return showNotification('Enter a bank name', 'warning');

    const exists = currentAgentBankOptions.some((bank) => String(bank.name || '').trim().toLowerCase() === bankName.toLowerCase());
    if (exists) return showNotification('That bank already exists', 'warning');

    try {
        currentAgentBankOptions = normalizeAgentBankOptions([
            ...currentAgentBankOptions,
            { name: bankName, active: true }
        ], getDefaultSystemSettings().agentBankOptions);
        await persistAgentBankOptions('agent_bank_added');
        if (input) input.value = '';
        showNotification('Bank added successfully', 'success');
    } catch (_) {
        showNotification('Failed to add bank', 'error');
    }
};

window.addPfaOption = () => {
    const input = document.getElementById('pfaNameInput');
    const name = String(input?.value || '').trim();
    if (!name) return showNotification('Enter a PFA name', 'warning');
    if (currentPfaOptions.some((item) => item.toLowerCase() === name.toLowerCase())) {
        return showNotification('That PFA already exists', 'warning');
    }
    currentPfaOptions = [...currentPfaOptions, name].sort((a, b) => a.localeCompare(b));
    currentPfaAddresses = { ...currentPfaAddresses, [name]: normalizePfaAddressEntry(currentPfaAddresses?.[name]) };
    if (input) input.value = '';
    renderPfaManagement();
};

function normalizePfaAddressEntry(value = {}) {
    if (value && typeof value === 'object' && !Array.isArray(value)) {
        return {
            address: String(value.address || value.addressLine || '').trim(),
            landmark: String(value.landmark || '').trim(),
            state: String(value.state || '').trim()
        };
    }
    const bits = String(value || '').split(',').map((item) => item.trim()).filter(Boolean);
    return {
        address: bits[0] || String(value || '').trim(),
        landmark: bits[1] || '',
        state: bits.slice(2).join(', ')
    };
}

window.updatePfaAddressField = (encodedName, field, value) => {
    const name = decodeURIComponent(String(encodedName || ''));
    const current = normalizePfaAddressEntry(currentPfaAddresses?.[name]);
    currentPfaAddresses = {
        ...currentPfaAddresses,
        [name]: {
            ...current,
            [field]: String(value || '').trim()
        }
    };
};

window.removePfaOption = (encodedName) => {
    const name = decodeURIComponent(String(encodedName || ''));
    currentPfaOptions = currentPfaOptions.filter((item) => item !== name);
    const nextAddresses = { ...currentPfaAddresses };
    delete nextAddresses[name];
    currentPfaAddresses = nextAddresses;
    renderPfaManagement();
};

window.updateDocumentRequirementField = (index, field, value) => {
    currentDocumentRequirements = currentDocumentRequirements.map((doc, idx) => {
        if (idx !== index) return doc;
        return {
            ...doc,
            [field]: value === 'true'
        };
    });
    renderDocumentRequirementsManager();
};

window.updateDocumentRequirementName = (index, value) => {
    currentDocumentRequirements = currentDocumentRequirements.map((doc, idx) => {
        if (idx !== index) return doc;
        return {
            ...doc,
            name: String(value || '')
        };
    });
};

window.updateRolePermission = (key, value) => {
    currentRolePermissions = {
        ...currentRolePermissions,
        [key]: value === 'true'
    };
    if (key === 'reviewerReviewAccessEnabled') {
        const enabled = value === 'true';
        currentRoutingPolicies = {
            ...currentRoutingPolicies,
            defaultRouteMode: enabled ? 'normal' : 'skip_reviewer'
        };
        const defaultRouteMode = document.getElementById('settingDefaultRouteMode');
        if (defaultRouteMode) defaultRouteMode.value = currentRoutingPolicies.defaultRouteMode;
    }
    syncReviewerAccessControlUI();
};

window.updateDocumentRequirementRole = (key, value) => {
    currentDocumentRequirementRoles = {
        ...currentDocumentRequirementRoles,
        [key]: value === 'true'
    };
};

window.updateNotificationTemplate = (key, value) => {
    currentNotificationTemplates = {
        ...currentNotificationTemplates,
        [key]: String(value || '')
    };
};

window.toggleReviewerReviewAccess = async (button = null) => {
    const currentEnabled = isReviewerReviewAccessEnabled();
    const nextEnabled = !currentEnabled;
    const originalHtml = button?.innerHTML || '';

    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Updating...';
        }

        const systemSettings = await getSystemSettings(db, { force: true });
        const routingPolicies = {
            ...(systemSettings.routingPolicies || {}),
            defaultRouteMode: nextEnabled ? 'normal' : 'skip_reviewer'
        };
        const rolePermissions = {
            ...(systemSettings.rolePermissions || {}),
            reviewerReviewAccessEnabled: nextEnabled,
            reviewerCanApprove: nextEnabled,
            reviewerCanReject: nextEnabled
        };

        await setDoc(doc(db, 'settings', 'system'), {
            routingPolicies,
            rolePermissions,
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        }, { merge: true });

        await addDoc(collection(db, 'audit'), {
            action: nextEnabled ? 'reviewer_review_access_enabled' : 'reviewer_review_access_disabled',
            reviewerReviewAccessEnabled: nextEnabled,
            defaultRouteMode: routingPolicies.defaultRouteMode,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });

        clearSystemSettingsCache();
        setReviewerReviewAccessState(nextEnabled);
        settingsFormDirty = false;
        showNotification(
            nextEnabled
                ? 'Reviewer review access enabled. Applications will pass through reviewer again.'
                : 'Reviewer review access disabled. New applications will route directly to RSA.',
            'success'
        );
    } catch (error) {
        showNotification('Failed to update reviewer review access', 'error');
        syncReviewerAccessControlUI();
    } finally {
        if (button) {
            button.disabled = false;
            if (originalHtml && !button.innerHTML.includes('Disable Reviewer Review') && !button.innerHTML.includes('Enable Reviewer Review')) {
                button.innerHTML = originalHtml;
            }
            syncReviewerAccessControlUI();
        }
    }
};

window.updateHouseNumberRule = (index, field, value) => {
    currentHouseNumberRules = currentHouseNumberRules.map((rule, idx) => {
        if (idx !== index) return rule;
        return {
            ...rule,
            [field]: field === 'startNumber' ? Number(value || 0) : String(value || '')
        };
    });
};

window.addHouseNumberRule = () => {
    currentHouseNumberRules = [
        ...currentHouseNumberRules,
        {
            propertyType: '',
            mode: 'alpha_suffix',
            prefix: '',
            startNumber: 0,
            startLetter: '',
            startPrefix: ''
        }
    ];
    renderHouseNumberRulesManager();
};

window.removeHouseNumberRule = (index) => {
    currentHouseNumberRules = currentHouseNumberRules.filter((_, idx) => idx !== index);
    renderHouseNumberRulesManager();
};

window.removeDocumentRequirement = (index) => {
    currentDocumentRequirements = currentDocumentRequirements.filter((_, idx) => idx !== index);
    renderDocumentRequirementsManager();
};

window.updateWorkflowLabel = (key, value) => {
    currentWorkflowLabels = {
        ...currentWorkflowLabels,
        [key]: String(value || '')
    };
};

window.addPropertyRule = () => {
    currentPropertyRules = [
        ...currentPropertyRules,
        { name: '', min: 0, max: 0, value: 0, fee: 0 }
    ];
    renderPropertyRulesManager();
};

window.updatePropertyRule = (index, field, value) => {
    currentPropertyRules = currentPropertyRules.map((rule, idx) => {
        if (idx !== index) return rule;
        return {
            ...rule,
            [field]: ['name'].includes(field) ? String(value || '') : Number(value || 0)
        };
    });
};

window.removePropertyRule = (index) => {
    currentPropertyRules = currentPropertyRules.filter((_, idx) => idx !== index);
    renderPropertyRulesManager();
};

window.toggleAgentBankOption = async (encodedName) => {
    const bankName = decodeURIComponent(String(encodedName || ''));
    const current = currentAgentBankOptions.find((bank) => bank.name === bankName);
    if (!current) return showNotification('Bank not found', 'error');

    try {
        currentAgentBankOptions = currentAgentBankOptions.map((bank) => (
            bank.name === bankName ? { ...bank, active: !bank.active } : bank
        ));
        await persistAgentBankOptions(current.active ? 'agent_bank_deactivated' : 'agent_bank_activated');
        showNotification(`Bank ${current.active ? 'deactivated' : 'activated'} successfully`, 'success');
    } catch (_) {
        showNotification('Failed to update bank status', 'error');
    }
};

window.removeAgentBankOption = async (encodedName) => {
    const bankName = decodeURIComponent(String(encodedName || ''));
    const confirmed = confirm(`Remove ${bankName} from the selectable bank list? Existing agent records will keep their saved bank name.`);
    if (!confirmed) return;

    try {
        currentAgentBankOptions = currentAgentBankOptions.filter((bank) => bank.name !== bankName);
        await persistAgentBankOptions('agent_bank_removed');
        showNotification('Bank removed successfully', 'success');
    } catch (_) {
        showNotification('Failed to remove bank', 'error');
    }
};

function closeSuperUserModal() {
    document.getElementById('superUserModal')?.classList.remove('active');
}

function closeSuperAgentModal() {
    document.getElementById('superAgentModal')?.classList.remove('active');
}

function closeClearCacheConfirmModal() {
    document.getElementById('clearCacheConfirmModal')?.classList.remove('active');
}

function closeDocumentRequirementModal() {
    document.getElementById('documentRequirementModal')?.classList.remove('active');
    document.getElementById('documentRequirementForm')?.reset();
    const iconInput = document.getElementById('documentRequirementIcon');
    if (iconInput) iconInput.value = 'fa-file-alt';
    const idInput = document.getElementById('documentRequirementId');
    if (idInput) idInput.dataset.touched = 'false';
}

function openDocumentRequirementModal() {
    const modal = document.getElementById('documentRequirementModal');
    const iconInput = document.getElementById('documentRequirementIcon');
    if (iconInput && !String(iconInput.value || '').trim()) {
        iconInput.value = 'fa-file-alt';
    }
    modal?.classList.add('active');
}

function openClearCacheConfirmModal() {
    return new Promise((resolve) => {
        const modal = document.getElementById('clearCacheConfirmModal');
        const confirmBtn = document.getElementById('confirmClearCacheBtn');
        const cancelBtn = document.getElementById('cancelClearCacheConfirmBtn');
        const closeBtn = document.getElementById('closeClearCacheConfirmModalBtn');
        if (!modal || !confirmBtn || !cancelBtn || !closeBtn) {
            resolve(false);
            return;
        }

        const cleanup = () => {
            modal.removeEventListener('click', onBackdrop);
            confirmBtn.removeEventListener('click', onConfirm);
            cancelBtn.removeEventListener('click', onCancel);
            closeBtn.removeEventListener('click', onCancel);
        };

        const onConfirm = () => {
            cleanup();
            closeClearCacheConfirmModal();
            resolve(true);
        };

        const onCancel = () => {
            cleanup();
            closeClearCacheConfirmModal();
            resolve(false);
        };

        const onBackdrop = (event) => {
            if (event.target === modal) onCancel();
        };

        confirmBtn.addEventListener('click', onConfirm);
        cancelBtn.addEventListener('click', onCancel);
        closeBtn.addEventListener('click', onCancel);
        modal.addEventListener('click', onBackdrop);
        modal.classList.add('active');
    });
}

window.editSuperUser = async (userId) => {
    selectedSuperUserId = userId;
    const user = allUsers.find((u) => u.id === userId);
    if (!user) return showNotification('User not found', 'error');

    const whatsapp = splitWhatsApp(user);
    document.getElementById('superModalFullName').value = user.fullName || '';
    document.getElementById('superModalLocation').value = user.location || '';
    document.getElementById('superModalEmail').value = normalizeEmail(user.email);
    document.getElementById('superModalDepartment').value = user.department || '';
    document.getElementById('superModalWhatsappCode').value = whatsapp.code || '+234';
    document.getElementById('superModalWhatsappLocalNumber').value = whatsapp.local || '';
    const modalRole = String(user.role || 'uploader').toLowerCase();
    document.getElementById('superModalRole').value = modalRole === 'viewer' ? 'reviewer' : modalRole;
    document.getElementById('superModalStatus').value = String(user.status || 'active').toLowerCase();
    document.getElementById('superUserModal')?.classList.add('active');
};

window.editSuperAgent = async (agentId) => {
    selectedSuperAgentId = agentId;
    const agent = allAgents.find((item) => item.id === agentId);
    if (!agent) return showNotification('Agent not found', 'error');

    document.getElementById('superAgentFullName').value = agent.fullName || '';
    document.getElementById('superAgentContactNumber').value = agent.contactNumber || '';
    document.getElementById('superAgentAccountNumber').value = agent.accountNumber || '';
    document.getElementById('superAgentAccountBank').value = agent.accountBank || '';
    document.getElementById('superAgentStatus').value = String(agent.status || 'pending').toLowerCase();
    document.getElementById('superAgentRegisteredBy').value = getAgentRegisteredByLabel(agent);
    document.getElementById('superAgentModal')?.classList.add('active');
};

async function saveDocumentRequirementModal(event) {
    event.preventDefault();

    const saveBtn = document.getElementById('saveDocumentRequirementModalBtn');
    const originalHtml = saveBtn?.innerHTML || '';
    const name = String(document.getElementById('documentRequirementName')?.value || '').trim();
    const requestedId = String(document.getElementById('documentRequirementId')?.value || '').trim();
    const required = String(document.getElementById('documentRequirementRequired')?.value || 'true') === 'true';
    const active = String(document.getElementById('documentRequirementActive')?.value || 'true') === 'true';
    const icon = String(document.getElementById('documentRequirementIcon')?.value || 'fa-file-alt').trim() || 'fa-file-alt';

    if (!name) {
        showNotification('Document name is required', 'warning');
        return;
    }

    let documentId = slugifyDocumentRequirementId(requestedId || name);
    if (!documentId) {
        showNotification('Enter a valid document name or document ID', 'warning');
        return;
    }

    const existingIds = new Set(currentDocumentRequirements.map((doc) => String(doc.id || '').trim().toLowerCase()));
    let uniqueId = documentId;
    let counter = 2;
    while (existingIds.has(uniqueId.toLowerCase())) {
        uniqueId = `${documentId}_${counter}`;
        counter += 1;
    }

    try {
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }

        currentDocumentRequirements = [
            ...currentDocumentRequirements,
            {
                id: uniqueId,
                name,
                icon,
                required,
                active
            }
        ];
        renderDocumentRequirementsManager();
        closeDocumentRequirementModal();
        showNotification('Document box added. Click Save Settings to publish it everywhere.', 'success');
    } finally {
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.innerHTML = originalHtml;
        }
    }
}

async function saveSuperUser(e) {
    e.preventDefault();
    if (!selectedSuperUserId) return showNotification('No user selected', 'error');

    const saveBtn = document.getElementById('saveSuperUserModalBtn');
    const originalHtml = saveBtn?.innerHTML || '';
    const whatsappCodeRaw = String(document.getElementById('superModalWhatsappCode')?.value || '').trim();
    const whatsappLocalDigits = String(document.getElementById('superModalWhatsappLocalNumber')?.value || '').replace(/\D/g, '');
    const whatsappCode = whatsappCodeRaw ? (whatsappCodeRaw.startsWith('+') ? whatsappCodeRaw : `+${whatsappCodeRaw}`) : '';
    const whatsappNumber = whatsappCode && whatsappLocalDigits ? `${whatsappCode}${whatsappLocalDigits}` : '';

    if (whatsappCode && !/^\+\d{1,4}$/.test(whatsappCode)) {
        showNotification('WhatsApp country code is invalid', 'error');
        return;
    }
    if (whatsappLocalDigits && !/^\d{10}$/.test(whatsappLocalDigits)) {
        showNotification('WhatsApp number must be exactly 10 digits', 'error');
        return;
    }

    const userData = {
        fullName: String(document.getElementById('superModalFullName')?.value || '').trim(),
        location: String(document.getElementById('superModalLocation')?.value || '').trim(),
        email: normalizeEmail(document.getElementById('superModalEmail')?.value),
        department: String(document.getElementById('superModalDepartment')?.value || '').trim(),
        whatsappCode,
        whatsappLocalNumber: whatsappLocalDigits,
        whatsappNumber,
        phone: whatsappNumber || whatsappLocalDigits || '',
        role: String(document.getElementById('superModalRole')?.value || 'uploader').trim(),
        status: String(document.getElementById('superModalStatus')?.value || 'active').trim(),
        updatedAt: serverTimestamp(),
        updatedBy: currentUser?.email || ''
    };

    if (!userData.fullName || !userData.email) {
        showNotification('Full name and email are required', 'error');
        return;
    }

    try {
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }

        await updateDoc(doc(db, 'users', selectedSuperUserId), userData);
        await addDoc(collection(db, 'audit'), {
            action: 'user_updated',
            userId: selectedSuperUserId,
            userEmail: userData.email,
            userFullName: userData.fullName,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        closeSuperUserModal();
        showNotification('User details updated successfully', 'success');
    } catch (error) {
        showNotification('Failed to update user details', 'error');
    } finally {
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.innerHTML = originalHtml;
        }
    }
}

async function getSubmissionsLinkedToAgent(agentId = '') {
    const normalizedAgentId = String(agentId || '').trim();
    if (!normalizedAgentId) return [];

    const linkedByCache = allSubmissions.filter((sub) => String(sub.agentId || '').trim() === normalizedAgentId);
    try {
        const snap = await getDocs(query(collection(db, 'submissions'), where('agentId', '==', normalizedAgentId)));
        const merged = new Map(linkedByCache.map((sub) => [sub.id, sub]));
        snap.docs.forEach((docSnap) => merged.set(docSnap.id, { id: docSnap.id, ...(docSnap.data() || {}) }));
        return Array.from(merged.values());
    } catch (_) {
        return linkedByCache;
    }
}

async function syncAgentSnapshotToSubmissions(agentId = '', agentPayload = {}) {
    const linkedSubmissions = await getSubmissionsLinkedToAgent(agentId);
    if (!linkedSubmissions.length) return 0;

    const chunks = [];
    for (let index = 0; index < linkedSubmissions.length; index += 450) {
        chunks.push(linkedSubmissions.slice(index, index + 450));
    }

    for (const chunk of chunks) {
        const batch = writeBatch(db);
        chunk.forEach((sub) => {
            if (!sub?.id) return;
            batch.update(doc(db, 'submissions', sub.id), {
                agentName: agentPayload.fullName || '',
                agentContactNumber: agentPayload.contactNumber || '',
                agentAccountNumber: agentPayload.accountNumber || '',
                agentAccountBank: agentPayload.accountBank || '',
                agentRecordSyncedAt: serverTimestamp(),
                updatedAt: serverTimestamp(),
                updatedBy: currentUser?.email || ''
            });
        });
        await batch.commit();
    }

    return linkedSubmissions.length;
}

async function saveSuperAgent(e) {
    e.preventDefault();
    if (!selectedSuperAgentId) return showNotification('No agent selected', 'error');

    const saveBtn = document.getElementById('saveSuperAgentModalBtn');
    const originalHtml = saveBtn?.innerHTML || '';
    const fullName = String(document.getElementById('superAgentFullName')?.value || '').trim();
    const contactNumber = String(document.getElementById('superAgentContactNumber')?.value || '').trim();
    const accountNumber = String(document.getElementById('superAgentAccountNumber')?.value || '').trim();
    const accountBank = String(document.getElementById('superAgentAccountBank')?.value || '').trim();
    const status = String(document.getElementById('superAgentStatus')?.value || 'pending').trim().toLowerCase();

    if (!fullName || !contactNumber || !accountNumber || !accountBank) {
        return showNotification('All agent fields are required', 'warning');
    }

    const existingAgent = allAgents.find((item) => item.id === selectedSuperAgentId);
    if (!existingAgent) return showNotification('Agent not found', 'error');

    try {
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving...';
        }

        const agentPayload = {
            fullName,
            contactNumber,
            accountNumber,
            accountBank,
            status,
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        };

        await updateDoc(doc(db, 'agents', selectedSuperAgentId), agentPayload);

        const linkedSubmissionCount = await syncAgentSnapshotToSubmissions(selectedSuperAgentId, agentPayload);

        await addDoc(collection(db, 'audit'), {
            action: 'agent_record_updated_by_super_admin',
            agentId: selectedSuperAgentId,
            agentName: fullName,
            previousAgentName: existingAgent.fullName || '',
            previousContactNumber: existingAgent.contactNumber || '',
            previousAccountNumber: existingAgent.accountNumber || '',
            previousAccountBank: existingAgent.accountBank || '',
            newContactNumber: contactNumber,
            newAccountNumber: accountNumber,
            newAccountBank: accountBank,
            newStatus: status,
            linkedSubmissionCount,
            agentEditSyncEnabled: true,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });

        closeSuperAgentModal();
        showNotification(`Agent record updated successfully. Synced ${linkedSubmissionCount} linked application(s).`, 'success');
    } catch (error) {
        showNotification('Failed to update agent record', 'error');
    } finally {
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.innerHTML = originalHtml;
        }
    }
}

window.saveAdminManager = async (userId) => {
    const roleEl = document.getElementById(`sa-role-${userId}`);
    const statusEl = document.getElementById(`sa-status-${userId}`);
    const role = String(roleEl?.value || '').trim();
    const status = String(statusEl?.value || '').trim();
    if (!role) return showNotification('Role is required', 'error');

    try {
        try {
            await updateDoc(doc(db, 'users', userId), {
                role,
                status,
                updatedAt: serverTimestamp(),
                updatedBy: currentUser?.email || ''
            });
        } catch (error) {
            if (error?.code !== 'permission-denied') throw error;
            await ensureCurrentSuperAdminWritableProfile();
            await updateDoc(doc(db, 'users', userId), {
                role,
                status,
                updatedAt: serverTimestamp(),
                updatedBy: currentUser?.email || ''
            });
        }
        await addDoc(collection(db, 'audit'), {
            action: 'user_management_updated',
            userId,
            newRole: role,
            newStatus: status,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification('User updated successfully', 'success');
    } catch (error) {
        showNotification('Failed to update user', 'error');
    }
};

window.redirectSubmission = async (submissionId) => {
    const reviewer = String(document.getElementById(`rd-reviewer-${submissionId}`)?.value || '').trim().toLowerCase();
    const rsa = String(document.getElementById(`rd-rsa-${submissionId}`)?.value || '').trim().toLowerCase();
    const payment = String(document.getElementById(`rd-payment-${submissionId}`)?.value || '').trim().toLowerCase();
    const reason = String(document.getElementById(`rd-reason-${submissionId}`)?.value || '').trim();

    const prev = allSubmissions.find((s) => s.id === submissionId) || {};
    try {
        await updateDoc(doc(db, 'submissions', submissionId), {
            assignedTo: reviewer || '',
            assignedToRSA: rsa || '',
            assignedToPayment: payment || '',
            rsaAssignedAt: rsa ? serverTimestamp() : null,
            reassignedAt: serverTimestamp(),
            reassignedBy: currentUser?.email || '',
            reassignmentReason: reason
        });
        await addDoc(collection(db, 'audit'), {
            action: 'application_redirected',
            submissionId,
            customerName: prev.customerName || '',
            oldReviewer: prev.assignedTo || '',
            oldRSA: prev.assignedToRSA || '',
            oldPayment: prev.assignedToPayment || '',
            newReviewer: reviewer,
            newRSA: rsa,
            newPayment: payment,
            reason,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification('Application redirected successfully', 'success');
    } catch (error) {
        showNotification('Failed to redirect application', 'error');
    }
};

window.resetRoundRobinCounter = async (counterDocId) => {
    const confirmed = confirm(`Reset ${counterDocId} counter?`);
    if (!confirmed) return;
    try {
        await setDoc(doc(db, 'counters', counterDocId), {
            lastIndex: -1,
            lastDate: '',
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        }, { merge: true });
        await addDoc(collection(db, 'audit'), {
            action: 'round_robin_counter_reset',
            counterDocId,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification(`${counterDocId} reset successful`, 'success');
        renderRoundRobin();
    } catch (error) {
        showNotification('Failed to reset counter', 'error');
    }
};

window.saveSuperSettings = async (triggerButton = null) => {
    const saveBtn = triggerButton || document.getElementById('saveSettingsBtn');
    const originalHtml = saveBtn?.innerHTML || '';
    const maintenanceMode = String(document.getElementById('settingMaintenanceMode')?.value || 'false') === 'true';
    const maintenanceMessage = String(document.getElementById('settingMaintenanceMessage')?.value || '').trim() || getDefaultSystemSettings().maintenanceMessage;
    const commissionRatePercent = Number(document.getElementById('settingCommissionRate')?.value || 0);
    const commissionEffectiveFromValue = String(document.getElementById('settingCommissionEffectiveFrom')?.value || '').trim() || '2026-05-07';
    const maxImageUploadMb = Number(document.getElementById('settingMaxImageUploadMb')?.value || getDefaultSystemSettings().maxImageUploadMb);
    const maxPdfUploadMb = Number(document.getElementById('settingMaxPdfUploadMb')?.value || getDefaultSystemSettings().maxPdfUploadMb);
    const simulateStorageCapFullFailure = document.getElementById('settingSimulateStorageCapFullFailure')?.checked === true;
    const reviewerRoundRobinEnabled = String(document.getElementById('settingReviewerRoundRobinEnabled')?.value || 'true') === 'true';
    const rsaRoundRobinEnabled = String(document.getElementById('settingRsaRoundRobinEnabled')?.value || 'true') === 'true';
    const paymentRoundRobinEnabled = String(document.getElementById('settingPaymentRoundRobinEnabled')?.value || 'true') === 'true';
    const agentEditSyncEnabled = String(document.getElementById('settingAgentEditSyncEnabled')?.value || 'true') === 'true';
    const notificationsEmailEnabled = String(document.getElementById('settingNotificationsEmailEnabled')?.value || 'true') === 'true';
    const notificationsPushEnabled = String(document.getElementById('settingNotificationsPushEnabled')?.value || 'true') === 'true';
    const scheduledReportEmailEnabled = String(document.getElementById('settingScheduledReportEmailEnabled')?.value || 'false') === 'true';
    const scheduledReportSendTime = String(document.getElementById('settingScheduledReportSendTime')?.value || getDefaultSystemSettings().scheduledReportEmail.sendTime || '08:00').trim();
    const scheduledReportSubject = String(document.getElementById('settingScheduledReportSubject')?.value || '').trim() || getDefaultSystemSettings().scheduledReportEmail.subject;
    const scheduledReportRecipients = normalizeEmailList(parseLinesTextarea('settingScheduledReportRecipients'));
    const scheduledReportBody = String(document.getElementById('settingScheduledReportBody')?.value || '').trim() || getDefaultSystemSettings().scheduledReportEmail.body;
    const announcementEnabled = String(document.getElementById('settingAnnouncementEnabled')?.value || 'false') === 'true';
    const announcementTone = String(document.getElementById('settingAnnouncementTone')?.value || 'info').trim() || 'info';
    const announcementSpeed = Number(document.getElementById('settingAnnouncementSpeed')?.value || getDefaultSystemSettings().dashboardAnnouncement.speed || 30);
    const announcementTextColor = String(document.getElementById('settingAnnouncementTextColor')?.value || '').trim();
    const announcementFontSize = Number(document.getElementById('settingAnnouncementFontSize')?.value || getDefaultSystemSettings().dashboardAnnouncement.fontSize || 15);
    const announcementFontStyle = String(document.getElementById('settingAnnouncementFontStyle')?.value || getDefaultSystemSettings().dashboardAnnouncement.fontStyle || 'bold').trim().toLowerCase();
    const announcementFontFamily = String(document.getElementById('settingAnnouncementFontFamily')?.value || getDefaultSystemSettings().dashboardAnnouncement.fontFamily || 'system').trim().toLowerCase();
    const announcementTargetDashboards = Array.from(document.querySelectorAll('.settingAnnouncementTarget:checked'))
        .map((checkbox) => normalizeAnnouncementTarget(checkbox.value))
        .filter(Boolean);
    const announcementMessage = String(document.getElementById('settingAnnouncementMessage')?.value || '').trim();
    const globalReadOnlyMode = String(document.getElementById('settingGlobalReadOnlyMode')?.value || 'false') === 'true';
    const globalReadOnlyMessage = String(document.getElementById('settingGlobalReadOnlyMessage')?.value || '').trim() || getDefaultSystemSettings().globalReadOnlyMessage;
    let defaultRouteMode = String(document.getElementById('settingDefaultRouteMode')?.value || 'normal').trim() || 'normal';
    const fallbackAssignmentMode = String(document.getElementById('settingFallbackAssignmentMode')?.value || 'round_robin').trim() || 'round_robin';
    const agentRegistrationApprovalRequired = String(document.getElementById('settingAgentRegistrationApprovalRequired')?.value || 'true') === 'true';
    const rejectionMinLength = Number(document.getElementById('settingRejectionMinLength')?.value || 0);
    const reviewerRejectRequired = String(document.getElementById('settingReviewerRejectRequired')?.value || 'true') === 'true';
    const rsaRejectRequired = String(document.getElementById('settingRsaRejectRequired')?.value || 'true') === 'true';
    const sessionTimeoutMinutes = Number(document.getElementById('settingSessionTimeoutMinutes')?.value || getDefaultSystemSettings().securityControls.sessionTimeoutMinutes);
    const forceLogoutCountdown = parseForceLogoutDurationInput(
        document.getElementById('settingForceLogoutCountdown')?.value || getDefaultSystemSettings().securityControls.forceLogoutCountdown || '11m'
    );
    const auditRetentionDays = Number(document.getElementById('settingAuditRetentionDays')?.value || getDefaultSystemSettings().auditControls.retentionDays);
    if (!Number.isFinite(commissionRatePercent) || commissionRatePercent < 0) {
        showNotification('Enter a valid commission rate percentage', 'warning');
        return false;
    }
    if (!Number.isFinite(maxImageUploadMb) || maxImageUploadMb <= 0 || !Number.isFinite(maxPdfUploadMb) || maxPdfUploadMb <= 0) {
        showNotification('Upload size limits must be greater than 0', 'warning');
        return false;
    }
    if (!Number.isFinite(sessionTimeoutMinutes) || sessionTimeoutMinutes <= 0) {
        showNotification('Session timeout must be greater than 0', 'warning');
        return false;
    }
    if (!forceLogoutCountdown || forceLogoutDurationToSeconds(forceLogoutCountdown) <= 0) {
        showNotification('Enter a valid force logout countdown like 30s, 10m, or 1h', 'warning');
        return false;
    }
    if (!Number.isFinite(auditRetentionDays) || auditRetentionDays <= 0) {
        showNotification('Audit retention days must be greater than 0', 'warning');
        return false;
    }
    if (!/^\d{2}:\d{2}$/.test(scheduledReportSendTime)) {
        showNotification('Enter a valid report send time', 'warning');
        return false;
    }
    if (scheduledReportEmailEnabled && !scheduledReportRecipients.length) {
        showNotification('Add at least one recipient email for the scheduled report', 'warning');
        return false;
    }
    if (!Number.isFinite(announcementSpeed) || announcementSpeed < 5 || announcementSpeed > 60) {
        showNotification('Announcement speed must be between 5 and 60 seconds', 'warning');
        return false;
    }
    if (announcementTextColor && !/^#[0-9a-f]{6}$/i.test(announcementTextColor)) {
        showNotification('Choose a valid announcement text color', 'warning');
        return false;
    }
    if (!Number.isFinite(announcementFontSize) || announcementFontSize < 12 || announcementFontSize > 28) {
        showNotification('Announcement font size must be between 12 and 28 pixels', 'warning');
        return false;
    }
    if (!['normal', 'bold', 'italic', 'bold_italic'].includes(announcementFontStyle)) {
        showNotification('Choose a valid announcement font style', 'warning');
        return false;
    }
    if (!['system', 'arial', 'trebuchet', 'georgia', 'courier', 'verdana', 'tahoma'].includes(announcementFontFamily)) {
        showNotification('Choose a valid announcement font type', 'warning');
        return false;
    }
    if (announcementEnabled && !announcementTargetDashboards.length) {
        showNotification('Select at least one dashboard for the announcement', 'warning');
        return false;
    }
    const commissionRate = commissionRatePercent / 100;
    const commissionRateEffectiveFrom = `${commissionEffectiveFromValue}T00:00:00+01:00`;
    let workflowLabels;
    let documentRequirementRoles = { ...getDefaultSystemSettings().documentRequirementRoles, ...currentDocumentRequirementRoles };
    let rolePermissions = { ...getDefaultSystemSettings().rolePermissions, ...currentRolePermissions };
    let routingPolicies = { ...getDefaultSystemSettings().routingPolicies, ...currentRoutingPolicies };
    let notificationTemplates = { ...currentNotificationTemplates };
    let houseNumberRules = {};
    workflowLabels = { ...currentWorkflowLabels };
    if (!Object.keys(workflowLabels).length) workflowLabels = { ...getDefaultSystemSettings().workflowLabels };
    const pfaOptions = [...currentPfaOptions];
    const pfaAddresses = Object.fromEntries(
        pfaOptions
            .map((name) => [name, normalizePfaAddressEntry(currentPfaAddresses?.[name])])
            .filter(([, entry]) => entry.address || entry.landmark || entry.state)
    );
    const seenDocumentIds = new Set();
    const documentRequirements = currentDocumentRequirements
        .map((doc, index) => {
            const name = String(doc.name || '').trim();
            const generatedId = slugifyDocumentRequirementId(doc.id || name || `document_${index + 1}`);
            let uniqueId = generatedId || `document_${index + 1}`;
            let counter = 2;
            while (seenDocumentIds.has(uniqueId)) {
                uniqueId = `${generatedId || `document_${index + 1}`}_${counter}`;
                counter += 1;
            }
            seenDocumentIds.add(uniqueId);
            return {
                ...doc,
                id: uniqueId,
                name
            };
        })
        .filter((doc) => doc.name);
    const bulkImportRequiredColumns = parseLinesTextarea('settingBulkImportRequiredColumns');
    const propertyRules = currentPropertyRules
        .map((rule) => ({
            name: String(rule.name || '').trim(),
            min: Number(rule.min || 0),
            max: Number(rule.max || 0),
            value: Number(rule.value || 0),
            fee: Number(rule.fee || 0)
        }))
        .filter((rule) => rule.name && rule.max >= rule.min);
    const normalizedNotificationTemplates = Object.fromEntries(
        Object.entries(notificationTemplates)
            .map(([key, value]) => [key, String(value || '').trim()])
            .filter(([, value]) => value)
    );
    const normalizedHouseNumberRules = {};
    currentHouseNumberRules
        .map((rule) => ({
            propertyType: String(rule.propertyType || '').trim(),
            mode: String(rule.mode || 'alpha_suffix').trim() || 'alpha_suffix',
            prefix: String(rule.prefix || '').trim(),
            startNumber: Number(rule.startNumber || 0),
            startLetter: String(rule.startLetter || '').trim(),
            startPrefix: String(rule.startPrefix || '').trim()
        }))
        .filter((rule) => rule.propertyType)
        .forEach((rule) => {
            normalizedHouseNumberRules[rule.propertyType] = {
                mode: rule.mode,
                prefix: rule.prefix,
                startNumber: rule.startNumber,
                startLetter: rule.startLetter,
                startPrefix: rule.startPrefix
            };
        });
    rolePermissions = Object.fromEntries(
        ROLE_PERMISSION_FIELDS.map(({ key }) => [key, rolePermissions[key] !== false])
    );
    const reviewerReviewAccessEnabled = defaultRouteMode !== 'skip_reviewer' && rolePermissions.reviewerReviewAccessEnabled !== false;
    defaultRouteMode = reviewerReviewAccessEnabled ? 'normal' : 'skip_reviewer';
    rolePermissions = {
        ...rolePermissions,
        reviewerReviewAccessEnabled,
        reviewerCanApprove: reviewerReviewAccessEnabled && rolePermissions.reviewerCanApprove !== false,
        reviewerCanReject: reviewerReviewAccessEnabled && rolePermissions.reviewerCanReject !== false
    };
    documentRequirementRoles = Object.fromEntries(
        DOCUMENT_REQUIREMENT_ROLE_FIELDS.map(({ key }) => [key, documentRequirementRoles[key] !== false])
    );
    routingPolicies = {
        ...routingPolicies,
        defaultRouteMode,
        fallbackAssignmentMode
    };
    houseNumberRules = normalizedHouseNumberRules;
    if (!documentRequirements.length) {
        showNotification('Add at least one document box before saving settings.', 'warning');
        return false;
    }
    try {
        if (saveBtn) {
            saveBtn.disabled = true;
            saveBtn.classList.add('loading');
            saveBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Saving Settings...';
        }
        const existingSnap = await getDoc(doc(db, 'settings', 'system'));
        const existing = existingSnap.exists() ? (existingSnap.data() || {}) : {};
        await setDoc(doc(db, 'settings', 'system'), {
            maintenanceMode,
            maintenanceMessage,
            dashboardAnnouncement: {
                enabled: announcementEnabled,
                tone: announcementTone,
                speed: announcementSpeed,
                textColor: announcementTextColor,
                fontSize: announcementFontSize,
                fontStyle: announcementFontStyle,
                fontFamily: announcementFontFamily,
                targetDashboards: announcementTargetDashboards,
                message: announcementMessage
            },
            globalReadOnlyMode,
            globalReadOnlyMessage,
            commissionRate,
            commissionRateEffectiveFrom,
            maxImageUploadMb,
            maxPdfUploadMb,
            uploadControls: {
                simulateStorageCapFullFailure
            },
            reviewerRoundRobinEnabled,
            rsaRoundRobinEnabled,
            paymentRoundRobinEnabled,
            agentEditSyncEnabled,
            notificationsEmailEnabled,
            notificationsPushEnabled,
            scheduledReportEmail: {
                enabled: scheduledReportEmailEnabled,
                sendTime: scheduledReportSendTime,
                subject: scheduledReportSubject,
                recipients: scheduledReportRecipients,
                body: scheduledReportBody,
                reportDateMode: 'previous_day'
            },
            pfaOptions,
            pfaAddresses,
            documentRequirements,
            documentRequirementRoles,
            rolePermissions,
            routingPolicies,
            workflowLabels,
            rejectionRules: {
                reviewerRequired: reviewerRejectRequired,
                rsaRequired: rsaRejectRequired,
                minLength: Math.max(0, rejectionMinLength)
            },
            agentRegistrationRules: {
                approvalRequired: agentRegistrationApprovalRequired
            },
            bulkImportRules: {
                requiredColumns: bulkImportRequiredColumns
            },
            securityControls: {
                sessionTimeoutMinutes,
                forceLogoutCountdown,
                forceLogoutToken: ''
            },
            notificationTemplates: normalizedNotificationTemplates,
            auditControls: {
                retentionDays: auditRetentionDays
            },
            propertyRules,
            houseNumberRules: normalizedHouseNumberRules,
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        }, { merge: true });
        clearCommissionSettingsCache();
        clearSystemSettingsCache();
        const effectiveFromMs = new Date(commissionRateEffectiveFrom).getTime();
        const submissionsToBackfill = (allSubmissions?.length ? allSubmissions : (await getDocs(collection(db, 'submissions'))).docs.map((snap) => ({ id: snap.id, ...(snap.data() || {}) })))
            .filter((sub) => String(sub?.status || '').toLowerCase() !== 'draft')
            .filter((sub) => !Number.isFinite(Number(sub?.commissionRate)));
        if (submissionsToBackfill.length) {
            const settingsForBackfill = {
                rate: commissionRate,
                effectiveFromIso: commissionRateEffectiveFrom,
                effectiveFromMs
            };
            await Promise.all(submissionsToBackfill.map((sub) => {
                const resolvedRate = resolveSubmissionCommissionRate(sub, settingsForBackfill);
                return updateDoc(doc(db, 'submissions', sub.id), {
                    commissionRate: resolvedRate,
                    commissionRatePercent: Number((resolvedRate * 100).toFixed(4)),
                    commissionRateLabel: formatCommissionRateLabel(resolvedRate),
                    commissionRateEffectiveFrom,
                    commissionRateAssignedAtIso: new Date().toISOString(),
                    updatedAt: serverTimestamp(),
                    updatedBy: currentUser?.email || ''
                });
            }));
        }
        await addDoc(collection(db, 'audit'), {
            action: 'super_admin_settings_updated',
            previousCommissionRate: Number(existing.commissionRate ?? getDefaultCommissionSettings().rate),
            newCommissionRate: commissionRate,
            previousCommissionRateEffectiveFrom: String(existing.commissionRateEffectiveFrom || getDefaultCommissionSettings().effectiveFromIso),
            newCommissionRateEffectiveFrom: commissionRateEffectiveFrom,
            commissionBackfillCount: submissionsToBackfill.length,
            maintenanceMode,
            maintenanceMessage,
            globalReadOnlyMode,
            globalReadOnlyMessage,
            maxImageUploadMb,
            maxPdfUploadMb,
            simulateStorageCapFullFailure,
            reviewerRoundRobinEnabled,
            rsaRoundRobinEnabled,
            paymentRoundRobinEnabled,
            agentEditSyncEnabled,
            notificationsEmailEnabled,
            notificationsPushEnabled,
            scheduledReportEmailEnabled,
            scheduledReportSendTime,
            scheduledReportRecipientCount: scheduledReportRecipients.length,
            announcementEnabled,
            announcementTextColor,
            announcementFontSize,
            announcementFontStyle,
            announcementFontFamily,
            announcementTargetDashboards,
            defaultRouteMode,
            agentRegistrationApprovalRequired,
            rejectionMinLength,
            pfaCount: pfaOptions.length,
            documentRequirementCount: Array.isArray(documentRequirements) ? documentRequirements.length : 0,
            documentRequirementRoles,
            bulkImportColumnCount: bulkImportRequiredColumns.length,
            sessionTimeoutMinutes,
            forceLogoutCountdown,
            auditRetentionDays,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        settingsFormDirty = false;
        settingsFormLoaded = true;
        showNotification('System settings saved successfully.', 'success');
        return true;
    } catch (error) {
        showNotification('Failed to save settings', 'error');
        return false;
    } finally {
        if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.classList.remove('loading');
            saveBtn.innerHTML = originalHtml;
        }
    }
};

window.rememberApplicationAgentSelection = (submissionId, agentId) => {
    const normalizedSubmissionId = String(submissionId || '').trim();
    const normalizedAgentId = String(agentId || '').trim();
    if (!normalizedSubmissionId) return;
    if (normalizedAgentId) {
        pendingApplicationAgentSelections.set(normalizedSubmissionId, normalizedAgentId);
    } else {
        pendingApplicationAgentSelections.delete(normalizedSubmissionId);
    }
};

window.rememberApplicationAgentRerouteSelection = (submissionId, agentId) => {
    const normalizedSubmissionId = String(submissionId || '').trim();
    const normalizedAgentId = String(agentId || '').trim();
    if (!normalizedSubmissionId) return;
    if (normalizedAgentId) {
        pendingApplicationAgentRerouteSelections.set(normalizedSubmissionId, normalizedAgentId);
    } else {
        pendingApplicationAgentRerouteSelections.delete(normalizedSubmissionId);
    }
};

window.assignApplicationAgent = async (submissionId) => {
    const submission = allSubmissions.find((item) => item.id === submissionId);
    if (!submission) return showNotification('Submission not found', 'error');

    const select = document.getElementById(`sa-app-agent-${submissionId}`);
    const agentId = String(select?.value || pendingApplicationAgentSelections.get(submissionId) || '').trim();
    if (!agentId) return showNotification('Select an agent first', 'warning');

    const allowedAgents = getUploaderOwnedApprovedAgents(submission.uploadedBy);
    const selectedAgent = allowedAgents.find((agent) => agent.id === agentId);
    if (!selectedAgent) {
        showNotification('Selected agent is not registered by this uploader', 'error');
        return;
    }

    try {
        await updateDoc(doc(db, 'submissions', submissionId), {
            agentId: selectedAgent.id,
            agentName: selectedAgent.fullName || '',
            agentContactNumber: selectedAgent.contactNumber || '',
            agentAccountNumber: selectedAgent.accountNumber || '',
            agentAccountBank: selectedAgent.accountBank || '',
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        });
        await addDoc(collection(db, 'audit'), {
            action: 'submission_agent_attached_by_super_admin',
            submissionId,
            customerName: submission.customerName || '',
            uploaderEmail: submission.uploadedBy || '',
            agentId: selectedAgent.id,
            agentName: selectedAgent.fullName || '',
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        pendingApplicationAgentSelections.delete(submissionId);
        showNotification('Application agent updated successfully', 'success');
    } catch (error) {
        showNotification('Failed to update application agent', 'error');
    }
};

window.rerouteApplicationAgent = async (submissionId) => {
    const submission = allSubmissions.find((item) => item.id === submissionId);
    if (!submission) return showNotification('Submission not found', 'error');

    const currentAgentId = String(submission.agentId || '').trim();
    if (!currentAgentId) return showNotification('This application has no linked agent to re-route', 'warning');

    const select = document.getElementById(`sa-reroute-agent-${submissionId}`);
    const agentId = String(select?.value || pendingApplicationAgentRerouteSelections.get(submissionId) || '').trim();
    if (!agentId) return showNotification('Select a replacement agent first', 'warning');
    if (agentId === currentAgentId) return showNotification('Select a different agent to re-route this application', 'warning');

    const allowedAgents = getUploaderOwnedApprovedAgents(submission.uploadedBy);
    const selectedAgent = allowedAgents.find((agent) => String(agent.id || '').trim() === agentId);
    if (!selectedAgent) {
        showNotification('Selected agent is not registered by this uploader', 'error');
        return;
    }

    const currentAgentName = getApplicationLinkedAgentLabel(submission);
    const nextAgentName = String(selectedAgent.fullName || '').trim() || 'Selected Agent';
    const confirmed = window.confirm(`Re-route ${submission.customerName || 'this application'} from ${currentAgentName} to ${nextAgentName}?`);
    if (!confirmed) return;

    try {
        await updateDoc(doc(db, 'submissions', submissionId), {
            agentId: selectedAgent.id,
            agentName: selectedAgent.fullName || '',
            agentContactNumber: selectedAgent.contactNumber || '',
            agentAccountNumber: selectedAgent.accountNumber || '',
            agentAccountBank: selectedAgent.accountBank || '',
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        });
        await addDoc(collection(db, 'audit'), {
            action: 'submission_agent_rerouted_by_super_admin',
            submissionId,
            customerName: submission.customerName || '',
            uploaderEmail: submission.uploadedBy || '',
            previousAgentId: currentAgentId,
            previousAgentName: currentAgentName,
            nextAgentId: selectedAgent.id,
            nextAgentName: selectedAgent.fullName || '',
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        pendingApplicationAgentRerouteSelections.delete(submissionId);
        showNotification('Application re-routed successfully', 'success');
    } catch (error) {
        showNotification('Failed to re-route application agent', 'error');
    }
};

window.clearAppCacheForAllUsers = async () => {
    const confirmed = await openClearCacheConfirmModal();
    if (!confirmed) return;

    const cacheClearToken = new Date().toISOString();
    const clearBtn = document.getElementById('clearAppCacheBtn');
    const originalHtml = clearBtn?.innerHTML || '';
    try {
        if (clearBtn) {
            clearBtn.disabled = true;
            clearBtn.classList.add('loading');
            clearBtn.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Clearing Cache...';
        }

        await setDoc(doc(db, 'settings', 'system'), {
            cacheClearToken,
            cacheClearRequestedAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        }, { merge: true });
        clearSystemSettingsCache();

        await addDoc(collection(db, 'audit'), {
            action: 'app_cache_clear_requested',
            cacheClearToken,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });

        showNotification('Cache clear sent. Open dashboards will refresh shortly.', 'success');
    } catch (error) {
        showNotification('Failed to trigger cache clear', 'error');
    } finally {
        if (clearBtn) {
            clearBtn.disabled = false;
            clearBtn.classList.remove('loading');
            clearBtn.innerHTML = originalHtml;
        }
    }
};

window.forceLogoutAllUsers = async () => {
    try {
        const currentSettings = await getSystemSettings(db, { force: true });
        const countdownSetting = parseForceLogoutDurationInput(currentSettings.securityControls?.forceLogoutCountdown || getDefaultSystemSettings().securityControls.forceLogoutCountdown || '11m');
        const countdownLabel = describeForceLogoutDuration(countdownSetting);
        const confirmed = confirm(`Force logout all signed-in users?\n\nThey will first see a warning and can finish current work before automatic logout in ${countdownLabel}.`);
        if (!confirmed) return;

        const securityControls = {
            ...(currentSettings.securityControls || {}),
            forceLogoutToken: new Date().toISOString()
        };
        const refreshToken = `${Date.now()}`;
        await setDoc(doc(db, 'settings', 'system'), {
            securityControls,
            cacheClearToken: refreshToken,
            updatedAt: serverTimestamp(),
            updatedBy: currentUser?.email || ''
        }, { merge: true });
        clearSystemSettingsCache();
        await addDoc(collection(db, 'audit'), {
            action: 'force_logout_all_users',
            countdown: countdownSetting,
            performedBy: currentUser?.email || '',
            timestamp: serverTimestamp()
        });
        showNotification(`Force logout notice sent successfully. Open dashboards will refresh and automatic logout will happen in ${countdownLabel}.`, 'success');
    } catch (_) {
        showNotification('Failed to send force logout signal', 'error');
    }
};

window.exportAuditCsv = () => {
    try {
        const rows = [
            ['Timestamp', 'Action', 'Performed By', 'Details'],
            ...allAudits.map((entry) => [
                formatDate(entry.timestamp),
                String(entry.action || ''),
                String(entry.performedBy || entry.userEmail || ''),
                JSON.stringify(entry)
            ])
        ];
        const csv = rows.map((row) => row.map((cell) => `"${String(cell ?? '').replace(/"/g, '""')}"`).join(',')).join('\n');
        const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
        const url = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = url;
        link.download = `cmbank_audit_export_${Date.now()}.csv`;
        link.click();
        URL.revokeObjectURL(url);
        showNotification('Audit CSV exported', 'success');
    } catch (_) {
        showNotification('Failed to export audit CSV', 'error');
    }
};

window.signOutUser = async () => {
    await performAppLogout({
        auth,
        beforeSignOut: async () => {
            const userId = currentUserData?.id || currentUser?.uid || '';
            if (userId) {
                await updateDoc(doc(db, 'users', userId), {
                    isOnline: false,
                    lastSeenAt: serverTimestamp(),
                    lastLogoutAt: serverTimestamp()
                }).catch(() => {});
            }
        }
    });
};

function setupRealtimeData() {
    ensureRealtimeDataForTab('global');
}

function ensureRealtimeDataForTab(tabId) {
    const needsUsers = ['admins', 'settings', 'security', 'round-robin', 'application-controls', 'transfer', 'backdate-report', 'agents', 'routing-rules'].includes(tabId);
    if (needsUsers) {
        startUsersListener();
    } else {
        stopUsersListener();
    }
    const needsFullSubmissions = ['settings', 'round-robin', 'application-controls', 'transfer', 'backdate-report'].includes(tabId);
    if (needsFullSubmissions) {
        startSubmissionsListener();
        stopGlobalSubmissionsListener();
    } else if (tabId === 'global') {
        stopSubmissionsListener();
        startGlobalSubmissionsListener();
    } else {
        stopSubmissionsListener();
        stopGlobalSubmissionsListener();
    }
    if (tabId === 'audit') startAuditsListener();
    if (tabId === 'backdate-report') startAuditsListener();
    if (tabId === 'routing-rules') startRoutingRulesListener();
    if (tabId === 'agents') startAgentsListener();
}

function startUsersListener() {
    if (usersListenerStarted) return;
    usersListenerStarted = true;
    usersUnsubscribe = onSnapshot(query(collection(db, 'users')), (snap) => {
        allUsers = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        refreshScheduledReportRecipientPicker();
        updateNavigationCounts();
        renderCurrentTab();
        if (currentTab !== 'global') renderGlobalView();
    });
}

function stopUsersListener() {
    if (usersUnsubscribe) {
        try { usersUnsubscribe(); } catch (_) {}
    }
    usersUnsubscribe = null;
    usersListenerStarted = false;
}

function startSubmissionsListener() {
    if (submissionsListenerStarted) return;
    submissionsListenerStarted = true;
    globalSubmissionStats = null;
    submissionsUnsubscribe = onSnapshot(query(collection(db, 'submissions'), orderBy('uploadedAt', 'desc')), (snap) => {
        allSubmissions = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        updateNavigationCounts();
        renderCurrentTab();
        if (currentTab !== 'global') renderGlobalView();
    }, () => showNotification('Failed to load submissions', 'error'));
}

function stopSubmissionsListener() {
    if (submissionsUnsubscribe) {
        try { submissionsUnsubscribe(); } catch (_) {}
    }
    submissionsUnsubscribe = null;
    submissionsListenerStarted = false;
}

function startGlobalSubmissionsListener() {
    if (globalSubmissionsUnsubscribe) return;
    const recentQuery = query(collection(db, 'submissions'), orderBy('uploadedAt', 'desc'), limit(200));
    globalSubmissionsUnsubscribe = onSnapshot(recentQuery, (snap) => {
        allSubmissions = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        updateNavigationCounts();
        renderCurrentTab();
    }, () => showNotification('Failed to load recent submissions', 'error'));

    const statuses = ['pending', 'processing_to_pfa', 'approved', 'rejected', 'sent_to_pfa', 'paid', 'cleared'];
    Promise.all([
        getCountFromServer(collection(db, 'submissions')),
        getCountFromServer(collection(db, 'users')),
        ...statuses.map((status) => getCountFromServer(query(
            collection(db, 'submissions'),
            where('status', '==', status)
        )))
    ]).then(([total, usersTotal, ...counts]) => {
        globalUsersCount = usersTotal.data().count;
        globalSubmissionStats = {
            total: total.data().count,
            byStatus: Object.fromEntries(statuses.map((status, index) => [status, counts[index].data().count]))
        };
        globalSubmissionStats.paid = globalSubmissionStats.byStatus.paid || 0;
        globalSubmissionStats.pending = globalSubmissionStats.byStatus.pending || 0;
        updateNavigationCounts();
        if (currentTab === 'global') renderGlobalView();
    }).catch(() => {
        // The recent snapshot remains usable if aggregation counts are unavailable.
    });
}

function stopGlobalSubmissionsListener() {
    if (globalSubmissionsUnsubscribe) {
        try { globalSubmissionsUnsubscribe(); } catch (_) {}
    }
    globalSubmissionsUnsubscribe = null;
    globalSubmissionStats = null;
}

function startAuditsListener() {
    if (auditsListenerStarted) return;
    auditsListenerStarted = true;
    onSnapshot(query(collection(db, 'audit'), orderBy('timestamp', 'desc'), limit(200)), (snap) => {
        allAudits = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        updateNavigationCounts();
        if (currentTab === 'audit') renderAudit();
        if (currentTab === 'backdate-report') renderBackdateReport();
    });
}

function startRoutingRulesListener() {
    if (routingRulesListenerStarted) return;
    routingRulesListenerStarted = true;
    onSnapshot(query(collection(db, 'uploaderRoutingRules')), (snap) => {
        allRoutingRules = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        updateNavigationCounts();
        if (currentTab === 'routing-rules') renderRoutingRules();
    });
}

function startAgentsListener() {
    if (agentsListenerStarted) return;
    agentsListenerStarted = true;
    getDocs(query(collection(db, 'agents'))).then((snap) => {
        allAgents = snap.docs.map((d) => ({ id: d.id, ...d.data() }));
        if (currentTab === 'agents') renderCurrentTab();
    }).catch(() => {
        showNotification('Failed to load agents', 'error');
    });
}

document.querySelectorAll('.nav-item[data-tab]').forEach((item) => {
    item.addEventListener('click', (e) => {
        e.preventDefault();
        switchTab(item.dataset.tab);
    });
});

document.getElementById('transferFromUser')?.addEventListener('change', () => {
    selectedTransferSubmissionIds.clear();
    renderTransferApplications();
});
document.getElementById('transferMode')?.addEventListener('change', () => {
    selectedTransferSubmissionIds.clear();
    renderTransferApplications();
});
document.getElementById('transferFromUserSearch')?.addEventListener('input', () => handleTransferUserLookupInput('from'));
document.getElementById('transferFromUserSearch')?.addEventListener('change', () => cleanTransferUserLookupInput('from'));
document.getElementById('transferFromUserSearch')?.addEventListener('blur', () => cleanTransferUserLookupInput('from'));
document.getElementById('transferToUserSearch')?.addEventListener('input', () => handleTransferUserLookupInput('to'));
document.getElementById('transferToUserSearch')?.addEventListener('change', () => cleanTransferUserLookupInput('to'));
document.getElementById('transferToUserSearch')?.addEventListener('blur', () => cleanTransferUserLookupInput('to'));
document.getElementById('transferToUser')?.addEventListener('change', renderTransferApplications);
document.getElementById('transferApplicationSearch')?.addEventListener('input', renderTransferApplications);
document.getElementById('transferRefreshBtn')?.addEventListener('click', () => {
    renderTransferApplications();
    showNotification('Transfer list refreshed.', 'success');
});
document.getElementById('transferClearSelectionBtn')?.addEventListener('click', () => {
    selectedTransferSubmissionIds.clear();
    renderTransferApplications();
});
document.getElementById('transferSelectAllBtn')?.addEventListener('click', () => {
    getTransferFilteredSubmissions().forEach((sub) => selectedTransferSubmissionIds.add(sub.id));
    renderTransferApplications();
});
document.getElementById('transferSelectAllCheckbox')?.addEventListener('change', (event) => {
    const rows = getTransferFilteredSubmissions();
    if (event.target.checked) {
        rows.forEach((sub) => selectedTransferSubmissionIds.add(sub.id));
    } else {
        rows.forEach((sub) => selectedTransferSubmissionIds.delete(sub.id));
    }
    renderTransferApplications();
});
document.getElementById('transferApplicationsTableBody')?.addEventListener('change', (event) => {
    const checkbox = event.target?.closest?.('.transfer-row-check');
    if (!checkbox) return;
    const id = String(checkbox.dataset.id || '');
    if (!id) return;
    if (checkbox.checked) selectedTransferSubmissionIds.add(id);
    else selectedTransferSubmissionIds.delete(id);
    renderTransferApplications();
});
document.getElementById('transferApplicationsTableBody')?.addEventListener('click', (event) => {
    const button = event.target?.closest?.('.transfer-row-btn');
    if (!button) return;
    const id = String(button.dataset.id || '');
    if (!id) return;
    transferSingleApplication(id);
});
document.getElementById('transferSelectedApplicationsBtn')?.addEventListener('click', transferSelectedApplications);
document.getElementById('closeTransferConfirmModalBtn')?.addEventListener('click', () => closeTransferConfirmModal(false));
document.getElementById('cancelTransferConfirmBtn')?.addEventListener('click', () => closeTransferConfirmModal(false));
document.getElementById('confirmTransferConfirmBtn')?.addEventListener('click', () => closeTransferConfirmModal(true));
document.getElementById('transferConfirmModal')?.addEventListener('click', (event) => {
    if (event.target === event.currentTarget) closeTransferConfirmModal(false);
});

document.getElementById('settingsTab')?.addEventListener('input', () => {
    if (settingsFormLoaded) settingsFormDirty = true;
});
document.getElementById('settingsTab')?.addEventListener('change', () => {
    if (settingsFormLoaded) settingsFormDirty = true;
});
settingsSectionModal?.addEventListener('input', () => {
    if (settingsFormLoaded) settingsFormDirty = true;
});
settingsSectionModal?.addEventListener('change', () => {
    if (settingsFormLoaded) settingsFormDirty = true;
});

document.getElementById('closeBackdateSearchModalBtn')?.addEventListener('click', closeBackdateSearchModal);
document.getElementById('cancelBackdateSearchModalBtn')?.addEventListener('click', closeBackdateSearchModal);
document.getElementById('searchBackdatePenBtn')?.addEventListener('click', searchBackdatePenNumber);
document.getElementById('backdatePenInput')?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
        event.preventDefault();
        searchBackdatePenNumber();
    }
});
document.getElementById('closeBackdateEditorModalBtn')?.addEventListener('click', closeBackdateEditorModal);
document.getElementById('cancelBackdateEditorModalBtn')?.addEventListener('click', closeBackdateEditorModal);
document.getElementById('saveBackdateChangesBtn')?.addEventListener('click', saveBackdateChanges);
document.getElementById('closeCustomerEditSearchModalBtn')?.addEventListener('click', closeCustomerEditSearchModal);
document.getElementById('cancelCustomerEditSearchModalBtn')?.addEventListener('click', closeCustomerEditSearchModal);
document.getElementById('searchCustomerEditPenBtn')?.addEventListener('click', searchCustomerEditPenNumber);
document.getElementById('customerEditPenInput')?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
        event.preventDefault();
        searchCustomerEditPenNumber();
    }
});
document.getElementById('closeCustomerEditModalBtn')?.addEventListener('click', closeCustomerEditModal);
document.getElementById('cancelCustomerEditModalBtn')?.addEventListener('click', closeCustomerEditModal);
document.getElementById('saveCustomerEditBtn')?.addEventListener('click', saveCustomerEditDetails);
document.getElementById('closeMarkPaidSearchModalBtn')?.addEventListener('click', closeMarkPaidSearchModal);
document.getElementById('cancelMarkPaidSearchModalBtn')?.addEventListener('click', closeMarkPaidSearchModal);
document.getElementById('searchMarkPaidPenBtn')?.addEventListener('click', searchMarkPaidPenNumber);
document.getElementById('markPaidPenInput')?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
        event.preventDefault();
        searchMarkPaidPenNumber();
    }
});
document.getElementById('closeMarkPaidModalBtn')?.addEventListener('click', closeMarkPaidModal);
document.getElementById('cancelMarkPaidModalBtn')?.addEventListener('click', closeMarkPaidModal);
document.getElementById('confirmMarkPaidBtn')?.addEventListener('click', saveMarkPaidFromSuperAdmin);
document.getElementById('closeStatusChangeSearchModalBtn')?.addEventListener('click', closeStatusChangeSearchModal);
document.getElementById('cancelStatusChangeSearchModalBtn')?.addEventListener('click', closeStatusChangeSearchModal);
document.getElementById('searchStatusChangePenBtn')?.addEventListener('click', searchStatusChangePenNumber);
document.getElementById('statusChangePenInput')?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
        event.preventDefault();
        searchStatusChangePenNumber();
    }
});
document.getElementById('statusChangeTargetStatus')?.addEventListener('change', updateStatusChangeNotice);
document.getElementById('closeStatusChangeModalBtn')?.addEventListener('click', closeStatusChangeModal);
document.getElementById('cancelStatusChangeModalBtn')?.addEventListener('click', closeStatusChangeModal);
document.getElementById('confirmStatusChangeBtn')?.addEventListener('click', saveApplicationStatusChange);
document.getElementById('closeStageRerouteSearchModalBtn')?.addEventListener('click', closeStageRerouteSearchModal);
document.getElementById('cancelStageRerouteSearchModalBtn')?.addEventListener('click', closeStageRerouteSearchModal);
document.getElementById('searchStageReroutePenBtn')?.addEventListener('click', searchStageReroutePenNumber);
document.getElementById('stageReroutePenInput')?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
        event.preventDefault();
        searchStageReroutePenNumber();
    }
});
document.getElementById('closeStageRerouteModalBtn')?.addEventListener('click', closeStageRerouteModal);
document.getElementById('cancelStageRerouteModalBtn')?.addEventListener('click', closeStageRerouteModal);
document.getElementById('confirmStageRerouteBtn')?.addEventListener('click', saveStageReroute);
document.getElementById('closeStageRerouteConfirmModalBtn')?.addEventListener('click', () => closeStageRerouteConfirmModal(false));
document.getElementById('cancelStageRerouteConfirmBtn')?.addEventListener('click', () => closeStageRerouteConfirmModal(false));
document.getElementById('confirmStageRerouteConfirmBtn')?.addEventListener('click', () => closeStageRerouteConfirmModal(true));
document.getElementById('viewBackdateReportBtn')?.addEventListener('click', renderBackdateReport);
document.getElementById('downloadBackdateReportBtn')?.addEventListener('click', downloadBackdateReportWorkbook);
document.getElementById('backdateReportSearch')?.addEventListener('input', renderBackdateReport);
document.getElementById('backdateReportStartDate')?.addEventListener('change', renderBackdateReport);
document.getElementById('backdateReportEndDate')?.addEventListener('change', renderBackdateReport);

document.getElementById('superUserSearch')?.addEventListener('input', renderAdminManagement);
document.getElementById('superUserRoleFilter')?.addEventListener('change', renderAdminManagement);
document.getElementById('superUserStatusFilter')?.addEventListener('change', renderAdminManagement);
document.getElementById('superUserOnlineFilter')?.addEventListener('change', renderAdminManagement);
document.getElementById('routingRulesSearch')?.addEventListener('input', () => {
    if (currentTab === 'routing-rules') renderRoutingRules();
});
document.getElementById('refreshScheduledReportLogsInlineBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('refreshScheduledReportLogsInlineBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Refreshing...';
        }
        await renderScheduledReportLogs(true);
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('refreshScheduledReportLogsModalBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('refreshScheduledReportLogsModalBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Refreshing...';
        }
        await renderScheduledReportLogs(true);
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('clearAppCacheBtn')?.addEventListener('click', () => {
    window.clearAppCacheForAllUsers?.();
});
document.getElementById('forceLogoutAllUsersBtn')?.addEventListener('click', () => {
    window.forceLogoutAllUsers?.();
});
document.getElementById('exportAuditCsvBtn')?.addEventListener('click', () => {
    window.exportAuditCsv?.();
});
document.getElementById('previewScheduledReportBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('previewScheduledReportBtn');
    const originalHtml = button?.innerHTML || '';
    const reportDateInput = document.getElementById('scheduledReportDownloadDate');
    let reportDate = String(reportDateInput?.value || '').trim();
    try {
        if (!reportDate) {
            reportDate = getPreviousScheduledReportDateKey();
            if (reportDateInput) reportDateInput.value = reportDate;
        }
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Preparing...';
        }
        const report = buildDailyReportDefinition(reportDate);
        if (!report) {
            showNotification('Choose a report date first.', 'warning');
            return;
        }
        currentScheduledReportPreview = report;
        renderScheduledReportPreviewTab(report.activeTab || report.sheets[0]?.id || 'uploader');
        openScheduledReportPreviewModal();
    } catch (_) {
        showNotification('Failed to prepare daily report preview.', 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('previewOutstandingReportBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('previewOutstandingReportBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Preparing...';
        }
        const selection = buildOutstandingDownloadSelection();
        const report = buildOutstandingReportDefinition(selection.reportOptions);
        if (!report) {
            showNotification('Choose a valid outstanding report date first.', 'warning');
            return;
        }
        currentScheduledReportPreview = report;
        renderScheduledReportPreviewTab(report.activeTab || report.sheets[0]?.id || 'uploader');
        openScheduledReportPreviewModal();
    } catch (error) {
        const message = String(error?.message || 'Failed to prepare outstanding report preview.');
        console.error('Outstanding report preview failed:', error);
        showNotification(message, 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('sendOutstandingReportBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('sendOutstandingReportBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        const selection = buildOutstandingDownloadSelection();
        const report = buildOutstandingReportDefinition(selection.reportOptions);
        if (!report) {
            showNotification('Choose a valid outstanding report date first.', 'warning');
            return;
        }
        setOutstandingReportDownloadStatus(`Preparing to send ${selection.label}...`, 'info');
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sending...';
        }
        await sendPrebuiltScheduledWorkbook({
            report,
            reportLabel: selection.label,
            setStatus: setOutstandingReportDownloadStatus,
            successMessage: 'Outstanding report sent successfully.',
            busyMessage: `Sending ${selection.label} to configured scheduled report recipients...`
        });
        showNotification('Outstanding report sent successfully.', 'success');
    } catch (error) {
        const message = String(error?.name === 'AbortError' ? 'Timed out while sending the outstanding report.' : (error?.message || 'Failed to send outstanding report.'));
        setOutstandingReportDownloadStatus(message, 'error');
        showNotification(message, 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('downloadScheduledReportFromModalBtn')?.addEventListener('click', async () => {
    try {
        await downloadDailyReportWorkbook(currentScheduledReportPreview);
    } catch (_) {
        showNotification('Failed to download daily report workbook.', 'error');
    }
});
document.getElementById('closeScheduledReportPreviewModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportPreviewModal();
});
document.getElementById('cancelScheduledReportPreviewModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportPreviewModal();
});
document.getElementById('scheduledReportPreviewModal')?.addEventListener('click', (event) => {
    if (event.target?.id === 'scheduledReportPreviewModal') {
        event.stopPropagation();
        closeScheduledReportPreviewModal();
    }
});
document.getElementById('scheduledReportRecipientSearch')?.addEventListener('input', (event) => {
    renderScheduledReportAvailableUsers(event.target?.value || '');
});
document.getElementById('addScheduledReportRecipientsBtn')?.addEventListener('click', () => {
    const select = document.getElementById('scheduledReportAvailableUsers');
    if (!select) return;
    const selectedEmails = Array.from(select.selectedOptions || [])
        .map((option) => normalizeEmail(option.value))
        .filter(Boolean);
    if (!selectedEmails.length) {
        showNotification('Select at least one user email to add.', 'warning');
        return;
    }
    addScheduledReportRecipients(selectedEmails);
});
document.getElementById('addAllScheduledReportRecipientsBtn')?.addEventListener('click', () => {
    const searchInput = document.getElementById('scheduledReportRecipientSearch');
    const emails = getScheduledReportSelectableUsers(searchInput?.value || '')
        .map((user) => normalizeEmail(user?.email))
        .filter(Boolean);
    if (!emails.length) {
        showNotification('No user emails available to add.', 'warning');
        return;
    }
    addScheduledReportRecipients(emails);
});
document.getElementById('settingScheduledReportRecipients')?.addEventListener('input', () => {
    refreshScheduledReportRecipientPicker();
});
document.getElementById('sendCustomScheduledReportBtn')?.addEventListener('click', () => {
    openScheduledReportSendModal();
});
document.getElementById('scheduledReportSendDailyTabBtn')?.addEventListener('click', () => {
    currentScheduledReportSendTab = 'daily';
    renderScheduledReportSendTabState();
});
document.getElementById('scheduledReportSendOutstandingTabBtn')?.addEventListener('click', () => {
    currentScheduledReportSendTab = 'outstanding';
    renderScheduledReportSendTabState();
});
document.getElementById('scheduledReportDownloadDailyTabBtn')?.addEventListener('click', () => {
    currentScheduledReportDownloadTab = 'daily';
    renderScheduledReportDownloadTabState();
});
document.getElementById('scheduledReportDownloadOutstandingTabBtn')?.addEventListener('click', () => {
    currentScheduledReportDownloadTab = 'outstanding';
    renderScheduledReportDownloadTabState();
});
document.getElementById('openScheduledReportLogsModalBtn')?.addEventListener('click', () => {
    openScheduledReportLogsModal();
});
document.getElementById('scheduledReportSendMode')?.addEventListener('change', () => {
    updateScheduledReportSendModeVisibility();
});
document.getElementById('scheduledOutstandingSendMode')?.addEventListener('change', () => {
    updateOutstandingReportSendModeVisibility();
});
document.getElementById('scheduledOutstandingDownloadMode')?.addEventListener('change', () => {
    updateOutstandingReportDownloadModeVisibility();
});
document.getElementById('closeScheduledReportSendModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportSendModal();
});
document.getElementById('cancelScheduledReportSendModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportSendModal();
});
document.getElementById('scheduledReportSendModal')?.addEventListener('click', (event) => {
    if (event.target?.id === 'scheduledReportSendModal') {
        event.stopPropagation();
        closeScheduledReportSendModal();
    }
});
document.getElementById('closeScheduledReportLogsModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportLogsModal();
});
document.getElementById('cancelScheduledReportLogsModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportLogsModal();
});
document.getElementById('scheduledReportLogsModal')?.addEventListener('click', (event) => {
    if (event.target?.id === 'scheduledReportLogsModal') {
        event.stopPropagation();
        closeScheduledReportLogsModal();
    }
});
document.getElementById('closeScheduledReportConfirmModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportConfirmModal(false);
});
document.getElementById('cancelScheduledReportConfirmModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportConfirmModal(false);
});
document.getElementById('confirmScheduledReportConfirmModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeScheduledReportConfirmModal(true);
});
document.getElementById('scheduledReportConfirmModal')?.addEventListener('click', (event) => {
    if (event.target?.id === 'scheduledReportConfirmModal') {
        event.stopPropagation();
        closeScheduledReportConfirmModal(false);
    }
});
document.getElementById('checkScheduledReportStatusBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('checkScheduledReportStatusBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        setScheduledReportSendStatus('Checking scheduled report sender...', 'info');
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Checking...';
        }
        const status = await getScheduledReportBackendStatus();
        if (status.enabled !== true) {
            setScheduledReportSendStatus('Scheduled report sender is reachable, but daily report email is disabled in settings.', 'warning', describeScheduledReportStatus(status), status);
            return;
        }
        if (!Array.isArray(status.recipients) || !status.recipients.length) {
            setScheduledReportSendStatus('Scheduled report sender is reachable, but no recipients are configured.', 'warning', describeScheduledReportStatus(status), status);
            return;
        }
        setScheduledReportSendStatus('Scheduled report sender is connected and ready.', 'success', describeScheduledReportStatus(status), status);
    } catch (error) {
        const message = String(error?.name === 'AbortError' ? 'Timed out while checking sender status.' : (error?.message || 'Failed to check sender status.'));
        setScheduledReportSendStatus(message, 'error');
        showNotification(message, 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('confirmScheduledReportSendBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('confirmScheduledReportSendBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        const selection = buildManualScheduledReportPayload();
        setScheduledReportSendModalStatus('Running checks before sending the selected report...', 'info');
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sending...';
        }
        await sendSelectedScheduledReport(selection, {
            setStatus: setScheduledReportSendModalStatus,
            successMessage: 'Selected report sent successfully.'
        });
        showNotification('Custom report email sent successfully.', 'success');
    } catch (error) {
        const message = String(error?.name === 'AbortError' ? 'Timed out while sending the selected report.' : (error?.message || 'Failed to send selected report.'));
        setScheduledReportSendModalStatus(message, 'error');
        showNotification(message, 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('sendScheduledReportNowBtn')?.addEventListener('click', async () => {
    const button = document.getElementById('sendScheduledReportNowBtn');
    const originalHtml = button?.innerHTML || '';
    try {
        setScheduledReportSendStatus('Running preflight checks before sending previous day report...', 'info');
        const status = await getScheduledReportBackendStatus();
        if (status.enabled !== true) {
            const message = 'Scheduled report email is disabled in settings.';
            setScheduledReportSendStatus(message, 'warning', describeScheduledReportStatus(status), status);
            showNotification(message, 'warning');
            return;
        }
        if (!Array.isArray(status.recipients) || !status.recipients.length) {
            const message = 'No scheduled report recipients are configured.';
            setScheduledReportSendStatus(message, 'warning', describeScheduledReportStatus(status), status);
            showNotification(message, 'warning');
            return;
        }
        const apiBaseUrl = getEmailApiBaseUrl();
        if (!apiBaseUrl) {
            throw new Error('Scheduled report sender backend URL is not configured.');
        }
        if (!currentUser) {
            throw new Error('You must be signed in to trigger the scheduled report.');
        }
        if (button) {
            button.disabled = true;
            button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Sending...';
        }
        setScheduledReportSendStatus('Sending previous day report now...', 'info', describeScheduledReportStatus(status), status);
        const idToken = await currentUser.getIdToken(true);
        let forceResend = false;
        let requestResult = await fetchJsonWithTimeout(`${apiBaseUrl}/api/scheduled-report/send-now`, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${idToken}`
            },
            body: JSON.stringify({})
        }, 60000);
        if (requestResult.response.status === 409 || String(requestResult.data?.error || '').trim() === 'already-sent') {
            if (button) {
                button.disabled = false;
                button.innerHTML = originalHtml;
            }
            const confirmed = await openScheduledReportConfirmModal({
                title: 'Report Already Sent',
                heroTitle: 'Previous day report was already sent',
                message: 'Previous day report has already been sent. Do you still want to resend it?',
                note: 'Continuing will resend the previous day report to the configured recipient list.',
                confirmLabel: 'Resend Report'
            });
            if (!confirmed) {
                setScheduledReportSendStatus('Manual resend cancelled. The previous day report had already been sent earlier.', 'info', describeScheduledReportStatus(status), status);
                showNotification('Scheduled report resend cancelled.', 'info');
                return;
            }
            forceResend = true;
            if (button) {
                button.disabled = true;
                button.innerHTML = '<i class="fas fa-spinner fa-spin"></i> Resending...';
            }
            setScheduledReportSendStatus('Resending previous day report on your confirmation...', 'warning', describeScheduledReportStatus(status), status);
            requestResult = await fetchJsonWithTimeout(`${apiBaseUrl}/api/scheduled-report/send-now`, {
                method: 'POST',
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': `Bearer ${idToken}`
                },
                body: JSON.stringify({ forceResend: true })
            }, 60000);
        }
        const { response, data: result } = requestResult;
        if (!response.ok || result?.ok === false) {
            throw new Error(String(result?.error || result?.reason || 'Failed to send scheduled report'));
        }
        const sentCount = Number(result?.sentCount || 0);
        const failedCount = Number(result?.failedCount || 0);
        const detailLines = [
            `Report date sent: ${String(result?.reportDateKey || status.reportDateKey || '-').trim() || '-'}`,
            `Excel file: ${String(result?.attachmentFileName || '-').trim() || '-'}`,
            `Successful recipients: ${sentCount}`,
            `Failed recipients: ${failedCount}`
        ];
        if (Array.isArray(result?.failures)) {
            result.failures.slice(0, 5).forEach((entry) => {
                detailLines.push(`${String(entry?.recipient || 'Recipient')}: ${String(entry?.error || 'failed')}`);
            });
        }
        const refreshedStatus = await getScheduledReportBackendStatus().catch(() => null);
        setScheduledReportSendStatus(
            failedCount > 0
                ? (forceResend ? 'Scheduled report was resent, but some recipients failed.' : 'Scheduled report was sent, but some recipients failed.')
                : (forceResend ? 'Scheduled report resent successfully.' : 'Scheduled report sent successfully.'),
            failedCount > 0 ? 'warning' : 'success',
            detailLines,
            refreshedStatus
        );
        showNotification(
            failedCount > 0
                ? `Scheduled report sent with ${sentCount} success and ${failedCount} failure(s).`
                : (forceResend
                    ? `Scheduled report resent successfully to ${sentCount} recipient(s).`
                    : `Scheduled report sent successfully to ${sentCount} recipient(s).`),
            failedCount > 0 ? 'warning' : 'success'
        );
    } catch (error) {
        const message = String(error?.name === 'AbortError' ? 'Timed out while sending scheduled report.' : (error?.message || 'Failed to send scheduled report'));
        setScheduledReportSendStatus(message, 'error');
        showNotification(message, 'error');
    } finally {
        if (button) {
            button.disabled = false;
            button.innerHTML = originalHtml;
        }
    }
});
document.getElementById('saveSettingsBtn')?.addEventListener('click', () => {
    window.saveSuperSettings?.();
});
document.getElementById('saveSettingsSectionModalBtn')?.addEventListener('click', async (event) => {
    await window.saveSuperSettings?.(event.currentTarget);
});
document.getElementById('toggleReviewerAccessBtn')?.addEventListener('click', async (event) => {
    await window.toggleReviewerReviewAccess?.(event.currentTarget);
});
document.getElementById('settingDefaultRouteMode')?.addEventListener('change', (event) => {
    const mode = String(event.target?.value || 'normal').trim().toLowerCase();
    if (mode === 'skip_reviewer') {
        setReviewerReviewAccessState(false);
    } else {
        setReviewerReviewAccessState(true);
    }
});
document.getElementById('closeSettingsSectionModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeSettingsSectionModal();
});
document.getElementById('cancelSettingsSectionModalBtn')?.addEventListener('click', (event) => {
    event.stopPropagation();
    closeSettingsSectionModal();
});
document.getElementById('settingsSectionModal')?.addEventListener('click', (event) => {
    if (event.target?.id === 'settingsSectionModal') {
        event.stopPropagation();
        closeSettingsSectionModal();
    }
});
document.addEventListener('click', (event) => {
    if (!settingsDropdownNav) return;
    if (settingsSectionModal?.classList.contains('active')) return;
    if (!settingsDropdownNav.contains(event.target)) {
        if (activeSettingsDropdownTab) {
            activeSettingsDropdownTab = '';
            renderSettingsSubTabState();
        }
    }
});
document.addEventListener('keydown', (event) => {
    if (event.key === 'Escape' && document.getElementById('scheduledReportConfirmModal')?.classList.contains('active')) {
        closeScheduledReportConfirmModal(false);
        return;
    }
    if (event.key === 'Escape' && document.getElementById('scheduledReportSendModal')?.classList.contains('active')) {
        closeScheduledReportSendModal();
        return;
    }
    if (event.key === 'Escape' && document.getElementById('scheduledReportLogsModal')?.classList.contains('active')) {
        closeScheduledReportLogsModal();
        return;
    }
    if (event.key === 'Escape' && document.getElementById('scheduledReportPreviewModal')?.classList.contains('active')) {
        closeScheduledReportPreviewModal();
        return;
    }
    if (event.key === 'Escape' && settingsSectionModal?.classList.contains('active')) {
        closeSettingsSectionModal();
        return;
    }
    if (event.key === 'Escape' && activeSettingsDropdownTab) {
        activeSettingsDropdownTab = '';
        renderSettingsSubTabState();
    }
});
document.getElementById('addAgentBankBtn')?.addEventListener('click', () => {
    window.addAgentBankOption?.();
});
document.getElementById('addPfaBtn')?.addEventListener('click', () => {
    window.addPfaOption?.();
});
document.getElementById('addDocumentRequirementBtn')?.addEventListener('click', () => {
    openDocumentRequirementModal();
});
document.getElementById('pfaNameInput')?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
        event.preventDefault();
        window.addPfaOption?.();
    }
});
document.getElementById('addPropertyRuleBtn')?.addEventListener('click', () => {
    window.addPropertyRule?.();
});
document.getElementById('addHouseNumberRuleBtn')?.addEventListener('click', () => {
    window.addHouseNumberRule?.();
});
document.getElementById('agentBankNameInput')?.addEventListener('keydown', (event) => {
    if (event.key === 'Enter') {
        event.preventDefault();
        window.addAgentBankOption?.();
    }
});
document.getElementById('superAgentSearch')?.addEventListener('input', () => {
    if (currentTab === 'agents' && currentAgentSubTab === 'agent-records') renderAgentRecords();
});
document.getElementById('superAgentRerouteSearch')?.addEventListener('input', () => {
    if (currentTab === 'agents' && currentAgentSubTab === 'agent-reroute') renderApplicationAgentRerouteModule();
});
document.getElementById('superAgentStatusFilter')?.addEventListener('change', () => {
    if (currentTab === 'agents' && currentAgentSubTab === 'agent-records') renderAgentRecords();
});
document.getElementById('superUserForm')?.addEventListener('submit', saveSuperUser);
document.getElementById('closeSuperUserModalBtn')?.addEventListener('click', closeSuperUserModal);
document.getElementById('cancelSuperUserModalBtn')?.addEventListener('click', closeSuperUserModal);
document.getElementById('documentRequirementForm')?.addEventListener('submit', saveDocumentRequirementModal);
document.getElementById('closeDocumentRequirementModalBtn')?.addEventListener('click', closeDocumentRequirementModal);
document.getElementById('cancelDocumentRequirementModalBtn')?.addEventListener('click', closeDocumentRequirementModal);
document.getElementById('documentRequirementModal')?.addEventListener('click', (event) => {
    if (event.target?.id === 'documentRequirementModal') {
        closeDocumentRequirementModal();
    }
});
document.getElementById('documentRequirementName')?.addEventListener('input', (event) => {
    const idInput = document.getElementById('documentRequirementId');
    if (!idInput) return;
    if (String(idInput.dataset.touched || '') === 'true') return;
    idInput.value = slugifyDocumentRequirementId(event.target?.value || '');
});
document.getElementById('documentRequirementId')?.addEventListener('input', (event) => {
    const target = event.target;
    if (!target) return;
    target.dataset.touched = String(Boolean(String(target.value || '').trim()));
});
document.getElementById('superAgentForm')?.addEventListener('submit', saveSuperAgent);
document.getElementById('closeSuperAgentModalBtn')?.addEventListener('click', closeSuperAgentModal);
document.getElementById('cancelSuperAgentModalBtn')?.addEventListener('click', closeSuperAgentModal);

document.getElementById('forceRefreshBtn')?.addEventListener('click', (e) => {
    e.preventDefault();
    const url = new URL(window.location.href);
    url.searchParams.set('_', Date.now().toString());
    window.location.replace(url.toString());
});

auth.onAuthStateChanged(async (user) => {
    if (!user) return void (window.location.href = 'index.html');
    currentUser = user;

    try {
        const sharedProfile = await getCurrentUserProfileShared(db, user);
        if (!sharedProfile) return void (window.location.href = 'index.html');

        let currentUserDoc = doc(db, 'users', String(sharedProfile.__docId || user.uid || '').trim());
        let currentUserSnap = await getDoc(currentUserDoc);
        if (!currentUserSnap.exists()) {
            const fallbackRef = doc(db, 'users', String(user.uid || '').trim());
            currentUserSnap = await getDoc(fallbackRef);
            if (currentUserSnap.exists()) currentUserDoc = fallbackRef;
        }
        if (!currentUserSnap.exists()) return void (window.location.href = 'index.html');

        currentUserDoc = await ensureCurrentUserProfileAtUid(user, currentUserSnap);
        currentUserData = currentUserDoc.data() || {};
        const role = String(currentUserData.role || '').toLowerCase();
        if (role !== 'super_admin') {
            window.location.href = roleHome(role);
            return;
        }

        if (superAdminName) {
            superAdminName.textContent = currentUserData.fullName || user.email || 'Super Admin';
        }

        setupRealtimeData();
        switchTab(getInitialSuperAdminTab());
    } catch (error) {
        showNotification('Failed to validate session', 'error');
        window.location.href = 'index.html';
    }
});
