import {
  addDoc,
  collection,
  doc,
  getDoc,
  getDocs,
  runTransaction,
  serverTimestamp,
  setDoc,
  updateDoc
} from "https://www.gstatic.com/firebasejs/9.22.0/firebase-firestore.js";
import { getUserProfileByEmail, getUsersByRoles as getUsersByRolesShared, isActiveUserWithRole, normalizeEmail } from "./user-directory.js?v=20261123a";
import { getSystemSettings } from "./system-settings.js?v=20260722a";
import { getTrustedDateKey } from "./app-time.js";

export function routingRuleDocId(uploaderEmail) {
  return encodeURIComponent(normalizeEmail(uploaderEmail));
}

export async function getUploaderRoutingRule(db, uploaderEmail) {
  const normalizedUploader = normalizeEmail(uploaderEmail);
  if (!normalizedUploader) return null;
  try {
    const snapshot = await getDoc(doc(db, 'uploaderRoutingRules', routingRuleDocId(normalizedUploader)));
    if (!snapshot.exists()) return null;
    const data = snapshot.data() || {};
    if (data.enabled === false) return null;
    return {
      uploaderEmail: normalizedUploader,
      routeMode: String(data.routeMode || 'normal').toLowerCase() === 'skip_reviewer' ? 'skip_reviewer' : 'normal',
      reviewerEmail: normalizeEmail(data.reviewerEmail),
      rsaEmail: normalizeEmail(data.rsaEmail),
      rsaEmails: [...new Set((Array.isArray(data.rsaEmails) ? data.rsaEmails : [data.rsaEmail]).map(normalizeEmail).filter(Boolean))],
      paymentEmail: normalizeEmail(data.paymentEmail)
    };
  } catch (_) {
    return null;
  }
}

export async function getUsersByRoles(db, roles = []) {
  return getUsersByRolesShared(db, roles);
}

export async function getViewerEmails(db) {
  return (await getUsersByRoles(db, ['reviewer']))
    .map((data) => data.email)
    .filter(Boolean)
    .sort();
}

async function isActiveRSAUser(db, email, { allowRoundRobinSkipped = false } = {}) {
  const normalized = normalizeEmail(email);
  if (!normalized) return false;
  try {
    const data = await getUserProfileByEmail(db, normalized);
    if (!data) return false;
    const role = String(data.role || '').trim().toLowerCase();
    const status = String(data.status || 'active').toLowerCase();
    const leaveStatus = String(data.leaveStatus || '').toLowerCase();
    return role === 'rsa'
      && status !== 'deactivated'
      && leaveStatus !== 'on_leave'
      && (allowRoundRobinSkipped || data?.skipRsaRoundRobin !== true);
  } catch (_) {
    return false;
  }
}

async function getRSAEmails(db) {
  return (await getUsersByRoles(db, ['rsa']))
    .filter((data) => data?.skipRsaRoundRobin !== true)
    .map((data) => normalizeEmail(data.email))
    .filter(Boolean)
    .sort();
}

function pickFallbackRSAUser(rsaUsers, seed = '') {
  if (!rsaUsers.length) return '';
  const text = String(seed || Date.now());
  let hash = 0;
  for (let i = 0; i < text.length; i += 1) {
    hash = ((hash << 5) - hash + text.charCodeAt(i)) | 0;
  }
  return rsaUsers[Math.abs(hash) % rsaUsers.length] || rsaUsers[0] || '';
}

async function writeRsaAssignmentHistory({ db, currentUser, subRef, assigned, assignmentMethod }) {
  if (!assigned) return;
  try {
    const subSnap = await getDoc(subRef);
    if (!subSnap.exists()) return;
    const subData = subSnap.data() || {};
    await addDoc(collection(db, 'roundRobinAssignmentsRSA'), {
      submissionId: subRef.id,
      customerName: subData.customerName || 'N/A',
      assignedToRSA: assigned,
      assignedBy: currentUser?.email || 'System',
      assignedAt: serverTimestamp(),
      reviewedBy: subData.reviewedBy || subData.reviewerSkippedBy || currentUser?.email || 'N/A',
      assignmentMethod
    });
  } catch (_) {}
}

function buildDirectRsaPayload({
  assigned = '',
  rsaAssignmentMode = '',
  assignmentMode = 'skip_reviewer_routing',
  reviewerSkipped = true,
  currentUser = null
} = {}) {
  const actorEmail = normalizeEmail(currentUser?.email);
  return {
    assignedTo: '',
    assignedToRSA: normalizeEmail(assigned),
    rsaAssignedAt: assigned ? serverTimestamp() : null,
    status: 'processing_to_pfa',
    statusUpdatedAt: serverTimestamp(),
    rsaReady: true,
    assignmentMode,
    rsaAssignmentMode,
    reviewerSkipped: reviewerSkipped === true,
    reviewerSkippedBy: actorEmail || 'System',
    reviewerSkippedAt: serverTimestamp(),
    updatedAt: serverTimestamp(),
    updatedBy: actorEmail || ''
  };
}

export async function assignDirectToRSA({
  db,
  currentUser,
  subRef,
  uploaderEmail = '',
  counterDoc = doc(db, 'counters', 'roundRobinRSA'),
  assignmentMode = 'skip_reviewer_routing',
  reviewerSkipped = true
} = {}) {
  let normalizedUploader = normalizeEmail(uploaderEmail);
  if (!normalizedUploader) {
    try {
      const subSnap = await getDoc(subRef);
      normalizedUploader = normalizeEmail(subSnap.exists() ? subSnap.data()?.uploadedBy : '');
    } catch (_) {}
  }

  const routingRule = await getUploaderRoutingRule(db, normalizedUploader);
  const mappedRsas = [...new Set([...(routingRule?.rsaEmails || []), routingRule?.rsaEmail].map(normalizeEmail).filter(Boolean))];
  const activeMappedRsas = [];
  for (const email of mappedRsas) {
    if (await isActiveRSAUser(db, email, { allowRoundRobinSkipped: true })) activeMappedRsas.push(email);
  }
  if (activeMappedRsas.length) {
    const routeCounter = doc(db, 'counters', `uploaderRoutingRSA_${encodeURIComponent(normalizedUploader)}`);
    let mappedRsa = activeMappedRsas[0];
    await runTransaction(db, async (tx) => {
      const counterSnap = await tx.get(routeCounter);
      const lastIndex = counterSnap.exists() && Number.isInteger(counterSnap.data()?.lastIndex) ? counterSnap.data().lastIndex : -1;
      const nextIndex = (lastIndex + 1) % activeMappedRsas.length;
      mappedRsa = activeMappedRsas[nextIndex];
      tx.set(routeCounter, { lastIndex: nextIndex, uploaderEmail: normalizedUploader, updatedAt: serverTimestamp() }, { merge: true });
      tx.update(subRef, buildDirectRsaPayload({ assigned: mappedRsa, rsaAssignmentMode: 'uploader_routing', assignmentMode, reviewerSkipped, currentUser }));
    });
    await writeRsaAssignmentHistory({ db, currentUser, subRef, assigned: mappedRsa, assignmentMethod: 'uploader_routing' });
    return mappedRsa;
  }

  const systemSettings = await getSystemSettings(db);
  const fallbackMode = String(systemSettings.routingPolicies?.fallbackAssignmentMode || 'round_robin').trim().toLowerCase();
  const rsaUsers = await getRSAEmails(db);
  if (!rsaUsers.length) {
    await updateDoc(subRef, buildDirectRsaPayload({
      rsaAssignmentMode: 'no_rsa_available',
      assignmentMode,
      reviewerSkipped,
      currentUser
    }));
    return '';
  }
  if (!systemSettings.rsaRoundRobinEnabled || fallbackMode === 'manual_review') {
    await updateDoc(subRef, buildDirectRsaPayload({
      rsaAssignmentMode: fallbackMode === 'manual_review' ? 'manual_review' : 'round_robin_disabled',
      assignmentMode,
      reviewerSkipped,
      currentUser
    }));
    return '';
  }

  let assigned = '';
  let assignmentMethod = 'round_robin';
  const trustedDateKey = await getTrustedDateKey();
  try {
    await runTransaction(db, async (tx) => {
      let lastIndex = -1;
      const counterSnap = await tx.get(counterDoc);
      if (counterSnap.exists()) {
        const data = counterSnap.data() || {};
        lastIndex = typeof data.lastIndex === 'number' ? data.lastIndex : -1;
      }
      const newIndex = (lastIndex + 1) % rsaUsers.length;
      assigned = rsaUsers[newIndex];
      tx.set(counterDoc, { lastIndex: newIndex, lastDate: trustedDateKey }, { merge: true });
      tx.update(subRef, buildDirectRsaPayload({
        assigned,
        rsaAssignmentMode: assignmentMethod,
        assignmentMode,
        reviewerSkipped,
        currentUser
      }));
    });
  } catch (_) {
    assigned = pickFallbackRSAUser(rsaUsers, subRef?.id || trustedDateKey);
    assignmentMethod = assigned ? 'round_robin_fallback' : 'round_robin_fallback_unavailable';
    await updateDoc(subRef, buildDirectRsaPayload({
      assigned,
      rsaAssignmentMode: assignmentMethod,
      assignmentMode,
      reviewerSkipped,
      currentUser
    }));
  }

  await writeRsaAssignmentHistory({ db, currentUser, subRef, assigned, assignmentMethod });
  return assigned;
}

export async function assignRoundRobin({ db, currentUser, subRef, counterDoc }) {
  let uploaderEmail = normalizeEmail(currentUser?.email);
  if (!uploaderEmail) {
    try {
      const subSnap = await getDoc(subRef);
      uploaderEmail = normalizeEmail(subSnap.exists() ? subSnap.data()?.uploadedBy : '');
    } catch (_) {}
  }

  const routingRule = await getUploaderRoutingRule(db, uploaderEmail);
  const mappedReviewer = routingRule?.reviewerEmail || '';
  if (mappedReviewer && await isActiveUserWithRole(db, mappedReviewer, ['reviewer'])) {
    await updateDoc(subRef, {
      assignedTo: mappedReviewer,
      assignmentMode: 'uploader_routing',
      assignmentUploader: uploaderEmail || ''
    });
    try {
      const subSnap = await getDoc(subRef);
      if (subSnap.exists()) {
        const subData = subSnap.data();
        await addDoc(collection(db, 'roundRobinAssignments'), {
          submissionId: subRef.id,
          customerName: subData.customerName || 'N/A',
          assignedTo: mappedReviewer,
          assignedBy: currentUser?.email || 'System',
          assignedAt: serverTimestamp(),
          uploadedBy: subData.uploadedBy || uploaderEmail || 'N/A',
          assignmentMethod: 'uploader_routing'
        });
      }
    } catch (_) {}
    return mappedReviewer;
  }

  const viewers = await getViewerEmails(db);
  if (!viewers.length) return null;
  const systemSettings = await getSystemSettings(db);
  if (!systemSettings.reviewerRoundRobinEnabled) {
    await updateDoc(subRef, { assignedTo: '', assignmentMode: 'round_robin_disabled' });
    return null;
  }

  let assigned = null;
  const today = await getTrustedDateKey();
  try {
    await runTransaction(db, async (tx) => {
      let lastIndex = -1;
      let lastDate = '';
      const counterSnap = await tx.get(counterDoc);
      if (counterSnap.exists()) {
        const data = counterSnap.data();
        lastIndex = typeof data.lastIndex === 'number' ? data.lastIndex : -1;
        lastDate = data.lastDate || '';
      }
      if (lastDate !== today) lastIndex = -1;
      const newIndex = (lastIndex + 1) % viewers.length;
      assigned = viewers[newIndex];
      tx.set(counterDoc, { lastIndex: newIndex, lastDate: today }, { merge: true });
      tx.update(subRef, { assignedTo: assigned, assignmentMode: 'round_robin' });
    });
  } catch (_) {
    assigned = viewers[0] || null;
    if (assigned) {
      await updateDoc(subRef, { assignedTo: assigned, assignmentMode: 'round_robin_fallback' });
    }
  }

  if (assigned) {
    try {
      const subSnap = await getDoc(subRef);
      if (subSnap.exists()) {
        const subData = subSnap.data();
        await addDoc(collection(db, 'roundRobinAssignments'), {
          submissionId: subRef.id,
          customerName: subData.customerName || 'N/A',
          assignedTo: assigned,
          assignedBy: currentUser?.email || 'System',
          assignedAt: serverTimestamp(),
          uploadedBy: subData.uploadedBy || 'N/A',
          assignmentMethod: 'round_robin'
        });
      }
    } catch (_) {}
  }

  return assigned;
}
