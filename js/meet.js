/**
 * Meeting Management, Real-Time Meeting Room, Consent-Based Audio Transcription,
 * AI-Generated Minutes of Meeting (MoM), Meeting History & PDF Export.
 */
import { UI } from './common.js';
import { API } from './api.js';
import { WebRTC } from './webrtc.js';

let activeMeetContainer = null;
let activeSession = null;
let lastSessionUid = null;

let activeMeetingRoomId = null; // null = list view, string = actively opened room view
let activeMeetingRoom = null; // live meeting document for activeMeetingRoomId
let activeRoomSessionToken = 0; // monotonically incremented to invalidate stale async callbacks
let meetViewMounted = false;
let isCleaningUpMeetView = false;
const inFlightLeaveIds = new Set();
const pendingLeaveFlowIds = new Set();
const sessionSteppedOutMeetingIds = new Set();

let cachedDirectory = [];
let cachedMeetings = [];
let roomState = null; // { meeting, participants, messages, transcripts }

let directoryUnsub = null;
let meetingsUnsub = null;
let roomUnsub = null;

function logMeetLifecycle(fnName, details = {}) {
  console.info('[TaskFlow Meet Lifecycle]', {
    fnName,
    triggerEvent: details.triggerEvent || 'unspecified',
    hasActiveRoom: Boolean(activeMeetingRoomId && activeMeetingRoom),
    activeMeetingRoomId: activeMeetingRoomId || null,
    targetMeetingId: details.targetMeetingId || null,
    operationType: details.operationType || 'read-only-navigation'
  });
}

function isActiveRoomSession(targetMeetingId, expectedToken) {
  if (!meetViewMounted || !activeMeetingRoomId || !activeMeetingRoom) {
    return false;
  }
  if (targetMeetingId && activeMeetingRoomId !== targetMeetingId) {
    return false;
  }
  if (typeof expectedToken === 'number' && activeRoomSessionToken !== expectedToken) {
    return false;
  }
  return true;
}

// Session-only memory cache for local speech segments
const sessionTranscriptsByMeeting = new Map();

function getSafeHttpUrl(rawUrl) {
  const clean = String(rawUrl || '').trim();
  if (!clean) return '';
  try {
    const parsed = new URL(clean);
    if (parsed.protocol === 'https:' || parsed.protocol === 'http:') {
      return parsed.toString();
    }
  } catch (_err) {
    // ignore invalid URL
  }
  return '';
}

/* ---------------- Shared Firestore Meeting Notes & Room Media State ---------------- */
const roomUi = {
  meetingId: null,
  sidePanelOpen: true,
  activeTab: 'notes', // 'notes' | 'chat' | 'people'
  layoutMode: 'grid', // 'grid' | 'speaker'
  handRaised: false,
  activeReaction: '',
  reactionTimer: null,
  reactionPickerOpen: false,
  sideMenuOpen: false,
  micOn: false,
  camOn: false,
  screenOn: false,
  micStream: null,
  camStream: null,
  screenStream: null,
  elapsedTimerInterval: null
};

const roomNotesDraft = {
  meetingId: null,
  text: '',
  dirty: false,
  saving: false,
  lastSavedAt: '',
  lastSavedByName: '',
  lastError: ''
};

function extractPlainNoteText(firestoreNote) {
  if (!firestoreNote || typeof firestoreNote !== 'object') return '';
  const discussion = typeof firestoreNote.discussion === 'string' ? firestoreNote.discussion : '';
  const agenda = typeof firestoreNote.agenda === 'string' ? firestoreNote.agenda.trim() : '';
  const decisions = typeof firestoreNote.decisions === 'string' ? firestoreNote.decisions.trim() : '';
  const actionItems = typeof firestoreNote.actionItems === 'string' ? firestoreNote.actionItems.trim() : '';
  if (!agenda && !decisions && !actionItems) {
    return discussion;
  }
  const parts = [];
  if (agenda) parts.push(`Agenda:\n${agenda}`);
  if (discussion.trim()) parts.push(discussion.trim());
  if (decisions) parts.push(`Decisions:\n${decisions}`);
  if (actionItems) parts.push(`Action Items:\n${actionItems}`);
  return parts.join('\n\n');
}

function resetRoomNotesDraft(meetingId = null) {
  roomNotesDraft.meetingId = meetingId;
  roomNotesDraft.text = '';
  roomNotesDraft.dirty = false;
  roomNotesDraft.saving = false;
  roomNotesDraft.lastSavedAt = '';
  roomNotesDraft.lastSavedByName = '';
  roomNotesDraft.lastError = '';
}

function getActiveRoomNotes() {
  const firestoreNote =
    roomState &&
    roomState.meeting &&
    roomNotesDraft.meetingId === roomState.meeting.id
      ? roomState.notes
      : null;

  if (roomNotesDraft.meetingId && (roomNotesDraft.dirty || !firestoreNote)) {
    return {
      text: roomNotesDraft.text,
      updatedByName: roomNotesDraft.lastSavedByName || (firestoreNote && firestoreNote.updatedByName) || '',
      updatedAt: roomNotesDraft.lastSavedAt || (firestoreNote && firestoreNote.updatedAt) || ''
    };
  }
  if (firestoreNote) {
    return {
      text: extractPlainNoteText(firestoreNote),
      updatedByName: firestoreNote.updatedByName || '',
      updatedAt: firestoreNote.updatedAt || ''
    };
  }
  return {
    text: '',
    updatedByName: '',
    updatedAt: ''
  };
}

function syncNotesDraftFromFirestore(meetingId, firestoreNote, notesError = '') {
  if (!meetingId) return;
  if (roomNotesDraft.meetingId !== meetingId) {
    resetRoomNotesDraft(meetingId);
  }
  roomNotesDraft.lastError = notesError || '';
  if (roomNotesDraft.dirty || roomNotesDraft.saving) {
    return;
  }
  if (firestoreNote) {
    roomNotesDraft.text = extractPlainNoteText(firestoreNote);
    roomNotesDraft.lastSavedAt = firestoreNote.updatedAt || '';
    roomNotesDraft.lastSavedByName = firestoreNote.updatedByName || '';
  }
}

function getNotesSyncText() {
  if (roomNotesDraft.lastError) {
    return `Could not save notes: ${roomNotesDraft.lastError}`;
  }
  if (roomNotesDraft.saving) {
    return 'Saving notes...';
  }
  if (roomNotesDraft.dirty) {
    return 'Unsaved changes · Click Save Notes to save';
  }
  if (roomNotesDraft.lastSavedAt) {
    return `Notes saved (${UI.formatDateTime(roomNotesDraft.lastSavedAt)})`;
  }
  return 'Write your meeting notes below and click Save Notes.';
}

function updateNotesSyncIndicatorDom() {
  if (!activeMeetContainer) return;
  const targets = [
    activeMeetContainer.querySelector('#meet-notes-sync-status'),
    activeMeetContainer.querySelector('#completed-notes-sync-status')
  ].filter(Boolean);
  const text = getNotesSyncText();
  const isError = Boolean(roomNotesDraft.lastError);
  targets.forEach((el) => {
    const textSpan = el.querySelector('.meet-notes-sync-text');
    if (textSpan) textSpan.textContent = text;
    else el.textContent = text;
    el.classList.toggle('is-error', isError);
  });
}

async function flushFirestoreNotesSave(meetingId, notesOverride = null) {
  if (!meetingId || !activeSession) return null;
  if (roomNotesDraft.meetingId !== meetingId && notesOverride === null) {
    return null;
  }

  let textToSave = roomNotesDraft.text || '';
  if (typeof notesOverride === 'string') {
    textToSave = notesOverride;
  } else if (notesOverride && typeof notesOverride === 'object') {
    textToSave =
      typeof notesOverride.text === 'string'
        ? notesOverride.text
        : typeof notesOverride.discussion === 'string'
          ? notesOverride.discussion
          : '';
  }

  const payload = {
    agenda: '',
    discussion: textToSave,
    decisions: '',
    actionItems: ''
  };

  roomNotesDraft.saving = true;
  roomNotesDraft.lastError = '';
  updateNotesSyncIndicatorDom();

  try {
    const saved = await API.saveMeetingNotes(meetingId, payload, activeSession);
    if (roomNotesDraft.meetingId === meetingId) {
      roomNotesDraft.text = textToSave;
      roomNotesDraft.dirty = false;
      roomNotesDraft.lastSavedAt = (saved && saved.updatedAt) || new Date().toISOString();
      roomNotesDraft.lastSavedByName = (saved && saved.updatedByName) || (activeSession && activeSession.name) || '';
    }
    return saved;
  } catch (err) {
    const msg = formatErrorWithDiag(err, 'Could not save notes.');
    if (roomNotesDraft.meetingId === meetingId) {
      roomNotesDraft.lastError = msg;
    }
    UI.showToast(msg, 'error');
    return null;
  } finally {
    if (roomNotesDraft.meetingId === meetingId) {
      roomNotesDraft.saving = false;
    }
    updateNotesSyncIndicatorDom();
  }
}

function markRoomNotesDirty(meetingId, textVal) {
  if (!meetingId) return;
  if (roomNotesDraft.meetingId !== meetingId) {
    resetRoomNotesDraft(meetingId);
  }
  roomNotesDraft.text = typeof textVal === 'string' ? textVal : '';
  roomNotesDraft.dirty = true;
  roomNotesDraft.lastError = '';
  updateNotesSyncIndicatorDom();
}

function formatAttendanceTimeOnly(isoStr) {
  if (!isoStr) return '';
  const d = new Date(isoStr);
  if (Number.isNaN(d.getTime())) return '';
  return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
}

function formatAttendanceDuration(joinedAt, leftAt, inRoom) {
  if (!joinedAt) return '';
  const startMs = Date.parse(joinedAt);
  if (!Number.isFinite(startMs)) return '';
  const endMs = !inRoom && leftAt ? Date.parse(leftAt) : Date.now();
  if (!Number.isFinite(endMs) || endMs < startMs) return '';
  const totalMin = Math.max(1, Math.round((endMs - startMs) / 60000));
  if (totalMin < 60) return `${totalMin}m`;
  const hrs = Math.floor(totalMin / 60);
  const mins = totalMin % 60;
  return mins > 0 ? `${hrs}h ${mins}m` : `${hrs}h`;
}

function formatAttendanceLine(p) {
  if (!p) return 'Invited';
  const joinedLabel = formatAttendanceTimeOnly(p.joinedAt);
  const leftLabel = formatAttendanceTimeOnly(p.leftAt);
  const durLabel = formatAttendanceDuration(p.joinedAt, p.leftAt, p.inRoom);

  if (p.inRoom) {
    return joinedLabel
      ? `Joined ${joinedLabel}${durLabel ? ` · ${durLabel}` : ''}`
      : 'Currently in meeting';
  }
  if (p.hasJoined) {
    const parts = [];
    if (joinedLabel) parts.push(`Joined ${joinedLabel}`);
    if (leftLabel) parts.push(`Left ${leftLabel}`);
    if (durLabel) parts.push(durLabel);
    return parts.length > 0 ? parts.join(' · ') : 'Attended';
  }
  return 'Invited · Not joined yet';
}

function getLocalMediaSnapshot() {
  return {
    micStream: roomUi.micStream,
    camStream: roomUi.camStream,
    screenStream: roomUi.screenStream,
    micOn: Boolean(roomUi.micOn),
    camOn: Boolean(roomUi.camOn && roomUi.camStream),
    screenOn: Boolean(roomUi.screenOn && roomUi.screenStream),
    handRaised: Boolean(roomUi.handRaised),
    reaction: roomUi.activeReaction || ''
  };
}

function stopRoomMediaResources(triggerEvent = 'cleanup:room-media') {
  if (roomUi.elapsedTimerInterval) {
    clearInterval(roomUi.elapsedTimerInterval);
    roomUi.elapsedTimerInterval = null;
  }
  if (roomUi.reactionTimer) {
    clearTimeout(roomUi.reactionTimer);
    roomUi.reactionTimer = null;
  }
  if (roomUi.micStream) {
    stopMediaTracks(roomUi.micStream);
    roomUi.micStream = null;
  }
  if (roomUi.camStream) {
    stopMediaTracks(roomUi.camStream);
    roomUi.camStream = null;
  }
  if (roomUi.screenStream) {
    stopMediaTracks(roomUi.screenStream);
    roomUi.screenStream = null;
  }
  roomUi.micOn = false;
  roomUi.camOn = false;
  roomUi.screenOn = false;
  roomUi.handRaised = false;
  roomUi.activeReaction = '';
  roomUi.reactionPickerOpen = false;
  roomUi.sideMenuOpen = false;
  logMeetLifecycle('stopRoomMediaResources', { triggerEvent, operationType: 'cleanup' });
}

function resetRoomUiForMeeting(meetingId) {
  if (roomUi.meetingId !== meetingId) {
    stopRoomMediaResources('room:switch-meeting');
    resetRoomNotesDraft(meetingId);
    roomUi.meetingId = meetingId;
    roomUi.sidePanelOpen = true;
    roomUi.activeTab = 'notes';
    roomUi.layoutMode = 'grid';
  }
}

function getParticipantAvatarColor(uid, isSelf) {
  if (isSelf) return '#7e6fb5';
  const palette = ['#5386a6', '#4b8378', '#8b6d9e', '#a67b5b', '#5c78a8', '#8d5b7a'];
  let hash = 0;
  const s = String(uid || 'p');
  for (let i = 0; i < s.length; i++) {
    hash = (hash * 31 + s.charCodeAt(i)) >>> 0;
  }
  return palette[hash % palette.length];
}

function getSessionTranscripts(meetingId) {
  return sessionTranscriptsByMeeting.get(meetingId) || [];
}

function appendSessionTranscript(meetingId, segment) {
  if (!meetingId || !segment || !segment.text) return;
  const current = sessionTranscriptsByMeeting.get(meetingId) || [];
  sessionTranscriptsByMeeting.set(meetingId, [...current, segment]);
}

function getCombinedTranscripts(meetingId, firestoreTranscripts) {
  const local = getSessionTranscripts(meetingId);
  const remote = Array.isArray(firestoreTranscripts) ? firestoreTranscripts : [];
  const merged = [...remote, ...local];
  return merged.sort((a, b) => {
    const tA = a.recordedAt ? new Date(a.recordedAt).getTime() : 0;
    const tB = b.recordedAt ? new Date(b.recordedAt).getTime() : 0;
    return tA - tB;
  });
}

/* ---------------- Local Audio Recording & Transcription State ---------------- */
const audioRec = {
  status: 'idle', // 'idle' | 'recording' | 'transcribing'
  meetingId: null,
  mediaRecorder: null,
  micStream: null,
  displayStream: null,
  audioContext: null,
  combinedStream: null,
  chunks: [],
  startedAt: 0,
  timerInterval: null,
  mimeType: 'audio/webm',
  includeTabAudio: false,
  speechRec: null,
  livePreviewText: '',
  finalTranscriptParts: []
};

function formatTimer(ms) {
  const totalSec = Math.max(0, Math.floor(ms / 1000));
  const mins = Math.floor(totalSec / 60);
  const secs = totalSec % 60;
  return String(mins).padStart(2, '0') + ':' + String(secs).padStart(2, '0');
}

function stopMediaTracks(stream) {
  if (!stream) return;
  stream.getTracks().forEach((t) => {
    try {
      t.stop();
    } catch (_e) {
      // ignore
    }
  });
}

function cleanupAudioRecorderResources() {
  if (audioRec.timerInterval) {
    clearInterval(audioRec.timerInterval);
    audioRec.timerInterval = null;
  }
  if (audioRec.speechRec) {
    try {
      audioRec.speechRec.stop();
    } catch (_e) {
      // ignore
    }
    audioRec.speechRec = null;
  }
  stopMediaTracks(audioRec.micStream);
  stopMediaTracks(audioRec.displayStream);
  stopMediaTracks(audioRec.combinedStream);
  if (audioRec.audioContext && typeof audioRec.audioContext.close === 'function') {
    audioRec.audioContext.close().catch(() => {});
  }
  audioRec.micStream = null;
  audioRec.displayStream = null;
  audioRec.combinedStream = null;
  audioRec.audioContext = null;
  audioRec.mediaRecorder = null;
}

function stopLocalRecordingSilently(triggerEvent = 'cleanup:stop-local-recording') {
  const hasActiveRecorder = Boolean(
    audioRec.status !== 'idle' ||
      audioRec.mediaRecorder ||
      audioRec.micStream ||
      audioRec.displayStream ||
      audioRec.combinedStream ||
      audioRec.timerInterval ||
      audioRec.speechRec
  );
  if (!hasActiveRecorder) {
    return;
  }

  logMeetLifecycle('stopLocalRecordingSilently', {
    triggerEvent,
    targetMeetingId: audioRec.meetingId,
    operationType: 'cleanup'
  });

  if (audioRec.mediaRecorder) {
    try {
      audioRec.mediaRecorder.ondataavailable = null;
      audioRec.mediaRecorder.onstop = null;
      if (audioRec.mediaRecorder.state !== 'inactive') {
        audioRec.mediaRecorder.stop();
      }
    } catch (_e) {
      // ignore
    }
  }
  cleanupAudioRecorderResources();
  audioRec.chunks = [];
  audioRec.status = 'idle';
  audioRec.meetingId = null;
  audioRec.livePreviewText = '';
  audioRec.finalTranscriptParts = [];
}

function pickAudioMimeType() {
  if (typeof window.MediaRecorder === 'undefined') return '';
  const candidates = [
    'audio/webm;codecs=opus',
    'audio/webm',
    'audio/mp4',
    'audio/ogg;codecs=opus',
    'audio/ogg'
  ];
  for (let i = 0; i < candidates.length; i++) {
    if (
      typeof window.MediaRecorder.isTypeSupported !== 'function' ||
      window.MediaRecorder.isTypeSupported(candidates[i])
    ) {
      return candidates[i];
    }
  }
  return '';
}

function startLiveCaptionPreview() {
  const SpeechRec = window.SpeechRecognition || window.webkitSpeechRecognition;
  if (!SpeechRec) return;
  try {
    const rec = new SpeechRec();
    rec.continuous = true;
    rec.interimResults = true;
    rec.lang = 'en-US';
    audioRec.livePreviewText = '';
    audioRec.finalTranscriptParts = [];
    rec.onresult = function (event) {
      let interim = '';
      for (let i = event.resultIndex || 0; i < event.results.length; i++) {
        const transcript = (event.results[i][0] && event.results[i][0].transcript) || '';
        if (event.results[i].isFinal) {
          const cleanFinal = transcript.trim();
          if (cleanFinal) audioRec.finalTranscriptParts.push(cleanFinal);
        } else {
          interim += transcript + ' ';
        }
      }
      const recentFinal = audioRec.finalTranscriptParts.slice(-3).join(' ');
      audioRec.livePreviewText = `${recentFinal} ${interim}`.trim();
      const previewEl = activeMeetContainer && activeMeetContainer.querySelector('#meet-live-caption-preview');
      if (previewEl) {
        previewEl.textContent = audioRec.livePreviewText || 'Listening...';
      }
    };
    rec.onerror = function () {
      // Browser speech recognition optional
    };
    rec.onend = function () {
      if (audioRec.status === 'recording' && audioRec.speechRec === rec) {
        try {
          rec.start();
        } catch (_restartErr) {
          // Ignore restart error if already stopped
        }
      }
    };
    rec.start();
    audioRec.speechRec = rec;
  } catch (_err) {
    audioRec.speechRec = null;
  }
}

function updateAudioTimerDom() {
  if (!activeMeetContainer) return;
  const timerEl = activeMeetContainer.querySelector('#meet-rec-timer');
  if (timerEl && audioRec.status === 'recording') {
    timerEl.textContent = formatTimer(Date.now() - audioRec.startedAt);
  }
}

function formatErrorWithDiag(err, fallback) {
  const cleanMsg = UI.formatActionErrorMessage(err, fallback);
  let diag = '';
  if (err && typeof err.message === 'string' && err.message.trim().charAt(0) === '{') {
    try {
      const parsed = JSON.parse(err.message);
      const parts = [];
      if (parsed.functionName) parts.push(`Fn: ${parsed.functionName}`);
      if (parsed.operationType) parts.push(`Op: ${parsed.operationType}`);
      if (parsed.path) parts.push(`Path: ${parsed.path}`);
      if (parsed.details && typeof parsed.details === 'object') {
        if (Array.isArray(parsed.details.affectedKeys)) {
          parts.push(`Keys: ${parsed.details.affectedKeys.join('+')}`);
        }
        if (typeof parsed.details.autoCompleted === 'boolean') {
          parts.push(`AutoComplete: ${parsed.details.autoCompleted}`);
        }
        if (parsed.details.existingStatus) {
          parts.push(`Status: ${parsed.details.existingStatus}`);
        }
        if (typeof parsed.details.rawActiveCount === 'number' && typeof parsed.details.nextActiveCount === 'number') {
          parts.push(`Active: ${parsed.details.rawActiveCount}->${parsed.details.nextActiveCount}`);
        }
        if (parsed.details.endedAtMode) {
          parts.push(`EndedAt: ${parsed.details.endedAtMode}`);
        }
        if (parsed.details.hasParticipantEmployeeIds === false) {
          parts.push('Missing: participantEmployeeIds');
        }
        if (parsed.details.userRole) {
          parts.push(`Role: ${parsed.details.userRole}`);
        }
        if (parsed.details.userDocNameMatched === false) {
          parts.push('NameMismatch');
        }
        if (parsed.details.inParticipantIds === false) {
          parts.push('NotInvited');
        }
        if (parsed.details.inActiveParticipantIds === false) {
          parts.push('NotActiveInRoom');
        }
        if (parsed.details.existingIsRecording === true) {
          parts.push('AlreadyRecording');
        }
        if (parsed.details.dbTarget && parsed.details.dbTarget.actualDatabaseId) {
          parts.push(`DB: ${parsed.details.dbTarget.actualDatabaseId}`);
        }
        if (Array.isArray(parsed.details.failedConditions) && parsed.details.failedConditions.length > 0) {
          parts.push(`FailedRuleChecks: ${parsed.details.failedConditions.join('+')}`);
        } else if (
          parsed.functionName === 'startMeetingRecording' &&
          parsed.details.ruleChecks &&
          /permission/i.test(cleanMsg)
        ) {
          parts.push('AllAction4ChecksPassedLocally');
        }
        if (parsed.details.isValidMeetingError) {
          parts.push(`SchemaIssue: ${parsed.details.isValidMeetingError}`);
        }
      }
      if (parts.length > 0) diag = ` (${parts.join(', ')})`;
    } catch (_e) {
      // ignore
    }
  }
  return `${cleanMsg}${diag}`;
}

function stopAndTranscribeCurrentRecording(options = {}) {
  const isExplicit = options && options.isExplicitUserAction === true;
  const triggerEvent = (options && options.triggerEvent) || (isExplicit ? 'button:stop-recording' : 'cleanup:stop-recording');
  const expectedToken = typeof options.expectedRoomToken === 'number' ? options.expectedRoomToken : activeRoomSessionToken;
  const skipFirestoreStop = Boolean(options && options.skipFirestoreStop);

  logMeetLifecycle('stopAndTranscribeCurrentRecording', {
    triggerEvent,
    targetMeetingId: audioRec.meetingId,
    operationType: isExplicit ? 'explicit-user-action' : 'cleanup'
  });

  if (!isExplicit || !isActiveRoomSession(audioRec.meetingId, expectedToken)) {
    stopLocalRecordingSilently(triggerEvent);
    return Promise.resolve({ saved: false });
  }

  return new Promise((resolve) => {
    if (audioRec.status !== 'recording' || !audioRec.mediaRecorder) {
      resolve({ saved: false });
      return;
    }

    const recorder = audioRec.mediaRecorder;
    const targetMeetingId = audioRec.meetingId;
    const startedAt = audioRec.startedAt;
    const mimeType = audioRec.mimeType || 'audio/webm';

    audioRec.status = 'transcribing';
    renderCurrentMeetScreen();

    recorder.onstop = async function () {
      const durationSec = Math.max(1, Math.round((Date.now() - startedAt) / 1000));
      const recordedChunks = Array.isArray(audioRec.chunks) ? [...audioRec.chunks] : [];
      const audioBlob = recordedChunks.length > 0 ? new Blob(recordedChunks, { type: mimeType }) : null;
      const capturedSpeechText = [
        ...(Array.isArray(audioRec.finalTranscriptParts) ? audioRec.finalTranscriptParts : []),
        ...(audioRec.finalTranscriptParts && audioRec.finalTranscriptParts.length === 0 && audioRec.livePreviewText
          ? [audioRec.livePreviewText]
          : [])
      ]
        .join(' ')
        .trim();
      audioRec.chunks = [];
      cleanupAudioRecorderResources();

      let result = { saved: false };
      if (!skipFirestoreStop && isActiveRoomSession(targetMeetingId, expectedToken)) {
        try {
          await API.stopMeetingRecording(targetMeetingId, activeSession, {
            isExplicitUserAction: true,
            operationType: 'explicit-user-action',
            hasActiveRoom: true,
            triggerEvent
          });
        } catch (_err) {
          // Non-fatal
        }
      }

      if (isActiveRoomSession(targetMeetingId, expectedToken)) {
        const agendaText =
          (activeMeetingRoom && activeMeetingRoom.id === targetMeetingId && activeMeetingRoom.agenda) ||
          '';
        const participantHints =
          activeMeetingRoom && activeMeetingRoom.id === targetMeetingId && Array.isArray(activeMeetingRoom.participantNames)
            ? activeMeetingRoom.participantNames
            : [];

        if (audioBlob && audioBlob.size > 0) {
          try {
            const transcribed = await API.transcribeMeetingAudio(
              audioBlob,
              {
                meetingId: targetMeetingId,
                fileName: 'meeting-recording.webm',
                mimeType,
                durationSec,
                includeSpeakers: true,
                participants: participantHints
              },
              activeSession
            );

            if (transcribed && !transcribed.emptySpeech && transcribed.text) {
              const geminiSegments =
                Array.isArray(transcribed.segments) && transcribed.segments.length > 0
                  ? transcribed.segments
                  : [
                      {
                        speakerName: (activeSession && activeSession.name) || 'Participant',
                        text: transcribed.text
                      }
                    ];
              const baseMs = Date.now();
              let firstSeg = null;
              geminiSegments.forEach((seg, idx) => {
                const cleanTxt = String((seg && seg.text) || '').trim();
                if (!cleanTxt) return;
                const segObj = {
                  id: `seg_${baseMs}_${idx}_${Math.random().toString(36).slice(2, 8)}`,
                  meetingId: targetMeetingId,
                  speakerId: (activeSession && activeSession.uid) || '',
                  speakerName: String(
                    (seg && seg.speakerName) || (activeSession && activeSession.name) || 'Participant'
                  ).trim(),
                  text: cleanTxt,
                  recordedAt: new Date(baseMs + idx).toISOString(),
                  durationSec
                };
                if (!firstSeg) firstSeg = segObj;
                appendSessionTranscript(targetMeetingId, segObj);
              });

              try {
                await API.saveMeetingTranscriptNote(targetMeetingId, transcribed.text, agendaText, activeSession);
              } catch (_saveErr) {
                // Non-fatal; executeLeaveMeeting will also persist combined transcript
              }

              result = { saved: true, segment: firstSeg, transcriptText: transcribed.text };
              UI.showToast('Conversation transcribed with Gemini for Minutes of Meeting (MoM).', 'success');
            }
          } catch (transcribeErr) {
            console.warn('[TaskFlow] Gemini audio transcription fallback check:', transcribeErr);
          }
        }

        if (!result.saved && capturedSpeechText) {
          const segment = {
            id: `seg_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
            meetingId: targetMeetingId,
            speakerId: (activeSession && activeSession.uid) || '',
            speakerName: (activeSession && activeSession.name) || 'Participant',
            text: capturedSpeechText,
            recordedAt: new Date().toISOString(),
            durationSec
          };
          appendSessionTranscript(targetMeetingId, segment);
          try {
            await API.saveMeetingTranscriptNote(targetMeetingId, capturedSpeechText, agendaText, activeSession);
          } catch (_saveFallbackErr) {
            // Non-fatal
          }
          result = { saved: true, segment, transcriptText: capturedSpeechText };
          UI.showToast('Speech transcript captured for Minutes of Meeting (MoM).', 'success');
        } else if (!result.saved) {
          UI.showToast('Recording stopped. No spoken conversation detected; you can still add Meeting notes for MoM.', 'info');
        }
      }

      audioRec.status = 'idle';
      audioRec.meetingId = null;
      audioRec.livePreviewText = '';
      audioRec.finalTranscriptParts = [];
      if (isActiveRoomSession(targetMeetingId, expectedToken)) {
        renderCurrentMeetScreen();
      }
      resolve(result);
    };

    if (recorder.state !== 'inactive') {
      recorder.stop();
    } else {
      cleanupAudioRecorderResources();
      audioRec.status = 'idle';
      audioRec.meetingId = null;
      audioRec.livePreviewText = '';
      audioRec.finalTranscriptParts = [];
      resolve({ saved: false });
    }
  });
}

/* ---------------- Create / Edit Meeting Modal ---------------- */
function openMeetingFormModal(existingMeeting) {
  const isEdit = Boolean(existingMeeting);
  if (!isEdit && (!activeSession || !UI.isManagerRole(activeSession.role))) {
    UI.showToast('Only Admin or Team Leader accounts have permission to create meetings.', 'error');
    return;
  }

  const today = new Date().toISOString().slice(0, 10);
  const now = new Date();
  const defaultTime =
    String(now.getHours()).padStart(2, '0') + ':' + String(Math.floor(now.getMinutes() / 15) * 15).padStart(2, '0');

  const organizerUid = isEdit ? existingMeeting.createdBy : (activeSession && activeSession.uid) || '';
  const organizerName = isEdit
    ? existingMeeting.createdByName || 'Organizer'
    : (activeSession && activeSession.name) || 'Organizer';

  const selectedSet = new Set(
    isEdit && Array.isArray(existingMeeting.participantIds)
      ? existingMeeting.participantIds.filter((uid) => uid && uid !== organizerUid)
      : []
  );

  // Selectable team members (exclude organizer because organizer is always included automatically)
  const selectableMembers = [...cachedDirectory].filter((m) => m && m.uid && m.uid !== organizerUid);
  const existingInvitedCount = isEdit
    ? Math.max(1, selectedSet.size)
    : 1;

  function renderParticipantCheckboxes(filterText) {
    if (selectableMembers.length === 0) {
      return '<div style="padding:12px; color:var(--text-muted); font-size:0.8125rem;">No other employees found in the directory yet.</div>';
    }
    const q = String(filterText || '').trim().toLowerCase();
    const filtered = selectableMembers.filter(function (m) {
      return (
        !q ||
        (m.name || '').toLowerCase().includes(q) ||
        (m.employeeId || '').toLowerCase().includes(q) ||
        (m.role || '').toLowerCase().includes(q) ||
        (m.designation || '').toLowerCase().includes(q)
      );
    });
    if (filtered.length === 0) {
      return '<div style="padding:12px; color:var(--text-muted); font-size:0.8125rem;">No matching employees found.</div>';
    }
    return filtered
      .map(function (m) {
        const isChecked = selectedSet.has(m.uid);
        const roleLabel = UI.formatRoleLabel(m.role);
        const roleCls = UI.isAdminRole(m.role)
          ? 'status-in-progress'
          : UI.isTeamLeadRole(m.role)
            ? 'priority-medium'
            : 'status-to-do';
        const subText = [m.employeeId, m.designation || roleLabel].filter(Boolean).join(' · ');
        return (
          '<label class="meet-participant-option">' +
            '<input type="checkbox" class="meet-part-checkbox" value="' + UI.escapeHtml(m.uid) + '"' +
              (isChecked ? ' checked' : '') +
            '>' +
            '<span class="meet-participant-info">' +
              '<span class="meet-participant-name">' + UI.escapeHtml(m.name) + '</span>' +
              '<span class="meet-participant-sub">' + UI.escapeHtml(subText) + '</span>' +
            '</span>' +
            '<span class="badge ' + roleCls + '">' + UI.escapeHtml(roleLabel) + '</span>' +
          '</label>'
        );
      })
      .join('');
  }

  const initType = isEdit ? existingMeeting.meetingType : 'Online';
  const defaultTitle = isEdit ? existingMeeting.title : '';
  const defaultDescription = isEdit ? existingMeeting.agenda || '' : '';
  const initMeetUrl = isEdit ? existingMeeting.meetUrl || '' : '';

  const bodyHtml =
    '<form id="meeting-modal-form">' +
      '<div id="meeting-form-error" class="form-error-box hidden"></div>' +
      '<div class="form-grid">' +
        '<div class="form-group full-width">' +
          '<label class="form-label" for="mtg-title">Meeting Title<span class="required-mark">*</span></label>' +
          '<input type="text" id="mtg-title" class="form-control" placeholder="e.g. Weekly Project Review" value="' + UI.escapeHtml(defaultTitle) + '" required>' +
        '</div>' +
        '<div class="form-group full-width">' +
          '<label class="form-label" for="mtg-agenda">Meeting Description</label>' +
          '<textarea id="mtg-agenda" class="form-control" placeholder="Describe the meeting purpose, topics, and key points...">' + UI.escapeHtml(defaultDescription) + '</textarea>' +
        '</div>' +
        '<div class="form-group">' +
          '<label class="form-label" for="mtg-required-count">Number of participants required<span class="required-mark">*</span></label>' +
          '<input type="number" id="mtg-required-count" class="form-control" min="1" max="50" value="' + existingInvitedCount + '" required>' +
        '</div>' +
        '<div class="form-group">' +
          '<label class="form-label" for="mtg-type">Meeting Mode<span class="required-mark">*</span></label>' +
          '<select id="mtg-type" class="form-control">' +
            '<option value="Online"' + (initType === 'Online' ? ' selected' : '') + '>Online (In-App Room / Google Meet)</option>' +
            '<option value="In-person"' + (initType === 'In-person' ? ' selected' : '') + '>In-person</option>' +
          '</select>' +
        '</div>' +
        '<div class="form-group">' +
          '<label class="form-label" for="mtg-date">Meeting Date<span class="required-mark">*</span></label>' +
          '<input type="date" id="mtg-date" class="form-control" value="' + UI.escapeHtml(isEdit ? existingMeeting.meetingDate : today) + '" required>' +
        '</div>' +
        '<div class="form-group">' +
          '<label class="form-label" for="mtg-time">Start Time<span class="required-mark">*</span></label>' +
          '<input type="time" id="mtg-time" class="form-control" value="' + UI.escapeHtml(isEdit ? existingMeeting.startTime : defaultTime) + '" required>' +
        '</div>' +
        '<div class="form-group full-width' + (initType === 'In-person' ? ' hidden' : '') + '" id="mtg-url-group">' +
          '<label class="form-label" for="mtg-meet-url">Google Meet URL (Optional)</label>' +
          '<input type="url" id="mtg-meet-url" class="form-control" placeholder="https://meet.google.com/abc-defg-hij" value="' + UI.escapeHtml(initMeetUrl) + '">' +
        '</div>' +
        '<div class="form-group full-width">' +
          '<div class="meet-picker-header">' +
            '<div>' +
              '<label class="form-label" style="margin-bottom:2px;">Select Participants (Employees)<span class="required-mark">*</span></label>' +
              '<div style="font-size:0.75rem; color:var(--text-muted);">Organizer: ' + UI.escapeHtml(organizerName) + ' (automatically included)</div>' +
            '</div>' +
            '<div class="meet-picker-actions">' +
              '<span id="mtg-part-counter" class="badge status-to-do"></span>' +
              '<button type="button" class="btn btn-ghost btn-sm" id="mtg-select-all">Select All</button>' +
              '<button type="button" class="btn btn-ghost btn-sm" id="mtg-clear-all">Clear</button>' +
            '</div>' +
          '</div>' +
          '<input type="search" id="mtg-part-search" class="form-control" placeholder="Search employees by name, ID, or designation..." style="margin-bottom:8px;">' +
          '<div id="mtg-part-list" class="meet-participant-picker">' + renderParticipantCheckboxes('') + '</div>' +
          '<div id="mtg-part-requirement-msg" style="font-size:0.78rem; margin-top:6px; color:var(--text-muted);"></div>' +
        '</div>' +
      '</div>' +
    '</form>';

  const footerHtml =
    '<button type="button" class="btn btn-secondary" id="mtg-modal-cancel">Cancel</button>' +
    '<button type="submit" form="meeting-modal-form" id="mtg-submit-btn" class="btn btn-primary">' +
      (isEdit ? 'Save Changes' : 'Create Meeting') +
    '</button>';

  UI.openModal({
    title: isEdit ? `Edit Meeting (${existingMeeting.meetingCode})` : 'Create Meet',
    bodyHtml,
    footerHtml,
    onMount: function (overlay) {
      const form = overlay.querySelector('#meeting-modal-form');
      const errBox = overlay.querySelector('#meeting-form-error');
      const reqCountInput = overlay.querySelector('#mtg-required-count');
      const typeSel = overlay.querySelector('#mtg-type');
      const urlGroup = overlay.querySelector('#mtg-url-group');
      const urlInput = overlay.querySelector('#mtg-meet-url');
      const partSearch = overlay.querySelector('#mtg-part-search');
      const partList = overlay.querySelector('#mtg-part-list');
      const partCounterEl = overlay.querySelector('#mtg-part-counter');
      const partReqMsgEl = overlay.querySelector('#mtg-part-requirement-msg');
      const submitBtn = overlay.querySelector('#mtg-submit-btn');

      function getRequiredCount() {
        const raw = parseInt(reqCountInput && reqCountInput.value ? reqCountInput.value : '0', 10);
        return Number.isFinite(raw) ? raw : 0;
      }

      function syncParticipantRequirementUi() {
        const reqCount = getRequiredCount();
        const selectedCount = selectedSet.size;
        if (partCounterEl) {
          partCounterEl.textContent = `${selectedCount} / ${Math.max(1, reqCount)} selected`;
          partCounterEl.className =
            'badge ' + (selectedCount >= 1 && reqCount >= 1 && selectedCount >= reqCount ? 'status-completed' : 'status-to-do');
        }
        const meetsCount = reqCount >= 1 && reqCount <= 50 && selectedCount >= 1 && selectedCount >= reqCount;
        if (partReqMsgEl) {
          if (selectableMembers.length === 0) {
            partReqMsgEl.textContent = 'Add at least one employee account before creating a meeting.';
            partReqMsgEl.style.color = '#dc2626';
          } else if (reqCount < 1 || reqCount > 50) {
            partReqMsgEl.textContent = 'Enter a valid number of participants required (1 to 50).';
            partReqMsgEl.style.color = '#dc2626';
          } else if (selectedCount === 0) {
            partReqMsgEl.textContent = `Select at least ${reqCount} participant${reqCount === 1 ? '' : 's'} before creating the meeting.`;
            partReqMsgEl.style.color = 'var(--text-muted)';
          } else if (selectedCount < reqCount) {
            const remaining = reqCount - selectedCount;
            partReqMsgEl.textContent = `Select ${remaining} more participant${remaining === 1 ? '' : 's'} to meet the required ${reqCount}.`;
            partReqMsgEl.style.color = '#d97706';
          } else {
            partReqMsgEl.textContent = `Ready: ${selectedCount} participant${selectedCount === 1 ? '' : 's'} selected (notifications will be sent automatically).`;
            partReqMsgEl.style.color = '#059669';
          }
        }
        if (submitBtn) {
          submitBtn.disabled = !meetsCount;
        }
      }

      if (typeSel && urlGroup) {
        typeSel.addEventListener('change', function () {
          urlGroup.classList.toggle('hidden', typeSel.value === 'In-person');
        });
      }

      if (reqCountInput) {
        reqCountInput.addEventListener('input', syncParticipantRequirementUi);
      }

      function bindCheckboxEvents() {
        const boxes = partList.querySelectorAll('.meet-part-checkbox');
        for (let i = 0; i < boxes.length; i++) {
          boxes[i].addEventListener('change', function (e) {
            const uid = e.target.value;
            if (e.target.checked) selectedSet.add(uid);
            else selectedSet.delete(uid);
            syncParticipantRequirementUi();
          });
        }
      }
      bindCheckboxEvents();
      syncParticipantRequirementUi();

      partSearch.addEventListener('input', function () {
        partList.innerHTML = renderParticipantCheckboxes(partSearch.value);
        bindCheckboxEvents();
      });

      overlay.querySelector('#mtg-select-all').addEventListener('click', function () {
        selectableMembers.forEach((m) => selectedSet.add(m.uid));
        partList.innerHTML = renderParticipantCheckboxes(partSearch.value);
        bindCheckboxEvents();
        syncParticipantRequirementUi();
      });

      overlay.querySelector('#mtg-clear-all').addEventListener('click', function () {
        selectedSet.clear();
        partList.innerHTML = renderParticipantCheckboxes(partSearch.value);
        bindCheckboxEvents();
        syncParticipantRequirementUi();
      });

      overlay.querySelector('#mtg-modal-cancel').addEventListener('click', UI.closeModal);

      form.addEventListener('submit', async function (e) {
        e.preventDefault();
        errBox.classList.add('hidden');

        if (!isEdit && (!activeSession || !UI.isManagerRole(activeSession.role))) {
          errBox.textContent = 'Only Admin or Team Leader accounts have permission to create meetings.';
          errBox.classList.remove('hidden');
          return;
        }

        const title = overlay.querySelector('#mtg-title').value.trim();
        const agenda = overlay.querySelector('#mtg-agenda').value.trim();
        const reqCount = getRequiredCount();
        const meetingDate = overlay.querySelector('#mtg-date').value;
        const startTime = overlay.querySelector('#mtg-time').value;
        const meetingType = typeSel.value;
        const meetUrl = meetingType === 'In-person' || !urlInput ? '' : urlInput.value.trim();
        const selectedEmployees = Array.from(selectedSet);

        if (!title || !meetingDate || !startTime) {
          errBox.textContent = 'Please enter Meeting Title, Date, and Start Time.';
          errBox.classList.remove('hidden');
          return;
        }
        if (reqCount < 1 || reqCount > 50) {
          errBox.textContent = 'Please enter a valid number of participants required (1 to 50).';
          errBox.classList.remove('hidden');
          return;
        }
        if (selectedEmployees.length < 1 || selectedEmployees.length < reqCount) {
          errBox.textContent = `Please select at least ${reqCount} participant${reqCount === 1 ? '' : 's'} before creating the meeting.`;
          errBox.classList.remove('hidden');
          return;
        }

        const participantIds = organizerUid
          ? [organizerUid, ...selectedEmployees.filter((uid) => uid !== organizerUid)]
          : selectedEmployees;

        if (submitBtn) submitBtn.disabled = true;
        try {
          if (isEdit) {
            await API.updateMeeting(
              existingMeeting.id,
              { title, agenda, meetingDate, startTime, meetingType, meetUrl, participantIds },
              cachedDirectory,
              activeSession
            );
            UI.closeModal();
            UI.showToast('Meeting updated and any newly invited participants were notified.', 'success');
          } else {
            const created = await API.createMeeting(
              { title, agenda, meetingDate, startTime, meetingType, meetUrl, participantIds },
              cachedDirectory,
              activeSession
            );
            UI.closeModal();
            const notifiedCount =
              typeof created.notifiedCount === 'number'
                ? created.notifiedCount
                : selectedEmployees.length;
            UI.showToast(
              `Meeting created and notifications sent to ${notifiedCount} selected participant${notifiedCount === 1 ? '' : 's'}.`,
              'success'
            );
            openMeetingRoomView(created.id, { triggerEvent: 'create-meeting:open-room' });
          }
        } catch (err) {
          errBox.textContent = formatErrorWithDiag(err, 'Could not save meeting.');
          errBox.classList.remove('hidden');
        } finally {
          syncParticipantRequirementUi();
        }
      });
    }
  });
}

/* ---------------- Simplified Meetings List View ---------------- */
function renderStatusBadge(status) {
  if (status === 'Ongoing') {
    return '<span class="meet-status-text is-ongoing">Ongoing</span>';
  }
  if (status === 'Completed') {
    return '<span class="meet-status-text is-completed">Completed</span>';
  }
  return '<span class="meet-status-text is-upcoming">Upcoming</span>';
}

function renderMeetingListCard(mtg) {
  const isAdmin = Boolean(activeSession && UI.isAdminRole(activeSession.role));
  const isCreatorOrAdmin = Boolean(
    activeSession && (isAdmin || mtg.createdBy === activeSession.uid)
  );
  const participantsLabel =
    mtg.participantNames && mtg.participantNames.length > 0
      ? mtg.participantNames.join(', ')
      : mtg.createdByName || 'Participants';

  const isUserActiveInMtg = Boolean(
    activeSession &&
      Array.isArray(mtg.activeParticipantIds) &&
      mtg.activeParticipantIds.includes(activeSession.uid) &&
      !sessionSteppedOutMeetingIds.has(mtg.id)
  );
  const isLeavingCard = inFlightLeaveIds.has(mtg.id) || pendingLeaveFlowIds.has(mtg.id);

  let statusLabelHtml = renderStatusBadge(mtg.status);
  if (!isAdmin && mtg.status !== 'Completed') {
    statusLabelHtml = isUserActiveInMtg
      ? '<span class="meet-status-text is-ongoing">In Meeting</span>'
      : '<span class="meet-status-text is-invited">Invited</span>';
  }

  const safeMeetUrl = mtg.meetingType !== 'In-person' ? getSafeHttpUrl(mtg.meetUrl) : '';
  const googleMeetLinkHtml =
    safeMeetUrl && mtg.status !== 'Completed'
      ? `<a href="${UI.escapeHtml(safeMeetUrl)}" target="_blank" rel="noopener noreferrer" class="btn btn-secondary btn-sm mtg-google-meet-link">Join Google Meet</a>`
      : '';

  let actionsHtml = '';
  if (mtg.status === 'Completed') {
    actionsHtml =
      `<button type="button" class="btn btn-primary btn-sm mtg-enter-btn" data-mtg-id="${UI.escapeHtml(mtg.id)}">Take Notes</button>` +
      (isCreatorOrAdmin
        ? `<button type="button" class="btn-icon-square is-danger mtg-delete-btn" data-mtg-id="${UI.escapeHtml(mtg.id)}" title="Delete meeting" aria-label="Delete meeting">` +
            '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>' +
          '</button>'
        : '');
  } else {
    const leaveCardBtn = isUserActiveInMtg
      ? `<button type="button" class="btn btn-secondary btn-sm mtg-leave-btn" data-mtg-id="${UI.escapeHtml(mtg.id)}"${isLeavingCard ? ' disabled' : ''}>${isLeavingCard ? 'Leaving...' : 'Leave'}</button>`
      : '';
    const enterBtnLabel = isUserActiveInMtg
      ? 'Open Meeting'
      : mtg.status === 'Upcoming' && isCreatorOrAdmin
        ? 'Start Meeting'
        : 'Join Meeting';
    actionsHtml =
      `<button type="button" class="btn btn-primary btn-sm mtg-join-room-btn" data-mtg-id="${UI.escapeHtml(mtg.id)}">${enterBtnLabel}</button>` +
      googleMeetLinkHtml +
      leaveCardBtn +
      (isCreatorOrAdmin
        ? `<button type="button" class="btn btn-secondary btn-sm mtg-edit-btn" data-mtg-id="${UI.escapeHtml(mtg.id)}">Edit</button>` +
          `<button type="button" class="btn-icon-square is-danger mtg-delete-btn" data-mtg-id="${UI.escapeHtml(mtg.id)}" title="Delete meeting" aria-label="Delete meeting">` +
            '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="3 6 5 6 21 6"></polyline><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2"></path></svg>' +
          '</button>'
        : '');
  }

  return (
    `<article class="meet-card is-clickable${mtg.status === 'Completed' ? ' is-completed-card' : ''}" data-mtg-id="${UI.escapeHtml(mtg.id)}">` +
      '<div class="meet-card-main">' +
        '<div class="meet-card-title-row">' +
          `<span class="meet-card-title">${UI.escapeHtml(mtg.title)}</span>` +
          '<span class="meet-card-inline-meta">' +
            `<span class="mono">${UI.escapeHtml(mtg.meetingCode)}</span>` +
            '<span aria-hidden="true">&middot;</span>' +
            statusLabelHtml +
            '<span aria-hidden="true">&middot;</span>' +
            `<span>${UI.escapeHtml(mtg.meetingType || 'Online')}</span>` +
          '</span>' +
        '</div>' +
        '<div class="meet-card-meta">' +
          `<span>${UI.escapeHtml(UI.formatDate(mtg.meetingDate))} at ${UI.escapeHtml(mtg.startTime)}</span>` +
          '<span aria-hidden="true">&middot;</span>' +
          `<span>Organizer: ${UI.escapeHtml(mtg.createdByName || 'Organizer')}</span>` +
          '<span aria-hidden="true">&middot;</span>' +
          `<span>Invited: ${UI.escapeHtml(participantsLabel)}</span>` +
          (mtg.status !== 'Completed'
            ? `<span aria-hidden="true">&middot;</span><span>Active: ${mtg.activeParticipantIds.length}</span>`
            : '') +
        '</div>' +
        (mtg.agenda
          ? `<div class="meet-card-notes"><strong>Description:</strong> ${UI.escapeHtml(mtg.agenda)}</div>`
          : '') +
      '</div>' +
      `<div class="meet-card-actions">${actionsHtml}</div>` +
    '</article>'
  );
}

function renderMeetingsOverview(container) {
  const canCreateMeet = Boolean(activeSession && UI.isManagerRole(activeSession.role));

  const sortedMeetings = [...cachedMeetings].sort(function (a, b) {
    const aDone = a.status === 'Completed' ? 1 : 0;
    const bDone = b.status === 'Completed' ? 1 : 0;
    if (aDone !== bDone) return aDone - bDone;
    const aKey = `${a.meetingDate || ''}T${a.startTime || '00:00'}`;
    const bKey = `${b.meetingDate || ''}T${b.startTime || '00:00'}`;
    return bKey.localeCompare(aKey);
  });

  const listHtml =
    sortedMeetings.length === 0
      ? UI.emptyStateHtml(
          'No meetings yet',
          canCreateMeet
            ? 'Click Create Meet to schedule a meeting, select participants, and notify them automatically.'
            : 'You have not been invited to any meetings yet. You will be notified when an Admin or Team Lead schedules a meeting.'
        )
      : '<div class="meet-list">' +
          sortedMeetings.map((m) => renderMeetingListCard(m)).join('') +
        '</div>';

  const headerActionsHtml = canCreateMeet
    ? '<div class="page-actions">' +
        '<button type="button" id="meet-create-btn" class="btn btn-primary">Create Meet</button>' +
      '</div>'
    : '';

  container.innerHTML =
    '<div class="page-header">' +
      '<div>' +
        '<h1 class="page-title">Meetings</h1>' +
        `<p class="page-subtitle">${canCreateMeet ? 'Create meetings, select participants to notify automatically, join rooms, and take notes.' : 'View meetings you are invited to, join active rooms, and take notes during meetings.'}</p>` +
      '</div>' +
      headerActionsHtml +
    '</div>' +

    '<div class="panel">' +
      `<div class="panel-body">${listHtml}</div>` +
    '</div>';

  const createBtn = container.querySelector('#meet-create-btn');
  if (createBtn && canCreateMeet) {
    createBtn.addEventListener('click', function () {
      openMeetingFormModal(null);
    });
  }

  const cards = container.querySelectorAll('.meet-card[data-mtg-id]');
  for (let cIdx = 0; cIdx < cards.length; cIdx++) {
    cards[cIdx].addEventListener('click', function (e) {
      if (e.target && typeof e.target.closest === 'function' && e.target.closest('.meet-card-actions')) {
        return;
      }
      const id = e.currentTarget.getAttribute('data-mtg-id');
      if (id) enterAndOpenMeetingRoom(id, 'card:open-room');
    });
  }

  const joinRoomBtns = container.querySelectorAll('.mtg-join-room-btn');
  for (let jIdx = 0; jIdx < joinRoomBtns.length; jIdx++) {
    joinRoomBtns[jIdx].addEventListener('click', function (e) {
      e.stopPropagation();
      const id = e.currentTarget.getAttribute('data-mtg-id');
      if (id) {
        enterAndOpenMeetingRoom(id, 'card:join-meeting');
      }
    });
  }

  const googleMeetLinks = container.querySelectorAll('.mtg-google-meet-link');
  for (let gIdx = 0; gIdx < googleMeetLinks.length; gIdx++) {
    googleMeetLinks[gIdx].addEventListener('click', function (e) {
      e.stopPropagation();
    });
  }

  const leaveCardBtns = container.querySelectorAll('.mtg-leave-btn');
  for (let lIdx = 0; lIdx < leaveCardBtns.length; lIdx++) {
    leaveCardBtns[lIdx].addEventListener('click', function (e) {
      e.stopPropagation();
      const id = e.currentTarget.getAttribute('data-mtg-id');
      const m = cachedMeetings.find((item) => item.id === id);
      if (m) {
        handleLeaveMeetingFlow(m, 'card:leave-meeting', null);
      }
    });
  }

  const enterBtns = container.querySelectorAll('.mtg-enter-btn');
  for (let eIdx = 0; eIdx < enterBtns.length; eIdx++) {
    enterBtns[eIdx].addEventListener('click', function (e) {
      e.stopPropagation();
      openMeetingRoomView(e.currentTarget.getAttribute('data-mtg-id'), {
        triggerEvent: 'button:open-meeting-details'
      });
    });
  }

  const editBtns = container.querySelectorAll('.mtg-edit-btn');
  for (let edIdx = 0; edIdx < editBtns.length; edIdx++) {
    editBtns[edIdx].addEventListener('click', function (e) {
      e.stopPropagation();
      const id = e.currentTarget.getAttribute('data-mtg-id');
      const m = cachedMeetings.find((item) => item.id === id);
      if (m) openMeetingFormModal(m);
    });
  }

  const delBtns = container.querySelectorAll('.mtg-delete-btn');
  for (let dIdx = 0; dIdx < delBtns.length; dIdx++) {
    delBtns[dIdx].addEventListener('click', function (e) {
      e.stopPropagation();
      const id = e.currentTarget.getAttribute('data-mtg-id');
      const m = cachedMeetings.find((item) => item.id === id);
      if (!m) return;
      UI.confirmDialog({
        title: 'Delete Meeting',
        message: `Delete "${m.title}" (${m.meetingCode}) and its meeting room chat and participant records?`,
        confirmLabel: 'Delete Meeting',
        confirmVariant: 'danger',
        onConfirm: async function () {
          try {
            await API.deleteMeeting(m.id);
            if (roomNotesDraft.meetingId === m.id) resetRoomNotesDraft(null);
            sessionTranscriptsByMeeting.delete(m.id);
            UI.showToast('Meeting deleted.', 'info');
          } catch (err) {
            UI.showToast(err.message || 'Could not delete meeting.', 'error');
          }
        }
      });
    });
  }
}

/* ---------------- Enter / Join & Leave Helpers ---------------- */

async function enterAndOpenMeetingRoom(meetingId, triggerEvent = 'ui:join-meeting') {
  if (!meetingId || !activeSession || !activeSession.uid) return;
  const mtg =
    (activeMeetingRoom && activeMeetingRoom.id === meetingId ? activeMeetingRoom : null) ||
    cachedMeetings.find((item) => item.id === meetingId);

  if (mtg && mtg.status !== 'Completed') {
    const isInvited = Array.isArray(mtg.participantIds) && mtg.participantIds.includes(activeSession.uid);
    const alreadyActive =
      Array.isArray(mtg.activeParticipantIds) &&
      mtg.activeParticipantIds.includes(activeSession.uid) &&
      !sessionSteppedOutMeetingIds.has(meetingId);

    if (isInvited && !alreadyActive) {
      try {
        await API.joinMeetingRoom(meetingId, activeSession, {
          isExplicitUserAction: true,
          operationType: 'explicit-user-action',
          hasActiveRoom: true,
          triggerEvent
        });
        sessionSteppedOutMeetingIds.delete(meetingId);
      } catch (err) {
        UI.showToast(formatErrorWithDiag(err, 'Could not join meeting room.'), 'error');
      }
    }
  }

  openMeetingRoomView(meetingId, { triggerEvent });
}

async function executeLeaveMeeting(meeting, triggerEvent, expectedToken, closeAfterLeave = true) {
  const meetingId = meeting && meeting.id;
  if (!meetingId || !activeSession || inFlightLeaveIds.has(meetingId)) return;

  inFlightLeaveIds.add(meetingId);
  renderCurrentMeetScreen();
  try {
    if (audioRec.status === 'recording' && audioRec.meetingId === meetingId) {
      try {
        UI.showToast('Stopping AI recording and transcribing conversation with Gemini...', 'info');
        await stopAndTranscribeCurrentRecording({
          skipFirestoreStop: true,
          isExplicitUserAction: true,
          triggerEvent,
          expectedRoomToken: typeof expectedToken === 'number' ? expectedToken : activeRoomSessionToken
        });
      } catch (recErr) {
        console.warn('[TaskFlow] Could not finalize recording before leaving:', recErr);
      }
    }

    if (roomNotesDraft.meetingId === meetingId && roomNotesDraft.dirty) {
      try {
        await flushFirestoreNotesSave(meetingId);
      } catch (notesErr) {
        console.warn('[TaskFlow] Could not flush notes before leaving:', notesErr);
      }
    }

    const latestTranscriptsSnapshot = getCombinedTranscripts(
      meetingId,
      roomState && roomState.meeting && roomState.meeting.id === meetingId ? roomState.transcripts : []
    );

    const combinedTranscriptText = latestTranscriptsSnapshot
      .map((seg) => (seg && seg.text ? `${seg.speakerName || 'Speaker'}: ${seg.text}` : ''))
      .filter(Boolean)
      .join('\n')
      .trim();

    if (combinedTranscriptText) {
      try {
        await API.saveMeetingTranscriptNote(meetingId, combinedTranscriptText, meeting.agenda || '', activeSession);
      } catch (transSaveErr) {
        console.warn('[TaskFlow] Could not persist transcript note before leaving:', transSaveErr);
      }
    }

    stopRoomMediaResources('leave-meeting');
    try {
      await WebRTC.hangupActiveCall({
        reason: 'left-room',
        notifyPeer: true,
        isExplicitUserAction: true,
        triggerEvent
      });
    } catch (rtcErr) {
      console.warn('[TaskFlow] WebRTC hangup during leave:', rtcErr);
    }

    let res = null;
    try {
      res = await API.leaveMeetingRoom(meetingId, activeSession, {
        isExplicitUserAction: true,
        operationType: 'explicit-user-action',
        hasActiveRoom: true,
        triggerEvent
      });
    } catch (leaveErr) {
      console.warn('[TaskFlow] Could not sync meeting leave state to Firestore:', leaveErr);
      sessionSteppedOutMeetingIds.add(meetingId);
      UI.showToast('You left the meeting.', 'info');
      if (closeAfterLeave && activeMeetingRoomId === meetingId) {
        closeMeetingRoomView('leave:local-fallback');
      }
      return;
    }

    if (res && res.alreadyCompleted) {
      sessionSteppedOutMeetingIds.delete(meetingId);
      UI.showToast('This meeting has already been completed.', 'info');
      if (closeAfterLeave && activeMeetingRoomId === meetingId) {
        closeMeetingRoomView('leave:already-completed');
      }
      return;
    }
    if (res && res.notActiveInRoom) {
      sessionSteppedOutMeetingIds.delete(meetingId);
      if (closeAfterLeave && activeMeetingRoomId === meetingId) {
        closeMeetingRoomView('leave:not-active');
      } else {
        UI.showToast('You left the meeting view.', 'info');
      }
      return;
    }
    if (!res || res.skipped) {
      sessionSteppedOutMeetingIds.add(meetingId);
      if (closeAfterLeave && activeMeetingRoomId === meetingId) {
        closeMeetingRoomView('leave:skipped');
      }
      return;
    }

    sessionSteppedOutMeetingIds.delete(meetingId);
    if (res.autoCompleted) {
      UI.showToast('Meeting ended.', 'info');
    } else {
      UI.showToast('You left the meeting. It remains Ongoing while others are still in the room.', 'info');
    }

    if (closeAfterLeave && activeMeetingRoomId === meetingId) {
      closeMeetingRoomView('leave:completed');
    }
  } finally {
    inFlightLeaveIds.delete(meetingId);
    renderCurrentMeetScreen();
  }
}

async function handleLeaveMeetingFlow(meeting, triggerEvent = 'button:leave-meeting', expectedToken = null, closeAfterLeave = false) {
  const meetingId = meeting && meeting.id;
  if (!meetingId || !activeSession || inFlightLeaveIds.has(meetingId) || pendingLeaveFlowIds.has(meetingId)) {
    return;
  }

  pendingLeaveFlowIds.add(meetingId);
  renderCurrentMeetScreen();
  try {
    await executeLeaveMeeting(meeting, triggerEvent, expectedToken, closeAfterLeave);
  } finally {
    pendingLeaveFlowIds.delete(meetingId);
    renderCurrentMeetScreen();
  }
}

/* ---------------- Local Media Controls Inside Room ---------------- */
async function toggleRoomMicrophone(meetingId) {
  if (!activeMeetingRoomId || activeMeetingRoomId !== meetingId) return;
  if (roomUi.micStream) {
    const audioTracks = roomUi.micStream.getAudioTracks();
    const hasLiveTrack = audioTracks.some((t) => t.readyState === 'live');
    if (hasLiveTrack) {
      const nextOn = !roomUi.micOn;
      audioTracks.forEach((t) => {
        t.enabled = nextOn;
      });
      roomUi.micOn = nextOn;
      WebRTC.setLocalMedia(getLocalMediaSnapshot());
      renderCurrentMeetScreen();
      return;
    }
    stopMediaTracks(roomUi.micStream);
    roomUi.micStream = null;
  }

  if (!navigator.mediaDevices || typeof navigator.mediaDevices.getUserMedia !== 'function') {
    UI.showToast('Microphone is not supported in this browser.', 'error');
    return;
  }
  try {
    const stream = await navigator.mediaDevices.getUserMedia({
      audio: { echoCancellation: true, noiseSuppression: true },
      video: false
    });
    if (!isActiveRoomSession(meetingId)) {
      stopMediaTracks(stream);
      return;
    }
    roomUi.micStream = stream;
    roomUi.micOn = true;
    WebRTC.setLocalMedia(getLocalMediaSnapshot());
    renderCurrentMeetScreen();
  } catch (err) {
    const name = err && err.name ? err.name : '';
    UI.showToast(
      name === 'NotAllowedError' || name === 'PermissionDeniedError'
        ? 'Microphone permission was denied in your browser.'
        : (err && err.message) || 'Could not access microphone.',
      'error'
    );
  }
}

async function toggleRoomCamera(meetingId) {
  if (!activeMeetingRoomId || activeMeetingRoomId !== meetingId) return;
  if (roomUi.camOn && roomUi.camStream) {
    stopMediaTracks(roomUi.camStream);
    roomUi.camStream = null;
    roomUi.camOn = false;
    WebRTC.setLocalMedia(getLocalMediaSnapshot());
    renderCurrentMeetScreen();
    return;
  }

  if (!navigator.mediaDevices || typeof navigator.mediaDevices.getUserMedia !== 'function') {
    UI.showToast('Camera is not supported in this browser.', 'error');
    return;
  }
  try {
    const stream = await navigator.mediaDevices.getUserMedia({
      video: { width: { ideal: 1280 }, height: { ideal: 720 }, facingMode: 'user' },
      audio: false
    });
    if (!isActiveRoomSession(meetingId)) {
      stopMediaTracks(stream);
      return;
    }
    roomUi.camStream = stream;
    roomUi.camOn = true;
    WebRTC.setLocalMedia(getLocalMediaSnapshot());
    renderCurrentMeetScreen();
  } catch (err) {
    const name = err && err.name ? err.name : '';
    UI.showToast(
      name === 'NotAllowedError' || name === 'PermissionDeniedError'
        ? 'Camera permission was denied in your browser.'
        : (err && err.message) || 'Could not access camera.',
      'error'
    );
  }
}

async function toggleRoomScreenShare(meetingId) {
  if (!activeMeetingRoomId || activeMeetingRoomId !== meetingId) return;
  if (roomUi.screenOn && roomUi.screenStream) {
    stopMediaTracks(roomUi.screenStream);
    roomUi.screenStream = null;
    roomUi.screenOn = false;
    WebRTC.setLocalMedia(getLocalMediaSnapshot());
    renderCurrentMeetScreen();
    return;
  }

  if (!navigator.mediaDevices || typeof navigator.mediaDevices.getDisplayMedia !== 'function') {
    UI.showToast('Screen sharing is not supported in this browser.', 'error');
    return;
  }
  try {
    const stream = await navigator.mediaDevices.getDisplayMedia({ video: true, audio: false });
    if (!isActiveRoomSession(meetingId)) {
      stopMediaTracks(stream);
      return;
    }
    roomUi.screenStream = stream;
    roomUi.screenOn = true;
    const videoTrack = stream.getVideoTracks()[0];
    if (videoTrack) {
      videoTrack.addEventListener('ended', function () {
        roomUi.screenStream = null;
        roomUi.screenOn = false;
        WebRTC.setLocalMedia(getLocalMediaSnapshot());
        renderCurrentMeetScreen();
      });
    }
    WebRTC.setLocalMedia(getLocalMediaSnapshot());
    renderCurrentMeetScreen();
  } catch (err) {
    if (err && err.name !== 'AbortError' && err.name !== 'NotAllowedError') {
      UI.showToast((err && err.message) || 'Could not start screen sharing.', 'error');
    }
  }
}

let isSyncingWebRtcContext = false;

function handleWebRtcMeshStateChange() {
  if (isSyncingWebRtcContext) return;
  if (activeMeetingRoomId && meetViewMounted) {
    renderCurrentMeetScreen();
  }
}

/* ---------------- Meeting Room & MoM Details View ---------------- */
function openMeetingRoomView(meetingId, options = {}) {
  const cleanId = String(meetingId || '').trim();
  const triggerEvent = (options && options.triggerEvent) || 'ui:open-meeting-room';
  if (!cleanId || !meetViewMounted) {
    logMeetLifecycle('openMeetingRoomView:ignored', {
      triggerEvent,
      targetMeetingId: cleanId || null,
      operationType: 'read-only-navigation'
    });
    return;
  }

  if (roomUnsub) {
    roomUnsub();
    roomUnsub = null;
  }
  stopLocalRecordingSilently('openMeetingRoomView:reset-prior');
  stopRoomMediaResources('openMeetingRoomView:reset-prior');
  WebRTC.setOnStateChange(null);
  WebRTC.cleanup({ triggerEvent: 'openMeetingRoomView:reset-prior' });

  activeRoomSessionToken += 1;
  const capturedToken = activeRoomSessionToken;
  activeMeetingRoomId = cleanId;
  activeMeetingRoom = null;
  roomState = null;
  resetRoomUiForMeeting(cleanId);
  WebRTC.setOnStateChange(handleWebRtcMeshStateChange);

  logMeetLifecycle('openMeetingRoomView', {
    triggerEvent,
    targetMeetingId: cleanId,
    operationType: 'read-only-navigation'
  });

  roomUnsub = API.subscribeMeetingRoom(
    cleanId,
    function (data) {
      if (!meetViewMounted || activeMeetingRoomId !== cleanId || activeRoomSessionToken !== capturedToken) {
        logMeetLifecycle('subscribeMeetingRoom:stale-callback-ignored', {
          triggerEvent: 'snapshot:room-update',
          targetMeetingId: cleanId,
          operationType: 'read-only-navigation'
        });
        return;
      }
      roomState = data;
      activeMeetingRoom = (data && data.meeting) || null;
      if (data && data.meeting && data.meeting.id === cleanId) {
        syncNotesDraftFromFirestore(cleanId, data.notes || null, data.notesError || '');
        const m = data.meeting;
        const parts = data.participants || [];
        const selfPart = activeSession ? parts.find((p) => p.uid === activeSession.uid) : null;
        const steppedOut = Boolean(
          activeSession &&
            Array.isArray(m.activeParticipantIds) &&
            m.activeParticipantIds.includes(activeSession.uid) &&
            ((selfPart && selfPart.hasJoined && !selfPart.inRoom) || sessionSteppedOutMeetingIds.has(cleanId))
        );
        const userInRoom = Boolean(
          activeSession &&
            m.status !== 'Completed' &&
            Array.isArray(m.activeParticipantIds) &&
            m.activeParticipantIds.includes(activeSession.uid) &&
            !steppedOut
        );

        isSyncingWebRtcContext = true;
        try {
          if (m.status === 'Completed' || !userInRoom) {
            WebRTC.cleanup({ triggerEvent: 'snapshot:not-in-active-room' });
          } else {
            WebRTC.syncRoomContext({
              activeMeetingRoomId: cleanId,
              roomSessionToken: capturedToken,
              meeting: m,
              participants: parts,
              session: activeSession,
              isCompleted: false,
              isInRoom: true
            });
            WebRTC.setLocalMedia(getLocalMediaSnapshot());
          }
        } finally {
          isSyncingWebRtcContext = false;
        }
      }
      renderCurrentMeetScreen();
    },
    function (err) {
      if (!meetViewMounted || activeMeetingRoomId !== cleanId || activeRoomSessionToken !== capturedToken) {
        return;
      }
      if (activeMeetContainer) {
        const cleanMsg = UI.formatActionErrorMessage(
          err,
          'You may not be an invited participant for this private meeting.'
        );
        activeMeetContainer.innerHTML =
          '<div class="panel"><div class="panel-body">' +
          UI.emptyStateHtml('Unable to access meeting', cleanMsg) +
          '</div></div>';
      }
    }
  );

  renderCurrentMeetScreen();
}

function closeMeetingRoomView(triggerEvent = 'button:back-to-meetings') {
  const safeTrigger = typeof triggerEvent === 'string' ? triggerEvent : 'button:back-to-meetings';
  if (!activeMeetingRoomId && !activeMeetingRoom && !roomUnsub && !roomState) {
    return;
  }

  const prevId = activeMeetingRoomId;
  if (prevId && roomNotesDraft.meetingId === prevId && roomNotesDraft.dirty) {
    flushFirestoreNotesSave(prevId);
  }
  logMeetLifecycle('closeMeetingRoomView', {
    triggerEvent: safeTrigger,
    targetMeetingId: prevId,
    operationType: 'cleanup'
  });

  UI.closeModal();
  stopLocalRecordingSilently(safeTrigger);
  stopRoomMediaResources(safeTrigger);
  WebRTC.setOnStateChange(null);
  WebRTC.cleanup({ triggerEvent: safeTrigger });
  if (roomUnsub) {
    roomUnsub();
    roomUnsub = null;
  }
  activeRoomSessionToken += 1;
  activeMeetingRoomId = null;
  activeMeetingRoom = null;
  roomState = null;
  roomUi.meetingId = null;
  resetRoomNotesDraft(null);
  renderCurrentMeetScreen();
}

function buildMeetingShareLink(meetingId) {
  const url = new URL(window.location.href);
  url.searchParams.set('meeting', meetingId);
  url.hash = '#meet';
  return url.toString();
}

function syncRoomMediaElements(container, peerStates = {}) {
  if (!container) return;
  const camVideo = container.querySelector('#meet-local-cam-video');
  if (camVideo) {
    const targetStream = roomUi.camOn && roomUi.camStream ? roomUi.camStream : null;
    if (camVideo.srcObject !== targetStream) {
      camVideo.srcObject = targetStream;
      if (targetStream) {
        camVideo.muted = true;
        camVideo.play().catch(() => {});
      }
    }
  }
  const screenVideo = container.querySelector('#meet-screen-video');
  if (screenVideo) {
    const targetScreen = roomUi.screenOn && roomUi.screenStream ? roomUi.screenStream : null;
    if (screenVideo.srcObject !== targetScreen) {
      screenVideo.srcObject = targetScreen;
      if (targetScreen) {
        screenVideo.muted = true;
        screenVideo.play().catch(() => {});
      }
    }
  }

  const remoteCamEls = container.querySelectorAll('video[data-remote-cam-uid]');
  for (let i = 0; i < remoteCamEls.length; i++) {
    const el = remoteCamEls[i];
    const uid = el.getAttribute('data-remote-cam-uid');
    const ps = uid ? peerStates[uid] : null;
    const target = ps && ps.camOn && ps.camStream ? ps.camStream : null;
    if (el.srcObject !== target) {
      el.srcObject = target;
      if (target) {
        el.muted = true;
        el.play().catch(() => {});
      }
    }
  }

  const remoteScreenEls = container.querySelectorAll('video[data-remote-screen-uid]');
  for (let i = 0; i < remoteScreenEls.length; i++) {
    const el = remoteScreenEls[i];
    const uid = el.getAttribute('data-remote-screen-uid');
    const ps = uid ? peerStates[uid] : null;
    const target = ps && ps.screenOn && ps.screenStream ? ps.screenStream : null;
    if (el.srcObject !== target) {
      el.srcObject = target;
      if (target) {
        el.muted = true;
        el.play().catch(() => {});
      }
    }
  }

  const remoteAudioEls = container.querySelectorAll('audio[data-remote-audio-uid]');
  for (let i = 0; i < remoteAudioEls.length; i++) {
    const el = remoteAudioEls[i];
    const uid = el.getAttribute('data-remote-audio-uid');
    const ps = uid ? peerStates[uid] : null;
    const target = ps && ps.audioStream ? ps.audioStream : null;
    if (el.srcObject !== target) {
      el.srcObject = target;
      if (target) {
        el.muted = false;
        el.play().catch(() => {});
      }
    }
  }
}

function updateRoomTimerDom(container, meeting) {
  if (!container || !meeting) return;
  const el = container.querySelector('#meet-room-elapsed-timer');
  if (!el) return;
  const startMs = meeting.startedAt ? Date.parse(meeting.startedAt) : NaN;
  const elapsed = Number.isFinite(startMs) ? Math.max(0, Date.now() - startMs) : 0;
  el.textContent = formatTimer(elapsed);
}

function renderActiveMeetingStudio(
  container,
  meeting,
  participants,
  messages,
  firestoreNotes = null,
  notesError = ''
) {
  resetRoomUiForMeeting(meeting.id);
  syncNotesDraftFromFirestore(meeting.id, firestoreNotes, notesError);
  const peerStates = WebRTC.getPeerStates();

  const isAdmin = Boolean(activeSession && UI.isAdminRole(activeSession.role));
  const isCreatorOrAdmin = Boolean(activeSession && (isAdmin || meeting.createdBy === activeSession.uid));
  const isInvited = Boolean(activeSession && meeting.participantIds.includes(activeSession.uid));
  const selfPart = activeSession ? participants.find((p) => p.uid === activeSession.uid) : null;
  const hasSteppedOut = Boolean(
    activeSession &&
      meeting.activeParticipantIds.includes(activeSession.uid) &&
      ((selfPart && selfPart.hasJoined && !selfPart.inRoom) || sessionSteppedOutMeetingIds.has(meeting.id))
  );
  const isInRoom = Boolean(
    activeSession &&
      meeting.activeParticipantIds.includes(activeSession.uid) &&
      !hasSteppedOut
  );
  const isLeavingThisRoom = inFlightLeaveIds.has(meeting.id) || pendingLeaveFlowIds.has(meeting.id);
  const isLocalRecording = audioRec.status === 'recording' && audioRec.meetingId === meeting.id;
  const isLocalTranscribing = audioRec.status === 'transcribing' && audioRec.meetingId === meeting.id;

  // Build participant roster
  const participantMap = new Map();
  const empIdByUid = new Map();
  meeting.participantIds.forEach((uid, idx) => {
    const empId =
      Array.isArray(meeting.participantEmployeeIds) && meeting.participantEmployeeIds[idx]
        ? meeting.participantEmployeeIds[idx]
        : '';
    if (uid && empId) empIdByUid.set(uid, empId);
  });
  participants.forEach((p) => {
    participantMap.set(p.uid, {
      ...p,
      employeeId: p.employeeId || empIdByUid.get(p.uid) || '',
      inRoom: Boolean(p.inRoom) && meeting.activeParticipantIds.includes(p.uid)
    });
  });
  meeting.participantIds.forEach((uid, idx) => {
    if (!participantMap.has(uid)) {
      participantMap.set(uid, {
        uid,
        employeeId: empIdByUid.get(uid) || '',
        name: meeting.participantNames[idx] || 'Participant',
        role: 'employee',
        designation: '',
        inRoom: meeting.activeParticipantIds.includes(uid),
        hasJoined: false
      });
    }
  });
  const rosterList = Array.from(participantMap.values());

  // Determine stage tiles: active participants in room (always keep self first if in room, or fallback preview of self)
  const stageMembers = [];
  const addedUids = new Set();
  if (activeSession && isInRoom) {
    const selfInfo = participantMap.get(activeSession.uid) || {
      uid: activeSession.uid,
      name: activeSession.name,
      role: activeSession.role
    };
    stageMembers.push({ ...selfInfo, isSelf: true });
    addedUids.add(activeSession.uid);
  }
  meeting.activeParticipantIds.forEach((uid) => {
    if (!uid || addedUids.has(uid)) return;
    addedUids.add(uid);
    const info = participantMap.get(uid) || { uid, name: 'Participant', role: 'employee' };
    stageMembers.push({ ...info, isSelf: false });
  });
  if (stageMembers.length === 0 && activeSession) {
    stageMembers.push({
      uid: activeSession.uid,
      name: activeSession.name,
      role: activeSession.role,
      isSelf: true,
      notJoinedYet: true
    });
  }

  const remoteScreenShares = stageMembers
    .filter((m) => !m.isSelf && peerStates[m.uid] && peerStates[m.uid].screenOn && peerStates[m.uid].screenStream)
    .map((m) => ({ uid: m.uid, name: m.name }));

  const hasScreenShare = Boolean(roomUi.screenOn || remoteScreenShares.length > 0);
  const activeCount = meeting.activeParticipantIds.length;
  const totalTileCount = stageMembers.length;
  const colsClass = hasScreenShare
    ? `is-screen-sharing${roomUi.layoutMode === 'speaker' ? ' is-bottom-strip' : ''}`
    : roomUi.layoutMode === 'speaker'
      ? 'is-speaker-layout'
      : totalTileCount <= 1
        ? 'cols-1'
        : totalTileCount <= 4
          ? 'cols-2'
          : 'cols-3';

  const micSlashSvg =
    '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
      '<line x1="1" y1="1" x2="23" y2="23"></line>' +
      '<path d="M9 9v3a3 3 0 0 0 5.12 2.12M15 9.34V4a3 3 0 0 0-5.94-.6"></path>' +
      '<path d="M17 16.95A7 7 0 0 1 5 12v-2m14 0v2a7 7 0 0 1-.11 1.23"></path>' +
      '<line x1="12" y1="19" x2="12" y2="23"></line>' +
      '<line x1="8" y1="23" x2="16" y2="23"></line>' +
    '</svg>';
  const micOnSvg =
    '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
      '<path d="M12 1a3 3 0 0 0-3 3v8a3 3 0 0 0 6 0V4a3 3 0 0 0-3-3z"></path>' +
      '<path d="M19 10v2a7 7 0 0 1-14 0v-2"></path>' +
      '<line x1="12" y1="19" x2="12" y2="23"></line>' +
      '<line x1="8" y1="23" x2="16" y2="23"></line>' +
    '</svg>';
  const camOffSvg =
    '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
      '<path d="M16 16v1a2 2 0 0 1-2 2H3a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h2m5.66 0H14a2 2 0 0 1 2 2v3.34l1 1L23 7v10"></path>' +
      '<line x1="1" y1="1" x2="23" y2="23"></line>' +
    '</svg>';
  const camOnSvg =
    '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
      '<polygon points="23 7 16 12 23 17 23 7"></polygon>' +
      '<rect x="1" y="5" width="15" height="14" rx="2" ry="2"></rect>' +
    '</svg>';

  const screenTileHtml = roomUi.screenOn
    ? '<div class="meet-tile is-screen-tile">' +
        '<video id="meet-screen-video" class="meet-tile-video is-contain" autoplay playsinline muted></video>' +
        '<div class="meet-tile-overlay-bar">' +
          '<div class="meet-tile-nameplate">' +
            '<span class="meet-tile-nameplate-text">Your shared screen</span>' +
          '</div>' +
        '</div>' +
      '</div>'
    : '';

  const remoteScreenTilesHtml = remoteScreenShares
    .map(
      (rs) =>
        '<div class="meet-tile is-screen-tile">' +
          `<video class="meet-tile-video is-contain" data-remote-screen-uid="${UI.escapeHtml(rs.uid)}" autoplay playsinline muted></video>` +
          '<div class="meet-tile-overlay-bar">' +
            '<div class="meet-tile-nameplate">' +
              `<span class="meet-tile-nameplate-text">${UI.escapeHtml(rs.name)}'s shared screen</span>` +
            '</div>' +
          '</div>' +
        '</div>'
    )
    .join('');

  const participantTilesHtml = stageMembers
    .map((member) => {
      const displayName = member.isSelf ? `${member.name} (you)` : member.name;
      const avatarBg = getParticipantAvatarColor(member.uid, member.isSelf);
      const initial = UI.getSingleInitial(member.name);
      const remotePeer = !member.isSelf ? peerStates[member.uid] || null : null;
      const showCam = member.isSelf
        ? Boolean(roomUi.camOn && roomUi.camStream)
        : Boolean(remotePeer && remotePeer.camOn && remotePeer.camStream);
      const micActive = member.isSelf
        ? Boolean(roomUi.micOn)
        : Boolean(remotePeer && remotePeer.micOn);
      const reactionEmoji = member.isSelf
        ? roomUi.activeReaction
        : (remotePeer && remotePeer.reaction) || '';
      const handRaised = member.isSelf
        ? Boolean(roomUi.handRaised)
        : Boolean(remotePeer && remotePeer.handRaised);
      const reactionHtml = reactionEmoji
        ? `<div class="meet-tile-reaction-float" aria-hidden="true">${UI.escapeHtml(reactionEmoji)}</div>`
        : '';
      const handHtml = handRaised ? '<span class="meet-tile-hand-tag">Hand raised</span>' : '';

      return (
        `<div class="meet-tile${micActive ? ' is-speaking' : ''}" data-tile-uid="${UI.escapeHtml(member.uid)}">` +
          reactionHtml +
          (member.isSelf
            ? `<video id="meet-local-cam-video" class="meet-tile-video is-mirrored${showCam ? '' : ' hidden'}" autoplay playsinline muted></video>`
            : `<video data-remote-cam-uid="${UI.escapeHtml(member.uid)}" class="meet-tile-video${showCam ? '' : ' hidden'}" autoplay playsinline muted></video>`) +
          `<div class="meet-tile-avatar-wrap${showCam ? ' is-hidden' : ''}">` +
            `<div class="meet-tile-avatar" style="background-color:${avatarBg};">${UI.escapeHtml(initial)}</div>` +
            `<div class="meet-tile-center-name">${UI.escapeHtml(displayName)}</div>` +
          '</div>' +
          '<div class="meet-tile-overlay-bar">' +
            '<div class="meet-tile-nameplate">' +
              `<span class="meet-tile-nameplate-text">${UI.escapeHtml(displayName)}</span>` +
              `<span class="meet-tile-mic-icon${micActive ? ' is-active' : ''}" aria-label="${micActive ? 'Microphone on' : 'Microphone muted'}">${micActive ? micOnSvg : micSlashSvg}</span>` +
            '</div>' +
            `<div class="meet-tile-badge-group">${handHtml}</div>` +
          '</div>' +
        '</div>'
      );
    })
    .join('');

  const tilesHtml = hasScreenShare
    ? '<div class="meet-presentation-stage">' +
        screenTileHtml +
        remoteScreenTilesHtml +
      '</div>' +
      `<div class="meet-thumbnail-strip" aria-label="Participants">${participantTilesHtml}</div>`
    : participantTilesHtml;

  const remoteAudioUids = stageMembers
    .filter((m) => !m.isSelf && peerStates[m.uid] && peerStates[m.uid].audioStream)
    .map((m) => m.uid);
  const remoteAudioRackHtml = remoteAudioUids
    .map((uid) => `<audio data-remote-audio-uid="${UI.escapeHtml(uid)}" autoplay playsinline></audio>`)
    .join('');

  // Ensure scaffold stays mounted per meeting ID so active notes textareas & video streams never lose focus!
  const existingStudio = container.querySelector('#meet-room-studio');
  const needsMount =
    !existingStudio ||
    existingStudio.getAttribute('data-meeting-id') !== meeting.id ||
    existingStudio.getAttribute('data-room-mode') !== 'active';

  if (needsMount) {
    const initialNotes = getActiveRoomNotes();
    const selfInitial = UI.getSingleInitial((activeSession && activeSession.name) || 'U');
    const selfName = (activeSession && activeSession.name) || 'Participant';

    container.innerHTML =
      '<div style="display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:10px; flex-wrap:wrap;">' +
        '<button type="button" class="btn btn-ghost btn-sm" id="meet-room-back-btn">&larr; Back to Meetings</button>' +
      '</div>' +
      `<div id="meet-room-studio" class="meet-room-studio" data-meeting-id="${UI.escapeHtml(meeting.id)}" data-room-mode="active">` +
        '<section class="meet-stage-surface" aria-label="Meeting Room">' +
          '<div class="meet-stage-topbar" id="meet-stage-topbar"></div>' +
          '<div class="meet-tiles-grid" id="meet-tiles-grid"></div>' +
          '<div class="meet-remote-audio-rack" id="meet-remote-audio-rack" aria-hidden="true"></div>' +
          '<div id="meet-rec-banner-slot"></div>' +
          '<div class="meet-stage-controls" id="meet-stage-controls"></div>' +
        '</section>' +
        '<aside class="meet-side-panel" id="meet-side-panel" aria-label="Meeting Side Panel">' +
          '<div class="meet-side-header">' +
            '<h2 class="meet-side-title" id="meet-side-title">Take Notes</h2>' +
            '<div class="meet-side-header-actions">' +
              '<button type="button" class="meet-side-icon-btn" id="meet-side-more-btn" title="Notes options" aria-label="Notes options">' +
                '<svg width="16" height="16" viewBox="0 0 24 24" fill="currentColor"><circle cx="5" cy="12" r="2"></circle><circle cx="12" cy="12" r="2"></circle><circle cx="19" cy="12" r="2"></circle></svg>' +
              '</button>' +
              '<button type="button" class="meet-side-icon-btn" id="meet-side-close-btn" title="Close side panel" aria-label="Close side panel">' +
                '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><line x1="18" y1="6" x2="6" y2="18"></line><line x1="6" y1="6" x2="18" y2="18"></line></svg>' +
              '</button>' +
              '<div class="meet-side-menu hidden" id="meet-side-menu">' +
                '<button type="button" class="meet-side-menu-item" id="meet-menu-copy-notes">Copy Notes to Clipboard</button>' +
                '<button type="button" class="meet-side-menu-item" id="meet-menu-clear-notes">Clear Notes</button>' +
              '</div>' +
            '</div>' +
          '</div>' +
          '<div class="meet-side-tabs" id="meet-side-tabs" role="tablist"></div>' +
          '<div class="meet-side-body" id="meet-side-notes-body">' +
            `<div class="meet-notes-sync-row${roomNotesDraft.lastError ? ' is-error' : ''}" id="meet-notes-sync-status">` +
              `<span class="meet-notes-sync-text">${UI.escapeHtml(getNotesSyncText())}</span>` +
            '</div>' +
            '<div class="meet-note-block">' +
              '<label class="meet-note-heading" for="meet-take-notes-input"><span>Take Notes</span></label>' +
              `<textarea id="meet-take-notes-input" class="meet-note-textarea" style="min-height:260px;" placeholder="Write your meeting notes here...">${UI.escapeHtml(initialNotes.text)}</textarea>` +
            '</div>' +
          '</div>' +
          '<div class="meet-side-body hidden" id="meet-side-chat-body"></div>' +
          '<div class="meet-side-body hidden" id="meet-side-people-body"></div>' +
          '<div class="meet-side-footer">' +
            '<div class="meet-side-user">' +
              `<div class="meet-side-user-avatar" aria-hidden="true">${UI.escapeHtml(selfInitial)}</div>` +
              `<span class="meet-side-user-name">${UI.escapeHtml(selfName)}</span>` +
            '</div>' +
            '<div class="meet-side-footer-actions">' +
              '<button type="button" class="btn btn-primary btn-sm" id="meet-save-notes-btn">Save Notes</button>' +
            '</div>' +
          '</div>' +
        '</aside>' +
      '</div>';

    // Bind static events once on scaffold mount
    const notesInput = container.querySelector('#meet-take-notes-input');
    const saveNotesBtn = container.querySelector('#meet-save-notes-btn');

    const backBtn = container.querySelector('#meet-room-back-btn');
    if (backBtn) {
      backBtn.addEventListener('click', function () {
        closeMeetingRoomView('button:room-back-to-meetings');
      });
    }

    if (notesInput) {
      notesInput.addEventListener('input', function () {
        markRoomNotesDirty(meeting.id, notesInput.value);
      });
    }

    if (saveNotesBtn) {
      saveNotesBtn.addEventListener('click', async function () {
        const latestMeeting = (roomState && roomState.meeting) || meeting;
        const textVal = notesInput ? notesInput.value : '';
        saveNotesBtn.disabled = true;
        saveNotesBtn.textContent = 'Saving...';
        try {
          const saved = await flushFirestoreNotesSave(latestMeeting.id, textVal);
          if (saved) {
            UI.showToast('Meeting notes saved.', 'success');
          }
        } finally {
          saveNotesBtn.disabled = false;
          saveNotesBtn.textContent = 'Save Notes';
        }
      });
    }

    const sideMenuBtn = container.querySelector('#meet-side-more-btn');
    const sideMenuEl = container.querySelector('#meet-side-menu');
    sideMenuBtn.addEventListener('click', function (e) {
      e.stopPropagation();
      roomUi.sideMenuOpen = !roomUi.sideMenuOpen;
      sideMenuEl.classList.toggle('hidden', !roomUi.sideMenuOpen);
    });

    container.querySelector('#meet-menu-copy-notes').addEventListener('click', async function () {
      roomUi.sideMenuOpen = false;
      sideMenuEl.classList.add('hidden');
      const txt = (notesInput && notesInput.value.trim()) || '';
      if (!txt) {
        UI.showToast('No notes to copy yet.', 'info');
        return;
      }
      try {
        await navigator.clipboard.writeText(txt);
        UI.showToast('Meeting notes copied to clipboard.', 'success');
      } catch (_err) {
        UI.showToast('Could not copy notes to clipboard.', 'error');
      }
    });

    container.querySelector('#meet-menu-clear-notes').addEventListener('click', function () {
      roomUi.sideMenuOpen = false;
      sideMenuEl.classList.add('hidden');
      if (notesInput) {
        notesInput.value = '';
        markRoomNotesDirty(meeting.id, '');
      }
      UI.showToast('Notes cleared. Click Save Notes to save changes.', 'info');
    });

    container.querySelector('#meet-side-close-btn').addEventListener('click', function () {
      roomUi.sidePanelOpen = false;
      roomUi.sideMenuOpen = false;
      renderCurrentMeetScreen();
    });

    const studioEl = container.querySelector('#meet-room-studio');
    if (studioEl) {
      studioEl.addEventListener('click', function (e) {
        const target = e.target;
        const inPopover =
          target &&
          typeof target.closest === 'function' &&
          (target.closest('#meet-reaction-popover') ||
            target.closest('#meet-ctrl-react'));
        const inSideMenu =
          target &&
          typeof target.closest === 'function' &&
          (target.closest('#meet-side-menu') || target.closest('#meet-side-more-btn'));

        let needsRender = false;
        if (!inPopover && roomUi.reactionPickerOpen) {
          roomUi.reactionPickerOpen = false;
          needsRender = true;
        }
        if (!inSideMenu && roomUi.sideMenuOpen) {
          roomUi.sideMenuOpen = false;
          sideMenuEl.classList.add('hidden');
        }
        if (needsRender) {
          renderCurrentMeetScreen();
        }
      });
    }

    if (roomUi.elapsedTimerInterval) clearInterval(roomUi.elapsedTimerInterval);
    roomUi.elapsedTimerInterval = setInterval(function () {
      if (!activeMeetContainer || !activeMeetingRoom) return;
      updateRoomTimerDom(activeMeetContainer, activeMeetingRoom);
    }, 1000);
  }

  const studio = container.querySelector('#meet-room-studio');
  const sidePanel = container.querySelector('#meet-side-panel');
  const stageTopbar = container.querySelector('#meet-stage-topbar');
  const tilesGrid = container.querySelector('#meet-tiles-grid');
  const remoteAudioRack = container.querySelector('#meet-remote-audio-rack');
  const recBannerSlot = container.querySelector('#meet-rec-banner-slot');
  const stageControls = container.querySelector('#meet-stage-controls');
  const sideTitleEl = container.querySelector('#meet-side-title');
  const sideTabsEl = container.querySelector('#meet-side-tabs');
  const notesBodyEl = container.querySelector('#meet-side-notes-body');
  const chatBodyEl = container.querySelector('#meet-side-chat-body');
  const peopleBodyEl = container.querySelector('#meet-side-people-body');
  const sideMenuEl = container.querySelector('#meet-side-menu');
  const saveNotesFooterBtn = container.querySelector('#meet-save-notes-btn');

  // Sync local notes into unfocused input
  const syncedNotes = getActiveRoomNotes();
  if (!roomNotesDraft.dirty && !roomNotesDraft.saving) {
    const notesInputEl = container.querySelector('#meet-take-notes-input');
    if (notesInputEl && document.activeElement !== notesInputEl && notesInputEl.value !== syncedNotes.text) {
      notesInputEl.value = syncedNotes.text;
    }
  }
  updateNotesSyncIndicatorDom();
  if (saveNotesFooterBtn) {
    saveNotesFooterBtn.disabled = roomNotesDraft.saving;
    saveNotesFooterBtn.textContent = roomNotesDraft.saving ? 'Saving...' : 'Save Notes';
  }

  studio.classList.toggle('is-side-collapsed', !roomUi.sidePanelOpen);
  studio.classList.toggle('is-screen-sharing', hasScreenShare);
  sidePanel.classList.toggle('hidden', !roomUi.sidePanelOpen);
  if (sideMenuEl) sideMenuEl.classList.toggle('hidden', !roomUi.sideMenuOpen);

  // Top Stage Bar
  const safeMeetUrl = meeting.meetingType !== 'In-person' ? getSafeHttpUrl(meeting.meetUrl) : '';
  const participantWord = activeCount === 1 ? 'participant' : 'participants';
  const stageStatusText =
    meeting.status === 'Upcoming'
      ? 'Upcoming &middot; Ready to start'
      : `In this meeting &middot; ${activeCount} ${participantWord}`;
  stageTopbar.innerHTML =
    '<div class="meet-stage-status">' +
      `<span class="meet-live-dot${meeting.status === 'Upcoming' ? ' is-upcoming' : ''}" aria-hidden="true"></span>` +
      `<span>${stageStatusText}</span>` +
    '</div>' +
    '<div class="meet-stage-top-actions">' +
      (isCreatorOrAdmin
        ? '<button type="button" class="meet-stage-top-btn" id="meet-stage-edit-btn" title="Edit meeting or invite participants">Invite / Edit</button>'
        : '') +
      (safeMeetUrl
        ? `<a href="${UI.escapeHtml(safeMeetUrl)}" target="_blank" rel="noopener noreferrer" class="meet-stage-top-btn is-google-meet" id="meet-open-google-meet">Join Google Meet</a>`
        : '') +
      '<button type="button" class="meet-stage-top-btn is-icon-only" id="meet-stage-copy-link" title="Copy meeting link" aria-label="Copy meeting link">' +
        '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2" ry="2"></rect><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"></path></svg>' +
      '</button>' +
      '<button type="button" class="meet-stage-top-btn is-icon-only" id="meet-stage-layout-btn" title="Switch layout">' +
        '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="3" width="7" height="7"></rect><rect x="14" y="3" width="7" height="7"></rect><rect x="14" y="14" width="7" height="7"></rect><rect x="3" y="14" width="7" height="7"></rect></svg>' +
      '</button>' +
      `<button type="button" class="meet-stage-top-btn is-icon-only" id="meet-stage-toggle-side" title="${roomUi.sidePanelOpen ? 'Hide side panel' : 'Show Take Notes'}">` +
        (roomUi.sidePanelOpen
          ? '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="9 18 15 12 9 6"></polyline></svg>'
          : '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><polyline points="15 18 9 12 15 6"></polyline></svg>') +
      '</button>' +
    '</div>';

  // Tiles Grid (skip replacing DOM if camera video is live and tile keys/peer states match)
  const peerSig = stageMembers
    .filter((m) => !m.isSelf)
    .map((m) => {
      const ps = peerStates[m.uid];
      if (!ps) return `${m.uid}:0`;
      return `${m.uid}:${ps.micOn ? 1 : 0}:${ps.camOn ? 1 : 0}:${ps.screenOn ? 1 : 0}:${ps.handRaised ? 1 : 0}:${ps.reaction || ''}`;
    })
    .join(';');
  const remoteScreenSig = remoteScreenShares.map((rs) => rs.uid).join(',');
  const desiredTileSignature =
    stageMembers.map((m) => m.uid).join(',') +
    `|cam:${roomUi.camOn}|mic:${roomUi.micOn}|scr:${roomUi.screenOn}|rscr:${remoteScreenSig}|hand:${roomUi.handRaised}|react:${roomUi.activeReaction}|layout:${roomUi.layoutMode}|peers:${peerSig}`;
  if (tilesGrid.getAttribute('data-render-sig') !== desiredTileSignature) {
    tilesGrid.className = `meet-tiles-grid ${colsClass}`;
    tilesGrid.innerHTML = tilesHtml;
    tilesGrid.setAttribute('data-render-sig', desiredTileSignature);
  }

  if (remoteAudioRack) {
    const audioSig = remoteAudioUids.join(',');
    if (remoteAudioRack.getAttribute('data-audio-sig') !== audioSig) {
      remoteAudioRack.innerHTML = remoteAudioRackHtml;
      remoteAudioRack.setAttribute('data-audio-sig', audioSig);
    }
  }
  syncRoomMediaElements(container, peerStates);

  // Recording status banner only when actively recording/transcribing
  if (meeting.isRecording || isLocalRecording || isLocalTranscribing) {
    recBannerSlot.innerHTML =
      '<div class="meet-recording-banner" style="margin:8px 0 4px;">' +
        '<div class="recorder-indicator">' +
          '<span class="recorder-dot" aria-hidden="true"></span>' +
          `<span>${isLocalTranscribing ? 'Transcribing audio...' : UI.escapeHtml(meeting.recordingConsentMessage || 'Recording active — All participants informed.')}</span>` +
        '</div>' +
        `<span id="meet-rec-timer" class="recorder-timer">${isLocalRecording ? formatTimer(Date.now() - audioRec.startedAt) : ''}</span>` +
      '</div>';
  } else {
    recBannerSlot.innerHTML = '';
  }

  // Bottom Stage Controls Bar
  const reactionPopoverHtml = roomUi.reactionPickerOpen
    ? '<div class="meet-stage-popover is-reactions" id="meet-reaction-popover">' +
        ['👍', '👏', '❤️', '😂', '🎉']
          .map((em) => `<button type="button" class="meet-reaction-choice" data-reaction="${em}">${em}</button>`)
          .join('') +
      '</div>'
    : '';

  const joinBtnLabel = meeting.status === 'Upcoming' ? 'Start Meeting' : 'Join Meeting';
  const leaveBtnLabel = isLocalTranscribing
    ? 'Stopping...'
    : isLeavingThisRoom
      ? 'Leaving...'
      : 'Leave';
  const joinOrLeaveButtonHtml = !isInRoom && isInvited
    ? `<button type="button" class="btn btn-primary btn-sm" id="meet-ctrl-join">${joinBtnLabel}</button>`
    : `<button type="button" class="meet-leave-btn" id="meet-ctrl-leave"${isLeavingThisRoom ? ' disabled' : ''}>` +
        '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">' +
          '<path d="M10.68 13.31a16 16 0 0 0 3.41 2.6l1.27-1.27a2 2 0 0 1 2.11-.45 12.84 12.84 0 0 0 2.81.7 2 2 0 0 1 1.72 2v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.42 19.42 0 0 1-3.33-2.67m-2.67-3.34a19.79 19.79 0 0 1-3.07-8.63A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72 12.84 12.84 0 0 0 .7 2.81 2 2 0 0 1-.45 2.11L8.09 9.91"></path>' +
          '<line x1="23" y1="1" x2="1" y2="23"></line>' +
        '</svg>' +
        `<span>${leaveBtnLabel}</span>` +
      '</button>';

  stageControls.innerHTML =
    '<div class="meet-stage-timer-pill">' +
      '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"></circle><polyline points="12 6 12 12 16 14"></polyline></svg>' +
      '<span>Meeting</span>' +
      '<span id="meet-room-elapsed-timer">00:00</span>' +
    '</div>' +
    '<div class="meet-controls-cluster">' +
      `<button type="button" class="meet-ctrl-btn ${roomUi.micOn ? 'is-active' : 'is-off-alert'}" id="meet-ctrl-mic" title="${roomUi.micOn ? 'Mute microphone' : 'Unmute microphone'}" aria-label="Toggle microphone">${roomUi.micOn ? micOnSvg : micSlashSvg}</button>` +
      `<button type="button" class="meet-ctrl-btn ${roomUi.camOn ? 'is-active' : 'is-off-alert'}" id="meet-ctrl-cam" title="${roomUi.camOn ? 'Turn camera off' : 'Turn camera on'}" aria-label="Toggle camera">${roomUi.camOn ? camOnSvg : camOffSvg}</button>` +
      `<button type="button" class="meet-ctrl-btn${roomUi.screenOn ? ' is-active' : ''}" id="meet-ctrl-screen" title="${roomUi.screenOn ? 'Stop sharing screen' : 'Share screen'}" aria-label="Share screen">` +
        '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="2" y="3" width="20" height="14" rx="2" ry="2"></rect><line x1="8" y1="21" x2="16" y2="21"></line><line x1="12" y1="17" x2="12" y2="21"></line><polyline points="9 10 12 7 15 10"></polyline></svg>' +
      '</button>' +
      `<button type="button" class="meet-ctrl-btn${roomUi.reactionPickerOpen ? ' is-active' : ''}" id="meet-ctrl-react" title="Send reaction" aria-label="Reactions">` +
        '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"></circle><path d="M8 14s1.5 2 4 2 4-2 4-2"></path><line x1="9" y1="9" x2="9.01" y2="9"></line><line x1="15" y1="9" x2="15.01" y2="9"></line></svg>' +
      '</button>' +
      `<button type="button" class="meet-ctrl-btn${roomUi.handRaised ? ' is-hand-active' : ''}" id="meet-ctrl-hand" title="${roomUi.handRaised ? 'Lower hand' : 'Raise hand'}" aria-label="Raise hand">` +
        '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 11V6a2 2 0 0 0-2-2v0a2 2 0 0 0-2 2v0"></path><path d="M14 10V4a2 2 0 0 0-2-2v0a2 2 0 0 0-2 2v2"></path><path d="M10 10.5V6a2 2 0 0 0-2-2v0a2 2 0 0 0-2 2v8"></path><path d="M18 8a2 2 0 1 1 4 0v6a8 8 0 0 1-8 8h-2c-2.8 0-4.5-.86-5.99-2.34l-3.6-3.6a2 2 0 0 1 2.83-2.82L7 15"></path></svg>' +
      '</button>' +
      `<button type="button" class="btn btn-secondary btn-sm" id="meet-ctrl-notes" title="Take Notes" style="border-radius:999px; ${roomUi.sidePanelOpen && roomUi.activeTab === 'notes' ? 'border-color:var(--accent-primary); color:var(--accent-primary);' : ''}">Take Notes</button>` +
      `<button type="button" class="meet-ctrl-btn${roomUi.sidePanelOpen && roomUi.activeTab === 'people' ? ' is-active' : ''}" id="meet-ctrl-people" title="People" aria-label="People">` +
        '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"></path><circle cx="9" cy="7" r="4"></circle><path d="M23 21v-2a4 4 0 0 0-3-3.87"></path><path d="M16 3.13a4 4 0 0 1 0 7.75"></path></svg>' +
        `<span class="meet-ctrl-count">${rosterList.length}</span>` +
      '</button>' +
      `<button type="button" class="meet-ctrl-btn${roomUi.sidePanelOpen && roomUi.activeTab === 'chat' ? ' is-active' : ''}" id="meet-ctrl-chat" title="Chat" aria-label="Chat">` +
        '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"></path></svg>' +
      '</button>' +
      joinOrLeaveButtonHtml +
    '</div>' +
    reactionPopoverHtml;

  updateRoomTimerDom(container, meeting);

  // Side Panel Tabs & Header Title
  const tabTitles = { notes: 'Take Notes', chat: 'Chat', people: 'People' };
  sideTitleEl.textContent = tabTitles[roomUi.activeTab] || 'Take Notes';
  sideTabsEl.innerHTML =
    `<button type="button" class="meet-side-tab${roomUi.activeTab === 'notes' ? ' is-active' : ''}" data-side-tab="notes" role="tab">` +
      '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"></path><path d="M16.5 3.5a2.121 2.121 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"></path></svg>' +
      '<span>Take Notes</span>' +
    '</button>' +
    `<button type="button" class="meet-side-tab${roomUi.activeTab === 'chat' ? ' is-active' : ''}" data-side-tab="chat" role="tab">` +
      '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"></path></svg>' +
      `<span>Chat</span>${messages.length > 0 ? `<span class="meet-side-tab-count">(${messages.length})</span>` : ''}` +
    '</button>' +
    `<button type="button" class="meet-side-tab${roomUi.activeTab === 'people' ? ' is-active' : ''}" data-side-tab="people" role="tab">` +
      '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"></path><circle cx="9" cy="7" r="4"></circle></svg>' +
      `<span>People</span><span class="meet-side-tab-count">(${rosterList.length})</span>` +
    '</button>';

  notesBodyEl.classList.toggle('hidden', roomUi.activeTab !== 'notes');
  chatBodyEl.classList.toggle('hidden', roomUi.activeTab !== 'chat');
  peopleBodyEl.classList.toggle('hidden', roomUi.activeTab !== 'people');

  // Preserve chat input value/caret across snapshot updates
  const prevChatInput = chatBodyEl.querySelector('#meet-chat-input');
  const prevChatFocused = Boolean(prevChatInput && document.activeElement === prevChatInput);
  const prevChatVal = prevChatInput ? prevChatInput.value : '';
  const prevChatCaret = prevChatFocused ? prevChatInput.selectionStart : null;

  const messagesHtml =
    messages.length === 0
      ? '<p style="color:var(--text-muted); font-size:0.8125rem; margin:0;">No messages yet. Say hello to everyone in the meeting.</p>'
      : '<div class="meet-chat-feed" id="meet-chat-feed">' +
          messages
            .map((msg) => {
              if (msg.kind === 'system') {
                return (
                  '<div class="meet-chat-system">' +
                    `<span>${UI.escapeHtml(msg.text)}</span>` +
                    `<span class="mono">${UI.escapeHtml(msg.createdAt ? UI.formatDateTime(msg.createdAt) : '')}</span>` +
                  '</div>'
                );
              }
              const isSelf = activeSession && msg.senderId === activeSession.uid;
              return (
                `<div class="meet-chat-item${isSelf ? ' is-self' : ''}">` +
                  '<div class="comment-header">' +
                    `<span><span class="comment-author">${UI.escapeHtml(msg.senderName)}</span><span class="comment-role">${UI.escapeHtml(UI.formatRoleLabel(msg.senderRole || 'employee'))}</span></span>` +
                    `<span class="comment-time">${UI.escapeHtml(msg.createdAt ? UI.formatDateTime(msg.createdAt) : '')}</span>` +
                  '</div>' +
                  `<div class="comment-text">${UI.escapeHtml(msg.text)}</div>` +
                '</div>'
              );
            })
            .join('') +
        '</div>';

  chatBodyEl.innerHTML =
    '<div class="meet-side-chat-wrap">' +
      messagesHtml +
      (isInvited
        ? '<form id="meet-chat-form" class="meet-side-chat-form">' +
            '<input type="text" id="meet-chat-input" class="form-control" placeholder="Type a message..." autocomplete="off">' +
            '<button type="submit" class="btn btn-primary btn-sm">Send</button>' +
          '</form>'
        : '') +
    '</div>';

  const restoredChatInput = chatBodyEl.querySelector('#meet-chat-input');
  if (restoredChatInput && prevChatVal) restoredChatInput.value = prevChatVal;
  if (restoredChatInput && prevChatFocused) {
    restoredChatInput.focus();
    if (prevChatCaret !== null) restoredChatInput.setSelectionRange(prevChatCaret, prevChatCaret);
  }
  const chatFeed = chatBodyEl.querySelector('#meet-chat-feed');
  if (chatFeed) chatFeed.scrollTop = chatFeed.scrollHeight;

  const peopleRowsHtml = rosterList
    .map((p) => {
      const stateLabel = p.inRoom ? 'In meeting' : p.hasJoined ? 'Left' : 'Invited';
      const stateCls = p.inRoom ? 'is-ongoing' : p.hasJoined ? 'is-completed' : 'is-invited';
      const empIdText = p.employeeId ? `${UI.escapeHtml(p.employeeId)} &middot; ` : '';
      return (
        '<div class="meet-roster-row">' +
          '<div>' +
            `<div class="meet-participant-name">${UI.escapeHtml(p.name)}${activeSession && p.uid === activeSession.uid ? ' (you)' : ''}</div>` +
            `<div class="meet-participant-sub">${empIdText}${UI.escapeHtml(UI.formatRoleLabel(p.role))}${p.designation ? ' &middot; ' + UI.escapeHtml(p.designation) : ''}</div>` +
            `<div class="meet-attendance-meta">${UI.escapeHtml(formatAttendanceLine(p))}</div>` +
          '</div>' +
          `<span class="meet-status-text ${stateCls}" style="font-size:0.75rem;">${stateLabel}</span>` +
        '</div>'
      );
    })
    .join('');

  peopleBodyEl.innerHTML =
    '<div class="meet-side-people-head">' +
      `<span style="font-size:0.8125rem; font-weight:600; color:var(--text-secondary);">${activeCount} active &middot; ${rosterList.length} participants</span>` +
    '</div>' +
    `<div>${peopleRowsHtml}</div>`;

  // Bind dynamic stage & side tab handlers
  const capturedMeetingId = meeting.id;
  const capturedToken = activeRoomSessionToken;

  const stageEditBtn = container.querySelector('#meet-stage-edit-btn');
  if (stageEditBtn) {
    stageEditBtn.addEventListener('click', function () {
      const latestMeeting =
        (roomState && roomState.meeting && roomState.meeting.id === capturedMeetingId
          ? roomState.meeting
          : null) || meeting;
      openMeetingFormModal(latestMeeting);
    });
  }

  container.querySelector('#meet-stage-copy-link').addEventListener('click', async function () {
    const shareLink = safeMeetUrl || buildMeetingShareLink(capturedMeetingId);
    try {
      await navigator.clipboard.writeText(shareLink);
      UI.showToast(safeMeetUrl ? 'Google Meet link copied.' : 'Meeting link copied.', 'success');
    } catch (_err) {
      UI.showToast(shareLink, 'info');
    }
  });

  container.querySelector('#meet-stage-layout-btn').addEventListener('click', function () {
    roomUi.layoutMode = roomUi.layoutMode === 'grid' ? 'speaker' : 'grid';
    renderCurrentMeetScreen();
  });

  container.querySelector('#meet-stage-toggle-side').addEventListener('click', function () {
    roomUi.sidePanelOpen = !roomUi.sidePanelOpen;
    renderCurrentMeetScreen();
  });

  container.querySelector('#meet-ctrl-mic').addEventListener('click', function () {
    toggleRoomMicrophone(capturedMeetingId);
  });

  container.querySelector('#meet-ctrl-cam').addEventListener('click', function () {
    toggleRoomCamera(capturedMeetingId);
  });

  container.querySelector('#meet-ctrl-screen').addEventListener('click', function () {
    toggleRoomScreenShare(capturedMeetingId);
  });

  container.querySelector('#meet-ctrl-react').addEventListener('click', function (e) {
    e.stopPropagation();
    roomUi.reactionPickerOpen = !roomUi.reactionPickerOpen;
    renderCurrentMeetScreen();
  });

  container.querySelector('#meet-ctrl-hand').addEventListener('click', function () {
    roomUi.handRaised = !roomUi.handRaised;
    WebRTC.setLocalMedia(getLocalMediaSnapshot());
    renderCurrentMeetScreen();
  });

  container.querySelector('#meet-ctrl-notes').addEventListener('click', function () {
    roomUi.sidePanelOpen = true;
    roomUi.activeTab = 'notes';
    roomUi.reactionPickerOpen = false;
    renderCurrentMeetScreen();
    const notesEl = container.querySelector('#meet-take-notes-input');
    if (notesEl) notesEl.focus();
  });

  container.querySelector('#meet-ctrl-people').addEventListener('click', function () {
    roomUi.sidePanelOpen = true;
    roomUi.activeTab = 'people';
    roomUi.reactionPickerOpen = false;
    renderCurrentMeetScreen();
  });

  container.querySelector('#meet-ctrl-chat').addEventListener('click', function () {
    roomUi.sidePanelOpen = true;
    roomUi.activeTab = 'chat';
    roomUi.reactionPickerOpen = false;
    renderCurrentMeetScreen();
  });

  const joinBtn = container.querySelector('#meet-ctrl-join');
  if (joinBtn) {
    joinBtn.addEventListener('click', async function () {
      const wasUpcoming = Boolean(activeMeetingRoom && activeMeetingRoom.status === 'Upcoming');
      joinBtn.disabled = true;
      try {
        await API.joinMeetingRoom(capturedMeetingId, activeSession, {
          isExplicitUserAction: true,
          operationType: 'explicit-user-action',
          hasActiveRoom: true,
          triggerEvent: 'room:join-meeting'
        });
        sessionSteppedOutMeetingIds.delete(capturedMeetingId);
        renderCurrentMeetScreen();
        UI.showToast(
          wasUpcoming ? 'Meeting started and is now Ongoing.' : 'You joined the meeting.',
          'success'
        );
      } catch (err) {
        UI.showToast(formatErrorWithDiag(err, 'Could not join meeting.'), 'error');
        joinBtn.disabled = false;
      }
    });
  }

  const leaveBtn = container.querySelector('#meet-ctrl-leave');
  if (leaveBtn) {
    leaveBtn.addEventListener('click', function () {
      if (!isActiveRoomSession(capturedMeetingId, capturedToken)) return;
      if (
        !activeSession ||
        !activeMeetingRoom ||
        !Array.isArray(activeMeetingRoom.activeParticipantIds) ||
        !activeMeetingRoom.activeParticipantIds.includes(activeSession.uid)
      ) {
        closeMeetingRoomView('button:leave-unjoined');
        return;
      }
      handleLeaveMeetingFlow(meeting, 'button:leave-meeting', capturedToken, true);
    });
  }

  const reactionChoices = container.querySelectorAll('.meet-reaction-choice');
  for (let r = 0; r < reactionChoices.length; r++) {
    reactionChoices[r].addEventListener('click', function (e) {
      const emoji = e.currentTarget.getAttribute('data-reaction') || '';
      roomUi.reactionPickerOpen = false;
      roomUi.activeReaction = emoji;
      if (roomUi.reactionTimer) clearTimeout(roomUi.reactionTimer);
      roomUi.reactionTimer = setTimeout(function () {
        roomUi.activeReaction = '';
        WebRTC.setLocalMedia(getLocalMediaSnapshot());
        renderCurrentMeetScreen();
      }, 3000);
      WebRTC.setLocalMedia(getLocalMediaSnapshot());
      renderCurrentMeetScreen();
    });
  }

  const sideTabBtns = sideTabsEl.querySelectorAll('.meet-side-tab');
  for (let t = 0; t < sideTabBtns.length; t++) {
    sideTabBtns[t].addEventListener('click', function (e) {
      const nextTab = e.currentTarget.getAttribute('data-side-tab') || 'notes';
      roomUi.activeTab = nextTab;
      roomUi.sideMenuOpen = false;
      renderCurrentMeetScreen();
    });
  }

  const chatForm = chatBodyEl.querySelector('#meet-chat-form');
  if (chatForm) {
    chatForm.addEventListener('submit', async function (e) {
      e.preventDefault();
      if (!isActiveRoomSession(capturedMeetingId, capturedToken)) return;
      const input = chatBodyEl.querySelector('#meet-chat-input');
      const txt = input ? input.value.trim() : '';
      if (!txt) return;
      input.value = '';
      try {
        await API.sendMeetingMessage(capturedMeetingId, txt, activeSession);
      } catch (err) {
        input.value = txt;
        UI.showToast(formatErrorWithDiag(err, 'Could not send message.'), 'error');
      }
    });
  }
}

function renderCompletedMeetingDetails(
  container,
  meeting,
  participants,
  messages,
  firestoreNotes = null,
  notesError = ''
) {
  stopRoomMediaResources('renderCompletedMeetingDetails');
  WebRTC.setOnStateChange(null);
  WebRTC.cleanup({ triggerEvent: 'renderCompletedMeetingDetails' });
  syncNotesDraftFromFirestore(meeting.id, firestoreNotes, notesError);

  const notes = getActiveRoomNotes();

  // Preserve active input focus/caret if user is typing while snapshot arrives
  const existingCompleted = container.querySelector('#completed-meeting-view');
  if (existingCompleted && existingCompleted.getAttribute('data-meeting-id') === meeting.id) {
    const noteEl = container.querySelector('#completed-take-notes-input');
    if (noteEl && !roomNotesDraft.dirty && !roomNotesDraft.saving && document.activeElement !== noteEl && noteEl.value !== notes.text) {
      noteEl.value = notes.text;
    }
    updateNotesSyncIndicatorDom();
    return;
  }

  container.innerHTML =
    `<div id="completed-meeting-view" data-meeting-id="${UI.escapeHtml(meeting.id)}">` +
      '<div style="margin-bottom:14px;">' +
        '<button type="button" class="btn btn-ghost btn-sm" id="room-back-btn">&larr; Back to Meetings</button>' +
      '</div>' +

      '<div class="details-grid">' +
        '<div class="panel">' +
          '<div class="panel-header">' +
            '<h2 class="panel-title">Take Notes</h2>' +
            '<button type="button" class="btn btn-primary btn-sm" id="completed-save-notes-btn">Save Notes</button>' +
          '</div>' +
          '<div class="panel-body" style="display:flex; flex-direction:column; gap:14px;">' +
            `<div class="meet-notes-sync-row${roomNotesDraft.lastError ? ' is-error' : ''}" id="completed-notes-sync-status">` +
              `<span class="meet-notes-sync-text">${UI.escapeHtml(getNotesSyncText())}</span>` +
            '</div>' +
            '<div class="meet-note-block">' +
              `<textarea id="completed-take-notes-input" class="meet-note-textarea" style="min-height:240px;" placeholder="Write your meeting notes here...">${UI.escapeHtml(notes.text)}</textarea>` +
            '</div>' +
          '</div>' +
        '</div>' +

        '<div style="display:flex; flex-direction:column; gap:20px;">' +
          '<div class="panel">' +
            '<div class="panel-header"><h2 class="panel-title">Participants &amp; Attendance</h2></div>' +
            '<div class="panel-body">' +
              (participants.length === 0
                ? `<p style="color:var(--text-muted); font-size:0.875rem;">${UI.escapeHtml((meeting.participantNames || []).join(', '))}</p>`
                : participants
                    .map((p) => {
                      const idx = Array.isArray(meeting.participantIds) ? meeting.participantIds.indexOf(p.uid) : -1;
                      const empId =
                        p.employeeId ||
                        (idx >= 0 && Array.isArray(meeting.participantEmployeeIds) ? meeting.participantEmployeeIds[idx] : '') ||
                        '';
                      const empIdText = empId ? `${UI.escapeHtml(empId)} &middot; ` : '';
                      return (
                        '<div class="meet-roster-row">' +
                          '<div>' +
                            `<div class="meet-participant-name">${UI.escapeHtml(p.name)}</div>` +
                            `<div class="meet-participant-sub">${empIdText}${UI.escapeHtml(UI.formatRoleLabel(p.role))}${p.designation ? ' &middot; ' + UI.escapeHtml(p.designation) : ''}</div>` +
                            `<div class="meet-attendance-meta">${UI.escapeHtml(formatAttendanceLine(p))}</div>` +
                          '</div>' +
                          `<span class="meet-status-text ${p.hasJoined ? 'is-completed' : 'is-invited'}" style="font-size:0.75rem;">${p.hasJoined ? 'Attended' : 'Invited'}</span>` +
                        '</div>'
                      );
                    })
                    .join('')) +
            '</div>' +
          '</div>' +
          (messages.length > 0
            ? '<div class="panel">' +
                `<div class="panel-header"><h2 class="panel-title">Chat History</h2><span class="panel-meta">${messages.length}</span></div>` +
                '<div class="panel-body"><div class="meet-chat-feed">' +
                  messages
                    .map(
                      (msg) =>
                        '<div class="meet-chat-item">' +
                          `<div class="comment-header"><span class="comment-author">${UI.escapeHtml(msg.senderName)}</span><span class="comment-time">${UI.escapeHtml(msg.createdAt ? UI.formatDateTime(msg.createdAt) : '')}</span></div>` +
                          `<div class="comment-text">${UI.escapeHtml(msg.text)}</div>` +
                        '</div>'
                    )
                    .join('') +
                '</div></div>' +
              '</div>'
            : '') +
        '</div>' +
      '</div>' +
    '</div>';

  container.querySelector('#room-back-btn').addEventListener('click', () => {
    closeMeetingRoomView('button:completed-back-to-meetings');
  });

  const noteInput = container.querySelector('#completed-take-notes-input');
  const saveNotesBtn = container.querySelector('#completed-save-notes-btn');

  if (noteInput) {
    noteInput.addEventListener('input', function () {
      markRoomNotesDirty(meeting.id, noteInput.value);
    });
  }

  if (saveNotesBtn) {
    saveNotesBtn.addEventListener('click', async function () {
      const textVal = noteInput ? noteInput.value : '';
      saveNotesBtn.disabled = true;
      saveNotesBtn.textContent = 'Saving...';
      try {
        const saved = await flushFirestoreNotesSave(meeting.id, textVal);
        if (saved) {
          UI.showToast('Meeting notes saved.', 'success');
        }
      } finally {
        saveNotesBtn.disabled = false;
        saveNotesBtn.textContent = 'Save Notes';
      }
    });
  }
}



function renderMeetingRoomScreen(container) {
  if (!activeMeetingRoomId || !meetViewMounted) {
    renderMeetingsOverview(container);
    return;
  }

  if (!roomState) {
    container.innerHTML =
      '<div class="panel"><div class="panel-body">' +
      UI.emptyStateHtml('Opening meeting room...', 'Connecting to live meeting session.') +
      '</div></div>';
    return;
  }

  const {
    meeting,
    participants,
    messages,
    notes: firestoreNotes,
    notesError
  } = roomState;
  if (!meeting || meeting.id !== activeMeetingRoomId) {
    container.innerHTML =
      '<div class="panel"><div class="panel-body">' +
      UI.emptyStateHtml(
        'Meeting not found',
        'This meeting may have been deleted or you do not have permission to view it.'
      ) +
      '</div></div>';
    return;
  }

  if (meeting.status === 'Completed') {
    renderCompletedMeetingDetails(
      container,
      meeting,
      participants,
      messages,
      firestoreNotes,
      notesError
    );
    return;
  }

  renderActiveMeetingStudio(
    container,
    meeting,
    participants,
    messages,
    firestoreNotes,
    notesError
  );
}

function renderCurrentMeetScreen() {
  if (!activeMeetContainer || !activeSession || !meetViewMounted) return;
  if (activeMeetingRoomId) {
    renderMeetingRoomScreen(activeMeetContainer);
  } else {
    renderMeetingsOverview(activeMeetContainer);
  }
}

/* ---------------- Public View Renderer ---------------- */
export function renderMeetView(container, session) {
  const nextUid = (session && session.uid) || null;
  if (lastSessionUid && nextUid !== lastSessionUid) {
    sessionTranscriptsByMeeting.clear();
  }
  lastSessionUid = nextUid;
  activeMeetContainer = container;
  activeSession = session;

  activeRoomSessionToken += 1;
  activeMeetingRoomId = null;
  activeMeetingRoom = null;
  roomState = null;
  roomUi.meetingId = null;
  meetViewMounted = true;

  logMeetLifecycle('renderMeetView', {
    triggerEvent: 'view:render-meet',
    targetMeetingId: null,
    operationType: 'read-only-navigation'
  });

  if (directoryUnsub) directoryUnsub();
  if (meetingsUnsub) meetingsUnsub();
  if (roomUnsub) {
    roomUnsub();
    roomUnsub = null;
  }

  try {
    window.localStorage.removeItem('taskflow_local_meetings_v1');
    window.localStorage.removeItem('taskflow_webrtc_signal_bus_v1');
  } catch (_storageErr) {
    // Ignore storage cleanup errors
  }

  try {
    directoryUnsub = API.subscribeDirectory(
      function (members) {
        cachedDirectory = members;
      },
      function (err) {
        console.warn('[TaskFlow] Directory listener warning:', err);
      }
    );
  } catch (dirErr) {
    console.warn('[TaskFlow] Directory listener unavailable:', dirErr);
  }

  meetingsUnsub = API.subscribeMeetings(
    session,
    function (meetings) {
      cachedMeetings = meetings;
      if (!activeMeetingRoomId && meetViewMounted) {
        renderCurrentMeetScreen();
      }
    },
    function (err) {
      UI.showToast(formatErrorWithDiag(err, 'Could not load meetings from Cloud Firestore.'), 'error');
    }
  );

  function cleanupMeetView(triggerEvent = 'spa:view-cleanup') {
    const safeTrigger = typeof triggerEvent === 'string' ? triggerEvent : 'spa:view-cleanup';
    if (isCleaningUpMeetView) {
      return;
    }
    const hasAnythingToClean = Boolean(
      meetViewMounted ||
        activeMeetingRoomId ||
        activeMeetingRoom ||
        roomUnsub ||
        meetingsUnsub ||
        directoryUnsub ||
        audioRec.status !== 'idle' ||
        roomUi.micStream ||
        roomUi.camStream ||
        roomUi.screenStream ||
        activeMeetContainer
    );
    if (!hasAnythingToClean) {
      return;
    }

    isCleaningUpMeetView = true;
    try {
      logMeetLifecycle('cleanupMeetView', {
        triggerEvent: safeTrigger,
        targetMeetingId: activeMeetingRoomId,
        operationType: 'cleanup'
      });

      if (activeMeetingRoomId) {
        UI.closeModal();
      }

      stopLocalRecordingSilently(safeTrigger);
      stopRoomMediaResources(safeTrigger);
      WebRTC.setOnStateChange(null);
      WebRTC.cleanup({ triggerEvent: safeTrigger });

      if (directoryUnsub) {
        directoryUnsub();
        directoryUnsub = null;
      }
      if (meetingsUnsub) {
        meetingsUnsub();
        meetingsUnsub = null;
      }
      if (roomUnsub) {
        roomUnsub();
        roomUnsub = null;
      }

      activeRoomSessionToken += 1;
      activeMeetingRoomId = null;
      activeMeetingRoom = null;
      roomState = null;
      roomUi.meetingId = null;
      resetRoomNotesDraft(null);
      meetViewMounted = false;
      activeMeetContainer = null;
    } finally {
      isCleaningUpMeetView = false;
    }
  }

  // Support direct ?meeting=<id> or ?code=<MTG-XXXXXX> deep links
  try {
    const url = new URL(window.location.href);
    const linkedMeetingId = url.searchParams.get('meeting');
    const linkedCode = url.searchParams.get('code');
    if (linkedMeetingId) {
      url.searchParams.delete('meeting');
      window.history.replaceState(null, '', url.toString());
      enterAndOpenMeetingRoom(linkedMeetingId, 'url:deep-link');
      return cleanupMeetView;
    }
    if (linkedCode) {
      url.searchParams.delete('code');
      window.history.replaceState(null, '', url.toString());
      API.findMeetingByCode(linkedCode, session)
        .then((mtg) => enterAndOpenMeetingRoom(mtg.id, 'url:code-deep-link'))
        .catch((err) => UI.showToast(formatErrorWithDiag(err, 'Could not join meeting by code.'), 'error'));
      return cleanupMeetView;
    }
  } catch (_err) {
    // Ignore invalid URL
  }

  renderCurrentMeetScreen();

  return cleanupMeetView;
}

export const Meet = {
  renderMeetView
};

window.CTM = window.CTM || {};
window.CTM.Meet = Meet;
