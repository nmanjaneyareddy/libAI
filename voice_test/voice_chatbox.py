"""LibAI integrated text, microphone and session-clear chat input.

Requires Streamlit >= 1.55 and the existing voice_test.voice_module.
No audio is written to disk by this component.
"""
import base64
import hashlib
import io
import streamlit as st

from voice_test.voice_module import transcribe_audio

HTML = """
<form id="chat-form" class="composer" aria-label="Ask LibAI">
  <textarea id="question" rows="1" maxlength="4000"
    aria-label="Your question" placeholder="Type or speak your question..."></textarea>
  <button id="mic" type="button" class="icon" aria-label="Start recording"
    title="Speak your question">🎙️</button>
  <button id="send" type="submit" class="send" aria-label="Send question" title="Send">➤</button>
  <button id="clear" type="button" class="clear" title="Clear conversation">Clear</button>
</form>
<div id="status" role="status" aria-live="polite"></div>
"""

CSS = """
.composer {
  display: flex; align-items: center; gap: 8px; padding: 8px;
  border: 1px solid var(--st-border-color, #aaa);
  border-radius: 16px; background: var(--st-background-color);
  color: var(--st-text-color); font-family: inherit;
}
textarea {
  flex: 1; min-width: 0; resize: vertical; min-height: 40px;
  max-height: 130px; padding: 10px 8px; border: 0;
  background: transparent; color: inherit; font: inherit;
}
textarea:focus { outline: 2px solid var(--st-primary-color); border-radius: 6px; }
button {
  border: 1px solid transparent; border-radius: 9px; padding: 9px 12px;
  color: inherit; background: transparent; cursor: pointer;
  font: inherit; white-space: nowrap;
}
button:hover:not(:disabled) { background: var(--st-secondary-background-color); }
button:focus-visible { outline: 2px solid var(--st-primary-color); }
button:disabled { opacity: .5; cursor: not-allowed; }
.icon, .send { min-width: 38px; font-size: 19px; }
.send { background: var(--st-primary-color, #0d9488); color: white; }
.clear { border-left: 1px solid var(--st-border-color, #aaa); }
#mic.recording { background: #c62828; color: white; }
#status { min-height: 1.3em; padding: 4px 8px; font-size: .85rem; color: var(--st-text-color); }
@media(max-width: 420px) { .composer { gap: 3px; padding: 4px; } button { padding: 7px; } }
"""

JS = """
export default function(component) {
  const {parentElement, setTriggerValue} = component;
  const form = parentElement.querySelector("#chat-form");
  const input = parentElement.querySelector("#question");
  const mic = parentElement.querySelector("#mic");
  const send = parentElement.querySelector("#send");
  const clear = parentElement.querySelector("#clear");
  const status = parentElement.querySelector("#status");
  const SILENCE_MS = 2000;
  const NO_SPEECH_MS = 8000;
  const MAX_RECORDING_MS = 30000;
  const THRESHOLD = 0.015;
  let disposed = false, busy = false, recording = false;
  let stream, context, recorder, timer, chunks = [];
  let heard = false, speechFrames = 0, cancelled = false;

  function message(text) { status.textContent = text; }

  function setBusy(value) {
    busy = value;
    input.disabled = value;
    send.disabled = value;
    clear.disabled = value;
    mic.disabled = value && !recording;
    mic.classList.toggle("recording", recording);
    mic.textContent = recording ? "⏹" : "🎙️";
    mic.setAttribute("aria-label", recording ? "Stop recording" : "Start recording");
    mic.title = recording ? "Stop recording" : "Speak your question";
  }

  function release() {
    clearInterval(timer);
    if (stream) stream.getTracks().forEach(t => t.stop());
    if (context && context.state !== "closed") context.close().catch(() => {});
    stream = undefined;
    context = undefined;
    recording = false;
  }

  function stop() {
    clearInterval(timer);
    if (recorder && recorder.state === "recording") {
      recording = false;
      setBusy(true);
      recorder.stop();
    }
  }

  function emit(kind, value) {
    if (disposed) return;
    const id = (typeof crypto.randomUUID === "function")
      ? crypto.randomUUID() : String(Date.now()) + Math.random();
    setTriggerValue("event", {kind, value, id});
  }

  form.onsubmit = event => {
    event.preventDefault();
    if (busy) return;
    const text = input.value.trim();
    if (!text) return;
    input.value = "";
    setBusy(false);
    message("");
    emit("text", text);
  };
  input.onkeydown = event => {
    if (event.key === "Enter" && !event.shiftKey && !event.isComposing) {
      event.preventDefault();
      form.requestSubmit();
    }
  };
  clear.onclick = () => {
    if (busy) return;
    if (!window.confirm("Clear this conversation and start a new chat?")) return;
    input.value = "";
    emit("clear", "");
  };

  mic.onclick = async () => {
    if (recording) { stop(); return; }
    if (busy) return;
    try {
      setBusy(true);
      message("Opening microphone...");
      if (!navigator.mediaDevices?.getUserMedia || !window.MediaRecorder) {
        throw new Error("Microphone recording is unavailable in this browser.");
      }
      context = new (window.AudioContext || window.webkitAudioContext)();
      await context.resume();
      const newStream = await navigator.mediaDevices.getUserMedia({
        audio: {echoCancellation:true, noiseSuppression:true, autoGainControl:true}
      });
      if (disposed) {
        newStream.getTracks().forEach(t => t.stop());
        return;
      }
      stream = newStream;
      const analyser = context.createAnalyser();
      analyser.fftSize = 2048;
      context.createMediaStreamSource(stream).connect(analyser);
      const samples = new Float32Array(analyser.fftSize);
      chunks = []; heard = false; speechFrames = 0; cancelled = false;
      recorder = new MediaRecorder(stream);

      recorder.ondataavailable = e => { if (e.data.size) chunks.push(e.data); };
      recorder.onstop = () => {
        const blob = new Blob(chunks, {type: recorder.mimeType});
        chunks = [];
        release();
        if (disposed || cancelled) return;
        if (!heard || !blob.size) {
          setBusy(false);
          message("No speech detected. Please try again.");
          return;
        }
        if (blob.size > 5_500_000) {
          setBusy(false);
          message("Recording is too large. Please try a shorter question.");
          return;
        }
        message("Understanding your question...");
        const reader = new FileReader();
        reader.onerror = () => { setBusy(false); message("Could not read audio."); };
        reader.onload = () => {
        if (!disposed) {
        setBusy(false);
        message("");
        emit("audio", String(reader.result).split(",")[1]);
    }
};
          }
        };
        reader.readAsDataURL(blob);
      };
      recorder.onerror = () => {
        cancelled = true;
        release();
        setBusy(false);
        message("Recording failed. Please try again.");
      };
      recorder.start(100);
      recording = true;
      setBusy(true);
      message("Listening… stops automatically when you finish speaking.");
      const started = performance.now();
      let lastVoice = started;

      timer = setInterval(() => {
        analyser.getFloatTimeDomainData(samples);
        let sum = 0;
        for (const sample of samples) sum += sample * sample;
        const rms = Math.sqrt(sum / samples.length);
        const now = performance.now();
        if (rms > THRESHOLD) {
          speechFrames++;
          lastVoice = now;
          if (speechFrames >= 3) heard = true;
        }
        if ((heard && now-lastVoice >= SILENCE_MS) ||
            (!heard && now-started >= NO_SPEECH_MS) ||
            now-started >= MAX_RECORDING_MS) stop();
      },100);
    } catch(error) {
      release();
      if (!disposed) {
        setBusy(false);
        message("Microphone unavailable: " + error.message);
      }
    }
  };

  return () => {
    disposed = true;
    cancelled = true;
    if (recorder && recorder.state === "recording") recorder.stop();
    release();
    mic.onclick = clear.onclick = form.onsubmit = input.onkeydown = null;
  };
}
"""

composer = st.components.v2.component(
    "libai_voice_chatbox",
    html=HTML,
    css=CSS,
    js=JS,
)


def voice_chatbox():
    """Return one question per event; clear only this user's chat session."""
    # A fresh revision causes the frontend to reset its busy state on reruns.
    revision = st.session_state.get("libai_composer_revision", 0) + 1
    st.session_state.libai_composer_revision = revision
    result = composer(
        key="libai_voice_composer",
        data={"revision": revision},
        on_event_change=lambda: None,
    )
    event = result.event
    if not isinstance(event, dict):
        return ""
    event_id = event.get("id")
    if not isinstance(event_id, str) or not event_id:
        return ""
    fingerprint = hashlib.sha256(event_id.encode()).hexdigest()
    if fingerprint == st.session_state.get("libai_last_composer_event"):
        return ""
    st.session_state.libai_last_composer_event = fingerprint

    kind = event.get("kind")
    if kind == "clear":
        st.session_state.messages = []
        st.session_state.pop("last_audio_hash", None)
        st.rerun()
        return ""

    value = event.get("value")
    if not isinstance(value, str):
        return ""
    if kind == "text":
        return value.strip()[:4000]
    if kind == "audio":
        if not value or len(value) > 8_000_000:
            st.warning("Invalid or oversized voice recording.")
            return ""
        try:
            audio = io.BytesIO(base64.b64decode(value, validate=True))
            with st.spinner("Understanding your question..."):
                question = transcribe_audio(audio)
            if not question:
                st.warning("Could not recognise your voice. Please try again.")
            return (question or "").strip()[:4000]
        except Exception:
            st.warning("Voice recognition failed. Please try again or type your question.")
    return ""
