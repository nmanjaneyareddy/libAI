
import base64
import io
import streamlit as st

from voice_test.voice_module import transcribe_audio


HTML = """
<button id="mic">🎙️ Speak your question</button>
<span id="status" role="status"></span>
"""

CSS = """
button {
    padding: 10px 18px;
    border: 1px solid #cccccc;
    border-radius: 10px;
    background: var(--st-background-color);
    color: var(--st-text-color);
    cursor: pointer;
    font-size: 15px;
}
#status {
    margin-left: 10px;
    font-size: 14px;
    color: var(--st-text-color);
}
"""

JS = """
export default function(component) {

    const {parentElement, setTriggerValue} = component;
    const button = parentElement.querySelector("#mic");
    const status = parentElement.querySelector("#status");

    const SILENCE_MS = 2000;
    const MAX_RECORDING_MS = 30000;
    const NO_SPEECH_MS = 8000;
    const VOICE_THRESHOLD = 0.015;

    let recorder;
    let stream;
    let context;
    let timer;
    let disposed = false;
    let recording = false;
    let heardSpeech = false;
    let speechFrames = 0;
    let chunks = [];

    function release() {
        clearInterval(timer);
        if (stream) {
            stream.getTracks().forEach(t => t.stop());
        }
        if (context && context.state !== "closed") {
            context.close().catch(() => {});
        }
        recording = false;
        button.disabled = false;
        button.textContent = "🎙️ Speak your question";
    }

    function stop() {
        clearInterval(timer);
        if (recorder && recorder.state === "recording") {
            recorder.stop();
        }
    }

    button.onclick = async () => {

        if (recording) {
            stop();
            return;
        }

        try {
            button.disabled = true;
            status.textContent = "Opening microphone...";

            context = new (
                window.AudioContext ||
                window.webkitAudioContext
            )();

            await context.resume();

            stream = await navigator.mediaDevices.getUserMedia({
                audio: {
                    echoCancellation: true,
                    noiseSuppression: true,
                    autoGainControl: true
                }
            });

            if (disposed) {
                release();
                return;
            }

            const source =
                context.createMediaStreamSource(stream);

            const analyser = context.createAnalyser();
            analyser.fftSize = 2048;
            source.connect(analyser);

            const samples = new Float32Array(
                analyser.fftSize
            );

            chunks = [];
            heardSpeech = false;
            speechFrames = 0;
            recording = true;

            recorder = new MediaRecorder(stream);

            recorder.ondataavailable = event => {
                if (event.data.size > 0) {
                    chunks.push(event.data);
                }
            };

            recorder.onstop = () => {

                const blob = new Blob(chunks, {
                    type: recorder.mimeType
                });

                chunks = [];
                release();

                if (disposed) return;

                if (!heardSpeech || !blob.size) {
                    status.textContent =
                        "No speech detected. Please try again.";
                    return;
                }

                status.textContent =
                    "Converting voice into text...";

                const reader = new FileReader();

                reader.onload = () => {
                    if (!disposed) {
                        setTriggerValue(
                            "recording",
                            reader.result.split(",")[1]
                        );
                    }
                };

                reader.onerror = () => {
                    status.textContent =
                        "Could not read recording.";
                };

                reader.readAsDataURL(blob);
            };

            recorder.onerror = () => {
                release();
                status.textContent =
                    "Recording failed. Please try again.";
            };

            recorder.start(100);

            button.disabled = false;
            button.textContent = "⏹ Stop recording";
            status.textContent = "Listening...";

            let started = performance.now();
            let lastVoice = started;

            timer = setInterval(() => {

                analyser.getFloatTimeDomainData(samples);

                let sum = 0;

                for (let i = 0; i < samples.length; i++) {
                    sum += samples[i] * samples[i];
                }

                const volume = Math.sqrt(
                    sum / samples.length
                );

                const now = performance.now();

                if (volume > VOICE_THRESHOLD) {
                    speechFrames++;
                    lastVoice = now;

                    if (speechFrames >= 3) {
                        heardSpeech = true;
                    }
                }

                if (
                    heardSpeech &&
                    now - lastVoice >= SILENCE_MS
                ) {
                    stop();
                }
                else if (
                    !heardSpeech &&
                    now - started >= NO_SPEECH_MS
                ) {
                    stop();
                }
                else if (
                    now - started >= MAX_RECORDING_MS
                ) {
                    stop();
                }

            }, 100);

        } catch (error) {
            release();
            status.textContent =
                "Microphone unavailable: " + error.message;
        }
    };

    return () => {
        disposed = true;

        if (recorder && recorder.state === "recording") {
            recorder.stop();
        }

        release();
        button.onclick = null;
    };
}
"""

auto_voice = st.components.v2.component(
    "libai_auto_voice",
    html=HTML,
    css=CSS,
    js=JS
)


def automatic_voice_input():

    result = auto_voice(
        key="libai_auto_voice_recorder",
        on_recording_change=lambda: None
    )

    if result.recording:

        try:
            if len(result.recording) > 8_000_000:
                st.warning("Audio recording is too large.")
                return ""

            audio = io.BytesIO(
                base64.b64decode(
                    result.recording,
                    validate=True
                )
            )

            with st.spinner(
                "Understanding your question..."
            ):
                return transcribe_audio(audio)

        except Exception as error:
            st.warning(f"Voice recognition failed: {error}")

    return ""
