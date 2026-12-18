
import io
import streamlit as st


@st.cache_resource(show_spinner=False)
def load_whisper_model():
    from faster_whisper import WhisperModel

    return WhisperModel(
        "base.en",
        device="cpu",
        compute_type="int8"
    )


def transcribe_audio(audio):
    if audio is None:
        return ""

    try:
        model = load_whisper_model()

        audio_data = io.BytesIO(audio.getvalue())

        segments, info = model.transcribe(
            audio_data,
            language="en",
            beam_size=3,
            vad_filter=True,
            initial_prompt=(
                "IIM Bangalore Library, LibAI, "
                "Bloomberg, Scopus, CMIE Prowess, "
                "MyLOFT, Web of Science, OPAC."
            )
        )

        return " ".join(
            segment.text.strip()
            for segment in segments
        ).strip()

    except Exception as error:
        st.error(f"Voice recognition failed: {error}")
        return ""
