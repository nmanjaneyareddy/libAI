
import streamlit as st

st.set_page_config(
    page_title="LibAI Voice Test",
    page_icon="🎙️",
    layout="centered"
)

st.title("LibAI – Voice Input Test")

st.caption("IIM Bangalore Library")

st.write("Click the microphone and record your question.")

audio = st.audio_input(
    "Speak your question",
    sample_rate=16000
)

if audio is not None:
    st.success("Voice recorded successfully!")

    st.audio(audio)

    st.write("File size:", len(audio.getvalue()), "bytes")
