
import uuid
import logging
import requests
import streamlit as st


def classify_query(question):
    text = question.lower()

    categories = {
        "Remote Access": [
            "myloft", "remote access", "off campus",
            "off-campus", "outside campus"
        ],
        "Databases": [
            "database", "bloomberg", "prowess",
            "scopus", "web of science", "orbis",
            "cogencis", "ceic", "capitaline",
            "tracxn", "compustat", "wrds"
        ],
        "Membership": [
            "membership", "external member"
        ],
        "Circulation": [
            "borrow", "renew", "return book",
            "overdue", "fine", "reservation"
        ],
        "Library Hours": [
            "timing", "opening hours", "closing time",
            "library hours", "open", "close"
        ],
        "Discussion Rooms": [
            "discussion room", "study room"
        ],
        "Research Support": [
            "research", "citation", "plagiarism",
            "reference management", "turnitin"
        ],
        "Books and E-books": [
            "book", "ebook", "e-book", "kindle",
            "catalogue", "catalog"
        ],
        "Journals": [
            "journal", "article", "periodical"
        ],
        "General Information": [
            "website", "contact", "address",
            "librarian", "library"
        ]
    }

    for category, keywords in categories.items():
        if any(keyword in text for keyword in keywords):
            return category

    return "Others"


def get_session_id():
    if "analytics_session_id" not in st.session_state:
        st.session_state.analytics_session_id = str(
            uuid.uuid4()
        )

    return st.session_state.analytics_session_id


def log_usage(
    question,
    response_time=0,
    status="Completed",
    link_count=0,
    model="Unknown",
    version="Unknown",
    input_type="Unknown"
):
    try:
        api_url = st.secrets.get(
            "ANALYTICS_API_URL", ""
        )

        api_secret = st.secrets.get(
            "ANALYTICS_API_SECRET", ""
        )

        if not api_url or not api_secret:
            logging.warning(
                "LibAI analytics credentials are missing."
            )
            return False

        payload = {
            "secret": api_secret,
            "query_id": str(uuid.uuid4()),
            "session_id": get_session_id(),
            "category": classify_query(question),
            "query_length": len(question),
            "response_time": round(float(response_time), 2),
            "status": status,
            "link_count": int(link_count),
            "model": str(model),
            "version": str(version),
            "input_type": input_type
        }

        response = requests.post(
            api_url,
            json=payload,
            timeout=5
        )

        logging.warning(
            "LibAI analytics HTTP status: %s",
            response.status_code
        )

        response.raise_for_status()

        result = response.json()

        if (
            result.get("success") is False
            or result.get("ok") is False
            or result.get("status") == "error"
        ):
            logging.warning(
                "LibAI analytics request rejected."
            )
            return False

        return True

    except Exception as error:
        logging.warning(
            "LibAI analytics failed: %s",
            type(error).__name__
        )
        return False
