# choice_tool.py: lets the agent ask a question with buttons the user taps, instead of typing an answer.
# The tapped option is sent to the agent as the user's next message. Buttons are for choices only:
# approvals (saving, sending, submitting) keep their own approval boxes.
import uuid
import streamlit as st

MAX_OPTIONS = 8
MAX_LABEL = 60
MAX_QUESTION = 300
# A button must never stand in for an approval box
APPROVAL_WORDS = ("send it", "send now", "approve", "submit", "pay", "delete", "book it", "confirm and send")


def ask_choice(question, options, allow_other=True):
    question = " ".join(str(question or "").split())
    labels = []
    for o in options or []:
        label = " ".join(str(o or "").split())
        if label and label.lower() not in [x.lower() for x in labels]:
            labels.append(label)
    problems = []
    if not question:
        problems.append("the question is empty")
    if len(question) > MAX_QUESTION:
        problems.append(f"keep the question under {MAX_QUESTION} characters")
    if not 2 <= len(labels) <= MAX_OPTIONS:
        problems.append(f"give 2 to {MAX_OPTIONS} different options")
    if any(len(l) > MAX_LABEL for l in labels):
        problems.append(f"keep each option under {MAX_LABEL} characters; put detail in the question")
    if any(w in l.lower() for l in labels for w in APPROVAL_WORDS):
        problems.append("buttons are for choices, not approvals. Sending, saving, submitting and paying are "
                        "approved only in their own approval boxes: propose the action with its tool instead")
    if problems:
        return "Not shown: " + "; ".join(problems)
    st.session_state.pending_choice = {"id": uuid.uuid4().hex, "question": question, "options": labels,
                                       "allow_other": bool(allow_other)}
    return ("The question is now shown to the user with buttons. End your reply now with one short line (do not "
            "repeat the options, and do not guess the answer). Their choice will arrive as their next message.")


def _pick(label):
    # Runs when a button is tapped: the label becomes the user's next message
    st.session_state.pending_choice = None
    st.session_state.queued_message = label


def show_pending_choice():
    choice = st.session_state.get("pending_choice")
    if not choice:
        return
    with st.container(border=True):
        st.write("**" + choice["question"] + "**")
        for i, label in enumerate(choice["options"]):
            st.button(label, key=f"choice_{choice['id']}_{i}", on_click=_pick, args=(label,),
                      use_container_width=True)
        if choice.get("allow_other"):
            st.caption("Or type your own answer below.")


def take_queued_message():
    # Returns the tapped answer once, or None
    message = st.session_state.get("queued_message")
    st.session_state.queued_message = None
    return message
