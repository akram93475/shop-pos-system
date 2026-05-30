# whatsapp.py

import datetime
import time

from config import (
    WHATSAPP_DELAY_SECONDS,
    WHATSAPP_POST_CLICK_DELAY,
    WHATSAPP_POST_ENTER_DELAY,
    DEFAULT_MESSAGE_OFFSET_MINUTES,
)

# ==========================================
# PHONE FORMAT
# ==========================================

def format_phone(number):
    """
    Converts:
    03279167694 -> +923279167694
    3279167694 -> +923279167694
    +923279167694 -> +923279167694
    """

    num = str(number).strip()

    # remove spaces and Excel decimal issue
    num = num.replace(" ", "")
    num = num.replace(".0", "")

    if num.startswith("+92"):
        return num

    if num.startswith("92"):
        return "+" + num

    if num.startswith("0"):
        return "+92" + num[1:]

    return "+92" + num

# ==========================================
# CORE WHATSAPP SENDER
# ==========================================

def send_whatsapp(phone, message):
    """
    Sends a WhatsApp message using pywhatkit.
    """
    try:
        import pyautogui
        import pywhatkit as kit
    except Exception as exc:
        print(f"WhatsApp is not ready: {exc}")
        return False

    phone = format_phone(phone)

    send_at = datetime.datetime.now() + datetime.timedelta(
        minutes=DEFAULT_MESSAGE_OFFSET_MINUTES
    )
    hour = send_at.hour
    minute = send_at.minute

    print(f"Sending to: {phone}")

    try:
        kit.sendwhatmsg(
            phone,
            message,
            hour,
            minute
        )

        time.sleep(WHATSAPP_DELAY_SECONDS)

        pyautogui.click()

        time.sleep(WHATSAPP_POST_CLICK_DELAY)

        pyautogui.press("enter")

        time.sleep(WHATSAPP_POST_ENTER_DELAY)
        return True
    except Exception as exc:
        print(f"WhatsApp send failed for {phone}: {exc}")
        return False

# ==========================================
# MESSAGE HELPERS
# ==========================================

def send_customer_message(phone, customer_name, message_body):
    """
    Sends customer reminder/update message.
    """
    return send_whatsapp(phone, message_body)


def send_vendor_message(phone, vendor_name, message_body):
    """
    Sends vendor account/payment message.
    """
    return send_whatsapp(phone, message_body)


def send_owner_summary(owner_number, summary_body):
    """
    Sends owner daily summary.
    """
    return send_whatsapp(owner_number, summary_body)
