import json
import math
import re

from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

import gradio as gr
import ollama
from openpyxl import Workbook, load_workbook


MODEL_NAME = "qwen3:0.6b"

PROJECT_FOLDER = Path(__file__).resolve().parent
EXCEL_FILE = PROJECT_FOLDER / "fundlens_ai_records.xlsx"


def blank_result(message):
    return (
        None,   # Position
        None,   # Option type
        "",     # Asset
        "",     # Strike
        "",     # Expiry
        "",     # Premium
        "",     # Quantity
        message,
        None,   # Sentence that was reviewed
    )


def display_value(value):
    if value is None:
        return ""

    text = str(value).strip()

    if text.lower() in ("null", "none", "unknown", "?"):
        return ""

    return text


def interpret_trade(sentence):
    sentence = sentence.strip()

    if not sentence:
        return blank_result("Please enter a trade message first.")

    prompt = f"""
Extract the details of ONE options trade.

Return ONLY a JSON object with these keys:
position, option_type, asset, strike, expiry, premium, quantity.

Use null for any detail that is missing or unclear.

Definitions:
- position is "long" or "short".
- option_type is "call" or "put".
- asset is the company or index name only.
- strike is the option's strike price.
- premium is the option premium per unit.
- quantity is the number of units.
- expiry must be a complete date in YYYY-MM-DD format.
- Do not invent an expiry, quantity, price, or any other detail.
- Do not assume every call is long or every put is short.

Example 1:
Message: long Nifty 25000 call 120
JSON:
{{
  "position": "long",
  "option_type": "call",
  "asset": "Nifty",
  "strike": 25000,
  "expiry": null,
  "premium": 120,
  "quantity": null
}}

Example 2:
Message: short Bank Nifty 52000 put at 90 quantity 30
JSON:
{{
  "position": "short",
  "option_type": "put",
  "asset": "Bank Nifty",
  "strike": 52000,
  "expiry": null,
  "premium": 90,
  "quantity": 30
}}

Example 3:
Message: bought a TCS call, strike 3500, expiry 2027-06-30,
premium 50, quantity 10
JSON:
{{
  "position": "long",
  "option_type": "call",
  "asset": "TCS",
  "strike": 3500,
  "expiry": "2027-06-30",
  "premium": 50,
  "quantity": 10
}}

Now extract the user's message:
{sentence}
"""

    try:
        response = ollama.chat(
            model=MODEL_NAME,
            messages=[
                {
                    "role": "user",
                    "content": prompt,
                }
            ],
            format="json",
            think=False,
            options={"temperature": 0},
        )

        details = json.loads(response.message.content)

        if not isinstance(details, dict):
            raise ValueError("AI response was not a JSON object.")

        position = display_value(details.get("position")).lower()
        option_type = display_value(details.get("option_type")).lower()
        expiry = display_value(details.get("expiry"))

        if position not in ("long", "short"):
            position = None

        if option_type not in ("call", "put"):
            option_type = None

        # Only accept an AI-provided expiry automatically if the
        # same complete YYYY-MM-DD date appears in the message.
        dates_in_message = re.findall(
            r"\b\d{4}-\d{2}-\d{2}\b",
            sentence,
        )

        if expiry not in dates_in_message:
            expiry = ""

        return (
            position,
            option_type,
            display_value(details.get("asset")),
            display_value(details.get("strike")),
            expiry,
            display_value(details.get("premium")),
            display_value(details.get("quantity")),
            (
                "Review every field carefully. Leave expiry and "
                "quantity blank if they are not known."
            ),
            sentence,
        )

    except Exception as error:
        return blank_result(
            f"Could not read the message with Ollama: {error}"
        )


def positive_decimal(value, field_name):
    try:
        number = Decimal(str(value).strip())

        if not number.is_finite() or number <= 0:
            raise ValueError

        if not math.isfinite(float(number)):
            raise ValueError

        return number

    except (InvalidOperation, ValueError, TypeError, OverflowError):
        raise ValueError(
            f"{field_name} must be a valid positive number."
        )


def calculate_total(premium, quantity):
    if not str(quantity or "").strip():
        return "Total premium: waiting for quantity."

    try:
        premium_number = positive_decimal(premium, "Premium")
        quantity_number = positive_decimal(quantity, "Quantity")

        if quantity_number != quantity_number.to_integral_value():
            return "Quantity must be a whole number."

        total = premium_number * quantity_number

        if not math.isfinite(float(total)):
            return "Total is too large."

        return f"Total premium: {total}"

    except (ValueError, OverflowError):
        return "Enter a valid premium and quantity."


def safe_excel_text(value):
    text = str(value)

    if text.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + text

    return text


def save_trade(
    sentence,
    position,
    option_type,
    asset,
    strike,
    expiry,
    premium,
    quantity,
    reviewed_sentence,
):
    if not reviewed_sentence:
        return (
            "Click 'Read trade' and review the details first.",
            None,
        )

    if sentence.strip() != reviewed_sentence:
        return (
            "The message changed. Click 'Read trade' again.",
            None,
        )

    try:
        if position not in ("long", "short"):
            raise ValueError("Select long or short.")

        if option_type not in ("call", "put"):
            raise ValueError("Select call or put.")

        asset = str(asset or "").strip()

        if not asset:
            raise ValueError("Enter the company or index.")

        strike_number = positive_decimal(strike, "Strike")
        premium_number = positive_decimal(premium, "Premium")

        # Expiry is optional.
        expiry_text = str(expiry or "").strip()

        if expiry_text:
            try:
                expiry_text = date.fromisoformat(expiry_text).isoformat()
            except ValueError:
                raise ValueError("Enter expiry as YYYY-MM-DD.")

        # Quantity is optional.
        quantity_text = str(quantity or "").strip()
        quantity_number = None

        if quantity_text:
            parsed_quantity = positive_decimal(
                quantity_text,
                "Quantity",
            )

            if parsed_quantity != parsed_quantity.to_integral_value():
                raise ValueError("Quantity must be a whole number.")

            quantity_number = int(parsed_quantity)

        headers = [
            "Position",
            "Option Type",
            "Asset",
            "Strike",
            "Expiry",
            "Premium Per Unit",
            "Quantity",
            "Total Premium",
            "Original Sentence",
        ]

        if EXCEL_FILE.exists():
            workbook = load_workbook(EXCEL_FILE)
            sheet = workbook.active
        else:
            workbook = Workbook()
            sheet = workbook.active
            sheet.title = "Options Trades"
            sheet.append(headers)

        # The formula calculates once both premium and quantity
        # are present. It stays blank while quantity is missing.
        new_row = sheet.max_row + 1

        total_formula = (
            f'=IF(OR(F{new_row}="",G{new_row}=""),'
            f'"",F{new_row}*G{new_row})'
        )

        sheet.append(
            [
                position,
                option_type,
                safe_excel_text(asset),
                float(strike_number),
                expiry_text or None,
                float(premium_number),
                quantity_number,
                total_formula,
                safe_excel_text(reviewed_sentence),
            ]
        )

        workbook.save(EXCEL_FILE)

        missing = []

        if not expiry_text:
            missing.append("expiry")

        if quantity_number is None:
            missing.append("quantity")

        if missing:
            message = (
                "Saved to Excel. Still to add: "
                + " and ".join(missing)
                + "."
            )
        else:
            message = "Saved successfully to Excel."

        # Clearing this prevents a second click from adding a duplicate.
        return (message, None)

    except PermissionError:
        return (
            "Close the Excel file and try saving again.",
            reviewed_sentence,
        )

    except ValueError as error:
        return (
            f"Please check the details: {error}",
            reviewed_sentence,
        )

    except Exception as error:
        return (
            f"Could not save the trade: {error}",
            reviewed_sentence,
        )


# ---------------- INTERFACE ----------------

with gr.Blocks(title="FundLens AI") as app:

    gr.Markdown("# FundLens AI")

    gr.Markdown(
        "Enter a trade message, review the details, "
        "then save the confirmed entry to Excel."
    )

    reviewed_sentence = gr.State(value=None)

    sentence = gr.Textbox(
        label="Describe your trade",
        placeholder="Example: long Nifty 25000 call 120",
        lines=3,
    )

    read_button = gr.Button(
        "Read trade",
        variant="primary",
    )

    gr.Markdown("### Review and correct the details")

    with gr.Row():
        position = gr.Dropdown(
            choices=["long", "short"],
            label="Position",
        )

        option_type = gr.Dropdown(
            choices=["call", "put"],
            label="Option type",
        )

    asset = gr.Textbox(
        label="Company or index",
    )

    with gr.Row():
        strike = gr.Textbox(
            label="Strike price",
        )

        expiry = gr.Textbox(
            label="Expiry — optional",
            placeholder="YYYY-MM-DD",
        )

    with gr.Row():
        premium = gr.Textbox(
            label="Premium per unit",
        )

        quantity = gr.Textbox(
            label="Quantity in units — optional",
        )

    total_preview = gr.Textbox(
        label="Calculation",
        value="Total premium: waiting for quantity.",
        interactive=False,
    )

    save_button = gr.Button("Save to Excel")

    status = gr.Textbox(
        label="Status",
        interactive=False,
    )

    read_button.click(
        fn=interpret_trade,
        inputs=[sentence],
        outputs=[
            position,
            option_type,
            asset,
            strike,
            expiry,
            premium,
            quantity,
            status,
            reviewed_sentence,
        ],
    )

    premium.change(
        fn=calculate_total,
        inputs=[premium, quantity],
        outputs=[total_preview],
    )

    quantity.change(
        fn=calculate_total,
        inputs=[premium, quantity],
        outputs=[total_preview],
    )

    save_button.click(
        fn=save_trade,
        inputs=[
            sentence,
            position,
            option_type,
            asset,
            strike,
            expiry,
            premium,
            quantity,
            reviewed_sentence,
        ],
        outputs=[status, reviewed_sentence],
    )


if __name__ == "__main__":
    app.launch()