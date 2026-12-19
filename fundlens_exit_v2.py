import json
import re

from decimal import Decimal, InvalidOperation

import ollama
import fundlens_app as entry


CONTRACT_SCHEMA = {
    "type": "object",
    "properties": {
        "asset": {
            "type": ["string", "null"],
        },
        "strike": {
            "type": ["number", "null"],
        },
        "option_type": {
            "type": ["string", "null"],
            "enum": ["call", "put", None],
        },
    },
    "required": [
        "asset",
        "strike",
        "option_type",
    ],
}


PRICE_SCHEMA = {
    "type": "object",
    "properties": {
        "exit_premium": {
            "type": ["number", "null"],
        },
    },
    "required": [
        "exit_premium",
    ],
}


def ask_model(prompt, schema):
    """Ask Ollama for one structured response."""

    response = ollama.chat(
        model=entry.MODEL_NAME,
        messages=[
            {
                "role": "user",
                "content": prompt,
            }
        ],
        format=schema,
        think=False,
        options={"temperature": 0},
    )

    data = json.loads(response.message.content)

    if not isinstance(data, dict):
        raise ValueError("AI response was not an object.")

    return data


def read_exit(message):
    """Read the contract and exit premium in two separate steps."""

    message = (message or "").strip()

    if not message:
        return "", "Enter an exit message first."

    contract_prompt = f"""
Identify the options contract in the message.

Return JSON with:
- asset
- strike
- option_type

The asset is the company or index name WITHOUT the strike.
The strike is the contract number.
The option type is call or put.

Use null for unknown details.

Example:
Message: out ALPHA 4200 put at 73

JSON:
{{
    "asset": "ALPHA",
    "strike": 4200,
    "option_type": "put"
}}

Message:
{message}
"""

    price_prompt = f"""
Extract ONLY the option exit premium:
the price when the position is closed.

Do not return the strike as the exit premium.

Return JSON with exit_premium as a number,
or null if no exit premium is stated.

Example 1:
Message: out ALPHA 4200 put at 73
JSON: {{"exit_premium": 73}}

Example 2:
Message: out BETA 1800 call
JSON: {{"exit_premium": null}}

Message:
{message}
"""

    try:
        contract = ask_model(
            contract_prompt,
            CONTRACT_SCHEMA,
        )

        price_result = ask_model(
            price_prompt,
            PRICE_SCHEMA,
        )

        asset = (
            entry.display_value(contract.get("asset"))
            or "not identified"
        )

        strike = (
            entry.display_value(contract.get("strike"))
            or "not identified"
        )

        option_type = (
            entry.display_value(contract.get("option_type"))
            or "not identified"
        )

        price_text = entry.display_value(
            price_result.get("exit_premium")
        )

        if not price_text:
            return (
                "",
                f"AI read: {asset} | strike {strike} | "
                f"{option_type}. Exit premium unclear. "
                "Enter it yourself and check the correct trade.",
            )

        try:
            price = Decimal(
                price_text.replace(",", "")
            )

            number_texts = re.findall(
                r"(?<![\w.])\d[\d,]*(?:\.\d+)?(?![\w.])",
                message,
            )

            numbers_in_message = [
                Decimal(number.replace(",", ""))
                for number in number_texts
            ]

            if not price.is_finite():
                raise ValueError

            if price < 0:
                raise ValueError

            # Check that the suggested price appears in the message.
            if price not in numbers_in_message:
                raise ValueError

            try:
                strike_number = Decimal(
                    strike.replace(",", "")
                )

            except InvalidOperation:
                strike_number = None

            # If the model suggests the strike as the exit price
            # and that number appears only once, ask for review.
            if (
                strike_number is not None
                and price == strike_number
                and numbers_in_message.count(price) == 1
            ):
                raise ValueError

        except (InvalidOperation, ValueError):
            return (
                "",
                f"AI read: {asset} | strike {strike} | "
                f"{option_type}. Exit price needs manual "
                "confirmation. Enter it yourself.",
            )

        return (
            str(price),
            f"AI read: {asset} | strike {strike} | "
            f"{option_type} | possible exit premium {price}. "
            "Select the matching trade and verify the price "
            "before confirming. No trade has been closed yet.",
        )

    except Exception as error:
        return (
            "",
            f"Could not read the exit message: {error}. "
            "You can enter the price manually.",
        )