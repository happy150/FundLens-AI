import json

from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import urlopen

import fundlens_db_app_editable as fundlens


API_URL = "http://127.0.0.1:8000/trades"


# These match the columns in your FundLens table.
FIELDS = [
    "id",
    "position",
    "option_type",
    "asset",
    "strike",
    "expiry",
    "entry_premium",
    "quantity",
    "status",
    "exit_premium",
]


def load_trades_from_api(status_filter):
    """Request trade records from the local FastAPI service."""

    # The API accepts a maximum of 500 records per request.
    parameters = {
        "limit": 500,
    }

    if status_filter in (
        "open",
        "closed",
        "unverified",
    ):
        parameters["status"] = status_filter

    try:
        # Build the URL, including the selected filter.
        query = urlencode(parameters)
        request_url = API_URL + "?" + query

        with urlopen(request_url, timeout=5) as response:
            data = json.load(response)

        if not isinstance(data, dict):
            raise ValueError(
                "API response was not an object."
            )

        trades = data.get("trades")

        if not isinstance(trades, list):
            raise ValueError(
                "API response did not contain a trades list."
            )

        rows = []

        for trade in trades:

            if not isinstance(trade, dict):
                raise ValueError(
                    "An API trade was not an object."
                )

            if not all(field in trade for field in FIELDS):
                raise ValueError(
                    "An API trade is missing expected fields."
                )

            row = [
                "" if trade[field] is None else str(trade[field])
                for field in FIELDS
            ]

            rows.append(row)

        message = (
            f"Loaded {len(rows)} trade(s) through the API "
            "(up to the first 500)."
        )

        return rows, message

    except HTTPError as error:
        return (
            [],
            f"API returned an error (HTTP {error.code}). "
            "Check that the database is available.",
        )

    except (URLError, TimeoutError, OSError):
        return (
            [],
            "Could not reach the API. Start it in the "
            "other CMD window and try again.",
        )

    except (ValueError, TypeError):
        return (
            [],
            "The API returned data in an unexpected format.",
        )


if __name__ == "__main__":

    # Use the API function for the existing trade table.
    fundlens.load_trades = load_trades_from_api

    # Build and start the existing FundLens interface.
    fundlens.build_app().launch()