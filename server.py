#!/usr/bin/env python3
from __future__ import annotations

import asyncio
import os
from dataclasses import dataclass
from typing import Any

import httpx
import msal
from dotenv import load_dotenv
from mcp.server.fastmcp import FastMCP

load_dotenv()

mcp = FastMCP("proplist_mcp")

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
GRAPH_SCOPE = ["https://graph.microsoft.com/.default"]
REQUIRED_ENV_VARS = ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET", "DRIVE_ID", "ITEM_ID")


@dataclass(frozen=True)
class GraphConfig:
    tenant_id: str
    client_id: str
    client_secret: str
    drive_id: str
    item_id: str


class ConfigurationError(Exception):
    pass


class TokenAcquisitionError(Exception):
    pass


class GraphResponseError(Exception):
    pass


def _load_config() -> GraphConfig:
    missing = [name for name in REQUIRED_ENV_VARS if not os.getenv(name)]
    if missing:
        joined = ", ".join(missing)
        raise ConfigurationError(
            f"Missing required environment variable(s): {joined}. "
            "Create a local .env file from .env.example and set every value."
        )

    return GraphConfig(
        tenant_id=os.environ["TENANT_ID"],
        client_id=os.environ["CLIENT_ID"],
        client_secret=os.environ["CLIENT_SECRET"],
        drive_id=os.environ["DRIVE_ID"],
        item_id=os.environ["ITEM_ID"],
    )


def _build_msal_client(config: GraphConfig) -> msal.ConfidentialClientApplication:
    authority = f"https://login.microsoftonline.com/{config.tenant_id}"
    return msal.ConfidentialClientApplication(
        client_id=config.client_id,
        client_credential=config.client_secret,
        authority=authority,
    )


def _acquire_token_sync(config: GraphConfig) -> str:
    app = _build_msal_client(config)
    result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)

    access_token = result.get("access_token")
    if isinstance(access_token, str) and access_token:
        return access_token

    error = result.get("error", "unknown_error")
    description = result.get("error_description", "No error description returned by MSAL.")
    raise TokenAcquisitionError(
        "Microsoft Graph token acquisition failed. "
        f"MSAL error: {error}. Details: {description}"
    )


async def _acquire_token(config: GraphConfig) -> str:
    return await asyncio.to_thread(_acquire_token_sync, config)


def _worksheet_endpoint(config: GraphConfig) -> str:
    return (
        f"{GRAPH_BASE_URL}/drives/{config.drive_id}"
        f"/items/{config.item_id}/workbook/worksheets"
    )


def _graph_error_text(response: httpx.Response) -> str:
    try:
        payload = response.json()
    except ValueError:
        return response.text[:500] or "No response body returned."

    error = payload.get("error")
    if isinstance(error, dict):
        code = error.get("code", "unknown_code")
        message = error.get("message", "No message returned.")
        return f"{code}: {message}"

    return str(payload)[:500]


def _format_http_error(response: httpx.Response) -> str:
    detail = _graph_error_text(response)

    if response.status_code == 401:
        return (
            "## Error: Microsoft Graph returned 401 Unauthorized\n\n"
            "The app-only access token was rejected. Verify TENANT_ID, CLIENT_ID, "
            "CLIENT_SECRET, and the token audience for Microsoft Graph.\n\n"
            f"Graph detail: `{detail}`"
        )

    if response.status_code == 403:
        return (
            "## Error: Microsoft Graph returned 403 Forbidden\n\n"
            "The application can authenticate, but it is not authorized to read this workbook. "
            "Confirm the app registration has the Microsoft Graph `Files.Read.All` "
            "application permission and that tenant admin consent has been granted.\n\n"
            f"Graph detail: `{detail}`"
        )

    if response.status_code == 404:
        return (
            "## Error: Microsoft Graph returned 404 Not Found\n\n"
            "The workbook was not found at the configured DRIVE_ID and ITEM_ID, or the "
            "item is not an Excel workbook reachable through the workbook API. Verify both "
            "Microsoft Graph identifiers.\n\n"
            f"Graph detail: `{detail}`"
        )

    if response.status_code == 429:
        retry_after = response.headers.get("Retry-After", "not provided")
        return (
            "## Error: Microsoft Graph throttled the request\n\n"
            f"Graph returned 429 Too Many Requests. Retry-After: `{retry_after}`.\n\n"
            f"Graph detail: `{detail}`"
        )

    return (
        f"## Error: Microsoft Graph returned HTTP {response.status_code}\n\n"
        f"Graph detail: `{detail}`"
    )


def _escape_markdown_cell(value: Any) -> str:
    text = "" if value is None else str(value)
    return text.replace("|", "\\|").replace("\n", " ")


def _format_worksheets(payload: dict[str, Any]) -> str:
    worksheets = payload.get("value")
    if not isinstance(worksheets, list):
        raise GraphResponseError(
            "Unexpected Microsoft Graph response: expected a JSON object with a list field named `value`."
        )

    if not worksheets:
        return "## Worksheets\n\nNo worksheets were returned for this workbook."

    rows = ["## Worksheets", "", "| Name | Worksheet ID | Visibility |", "|---|---|---|"]
    for worksheet in worksheets:
        if not isinstance(worksheet, dict):
            raise GraphResponseError(
                "Unexpected Microsoft Graph response: worksheet entries were not JSON objects."
            )

        name = _escape_markdown_cell(worksheet.get("name", "[missing]"))
        worksheet_id = _escape_markdown_cell(worksheet.get("id", "[missing]"))
        visibility = _escape_markdown_cell(worksheet.get("visibility", "[missing]"))
        rows.append(f"| {name} | {worksheet_id} | {visibility} |")

    return "\n".join(rows)


async def _fetch_worksheets(config: GraphConfig, access_token: str) -> dict[str, Any] | str:
    headers = {
        "Authorization": f"Bearer {access_token}",
        "Accept": "application/json",
    }

    timeout = httpx.Timeout(20.0, connect=10.0)
    async with httpx.AsyncClient(timeout=timeout) as client:
        response = await client.get(_worksheet_endpoint(config), headers=headers)

    if response.status_code != 200:
        return _format_http_error(response)

    try:
        payload = response.json()
    except ValueError as exc:
        raise GraphResponseError(
            "Unexpected Microsoft Graph response: response body was not valid JSON."
        ) from exc

    if not isinstance(payload, dict):
        raise GraphResponseError(
            "Unexpected Microsoft Graph response: expected a JSON object response body."
        )

    return payload


@mcp.tool()
async def list_worksheets() -> str:
    """List worksheet names, IDs, and visibility states for the configured workbook."""
    try:
        config = _load_config()
        access_token = await _acquire_token(config)
        result = await _fetch_worksheets(config, access_token)
        if isinstance(result, str):
            return result
        return _format_worksheets(result)
    except ConfigurationError as exc:
        return f"## Error: Missing configuration\n\n{exc}"
    except TokenAcquisitionError as exc:
        return f"## Error: Token acquisition failed\n\n{exc}"
    except httpx.TimeoutException as exc:
        return (
            "## Error: Network timeout\n\n"
            "Timed out while calling Microsoft Graph. Check network connectivity and retry. "
            f"Details: `{type(exc).__name__}`"
        )
    except httpx.RequestError as exc:
        return (
            "## Error: Network request failed\n\n"
            "The request to Microsoft Graph could not be completed. Check DNS, proxy, "
            f"firewall, and network connectivity. Details: `{type(exc).__name__}: {exc}`"
        )
    except GraphResponseError as exc:
        return f"## Error: Unexpected Graph response\n\n{exc}"
    except Exception as exc:
        return (
            "## Error: Unexpected server failure\n\n"
            f"{type(exc).__name__}: {exc}"
        )


def main() -> None:
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
