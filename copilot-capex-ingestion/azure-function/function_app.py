import json
import logging

import azure.functions as func

from src.router import route_batch

app = func.FunctionApp(http_auth_level=func.AuthLevel.FUNCTION)


@app.route(route="ingest", methods=["POST"])
def ingest(req: func.HttpRequest) -> func.HttpResponse:
    logging.info("CaseFacts ingest request received.")

    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse(
            json.dumps({"error": "Request body must be valid JSON."}),
            status_code=400,
            mimetype="application/json",
        )

    try:
        result = route_batch(body)
    except ValueError as exc:
        return func.HttpResponse(
            json.dumps({"error": str(exc)}),
            status_code=400,
            mimetype="application/json",
        )
    except Exception as exc:  # noqa: BLE001
        logging.exception("Ingest failed.")
        return func.HttpResponse(
            json.dumps({"error": str(exc)}),
            status_code=500,
            mimetype="application/json",
        )

    status = 207 if result.get("errors") else 200
    return func.HttpResponse(
        json.dumps(result, default=str),
        status_code=status,
        mimetype="application/json",
    )


@app.route(route="workbooks/read", methods=["POST"])
def workbooks_read(req: func.HttpRequest) -> func.HttpResponse:
    """Agent-neutral Excel read → WorkbookContext (profile: classification | tabular | minimal)."""
    logging.info("Workbook read request received.")

    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse(
            json.dumps({"error": "Request body must be valid JSON."}),
            status_code=400,
            mimetype="application/json",
        )

    try:
        from src.workbook_reader import read_workbook_batch

        result = read_workbook_batch(body)
    except ValueError as exc:
        return func.HttpResponse(
            json.dumps({"error": str(exc)}),
            status_code=400,
            mimetype="application/json",
        )
    except Exception as exc:  # noqa: BLE001
        logging.exception("Workbook read failed.")
        return func.HttpResponse(
            json.dumps({"error": str(exc)}),
            status_code=500,
            mimetype="application/json",
        )

    status = 207 if result.get("errors") else 200
    return func.HttpResponse(
        json.dumps(result, default=str),
        status_code=status,
        mimetype="application/json",
    )


@app.route(route="health", methods=["GET"])
def health(_req: func.HttpRequest) -> func.HttpResponse:
    return func.HttpResponse(
        json.dumps({"status": "ok", "service": "casefacts-ingest", "workbookRead": True}),
        status_code=200,
        mimetype="application/json",
    )


@app.route(route="trim", methods=["POST"])
def trim(req: func.HttpRequest) -> func.HttpResponse:
    try:
        body = req.get_json()
    except ValueError:
        return func.HttpResponse(
            json.dumps({"error": "Request body must be valid JSON."}),
            status_code=400,
            mimetype="application/json",
        )

    from src.case_facts_trim import trim_case_facts

    case_facts = body.get("caseFacts") or body.get("case_facts")
    if not case_facts:
        return func.HttpResponse(
            json.dumps({"error": "caseFacts object is required."}),
            status_code=400,
            mimetype="application/json",
        )

    trimmed = trim_case_facts(
        case_facts,
        max_line_items=int(body.get("maxLineItems", 100)),
        max_word_chars=int(body.get("maxWordChars", 80000)),
    )
    return func.HttpResponse(
        json.dumps({"caseFacts": trimmed}, default=str),
        status_code=200,
        mimetype="application/json",
    )
