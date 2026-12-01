"""Batch evaluator

Reads an Excel sheet exported from Edorer, sends the candidates' answers to the
existing Solution Evaluator Lambda in batches, and writes a new Excel sheet
with a score and a reason for every answer.

The questions file is a small JSON file. It tells the script which Excel
columns hold answers, and what the question for each column is:
"""

import argparse
import json
import re
import sys
import time
from pathlib import Path

from openpyxl import load_workbook

# ---------------------------------------------------------------------------
# Settings. Each one can also be changed from the command line.
# ---------------------------------------------------------------------------
LAMBDA_FUNCTION_NAME = "solution-evaluator-prod-evaluate"
AWS_REGION = "us-east-1"
DEFAULT_BATCH_SIZE = 10          # answers sent to the Lambda in one call
DEFAULT_PAUSE_SECONDS = 0        # wait between batches (for Gemini rate limits)
MAX_ATTEMPTS_PER_CALL = 3        # tries for one Lambda call before giving up
SECONDS_BETWEEN_ATTEMPTS = 20    # wait before retrying a failed call

STATUS_SUCCESS = "success"
STATUS_FAILED = "failed"
STATUS_NOT_ANSWERED = "not answered"


def read_questions(questions_path):
    """Return {answer column name: question text} from the questions file."""
    with open(questions_path, encoding="utf-8") as questions_file:
        questions = json.load(questions_file)
    if not isinstance(questions, dict) or not questions:
        sys.exit("The questions file must be a JSON object: {column name: question text}.")
    return {str(column).strip(): str(text).strip() for column, text in questions.items()}


def find_answer_columns(sheet, questions):
    """Return {answer column name: column number}. Stop if a column is missing."""
    headers = {}
    for cell in sheet[1]:
        if cell.value is not None:
            headers[str(cell.value).strip()] = cell.column
    missing = [column for column in questions if column not in headers]
    if missing:
        sys.exit(
            "These answer columns are not in the Excel sheet: "
            + ", ".join(missing)
            + "\nColumns found: "
            + ", ".join(headers)
        )
    return {column: headers[column] for column in questions}


def collect_answers(sheet, questions, answer_columns):
    """Return one item for every (candidate row, question) pair."""
    items = []
    for row_number in range(2, sheet.max_row + 1):
        row_is_empty = all(cell.value in (None, "") for cell in sheet[row_number])
        if row_is_empty:
            continue
        for column_name, column_number in answer_columns.items():
            answer = sheet.cell(row=row_number, column=column_number).value
            items.append(
                {
                    "row_number": row_number,
                    "column_name": column_name,
                    "question": questions[column_name],
                    "answer": "" if answer is None else str(answer).strip(),
                }
            )
    return items


def split_into_batches(items, batch_size):
    """Split a list into smaller lists of at most batch_size items."""
    return [items[start:start + batch_size] for start in range(0, len(items), batch_size)]


def create_lambda_client(region):
    """Create the AWS Lambda client. boto3 is only needed for real runs."""
    import boto3
    from botocore.config import Config

    # read_timeout is longer than the Lambda's own 30 second limit.
    # Automatic retries are off because this script does its own retries.
    config = Config(read_timeout=90, connect_timeout=10, retries={"max_attempts": 0})
    return boto3.client("lambda", region_name=region, config=config)


def invoke_evaluator_lambda(lambda_client, function_name, batch):
    """Send one batch to the Lambda. Return one evaluation text per answer."""
    request_body = {
        "questions": [{"description": item["question"]} for item in batch],
        "solutions": [[item["answer"]] for item in batch],
    }
    # The Lambda expects the same shape that API Gateway sends: a "body" string.
    payload = json.dumps({"body": json.dumps(request_body)})

    response = lambda_client.invoke(FunctionName=function_name, Payload=payload)
    result = json.loads(response["Payload"].read())

    if response.get("FunctionError"):
        raise RuntimeError(f"Lambda error: {result.get('errorMessage', result)}")
    if result.get("statusCode") != 200:
        raise RuntimeError(f"Lambda returned status {result.get('statusCode')}: {result.get('body')}")

    evaluations = json.loads(result["body"]).get("results", [])
    if len(evaluations) != len(batch):
        raise RuntimeError(f"Sent {len(batch)} answers but received {len(evaluations)} results.")
    return [evaluation.get("evaluation", "") for evaluation in evaluations]


def invoke_with_retries(lambda_client, function_name, batch):
    """Call the Lambda, retrying a few times. Return None if every try fails."""
    for attempt in range(1, MAX_ATTEMPTS_PER_CALL + 1):
        try:
            return invoke_evaluator_lambda(lambda_client, function_name, batch)
        except Exception as error:  # any failure is retried, then reported
            print(f"    attempt {attempt} of {MAX_ATTEMPTS_PER_CALL} failed: {error}")
            if attempt < MAX_ATTEMPTS_PER_CALL:
                time.sleep(SECONDS_BETWEEN_ATTEMPTS)
    return None


def parse_evaluation(evaluation_text):
    """Pull the score and the reason out of the text Gemini returned."""
    cleaned = re.sub(r"^```(?:json)?|```$", "", evaluation_text.strip(), flags=re.MULTILINE).strip()

    for candidate in (cleaned, "{" + cleaned.rstrip(",") + "}"):
        try:
            parsed = json.loads(candidate)
        except ValueError:
            continue
        if isinstance(parsed, dict) and "Score" in parsed:
            explanation = parsed.get("Explanation", "")
            if isinstance(explanation, list):
                explanation = "\n".join(f"- {point}" for point in explanation)
            return to_number(parsed["Score"]), str(explanation).strip()

    # The text was not valid JSON. Find the score and keep the whole text.
    match = re.search(r'"?Score"?\s*[:=]\s*"?(\d+(?:\.\d+)?)', cleaned, flags=re.IGNORECASE)
    score = to_number(match.group(1)) if match else None
    return score, cleaned


def to_number(value):
    """Turn "7" into 7 and "7.5" into 7.5. Return None if it is not a number."""
    try:
        number = float(str(value).strip())
    except ValueError:
        return None
    return int(number) if number.is_integer() else number


def evaluate_batch(lambda_client, function_name, batch):
    """Evaluate one batch. If the whole batch fails, try its answers one by one."""
    evaluations = invoke_with_retries(lambda_client, function_name, batch)
    if evaluations is not None:
        return [(STATUS_SUCCESS, text) for text in evaluations]
    if len(batch) == 1:
        return [(STATUS_FAILED, "")]

    print("    batch failed, trying its answers one by one")
    results = []
    for item in batch:
        single = invoke_with_retries(lambda_client, function_name, [item])
        results.append((STATUS_SUCCESS, single[0]) if single else (STATUS_FAILED, ""))
    return results


def add_result_columns(sheet, answer_columns):
    """Add Score, Reason and Status columns for every answer column."""
    result_columns = {}
    next_column = sheet.max_column + 1
    for column_name in answer_columns:
        result_columns[column_name] = next_column
        sheet.cell(row=1, column=next_column, value=f"{column_name} - Score")
        sheet.cell(row=1, column=next_column + 1, value=f"{column_name} - Reason")
        sheet.cell(row=1, column=next_column + 2, value=f"{column_name} - Status")
        next_column += 3
    return result_columns


def write_result(sheet, result_columns, item, status, score, reason):
    """Write one answer's result into its row."""
    first_column = result_columns[item["column_name"]]
    sheet.cell(row=item["row_number"], column=first_column, value=score)
    sheet.cell(row=item["row_number"], column=first_column + 1, value=reason)
    sheet.cell(row=item["row_number"], column=first_column + 2, value=status)


def parse_arguments():
    parser = argparse.ArgumentParser(description="Evaluate an Edorer Excel export in batches.")
    parser.add_argument("input_excel", help="Excel file exported from Edorer (.xlsx)")
    parser.add_argument("--questions", required=True, help="JSON file: {answer column name: question text}")
    parser.add_argument("--output", help="Output Excel file (default: <input name>-evaluated.xlsx)")
    parser.add_argument("--sheet-name", help="Sheet to read (default: the first sheet)")
    parser.add_argument("--batch-size", type=int, default=DEFAULT_BATCH_SIZE, help="Answers per Lambda call")
    parser.add_argument("--pause-seconds", type=float, default=DEFAULT_PAUSE_SECONDS, help="Wait between batches")
    parser.add_argument("--function-name", default=LAMBDA_FUNCTION_NAME, help="Lambda function to call")
    parser.add_argument("--region", default=AWS_REGION, help="AWS region of the Lambda")
    parser.add_argument("--dry-run", action="store_true", help="Read the Excel and show the batches, but do not call the Lambda")
    return parser.parse_args()


def main():
    arguments = parse_arguments()
    if arguments.batch_size < 1:
        sys.exit("--batch-size must be 1 or more.")

    input_path = Path(arguments.input_excel)
    output_path = Path(arguments.output) if arguments.output else input_path.with_name(f"{input_path.stem}-evaluated.xlsx")

    questions = read_questions(arguments.questions)
    workbook = load_workbook(input_path)
    sheet = workbook[arguments.sheet_name] if arguments.sheet_name else workbook.worksheets[0]
    answer_columns = find_answer_columns(sheet, questions)

    items = collect_answers(sheet, questions, answer_columns)
    answered = [item for item in items if item["answer"]]
    not_answered = [item for item in items if not item["answer"]]
    batches = split_into_batches(answered, arguments.batch_size)

    candidate_count = len({item["row_number"] for item in items})
    print(f"Candidates: {candidate_count}")
    print(f"Answers to evaluate: {len(answered)} (not answered: {len(not_answered)})")
    print(f"Batches: {len(batches)} of up to {arguments.batch_size} answers")

    if arguments.dry_run:
        for batch_number, batch in enumerate(batches, start=1):
            rows = ", ".join(f"row {item['row_number']} / {item['column_name']}" for item in batch)
            print(f"  batch {batch_number}: {rows}")
        print("Dry run only. The Lambda was not called and no file was written.")
        return

    result_columns = add_result_columns(sheet, answer_columns)
    for item in not_answered:
        write_result(sheet, result_columns, item, STATUS_NOT_ANSWERED, None, "")

    lambda_client = create_lambda_client(arguments.region)
    failed_count = 0
    for batch_number, batch in enumerate(batches, start=1):
        print(f"  batch {batch_number} of {len(batches)} ({len(batch)} answers)")
        for item, (status, evaluation_text) in zip(batch, evaluate_batch(lambda_client, arguments.function_name, batch)):
            score, reason = parse_evaluation(evaluation_text) if status == STATUS_SUCCESS else (None, "")
            failed_count += status == STATUS_FAILED
            write_result(sheet, result_columns, item, status, score, reason)
        workbook.save(output_path)  # save after every batch so progress is not lost
        if arguments.pause_seconds and batch_number < len(batches):
            time.sleep(arguments.pause_seconds)

    workbook.save(output_path)
    print(f"Done. Evaluated: {len(answered) - failed_count}, failed: {failed_count}, not answered: {len(not_answered)}")
    print(f"Results saved to: {output_path}")


if __name__ == "__main__":
    main()
