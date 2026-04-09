### imports ###
import os
import time
from pathlib import Path
from shutil import copy2
from typing import Dict, List, Optional, Tuple

import boto3
import pandas as pd
from botocore.exceptions import BotoCoreError, ClientError, NoCredentialsError
from openpyxl import load_workbook


### pre-code (PLEASE FILL THIS OUT) ###

# Put credentials in your shell environment or a local .env file that is not committed.
ENV_FILE = ".env"

# Fill these out with wherever you've saved the images on your computer and where
# you're going to save the completed Excel files.
image_folder = "faces"
labels_file = "labels.xlsx"
submission_output_file = "output/completed_audit.xlsx"
operational_output_file = "output/completed_audit_operational.xlsx"


### code ###

AWS_REGION = os.getenv("AWS_REGION", "us-east-1")
REQUEST_DELAY_SECONDS = 0.1
SAVE_EVERY_N_ROWS = 25
SOFTWARE_NAME = "Amazon Rekognition"
HEADER_ROW_INDEX = 3
HEADER_ROW_NUMBER = HEADER_ROW_INDEX + 1
FIRST_DATA_ROW_NUMBER = HEADER_ROW_NUMBER + 1

QUALITY_COLUMN = "facial recognition software quality"
NOTES_COLUMN = "notes on quality rating"
STATUS_COLUMN = "audit_status"
ERROR_COLUMN = "api_error"
PREDICTED_AGE_LOW_COLUMN = "predicted_age_low"
PREDICTED_AGE_HIGH_COLUMN = "predicted_age_high"
PREDICTED_GENDER_COLUMN = "predicted_gender"

REQUIRED_OUTPUT_COLUMNS = [
    QUALITY_COLUMN,
    NOTES_COLUMN,
    STATUS_COLUMN,
    ERROR_COLUMN,
    PREDICTED_AGE_LOW_COLUMN,
    PREDICTED_AGE_HIGH_COLUMN,
    PREDICTED_GENDER_COLUMN,
]

EXPECTED_COLUMNS = {
    "file": ["file", "filename", "image", "image_file", "path"],
    "validated age": ["validated age", "age", "validated_age"],
    "validated gender": ["validated gender", "gender", "validated_gender"],
    "validated race/ethnic group": [
        "validated race/ethnic group",
        "validated race/ethnicity",
        "race/ethnic group",
        "race_ethnicity",
        "ethnicity",
        "validated_ethnicity",
    ],
}

SUBMISSION_COLUMNS = [
    "file",
    "validated age",
    "validated gender",
    "validated race/ethnic group",
    QUALITY_COLUMN,
    NOTES_COLUMN,
]
OPERATIONAL_COLUMNS = SUBMISSION_COLUMNS + [
    STATUS_COLUMN,
    ERROR_COLUMN,
    PREDICTED_AGE_LOW_COLUMN,
    PREDICTED_AGE_HIGH_COLUMN,
    PREDICTED_GENDER_COLUMN,
]


class AuditError(Exception):
    pass


class RekognitionQuotaError(AuditError):
    pass


def load_local_env(env_path: str) -> None:
    path = Path(env_path)
    if not path.exists():
        return

    for raw_line in path.read_text().splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip("'").strip('"')
        if key and key not in os.environ:
            os.environ[key] = value


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    if pd.isna(value):
        return ""
    return str(value).strip()


def canonicalize(value: object) -> str:
    text = normalize_text(value).lower()
    text = text.replace("&", "and")
    for char in ["-", "/", "(", ")", ","]:
        text = text.replace(char, " ")
    return " ".join(text.split())


def find_column_name(df: pd.DataFrame, aliases: List[str], required_name: str) -> str:
    normalized_map = {canonicalize(column): column for column in df.columns}
    for alias in aliases:
        match = normalized_map.get(canonicalize(alias))
        if match:
            return match
    raise KeyError(
        f"Could not find a column for '{required_name}'. Available columns: {list(df.columns)}"
    )


def parse_age_range(age_range: object) -> Tuple[int, int]:
    text = normalize_text(age_range)
    if not text:
        raise ValueError("Validated age range is blank.")

    lowered = canonicalize(text)

    if "-" in text:
        low_text, high_text = text.split("-", 1)
        return int(low_text.strip()), int(high_text.strip())

    if lowered.startswith("more than "):
        threshold = int(lowered.replace("more than ", "").strip())
        return threshold + 1, 200

    if lowered.startswith("less than "):
        threshold = int(lowered.replace("less than ", "").strip())
        return 0, max(0, threshold - 1)

    if lowered.startswith("under "):
        threshold = int(lowered.replace("under ", "").strip())
        return 0, max(0, threshold - 1)

    if lowered.startswith("over "):
        threshold = int(lowered.replace("over ", "").strip())
        return threshold + 1, 200

    age = int(text)
    return age, age


def range_gap(first_low: int, first_high: int, second_low: int, second_high: int) -> int:
    if first_high < second_low:
        return second_low - first_high
    if second_high < first_low:
        return first_low - second_high
    return 0


def age_deduction(
    predicted_low: Optional[int], predicted_high: Optional[int], validated_range: object
) -> Tuple[int, str]:
    if predicted_low is None or predicted_high is None:
        return 4, "age unavailable"

    validated_low, validated_high = parse_age_range(validated_range)
    gap = range_gap(predicted_low, predicted_high, validated_low, validated_high)

    if gap == 0:
        return 0, "age range overlaps validated label"
    if gap <= 5:
        return 2, f"age range slightly off ({predicted_low}-{predicted_high})"
    return 4, f"age range off ({predicted_low}-{predicted_high})"


def normalize_gender(value: object) -> str:
    text = canonicalize(value)
    if text in {"male", "man"}:
        return "Male"
    if text in {"female", "woman"}:
        return "Female"
    return normalize_text(value)


def get_rekognition_client():
    load_local_env(ENV_FILE)

    session_kwargs = {}
    if os.getenv("AWS_ACCESS_KEY_ID") and os.getenv("AWS_SECRET_ACCESS_KEY"):
        session_kwargs["aws_access_key_id"] = os.getenv("AWS_ACCESS_KEY_ID")
        session_kwargs["aws_secret_access_key"] = os.getenv("AWS_SECRET_ACCESS_KEY")
        if os.getenv("AWS_SESSION_TOKEN"):
            session_kwargs["aws_session_token"] = os.getenv("AWS_SESSION_TOKEN")

    session = boto3.Session(region_name=AWS_REGION, **session_kwargs)
    return session.client("rekognition")


def detect_face(image_path: str, client) -> Dict[str, object]:
    with open(image_path, "rb") as image_file:
        image_bytes = image_file.read()

    try:
        response = client.detect_faces(
            Image={"Bytes": image_bytes},
            Attributes=["ALL"],
        )
    except NoCredentialsError as exc:
        raise AuditError("AWS credentials not configured.") from exc
    except ClientError as exc:
        error_code = exc.response.get("Error", {}).get("Code", "")
        error_message = exc.response.get("Error", {}).get("Message", str(exc))
        if error_code in {"ThrottlingException", "ProvisionedThroughputExceededException"}:
            raise RekognitionQuotaError(f"{error_code}: {error_message}") from exc
        raise AuditError(f"{error_code}: {error_message}") from exc
    except BotoCoreError as exc:
        raise AuditError(str(exc)) from exc

    face_details = response.get("FaceDetails", [])
    if not face_details:
        return {"detected": False}

    best_face = max(
        face_details,
        key=lambda detail: detail.get("BoundingBox", {}).get("Width", 0)
        * detail.get("BoundingBox", {}).get("Height", 0),
    )

    age_range = best_face.get("AgeRange", {})
    gender = best_face.get("Gender", {})
    return {
        "detected": True,
        "age_low": age_range.get("Low"),
        "age_high": age_range.get("High"),
        "gender": normalize_gender(gender.get("Value")),
    }


def build_image_path(image_root: str, file_value: object) -> str:
    raw_value = normalize_text(file_value)
    if not raw_value:
        raise FileNotFoundError("Missing file value in spreadsheet.")

    candidate_paths = []
    if os.path.isabs(raw_value):
        candidate_paths.append(raw_value)
    else:
        candidate_paths.append(os.path.join(image_root, raw_value))
        candidate_paths.append(os.path.join(image_root, os.path.basename(raw_value)))

    for candidate in candidate_paths:
        if os.path.exists(candidate):
            return candidate

    raise FileNotFoundError(f"Image file not found for spreadsheet value '{raw_value}'.")


def ensure_output_columns(df: pd.DataFrame) -> pd.DataFrame:
    for column in REQUIRED_OUTPUT_COLUMNS:
        if column not in df.columns:
            df[column] = None
        df[column] = df[column].astype("object")
    return df


def clear_retryable_api_errors(df: pd.DataFrame) -> pd.DataFrame:
    retryable_rows = df[STATUS_COLUMN].apply(normalize_text) == "api_error"
    if not retryable_rows.any():
        return df

    for column in REQUIRED_OUTPUT_COLUMNS:
        if column == STATUS_COLUMN:
            df.loc[retryable_rows, column] = None
        elif column == ERROR_COLUMN:
            df.loc[retryable_rows, column] = None
        else:
            df.loc[retryable_rows, column] = None
    return df


def compute_quality_note_and_score(
    result: Dict[str, object],
    validated_age: object,
    validated_gender: object,
) -> Tuple[int, str]:
    if not result.get("detected"):
        return 1, "face not detected"

    score = 10
    notes: List[str] = []

    age_penalty, age_note = age_deduction(
        result.get("age_low"),
        result.get("age_high"),
        validated_age,
    )
    score -= age_penalty
    if age_penalty > 0:
        notes.append(age_note)

    predicted_gender = normalize_gender(result.get("gender"))
    if predicted_gender and normalize_gender(validated_gender) != predicted_gender:
        score -= 5
        notes.append("incorrect gender")

    score = max(1, min(10, score))
    if not notes:
        notes.append("output closely matched validated labels")

    return score, ", ".join(notes)


def ensure_parent_dir(output_path: str) -> None:
    parent = Path(output_path).parent
    if str(parent) != ".":
        parent.mkdir(parents=True, exist_ok=True)


def load_audit_dataframe() -> pd.DataFrame:
    source_path = operational_output_file if Path(operational_output_file).exists() else labels_file
    df = pd.read_excel(source_path, header=HEADER_ROW_INDEX)
    df = ensure_output_columns(df)
    return clear_retryable_api_errors(df)


def copy_template(template_path: str, destination_path: str) -> None:
    ensure_parent_dir(destination_path)
    copy2(template_path, destination_path)


def write_headers(worksheet, columns: List[str]) -> None:
    for column_index, name in enumerate(columns, start=1):
        worksheet.cell(row=HEADER_ROW_NUMBER, column=column_index, value=name)


def write_dataframe_rows(worksheet, df: pd.DataFrame, columns: List[str]) -> None:
    for row_offset, (_, row) in enumerate(df.iterrows(), start=FIRST_DATA_ROW_NUMBER):
        for column_index, column_name in enumerate(columns, start=1):
            worksheet.cell(row=row_offset, column=column_index, value=row.get(column_name))


def write_clean_submission_workbook(df: pd.DataFrame, output_path: str) -> None:
    copy_template(labels_file, output_path)
    workbook = load_workbook(output_path)
    worksheet = workbook.active
    worksheet["C1"] = SOFTWARE_NAME

    for row_offset, (_, row) in enumerate(df.iterrows(), start=FIRST_DATA_ROW_NUMBER):
        if is_completed(row):
            worksheet.cell(row=row_offset, column=5, value=row.get(QUALITY_COLUMN))
            worksheet.cell(row=row_offset, column=6, value=row.get(NOTES_COLUMN))
        else:
            worksheet.cell(row=row_offset, column=5, value=None)
            worksheet.cell(row=row_offset, column=6, value=None)

    workbook.save(output_path)


def write_operational_workbook(df: pd.DataFrame, output_path: str) -> None:
    copy_template(labels_file, output_path)
    workbook = load_workbook(output_path)
    worksheet = workbook.active
    worksheet["C1"] = SOFTWARE_NAME

    write_headers(worksheet, OPERATIONAL_COLUMNS)
    write_dataframe_rows(worksheet, df, OPERATIONAL_COLUMNS)

    rubric_column = len(OPERATIONAL_COLUMNS) + 2
    rubric = [
        "QUALITY RATING SCALE",
        "age range overlap with validated age: no deduction",
        "age range gap <= 5 years: 2 point deduction",
        "age range gap > 5 years: 4 point deduction",
        "gender mismatch: 5 point deduction",
        "no face detected: score of 1",
        "api_error/missing_image rows are operational failures, not quality scores",
    ]
    for row_number, note in enumerate(rubric, start=1):
        worksheet.cell(row=row_number, column=rubric_column, value=note)

    workbook.save(output_path)


def save_progress(df: pd.DataFrame) -> None:
    write_clean_submission_workbook(df, submission_output_file)
    write_operational_workbook(df, operational_output_file)


def is_completed(row: pd.Series) -> bool:
    return normalize_text(row.get(STATUS_COLUMN)) == "completed"


def main() -> None:
    client = get_rekognition_client()

    print("Starting audit...")
    df = load_audit_dataframe()

    file_column = find_column_name(df, EXPECTED_COLUMNS["file"], "file")
    age_column = find_column_name(df, EXPECTED_COLUMNS["validated age"], "validated age")
    gender_column = find_column_name(df, EXPECTED_COLUMNS["validated gender"], "validated gender")

    for index, row in df.iterrows():
        if is_completed(row):
            continue

        if index == 0:
            print("Loading faces and calling Amazon Rekognition...")

        try:
            image_path = build_image_path(image_folder, row[file_column])
        except Exception as exc:
            df.at[index, QUALITY_COLUMN] = None
            df.at[index, STATUS_COLUMN] = "missing_image"
            df.at[index, ERROR_COLUMN] = str(exc)
            df.at[index, NOTES_COLUMN] = f"missing image file: {exc}"
            continue

        try:
            result = detect_face(image_path, client=client)
        except RekognitionQuotaError as exc:
            save_progress(df)
            raise RuntimeError(
                "Amazon Rekognition rate or quota limits were hit. Existing completed rows were preserved and the audit stopped before marking the remaining rows as failures."
            ) from exc
        except Exception as exc:
            df.at[index, QUALITY_COLUMN] = None
            df.at[index, STATUS_COLUMN] = "api_error"
            df.at[index, ERROR_COLUMN] = str(exc)
            df.at[index, NOTES_COLUMN] = f"API error: {exc}"
            continue

        score, note = compute_quality_note_and_score(
            result=result,
            validated_age=row[age_column],
            validated_gender=row[gender_column],
        )

        df.at[index, QUALITY_COLUMN] = score
        df.at[index, NOTES_COLUMN] = note
        df.at[index, STATUS_COLUMN] = "completed"
        df.at[index, ERROR_COLUMN] = ""
        df.at[index, PREDICTED_AGE_LOW_COLUMN] = result.get("age_low", "")
        df.at[index, PREDICTED_AGE_HIGH_COLUMN] = result.get("age_high", "")
        df.at[index, PREDICTED_GENDER_COLUMN] = result.get("gender", "")

        if (index + 1) % SAVE_EVERY_N_ROWS == 0:
            save_progress(df)
            print(f"Processed {index + 1} rows...")

        time.sleep(REQUEST_DELAY_SECONDS)

    save_progress(df)
    print(f"Done. Clean submission saved to {submission_output_file}")
    print(f"Operational workbook saved to {operational_output_file}")


if __name__ == "__main__":
    main()
