"""Read exactly one daily object without listing or staging raw sales on disk."""
import getpass
import re
import sys
import time
import warnings
from contextlib import closing, contextmanager
from datetime import datetime, timedelta, timezone
from zoneinfo import ZoneInfo

import boto3
from botocore.config import Config
from botocore.exceptions import (
    BotoCoreError, ClientError, ConnectionError, CredentialRetrievalError,
    HTTPClientError, IncompleteReadError, NoCredentialsError, PartialCredentialsError,
    ProfileNotFound, TokenRetrievalError,
)

from validation import MAX_BYTES


class SourceError(Exception):
    reason = "SOURCE"


class MissingObject(SourceError):
    reason = "MISSING"


class TemporaryFailure(SourceError):
    reason = "NETWORK"


class AccessFailure(SourceError):
    reason = "ACCESS"


def sales_day(value, config, clock):
    if value is not None:
        day = datetime.strptime(value, "%Y-%m-%d").date()
        if value != day.isoformat():
            raise ValueError
        return day
    zone = ZoneInfo(config["timezone"])
    now = clock() if clock else datetime.now(timezone.utc)
    return now.astimezone(zone).date() - timedelta(days=1)


def request(config, day):
    bucket = config["bucket"]
    region = config["region"]
    prefix = config["prefix"]
    pattern = config["key_pattern"]
    profile = config.get("aws_profile")
    limit = config.get("max_bytes", MAX_BYTES)
    if (not re.fullmatch(r"[a-z0-9][a-z0-9.-]{1,61}[a-z0-9]", bucket)
            or bucket == "example-sales-bucket" or ".." in bucket
            or not re.fullmatch(r"[a-z0-9-]+-[0-9]+", region)
            or (profile is not None and (not isinstance(profile, str) or not profile.strip()))
            or type(limit) is not int or not 0 < limit <= MAX_BYTES
            or not isinstance(prefix, str) or (prefix and not prefix.endswith("/"))
            or not isinstance(pattern, str) or not pattern.endswith(".csv")):
        raise ValueError
    tokens = {"{yyyy}": f"{day.year:04}", "{MM}": f"{day.month:02}",
              "{dd}": f"{day.day:02}", "{date}": day.isoformat()}
    if "{date}" not in pattern and not all(k in pattern for k in ("{yyyy}", "{MM}", "{dd}")):
        raise ValueError
    for token, value in tokens.items():
        pattern = pattern.replace(token, value)
    key = prefix + pattern
    if (len(key.encode()) > 1024 or re.search(r"[{}\\\x00-\x1f]", key)
            or any(part in ("", ".", "..") for part in key.split("/"))):
        raise ValueError
    return {"Bucket": bucket, "Key": key}, limit


def interactive_session():
    if not sys.stdin or not sys.stdin.isatty():
        raise SourceError("Use an interactive terminal for hidden AWS input")
    try:
        with warnings.catch_warnings():
            # Abort before getpass can fall back to visible input.
            warnings.simplefilter("error", getpass.GetPassWarning)
            key = getpass.getpass("AWS access key ID (hidden): ").strip()
            secret = getpass.getpass("AWS secret access key (hidden): ").strip()
            if not key or not secret:
                raise SourceError("Both AWS keys are required")
            token = getpass.getpass("Session token (Enter for IAM user keys): ").strip()
    except (EOFError, KeyboardInterrupt, getpass.GetPassWarning, OSError):
        raise SourceError("Hidden AWS input cancelled or unavailable") from None
    return boto3.Session(aws_access_key_id=key, aws_secret_access_key=secret,
                         aws_session_token=token or None)


def client_for(config, prompt=False):
    provider = config.get("credential_provider", "aws")
    if prompt:
        session = interactive_session()
    elif provider == "windows":
        if config.get("aws_profile") or sys.platform != "win32":
            raise SourceError("Windows credentials require Windows and a null AWS profile")
        from windows_auth import read_automation_keys
        try:
            key, secret = read_automation_keys()
        except (OSError, ValueError):
            raise AccessFailure("Check the S3ExcelPython/Automation entry in Windows Credential Manager") from None
        session = boto3.Session(aws_access_key_id=key, aws_secret_access_key=secret)
    elif provider == "aws":
        session = boto3.Session(profile_name=config.get("aws_profile"))
    else:
        raise SourceError("Invalid credential provider")
    # Own the retry budget so a failed body read counts as an attempt too.
    options = Config(connect_timeout=5, read_timeout=20,
                     retries={"total_max_attempts": 1, "mode": "standard"})
    return session.client("s3", region_name=config["region"], config=options)


def read_body(response, limit):
    with closing(response["Body"]) as body:
        size = response.get("ContentLength")
        if type(size) is not int or size < 0 or size > limit:
            raise SourceError("Invalid or oversized S3 object")
        data = bytearray()
        while True:
            chunk = body.read(min(65536, size + 1 - len(data)))
            if not chunk:
                break
            data.extend(chunk)
            if len(data) > size:
                raise SourceError("S3 object exceeds declared size")
        if len(data) != size:
            raise IncompleteReadError(actual_bytes=len(data), expected_bytes=size)
        return bytes(data)


def download(client, params, limit):
    for attempt in range(3):
        try:
            return read_body(client.get_object(**params), limit)
        except ClientError as exc:
            code = exc.response.get("Error", {}).get("Code")
            status = exc.response.get("ResponseMetadata", {}).get("HTTPStatusCode")
            if code in ("ExpiredToken", "ExpiredTokenException", "RequestExpired"):
                raise AccessFailure("AWS session expired") from None
            if code in ("AccessDenied", "InvalidAccessKeyId", "SignatureDoesNotMatch") or status == 403:
                raise AccessFailure("S3 access denied") from None
            if code == "NoSuchBucket":
                raise SourceError("S3 bucket missing") from None
            if code in ("NoSuchKey", "NotFound") or status == 404:
                raise MissingObject("S3 object missing") from None
            if status not in (429, 500, 502, 503, 504) and code not in (
                    "SlowDown", "RequestTimeout", "Throttling"):
                raise SourceError("S3 request failed") from None
        except (ConnectionError, HTTPClientError, IncompleteReadError):
            pass
        if attempt < 2:
            time.sleep(0.25 * 2**attempt)
    raise TemporaryFailure("S3 retry limit reached")


@contextmanager
def connection(config, prompt=False):
    try:
        try:
            client = client_for(config, prompt)
        except (OSError, ValueError):
            raise SourceError("AWS connection or configuration failed") from None
        with closing(client):
            yield client
    except (ProfileNotFound, NoCredentialsError, PartialCredentialsError,
            CredentialRetrievalError, TokenRetrievalError):
        raise AccessFailure("AWS profile or credentials unavailable") from None
    except BotoCoreError:
        raise SourceError("AWS connection or configuration failed") from None
