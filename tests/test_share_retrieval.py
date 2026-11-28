"""Regression tests for reliable shared-conversation and image retrieval.

Run from the repository root with:
    python -m unittest discover -s tests -v

All HTTP responses are faked; the tests never contact ChatGPT.
"""
from __future__ import annotations

import contextlib
import importlib
import io
import json
import sys
import tempfile
import types
import unittest
import zipfile
from pathlib import Path
from unittest.mock import patch


REPO_ROOT = Path(__file__).resolve().parents[1]
if str(REPO_ROOT) not in sys.path:
    sys.path.insert(0, str(REPO_ROOT))


def _install_import_stubs_when_needed() -> None:
    """Allow this focused suite to run without the app's runtime packages."""
    try:
        importlib.import_module("tzlocal")
    except ImportError:
        tzlocal_stub = types.ModuleType("tzlocal")
        tzlocal_stub.get_localzone = lambda: None
        sys.modules["tzlocal"] = tzlocal_stub

    try:
        importlib.import_module("curl_cffi")
    except ImportError:
        curl_cffi_stub = types.ModuleType("curl_cffi")

        class RequestException(Exception):
            pass

        class MissingSession:
            def __init__(self, *args, **kwargs):
                raise RuntimeError(
                    "curl_cffi is required for real network requests; "
                    "tests inject a fake session."
                )

        curl_cffi_stub.requests = types.SimpleNamespace(
            Session=MissingSession,
            exceptions=types.SimpleNamespace(
                RequestException=RequestException,
            ),
        )
        sys.modules["curl_cffi"] = curl_cffi_stub


_install_import_stubs_when_needed()
bridge = importlib.import_module("chatgpt_conversation_bridge")
REQUEST_EXCEPTION = bridge.requests.exceptions.RequestException


class FakeTimeout(REQUEST_EXCEPTION):
    pass


class FakeConnectionError(REQUEST_EXCEPTION):
    pass


class FakeResponse:
    def __init__(
        self,
        status_code: int = 200,
        *,
        json_data=None,
        content: bytes = b"",
        headers=None,
        json_error: Exception | None = None,
    ):
        self.status_code = status_code
        self._json_data = json_data
        self.content = content
        self.headers = headers or {}
        self._json_error = json_error

    def json(self):
        if self._json_error is not None:
            raise self._json_error
        return self._json_data


class FakeSession:
    def __init__(self, responses_by_url):
        self.responses_by_url = {
            url: list(responses)
            for url, responses in responses_by_url.items()
        }
        self.calls = []

    def get(self, url, *, timeout):
        self.calls.append((url, timeout))
        queue = self.responses_by_url.get(url)
        if not queue:
            raise AssertionError(f"Unexpected or exhausted request: {url}")
        item = queue.pop(0)
        if isinstance(item, Exception):
            raise item
        return item


class RetrievalRetryTests(unittest.TestCase):
    SHARE_URL = "https://chatgpt.com/share/test-share-id"
    SHARE_PAGE_URL = SHARE_URL
    API_URL = "https://chatgpt.com/backend-api/share/test-share-id"
    RESOLVER_URL = (
        "https://chatgpt.com/backend-api/share/test-share-id/file/file_test123"
    )
    DOWNLOAD_URL = "https://files.example.test/image.png"
    UPLOAD = {
        "asset_pointer": "sediment://file_test123?size=large",
        "content_type": "image_asset_pointer",
        "filename": "diagram.png",
    }

    def test_share_page_timeout_is_retried_with_explicit_timeout(self):
        session = FakeSession({
            self.SHARE_PAGE_URL: [FakeTimeout("read timed out"), FakeResponse()],
            self.API_URL: [FakeResponse(json_data={"title": "Example"})],
        })
        sleeps = []

        with patch.object(bridge.requests, "Session", return_value=session), \
             patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            conversation, returned_session, share_id = (
                bridge.load_public_share_conversation(self.SHARE_URL)
            )

        self.assertEqual(conversation, {"title": "Example"})
        self.assertIs(returned_session, session)
        self.assertEqual(share_id, "test-share-id")
        self.assertEqual(
            [url for url, _ in session.calls],
            [self.SHARE_PAGE_URL, self.SHARE_PAGE_URL, self.API_URL],
        )
        self.assertEqual(
            [timeout for _, timeout in session.calls],
            [(20, 180), (20, 180), (20, 180)],
        )
        self.assertEqual(sleeps, [2])

    def test_conversation_json_retries_transient_http_503(self):
        session = FakeSession({
            self.SHARE_PAGE_URL: [FakeResponse()],
            self.API_URL: [
                FakeResponse(503),
                FakeResponse(json_data={"title": "Recovered"}),
            ],
        })
        sleeps = []

        with patch.object(bridge.requests, "Session", return_value=session), \
             patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            conversation, _, _ = bridge.load_public_share_conversation(
                self.SHARE_URL
            )

        self.assertEqual(conversation, {"title": "Recovered"})
        self.assertEqual(len(session.calls), 3)
        self.assertEqual(sleeps, [2])

    def test_conversation_retrieval_stops_after_retry_limit(self):
        session = FakeSession({
            self.SHARE_PAGE_URL: [FakeResponse()],
            self.API_URL: [FakeResponse(503) for _ in range(3)],
        })
        sleeps = []

        with patch.object(bridge.requests, "Session", return_value=session), \
             patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            with self.assertRaises(bridge.ExtractionError):
                bridge.load_public_share_conversation(self.SHARE_URL)

        self.assertEqual(len(session.calls), 4)
        self.assertEqual(sleeps, [2, 4])

    def test_permanent_share_page_404_fails_without_retry(self):
        session = FakeSession({self.SHARE_PAGE_URL: [FakeResponse(404)]})

        with patch.object(bridge.requests, "Session", return_value=session):
            with self.assertRaises(bridge.ExtractionError):
                bridge.load_public_share_conversation(self.SHARE_URL)

        self.assertEqual(len(session.calls), 1)

    def test_unexpected_programming_errors_are_not_retried(self):
        session = FakeSession({self.DOWNLOAD_URL: [ValueError("bad input")]})
        sleeps = []

        with patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            with self.assertRaisesRegex(ValueError, "bad input"):
                bridge._request_with_retries(
                    session,
                    self.DOWNLOAD_URL,
                    timeout=(20, 180),
                    operation="Test request",
                )

        self.assertEqual(len(session.calls), 1)
        self.assertEqual(sleeps, [])

    def test_image_resolver_404_is_non_fatal(self):
        session = FakeSession({self.RESOLVER_URL: [FakeResponse(404)]})
        output = io.StringIO()
        sleeps = []

        with contextlib.redirect_stdout(output), \
             patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        self.assertIsNone(image_data)
        self.assertEqual(len(session.calls), 1)
        self.assertEqual(sleeps, [])
        self.assertIn("Image unavailable: file_test123 (HTTP 404)", output.getvalue())

    def test_invalid_image_resolver_json_is_non_fatal(self):
        session = FakeSession({
            self.RESOLVER_URL: [
                FakeResponse(json_error=ValueError("invalid JSON")),
            ],
        })
        output = io.StringIO()

        with contextlib.redirect_stdout(output):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        self.assertIsNone(image_data)
        self.assertEqual(len(session.calls), 1)
        self.assertIn("invalid resolver response", output.getvalue())

    def test_image_resolver_retries_503_then_downloads(self):
        session = FakeSession({
            self.RESOLVER_URL: [
                FakeResponse(503),
                FakeResponse(json_data={
                    "status": "success",
                    "download_url": self.DOWNLOAD_URL,
                }),
            ],
            self.DOWNLOAD_URL: [FakeResponse(content=b"PNG bytes")],
        })
        sleeps = []

        with patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        self.assertEqual(image_data, b"PNG bytes")
        self.assertEqual(len(session.calls), 3)
        self.assertEqual(
            [timeout for _, timeout in session.calls],
            [(20, 60), (20, 60), (20, 180)],
        )
        self.assertEqual(sleeps, [2])

    def test_image_download_retries_connection_error_then_succeeds(self):
        session = FakeSession({
            self.RESOLVER_URL: [FakeResponse(json_data={
                "status": "success",
                "download_url": self.DOWNLOAD_URL,
            })],
            self.DOWNLOAD_URL: [
                FakeConnectionError("connection reset"),
                FakeResponse(content=b"image payload"),
            ],
        })
        sleeps = []

        with patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        self.assertEqual(image_data, b"image payload")
        self.assertEqual(len(session.calls), 3)
        self.assertEqual(sleeps, [2])

    def test_image_download_404_is_non_fatal_without_retry(self):
        session = FakeSession({
            self.RESOLVER_URL: [FakeResponse(json_data={
                "status": "success",
                "download_url": self.DOWNLOAD_URL,
            })],
            self.DOWNLOAD_URL: [FakeResponse(404)],
        })
        output = io.StringIO()

        with contextlib.redirect_stdout(output):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        self.assertIsNone(image_data)
        self.assertEqual(len(session.calls), 2)
        self.assertIn("Image unavailable: file_test123 (HTTP 404)", output.getvalue())

    def test_image_download_failure_after_retries_is_non_fatal(self):
        session = FakeSession({
            self.RESOLVER_URL: [FakeResponse(json_data={
                "status": "success",
                "download_url": self.DOWNLOAD_URL,
            })],
            self.DOWNLOAD_URL: [FakeTimeout("read timed out") for _ in range(3)],
        })
        output = io.StringIO()
        sleeps = []

        with contextlib.redirect_stdout(output), \
             patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        self.assertIsNone(image_data)
        self.assertEqual(len(session.calls), 4)
        self.assertEqual(sleeps, [2, 4])
        self.assertIn("after 3 attempts", output.getvalue())

    def test_retry_after_header_is_respected_and_capped(self):
        session = FakeSession({
            self.DOWNLOAD_URL: [
                FakeResponse(429, headers={"Retry-After": "7"}),
                FakeResponse(content=b"eventually available"),
            ],
        })
        sleeps = []

        with patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            response = bridge._request_with_retries(
                session,
                self.DOWNLOAD_URL,
                timeout=(20, 180),
                operation="Test request",
            )

        self.assertEqual(response.content, b"eventually available")
        self.assertEqual(sleeps, [7.0])

        capped_session = FakeSession({
            self.DOWNLOAD_URL: [
                FakeResponse(429, headers={"Retry-After": "9999"}),
                FakeResponse(content=b"ok"),
            ],
        })
        capped_sleeps = []
        with patch.object(bridge.time, "sleep", side_effect=capped_sleeps.append):
            bridge._request_with_retries(
                capped_session,
                self.DOWNLOAD_URL,
                timeout=(20, 180),
                operation="Test request",
            )
        self.assertEqual(capped_sleeps, [60.0])
        self.assertEqual(
            bridge._retry_after_seconds(FakeResponse(headers={
                "Retry-After": "Wed, 21 Oct 2015 07:28:00 GMT",
            })),
            0.0,
        )

    def test_permanent_image_403_is_not_retried(self):
        session = FakeSession({self.RESOLVER_URL: [FakeResponse(403)]})
        output = io.StringIO()
        sleeps = []

        with contextlib.redirect_stdout(output), \
             patch.object(bridge.time, "sleep", side_effect=sleeps.append):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        self.assertIsNone(image_data)
        self.assertEqual(len(session.calls), 1)
        self.assertEqual(sleeps, [])
        self.assertIn("HTTP 403", output.getvalue())

    def test_unavailable_image_still_allows_docx_and_archive_creation(self):
        session = FakeSession({self.RESOLVER_URL: [FakeResponse(404)]})
        with contextlib.redirect_stdout(io.StringIO()):
            image_data = bridge.load_public_share_image(
                session, "test-share-id", self.UPLOAD
            )

        upload = dict(self.UPLOAD)
        upload["image_data"] = image_data
        upload["image_info"] = None
        upload["image_dimensions"] = None
        upload["display_size_emu"] = None
        messages = [("user", "Please inspect this diagram.", [upload], [], None)]
        conversation = {"title": "Example conversation"}

        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            archive_path = root / "conversation.zip"
            docx_path = root / "conversation.docx"

            bridge.create_public_share_archive(
                conversation, messages, archive_path
            )
            bridge.create_docx(
                conversation["title"], messages, docx_path
            )

            self.assertTrue(zipfile.is_zipfile(archive_path))
            self.assertTrue(zipfile.is_zipfile(docx_path))
            with zipfile.ZipFile(archive_path) as archive:
                self.assertEqual(archive.namelist(), ["conversation.json"])
                self.assertEqual(
                    json.loads(archive.read("conversation.json")),
                    conversation,
                )
            with zipfile.ZipFile(docx_path) as docx:
                document_xml = docx.read("word/document.xml").decode("utf-8")
                self.assertIn("Image unavailable: diagram.png", document_xml)


if __name__ == "__main__":
    unittest.main()
