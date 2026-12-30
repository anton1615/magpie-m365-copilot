#!/usr/bin/env python3
"""Stdlib unit tests for probe/batch_login.py."""

from __future__ import annotations

import argparse
import contextlib
import io
import json
import sys
import tempfile
import threading
import time
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest import mock

sys.path.insert(0, str(Path(__file__).resolve().parent))
import batch_login  # noqa: E402


class LeaseAccountTests(unittest.TestCase):
    def _run_lease(self, lease: dict):
        calls = []

        def fake_run(cmd, **kwargs):
            calls.append(cmd)
            joined = " ".join(str(part) for part in cmd)
            if "poolctl release" in joined:
                return SimpleNamespace(returncode=0, stdout="", stderr="")
            return SimpleNamespace(
                returncode=0, stdout=json.dumps(lease) + "\n", stderr=""
            )

        with mock.patch.object(batch_login.subprocess, "run", side_effect=fake_run):
            with self.assertRaises(RuntimeError) as ctx:
                batch_login.lease_account()
        return str(ctx.exception), calls

    def test_missing_pw_field_releases_lease(self):
        email = "user@example.com"
        lease = {"email": email, "sidecar_email": "side@example.com"}
        err, calls = self._run_lease(lease)
        self.assertEqual(err, "lease_missing_fields")
        self.assertEqual(len(calls), 2)
        release_cmd = " ".join(str(part) for part in calls[1])
        self.assertIn("poolctl release", release_cmd)
        self.assertIn(email, release_cmd)

    def test_missing_sidecar_releases_lease(self):
        email = "user@example.com"
        lease = {
            "email": email,
            batch_login.LEASE_PASSWORD_KEY: "pw",
        }
        err, calls = self._run_lease(lease)
        self.assertEqual(err, "lease_missing_fields")
        self.assertEqual(len(calls), 2)
        release_cmd = " ".join(str(part) for part in calls[1])
        self.assertIn("poolctl release", release_cmd)
        self.assertIn(email, release_cmd)


class RunBatchTests(unittest.TestCase):
    def test_no_overshoot_with_more_workers_than_count(self):
        lock = threading.Lock()
        lease_counter = {"n": 0}
        leases = []

        def fake_lease():
            with lock:
                lease_counter["n"] += 1
                n = lease_counter["n"]
            email = f"user{n}@example.com"
            leases.append(email)
            return {
                "email": email,
                batch_login.LEASE_PASSWORD_KEY: "pw",
                "sidecar_email": f"side{n}@example.com",
            }

        def fake_login(lease_path, account_dir, proxy):
            time.sleep(0.05)
            return {"bundle": {"refresh_token": "rt"}, "tokens": {}, "cookies": {}}

        def fake_mark(email):
            return None

        def fake_release(email):
            return None

        def fake_broker(proxy, refresh_token):
            return {
                "access_token": "access",
                "refresh_token": "rotated",
                "expires_in": 3600,
            }

        def fake_build(session, broker, email, bundle):
            return {"metadata": {"email": email}}

        args = argparse.Namespace(
            count=2,
            workers=4,
            max_attempts=20,
            proxy="socks5h://127.0.0.1:1",
        )

        with tempfile.TemporaryDirectory() as tmp:
            out_dir = Path(tmp)
            with (
                mock.patch.object(batch_login, "lease_account", fake_lease),
                mock.patch.object(batch_login, "run_login", fake_login),
                mock.patch.object(batch_login, "mark_used", fake_mark),
                mock.patch.object(batch_login, "release_lease", fake_release),
                mock.patch.object(batch_login, "broker_exchange", fake_broker),
                mock.patch.object(batch_login, "build_record", fake_build),
            ):
                out = io.StringIO()
                with contextlib.redirect_stdout(out):
                    rc = batch_login.run_batch(args, out_dir)

            records_path = out_dir / "records.jsonl"
            records = [
                line
                for line in records_path.read_text(encoding="utf-8").splitlines()
                if line.strip()
            ]
            summary = json.loads(out.getvalue().strip().splitlines()[-1])

        self.assertEqual(rc, 0)
        self.assertEqual(len(records), 2)
        self.assertEqual(summary["successes"], 2)
        self.assertEqual(len(leases), 2)


class FilterCookiesTests(unittest.TestCase):
    def test_keeps_live_and_online_drops_copilot(self):
        cookies = {
            "live": {"value": "v1", "domain": ".live.com", "path": "/"},
            "msa": {
                "value": "v2",
                "domain": ".login.microsoftonline.com",
                "path": "/",
            },
            "copilot": {"value": "v3", "domain": "copilot.com", "path": "/"},
        }
        out = batch_login.filter_cookies(cookies)
        self.assertIn("live", out)
        self.assertIn("msa", out)
        self.assertNotIn("copilot", out)
        self.assertEqual(out["live"]["value"], "v1")
        self.assertEqual(out["live"]["domain"], ".live.com")
        self.assertEqual(out["msa"]["value"], "v2")


if __name__ == "__main__":
    unittest.main()
