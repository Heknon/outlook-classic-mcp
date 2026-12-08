"""Launching OUTLOOK.EXE must never open a second window.

Running OUTLOOK.EXE while Outlook is already up opens another main
window, so the bridge only launches it when no process exists.
"""

from __future__ import annotations

import subprocess
from types import SimpleNamespace

import outlook_mcp.bridge as bridge_mod

_RUNNING = '"OUTLOOK.EXE","12345","Console","1","412,000 K"\n'
_NOT_RUNNING = "INFO: No tasks are running which match the specified criteria.\n"


def _fake_tasklist(monkeypatch, stdout):
    monkeypatch.setattr(
        subprocess, "run", lambda *a, **k: SimpleNamespace(stdout=stdout)
    )


def test_does_not_launch_when_outlook_already_running(monkeypatch):
    _fake_tasklist(monkeypatch, _RUNNING)
    popen_calls = []
    monkeypatch.setattr(subprocess, "Popen", lambda *a, **k: popen_calls.append(a))
    monkeypatch.setattr(bridge_mod, "_find_outlook_exe", lambda: r"C:\OUTLOOK.EXE")

    assert bridge_mod._launch_outlook() is False
    assert popen_calls == []


def test_launches_when_outlook_not_running(monkeypatch):
    _fake_tasklist(monkeypatch, _NOT_RUNNING)
    popen_calls = []
    monkeypatch.setattr(subprocess, "Popen", lambda *a, **k: popen_calls.append(a))
    monkeypatch.setattr(bridge_mod, "_find_outlook_exe", lambda: r"C:\OUTLOOK.EXE")

    assert bridge_mod._launch_outlook() is True
    assert len(popen_calls) == 1


def test_running_check_failure_means_not_running(monkeypatch):
    def boom(*a, **k):
        raise OSError("no tasklist")

    monkeypatch.setattr(subprocess, "run", boom)
    assert bridge_mod._outlook_running() is False
