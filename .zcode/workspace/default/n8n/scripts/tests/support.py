"""Shared helpers of the tests: the resolved compose model, the secrets of .env and calls into the running stack."""
import json
import os
import subprocess
import urllib.error
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
ENV_FILE = ROOT / ".env"
SECRET_KEYS = ("POSTGRES_PASSWORD", "N8N_ENCRYPTION_KEY", "N8N_RUNNERS_AUTH_TOKEN")
SERVICES = ("postgres", "n8n", "runners")
API_KEY = os.environ.get("N8N_API_KEY")


def run(*args, stdin=None):
    """A command run in the root of the project; returns the completed process."""
    return subprocess.run(args, cwd=ROOT, input=stdin, capture_output=True, text=True, encoding="utf-8", errors="replace")


def compose(*args, stdin=None):
    """`docker compose` in the root of the project; returns the completed process."""
    return run("docker", "compose", *args, stdin=stdin)


def compose_output(*args, stdin=None):
    """The standard output of `docker compose`; the command has to succeed."""
    done = compose(*args, stdin=stdin)
    assert done.returncode == 0, f"docker compose {' '.join(args)} failed:\n{done.stderr}"
    return done.stdout


def resolved_compose():
    """The compose model as Docker Compose resolves it with .env."""
    return json.loads(compose_output("config", "--format", "json"))


def read_env():
    """The variables of .env as a dictionary."""
    variables = {}
    for line in ENV_FILE.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, value = line.split("=", 1)
            variables[key] = value
    return variables


def container_env(service):
    """The environment of the running container of a service as a dictionary."""
    text = compose_output("exec", "-T", service, "env")
    return dict(line.split("=", 1) for line in text.splitlines() if "=" in line)


def service_states():
    """`docker compose ps` as a dictionary by service name."""
    text = compose_output("ps", "--format", "json").strip()
    try:
        listed = json.loads(text)
    except ValueError:  # older versions print one object per line
        listed = [json.loads(line) for line in text.splitlines() if line.strip()]
    return {item["Service"]: item for item in listed}


def base_url():
    """The URL of n8n on this machine: N8N_URL, or the port that compose publishes."""
    if os.environ.get("N8N_URL"):
        return os.environ["N8N_URL"].rstrip("/")
    published = resolved_compose()["services"]["n8n"]["ports"][0]
    return f"http://127.0.0.1:{published['published']}"


def http(method, path, body=None, headers=None, timeout=60):
    """One call of n8n over HTTP; returns the status and the parsed JSON body (or the raw text)."""
    request = urllib.request.Request(base_url() + path, data=None if body is None else json.dumps(body).encode(),
                                     method=method, headers={"Content-Type": "application/json", **(headers or {})})
    try:
        with urllib.request.urlopen(request, timeout=timeout) as response:
            status, payload = response.status, response.read()
    except urllib.error.HTTPError as error:
        with error:
            status, payload = error.code, error.read()
    text = payload.decode("utf-8", errors="replace")
    try:
        return status, json.loads(text)
    except ValueError:
        return status, text


API_HEADERS = {"X-N8N-API-KEY": API_KEY or ""}


def api(method, path, body=None):
    """One call of the public API of n8n with the key of N8N_API_KEY; the call has to succeed."""
    status, payload = http(method, path, body, API_HEADERS)
    assert status in range(200, 300), f"{method} {path} returned {status}: {str(payload)[:300]}"
    return payload
