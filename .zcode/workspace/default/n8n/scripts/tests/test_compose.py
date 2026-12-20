"""Static checks of the stack definition: the compose model resolved by Docker Compose, the secrets of .env and what git tracks."""
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from support import ENV_FILE, ROOT, SECRET_KEYS, read_env, resolved_compose, run  # noqa: E402

PLACEHOLDER = "change-me"
MOVING_TAGS = ("latest", "stable", "beta", "next", "nightly")


class ComposeModelTests(unittest.TestCase):
    """The compose model as Docker Compose resolves it with .env."""

    @classmethod
    def setUpClass(cls):
        if not ENV_FILE.exists():
            raise AssertionError(f"{ENV_FILE} is missing: run scripts/init-env.sh")
        cls.model = resolved_compose()
        cls.services = cls.model["services"]
        cls.n8n_env = cls.services["n8n"]["environment"]

    def test_n8n_keeps_its_data_in_postgres(self):
        self.assertEqual(self.n8n_env["DB_TYPE"], "postgresdb")
        self.assertEqual(self.n8n_env["DB_POSTGRESDB_HOST"], "postgres")
        self.assertEqual(self.n8n_env["DB_POSTGRESDB_USER"], self.services["postgres"]["environment"]["POSTGRES_USER"])
        self.assertEqual(self.n8n_env["DB_POSTGRESDB_PASSWORD"], self.services["postgres"]["environment"]["POSTGRES_PASSWORD"])

    def test_postgres_is_reachable_inside_the_compose_network_only(self):
        self.assertNotIn("ports", self.services["postgres"])

    def test_n8n_is_reachable_from_this_machine_only(self):
        ports = self.services["n8n"]["ports"]
        self.assertEqual(len(ports), 1)
        self.assertEqual((ports[0]["host_ip"], ports[0]["target"]), ("127.0.0.1", 5678))
        for name in ("postgres", "runners"):
            self.assertNotIn("ports", self.services[name], name)

    def test_code_nodes_run_in_the_sidecar(self):
        self.assertEqual(self.n8n_env["N8N_RUNNERS_MODE"], "external")
        self.assertEqual(self.n8n_env["N8N_RUNNERS_BROKER_LISTEN_ADDRESS"], "0.0.0.0")
        runners = self.services["runners"]["environment"]
        self.assertEqual(runners["N8N_RUNNERS_TASK_BROKER_URI"], "http://n8n:5679")
        self.assertEqual(runners["N8N_RUNNERS_AUTH_TOKEN"], self.n8n_env["N8N_RUNNERS_AUTH_TOKEN"])

    def test_both_n8n_images_carry_one_pinned_version(self):
        tags = {self.services[name]["image"].rsplit(":", 1)[1] for name in ("n8n", "runners")}
        self.assertEqual(len(tags), 1)
        self.assertNotIn(tags.pop(), MOVING_TAGS)
        self.assertNotIn(self.services["postgres"]["image"].rsplit(":", 1)[1], MOVING_TAGS)

    def test_the_data_survives_a_recreation_of_the_containers(self):
        expected = {"n8n": "/home/node/.n8n", "postgres": "/var/lib/postgresql/data"}
        for name, target in expected.items():
            mounts = [mount for mount in self.services[name]["volumes"] if mount["target"] == target]
            self.assertEqual(len(mounts), 1, f"{name} has to mount {target}")
            self.assertIn(mounts[0]["source"], self.model["volumes"], f"the mount of {name} is not a named volume")

    def test_every_container_shows_the_time_of_the_instance(self):
        zone = self.n8n_env["GENERIC_TIMEZONE"]
        for name in ("n8n", "postgres", "runners"):
            self.assertEqual(self.services[name]["environment"]["TZ"], zone, name)

    def test_every_service_has_a_health_check(self):
        for name, service in self.services.items():
            self.assertIn("healthcheck", service, name)

    def test_the_services_start_in_order(self):
        self.assertEqual(self.services["n8n"]["depends_on"]["postgres"]["condition"], "service_healthy")
        self.assertEqual(self.services["runners"]["depends_on"]["n8n"]["condition"], "service_healthy")

    def test_the_services_come_back_after_a_restart_of_docker(self):
        for name, service in self.services.items():
            self.assertEqual(service["restart"], "unless-stopped", name)

    def test_no_container_is_privileged(self):
        for name, service in self.services.items():
            self.assertNotEqual(service.get("privileged", False), True, name)
            self.assertNotIn("docker.sock", str(service.get("volumes", [])), name)


class SecretsTests(unittest.TestCase):
    """The secrets of .env: generated, private and unknown to git."""

    @classmethod
    def setUpClass(cls):
        if not ENV_FILE.exists():
            raise AssertionError(f"{ENV_FILE} is missing: run scripts/init-env.sh")
        cls.env = read_env()

    def test_every_secret_is_generated(self):
        for key in SECRET_KEYS:
            value = self.env.get(key, "")
            self.assertNotIn(PLACEHOLDER, value, key)
            self.assertGreaterEqual(len(value), 32, key)
        values = [self.env[key] for key in SECRET_KEYS]
        self.assertEqual(len(set(values)), len(values))

    def test_git_ignores_the_secrets_and_the_backups(self):
        inside = run("git", "rev-parse", "--is-inside-work-tree")
        if inside.returncode != 0:
            self.skipTest("the project is not inside a git repository")
        for path in (".env", "backups/n8n-20261220-120000.dump"):
            done = run("git", "check-ignore", "-q", path)
            self.assertEqual(done.returncode, 0, f"git does not ignore {path}")

    def test_the_project_files_hold_no_secret(self):
        secrets = [self.env[key].encode() for key in SECRET_KEYS]
        for path in sorted(ROOT.rglob("*")):
            if not path.is_file() or path == ENV_FILE or "backups" in path.parts or "__pycache__" in path.parts:
                continue
            content = path.read_bytes()
            for secret in secrets:
                self.assertNotIn(secret, content, f"the secret value of a variable of .env is inside {path.relative_to(ROOT)}")
