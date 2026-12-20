"""Smoke tests of the running stack: the services, the endpoints, the database, the clocks and the sidecar."""
import json
import sys
import time
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from support import SERVICES, base_url, compose_output, container_env, http, service_states  # noqa: E402


class ServicesTests(unittest.TestCase):
    """The containers of the stack."""

    def test_every_service_runs_and_passes_its_health_check(self):
        self.assertEqual(self.unhealthy_services(wait_seconds=120), {})

    @staticmethod
    def unhealthy_services(wait_seconds):
        """The services that are neither running nor healthy; waits for the late ones to come up."""
        deadline = time.monotonic() + wait_seconds
        while True:
            states = service_states()
            bad = {service: (states.get(service, {}).get("State"), states.get(service, {}).get("Health"))
                   for service in SERVICES
                   if states.get(service, {}).get("State") != "running" or states[service].get("Health") != "healthy"}
            if not bad or time.monotonic() > deadline:
                return bad
            time.sleep(2)


class EndpointsTests(unittest.TestCase):
    """What n8n answers before any login."""

    def test_healthz_reports_ok(self):
        self.assertEqual(http("GET", "/healthz"), (200, {"status": "ok"}))

    def test_the_settings_of_the_instance_are_served(self):
        status, body = http("GET", "/rest/settings")
        self.assertEqual(status, 200)
        self.assertIn("userManagement", body["data"])

    def test_the_owner_account_is_created(self):
        settings = http("GET", "/rest/settings")[1]["data"]["userManagement"]
        if settings["showSetupOnFirstLoad"]:
            self.skipTest(f"the owner account is not created yet: open {base_url()} in a browser")


class VersionAndDatabaseTests(unittest.TestCase):
    """The version that runs and the place where n8n keeps its data."""

    @classmethod
    def setUpClass(cls):
        from support import resolved_compose
        cls.model = resolved_compose()

    def test_the_running_version_is_the_pinned_one(self):
        pinned = self.model["services"]["n8n"]["image"].rsplit(":", 1)[1]
        self.assertEqual(compose_output("exec", "-T", "n8n", "n8n", "--version").strip(), pinned)

    def test_the_running_containers_match_the_definition(self):
        states = service_states()
        for service in SERVICES:
            self.assertEqual(states[service]["Image"], self.model["services"][service]["image"], service)

    def test_n8n_stores_its_tables_in_postgres(self):
        self.assertEqual(container_env("n8n")["DB_TYPE"], "postgresdb")
        tables, migrations = self.psql("select count(*) from information_schema.tables where table_schema = 'public'",
                                       "select count(*) from migrations").split()
        self.assertGreater(int(tables), 100)
        self.assertGreater(int(migrations), 0)

    @staticmethod
    def psql(*statements):
        """The answers of psql in the container of postgres, one line per statement."""
        return compose_output("exec", "-T", "postgres", "psql", "-U", "n8n", "-d", "n8n", "-At",
                              *(part for statement in statements for part in ("-c", statement))).strip()


class ClockTests(unittest.TestCase):
    """The time zone of every container: a Code node has to agree with Schedule Trigger."""

    def test_every_container_is_on_the_clock_of_the_instance(self):
        offsets = {service: compose_output("exec", "-T", service, "date", "+%z").strip() for service in SERVICES}
        self.assertEqual(len(set(offsets.values())), 1, offsets)


class SidecarTests(unittest.TestCase):
    """The runners sidecar that executes the Code nodes."""

    def test_the_sidecar_is_healthy_and_registered_at_the_broker(self):
        health = compose_output("exec", "-T", "n8n", "wget", "-qO-", "http://runners:5680/healthz")
        self.assertEqual(json.loads(health), {"status": "ok"})
        log = compose_output("logs", "--no-log-prefix", "n8n")
        for runner in ("launcher-javascript", "launcher-python"):
            self.assertIn(f'Registered runner "{runner}"', log)

    def test_the_sidecar_shares_the_secret_of_n8n(self):
        self.assertEqual(container_env("runners")["N8N_RUNNERS_AUTH_TOKEN"], container_env("n8n")["N8N_RUNNERS_AUTH_TOKEN"])
