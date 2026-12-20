"""End-to-end test through the public API of n8n: a published workflow answers a webhook from two Code nodes."""
import sys
import time
import unittest
import uuid
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from support import API_HEADERS, API_KEY, api, compose_output, http  # noqa: E402

SCOPES = "workflow:create, workflow:read, workflow:delete, workflow:activate, workflow:deactivate"


@unittest.skipUnless(API_KEY, f"set N8N_API_KEY to run: an API key with the scopes {SCOPES}")
class CodeNodesTests(unittest.TestCase):
    """A webhook runs a Code node in JavaScript and then one in Python; both run in the sidecar."""

    def setUp(self):
        self.path = "smoke-test-" + uuid.uuid4().hex[:12]

    def test_both_languages_answer_with_the_clock_of_the_instance(self):
        workflow = api("POST", "/api/v1/workflows", self.workflow())
        self.addCleanup(self.remove, workflow["id"])
        api("POST", f"/api/v1/workflows/{workflow['id']}/activate", {})
        # Respond to Webhook answers with the JSON payloads of the incoming items
        answer = self.call_webhook_when_registered()[0]
        javascript = answer["javascript"]
        self.assertEqual((answer["lang"], answer["answer"]), ("python", 42))
        self.assertEqual((javascript["lang"], javascript["answer"]), ("javascript", 42))
        self.assertEqual(javascript["utc_offset_minutes"], self.utc_offset_minutes())

    def workflow(self):
        """Webhook -> Code (JavaScript) -> Code (Python) -> Respond to Webhook."""
        javascript = ("return [{ json: { lang: 'javascript', answer: 6 * 7, "
                      "utc_offset_minutes: new Date().getTimezoneOffset() } }];")
        # In the native Python runner _items is the list of the incoming items as dictionaries
        python = ("item = _items[0]['json']\n"
                  "return [{'json': {'lang': 'python', 'answer': 6 * 7, 'javascript': item}}]")
        nodes = [
            {"parameters": {"httpMethod": "POST", "path": self.path, "responseMode": "responseNode", "options": {}},
             "id": "webhook", "name": "Webhook", "type": "n8n-nodes-base.webhook", "typeVersion": 2,
             "position": [0, 0], "webhookId": str(uuid.uuid4())},
            {"parameters": {"jsCode": javascript}, "id": "code-javascript", "name": "Code JavaScript",
             "type": "n8n-nodes-base.code", "typeVersion": 2, "position": [220, 0]},
            {"parameters": {"language": "pythonNative", "pythonCode": python}, "id": "code-python", "name": "Code Python",
             "type": "n8n-nodes-base.code", "typeVersion": 2, "position": [440, 0]},
            {"parameters": {"respondWith": "allIncomingItems", "options": {}}, "id": "respond", "name": "Respond to Webhook",
             "type": "n8n-nodes-base.respondToWebhook", "typeVersion": 1.4, "position": [660, 0]},
        ]
        names = [node["name"] for node in nodes]
        connections = {before: {"main": [[{"node": after, "type": "main", "index": 0}]]} for before, after in zip(names, names[1:])}
        return {"name": "smoke test of the Code nodes", "nodes": nodes, "connections": connections, "settings": {"executionOrder": "v1"}}

    def call_webhook_when_registered(self):
        """The activation of a workflow is asynchronous: the webhook registers a moment later."""
        for _ in range(30):
            status, body = http("POST", f"/webhook/{self.path}", {"ping": 1})
            if status != 404:
                self.assertEqual(status, 200, body)
                return body
            time.sleep(1)
        self.fail("the webhook did not register within 30 seconds")

    @staticmethod
    def utc_offset_minutes():
        """What `new Date().getTimezoneOffset()` has to answer in the container of n8n: minutes behind UTC."""
        hours, minutes = int(compose_output("exec", "-T", "n8n", "date", "+%z").strip()[:3]), 0
        return -(hours * 60 + minutes)

    @staticmethod
    def remove(workflow_id):
        """Publishing and unpublishing are asynchronous: n8n deletes the workflow once it is unpublished."""
        http("POST", f"/api/v1/workflows/{workflow_id}/deactivate", {}, API_HEADERS)
        for _ in range(30):
            status, body = http("DELETE", f"/api/v1/workflows/{workflow_id}", headers=API_HEADERS)
            if status == 200:
                return
            time.sleep(0.5)
        raise AssertionError(f"the workflow {workflow_id} was not deleted: {status} {str(body)[:200]}")
