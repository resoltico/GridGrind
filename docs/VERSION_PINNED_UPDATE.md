# Version-pinned update

Run this example with GridGrind on PATH in an empty working directory. It creates a
synthetic source, approves the exact input bytes, and saves an independently checked
result as a new workbook.

```sh
cat > seed.json <<'JSON'
{
  "protocolVersion": 2,
  "source": {"type": "NEW"},
  "persistence": {"type": "SAVE_AS", "path": "source.xlsx", "ifExists": "REJECT"},
  "steps": [
    {"stepId": "sheet", "target": {"type": "SHEET_BY_NAME", "name": "Budget"}, "action": {"type": "ENSURE_SHEET"}}
  ]
}
JSON
gridgrind template grant --for seed.json --response seed-grant.json
gridgrind run --request seed.json --grant seed-grant.json

cat > update.json <<'JSON'
{
  "protocolVersion": 2,
  "source": {"type": "EXISTING", "path": "source.xlsx"},
  "persistence": {
    "type": "SAVE_AS", "path": "result.xlsx", "ifExists": "REJECT",
    "security": {"encryption": {"type": "NONE"}, "signature": {"type": "NONE"}}
  },
  "steps": [
    {"stepId": "amount", "target": {"type": "CELL_BY_ADDRESS", "sheetName": "Budget", "address": "A1"},
     "action": {"type": "SET_CELL", "value": {"type": "NUMBER", "value": 125}}}
  ]
}
JSON
gridgrind template grant --for update.json --response draft-grant.json
```

As the host, review the synthetic source and the draft. The following approval step
uses the source you just created. In a real workflow, obtain the approved digest from
the source review.

```sh
python3 - <<'PY'
import hashlib, json
from pathlib import Path

draft = json.loads(Path("draft-grant.json").read_text())
draft["readableResources"][0]["expectedSnapshotSha256"] = hashlib.sha256(
    Path("source.xlsx").read_bytes()
).hexdigest()
draft["acceptancePolicy"] = {"type": "REQUIRE_ALL", "requirements": [
    {"type": "TERMINAL_ASSERTIONS", "assertions": [
        {"stepId": "stored-amount", "target": {"type": "CELL_BY_ADDRESS", "sheetName": "Budget", "address": "A1"},
         "assertion": {"type": "EXPECT_STORED_CELL_VALUE", "expectedValue": {"type": "NUMBER", "value": 125}}}
    ]}
]}
Path("update-grant.json").write_text(json.dumps(draft))
PY
gridgrind run --request update.json --grant update-grant.json --response update-result.json
python3 - <<'PY'
import hashlib, json
from pathlib import Path

result = json.loads(Path("update-result.json").read_text())
assert result["status"] == "SUCCEEDED"
publication = result["persistence"]["publication"]
assert publication["status"] == "PUBLISHED"
assert publication["sha256"] == hashlib.sha256(Path("result.xlsx").read_bytes()).hexdigest()
PY
```

## Checked replacement and stale approval

After reviewing `result.xlsx`, authorize its exact bytes as the replacement base.
The same input and terminal assertion continue to apply.

```sh
python3 - <<'PY'
import hashlib, json
from pathlib import Path

request = json.loads(Path("update.json").read_text())
grant = json.loads(Path("update-grant.json").read_text())
request["persistence"]["ifExists"] = "REPLACE_EXISTING"
grant["publicationAuthority"]["ifExists"] = "REPLACE_EXISTING"
grant["publicationAuthority"]["expectedDestinationSha256"] = hashlib.sha256(
    Path("result.xlsx").read_bytes()
).hexdigest()
Path("replace.json").write_text(json.dumps(request))
Path("replace-grant.json").write_text(json.dumps(grant))
PY
gridgrind run --request replace.json --grant replace-grant.json --response replace-result.json
```

Make the existing approval deliberately stale and verify the refusal against the
actual workbook bytes.

```sh
python3 - <<'PY'
import hashlib, json
from pathlib import Path

grant = json.loads(Path("replace-grant.json").read_text())
grant["publicationAuthority"]["expectedDestinationSha256"] = "0" * 64
Path("stale-grant.json").write_text(json.dumps(grant))
Path("before.sha256").write_text(hashlib.sha256(Path("result.xlsx").read_bytes()).hexdigest())
PY
if gridgrind run --request replace.json --grant stale-grant.json --response stale-result.json; then
    exit 1
fi
python3 - <<'PY'
import hashlib, json
from pathlib import Path

result = json.loads(Path("stale-result.json").read_text())
assert result["problem"]["code"] == "DESTINATION_PRECONDITION_FAILED"
assert hashlib.sha256(Path("result.xlsx").read_bytes()).hexdigest() == Path("before.sha256").read_text()
PY
```

The [Java authoring example](../examples/java-authoring-workflow.java) shows how a
programmatic host supplies the same input and publication authority.
