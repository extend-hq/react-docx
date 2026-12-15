import json
import sys

import quickjs

payload = json.load(sys.stdin)
ctx = quickjs.Context()
ctx.set_memory_limit(128_000_000)
ctx.set_time_limit(3)
for key in ("sources", "reads"):
    ctx.eval(
        "const " + key + " = JSON.parse(" + json.dumps(json.dumps(payload[key])) + ")"
    )
value = ctx.eval("JSON.stringify((" + payload["expression"] + "\n))")
if not value:
    raise ValueError("Return a value from the expression")
if payload["edit"] and len(value) > 2000000:
    raise ValueError("Reduce the size of the batch")
print(value if payload["edit"] else value[:40000])
