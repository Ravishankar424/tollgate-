# tollgate

**A lightweight capability broker and spend proxy built for autonomous AI agents instead of human UIs.**

Built by **Ravishankar Kushwaha (Team NIRVYTH)** · Zero third-party runtime dependencies (**Python 3.10+ stdlib + SQLite WAL**).

---

## Why `tollgate` exists

Most software assumes a human is sitting at a keyboard. When you connect an AI agent to real tools and payments, you usually end up with one of two broken setups:

1. **Fragile UI / Browser Scraping:** Agents break on login gates, CAPTCHAs, dynamic DOMs, and multi-step checkouts.
2. **Over-Privileged Static API Keys:** You hand an agent a root key with full account permissions and rely on a system prompt to stop it from overspending or hitting untrusted vendors.

**Prompts are not access control.** `tollgate` sits between an AI agent and upstream tools so the agent never holds raw credentials. Instead, an operator issues a short-lived, cryptographically signed **Lease** that enforces what tools the agent can discover, how much money it can spend, which arguments are allowed, and when a human must approve.

---

## Architecture & Request Lifecycle

```mermaid
flowchart TD
    O[Operator Console / API] -->|POST /api/leases| L[Mint Signed Lease tg1.claims.hmac]
    A[AI Agent] -->|GET /v1/manifest| M[Scoped JSON Tool Manifest & Budget]
    A -->|POST /v1/invoke + Idempotency-Key| G[Policy Gate: HMAC, TTL, Revocation, Schema, Rules]
    G -->|Policy Violation| B[403 / 400 Blocked + SHA-256 Receipt]
    G -->|Above Threshold or Flagged Tool| H[202 approval_required + hold_id]
    H -->|Operator Approves -> Agent Retries| R[SQLite BEGIN IMMEDIATE Reserve]
    G -->|Within Cap| R
    R -->|Run Upstream Tool| U[Settle Cost or Auto-Release on Error]
    U --> C[Append SHA-256 Hash-Chained Audit Receipt]
```

---

## Core Capabilities

1. **Signed Capability Leases (`tg1.<claims>.<hmac>`)** — Operators mint HMAC-SHA256 tokens with a tool allowlist, TTL, hard spend cap (`max_spend_cents`), approval threshold (`approval_above_cents`), and parameter rules (`allowed_vendors`, `allowed_email_domains`, `max_qty`, `read_only`).
2. **Agent-First Discovery (`GET /v1/manifest`)** — Agents fetch a machine-readable JSON manifest containing only the tools permitted under their lease, strict JSON input schemas, and remaining budget.
3. **Atomic Spend Reservation (`POST /v1/invoke`)** — Validates signature, revocation/expiry, JSON schema, and lease rules, then reserves estimated cost inside a SQLite `BEGIN IMMEDIATE` transaction before calling upstream tools. Upstream failures automatically release the hold.
4. **Deterministic Pause / Resume Holds** — Calls exceeding `approval_above_cents` (or flagged sensitive tools such as `order.refund`) return `202 approval_required` with a `hold_id`. Once an operator approves in the web console, the agent retries with the same `Idempotency-Key` and completes without double-charging.
5. **Tamper-Evident Audit Chain** — Every allowed call, policy block, approval decision, and lease revocation appends a receipt chained by SHA-256 (`prev_hash` + canonical JSON payload), verifiable offline via CLI.

---

## Quickstart

Requires **Python 3.10+** (no `pip install` needed for core runtime).

### 1. Run the automated test suite

```bash
python tests/run_tests.py
```

Covers token tampering, manifest isolation, policy rules, 4-thread concurrent double-spend prevention, `202` approval hold idempotent resume/reject, upstream failure rollback, SQLite log tamper detection, and end-to-end HTTP round-trips (`8/8` tests).

### 2. Run the offline CLI demo

```bash
python -m tollgate demo
```

Executes three scenarios in-process against an isolated ledger:
- `routine_restock` — discovers `/v1/manifest`, buys a `$14` USB-C hub from an approved vendor, sends a notification.
- `high_value_approval` — attempts a `$32` cloud credit pack, hits the `$25` approval threshold (`202 approval_required`), gets approved, and resumes idempotently.
- `blocked_vendor_attack` — simulates a prompt-injected order to `untrusted-market` and blocks it (`403`) before touching upstream state.

### 3. Launch the broker & operator web console

```bash
python -m tollgate serve --port 8420
```

Open `http://127.0.0.1:8420` to mint leases, trigger live agent scenarios, approve/reject pending holds, revoke leases mid-session, and inspect the SHA-256 audit chain.

### 4. Verify audit log integrity

```bash
python -m tollgate verify-log --db tollgate.db
```

### 5. Optional LLM planner mode

By default, `tollgate/agent.py` runs deterministically with zero external API keys. To run with any OpenAI-compatible planner:

```bash
export OPENAI_API_KEY="sk-..."
export TOLLGATE_USE_LLM=1
python -m tollgate demo
```

---

## HTTP API Reference

| Method & Path | Caller | Description |
| :--- | :--- | :--- |
| `GET /v1/manifest` | Agent (`Bearer tg1...`) | Returns permitted tools, JSON input schemas, and remaining lease budget. |
| `POST /v1/invoke` | Agent (`Bearer tg1...`) | Validates policy, reserves budget atomically, invokes tool, or returns `202` hold. |
| `POST /api/leases` | Operator | Mints a new signed capability lease with spend caps and argument rules. |
| `POST /api/leases/<id>/revoke` | Operator | Immediately revokes an active lease token. |
| `POST /api/approvals/<id>/approve` | Operator | Approves a pending `hold_id` so the agent can resume idempotently. |
| `POST /api/approvals/<id>/reject` | Operator | Rejects a pending `hold_id`. |
| `GET /api/state` | Operator | Returns leases, pending/resolved approvals, audit chain status, and sandbox state. |
| `GET /api/audit/verify` | Operator | Verifies the SHA-256 hash chain across all audit log entries. |

---

## Repository Layout

```text
tollgate/
├── tollgate/
│   ├── __init__.py
│   ├── __main__.py        # CLI entry point (serve, demo, verify-log)
│   ├── crypto.py          # HMAC-SHA256 lease signing & SHA-256 receipt chaining
│   ├── store.py           # SQLite WAL store (leases, atomic holds, idempotency, audit)
│   ├── policy.py          # Scoped manifest builder, JSON schema & rule enforcement
│   ├── sandbox_tools.py   # Stateful sandbox backend (catalog, order, refund, notify)
│   ├── broker.py          # Core TollgateBroker request lifecycle
│   ├── agent.py           # TollgateClient & procurement scenarios (+ optional LLM mode)
│   ├── server.py          # ThreadingHTTPServer REST API
│   └── static/index.html  # Operator web console
├── tests/
│   ├── run_tests.py       # Zero-dependency test runner
│   └── test_tollgate.py   # 8 unit, concurrency, tamper-detection & HTTP tests
├── presentation/
│   ├── build_deck.py              # Clean engineering pitch deck generator
│   ├── build_template_deck.py     # Hackathon template-formatted deck generator
│   ├── Tollgate_PitchDeck.*       # Engineering pitch deck (PPTX & PDF)
│   └── Tollgate_Template_PitchDeck.* # Template-formatted pitch deck (PPTX & PDF)
├── docs/
│   ├── HACKATHON_SUBMISSION_KIT.md # Reusable copy-paste descriptions for any hackathon
│   └── DEMO_VIDEO_SCRIPT.md        # 90-second live demo walkthrough script
├── .github/workflows/ci.yml        # Automated CI across Python 3.10–3.12
├── pyproject.toml
├── LICENSE
└── README.md
```

---

## License

MIT — see [LICENSE](LICENSE).
