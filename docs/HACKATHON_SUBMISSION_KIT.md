# Hackathon & Showcase Submission Kit (`tollgate`)

Use the reusable blocks below whenever submitting **tollgate** to any hackathon (Devfolio, DoraHacks, Devpost, Unstop, MLH, college hackathons) or accelerator/showcase form.

---

## 1. Project Name & Tagline

- **Project Name:** `tollgate`
- **One-Line Tagline (under 100 chars):** Capability broker and spend proxy that gives AI agents bounded authority and verifiable receipts.

---

## 2. Short Summary (~50 words)

> `tollgate` is a zero-dependency capability broker and spend proxy for autonomous AI agents. Instead of brittle UI scraping or handing agents static root API keys, operators mint short-lived HMAC-SHA256 Leases with hard spend caps, parameter allowlists, human-in-the-loop `202` pause/resume holds, and SHA-256 hash-chained audit logs.

---

## 3. Standard Project Description (~250 words)

> Most software assumes a human is holding the keyboard. When you wire an AI agent to real tools and payments, you usually end up with one of two bad setups: scraping human web UIs (which breaks on logins, CAPTCHAs, and multi-step checkouts) or handing the agent a static root API key and hoping a system prompt keeps it from overspending.
>
> **Prompts are not access control.** `tollgate` sits between autonomous AI agents and upstream tools so agents never hold raw credentials. Instead, an operator mints a short-lived HMAC-SHA256 **Lease** (`tg1.<claims>.<hmac>`) binding permitted tools, TTL, a hard dollar spend cap (`max_spend_cents`), an approval threshold (`approval_above_cents`), and argument rules (`allowed_vendors`, `allowed_email_domains`, `max_qty`, `read_only`).
>
> **How it works:**
> 1. **Agent-first discovery (`GET /v1/manifest`):** The agent fetches a machine-readable JSON manifest containing only permitted tools, strict input schemas, and remaining budget.
> 2. **Atomic spend reservation (`POST /v1/invoke`):** `tollgate` verifies the token signature, expiry, revocation status, JSON schema, and lease rules, then reserves estimated cost inside a SQLite `BEGIN IMMEDIATE` transaction before upstream execution. Failed calls release the hold automatically.
> 3. **Deterministic pause/resume holds:** Calls crossing the approval threshold (or sensitive tools like refunds) return `202 approval_required` with a `hold_id`. Once approved in the operator console, the agent retries with the same `Idempotency-Key` without double-charging.
> 4. **Tamper-evident receipts:** Every allow, block, approval, and revocation is linked into a SHA-256 hash chain verifiable via CLI (`python -m tollgate verify-log`).
>
> Built in zero-dependency Python 3.10+ + SQLite WAL with an interactive operator web console, stateful sandbox backend, and 8 automated tests covering concurrent double-spend races and log tampering.

---

## 4. Key Selling Points (For Judging Criteria)

- **Problem / Need:** Solves prompt-injection overspend, credential over-privilege, and fragile UI automation for agentic workflows.
- **Technical Depth:** Atomic SQLite `BEGIN IMMEDIATE` budget locking tested against 4 concurrent racing threads; idempotent `202` pause/resume state machine; SHA-256 hash-chained audit log with CLI verification.
- **Zero-Setup Demo:** Judges can clone and run `python tests/run_tests.py` (`8/8` passing in `<0.1s`), `python -m tollgate demo`, or `python -m tollgate serve --port 8420` with zero API keys or external packages.

---

## 5. Checklist Before Any Submission

1. Update College / City / State / Branch / Year / Mobile fields in `presentation/Tollgate_Template_PitchDeck.pptx` (or export PDF after editing).
2. Upload your demo video (see `docs/DEMO_VIDEO_SCRIPT.md`) to YouTube (Unlisted), Loom, or Google Drive (`Anyone with the link -> Viewer`).
3. Paste the public GitHub repository URL (`https://github.com/<your-username>/tollgate`) and pitch deck link into the hackathon form.
