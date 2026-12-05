# 大狗Office Privacy

Last updated: December 5, 2026

大狗Office opens, edits, and saves documents locally. Document editing does not
upload files to 大狗Office. AI features require a network connection and send
requests only when you use them.

## Desktop usage statistics

An in-app notice explains the two independent types of statistics before any
desktop statistics are transmitted. Only marked packaged builds report; source,
development, test and headless runs never transmit these packets.

### Basic version statistics

After the notice is acknowledged, the app reports once per version. The receipt
contains the app version, OS generation, architecture, CPU family, logical-core
bucket and memory bucket. A locally generated random installation secret is used
to derive a different pseudonym for each version. The secret is not transmitted,
and the pseudonym is not constructed from hardware identifiers. This measures
installations per version, not unique people. Failed delivery is retried on a
later launch with the same pseudonym so the server can deduplicate it. Basic
version statistics are independent of the optional experience-plan switch.

### Optional experience improvement plan

The checkbox is off by default. If you choose to join, the app additionally
reports once per launch using a separate version-scoped pseudonym. The report
includes the device buckets, the operating system's country/region preference
(which may differ from your physical location), and bounded counts of predefined
error categories from the preceding seven days. Time is recorded by the server
at hourly granularity; the app does not send precise location or a client time
zone. No raw error message, stack trace or log is sent.

You can stop future optional reports anytime in **Settings → General → Experience
improvement plan**. Disabling clears pending optional error counts and rotates
the optional identity if you join again. It does not change the per-version
basic statistics described above.

## Destination and retention

Reports go over HTTPS only to `bdoffice.deepthink-x.com/api/telemetry`. The
statistics endpoint does not use or store IP addresses, user agents, cookies or
account identities. Network infrastructure necessarily receives connection
metadata to deliver HTTPS. No third-party analytics service is used for desktop
statistics. Basic version records are retained for up to 365 days and optional
launch/error records for up to 90 days; the dashboard exposes aggregate counts
and distributions, not individual installations.

## Data not collected

No hardware serial number, MAC address, username, account/email, exact CPU model,
precise location, file name/path, document contents, prompt, API key, raw error
message, log or stack trace is included in these reports.
