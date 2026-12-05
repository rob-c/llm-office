---
title: "Sensitivity labels never call an external service"
kind: "rule"
summary: "Read sensitivity labels only from Office.context.sensitivityLabels and apply policy locally — never contact Microsoft Graph, MIP, or any identity/policy endpoint."
tags: [labels, policy, contract, privacy, rule]
created: "2026-12-05T22:00:00.000Z"
updated: "2026-12-05T22:00:00.000Z"
---
The pane's network contract allows **one origin after load**: the model server configured in Settings. Reading sensitivity labels must stay 100% inside that boundary.

## What is allowed

- Reading `Office.context.sensitivityLabels.getAsync(...)` inside `src/core/labels.js`.
- Ranking the returned label name locally against `DEFAULT_ORDER` (treating unrecognised labels conservatively as `confidential`).
- Restricting local write modes (holding automatic edits in Review mode and requiring the typed `DELETE` gate) based on `settings.labelPolicy`.

## What is forbidden

- Calling Microsoft Graph, Microsoft Purview / MIP policy endpoints, or requesting an OAuth/Entra token to resolve label GUIDs, protection templates, or tenant policy.
- Reporting the open document's label to any telemetry or compliance server.
- Silently disabling writes on Office builds where `sensitivityLabels` is absent — absence is a first-class `"unavailable"` state controlled by the user's `unknownIsRestricted` switch (default off).
