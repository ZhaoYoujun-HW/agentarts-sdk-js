---
"@huaweicloud/agentarts-sdk": patch
"@huaweicloud/agentarts-protocol-managed-chat": patch
---

Support per-turn Playground configuration through `RuntimeClient.invokeChatPlayground`, the `runtime invoke-chat-playground` command, and the optional `startPlayground` server callback.

Send a nonempty query with optional model settings, OBS-hosted skills, MCP gateways, browser tools and code interpreters. Model and tool credentials are referenced by outbound identity name.
