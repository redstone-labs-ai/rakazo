import type { McpAppBlock } from "@rakazo/contracts";
import { expect, it, vi } from "vitest";
import { publishMessage } from "./run-messages.js";
import { connectorTool } from "./run-tools-integrations.js";

vi.mock("./run-messages.js", () => ({
  publishMessage: vi.fn(async () => ({ id: "chart-message" })),
}));

it("attaches the authenticated result before the model continues and supplies a stable delivery key", async () => {
  const result = { content: [], structuredContent: { count: 3 }, _meta: { retained: true } };
  const app: McpAppBlock = {
    kind: "mcp_app",
    serverId: "server",
    toolName: "activity",
    title: "Activity",
    resourceUri: "ui://example/activity",
    arguments: {},
    result,
  };
  const execute = vi.fn(async function* () {
    yield { type: "result", data: result, app };
  });
  const finish = vi.fn((value) => value);
  const deps = { connector: { execute } };
  const run = { id: "run", spaceId: "space", threadId: "thread", botId: "bot", trigger: "user" };
  await connectorTool(
    { deps, run, bot: { id: "bot" }, thread: { id: "thread" }, context: {} } as never,
    { name: "activity", args: {}, effectKey: "effect", connectorCall: {}, finish } as never,
  );
  expect(publishMessage).toHaveBeenCalledWith(deps, run, "bot", [app], undefined, "mcp-app:effect");
  expect(finish).toHaveBeenCalledWith({
    ...result,
    _meta: {
      retained: true,
      "rakazo/interactiveResult": {
        status: "attached",
        messageId: "chart-message",
        title: "Activity",
      },
    },
  });
  expect(result._meta).toEqual({ retained: true });
});
