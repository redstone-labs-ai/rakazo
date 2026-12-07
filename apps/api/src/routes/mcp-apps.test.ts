import { createRouterClient, implement } from "@orpc/server";
import { McpAppError } from "@rakazo/adapters";
import type { Actor, McpAppBlock } from "@rakazo/contracts";
import { appContract } from "@rakazo/contracts";
import type * as Database from "@rakazo/db";
import { recordAuditEvent } from "@rakazo/db";
import { describe, expect, it, vi } from "vitest";
import { mcpAppRoutes } from "./mcp-apps.js";

vi.mock("@rakazo/db", async (original) => ({
  ...(await original<typeof Database>()),
  recordAuditEvent: vi.fn(async () => undefined),
}));

const actor: Actor = {
  spaceId: "space",
  userId: "user",
  email: "user@example.test",
  isDeploymentOwner: false,
};
const block: McpAppBlock = {
  kind: "mcp_app",
  serverId: "server",
  toolName: "activity",
  title: "Activity",
  resourceUri: "ui://example/activity",
  arguments: {},
  result: { content: [] },
};

function fixture(currentActor = actor) {
  const message = {
    id: "message",
    role: "bot",
    botId: "bot",
    runId: "run",
    threadId: "thread",
    blocks: [block],
  };
  const findFirst = vi.fn(async ({ where }) =>
    where.id === message.id &&
    where.role === message.role &&
    where.thread.spaceId === actor.spaceId &&
    where.thread.userId === actor.userId
      ? message
      : null,
  );
  const getBot = vi.fn(async () => ({ id: "bot" }));
  const openApp = vi.fn(async () => ({ html: "<h1>Activity</h1>" }));
  const callApp = vi.fn(async () => ({ content: [], structuredContent: { count: 8 } }));
  const append = vi.mocked(recordAuditEvent);
  append.mockClear();
  const apps = mcpAppRoutes({
    deps: { prisma: { message: { findFirst } }, mcp: { openApp, callApp } },
    repos: { getBot },
    authed: implement(appContract).$context<{ actor: Actor; signal?: AbortSignal }>(),
  } as never);
  const client = createRouterClient({ mcp: { apps } }, { context: { actor: currentActor } });
  return { client, message, getBot, openApp, callApp, append };
}

describe("MCP app access", () => {
  it("reads only the saved app binding and audits a filter query without its private result", async () => {
    const f = fixture();
    expect(await f.client.mcp.apps.open({ messageId: "message", blockIndex: 0 })).toEqual({
      html: "<h1>Activity</h1>",
    });
    expect(f.getBot).toHaveBeenCalledWith(actor, "bot");
    await f.client.mcp.apps.call({
      messageId: "message",
      blockIndex: 0,
      arguments: { range: "month" },
    });
    expect(f.callApp).toHaveBeenCalledWith(
      block,
      { range: "month" },
      expect.objectContaining({ userId: "user", spaceId: "space", botId: "bot", runId: "run" }),
    );
    expect(f.append).toHaveBeenCalledWith(
      expect.objectContaining({
        action: "mcp.app.call",
        actor: { type: "user", id: actor.userId },
        outcome: "success",
        metadata: expect.objectContaining({ tool: "activity" }),
      }),
    );
    expect(JSON.stringify(f.append.mock.calls)).not.toContain("structuredContent");
  });
  it("reports a specific safe failure and audits unsuccessful filter requests", async () => {
    const f = fixture();
    f.callApp.mockRejectedValueOnce(
      new McpAppError("The MCP app is no longer bound to this read tool"),
    );
    await expect(
      f.client.mcp.apps.call({ messageId: "message", blockIndex: 0, arguments: {} }),
    ).rejects.toMatchObject({
      code: "BAD_GATEWAY",
      message: "The MCP app is no longer bound to this read tool",
    });
    expect(f.append).toHaveBeenCalledWith(expect.objectContaining({ outcome: "failure" }));
  });
  it.each([
    { ...actor, userId: "other" },
    { ...actor, spaceId: "other" },
  ])("denies another owner or space", async (other) => {
    const f = fixture(other);
    await expect(
      f.client.mcp.apps.open({ messageId: "message", blockIndex: 0 }),
    ).rejects.toMatchObject({ code: "NOT_FOUND" });
    await expect(
      f.client.mcp.apps.call({ messageId: "message", blockIndex: 0, arguments: {} }),
    ).rejects.toMatchObject({ code: "NOT_FOUND" });
    expect(f.openApp).not.toHaveBeenCalled();
    expect(f.callApp).not.toHaveBeenCalled();
  });
  it("rejects a missing block, a user message and a removed bot", async () => {
    const f = fixture();
    await expect(
      f.client.mcp.apps.open({ messageId: "message", blockIndex: 1 }),
    ).rejects.toMatchObject({ code: "NOT_FOUND" });
    f.message.role = "user";
    await expect(
      f.client.mcp.apps.open({ messageId: "message", blockIndex: 0 }),
    ).rejects.toMatchObject({ code: "NOT_FOUND" });
    f.message.role = "bot";
    f.getBot.mockRejectedValueOnce(new Error("not available"));
    await expect(f.client.mcp.apps.open({ messageId: "message", blockIndex: 0 })).rejects.toThrow(
      "not available",
    );
    expect(f.openApp).not.toHaveBeenCalled();
  });
});
