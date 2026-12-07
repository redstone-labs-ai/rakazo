import { randomUUID } from "node:crypto";
import { ORPCError } from "@orpc/server";
import { McpAppError } from "@rakazo/adapters";
import type { Actor, AuditOutcome } from "@rakazo/contracts";
import { McpAppBlockSchema } from "@rakazo/contracts";
import { recordAuditEvent } from "@rakazo/db";
import type { RouterContext } from "./context.js";

function appFailure(error: unknown): never {
  if (error instanceof McpAppError) throw new ORPCError("BAD_GATEWAY", { message: error.message });
  throw error;
}

export function mcpAppRoutes({ deps, authed, repos }: RouterContext) {
  async function target(actor: Actor, messageId: string, blockIndex: number, signal?: AbortSignal) {
    const message = await deps.prisma.message.findFirst({
      where: {
        id: messageId,
        role: "bot",
        thread: { spaceId: actor.spaceId, userId: actor.userId },
      },
      select: { blocks: true, botId: true, runId: true, threadId: true },
    });
    const parsed = McpAppBlockSchema.safeParse(
      Array.isArray(message?.blocks) ? message.blocks[blockIndex] : undefined,
    );
    if (!message?.botId || !message.runId || !parsed.success) throw new ORPCError("NOT_FOUND");
    await repos.getBot(actor, message.botId);
    if (!deps.mcp?.openApp || !deps.mcp.callApp) throw new ORPCError("NOT_IMPLEMENTED");
    const operationId = randomUUID();
    return {
      mcp: { openApp: deps.mcp.openApp.bind(deps.mcp), callApp: deps.mcp.callApp.bind(deps.mcp) },
      message,
      block: parsed.data,
      context: {
        spaceId: actor.spaceId,
        userId: actor.userId,
        botId: message.botId,
        runId: message.runId,
        operationId,
        traceId: operationId,
        signal: signal
          ? AbortSignal.any([signal, AbortSignal.timeout(30_000)])
          : AbortSignal.timeout(30_000),
      },
    };
  }
  return {
    open: authed.mcp.apps.open.handler(async ({ input, context }) => {
      const app = await target(context.actor, input.messageId, input.blockIndex, context.signal);
      return app.mcp.openApp(app.block, app.context).catch(appFailure);
    }),
    call: authed.mcp.apps.call.handler(async ({ input, context }) => {
      const app = await target(context.actor, input.messageId, input.blockIndex, context.signal);
      const started = Date.now();
      let outcome: AuditOutcome = "failure";
      try {
        const result = await app.mcp
          .callApp(app.block, input.arguments, app.context)
          .catch(appFailure);
        outcome = result.isError ? "failure" : "success";
        return result;
      } finally {
        await recordAuditEvent({
          action: "mcp.app.call",
          actor: { type: "user", id: context.actor.userId },
          spaceId: context.actor.spaceId,
          threadId: app.message.threadId,
          runId: app.context.runId,
          target: { type: "mcp_server", id: app.block.serverId },
          outcome,
          metadata: {
            tool: app.block.toolName,
            executionId: app.context.operationId,
            durationMs: Date.now() - started,
          },
        });
      }
    }),
  };
}
