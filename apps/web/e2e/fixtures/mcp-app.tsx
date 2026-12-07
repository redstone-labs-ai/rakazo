import { I18nProvider } from "@lingui/react";
import type { ThreadMessage } from "@rakazo/contracts";
import { QueryClientProvider } from "@tanstack/react-query";
import { createRoot } from "react-dom/client";
import { bootstrapI18n, i18n } from "../../src/lib/i18n";
import { queryClient } from "../../src/lib/query";
import { FixtureTranscript } from "./thread-fixture";
import "../../src/styles.css";

const messages: ThreadMessage[] = [
  {
    id: "chart-message",
    threadId: "thread-1",
    botId: "bot-1",
    role: "bot",
    seq: 1,
    createdAt: "2026-01-01T12:00:00Z",
    blocks: [
      {
        kind: "mcp_app",
        serverId: "server-1",
        toolName: "activity",
        title: "Activity",
        resourceUri: "ui://example/activity",
        arguments: { range: "week" },
        result: { content: [], structuredContent: { count: 7 } },
      },
    ],
  },
];

void bootstrapI18n().then(() =>
  createRoot(document.getElementById("root")!).render(
    <I18nProvider i18n={i18n}>
      <QueryClientProvider client={queryClient}>
        <FixtureTranscript messages={messages} running={false} showToolActivity={false} />
      </QueryClientProvider>
    </I18nProvider>,
  ),
);
