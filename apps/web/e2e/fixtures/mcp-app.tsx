import { I18nProvider } from "@lingui/react";
import type { ThreadMessage } from "@rakazo/contracts";
import { QueryClientProvider } from "@tanstack/react-query";
import { useState } from "react";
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

function RefreshableTranscript() {
  const [current, setCurrent] = useState(messages);
  return (
    <FixtureTranscript
      messages={current}
      running={false}
      showToolActivity={false}
      header={
        <button type="button" onClick={() => setCurrent(structuredClone(current))}>
          Refresh chat
        </button>
      }
    />
  );
}

void bootstrapI18n().then(() =>
  createRoot(document.getElementById("root")!).render(
    <I18nProvider i18n={i18n}>
      <QueryClientProvider client={queryClient}>
        <div className="relative z-0 mx-4 mt-16 h-[640px] overflow-hidden [transform:translateZ(0)]">
          <RefreshableTranscript />
        </div>
        <div aria-hidden="true" className="fixed inset-x-0 top-0 z-[100] h-12 bg-muted" />
      </QueryClientProvider>
    </I18nProvider>,
  ),
);
