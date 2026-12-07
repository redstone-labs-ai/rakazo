import { Trans, useLingui } from "@lingui/react/macro";
import type {
  McpUiHostContext,
  McpUiToolResultNotification,
} from "@modelcontextprotocol/ext-apps/app-bridge";
import { AppBridge, PostMessageTransport } from "@modelcontextprotocol/ext-apps/app-bridge";
import type { McpAppBlock } from "@rakazo/contracts";
import { MCP_APP_SANDBOX_PATH } from "@rakazo/contracts/content-security-policy";
import { Button, cn } from "@rakazo/ui-web";
import { Maximize2, X } from "lucide-react";
import { useEffect, useLayoutEffect, useRef, useState } from "react";
import type { createSpaceRpc } from "../lib/rpc";
import { errorText } from "../lib/user-error";

export default function McpAppCard({
  block,
  messageId,
  blockIndex,
  rpc,
}: {
  block: McpAppBlock;
  messageId: string;
  blockIndex: number;
  rpc: ReturnType<typeof createSpaceRpc>;
}) {
  const { t } = useLingui();
  const card = useRef<HTMLElement>(null);
  const iframe = useRef<HTMLIFrameElement>(null);
  const bridgeRef = useRef<AppBridge | null>(null);
  const hostContext = useRef<McpUiHostContext>({});
  const [height, setHeight] = useState(440);
  const [fullscreen, setFullscreen] = useState(false);
  const [ready, setReady] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [attempt, setAttempt] = useState(0);
  const [visible, setVisible] = useState(false);
  const blockJson = JSON.stringify(block);

  useEffect(() => {
    const frame = iframe.current;
    if (!frame || typeof IntersectionObserver === "undefined") {
      setVisible(true);
      return;
    }
    const observer = new IntersectionObserver(
      (entries) => {
        if (entries.some((entry) => entry.isIntersecting)) {
          setVisible(true);
          observer.disconnect();
        }
      },
      { rootMargin: "320px" },
    );
    observer.observe(frame);
    return () => observer.disconnect();
  }, []);

  useEffect(() => {
    const frame = iframe.current;
    if (!visible || !frame?.contentWindow) return;
    // A chat refresh can return the same saved block as a new object.
    const appBlock = JSON.parse(blockJson) as McpAppBlock;
    const controller = new AbortController();
    let initialized = false;
    let inFlight = false;
    setReady(false);
    setError(null);
    const fail = (error: unknown) => {
      if (!controller.signal.aborted)
        setError(errorText(error, t`Could not load the interactive result`));
    };
    const theme = () =>
      document.documentElement.dataset.theme === "light" ? ("light" as const) : ("dark" as const);
    hostContext.current = {
      theme: theme(),
      displayMode: "inline",
      availableDisplayModes: ["inline", "fullscreen"],
      locale: navigator.language,
      timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
      platform: "web",
      containerDimensions: { width: frame.clientWidth, maxHeight: 1200 },
    };
    const bridge = new AppBridge(
      null,
      { name: "rakazo", version: "1.0.0" },
      { serverTools: {} },
      { hostContext: hostContext.current },
    );
    bridgeRef.current = bridge;
    const timer = setTimeout(
      () => fail(new Error(t`The interactive result did not initialize`)),
      15_000,
    );
    bridge.onsandboxready = () => {
      void rpc.mcp.apps
        .open({ messageId, blockIndex }, { signal: controller.signal })
        .then(({ html }) => bridge.sendSandboxResourceReady({ html }))
        .catch(fail);
    };
    bridge.oninitialized = () => {
      if (initialized) return;
      initialized = true;
      clearTimeout(timer);
      void bridge
        .sendToolInput({ arguments: appBlock.arguments })
        .then(() => bridge.sendToolResult(appBlock.result as McpUiToolResultNotification["params"]))
        .then(() => {
          if (!controller.signal.aborted) setReady(true);
        })
        .catch(fail);
    };
    bridge.onsizechange = ({ height }) => {
      if (height !== undefined && Number.isFinite(height))
        setHeight(Math.min(1200, Math.max(200, height)));
    };
    bridge.oncalltool = async ({ name, arguments: args }) => {
      if (!initialized || name !== appBlock.toolName)
        throw new Error("This app can only call its original read tool");
      if (inFlight) throw new Error("A request is already running");
      inFlight = true;
      try {
        return (await rpc.mcp.apps.call(
          { messageId, blockIndex, arguments: args ?? {} },
          { signal: controller.signal },
        )) as McpUiToolResultNotification["params"];
      } finally {
        inFlight = false;
      }
    };
    bridge.onrequestdisplaymode = async ({ mode }) => {
      const displayMode = mode === "fullscreen" ? "fullscreen" : "inline";
      setFullscreen(displayMode === "fullscreen");
      return { mode: displayMode };
    };
    const updateContext = (change: Partial<McpUiHostContext>) => {
      hostContext.current = { ...hostContext.current, ...change };
      bridge.setHostContext(hostContext.current);
    };
    const observer = new MutationObserver(() => updateContext({ theme: theme() }));
    observer.observe(document.documentElement, {
      attributes: true,
      attributeFilter: ["data-theme"],
    });
    let width = frame.clientWidth;
    const resize = new ResizeObserver(() => {
      if (width === frame.clientWidth) return;
      width = frame.clientWidth;
      updateContext({ containerDimensions: { width, maxHeight: 1200 } });
    });
    resize.observe(frame);
    void bridge
      .connect(new PostMessageTransport(frame.contentWindow, frame.contentWindow))
      .then(() => {
        if (!controller.signal.aborted) frame.src = MCP_APP_SANDBOX_PATH;
      })
      .catch(fail);
    return () => {
      clearTimeout(timer);
      controller.abort();
      observer.disconnect();
      resize.disconnect();
      bridgeRef.current = null;
      void bridge.close();
      frame.src = "about:blank";
    };
  }, [blockJson, messageId, blockIndex, rpc, attempt, t, visible]);

  useEffect(() => {
    const bridge = bridgeRef.current;
    if (bridge) {
      hostContext.current = {
        ...hostContext.current,
        displayMode: fullscreen ? "fullscreen" : "inline",
      };
      bridge.setHostContext(hostContext.current);
    }
    if (!fullscreen) return;
    const close = (event: KeyboardEvent) => {
      if (event.key === "Escape") setFullscreen(false);
    };
    window.addEventListener("keydown", close);
    return () => window.removeEventListener("keydown", close);
  }, [fullscreen]);

  useLayoutEffect(() => {
    const element = card.current;
    if (!fullscreen || !element) return;
    element.showPopover();
    return () => {
      if (element.matches(":popover-open")) element.hidePopover();
    };
  }, [fullscreen]);

  return (
    <section
      ref={card}
      popover={fullscreen ? "manual" : undefined}
      data-testid="mcp-app-card"
      className={cn(
        "flex w-[552px] max-w-full min-w-0 flex-col overflow-hidden rounded-xl border bg-card",
        fullscreen && "fixed inset-3 m-0 h-auto w-auto p-0 text-foreground shadow-xl",
      )}
      aria-label={block.title}
    >
      <div className="flex items-center justify-between gap-2 border-b px-3 py-1">
        <span className="truncate text-xs text-muted-foreground">{block.title}</span>
        <Button
          variant="ghost"
          size="icon-sm"
          aria-label={fullscreen ? t`Close` : t`Expand`}
          onClick={() => setFullscreen(!fullscreen)}
        >
          {fullscreen ? <X size={16} /> : <Maximize2 size={16} />}
        </Button>
      </div>
      {error ? (
        <div role="alert" className="flex items-center gap-3 p-4 text-sm text-destructive">
          <span>{error}</span>
          <Button variant="outline" size="sm" onClick={() => setAttempt((n) => n + 1)}>
            <Trans>Retry</Trans>
          </Button>
        </div>
      ) : !ready ? (
        <p role="status" className="p-3 text-sm text-muted-foreground">
          <Trans>Loading interactive result…</Trans>
        </p>
      ) : null}
      <iframe
        ref={iframe}
        title={block.title}
        sandbox="allow-scripts"
        referrerPolicy="no-referrer"
        className={cn("w-full border-0", fullscreen && "min-h-0 flex-1")}
        style={{ height }}
      />
    </section>
  );
}
