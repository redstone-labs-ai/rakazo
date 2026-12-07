import { expect, test } from "@playwright/test";
import { captureScreenshot, expectCardWidth } from "./helpers";

const html = `<!doctype html><style>:root[data-theme="dark"]{color-scheme:dark;background:#17171a;color:#f4f4f6}body{font:16px system-ui;padding:20px}svg{width:100%;height:100px}button,select{padding:10px}p{font-size:14px}</style>
<h2>Activity</h2><label>Range <select id="range"><option value="week">Week</option><option value="month">Month</option></select></label>
<button id="apply">Apply</button><p id="count"></p><svg aria-label="Activity chart"><rect id="bar" width="70" height="40" fill="currentColor"/></svg>
<p id="security"></p><script>
let next = 1; const pending = new Map();
function request(method,params){return new Promise((resolve,reject)=>{const id=next++;pending.set(id,{resolve,reject});parent.postMessage({jsonrpc:"2.0",id,method,params},"*")})}
function render(result){document.getElementById("count").textContent=result.structuredContent.count+" events";document.getElementById("bar").setAttribute("width",String(result.structuredContent.count*10))}
addEventListener("message",event=>{if(event.source!==parent)return;const m=event.data;if(m.method==="ui/notifications/tool-result")render(m.params);else if(m.method==="ui/notifications/host-context-changed"){if(m.params.theme)document.documentElement.dataset.theme=m.params.theme;}else if(pending.has(m.id)){const p=pending.get(m.id);pending.delete(m.id);m.error?p.reject(m.error):p.resolve(m.result)}});
document.getElementById("apply").onclick=async()=>render(await request("tools/call",{name:"activity",arguments:{range:document.getElementById("range").value}}));
request("ui/initialize",{protocolVersion:"2026-01-26",appInfo:{name:"fixture",version:"1"},appCapabilities:{}}).then(r=>{document.documentElement.dataset.theme=r.hostContext.theme;parent.postMessage({jsonrpc:"2.0",method:"ui/notifications/initialized",params:{}},"*")});
let isolated=false;try{top.document.body.dataset.escaped="yes"}catch{isolated=true}document.getElementById("security").textContent=isolated?"Sandboxed":"Unsafe";
window.testRequest=request;
</script>`;

for (const width of [1280, 375]) {
  test.describe(`${width}px app`, () => {
    test.use({ viewport: { width, height: 812 } });
    test("MCP app renders the real result and filters through its original tool", async ({
      page,
    }, testInfo) => {
      const calls: unknown[] = [];
      let opens = 0;
      await page.route("**/rpc/mcp/apps/open", (route) => {
        opens += 1;
        return route.fulfill({ json: { json: { html } } });
      });
      await page.route("**/rpc/mcp/apps/call", (route) => {
        calls.push(route.request().postDataJSON());
        return route.fulfill({ json: { json: { content: [], structuredContent: { count: 12 } } } });
      });
      await page.goto("/e2e/fixtures/mcp-app.html");
      const card = page.getByTestId("mcp-app-card");
      await expectCardWidth(card, 552);
      const app = card.frameLocator("iframe").frameLocator("iframe");
      await expect(app.getByText("7 events", { exact: true })).toBeVisible();
      await expect(app.getByText("Sandboxed", { exact: true })).toBeVisible();
      await expect(app.locator("html")).toHaveAttribute("data-theme", "dark");
      await page.evaluate(() => {
        document.documentElement.dataset.theme = "light";
      });
      await expect(app.locator("html")).toHaveAttribute("data-theme", "light");
      await page.evaluate(() => {
        document.documentElement.dataset.theme = "dark";
      });
      await expect(app.locator("html")).toHaveAttribute("data-theme", "dark");
      await expect(page.locator("body")).not.toHaveAttribute("data-escaped");
      await app.getByLabel("Range").selectOption("month");
      await app.getByRole("button", { name: "Apply" }).click();
      await expect(app.getByText("12 events", { exact: true })).toBeVisible();
      await page.getByRole("button", { name: "Refresh chat", exact: true }).click();
      await expect(app.getByLabel("Range")).toHaveValue("month");
      await expect(app.getByText("12 events", { exact: true })).toBeVisible();
      expect(opens).toBe(1);
      expect(calls).toEqual([
        { json: { messageId: "chart-message", blockIndex: 0, arguments: { range: "month" } } },
      ]);
      const requests = await app.locator("body").evaluate(async () => {
        const request = (
          window as unknown as {
            testRequest: (method: string, params: unknown) => Promise<unknown>;
          }
        ).testRequest;
        const denied = [];
        for (const [method, params] of [
          ["tools/call", { name: "other", arguments: {} }],
          ["resources/read", { uri: "file:///secret" }],
        ] as const) {
          try {
            await request(method, params);
            denied.push(false);
          } catch {
            denied.push(true);
          }
        }
        return denied;
      });
      expect(requests).toEqual([true, true]);
      expect(calls).toHaveLength(1);
      await page.evaluate(() =>
        window.postMessage(
          {
            jsonrpc: "2.0",
            method: "ui/notifications/tool-result",
            params: { structuredContent: { count: 999 } },
          },
          "*",
        ),
      );
      await expect(app.getByText("12 events", { exact: true })).toBeVisible();
      const networkAllowed = await app.locator("body").evaluate(async (_, target) => {
        try {
          await fetch(target);
          return true;
        } catch {
          return false;
        }
      }, new URL("/rpc/health", page.url()).href);
      expect(networkAllowed).toBe(false);
      await captureScreenshot(page, testInfo, "mcp-inline-result");
      await card.getByRole("button", { name: "Expand", exact: true }).click();
      await expect(card.getByRole("button", { name: "Close", exact: true })).toBeVisible();
      await expect(app.getByText("12 events", { exact: true })).toBeVisible();
      await expect
        .poll(async () => {
          const bounds = await card.boundingBox();
          return bounds && { x: bounds.x, y: bounds.y, width: bounds.width, height: bounds.height };
        })
        .toEqual({ x: 12, y: 12, width: width - 24, height: 788 });
      expect(
        await card.evaluate((element) => element.contains(document.elementFromPoint(24, 24))),
      ).toBe(true);
      await expect(app.getByLabel("Range")).toHaveValue("month");
      await expect(app.locator("html")).toHaveAttribute("data-theme", "dark");
      await captureScreenshot(page, testInfo, "mcp-interactive-result");
      await card.getByRole("button", { name: "Close", exact: true }).click();
      await expectCardWidth(card, 552);
      await expect(app.getByLabel("Range")).toHaveValue("month");
      await expect(app.getByText("12 events", { exact: true })).toBeVisible();
      expect(calls).toHaveLength(1);
    });
  });
}
