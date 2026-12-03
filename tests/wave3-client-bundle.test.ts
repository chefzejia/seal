import { test } from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { build } from "esbuild";
import { zh } from "../src/shells/dsh/client-locale.js";
import { createClientRuntime } from "../src/shells/dsh/client/runtime.js";
import type { ReactRuntime } from "../src/shells/dsh/client/types.js";
import {
  listDshClientFiles,
  readDshClientSources,
} from "./helpers/client-sources.js";

interface StubVNode {
  type: unknown;
  props: Record<string, any> | null;
  children: unknown[];
}

function collectNodes(node: unknown, predicate: (vnode: StubVNode) => boolean): StubVNode[] {
  const out: StubVNode[] = [];
  const visit = (item: unknown) => {
    if (!item || typeof item !== "object") return;
    if (Array.isArray(item)) {
      for (const child of item) visit(child);
      return;
    }
    const vnode = item as StubVNode;
    if ("type" in vnode && Array.isArray(vnode.children)) {
      if (predicate(vnode)) out.push(vnode);
      for (const child of vnode.children) visit(child);
    }
  };
  visit(node);
  return out;
}

test("Wave 3 modular DSH client stays free of static React imports, dangerouslySetInnerHTML, and bundles cleanly via esbuild", async () => {
  const files = await listDshClientFiles();
  assert.ok(files.length >= 8, `Expected modularized client files, got ${files.length}`);

  const entrySource = await fs.readFile(path.resolve("src/shells/dsh/client.ts"), "utf8");
  const entryLines = entrySource.split("\n").length;
  assert.ok(
    entryLines < 400,
    `client.ts entry shell should stay compact (< 400 lines), got ${entryLines}`,
  );

  for (const file of files) {
    const content = await fs.readFile(file, "utf8");
    const rel = path.relative(process.cwd(), file);
    assert.doesNotMatch(content, /dangerouslySetInnerHTML/, `${rel} uses dangerouslySetInnerHTML`);
    assert.doesNotMatch(
      content,
      /^\s*import[\s\S]*?from\s+["']react["']/m,
      `${rel} must use host-injected ReactRuntime instead of static react import`,
    );
  }

  const allSources = await readDshClientSources();
  assert.doesNotMatch(allSources, /dangerouslySetInnerHTML/);

  const result = await build({
    entryPoints: [path.resolve("src/shells/dsh/client.ts")],
    bundle: true,
    write: false,
    platform: "browser",
    format: "iife",
    target: "es2022",
    define: {
      __SEAL_VERSION__: JSON.stringify("0.0.0-test"),
      __SEAL_PACKAGE_NAME__: JSON.stringify("seal-dsh"),
    },
  });
  assert.equal(result.errors.length, 0);
  assert.equal(result.outputFiles.length, 1);
  const bundled = result.outputFiles[0].text;
  assert.ok(bundled.includes("__ModuleLoader__"));
  assert.doesNotMatch(bundled, /dangerouslySetInnerHTML/);
});

test("createClientRuntime shared UI primitives render deterministically and wire callbacks/disabled states", () => {
  const stubReact: ReactRuntime = {
    createElement: (type, props, ...children) => ({
      type,
      props: (props as Record<string, any>) ?? null,
      children,
    }),
    Fragment: Symbol.for("seal.Fragment"),
    useState: (initial) => [
      typeof initial === "function" ? (initial as () => any)() : initial,
      () => {},
    ],
    useEffect: () => {},
    useRef: (value) => ({ current: value }),
    useSyncExternalStore: (_sub, snapshot) => snapshot(),
  };

  const stubCtx = {
    locale: {
      bind: () => (key: keyof typeof zh) => zh[key],
    },
    layout: {
      selectPanel: () => {},
      beginNavigation: () => new AbortController().signal,
    },
    uiWorkspace: { openSession: () => {} },
    sidebarRight: {
      openTab: () => {},
      mounted: { subscribe: () => () => {}, getSnapshot: () => undefined },
    },
    sessions: {},
    workspaces: {},
  };

  const rt = createClientRuntime(stubReact, stubCtx, {
    ns: "seal",
    panelId: "seal",
  });

  // 1. SelectedFileChips
  assert.equal(
    rt.SelectedFileChips({ files: [], onRemove: () => {} }),
    null,
  );
  let removedIndex = -1;
  const chipsTree = rt.SelectedFileChips({
    files: [
      { name: "a.docx", path: "/a.docx" },
      { name: "b.pdf", path: "/b.pdf" },
    ],
    onRemove: (idx) => {
      removedIndex = idx;
    },
  });
  const chipRemoveBtns = collectNodes(
    chipsTree,
    (n) => n.type === "button" && n.props?.className === "seal-chip-remove",
  );
  assert.equal(chipRemoveBtns.length, 2);
  chipRemoveBtns[1].props?.onClick();
  assert.equal(removedIndex, 1);

  // 2. InlineAiAskForm
  let submitted = 0;
  let draftValue = "   ";
  const emptyForm = rt.InlineAiAskForm({
    value: draftValue,
    onChange: (next) => {
      draftValue = next;
    },
    busy: false,
    onSubmit: () => {
      submitted++;
    },
  });
  const emptySendBtn = collectNodes(emptyForm, (n) => n.type === "button")[0];
  assert.equal(emptySendBtn.props?.disabled, true);

  const readyForm = rt.InlineAiAskForm({
    value: "请核对资质页",
    onChange: () => {},
    busy: false,
    onSubmit: () => {
      submitted++;
    },
  });
  const readySendBtn = collectNodes(readyForm, (n) => n.type === "button")[0];
  assert.equal(readySendBtn.props?.disabled, false);
  readySendBtn.props?.onClick();
  assert.equal(submitted, 1);

  // 3. OutlineConfirmMissingBanner
  let confirmed = 0;
  let canceled = 0;
  let extraClicked = 0;
  const quickBanner = rt.OutlineConfirmMissingBanner({
    missingCount: 3,
    busy: false,
    onConfirmAnyway: () => {
      confirmed++;
    },
    onCancel: () => {
      canceled++;
    },
    extraAction: {
      label: zh.outlineGoUpload,
      onClick: () => {
        extraClicked++;
      },
    },
  });
  const bannerBtns = collectNodes(quickBanner, (n) => n.type === "button");
  assert.equal(bannerBtns.length, 3);
  assert.equal(bannerBtns[2].props?.className, "seal-btn-ghost seal-btn-sm");
  bannerBtns[0].props?.onClick();
  bannerBtns[1].props?.onClick();
  bannerBtns[2].props?.onClick();
  assert.equal(confirmed, 1);
  assert.equal(extraClicked, 1);
  assert.equal(canceled, 1);

  // 4. outlineStatusMeta
  assert.equal(rt.outlineStatusMeta(undefined).label, zh.outlineStatusMissing);
  assert.equal(
    rt.outlineStatusMeta({
      kind: "value",
      confirmationStatus: "confirmed",
      confirmedAt: "2026-01-01T00:00:00Z",
      totalNodes: 5,
      includedNodes: 5,
      excludedNodes: 0,
      missingMaterials: 0,
      needsReviewMaterials: 0,
      uncoveredRequirements: 0,
      c17Gaps: 0,
      volumeCount: 1,
    }).className,
    "seal-badge seal-badge-ok",
  );
});

test("DSH client entry executes factory/apply against host stubs, registers all slots/tabs/commands, and renders root components", async () => {
  const g = globalThis as Record<string, any>;
  const hadWindow = "window" in g;
  const prevWindow = g.window;
  const hadSessionStorage = "sessionStorage" in g;
  const prevSessionStorage = g.sessionStorage;
  const hadVersion = "__SEAL_VERSION__" in g;
  const prevVersion = g.__SEAL_VERSION__;
  const hadPkg = "__SEAL_PACKAGE_NAME__" in g;
  const prevPkg = g.__SEAL_PACKAGE_NAME__;

  const stubReact: ReactRuntime = {
    createElement: (type, props, ...children) => ({
      type,
      props: (props as Record<string, any>) ?? null,
      children,
    }),
    Fragment: Symbol.for("seal.Fragment"),
    useState: (initial) => [
      typeof initial === "function" ? (initial as () => any)() : initial,
      () => {},
    ],
    useEffect: () => {},
    useRef: (value) => ({ current: value }),
    useSyncExternalStore: (_sub, snapshot) => snapshot(),
  };

  interface LoadedPluginModule {
    id: string;
    factory(req: (name: string) => unknown): { inject: string[]; apply(ctx: any): void };
  }
  let loadedModule: LoadedPluginModule | undefined;

  try {
    g.__SEAL_PACKAGE_NAME__ = "seal-dsh";
    g.__SEAL_VERSION__ = "0.0.0-test";
    g.sessionStorage = {
      getItem: () => null,
      setItem: () => {},
      removeItem: () => {},
      key: () => null,
      length: 0,
    };
    g.window = {
      __ModuleLoader__: {
        load(mod: LoadedPluginModule) {
          loadedModule = mod;
        },
      },
      addEventListener: () => {},
      removeEventListener: () => {},
      setInterval: () => 1,
      clearInterval: () => {},
      dispatchEvent: () => true,
      confirm: () => true,
    };

    await import("../src/shells/dsh/client.js");
    if (!loadedModule) {
      assert.fail("client entry should register via __ModuleLoader__.load");
    }
    assert.equal(loadedModule.id, "seal-dsh");

    const plugin = loadedModule.factory((name: string) => {
      assert.equal(name, "react");
      return stubReact;
    });
    assert.deepEqual(plugin.inject, [
      "slots",
      "locale",
      "layout",
      "sidebarRight",
      "sidebarRightTabs",
      "sessions",
      "workspaces",
      "uiWorkspace",
      "commandUi",
    ]);

    const registeredLocales: Array<{ ns: string; dict: unknown }> = [];
    const registeredSlots: Array<{ meta: any; component: (props?: any) => any }> = [];
    const registeredRightTabs: any[] = [];
    const registeredCommands: any[] = [];
    const openedRightTabs: string[] = [];

    const stubCtx = {
      effect: (fn: () => unknown) => {
        fn();
      },
      locale: {
        register: (ns: string, dict: unknown) => {
          registeredLocales.push({ ns, dict });
        },
        bind: () => (key: keyof typeof zh) => zh[key],
      },
      layout: {
        selectPanel: () => {},
        beginNavigation: () => new AbortController().signal,
      },
      sidebarRight: {
        openTab: (id: string) => {
          openedRightTabs.push(id);
        },
        mounted: { subscribe: () => () => {}, getSnapshot: () => undefined },
      },
      sidebarRightTabs: {
        register: (tab: any) => {
          registeredRightTabs.push(tab);
        },
      },
      sessions: {
        list: {
          subscribe: () => () => {},
          getSnapshot: () => ({ byId: {} }),
        },
      },
      workspaces: {},
      uiWorkspace: { openSession: () => {} },
      commandUi: {
        register: (cmd: any) => {
          registeredCommands.push(cmd);
        },
      },
      slots: {
        inject: (_name: string, fn: () => void) => {
          fn();
        },
        register: (meta: any, component: (props?: any) => any) => {
          registeredSlots.push({ meta, component });
        },
      },
    };

    plugin.apply(stubCtx);

    assert.equal(registeredLocales.length, 1);
    assert.equal(registeredLocales[0].ns, "seal");

    const slotByName = new Map(registeredSlots.map((entry) => [entry.meta.name, entry]));
    assert.ok(slotByName.has("shell.overlay"));
    assert.ok(slotByName.has("sidebar.panellist"));
    assert.ok(slotByName.has("main"));
    assert.ok(slotByName.has("sidebar.right.pane.tab"));

    assert.equal(registeredRightTabs.length, 1);
    assert.equal(registeredRightTabs[0].id, "seal-dsh");
    assert.equal(registeredRightTabs[0].kind, "seal");
    assert.equal(registeredRightTabs[0].title(), zh.panel);

    assert.equal(registeredCommands.length, 1);
    assert.equal(registeredCommands[0].name, "seal");
    registeredCommands[0].ui.run();
    assert.deepEqual(openedRightTabs, ["seal"]);

    const iconTree = slotByName.get("sidebar.panellist")!.component();
    assert.equal((iconTree as StubVNode).type, "svg");

    const overlayTree = slotByName.get("shell.overlay")!.component();
    assert.equal(overlayTree, null);

    const globalTree = slotByName.get("main")!.component() as StubVNode;
    assert.equal(globalTree.type, "main");
    assert.match(String(globalTree.props?.className), /\bseal-ui\b/);

    const reviewSlot = slotByName.get("sidebar.right.pane.tab")!;
    assert.deepEqual(reviewSlot.meta.inject("sess-42"), { sealSessionId: "sess-42" });
    const reviewTree = reviewSlot.component({ sealSessionId: "sess-42" }) as StubVNode;
    assert.equal(reviewTree.type, "section");
    assert.match(String(reviewTree.props?.className), /\bseal-panel\b/);
  } finally {
    if (hadWindow) g.window = prevWindow;
    else delete g.window;
    if (hadSessionStorage) g.sessionStorage = prevSessionStorage;
    else delete g.sessionStorage;
    if (hadVersion) g.__SEAL_VERSION__ = prevVersion;
    else delete g.__SEAL_VERSION__;
    if (hadPkg) g.__SEAL_PACKAGE_NAME__ = prevPkg;
    else delete g.__SEAL_PACKAGE_NAME__;
  }
});
