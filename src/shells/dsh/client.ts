import { clientStyle } from "./client-style.js";
import { zh, en } from "./client-locale.js";
import { createClientRuntime } from "./client/runtime.js";
import { createMarkdownView } from "./client/markdown.js";
import { createProjectViews } from "./client/projects.js";
import { createReviewViews } from "./client/review.js";
import { createKnowledgeDetail } from "./client/knowledge-detail.js";
import { createKnowledgeView } from "./client/knowledge.js";
import { createOutlineEditor } from "./client/outline-editor.js";
import type { HostContext, Overview, ReactRuntime } from "./client/types.js";

declare const __SEAL_VERSION__: string;
declare const __SEAL_PACKAGE_NAME__: string;

const NS = "seal",
  PANEL_ID = "seal",
  PACKAGE_NAME =
    typeof __SEAL_PACKAGE_NAME__ === "string"
      ? __SEAL_PACKAGE_NAME__
      : "seal-dsh",
  TAB_ID = PACKAGE_NAME;
const currentWindow = window as unknown as {
  __ModuleLoader__: { load(module: unknown): void };
};

currentWindow.__ModuleLoader__.load({
  id: PACKAGE_NAME,
  factory(require: (name: string) => unknown) {
    const React = require("react") as ReactRuntime;
    const h = React.createElement;
    return {
      inject: [
        "slots",
        "locale",
        "layout",
        "sidebarRight",
        "sidebarRightTabs",
        "sessions",
        "workspaces",
        "uiWorkspace",
        "commandUi",
      ],
      apply(ctx: HostContext) {
        ctx.effect(() => ctx.locale.register(NS, { zh, en }));
        const rt = createClientRuntime(React, ctx, {
          ns: NS,
          panelId: PANEL_ID,
        });
        const {
          t,
          api,
          navigate,
          openGlobalOutlineEditor,
          useResource,
          resourceStatus,
          NavigationCommit,
          Icon,
        } = rt;
        const { MarkdownReadableView } = createMarkdownView(rt);
        const { Start, ProjectList } = createProjectViews(rt);
        const { ReviewPanel } = createReviewViews(rt);
        const KnowledgeDetail = createKnowledgeDetail(rt, {
          MarkdownReadableView,
        });
        const Knowledge = createKnowledgeView(rt, { KnowledgeDetail });
        const OutlineEditor = createOutlineEditor(rt);

        function GlobalPage() {
          const resource = useResource<Overview>(
            (signal) => api("overview", {}, signal),
            [],
          );
          const [refreshTick, setRefreshTick] = React.useState(0);
          const reloadOverview = () => {
            resource.reload();
            setRefreshTick((value) => value + 1);
          };
          const [tab, setTabState] = React.useState(() => {
            try {
              const saved = sessionStorage.getItem("seal:global-tab");
              const savedProj = sessionStorage.getItem("seal:outline-project-id");
              if (saved === "outline" && savedProj) return "outline";
              return saved === "start" || saved === "projects" || saved === "kb"
                ? saved
                : "start";
            } catch {
              return "start";
            }
          });
          const [outlineProjectId, setOutlineProjectId] = React.useState<
            string | null
          >(() => {
            try {
              return sessionStorage.getItem("seal:outline-project-id");
            } catch {
              return null;
            }
          });
          const [outlineFocusNodeId, setOutlineFocusNodeId] = React.useState<
            string | null
          >(() => {
            try {
              return sessionStorage.getItem("seal:outline-focus-node");
            } catch {
              return null;
            }
          });
          React.useEffect(() => {
            const onOpenOutline = (event: Event) => {
              const detail = (
                event as CustomEvent<{
                  projectId?: string;
                  focusNodeId?: string;
                }>
              ).detail;
              if (!detail?.projectId) return;
              navigate(() => {
                setOutlineProjectId(detail.projectId!);
                setOutlineFocusNodeId(detail.focusNodeId ?? null);
                setTab("outline");
              });
            };
            window.addEventListener("seal:open-outline", onOpenOutline);
            return () =>
              window.removeEventListener("seal:open-outline", onOpenOutline);
          }, []);
          const [libreOfficeDismissed, setLibreOfficeDismissed] =
            React.useState(() => {
              try {
                return (
                  sessionStorage.getItem("seal:dismiss-libreoffice-banner") ===
                  "1"
                );
              } catch {
                return false;
              }
            });
          const dismissLibreOfficeBanner = () => {
            try {
              sessionStorage.setItem("seal:dismiss-libreoffice-banner", "1");
            } catch {
              /* Ignore storage errors. */
            }
            setLibreOfficeDismissed(true);
          };
          const setTab = (nextTab: string) => {
            try {
              sessionStorage.setItem("seal:global-tab", nextTab);
            } catch {
              /* Ignore storage errors. */
            }
            setTabState(nextTab);
          };
          const overview =
            resource.state.kind === "value" ? resource.state.value : null;
          const libreOfficeMissing =
            overview?.environment?.libreOffice?.available === false;
          const projectCount = overview?.projects.length ?? 0;
          const vaultCount = overview?.vaults.length ?? 0;
          const isOutlineEditor = tab === "outline" && Boolean(outlineProjectId);
          return h(
            "main",
            { className: "seal-ui seal-page" },
            h("style", null, clientStyle),
            h(
              "div",
              { className: isOutlineEditor ? "seal-content-wide" : "seal-content" },
              h(
                "header",
                { className: "seal-header" },
                h(
                  "div",
                  { className: "seal-brand" },
                  h(
                    "div",
                    { className: "seal-brand-title" },
                    h("h1", null, t("panel")),
                    h(
                      "span",
                      { className: "seal-version-pill" },
                      `v${__SEAL_VERSION__}`,
                    ),
                  ),
                  h("span", { className: "seal-small" }, t("intro")),
                ),
                h(
                  "button",
                  { className: "seal-btn-sm", onClick: reloadOverview },
                  t("refresh"),
                ),
              ),
              libreOfficeMissing &&
                !libreOfficeDismissed &&
                h(
                  "div",
                  {
                    className: "seal-callout seal-callout-warn seal-env-banner",
                    role: "status",
                  },
                  h(
                    "div",
                    { className: "seal-callout-body" },
                    h("strong", null, t("libreOfficeMissingTitle")),
                    h(
                      "span",
                      { className: "seal-small" },
                      t("libreOfficeMissingDesc"),
                    ),
                  ),
                  h(
                    "div",
                    { className: "seal-row" },
                    h(
                      "a",
                      {
                        className: "seal-link seal-btn-sm",
                        href: "https://www.libreoffice.org/download/download-libreoffice/",
                        target: "_blank",
                        rel: "noopener noreferrer",
                      },
                      t("libreOfficeDownload"),
                    ),
                    h(
                      "button",
                      {
                        type: "button",
                        className: "seal-btn-ghost seal-btn-sm",
                        onClick: dismissLibreOfficeBanner,
                      },
                      t("dismissNotice"),
                    ),
                  ),
                ),
              h(
                "nav",
                { className: "seal-tabs", "aria-label": t("panel") },
                ...[
                  ["start", t("start")],
                  [
                    "projects",
                    projectCount > 0
                      ? `${t("ongoing")} (${projectCount})`
                      : t("ongoing"),
                  ],
                  [
                    "kb",
                    vaultCount > 0
                      ? `${t("knowledge")} (${vaultCount})`
                      : t("knowledge"),
                  ],
                ].map(([id, label]) =>
                  h(
                    "button",
                    {
                      key: id,
                      role: "tab",
                      "aria-selected": tab === id,
                      onClick: () => navigate(() => setTab(id)),
                    },
                    label,
                  ),
                ),
              ),
              resourceStatus({ state: resource.state, reload: reloadOverview }),
              overview &&
                (isOutlineEditor
                  ? h(OutlineEditor, {
                      key: outlineProjectId!,
                      projectId: outlineProjectId!,
                      focusNodeId: outlineFocusNodeId,
                      onBackToProjects: () => setTab("projects"),
                      onReloadOverview: reloadOverview,
                    })
                  : tab === "start"
                    ? h(Start, {
                        overview,
                        reload: reloadOverview,
                        onGoKnowledge: () => navigate(() => setTab("kb")),
                      })
                    : tab === "projects"
                      ? h(ProjectList, {
                          overview,
                          reload: reloadOverview,
                          onGoStart: () => navigate(() => setTab("start")),
                          onOpenOutline: (projectId: string) =>
                            openGlobalOutlineEditor(projectId),
                        })
                      : h(Knowledge, {
                          overview,
                          refreshTick,
                          reload: reloadOverview,
                        })),
            ),
          );
        }

        // Registrations below retain the host-owned React and slot lifecycles.
        ctx.slots.inject("shell.overlay", () =>
          ctx.slots.register(
            { name: "shell.overlay", id: "seal-navigation", locale: NS },
            NavigationCommit,
          ),
        );
        ctx.slots.inject("sidebar.panellist", () =>
          ctx.slots.register(
            {
              name: "sidebar.panellist",
              id: PANEL_ID,
              locale: NS,
              label: () => t("panel"),
            },
            Icon,
          ),
        );
        ctx.slots.inject("main", () =>
          ctx.slots.register(
            { name: "main", key: PANEL_ID, locale: NS },
            GlobalPage,
          ),
        );
        ctx.effect(() =>
          ctx.sidebarRightTabs.register({
            id: TAB_ID,
            kind: "seal",
            title: () => t("panel"),
            keepMounted: true,
          }),
        );
        ctx.slots.inject("sidebar.right.pane.tab", () =>
          ctx.slots.register(
            {
              name: "sidebar.right.pane.tab",
              key: TAB_ID,
              locale: NS,
              inject: (sessionId: string) => ({
                sealSessionId: sessionId,
              }),
            },
            ReviewPanel,
          ),
        );
        ctx.effect(() =>
          ctx.commandUi.register({
            name: "seal",
            label: () => t("panel"),
            description: () => t("review"),
            available: () => true,
            ui: {
              kind: "action",
              run: () => {
                ctx.sidebarRight.openTab("seal");
              },
            },
          }),
        );
      },
    };
  },
});

