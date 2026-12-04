import { unverifiedBadgeTone } from "../../../workbench/knowledge.js";
import type { ClientRuntime, DictionaryKey, Overview } from "./types.js";

/** Create project creation and ongoing project list views. */
export function createProjectViews(rt: ClientRuntime) {
  const {
    React,
    h,
    ctx,
    t,
    outlineStatusMeta,
    api,
    useAction,
    actionStatus,
    useInlineDelete,
    renderDeleteConfirm,
    FilePicker,
    openReview,
    associate,
  } = rt;

  function Start(props: {
    overview: Overview;
    reload(): void;
    onGoKnowledge(): void;
  }) {
    const [name, setName] = React.useState(""),
      [deadline, setDeadline] = React.useState(""),
      [vault, setVault] = React.useState<string | null | undefined>(
        undefined,
      );
    const [files, setFiles] = React.useState<
      Array<{ path: string; name: string }>
    >([]);
    const [filePath, setFilePath] = React.useState("");
    const [workflowMode, setWorkflowMode] = React.useState<
      "outline_first" | "direct"
    >("outline_first");
    const action = useAction();
    const healthyVaults = props.overview.vaults.filter(
      (item) => !item.error,
    );
    React.useEffect(() => {
      if (vault === undefined) {
        setVault(
          healthyVaults.length === 1 ? healthyVaults[0].vaultId : null,
        );
      }
    }, [props.overview.vaults, vault]);
    const selectedVault = vault
      ? healthyVaults.find((item) => item.vaultId === vault)
      : undefined;
    const targets = [
      ...files.map((file) => file.path),
      ...(filePath.trim() ? [filePath.trim()] : []),
    ];
    const submit = () =>
      action.run(async () => {
        const created = await api("create", {
          name,
          deadline,
          vaultId: vault,
          files: targets,
          workflowMode,
        });
        setFiles([]);
        setFilePath("");
        props.reload();
        await associate(
          {
            ...created,
            vaultName: created.vaultName ?? selectedVault?.name ?? null,
          },
          true,
        );
      });
    return h(
      "form",
      {
        className: "seal-stack",
        onSubmit: (event: Event) => {
          event.preventDefault();
          void submit();
        },
      },
      healthyVaults.length === 0 &&
        h(
          "div",
          { className: "seal-callout" },
          h(
            "div",
            { className: "seal-callout-body" },
            h("strong", null, t("startKbCalloutTitle")),
            h("span", { className: "seal-small" }, t("startKbCalloutDesc")),
          ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              onClick: props.onGoKnowledge,
            },
            t("goToKnowledge"),
          ),
        ),
      h(
        "div",
        { className: "seal-grid-2" },
        h(
          "section",
          { className: "seal-card seal-stack" },
          h("h2", null, t("tenderSection")),
          h(FilePicker, {
            label: t("drop"),
            accept: ".doc,.docx",
            onFiles: (selected: typeof files) => {
              setFiles(selected);
              if (!name && selected.length)
                setName(selected[0].name.replace(/\.docx?$/i, ""));
            },
          }),
          h(rt.SelectedFileChips, {
            files,
            onRemove: (index: number) =>
              setFiles((previous) => previous.filter((_, idx) => idx !== index)),
          }),
          h(
            "label",
            null,
            t("filePathLabel"),
            h("input", {
              value: filePath,
              placeholder: t("filePathPlaceholder"),
              onChange: (event: any) => setFilePath(event.target.value),
            }),
          ),
        ),
        h(
          "section",
          { className: "seal-card seal-stack" },
          h("h2", null, t("projectSection")),
          h(
            "label",
            null,
            t("projectName"),
            h("input", {
              value: name,
              required: true,
              onChange: (event: any) => setName(event.target.value),
            }),
          ),
          h(
            "label",
            null,
            t("deadline"),
            h("input", {
              type: "date",
              value: deadline,
              required: true,
              onChange: (event: any) => setDeadline(event.target.value),
            }),
          ),
          h(
            "label",
            null,
            t("vault"),
              h(
                "select",
                {
                  value: vault ?? "",
                  onChange: (event: any) =>
                    setVault(event.target.value || null),
                },
                h("option", { value: "" }, t("noVaultOption")),
                ...healthyVaults.map((item) =>
                  h(
                    "option",
                    { key: item.vaultId, value: item.vaultId },
                    item.name,
                  ),
                ),
              ),
          ),
          selectedVault
            ? h(
                "div",
                { className: "seal-card-compact seal-stack-sm" },
                h(
                  "div",
                  { className: "seal-row seal-between" },
                  h(
                    "span",
                    { className: "seal-small" },
                    `${t("vaultReadiness")} · ${selectedVault.subjectName ?? selectedVault.name}`,
                  ),
                  h(
                    "span",
                    {
                      className: `seal-badge ${selectedVault.subjectVerified ? "seal-badge-ok" : "seal-badge-warn"}`,
                    },
                    t(
                      selectedVault.subjectVerified
                        ? "subjectReady"
                        : "subjectNeedsWork",
                    ),
                  ),
                ),
                h(
                  "div",
                  { className: "seal-row" },
                  h(
                    "span",
                    { className: "seal-badge" },
                    `${t("summaryEvidence")} ${selectedVault.evidenceCount ?? 0}`,
                  ),
                  h(
                    "span",
                    { className: "seal-badge" },
                    `${t("summaryMaterials")} ${selectedVault.materialCount ?? 0}`,
                  ),
                  (() => {
                    const tone = unverifiedBadgeTone({
                      recordCount: selectedVault.recordCount ?? 0,
                      subjectVerified: Boolean(
                        selectedVault.subjectVerified,
                      ),
                      unverified: selectedVault.unverified ?? 0,
                    });
                    const badgeClass =
                      tone === "warn"
                        ? "seal-badge seal-badge-warn"
                        : tone === "ok"
                          ? "seal-badge seal-badge-ok"
                          : "seal-badge";
                    return h(
                      "span",
                      { className: badgeClass },
                      `${t("unverified")} ${selectedVault.unverified ?? 0}`,
                    );
                  })(),
                  (selectedVault.pendingCandidateCount ?? 0) > 0 &&
                    h(
                      "span",
                      { className: "seal-badge seal-badge-info" },
                      `${t("pendingCount")} ${selectedVault.pendingCandidateCount}`,
                    ),
                ),
                ((selectedVault.unverified ?? 0) > 0 ||
                  (selectedVault.pendingCandidateCount ?? 0) > 0) &&
                  h(
                    "span",
                    { className: "seal-small" },
                    t("vaultHasUnverifiedHint"),
                  ),
              )
            : h("p", { className: "seal-small" }, t("noVault")),
          h(
            "div",
            { className: "seal-stack-sm" },
            h("span", { className: "seal-small" }, t("workflowModeLabel")),
            h(
              "div",
              { className: "seal-mode-group", role: "radiogroup", "aria-label": t("workflowModeLabel") },
              ...(
                [
                  [
                    "outline_first",
                    t("workflowModeOutlineFirst"),
                    t("workflowModeOutlineFirstDesc"),
                  ],
                  [
                    "direct",
                    t("workflowModeDirect"),
                    t("workflowModeDirectDesc"),
                  ],
                ] as const
              ).map(([mode, title, desc]) =>
                h(
                  "button",
                  {
                    key: mode,
                    type: "button",
                    className: "seal-mode-option",
                    role: "radio",
                    "aria-checked": workflowMode === mode,
                    "aria-pressed": workflowMode === mode,
                    onClick: () => setWorkflowMode(mode),
                  },
                  h("strong", null, title),
                  h("span", { className: "seal-small" }, desc),
                ),
              ),
            ),
          ),
        ),
      ),
      h(
        "div",
        { className: "seal-row" },
        h(
          "button",
          {
            type: "submit",
            className: "seal-btn-primary",
            disabled: action.busy || !targets.length || !name || !deadline,
          },
          t("create"),
        ),
      ),
      actionStatus(action),
    );
  }

  function ProjectList(props: {
    overview: Overview;
    reload(): void;
    onGoStart(): void;
    onOpenOutline(projectId: string): void;
  }) {
    const action = useAction();
    const projectDelete = useInlineDelete();
    const sessions = React.useSyncExternalStore(
      (listener) => ctx.sessions.list.subscribe(listener),
      () => ctx.sessions.list.getSnapshot(),
    ) as any;
    const workspaces = React.useSyncExternalStore(
      (listener) => ctx.workspaces.list.subscribe(listener),
      () => ctx.workspaces.list.getSnapshot(),
    ) as any;
    const vaultNameById = new Map(
      props.overview.vaults.map((item) => [
        item.vaultId,
        item.name ?? item.vaultId,
      ]),
    );
    if (!props.overview.projects.length) {
      return h(
        "div",
        { className: "seal-empty-hero" },
        h("h2", null, t("noProjectsTitle")),
        h("p", { className: "seal-muted" }, t("noProjectsHint")),
        h(
          "button",
          {
            type: "button",
            className: "seal-btn-primary",
            onClick: props.onGoStart,
          },
          t("goToStart"),
        ),
      );
    }
    return h(
      "div",
      { className: "seal-stack" },
      ...props.overview.projects.map((project) => {
        const sessionId = project.binding?.sessionId;
        const archived =
          sessionId && workspaces.archivedSessionIds.includes(sessionId);
        const session = sessionId ? sessions.byId[sessionId] : undefined;
        const mismatch = session && session.cwd !== project.root;
        const available =
          sessionId &&
          sessions.ids.includes(sessionId) &&
          !archived &&
          !mismatch;
        const nonZeroCounts = project.counts
          ? Object.entries(project.counts).filter(([, count]) => count > 0)
          : [];
        const linkedVaultName = project.project?.vaultId
          ? (project.vaultName ??
            vaultNameById.get(project.project.vaultId) ??
            t("missingVault"))
          : t("noVaultMode");
        return h(
          "article",
          { key: project.id, className: "seal-card seal-stack-sm" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h("h3", null, project.project?.name ?? project.id),
            !project.error &&
              h(
                "span",
                {
                  className: `seal-badge ${nonZeroCounts.length === 0 ? "seal-badge-ok" : "seal-badge-warn"}`,
                },
                nonZeroCounts.length === 0
                  ? t("noIssues")
                  : `${nonZeroCounts.reduce((sum, [, count]) => sum + count, 0)} ${t("count")}`,
              ),
          ),
          project.error
            ? h(
                React.Fragment,
                null,
                h("p", { className: "seal-error" }, project.error),
                h(
                  "div",
                  { className: "seal-row" },
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-btn-danger seal-btn-sm",
                      disabled: action.busy || projectDelete.busy,
                      onClick: () => projectDelete.open(project.id),
                    },
                    t("deleteProject"),
                  ),
                ),
              )
            : h(
                React.Fragment,
                null,
                h(
                  "div",
                  { className: "seal-row" },
                  h(
                    "span",
                    { className: "seal-badge" },
                    `${t("deadline")} ${project.project!.deadline}`,
                  ),
                  h(
                    "span",
                    { className: "seal-badge" },
                    `${t("linkedVault")}: ${linkedVaultName}`,
                  ),
                  (project.outlineSummary?.kind !== "missing" ||
                    project.project?.workflowMode !== "direct") &&
                    (() => {
                      const meta = outlineStatusMeta(project.outlineSummary);
                      return h(
                        "span",
                        { className: meta.className },
                        meta.label,
                      );
                    })(),
                  ...nonZeroCounts.map(([code, count]) =>
                    h(
                      "span",
                      { key: code, className: "seal-badge seal-badge-warn" },
                      `${t(code as DictionaryKey)} ${count}`,
                    ),
                  ),
                ),
                archived &&
                  h("p", { className: "seal-muted" }, t("archived")),
                mismatch &&
                  h("p", { className: "seal-error" }, t("mismatch")),
                !session &&
                  sessions.phase === "ready" &&
                  h(
                    "p",
                    { className: "seal-muted" },
                    t("missingSession"),
                  ),
                (() => {
                  const hasExistingWork =
                    (project.project?.drafts?.length ?? 0) > 0 ||
                    project.outlineSummary?.kind === "value";
                  const showOutlineAction =
                    project.outlineSummary?.kind !== "missing" ||
                    project.project?.workflowMode !== "direct";
                  return h(
                    "div",
                    { className: "seal-row" },
                    h(
                      "button",
                      {
                        className:
                          available || hasExistingWork
                            ? "seal-btn-primary"
                            : "",
                        disabled:
                          action.busy ||
                          projectDelete.busy ||
                          sessions.phase !== "ready" ||
                          !!archived,
                        onClick: () =>
                          action.run(async () => {
                            if (available) await openReview(sessionId);
                            else {
                              await associate(
                                {
                                  ...project,
                                  vaultName:
                                    project.vaultName ??
                                    (project.project?.vaultId
                                      ? (vaultNameById.get(
                                          project.project.vaultId,
                                        ) ?? null)
                                      : null),
                                },
                                !hasExistingWork,
                              );
                              props.reload();
                            }
                          }),
                      },
                      available
                        ? t("continue")
                        : hasExistingWork
                          ? t("openWorkbench")
                          : t("newSession"),
                    ),
                    showOutlineAction &&
                      h(
                        "button",
                        {
                          type: "button",
                          className: "seal-btn-sm",
                          disabled: action.busy || projectDelete.busy,
                          onClick: () => props.onOpenOutline(project.id),
                        },
                        t("editOutline"),
                      ),
                    h(
                      "button",
                      {
                        type: "button",
                        className: "seal-btn-danger seal-btn-sm",
                        disabled: action.busy || projectDelete.busy,
                        onClick: () => projectDelete.open(project.id),
                      },
                      t("deleteProject"),
                    ),
                  );
                })(),
              ),
          renderDeleteConfirm({
            active: projectDelete.targetKey === project.id,
            prompt: `${t("deleteProjectPrompt")}${project.project?.name ? `（${project.project.name}）` : ""}`,
            busy: projectDelete.busy,
            error: projectDelete.error,
            onCancel: projectDelete.close,
            onConfirm: () =>
              void projectDelete.confirm(project.id, async () => {
                await api("delete_project", { projectId: project.id });
                if (sessionId) {
                  try {
                    sessionStorage.removeItem(`seal:buffers:${sessionId}`);
                    sessionStorage.removeItem(`seal:req-cover:${sessionId}`);
                  } catch {
                    /* Ignore storage errors. */
                  }
                }
                props.reload();
              }),
          }),
        );
      }),
      actionStatus(action),
    );
  }


  return { Start, ProjectList };
}
