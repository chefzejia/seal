import { clientStyle } from "../client-style.js";
import { resolveOutlinePrimaryAction } from "../../../workbench/outline.js";
import { formatProjectSubtitle, type RequirementRowView, type RequirementsViewModel } from "../../../workbench/requirements.js";
import { buildAiContinuationSummary, editBuffer, isSessionBusy, type EditBuffer, type ReviewItem } from "../../../workbench/review.js";
import { buildTypographySummary } from "../../../workbench/typography.js";
import type { ClientRuntime, DictionaryKey, OutlineGetResponse, ReviewState } from "./types.js";

/** Create sidebar session review, requirements, and quick outline views. */
export function createReviewViews(rt: ClientRuntime) {
  const {
    React,
    h,
    ctx,
    t,
    navigate,
    openGlobalOutlineEditor,
    outlineStatusMeta,
    api,
    useResource,
    useProjectAutoRefresh,
    useAction,
    actionStatus,
    resourceStatus,
    useBuffers,
    send,
  } = rt;

  function ReviewRow(props: {
    row: ReviewItem;
    review: ReviewState;
    sessionId: string;
    buffers: Record<string, EditBuffer>;
    setBuffers(
      value:
        | Record<string, EditBuffer>
        | ((
            previous: Record<string, EditBuffer>,
          ) => Record<string, EditBuffer>),
    ): void;
    reload(): void;
  }) {
    const { row, review } = props,
      action = useAction();
    const [editing, setEditing] = React.useState(
        () => !!props.buffers[row.key],
      ),
      [asking, setAsking] = React.useState(false),
      [request, setRequest] = React.useState(""),
      [reason, setReason] = React.useState("");
    const buffer = props.buffers[row.key];
    const execute = (kind: string) =>
      action.run(async () => {
        await api("act", {
          projectId: review.projectId,
          revision: review.revision,
          keys: [row.key],
          action: kind,
          reason,
        });
        props.reload();
      }, t("processed"));
    const beginEdit = () => {
      props.setBuffers((previous) => ({
        ...previous,
        [row.key]: editBuffer(
          previous[row.key],
          review.revision,
          row.value,
        ),
      }));
      setEditing(true);
    };
    return h(
      "article",
      { className: "seal-entry", "data-seal-item": row.key },
      h(
        "div",
        { className: "seal-small" },
        row.draft,
        row.address ? ` · ${row.address}` : "",
        row.title && row.title !== row.value ? ` · ${row.title}` : "",
        buffer && buffer.value !== buffer.original
          ? ` · ${t("edited")}`
          : "",
      ),
      row.before &&
        h(
          "div",
          null,
          h("span", { className: "seal-small" }, t("before")),
          h("pre", null, h("del", null, row.before)),
        ),
      row.value &&
        h(
          "div",
          null,
          h(
            "span",
            { className: "seal-small" },
            t(
              row.code === "C12" || row.code === "C14"
                ? "requirementContent"
                : "current",
            ),
          ),
          h("pre", null, row.value),
        ),
      row.reason && h("p", { className: "seal-muted" }, row.reason),
      row.actions.includes("review") &&
        row.code === "C02" &&
        h(
          "label",
          null,
          t("requestReason"),
          h("input", {
            value: reason,
            onChange: (event: any) => setReason(event.target.value),
          }),
        ),
      h(
        "div",
        { className: "seal-row" },
        row.actions.includes("confirm") &&
          h(
            "button",
            {
              disabled: action.busy,
              onClick: () =>
                execute(
                  row.actions.includes("accept")
                    ? "confirm_accept"
                    : "confirm",
                ),
            },
            t(row.actions.includes("accept") ? "combined" : "confirm"),
          ),
        row.actions.includes("accept") &&
          !row.actions.includes("confirm") &&
          h(
            "button",
            { disabled: action.busy, onClick: () => execute("accept") },
            t("accept"),
          ),
        row.actions.includes("review") &&
          h(
            "button",
            {
              disabled:
                action.busy || (row.code === "C02" && !reason.trim()),
              onClick: () => execute("review"),
            },
            t("acknowledge"),
          ),
        row.actions.includes("modify") &&
          h("button", { onClick: beginEdit }, t("modify")),
        row.code === "C17" &&
          h(
            "button",
            {
              type: "button",
              onClick: () =>
                openGlobalOutlineEditor(review.projectId, row.nodeId),
            },
            t("editOutline"),
          ),
        h(
          "button",
          {
            onClick: () => {
              if (!asking && !request.trim()) {
                if (row.code === "C17") {
                  setRequest(
                    `请按已确认大纲核对并补齐${row.title ? `「${row.title}」` : "该大纲项"}（${row.reason}），完成后重新运行 seal_check。`,
                  );
                } else if (row.code === "C12") {
                  setRequest(
                    `请核对要求 ${row.id}${row.value ? `（${row.value}）` : ""}：若草稿已有对应内容，请用 seal_requirements(action="patch") 回写响应位置；若尚未响应，请补写对应内容并回写响应位置，完成后重新运行 seal_check。`,
                  );
                } else if (row.code === "C14") {
                  setRequest(
                    `请核对要求 ${row.id} 的原文引文问题（${row.reason}），对照招标文件原文修正后重新运行 seal_check。`,
                  );
                }
              }
              setAsking((value) => !value);
            },
          },
          t(row.code === "C17" ? "outlineAiFixC17" : "ai"),
        ),
      ),
      editing &&
        buffer &&
        h(
          "div",
          { className: "seal-stack seal-divider" },
          h(
            "label",
            null,
            t("current"),
            h("textarea", {
              value: buffer.value,
              onChange: (event: any) =>
                props.setBuffers((previous) => ({
                  ...previous,
                  [row.key]: { ...buffer, value: event.target.value },
                })),
            }),
          ),
          buffer.baseRevision !== review.revision &&
            h(
              "div",
              { className: "seal-error" },
              t("conflict"),
              h(
                "button",
                {
                  onClick: () =>
                    props.setBuffers((previous) => ({
                      ...previous,
                      [row.key]: {
                        ...buffer,
                        baseRevision: review.revision,
                      },
                    })),
                },
                t("recheck"),
              ),
            ),
          h(
            "div",
            { className: "seal-row" },
            h(
              "button",
              {
                disabled:
                  action.busy || buffer.baseRevision !== review.revision,
                onClick: () =>
                  action.run(async () => {
                    await api("act", {
                      projectId: review.projectId,
                      revision: buffer.baseRevision,
                      keys: [row.key],
                      action: "modify",
                      value: buffer.value,
                    });
                    props.setBuffers((previous) => {
                      const next = { ...previous };
                      delete next[row.key];
                      return next;
                    });
                    setEditing(false);
                    props.reload();
                  }, t("processed")),
              },
              t("save"),
            ),
            h(
              "button",
              { onClick: () => setEditing(false) },
              t("cancel"),
            ),
          ),
        ),
        asking &&
          h(rt.InlineAiAskForm, {
            value: request,
            onChange: setRequest,
            busy: action.busy,
            onSubmit: () =>
              action.run(async () => {
                await send(
                  props.sessionId,
                  `${row.draft} · ${row.address || row.id}\n${row.reason}\n${t("current")}：${row.value}\n${request}`,
                );
                setRequest("");
                setAsking(false);
              }, t("sent")),
          }),
      actionStatus(action),
    );
  }

  function RequirementCard(props: {
    row: RequirementRowView;
    projectId: string;
    revision: string;
    drafts: string[];
    sessionId: string;
    coverDrafts: Record<string, { draft: string; address: string }>;
    setCoverDrafts(
      updater: (
        previous: Record<string, { draft: string; address: string }>,
      ) => Record<string, { draft: string; address: string }>,
    ): void;
    reload(): void;
  }) {
    const { row } = props;
    const action = useAction();
    const [asking, setAsking] = React.useState(false);
    const [request, setRequest] = React.useState("");
    const saved = props.coverDrafts[row.id];
    const preferredDraft =
      saved?.draft ?? row.coverage.draft ?? row.responses[0]?.draft;
    const selectedDraft =
      preferredDraft && props.drafts.includes(preferredDraft)
        ? preferredDraft
        : (props.drafts[0] ?? "");
    const selectedAddress =
      saved?.address ??
      row.coverage.address ??
      row.responses[0]?.address ??
      "";
    const updateInput = (patch: Partial<{ draft: string; address: string }>) =>
      props.setCoverDrafts((previous) => ({
        ...previous,
        [row.id]: {
          draft: patch.draft ?? selectedDraft,
          address: patch.address ?? selectedAddress,
        },
      }));
    return h(
      "article",
      { className: "seal-entry", "data-seal-requirement": row.id },
      h(
        "div",
        { className: "seal-row" },
        h("strong", null, row.id),
        h("span", { className: "seal-badge" }, row.kind),
        h(
          "span",
          { className: "seal-badge" },
          t(row.mustRespond ? "mustRespond" : "optionalRespond"),
        ),
        row.points !== undefined &&
          h(
            "span",
            { className: "seal-small" },
            `${t("points")} ${row.points}`,
          ),
      ),
      h(
        "div",
        { className: "seal-row" },
        h(
          "span",
          {
            className: `seal-badge ${row.c14Issues.length ? "seal-badge-error" : "seal-badge-ok"}`,
          },
          row.c14Issues.length ? t("quoteFail") : t("quoteOk"),
        ),
        row.coverage.status === "covered" &&
          h(
            "span",
            { className: "seal-badge seal-badge-ok" },
            `${t("coverageCovered")}（${row.coverage.draft} · ${row.coverage.address}）`,
          ),
        row.coverage.status === "expired" &&
          h(
            "span",
            { className: "seal-badge seal-badge-error" },
            t("coverageExpired"),
          ),
        row.c12Issues.length > 0
          ? h(
              "span",
              { className: "seal-badge seal-badge-error" },
              `${t("coverageGap")}：${row.c12Issues.join("；")}`,
            )
          : row.mustRespond && row.coverage.status !== "covered"
            ? h(
                "span",
                { className: "seal-badge seal-badge-ok" },
                t("coverageOk"),
              )
            : null,
      ),
      h("p", null, row.text),
      h(
        "div",
        { className: "seal-small" },
        `${t("quote")} · ${row.source.file} · ${row.source.address}`,
      ),
      h("pre", null, row.quote),
      ...row.c14Issues.map((issue, index) =>
        h("p", { key: index, className: "seal-error" }, issue),
      ),
      h(
        "div",
        { className: "seal-small" },
        `${t("responses")}：`,
        row.responses.length
          ? row.responses
              .map((response) => `${response.draft} · ${response.address}`)
              .join("；")
          : t("noResponses"),
      ),
      row.evidence &&
        row.evidence.length > 0 &&
        h(
          "div",
          { className: "seal-small" },
          `${t("evidence")}：${row.evidence.join("、")}`,
        ),
      props.drafts.length === 0
        ? h("p", { className: "seal-small" }, t("needDraftForCover"))
        : h(
            "div",
            { className: "seal-stack" },
            h(
              "div",
              { className: "seal-row" },
              h(
                "select",
                {
                  "aria-label": t("coverageDraft"),
                  value: selectedDraft,
                  onChange: (event: any) =>
                    updateInput({ draft: event.target.value }),
                },
                ...props.drafts.map((draft) =>
                  h("option", { key: draft, value: draft }, draft),
                ),
              ),
              h("input", {
                "aria-label": t("coverageAddress"),
                placeholder: t("coverageAddressHint"),
                value: selectedAddress,
                onChange: (event: any) =>
                  updateInput({ address: event.target.value }),
              }),
            ),
            h(
              "div",
              { className: "seal-row" },
              h(
                "button",
                {
                  disabled:
                    action.busy ||
                    !selectedDraft ||
                    !selectedAddress.trim(),
                  onClick: () =>
                    action.run(async () => {
                      await api("cover", {
                        projectId: props.projectId,
                        expectedRevision: props.revision,
                        id: row.id,
                        draft: selectedDraft,
                        address: selectedAddress.trim(),
                      });
                      props.setCoverDrafts((previous) => {
                        const next = { ...previous };
                        delete next[row.id];
                        return next;
                      });
                      props.reload();
                    }, t("processed")),
                },
                t("markCovered"),
              ),
              h(
                "button",
                { onClick: () => setAsking((value) => !value) },
                t("ai"),
              ),
            ),
          ),
      props.drafts.length === 0 &&
        h(
          "div",
          { className: "seal-row" },
          h(
            "button",
            { onClick: () => setAsking((value) => !value) },
            t("ai"),
          ),
        ),
        asking &&
          h(rt.InlineAiAskForm, {
            value: request,
            onChange: setRequest,
            busy: action.busy,
            onSubmit: () =>
              action.run(async () => {
                await send(
                  props.sessionId,
                  `${row.id} · ${row.kind}\n${row.text}\n${t("quote")}：${row.source.file} · ${row.source.address}\n${request}`,
                );
                setRequest("");
                setAsking(false);
              }, t("sent")),
          }),
      actionStatus(action),
    );
  }

  function RequirementsTab(props: {
    projectId: string;
    reviewRevision: string;
    sessionId: string;
    reloadReview(): void;
  }) {
    const [offset, setOffset] = React.useState(0);
    const storageKey = `seal:req-cover:${props.sessionId}`;
    const readStored = (): Record<
      string,
      { draft: string; address: string }
    > => {
      try {
        return JSON.parse(sessionStorage.getItem(storageKey) ?? "{}");
      } catch {
        return {};
      }
    };
    const [coverState, setCoverState] = React.useState(() => ({
      key: storageKey,
      values: readStored(),
    }));
    React.useEffect(() => {
      setCoverState((previous) =>
        previous.key === storageKey
          ? previous
          : { key: storageKey, values: readStored() },
      );
    }, [storageKey]);
    const coverDrafts =
      coverState.key === storageKey ? coverState.values : readStored();
    const setCoverDrafts = (
      updater: (
        previous: Record<string, { draft: string; address: string }>,
      ) => Record<string, { draft: string; address: string }>,
    ) => {
      const next = updater(coverDrafts);
      try {
        sessionStorage.setItem(storageKey, JSON.stringify(next));
      } catch {
        /* Ignore storage quota errors while retaining in-memory input. */
      }
      setCoverState({ key: storageKey, values: next });
    };
    const resource = useResource<
      RequirementsViewModel & { kind: string; revision?: string }
    >(
      (signal) =>
        api(
          "requirements",
          { projectId: props.projectId, offset, limit: 25 },
          signal,
        ),
      [props.projectId, offset, props.reviewRevision],
    );
    if (resource.state.kind !== "value") return resourceStatus(resource);
    const data = resource.state.value;
    if (data.kind === "missing")
      return h("p", { className: "seal-muted" }, t("requirementsMissing"));
    if (data.kind === "error")
      return h(
        "div",
        { role: "alert", className: "seal-error" },
        h("p", null, data.reason),
        h("button", { onClick: resource.reload }, t("retry")),
      );
    return h(
      "div",
      { className: "seal-stack" },
      h(
        "p",
        { className: "seal-small" },
        `${t("total")} ${data.summary.total} · ${t("mustRespond")} ${data.summary.mustRespond} · ${t("coverageGap")} ${data.summary.c12Gaps} · ${t("quoteFail")} ${data.summary.c14Errors} · ${t("coveredCount")} ${data.summary.covered}`,
      ),
      !data.items.length &&
        h("p", { className: "seal-muted" }, t("empty")),
      ...data.items.map((row) =>
        h(RequirementCard, {
          key: row.id,
          row,
          projectId: props.projectId,
          revision: data.revision ?? props.reviewRevision,
          drafts: data.drafts,
          sessionId: props.sessionId,
          coverDrafts,
          setCoverDrafts,
          reload: () => {
            resource.reload();
            props.reloadReview();
          },
        }),
      ),
      h(
        "div",
        { className: "seal-row" },
        h(
          "button",
          {
            disabled: offset === 0,
            onClick: () => setOffset((value) => Math.max(0, value - 25)),
          },
          t("previous"),
        ),
        h(
          "span",
          { className: "seal-small" },
          `${Math.floor(offset / 25) + 1}`,
        ),
        h(
          "button",
          {
            disabled: data.nextOffset === null,
            onClick: () => setOffset(data.nextOffset!),
          },
          t("next"),
        ),
      ),
    );
  }

  function OutlineQuickTab(props: {
    projectId: string;
    reviewRevision: string;
    hasDrafts: boolean;
    sessionId: string;
    dirty: boolean;
    reloadReview(): void;
  }) {
    const action = useAction();
    const [confirmMissing, setConfirmMissing] = React.useState(false);
    const resource = useResource<OutlineGetResponse>(
      (signal) =>
        api("outline_get", { projectId: props.projectId }, signal),
      [props.projectId, props.reviewRevision],
    );
    React.useEffect(() => {
      setConfirmMissing(false);
    }, [props.projectId, props.reviewRevision]);
    if (resource.state.kind !== "value") return resourceStatus(resource);
    const data = resource.state.value;
    if ("kind" in data && data.kind === "not_project") {
      return h("p", { className: "seal-muted" }, t("noProject"));
    }
    const payload = data as Extract<
      OutlineGetResponse,
      { projectKind: "project" }
    >;
    const view = payload.view;
    const summaryMeta = outlineStatusMeta({
      kind: payload.outline.kind,
      confirmationStatus: view.confirmationStatus,
      confirmedAt: view.confirmedAt,
      ...view.summary,
    });
    const primaryAction = resolveOutlinePrimaryAction({
      kind: view.kind,
      includedNodes: view.summary.includedNodes,
      confirmationStatus: view.confirmationStatus,
      hasDrafts: props.hasDrafts,
      surface: "quick_tab",
    });
    const executeConfirm = () =>
      action.run(async () => {
        const res = await api<{
          confirmed: boolean;
          digest: string;
          confirmedAt: string;
          prompt: string;
        }>("outline_confirm", {
          projectId: props.projectId,
          expectedRevision: payload.revision,
        });
        setConfirmMissing(false);
        await send(props.sessionId, res.prompt);
        resource.reload();
        props.reloadReview();
      }, t("sent"));

    if (view.kind === "missing") {
      return h(
        "div",
        { className: "seal-stack" },
        h("p", { className: "seal-muted" }, t("outlineNoOutlineYet")),
        h(
          "div",
          { className: "seal-row" },
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              onClick: () => {
                if (!props.dirty || window.confirm(t("leave"))) {
                  openGlobalOutlineEditor(props.projectId);
                }
              },
            },
            t("outlineOpenFull"),
          ),
        ),
      );
    }

    if (view.kind === "error") {
      return h(
        "div",
        { className: "seal-stack" },
        h("p", { className: "seal-error", role: "alert" }, view.reason),
        h(
          "button",
          {
            type: "button",
            className: "seal-btn-sm",
            onClick: () => {
              if (!props.dirty || window.confirm(t("leave"))) {
                openGlobalOutlineEditor(props.projectId);
              }
            },
          },
          t("outlineOpenFull"),
        ),
      );
    }

    return h(
      "div",
      { className: "seal-stack" },
      h(
        "div",
        { className: "seal-row seal-between" },
        h("span", { className: summaryMeta.className }, summaryMeta.label),
        h(
          "span",
          { className: "seal-small" },
          `${view.summary.volumeCount} ${t("outlineVolumes")}`,
        ),
      ),
      h(
        "div",
        { className: "seal-row" },
        h(
          "span",
          { className: "seal-badge" },
          `${t("outlineStatsNodes")} ${view.summary.includedNodes}`,
        ),
        h(
          "span",
          {
            className: `seal-badge ${view.summary.missingMaterials > 0 ? "seal-badge-warn" : "seal-badge-ok"}`,
          },
          `${t("outlineStatsMissing")} ${view.summary.missingMaterials}`,
        ),
        h(
          "span",
          {
            className: `seal-badge ${view.summary.uncoveredRequirements > 0 ? "seal-badge-warn" : "seal-badge-ok"}`,
          },
          `${t("outlineStatsUncovered")} ${view.summary.uncoveredRequirements}`,
        ),
        (() => {
          const unhandledMandatory = view.mandatoryKb.filter(
            (item) => item.status === "missing" || item.status === "ineligible",
          ).length;
          return unhandledMandatory > 0
            ? h(
                "span",
                { className: "seal-badge seal-badge-warn" },
                `${t("mandatoryKbUnhandledCount")} ${unhandledMandatory}`,
              )
            : null;
        })(),
      ),
      h(
        "div",
        { className: "seal-outline-compact-tree" },
        ...view.rows.map((row) =>
          h(
            "div",
            {
              key: row.id,
              className: `seal-outline-compact-row${row.included ? "" : " seal-outline-row-excluded"}`,
              style: { paddingLeft: `${8 + row.depth * 14}px` },
            },
            h(
              "span",
              {
                className: "seal-small",
                style: {
                  color: row.included
                    ? "var(--dsw-alias-label-primary)"
                    : "var(--dsw-alias-label-tertiary)",
                  textDecoration: row.included ? "none" : "line-through",
                  flex: "1 1 0",
                },
              },
              `${row.number ? `${row.number} ` : ""}${row.title}`,
            ),
            h(
              "div",
              { className: "seal-row" },
              row.included &&
                row.resolvedMaterialStatus === "missing" &&
                h(
                  "span",
                  { className: "seal-badge seal-badge-warn" },
                  t("outlineMatMissing"),
                ),
              row.included &&
                row.resolvedMaterialStatus === "needs_review" &&
                h(
                  "span",
                  { className: "seal-badge seal-badge-warn" },
                  t("outlineMatNeedsReview"),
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
            type: "button",
            className: "seal-btn-sm",
            disabled: action.busy,
            onClick: () => {
              if (!props.dirty || window.confirm(t("leave"))) {
                openGlobalOutlineEditor(props.projectId);
              }
            },
          },
          t("outlineOpenFull"),
        ),
        primaryAction &&
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-primary seal-btn-sm",
              disabled: action.busy || props.dirty,
              onClick: () => {
                if (
                  primaryAction.warnMissingMaterials &&
                  view.summary.missingMaterials > 0
                ) {
                  setConfirmMissing(true);
                } else {
                  void executeConfirm();
                }
              },
            },
            t(
              primaryAction.mode === "reconfirm"
                ? "outlineReconfirm"
                : primaryAction.mode === "start_draft"
                  ? "outlineStartDraft"
                  : "outlineConfirmStart",
            ),
          ),
      ),
        confirmMissing &&
          h(rt.OutlineConfirmMissingBanner, {
            missingCount: view.summary.missingMaterials,
            busy: action.busy,
            onConfirmAnyway: () => void executeConfirm(),
            extraAction: {
              label: t("outlineGoUpload"),
              onClick: () => {
                setConfirmMissing(false);
                if (!props.dirty || window.confirm(t("leave"))) {
                  openGlobalOutlineEditor(props.projectId);
                }
              },
            },
            onCancel: () => setConfirmMissing(false),
          }),
      actionStatus(action),
    );
  }

  function ReviewPanel(props: { sealSessionId: string }) {
    const sessionId = props.sealSessionId;
    const sessions = React.useSyncExternalStore(
      (listener) => ctx.sessions.list.subscribe(listener),
      () => ctx.sessions.list.getSnapshot(),
    ) as any;
    const sessionEntry = sessions.byId[sessionId];
    const cwd = sessionEntry?.cwd;
    const sessionSignal = sessionEntry
      ? JSON.stringify([
          sessionEntry.status ?? null,
          sessionEntry.running ?? null,
          sessionEntry.busy ?? null,
          sessionEntry.updatedAt ?? null,
          sessionEntry.lastActivityAt ?? null,
        ])
      : "";
    const [pages, setPages] = React.useState<Record<string, number>>({}),
      [sections, setSections] = React.useState<Record<string, string>>({}),
      [tab, setTab] = React.useState("review");
    const autoSelectedRef = React.useRef<string | null>(null);
    const resource = useResource<ReviewState>(
      (signal) => api("review", { cwd, pages, sections }, signal),
      [cwd, JSON.stringify(pages), JSON.stringify(sections)],
    );
    const { buffers, setBuffers, dirty } = useBuffers(
        `seal:buffers:${sessionId}`,
      ),
      action = useAction(),
      continueAction = useAction();
    const [volume, setVolume] = React.useState(""),
      [preview, setPreview] = React.useState<{
        revision: string;
        pages: Array<{ page: number; file: string }>;
      } | null>(null);
    const review =
      resource.state.kind === "value" ? resource.state.value : null;
    const sessionBusy = isSessionBusy(sessionEntry);
    const aiContinuation =
      review?.kind === "project"
        ? buildAiContinuationSummary(
            review.blockingCounts,
            review.project.drafts.length,
            {
              C02: t("C02"),
              C11: t("C11"),
              C12: t("C12"),
              C13: t("C13"),
              C14: t("C14"),
              C16: t("C16"),
              C17: t("C17"),
            },
          )
        : null;
    useProjectAutoRefresh({
      enabled: !dirty && Boolean(cwd),
      cwd,
      initialStamp:
        review?.kind === "project" ? review.projectStamp : undefined,
      sessionSignal,
      onChange: resource.reload,
    });
    React.useEffect(() => {
      if (
        review?.kind === "project" &&
        review.project.workflowMode !== "direct" &&
        review.project.drafts.length === 0 &&
        review.outlineSummary?.kind === "value" &&
        autoSelectedRef.current !== review.projectId
      ) {
        autoSelectedRef.current = review.projectId;
        setTab("outline");
      }
    }, [review]);
    React.useEffect(() => {
      if (
        review?.kind === "project" &&
        !review.project.drafts.includes(volume)
      )
        setVolume(review.project.drafts[0] ?? "");
    }, [review, volume]);
    React.useEffect(() => {
      if (review?.kind !== "project") return;
      setSections((previous) => {
        let changed = false;
        const next: Record<string, string> = {};
        for (const [groupId, sectionKey] of Object.entries(previous)) {
          const group = review.groups.find((item) => item.id === groupId);
          if (group && group.activeSection === sectionKey) {
            next[groupId] = sectionKey;
          } else {
            changed = true;
          }
        }
        return changed ? next : previous;
      });
    }, [review]);
    const goGlobal = () => {
      if (!dirty || window.confirm(t("leave")))
        ctx.layout.selectPanel(rt.panelId);
    };
    const link = (draft: string, final = false) =>
      `/api/seal/file?${new URLSearchParams({ projectId: review!.projectId, draft, ...(final ? { final: "true" } : {}) })}`;
    return h(
      "section",
      { className: "seal-ui seal-panel" },
      h("style", null, clientStyle),
      h(
        "div",
        { className: "seal-header" },
        h(
          "div",
          { className: "seal-brand" },
          h("h1", null, t("panel")),
        ),
        h(
          "button",
          { className: "seal-btn-sm", onClick: resource.reload },
          t("refresh"),
        ),
      ),
      dirty &&
        h("p", { className: "seal-notice", role: "status" }, t("dirty")),
      resourceStatus(resource),
      review?.kind === "not_project" &&
        h(
          "div",
          { className: "seal-card seal-stack" },
          h("p", { className: "seal-muted" }, t("noProject")),
          h(
            "button",
            { className: "seal-btn-primary", onClick: goGlobal },
            t("openGlobal"),
          ),
        ),
      review?.kind === "project" &&
        h(
          React.Fragment,
          null,
          h("h2", null, review.project.name),
          h(
            "p",
            { className: "seal-small" },
            formatProjectSubtitle({
              deadline: review.project.deadline,
              vaultId: review.project.vaultId,
              vaultName: review.vaultName,
              noVaultLabel: t("noVaultMode"),
              missingVaultLabel: t("missingVault"),
            }),
          ),
          review.project.workflowMode !== "direct" &&
            review.project.drafts.length === 0 &&
            h(
              "div",
              {
                className:
                  review.outlineSummary?.confirmationStatus === "stale"
                    ? "seal-callout seal-callout-warn"
                    : "seal-callout",
                style: { marginBottom: 10 },
              },
              h(
                "div",
                { className: "seal-callout-body" },
                h(
                  "strong",
                  { className: "seal-small" },
                  outlineStatusMeta(review.outlineSummary).label,
                ),
                h(
                  "span",
                  { className: "seal-small" },
                  review.outlineSummary?.kind === "missing"
                    ? t("outlineGuidePending")
                    : review.outlineSummary?.confirmationStatus ===
                        "confirmed"
                      ? t("outlineGuideConfirmed")
                      : review.outlineSummary?.confirmationStatus ===
                          "stale"
                        ? t("outlineGuideStale")
                        : t("outlineGuideReady"),
                ),
              ),
              review.outlineSummary?.kind === "value" &&
                h(
                  "button",
                  {
                    type: "button",
                    className: "seal-btn-sm",
                    onClick: () => {
                      if (tab !== "outline") setTab("outline");
                      else if (!dirty || window.confirm(t("leave"))) {
                        openGlobalOutlineEditor(review.projectId);
                      }
                    },
                  },
                  tab === "outline"
                    ? t("outlineOpenFull")
                    : t("outlineTab"),
                ),
            ),
          !(
            review.project.workflowMode !== "direct" &&
            review.project.drafts.length === 0
          ) &&
            h(
              "div",
              { className: "seal-banner" },
            h(
              "div",
              { className: "seal-row seal-between" },
              h(
                "span",
                {
                  className: `seal-badge ${review.ready ? "seal-badge-ok" : "seal-badge-warn"}`,
                },
                t(review.ready ? "ready" : "blocked"),
              ),
              h(
                "button",
                {
                  className: "seal-btn-primary seal-btn-sm",
                  disabled: !review.ready || action.busy || dirty,
                  onClick: () =>
                    action.run(async () => {
                      await api("finalize", {
                        projectId: review.projectId,
                        revision: review.revision,
                      });
                      resource.reload();
                    }, t("processed")),
                },
                t("export"),
              ),
            ),
            !review.project.drafts.length &&
              h("p", { className: "seal-small" }, t("noDrafts")),
            Object.values(review.blockingCounts).some((count) => count > 0) &&
              h(
                "div",
                { className: "seal-row" },
                ...Object.entries(review.blockingCounts)
                  .filter(([, count]) => count > 0)
                  .map(([code, count]) =>
                    h(
                      "span",
                      {
                        key: code,
                        className: "seal-badge seal-badge-warn",
                      },
                      `${t(code as DictionaryKey)} ${count}`,
                    ),
                  ),
              ),
            ...review.limitations.map((limitation, index) =>
              h("p", { key: index, className: "seal-error" }, limitation),
            ),
            review.exported &&
              h(
                "p",
                { className: "seal-small" },
                t(review.exported.stale ? "stale" : "currentFinal"),
              ),
          ),
          review.project.drafts.length > 0 &&
            aiContinuation !== null &&
            !sessionBusy &&
            Boolean(sessionId) &&
            h(
              "div",
              {
                className: "seal-callout seal-callout-warn",
                style: { marginTop: 8, marginBottom: 8 },
              },
              h(
                "div",
                { className: "seal-callout-body" },
                h(
                  "span",
                  { className: "seal-small" },
                  `${t("aiContinueTitle")}（${aiContinuation.items.map((x) => `${t(x.code)} ${x.count}`).join("、")}）`,
                ),
              ),
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-primary seal-btn-sm",
                  disabled: continueAction.busy || dirty,
                  onClick: () =>
                    continueAction.run(
                      () => send(sessionId, aiContinuation.prompt),
                      t("aiContinueSent"),
                    ),
                },
                t("aiContinueButton"),
              ),
            ),
          actionStatus(continueAction),
          h(
            "div",
            { className: "seal-row seal-divider" },
            ...review.project.drafts.map((draft) =>
              h(
                "a",
                {
                  key: draft,
                  className: "seal-link",
                  href: link(draft),
                  download: `${draft}.docx`,
                },
                `${t("downloadDraft")} · ${draft}`,
              ),
            ),
          ),
          review.exported &&
            !review.exported.stale &&
            h(
              "div",
              { className: "seal-row" },
              ...review.exported.files.map((draft) =>
                h(
                  "a",
                  {
                    key: draft,
                    className: "seal-link",
                    href: link(draft, true),
                    download: `${draft}.docx`,
                  },
                  `${t("downloadFinal")} · ${draft}`,
                ),
              ),
            ),
          (() => {
            const typographyState = review.typography;
            if (!typographyState || typographyState.kind === "missing") {
              return null;
            }
            const uiLocale = t("localeCode") === "en" ? "en" : "zh";
            const summary = buildTypographySummary(
              typographyState,
              uiLocale,
            );
            if (summary.status === "missing") return null;
            return h(
              "div",
              { className: "seal-banner" },
              h(
                "div",
                { className: "seal-row seal-between" },
                h(
                  "div",
                  { className: "seal-row" },
                  h(
                    "strong",
                    { className: "seal-small" },
                    t("typographyTitle"),
                  ),
                  h(
                    "span",
                    {
                      className: `seal-badge ${summary.status === "error" ? "seal-badge-error" : "seal-badge-info"}`,
                    },
                    summary.status === "error"
                      ? t("typographyError")
                      : t("typographyConfigured"),
                  ),
                ),
                h(
                  "button",
                  {
                    type: "button",
                    className: "seal-btn-sm",
                    disabled: action.busy || dirty,
                    onClick: () =>
                      action.run(async () => {
                        await api("typography_clear", {
                          projectId: review.projectId,
                          revision: review.revision,
                        });
                        resource.reload();
                      }, t("typographyCleared")),
                  },
                  t("typographyClear"),
                ),
              ),
              summary.status === "error" &&
                summary.error &&
                h("p", { className: "seal-error" }, summary.error),
              summary.badges.length > 0 &&
                h(
                  "div",
                  { className: "seal-section-bar" },
                  ...summary.badges.map((badge, index) =>
                    h(
                      "span",
                      {
                        key: `${index}-${badge}`,
                        className: "seal-badge",
                      },
                      badge,
                    ),
                  ),
                ),
              summary.status === "configured" &&
                h(
                  "details",
                  null,
                  h(
                    "summary",
                    { className: "seal-small" },
                    t("typographyDetailToggle"),
                  ),
                  summary.rows.length > 0 &&
                    h(
                      "dl",
                      { className: "seal-fields seal-small" },
                      ...summary.rows.flatMap((row) => [
                        h("dt", { key: `${row.key}-l` }, row.label),
                        h("dd", { key: `${row.key}-v` }, row.value),
                      ]),
                    ),
                  summary.sourceNote &&
                    h(
                      "p",
                      { className: "seal-small seal-muted" },
                      summary.sourceNote,
                    ),
                  h(
                    "p",
                    { className: "seal-small seal-muted" },
                    t("typographyScopeHint"),
                  ),
                ),
            );
          })(),
          h(
            "nav",
            { className: "seal-tabs" },
            ...[
              ["outline", t("outlineTab")],
              ["review", t("review")],
              ["requirements", t("requirements")],
              ["preview", t("preview")],
            ].map(([key, label]) =>
              h(
                "button",
                {
                  key,
                  "aria-selected": tab === key,
                  onClick: () => navigate(() => setTab(key)),
                },
                label,
              ),
            ),
          ),
          tab === "outline" &&
            h(OutlineQuickTab, {
              projectId: review.projectId,
              reviewRevision: review.revision,
              hasDrafts: review.project.drafts.length > 0,
              sessionId,
              dirty,
              reloadReview: resource.reload,
            }),
          tab === "review" &&
            h(
              "div",
              null,
              !review.groups.length &&
                h("p", { className: "seal-muted" }, t("noIssues")),
              ...review.groups.map((group) => {
                const selectSection = (sectionKey: string | null) => {
                  setPages((previous) => ({
                    ...previous,
                    [group.id]: 0,
                  }));
                  setSections((previous) => {
                    const next = { ...previous };
                    if (sectionKey === null) delete next[group.id];
                    else next[group.id] = sectionKey;
                    return next;
                  });
                };
                const runBatch = (
                  batchAction: "confirm" | "accept" | "review",
                  section: string | null,
                ) =>
                  action.run(async () => {
                    await api("act", {
                      projectId: review.projectId,
                      revision: review.revision,
                      group: group.id,
                      ...(section === null ? {} : { section }),
                      action: batchAction,
                    });
                    if (section !== null) {
                      setPages((previous) => ({
                        ...previous,
                        [group.id]: 0,
                      }));
                      setSections((previous) => {
                        const next = { ...previous };
                        delete next[group.id];
                        return next;
                      });
                    }
                    resource.reload();
                  });
                const totalCount = group.totalCount ?? group.count;
                return h(
                  "details",
                  { key: group.id, open: true },
                  h(
                    "summary",
                    null,
                    group.id.startsWith("pending:")
                      ? group.id.slice(8)
                      : t(group.id as DictionaryKey),
                    group.activeSection
                      ? ` · ${group.count}/${totalCount}`
                      : ` · ${group.count}`,
                  ),
                  group.sections.length > 1 &&
                    h(
                      "div",
                      {
                        className: "seal-section-bar",
                        role: "group",
                      },
                      h(
                        "button",
                        {
                          type: "button",
                          className: "seal-section-chip",
                          "aria-pressed": group.activeSection === null,
                          onClick: () => selectSection(null),
                        },
                        `${t("allSections")} (${totalCount})`,
                      ),
                      ...group.sections.map((sec) =>
                        h(
                          "button",
                          {
                            key: sec.key,
                            type: "button",
                            className: "seal-section-chip",
                            title: sec.label,
                            "aria-pressed":
                              group.activeSection === sec.key,
                            onClick: () => selectSection(sec.key),
                          },
                          h(
                            "span",
                            { className: "seal-section-chip-label" },
                            sec.label,
                          ),
                          h("span", null, `(${sec.count})`),
                        ),
                      ),
                    ),
                  h(
                    "div",
                    { className: "seal-row" },
                    group.id.startsWith("pending:") &&
                      h(
                        "button",
                        {
                          disabled: action.busy,
                          onClick: () => runBatch("confirm", null),
                        },
                        t("allConfirm"),
                      ),
                    group.id.startsWith("pending:") &&
                      group.activeSection &&
                      h(
                        "button",
                        {
                          disabled: action.busy,
                          onClick: () =>
                            runBatch("confirm", group.activeSection),
                        },
                        `${t("sectionConfirm")} (${group.count})`,
                      ),
                    group.id === "bracketText" &&
                      h(
                        "button",
                        {
                          disabled: action.busy,
                          onClick: () => runBatch("accept", null),
                        },
                        t("allAccept"),
                      ),
                    group.id === "bracketText" &&
                      group.activeSection &&
                      h(
                        "button",
                        {
                          disabled: action.busy,
                          onClick: () =>
                            runBatch("accept", group.activeSection),
                        },
                        `${t("sectionAccept")} (${group.count})`,
                      ),
                    group.id === "C03" &&
                      h(
                        "button",
                        {
                          disabled: action.busy,
                          onClick: () => runBatch("review", null),
                        },
                        t("allReview"),
                      ),
                    group.id === "C03" &&
                      group.activeSection &&
                      h(
                        "button",
                        {
                          disabled: action.busy,
                          onClick: () =>
                            runBatch("review", group.activeSection),
                        },
                        `${t("sectionReview")} (${group.count})`,
                      ),
                  ),
                  ...group.items.map((row) =>
                    h(ReviewRow, {
                      key: row.key,
                      row,
                      review,
                      sessionId,
                      buffers,
                      setBuffers,
                      reload: resource.reload,
                    }),
                  ),
                  h(
                    "div",
                    { className: "seal-row" },
                    h(
                      "button",
                      {
                        disabled: group.page === 0,
                        onClick: () =>
                          setPages((previous) => ({
                            ...previous,
                            [group.id]: group.page - 1,
                          })),
                      },
                      t("previous"),
                    ),
                    h(
                      "span",
                      { className: "seal-small" },
                      group.page + 1,
                    ),
                    h(
                      "button",
                      {
                        disabled: group.nextPage === null,
                        onClick: () =>
                          setPages((previous) => ({
                            ...previous,
                            [group.id]: group.nextPage!,
                          })),
                      },
                      t("next"),
                    ),
                  ),
                );
              }),
            ),
          tab === "requirements" &&
            h(RequirementsTab, {
              projectId: review.projectId,
              reviewRevision: review.revision,
              sessionId,
              reloadReview: resource.reload,
            }),
          tab === "preview" &&
            h(
              "div",
              { className: "seal-stack" },
              h(
                "select",
                {
                  value: volume,
                  onChange: (event: any) => {
                    setVolume(event.target.value);
                    setPreview(null);
                  },
                  "aria-label": t("preview"),
                },
                ...review.project.drafts.map((draft) =>
                  h("option", { key: draft, value: draft }, draft),
                ),
              ),
              h(
                "button",
                {
                  disabled: !volume || action.busy,
                  onClick: () =>
                    action.run(async () => {
                      setPreview(
                        await api("preview", {
                          projectId: review.projectId,
                          draft: volume,
                        }),
                      );
                    }),
                },
                t("render"),
              ),
              preview &&
                preview.revision !== review.revision &&
                h("p", { className: "seal-notice" }, t("stale")),
              preview?.revision === review.revision &&
                preview.pages.map((page) =>
                  h("img", {
                    key: page.file,
                    className: "seal-preview",
                    loading: "lazy",
                    alt: `${volume} · ${page.page}`,
                    src: `/api/seal/file?${new URLSearchParams({ projectId: review.projectId, preview: page.file })}`,
                  }),
                ),
            ),
          actionStatus(action),
        ),
    );
  }


  return { ReviewPanel };
}
