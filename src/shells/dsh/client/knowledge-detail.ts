import { zh } from "../client-locale.js";
import { entryPolicy, isSubjectReady, kbFieldLabel } from "../../../workbench/knowledge.js";
import { editBuffer } from "../../../workbench/review.js";
import type { ClientRuntime, DictionaryKey } from "./types.js";

/** Create KnowledgeDetail drawer/inspector view bound to the shared runtime. */
export function createKnowledgeDetail(
  rt: ClientRuntime,
  deps: { MarkdownReadableView: (props: { text: string }) => any },
) {
  const {
    React,
    h,
    t,
    hasStoredEdits,
    api,
    useAction,
    actionStatus,
    useInlineDelete,
    renderDeleteConfirm,
    useBuffers,
  } = rt;
  const { MarkdownReadableView } = deps;

  function KnowledgeDetail(props: {
    vaultId: string;
    kind: string;
    id: string;
    refreshTick: number;
    issues?: Array<{ code: string; kind?: string }>;
    overviewSubjectVerified?: boolean;
    inDrawer?: boolean;
    reload(): void;
    onClose?: () => void;
    onLoaded?: (id: string) => void;
    onDirtyChange?: (dirty: boolean) => void;
  }) {
    const uiLocale = t("localeCode") === "en" ? "en" : "zh";
    const detailKey = `${props.vaultId}:${props.kind}:${props.id}`;
    const [detailState, setDetailState] = React.useState<{
      key: string;
      status: "loading" | "error" | "value";
      value: any;
      error: string;
    }>({
      key: detailKey,
      status: "loading",
      value: null,
      error: "",
    });
    const [reloadTick, setReloadTick] = React.useState(0);
    const detailReqRef = React.useRef(0);
    const currentState =
      detailState.key === detailKey
        ? detailState
        : {
            key: detailKey,
            status: "loading" as const,
            value: null,
            error: "",
          };
    const reloadDetail = () => setReloadTick((value) => value + 1);
    React.useEffect(() => {
      const controller = new AbortController();
      const reqId = ++detailReqRef.current;
      setDetailState({
        key: detailKey,
        status: "loading",
        value: null,
        error: "",
      });
      api(
        "kb",
        {
          action: "detail",
          vaultId: props.vaultId,
          kind: props.kind,
          id: props.id,
        },
        controller.signal,
      ).then(
        (fetched) => {
          if (
            controller.signal.aborted ||
            detailReqRef.current !== reqId ||
            fetched?.entry?.id !== props.id
          ) {
            return;
          }
          setDetailState({
            key: detailKey,
            status: "value",
            value: fetched,
            error: "",
          });
          props.onLoaded?.(props.id);
        },
        (error) => {
          if (
            controller.signal.aborted ||
            detailReqRef.current !== reqId
          ) {
            return;
          }
          setDetailState({
            key: detailKey,
            status: "error",
            value: null,
            error: String(error?.message ?? error),
          });
        },
      );
      return () => controller.abort();
    }, [detailKey, props.refreshTick, reloadTick]);

    const action = useAction(),
      entryDelete = useInlineDelete(),
      { buffers, setBuffers, dirty } = useBuffers(
        `seal:buffers:kb:${props.vaultId}:${props.kind}:${props.id}`,
      );
    React.useEffect(() => {
      entryDelete.reset();
    }, [detailKey]);
    const [bodyView, setBodyView] = React.useState<"readable" | "source">(
      "readable",
    );
    React.useEffect(() => {
      setBodyView("readable");
    }, [detailKey]);
    const [editing, setEditing] = React.useState(() =>
      hasStoredEdits(
        `seal:buffers:kb:${props.vaultId}:${props.kind}:${props.id}`,
      ),
    );
    const [policyInclusion, setPolicyInclusion] = React.useState<
      "always" | "on_demand"
    >("on_demand");
    const [policyReuseMode, setPolicyReuseMode] = React.useState<
      "adapt" | "verbatim"
    >("adapt");
    const [policyApplyWhen, setPolicyApplyWhen] = React.useState("");
    const policySyncRef = React.useRef("");
    const loadedEntry =
      currentState.status === "value" ? currentState.value?.entry : null;
    const loadedRevision =
      currentState.status === "value"
        ? String(currentState.value?.revision ?? "")
        : "";
    const currentSyncKey =
      loadedEntry && loadedRevision ? `${detailKey}:${loadedRevision}` : "";
    const isPolicySynced =
      currentSyncKey !== "" && policySyncRef.current === currentSyncKey;
    const loadedPolicy = loadedEntry
      ? entryPolicy(loadedEntry.fields ?? {})
      : null;
    const policyDirty = Boolean(
      isPolicySynced &&
        loadedPolicy &&
        (props.kind === "record" || props.kind === "material") &&
        (policyInclusion !== loadedPolicy.inclusion ||
          (props.kind === "material" &&
            policyReuseMode !== loadedPolicy.reuseMode) ||
          policyApplyWhen.trim() !== (loadedPolicy.applyWhen ?? "")),
    );
    React.useEffect(() => {
      if (!loadedEntry || !loadedRevision) return;
      const syncKey = `${detailKey}:${loadedRevision}`;
      if (policySyncRef.current === syncKey) return;
      policySyncRef.current = syncKey;
      const syncedPolicy = entryPolicy(loadedEntry.fields ?? {});
      setPolicyInclusion(syncedPolicy.inclusion);
      setPolicyReuseMode(
        props.kind === "material" ? syncedPolicy.reuseMode : "adapt",
      );
      setPolicyApplyWhen(syncedPolicy.applyWhen ?? "");
    }, [detailKey, loadedEntry, loadedRevision, props.kind]);
    React.useEffect(() => {
      props.onDirtyChange?.(dirty || policyDirty);
      return () => {
        props.onDirtyChange?.(false);
      };
    }, [dirty, policyDirty]);
    if (currentState.status === "loading")
      return h(
        "p",
        { role: "status", className: "seal-muted" },
        t("loading"),
      );
    if (currentState.status === "error")
      return h(
        "div",
        { role: "alert", className: "seal-error" },
        h("p", null, currentState.error),
        h("button", { onClick: reloadDetail }, t("retry")),
      );
    if (
      !currentState.value?.entry ||
      currentState.value.entry.id !== props.id
    ) {
      return h(
        "p",
        { role: "status", className: "seal-muted" },
        t("loading"),
      );
    }
    const { entry, revision } = currentState.value;
    const currentPolicy = entryPolicy(entry.fields ?? {});
    const savePolicy = () =>
      action.run(async () => {
        await api("kb", {
          action: "set_policy",
          vaultId: props.vaultId,
          kind: props.kind,
          id: props.id,
          revision,
          policy: {
            inclusion: policyInclusion,
            ...(props.kind === "material"
              ? { reuseMode: policyReuseMode }
              : {}),
            applyWhen: policyApplyWhen.trim(),
          },
        });
        reloadDetail();
        props.reload();
      }, t("policySaved"));
    const privateNames = new Set([
      "verified",
      "verifiedAt",
      "verifiedFields",
      "inclusion",
      "reuseMode",
      "applyWhen",
    ]);
    const fields: Record<string, unknown> = Object.fromEntries(
      Object.entries(entry.fields).filter(
        ([key]) => !privateNames.has(key) && !key.startsWith("__seal"),
      ),
    );
    const subjectOrder = [
      "legalName",
      "creditCode",
      "legalRepresentative",
      "registeredCapital",
      "establishedOn",
      "address",
      "phone",
      "email",
      "bankName",
      "bankAccount",
      "forbiddenAffiliates",
      "thirdPartyHolders",
    ];
    if (props.kind === "subject") {
      for (const key of subjectOrder) {
        if (!(key in fields)) {
          fields[key] = [
            "forbiddenAffiliates",
            "thirdPartyHolders",
          ].includes(key)
            ? []
            : "";
        }
      }
    }
    const display = (value: unknown) =>
      Array.isArray(value) ? value.join("\n") : String(value ?? "");
    const keyFor = (field: string) => `${props.id}:${field}`;
    const setField = (field: string, value: string, original: string) =>
      setBuffers((previous) => ({
        ...previous,
        [keyFor(field)]: {
          ...editBuffer(previous[keyFor(field)], revision, original),
          value,
        },
      }));
    const fileNames = Array.isArray(entry.fields.files)
      ? entry.fields.files
      : [];
    const fieldEntries = Object.entries(fields).filter(
      ([key]) => key !== "files",
    );
    const filledSubjectKeys =
      props.kind === "subject"
        ? fieldEntries
            .filter(([, value]) => display(value).trim().length > 0)
            .map(([key]) => key)
        : [];
    const unverifiedSubjectKeys = filledSubjectKeys.filter(
      (key) => !entry.verifiedFields.includes(key),
    );
    const hasAnySubjectValue = filledSubjectKeys.length > 0;
    const saveChanges = () =>
      action.run(async () => {
        const changed = Object.values(buffers).filter(
          (buffer) => buffer.value !== buffer.original,
        );
        if (changed.some((buffer) => buffer.baseRevision !== revision))
          throw new Error(t("conflict"));
        const nextFields = Object.fromEntries(
          Object.entries(fields).map(([key, value]) => {
            const buffer = buffers[keyFor(key)];
            return [
              key,
              buffer
                ? Array.isArray(value)
                  ? buffer.value.split("\n").filter(Boolean)
                  : buffer.value
                : value,
            ];
          }),
        );
        await api("kb", {
          action: "save",
          vaultId: props.vaultId,
          revision,
          data: {
            action: "update",
            kind: props.kind,
            id: props.id,
            fields: nextFields,
            body: buffers[keyFor("body")]?.value ?? entry.body,
          },
        });
        setBuffers({});
        setEditing(false);
        reloadDetail();
        props.reload();
      }, t("processed"));

    const verifyAction = (verifyFields: string[]) =>
      action.run(async () => {
        await api("kb", {
          action: "verify",
          vaultId: props.vaultId,
          kind: props.kind,
          id: props.id,
          fields: verifyFields,
          revision,
        });
        reloadDetail();
        props.reload();
      });

    const subjectReady =
      props.kind === "subject" &&
      isSubjectReady({
        subject: entry,
        issues: props.issues,
      }) &&
      props.overviewSubjectVerified !== false;
    const headerStatusBadge =
      props.kind === "material"
        ? h("span", { className: "seal-badge" }, t("verificationNotRequired"))
        : props.kind === "subject"
          ? subjectReady
            ? h(
                "span",
                { className: "seal-badge seal-badge-ok" },
                t("subjectReady"),
              )
            : hasAnySubjectValue
              ? h(
                  "span",
                  { className: "seal-badge seal-badge-warn" },
                  unverifiedSubjectKeys.length > 0
                    ? `${t("unverified")} ${unverifiedSubjectKeys.length}`
                    : t("subjectNeedsWork"),
                )
              : h(
                  "span",
                  { className: "seal-badge" },
                  t("subjectEmptyValue"),
                )
          : h(
              "span",
              {
                className: `seal-badge ${entry.verified ? "seal-badge-ok" : "seal-badge-warn"}`,
              },
              t(entry.verified ? "verified" : "unverified"),
            );

    return h(
      "section",
      {
        className: props.onClose
          ? "seal-card seal-detail-card seal-stack"
          : "seal-card seal-stack",
      },
      h(
        "div",
        { className: "seal-row seal-between" },
        h(
          "div",
          { className: "seal-row" },
          h(
            "h2",
            { style: { margin: 0 } },
            entry.fields.title ?? entry.fields.legalName ?? t("subject"),
          ),
          headerStatusBadge,
          (props.kind === "record" || props.kind === "material") &&
            currentPolicy.inclusion === "always" &&
            h(
              "span",
              { className: "seal-badge seal-badge-warn" },
              t("badgeAlways"),
            ),
          props.kind === "material" &&
            currentPolicy.reuseMode === "verbatim" &&
            h(
              "span",
              { className: "seal-badge seal-badge-info" },
              t("badgeVerbatim"),
            ),
        ),
        h(
          "div",
          { className: "seal-row" },
          props.kind === "subject" &&
            !editing &&
            unverifiedSubjectKeys.length > 0 &&
            h(
              "button",
              {
                className: "seal-btn-primary seal-btn-sm",
                disabled: action.busy || dirty,
                onClick: () => verifyAction(unverifiedSubjectKeys),
              },
              t("verifyAllSubject"),
            ),
          props.kind === "record" &&
            !editing &&
            !entry.verified &&
            h(
              "button",
              {
                className: "seal-btn-primary seal-btn-sm",
                disabled: action.busy || entryDelete.busy || dirty,
                onClick: () => verifyAction([]),
              },
              t("verify"),
            ),
          h(
            "button",
            {
              className: "seal-btn-sm",
              disabled: entryDelete.busy,
              onClick: () => setEditing((value) => !value),
            },
            t(editing ? "cancel" : "modify"),
          ),
          (props.kind === "record" || props.kind === "material") &&
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-danger seal-btn-sm",
                disabled: action.busy || entryDelete.busy,
                onClick: () => entryDelete.open(detailKey),
              },
              t("deleteEntry"),
            ),
          h(
            "button",
            {
              className: "seal-btn-ghost seal-btn-sm",
              disabled: entryDelete.busy,
              onClick: reloadDetail,
            },
            t("refresh"),
          ),
          props.onClose &&
            !props.inDrawer &&
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-sm",
                disabled: entryDelete.busy,
                onClick: props.onClose,
              },
              t("closeDetail"),
            ),
        ),
      ),
      (props.kind === "record" || props.kind === "material") &&
        renderDeleteConfirm({
          active: entryDelete.targetKey === detailKey,
          prompt: `${t("deleteEntryPrompt")}${entry.fields?.title ? `（${entry.fields.title}）` : ""}`,
          busy: entryDelete.busy,
          error: entryDelete.error,
          onCancel: entryDelete.close,
          onConfirm: () =>
            void entryDelete.confirm(detailKey, async () => {
              await api("kb", {
                action: "delete_entry",
                vaultId: props.vaultId,
                kind: props.kind,
                id: props.id,
                revision,
              });
              setBuffers({});
              setEditing(false);
              props.onClose?.();
              props.reload();
            }),
        }),
      ...entry.issues.map((issue: string, index: number) =>
        h("p", { key: index, className: "seal-error" }, issue),
      ),
      (dirty || policyDirty) &&
        h("p", { className: "seal-notice" }, t("dirty")),
      (props.kind === "record" || props.kind === "material") &&
        !editing &&
        h(
          "div",
          { className: "seal-card-compact seal-stack-sm" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h("strong", { className: "seal-small" }, t("policySectionTitle")),
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-primary seal-btn-sm",
                disabled:
                  action.busy || entryDelete.busy || dirty || !policyDirty,
                onClick: savePolicy,
              },
              t("policySave"),
            ),
          ),
          h(
            "div",
            { className: "seal-row" },
            h(
              "label",
              { className: "seal-stack-sm", style: { flex: "1 1 150px" } },
              h("span", { className: "seal-small" }, t("policyInclusionLabel")),
              h(
                "select",
                {
                  value: policyInclusion,
                  disabled: action.busy || entryDelete.busy,
                  onChange: (event: any) =>
                    setPolicyInclusion(
                      event.target.value === "always"
                        ? "always"
                        : "on_demand",
                    ),
                },
                h("option", { value: "on_demand" }, t("policyInclusionOnDemand")),
                h("option", { value: "always" }, t("policyInclusionAlways")),
              ),
            ),
            props.kind === "material" &&
              h(
                "label",
                { className: "seal-stack-sm", style: { flex: "1 1 150px" } },
                h(
                  "span",
                  { className: "seal-small" },
                  t("policyReuseModeLabel"),
                ),
                h(
                  "select",
                  {
                    value: policyReuseMode,
                    disabled: action.busy || entryDelete.busy,
                    onChange: (event: any) =>
                      setPolicyReuseMode(
                        event.target.value === "verbatim"
                          ? "verbatim"
                          : "adapt",
                      ),
                  },
                  h("option", { value: "adapt" }, t("policyReuseAdapt")),
                  h("option", { value: "verbatim" }, t("policyReuseVerbatim")),
                ),
              ),
          ),
          h(
            "label",
            { className: "seal-stack-sm" },
            h("span", { className: "seal-small" }, t("policyApplyWhenLabel")),
            h("input", {
              value: policyApplyWhen,
              maxLength: 200,
              disabled: action.busy || entryDelete.busy,
              placeholder: t("policyApplyWhenPlaceholder"),
              onChange: (event: any) =>
                setPolicyApplyWhen(String(event.target.value)),
            }),
          ),
          actionStatus(action),
        ),
      props.kind === "subject" &&
        !hasAnySubjectValue &&
        !editing &&
        h(
          "div",
          { className: "seal-callout" },
          h("span", { className: "seal-small" }, t("subjectEmptyHint")),
        ),
      props.kind === "subject"
        ? h(
            "div",
            { className: "seal-subject-grid" },
            ...fieldEntries.map(([key, value]) => {
              const textValue = display(value);
              const hasValue = textValue.trim().length > 0;
              const isVerified = entry.verifiedFields.includes(key);
              const labelText =
                key in zh
                  ? t(key as DictionaryKey)
                  : kbFieldLabel(key, uiLocale);
              return h(
                "div",
                { key, className: "seal-subject-field" },
                h(
                  "div",
                  { className: "seal-row seal-between" },
                  h("span", { className: "seal-small" }, labelText),
                  hasValue &&
                    h(
                      "span",
                      {
                        className: `seal-badge ${isVerified ? "seal-badge-ok" : "seal-badge-warn"}`,
                      },
                      t(isVerified ? "verified" : "unverified"),
                    ),
                ),
                editing
                  ? Array.isArray(value)
                    ? h("textarea", {
                        "aria-label": labelText,
                        value: buffers[keyFor(key)]?.value ?? textValue,
                        onChange: (event: any) =>
                          setField(key, event.target.value, textValue),
                      })
                    : h("input", {
                        "aria-label": labelText,
                        value: buffers[keyFor(key)]?.value ?? textValue,
                        onChange: (event: any) =>
                          setField(key, event.target.value, textValue),
                      })
                  : h(
                      "div",
                      {
                        className: hasValue ? "" : "seal-muted",
                        style: { overflowWrap: "anywhere", whiteSpace: "pre-wrap" },
                      },
                      hasValue ? textValue : t("subjectEmptyValue"),
                    ),
                !editing &&
                  hasValue &&
                  !isVerified &&
                  h(
                    "div",
                    { className: "seal-row" },
                    h(
                      "button",
                      {
                        className: "seal-btn-sm",
                        disabled: action.busy || dirty,
                        onClick: () => verifyAction([key]),
                      },
                      t("verify"),
                    ),
                  ),
              );
            }),
          )
        : h(
            "dl",
            { className: "seal-fields" },
            ...fieldEntries.flatMap(([key, value]) => {
              const labelText =
                key in zh
                  ? t(key as DictionaryKey)
                  : kbFieldLabel(key, uiLocale);
              return [
                h("dt", { key: `${key}:label` }, labelText),
                h(
                  "dd",
                  { key },
                  editing
                    ? h("textarea", {
                        "aria-label": labelText,
                        value: buffers[keyFor(key)]?.value ?? display(value),
                        onChange: (event: any) =>
                          setField(key, event.target.value, display(value)),
                      })
                    : display(value) || t("subjectEmptyValue"),
                ),
              ];
            }),
          ),
      (editing || entry.body.trim().length > 0) &&
        h(
          "div",
          { className: "seal-stack-sm" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h("span", { className: "seal-small" }, t("body")),
            !editing &&
              h(
                "div",
                { className: "seal-segmented", role: "tablist" },
                h(
                  "button",
                  {
                    type: "button",
                    role: "tab",
                    "aria-selected": bodyView === "readable",
                    onClick: () => setBodyView("readable"),
                  },
                  t("bodyViewReadable"),
                ),
                h(
                  "button",
                  {
                    type: "button",
                    role: "tab",
                    "aria-selected": bodyView === "source",
                    onClick: () => setBodyView("source"),
                  },
                  t("bodyViewSource"),
                ),
              ),
          ),
          editing
            ? h("textarea", {
                rows: 12,
                "aria-label": t("body"),
                value: buffers[keyFor("body")]?.value ?? entry.body,
                onChange: (event: any) =>
                  setField("body", event.target.value, entry.body),
              })
            : bodyView === "readable"
              ? h(MarkdownReadableView, { text: entry.body })
              : h(
                  "pre",
                  { className: "seal-markdown-source" },
                  entry.body,
                ),
        ),
      editing &&
        h(
          "div",
          { className: "seal-row" },
          h(
            "button",
            {
              className: "seal-btn-primary",
              disabled: action.busy || !dirty,
              onClick: saveChanges,
            },
            t("save"),
          ),
          h(
            "button",
            { onClick: () => setEditing(false) },
            t("cancel"),
          ),
        ),
      dirty &&
        Object.values(buffers).some(
          (buffer) => buffer.baseRevision !== revision,
        ) &&
        h(
          "button",
          {
            onClick: () =>
              setBuffers((previous) =>
                Object.fromEntries(
                  Object.entries(previous).map(([key, buffer]) => [
                    key,
                    { ...buffer, baseRevision: revision },
                  ]),
                ),
              ),
          },
          t("recheck"),
        ),
      fileNames.length > 0 &&
        h(
          "div",
          { className: "seal-stack-sm seal-divider" },
          h("h3", null, t("originalFiles")),
          h(
            "div",
            { className: "seal-row" },
            ...fileNames.map((file: string, index: number) => {
              const href = `/api/seal/kb-file?${new URLSearchParams({ vaultId: props.vaultId, kind: props.kind, id: props.id, index: String(index) })}`;
              return h(
                "a",
                {
                  key: file,
                  className: "seal-link seal-btn-sm",
                  href,
                  target: "_blank",
                  rel: "noreferrer",
                },
                `${t("open")} · ${file.split("/").at(-1)}`,
              );
            }),
          ),
          h(
            "div",
            { className: "seal-thumb-grid" },
            ...fileNames.map((file: string, index: number) => {
              if (!/\.(png|jpe?g|gif|bmp|webp|svg)$/i.test(file))
                return null;
              const href = `/api/seal/kb-file?${new URLSearchParams({ vaultId: props.vaultId, kind: props.kind, id: props.id, index: String(index) })}`;
              return h(
                "a",
                {
                  key: `img:${file}`,
                  className: "seal-thumb-card",
                  href,
                  target: "_blank",
                  rel: "noreferrer",
                },
                h("img", {
                  src: href,
                  className: "seal-thumb-img",
                  loading: "lazy",
                  alt: file.split("/").at(-1) ?? file,
                }),
                h("span", null, file.split("/").at(-1)),
              );
            }),
          ),
        ),
      actionStatus(action),
    );
  }


  return KnowledgeDetail;
}
