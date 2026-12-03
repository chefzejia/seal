import { zh } from "../client-locale.js";
import {
  areAllIdsSelected,
  buildKbClassifyPrompt,
  formatCandidateLocation,
  formatCandidatePreviewBody,
  formatDeleteBatchNotice,
  formatHealthIssueMessage,
  importToggleState,
  kbFieldLabel,
  nextSelectedVaultId,
  shouldShowReferenceDateHint,
  togglePageSelection,
  toggleSelectedId,
  unverifiedBadgeTone,
} from "../../../workbench/knowledge.js";
import type { ClientRuntime, DictionaryKey, Overview } from "./types.js";

/** Create Knowledge vault management, catalog, and batch ingestion view. */
export function createKnowledgeView(
  rt: ClientRuntime,
  deps: { KnowledgeDetail: (props: any) => any },
) {
  const {
    React,
    h,
    ctx,
    t,
    hasStoredEdits,
    api,
    useResource,
    useAction,
    actionStatus,
    resourceStatus,
    useInlineDelete,
    renderDeleteConfirm,
    FilePicker,
    renameWorkspaceDisplay,
    send,
  } = rt;
  const { KnowledgeDetail } = deps;

  function Knowledge(props: {
    overview: Overview;
    refreshTick: number;
    reload(): void;
  }) {
    const uiLocale = t("localeCode") === "en" ? "en" : "zh";
    const [vaultId, setVaultIdState] = React.useState(() => {
      try {
        return sessionStorage.getItem("seal:kb-vault") ?? "";
      } catch {
        return "";
      }
    });
    const setVaultId = (nextId: string) => {
      try {
        if (nextId) sessionStorage.setItem("seal:kb-vault", nextId);
        else sessionStorage.removeItem("seal:kb-vault");
      } catch {
        /* Ignore storage errors. */
      }
      setVaultIdState(nextId);
    };
    const [subTab, setSubTab] = React.useState<
      "subject" | "evidence" | "materials"
    >("subject");
    const [showCreateVault, setShowCreateVault] = React.useState(false);
    const [showIngest, setShowIngest] = React.useState<boolean | null>(
      null,
    );
    const [name, setName] = React.useState("");
    const [query, setQuery] = React.useState("");
    const [type, setType] = React.useState("");
    const [validity, setValidity] = React.useState("");
    const [verified, setVerified] = React.useState("");
    const [inclusion, setInclusion] = React.useState("");
    const [reuseMode, setReuseMode] = React.useState("");
    const [offset, setOffset] = React.useState(0);
    const [issueOffset, setIssueOffset] = React.useState(0);
    const [selectedIds, setSelectedIds] = React.useState<Set<string>>(
      () => new Set(),
    );
    const [batchStatus, setBatchStatus] = React.useState("");
    const [detailRefreshTick, setDetailRefreshTick] = React.useState(0);
    const [detail, setDetail] = React.useState<{
      kind: string;
      id: string;
    } | null>(null);
    const detailDirtyRef = React.useRef(false);
    const [files, setFiles] = React.useState<
      Array<{ path: string; name: string }>
    >([]);
    const [ingestPath, setIngestPath] = React.useState("");
    const readStoredSkipped = (targetVaultId: string) => {
      if (!targetVaultId) return [];
      try {
        const raw = sessionStorage.getItem(
          `seal:kb-ingest-skipped:${targetVaultId}`,
        );
        const parsed = raw ? JSON.parse(raw) : [];
        return Array.isArray(parsed) ? parsed : [];
      } catch {
        return [];
      }
    };
    const [skippedState, setSkippedState] = React.useState<{
      vaultId: string;
      items: Array<{ source: string; reason: string }>;
    }>(() => ({ vaultId: "", items: [] }));
    const ingestSkipped =
      skippedState.vaultId === vaultId
        ? skippedState.items
        : readStoredSkipped(vaultId);
    const updateIngestSkipped = (
      targetVaultId: string,
      items: Array<{ source: string; reason: string }>,
    ) => {
      try {
        const key = `seal:kb-ingest-skipped:${targetVaultId}`;
        if (items.length > 0) {
          sessionStorage.setItem(key, JSON.stringify(items));
        } else {
          sessionStorage.removeItem(key);
        }
      } catch {
        /* Ignore storage quota errors while retaining in-memory state. */
      }
      setSkippedState({ vaultId: targetVaultId, items });
    };
    const [openBatchId, setOpenBatchId] = React.useState<string | null>(
      null,
    );
    const [batchPage, setBatchPage] = React.useState<any>(null);
    const [batchAfter, setBatchAfter] = React.useState<string | undefined>(
      undefined,
    );
    const [afterHistory, setAfterHistory] = React.useState<
      Array<string | undefined>
    >([]);
    const [selectedCandidateId, setSelectedCandidateId] = React.useState<
      string | null
    >(null);
    const [candidateDetail, setCandidateDetail] =
      React.useState<any>(null);
    const [candidateLoading, setCandidateLoading] = React.useState(false);
    const [candidateError, setCandidateError] = React.useState("");
    const candidateReqRef = React.useRef(0);
    const vaultDelete = useInlineDelete();
    const batchDelete = useInlineDelete();
    const [batchDeleteNotice, setBatchDeleteNotice] = React.useState("");

    const clearBatchDrawerState = () => {
      setOpenBatchId(null);
      setBatchPage(null);
      setBatchAfter(undefined);
      setAfterHistory([]);
      setSelectedCandidateId(null);
      setCandidateDetail(null);
      setCandidateError("");
      setCandidateLoading(false);
      candidateReqRef.current += 1;
    };

    const guardDetailLeave = (operation: () => void) => {
      if (detailDirtyRef.current && !window.confirm(t("leave"))) return;
      detailDirtyRef.current = false;
      operation();
    };
    const openDetail = (kind: string, id: string) => {
      if (detail?.kind === kind && detail?.id === id) return;
      guardDetailLeave(() => setDetail({ kind, id }));
    };
    React.useEffect(() => {
      if (!detail) return;
      const onKeyDown = (event: KeyboardEvent) => {
        if (event.key !== "Escape" || event.defaultPrevented) return;
        event.preventDefault();
        guardDetailLeave(() => setDetail(null));
      };
      window.addEventListener("keydown", onKeyDown);
      return () => window.removeEventListener("keydown", onKeyDown);
    }, [Boolean(detail)]);

    const healthyVaults = props.overview.vaults.filter(
      (item) => !item.error,
    );
    React.useEffect(() => {
      if (!props.overview.vaults.length) {
        if (vaultId) setVaultId("");
        return;
      }
      const exists = props.overview.vaults.some(
        (item) => item.vaultId === vaultId,
      );
      if (!vaultId || !exists) {
        const preferred =
          healthyVaults[0]?.vaultId ?? props.overview.vaults[0].vaultId;
        setVaultId(preferred);
        setOffset(0);
        setIssueOffset(0);
        setSelectedIds(new Set());
        setBatchStatus("");
        setDetail(null);
        clearBatchDrawerState();
        setShowIngest(null);
        vaultDelete.reset();
        batchDelete.reset();
      }
    }, [props.overview.vaults, vaultId]);

    const selectedVault = props.overview.vaults.find(
      (item) => item.vaultId === vaultId,
    );
    const catalogKind =
      subTab === "evidence"
        ? "record"
        : subTab === "materials"
          ? "material"
          : undefined;

    const resource = useResource<any>(
      (signal) =>
        vaultId && !selectedVault?.error
          ? api(
              "kb",
              {
                action: "catalog",
                vaultId,
                ...(catalogKind ? { kind: catalogKind } : {}),
                query: subTab === "subject" ? "" : query,
                type: subTab === "evidence" ? type : "",
                validity: subTab === "evidence" ? validity : "",
                verified: subTab === "evidence" ? verified : "",
                inclusion: subTab === "subject" ? "" : inclusion,
                reuseMode: subTab === "materials" ? reuseMode : "",
                offset,
                issueOffset,
              },
              signal,
            )
          : Promise.resolve(null),
      [
        vaultId,
        selectedVault?.error ?? "",
        subTab,
        query,
        type,
        validity,
        verified,
        inclusion,
        reuseMode,
        offset,
        issueOffset,
        props.refreshTick,
      ],
    );
    const action = useAction();
    const catalog =
      resource.state.kind === "value" ? resource.state.value : null;

    React.useEffect(() => {
      if (
        catalog &&
        openBatchId &&
        !(catalog.pendingBatches ?? []).some(
          (batch: any) => batch.batchId === openBatchId,
        )
      ) {
        clearBatchDrawerState();
      }
    }, [catalog, openBatchId]);

    React.useEffect(() => {
      const matched = catalog?.matchedIds;
      if (!Array.isArray(matched)) return;
      const valid = new Set<string>(matched);
      setSelectedIds((prev) => {
        let changed = false;
        const next = new Set<string>();
        for (const id of prev) {
          if (valid.has(id)) next.add(id);
          else changed = true;
        }
        return changed ? next : prev;
      });
    }, [catalog?.matchedIds]);

    const confirmNavigateFromDetail = (operation: () => void) => {
      if (
        (detailDirtyRef.current || hasStoredEdits()) &&
        !window.confirm(t("leave"))
      ) {
        return;
      }
      detailDirtyRef.current = false;
      operation();
    };

    const switchVault = (nextVaultId: string) =>
      confirmNavigateFromDetail(() => {
        setVaultId(nextVaultId);
        setSubTab("subject");
        setQuery("");
        setType("");
        setValidity("");
        setVerified("");
        setInclusion("");
        setReuseMode("");
        setOffset(0);
        setIssueOffset(0);
        setSelectedIds(new Set());
        setBatchStatus("");
        setDetail(null);
        setShowIngest(null);
        setShowCreateVault(false);
        setBatchDeleteNotice("");
        vaultDelete.reset();
        batchDelete.reset();
        clearBatchDrawerState();
      });

    const switchSubTab = (
      nextTab: "subject" | "evidence" | "materials",
    ) =>
      confirmNavigateFromDetail(() => {
        setSubTab(nextTab);
        setInclusion("");
        setReuseMode("");
        setOffset(0);
        setSelectedIds(new Set());
        setBatchStatus("");
        setDetail(null);
        vaultDelete.reset();
        batchDelete.reset();
      });

    const runBatchPolicy = (
      kind: "record" | "material",
      policy: {
        inclusion?: "always" | "on_demand";
        reuseMode?: "verbatim" | "adapt";
      },
    ) => {
      const ids = [...selectedIds];
      if (!ids.length) return;
      setBatchStatus("");
      action.run(async () => {
        const res = await api("kb", {
          action: "batch_set_policy",
          vaultId,
          items: ids.map((id) => ({ kind, id })),
          policy,
        });
        setSelectedIds(new Set());
        setDetailRefreshTick((v) => v + 1);
        resource.reload();
        props.reload();
        const updatedCount = Number(res?.updated ?? ids.length);
        setBatchStatus(
          `${t("batchUpdatedPolicyNotice")} ${updatedCount} ${t("batchItemsUnit")}`,
        );
      });
    };

    const runBatchVerify = () => {
      const ids = [...selectedIds];
      if (!ids.length) return;
      setBatchStatus("");
      action.run(async () => {
        const res = await api("kb", {
          action: "batch_verify",
          vaultId,
          ids,
        });
        setSelectedIds(new Set());
        setDetailRefreshTick((v) => v + 1);
        resource.reload();
        props.reload();
        const verifiedCount = Number(res?.verified ?? ids.length);
        setBatchStatus(
          `${t("batchVerifiedNotice")} ${verifiedCount} ${t("batchItemsUnit")}`,
        );
      });
    };

    const renderSelectionToolbar = () => {
      if (!catalog?.items?.length) return null;
      const pageIds = catalog.items.map((item: any) => item.id);
      const matchedIds: string[] = Array.isArray(catalog.matchedIds)
        ? catalog.matchedIds
        : pageIds;
      const allPageSelected = areAllIdsSelected(selectedIds, pageIds);
      const allMatchedSelected = areAllIdsSelected(
        selectedIds,
        matchedIds,
      );
      return h(
        "div",
        { className: "seal-select-bar" },
        h(
          "label",
          { className: "seal-select-toggle" },
          h("input", {
            type: "checkbox",
            className: "seal-card-checkbox",
            style: { marginTop: 0 },
            checked: allPageSelected,
            onChange: () => {
              setBatchStatus("");
              setSelectedIds((prev) => togglePageSelection(prev, pageIds));
            },
          }),
          h(
            "span",
            null,
            allPageSelected ? t("batchUnselectPage") : t("batchSelectPage"),
          ),
        ),
        matchedIds.length > pageIds.length &&
          !allMatchedSelected &&
          h(
            "button",
            {
              type: "button",
              className: "seal-section-chip",
              onClick: () => {
                setBatchStatus("");
                setSelectedIds(new Set(matchedIds));
              },
            },
            `${t("batchSelectAllMatched")} (${matchedIds.length} ${t("batchItemsUnit")})`,
          ),
      );
    };

    const renderBatchActionBar = (kind: "record" | "material") => {
      if (selectedIds.size === 0) return null;
      return h(
        "div",
        { className: "seal-batch-bar", role: "region" },
        h(
          "strong",
          null,
          `${t("batchSelectedPrefix")} ${selectedIds.size} ${t("batchItemsUnit")}`,
        ),
        h(
          "div",
          { className: "seal-row" },
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm seal-btn-primary",
              disabled: action.busy,
              onClick: () =>
                runBatchPolicy(kind, { inclusion: "always" }),
            },
            t("batchSetAlways"),
          ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm",
              disabled: action.busy,
              onClick: () =>
                runBatchPolicy(kind, { inclusion: "on_demand" }),
            },
            t("batchSetOnDemand"),
          ),
          kind === "record" &&
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-sm seal-btn-primary",
                disabled: action.busy,
                onClick: () => runBatchVerify(),
              },
              t("batchVerifyBtn"),
            ),
          kind === "material" &&
            h(
              React.Fragment,
              null,
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-sm seal-btn-primary",
                  disabled: action.busy,
                  onClick: () =>
                    runBatchPolicy(kind, { reuseMode: "verbatim" }),
                },
                t("batchSetVerbatim"),
              ),
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-sm",
                  disabled: action.busy,
                  onClick: () =>
                    runBatchPolicy(kind, { reuseMode: "adapt" }),
                },
                t("batchSetAdapt"),
              ),
            ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-sm seal-btn-ghost",
              disabled: action.busy,
              onClick: () => setSelectedIds(new Set()),
            },
            t("batchClearSelection"),
          ),
        ),
      );
    };

    const startClassifySession = async (
      targetBatchId: string,
      vaultRoot: string,
      skipped: Array<{ source: string; reason: string }> = [],
    ) => {
      const workspace = await ctx.workspaces.create({
        path: vaultRoot,
      });
      await renameWorkspaceDisplay(
        workspace,
        selectedVault?.name ? `${selectedVault.name}` : undefined,
        vaultId,
      );
      const sessionId = await ctx.sessions.create({
        workspaceId: workspace.workspaceId,
        cwd: vaultRoot,
      });
      await send(
        sessionId,
        buildKbClassifyPrompt({
          vaultId,
          vaultName: selectedVault?.name ?? null,
          batchId: targetBatchId,
          vaultRoot,
          skipped,
        }),
      );
      ctx.uiWorkspace.openSession(sessionId);
    };

    const selectCandidate = async (candidateId: string | null) => {
      const reqId = ++candidateReqRef.current;
      setSelectedCandidateId(candidateId);
      setCandidateDetail(null);
      setCandidateError("");
      if (!candidateId) {
        setCandidateLoading(false);
        return;
      }
      setCandidateLoading(true);
      try {
        const fetched = await api("kb", {
          action: "candidate",
          vaultId,
          id: candidateId,
        });
        if (candidateReqRef.current === reqId) {
          setCandidateDetail(fetched);
          setCandidateLoading(false);
        }
      } catch (err) {
        if (candidateReqRef.current === reqId) {
          setCandidateDetail(null);
          setCandidateError(
            err instanceof Error ? err.message : String(err),
          );
          setCandidateLoading(false);
        }
      }
    };

    const loadBatchSlicePage = async (
      batchId: string,
      after?: string,
      history: Array<string | undefined> = [],
    ) => {
      const page = await api("kb", {
        action: "candidates",
        vaultId,
        batchId,
        ...(after ? { after } : {}),
      });
      setOpenBatchId(batchId);
      setBatchPage(page);
      setBatchAfter(after);
      setAfterHistory(history);
      const firstId = page.candidates?.[0]?.id ?? null;
      await selectCandidate(firstId);
    };

    const formatBatchSources = (sources: string[] | undefined) => {
      if (!sources || !sources.length) return t("pendingUnnamed");
      const localeIsEn = t("localeCode") === "en";
      if (sources.length === 1) {
        return localeIsEn
          ? `${t("fromFilesPrefix")} "${sources[0]}"`
          : `${t("fromFilesPrefix")}《${sources[0]}》`;
      }
      return localeIsEn
        ? `${t("fromFilesPrefix")} "${sources[0]}" ${t("moreFilesSuffix")} ${sources.length - 1} ${t("filesCountUnit")}`
        : `${t("fromFilesPrefix")}《${sources[0]}》${t("moreFilesSuffix")} ${sources.length} ${t("filesCountUnit")}`;
    };

    const sourceTypeLabel = (value?: string) => {
      if (value === "docx") return t("sourceTypeDocx");
      if (value === "pdf") return t("sourceTypePdf");
      if (value === "image") return t("sourceTypeImage");
      if (value === "spreadsheet") return t("sourceTypeSpreadsheet");
      if (value === "text") return t("sourceTypeText");
      return value ?? "";
    };

    const validityBadgeClass = (value: string) => {
      if (value === "valid") return "seal-badge seal-badge-ok";
      if (value === "expiring_soon" || value === "unknown")
        return "seal-badge seal-badge-warn";
      if (value === "expired") return "seal-badge seal-badge-error";
      return "seal-badge";
    };

    const candidateImages = (entry: any): string[] => {
      if (!entry?.fields) return [];
      if (Array.isArray(entry.fields.imageFiles)) {
        return entry.fields.imageFiles.filter(
          (file: unknown): file is string => typeof file === "string",
        );
      }
      if (Array.isArray(entry.fields.files)) {
        return entry.fields.files.filter(
          (file: unknown): file is string =>
            typeof file === "string" &&
            /\.(png|jpe?g|gif|bmp|webp|svg|tiff?)$/i.test(file),
        );
      }
      return [];
    };

    if (!props.overview.vaults.length) {
      return h(
        "section",
        { className: "seal-stack" },
        h(
          "div",
          { className: "seal-empty-hero" },
          h(
            "div",
            { className: "seal-stack-sm" },
            h("h2", null, t("kbHeroTitle")),
            h("p", { className: "seal-muted" }, t("kbHeroDesc")),
          ),
          h(
            "div",
            { className: "seal-steps-3" },
            h(
              "div",
              { className: "seal-step-card" },
              h("strong", null, t("kbStep1Title")),
              h("span", { className: "seal-small" }, t("kbStep1Desc")),
            ),
            h(
              "div",
              { className: "seal-step-card" },
              h("strong", null, t("kbStep2Title")),
              h("span", { className: "seal-small" }, t("kbStep2Desc")),
            ),
            h(
              "div",
              { className: "seal-step-card" },
              h("strong", null, t("kbStep3Title")),
              h("span", { className: "seal-small" }, t("kbStep3Desc")),
            ),
          ),
          h(
            "div",
            {
              className: "seal-row",
              style: { width: "100%", maxWidth: 460 },
            },
            h("input", {
              value: name,
              placeholder: t("vaultPlaceholder"),
              "aria-label": t("vaultName"),
              style: { flex: "1 1 220px" },
              onChange: (event: any) => setName(event.target.value),
            }),
            h(
              "button",
              {
                className: "seal-btn-primary",
                disabled: action.busy || !name.trim(),
                onClick: () =>
                  action.run(async () => {
                    const vault = await api("kb", {
                      action: "create",
                      name,
                    });
                    setVaultId(vault.vaultId);
                    setName("");
                    setShowIngest(true);
                    props.reload();
                  }),
              },
              t("createFirstVault"),
            ),
          ),
          actionStatus(action),
        ),
      );
    }

    const isVaultEmpty =
      catalog !== null &&
      catalog.evidenceCount === 0 &&
      catalog.materialCount === 0 &&
      (catalog.pendingBatches?.length ?? 0) === 0;
    const ingestOpen = showIngest ?? isVaultEmpty;
    const evidenceTypes = (catalog?.types ?? []).filter(
      (value: string) => Boolean(value) && value !== "material",
    );
    const pendingBatches = catalog?.pendingBatches ?? [];
    const metricsSource = catalog ?? selectedVault;
    const subjectVerified = selectedVault?.subjectVerified ?? false;
    const evidenceCount = metricsSource?.evidenceCount ?? 0;
    const materialCount = metricsSource?.materialCount ?? 0;
    const unverifiedCount = metricsSource?.unverified ?? 0;

    const runIngest = (autoClassify: boolean) =>
      action.run(async () => {
        const targets = [
          ...files.map((file) => file.path),
          ...(ingestPath.trim() ? [ingestPath.trim()] : []),
        ];
        const res = await api("kb", {
          action: "ingest",
          vaultId,
          files: targets,
        });
        const skippedList = Array.isArray(res.skipped) ? res.skipped : [];
        setFiles([]);
        setIngestPath("");
        setBatchDeleteNotice("");
        updateIngestSkipped(vaultId, skippedList);
        setShowIngest(false);
        resource.reload();
        props.reload();
        if (autoClassify && catalog?.root) {
          await startClassifySession(
            res.batchId,
            catalog.root,
            skippedList,
          );
        } else {
          await loadBatchSlicePage(res.batchId);
        }
      }, autoClassify ? t("sent") : t("ingestDone"));

    const renderItemCheckbox = (item: any, isChecked: boolean) =>
      h("input", {
        type: "checkbox",
        className: "seal-card-checkbox",
        checked: isChecked,
        "aria-label": `${t("selectItemAria")} ${item.title}`,
        onClick: (event: any) => event.stopPropagation(),
        onChange: () => {
          setBatchStatus("");
          setSelectedIds((prev) => toggleSelectedId(prev, item.id));
        },
      });

    const renderDetailsButton = (item: any, isSelected: boolean) =>
      h(
        "button",
        {
          type: "button",
          className: "seal-btn-sm",
          "aria-pressed": isSelected,
          onClick: (event: any) => {
            event.stopPropagation();
            openDetail(item.kind, item.id);
          },
        },
        t("details"),
      );

    const renderRecordCard = (
      item: any,
      isSelected: boolean,
      isChecked: boolean,
    ) => {
      const hasThumb =
        (item.imageCount ?? 0) > 0 && item.firstImageIndex !== undefined;
      const thumbSrc = hasThumb
        ? `/api/seal/kb-file?${new URLSearchParams({ vaultId, kind: item.kind, id: item.id, index: String(item.firstImageIndex) })}`
        : "";
      return h(
        "article",
        {
          key: item.id,
          className: [
            "seal-evidence-card",
            "seal-clickable-card",
            isChecked ? "seal-card-checked" : "",
            isSelected ? "seal-row-selected" : "",
          ]
            .filter(Boolean)
            .join(" "),
          "aria-current": isSelected ? "true" : undefined,
          onClick: () => openDetail(item.kind, item.id),
        },
        renderItemCheckbox(item, isChecked),
        hasThumb
          ? h("img", {
              src: thumbSrc,
              className: "seal-evidence-thumb",
              loading: "lazy",
              alt: item.title,
            })
          : h("div", { className: "seal-evidence-thumb-empty" }, t("noImages")),
        h(
          "div",
          { className: "seal-evidence-main" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h("h3", null, item.title),
            renderDetailsButton(item, isSelected),
          ),
          h(
            "div",
            { className: "seal-row" },
            item.type && h("span", { className: "seal-badge" }, item.type),
            item.number && h("span", { className: "seal-badge" }, item.number),
            h(
              "span",
              { className: validityBadgeClass(item.validity) },
              item.validUntil &&
                item.validUntil !== "长期" &&
                item.validUntil !== "不适用"
                ? `${t(item.validity as DictionaryKey)} · ${item.validUntil}`
                : t(item.validity as DictionaryKey),
            ),
            h(
              "span",
              {
                className: `seal-badge ${item.verified ? "seal-badge-ok" : "seal-badge-warn"}`,
              },
              t(item.verified ? "verified" : "unverified"),
            ),
            (item.imageCount ?? 0) > 0 &&
              h(
                "span",
                { className: "seal-badge seal-badge-info" },
                `${item.imageCount} ${t("imagesCount")}`,
              ),
            item.policy?.inclusion === "always" &&
              h(
                "span",
                { className: "seal-badge seal-badge-warn" },
                t("badgeAlways"),
              ),
          ),
        ),
      );
    };

    const renderMaterialCard = (
      item: any,
      isSelected: boolean,
      isChecked: boolean,
    ) =>
      h(
        "article",
        {
          key: item.id,
          className: [
            "seal-card-compact",
            "seal-clickable-card",
            isChecked ? "seal-card-checked" : "",
            isSelected ? "seal-row-selected" : "",
          ]
            .filter(Boolean)
            .join(" "),
          "aria-current": isSelected ? "true" : undefined,
          onClick: () => openDetail(item.kind, item.id),
        },
        h(
          "div",
          { className: "seal-material-card-row" },
          renderItemCheckbox(item, isChecked),
          h(
            "div",
            { className: "seal-material-card-main seal-row seal-between" },
            h(
              "div",
              { className: "seal-stack-sm" },
              h("h3", null, item.title),
              h(
                "div",
                { className: "seal-row" },
                h("span", { className: "seal-badge" }, t("material")),
                h(
                  "span",
                  { className: "seal-badge" },
                  t("verificationNotRequired"),
                ),
                (item.imageCount ?? 0) > 0 &&
                  h(
                    "span",
                    { className: "seal-badge seal-badge-info" },
                    `${item.imageCount} ${t("imagesCount")}`,
                  ),
                item.policy?.inclusion === "always" &&
                  h(
                    "span",
                    { className: "seal-badge seal-badge-warn" },
                    t("badgeAlways"),
                  ),
                item.policy?.reuseMode === "verbatim" &&
                  h(
                    "span",
                    { className: "seal-badge seal-badge-info" },
                    t("badgeVerbatim"),
                  ),
              ),
            ),
            renderDetailsButton(item, isSelected),
          ),
        ),
      );

    const renderCatalogSection = (kind: "record" | "material") => {
      if (!catalog) return null;
      const isRecord = kind === "record";
      const totalCount = isRecord ? catalog.evidenceCount : catalog.materialCount;
      const alwaysToggle = h(
        "button",
        {
          type: "button",
          className: "seal-section-chip",
          "aria-pressed": inclusion === "always",
          onClick: () => {
            setInclusion((value) => (value === "always" ? "" : "always"));
            setOffset(0);
          },
        },
        t("onlyAlways"),
      );

      const content =
        totalCount === 0
          ? h(
              "div",
              { className: "seal-empty-hero" },
              h(
                "h3",
                null,
                t(isRecord ? "evidenceEmptyTitle" : "materialsEmptyTitle"),
              ),
              h(
                "p",
                { className: "seal-muted" },
                t(isRecord ? "evidenceEmptyDesc" : "materialsEmptyDesc"),
              ),
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-primary",
                  onClick: () => setShowIngest(true),
                },
                t("importMaterials"),
              ),
            )
          : h(
              isRecord ? "div" : React.Fragment,
              isRecord ? { className: "seal-stack" } : null,
              h(
                "div",
                { className: "seal-toolbar" },
                h("input", {
                  className: "seal-toolbar-search",
                  value: query,
                  placeholder: t("search"),
                  "aria-label": t("search"),
                  onChange: (event: any) => {
                    setQuery(event.target.value);
                    setOffset(0);
                  },
                }),
                isRecord &&
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-section-chip",
                      "aria-pressed": verified === "no",
                      onClick: () => {
                        setVerified((value) => (value === "no" ? "" : "no"));
                        setOffset(0);
                      },
                    },
                    t("onlyUnverified"),
                  ),
                alwaysToggle,
                isRecord
                  ? h(
                      "select",
                      {
                        className: "seal-toolbar-select",
                        value: validity,
                        "aria-label": t("allValidity"),
                        onChange: (event: any) => {
                          setValidity(event.target.value);
                          setOffset(0);
                        },
                      },
                      h("option", { value: "" }, t("allValidity")),
                      ...[
                        "valid",
                        "expiring_soon",
                        "expired",
                        "unknown",
                        "not_applicable",
                      ].map((key) =>
                        h(
                          "option",
                          { key, value: key },
                          t(key as DictionaryKey),
                        ),
                      ),
                    )
                  : h(
                      "button",
                      {
                        type: "button",
                        className: "seal-section-chip",
                        "aria-pressed": reuseMode === "verbatim",
                        onClick: () => {
                          setReuseMode((value) =>
                            value === "verbatim" ? "" : "verbatim",
                          );
                          setOffset(0);
                        },
                      },
                      t("onlyVerbatim"),
                    ),
              ),
              isRecord &&
                evidenceTypes.length > 0 &&
                h(
                  "div",
                  { className: "seal-section-bar", role: "group" },
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-section-chip",
                      "aria-pressed": type === "",
                      onClick: () => {
                        setType("");
                        setOffset(0);
                      },
                    },
                    t("allTypes"),
                  ),
                  ...evidenceTypes.map((value: string) =>
                    h(
                      "button",
                      {
                        key: value,
                        type: "button",
                        className: "seal-section-chip",
                        "aria-pressed": type === value,
                        onClick: () => {
                          setType(value);
                          setOffset(0);
                        },
                      },
                      value,
                    ),
                  ),
                ),
              batchStatus && h("p", { className: "seal-notice" }, batchStatus),
              !catalog.items.length
                ? h("p", { className: "seal-muted" }, t("empty"))
                : h(
                    "div",
                    { className: "seal-stack-sm" },
                    renderSelectionToolbar(),
                    ...catalog.items.map((item: any) => {
                      const isSelected =
                        detail?.kind === item.kind && detail?.id === item.id;
                      const isChecked = selectedIds.has(item.id);
                      return isRecord
                        ? renderRecordCard(item, isSelected, isChecked)
                        : renderMaterialCard(item, isSelected, isChecked);
                    }),
                    renderBatchActionBar(kind),
                  ),
              (offset > 0 || catalog.nextOffset !== null) &&
                h(
                  "div",
                  { className: "seal-row" },
                  h(
                    "button",
                    {
                      className: "seal-btn-sm",
                      disabled: offset === 0,
                      onClick: () =>
                        setOffset((value) => Math.max(0, value - 25)),
                    },
                    t("previous"),
                  ),
                  h(
                    "button",
                    {
                      className: "seal-btn-sm",
                      disabled: catalog.nextOffset === null,
                      onClick: () => setOffset(catalog.nextOffset),
                    },
                    t("next"),
                  ),
                ),
            );

      if (isRecord) return content;
      return h(
        "div",
        { className: "seal-stack" },
        h(
          "div",
          { className: "seal-callout" },
          h("span", { className: "seal-small" }, t("materialsNotice")),
        ),
        content,
      );
    };

    return h(
      "section",
      { className: "seal-stack" },
      h(
        "div",
        { className: "seal-vault-header" },
        h(
          "div",
          { className: "seal-row seal-between" },
          h(
            "div",
            { className: "seal-vault-switcher" },
            h(
              "select",
              {
                "aria-label": t("vault"),
                value: vaultId,
                onChange: (event: any) => switchVault(event.target.value),
              },
              ...props.overview.vaults.map((item) =>
                h(
                  "option",
                  { key: item.vaultId, value: item.vaultId },
                  item.error
                    ? `${item.vaultId} (${t("unavailable")})`
                    : (item.name ?? item.vaultId),
                ),
              ),
            ),
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-sm",
                disabled: vaultDelete.busy,
                onClick: () => setShowCreateVault((value) => !value),
              },
              t("addVault"),
            ),
            vaultId &&
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-danger seal-btn-sm",
                  disabled: action.busy || vaultDelete.busy,
                  onClick: () => vaultDelete.open(vaultId),
                },
                t("deleteVault"),
              ),
          ),
          h(
            "div",
            { className: "seal-row" },
            (() => {
              const toggle = importToggleState(ingestOpen);
              return h(
                "button",
                {
                  type: "button",
                  className:
                    toggle.variant === "primary"
                      ? "seal-btn-primary seal-btn-sm"
                      : "seal-btn-sm",
                  "aria-expanded": ingestOpen,
                  disabled: Boolean(selectedVault?.error),
                  onClick: () => setShowIngest(!ingestOpen),
                },
                t(toggle.labelKey),
              );
            })(),
          ),
        ),
        showCreateVault &&
          h(
            "div",
            { className: "seal-row" },
            h("input", {
              value: name,
              placeholder: t("vaultPlaceholder"),
              "aria-label": t("vaultName"),
              style: { flex: "1 1 200px" },
              onChange: (event: any) => setName(event.target.value),
            }),
            h(
              "button",
              {
                className: "seal-btn-primary seal-btn-sm",
                disabled: action.busy || !name.trim(),
                onClick: () =>
                  action.run(async () => {
                    const vault = await api("kb", {
                      action: "create",
                      name,
                    });
                    setVaultId(vault.vaultId);
                    setName("");
                    setShowCreateVault(false);
                    setShowIngest(true);
                    props.reload();
                  }),
              },
              t("newVault"),
            ),
            h(
              "button",
              {
                className: "seal-btn-ghost seal-btn-sm",
                onClick: () => setShowCreateVault(false),
              },
              t("cancel"),
            ),
          ),
        vaultId &&
          renderDeleteConfirm({
            active: vaultDelete.targetKey === vaultId,
            prompt: `${t("deleteVaultPrompt")}${selectedVault?.name ? `（${selectedVault.name}）` : ""}`,
            busy: vaultDelete.busy,
            error: vaultDelete.error,
            onCancel: vaultDelete.close,
            onConfirm: () =>
              void vaultDelete.confirm(vaultId, async () => {
                const deletedId = vaultId;
                await api("kb", {
                  action: "delete_vault",
                  vaultId: deletedId,
                });
                updateIngestSkipped(deletedId, []);
                const nextId = nextSelectedVaultId(
                  props.overview.vaults,
                  deletedId,
                );
                setVaultId(nextId);
                setSubTab("subject");
                setQuery("");
                setType("");
                setValidity("");
                setVerified("");
                setOffset(0);
                setIssueOffset(0);
                setDetail(null);
                setShowIngest(null);
                setShowCreateVault(false);
                setBatchDeleteNotice("");
                batchDelete.reset();
                clearBatchDrawerState();
                props.reload();
              }),
          }),
        selectedVault?.error
          ? h(
              "div",
              { className: "seal-error" },
              `${selectedVault.vaultId}：${selectedVault.error}`,
            )
          : h(
              "div",
              { className: "seal-metric-row" },
              h(
                "button",
                {
                  type: "button",
                  className: `seal-badge ${subjectVerified ? "seal-badge-ok" : "seal-badge-warn"}`,
                  onClick: () => switchSubTab("subject"),
                },
                t(subjectVerified ? "subjectReady" : "subjectNeedsWork"),
              ),
              h(
                "button",
                {
                  type: "button",
                  className: "seal-metric-pill",
                  onClick: () => switchSubTab("evidence"),
                },
                `${t("tabEvidence")} ${evidenceCount}`,
              ),
              h(
                "button",
                {
                  type: "button",
                  className: "seal-metric-pill",
                  onClick: () => switchSubTab("materials"),
                },
                `${t("tabMaterials")} ${materialCount}`,
              ),
              (() => {
                const tone = unverifiedBadgeTone({
                  recordCount: evidenceCount + materialCount,
                  subjectVerified,
                  unverified: unverifiedCount,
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
                  `${t("unverified")} ${unverifiedCount}`,
                );
              })(),
            ),
      ),

      !selectedVault?.error &&
        ingestOpen &&
        h(
          "div",
          { className: "seal-card seal-stack" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h("h2", { style: { margin: 0 } }, t("ingest")),
            !isVaultEmpty &&
              h(
                "button",
                {
                  type: "button",
                  className: "seal-btn-ghost seal-btn-sm",
                  onClick: () => setShowIngest(false),
                },
                t("cancel"),
              ),
          ),
          h(FilePicker, {
            label: t("ingestHint"),
            allowAny: true,
            onFiles: setFiles,
          }),
          h(rt.SelectedFileChips, {
            files,
            onRemove: (index: number) =>
              setFiles((previous) => previous.filter((_, idx) => idx !== index)),
          }),
          h(
            "label",
            null,
            t("ingestPathLabel"),
            h("input", {
              value: ingestPath,
              placeholder: t("ingestPathPlaceholder"),
              onChange: (event: any) => setIngestPath(event.target.value),
            }),
          ),
          h(
            "div",
            { className: "seal-row" },
            h(
              "button",
              {
                type: "button",
                className: "seal-btn-primary",
                disabled:
                  action.busy ||
                  !catalog ||
                  (!files.length && !ingestPath.trim()),
                onClick: () => runIngest(true),
              },
              t("importAndClassify"),
            ),
            h(
              "button",
              {
                type: "button",
                disabled:
                  action.busy || (!files.length && !ingestPath.trim()),
                onClick: () => runIngest(false),
              },
              t("importOnly"),
            ),
          ),
        ),

      !selectedVault?.error &&
        ingestSkipped.length > 0 &&
        h(
          "div",
          {
            className: "seal-callout seal-callout-warn",
            role: "status",
          },
          h(
            "div",
            { className: "seal-callout-body" },
            h(
              "strong",
              { className: "seal-small" },
              `${t("ingestSkipped")}（${ingestSkipped.length}）`,
            ),
            ...ingestSkipped.map((item, idx) =>
              h(
                "span",
                { key: idx, className: "seal-small" },
                `${item.source}：${item.reason}`,
              ),
            ),
          ),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-ghost seal-btn-sm",
              "aria-label": t("cancel"),
              onClick: () => updateIngestSkipped(vaultId, []),
            },
            "×",
          ),
        ),

      !selectedVault?.error &&
        batchDeleteNotice &&
        h(
          "div",
          { className: "seal-callout", role: "status" },
          h("span", { className: "seal-small" }, batchDeleteNotice),
          h(
            "button",
            {
              type: "button",
              className: "seal-btn-ghost seal-btn-sm",
              "aria-label": t("cancel"),
              onClick: () => setBatchDeleteNotice(""),
            },
            "×",
          ),
        ),

      !selectedVault?.error &&
        pendingBatches.length > 0 &&
        h(
          "div",
          { className: "seal-stack" },
          ...pendingBatches.map((item: any) => {
            const isOpen = openBatchId === item.batchId;
            return h(
              "article",
              { key: item.batchId, className: "seal-pending-banner" },
              h(
                "div",
                { className: "seal-row seal-between" },
                h(
                  "div",
                  { className: "seal-stack-sm" },
                  h(
                    "div",
                    { className: "seal-row" },
                    h("strong", null, formatBatchSources(item.sources)),
                    h(
                      "span",
                      { className: "seal-badge seal-badge-warn" },
                      `${t("pendingSlicesProgress")} ${item.pendingCount} / ${item.totalCandidates} ${t("slicesUnit")}`,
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
                      disabled: action.busy || batchDelete.busy,
                      onClick: () => {
                        if (isOpen) {
                          clearBatchDrawerState();
                        } else {
                          void action.run(() =>
                            loadBatchSlicePage(item.batchId),
                          );
                        }
                      },
                    },
                    t(isOpen ? "hideSlices" : "viewSlices"),
                  ),
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-btn-primary seal-btn-sm",
                      disabled:
                        action.busy || batchDelete.busy || !catalog,
                      onClick: () =>
                        action.run(
                          () =>
                            startClassifySession(
                              item.batchId,
                              catalog.root,
                            ),
                          t("sent"),
                        ),
                    },
                    t("classifyNow"),
                  ),
                  h(
                    "button",
                    {
                      type: "button",
                      className: "seal-btn-danger seal-btn-sm",
                      disabled: action.busy || batchDelete.busy,
                      onClick: () => batchDelete.open(item.batchId),
                    },
                    t("deleteBatch"),
                  ),
                ),
              ),
              renderDeleteConfirm({
                active: batchDelete.targetKey === item.batchId,
                prompt: `${t("deleteBatchPrompt")}（${formatBatchSources(item.sources)}）`,
                busy: batchDelete.busy,
                error: batchDelete.error,
                onCancel: batchDelete.close,
                onConfirm: () =>
                  void batchDelete.confirm(item.batchId, async () => {
                    const res = await api("kb", {
                      action: "delete_batch",
                      vaultId,
                      batchId: item.batchId,
                    });
                    if (openBatchId === item.batchId) {
                      clearBatchDrawerState();
                    }
                    setBatchDeleteNotice(
                      formatDeleteBatchNotice(res, uiLocale),
                    );
                    resource.reload();
                    props.reload();
                  }),
              }),
              isOpen &&
                batchPage &&
                batchPage.batchId === item.batchId &&
                h(
                  "div",
                  { className: "seal-stack seal-divider" },
                  h(
                    "div",
                    { className: "seal-slice-layout" },
                    h(
                      "div",
                      { className: "seal-stack-sm" },
                      h(
                        "div",
                        { className: "seal-slice-list" },
                        ...batchPage.candidates.map((cand: any) =>
                          h(
                            "button",
                            {
                              key: cand.id,
                              type: "button",
                              className: "seal-slice-row",
                              "aria-current":
                                selectedCandidateId === cand.id
                                  ? "true"
                                  : undefined,
                              onClick: () => {
                                void selectCandidate(cand.id);
                              },
                            },
                            h(
                              "div",
                              {
                                className: "seal-row seal-between",
                                style: { width: "100%" },
                              },
                              h(
                                "strong",
                                null,
                                cand.title || t("pendingUnnamed"),
                              ),
                              h(
                                "div",
                                { className: "seal-row" },
                                cand.sourceType &&
                                  h(
                                    "span",
                                    { className: "seal-badge" },
                                    sourceTypeLabel(cand.sourceType),
                                  ),
                                cand.imageCount > 0 &&
                                  h(
                                    "span",
                                    {
                                      className:
                                        "seal-badge seal-badge-info",
                                    },
                                    `${cand.imageCount} ${t("imagesCount")}`,
                                  ),
                                cand.processed &&
                                  h(
                                    "span",
                                    {
                                      className:
                                        "seal-badge seal-badge-ok",
                                    },
                                    t("sliceProcessed"),
                                  ),
                              ),
                            ),
                            formatCandidateLocation(
                              cand.source,
                              cand.location,
                            ) &&
                              h(
                                "span",
                                { className: "seal-small" },
                                formatCandidateLocation(
                                  cand.source,
                                  cand.location,
                                ),
                              ),
                          ),
                        ),
                      ),
                      (afterHistory.length > 0 || batchPage.nextAfter) &&
                        h(
                          "div",
                          { className: "seal-row" },
                          h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-sm",
                              disabled:
                                action.busy || afterHistory.length === 0,
                              onClick: () =>
                                action.run(async () => {
                                  const prevHistory = afterHistory.slice(
                                    0,
                                    -1,
                                  );
                                  const prevCursor = afterHistory.at(-1);
                                  await loadBatchSlicePage(
                                    item.batchId,
                                    prevCursor,
                                    prevHistory,
                                  );
                                }),
                            },
                            t("previous"),
                          ),
                          h(
                            "button",
                            {
                              type: "button",
                              className: "seal-btn-sm",
                              disabled:
                                action.busy || !batchPage.nextAfter,
                              onClick: () =>
                                action.run(async () => {
                                  await loadBatchSlicePage(
                                    item.batchId,
                                    batchPage.nextAfter,
                                    [...afterHistory, batchAfter],
                                  );
                                }),
                            },
                            t("next"),
                          ),
                        ),
                    ),
                    h(
                      "div",
                      { className: "seal-slice-preview" },
                      candidateLoading
                        ? h("p", { className: "seal-muted" }, t("loading"))
                        : candidateError
                          ? h(
                              "p",
                              { className: "seal-error", role: "alert" },
                              candidateError,
                            )
                          : candidateDetail &&
                              candidateDetail.id === selectedCandidateId
                            ? (() => {
                                const previewText =
                                  formatCandidatePreviewBody(
                                    candidateDetail.body ?? "",
                                  );
                                return h(
                                  React.Fragment,
                                  null,
                                  h(
                                    "div",
                                    { className: "seal-row seal-between" },
                                    h(
                                      "h3",
                                      null,
                                      candidateDetail.fields?.title ??
                                        t("pendingUnnamed"),
                                    ),
                                    candidateDetail.fields?.sourceType &&
                                      h(
                                        "span",
                                        { className: "seal-badge" },
                                        sourceTypeLabel(
                                          candidateDetail.fields.sourceType,
                                        ),
                                      ),
                                  ),
                                  formatCandidateLocation(
                                    candidateDetail.fields?.source,
                                    candidateDetail.fields?.location,
                                  ) &&
                                    h(
                                      "span",
                                      { className: "seal-small" },
                                      formatCandidateLocation(
                                        candidateDetail.fields.source,
                                        candidateDetail.fields.location,
                                      ),
                                    ),
                                  candidateImages(candidateDetail).length >
                                    0 &&
                                    h(
                                      "div",
                                      { className: "seal-thumb-grid" },
                                      ...candidateImages(
                                        candidateDetail,
                                      ).map(
                                        (
                                          imgPath: string,
                                          index: number,
                                        ) => {
                                          const href = `/api/seal/kb-file?${new URLSearchParams({ vaultId, kind: "candidate", id: candidateDetail.id, index: String(index) })}`;
                                          return h(
                                            "a",
                                            {
                                              key: `${imgPath}:${index}`,
                                              className: "seal-thumb-card",
                                              href,
                                              target: "_blank",
                                              rel: "noreferrer",
                                            },
                                            h("img", {
                                              src: href,
                                              className: "seal-thumb-img",
                                              loading: "lazy",
                                              alt:
                                                imgPath
                                                  .split("/")
                                                  .at(-1) ??
                                                t("imagesCount"),
                                            }),
                                            h(
                                              "span",
                                              null,
                                              imgPath.split("/").at(-1),
                                            ),
                                          );
                                        },
                                      ),
                                    ),
                                  previewText &&
                                    h("pre", null, previewText),
                                );
                              })()
                            : h(
                                "p",
                                { className: "seal-muted" },
                                t("selectSliceHint"),
                              ),
                    ),
                  ),
                ),
            );
          }),
        ),

      !selectedVault?.error &&
        h(
          "div",
          { className: "seal-stack" },
          h(
            "div",
            { className: "seal-row seal-between" },
            h(
              "nav",
              { className: "seal-segmented", role: "tablist" },
              ...[
                ["subject", t("tabSubject")],
                ["evidence", `${t("tabEvidence")} (${evidenceCount})`],
                ["materials", `${t("tabMaterials")} (${materialCount})`],
              ].map(([key, label]) =>
                h(
                  "button",
                  {
                    key,
                    type: "button",
                    role: "tab",
                    "aria-selected": subTab === key,
                    onClick: () =>
                      switchSubTab(
                        key as "subject" | "evidence" | "materials",
                      ),
                  },
                  label,
                ),
              ),
            ),
            shouldShowReferenceDateHint(subTab) &&
              h("span", { className: "seal-small" }, t("referenceDate")),
          ),
          resourceStatus(resource),
          subTab === "subject" &&
            h(KnowledgeDetail, {
              key: `${vaultId}:subject:subject`,
              vaultId,
              kind: "subject",
              id: "subject",
              issues: catalog?.issues ?? [],
              overviewSubjectVerified: selectedVault?.subjectVerified,
              refreshTick: props.refreshTick,
              reload: () => {
                resource.reload();
                props.reload();
              },
            }),
                (subTab === "evidence" || subTab === "materials") &&
                  catalog &&
                  renderCatalogSection(subTab === "evidence" ? "record" : "material"),
          catalog &&
            catalog.issueCount > 0 &&
            h(
              "details",
              null,
              h(
                "summary",
                null,
                `${t("healthIssues")} · ${catalog.issueCount}`,
              ),
              h(
                "div",
                { className: "seal-stack-sm", style: { marginTop: 8 } },
                ...catalog.issues.map((issue: any, index: number) =>
                  h(
                    "div",
                    { key: index, className: "seal-row" },
                    h(
                      "button",
                      {
                        type: "button",
                        className: "seal-btn-sm",
                        onClick: () => {
                          if (issue.kind === "subject") {
                            switchSubTab("subject");
                          } else if (issue.kind === "record") {
                            confirmNavigateFromDetail(() => {
                              setSubTab("evidence");
                              setOffset(0);
                              setDetail({
                                kind: "record",
                                id: issue.id,
                              });
                            });
                          } else if (issue.kind === "material") {
                            confirmNavigateFromDetail(() => {
                              setSubTab("materials");
                              setOffset(0);
                              setDetail({
                                kind: "material",
                                id: issue.id,
                              });
                            });
                          }
                        },
                      },
                      issue.field
                        ? issue.field in zh
                          ? t(issue.field as DictionaryKey)
                          : kbFieldLabel(issue.field, uiLocale)
                        : issue.kind === "subject"
                          ? t("tabSubject")
                          : t("details"),
                    ),
                    h(
                      "span",
                      { className: "seal-small" },
                      formatHealthIssueMessage(issue, uiLocale),
                    ),
                  ),
                ),
                (issueOffset > 0 || catalog.nextIssueOffset !== null) &&
                  h(
                    "div",
                    { className: "seal-row" },
                    h(
                      "button",
                      {
                        className: "seal-btn-sm",
                        disabled: issueOffset === 0,
                        onClick: () =>
                          setIssueOffset(Math.max(0, issueOffset - 25)),
                      },
                      t("previous"),
                    ),
                    h(
                      "button",
                      {
                        className: "seal-btn-sm",
                        disabled: catalog.nextIssueOffset === null,
                        onClick: () =>
                          setIssueOffset(catalog.nextIssueOffset),
                      },
                      t("next"),
                    ),
                  ),
              ),
            ),
        ),
      actionStatus(action),
      detail &&
        (detail.kind === "record" || detail.kind === "material") &&
        (() => {
          const drawerItems =
            catalog &&
            ((subTab === "evidence" && detail.kind === "record") ||
              (subTab === "materials" && detail.kind === "material"))
              ? ((catalog.items ?? []) as Array<{
                  kind: string;
                  id: string;
                }>)
              : [];
          const activeIndex = drawerItems.findIndex(
            (item) =>
              item.kind === detail.kind && item.id === detail.id,
          );
          const prevItem =
            activeIndex > 0 ? drawerItems[activeIndex - 1] : null;
          const nextItem =
            activeIndex >= 0 && activeIndex < drawerItems.length - 1
              ? drawerItems[activeIndex + 1]
              : null;
          return h(
            "div",
            {
              className: "seal-drawer-backdrop",
              onClick: () => guardDetailLeave(() => setDetail(null)),
            },
            h(
              "div",
              {
                className: "seal-drawer-panel",
                role: "dialog",
                "aria-modal": "true",
                "aria-label": t("details"),
                onClick: (event: any) => event.stopPropagation(),
              },
              h(
                "div",
                { className: "seal-drawer-topbar" },
                h(
                  "div",
                  { className: "seal-row" },
                  activeIndex >= 0 &&
                    h(
                      React.Fragment,
                      null,
                      h(
                        "button",
                        {
                          type: "button",
                          className: "seal-btn-sm",
                          disabled: !prevItem,
                          onClick: () =>
                            prevItem &&
                            openDetail(prevItem.kind, prevItem.id),
                        },
                        t("drawerPrevItem"),
                      ),
                      h(
                        "button",
                        {
                          type: "button",
                          className: "seal-btn-sm",
                          disabled: !nextItem,
                          onClick: () =>
                            nextItem &&
                            openDetail(nextItem.kind, nextItem.id),
                        },
                        t("drawerNextItem"),
                      ),
                      h(
                        "span",
                        { className: "seal-small" },
                        `${activeIndex + 1} / ${drawerItems.length}`,
                      ),
                    ),
                ),
                h(
                  "button",
                  {
                    type: "button",
                    className: "seal-btn-sm",
                    onClick: () =>
                      guardDetailLeave(() => setDetail(null)),
                  },
                  t("closeDetail"),
                ),
              ),
              h(
                "div",
                { className: "seal-drawer-body" },
                h(KnowledgeDetail, {
                  key: `${vaultId}:${detail.kind}:${detail.id}`,
                  vaultId,
                  ...detail,
                  inDrawer: true,
                  refreshTick: props.refreshTick + detailRefreshTick,
                  onDirtyChange: (nextDirty: boolean) => {
                    detailDirtyRef.current = nextDirty;
                  },
                  onClose: () => {
                    detailDirtyRef.current = false;
                    setDetail(null);
                  },
                  reload: () => {
                    resource.reload();
                    props.reload();
                  },
                }),
              ),
            ),
          );
        })(),
    );
  }


  return Knowledge;
}
