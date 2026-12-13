import assert from "node:assert/strict";
import { test } from "node:test";

import { WorkbookRecoveryLog } from "../src/workbook/recovery-log.ts";
import { createWriteCellsTool } from "../src/tools/write-cells.ts";
import { FakeExcelHost, withFakeExcel } from "./fixtures/excel-write-host.ts";
import type { WorkbookContext } from "../src/workbook/context.ts";
import { type RecoveryCommentThreadState } from "../src/workbook/recovery-states.ts";
import {
  RECOVERY_SETTING_KEY,
  createInMemorySettingsStore,
  findSnapshotById,
} from "./fixtures/recovery-log.ts";

void test("restore rejects legacy snapshots without workbook identity", async () => {
  const settingsStore = createInMemorySettingsStore();

  await settingsStore.set(RECOVERY_SETTING_KEY, {
    version: 1,
    snapshots: [
      {
        id: "legacy-1",
        at: 1700000000000,
        toolName: "write_cells",
        toolCallId: "call-legacy",
        address: "Sheet1!A1",
        changedCount: 1,
        cellCount: 1,
        beforeValues: [["before"]],
        beforeFormulas: [["before"]],
      },
    ],
  });

  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settingsStore.recovery),
    getWorkbookContext: (): Promise<WorkbookContext> => Promise.resolve({
      workbookId: "url_sha256:target",
      workbookName: "Target.xlsx",
      source: "document.url",
    }),
    applySnapshot: () => Promise.resolve({ values: [["old"]], formulas: [["old"]] }),
  });

  await assert.rejects(
    () => log.restore("legacy-1"),
    /missing workbook identity/i,
  );
});
void test("restore rejects when current workbook identity is unavailable", async () => {
  const settingsStore = createInMemorySettingsStore();

  await settingsStore.set(RECOVERY_SETTING_KEY, {
    version: 1,
    snapshots: [
      {
        id: "snap-1",
        at: 1700000000000,
        toolName: "write_cells",
        toolCallId: "call-1",
        address: "Sheet1!A1",
        changedCount: 1,
        cellCount: 1,
        beforeValues: [["before"]],
        beforeFormulas: [["before"]],
        workbookId: "url_sha256:origin",
      },
    ],
  });

  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settingsStore.recovery),
    getWorkbookContext: (): Promise<WorkbookContext> => Promise.resolve({
      workbookId: null,
      workbookName: null,
      source: "unknown",
    }),
    applySnapshot: () => Promise.resolve({ values: [["old"]], formulas: [["old"]] }),
  });

  await assert.rejects(
    () => log.restore("snap-1"),
    /identity is unavailable/i,
  );
});
void test("restore applies checkpoint values and creates inverse checkpoint", async () => {
  const settingsStore = createInMemorySettingsStore();

  const workbookContext: WorkbookContext = {
    workbookId: "url_sha256:workbook-b",
    workbookName: "Model.xlsx",
    source: "document.url",
  };

  let idCounter = 0;
  const createId = (): string => {
    idCounter += 1;
    return `snap-${idCounter}`;
  };

  let appliedAddress = "";
  let appliedValues: unknown[][] = [];

  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settingsStore.recovery),
    getWorkbookContext: () => Promise.resolve(workbookContext),
    now: () => 1700000001000,
    createId,
    applySnapshot: (address: string, values: unknown[][]) => {
      appliedAddress = address;
      appliedValues = values;
      return Promise.resolve({
        values: [[42]],
        formulas: [[42]],
      });
    },
  });

  const appended = await log.append({
    toolName: "fill_formula",
    toolCallId: "call-2",
    address: "Sheet2!B4",
    changedCount: 1,
    beforeValues: [[10]],
    beforeFormulas: [["=A1+A2"]],
  });

  assert.ok(appended);

  const restored = await log.restore(appended?.id ?? "");

  assert.equal(restored.address, "Sheet2!B4");
  assert.equal(restored.restoredSnapshotId, appended?.id);
  assert.equal(appliedAddress, "Sheet2!B4");
  assert.deepEqual(appliedValues, [["=A1+A2"]]);

  const snapshots = await log.listForCurrentWorkbook(10);
  assert.equal(snapshots.length, 2);

  const inverse = restored.inverseSnapshotId
    ? findSnapshotById(snapshots, restored.inverseSnapshotId)
    : null;

  assert.ok(inverse);
  assert.equal(inverse?.toolName, "restore_snapshot");
  assert.equal(inverse?.restoredFromSnapshotId, appended?.id);
});
void test("restore round-trips comment-thread states for present and absent threads", async () => {
  const scenarios: ReadonlyArray<{
    name: string;
    targetState: RecoveryCommentThreadState;
    currentState: RecoveryCommentThreadState;
  }> = [
    {
      name: "present",
      targetState: {
        exists: true,
        content: "Original thread",
        resolved: false,
        replies: ["Reply A", "Reply B"],
      },
      currentState: {
        exists: true,
        content: "Current thread",
        resolved: true,
        replies: ["Current reply"],
      },
    },
    {
      name: "absent",
      targetState: {
        exists: false,
        content: "",
        resolved: false,
        replies: [],
      },
      currentState: {
        exists: true,
        content: "Current thread before delete",
        resolved: false,
        replies: ["Keep me"],
      },
    },
  ];

  for (let index = 0; index < scenarios.length; index += 1) {
    const scenario = scenarios[index];
    if (!scenario) {
      throw new Error("Expected comment scenario.");
    }

    const settingsStore = createInMemorySettingsStore();

    const workbookContext: WorkbookContext = {
      workbookId: `url_sha256:workbook-comment-roundtrip-${index}`,
      workbookName: "CommentsRoundtrip.xlsx",
      source: "document.url",
    };

    let idCounter = 0;
    const createId = (): string => {
      idCounter += 1;
      return `snap-comment-roundtrip-${index}-${idCounter}`;
    };

    let appliedAddress = "";
    let appliedState: RecoveryCommentThreadState | null = null;

    const log = new WorkbookRecoveryLog({
      getStore: () => Promise.resolve(settingsStore.recovery),
      getWorkbookContext: () => Promise.resolve(workbookContext),
      now: () => 1700000003200 + index,
      createId,
      applySnapshot: () => Promise.resolve({ values: [[1]], formulas: [[1]] }),
      applyCommentThreadSnapshot: (address, state) => {
        appliedAddress = address;
        appliedState = state;
        return Promise.resolve(scenario.currentState);
      },
    });

    const address = `Sheet1!C${index + 10}`;
    const appended = await log.appendCommentThread({
      toolName: "comments",
      toolCallId: `call-comment-roundtrip-${scenario.name}`,
      address,
      changedCount: 1,
      commentThreadState: scenario.targetState,
    });

    assert.ok(appended, `Expected appended comment checkpoint for ${scenario.name}.`);
    if (!appended) {
      throw new Error(`Expected appended comment checkpoint for ${scenario.name}.`);
    }

    const restored = await log.restore(appended.id);

    assert.equal(restored.address, address, `Expected restored address for ${scenario.name}.`);
    assert.equal(
      restored.restoredSnapshotId,
      appended.id,
      `Expected restored snapshot id for ${scenario.name}.`,
    );
    assert.equal(appliedAddress, address, `Expected apply address for ${scenario.name}.`);
    assert.deepEqual(appliedState, scenario.targetState, `Expected applied state for ${scenario.name}.`);

    const inverse = restored.inverseSnapshotId
      ? await log.read(restored.inverseSnapshotId)
      : null;

    assert.ok(inverse, `Expected inverse snapshot for ${scenario.name}.`);
    assert.equal(inverse?.snapshotKind, "comment_thread", `Expected comment kind for ${scenario.name}.`);
    assert.equal(inverse?.restoredFromSnapshotId, appended.id, `Expected inverse source for ${scenario.name}.`);
    assert.deepEqual(
      inverse?.commentThreadState,
      scenario.currentState,
      `Expected inverse state for ${scenario.name}.`,
    );
  }
});

void test("a restore that times out sends nothing more to Excel", async () => {
  let releaseLoad: (() => void) | undefined;
  let syncsReachingExcel = 0;
  let callback: Promise<unknown> | undefined;
  const range = { values: [[1]], formulas: [[1]], load: () => undefined };
  const sheet = { id: "timeout-sheet", load: () => undefined, getRange: () => range };
  const context = {
    workbook: { worksheets: { getItem: () => sheet, getActiveWorksheet: () => sheet } },
    sync: () => {
      syncsReachingExcel += 1;
      return syncsReachingExcel === 1
        ? new Promise<void>((resolve) => { releaseLoad = resolve; })
        : Promise.resolve();
    },
  };
  const settingsStore = createInMemorySettingsStore();
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settingsStore.recovery),
    getWorkbookContext: () => Promise.resolve({
      workbookId: "url_sha256:timeout",
      workbookName: "Model.xlsx",
      source: "document.url",
    } satisfies WorkbookContext),
  });
  const appended = await log.append({
    toolName: "write_cells",
    toolCallId: "call-timeout",
    address: "Sheet1!A1",
    changedCount: 1,
    beforeValues: [["before"]],
    beforeFormulas: [["before"]],
  });
  assert.ok(appended);

  const hadExcel = Reflect.has(globalThis, "Excel");
  const previousExcel = Reflect.get(globalThis, "Excel");
  Reflect.set(globalThis, "Excel", {
    run: (fn: (host: typeof context) => Promise<unknown>) => {
      callback = fn(context).catch((error: unknown) => error);
      return Promise.reject(new Error("Timeout"));
    },
  });

  try {

    await assert.rejects(() => log.restore(appended.id), /Timeout/u);

    releaseLoad?.();
    const outcome = await callback;
    assert.equal(syncsReachingExcel, 1);
    assert.match(String(outcome), /abandoned/u);
  } finally {
    if (hadExcel) Reflect.set(globalThis, "Excel", previousExcel);
    else Reflect.deleteProperty(globalThis, "Excel");
  }
});

void test("restore without an inverse consumes the source backup in the captured workbook scope", async () => {
  const settings = createInMemorySettingsStore();
  let workbookId = "url_sha256:source";
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settings.recovery),
    getWorkbookContext: () => Promise.resolve({ workbookId, workbookName: "Book.xlsx", source: "document.url" }),
    applySnapshot: () => {
      workbookId = "url_sha256:other";
      return Promise.resolve({ values: [], formulas: [] });
    },
  });
  const snapshot = await log.append({
    toolName: "write_cells", toolCallId: "source", address: "Sheet1!A1",
    beforeValues: [[1]], beforeFormulas: [[1]],
  });
  assert.ok(snapshot);
  const result = await log.restore(snapshot.id);
  assert.equal(result.inverseSnapshotId, null);
  assert.equal(await settings.recovery.read(snapshot.id, "url_sha256:source"), null, "used source backup must be deleted from its captured scope");
});

void test("restore preview distinguishes no later edits from missing or incomplete verification", async () => {
  const store = createInMemorySettingsStore();
  let current: string[][] = [["after"]];
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(store.recovery),
    getWorkbookContext: (): Promise<WorkbookContext> => Promise.resolve({
      workbookId: "url_sha256:target", workbookName: "Target.xlsx", source: "document.url",
    }),
    readRangeState: () => Promise.resolve({ values: current, formulas: current, literalFormulaCells: [] }),
  });
  const args = { toolName: "write_cells", toolCallId: "compare", address: "Sheet1!A1", changedCount: 1, beforeValues: [["before"]], beforeFormulas: [["before"]] };
  const saved = await log.append({ ...args, afterFormulas: [["after"]] });
  const legacy = await log.append({ ...args, toolCallId: "legacy" });
  assert.ok(saved && legacy);
  assert.equal((await log.previewRestore(legacy.id)).comparison, "unavailable");
  assert.equal((await log.previewRestore(saved.id)).comparison, "checked");
  assert.equal((await log.previewRestore(saved.id)).laterEdits, null);
  current = [["different"]];
  assert.equal((await log.previewRestore(saved.id)).laterEdits?.count, 1);
  current = [[]];
  assert.equal((await log.previewRestore(saved.id)).comparison, "unavailable");
});

void test("a reviewed range restore refuses edits made after preview even when the summary looks unchanged", async () => {
  const { FakeExcelHost, withFakeExcel } = await import("./fixtures/excel-write-host.ts");
  const host = new FakeExcelHost();
  const sheet = host.sheet("Sheet1");
  const store = createInMemorySettingsStore();
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(store.recovery),
    getWorkbookContext: (): Promise<WorkbookContext> => Promise.resolve({
      workbookId: "url_sha256:target", workbookName: "Target.xlsx", source: "document.url",
    }),
  });
  const backup = await log.append({
    toolName: "write_cells", toolCallId: "stale-restore", address: "Sheet1!A1:A4", changedCount: 4,
    beforeValues: [[0], [0], [0], [0]], beforeFormulas: [[0], [0], [0], [0]], afterFormulas: [[1], [2], [3], [4]],
  });
  assert.ok(backup);
  [10, 20, 30, 40].forEach((value, index) => sheet.set(`A${index + 1}`, value));
  await withFakeExcel(host, async () => {
    const preview = await log.previewRestore(backup.id);
    assert.equal(preview.laterEdits?.count, 4);
    sheet.set("A4", 99);
    const refreshed = await log.previewRestore(backup.id);
    assert.deepEqual(refreshed.laterEdits, preview.laterEdits, "the edited cell is outside the summary sample");
    await assert.rejects(() => log.restore(backup.id, {}, preview), /changed after restore review/iu);
    assert.equal(sheet.value("A4"), 99);
    assert.ok(await log.read(backup.id), "a rejected restore must not consume the backup");

    const result = await log.restore(backup.id, {}, refreshed);
    assert.ok(result.inverseSnapshotId);
    assert.equal(sheet.value("A4"), 0);
  });
});

void test("Excel write and undo preserve formula-shaped text, zero-padded identifiers, and actual formulas", async () => {
  const settingsStore = createInMemorySettingsStore();
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settingsStore.recovery),
    getWorkbookContext: () => Promise.resolve({
      workbookId: "url_sha256:typed",
      workbookName: "Typed.xlsx",
      source: "document.url" as const,
    }),
  });
  const tool = createWriteCellsTool({
    appendAuditEntry: () => Promise.resolve(),
    appendRecoverySnapshot: (args) => log.append(args),
  });
  const host = new FakeExcelHost();
  const sheet = host.sheet("Sheet1");
  sheet.writeCell(0, 0, "'=2+2");
  sheet.writeCell(0, 1, "'0042");
  sheet.writeCell(0, 2, "=2+2");

  await withFakeExcel(host, async () => {
    await tool.execute("typed-roundtrip", {
      start_cell: "Sheet1!A1", values: [["new", "next", "last"]], allow_overwrite: true,
    });
    const [backup] = await log.listForCurrentWorkbook();
    assert.ok(backup);
    assert.equal(sheet.value("A1"), "new");
    const undone = await log.restore(backup.id);
    assert.equal(sheet.value("A1"), "=2+2");
    assert.equal(sheet.formula("A1"), "");
    assert.equal(sheet.value("B1"), "0042");
    assert.equal(sheet.formula("C1"), "=2+2");
    assert.ok(undone.inverseSnapshotId);
    await log.restore(undone.inverseSnapshotId);
    assert.equal(sheet.value("A1"), "new");
  });
});

void test("legacy formula-shaped text without native type evidence is not restored or discarded", async () => {
  const settingsStore = createInMemorySettingsStore();
  let applied = false;
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settingsStore.recovery),
    getWorkbookContext: () => Promise.resolve({
      workbookId: "url_sha256:legacy-typed",
      workbookName: "Typed.xlsx",
      source: "document.url" as const,
    }),
    applySnapshot: () => {
      applied = true;
      return Promise.resolve({ values: [["current"]], formulas: [["current"]] });
    },
  });
  const snapshot = await log.append({
    toolName: "write_cells",
    toolCallId: "legacy-ambiguous",
    address: "Sheet1!A1",
    beforeValues: [["=2+2"]],
    beforeFormulas: [["=2+2"]],
  });
  assert.ok(snapshot);
  await assert.rejects(log.restore(snapshot.id), /cannot distinguish formula-like text/iu);
  assert.equal(applied, false);
  assert.ok((await log.listForCurrentWorkbook()).some((entry) => entry.id === snapshot.id));
});

void test("an Excel restore mismatch keeps the original backup and does not claim success", async () => {
  const settingsStore = createInMemorySettingsStore();
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(settingsStore.recovery),
    getWorkbookContext: () => Promise.resolve({
      workbookId: "url_sha256:mismatched",
      workbookName: "Typed.xlsx",
      source: "document.url" as const,
    }),
  });
  const snapshot = await log.append({
    toolName: "write_cells",
    toolCallId: "mismatched-restore",
    address: "Sheet1!A1",
    beforeValues: [["0042"]],
    beforeFormulas: [["0042"]],
  });
  assert.ok(snapshot);

  const host = new FakeExcelHost();
  const sheet = host.sheet("Sheet1");
  host.afterWriteSync = () => sheet.writeCell(0, 0, 42);
  await withFakeExcel(host, async () => {
    await assert.rejects(log.restore(snapshot.id), /applied the restore, but the result could not be verified/iu);
    assert.equal(sheet.value("A1"), 42);
    const [retained] = await log.listForCurrentWorkbook();
    assert.equal(retained?.id, snapshot.id);
  });
});

void test("reviewed Undo refuses a text-to-formula change with identical displayed text", async () => {
  const { FakeExcelHost, withFakeExcel } = await import("./fixtures/excel-write-host.ts");
  const host = new FakeExcelHost();
  const sheet = host.sheet("Sheet1");
  const store = createInMemorySettingsStore();
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(store.recovery),
    getWorkbookContext: (): Promise<WorkbookContext> => Promise.resolve({
      workbookId: "url_sha256:typed-stale", workbookName: "Target.xlsx", source: "document.url",
    }),
  });
  const backup = await log.append({
    toolName: "write_cells", toolCallId: "stale-kind", address: "Sheet1!A1", changedCount: 1,
    beforeValues: [[0]], beforeFormulas: [[0]], afterFormulas: [["=A2"]],
  });
  assert.ok(backup);
  sheet.writeCell(0, 0, "'=A2");
  sheet.evaluate = () => "=A2";
  await withFakeExcel(host, async () => {
    const preview = await log.previewRestore(backup.id);
    sheet.set("A1", "=A2");
    assert.equal(sheet.value("A1"), "=A2");
    assert.equal(sheet.formula("A1"), "=A2");
    await assert.rejects(() => log.restore(backup.id, {}, preview), /changed after restore review/iu);
    assert.equal(sheet.formula("A1"), "=A2");
    assert.ok(await log.read(backup.id));
  });
});

void test("Undo counts restoring a numeric-looking text cell from a number", async () => {
  const { FakeExcelHost, withFakeExcel } = await import("./fixtures/excel-write-host.ts");
  const host = new FakeExcelHost();
  host.sheet("Sheet1").set("A1", 42);
  const store = createInMemorySettingsStore();
  const log = new WorkbookRecoveryLog({
    getStore: () => Promise.resolve(store.recovery),
    getWorkbookContext: (): Promise<WorkbookContext> => Promise.resolve({
      workbookId: "url_sha256:typed-count", workbookName: "Typed.xlsx", source: "document.url",
    }),
  });
  const backup = await log.append({
    toolName: "write_cells", toolCallId: "typed-restore", address: "Sheet1!A1", changedCount: 1,
    beforeValues: [["42"]], beforeFormulas: [["42"]], afterFormulas: [[42]],
  });
  assert.ok(backup);
  await withFakeExcel(host, async () => {
    const result = await log.restore(backup.id);
    assert.equal(host.sheet("Sheet1").value("A1"), "42");
    assert.equal(result.changedCount, 1);
  });
});
