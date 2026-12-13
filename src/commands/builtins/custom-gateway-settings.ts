import type { Models } from "@earendil-works/pi-ai";
import { Type } from "typebox";
import { Value } from "typebox/value";
import { getAppStorage } from "../../storage/local/app-storage.js";

import {
  DEFAULT_OPENAI_GATEWAY_CONTEXT_WINDOW,
  DEFAULT_OPENAI_GATEWAY_MAX_TOKENS,
  OLLAMA_CLOUD_URL,
  OLLAMA_LOCAL_URL,
  deleteOpenAiGatewayConfig,
  listOpenAiGatewayConfigs,
  saveOpenAiGatewayConfig,
  type OpenAiGatewayConfig,
} from "../../auth/custom-gateways.js";
import { requestConfirmationDialog } from "../../ui/confirm-dialog.js";
import {
  createButton,
  createConfigInput,
  createConfigRow,
  createToggleRow,
} from "../../ui/extensions-hub-components.js";
import { createOverlaySectionTitle } from "../../ui/overlay-dialog.js";
import { showToast } from "../../ui/toast.js";
import { t } from "../../language/index.js";

const localModelListSchema = Type.Object({ data: Type.Array(Type.Object({ id: Type.String({ minLength: 1, maxLength: 256 }) }), { maxItems: 500 }) });

interface BuildCustomGatewaySectionOptions {
  models?: Pick<Models, "getModels">;
  onProvidersChanged: () => void;
  includeHeading?: boolean;
}

function createHint(text: string): HTMLParagraphElement {
  const hint = document.createElement("p");
  hint.className = "pi-overlay-hint";
  hint.textContent = text;
  return hint;
}

function formatTokenCount(value: number): string {
  return `${value.toLocaleString()} tokens`;
}

function createGatewayCard(args: {
  gateway: OpenAiGatewayConfig;
  onEdit: (gateway: OpenAiGatewayConfig) => void;
  onDelete: (gateway: OpenAiGatewayConfig) => void;
}): HTMLElement {
  const card = document.createElement("div");
  card.className = "pi-overlay-surface pi-settings-gateway-item";

  const topRow = document.createElement("div");
  topRow.className = "pi-settings-gateway-item__top";

  const titleGroup = document.createElement("div");
  titleGroup.className = "pi-settings-gateway-item__title-group";

  const title = document.createElement("p");
  title.className = "pi-settings-gateway-item__title";
  title.textContent = args.gateway.displayName;

  const provider = document.createElement("p");
  provider.className = "pi-settings-gateway-item__provider";
  provider.textContent = args.gateway.providerName;

  titleGroup.append(title, provider);

  const actions = document.createElement("div");
  actions.className = "pi-settings-gateway-item__actions";

  const editButton = createButton(t("custom-gateway.editButton"), {
    compact: true,
    onClick: () => {
      args.onEdit(args.gateway);
    },
  });

  const deleteButton = createButton(t("custom-gateway.deleteButton"), {
    compact: true,
    danger: true,
    onClick: () => {
      args.onDelete(args.gateway);
    },
  });

  actions.append(editButton, deleteButton);
  topRow.append(titleGroup, actions);

  const endpoint = document.createElement("p");
  endpoint.className = "pi-settings-gateway-item__meta";
  endpoint.textContent = t("custom-gateway.gatewayEndpoint", { url: args.gateway.endpointUrl });

  const model = document.createElement("p");
  model.className = "pi-settings-gateway-item__meta";
  model.textContent = t("custom-gateway.gatewayModel", { id: args.gateway.modelId });

  const contextWindow = document.createElement("p");
  contextWindow.className = "pi-settings-gateway-item__meta";
  contextWindow.textContent = t("custom-gateway.gatewayContextWindow", { tokens: formatTokenCount(args.gateway.contextWindow) });

  const maxTokens = document.createElement("p");
  maxTokens.className = "pi-settings-gateway-item__meta";
  maxTokens.textContent = t("custom-gateway.gatewayMaxTokens", { tokens: formatTokenCount(args.gateway.maxTokens) });

  const keyState = document.createElement("p");
  keyState.className = "pi-settings-gateway-item__meta";
  keyState.textContent = args.gateway.apiKey.length > 0 ? t("custom-gateway.gatewayApiKeyConfigured") : t("custom-gateway.gatewayApiKeyNone");

  const connection = document.createElement("p");
  connection.className = "pi-settings-gateway-item__meta";
  connection.textContent = args.gateway.connectDirectly
    ? t("custom-gateway.gatewayConnectionDirect")
    : t("custom-gateway.gatewayConnectionProxy");

  card.append(topRow, endpoint, model, contextWindow, maxTokens, keyState, connection);
  return card;
}

export interface CustomGatewaySection {
  section: HTMLElement;
  hasUnsavedChanges: () => boolean;
}

export async function buildCustomGatewaySection(
  options: BuildCustomGatewaySectionOptions,
): Promise<CustomGatewaySection> {
  const section = document.createElement("section");
  section.className = "pi-overlay-section pi-settings-section";
  section.dataset.settingsAnchor = "custom-gateways";

  const title = createOverlaySectionTitle(t("custom-gateway.title"));
  const hint = createHint(t("custom-gateway.hint"));

  const content = document.createElement("div");
  content.className = "pi-settings-section__content";

  const presets = document.createElement("div");
  presets.className = "pi-overlay-actions";
  const localPreset = createButton(t("custom-gateway.ollama.local"), { compact: true });
  const cloudPreset = createButton(t("custom-gateway.ollama.cloud"), { compact: true });
  presets.append(localPreset, cloudPreset);

  const providerHint = createHint("");
  providerHint.hidden = true;
  const cloudKeyLink = document.createElement("a");
  cloudKeyLink.href = "https://ollama.com/settings/keys";
  cloudKeyLink.target = "_blank";
  cloudKeyLink.rel = "noopener noreferrer";
  cloudKeyLink.textContent = t("custom-gateway.ollama.getKey");
  cloudKeyLink.hidden = true;

  const formCard = document.createElement("div");
  formCard.className = "pi-overlay-surface pi-settings-gateway-form";

  const nameInput = createConfigInput({
    placeholder: t("custom-gateway.namePlaceholder"),
  });

  const endpointInput = createConfigInput({
    placeholder: t("custom-gateway.endpointPlaceholder"),
  });
  endpointInput.spellcheck = false;

  const modelInput = createConfigInput({
    placeholder: t("custom-gateway.modelPlaceholder"),
  });

  const discoverModels = createButton(t("custom-gateway.ollama.findModels"), { compact: true });
  discoverModels.hidden = true;
  const modelsList = document.createElement("datalist");
  modelsList.id = "pi-gateway-local-models";
  modelInput.setAttribute("list", modelsList.id);

  const contextWindowInput = createConfigInput({
    placeholder: String(DEFAULT_OPENAI_GATEWAY_CONTEXT_WINDOW),
    type: "number",
  });
  contextWindowInput.min = "1024";
  contextWindowInput.step = "1";
  contextWindowInput.inputMode = "numeric";

  const maxTokensInput = createConfigInput({
    placeholder: String(DEFAULT_OPENAI_GATEWAY_MAX_TOKENS),
    type: "number",
  });
  maxTokensInput.min = "1";
  maxTokensInput.step = "1";
  maxTokensInput.inputMode = "numeric";

  const apiKeyInput = createConfigInput({
    placeholder: t("custom-gateway.apiKeyPlaceholder"),
    type: "password",
  });

  const connectDirectlyToggle = createToggleRow({
    label: t("custom-gateway.connectDirectlyLabel"),
    sublabel: t("custom-gateway.connectDirectlyHint"),
  });

  connectDirectlyToggle.input.setAttribute("aria-label", t("custom-gateway.connectDirectlyLabel"));
  nameInput.setAttribute("aria-label", t("custom-gateway.configLabelName"));
  endpointInput.setAttribute("aria-label", t("custom-gateway.configLabelEndpoint"));
  modelInput.setAttribute("aria-label", t("custom-gateway.configLabelModel"));
  contextWindowInput.setAttribute("aria-label", t("custom-gateway.configLabelContextWindow"));
  maxTokensInput.setAttribute("aria-label", t("custom-gateway.configLabelMaxTokens"));
  apiKeyInput.setAttribute("aria-label", t("custom-gateway.configLabelApiKey"));

  const errorText = document.createElement("p");
  errorText.className = "pi-overlay-hint pi-overlay-text-warning";
  errorText.hidden = true;

  const formActions = document.createElement("div");
  formActions.className = "pi-overlay-actions";

  const cancelButton = createButton(t("custom-gateway.cancelButton"), {
    compact: true,
  });
  cancelButton.hidden = true;

  const saveButton = createButton(t("custom-gateway.saveGateway"), {
    compact: true,
    primary: true,
  });

  formActions.append(cancelButton, saveButton);

  formCard.append(
    createConfigRow(t("custom-gateway.configLabelName"), nameInput),
    createConfigRow(t("custom-gateway.configLabelEndpoint"), endpointInput),
    createConfigRow(t("custom-gateway.configLabelModel"), modelInput),
    discoverModels,
    modelsList,
    providerHint,
    cloudKeyLink,
    createConfigRow(t("custom-gateway.configLabelContextWindow"), contextWindowInput),
    createHint(
      t("custom-gateway.contextWindowHint"),
    ),
    createConfigRow(t("custom-gateway.configLabelMaxTokens"), maxTokensInput),
    createHint(t("custom-gateway.maxTokensHint")),
    createConfigRow(t("custom-gateway.configLabelApiKey"), apiKeyInput),
    connectDirectlyToggle.root,
    errorText,
    formActions,
  );

  const listTitle = document.createElement("p");
  listTitle.className = "pi-settings-gateway-list__title";
  listTitle.textContent = t("custom-gateway-settings.configured-gateways");

  const listHost = document.createElement("div");
  listHost.className = "pi-settings-gateway-list";

  let mutation: "idle" | "saving" | "deleting" = "idle";
  const setMutation = (next: typeof mutation): void => {
    mutation = next;
    for (const control of section.querySelectorAll<HTMLInputElement | HTMLButtonElement>("input, button")) {
      control.disabled = next !== "idle";
    }
  };
  let editingGatewayId: string | null = null;
  let gateways: OpenAiGatewayConfig[] = [];

  const setError = (message: string | null): void => {
    if (!message) {
      errorText.hidden = true;
      errorText.textContent = "";
      return;
    }

    errorText.hidden = false;
    errorText.textContent = message;
  };

  const readFormValues = (): string => JSON.stringify([
    nameInput.value,
    endpointInput.value,
    modelInput.value,
    contextWindowInput.value,
    maxTokensInput.value,
    apiKeyInput.value,
    connectDirectlyToggle.input.checked,
  ]);
  let savedFormValues = "";
  let discovery: AbortController | null = null;
  const updateProviderHints = (): void => {
    discovery?.abort();
    discovery = null;
    discoverModels.disabled = false;
    modelsList.replaceChildren();
    const local = endpointInput.value.trim() === OLLAMA_LOCAL_URL;
    const cloud = endpointInput.value.trim() === OLLAMA_CLOUD_URL;
    discoverModels.hidden = !local;
    cloudKeyLink.hidden = !cloud;
    providerHint.hidden = !local && !cloud;
    providerHint.textContent = local
      ? t("custom-gateway.ollama.localHint") : cloud ? t("custom-gateway.ollama.cloudHint") : "";
  };
  endpointInput.addEventListener("input", () => {
    if (!cloudKeyLink.hidden && endpointInput.value.trim() !== OLLAMA_CLOUD_URL) {
      apiKeyInput.value = "";
    }
    updateProviderHints();
  });

  const resetForm = (): void => {
    editingGatewayId = null;
    nameInput.value = "";
    endpointInput.value = "";
    modelInput.value = "";
    contextWindowInput.value = "";
    maxTokensInput.value = "";
    apiKeyInput.value = "";
    connectDirectlyToggle.input.checked = false;
    cancelButton.hidden = true;
    saveButton.textContent = t("custom-gateway.saveGateway");
    setError(null);
    updateProviderHints();
    savedFormValues = readFormValues();
  };

  const startEditing = (gateway: OpenAiGatewayConfig): void => {
    if (mutation !== "idle") return;
    editingGatewayId = gateway.id;
    nameInput.value = gateway.displayName;
    endpointInput.value = gateway.endpointUrl;
    modelInput.value = gateway.modelId;
    contextWindowInput.value = String(gateway.contextWindow);
    maxTokensInput.value = String(gateway.maxTokens);
    apiKeyInput.value = gateway.apiKey;
    connectDirectlyToggle.input.checked = gateway.connectDirectly;
    cancelButton.hidden = false;
    saveButton.textContent = t("custom-gateway-settings.update-gateway");
    setError(null);
    updateProviderHints();
    savedFormValues = readFormValues();
    nameInput.focus();
  };

  const startPreset = (name: string, endpoint: string): void => {
    if (mutation !== "idle") return;
    resetForm();
    nameInput.value = name;
    endpointInput.value = endpoint;
    connectDirectlyToggle.input.checked = true;
    updateProviderHints();
    modelInput.focus();
  };
  localPreset.addEventListener("click", () => startPreset(t("custom-gateway.ollama.localName"), OLLAMA_LOCAL_URL));
  cloudPreset.addEventListener("click", () => startPreset("Ollama Cloud", OLLAMA_CLOUD_URL));

  discoverModels.addEventListener("click", () => {
    if (mutation !== "idle" || discovery || endpointInput.value.trim() !== OLLAMA_LOCAL_URL) return;
    const request = new AbortController();
    discovery = request;
    discoverModels.disabled = true;
    setError(null);
    void (async () => {
      try {
        const response = await fetch(`${OLLAMA_LOCAL_URL}/models`, {
          credentials: "omit",
          redirect: "error",
          cache: "no-store",
          signal: AbortSignal.any([request.signal, AbortSignal.timeout(3000)]),
        });
        if (!response.ok) throw new Error("Local model list unavailable");
        const body: unknown = await response.json();
        if (!Value.Check(localModelListSchema, body)) throw new Error("Invalid local model list");
        if (discovery !== request || !section.isConnected) return;
        const ids = [...new Set(body.data.map(({ id }) => id))];
        modelsList.replaceChildren(...ids.map((id) => new Option(id, id)));
        if (ids.length === 0) setError(t("custom-gateway.ollama.noModels"));
        else if (ids.length === 1 && !modelInput.value) modelInput.value = ids[0] ?? "";
        else modelInput.focus();
      } catch {
        if (discovery === request && section.isConnected) setError(t("custom-gateway.ollama.cannotFind"));
      } finally {
        if (discovery === request) {
          discovery = null;
          discoverModels.disabled = mutation !== "idle";
        }
      }
    })();
  });

  const reloadGateways = async (): Promise<void> => {
    gateways = await listOpenAiGatewayConfigs(getAppStorage().customProviders);
  };

  const renderList = (): void => {
    listHost.replaceChildren();

    if (gateways.length === 0) {
      listHost.appendChild(createHint(t("custom-gateway.noGateways")));
      return;
    }

    for (const gateway of gateways) {
      listHost.appendChild(createGatewayCard({
        gateway,
        onEdit: startEditing,
        onDelete: (targetGateway) => {
          if (mutation !== "idle") return;
          setMutation("deleting");
          void (async () => {
            try {
              const confirmed = await requestConfirmationDialog({
                title: t("custom-gateway.deleteConfirmTitle"),
                message: t("custom-gateway.deleteConfirmMsg", { name: targetGateway.displayName }),
                confirmLabel: t("custom-gateway.deleteButton"),
                confirmButtonTone: "danger",
                restoreFocusOnClose: false,
              });

              if (!confirmed) {
                return;
              }

              await deleteOpenAiGatewayConfig(getAppStorage().customProviders, targetGateway.id);
              await reloadGateways();
              renderList();
              options.onProvidersChanged();
              showToast(t("custom-gateway.deletedGateway", { name: targetGateway.displayName }));

              if (editingGatewayId === targetGateway.id) {
                resetForm();
              }
            } catch (error) {
              const message = error instanceof Error ? error.message : String(error);
              showToast(t("custom-gateway.toast.deleteFailed", { message }));
            } finally {
              setMutation("idle");
            }
          })();
        },
      }));
    }
  };

  cancelButton.addEventListener("click", () => {
    if (mutation === "idle") resetForm();
  });

  saveButton.addEventListener("click", () => {
    if (mutation !== "idle") return;
    const savingGatewayId = editingGatewayId;
    setMutation("saving");
    void (async () => {
      setError(null);

      try {
        const rawContextWindow = contextWindowInput.value.trim();
        const contextWindow = rawContextWindow.length > 0
          ? Number(rawContextWindow)
          : undefined;
        const rawMaxTokens = maxTokensInput.value.trim();
        const maxTokens = rawMaxTokens.length > 0
          ? Number(rawMaxTokens)
          : undefined;

        const saved = await saveOpenAiGatewayConfig(getAppStorage().customProviders, {
          ...(savingGatewayId ? { id: savingGatewayId } : {}),
          displayName: nameInput.value,
          endpointUrl: endpointInput.value,
          modelId: modelInput.value,
          apiKey: apiKeyInput.value,
          ...(contextWindow !== undefined ? { contextWindow } : {}),
          ...(maxTokens !== undefined ? { maxTokens } : {}),
          connectDirectly: connectDirectlyToggle.input.checked,
        }, options.models);

        await reloadGateways();
        renderList();
        options.onProvidersChanged();
        showToast(
          savingGatewayId
            ? t("custom-gateway.updatedGateway", { name: saved.displayName })
            : t("custom-gateway.savedGateway", { name: saved.displayName }),
        );

        resetForm();
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        setError(message);
      } finally {
        setMutation("idle");
      }
    })();
  });

  await reloadGateways();
  renderList();
  savedFormValues = readFormValues();

  content.append(presets, formCard, listTitle, listHost);
  if (options.includeHeading !== false) {
    section.append(title, hint);
  }
  section.append(content);
  return { section, hasUnsavedChanges: () => readFormValues() !== savedFormValues };
}
