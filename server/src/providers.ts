/**
 * Реестр провайдеров. Все, кроме Claude (anthropicApi.ts), — OpenAI-совместимые:
 * один и тот же POST {baseURL}/chat/completions и один формат tool_calls.
 *
 * capabilities заложены на будущее: когда появится insert_image,
 * панель будет показывать инструмент только там, где есть "images".
 */

export interface Provider {
  id: string;
  label: string;
  baseURL: string;
  envKey: string;
  models: string[];
  defaultModel: string;
  capabilities: Array<"chat" | "images">;
  /** Дополнительные заголовки, если провайдер их требует. */
  headers?: Record<string, string>;
  enabled: boolean;
  /**
   * Свой сервер без ключа. Такой провайдер включается не ключом, а явным
   * адресом в server/.env: иначе он появлялся бы в списке у всех, у кого
   * на этом порту ничего нет.
   */
  keyOptional?: boolean;
  /** Переменная server/.env с адресом, если он у каждого свой. */
  baseURLEnv?: string;
  /**
   * Сколько минут даётся задаче. У облачных провайдеров хватает пяти;
   * модель на процессоре только читает инструкции несколько минут.
   */
  taskBudgetMinutes?: number;
  /**
   * Модели не перечислены в коде, а находятся на компьютере (Ollama):
   * провайдер готов, когда найдена хотя бы одна модель с вызовом функций.
   */
  detectModels?: boolean;
}

export const PROVIDERS: Provider[] = [
  {
    id: "deepseek",
    label: "DeepSeek",
    baseURL: "https://api.deepseek.com",
    envKey: "DEEPSEEK_API_KEY",
    models: ["deepseek-flash", "deepseek-v4-pro"],
    defaultModel: "deepseek-flash",
    capabilities: ["chat"],
    enabled: true
  },
  {
    id: "moonshot",
    label: "Kimi",
    baseURL: "https://api.moonshot.ai/v1",
    envKey: "MOONSHOT_API_KEY",
    models: ["kimi-k3", "kimi-k2.7-code", "kimi-k2.7-code-highspeed", "kimi-k2.6"],
    defaultModel: "kimi-k3",
    capabilities: ["chat"],
    enabled: true
  },
  {
    id: "zai",
    label: "Z.AI",
    baseURL: "https://api.z.ai/api/paas/v4",
    envKey: "ZAI_API_KEY",
    models: ["glm-5.3", "glm-5.3-flash", "glm-5.2", "glm-5.1", "glm-5-turbo", "glm-5"],
    defaultModel: "glm-5.3",
    capabilities: ["chat", "images"],
    enabled: true
  },
  {
    id: "openai",
    label: "OpenAI",
    baseURL: "https://api.openai.com/v1",
    envKey: "OPENAI_API_KEY",
    // gpt-6-sol и gpt-6-luna добавлены 24 сентября 2026 года. Как и astra,
    // с функциями они работают только через /v1/responses — сервер переходит
    // туда сам по тексту отказа (openaiRoute.ts); вызов проверен живым запросом.
    // gpt-6.1-sol добавлена 30 сентября 2026 года по просьбе пользователя (вышла
    // 29-го, цена как у gpt-6-sol); проверена прогоном в Excel.
    // gpt-6.1-terra добавлена 27 октября 2026 года по просьбе пользователя
    // (вышла 26-го; $1 / $0,05 / $5 за 1 млн — вдвое дешевле gpt-5.6-terra).
    models: ["gpt-6.1-terra", "gpt-6.1-sol", "gpt-6-sol", "gpt-6-luna", "gpt-6-astra", "gpt-5.6-sol", "gpt-5.6-terra", "gpt-5.6-luna", "gpt-5.5", "gpt-5.4"],
    defaultModel: "gpt-5.6-terra",
    capabilities: ["chat", "images"],
    enabled: true
  },
  {
    // Claude напрямую (28.10.2026, у пользователя появился ключ Anthropic).
    // Не OpenAI-совместимый: запрос и поток переводит anthropicApi.ts.
    // Цены за 1 млн: Opus 5.5 — $4/$20, Sonnet 5.5 — $2/$10, Haiku 5.5 — $0,1/$0,5,
    // Fable 5.1 — $10/$50.
    id: "anthropic",
    label: "Claude",
    baseURL: "https://api.anthropic.com",
    envKey: "ANTHROPIC_API_KEY",
    models: ["claude-opus-5-5", "claude-sonnet-5-5", "claude-haiku-5-5", "claude-fable-5-1"],
    defaultModel: "claude-opus-5-5",
    capabilities: ["chat"],
    enabled: true
  },
  {
    id: "xai",
    label: "Grok",
    baseURL: "https://api.x.ai/v1",
    envKey: "XAI_API_KEY",
    // grok-4.7 добавлена 24 сентября 2026 года, вызов инструмента проверен.
    models: ["grok-4.7", "grok-4.6", "grok-4.20-0309-reasoning", "grok-4.20-0309-non-reasoning", "grok-4.5", "grok-4.3"],
    defaultModel: "grok-4.6",
    capabilities: ["chat", "images"],
    enabled: true
  },
  {
    id: "openrouter",
    label: "OpenRouter",
    baseURL: "https://openrouter.ai/api/v1",
    envKey: "OPENROUTER_API_KEY",
    // Каталог OpenRouter — сотни моделей, и поддержка функций там заявлена
    // шире, чем работает на деле. Этот список отобран вручную 16 сентября
    // 2026 года: каждая модель вызвана живым запросом с tool_choice required
    // и действительно вернула вызов инструмента. Отсеяны: gemini-3.5-flash
    // и gemini-3.1-pro-preview отвечали текстом даже принудительно,
    // thinkingmachines/inkling:free отдаёт 403 вне своих клиентов,
    // nex-n2.5-mini:free не ответил за минуту. Варианты :batch не включены:
    // они асинхронные и для интерактивной панели не годятся.
    //
    // anthropic/claude-opus-5.5 добавлена 24 сентября 2026 года. Принудительный
    // tool_choice она отклоняет («type tool and any are not supported»), при
    // auto — а сервер шлёт только auto — вызывает инструмент как положено.
    //
    // anthropic/claude-sonnet-5.5 добавлена 29 сентября 2026 года по просьбе
    // пользователя (вышла 28-го, цена как у sonnet-5); проверена прогоном в Excel.
    models: [
      // Claude
      "anthropic/claude-opus-5.5",
      "anthropic/claude-sonnet-5.5",
      "anthropic/claude-opus-5",
      "anthropic/claude-sonnet-5",
      "anthropic/claude-haiku-4.5",
      "anthropic/claude-fable-5.1",
      // Gemini
      "google/gemini-3.8-flash",
      "google/gemini-3.7-flash",
      "google/gemini-3.5-flash-lite",
      "google/gemini-2.5-flash",
      // Mistral
      "mistralai/mistral-large-2512",
      "mistralai/mistral-medium-3-5",
      "mistralai/mistral-small-2603",
      "mistralai/ministral-8b-2512",
      // Бесплатные. Пересмотрены 29 сентября 2026 года прогоном в Excel
      // (формула, сводная, подсветка, аудит): dots-3 и ling-3.0-flash-sante —
      // 4 из 4, nemotron-3-ultra — 3 из 4 (четвёртая сорвалась на перегрузке
      // у Nvidia). Убраны: nex-n2.5-pro и ling-3.0-flash-vl перестали быть
      // бесплатными (404), nemotron-3.5-lightning — 1 из 4 (имя листа в
      // адресе), после исправления адресов — 0 из 4 по времени ожидания.
      // qwen3.8-27b, gemma-4-31b, laguna-s-2.1 и nemotron-3-super проверить
      // не удалось: 429 и перегрузка у поставщика.
      "dots-studio/dots-3-note-preview:free",
      "inclusionai/ling-3.0-flash-sante:free",
      "nvidia/nemotron-3-ultra-550b-a55b:free"
    ],
    defaultModel: "anthropic/claude-sonnet-5",
    capabilities: ["chat"],
    headers: {
      "HTTP-Referer": "https://localhost:3000",
      "X-Title": "Excel AI pane"
    },
    enabled: true
  },
  {
    // Qwen3-14B на арендованном сервере пользователя: llama.cpp на процессоре,
    // доступ через SSH-туннель на 127.0.0.1:8080. Подключён 19 сентября 2026
    // года; вызов инструментов проверен запросом с нашими инструкциями.
    // На процессоре вход читается около 34 токенов в секунду, поэтому первый
    // шаг задачи — несколько минут, и времени на задачу дано с запасом.
    id: "qwen",
    label: "Qwen (свой сервер)",
    baseURL: "http://127.0.0.1:8080/v1",
    baseURLEnv: "QWEN_BASE_URL",
    envKey: "QWEN_API_KEY",
    keyOptional: true,
    // 19 сентября 2026 года 14B заменена на Qwen3-30B-A3B-Instruct-2507:
    // смесь экспертов, на каждом токене работают около 3 млрд параметров,
    // поэтому на процессоре генерация втрое быстрее при не худшем качестве.
    models: ["qwen3-30b-a3b-instruct"],
    defaultModel: "qwen3-30b-a3b-instruct",
    capabilities: ["chat"],
    taskBudgetMinutes: 30,
    enabled: true
  },
  {
    // Ollama на этом компьютере (29 сентября 2026 года): бесплатно и без
    // облака. Включается сама, когда Ollama запущена и в ней есть модель
    // с вызовом функций; список моделей — из Ollama (ollama.ts).
    id: "ollama",
    label: "Ollama (на этом компьютере)",
    baseURL: "http://127.0.0.1:11434/v1",
    baseURLEnv: "OLLAMA_BASE_URL",
    envKey: "OLLAMA_API_KEY",
    keyOptional: true,
    detectModels: true,
    models: [],
    defaultModel: "",
    capabilities: ["chat"],
    taskBudgetMinutes: 30,
    enabled: true
  },
  {
    id: "nvidia",
    label: "NVIDIA",
    baseURL: "https://integrate.api.nvidia.com/v1",
    envKey: "NVIDIA_API_KEY",
    models: ["nvidia/nemotron-3.5-bolt-e4b", "poolside/laguna-xs-2.1"],
    defaultModel: "nvidia/nemotron-3.5-bolt-e4b",
    capabilities: ["chat"],
    enabled: true
  }
];

/** Модели, найденные на компьютере, по провайдеру. */
const detected = new Map<string, string[]>();

export function setDetectedModels(id: string, models: string[]): void {
  detected.set(id, [...models]);
}

/** Модели провайдера: из кода или найденные на компьютере. */
export function providerModels(p: Provider): string[] {
  return p.detectModels ? detected.get(p.id) ?? [] : p.models;
}

function providerDefaultModel(p: Provider): string {
  const models = providerModels(p);
  return models.includes(p.defaultModel) ? p.defaultModel : models[0] ?? p.defaultModel;
}

/** Списки моделей меняются чаще, чем код. Проверяйте актуальность в документации провайдера. */
/** Ключи, сохранённые в панели. Подключается сервером при запуске. */
let storedKey: (id: string) => string | undefined = () => undefined;

export function setStoredKeyLookup(lookup: (id: string) => string | undefined): void {
  storedKey = lookup;
}

/** Откуда ключ: введённый в панели важнее server/.env — это последнее явное действие. */
export function keySource(p: Provider): "panel" | "env" | null {
  if (storedKey(p.id)) return "panel";
  if (process.env[p.envKey]?.trim()) return "env";
  return null;
}

/** Ключ провайдера из панели или server/.env; у своего сервера его может не быть. */
export function providerKey(p: Provider): string | undefined {
  return storedKey(p.id) || process.env[p.envKey]?.trim() || undefined;
}

/** Адрес провайдера: свой сервер берёт его из server/.env. */
export function providerBaseURL(p: Provider): string {
  const own = p.baseURLEnv ? process.env[p.baseURLEnv]?.trim() : undefined;
  return (own || p.baseURL).replace(/\/+$/, "");
}

/** Готов ли провайдер к работе: есть ключ или, для своего сервера, явный адрес. */
export function providerReady(p: Provider): boolean {
  if (!p.enabled) return false;
  if (p.detectModels) return providerModels(p).length > 0;
  if (providerKey(p)) return true;
  return Boolean(p.keyOptional && p.baseURLEnv && process.env[p.baseURLEnv]?.trim());
}

export function availableProviders() {
  return PROVIDERS.filter(providerReady).map((p) => ({
    id: p.id,
    label: p.label,
    models: providerModels(p),
    defaultModel: providerDefaultModel(p),
    capabilities: p.capabilities,
    ...(p.taskBudgetMinutes ? { taskBudgetMinutes: p.taskBudgetMinutes } : {})
  }));
}

export function getProvider(id: string): Provider | undefined {
  return PROVIDERS.find((p) => p.id === id && p.enabled);
}

export function enabledProviders(): Provider[] {
  return PROVIDERS.filter((p) => p.enabled);
}
