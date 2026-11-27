/** The subset of the OpenCode 1.x plugin contract the subscription host uses. */
export type PluginAuth = Record<string, unknown> & { type: string };

export type AuthorizeResult = {
  url: string;
  instructions?: string;
  method?: string;
  callback(): Promise<({ type: "success" } & Record<string, unknown>) | { type: "failed"; error?: string }>;
};

export type ModelEntry = {
  id?: string;
  name?: string;
  limit?: { context?: number; output?: number };
  free?: boolean;
  rate?: number;
};

export type UsageResult = {
  plan?: string;
  windows?: { name: string; used?: number; display?: string; balance?: number }[];
  balance?: string;
  until?: string;
  error?: string;
  user?: string;
};

export type PluginHooks = {
  config?(config: { provider?: Record<string, { name?: string; npm?: string; api?: string; models?: Record<string, ModelEntry> }> }): Promise<void>;
  provider?: {
    id: string;
    models?(provider: { id: string; models: Record<string, ModelEntry> }, opts: { auth?: PluginAuth }): Promise<Record<string, ModelEntry>>;
  };
  auth: {
    provider: string;
    methods: { type: string; label: string; prompts?: unknown[]; authorize(inputs?: Record<string, string>): Promise<AuthorizeResult> | AuthorizeResult }[];
    loader(getAuth: () => Promise<PluginAuth | undefined>, provider?: unknown): Promise<{ baseURL?: string; apiKey?: string; fetch?: typeof fetch }>;
    usage?(getAuth: () => Promise<PluginAuth | undefined>): Promise<UsageResult>;
  };
};

export type PluginInput = {
  client: { auth: { set(req: { path: { id: string }; body: PluginAuth }): Promise<void> } };
};

export declare function WorkBuddyAuthPlugin(input: PluginInput): Promise<PluginHooks>;
export declare function QwenWorkAuthPlugin(input: PluginInput): Promise<PluginHooks>;
