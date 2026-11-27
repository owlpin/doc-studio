import { webSearch } from "eve/tools/web_search";

// Provider-managed search only: the model vendor runs it server-side, so the app never fetches
// arbitrary URLs (web_fetch stays disabled). eve resolves it per model call: direct Anthropic,
// OpenAI and Gemini 3+ models get their native search; OpenAI-compatible providers (DeepSeek,
// Qwen, Kimi, relays, Ollama) don't get the tool. "native" without a fallback keeps Gateway
// models from routing searches to a third-party engine.
export default webSearch({ provider: "native" });
