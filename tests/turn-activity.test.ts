import type { EveMessage } from "eve/react";
import { describe, expect, it } from "vitest";
import { pendingIndicator } from "../app/lib/turn-activity";

const user: EveMessage = { id: "u", role: "user", parts: [{ type: "text", text: "将道具名称转英文" }] };
const assistant = (...parts: unknown[]) => ({ id: "a", role: "assistant", parts }) as unknown as EveMessage;
const tool = (state: string, extra: object = {}) => ({ type: "tool", callId: "c", stepIndex: 0, kind: "tool", name: "excel_edit", label: "x", state, ...extra });
const working = { working: true, waitingOnUser: false };

describe("pendingIndicator", () => {
  it("shows right after a message is sent", () => {
    expect(pendingIndicator([user], working)).toEqual({ label: "正在思考…" });
    expect(pendingIndicator([user, assistant()], working)).toEqual({ label: "正在思考…" });
  });

  it("hides while text or reasoning streams in", () => {
    expect(pendingIndicator([user, assistant({ type: "text", text: "好", state: "streaming" })], working)).toBeNull();
    expect(pendingIndicator([user, assistant({ type: "reasoning", text: "嗯", state: "streaming" })], working)).toBeNull();
  });

  it("shows between steps, once a part is done", () => {
    expect(pendingIndicator([user, assistant({ type: "reasoning", text: "嗯", state: "done" })], working)).toEqual({ label: "正在思考…" });
  });

  it("hides while a tool card spins, and says it handles the result after", () => {
    expect(pendingIndicator([user, assistant(tool("running"))], working)).toBeNull();
    expect(pendingIndicator([user, assistant(tool("completed"))], working)).toEqual({ label: "正在处理结果…" });
  });

  it("looks past parts the chat doesn't draw", () => {
    expect(pendingIndicator([user, assistant(tool("completed"), tool("running", { kind: "control" }))], working)).toEqual({
      label: "正在处理结果…",
    });
  });

  it("stays out of the way when waiting on the user or idle", () => {
    expect(pendingIndicator([user], { working: true, waitingOnUser: true })).toBeNull();
    expect(pendingIndicator([user], { working: false, waitingOnUser: false })).toBeNull();
  });
});
