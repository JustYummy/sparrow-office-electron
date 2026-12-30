"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.completion = completion;
async function completion(response, onText) {
    let text = "", reasoning = "", done = false, size = 0;
    const calls = new Map();
    function ingest(packet, complete = false) {
        if (packet.error)
            throw Error("模型服务返回错误。");
        const choice = packet.choices?.[0];
        if (!choice)
            return;
        if (choice.finish_reason &&
            !["stop", "tool_calls"].includes(choice.finish_reason))
            throw Error("回复不完整，未执行操作。");
        const delta = complete ? choice.message : choice.delta;
        if (typeof delta?.content === "string") {
            text += delta.content;
            onText(delta.content);
        }
        if (typeof delta?.reasoning_content === "string")
            reasoning += delta.reasoning_content;
        for (const [i, part] of (delta?.tool_calls ?? []).entries()) {
            const index = part.index ?? i;
            if (!Number.isInteger(index) || index < 0 || index >= 4)
                throw Error("工具调用数量超限。");
            const call = calls.get(index) ?? {
                id: "",
                type: "function",
                function: { name: "", arguments: "" },
            };
            call.id += part.id || "";
            call.function.name += part.function?.name || "";
            call.function.arguments += part.function?.arguments || "";
            calls.set(index, call);
        }
        if (choice.finish_reason)
            done = true;
    }
    if (!response.headers.get("content-type")?.includes("text/event-stream")) {
        ingest(await response.json(), true);
    }
    else {
        const reader = response.body?.getReader();
        if (!reader)
            throw Error("响应流为空。");
        const decoder = new TextDecoder();
        let buffer = "";
        function line(s) {
            if (!s.startsWith("data:"))
                return;
            const data = s.slice(5).trim();
            if (data === "[DONE]") {
                done = true;
                return;
            }
            if (data)
                ingest(JSON.parse(data));
        }
        try {
            while (!done) {
                const chunk = await reader.read();
                if (chunk.done) {
                    line(buffer + decoder.decode());
                    break;
                }
                size += chunk.value.byteLength;
                if (size > 2000000)
                    throw Error("回复超出大小限制。");
                buffer += decoder.decode(chunk.value, { stream: true });
                const lines = buffer.split("\n");
                buffer = lines.pop();
                for (const item of lines)
                    line(item);
            }
            if (!done)
                throw Error("回复中断，未执行操作。");
        }
        finally {
            await reader.cancel().catch(() => { });
        }
    }
    if (!text && !calls.size)
        throw Error("未收到有效回复。");
    const tool_calls = [...calls.entries()]
        .sort(([a], [b]) => a - b)
        .map(([i, c]) => ({ ...c, id: c.id || "call_" + i }));
    return {
        role: "assistant",
        content: text,
        tool_calls,
        ...(reasoning ? { reasoning_content: reasoning } : {}),
    };
}
