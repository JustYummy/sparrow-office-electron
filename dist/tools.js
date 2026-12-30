"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.createOfficeTools = createOfficeTools;
const id = {
    type: "string",
    description: "Use the latest selectionId from this document.",
};
function spec(name, description, properties) {
    return {
        name,
        description,
        parameters: {
            type: "object",
            additionalProperties: false,
            properties,
            required: Object.keys(properties),
        },
    };
}
/** Locally dispatch JSON tools. The host controls when to approve and save. */
function createOfficeTools(api) {
    const definitions = [
        spec("get_selection", "Read the user's current selection and get a fresh selectionId.", {}),
        spec("set_style", "Apply font changes to the selection. Returns a new selectionId.", {
            selectionId: id,
            style: {
                type: "object",
                minProperties: 1,
                additionalProperties: false,
                properties: {
                    bold: { type: "boolean" },
                    italic: { type: "boolean" },
                    fontSize: { type: "integer", minimum: 6, maximum: 96 },
                },
            },
        }),
        api.kind === "excel"
            ? spec("set_values", "Replace exactly the selected rectangular range. No formulas.", {
                selectionId: id,
                values: {
                    type: "array",
                    minItems: 1,
                    maxItems: 1000,
                    items: {
                        type: "array",
                        minItems: 1,
                        maxItems: 1000,
                        items: {
                            anyOf: [
                                { type: "string", maxLength: 10000 },
                                { type: "number" },
                            ],
                        },
                    },
                },
            })
            : spec("replace_text", "Replace selected text with one plain-text line. Apply style before replacing.", {
                selectionId: id,
                text: { type: "string", minLength: 1, maxLength: 10000 },
            }),
    ];
    async function execute(name, input) {
        const def = definitions.find((d) => d.name === name);
        if (!def)
            throw Error("UNKNOWN_TOOL");
        if (!input || typeof input !== "object" || Array.isArray(input))
            throw Error("INVALID_ARGUMENTS");
        const args = input;
        if (Object.keys(args).length !== def.parameters.required.length ||
            def.parameters.required.some((key) => !Object.hasOwn(args, key)))
            throw Error("INVALID_ARGUMENTS");
        if (name === "get_selection")
            return api.getSelection();
        if (typeof args.selectionId !== "string")
            throw Error("INVALID_ARGUMENTS");
        const sid = args.selectionId;
        if (name === "set_style")
            return api.setStyle(sid, args.style);
        if (name === "set_values" && api.kind === "excel")
            return api.setValues(sid, args.values);
        if (name === "replace_text" && api.kind !== "excel") {
            await api.replaceText(sid, args.text);
            return { replaced: true };
        }
        throw Error("UNKNOWN_TOOL");
    }
    return { definitions, execute };
}
