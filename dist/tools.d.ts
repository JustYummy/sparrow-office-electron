import type { WordAPI, ExcelAPI, PowerPointAPI } from "./office-api";
/** Locally dispatch JSON tools. The host controls when to approve and save. */
export declare function createOfficeTools(api: WordAPI | PowerPointAPI | ExcelAPI): {
    definitions: {
        name: string;
        description: string;
        parameters: {
            type: string;
            additionalProperties: boolean;
            properties: Record<string, unknown>;
            required: string[];
        };
    }[];
    execute: (name: string, input: unknown) => Promise<import("./office-api").Snapshot<import("./office-api").ExcelSelection> | import("./office-api").Snapshot<import("./office-api").WordSelection> | import("./office-api").Snapshot<import("./office-api").SlideSelection> | {
        replaced: boolean;
    }>;
};
