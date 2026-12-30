export type Call = {
    id: string;
    type: "function";
    function: {
        name: string;
        arguments: string;
    };
};
export declare function completion(response: Response, onText: (part: string) => void): Promise<{
    reasoning_content?: string | undefined;
    role: string;
    content: string;
    tool_calls: {
        id: string;
        type: "function";
        function: {
            name: string;
            arguments: string;
        };
    }[];
}>;
