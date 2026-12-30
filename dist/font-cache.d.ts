type Catalog = {
    script: string;
    allowed: Set<string>;
};
export declare function createFontCache(bin: string, cache: string, temp: string, roots?: string[]): () => Promise<Catalog>;
export {};
