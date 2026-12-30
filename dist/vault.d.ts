type Config = {
    key: string;
    model: string;
};
export declare const vault: {
    has: (id: string) => boolean;
    read(id: string): Config;
    write(id: string, config: Config): void;
    remove(id: string): void;
};
export {};
