"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.vault = void 0;
const electron_1 = require("electron");
const node_path_1 = require("node:path");
const node_fs_1 = require("node:fs");
const node_crypto_1 = require("node:crypto");
function path(id) {
    if (!/^(openai|deepseek|doubao|qwen)$/.test(id))
        throw Error("未知服务商");
    return (0, node_path_1.join)(electron_1.app.getPath("userData"), "sparrow-office-ai", id + ".bin");
}
function requireStorage() {
    if (process.platform !== "darwin" || !electron_1.safeStorage.isEncryptionAvailable())
        throw Error("macOS 钥匙串不可用，无法持久保存。");
}
exports.vault = {
    has: (id) => !!electron_1.app && (0, node_fs_1.existsSync)(path(id)),
    read(id) {
        requireStorage();
        try {
            const record = JSON.parse(electron_1.safeStorage.decryptString((0, node_fs_1.readFileSync)(path(id))));
            if (record.provider !== id)
                throw Error();
            return { key: record.key, model: record.model };
        }
        catch {
            throw Error("无法读取已保存的密钥，请检查钥匙串权限或重新配置。");
        }
    },
    write(id, config) {
        requireStorage();
        const dest = path(id), temp = dest + "." + (0, node_crypto_1.randomUUID)();
        (0, node_fs_1.mkdirSync)((0, node_path_1.join)(electron_1.app.getPath("userData"), "sparrow-office-ai"), {
            recursive: true,
            mode: 0o700,
        });
        try {
            const data = electron_1.safeStorage.encryptString(JSON.stringify({ ...config, provider: id }));
            (0, node_fs_1.writeFileSync)(temp, data, { flag: "wx", mode: 0o600 });
            (0, node_fs_1.renameSync)(temp, dest);
        }
        finally {
            if ((0, node_fs_1.existsSync)(temp))
                (0, node_fs_1.unlinkSync)(temp);
        }
    },
    remove(id) {
        if (electron_1.app && (0, node_fs_1.existsSync)(path(id)))
            (0, node_fs_1.unlinkSync)(path(id));
    },
};
