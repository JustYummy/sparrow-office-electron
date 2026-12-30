import { app, safeStorage } from "electron";
import { join } from "node:path";
import {
  existsSync,
  readFileSync,
  writeFileSync,
  renameSync,
  unlinkSync,
  mkdirSync,
} from "node:fs";
import { randomUUID } from "node:crypto";
type Config = { key: string; model: string };
function path(id: string) {
  if (!/^(openai|deepseek|doubao|qwen)$/.test(id)) throw Error("未知服务商");
  return join(app.getPath("userData"), "sparrow-office-ai", id + ".bin");
}
function requireStorage() {
  if (process.platform !== "darwin" || !safeStorage.isEncryptionAvailable())
    throw Error("macOS 钥匙串不可用，无法持久保存。");
}
export const vault = {
  has: (id: string) => !!app && existsSync(path(id)),
  read(id: string): Config {
    requireStorage();
    try {
      const record = JSON.parse(
        safeStorage.decryptString(readFileSync(path(id))),
      );
      if (record.provider !== id) throw Error();
      return { key: record.key, model: record.model };
    } catch {
      throw Error("无法读取已保存的密钥，请检查钥匙串权限或重新配置。");
    }
  },
  write(id: string, config: Config) {
    requireStorage();
    const dest = path(id),
      temp = dest + "." + randomUUID();
    mkdirSync(join(app.getPath("userData"), "sparrow-office-ai"), {
      recursive: true,
      mode: 0o700,
    });
    try {
      const data = safeStorage.encryptString(
        JSON.stringify({ ...config, provider: id }),
      );
      writeFileSync(temp, data, { flag: "wx", mode: 0o600 });
      renameSync(temp, dest);
    } finally {
      if (existsSync(temp)) unlinkSync(temp);
    }
  },
  remove(id: string) {
    if (app && existsSync(path(id))) unlinkSync(path(id));
  },
};
