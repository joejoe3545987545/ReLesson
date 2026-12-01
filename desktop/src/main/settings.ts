import { existsSync, readFileSync, writeFileSync } from "node:fs";
import { safeStorage } from "electron";
import path from "node:path";

export interface Settings {
  baseUrl: string;
  model: string;
  hasKey: boolean;
}

interface StoredSettings {
  baseUrl?: string;
  model?: string;
  apiKey?: string; // base64(safeStorage 密文) 或明文（系统不支持加密时）
  plainKey?: string;
}

const DEFAULTS = {
  baseUrl: "https://api.deepseek.com/v1",
  model: "deepseek-chat",
};

export class SettingsStore {
  private file: string;
  private cached: StoredSettings | null = null;

  constructor(userDataDir: string) {
    this.file = path.join(userDataDir, "settings.json");
  }

  private read(): StoredSettings {
    if (this.cached) return this.cached;
    if (!existsSync(this.file)) {
      this.cached = {};
      return this.cached;
    }
    try {
      this.cached = JSON.parse(readFileSync(this.file, "utf8")) as StoredSettings;
    } catch {
      this.cached = {};
    }
    return this.cached;
  }

  private write(data: StoredSettings): void {
    this.cached = data;
    writeFileSync(this.file, JSON.stringify(data, null, 2), "utf8");
  }

  summary(): Settings {
    const data = this.read();
    return {
      baseUrl: data.baseUrl || DEFAULTS.baseUrl,
      model: data.model || DEFAULTS.model,
      hasKey: Boolean(data.apiKey || data.plainKey),
    };
  }

  save(input: { baseUrl?: string; model?: string; apiKey?: string }): Settings {
    const data = this.read();
    if (typeof input.baseUrl === "string" && input.baseUrl.trim()) data.baseUrl = input.baseUrl.trim();
    if (typeof input.model === "string" && input.model.trim()) data.model = input.model.trim();
    if (typeof input.apiKey === "string" && input.apiKey.trim()) {
      const key = input.apiKey.trim();
      if (safeStorage.isEncryptionAvailable()) {
        data.apiKey = safeStorage.encryptString(key).toString("base64");
        delete data.plainKey;
      } else {
        data.plainKey = key;
        delete data.apiKey;
      }
    }
    this.write(data);
    return this.summary();
  }

  clearKey(): Settings {
    const data = this.read();
    delete data.apiKey;
    delete data.plainKey;
    this.write(data);
    return this.summary();
  }

  apiKey(): string {
    const data = this.read();
    if (data.apiKey) {
      try {
        return safeStorage.decryptString(Buffer.from(data.apiKey, "base64"));
      } catch {
        return "";
      }
    }
    return data.plainKey || "";
  }
}
