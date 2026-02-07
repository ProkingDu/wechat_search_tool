import json
from pathlib import Path

DEFAULT_CONFIG = {
    "type_interval": 0.1,
    "search_interval": 4,
    "batch_size": 10,
    "batch_interval": 10,
    "max_to_process": 520,
}

class ConfigManager:
    def __init__(self, config_path: Path):
        self.config_path = config_path
        self.config = self.load_config()

    def load_config(self) -> dict:
        """从 JSON 文件加载配置"""
        if self.config_path.exists():
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    cfg = json.load(f)
                    return {**DEFAULT_CONFIG, **cfg}
            except Exception:
                pass
        return DEFAULT_CONFIG.copy()

    def save_config(self, cfg: dict) -> None:
        """保存配置到 JSON 文件"""
        self.config.update(cfg)
        with open(self.config_path, "w", encoding="utf-8") as f:
            json.dump(self.config, f, ensure_ascii=False, indent=4)

    def get(self, key, default=None):
        return self.config.get(key, default)
