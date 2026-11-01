"""可选的文件本地加密模块。

安全边界说明：
- 这是“防临时借用电脑、防随手打开文件”的轻量加密，不是企业级密钥管理；
- 加密口令来自 config.ini 或环境变量，若攻击者同时拿到文件和口令，
  仍然可以解密；
- 使用 ``cryptography`` 的 Fernet（AES-128-CBC + HMAC），
  口令通过 PBKDF2-HMAC-SHA256 派生，避免自己实现密码算法；
- 关闭加密时不会导入 cryptography，因此普通用户不安装该依赖也能使用。

加密文件保持原来的扩展名，但内容以 ``PAPERENC1`` 魔数开头。程序读取时
会自动识别明文/密文；外部直接双击打开会看到不可读内容，这是预期行为。
"""

from __future__ import annotations

import base64

from .config import AppConfig


class CipherError(RuntimeError):
    """加密或解密失败。"""


class CipherUnavailableError(CipherError):
    """开启了加密，但当前环境缺少 cryptography 或口令。"""


MAGIC = b"PAPERENC1\n"
# 固定应用盐值 + 用户口令。salt 不是秘密，使用它可避免相同口令在不同
# 应用中的派生密钥完全相同。若需要更高安全级别，建议改用系统磁盘加密。
_APP_SALT = b"paper-assistant-local-file-v1"
_PBKDF2_ITERATIONS = 390_000


class LocalCipher:
    """负责把明文字节转换为密文字节，或反向转换。"""

    def __init__(self, enabled: bool, passphrase: str = "") -> None:
        self.enabled = bool(enabled)
        self._fernet = None
        self._passphrase = passphrase.strip()

        if not self.enabled:
            return

        if not self._passphrase:
            raise CipherUnavailableError(
                "已开启本地加密，但未设置 encryption_passphrase。"
                "请在 config.ini 中填写口令，或设置环境变量 "
                "PAPER_ASSISTANT_PASSPHRASE。"
            )

        try:
            # 延迟导入：未开启加密时不要求安装 cryptography。
            from cryptography.fernet import Fernet
            from cryptography.hazmat.primitives import hashes
            from cryptography.hazmat.primitives.kdf.pbkdf2 import PBKDF2HMAC
        except ImportError as exc:
            raise CipherUnavailableError(
                "已开启本地加密，但缺少 cryptography 依赖。"
                "请执行：pip install cryptography；或关闭加密后重启。"
            ) from exc

        kdf = PBKDF2HMAC(
            algorithm=hashes.SHA256(),
            length=32,
            salt=_APP_SALT,
            iterations=_PBKDF2_ITERATIONS,
        )
        key = base64.urlsafe_b64encode(kdf.derive(self._passphrase.encode("utf-8")))
        self._fernet = Fernet(key)

    @classmethod
    def from_config(cls, config: AppConfig) -> "LocalCipher":
        """根据配置创建加密器。"""
        return cls(config.encryption_enabled, config.effective_passphrase)

    @staticmethod
    def is_encrypted_bytes(data: bytes) -> bool:
        """判断一段字节内容是否由本程序加密。"""
        return data.startswith(MAGIC)

    @property
    def encryption_available(self) -> bool:
        """当前实例是否真的可以执行加密。"""
        return self.enabled and self._fernet is not None

    def encrypt_bytes(self, data: bytes) -> bytes:
        """加密字节内容；未开启加密时原样返回。"""
        if not self.enabled:
            return data
        if self._fernet is None:
            raise CipherUnavailableError("加密器未初始化。")
        try:
            return MAGIC + self._fernet.encrypt(data)
        except Exception as exc:  # cryptography 的异常类型较细，统一给出友好提示
            raise CipherError(f"文件加密失败：{exc}") from exc

    def decrypt_bytes(self, data: bytes) -> bytes:
        """解密字节内容。

        为兼容“先明文保存、后开启加密”的情况，遇到非本程序魔数的文件会
        原样返回。若文件确认加密但当前未开启加密，则抛出明确错误，避免把
        密文当成论文正文显示。
        """
        if not self.is_encrypted_bytes(data):
            return data
        if not self.enabled or self._fernet is None:
            raise CipherError(
                "该文件是加密文件，但当前配置未开启加密或缺少口令。"
                "请先在 config.ini 的 [security] 中恢复相同的加密设置。"
            )
        try:
            return self._fernet.decrypt(data[len(MAGIC) :])
        except Exception as exc:
            raise CipherError(
                "文件解密失败，可能是加密口令不一致或文件损坏。"
            ) from exc

    def encrypt_text(self, text: str, encoding: str = "utf-8") -> bytes:
        """加密字符串，返回文件字节。"""
        return self.encrypt_bytes(text.encode(encoding))

    def decrypt_text(self, data: bytes, encoding: str = "utf-8") -> str:
        """解密文件字节为字符串。"""
        raw = self.decrypt_bytes(data)
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError as exc:
            raise CipherError("文件编码不是 UTF-8，可能已损坏。") from exc

    def describe(self) -> str:
        """返回给界面显示的加密状态。"""
        return "已开启（文件为本地加密格式）" if self.enabled else "未开启"


def encryption_status_text(config: AppConfig) -> str:
    """生成设置页使用的只读状态说明（不触发依赖导入）。"""
    if not config.encryption_enabled:
        return "未开启。可在 config.ini 的 [security] 段开启，重启后生效。"
    if not config.effective_passphrase:
        return "已开启，但缺少口令；请配置 encryption_passphrase 后重启。"
    try:
        import cryptography  # noqa: F401  # 只检查依赖是否可导入
    except ImportError:
        return "已开启，但缺少 cryptography；请安装依赖后重启。"
    return "已开启。修改加密设置后需重启；导出明文请使用“导出副本”。"
