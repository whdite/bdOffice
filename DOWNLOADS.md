# 下载与完整性校验

## 用户下载

从 **[GitHub 最新 Release](https://github.com/whdite/bdOffice/releases/latest)** 或国内镜像 **[大狗Office 官方网站下载中心](https://bdoffice.deepthink-x.com/updates#downloads)** 获取当前最新签名安装包：

- **Windows 桌面版（x64 统一安装包）**：自 `v1.1.8` 起采用单一官方 Windows 安装包统一分发（内置桌面六合一工作台、CLI 与实验 Bot）。
- **Android 协同轻客户端（APK）**：沿用一致的应用 ID 与签名密钥，支持直接覆盖升级（可从 [官网 Android 下载](https://bdoffice.deepthink-x.com/api/download/android) 或 [Android 0.2.0 APK](https://github.com/whdite/bdOffice/releases/download/v1.3.1/AI-BigDog-0.2.0-android.apk) 获取）。
- **macOS（Apple Silicon ARM64）与 Linux（x64）历史构建**：可从 [v0.9.3 历史发行页](https://github.com/whdite/bdOffice/releases/tag/v0.9.3) 获取，或检出本仓库 `main` 分支按 [源码构建说明](docs/BUILD.md) 本地编译打包。

---

最新发行包括 [Windows 1.3.0](https://github.com/whdite/bdOffice/releases/tag/v1.3.0) 与 Android 0.2.0。桌面版 1.2.5 用户可在「设置 → 关于」检查更新。

## Minisign 签名与 SHA-256 校验

每个官方安装包均附带同名 `.minisig` 签名文件；`SHA256SUMS.txt` 和 `release-manifest.json` 亦分别附带各自签名。建议在安装前完成本地校验。

`0.9.2` 及之后发布的所有版本均使用以下固定 Minisign 公钥（历史密钥轮换说明见 [SIGNING-KEYS.md](SIGNING-KEYS.md)）：

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

使用 [Minisign 官方工具](https://jedisct1.github.io/minisign/) 验证安装包及清单（以 Windows 安装包为例）：

```sh
minisign -Vm BigDogOffice-1.3.0-windows-x64.exe -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
minisign -Vm release-manifest.json -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

> **安全提示**：签名验证证明所下载二进制与官方发布密钥签发的摘要严格一致；切勿仅信任同一下载目录中可能被一并替换的未核对公钥文件。Minisign 文件签名不替代 Windows Authenticode 或 Apple Developer ID 公证，首次运行时操作系统仍可能显示未知发布者提示。

---

## 镜像节点与更新检查协议

- **最新版本元数据**：`https://api.github.com/repos/whdite/bdOffice/releases/latest`
- **最新签名安装包清单**：`https://github.com/whdite/bdOffice/releases/latest/download/release-manifest.json`
- **最新清单签名**：`https://github.com/whdite/bdOffice/releases/latest/download/release-manifest.json.minisig`

下载镜像服务器同步时，必须**先使用固定公钥验证 `release-manifest.json.minisig`**，再读取 `version`、`artifacts`（桌面端）与 `mobileArtifacts`（Android 端），逐项比对文件字节长度、`sha256` 与独立 `.minisig` 签名，全部校验通过后方可登记或替换本地分发对象。切勿仅凭版本号相同而跳过 `sha256` 比对，也不要将 GitHub 自动生成的 `Source code` 压缩包当作用户安装包分发。

桌面客户端在启动及运行期间只读检查更新清单，在顶部状态栏与「关于」页提示可用新版；**所有版本升级均由用户主动下载安装，绝不静默后台覆盖或强制重启**。
