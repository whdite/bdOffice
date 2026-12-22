# 下载与完整性校验

## Windows 1.3.5 · Android 1.3.5

| 平台 | 安装包 | 升级说明 |
| --- | --- | --- |
| Windows x64 | [下载 1.3.5](https://github.com/whdite/bdOffice/releases/download/v1.3.5/BigDogOffice-1.3.5-windows-x64.exe) · [配套签名](https://github.com/whdite/bdOffice/releases/download/v1.3.5/BigDogOffice-1.3.5-windows-x64.exe.minisig) | 已安装用户可在「设置 → 关于」检查更新，下载后保存正在编辑的文件，再按提示安装。 |
| macOS · Apple 芯片 | [DMG 预览版](https://bdoffice.deepthink-x.com/updates#macos) · [GitHub 与校验](docs/MACOS.md) | 使用临时签名，尚未经过 Apple 公证。仅适用于搭载 Apple 芯片的 Mac。 |
| Android | [下载 1.3.5](https://github.com/whdite/bdOffice/releases/download/v1.3.5/AI-BigDog-1.3.5-android.apk) · [配套签名](https://github.com/whdite/bdOffice/releases/download/v1.3.5/AI-BigDog-1.3.5-android.apk.minisig) | 移动端独立更新，安装前请核对 APK 签名。 |

[1.3.5 发行说明](https://github.com/whdite/bdOffice/releases/tag/v1.3.5) · [更新日志](CHANGELOG.md) · [GitHub 最新发行版](https://github.com/whdite/bdOffice/releases/latest) · [官网下载中心](https://bdoffice.deepthink-x.com/updates#downloads)

官网和 GitHub 分别发布。校验时请选用与文件版本和下载渠道匹配的清单。Apple 芯片 Mac 用户请先查看[预览版安装说明与校验信息](docs/MACOS.md)。Linux 用户可查阅[历史发行页](https://github.com/whdite/bdOffice/releases/tag/v0.9.3)或[源码构建说明](docs/BUILD.md)。

| 1.3.5 所附文件 | SHA-256 |
| --- | --- |
| `BigDogOffice-1.3.5-windows-x64.exe` | `d5df0e85062b8f641617e55f09383869de3e07dc521bf6e2a4451d38140e1577` |
| `AI-BigDog-1.3.5-android.apk` | `695c9fa391492081145ab6f1d92d949cf942d6e1d0ce65563cd0e6b1667b93ca` |

## Minisign 签名与 SHA-256 校验

把文件与同名的 `.minisig` 放在一起。GitHub 的 [SHA256SUMS.txt](https://github.com/whdite/bdOffice/releases/download/v1.3.5/SHA256SUMS.txt) 和 [release-manifest.json](https://github.com/whdite/bdOffice/releases/download/v1.3.5/release-manifest.json) 也提供独立签名。

从 0.9.2 开始使用以下发布公钥。历史密钥轮换见 [SIGNING-KEYS.md](SIGNING-KEYS.md)。

```text
RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

使用 [Minisign 官方工具](https://jedisct1.github.io/minisign/) 验证 Windows 安装包和清单。

```sh
minisign -Vm BigDogOffice-1.3.5-windows-x64.exe -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
minisign -Vm release-manifest.json -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

> 请先核对[发布公钥](SIGNING-KEYS.md)。Minisign 签名和操作系统的发布者认证各自独立，Windows 首次运行时仍可能提示未知发布者。

## 镜像节点与更新检查

| 内容 | 入口 |
| --- | --- |
| GitHub 最新版本 | [发行元数据](https://api.github.com/repos/whdite/bdOffice/releases/latest) |
| GitHub 最新签名清单 | [清单](https://github.com/whdite/bdOffice/releases/latest/download/release-manifest.json) · [清单签名](https://github.com/whdite/bdOffice/releases/latest/download/release-manifest.json.minisig) |
| 官网当前版本 | [线上下载目录](https://bdoffice.deepthink-x.com/api/releases) |

镜像同步时先用固定公钥验证清单签名，再核对 `artifacts` 和 `mobileArtifacts` 中每个文件的字节数、摘要与独立签名。Android 使用自身版本号。即使版本号相同，也要按文件核对摘要。GitHub 自动生成的源码压缩包用于源码查阅。

客户端会在启动和运行期间检查更新。安装和重启由用户确认。
