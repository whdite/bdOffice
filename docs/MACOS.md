# 大狗 Office 1.3.6 · macOS 预览版

[官网下载](https://bdoffice.deepthink-x.com/updates#macos) · [GitHub 预发布页](https://github.com/whdite/bdOffice/releases/tag/v1.3.6-macos-preview) · [1.3.6 更新日志](../CHANGELOG.md)

请先在苹果菜单打开「关于本机」。芯片为 Apple M 系列时可选择 ARM64 版。此版本不支持 Intel Mac。

**安装前请注意**　本版使用临时签名，尚未取得 Developer ID 签名和 Apple 公证。macOS 可能阻止应用打开。需要经过 Apple 公证的安装包时，请等待后续更新。[查看 Apple 的说明](https://support.apple.com/zh-cn/102445)

## 核对下载文件

下载 `BigDogOffice-1.3.6-macos-arm64.dmg` 以及同名的 `.minisig` 签名文件。可在下载目录运行以下命令，第一条计算 SHA-256，第二条使用 [Minisign](../SIGNING-KEYS.md) 核对项目签名。

```sh
shasum -a 256 BigDogOffice-1.3.6-macos-arm64.dmg
minisign -Vm BigDogOffice-1.3.6-macos-arm64.dmg -P RWS8xW2k8Tr9YO19U6DabeC7fL4xNDFDN8jN29tTP4etDVffqhOqeoxd
```

请与[本版校验表](https://github.com/whdite/bdOffice/releases/download/v1.3.6-macos-preview/SHA256SUMS.txt)中的 SHA-256 核对。Minisign 用于核对文件来源和内容，Apple 公证状态请以上方提示为准。

通过系统校验后，打开 DMG，将大狗 Office 拖入「应用程序」。Windows 专属的 WPS 副本导出等功能不适用于此版本。
