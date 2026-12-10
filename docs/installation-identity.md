# 安装身份隔离、旧版迁移与技能展示回归

关联公开反馈：[#6](https://github.com/whdite/bdOffice/issues/6)、[#7](https://github.com/whdite/bdOffice/issues/7)。

## 应用身份

| 项目 | 旧版 | 新版大狗 Office |
| --- | --- | --- |
| Electron appId | `com.genoffice.app`（与上游共享） | `com.deepthinkx.bigdogoffice` |
| Windows NSIS GUID | `1ece084f-9421-5efe-a4ac-d7f537691850` | `3f5d7f63-7594-530f-aed1-e642bab389d9` |
| Windows 程序与更新缓存 | 历史安装身份 | `bigdogoffice.exe` / `bigdogoffice-updater` |
| 正式用户数据 | 已有大狗配置目录 | 保持 `大狗Office` 不变 |
| 开发用户数据 | 可能与上游共享 | `BigDogOffice-Dev` |
| 文件关联 | 历史通用 ProgID | `BigDogOffice.<扩展名>` |

### Windows 迁移原则

- 新版安装器使用新 GUID。旧安装位置只有在产品名、版本、快捷方式、卸载命令及实际文件全部与大狗旧版一致时才能被采用。
- 临时登记位置后进行正常安装，**不运行旧共享 GUID 下的卸载程序**。新文件与新卸载记录都存在后，再复核并清理属于该路径的大狗旧登记。
- 如果旧登记属于 GenOffice、安装目录包含 GenOffice，或归属无法确定，不删除、不覆盖；保留原登记，使用独立目录。
- 更新与卸载只移除自身文件关联、模板及 PATH 项。旧通用关联只有在完整打开命令确实指向本次大狗安装时才迁移或清理。保留已有外部默认应用，不改 Windows 签名保护的 UserChoice。
- 历史正式版的大狗配置、会话和技能继续使用原目录。新装不会导入名为 GenOffice、AI Office 的通用配置（其所有权无法确认），也不会自动修改第三方 Agent 的配置。
- macOS/Linux 构建身份同时独立，现阶段不代表恢复这两个平台的公开下载；不能使用上游发布物冒充大狗发行包。

## 技能展示

`ai:skills-list` 和设置目录共用已安装技能的展示元数据。机器 ID `name`、原始 `description` 与 SKILL.md 不变，`title`、`displayDescription` 仅用于界面。只有确认匹配随包目录的技能使用目录翻译；用户编辑及第三方技能回落到自己的元数据。首页、知识库和六个编辑器共用选择器、搜索及技能标签。

## 回归验证

先执行正常的 `npm ci` 和 `npm run build:all`。

| 命令 | 验证内容 |
| --- | --- |
| `npm run test:install-identity` | Windows 自带 NSIS 编译测试；用随机 HKCU 测试子树与模拟文件验证迁移、取消、冲突、作用域、文件关联、卸载归属。需要缓存的 makensis 或指定 `NSIS_MAKENSIS`。 |
| `npm run test:windows-titlebar` | 使用独立配置启动真实 Electron 应用，通过 OS 鼠标事件点击标题栏菜单的中心及两侧，检查原生菜单的打开与关闭。包含拖拽区域负对照、真实技能 IPC 与选择/标签测试。需要交互式 Windows 桌面。 |
| `npm run test:skill-presentation` | 使用实际随包推荐技能验证语言切换、设置目录一致性、自定义技能回退及 ID/内容不变。 |
| `npm run test:brand-assets` | 检查已确认的大狗图像、各平台资源、六个编辑器与安装身份。可传入 `--unpacked <目录> --installer <安装包>` 验证实际 Windows PE 图标与打包文件。 |

真实点击和注册表测试均使用独立临时数据，不能替代全新虚拟机中两个完整发行安装包的交叉安装、更新、卸载验收。禁止以覆盖当前用户正式安装的方式执行迁移测试。
