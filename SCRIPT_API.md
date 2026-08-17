# `script.js` 接口文档

本文档描述当前前端交互脚本的行为、数据结构，以及后续接入真实大模型与 Excel 解析服务时推荐遵守的接口约定。

## 1. 模块职责

`script.js` 负责以下纯前端交互：

- 文本输入与 Enter 发送（`Shift + Enter` 换行）。
- `.xlsx`、`.xls`、`.csv` 文件选择与拖拽上传校验。
- 已选附件的展示、移除。
- 用户消息和模拟助手回复渲染。
- 模型设置弹窗开关，以及非敏感配置的浏览器本地保存。
- 提示消息（Toast）展示。

当前版本不调用后端，也不会解析 Excel 内容；发送后展示的是模拟回复。

## 2. DOM 契约

脚本通过 `document.querySelector()` 使用下列 ID。修改 HTML 结构时请保留这些 ID，或同步修改脚本。

| ID | 元素 | 用途 |
| --- | --- | --- |
| `messageInput` | `textarea` | 用户问题输入框 |
| `sendButton` | `button` | 发送按钮 |
| `conversation` | `div` | 对话消息容器 |
| `fileInput` | `input[type=file]` | 文件选择器 |
| `fileChip` / `fileName` | `div` / `span` | 已选文件状态 |
| `removeFile` | `button` | 移除已选文件 |
| `dropZone` / `dropHint` | `div` | 拖放目标与状态提示 |
| `settingsButton` | `button` | 打开设置弹窗 |
| `settingsModal` | `div` | 设置弹窗遮罩 |
| `settingsForm` | `form` | 模型设置表单 |
| `provider` / `modelName` / `apiToken` / `baseUrl` | 表单项 | 模型连接配置 |
| `closeSettings` / `cancelSettings` | `button` | 关闭设置弹窗 |
| `toast` | `div` | 全局短提示 |

## 3. 内部状态

### `selectedFile`

类型：`File | null`

表示当前待发送的单个 Excel/CSV 附件。新文件会覆盖旧文件；成功发送后会清空该状态。

### 本地存储：`aiAnalystConfig`

保存位置：`localStorage`

保存结构：

```json
{
  "provider": "openai",
  "model": "gpt-4o-mini",
  "baseUrl": "https://api.example.com/v1"
}
```

为避免在浏览器本地持久化密钥，`apiToken` 不会写入 `localStorage`。若后续需要跨会话使用 Token，建议由后端通过登录态或安全凭据管理服务保存，前端只接收短时凭据。

## 4. 已有函数

### `showToast(message)`

显示约 2.4 秒的全局提示。

| 参数 | 类型 | 说明 |
| --- | --- | --- |
| `message` | `string` | 要显示的文本 |

### `setFile(file)`

设置或清除待发送附件，仅允许扩展名为 `.xlsx`、`.xls`、`.csv` 的文件。

| 参数 | 类型 | 说明 |
| --- | --- | --- |
| `file` | `File \| undefined \| null` | 浏览器文件对象；空值用于清除附件 |

非法格式不会写入状态，并通过 Toast 给出提示。

### `appendMessage(text, type)`

向对话区添加一条消息并滚动至底部。

| 参数 | 类型 | 说明 |
| --- | --- | --- |
| `text` | `string` | 消息正文 |
| `type` | `'user' \| 'assistant'` | 消息角色，决定显示样式 |

当前使用 `textContent` 渲染文本，因此不会将内容作为 HTML 执行，能够避免基本的 XSS 注入风险。

### `sendMessage()`

读取 `messageInput` 和 `selectedFile`，至少有一项存在时发送：

1. 渲染用户消息；
2. 清空输入及附件；
3. 延迟展示一条模拟助手回复。

后续接入后端时，应以真实的网络请求替换第 3 步。

### `openModal()` / `closeModal()`

分别显示与隐藏模型设置弹窗。

## 5. 推荐的后端接口

建议将真实能力通过同域后端 API 暴露，避免浏览器直接调用第三方模型平台并暴露 Token。

### 5.1 发送分析请求

`POST /api/chat`

请求格式：`multipart/form-data`，以便同时传递文本和 Excel 文件。

| 字段 | 类型 | 必填 | 说明 |
| --- | --- | --- | --- |
| `message` | string | 否 | 用户问题；当未传文件时必填 |
| `file` | File | 否 | Excel/CSV 附件；当未传问题时必填 |
| `conversationId` | string | 否 | 会话 ID，首次可不传 |
| `model` | string | 否 | 指定模型名；未传则由服务端默认 |

响应示例：

```json
{
  "conversationId": "conv_01JABC...",
  "messageId": "msg_01JABC...",
  "content": "已完成销售预测与库存比对。建议优先安排 A 系列产品排产。",
  "attachments": [
    {
      "name": "排产建议.xlsx",
      "url": "/api/files/file_01JABC",
      "mimeType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    }
  ],
  "usage": { "inputTokens": 1200, "outputTokens": 380 }
}
```

错误响应建议：

```json
{
  "error": {
    "code": "UNSUPPORTED_FILE_TYPE",
    "message": "仅支持 .xlsx、.xls、.csv 文件"
  }
}
```

常见状态码：`400`（参数或文件不合法）、`401`（未认证）、`413`（文件过大）、`429`（请求过频）、`502`（模型服务异常）。

### 5.2 流式回答（推荐）

`POST /api/chat/stream`

请求字段与 `/api/chat` 一致，响应使用 SSE（`text/event-stream`）。

事件约定：

```text
event: message
data: {"conversationId":"conv_01...","messageId":"msg_01..."}

event: delta
data: {"content":"正在分析"}

event: delta
data: {"content":"库存和销售预测..."}

event: done
data: {"usage":{"inputTokens":1200,"outputTokens":380}}
```

发生异常时：

```text
event: error
data: {"code":"MODEL_TIMEOUT","message":"模型响应超时，请稍后重试"}
```

前端应在收到首个 `delta` 时创建一条助手消息，之后持续追加内容；收到 `done` 后解除发送按钮的加载状态。

### 5.3 保存模型配置（可选）

`PUT /api/model-config`

该接口仅在产品确实允许用户维护模型配置时使用。务必使用 HTTPS、服务端加密存储密钥，并在接口返回时进行脱敏。

请求示例：

```json
{
  "provider": "openai",
  "model": "gpt-4o-mini",
  "baseUrl": "https://api.openai.com/v1",
  "apiToken": "sk-..."
}
```

响应示例：

```json
{
  "provider": "openai",
  "model": "gpt-4o-mini",
  "baseUrl": "https://api.openai.com/v1",
  "tokenConfigured": true,
  "tokenHint": "sk-...9x2p"
}
```

## 6. `sendMessage()` 对接示例

以下片段可替换当前 `sendMessage()` 中的模拟回复部分。生产环境应补充加载状态、超时取消和统一错误处理。

```js
const formData = new FormData();
formData.append('message', text);
if (selectedFile) formData.append('file', selectedFile);

const response = await fetch('/api/chat', {
  method: 'POST',
  body: formData,
  credentials: 'same-origin'
});

if (!response.ok) {
  const body = await response.json().catch(() => ({}));
  throw new Error(body.error?.message || '请求失败，请稍后重试');
}

const result = await response.json();
appendMessage(result.content, 'assistant');
```

注意：应在发送前暂存 `selectedFile` 到局部变量；因为当前函数会在渲染用户消息后清空全局状态。

## 7. 功能爬坡建议

1. **接入请求层**：把网络调用封装为 `api/chat.js`，使 DOM 交互与接口逻辑解耦。
2. **增加消息数据模型**：采用 `{ id, role, content, status, attachments, createdAt }` 管理多轮会话与失败重试。
3. **文件预检**：前端限制文件大小和数量，后端校验 MIME、扩展名、内容签名及恶意文件风险。
4. **Excel 解析结果可视化**：增加表格预览、图表卡片与“下载分析结果”附件组件。
5. **会话持久化**：通过 `conversationId` 获取会话列表与历史内容。
6. **安全控制**：Token 始终使用密码框输入，绝不写入日志、消息内容或不受控的本地存储；后端实施鉴权、审计、限流与数据隔离。

