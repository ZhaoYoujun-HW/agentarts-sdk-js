# 模型供应商管理

`CustomModelProviderClient` 使用项目现有的 `BaseHTTPClient` 与 `IAMClient`，提供供应商、模型、代理及配额管理。方法参数使用 camelCase，请求字段按 API 使用 snake_case；仅省略 null/undefined，保留空字符串、空数组和 0。

```ts
import { CustomModelProviderClient } from 'agentarts-sdk';
const client = new CustomModelProviderClient();
const providers = await client.listModelProviders({ limit: 10, offset: 0 });
if (!providers.success) throw new Error(String(providers.error));
```

创建模型代理时可显式指定已有委托：

```ts
await client.createModelProxy({
  customModelProviderId: '<provider-id>',
  agencyName: 'AgentArtsGatewayAgency',
  agentGatewayId: '<ingress-id>',
  inboundAuthorizerType: 'iam',
});
```

省略委托时遵循 Python 默认逻辑，准备 `AgentArtsCoreGateway` 和对应身份策略。管理接口成功表示资源配置成功，不代表后端推理或所有网络/鉴权组合已经验证。

公开方法：create/update/delete/get/listModelProvider(s)、create/update/delete/get/listModel(s)、createModelProxy、updateModelProxy、batchDisassociateModelProxies、listModelManagementQuotas。更新方法没有有效字段时会在发起请求之前抛出错误。模型代理更新目前支持 tags。

返回项目现有 `RequestResult`，调用方检查 success、statusCode、data、error；本模块不引入第二套签名或流式 HTTP 实现。

批量解绑同样使用 camelCase 入参，SDK 会转换每个数组元素的请求字段：

```ts
await client.batchDisassociateModelProxies([
  { customModelProviderId: '<provider-id>', gatewayId: '<proxy-id>' },
]);
```

委托已存在的冲突由 `IAMClient` 处理；如果该辅助方法仍抛出异常，模型客户端保留原始 `cause` 并停止创建代理。
