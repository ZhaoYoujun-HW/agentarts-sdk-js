import { randomInt } from 'node:crypto';
import { BaseHTTPClient, RequestConfig, type RequestResult } from '../service/http-client.js';
import { IAMClient } from '../service/iam-client.js';
import { getControlPlaneEndpoint } from '../utils/constant.js';
export interface ModelAgencyClient {
 createAgencyWithPolicy(options: {agencyName: string; trustPolicy: string; policyName: string}): Promise<unknown>;
}

type Config = Record<string, unknown>;
type Tags = Array<Record<string, string>>;
type Nullable<T> = T | null;
export interface ProviderFields {
  name?: Nullable<string>;
  baseUrl?: Nullable<string>;
  credentialConfiguration?: Nullable<Config>;
  networkConfiguration?: Nullable<Config>;
  description?: Nullable<string>;
  tags?: Nullable<Tags>;
}
export interface CreateModelProviderOptions extends ProviderFields {
  name: string;
  baseUrl: string;
  credentialConfiguration: Config;
}
export interface ListModelProvidersOptions {
  name?: Nullable<string>;
  modelProviderId?: Nullable<string>;
  tagKeyExists?: Nullable<string[]>;
  tagKeyMatches?: Nullable<string[]>;
  tagValueMatches?: Nullable<string[]>;
  tagMatchPolicy?: Nullable<string>;
  limit?: Nullable<number>;
  offset?: Nullable<number>;
}
export interface ModelFields {
  model?: Nullable<string>;
  modelServiceName?: Nullable<string>;
  type?: Nullable<string[]>;
  protocol?: Nullable<string>;
  description?: Nullable<string>;
}
export interface CreateModelOptions extends ModelFields {
  model: string;
  modelServiceName: string;
  type: string[];
  protocol: string;
}
export interface ListModelsOptions {
  modelServiceName?: Nullable<string>;
  modelId?: Nullable<string>;
  limit?: Nullable<number>;
  offset?: Nullable<number>;
}
export interface CreateModelProxyOptions {
  customModelProviderId: string;
  name?: Nullable<string>;
  description?: Nullable<string>;
  inboundAuthorizerType?: Nullable<string>;
  agencyName?: Nullable<string>;
  inboundAuthorizerConfiguration?: Nullable<Config>;
  agentGatewayId?: Nullable<string>;
  tags?: Nullable<Tags>;
}
export interface ModelManagementQuotaOptions {
  customModelProviderId?: Nullable<string>;
  limit?: Nullable<number>;
  offset?: Nullable<number>;
}
export interface ModelUnbinding {
  customModelProviderId: string;
  gatewayId: string;
}
export interface ModelTransport {
  requestResult(method: string, path: string, body?: unknown, query?: Record<string, unknown>): Promise<RequestResult>;
}
export interface ModelProviderClientOptions {
 endpoint?: string;
 verifySsl?: boolean;
 transport?: ModelTransport;
 iam?: ModelAgencyClient;
}

function omitNulls(fields: Config): Config {
  return Object.fromEntries(Object.entries(fields).filter(([, value]) => value != null));
}
function providerBody(o: ProviderFields): Config {
  return omitNulls({name:o.name, base_url:o.baseUrl, credential_configuration:o.credentialConfiguration,
    network_configuration:o.networkConfiguration, description:o.description, tags:o.tags});
}
function modelBody(o: ModelFields): Config {
  return omitNulls({model:o.model, model_service_name:o.modelServiceName, type:o.type,
    protocol:o.protocol, description:o.description});
}
function requireUpdate(body: Config, fields: string): void {
  if (!Object.keys(body).length) throw new Error(`At least one parameter must be provided for update. Available fields: ${fields}`);
}
function providerPath(id: string): string { return `/custom-model-providers/${encodeURIComponent(id)}`; }
function modelPath(providerId: string, id?: string): string {
  return `${providerPath(providerId)}/models${id === undefined ? '' : `/${encodeURIComponent(id)}`}`;
}
function randomName(): string {
  const alphabet='abcdefghijklmnopqrstuvwxyz0123456789';
  return 'model-proxy-'+Array.from({length:8},()=>alphabet[randomInt(alphabet.length)]).join('');
}

/** Python fccad07 model management contract; ordinary control-plane responses only. */
export class CustomModelProviderClient extends BaseHTTPClient {
  private readonly transport: ModelTransport;
  private readonly iam: ModelAgencyClient;
  constructor(options: ModelProviderClientOptions = {}) {
    const config = new RequestConfig({baseUrl: (options.endpoint ?? getControlPlaneEndpoint()).replace(/\/$/,'')+'/v1/core', verifySsl: options.verifySsl ?? true});
    super(config, true);
    this.transport = options.transport ?? {requestResult: (method, path, body, query) => {
      switch(method) {
        case 'GET': return this.get(path, query);
        case 'POST': return this.post(path, {json: body});
        case 'PUT': return this.put(path, {json: body});
        case 'DELETE': return this.delete(path);
        default: throw new Error(`Unsupported model method: ${method}`);
      }
    }};
    const iam = new IAMClient(options.verifySsl ?? true);
    this.iam = options.iam ?? {createAgencyWithPolicy: o => iam.createAgencyWithPolicy(o.agencyName, o.trustPolicy, o.policyName)};
  }

  async createModelProvider(options: CreateModelProviderOptions): Promise<RequestResult> {
    return this.transport.requestResult('POST','/custom-model-providers',providerBody({
      ...options,networkConfiguration:options.networkConfiguration??{network_mode:'public'},
    }));
  }
  async updateModelProvider(id: string, options: ProviderFields = {}): Promise<RequestResult> {
    const body=providerBody(options);
    requireUpdate(body,'name, base_url, credential_configuration, network_configuration, description, tags');
    return this.transport.requestResult('PUT',providerPath(id),body);
  }
  async deleteModelProvider(id: string): Promise<RequestResult> { return this.transport.requestResult('DELETE',providerPath(id)); }
  async getModelProvider(id: string): Promise<RequestResult> { return this.transport.requestResult('GET',providerPath(id)); }
  async listModelProviders(o: ListModelProvidersOptions = {}): Promise<RequestResult> {
    return this.transport.requestResult('GET','/custom-model-providers',undefined,omitNulls({name:o.name,id:o.modelProviderId,
      tag_key_exists:o.tagKeyExists,tag_key_matches:o.tagKeyMatches,tag_value_matches:o.tagValueMatches,
      tag_match_policy:o.tagMatchPolicy,limit:o.limit,offset:o.offset}));
  }
  async createModel(providerId: string, options: CreateModelOptions): Promise<RequestResult> {
    return this.transport.requestResult('POST',modelPath(providerId),modelBody(options));
  }
  async updateModel(providerId: string, id: string, options: ModelFields = {}): Promise<RequestResult> {
    const body=modelBody(options);
    requireUpdate(body,'model, model_service_name, type_, protocol, description');
    return this.transport.requestResult('PUT',modelPath(providerId,id),body);
  }
  async deleteModel(providerId: string, id: string): Promise<RequestResult> { return this.transport.requestResult('DELETE',modelPath(providerId,id)); }
  async getModel(providerId: string, id: string): Promise<RequestResult> { return this.transport.requestResult('GET',modelPath(providerId,id)); }
  async listModels(providerId: string, o: ListModelsOptions = {}): Promise<RequestResult> {
    return this.transport.requestResult('GET',modelPath(providerId),undefined,omitNulls({model_service_name:o.modelServiceName,id:o.modelId,limit:o.limit,offset:o.offset}));
  }
  async createModelProxy(o: CreateModelProxyOptions): Promise<RequestResult> {
    let agencyName=o.agencyName;
    if (agencyName == null) {
      agencyName='AgentArtsCoreGateway';
      try {
        await this.iam.createAgencyWithPolicy({agencyName,policyName:'AgentArtsCoreGatewayIdentityAgencyPolicy',
          trustPolicy:JSON.stringify({Version:'5.0',Statement:[{Action:['sts:agencies:assume'],Effect:'Allow',Principal:{Service:['service.WorkloadSandboxMetadata']}}]}),
        });
      } catch (error) {
        const message=error instanceof Error?error.message:String(error);
        throw new Error(`Failed to create agency with policy. Please provide a valid agency_name parameter. Error: ${message}`,{cause:error});
      }
    }
    return this.transport.requestResult('POST','/model-proxy',omitNulls({
      custom_model_provider_id:o.customModelProviderId,name:o.name??randomName(),description:o.description,
      // Explicit null omits the field; only omitted/undefined uses Python's default.
      inbound_authorizer_type:o.inboundAuthorizerType===undefined?'iam':o.inboundAuthorizerType,
      agency_name:agencyName,inbound_authorizer_configuration:o.inboundAuthorizerConfiguration,
      agent_gateway_id:o.agentGatewayId,tags:o.tags,
    }));
  }
  async updateModelProxy(gatewayId: string, o: {tags?: Nullable<Tags>} = {}): Promise<RequestResult> {
    const body=omitNulls({tags:o.tags}); requireUpdate(body,'tags');
    return this.transport.requestResult('PUT',`/model-proxy/${encodeURIComponent(gatewayId)}`,body);
  }
  async batchDisassociateModelProxies(unbindings: ModelUnbinding[]): Promise<RequestResult> {
    return this.transport.requestResult('POST','/model-proxy-batch-disassociate',{unbindings: unbindings.map(({customModelProviderId, gatewayId}) => ({custom_model_provider_id: customModelProviderId, gateway_id: gatewayId}))});
  }
  async listModelManagementQuotas(o: ModelManagementQuotaOptions = {}): Promise<RequestResult> {
    return this.transport.requestResult('GET','/model-management-quotas',undefined,omitNulls({custom_model_provider_id:o.customModelProviderId,limit:o.limit,offset:o.offset}));
  }
}
