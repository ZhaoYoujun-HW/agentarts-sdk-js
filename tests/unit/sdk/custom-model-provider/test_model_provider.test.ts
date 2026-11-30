import {test, expect, vi} from 'vitest';
import {CustomModelProviderClient} from '../../../../packages/agentarts-sdk/src/sdk/custom-model-provider/index.js';
import {BaseHTTPClient, RequestResult} from '../../../../packages/agentarts-sdk/src/sdk/service/http-client.js';
import fixtures from './python-contract-fixtures.json' with {type:'json'};
for (const [i, item] of fixtures.cases.entries()) {
 test(`Python contract ${i}: ${item.method}`, async () => {
  const requestResult=vi.fn(async(method:string,path:string,body?:unknown,query={}) => new RequestResult({success:true,statusCode:200,data:{method,path,body:body??null,query}}));
  const client=new CustomModelProviderClient({transport:{requestResult}});
  const call=(client as unknown as Record<string,(...args:unknown[])=>Promise<RequestResult>>)[item.method]!;
  const result=await call.apply(client,item.args);
  expect(result.data).toEqual(item.expected);
 });
}
test('empty updates reject without calling transport', async()=>{
 const requestResult=vi.fn();const c=new CustomModelProviderClient({transport:{requestResult}});
 await expect(c.updateModelProvider('p',{})).rejects.toThrow('At least one parameter');
 await expect(c.updateModel('p','m',{description:null})).rejects.toThrow('At least one parameter');
 await expect(c.updateModelProxy('g',{tags:null})).rejects.toThrow('At least one parameter');
 expect(requestResult).not.toHaveBeenCalled();
});
test('explicit agency bypasses IAM; default matches Python trust policy',async()=>{
 const createAgencyWithPolicy=vi.fn(async()=>undefined);const requestResult=vi.fn(async()=>new RequestResult({success:true,statusCode:201}));
 const c=new CustomModelProviderClient({iam:{createAgencyWithPolicy},transport:{requestResult}});
 await c.createModelProxy({customModelProviderId:'p',agencyName:'AgentArtsGatewayAgency'});expect(createAgencyWithPolicy).not.toHaveBeenCalled();
 await c.createModelProxy({customModelProviderId:'p'});expect(createAgencyWithPolicy).toHaveBeenCalledWith({agencyName:'AgentArtsCoreGateway',policyName:'AgentArtsCoreGatewayIdentityAgencyPolicy',trustPolicy:JSON.stringify({Version:'5.0',Statement:[{Action:['sts:agencies:assume'],Effect:'Allow',Principal:{Service:['service.WorkloadSandboxMetadata']}}]})});
});
test('default transport uses existing BaseHTTPClient and preserves its result',async()=>{
 const response=new RequestResult({success:false,statusCode:403,error:'denied'});
 const post=vi.spyOn(BaseHTTPClient.prototype,'post').mockResolvedValue(response);
 const c=new CustomModelProviderClient();expect(await c.createModelProvider({name:'fixture',baseUrl:'https://example.invalid',credentialConfiguration:{}})).toBe(response);
 expect(post).toHaveBeenCalledWith('/custom-model-providers',{json:{name:'fixture',base_url:'https://example.invalid',credential_configuration:{},network_configuration:{network_mode:'public'}}});
});
test('batch unbinding maps camelCase entries without mutating input',async()=>{
 const requestResult=vi.fn(async()=>new RequestResult({success:true,statusCode:201}));
 const c=new CustomModelProviderClient({transport:{requestResult}});
 const input=[{customModelProviderId:'provider-1',gatewayId:'proxy-1'},{customModelProviderId:'provider-2',gatewayId:'proxy-2'}];
 const before=structuredClone(input);
 await c.batchDisassociateModelProxies(input);
 expect(requestResult).toHaveBeenCalledWith('POST','/model-proxy-batch-disassociate',{unbindings:[{custom_model_provider_id:'provider-1',gateway_id:'proxy-1'},{custom_model_provider_id:'provider-2',gateway_id:'proxy-2'}]});
 expect(input).toEqual(before);
});
test.each(['permission denied; request-id=req409abc','unhandled conflict 409'])('IAM helper failure stops model creation: %s',async(message)=>{
 const cause=new Error(message);const requestResult=vi.fn();
 const c=new CustomModelProviderClient({transport:{requestResult},iam:{createAgencyWithPolicy:async()=>{throw cause;}}});
 await expect(c.createModelProxy({customModelProviderId:'p'})).rejects.toMatchObject({message:expect.stringContaining('Failed to create agency with policy'),cause});
 expect(requestResult).not.toHaveBeenCalled();
});
