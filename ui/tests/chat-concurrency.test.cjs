
const fs=require('node:fs'), vm=require('node:vm'),path=require('node:path'), assert=require('node:assert/strict');
const fromUi = require;
const test = require('node:test');
const ts=fromUi('typescript');
const quiet={log(){},info(){},debug(){},warn(){},error(){}};
const emptyParts=()=>({text:'',images:[],attachments:[]});
function load(name,mocks,extra={}) {
 const file=path.resolve(__dirname, '../src', name);
 const code=ts.transpileModule(fs.readFileSync(file,'utf8'),{compilerOptions:{module:ts.ModuleKind.CommonJS,target:ts.ScriptTarget.ES2022}}).outputText;
 const module={exports:{}};
 vm.runInNewContext('(function(require,module,exports){'+code+'\n})', {AbortController,TextDecoder,console:quiet,...extra}, {filename:file})(
 n=>Object.hasOwn(mocks,n)?mocks[n]:fromUi(n),module,module.exports);
 return module.exports;
}
function fixture() {
 const chat=load('store/chat.store.ts',{'@/lib/utils/logger':{logger:quiet},'@/lib/attachments':{partsToDisplay:emptyParts}});
 const store=chat.useChatStore;
 const selector=fn=>fn(store.getState());selector.getState=store.getState;
 return {store,functions:{...chat,useChatStore:selector}};
}
const defer=()=>{let resolve;const promise=new Promise(r=>{resolve=r});return {resolve,promise};};
const hooks={useCallback:fn=>fn,useRef:current=>({current}),useEffect:()=>{},useState:x=>[x,()=>{}]};
test('late session history cannot mix conversations', async () => {
 const f=fixture(), a=defer(),b=defer(), aBegun=defer(),bBegun=defer();
 const sessions={getSession:async id=>({id}),getSessionMessages:id=>{
   (id==='a'?aBegun:bBegun).resolve();return (id==='a'?a:b).promise;
 }};
 const session=load('hooks/use-session.ts',{
 react:hooks,'@/services/session.service':sessions,'@/store/chat.store':f.functions,
 '@/lib/utils/logger':{logger:quiet},'@/lib/attachments':{partsToDisplay:emptyParts},'@/i18n':{translate:k=>k},
 }).useSession();
 const first=session.switchSession('a'); await aBegun.promise;
 const second=session.switchSession('b'); await bBegun.promise;
 b.resolve([{id:'b-1',content:'B history',role:'user'}]); await second;
 a.resolve([{id:'a-1',content:'A history',role:'user'}]); await first;
 const state=f.store.getState();
 assert.equal(state.activeSessionId,'b');
 assert.deepEqual(Array.from(state.messages,m=>m.id),['b-1']);
});

 function chatFixture(){
  const f=fixture(),calls=[];
  f.store.getState().setSession('session');
  const hook=load('hooks/use-chat.ts',{react:hooks,'@/i18n':{translate:k=>k},'@/lib/utils/logger':{logger:quiet},
   '@/services/stream.service':{streamChat:(_s,_content,cb,{signal})=>{calls.push({cb,signal});}},
   '@/lib/attachments':{buildWireContent:async x=>x},'@/store/chat.store':f.functions,
   '@/store/connection.store':{useConnectionStore:{getState:()=>({})},selectModelAccepts:()=>({})},
   '@/hooks/use-session':{useSession:()=>({ensureSession:async()=> 'session'})},
  }).useChat();
  return {hook,calls,store:f.store};
 }

test('rapid sends reserve a single stream before session preparation', async () => {
 const c=chatFixture();
 await Promise.all([c.hook.sendMessage('One'),c.hook.sendMessage('Two')]);
 assert.equal(c.calls.length,1);
});

test('completion from an aborted stream cannot release a new stream', async () => {
 const d=chatFixture();
 await d.hook.sendMessage('Old');
 d.hook.stopGeneration();
 await d.hook.sendMessage('New');
 assert.equal(d.store.getState().isLoading,true);
 d.calls[0].cb.onDone();
 assert.equal(d.store.getState().isLoading,true);
 d.hook.stopGeneration();
 assert.equal(d.calls[1].signal.aborted,true);
});

test('SSE completion is dispatched once', async () => {

 const stream=load('services/stream.service.ts',{
  '@/lib/api/config':{loadConnectionConfig:()=>({baseUrl:'https://synthetic.invalid'}),buildUrl:(a,b)=>a+b},
  '@/lib/utils/logger':{logger:quiet},'@/schemas/sse.schema':{sseEventSchemas:{}},
  '@/i18n':{translate:k=>k,useI18nStore:{getState:()=>({language:'ko'})}},
 },{fetch:async()=>({ok:true,body:new ReadableStream({start(c){c.enqueue(new TextEncoder().encode('event: done\ndata: {}\n\n'));c.close();}})})});
 let done=0;
 await new Promise(resolve=>stream.streamChat('session','test',{onDone(){done++;setImmediate(resolve);}}));
 assert.equal(done,1);
});
