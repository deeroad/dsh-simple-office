window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var _=Object.create;var C=Object.defineProperty;var K=Object.getOwnPropertyDescriptor;var W=Object.getOwnPropertyNames;var $=Object.getPrototypeOf,V=Object.prototype.hasOwnProperty;var G=(e,t)=>{for(var i in t)C(e,i,{get:t[i],enumerable:!0})},z=(e,t,i,c)=>{if(t&&typeof t=="object"||typeof t=="function")for(let s of W(t))!V.call(e,s)&&s!==i&&C(e,s,{get:()=>t[s],enumerable:!(c=K(t,s))||c.enumerable});return e};var J=(e,t,i)=>(i=e!=null?_($(e)):{},z(t||!e||!e.__esModule?C(i,"default",{value:e,enumerable:!0}):i,e)),Q=e=>z(C({},"__esModule",{value:!0}),e);var oe={};G(oe,{apply:()=>re,inject:()=>ee,parseSessionFileAddress:()=>j});module.exports=Q(oe);var n=J(require("react"),1);var L=`.dsh-simple-office-root {
  box-sizing: border-box;
  display: flex;
  flex-direction: column;
  height: 100%;
  min-height: 0;
  min-width: 0;
  overflow: hidden;
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-primary);
  font-family: var(--dsw-font, sans-serif);
  font-size: 13px;
  line-height: 1.5;
  text-align: start;
  /* The preview body formats plain text with pre/monospace; keep that out of the editor and our own states. */
  white-space: normal;
}

.dsh-simple-office-root *,
.dsh-simple-office-root *::before,
.dsh-simple-office-root *::after {
  box-sizing: border-box;
}

.dsh-simple-office-editor-host {
  display: flex;
  flex-direction: column;
  flex: 1 1 auto;
  min-height: 0;
  min-width: 0;
}

.dsh-simple-office-editor-host .docx-editor {
  flex: 1 1 auto;
  height: 100%;
  min-height: 0;
  min-width: 0;
  width: 100%;
}

.dsh-simple-office-state {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 10px;
  min-height: 0;
  overflow: auto;
  padding: 24px;
  text-align: center;
  color: var(--dsw-alias-label-secondary);
  font-size: 13px;
  line-height: 1.5;
}

.dsh-simple-office-state-title {
  color: var(--dsw-alias-label-primary);
  font-size: 14px;
  font-weight: 600;
}

.dsh-simple-office-hint {
  margin: 0;
  max-width: 44ch;
}

.dsh-simple-office-detail {
  display: block;
  max-width: 56ch;
  margin: 0;
  padding: 8px 10px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-secondary);
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 12px;
  overflow-wrap: anywhere;
  white-space: pre-wrap;
}

.dsh-simple-office-retry {
  appearance: none;
  margin-top: 2px;
  padding: 6px 14px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 13px;
  line-height: 1.4;
  cursor: pointer;
}

.dsh-simple-office-retry:hover {
  background: var(--dsw-alias-interactive-bg-hover);
}

.dsh-simple-office-retry:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 2px;
}

.dsh-simple-office-spinner {
  width: 18px;
  height: 18px;
  border: 2px solid var(--dsw-alias-border-l2);
  border-top-color: var(--dsw-alias-label-secondary);
  border-radius: 50%;
  animation: dsh-simple-office-spin 800ms linear infinite;
}

@keyframes dsh-simple-office-spin {
  to {
    transform: rotate(360deg);
  }
}

@media (prefers-reduced-motion: reduce) {
  .dsh-simple-office-spinner {
    animation-duration: 1600ms;
  }
}
`;var R={"renderer.title":"DOCX 预览","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试"},A={"renderer.title":"DOCX preview","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry"};var o=require("react/jsx-runtime"),H="simpleOffice",M="dsh-simple-office/docx",Z="./client.docx.js",N="dsh-resource://file/",ee=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],y;function te(){if(y!==void 0)return y;let e=Promise.resolve().then(()=>require.async(Z)).catch(t=>{throw y===e&&(y=void 0),t});return y=e,e}function j(e){try{if(typeof e!="string"||!e.startsWith(N))return null;let t=e.search(/[?#]/),i=e.slice(N.length,t===-1?void 0:t).split("/");if(i[0]!=="session")return null;let[c,...s]=i.slice(1);return!c||s.length===0?null:{sessionId:decodeURIComponent(c),path:s.map(decodeURIComponent).join("/")}}catch{return null}}function T(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var S=class extends n.Component{constructor(t){super(t),this.state={error:null}}static getDerivedStateFromError(t){return{error:t}}componentDidCatch(t){console.error("[dsh-simple-office] DOCX view crashed",t)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function P({label:e}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,o.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,o.jsx)("span",{children:e})]})}function I({title:e,hint:t,detail:i,actionLabel:c,onAction:s}){return(0,o.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,o.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),t?(0,o.jsx)("p",{className:"dsh-simple-office-hint",children:t}):null,i?(0,o.jsx)("code",{className:"dsh-simple-office-detail",children:i}):null,s&&c?(0,o.jsx)("button",{type:"button",className:"dsh-simple-office-retry",onClick:s,children:c}):null]})}function re(e){e.effect(()=>e.locale.register(H,{zh:R,en:A}),"dsh-simple-office: dictionaries");let t=e.locale.bind(H);e.effect(()=>e.documentPreviews.register({id:M,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>t("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let i={subscribe:s=>e.on("theme/change",()=>{s()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"};function c(s){let{resourceAddress:k,content:g,t:F}=s,v=s.useTabInfo().tab.signal,O=n.useSyncExternalStore(i.subscribe,i.get,i.get),d=n.useMemo(()=>typeof F=="function"?F:r=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?R:A)[r]??r,[F]),f=g&&g.kind==="renderer"?g:null,B=f===null?-1:f.revision,X=g?g.kind:"none",l=n.useRef(f);l.current=f;let[h,x]=n.useState({phase:"loading",bytes:null,error:"",revision:-1,problem:""}),[u,w]=n.useState({phase:"loading",Component:null,error:"",retryable:!1}),[q,U]=n.useState(0);n.useEffect(()=>{let r=!0;return w({phase:"loading",Component:null,error:"",retryable:!1}),te().then(a=>{if(!r)return;let b=a&&a.DocxEditorBody;if(typeof b!="function"){w({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}w({phase:"ready",Component:b,error:"",retryable:!1})},a=>{r&&w({phase:"error",Component:null,error:T(a),retryable:!0})}),()=>{r=!1}},[q]),n.useEffect(()=>{if(f===null)return;let r=!0,a=new AbortController,b=()=>{a.abort()};v.aborted?b():v.addEventListener("abort",b,{once:!0}),x({phase:"loading",bytes:null,error:"",revision:f.revision,problem:""});let E=j(k);return E===null?(l.current&&l.current.failed(),x({phase:"error",bytes:null,error:"",revision:f.revision,problem:"address"})):e.remote.workspaceFiles.readBytes(E.sessionId,E.path,{},a.signal).then(p=>{!r||a.signal.aborted||(p.ok?(l.current&&l.current.loaded(p.value.version),x({phase:"ready",bytes:p.value.data,error:"",revision:f.revision,problem:""})):(l.current&&l.current.failed(),x({phase:"error",bytes:null,error:T(p.error&&p.error.message),revision:f.revision,problem:"read"})))},p=>{!r||a.signal.aborted||(l.current&&l.current.failed(),x({phase:"error",bytes:null,error:T(p),revision:f.revision,problem:"read"}))}),()=>{r=!1,a.abort(),v.removeEventListener("abort",b)}},[X,B,k,v]);let D=()=>{l.current&&l.current.reload()},m;if(h.phase==="error"){let r=h.problem==="address";m=(0,o.jsx)(I,{title:d(r?"docx.badAddressTitle":"docx.readFailedTitle"),hint:d(r?"docx.badAddressHint":"docx.readFailedHint"),detail:h.error,actionLabel:r?void 0:d("docx.retry"),onAction:r?void 0:D})}else if(h.phase==="loading")m=(0,o.jsx)(P,{label:d("docx.loading")});else if(u.phase==="error")m=(0,o.jsx)(I,{title:d("docx.editorFailedTitle"),hint:d("docx.editorFailedHint"),detail:u.error,actionLabel:u.retryable?d("docx.retry"):void 0,onAction:u.retryable?()=>{U(r=>r+1)}:void 0});else if(u.phase==="loading")m=(0,o.jsx)(P,{label:d("docx.loadingEditor")});else{let r=u.Component;m=(0,o.jsx)(S,{fallback:a=>(0,o.jsx)(I,{title:d("docx.crashedTitle"),hint:d("docx.crashedHint"),detail:T(a),actionLabel:d("docx.retry"),onAction:D}),children:(0,o.jsx)(r,{bytes:h.bytes,colorMode:O})},`${h.revision}:${k}`)}return(0,o.jsxs)("div",{className:"dsh-simple-office-root",children:[(0,o.jsx)("style",{"data-dsh-simple-office":"shell",children:L}),m]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:M,locale:H},c)),"dsh-simple-office: docx preview body")}

return module.exports;}});
