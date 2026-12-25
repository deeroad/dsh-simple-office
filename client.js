window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var Ce=Object.create;var X=Object.defineProperty;var Te=Object.getOwnPropertyDescriptor;var Ee=Object.getOwnPropertyNames;var Se=Object.getPrototypeOf,De=Object.prototype.hasOwnProperty;var Fe=(e,s)=>{for(var a in s)X(e,a,{get:s[a],enumerable:!0})},se=(e,s,a,p)=>{if(s&&typeof s=="object"||typeof s=="function")for(let u of Ee(s))!De.call(e,u)&&u!==a&&X(e,u,{get:()=>s[u],enumerable:!(p=Te(s,u))||p.enumerable});return e};var Ne=(e,s,a)=>(a=e!=null?Ce(Se(e)):{},se(s||!e||!e.__esModule?X(a,"default",{value:e,enumerable:!0}):a,e)),Ae=e=>se(X({},"__esModule",{value:!0}),e);var Ue={};Fe(Ue,{apply:()=>Be,inject:()=>Me,parseSessionFileAddress:()=>$});module.exports=Ae(Ue);var r=Ne(require("react"),1);var ne=`.dsh-simple-office-root {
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

.dsh-simple-office-editor-host .dsh-simple-office-editor {
  width: 100%;
  min-height: 0;
  min-width: 0;
}

.dsh-simple-office-bar {
  display: flex;
  flex: 0 0 auto;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 6px 10px;
  padding: 6px 10px 6px 12px;
  border-bottom: 1px solid var(--dsw-alias-border-l2);
  background: var(--dsw-alias-bg-base);
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.4;
}

.dsh-simple-office-status {
  display: flex;
  align-items: center;
  gap: 6px;
  min-width: 0;
}

.dsh-simple-office-dot {
  flex: none;
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: var(--dsw-alias-state-success-primary);
}

.dsh-simple-office-dot[data-dirty="true"] {
  background: var(--dsw-alias-state-warn-primary);
}

.dsh-simple-office-dot[data-saving="true"] {
  background: var(--dsw-alias-brand-primary);
}

.dsh-simple-office-button {
  box-sizing: border-box;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 28px;
  padding: 0 10px;
  border: 0;
  border-radius: var(--dsw-radius-sm, 8px);
  background: transparent;
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 12px;
  line-height: 18px;
  white-space: nowrap;
  cursor: pointer;
}

.dsh-simple-office-button:disabled {
  opacity: 0.4;
  cursor: not-allowed;
}

.dsh-simple-office-button.primary {
  background: var(--dsw-alias-button-primary-fill);
  color: var(--dsw-alias-label-primary-foreground);
}

@media (hover: hover) {
  .dsh-simple-office-button.primary:hover:not(:disabled) {
    background: var(--dsw-alias-button-primary-hover);
  }

  .dsh-simple-office-button.outline:hover:not(:disabled) {
    background: var(--dsw-alias-interactive-bg-hover);
  }
}

.dsh-simple-office-button.outline {
  background: transparent;
  color: var(--dsw-alias-label-primary);
  box-shadow: inset 0 0 0 var(--dsh-hairline-width, 0.5px) var(--dsw-alias-border-l3);
}

.dsh-simple-office-button:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 2px;
}

.dsh-simple-office-conflict {
  display: flex;
  flex: 0 0 auto;
  flex-direction: column;
  gap: 6px;
  padding: 10px 12px;
  border-bottom: 1px solid var(--dsw-alias-border-l2);
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-label-primary);
  font-size: 12px;
  line-height: 1.5;
}

.dsh-simple-office-conflict-title {
  font-size: 13px;
  font-weight: 600;
}

.dsh-simple-office-conflict-hint {
  margin: 0;
  color: var(--dsw-alias-label-secondary);
}

.dsh-simple-office-conflict-actions {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
  margin-top: 2px;
}

.dsh-simple-office-save-error {
  flex: 0 0 auto;
  padding: 7px 12px;
  border-bottom: 1px solid var(--dsw-alias-border-l2);
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-error);
  font-size: 12px;
  line-height: 1.5;
  overflow-wrap: anywhere;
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
`;var J={"renderer.title":"DOCX 编辑器","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…"},Q={"renderer.title":"DOCX editor","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…"};var i=require("react/jsx-runtime"),Z="simpleOffice",ae="dsh-simple-office/docx",Ie="./client.docx.js",de="dsh-resource://file/",Le="api/simple-office/save",Me=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],U;function ze(){if(U!==void 0)return U;let e=Promise.resolve().then(()=>require.async(Ie)).catch(s=>{throw U===e&&(U=void 0),s});return U=e,e}function $(e){try{if(typeof e!="string"||!e.startsWith(de))return null;let s=e.search(/[?#]/),a=e.slice(de.length,s===-1?void 0:s).split("/");if(a[0]!=="session")return null;let[p,...u]=a.slice(1);return!p||u.length===0?null:{sessionId:decodeURIComponent(p),path:u.map(decodeURIComponent).join("/")}}catch{return null}}function q(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var te=class extends r.Component{constructor(s){super(s),this.state={error:null}}static getDerivedStateFromError(s){return{error:s}}componentDidCatch(s){console.error("[dsh-simple-office] DOCX view crashed",s)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function le({label:e}){return(0,i.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,i.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,i.jsx)("span",{children:e})]})}function ee({title:e,hint:s,detail:a,actionLabel:p,onAction:u}){return(0,i.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,i.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),s?(0,i.jsx)("p",{className:"dsh-simple-office-hint",children:s}):null,a?(0,i.jsx)("code",{className:"dsh-simple-office-detail",children:a}):null,u&&p?(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:u,children:p}):null]})}function Be(e){e.effect(()=>e.locale.register(Z,{zh:J,en:Q}),"dsh-simple-office: dictionaries");let s=e.locale.bind(Z);e.effect(()=>e.documentPreviews.register({id:ae,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>s("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let a={subscribe:S=>e.on("theme/change",()=>{S()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},p={subscribe:S=>e.on("locale/change",()=>{S()}),get:()=>e.locale.getLocale().active};function u(S){let{resourceAddress:b,content:H,t:_}=S,x=S.useTabInfo().tab.signal,ce=r.useSyncExternalStore(a.subscribe,a.get,a.get),fe=r.useSyncExternalStore(p.subscribe,p.get,p.get),o=r.useMemo(()=>typeof _=="function"?_:t=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?J:Q)[t]??t,[_]),R=H&&H.kind==="renderer"?H:null,ue=R===null?-1:R.revision,pe=H?H.kind:"none",[y,D]=r.useState({phase:"loading",bytes:null,error:"",problem:""}),re=r.useRef(y);re.current=y;let[k,P]=r.useState({phase:"loading",Component:null,error:"",retryable:!1}),[he,me]=r.useState(0),[I,j]=r.useState(!1),C=r.useRef(!1),[F,W]=r.useState(!1),T=r.useRef(!1),[oe,d]=r.useState(""),[Y,L]=r.useState(!1),[M,K]=r.useState(!1),w=r.useRef(!1);w.current=M;let l=r.useRef(R);l.current=R;let g=r.useRef(null),E=r.useRef(null),N=r.useRef(void 0),z=r.useRef(null);r.useEffect(()=>{let t=!0;return P({phase:"loading",Component:null,error:"",retryable:!1}),ze().then(n=>{if(!t)return;let h=n&&n.DocxEditorBody;if(typeof h!="function"){P({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}P({phase:"ready",Component:h,error:"",retryable:!1})},n=>{t&&P({phase:"error",Component:null,error:q(n),retryable:!0})}),()=>{t=!1}},[he]),r.useEffect(()=>{if(R===null)return;let t=z.current===b;if(re.current.phase==="ready"&&t){if(T.current){g.current=R;return}if(C.current){g.current=R,L(!0);return}}let n=!0,h=new AbortController,v=()=>{h.abort()};x.aborted?v():x.addEventListener("abort",v,{once:!0}),C.current=!1,T.current=!1,w.current=!1,g.current=null,E.current=null,N.current=void 0,j(!1),W(!1),L(!1),d(""),K(!1),D({phase:"loading",bytes:null,error:"",problem:""});let m=$(b);return m===null?(l.current&&l.current.failed(),z.current=b,D({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(m.sessionId,m.path,{},h.signal).then(c=>{!n||h.signal.aborted||(c.ok?(N.current=c.value.version,z.current=b,g.current=null,l.current&&l.current.loaded(c.value.version),D({phase:"ready",bytes:c.value.data,error:"",problem:""})):(l.current&&l.current.failed(),z.current=b,D({phase:"error",bytes:null,error:q(c.error&&c.error.message),problem:"read"})))},c=>{!n||h.signal.aborted||(l.current&&l.current.failed(),z.current=b,D({phase:"error",bytes:null,error:q(c),problem:"read"}))}),()=>{n=!1,h.abort(),x.removeEventListener("abort",v)}},[pe,ue,b,x]),r.useEffect(()=>{if(!I||typeof window>"u")return;let t=n=>{n.preventDefault(),n.returnValue=""};return window.addEventListener("beforeunload",t),()=>window.removeEventListener("beforeunload",t)},[I]);let be=r.useCallback(t=>{E.current=t},[]),xe=r.useCallback(t=>{t&&t.source||(C.current||(C.current=!0,j(!0)),d(""))},[]),G=()=>{T.current||w.current||(C.current=!1,E.current=null,N.current=void 0,g.current=null,j(!1),L(!1),d(""),D({phase:"loading",bytes:null,error:"",problem:""}),l.current&&l.current.reload())},ge=()=>{if(T.current||w.current)return;let t=$(b);if(t===null){d(o("docx.badAddress"));return}w.current=!0,K(!0),e.remote.workspaceFiles.stat(t.sessionId,t.path,x).then(n=>{if(!x.aborted){if(w.current=!1,K(!1),!n.ok){console.error("[dsh-simple-office] could not read the external file version",n.error),d(o("docx.versionUnavailable"));return}N.current=n.value.version,g.current=null,l.current&&l.current.loaded(n.value.version),L(!1),d("")}},n=>{x.aborted||(w.current=!1,K(!1),console.error("[dsh-simple-office] could not read the external file version",n),d(o("docx.versionUnavailable")))})};async function ie(){if(!C.current||T.current||w.current||Y)return;let t=E.current,n=$(b),h=N.current;if(!t||typeof t.save!="function"){d(o("docx.editorNotReady"));return}if(n===null){d(o("docx.badAddress"));return}if(typeof h!="string"||h===""){d(o("docx.versionUnavailable"));return}let v=null;try{v=typeof t.getDocumentHandle=="function"?t.getDocumentHandle():null}catch{v=null}T.current=!0,W(!0),d("");let m="";try{let c=await t.save();if(!(c instanceof ArrayBuffer)||c.byteLength===0)throw new Error("the editor returned no DOCX bytes");let Re=new URLSearchParams({sessionId:n.sessionId,path:n.path,expectedVersion:h}),O=await fetch(`${Le}?${Re.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:c,signal:x}),f=null;try{f=await O.json()}catch{f=null}if(!O.ok||!f||f.ok!==!0){if(m=f&&typeof f.code=="string"?f.code:"",m!=="stale")if(m==="sandbox"||m==="permission")d(o("docx.saveDenied"));else if(m==="not-found")d(o("docx.fileMissing"));else{let ke=f&&typeof f.message=="string"&&f.message!==""?f.message:`HTTP ${O.status}`;d(`${o("docx.saveFailed")} (${ke})`)}console.error("[dsh-simple-office] save failed",{status:O.status,code:m,message:f&&f.message});return}let V=f.version;if(typeof V!="string"||V==="")throw new Error("the save response did not include a new file version");N.current=V,g.current=null,l.current&&l.current.loaded(V);let B=null;try{B=E.current&&typeof E.current.getDocumentHandle=="function"?E.current.getDocumentHandle():null}catch{B=null}v!==null&&B!==null&&v.loadId===B.loadId&&v.revision===B.revision&&(C.current=!1,j(!1)),d("")}catch(c){if(x.aborted)return;m===""&&(console.error("[dsh-simple-office] save request failed",c),d(o("docx.saveFailed")))}finally{T.current=!1,x.aborted||(W(!1),(m==="stale"||g.current!==null)&&(g.current=null,L(!0)))}}let ve=t=>{!(t.ctrlKey||t.metaKey)||t.altKey||t.shiftKey||t.key.toLowerCase()==="s"&&(t.preventDefault(),t.stopPropagation(),ie())},A;if(y.phase==="error"){let t=y.problem==="address";A=(0,i.jsx)(ee,{title:o(t?"docx.badAddressTitle":"docx.readFailedTitle"),hint:o(t?"docx.badAddressHint":"docx.readFailedHint"),detail:y.error,actionLabel:t?void 0:o("docx.retry"),onAction:t?void 0:G})}else if(y.phase==="loading")A=(0,i.jsx)(le,{label:o("docx.loading")});else if(k.phase==="error")A=(0,i.jsx)(ee,{title:o("docx.editorFailedTitle"),hint:o("docx.editorFailedHint"),detail:k.error,actionLabel:k.retryable?o("docx.retry"):void 0,onAction:k.retryable?()=>{me(t=>t+1)}:void 0});else if(k.phase==="loading")A=(0,i.jsx)(le,{label:o("docx.loadingEditor")});else{let t=k.Component;A=(0,i.jsx)(te,{fallback:n=>(0,i.jsx)(ee,{title:o("docx.crashedTitle"),hint:o("docx.crashedHint"),detail:q(n),actionLabel:o("docx.retry"),onAction:G}),children:(0,i.jsx)(t,{bytes:y.bytes,colorMode:ce,locale:fe,onReady:be,onChange:xe})},b)}let ye=y.phase==="ready"&&k.phase==="ready",we=!I||F||M||Y;return(0,i.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:ve,children:[(0,i.jsx)("style",{"data-dsh-simple-office":"shell",children:ne}),ye?(0,i.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,i.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,i.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":I?"true":void 0,"data-saving":F?"true":void 0,"aria-hidden":"true"}),(0,i.jsx)("span",{children:o(F?"docx.saving":I?"docx.unsaved":"docx.saved")})]}),(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:()=>{ie()},disabled:we,"aria-keyshortcuts":"Control+S Meta+S",children:o(F?"docx.saving":"docx.save")})]}):null,Y?(0,i.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,i.jsx)("div",{className:"dsh-simple-office-conflict-title",children:o("docx.externalChangeTitle")}),(0,i.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:o("docx.externalChangeHint")}),(0,i.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:G,disabled:F||M,children:o("docx.reloadDiscard")}),(0,i.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ge,disabled:F||M,children:o(M?"docx.conflictBusy":"docx.keepMine")})]})]}):null,oe?(0,i.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:oe}):null,A]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:ae,locale:Z},u)),"dsh-simple-office: docx preview body")}

return module.exports;}});
