window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var ze=Object.create;var se=Object.defineProperty;var He=Object.getOwnPropertyDescriptor;var Me=Object.getOwnPropertyNames;var qe=Object.getPrototypeOf,Pe=Object.prototype.hasOwnProperty;var Be=(e,a)=>{for(var d in a)se(e,d,{get:a[d],enumerable:!0})},ye=(e,a,d,p)=>{if(a&&typeof a=="object"||typeof a=="function")for(let o of Me(a))!Pe.call(e,o)&&o!==d&&se(e,o,{get:()=>a[o],enumerable:!(p=He(a,o))||p.enumerable});return e};var Ue=(e,a,d)=>(d=e!=null?ze(qe(e)):{},ye(a||!e||!e.__esModule?se(d,"default",{value:e,enumerable:!0}):d,e)),$e=e=>ye(se({},"__esModule",{value:!0}),e);var Ye={};Be(Ye,{appendQuoteToComposer:()=>Se,apply:()=>_e,inject:()=>Qe,parseSessionFileAddress:()=>oe});module.exports=$e(Ye);var r=Ue(require("react"),1);var me=`.dsh-simple-office-root {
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

/* Floating AI trigger and its quote dialog. The trigger is a direct child of
   the shell overlay layer; the dialog is rendered through the document portal. */

.dsh-simple-office-ai-button {
  pointer-events: auto;
  position: fixed;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  min-width: 56px;
  height: 30px;
  padding: 0 11px;
  border: 1.5px solid #4b7bff;
  border-radius: 999px;
  background: #ffffff;
  color: #111111;
  box-shadow: 0 0 0 2px rgba(75, 123, 255, 0.28), 0 4px 14px rgba(0, 0, 0, 0.18);
  font-family: var(--dsw-font, sans-serif);
  font-size: 12px;
  font-weight: 600;
  line-height: 18px;
  letter-spacing: 0.02em;
  cursor: pointer;
  user-select: none;
  -webkit-user-select: none;
  touch-action: manipulation;
}

.dsh-simple-office-ai-icon {
  flex: none;
  width: 14px;
  height: 14px;
  color: #111111;
}

@media (hover: hover) {
  .dsh-simple-office-ai-button:hover {
    background: #f5f8ff;
    border-color: #2f63f5;
    box-shadow: 0 0 0 3px rgba(75, 123, 255, 0.38), 0 6px 16px rgba(0, 0, 0, 0.2);
  }
}

.dsh-simple-office-ai-button:focus-visible {
  outline: 2px solid #4b7bff;
  outline-offset: 2px;
}

.dsh-simple-office-ai-layer {
  pointer-events: auto;
  position: fixed;
  inset: 0;
  z-index: 1000;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: max(24px, var(--dsh-frame-overlay-top, 24px)) 24px;
  color: var(--dsw-alias-label-primary);
  font-family: var(--dsw-font, sans-serif);
  font-size: 14px;
  line-height: 1.5;
  text-align: start;
  white-space: normal;
}

.dsh-simple-office-ai-mask {
  position: absolute;
  inset: var(--dsh-frame-chrome-top, 0px) 0 0;
  background: var(--dsw-alias-bg-mask-1);
  backdrop-filter: var(--dsw-mask-blur, blur(4px));
}

.dsh-simple-office-ai-dialog {
  box-sizing: border-box;
  position: relative;
  z-index: 1;
  display: flex;
  flex-direction: column;
  gap: 10px;
  width: min(460px, 100%);
  max-height: 100%;
  overflow: auto;
  padding: 20px 20px 16px;
  border-radius: var(--dsw-radius-panel, 16px);
  background: var(--dsw-alias-bg-layer-2);
  color: var(--dsw-alias-label-primary);
  box-shadow: var(--dsw-elevation-prominent);
}

.dsh-simple-office-ai-dialog *,
.dsh-simple-office-ai-dialog *::before,
.dsh-simple-office-ai-dialog *::after {
  box-sizing: border-box;
}

.dsh-simple-office-ai-header {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 8px;
}

.dsh-simple-office-ai-title {
  margin: 0;
  font-size: 16px;
  line-height: 24px;
  font-weight: 500;
}

.dsh-simple-office-ai-close {
  flex: none;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 28px;
  height: 28px;
  padding: 0;
  border: 0;
  border-radius: var(--dsw-radius-sm, 8px);
  background: transparent;
  color: var(--dsw-alias-label-secondary);
  font: inherit;
  font-size: 20px;
  line-height: 1;
  cursor: pointer;
}

@media (hover: hover) {
  .dsh-simple-office-ai-close:hover {
    background: var(--dsw-alias-interactive-bg-hover);
  }
}

.dsh-simple-office-ai-close:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 2px;
}

.dsh-simple-office-ai-source,
.dsh-simple-office-ai-meta {
  margin: 0;
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.5;
  overflow-wrap: anywhere;
}

.dsh-simple-office-ai-quote {
  margin: 0;
  max-height: 160px;
  overflow: auto;
  padding: 8px 10px;
  border: 1px solid var(--dsw-alias-border-l2);
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-primary);
  font-family: var(--dsw-font, sans-serif);
  font-size: 12px;
  line-height: 1.6;
  overflow-wrap: anywhere;
  white-space: pre-wrap;
}

.dsh-simple-office-ai-label {
  display: block;
  margin: 2px 0 0;
  color: var(--dsw-alias-label-primary);
  font-size: 13px;
  font-weight: 600;
}

.dsh-simple-office-ai-textarea {
  display: block;
  width: 100%;
  min-height: 96px;
  max-height: 40vh;
  padding: 8px 10px;
  border: 1px solid var(--dsw-alias-border-l3);
  border-radius: 8px;
  background: var(--dsw-alias-bg-layer-1);
  color: var(--dsw-alias-label-primary);
  font: inherit;
  font-size: 13px;
  line-height: 1.5;
  white-space: pre-wrap;
  resize: vertical;
}

.dsh-simple-office-ai-textarea::placeholder {
  color: var(--dsw-alias-label-secondary);
}

.dsh-simple-office-ai-textarea:focus-visible {
  outline: 2px solid var(--dsw-alias-border-selected);
  outline-offset: 1px;
}

.dsh-simple-office-ai-error {
  margin: 0;
  color: var(--dsw-alias-label-error);
  font-size: 12px;
  line-height: 1.5;
  overflow-wrap: anywhere;
}

.dsh-simple-office-ai-hint {
  margin: 0;
  color: var(--dsw-alias-label-secondary);
  font-size: 12px;
  line-height: 1.5;
}

.dsh-simple-office-ai-footer {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px 12px;
  margin-top: 2px;
}

.dsh-simple-office-ai-footer .dsh-simple-office-ai-hint {
  flex: 1 1 160px;
}

.dsh-simple-office-ai-actions {
  display: flex;
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 8px;
  margin-left: auto;
}
`;var le={"renderer.title":"DOCX 编辑器","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI","ai.buttonAria":"引用选中的文字并请 AI 修改","ai.dialogTitle":"引用并请 AI 修改","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.truncatedNotice":"选区超过 8000 个字符，已截断到 8000 个字符。","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionLabel":"希望 AI 怎么修改？","ai.instructionPlaceholder":"例如：把这段改得更简洁，并保留所有数字。","ai.confirm":"加入输入框","ai.cancel":"取消","ai.confirmHint":"只会写入输入框，不会自动发送。","ai.quoteLabel":"引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},ce={"renderer.title":"DOCX editor","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI","ai.buttonAria":"Quote the selected text and ask AI to revise it","ai.dialogTitle":"Quote and ask AI","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.truncatedNotice":"The selection exceeds 8,000 characters and was truncated to 8,000.","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionLabel":"How should AI revise it?","ai.instructionPlaceholder":"For example: make this more concise and keep every number.","ai.confirm":"Add to message","ai.cancel":"Cancel","ai.confirmHint":"This only fills the input box; it does not send the message.","ai.quoteLabel":"Quote","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),de="simpleOffice",we="dsh-simple-office/docx",Oe="./client.docx.js",Re="dsh-resource://file/",Ke="api/simple-office/save",ke=8e3,Qe=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],ie;function We(){if(ie!==void 0)return ie;let e=Promise.resolve().then(()=>require.async(Oe)).catch(a=>{throw ie===e&&(ie=void 0),a});return ie=e,e}function oe(e){try{if(typeof e!="string"||!e.startsWith(Re))return null;let a=e.search(/[?#]/),d=e.slice(Re.length,a===-1?void 0:a).split("/");if(d[0]!=="session")return null;let[p,...o]=d.slice(1);return!p||o.length===0?null:{sessionId:decodeURIComponent(p),path:o.map(decodeURIComponent).join("/")}}catch{return null}}function Ve(){let e={selection:null,actionsRevision:0},a=new Set,d=new Map,p=()=>{for(let o of[...a])o()};return{subscribe(o){return a.add(o),()=>{a.delete(o)}},getSnapshot(){return e},setSelection(o){e.selection!==o&&(e={...e,selection:o},p())},clearSelection(o){e.selection!==null&&(o!==void 0&&e.selection.owner!==o||(e={...e,selection:null},p()))},setActions(o,L){let K=d.get(o);if(L===void 0){if(K===void 0)return;d.delete(o)}else{if(K===L)return;d.set(o,L)}e={...e,actionsRevision:e.actionsRevision+1},p()},clearActions(o,L){d.get(o)===L&&(d.delete(o),e={...e,actionsRevision:e.actionsRevision+1},p())},actionsFor(o){return d.get(o)}}}function Se(e,a){if(!e)return!1;let d=String(a&&a.quote||"").trim(),p=String(a&&a.instruction||"").trim();if(d===""||p==="")return!1;try{let o=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},L=i=>{if(!i)return null;let y=typeof i.end=="number"?i.end:i.start;return typeof y!="number"?i:{...i,start:y,end:y}},K=i=>{if(typeof e.insertText!="function")return!1;for(let y=0;y<2;y+=1){let f=L(o());if(!f)return!1;if(e.insertText(i,f)!==!1)return!0}return!1};(()=>{let i=o();return!!(i&&(typeof i.start=="number"&&i.start>0||typeof i.start=="number"&&typeof i.end=="number"&&i.end>i.start))})()&&K(`
`);let x=!1;if(typeof e.insertQuote=="function")try{x=e.insertQuote(d,a&&a.summary)!==!1}catch(i){console.error("[dsh-simple-office] insertQuote failed",i),x=!1}if(x){if(typeof e.insertText=="function"){let i=!1;for(let y=0;y<3&&!i;y+=1){let f=L(o());if(!f)break;i=e.insertText(` ${p}`,f)!==!1}i||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let m=d.split(`
`).map(i=>i?`> ${i}`:">").join(`
`);return K(`${m}
${p}`)}catch(o){return console.error("[dsh-simple-office] adding the quote failed",o),!1}}function Xe(e,a){if(e.length<=a)return e;let d=a,p=e.charCodeAt(d-1);return p>=55296&&p<=56319&&(d-=1),e.slice(0,d)}function fe(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var xe=class extends r.Component{constructor(a){super(a),this.state={error:null}}static getDerivedStateFromError(a){return{error:a}}componentDidCatch(a){console.error("[dsh-simple-office] DOCX view crashed",a)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Ce({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function be({title:e,hint:a,detail:d,actionLabel:p,onAction:o}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),a?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:a}):null,d?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:d}):null,o&&p?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:o,children:p}):null]})}function _e(e){e.effect(()=>e.locale.register(de,{zh:le,en:ce}),"dsh-simple-office: dictionaries");let a=e.locale.bind(de);e.effect(()=>e.documentPreviews.register({id:we,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>a("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let d={subscribe:x=>e.on("theme/change",()=>{x()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},p={subscribe:x=>e.on("locale/change",()=>{x()}),get:()=>e.locale.getLocale().active},o=Ve();function L(x){let{resourceAddress:m,content:i,t:y}=x,f=x.useTabInfo(),C=f.tab.signal,Y=r.useSyncExternalStore(d.subscribe,d.get,d.get),G=r.useSyncExternalStore(p.subscribe,p.get,p.get),c=r.useMemo(()=>typeof y=="function"?y:n=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?le:ce)[n]??n,[y]),S=r.useMemo(()=>oe(m),[m]),z=r.useId(),J=r.useRef({});J.current={owner:z,sessionId:x.sessionId??(S===null?null:S.sessionId),visible:f.tab.visible,filePath:S===null?"document.docx":S.path,fileName:S===null?"document.docx":S.path.split("/").pop()||S.path};let F=i&&i.kind==="renderer"?i:null,Q=F===null?-1:F.revision,re=i?i.kind:"none",[I,T]=r.useState({phase:"loading",bytes:null,error:"",problem:""}),Z=r.useRef(I);Z.current=I;let[H,P]=r.useState({phase:"loading",Component:null,error:"",retryable:!1}),[ue,pe]=r.useState(0),[B,U]=r.useState(!1),E=r.useRef(!1),[s,D]=r.useState(!1),u=r.useRef(!1),[j,h]=r.useState(""),[M,R]=r.useState(!1),[N,ne]=r.useState(!1),O=r.useRef(!1);O.current=N;let k=r.useRef(F);k.current=F;let $=r.useRef(null),W=r.useRef(null),V=r.useRef(void 0),ee=r.useRef(null),Te=r.useCallback(n=>{let l=J.current;if(!n||!l.visible||!l.sessionId){o.clearSelection(l.owner);return}let w="",b=null;try{let q=typeof n.getSelectionRange=="function"?n.getSelectionRange():null,_=q!==null&&q.anchor.blockId===q.head.blockId&&q.anchor.offset===q.head.offset;if(!q||_){o.clearSelection(l.owner);return}w=typeof n.query=="function"?n.query({type:"selectedText"}):"",b=typeof n.getCaretRect=="function"?n.getCaretRect():null}catch(q){console.error("[dsh-simple-office] reading the selection failed",q),o.clearSelection(l.owner);return}let g=typeof w=="string"?w.trim():"";if(g===""||!b){o.clearSelection(l.owner);return}let v=g.length>ke;o.setSelection({owner:l.owner,sessionId:l.sessionId,filePath:l.filePath,fileName:l.fileName,text:v?Xe(g,ke):g,originalLength:g.length,truncated:v,rect:{x:b.x,y:b.y,width:b.width,height:b.height,top:b.top,right:b.right,bottom:b.bottom,left:b.left}})},[]);r.useEffect(()=>{let n=!0;return P({phase:"loading",Component:null,error:"",retryable:!1}),We().then(l=>{if(!n)return;let w=l&&l.DocxEditorBody;if(typeof w!="function"){P({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}P({phase:"ready",Component:w,error:"",retryable:!1})},l=>{n&&P({phase:"error",Component:null,error:fe(l),retryable:!0})}),()=>{n=!1}},[ue]),r.useEffect(()=>{if(F===null)return;let n=ee.current===m;if(Z.current.phase==="ready"&&n){if(u.current){$.current=F;return}if(E.current){$.current=F,R(!0);return}}let l=!0,w=new AbortController,b=()=>{w.abort()};C.aborted?b():C.addEventListener("abort",b,{once:!0}),E.current=!1,u.current=!1,O.current=!1,$.current=null,W.current=null,V.current=void 0,U(!1),D(!1),R(!1),h(""),ne(!1),T({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(z);let g=oe(m);return g===null?(k.current&&k.current.failed(),ee.current=m,T({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(g.sessionId,g.path,{},w.signal).then(v=>{!l||w.signal.aborted||(v.ok?(V.current=v.value.version,ee.current=m,$.current=null,k.current&&k.current.loaded(v.value.version),T({phase:"ready",bytes:v.value.data,error:"",problem:""})):(k.current&&k.current.failed(),ee.current=m,T({phase:"error",bytes:null,error:fe(v.error&&v.error.message),problem:"read"})))},v=>{!l||w.signal.aborted||(k.current&&k.current.failed(),ee.current=m,T({phase:"error",bytes:null,error:fe(v),problem:"read"}))}),()=>{l=!1,w.abort(),C.removeEventListener("abort",b)}},[re,Q,m,C,z]),r.useEffect(()=>()=>{o.clearSelection(z)},[I.phase,H.phase,f.tab.visible,z,o]),r.useEffect(()=>{if(!B||typeof window>"u")return;let n=l=>{l.preventDefault(),l.returnValue=""};return window.addEventListener("beforeunload",n),()=>window.removeEventListener("beforeunload",n)},[B]);let Ae=r.useCallback(n=>{W.current=n},[]),Ne=r.useCallback(n=>{n&&n.source||(E.current||(E.current=!0,U(!0)),h(""))},[]),he=()=>{u.current||O.current||(E.current=!1,W.current=null,V.current=void 0,$.current=null,U(!1),R(!1),h(""),T({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(z),k.current&&k.current.reload())},Ie=()=>{if(u.current||O.current)return;let n=oe(m);if(n===null){h(c("docx.badAddress"));return}O.current=!0,ne(!0),e.remote.workspaceFiles.stat(n.sessionId,n.path,C).then(l=>{if(!C.aborted){if(O.current=!1,ne(!1),!l.ok){console.error("[dsh-simple-office] could not read the external file version",l.error),h(c("docx.versionUnavailable"));return}V.current=l.value.version,$.current=null,k.current&&k.current.loaded(l.value.version),R(!1),h("")}},l=>{C.aborted||(O.current=!1,ne(!1),console.error("[dsh-simple-office] could not read the external file version",l),h(c("docx.versionUnavailable")))})};async function ve(){if(!E.current||u.current||O.current||M)return;let n=W.current,l=oe(m),w=V.current;if(!n||typeof n.save!="function"){h(c("docx.editorNotReady"));return}if(l===null){h(c("docx.badAddress"));return}if(typeof w!="string"||w===""){h(c("docx.versionUnavailable"));return}let b=null;try{b=typeof n.getDocumentHandle=="function"?n.getDocumentHandle():null}catch{b=null}u.current=!0,D(!0),h("");let g="";try{let v=await n.save();if(!(v instanceof ArrayBuffer)||v.byteLength===0)throw new Error("the editor returned no DOCX bytes");let q=new URLSearchParams({sessionId:l.sessionId,path:l.path,expectedVersion:w}),_=await fetch(`${Ke}?${q.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:v,signal:C}),A=null;try{A=await _.json()}catch{A=null}if(!_.ok||!A||A.ok!==!0){if(g=A&&typeof A.code=="string"?A.code:"",g!=="stale")if(g==="sandbox"||g==="permission")h(c("docx.saveDenied"));else if(g==="not-found")h(c("docx.fileMissing"));else{let Le=A&&typeof A.message=="string"&&A.message!==""?A.message:`HTTP ${_.status}`;h(`${c("docx.saveFailed")} (${Le})`)}console.error("[dsh-simple-office] save failed",{status:_.status,code:g,message:A&&A.message});return}let ae=A.version;if(typeof ae!="string"||ae==="")throw new Error("the save response did not include a new file version");V.current=ae,$.current=null,k.current&&k.current.loaded(ae);let te=null;try{te=W.current&&typeof W.current.getDocumentHandle=="function"?W.current.getDocumentHandle():null}catch{te=null}b!==null&&te!==null&&b.loadId===te.loadId&&b.revision===te.revision&&(E.current=!1,U(!1)),h("")}catch(v){if(C.aborted)return;g===""&&(console.error("[dsh-simple-office] save request failed",v),h(c("docx.saveFailed")))}finally{u.current=!1,C.aborted||(D(!1),(g==="stale"||$.current!==null)&&($.current=null,R(!0)))}}let De=n=>{!(n.ctrlKey||n.metaKey)||n.altKey||n.shiftKey||n.key.toLowerCase()==="s"&&(n.preventDefault(),n.stopPropagation(),ve())},X;if(I.phase==="error"){let n=I.problem==="address";X=(0,t.jsx)(be,{title:c(n?"docx.badAddressTitle":"docx.readFailedTitle"),hint:c(n?"docx.badAddressHint":"docx.readFailedHint"),detail:I.error,actionLabel:n?void 0:c("docx.retry"),onAction:n?void 0:he})}else if(I.phase==="loading")X=(0,t.jsx)(Ce,{label:c("docx.loading")});else if(H.phase==="error")X=(0,t.jsx)(be,{title:c("docx.editorFailedTitle"),hint:c("docx.editorFailedHint"),detail:H.error,actionLabel:H.retryable?c("docx.retry"):void 0,onAction:H.retryable?()=>{pe(n=>n+1)}:void 0});else if(H.phase==="loading")X=(0,t.jsx)(Ce,{label:c("docx.loadingEditor")});else{let n=H.Component;X=(0,t.jsx)(xe,{fallback:l=>(0,t.jsx)(be,{title:c("docx.crashedTitle"),hint:c("docx.crashedHint"),detail:fe(l),actionLabel:c("docx.retry"),onAction:he}),children:(0,t.jsx)(n,{bytes:I.bytes,colorMode:Y,locale:G,onReady:Ae,onChange:Ne,onSelectionChange:Te})},m)}let Fe=I.phase==="ready"&&H.phase==="ready",Ee=!B||s||N||M;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{o.clearSelection(z)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:me}),Fe?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":B?"true":void 0,"data-saving":s?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:c(s?"docx.saving":B?"docx.unsaved":"docx.saved")})]}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:()=>{ve()},disabled:Ee,"aria-keyshortcuts":"Control+S Meta+S",children:c(s?"docx.saving":"docx.save")})]}):null,M?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:c("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:c("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:he,disabled:s||N,children:c("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ie,disabled:s||N,children:c(N?"docx.conflictBusy":"docx.keepMine")})]})]}):null,j?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:j}):null,X]})}function K(x){let m=x.sessionId,i=x.inputActions;return r.useEffect(()=>{if(!(!m||!i))return o.setActions(m,i),()=>{o.clearActions(m,i)}},[m,i]),null}function ge(x){let m=r.useSyncExternalStore(o.subscribe,o.getSnapshot,o.getSnapshot),i=typeof x.t=="function"?x.t:s=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?le:ce)[s]??s,y=typeof x.useDocumentPortal=="function"?x.useDocumentPortal():null,[f,C]=r.useState(null),[Y,G]=r.useState(""),[c,S]=r.useState(""),z=r.useRef(null),J=r.useRef(null),F=r.useRef(null),Q=r.useRef(!1),re=r.useId(),I=r.useId(),T=m.selection,Z=T===null?void 0:o.actionsFor(T.sessionId);r.useEffect(()=>{if(!f)return;F.current=typeof document>"u"?null:document.activeElement;let s=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{J.current?.focus()}):null;return()=>{s!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(s)}},[f]),r.useEffect(()=>{if(f||!Q.current)return;Q.current=!1;let s=F.current;F.current=null,s&&s.isConnected&&typeof s.focus=="function"&&s.focus()},[f]);let H=()=>{!T||!Z||(G(""),S(""),Q.current=!1,C(T))},P=s=>{Q.current=s,S(""),C(null)},ue=()=>{if(!f)return;let s=o.actionsFor(f.sessionId);if(!s){S(i("ai.composerUnavailable"));return}let D=Y.trim();if(D==="")return;let u=f.filePath||f.fileName||"document.docx",j=f.truncated?`
${i("ai.quoteTruncated")}`:"",h=`[${i("ai.sourceFile")}${u}]
${f.text}${j}`,M=f.text.length>160?`${f.text.slice(0,160)}…`:f.text,R={label:i("ai.quoteLabel"),title:u,detail:`${i("ai.selectedText")} · ${f.originalLength} ${i("ai.charUnit")}`,body:M};if(!Se(s,{quote:h,summary:R,instruction:D})){S(i("ai.insertFailed"));return}o.clearSelection(f.owner),Q.current=!1,C(null),G(""),S("")},pe=s=>{if(s.key==="Escape"){s.preventDefault(),s.stopPropagation(),P(!0);return}if(s.key!=="Tab")return;let D=z.current;if(!D)return;let u=Array.from(D.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(N=>N instanceof HTMLElement);if(u.length===0){s.preventDefault();return}let j=u[0],h=u[u.length-1],M=typeof document>"u"?null:document.activeElement,R=M===null?-1:u.indexOf(M);s.shiftKey?R<=0&&(s.preventDefault(),h.focus()):(R===-1||R===u.length-1)&&(s.preventDefault(),j.focus())},B=null;if(T&&Z&&T.rect){let s=typeof window>"u"?1024:window.innerWidth,D=typeof window>"u"?768:window.innerHeight,u=T.rect,j=typeof u.right=="number"?u.right:u.x+(u.width||0),h=typeof u.bottom=="number"?u.bottom:u.y+(u.height||0),M=Math.min(Math.max(8,j+4),Math.max(8,s-76)),R=h+6;R+30>D-8&&(R=Math.max(8,u.y-36)),B=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${M}px`,top:`${R}px`},"aria-label":i("ai.buttonAria"),title:i("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:N=>{N.pointerType==="mouse"&&N.preventDefault()},onMouseDown:N=>{N.preventDefault()},onClick:H,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),i("ai.buttonLabel")]})}let U=null;if(f&&(U=(0,t.jsxs)("div",{ref:z,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:pe,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:s=>{s.target===s.currentTarget&&P(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":re,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:re,className:"dsh-simple-office-ai-title",children:i("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":i("ai.dialogClose"),onClick:()=>P(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{children:i("ai.sourceFile")}),f.filePath||f.fileName]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-meta",children:[i("ai.selectedText")," · ",f.originalLength," ",i("ai.charUnit")]}),(0,t.jsx)("pre",{className:"dsh-simple-office-ai-quote",children:f.text}),f.truncated?(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:i("ai.truncatedNotice")}):null,(0,t.jsx)("label",{className:"dsh-simple-office-ai-label",htmlFor:I,children:i("ai.instructionLabel")}),(0,t.jsx)("textarea",{id:I,ref:J,className:"dsh-simple-office-ai-textarea",rows:4,value:Y,placeholder:i("ai.instructionPlaceholder"),onChange:s=>{G(s.target.value),c!==""&&S("")}}),c!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:c}):null,(0,t.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:i("ai.confirmHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>P(!0),children:i("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ue,disabled:Y.trim()==="",children:i("ai.confirm")})]})]})]})]})),B===null&&U===null)return null;let E=U===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:me}),U]});return(0,t.jsxs)(t.Fragment,{children:[B,E===null?null:y===null?E:(0,t.jsx)(y,{children:E})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:we,locale:de},L)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},K)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:de},ge)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
