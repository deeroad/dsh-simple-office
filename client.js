window.__ModuleLoader__.load({id:"dsh-simple-office",factory:require=>{var module={exports:{}};var exports=module.exports;var ze=Object.create;var le=Object.defineProperty;var He=Object.getOwnPropertyDescriptor;var Me=Object.getOwnPropertyNames;var qe=Object.getPrototypeOf,Pe=Object.prototype.hasOwnProperty;var Be=(e,a)=>{for(var d in a)le(e,d,{get:a[d],enumerable:!0})},ve=(e,a,d,p)=>{if(a&&typeof a=="object"||typeof a=="function")for(let o of Me(a))!Pe.call(e,o)&&o!==d&&le(e,o,{get:()=>a[o],enumerable:!(p=He(a,o))||p.enumerable});return e};var Ue=(e,a,d)=>(d=e!=null?ze(qe(e)):{},ve(a||!e||!e.__esModule?le(d,"default",{value:e,enumerable:!0}):d,e)),$e=e=>ve(le({},"__esModule",{value:!0}),e);var Ye={};Be(Ye,{appendQuoteToComposer:()=>Se,apply:()=>_e,inject:()=>We,parseSessionFileAddress:()=>re});module.exports=$e(Ye);var r=Ue(require("react"),1);var me=`.dsh-simple-office-root {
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
`;var ce={"renderer.title":"DOCX 编辑器","docx.loading":"正在打开文档…","docx.loadingEditor":"正在加载编辑器…","docx.readFailedTitle":"无法读取文档","docx.readFailedHint":"请检查文件是否仍然存在且可读取，然后重试。","docx.editorFailedTitle":"无法加载文档编辑器","docx.editorFailedHint":"文档内容已读取，但编辑器模块加载失败。请重试或刷新页面。","docx.badAddressTitle":"无法打开这个文档","docx.badAddressHint":"当前标签页没有指向本会话中的文件。","docx.badAddress":"无法识别当前会话中的文档地址。","docx.crashedTitle":"文档视图出现异常","docx.crashedHint":"请尝试重新加载文档；如果持续失败，文件可能包含暂不支持的格式。","docx.retry":"重试","docx.save":"保存","docx.saving":"保存中…","docx.saved":"已保存","docx.unsaved":"未保存","docx.saveDenied":"当前会话没有写入这个文件的权限。","docx.fileMissing":"文件已不存在，无法保存。","docx.saveFailed":"保存失败，请重试。","docx.editorNotReady":"编辑器尚未准备好，请稍后再试。","docx.versionUnavailable":"无法获取当前文件版本，请重新打开文档后再试。","docx.externalChangeTitle":"文件已在外部修改","docx.externalChangeHint":"你还有未保存的修改。重新加载会丢弃这些修改；保留我的修改后，下次保存会覆盖磁盘上的版本。","docx.reloadDiscard":"重新加载（丢弃修改）","docx.keepMine":"保留我的修改","docx.conflictBusy":"正在处理…","ai.buttonLabel":"AI编辑","ai.buttonAria":"引用选中的文字并请 AI 编辑","ai.dialogTitle":"AI编辑","ai.dialogClose":"关闭","ai.sourceFile":"来源文件：","ai.selectedText":"选中的内容","ai.charUnit":"字符","ai.truncatedNotice":"选区超过 8000 个字符，已截断到 8000 个字符。","ai.quoteTruncated":"（选区已截断到 8000 个字符）","ai.instructionLabel":"希望 AI 怎么修改？","ai.instructionPlaceholder":"例如：把这段改得更简洁，并保留所有数字。","ai.confirm":"加入输入框","ai.sendNow":"立即发送","ai.cancel":"取消","ai.confirmHint":"加入输入框不会发送；立即发送会提交当前输入框的全部内容。","ai.quoteLabel":"引用","ai.composerUnavailable":"当前会话的输入框尚未准备好，请稍后再试。","ai.insertFailed":"没能把引用加入输入框，请重试。"},de={"renderer.title":"DOCX editor","docx.loading":"Opening document…","docx.loadingEditor":"Loading the editor…","docx.readFailedTitle":"Couldn't read the document","docx.readFailedHint":"Check that the file still exists and is readable, then try again.","docx.editorFailedTitle":"Couldn't load the document editor","docx.editorFailedHint":"The document was read, but the editor module failed to load. Try again or refresh the page.","docx.badAddressTitle":"Can't open this document","docx.badAddressHint":"This tab doesn't point to a file in the current session.","docx.badAddress":"This document address isn't a file in the current session.","docx.crashedTitle":"The document view stopped","docx.crashedHint":"Try reloading the document. If it keeps failing, the file may use content that is not supported yet.","docx.retry":"Retry","docx.save":"Save","docx.saving":"Saving…","docx.saved":"Saved","docx.unsaved":"Unsaved changes","docx.saveDenied":"This session can't write to this file.","docx.fileMissing":"The file no longer exists, so it could not be saved.","docx.saveFailed":"Couldn't save. Try again.","docx.editorNotReady":"The editor is not ready yet. Try again in a moment.","docx.versionUnavailable":"The current file version is unavailable. Reopen the document and try again.","docx.externalChangeTitle":"The file changed on disk","docx.externalChangeHint":"You still have unsaved edits. Reloading discards them; keeping your edits means the next save overwrites the version on disk.","docx.reloadDiscard":"Reload (discard edits)","docx.keepMine":"Keep my edits","docx.conflictBusy":"Working…","ai.buttonLabel":"AI Edit","ai.buttonAria":"Quote the selected text and ask AI to edit it","ai.dialogTitle":"AI Edit","ai.dialogClose":"Close","ai.sourceFile":"Source file: ","ai.selectedText":"Selected text","ai.charUnit":"characters","ai.truncatedNotice":"The selection exceeds 8,000 characters and was truncated to 8,000.","ai.quoteTruncated":"(selection truncated to 8,000 characters)","ai.instructionLabel":"How should AI revise it?","ai.instructionPlaceholder":"For example: make this more concise and keep every number.","ai.confirm":"Add to message","ai.sendNow":"Send now","ai.cancel":"Cancel","ai.confirmHint":"Add to message only fills the input; Send now submits everything in the input.","ai.quoteLabel":"Quote","ai.composerUnavailable":"This session's input box isn't ready yet. Try again in a moment.","ai.insertFailed":"Couldn't add the quote to the input box. Try again."};var t=require("react/jsx-runtime"),fe="simpleOffice",we="dsh-simple-office/docx",Oe="./client.docx.js",Re="dsh-resource://file/",Ke="api/simple-office/save",ke=8e3,We=["slots","locale","documentPreviews","remote","remote.workspaceFiles","theme"],oe;function Qe(){if(oe!==void 0)return oe;let e=Promise.resolve().then(()=>require.async(Oe)).catch(a=>{throw oe===e&&(oe=void 0),a});return oe=e,e}function re(e){try{if(typeof e!="string"||!e.startsWith(Re))return null;let a=e.search(/[?#]/),d=e.slice(Re.length,a===-1?void 0:a).split("/");if(d[0]!=="session")return null;let[p,...o]=d.slice(1);return!p||o.length===0?null:{sessionId:decodeURIComponent(p),path:o.map(decodeURIComponent).join("/")}}catch{return null}}function Ve(){let e={selection:null,actionsRevision:0},a=new Set,d=new Map,p=()=>{for(let o of[...a])o()};return{subscribe(o){return a.add(o),()=>{a.delete(o)}},getSnapshot(){return e},setSelection(o){e.selection!==o&&(e={...e,selection:o},p())},clearSelection(o){e.selection!==null&&(o!==void 0&&e.selection.owner!==o||(e={...e,selection:null},p()))},setActions(o,L){let K=d.get(o);if(L===void 0){if(K===void 0)return;d.delete(o)}else{if(K===L)return;d.set(o,L)}e={...e,actionsRevision:e.actionsRevision+1},p()},clearActions(o,L){d.get(o)===L&&(d.delete(o),e={...e,actionsRevision:e.actionsRevision+1},p())},actionsFor(o){return d.get(o)}}}function Se(e,a){if(!e)return!1;let d=String(a&&a.quote||"").trim(),p=String(a&&a.instruction||"").trim();if(d===""||p==="")return!1;try{let o=()=>{try{return typeof e.captureInsertion=="function"?e.captureInsertion():null}catch{return null}},L=i=>{if(!i)return null;let v=typeof i.end=="number"?i.end:i.start;return typeof v!="number"?i:{...i,start:v,end:v}},K=i=>{if(typeof e.insertText!="function")return!1;for(let v=0;v<2;v+=1){let f=L(o());if(!f)return!1;if(e.insertText(i,f)!==!1)return!0}return!1};(()=>{let i=o();return!!(i&&(typeof i.start=="number"&&i.start>0||typeof i.start=="number"&&typeof i.end=="number"&&i.end>i.start))})()&&K(`
`);let g=!1;if(typeof e.insertQuote=="function")try{g=e.insertQuote(d,a&&a.summary)!==!1}catch(i){console.error("[dsh-simple-office] insertQuote failed",i),g=!1}if(g){if(typeof e.insertText=="function"){let i=!1;for(let v=0;v<3&&!i;v+=1){let f=L(o());if(!f)break;i=e.insertText(` ${p}`,f)!==!1}i||console.error("[dsh-simple-office] quote was added but the instruction was not; it can be typed after the quote")}return!0}let m=d.split(`
`).map(i=>i?`> ${i}`:">").join(`
`);return K(`${m}
${p}`)}catch(o){return console.error("[dsh-simple-office] adding the quote failed",o),!1}}function Xe(e,a){if(e.length<=a)return e;let d=a,p=e.charCodeAt(d-1);return p>=55296&&p<=56319&&(d-=1),e.slice(0,d)}function ue(e){return e instanceof Error?e.message:typeof e=="string"?e:e&&typeof e.message=="string"?e.message:""}var ge=class extends r.Component{constructor(a){super(a),this.state={error:null}}static getDerivedStateFromError(a){return{error:a}}componentDidCatch(a){console.error("[dsh-simple-office] DOCX view crashed",a)}render(){return this.state.error!==null?this.props.fallback(this.state.error):this.props.children}};function Ce({label:e}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"status","aria-live":"polite",children:[(0,t.jsx)("span",{className:"dsh-simple-office-spinner","aria-hidden":"true"}),(0,t.jsx)("span",{children:e})]})}function be({title:e,hint:a,detail:d,actionLabel:p,onAction:o}){return(0,t.jsxs)("div",{className:"dsh-simple-office-state",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-state-title",children:e}),a?(0,t.jsx)("p",{className:"dsh-simple-office-hint",children:a}):null,d?(0,t.jsx)("code",{className:"dsh-simple-office-detail",children:d}):null,o&&p?(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:o,children:p}):null]})}function _e(e){e.effect(()=>e.locale.register(fe,{zh:ce,en:de}),"dsh-simple-office: dictionaries");let a=e.locale.bind(fe);e.effect(()=>e.documentPreviews.register({id:we,extensions:["docx"],binaryExtensions:["docx"],priority:"extension",title:()=>a("renderer.title"),loading:"renderer",wrap:!1}),"dsh-simple-office: docx preview definition");let d={subscribe:g=>e.on("theme/change",()=>{g()}),get:()=>e.theme.getTheme().active.colorScheme==="dark"?"dark":"light"},p={subscribe:g=>e.on("locale/change",()=>{g()}),get:()=>e.locale.getLocale().active},o=Ve();function L(g){let{resourceAddress:m,content:i,t:v}=g,f=g.useTabInfo(),C=f.tab.signal,V=r.useSyncExternalStore(d.subscribe,d.get,d.get),G=r.useSyncExternalStore(p.subscribe,p.get,p.get),c=r.useMemo(()=>typeof v=="function"?v:n=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:de)[n]??n,[v]),S=r.useMemo(()=>re(m),[m]),z=r.useId(),J=r.useRef({});J.current={owner:z,sessionId:g.sessionId??(S===null?null:S.sessionId),visible:f.tab.visible,filePath:S===null?"document.docx":S.path,fileName:S===null?"document.docx":S.path.split("/").pop()||S.path};let E=i&&i.kind==="renderer"?i:null,W=E===null?-1:E.revision,ne=i?i.kind:"none",[D,T]=r.useState({phase:"loading",bytes:null,error:"",problem:""}),Z=r.useRef(D);Z.current=D;let[H,B]=r.useState({phase:"loading",Component:null,error:"",retryable:!1}),[ae,pe]=r.useState(0),[U,$]=r.useState(!1),F=r.useRef(!1),[s,N]=r.useState(!1),u=r.useRef(!1),[j,h]=r.useState(""),[M,R]=r.useState(!1),[A,ee]=r.useState(!1),q=r.useRef(!1);q.current=A;let k=r.useRef(E);k.current=E;let O=r.useRef(null),Q=r.useRef(null),X=r.useRef(void 0),te=r.useRef(null),Te=r.useCallback(n=>{let l=J.current;if(!n||!l.visible||!l.sessionId){o.clearSelection(l.owner);return}let w="",b=null;try{let P=typeof n.getSelectionRange=="function"?n.getSelectionRange():null,Y=P!==null&&P.anchor.blockId===P.head.blockId&&P.anchor.offset===P.head.offset;if(!P||Y){o.clearSelection(l.owner);return}w=typeof n.query=="function"?n.query({type:"selectedText"}):"",b=typeof n.getCaretRect=="function"?n.getCaretRect():null}catch(P){console.error("[dsh-simple-office] reading the selection failed",P),o.clearSelection(l.owner);return}let x=typeof w=="string"?w.trim():"";if(x===""||!b){o.clearSelection(l.owner);return}let y=x.length>ke;o.setSelection({owner:l.owner,sessionId:l.sessionId,filePath:l.filePath,fileName:l.fileName,text:y?Xe(x,ke):x,originalLength:x.length,truncated:y,rect:{x:b.x,y:b.y,width:b.width,height:b.height,top:b.top,right:b.right,bottom:b.bottom,left:b.left}})},[]);r.useEffect(()=>{let n=!0;return B({phase:"loading",Component:null,error:"",retryable:!1}),Qe().then(l=>{if(!n)return;let w=l&&l.DocxEditorBody;if(typeof w!="function"){B({phase:"error",Component:null,retryable:!1,error:"client.docx.js did not export DocxEditorBody"});return}B({phase:"ready",Component:w,error:"",retryable:!1})},l=>{n&&B({phase:"error",Component:null,error:ue(l),retryable:!0})}),()=>{n=!1}},[ae]),r.useEffect(()=>{if(E===null)return;let n=te.current===m;if(Z.current.phase==="ready"&&n){if(u.current){O.current=E;return}if(F.current){O.current=E,R(!0);return}}let l=!0,w=new AbortController,b=()=>{w.abort()};C.aborted?b():C.addEventListener("abort",b,{once:!0}),F.current=!1,u.current=!1,q.current=!1,O.current=null,Q.current=null,X.current=void 0,$(!1),N(!1),R(!1),h(""),ee(!1),T({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(z);let x=re(m);return x===null?(k.current&&k.current.failed(),te.current=m,T({phase:"error",bytes:null,error:"",problem:"address"})):e.remote.workspaceFiles.readBytes(x.sessionId,x.path,{},w.signal).then(y=>{!l||w.signal.aborted||(y.ok?(X.current=y.value.version,te.current=m,O.current=null,k.current&&k.current.loaded(y.value.version),T({phase:"ready",bytes:y.value.data,error:"",problem:""})):(k.current&&k.current.failed(),te.current=m,T({phase:"error",bytes:null,error:ue(y.error&&y.error.message),problem:"read"})))},y=>{!l||w.signal.aborted||(k.current&&k.current.failed(),te.current=m,T({phase:"error",bytes:null,error:ue(y),problem:"read"}))}),()=>{l=!1,w.abort(),C.removeEventListener("abort",b)}},[ne,W,m,C,z]),r.useEffect(()=>()=>{o.clearSelection(z)},[D.phase,H.phase,f.tab.visible,z,o]),r.useEffect(()=>{if(!U||typeof window>"u")return;let n=l=>{l.preventDefault(),l.returnValue=""};return window.addEventListener("beforeunload",n),()=>window.removeEventListener("beforeunload",n)},[U]);let Ne=r.useCallback(n=>{Q.current=n},[]),Ae=r.useCallback(n=>{n&&n.source||(F.current||(F.current=!0,$(!0)),h(""))},[]),he=()=>{u.current||q.current||(F.current=!1,Q.current=null,X.current=void 0,O.current=null,$(!1),R(!1),h(""),T({phase:"loading",bytes:null,error:"",problem:""}),o.clearSelection(z),k.current&&k.current.reload())},Ie=()=>{if(u.current||q.current)return;let n=re(m);if(n===null){h(c("docx.badAddress"));return}q.current=!0,ee(!0),e.remote.workspaceFiles.stat(n.sessionId,n.path,C).then(l=>{if(!C.aborted){if(q.current=!1,ee(!1),!l.ok){console.error("[dsh-simple-office] could not read the external file version",l.error),h(c("docx.versionUnavailable"));return}X.current=l.value.version,O.current=null,k.current&&k.current.loaded(l.value.version),R(!1),h("")}},l=>{C.aborted||(q.current=!1,ee(!1),console.error("[dsh-simple-office] could not read the external file version",l),h(c("docx.versionUnavailable")))})};async function ye(){if(!F.current||u.current||q.current||M)return;let n=Q.current,l=re(m),w=X.current;if(!n||typeof n.save!="function"){h(c("docx.editorNotReady"));return}if(l===null){h(c("docx.badAddress"));return}if(typeof w!="string"||w===""){h(c("docx.versionUnavailable"));return}let b=null;try{b=typeof n.getDocumentHandle=="function"?n.getDocumentHandle():null}catch{b=null}u.current=!0,N(!0),h("");let x="";try{let y=await n.save();if(!(y instanceof ArrayBuffer)||y.byteLength===0)throw new Error("the editor returned no DOCX bytes");let P=new URLSearchParams({sessionId:l.sessionId,path:l.path,expectedVersion:w}),Y=await fetch(`${Ke}?${P.toString()}`,{method:"POST",headers:{"content-type":"application/octet-stream"},body:y,signal:C}),I=null;try{I=await Y.json()}catch{I=null}if(!Y.ok||!I||I.ok!==!0){if(x=I&&typeof I.code=="string"?I.code:"",x!=="stale")if(x==="sandbox"||x==="permission")h(c("docx.saveDenied"));else if(x==="not-found")h(c("docx.fileMissing"));else{let Le=I&&typeof I.message=="string"&&I.message!==""?I.message:`HTTP ${Y.status}`;h(`${c("docx.saveFailed")} (${Le})`)}console.error("[dsh-simple-office] save failed",{status:Y.status,code:x,message:I&&I.message});return}let se=I.version;if(typeof se!="string"||se==="")throw new Error("the save response did not include a new file version");X.current=se,O.current=null,k.current&&k.current.loaded(se);let ie=null;try{ie=Q.current&&typeof Q.current.getDocumentHandle=="function"?Q.current.getDocumentHandle():null}catch{ie=null}b!==null&&ie!==null&&b.loadId===ie.loadId&&b.revision===ie.revision&&(F.current=!1,$(!1)),h("")}catch(y){if(C.aborted)return;x===""&&(console.error("[dsh-simple-office] save request failed",y),h(c("docx.saveFailed")))}finally{u.current=!1,C.aborted||(N(!1),(x==="stale"||O.current!==null)&&(O.current=null,R(!0)))}}let De=n=>{!(n.ctrlKey||n.metaKey)||n.altKey||n.shiftKey||n.key.toLowerCase()==="s"&&(n.preventDefault(),n.stopPropagation(),ye())},_;if(D.phase==="error"){let n=D.problem==="address";_=(0,t.jsx)(be,{title:c(n?"docx.badAddressTitle":"docx.readFailedTitle"),hint:c(n?"docx.badAddressHint":"docx.readFailedHint"),detail:D.error,actionLabel:n?void 0:c("docx.retry"),onAction:n?void 0:he})}else if(D.phase==="loading")_=(0,t.jsx)(Ce,{label:c("docx.loading")});else if(H.phase==="error")_=(0,t.jsx)(be,{title:c("docx.editorFailedTitle"),hint:c("docx.editorFailedHint"),detail:H.error,actionLabel:H.retryable?c("docx.retry"):void 0,onAction:H.retryable?()=>{pe(n=>n+1)}:void 0});else if(H.phase==="loading")_=(0,t.jsx)(Ce,{label:c("docx.loadingEditor")});else{let n=H.Component;_=(0,t.jsx)(ge,{fallback:l=>(0,t.jsx)(be,{title:c("docx.crashedTitle"),hint:c("docx.crashedHint"),detail:ue(l),actionLabel:c("docx.retry"),onAction:he}),children:(0,t.jsx)(n,{bytes:D.bytes,colorMode:V,locale:G,onReady:Ne,onChange:Ae,onSelectionChange:Te})},m)}let Ee=D.phase==="ready"&&H.phase==="ready",Fe=!U||s||A||M;return(0,t.jsxs)("div",{className:"dsh-simple-office-root",onKeyDownCapture:De,onScrollCapture:()=>{o.clearSelection(z)},children:[(0,t.jsx)("style",{"data-dsh-simple-office":"shell",children:me}),Ee?(0,t.jsxs)("div",{className:"dsh-simple-office-bar",children:[(0,t.jsxs)("div",{className:"dsh-simple-office-status",children:[(0,t.jsx)("span",{className:"dsh-simple-office-dot","data-dirty":U?"true":void 0,"data-saving":s?"true":void 0,"aria-hidden":"true"}),(0,t.jsx)("span",{children:c(s?"docx.saving":U?"docx.unsaved":"docx.saved")})]}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:()=>{ye()},disabled:Fe,"aria-keyshortcuts":"Control+S Meta+S",children:c(s?"docx.saving":"docx.save")})]}):null,M?(0,t.jsxs)("div",{className:"dsh-simple-office-conflict",role:"alert",children:[(0,t.jsx)("div",{className:"dsh-simple-office-conflict-title",children:c("docx.externalChangeTitle")}),(0,t.jsx)("p",{className:"dsh-simple-office-conflict-hint",children:c("docx.externalChangeHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-conflict-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:he,disabled:s||A,children:c("docx.reloadDiscard")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:Ie,disabled:s||A,children:c(A?"docx.conflictBusy":"docx.keepMine")})]})]}):null,j?(0,t.jsx)("div",{className:"dsh-simple-office-save-error",role:"alert",children:j}):null,_]})}function K(g){let m=g.sessionId,i=g.inputActions;return r.useEffect(()=>{if(!(!m||!i))return o.setActions(m,i),()=>{o.clearActions(m,i)}},[m,i]),null}function xe(g){let m=r.useSyncExternalStore(o.subscribe,o.getSnapshot,o.getSnapshot),i=typeof g.t=="function"?g.t:s=>(e.locale.getLocale().active.toLowerCase().startsWith("zh")?ce:de)[s]??s,v=typeof g.useDocumentPortal=="function"?g.useDocumentPortal():null,[f,C]=r.useState(null),[V,G]=r.useState(""),[c,S]=r.useState(""),z=r.useRef(null),J=r.useRef(null),E=r.useRef(null),W=r.useRef(!1),ne=r.useId(),D=r.useId(),T=m.selection,Z=T===null?void 0:o.actionsFor(T.sessionId);r.useEffect(()=>{if(!f)return;E.current=typeof document>"u"?null:document.activeElement;let s=typeof requestAnimationFrame=="function"?requestAnimationFrame(()=>{J.current?.focus()}):null;return()=>{s!==null&&typeof cancelAnimationFrame=="function"&&cancelAnimationFrame(s)}},[f]),r.useEffect(()=>{if(f||!W.current)return;W.current=!1;let s=E.current;E.current=null,s&&s.isConnected&&typeof s.focus=="function"&&s.focus()},[f]);let H=()=>{!T||!Z||(G(""),S(""),W.current=!1,C(T))},B=s=>{W.current=s,S(""),C(null)},ae=(s=!1)=>{if(!f)return;let N=o.actionsFor(f.sessionId);if(!N){S(i("ai.composerUnavailable"));return}let u=V.trim();if(u==="")return;let j=f.filePath||f.fileName||"document.docx",h=f.truncated?`
${i("ai.quoteTruncated")}`:"",M=`[${i("ai.sourceFile")}${j}]
${f.text}${h}`,R=f.text.length>160?`${f.text.slice(0,160)}…`:f.text,A={label:i("ai.quoteLabel"),title:j,detail:`${i("ai.selectedText")} · ${f.originalLength} ${i("ai.charUnit")}`,body:R};if(!Se(N,{quote:M,summary:A,instruction:u})){S(i("ai.insertFailed"));return}if(s&&typeof N.submit=="function")try{N.submit()}catch(q){console.error("[dsh-simple-office] submitting the composer failed",q)}o.clearSelection(f.owner),W.current=!1,C(null),G(""),S("")},pe=s=>{if(s.key==="Escape"){s.preventDefault(),s.stopPropagation(),B(!0);return}if(s.key!=="Tab")return;let N=z.current;if(!N)return;let u=Array.from(N.querySelectorAll("button:not([disabled]), textarea:not([disabled])")).filter(A=>A instanceof HTMLElement);if(u.length===0){s.preventDefault();return}let j=u[0],h=u[u.length-1],M=typeof document>"u"?null:document.activeElement,R=M===null?-1:u.indexOf(M);s.shiftKey?R<=0&&(s.preventDefault(),h.focus()):(R===-1||R===u.length-1)&&(s.preventDefault(),j.focus())},U=null;if(T&&Z&&T.rect){let s=typeof window>"u"?1024:window.innerWidth,N=typeof window>"u"?768:window.innerHeight,u=T.rect,j=typeof u.right=="number"?u.right:u.x+(u.width||0),h=typeof u.bottom=="number"?u.bottom:u.y+(u.height||0),M=Math.min(Math.max(8,j+4),Math.max(8,s-76)),R=h+6;R+30>N-8&&(R=Math.max(8,u.y-36)),U=(0,t.jsxs)("button",{type:"button",className:"dsh-simple-office-ai-button",style:{left:`${M}px`,top:`${R}px`},"aria-label":i("ai.buttonAria"),title:i("ai.buttonAria"),"aria-haspopup":"dialog",onPointerDown:A=>{A.pointerType==="mouse"&&A.preventDefault()},onMouseDown:A=>{A.preventDefault()},onClick:H,children:[(0,t.jsxs)("svg",{className:"dsh-simple-office-ai-icon",viewBox:"0 0 24 24",fill:"none",stroke:"currentColor",strokeWidth:"2",strokeLinecap:"round",strokeLinejoin:"round","aria-hidden":"true",focusable:"false",children:[(0,t.jsx)("path",{d:"M21 11.5a8.38 8.38 0 0 1-.9 3.8 8.5 8.5 0 0 1-7.6 4.7 8.38 8.38 0 0 1-3.8-.9L3 21l1.9-5.7a8.38 8.38 0 0 1-.9-3.8 8.5 8.5 0 0 1 4.7-7.6 8.38 8.38 0 0 1 3.8-.9h.5a8.48 8.48 0 0 1 8 8v.5z"}),(0,t.jsx)("circle",{cx:"8.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"12",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"}),(0,t.jsx)("circle",{cx:"15.5",cy:"11.5",r:"0.8",fill:"currentColor",stroke:"none"})]}),i("ai.buttonLabel")]})}let $=null;if(f&&($=(0,t.jsxs)("div",{ref:z,className:"dsh-simple-office-ai-layer",role:"presentation",onKeyDownCapture:pe,children:[(0,t.jsx)("div",{className:"dsh-simple-office-ai-mask","aria-hidden":"true",onMouseDown:s=>{s.target===s.currentTarget&&B(!0)}}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-dialog",role:"dialog","aria-modal":"true","aria-labelledby":ne,tabIndex:-1,children:[(0,t.jsxs)("div",{className:"dsh-simple-office-ai-header",children:[(0,t.jsx)("h2",{id:ne,className:"dsh-simple-office-ai-title",children:i("ai.dialogTitle")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-ai-close","aria-label":i("ai.dialogClose"),onClick:()=>B(!0),children:(0,t.jsx)("span",{"aria-hidden":"true",children:"×"})})]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-source",children:[(0,t.jsx)("span",{children:i("ai.sourceFile")}),f.filePath||f.fileName]}),(0,t.jsxs)("p",{className:"dsh-simple-office-ai-meta",children:[i("ai.selectedText")," · ",f.originalLength," ",i("ai.charUnit")]}),(0,t.jsx)("pre",{className:"dsh-simple-office-ai-quote",children:f.text}),f.truncated?(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:i("ai.truncatedNotice")}):null,(0,t.jsx)("label",{className:"dsh-simple-office-ai-label",htmlFor:D,children:i("ai.instructionLabel")}),(0,t.jsx)("textarea",{id:D,ref:J,className:"dsh-simple-office-ai-textarea",rows:4,value:V,placeholder:i("ai.instructionPlaceholder"),onChange:s=>{G(s.target.value),c!==""&&S("")}}),c!==""?(0,t.jsx)("p",{className:"dsh-simple-office-ai-error",role:"alert",children:c}):null,(0,t.jsxs)("div",{className:"dsh-simple-office-ai-footer",children:[(0,t.jsx)("p",{className:"dsh-simple-office-ai-hint",children:i("ai.confirmHint")}),(0,t.jsxs)("div",{className:"dsh-simple-office-ai-actions",children:[(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button outline",onClick:()=>B(!0),children:i("ai.cancel")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:ae,disabled:V.trim()==="",children:i("ai.confirm")}),(0,t.jsx)("button",{type:"button",className:"dsh-simple-office-button primary",onClick:()=>{ae(!0)},disabled:V.trim()===""||typeof o.actionsFor(f.sessionId)?.submit!="function",children:i("ai.sendNow")})]})]})]})]})),U===null&&$===null)return null;let F=$===null?null:(0,t.jsxs)(t.Fragment,{children:[(0,t.jsx)("style",{"data-dsh-simple-office":"overlay",children:me}),$]});return(0,t.jsxs)(t.Fragment,{children:[U,F===null?null:v===null?F:(0,t.jsx)(v,{children:F})]})}e.effect(()=>e.slots.inject("sidebar.right.tab.document",()=>e.slots.register({name:"sidebar.right.tab.document",key:we,locale:fe},L)),"dsh-simple-office: docx preview body"),e.effect(()=>e.slots.inject("conversation.composer.dock",()=>e.slots.register({name:"conversation.composer.dock",id:"dsh-simple-office.composer-actions",order:900},K)),"dsh-simple-office: composer actions bridge"),e.effect(()=>e.slots.inject("shell.overlay",()=>e.slots.register({name:"shell.overlay",id:"dsh-simple-office.ai",order:100,locale:fe},xe)),"dsh-simple-office: AI selection overlay")}

return module.exports;}});
