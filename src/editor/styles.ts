export const css = `
:host{display:block;width:100%;height:100%;min-height:320px;color:var(--oe-text,#20342b);font:12px/1.4 var(--oe-font,Inter,-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC",sans-serif)}
*{box-sizing:border-box}
button,input,select,textarea{font:inherit;color:inherit}
button{cursor:pointer;border:0;background:transparent;border-radius:4px;white-space:nowrap}
button:hover{background:var(--oe-accent-soft,#e9f4ee)}
button:disabled{cursor:default;opacity:.4}
button:focus-visible,input:focus-visible,select:focus-visible{outline:2px solid var(--oe-accent,#16734c);outline-offset:1px}
button.active{background:var(--oe-accent-soft,#e9f4ee);color:var(--oe-accent,#16734c)}
.tool-icon{width:16px;height:16px;flex:none;pointer-events:none}
.tool-button{display:inline-flex;align-items:center;justify-content:flex-start;gap:6px}
.tool-text{white-space:nowrap}
.tool-control{display:flex;align-items:center;gap:6px;white-space:nowrap}
.tool-control select{margin-left:auto;min-width:58px}
.tool-control input[type=color]{margin-left:auto}
.shell{display:flex;container-type:inline-size;flex-direction:column;height:100%;background:#fff;overflow:hidden;border:1px solid var(--oe-border,#dde4e0)}
.menubar{display:flex;overflow-x:auto;flex-shrink:0;scrollbar-width:thin;align-items:center;gap:4px;height:38px;padding:0 14px;border-bottom:1px solid var(--oe-border,#dde4e0);background:#fbfcfb}
.menubar button{padding:7px 12px;flex-shrink:0}
.menubar .selected{color:var(--oe-accent,#16734c);font-weight:600;box-shadow:inset 0 -2px var(--oe-accent,#16734c);border-radius:0}
.menubar .end{margin-left:auto;display:flex;gap:6px}
.primary{background:var(--oe-accent,#16734c)!important;color:white!important}
.toolbar-frame{position:relative;flex:none}
.toolbar-nav{position:absolute;z-index:1;top:0;bottom:1px;width:26px;background:white;color:var(--oe-accent,#16734c);font-size:23px;border-radius:0}
.toolbar-nav:first-child{left:0;box-shadow:4px 0 7px -4px #20342b44}
.toolbar-nav:last-child{right:0;box-shadow:-4px 0 7px -4px #20342b44}
.toolbar{display:flex;align-items:center;min-height:76px;padding:6px 12px;scroll-padding-inline:30px;scrollbar-width:none;border-bottom:1px solid var(--oe-border,#dde4e0);overflow-x:auto}
.group{display:grid;grid-template-rows:repeat(2,30px);grid-auto-flow:column;gap:3px 5px;align-items:center;padding:0 9px;border-right:1px solid var(--oe-border,#dde4e0);flex-shrink:0}
.group:first-child{padding-left:0}
.group:last-child{border-right:0}
.toolbar button{height:30px;justify-content:center;min-width:30px;padding:4px 6px}
.toolbar select,.toolbar input[type=number]{height:28px;border:1px solid var(--oe-border,#dde4e0);background:#fff;border-radius:4px;padding:2px 5px;max-width:135px}
.toolbar input[type=color]{width:26px;height:26px;padding:3px;border:1px solid var(--oe-border,#dde4e0);border-radius:4px;background:#fff;cursor:pointer}
.stack{display:flex;flex-direction:column;gap:3px}
.group-label{font-size:10px;color:var(--oe-muted,#596f62);text-align:center}
.formula-bar{display:flex;align-items:center;height:36px;flex-shrink:0;border-bottom:1px solid var(--oe-border,#dde4e0);gap:8px;padding:3px 10px}
.address{width:96px;text-align:center;border:0;border-right:1px solid var(--oe-border,#dde4e0);border-radius:0!important;height:24px;font-size:12px}
.formula-symbol{font:italic 16px Georgia;color:var(--oe-muted,#596f62);padding:0 8px}
.formula{border:0;flex:1;min-width:0;height:26px;background:white;padding:2px 6px}
.viewport{position:relative;flex:1;min-height:80px;overflow:hidden;background:white;outline:none}
.scroll{position:absolute;inset:0;overflow:scroll}
.scroll::-webkit-scrollbar{width:12px;height:12px;background:#f7f9f8}
.scroll::-webkit-scrollbar-thumb{border:3px solid #f7f9f8;border-radius:8px;background:#c5d2ca}
.scroll::-webkit-scrollbar-thumb:hover{background:#93a99b}
.spacer{pointer-events:none}
.canvas{position:absolute;left:0;top:0;touch-action:none;outline:none}
.cell-input{position:absolute;z-index:4;border:2px solid var(--oe-accent,#16734c);background:white;padding:3px 5px;outline:none;resize:none;overflow:hidden;box-shadow:0 2px 8px #0001;font-size:13px}
.cell-input[hidden]{display:none}
.sheetbar{display:flex;align-items:center;min-height:38px;background:#f7f9f8;border-top:1px solid var(--oe-border,#dde4e0);padding:0 12px;gap:8px;flex-shrink:0}
.sheetbar .tabs{position:relative;display:flex;scrollbar-width:thin;overflow-x:auto;gap:4px;min-width:0;flex:1}
.sheet-tab{padding:10px 16px;flex-shrink:0;border-radius:0!important;position:relative}
.sheet-tab.selected{color:var(--oe-accent,#16734c);font-weight:600;background:#fff;box-shadow:inset 0 -2px var(--oe-accent,#16734c)}
.add-sheet{font-size:22px;color:var(--oe-muted,#596f62);padding:0 9px}
.statusbar{white-space:nowrap;height:29px;display:flex;align-items:center;gap:14px;padding:0 14px;border-top:1px solid var(--oe-border,#dde4e0);font-size:11px;color:var(--oe-muted,#596f62);flex-shrink:0}
.statusbar .stats{margin-left:auto;min-width:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.status-dot{width:6px;height:6px;background:var(--oe-accent,#16734c);border-radius:50%;display:inline-block;margin-right:5px}
.toast{position:absolute;bottom:15px;left:50%;transform:translateX(-50%);background:#213c30;color:#fff;padding:9px 15px;border-radius:6px;max-width:85%;box-shadow:0 5px 20px #0002;z-index:8;white-space:pre-wrap}
.toast[hidden]{display:none}
.overlay{position:absolute;inset:0;background:#13241c55;z-index:20;display:flex;align-items:center;justify-content:center;padding:20px}
.dialog{width:400px;max-width:100%;max-height:90%;overflow:auto;background:white;border-radius:10px;box-shadow:0 20px 70px #0003;padding:24px}
.dialog h2{margin:0 0 18px;font-size:18px}
.dialog label{display:block;margin:12px 0 5px}
.dialog input,.dialog select{width:100%;height:35px;border:1px solid var(--oe-border,#dde4e0);border-radius:5px;padding:7px}
.dialog pre{white-space:pre-wrap;max-height:260px;overflow:auto;font:12px/1.7 var(--oe-font,Inter,-apple-system,BlinkMacSystemFont,"Segoe UI","PingFang SC",sans-serif);background:#f6f8f7;padding:12px}
.dialog footer{display:flex;justify-content:flex-end;gap:8px;margin-top:22px}
.dialog footer button{padding:8px 16px;border:1px solid var(--oe-border,#dde4e0)}
.context-menu{position:absolute;z-index:15;background:#fff;box-shadow:0 6px 30px #0002;border:1px solid var(--oe-border,#dde4e0);border-radius:7px;padding:5px;min-width:180px}
.context-menu button{display:block;width:100%;text-align:left;padding:7px 12px}
.a11y{position:absolute;width:1px;height:1px;overflow:hidden;clip-path:inset(50%)}
.dialog input[type=checkbox]{width:16px;height:16px;vertical-align:middle}
.dialog-level{border:1px solid var(--oe-border,#dde4e0);border-radius:5px;margin:12px 0;padding:10px}
.dialog-action{padding:7px 10px;border:1px solid var(--oe-border,#dde4e0);margin:8px 6px 0 0}
.dialog-error{color:#ac3030;margin-top:12px}
.filter-values{max-height:180px;overflow:auto;border:1px solid var(--oe-border,#dde4e0);padding:5px}
.sort-dialog{width:560px}
.sort-dialog .dialog-level{display:grid;grid-template-columns:1fr 1fr;gap:6px 12px}
.sort-dialog .dialog-level label{margin:0}
.sort-dialog .dialog-level label:first-of-type{grid-column:1;grid-row:1}
.sort-dialog .dialog-level select:first-of-type{grid-column:1;grid-row:2}
.sort-dialog .dialog-level label:nth-of-type(2){grid-column:2;grid-row:1}
.sort-dialog .dialog-level select:nth-of-type(2){grid-column:2;grid-row:2}
.sort-dialog .dialog-level button{grid-column:1/-1;justify-self:start}
.dialog label:has(+input[type=checkbox]){display:inline-block;margin-right:8px}
.dialog .filter-value{display:flex;align-items:center;gap:8px;margin:5px}
.filter-value input{flex:none}
.dialog [hidden]{display:none!important}
.formula-help{position:absolute;z-index:10;border:1px solid var(--oe-border,#dde4e0);border-radius:8px;background:#fff;box-shadow:0 8px 28px #18372824;overflow:auto;padding:12px;color:var(--oe-text,#20342b);font-size:12px}
.formula-help[hidden],.formula-suggestions[hidden],.formula-help-detail[hidden]{display:none}
.formula-help-title{color:var(--oe-accent,#16734c);font-weight:650;font-size:13px;margin-bottom:5px}
.formula-help-guidance{color:var(--oe-muted,#596f62);line-height:1.7;margin-bottom:8px}
.formula-suggestions{border-block:1px solid var(--oe-border,#dde4e0);padding:4px 0;margin:0 -4px}
.formula-option{display:flex;align-items:center;gap:10px;width:100%;padding:7px 8px;text-align:left;white-space:normal;line-height:1.4}
.formula-option[aria-selected=true]{background:var(--oe-accent-soft,#e9f4ee);color:var(--oe-accent,#16734c)}
.formula-option-name{min-width:85px;font:600 12px ui-monospace,SFMono-Regular,Consolas,monospace}
.formula-option>span:last-child{color:var(--oe-muted,#596f62);font-size:11px}
.formula-help-detail{padding-top:10px}
.formula-signature{font:12px/1.8 ui-monospace,SFMono-Regular,Consolas,monospace;overflow-wrap:anywhere}
.formula-signature strong{background:var(--oe-accent-soft,#e9f4ee);color:var(--oe-accent,#16734c);border-radius:3px;padding:2px 3px}
.formula-description{color:var(--oe-muted,#596f62);margin-top:3px}
.formula-help-footer{font-size:10px;color:var(--oe-muted,#596f62);padding-top:9px;line-height:1.6}

.import-preview{max-width:75vw;max-height:300px;overflow:auto;grid-column:1/-1}
.import-preview table{border-collapse:collapse}
.import-preview td,.import-preview th{border:1px solid #dbe4df;padding:6px;max-width:220px;overflow:hidden;white-space:nowrap}
.tool-button[aria-pressed="true"]{background:var(--oe-accent-soft,#e9f4ee);color:var(--oe-accent,#16734c)}
.tool-button[aria-pressed="mixed"]{outline:1px dashed currentColor}
.validation-choice{position:absolute;right:18px;top:32px;z-index:5;max-width:180px}
@container (max-width:1650px) {
  .toolbar :is([data-action=undo],[data-action=redo],[data-action=bold],[data-action=italic],[data-action=underline],[data-action=left],[data-action=center],[data-action=right]) .tool-text{display:none}
  .toolbar .tool-control .tool-text{display:none}
}
@container (max-width:1450px) {
  .toolbar[data-active-tab=home] :is([data-action=copy],[data-action=formatPainter],[data-action=wrap],[data-action=border],[data-action=borderOptions]) .tool-text{display:none}
}
@container (max-width:1150px) {
  .toolbar{padding-inline:7px}
  .group{padding-inline:6px;column-gap:3px}
  .toolbar[data-active-tab=home] .tool-button .tool-text{display:none}
  .toolbar[data-active-tab=home] select{max-width:110px}
}
@container (max-width:700px) {
  .menubar{padding:0 5px;gap:2px}
  .menubar button{padding:7px 8px}
  .menubar [data-tab] .tool-icon{display:none}
  .menubar .end{gap:3px}
  .menubar .end [data-action] .tool-text{display:none}
  .sheetbar{padding-inline:5px;gap:2px}
  .sheet-tab{padding-inline:10px}
  .formula-bar{padding-inline:6px;gap:4px}
  .address{width:78px}
  .statusbar{gap:7px;padding-inline:7px}
}
@container (max-width:480px) {
  .menubar button{padding-inline:6px}
  .statusbar .tool-button{padding:3px}
  .statusbar .tool-button span,.zoom-control .tool-text{display:none}
}
`;
