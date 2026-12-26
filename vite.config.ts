import { execSync } from "node:child_process";
import tailwindcss from "@tailwindcss/vite";
import react from "@vitejs/plugin-react";
import { VitePWA } from "vite-plugin-pwa";
import { defineConfig, lazyPlugins, type Plugin } from "vite-plus";
import path from "path";

function getCommitHash(): string {
  // 1. Explicit override
  if (process.env.VITE_COMMIT_HASH) {
    return process.env.VITE_COMMIT_HASH.trim().slice(0, 7);
  }

  // 2. CI environment variables
  const ciSha =
    process.env.GITHUB_SHA || process.env.CF_PAGES_COMMIT_SHA || process.env.VERCEL_GIT_COMMIT_SHA;

  if (ciSha) {
    return ciSha.slice(0, 7);
  }

  // 3. Local git repository
  try {
    return execSync("git rev-parse --short HEAD", {
      encoding: "utf8",
      stdio: ["ignore", "pipe", "ignore"],
    }).trim();
  } catch {
    // 4. Safe fallback when .git is absent (zip download, Docker, etc.)
    return "dev";
  }
}

function xSpreadsheetHooksPlugin(): Plugin {
  const TARGET_RE = /x-data-spreadsheet[\\/]dist[\\/]xspreadsheet\.js(?:$|\?)/;
  let seen = false;
  let patched = false;

  const replaceExact = (
    src: string,
    anchor: string,
    replacement: string,
    label: string,
  ): string => {
    const idx = src.indexOf(anchor);
    if (idx === -1) {
      throw new Error(`[xSpreadsheetHooksPlugin] Anchor not found: ${label}`);
    }
    if (src.indexOf(anchor, idx + anchor.length) !== -1) {
      throw new Error(`[xSpreadsheetHooksPlugin] Ambiguous anchor (multiple matches): ${label}`);
    }
    return src.slice(0, idx) + replacement + src.slice(idx + anchor.length);
  };

  return {
    name: "websheet-xspreadsheet-hooks",
    enforce: "pre",
    transform(code, id) {
      if (!TARGET_RE.test(id)) return null;
      seen = true;
      let out = code;

      // 1. Expose formula registry & hook setters on window.__websheetXSpreadsheet
      out = replaceExact(
        out,
        "We={};",
        `We={};var __wsPtPx={};function __wsToPx(t){var _v=__wsPtPx[t];if(void 0!==_v)return _v;for(var e=0;e<Pe.length;e+=1){var n=Pe[e];if(n.pt===t)return __wsPtPx[t]=n.px}return __wsPtPx[t]=t}function __wsFmtFont(name){if(!name||"string"!=typeof name)return"Arial, sans-serif";var clean=name.replace(/["';\\r\\n{}<>\\\\]/g,"").replace(/\\s+/g," ").trim().slice(0,64);if(!clean)return"Arial, sans-serif";return /^[A-Za-z][A-Za-z0-9-]*$/.test(clean)?clean+", sans-serif":'"'+clean+'", sans-serif'}var __wsHooks=typeof window!=="undefined"?(window.__websheetXSpreadsheet=window.__websheetXSpreadsheet||{formulas:Ne,formulaMap:We,evaluator:null,cellImageRenderer:null,canvasTheme:null,dataVersion:0,fonts:null,onFontSelect:null,autofillHandler:null,onCornerDoubleClick:null,autofillModifier:!1,cellColorResolver:null,borderColorResolver:null,onGridKeyDown:null,onRenderFormulaHighlights:null,suppressEditorFocus:!1,__wsFormatFont:__wsFmtFont,bumpDataVersion:function(){__wsHooks.dataVersion+=1},setEvaluator:function(fn){__wsHooks.evaluator=fn},setCellImageRenderer:function(fn){__wsHooks.cellImageRenderer=fn},setFonts:function(list){__wsHooks.fonts=list},setOnFontSelect:function(fn){__wsHooks.onFontSelect=fn},setAutofillHandler:function(fn){__wsHooks.autofillHandler=fn},setOnCornerDoubleClick:function(fn){__wsHooks.onCornerDoubleClick=fn},setCellColorResolver:function(fn){__wsHooks.cellColorResolver=fn},setBorderColorResolver:function(fn){__wsHooks.borderColorResolver=fn},setOnGridKeyDown:function(fn){__wsHooks.onGridKeyDown=fn},setOnRenderFormulaHighlights:function(fn){__wsHooks.onRenderFormulaHighlights=fn},setCanvasTheme:function(p){__wsHooks.canvasTheme=p;if(p){Je.fillStyle=p.headerBg;Ge.fillStyle=p.canvasBg;Ge.strokeStyle=p.gridLine}else{Je.fillStyle="#f4f5f8";Ge.fillStyle="#fff";Ge.strokeStyle="#e6e6e6"}}}):null;`,
        "formulaMap We={}",
      );

      // 1b. Bump dataVersion on DataProxy.changeData, DataProxy.setData, Rows.setCellText; cap History.add
      out = replaceExact(
        out,
        `key:"changeData",value:function(t){this.history.add(this.getData()),t(),this.change(this.getData())}`,
        `key:"changeData",value:function(t){this.history.add(this.getData()),t(),__wsHooks&&(__wsHooks.dataVersion+=1),this.change(this.getData())}`,
        "DataProxy.changeData",
      );
      out = replaceExact(
        out,
        `key:"setData",value:function(t){var e=this;return Object.keys(t).forEach(`,
        `key:"setData",value:function(t){__wsHooks&&(__wsHooks.dataVersion+=1);var e=this;return Object.keys(t).forEach(`,
        "DataProxy.setData",
      );
      out = replaceExact(
        out,
        `key:"setCellText",value:function(t,e,n){var r=this.getCellOrNew(t,e);!1!==r.editable&&(r.text=n)}`,
        `key:"setCellText",value:function(t,e,n){var r=this.getCellOrNew(t,e);!1!==r.editable&&(r.text=n,__wsHooks&&(__wsHooks.dataVersion+=1))}`,
        "Rows.setCellText",
      );
      out = replaceExact(
        out,
        `key:"add",value:function(t){this.undoItems.push(JSON.stringify(t)),this.redoItems=[]}`,
        `key:"add",value:function(t){this.undoItems.push(JSON.stringify(t)),this.undoItems.length>50&&this.undoItems.shift(),this.redoItems=[]}`,
        "History.add cap",
      );

      // 1c. Non-mutating Rows.setData & Cols.setData preserving bounds above max numeric key
      out = replaceExact(
        out,
        `})}},{key:"setData",value:function(t){t.len&&(this.len=t.len,delete t.len),this._=t}},{key:"getData",value:function(){va`,
        `})}},{key:"setData",value:function(t){var _c=Object.assign({},t),_base="number"==typeof _c.len?_c.len:this.len,_max=-1;delete _c.len;var _ks=Object.keys(_c);for(var _i=0;_i<_ks.length;_i+=1){var _n=Number(_ks[_i]);if(_n===(_n|0)&&_n>_max)_max=_n}this.len=Math.max(_base,_max+1),this._=_c}},{key:"getData",value:function(){va`,
        "Rows.setData non-mutating bounds",
      );
      out = replaceExact(
        out,
        `key:"setData",value:function(t){t.len&&(this.len=t.len,delete t.len),this._=t}},{key:"getData",value:function(){var t=th`,
        `key:"setData",value:function(t){var _c=Object.assign({},t),_base="number"==typeof _c.len?_c.len:this.len,_max=-1;delete _c.len;var _ks=Object.keys(_c);for(var _i=0;_i<_ks.length;_i+=1){var _n=Number(_ks[_i]);if(_n===(_n|0)&&_n>_max)_max=_n}this.len=Math.max(_base,_max+1),this._=_c}},{key:"getData",value:function(){var t=th`,
        "Cols.setData non-mutating bounds",
      );

      // 1d. Hook DataProxy.autofill to use custom autofillHandler inside single changeData undo
      out = replaceExact(
        out,
        `key:"autofill",value:function(t,e){var n=this,r=arguments.length>2&&void 0!==arguments[2]?arguments[2]:function(){},i=this.selector.range;return!!st.call(this,i,t,r)&&(this.changeData(function(){ut.call(n,i,t,e,!0)}),!0)}`,
        `key:"autofill",value:function(t,e){var n=this,r=arguments.length>2&&void 0!==arguments[2]?arguments[2]:function(){},i=this.selector.range;return!!st.call(this,i,t,r)&&(this.changeData(function(){if(__wsHooks&&__wsHooks.autofillHandler){__wsHooks.autofillHandler(n,i,t,e,!!__wsHooks.autofillModifier)}else{ut.call(n,i,t,e,!0)}}),!0)}`,
        "DataProxy.autofill hook",
      );

      // 2. Hook Draw.prototype.resize to skip backing-store reallocation when dimensions are unchanged
      out = replaceExact(
        out,
        `key:"resize",value:function(t,e){this.el.style.width="".concat(t,"px"),this.el.style.height="".concat(e,"px"),this.el.width=xe(t),this.el.height=xe(e)}`,
        `key:"resize",value:function(t,e){var _sw="".concat(t,"px"),_sh="".concat(e,"px"),_w=xe(t),_h=xe(e);this.el.style.width!==_sw&&(this.el.style.width=_sw),this.el.style.height!==_sh&&(this.el.style.height=_sh),this.el.width!==_w&&(this.el.width=_w),this.el.height!==_h&&(this.el.height=_h)}`,
        "Draw.resize",
      );

      // 2b. Canvas 2D crispness: Se()=1px, xe()=Math.round, Ge/Draw.border invoke Se(), remove redundant ctx.scale(dpr,dpr)
      out = replaceExact(
        out,
        `function Se(){return Oe()-.5}function xe(t){return parseInt(t*Oe(),10)}`,
        `function Se(){return 1}function xe(t){return Math.round(t*Oe())}`,
        "Se and xe crispness",
      );
      out = replaceExact(
        out,
        `Ge={fillStyle:"#fff",lineWidth:Se,strokeStyle:"#e6e6e6"}`,
        `Ge={fillStyle:"#fff",lineWidth:Se(),strokeStyle:"#e6e6e6"}`,
        "Ge lineWidth",
      );
      out = replaceExact(
        out,
        `key:"border",value:function(t,e){var n=this.ctx;return n.lineWidth=Se,n.strokeStyle=e,`,
        `key:"border",value:function(t,e){var n=this.ctx;return n.lineWidth=Se(),n.strokeStyle=e,`,
        "Draw.border lineWidth",
      );
      out = replaceExact(
        out,
        `this.ctx=e.getContext("2d"),this.resize(n,r),this.ctx.scale(Oe(),Oe())}`,
        `this.ctx=e.getContext("2d"),this.resize(n,r)}`,
        "Draw constructor remove ctx.scale",
      );
      out = replaceExact(
        out,
        `key:"fillRect",value:function(t,e,n,r){return this.ctx.fillRect(xe(t)-.5,xe(e)-.5,xe(n),xe(r)),this}`,
        `key:"fillRect",value:function(t,e,n,r){var _x=xe(t),_y=xe(e);return this.ctx.fillRect(_x,_y,xe(t+n)-_x,xe(e+r)-_y),this}`,
        "Draw.fillRect edge-snap",
      );
      out = replaceExact(
        out,
        `n.rect(Ee(r+1),Ee(i+1),xe(o-2),xe(a-2)),n.clip(),n.fill(),e(),n.restore()`,
        `((t.borderTop||t.borderRight||t.borderBottom||t.borderLeft)?n.rect(xe(r+1),xe(i+1),Math.max(0,xe(r+o-1)-xe(r+1)),Math.max(0,xe(i+a-1)-xe(i+1))):n.rect(xe(r),xe(i),Math.max(0,xe(r+o)-xe(r)-1),Math.max(0,xe(i+a)-xe(i)-1))),n.clip(),n.fill(),e(),n.restore()`,
        "Draw.rect integer-snap",
      );
      out = replaceExact(
        out,
        `key:"dropdown",value:function(t){var e=this.ctx,n=t.x,r=t.y,i=n+t.width-15,o=r+t.height-15;e.save(),e.beginPath(),e.moveTo(xe(i),xe(o)),e.lineTo(xe(i+8),xe(o)),e.lineTo(xe(i+4),xe(o+6)),e.closePath(),e.fillStyle="rgba(0, 0, 0, .45)",e.fill(),e.restore()}`,
        `key:"dropdown",value:function(t){var e=this.ctx,n=t.x,r=t.y,i=n+t.width-15,o=r+t.height-15;e.save(),e.beginPath(),e.moveTo(xe(i),xe(o)),e.lineTo(xe(i+8),xe(o)),e.lineTo(xe(i+4),xe(o+6)),e.closePath(),e.fillStyle=(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.headerText:"rgba(0, 0, 0, .45)"),e.fill(),e.restore()}`,
        "Draw.dropdown theme color",
      );
      // 2c. Draw.text quote/sanitize font name via __wsFmtFont
      out = replaceExact(
        out,
        `t(c.bold?"bold":""," ").concat(xe(c.size),"px ").concat(c.name)`,
        `t(c.bold?"bold":""," ").concat(xe(c.size),"px ").concat(__wsFmtFont(c.name))`,
        "Draw.text quoted font",
      );

      out = replaceExact(
        out,
        `y.forEach(function(t){var e=o.measureText(t).width;n.fillText(t,h,b),u&&_e.call(n,"strike",h,b,a,l,c.size,e),f&&_e.call(n,"underline",h,b,a,l,c.size,e),b+=c.size+2})`,
        `y.forEach(function(t){var e=u||f?o.measureText(t).width:0;n.fillText(t,h,b),u&&_e.call(n,"strike",h,b,a,l,c.size,e),f&&_e.call(n,"underline",h,b,a,l,c.size,e),b+=c.size+2})`,
        "Draw.text conditional measureText",
      );

      // 3. Hook formula evaluation + clipped in-cell image rendering + adaptive WCAG cell/border colors inside renderCell (tn)
      out = replaceExact(
        out,
        `h.bgcolor=f.bgcolor,void 0!==f.border&&(h.setBorders(f.border),t.strokeBorders(h)),t.rect(h,function(){var i="";i=e.settings.evalPaused?s.text||"":ze.render(s.text||"",We,function(t,n){return e.getCellTextOrDefault(n,t)}),f.format&&(i=$e[f.format].render(i));var o=Object.assign({},f.font);o.size=function(t){for(var e=0;e<Pe.length;e+=1){var n=Pe[e];if(n.pt===t)return n.px}return t}(o.size),t.text(i,h,{align:f.align,valign:f.valign,font:o,color:f.color,strike:f.strike,underline:f.underline},f.textwrap),e.validations.getError(n,r)&&t.error(h),u&&t.frozen(h)})`,
        `var __wsTheme=__wsHooks&&__wsHooks.canvasTheme;var __wsRawStyle=void 0!==s.style?e.styles[s.style]:null;var __wsBg=f.bgcolor;var __wsColor=f.color;if(__wsTheme&&__wsHooks&&__wsHooks.cellColorResolver){var __wsResolved=__wsHooks.cellColorResolver(__wsRawStyle&&__wsRawStyle.color,__wsRawStyle&&__wsRawStyle.bgcolor,__wsTheme);__wsBg=__wsResolved.bg;__wsColor=__wsResolved.color}else if(__wsTheme&&__wsTheme.mode==="dark"){if(typeof __wsBg==="string"){var __wsBgL=__wsBg.toLowerCase();if(__wsBgL==="#ffffff"||__wsBgL==="#fff"){__wsBg=__wsTheme.defaultCellBg}}if(typeof __wsColor==="string"){var __wsColL=__wsColor.toLowerCase();if(__wsColL==="#0a0a0a"||__wsColL==="#000000"||__wsColL==="#000"){__wsColor=__wsTheme.defaultCellText}}}h.bgcolor=__wsBg;if(void 0!==f.border){if(__wsTheme&&__wsHooks&&__wsHooks.borderColorResolver){var __wsB={};Object.keys(f.border).forEach(function(_bk){var _spec=f.border[_bk];if(Array.isArray(_spec)){__wsB[_bk]=[_spec[0],__wsHooks.borderColorResolver(_spec[1],__wsBg,__wsTheme)]}});h.setBorders(__wsB)}else{h.setBorders(f.border)}t.strokeBorders(h)}t.rect(h,function(){var __wsDrawnImg=!1;if(s.image&&__wsHooks&&__wsHooks.cellImageRenderer){__wsHooks.cellImageRenderer(t.ctx,h,s,e,c,r);__wsDrawnImg=!0}var __wsRaw=s.text||"";var i="";i=e.settings.evalPaused?__wsRaw:(__wsRaw&&(61===__wsRaw.charCodeAt(0)||"="===__wsRaw.trimStart()[0])?(__wsHooks&&__wsHooks.evaluator?__wsHooks.evaluator(__wsRaw,e,c,r):ze.render(__wsRaw,We,function(t,n){return e.getCellTextOrDefault(n,t)})):__wsRaw),f.format&&(i=$e[f.format].render(i));var o=Object.assign({},f.font);o.size=__wsToPx(o.size),(__wsDrawnImg&&!i)||t.text(i,h,{align:f.align,valign:f.valign,font:o,color:__wsColor,strike:f.strike,underline:f.underline},f.textwrap),e.validations.getError(n,r)&&t.error(h),u&&t.frozen(h)})`,
        "renderCell tn",
      );

      // 4. Hook header selection tint (nn)
      out = replaceExact(
        out,
        `i.attr({fillStyle:"rgba(75, 137, 255, 0.08)"}).fillRect(t,e,n,r)`,
        `i.attr({fillStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.selectionHeaderTint:"rgba(75, 137, 255, 0.08)")}).fillRect(t,e,n,r)`,
        "header selection tint nn",
      );

      // 5. Hook header font, text/border colors & hidden row/col indicators (rn)
      out = replaceExact(
        out,
        `font:"500 ".concat(xe(12),"px Source Sans Pro"),fillStyle:"#585757",lineWidth:Se(),strokeStyle:"#e6e6e6"`,
        `font:"500 ".concat(xe(12),"px Geist, -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif"),fillStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.headerText:"#585757"),lineWidth:Se(),strokeStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.gridLine:"#e6e6e6")`,
        "header text/grid rn",
      );
      out = replaceExact(
        out,
        `c.rows.isHide(t-1)&&(l.save(),l.attr({strokeStyle:"#c6c6c6"}),l.line([5,i+5],[n-5,i+5]),l.restore())`,
        `c.rows.isHide(t-1)&&(l.save(),l.attr({strokeStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.hiddenIndicator:"#c6c6c6")}),l.line([5,i+5],[n-5,i+5]),l.restore())`,
        "hidden row indicator rn",
      );
      out = replaceExact(
        out,
        `c.cols.isHide(t-1)&&(l.save(),l.attr({strokeStyle:"#c6c6c6"}),l.line([i+5,5],[i+5,r-5]),l.restore())`,
        `c.cols.isHide(t-1)&&(l.save(),l.attr({strokeStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.hiddenIndicator:"#c6c6c6")}),l.line([i+5,5],[i+5,r-5]),l.restore())`,
        "hidden col indicator rn",
      );

      // 6. Table.render frame-scoped prefix-sum & style caches + themed corner box, formula highlights & freeze lines
      out = replaceExact(
        out,
        `key:"render",value:function(){var t=this.data,e=t.rows,n=t.cols.indexWidth,r=e.height;this.draw.resize(t.viewWidth(),t.viewHeight()),this.clear();var i=t.viewRange(),o=t.freezeTotalWidth(),a=t.freezeTotalHeight(),l=t.scroll,c=l.x,s=l.y;on.call(this,i,n,r,o,a),en.call(this,i,n,r,-c,-s),rn.call(this,"all",i,n,r,o,a),function(t,e){var n=this.draw;n.save(),n.attr({fillStyle:"#f4f5f8"}).fillRect(0,0,t,e),n.restore()}.call(this,n,r);var u=Xe(t.freeze,2),f=u[0],h=u[1];if(f>0||h>0){if(f>0){var p=i.clone();p.sri=0,p.eri=f-1,p.h=a,on.call(this,p,n,r,o,0),en.call(this,p,n,r,-c,0),rn.call(this,"top",p,n,r,o,0)}if(h>0){var d=i.clone();d.sci=0,d.eci=h-1,d.w=o,on.call(this,d,n,r,0,a),rn.call(this,"left",d,n,r,0,a),en.call(this,d,n,r,0,-s)}var y=t.freezeViewRange();on.call(this,y,n,r,0,0),rn.call(this,"all",y,n,r,0,0),en.call(this,y,n,r,0,0),function(t,e,n,r){var i=this.draw,o=this.data,a=o.viewWidth()-t,l=o.viewHeight()-e;i.save().translate(t,e).attr({strokeStyle:"rgba(75, 137, 255, .6)"}),i.line([0,r],[a,r]),i.line([n,0],[n,l]),i.restore()}.call(this,n,r,o,a)}}`,
        `key:"render",value:function(){var t=this.data,e=t.rows,n=t.cols.indexWidth,r=e.height;this.draw.resize(t.viewWidth(),t.viewHeight()),this.clear();var i=t.viewRange(),o=t.freezeTotalWidth(),a=t.freezeTotalHeight(),l=t.scroll,c=l.x,s=l.y,u=Xe(t.freeze,2),f=u[0],h=u[1];var __wsMaxR=Math.max(i.eri,f)+1,__wsMaxC=Math.max(i.eci,h)+1,__wsRT=new Float64Array(__wsMaxR+1),__wsCL=new Float64Array(__wsMaxC+1),__wsSumY=0,__wsSumX=0;for(var __wr=0;__wr<__wsMaxR;__wr+=1){__wsRT[__wr]=__wsSumY;__wsSumY+=e.getHeight(__wr)}__wsRT[__wsMaxR]=__wsSumY;for(var __wc=0;__wc<__wsMaxC;__wc+=1){__wsCL[__wc]=__wsSumX;__wsSumX+=t.cols.getWidth(__wc)}__wsCL[__wsMaxC]=__wsSumX;t.__wsRowTop=__wsRT;t.__wsColLeft=__wsCL;t.__wsStyleCache={};t.__wsDefStyle=t.defaultStyle();try{on.call(this,i,n,r,o,a),en.call(this,i,n,r,-c,-s),rn.call(this,"all",i,n,r,o,a),function(t,e){var n=this.draw;n.save(),n.attr({fillStyle:(__wsHooks&&__wsHooks.canvasTheme?__wsHooks.canvasTheme.headerBg:"#f4f5f8")}).fillRect(0,0,t,e),n.restore()}.call(this,n,r);if(f>0||h>0){if(f>0){var p=i.clone();p.sri=0,p.eri=f-1,p.h=a,on.call(this,p,n,r,o,0),en.call(this,p,n,r,-c,0),rn.call(this,"top",p,n,r,o,0)}if(h>0){var d=i.clone();d.sci=0,d.eci=h-1,d.w=o,on.call(this,d,n,r,0,a),rn.call(this,"left",d,n,r,0,a),en.call(this,d,n,r,0,-s)}var y=t.freezeViewRange();on.call(this,y,n,r,0,0),rn.call(this,"all",y,n,r,0,0),en.call(this,y,n,r,0,0);__wsHooks&&__wsHooks.onRenderFormulaHighlights&&__wsHooks.onRenderFormulaHighlights(this.draw,t,i,n,r,o,a,c,s,f,h);(function(t,e,n,r){var i=this.draw,o=this.data,a=o.viewWidth()-t,l=o.viewHeight()-e;i.save().translate(t,e).attr({strokeStyle:(__wsHooks&&__wsHooks.canvasTheme&&__wsHooks.canvasTheme.mode==="dark"?"rgba(96, 165, 250, 0.55)":"rgba(0, 110, 232, 0.5)")}),i.line([0,r],[a,r]),i.line([n,0],[n,l]),i.restore()}).call(this,n,r,o,a)}else{__wsHooks&&__wsHooks.onRenderFormulaHighlights&&__wsHooks.onRenderFormulaHighlights(this.draw,t,i,n,r,o,a,c,s,f,h)}}finally{t.__wsRowTop=null;t.__wsColLeft=null;t.__wsStyleCache=null;t.__wsDefStyle=null}}`,
        "Table.render frame cache & theme",
      );

      // 6b. DataProxy.cellRect & DataProxy.getCellStyleOrDefault fast paths
      out = replaceExact(
        out,
        `key:"cellRect",value:function(t,e){var n=this.rows,r=this.cols,i=r.sumWidth(0,e),o=n.sumHeight(0,t),`,
        `key:"cellRect",value:function(t,e){var n=this.rows,r=this.cols,i=this.__wsColLeft&&e>=0&&e<this.__wsColLeft.length?this.__wsColLeft[e]:r.sumWidth(0,e),o=this.__wsRowTop&&t>=0&&t<this.__wsRowTop.length?this.__wsRowTop[t]:n.sumHeight(0,t),`,
        "DataProxy.cellRect prefix sums",
      );
      out = replaceExact(
        out,
        `key:"getCellStyleOrDefault",value:function(t,e){var n=this.styles,r=this.rows.getCell(t,e),i=r&&void 0!==r.style?n[r.style]:{};return z.merge(this.defaultStyle(),i)}`,
        `key:"getCellStyleOrDefault",value:function(t,e){var n=this.styles,r=this.rows.getCell(t,e);if(this.__wsStyleCache){if(!r||void 0===r.style)return this.__wsDefStyle;var _k=r.style,_c=this.__wsStyleCache[_k];if(_c)return _c;var _m=z.merge(this.__wsDefStyle,n[_k]||{});return this.__wsStyleCache[_k]=_m,_m}var i=r&&void 0!==r.style?n[r.style]:{};return z.merge(this.defaultStyle(),i)}`,
        "DataProxy.getCellStyleOrDefault cache",
      );

      // 6c. Omit redundant t.attr(c) in Sheet.reload (al) to eliminate double GPU backing-store reallocation
      out = replaceExact(
        out,
        `l=this.getTableOffset(),c=this.getRect();t.attr(c),e.offset(c),n.offset(l),`,
        `l=this.getTableOffset(),c=this.getRect();e.offset(c),n.offset(l),`,
        "Sheet.reload omit t.attr(c)",
      );

      // 7. Delete cell.image and cell.formula alongside text/value on Delete/Backspace/context menu
      out = replaceExact(
        out,
        `"text"===n?(i.text&&delete i.text,i.value&&delete i.value)`,
        `"text"===n?(void 0!==i.text&&delete i.text,void 0!==i.value&&delete i.value,void 0!==i.image&&delete i.image,void 0!==i.formula&&delete i.formula)`,
        "Rows.deleteCell text",
      );

      // 7b. Overlay event & focus isolation (never stopPropagation — preserve React #root delegation)
      out = replaceExact(
        out,
        `c.on("mousemove",function(t){(function(t){if(0===t.buttons&&t.target.className!=="".concat(kt,"-resizer-hover")){`,
        `c.on("mousemove",function(t){if(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport"))return;(function(t){if(0===t.buttons&&t.target.className!=="".concat(kt,"-resizer-hover")){`,
        "overlayerEl mousemove overlay guard",
      );
      out = replaceExact(
        out,
        `.on("mousedown",function(t){p.clear(),d.hide(),2===t.buttons?(a.data.xyInSelectedRect(t.offsetX,t.offsetY)?d.setPosition(t.offsetX,t.offsetY):(hl.call(a,t),d.setPosition(t.offsetX,t.offsetY)),t.stopPropagation()):2===t.detail?dl.call(a):hl.call(a,t)})`,
        `.on("mousedown",function(t){if(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport")){a.focusing=!1;return}if(t.target&&t.target.closest&&t.target.closest(".x-spreadsheet-dropdown-font"))return;p.clear(),d.hide(),2===t.buttons?(a.data.xyInSelectedRect(t.offsetX,t.offsetY)?d.setPosition(t.offsetX,t.offsetY):(hl.call(a,t),d.setPosition(t.offsetX,t.offsetY)),t.stopPropagation()):2===t.detail&&!t.shiftKey?(t.target&&t.target.className==="".concat(kt,"-selector-corner")&&__wsHooks&&__wsHooks.onCornerDoubleClick?__wsHooks.onCornerDoubleClick(a):dl.call(a)):hl.call(a,t)})`,
        "overlayerEl mousedown overlay guard",
      );
      out = replaceExact(
        out,
        `yt(t,"touchstart",function(t){var e=t.touches[0],n=e.pageX,r=e.pageY;i=n,o=r}),yt(t,"touchmove",function(t){if(n){var e=t.changedTouches[0],r=e.pageX,a=e.pageY,l=r-i,c=a-o;(Math.abs(l)>10||Math.abs(c)>10)&&(wt(l,c,t,n),i=r,o=a),t.preventDefault()}}),yt(t,"touchend",function(t){if(r){var e=t.changedTouches[0],n=e.pageX,a=e.pageY;wt(n-i,a-o,t,r)}})`,
        `yt(t,"touchstart",function(t){if(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport"))return;var e=t.touches[0],n=e.pageX,r=e.pageY;i=n,o=r}),yt(t,"touchmove",function(t){if(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport"))return;if(n){var e=t.changedTouches[0],r=e.pageX,a=e.pageY,l=r-i,c=a-o;(Math.abs(l)>10||Math.abs(c)>10)&&(wt(l,c,t,n),i=r,o=a),t.preventDefault()}}),yt(t,"touchend",function(t){if(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport"))return;if(r){var e=t.changedTouches[0],n=e.pageX,a=e.pageY;wt(n-i,a-o,t,r)}})`,
        "overlayerEl touch overlay guard",
      );
      out = replaceExact(
        out,
        `,yt(window,"click",function(t){a.focusing=c.contains(t.target)})`,
        `,yt(window,"click",function(t){a.focusing=c.contains(t.target)&&!(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport"))&&!(t.target&&t.target.closest&&t.target.closest(".x-spreadsheet-dropdown-font"))})`,
        "window click overlay guard",
      );
      out = replaceExact(
        out,
        `yt(window,"keydown",function(t){if(a.focusing){var e=t.keyCode||t.which,`,
        `yt(window,"keydown",function(t){if(t.target&&t.target.closest&&t.target.closest(".x-spreadsheet-dropdown-font"))return;if(a.focusing){if(__wsHooks&&__wsHooks.onGridKeyDown&&__wsHooks.onGridKeyDown(a,t))return;var e=t.keyCode||t.which,`,
        "window keydown dropdown-font guard",
      );
      out = replaceExact(
        out,
        `var o=a("div","".concat(kt)).on("contextmenu",function(t){return t.preventDefault()});`,
        `var o=a("div","".concat(kt)).on("contextmenu",function(t){if(!(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport textarea")))return t.preventDefault()});`,
        "x-spreadsheet contextmenu textarea guard",
      );

      // 7c. rAF-coalesced mousewheel scrolling (synchronous preventDefault, deltaMode scaling, textarea bypass)
      out = replaceExact(
        out,
        `.on("mousewheel.stop",function(t){(function(t){var e=this.verticalScrollbar,n=this.horizontalScrollbar,r=this.data,i=e.scroll().top,o=n.scroll().left,a=r.rows,l=r.cols,c=t.deltaY,s=t.deltaX,u=function(t,e){var n=t,r=0;do{r=e(n),n+=1}while(r<=0);return r},f=function(t){if(t>0){var n=r.scroll.ri+1;if(n<a.len){var o=u(n,function(t){return a.getHeight(t)});e.move({top:i+o-1})}}else{var l=r.scroll.ri-1;if(l>=0){var c=u(l,function(t){return a.getHeight(t)});e.move({top:0===l?0:i-c})}}},h=Math.abs(c),p=Math.abs(s),d=Math.max(h,p);/Firefox/i.test(window.navigator.userAgent)&&el(f(t.detail),50),d===p&&el(function(t){if(t>0){var e=r.scroll.ci+1;if(e<l.len){var i=u(e,function(t){return l.getWidth(t)});n.move({left:o+i-1})}}else{var a=r.scroll.ci-1;if(a>=0){var c=u(a,function(t){return l.getWidth(t)});n.move({left:0===a?0:o-c})}}}(s),50),d===h&&el(f(c),50)}).call(a,t)})`,
        `.on("mousewheel.stop",function(t){(function(t){if(t.target&&t.target.closest&&t.target.closest(".ws-overlay-viewport textarea"))return;var e=this.verticalScrollbar,n=this.horizontalScrollbar,r=this.data,_dm=t.deltaMode,_sx=t.deltaX||0,_sy=t.deltaY||0;if(1===_dm){_sx*=26;_sy*=26}else if(2===_dm){_sx*=r.viewWidth();_sy*=r.viewHeight()}if(!_sx&&!_sy)return;t.preventDefault();this.__wsWheelX=(this.__wsWheelX||0)+_sx;this.__wsWheelY=(this.__wsWheelY||0)+_sy;if(this.__wsWheelRaf)return;var _self=this;this.__wsWheelRaf=requestAnimationFrame(function(){_self.__wsWheelRaf=0;var _dx=_self.__wsWheelX||0,_dy=_self.__wsWheelY||0;_self.__wsWheelX=0;_self.__wsWheelY=0;if(_dy){e.move({top:Math.max(0,e.scroll().top+_dy)})}if(_dx){n.move({left:Math.max(0,n.scroll().left+_dx)})}})}).call(a,t)})`,
        "overlayerEl mousewheel rAF",
      );

      // 8. Clamp negative header drags in Selector.showAutofill, dominant-axis snap, and hide preview inside selection
      out = replaceExact(
        out,
        `key:"showAutofill",value:function(t,e){if(-1!==t||-1!==e){var n=this.range,r=n.sri,i=n.sci,o=n.eri,a=n.eci,l=t,c=e,s=r-t,u=o-t,f=a-e;if(i-e>0)this.arange=new v(r,c,o,i-1);else if(s>0)this.arange=new v(l,i,r-1,a);else if(f<0)this.arange=new v(r,a+1,o,c);else{if(!(u<0))return void(this.arange=null);this.arange=new v(o+1,i,l,a)}`,
        `key:"showAutofill",value:function(t,e){if(!0){t<0&&(t=0),e<0&&(e=0);var n=this.range,r=n.sri,i=n.sci,o=n.eri,a=n.eci,l=t,c=e,__dr=t<r?r-t:t>o?t-o:0,__dc=e<i?i-e:e>a?e-a:0;if(0===__dr&&0===__dc)return void(this.arange=null,this.hideAutofill());if(__dr>=__dc){if(t<r)this.arange=new v(l,i,r-1,a);else this.arange=new v(o+1,i,l,a)}else{if(e<i)this.arange=new v(r,c,o,i-1);else this.arange=new v(r,a+1,o,c)}`,
        "Selector.showAutofill",
      );

      // 8b. Capture Ctrl/Alt modifier on autofill mouseup
      out = replaceExact(
        out,
        `function(){c&&n.arange&&"read"!==r.settings.mode&&r.autofill(n.arange,"all",function(t){return Ga("Tip",t)})&&i.render(),n.hideAutofill()`,
        `function(ev){if(c&&n.arange&&"read"!==r.settings.mode){__wsHooks&&(__wsHooks.autofillModifier=!!(ev&&(ev.ctrlKey||ev.altKey)));var __wsAr=n.arange;r.autofill(__wsAr,"all",function(t){return Ga("Tip",t)})&&i.render();__wsHooks&&(__wsHooks.autofillModifier=!1)}n.hideAutofill()`,
        "hl mouseup autofill modifier",
      );

      // 9. Cache overlayer bounding rect, guard AutoFilter on corner click, dedupe unchanged drag (d,y), and avoid premature autofill on mousedown
      out = replaceExact(
        out,
        `function hl(t){var e=this,n=this.selector,r=this.data,i=this.table,o=this.sortFilter,a=t.offsetX,l=t.offsetY,c=t.target.className==="".concat(kt,"-selector-corner"),s=r.getCellRectByXY(a,l),u=s.left,f=s.top,h=s.width,p=s.height,d=s.ri,y=s.ci,v=r.autoFilter;if(v.includes(d,y)&&u+h-20<a&&f+p-20<l){var b=v.items(y,function(t,e){return r.rows.getCell(t,e)});return o.hide(),o.set(y,b,v.getFilter(y),v.getSort(y)),void o.setOffset({left:u,top:f+p+2})}t.shiftKey||(c?n.showAutofill(d,y):nl.call(this,!1,d,y),mt(window,function(t){var i=r.getCellRectByXY(t.offsetX,t.offsetY);d=i.ri,y=i.ci,c?n.showAutofill(d,y):1!==t.buttons||t.shiftKey||nl.call(e,!0,d,y,!0,!0)}`,
        `function hl(t){var e=this,n=this.selector,r=this.data,i=this.table,o=this.sortFilter,__wsOv=this.overlayerEl&&this.overlayerEl.el,__wsRect=__wsOv?__wsOv.getBoundingClientRect():null,a=__wsRect&&__wsRect.width>0&&"number"==typeof t.clientX?t.clientX-__wsRect.left:t.offsetX,l=__wsRect&&__wsRect.width>0&&"number"==typeof t.clientY?t.clientY-__wsRect.top:t.offsetY,c=t.target.className==="".concat(kt,"-selector-corner"),s=r.getCellRectByXY(a,l),u=s.left,f=s.top,h=s.width,p=s.height,d=s.ri,y=s.ci,__wsLastR=d,__wsLastC=y,v=r.autoFilter;if(!c&&v.includes(d,y)&&u+h-20<a&&f+p-20<l){var b=v.items(y,function(t,e){return r.rows.getCell(t,e)});return o.hide(),o.set(y,b,v.getFilter(y),v.getSort(y)),void o.setOffset({left:u,top:f+p+2})}t.shiftKey||(c?(n.arange=null,n.hideAutofill()):nl.call(this,!1,d,y),mt(window,function(t){var __wsMx=__wsRect&&__wsRect.width>0&&"number"==typeof t.clientX?t.clientX-__wsRect.left:t.offsetX,__wsMy=__wsRect&&__wsRect.width>0&&"number"==typeof t.clientY?t.clientY-__wsRect.top:t.offsetY,i=r.getCellRectByXY(__wsMx,__wsMy);d=i.ri,y=i.ci;if(d===__wsLastR&&y===__wsLastC)return;__wsLastR=d,__wsLastC=y,c?n.showAutofill(d,y):1!==t.buttons||t.shiftKey||nl.call(e,!0,d,y,!0,!0)}`,
        "overlayerMousedown hl",
      );

      // 10. Apply cell font in Editor.setCell (non-formula cells)
      out = replaceExact(
        out,
        `function dl(){var t=this.editor,e=this.data;"read"!==e.settings.mode&&(pl.call(this),t.setCell(e.getSelectedCell(),e.getSelectedValidator()),ll.call(this))}`,
        `function dl(){var t=this.editor,e=this.data;if("read"!==e.settings.mode){pl.call(this);var _sc=e.getSelectedCell(),_st=e.getCellStyleOrDefault?e.getCellStyleOrDefault(e.selector.ri,e.selector.ci):null,_fn=_st&&_st.font&&_st.font.name,_isFormula=_sc&&"string"==typeof _sc.text&&_sc.text.trimStart().startsWith("=");t.textEl&&t.textEl.css("font-family",!_isFormula&&_fn?__wsFmtFont(_fn):"");t.setCell(_sc,e.getSelectedValidator()),ll.call(this)}}`,
        "dl editor cell font",
      );

      // 11. Grouped, searchable, event-isolated DropdownFont
      out = replaceExact(
        out,
        `var r=Te.map(function(t){return a("div","".concat(kt,"-item")).on("click",function(){n.setTitle(t.title),n.change(t)}).child(t.title)});return n=ro(this,(t=io(e)).call.apply(t,[this,Te[0].title,"160px",!0,"bottom-left"].concat(no(r))))`,
        `var __wsList=(__wsHooks&&__wsHooks.fonts)||Te,__wsWrap=a("div","".concat(kt,"-dropdown-font")),__wsSearchWrap=a("div","ws-font-search-wrap"),__wsSearch=a("input","ws-font-search");__wsSearch.attr("type","search"),__wsSearch.attr("placeholder","Search fonts..."),__wsSearch.attr("aria-label","Search fonts"),__wsSearch.on("mousedown",function(ev){ev.stopPropagation()}).on("click",function(ev){ev.stopPropagation()}).on("keydown",function(ev){ev.stopPropagation(),"Escape"===ev.key&&n.hide()});__wsSearchWrap.child(__wsSearch);var __wsItemsBox=a("div","ws-font-items");__wsItemsBox.attr("tabindex","0"),__wsItemsBox.attr("aria-label","Available fonts");var __wsGroupTitles={khmer:"Khmer Fonts",english:"English Fonts",system:"System Fonts"};var __wsRenderList=function(q){var _q=(q||"").trim().toLowerCase(),_src=(__wsHooks&&__wsHooks.fonts)||Te;_src=_src.filter(function(it){return!_q||(it.title||it.key||"").toLowerCase().indexOf(_q)!==-1});__wsItemsBox.html("");var _lastG=null;_src.forEach(function(it){if(it.group&&it.group!==_lastG){_lastG=it.group;__wsItemsBox.child(a("div","ws-font-group-label").child(__wsGroupTitles[it.group]||it.group))}var _el=a("div","".concat(kt,"-item")).on("mousedown",function(ev){ev.stopPropagation()}).on("click",function(ev){ev.stopPropagation(),n.setTitle(it.title),__wsHooks&&__wsHooks.onFontSelect&&__wsHooks.onFontSelect(it.key),n.change(it)}).child(it.title);_el.css("font-family",__wsFmtFont(it.key)),__wsItemsBox.child(_el)});if(0===_src.length){__wsItemsBox.child(a("div","ws-font-empty").child("No matching fonts"))}};__wsSearch.on("input",function(ev){__wsRenderList(ev.target.value)});__wsRenderList("");__wsWrap.children(__wsSearchWrap,__wsItemsBox);n=ro(this,(t=io(e)).call.apply(t,[this,__wsList[0]?__wsList[0].title:Te[0].title,"220px",!0,"bottom-left",__wsWrap]));var __wsOrigShow=n.show.bind(n);n.show=function(){__wsSearch.el.value="",__wsRenderList(""),__wsOrigShow(),setTimeout(function(){try{__wsSearch.el.focus()}catch(_e){}},0)};return n`,
        "DropdownFont grouped searchable",
      );

      // 12. Patch C: setSelectedCellAttr color reset
      out = replaceExact(
        out,
        `"strike"===t||"textwrap"===t||"underline"===t||"align"===t||"valign"===t||"color"===t||"bgcolor"===t?(c[t]=e,l.style=n.addStyle(c)):l[t]=e`,
        `"strike"===t||"textwrap"===t||"underline"===t||"align"===t||"valign"===t||"color"===t||"bgcolor"===t?(("color"===t||"bgcolor"===t)&&(""===e||null==e)?(delete c[t],0===Object.keys(c).length?delete l.style:l.style=n.addStyle(c)):(c[t]=e,l.style=n.addStyle(c))):l[t]=e`,
        "setSelectedCellAttr color reset",
      );

      // 13. Patch D: Palette Mr automatic reset button
      out = replaceExact(
        out,
        `this.el=a("div","".concat(kt,"-color-palette")),this.change=function(){};`,
        `this.el=a("div","".concat(kt,"-color-palette")),this.change=function(){};var __wsResetBtn=a("button","ws-palette-reset").attr("type","button").child("Automatic (Default)").on("click",function(){i.change("")});this.el.child(__wsResetBtn);`,
        "Palette Mr automatic reset",
      );

      // 14. Patch E: DropdownColor Br automatic title
      out = replaceExact(
        out,
        `var i=new Gt(t).css("height","16px").css("border-bottom","3px solid ".concat(n)),o=new Mr;return o.change=function(t){r.setTitle(t),r.change(t)},r=Wr(this,Vr(e).call(this,i,"auto",!1,"bottom-left",o.el))`,
        `var __wsTag=t,i=new Gt(t).css("height","16px").css("border-bottom","3px solid ".concat(n)),o=new Mr;return o.change=function(t){r.setTitle(t),r.change(t)},r=Wr(this,Vr(e).call(this,i,"auto",!1,"bottom-left",o.el)),r.__wsTag=__wsTag,r`,
        "DropdownColor Br __wsTag",
      );
      out = replaceExact(
        out,
        `{key:"setTitle",value:function(t){this.title.css("border-color",t),this.hide()}}`,
        `{key:"setTitle",value:function(t){this.title.css("border-color",t||("bgcolor"===this.__wsTag?"transparent":"var(--ink)")),this.hide()}}`,
        "DropdownColor Br setTitle automatic",
      );

      // 15. Patch F: qt.setEnd sync moveIndexes
      out = replaceExact(
        out,
        `key:"setEnd",value:function(t,e){var n=!(arguments.length>2&&void 0!==arguments[2])||arguments[2],r=this.data,i=this.lastri,o=this.lastci;if(n){if(t===i&&e===o)return;this.lastri=t,this.lastci=e}this.range=r.calSelectedRangeByEnd(t,e),Wt.call(this,this.data.getSelectedRect())}`,
        `key:"setEnd",value:function(t,e){var n=!(arguments.length>2&&void 0!==arguments[2])||arguments[2],r=this.data,i=this.lastri,o=this.lastci;if(n){if(t===i&&e===o)return;this.lastri=t,this.lastci=e}this.moveIndexes=[t<0?r.rows.len-1:t,e<0?r.cols.len-1:e],this.range=r.calSelectedRangeByEnd(t,e),Wt.call(this,this.data.getSelectedRect())}`,
        "qt.setEnd sync moveIndexes",
      );

      // 16. Patch G: DataProxy headerMode selection
      out = replaceExact(
        out,
        `key:"calSelectedRangeByEnd",value:function(t,e){var n=this.selector,r=this.rows,i=this.cols,o=this.merges,a=n.range,l=a.sri,c=a.sci,s=a.eri,u=a.eci,f=n.ri,h=n.ci,p=t,d=e;return t<0&&(p=r.len-1),e<0&&(d=i.len-1),p>f?(l=f,s=p):(l=p,s=f),d>h?(c=h,u=d):(c=d,u=h),n.range=o.union(new v(l,c,s,u)),n.range=o.union(n.range),n.range}},{key:"calSelectedRangeByStart",value:function(t,e){var n=this.selector,r=this.rows,i=this.cols,o=this.merges.getFirstIncludes(t,e);return null===o&&(o=new v(t,e,t,e),-1===t&&(o.sri=0,o.eri=r.len-1),-1===e&&(o.sci=0,o.eci=i.len-1)),n.range=o,o}}`,
        `key:"calSelectedRangeByEnd",value:function(t,e){var n=this.selector,r=this.rows,i=this.cols,o=this.merges,a=n.range,l=a.sri,c=a.sci,s=a.eri,u=a.eci,f=n.ri,h=n.ci,p=t,d=e;return t<0&&(p=r.len-1),e<0&&(d=i.len-1),p>f?(l=f,s=p):(l=p,s=f),d>h?(c=h,u=d):(c=d,u=h),(e<0||"row"===n.headerMode)&&t>=0?(c=0,u=i.len-1,n.headerMode="row"):(t<0||"col"===n.headerMode)&&e>=0&&(l=0,s=r.len-1,n.headerMode="col"),n.range=o.union(new v(l,c,s,u)),n.range=o.union(n.range),n.range}},{key:"calSelectedRangeByStart",value:function(t,e){var n=this.selector,r=this.rows,i=this.cols,o=this.merges.getFirstIncludes(t,e);return n.headerMode=-1===e&&-1!==t?"row":-1===t&&-1!==e?"col":null,null===o&&(o=new v(t,e,t,e),-1===t&&(o.sri=0,o.eri=r.len-1),-1===e&&(o.sci=0,o.eci=i.len-1)),n.range=o,o}}`,
        "DataProxy headerMode selection",
      );

      // 17. Patch H tail: hl Shift+Click + Shift+Click+Drag
      out = replaceExact(
        out,
        `,c||1!==t.buttons||t.shiftKey&&nl.call(this,!0,d,y)}`,
        `,!c&&t.shiftKey&&(nl.call(this,!0,d,y),mt(window,function(ev){var __wsMx=__wsRect&&__wsRect.width>0&&"number"==typeof ev.clientX?ev.clientX-__wsRect.left:ev.offsetX,__wsMy=__wsRect&&__wsRect.width>0&&"number"==typeof ev.clientY?ev.clientY-__wsRect.top:ev.offsetY,ii=r.getCellRectByXY(__wsMx,__wsMy);if(ii.ri===__wsLastR&&ii.ci===__wsLastC)return;__wsLastR=ii.ri,__wsLastC=ii.ci,1===ev.buttons&&nl.call(e,!0,ii.ri,ii.ci,!0,!0)},function(){}))}`,
        "hl Shift+Click+Drag",
      );

      // 18. Patch K: Editor suggest suppression, hidden-Suggest guard & silent ue
      out = replaceExact(
        out,
        `if(null!==o)if("editable"in o&&!0===o.editable||void 0===o.editable){if(this.inputText=e,i)"list"===i.type?n.search(e):n.hide();else{var a=e.lastIndexOf("=");-1!==a?n.search(e.substring(a+1)):n.hide()}r.html(e),ce.call(this),this.change("input",e)}else t.target.value=o.text;else{if(this.inputText=e,i)"list"===i.type?n.search(e):n.hide();else{var l=e.lastIndexOf("=");-1!==l?n.search(e.substring(l+1)):n.hide()}r.html(e),ce.call(this),this.change("input",e)}`,
        `if(null!==o)if("editable"in o&&!0===o.editable||void 0===o.editable){if(this.inputText=e,i)"list"===i.type?n.search(e):n.hide();else n.hide();r.html(e),ce.call(this),this.change("input",e)}else t.target.value=o.text;else{if(this.inputText=e,i)"list"===i.type?n.search(e):n.hide();else n.hide();r.html(e),ce.call(this),this.change("input",e)}`,
        "Editor.input suppress legacy formula suggest",
      );
      out = replaceExact(
        out,
        `function Ut(t){t.preventDefault();var e=this.filterItems;e.length<=0||(t.stopPropagation(),this.itemIndex<0&&(this.itemIndex=0),e[this.itemIndex].el.click(),this.hide())}`,
        `function Ut(t){var e=this.filterItems;if(e.length<=0)return;t.preventDefault(),t.stopPropagation(),this.itemIndex<0&&(this.itemIndex=0),e[this.itemIndex].el.click(),this.hide()}`,
        "Suggest Ut hidden guard",
      );
      out = replaceExact(
        out,
        `case 38:(function(t){t.preventDefault(),t.stopPropagation();var e=this.filterItems;e.length<=0||(this.itemIndex>=0&&e[this.itemIndex].toggle(),this.itemIndex-=1,this.itemIndex<0&&(this.itemIndex=e.length-1),e[this.itemIndex].toggle())}).call(this,t);break;case 39:t.stopPropagation();break;case 40:(function(t){t.stopPropagation();var e=this.filterItems;e.length<=0||(this.itemIndex>=0&&e[this.itemIndex].toggle(),this.itemIndex+=1,this.itemIndex>e.length-1&&(this.itemIndex=0),e[this.itemIndex].toggle())}).call(this`,
        `case 38:(function(t){var e=this.filterItems;if(e.length<=0)return;t.preventDefault(),t.stopPropagation(),this.itemIndex>=0&&e[this.itemIndex].toggle(),this.itemIndex-=1,this.itemIndex<0&&(this.itemIndex=e.length-1),e[this.itemIndex].toggle()}).call(this,t);break;case 39:t.stopPropagation();break;case 40:(function(t){var e=this.filterItems;if(e.length<=0)return;t.preventDefault(),t.stopPropagation(),this.itemIndex>=0&&e[this.itemIndex].toggle(),this.itemIndex+=1,this.itemIndex>e.length-1&&(this.itemIndex=0),e[this.itemIndex].toggle()}).call(this`,
        "Suggest bindInputEvents hidden guard",
      );
      out = replaceExact(
        out,
        `function ue(t,e){var n=this.textEl,r=this.textlineEl;n.el.blur(),n.val(t),r.html(t),function(t){var e=this.textEl.el;setTimeout(function(){e.focus(),e.setSelectionRange(t,t)},0)}.call(this,e)}`,
        `function ue(t,e){var n=this.textEl,r=this.textlineEl;if(__wsHooks&&__wsHooks.suppressEditorFocus){n.val(t),r.html(t);return}n.el.blur(),n.val(t),r.html(t),function(t){var e=this.textEl.el;setTimeout(function(){e.focus(),e.setSelectionRange(t,t)},0)}.call(this,e)}`,
        "Editor ue silent focus guard",
      );

      // 19. Patch L: pl() active-cell editor positioning
      out = replaceExact(
        out,
        `function pl(){var t=this.editor,e=this.data.getSelectedRect(),n=this.getTableOffset(),r="top";e.top>n.height/2&&(r="bottom"),t.setOffset(e,r)}`,
        `function pl(){var t=this.editor,_d=this.data,_ri=_d.selector.ri,_ci=_d.selector.ci,_mg=_d.merges.getFirstIncludes(_ri,_ci),e=_d.getRect(_mg||new v(_ri,_ci,_ri,_ci)),n=this.getTableOffset(),r="top";e.top>n.height/2&&(r="bottom"),t.setOffset(e,r)}`,
        "pl() active-cell editor positioning",
      );

      patched = true;
      return { code: out, map: null };
    },
    buildEnd() {
      if (seen && !patched) {
        throw new Error("[xSpreadsheetHooksPlugin] Saw xspreadsheet.js but failed to patch it.");
      }
    },
  };
}

// https://vite.dev/config/
export default defineConfig({
  test: {
    environment: "happy-dom",
    include: ["src/**/*.test.ts", "src/**/*.test.tsx"],
  },
  optimizeDeps: {
    exclude: ["x-data-spreadsheet"],
  },
  define: {
    "import.meta.env.VITE_COMMIT_HASH": JSON.stringify(getCommitHash()),
  },
  staged: {
    "*": "vp check --fix",
  },
  fmt: {},
  lint: {
    plugins: ["react", "typescript", "oxc", "jsx-a11y"],
    rules: {
      "react/rules-of-hooks": "error",
      "react/only-export-components": [
        "warn",
        {
          allowConstantExport: true,
        },
      ],
      "vite-plus/prefer-vite-plus-imports": "error",
    },
    options: {
      typeAware: true,
      typeCheck: true,
    },
    jsPlugins: [
      {
        name: "vite-plus",
        specifier: "vite-plus/oxlint-plugin",
      },
    ],
  },
  plugins: lazyPlugins(() => [
    xSpreadsheetHooksPlugin(),
    tailwindcss(),
    react({ compiler: true }),
    VitePWA({
      registerType: "autoUpdate",
      includeAssets: [
        "favicon.svg",
        "pwa-192x192.png",
        "pwa-512x512.png",
        "pwa-maskable-512x512.png",
      ],
      manifest: {
        name: "WebSheet",
        short_name: "WebSheet",
        description: "100% Private In-Browser Spreadsheet Editor",
        theme_color: "#ffffff",
        background_color: "#fafafa",
        display: "standalone",
        orientation: "any",
        icons: [
          {
            src: "pwa-192x192.png",
            sizes: "192x192",
            type: "image/png",
          },
          {
            src: "pwa-512x512.png",
            sizes: "512x512",
            type: "image/png",
          },
          {
            src: "pwa-maskable-512x512.png",
            sizes: "512x512",
            type: "image/png",
            purpose: "maskable",
          },
        ],
      },
      workbox: {
        globPatterns: ["**/*.{js,css,ico,png,svg}"],
        globIgnores: ["**/og-image.*"],
        navigateFallback: null,
        cleanupOutdatedCaches: true,
        clientsClaim: true,
        skipWaiting: true,
        runtimeCaching: [
          {
            urlPattern: ({ request }) => request.mode === "navigate",
            handler: "NetworkFirst",
            options: {
              cacheName: "pages-cache",
              networkTimeoutSeconds: 3,
              matchOptions: {
                ignoreSearch: true,
              },
              cacheableResponse: {
                statuses: [0, 200],
              },
            },
          },
          {
            urlPattern: ({ sameOrigin, url }) => sameOrigin && /\.woff2$/i.test(url.pathname),
            handler: "CacheFirst",
            options: {
              cacheName: "local-fonts-cache",
              expiration: {
                maxEntries: 250,
              },
              cacheableResponse: {
                statuses: [0, 200],
              },
            },
          },
        ],
      },
    }),
  ]),
  base: process.env.BASE_URL || "./",
  resolve: {
    alias: [
      {
        find: /^x-data-spreadsheet$/,
        replacement: path.resolve(
          import.meta.dirname,
          "node_modules/x-data-spreadsheet/dist/xspreadsheet.js",
        ),
      },
    ],
  },
  build: {
    chunkSizeWarningLimit: 600,
    rollupOptions: {
      output: {
        manualChunks(id) {
          if (id.includes("node_modules/xlsx")) {
            return "vendor-xlsx";
          }
          if (id.includes("node_modules/x-data-spreadsheet")) {
            return "vendor-xspreadsheet";
          }
          if (id.includes("node_modules/react") || id.includes("node_modules/react-dom")) {
            return "vendor-react";
          }
        },
      },
    },
  },
});
