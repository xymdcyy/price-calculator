/* 桥接诊断条：显示 pywebview 注入是否成功。
   ⚠️ 注入是异步晚到的（与页面脚本竞态），此处延迟 2.5s 再检查最终状态 */
(function () {
  function show() {
    try {
      var bar = document.getElementById('diag-bar');
      if (!bar) {
        bar = document.createElement('div');
        bar.id = 'diag-bar';
        bar.style.cssText = 'position:fixed;bottom:0;left:0;right:0;background:#222;color:#0f0;' +
          'font-size:11px;padding:2px 10px;z-index:999;font-family:Consolas,monospace;';
        document.body.appendChild(bar);
      }
      var pyw = window.pywebview;
      if (pyw && pyw.api && Object.keys(pyw.api).length > 0) {
        bar.textContent = '桥接 OK (' + Object.keys(pyw.api).length + '): ' +
          Object.keys(pyw.api).join(', ');
        bar.style.color = '#0f0';
      } else {
        bar.textContent = '桥接 FAILED: window.pywebview=' + (typeof pyw) +
          (pyw ? ', api=' + typeof pyw.api : '') +
          ', ua=' + (navigator.userAgent || '').slice(0, 50);
        bar.style.color = '#f55';
      }
    } catch (e) {
      var b = document.createElement('div');
      b.textContent = '诊断异常: ' + e;
      b.style.cssText = 'position:fixed;bottom:0;left:0;background:#f55;color:#fff;font-size:11px;z-index:999;';
      document.body.appendChild(b);
    }
  }
  setTimeout(show, 2500);
})();
