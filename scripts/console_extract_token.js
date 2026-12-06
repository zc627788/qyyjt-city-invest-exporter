/**
 * 在已登录的 https://www.qyyjt.cn 页面按 F12 打开 Console 粘贴运行：
 * 自动提取 refresh token (r_tk) 与加密用户标识 (user)，并复制到剪贴板。
 * （如首次粘贴受限，先在 Console 输入 allow pasting 回车）
 */
(() => {
  const unwrap = (k) => {
    const v = localStorage.getItem(k);
    if (!v) return null;
    try {
      return JSON.parse(v);
    } catch {
      return v;
    }
  };
  const u = unwrap('u_info') || {};
  const out = {
    r_tk: unwrap('r_tk'),
    user: u.encryptUser || u.user || ''
  };
  const json = JSON.stringify(out, null, 2);
  console.log(json);
  if (typeof copy === 'function') {
    copy(json);
    console.log('已复制到剪贴板，请粘贴保存到 config/accounts.json');
  }
  return out;
})();
