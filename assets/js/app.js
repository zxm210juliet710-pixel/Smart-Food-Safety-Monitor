(function () {
  'use strict';

  const FM = window.FM;
  const user = FM.session.get();
  if (!user) {
    location.replace('index.html');
    return;
  }

  const byId = id => document.getElementById(id);
  const view = byId('view');
  const nav = Array.from(document.querySelectorAll('[data-page]'));
  const esc = value => String(value).replace(/[&<>"']/g, character => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;'
  })[character]);

  const pages = {
    home: ['首页', '本地演示总览'],
    checkers: ['检查器管理', '连接本机摄像头及兼容的硬件'],
    records: ['检查记录', '当前浏览器存储的图片与处理记录'],
    opinions: ['意见箱', '查看同一浏览器提交的食品卫生意见'],
    exceptions: ['异常处理', '复核待处理的演示意见'],
    storage: ['储存空间', '管理本机浏览器中的演示图片'],
    settings: ['系统设置', '当前账号与显示设置']
  };

  byId('user-name').textContent = user.name;
  byId('user-avatar').textContent = Array.from(user.name)[0] || '管';
  byId('logout').addEventListener('click', () => {
    FM.session.clear();
    location.replace('index.html');
  });

  function renderOpinions(opinions) {
    if (!opinions.length) return '<section class="card"><p>暂无记录。<a href="submit.html">提交一条演示意见</a></p></section>';
    return opinions.map(opinion => {
      const image = /^data:image\/jpeg;base64,[\w+/=]+$/.test(opinion.image)
        ? '<img class="opinion-image" src="' + opinion.image + '" alt="提交的食品图片">'
        : '';
      const actions = opinion.status === '待人工确认'
        ? '<div class="row"><button class="btn btn--primary" data-review="已确认异常">确认异常</button>' +
          '<button class="btn btn--ghost" data-review="已排除异常">排除异常</button></div>'
        : '';
      return '<article class="card opinion" data-opinion="' + esc(opinion.id) + '">' + image +
        '<div><h3>' + esc(opinion.location) + '</h3><p class="muted small">' + esc(opinion.id) + ' · ' +
        esc(opinion.createdAt) + ' · ' + (opinion.anonymous ? '匿名' : '') +
        (opinion.identity === 'teacher' ? '老师' : '学生') + '</p><p>' + esc(opinion.note) +
        '</p><p class="chip">' + esc(opinion.status) + '</p>' + actions + '</div></article>';
    }).join('');
  }

  const renderPage = {
    home: opinions => '<section class="card"><h3>意见概况</h3><p>本机共收到 ' + opinions.length +
      ' 条意见，其中 <a href="#/exceptions">' + opinions.filter(op => op.status === '待人工确认').length +
      ' 条待人工确认</a>。</p><div class="row"><a class="btn btn--primary" href="submit.html">打开意见箱</a>' +
      '<a class="btn btn--ghost" href="#/checkers">查看检查器</a></div></section>',
    checkers: () => '<section class="card"><h3>检查设备</h3><div class="row">' +
      '<a class="btn btn--primary" href="indew.html">摄像头检查器</a>' +
      '<a class="btn btn--ghost" href="indexs2.html">硬件识别监测</a></div></section>',
    records: renderOpinions,
    opinions: renderOpinions,
    exceptions: opinions => renderOpinions(opinions.filter(op => op.status === '待人工确认')),
    storage: opinions => '<section class="card"><p>已保存 ' + opinions.length +
      ' 条意见，约 ' + (new Blob([JSON.stringify(opinions)]).size / 1024).toFixed(1) +
      ' KB。</p><button class="btn btn--ghost" data-clear>清除本机意见</button></section>',
    settings: () => '<section class="card"><p>登录账号 · ' + esc(user.account) +
      '</p><label>显示主题 <select class="input" id="theme-select"><option value="light">浅色</option>' +
      '<option value="dark">深色</option></select></label></section>'
  };

  const themeKey = 'food-hygiene-theme';
  document.body.dataset.theme = localStorage.getItem(themeKey) === 'dark' ? 'dark' : 'light';

  function render() {
    const requested = location.hash.slice(2);
    const page = Object.hasOwn(pages, requested) ? requested : 'home';
    const [title, subtitle] = pages[page];
    byId('page-title').textContent = title;
    byId('page-sub').textContent = subtitle;
    nav.forEach(link => link.classList.toggle('active', link.dataset.page === page));
    view.innerHTML = renderPage[page](FM.load().opinions);
    const select = byId('theme-select');
    if (select) select.value = document.body.dataset.theme;
  }

  view.addEventListener('click', event => {
    const review = event.target.closest('[data-review]');
    const clear = event.target.closest('[data-clear]');
    if (review) FM.review(review.closest('[data-opinion]').dataset.opinion, review.dataset.review);
    if (clear && confirm('清除当前浏览器保存的所有演示意见？')) FM.clearOpinions();
    if (review || clear) render();
  });

  view.addEventListener('change', event => {
    if (event.target.id !== 'theme-select') return;
    document.body.dataset.theme = event.target.value;
    localStorage.setItem(themeKey, event.target.value);
  });

  window.addEventListener('hashchange', render);
  window.addEventListener('storage', render);
  render();
})();
