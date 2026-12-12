(function () {
  'use strict';

  const dataKey = 'food-hygiene-demo-v1';
  const sessionKey = dataKey + ':session';

  function load() {
    return JSON.parse(localStorage.getItem(dataKey) || '{"users":[],"opinions":[]}');
  }

  function save(data) {
    try {
      localStorage.setItem(dataKey, JSON.stringify(data));
    } catch (error) {
      throw new Error('浏览器无法保存数据。请检查存储权限或在管理员终端清理演示图片。');
    }
  }

  function nowText() {
    return new Date().toLocaleString('zh-CN', { hour12: false });
  }

  async function passwordHash(password, salt) {
    const bytes = new TextEncoder().encode(salt + ':' + password);
    const digest = await crypto.subtle.digest('SHA-256', bytes);
    return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join('');
  }

  async function addUser({ name, account, password }) {
    if (!account || password.length < 6) throw new Error('请输入账号和至少 6 位的演示密码。');
    const salt = crypto.randomUUID();
    const hash = await passwordHash(password, salt);
    const data = load();
    if (data.users.some(user => user.account === account)) throw new Error('此账号已存在。');
    const user = { name: name || account, account, role: '管理员', salt, hash };
    data.users.push(user);
    save(data);
    return user;
  }

  async function authenticate(account, password) {
    const user = load().users.find(entry => entry.account === account);
    if (user && user.hash === await passwordHash(password, user.salt)) return user;
    return null;
  }

  const session = {
    get: () => JSON.parse(sessionStorage.getItem(sessionKey) || 'null'),
    set: user => sessionStorage.setItem(sessionKey, JSON.stringify(user)),
    clear: () => sessionStorage.removeItem(sessionKey)
  };

  function compressFile(file) {
    if (!file.type.startsWith('image/')) return Promise.reject(new Error('请选择图片文件。'));
    const url = URL.createObjectURL(file);
    return new Promise((resolve, reject) => {
      const image = new Image();
      image.onload = () => {
        try {
          const scale = Math.min(1, 1280 / Math.max(image.width, image.height));
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.round(image.width * scale));
          canvas.height = Math.max(1, Math.round(image.height * scale));
          canvas.getContext('2d').drawImage(image, 0, 0, canvas.width, canvas.height);
          resolve(canvas.toDataURL('image/jpeg', 0.78));
        } catch (error) {
          reject(new Error('图片读取失败。'));
        }
      };
      image.onerror = () => reject(new Error('图片读取失败。'));
      image.src = url;
    }).finally(() => URL.revokeObjectURL(url));
  }

  function submitOpinion({ image, note, location, identity, anonymous }) {
    if (!/^data:image\/jpeg;base64,[\w+/=]+$/.test(image)) throw new Error('请重新选择图片。');
    if (!note.trim()) throw new Error('请填写意见描述。');

    const data = load();
    const previous = data.opinions.find(opinion => opinion.image === image);
    const opinion = {
      id: 'OP-' + crypto.randomUUID().slice(0, 8).toUpperCase(),
      createdAt: nowText(),
      image, note, location, identity, anonymous,
      status: '待人工确认',
      ai: {
        hasForeignObject: true,
        type: '塑料片（示例）',
        positionText: '画面中部（示例）',
        confidence: 82,
        clarity: '清晰（示例）',
        box: { x: 42, y: 38, w: 16, h: 24 },
        suggestion: '系统显示固定的模拟结果。请人工查看原图并记录处理意见。'
      },
      similar: previous
        ? { matched: true, similarity: 100, checker: previous.location, recordTime: previous.createdAt }
        : { matched: false }
    };
    data.opinions.unshift(opinion);
    save(data);
    return opinion;
  }

  function review(id, status) {
    const data = load();
    const opinion = data.opinions.find(entry => entry.id === id);
    if (!opinion) return;
    opinion.status = status;
    save(data);
  }

  function clearOpinions() {
    const data = load();
    data.opinions = [];
    save(data);
  }

  window.FM = { load, nowText, addUser, authenticate, session, compressFile, review, clearOpinions, AI: { submitOpinion } };
})();
