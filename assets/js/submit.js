(function () {
  'use strict';

  const FM = window.FM;
  const byId = id => document.getElementById(id);
  const form = byId('opinion-form');
  const result = byId('result-card');
  const error = byId('submit-error');
  const submit = byId('submit-btn');
  const feedback = byId('serial-status');
  const inputs = { camera: byId('file-camera'), album: byId('file-album') };
  let image = '';
  let reading = false;
  let port;
  let pendingSignal = Promise.resolve();

  function showError(message) {
    error.textContent = message;
    error.classList.toggle('show', Boolean(message));
  }

  function setImage(data) {
    image = data;
    byId('preview-wrap').style.display = data ? 'block' : 'none';
    byId('upload-zone-wrap').hidden = Boolean(data);
    if (data) byId('preview-img').src = data;
    else byId('preview-img').removeAttribute('src');
    showError('');
  }

  async function pickImage(loadImage) {
    if (reading) return;
    reading = true;
    submit.disabled = true;
    try {
      setImage(await loadImage());
    } catch (failure) {
      showError(failure.message);
    } finally {
      reading = false;
      submit.disabled = false;
    }
  }

  document.querySelectorAll('[data-pick]').forEach(button => button.addEventListener('click', () => {
    const kind = button.dataset.pick;
    if (kind !== 'sample') {
      inputs[kind].click();
      return;
    }

    pickImage(async () => {
      const response = await fetch('food-manager-product.svg');
      if (!response.ok) throw new Error('示例图片读取失败。');
      return FM.compressFile(await response.blob());
    });
  }));

  Object.values(inputs).forEach(input => input.addEventListener('change', () => {
    const file = input.files[0];
    input.value = '';
    if (file) pickImage(() => FM.compressFile(file));
  }));

  byId('remove-photo').addEventListener('click', () => setImage(''));

  function signal(value) {
    const device = port;
    if (!device) return Promise.resolve();
    const write = pendingSignal.catch(() => {}).then(async () => {
      if (!device.writable) return;
      const writer = device.writable.getWriter();
      try {
        await writer.write(new TextEncoder().encode(value));
      } finally {
        writer.releaseLock();
      }
    });
    pendingSignal = write;
    return write;
  }

  byId('serial-connect').addEventListener('click', async () => {
    if (!navigator.serial) {
      feedback.textContent = '此浏览器不支持 Web Serial。请使用 Chrome 或 Edge。';
      return;
    }

    const connect = byId('serial-connect');
    connect.disabled = true;
    try {
      const selected = await navigator.serial.requestPort();
      await selected.open({ baudRate: 9600 });
      port = selected;
      feedback.textContent = '已连接 Arduino。';
    } catch (failure) {
      connect.disabled = false;
      feedback.textContent = '连接未完成。请检查设备后重试。';
    }
  });

  byId('serial-test').addEventListener('click', () => {
    if (!port) {
      feedback.textContent = '请先连接 Arduino。';
      return;
    }
    signal('1').catch(() => { feedback.textContent = '串口发送失败。'; });
  });

  byId('serial-disconnect').addEventListener('click', async () => {
    if (!port) return;
    const device = port;
    const disconnected = signal('0');
    port = null;
    try {
      await disconnected;
      await device.close();
      feedback.textContent = '已断开 Arduino。';
    } catch (failure) {
      feedback.textContent = '串口已不可用。';
    } finally {
      byId('serial-connect').disabled = false;
    }
  });

  window.addEventListener('pagehide', () => { signal('0').catch(() => {}); });

  form.addEventListener('submit', event => {
    event.preventDefault();
    if (reading) return;
    if (!image) {
      showError('请先拍照或上传食品图片。');
      return;
    }

    try {
      const opinion = FM.AI.submitOpinion({
        image,
        note: byId('note').value,
        location: byId('location').value,
        identity: form.elements.identity.value,
        anonymous: byId('anonymous').checked
      });
      signal('1').catch(() => { feedback.textContent = '意见已保存，蜂鸣器发送失败。'; });
      result.innerHTML = '<h2>意见已保存</h2><p class="result-id"></p>' +
        '<div class="notice notice--warn">模拟识别 · 塑料片示例，待人工确认</div>' +
        '<p>可在同一浏览器的管理员终端查看原图和处理记录。</p>' +
        '<button type="button" class="btn btn--primary">继续提交</button>';
      result.querySelector('.result-id').textContent = opinion.id;
      byId('form-card').hidden = true;
      result.style.display = 'block';
      result.querySelector('button').addEventListener('click', () => {
        form.reset();
        setImage('');
        result.style.display = 'none';
        byId('form-card').hidden = false;
      });
      result.scrollIntoView({ block: 'nearest' });
    } catch (failure) {
      showError(failure.message);
    }
  });
})();
