function node(tag, text, className) {
  const element = document.createElement(tag);
  if (text !== undefined) element.textContent = text;
  if (className) element.className = className;
  return element;
}

function button(label, click) {
  const element = node('button', label);
  element.type = 'button';
  element.onclick = click;
  return element;
}

function hex(bytes) {
  return Array.from(bytes, value => value.toString(16).padStart(2, '0')).join('');
}

async function inviteToken() {
  const token = hex(crypto.getRandomValues(new Uint8Array(32)));
  const hash = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(token));
  return { token, hash: hex(new Uint8Array(hash)) };
}

// The caller binds RPC requests to the current authenticated user and aborts them on exit.
export function mountAccessManager(bar, rpc) {
  let disposed = false;
  let generation = 0;
  let current = null;
  const openButton = button('查看权限', open);
  openButton.setAttribute('aria-haspopup', 'dialog');

  function close(restoreFocus = true) {
    generation++;
    if (current) {
      const old = current;
      current = null;
      old.close();
      old.replaceChildren();
      old.remove();
      if (restoreFocus && openButton.isConnected) openButton.focus();
    }
  }
  function dispose() {
    disposed = true;
    close(false);
    openButton.remove();
  }
  rpc('team_observatory_can_manage').then(allowed => {
    if (!disposed && allowed === true) bar.insertBefore(openButton,bar.lastElementChild);
  }).catch(() => { /* The signed-in viewer can still read today's board. */ });

  function open() {
    if (disposed || current) return;
    const edition = ++generation;
    const active = () => !disposed && generation === edition && current === dialog;
    const dialog = node('dialog', undefined, 'access-manager');
    dialog.setAttribute('aria-label','观察台访问权限');
    current = dialog;
    const title = node('h2','观察台访问权限');
    const top = node('header');
    top.append(title,button('关闭',() => close()));
    const form = node('form',undefined,'viewer-grant');
    const label = node('label','查看者邮箱');
    const email = node('input');
    email.type = 'email';
    email.required = true;
    email.autocomplete = 'off';
    label.append(email);
    const add = node('button','添加查看者');
    add.type = 'submit';
    form.append(label,add);
    const feedback = node('p','正在读取名单…','access-status');
    feedback.setAttribute('role','status');
    const invite = node('div',undefined,'access-invite');
    invite.hidden = true;
    const list = node('ul',undefined,'viewer-list');
    dialog.append(top,form,feedback,invite,list);
    dialog.addEventListener('cancel',event => {event.preventDefault(); close();});
    bar.after(dialog);
    dialog.showModal();

    let busy = false;
    function lock(value) {
      busy = value;
      for (const input of form.elements) input.disabled = value;
      for (const control of list.querySelectorAll('button')) control.disabled = value;
    }
    function clearInvitation() {
      invite.replaceChildren();
      invite.hidden = true;
    }
    function showInvitation(address,token) {
      const url = new URL('https://internal.aurange.cn/ai-observatory/');
      url.hash = new URLSearchParams({invite:token,email:address}).toString();
      const field = node('input');
      field.readOnly = true;
      field.autocomplete = 'off';
      field.setAttribute('aria-label','私人邀请链接');
      field.value = url.href;
      const copy = button('复制邀请链接', async () => {
        try {
          await navigator.clipboard.writeText(field.value);
          if (active()) feedback.textContent = '邀请链接已复制。';
        } catch {
          if (active()) { field.select(); feedback.textContent = '请手动复制已选中的邀请链接。'; }
        }
      });
      invite.replaceChildren(node('p','请把此链接私下发给 ' + address + '，7 天内有效。'),field,copy);
      invite.hidden = false;
    }
    function draw(viewers) {
      list.replaceChildren();
      for (const member of viewers) {
        const row = node('li');
        const identity = node('div',undefined,'viewer-identity');
        identity.append(node('span',member.email),node('small',member.manager ? '管理员' : member.pending ? '邀请待接受' : '可查看'));
        row.append(identity);
        if (!member.manager) {
          if (member.pending) row.append(button('重新生成邀请', () => {
            if (!busy && confirm('重新生成后，之前发给 ' + member.email + ' 的邀请将失效。继续吗？')) void grant(member.email);
          }));
          row.append(button('移除', () => {
            if (!busy && confirm('移除 ' + member.email + ' 的观察台访问权限？')) void revoke(member.email);
          }));
        }
        list.append(row);
      }
    }
    function denied(error) {
      if (error?.status === 401 || error?.status === 403) {
        dispose();
        return true;
      }
      return false;
    }
    async function refreshList() {
      const viewers = await rpc('team_observatory_viewers');
      if (!active()) return;
      if (!Array.isArray(viewers)) throw new Error('invalid roster');
      draw(viewers);
    }
    async function grant(address) {
      if (busy || !active()) return;
      lock(true);
      clearInvitation();
      feedback.textContent = '正在处理…';
      let granted = false;
      try {
        const {token,hash} = await inviteToken();
        if (!active()) return;
        const result = await rpc('team_observatory_grant',{p_email:address,p_token_hash:hash});
        if (!active()) return;
        if (typeof result?.pending !== 'boolean') throw new Error('invalid grant response');
        granted = true;
        email.value = '';
        if (result.pending) {
          showInvitation(address,token);
          feedback.textContent = '私人邀请已生成。';
        } else {
          feedback.textContent = address + ' 已有查看权限。';
        }
        await refreshList();
      } catch (error) {
        if (!active()) return;
        if (error?.reason === 'staff account disabled') feedback.textContent = '这个公司账号已停用，无法添加查看权限。';
        else if (error?.reason === 'invalid invitation') feedback.textContent = '请输入完整的邮箱地址。';
        else if (!denied(error)) feedback.textContent = granted ? '授权已处理，名单暂时无法刷新。' : '未能确认授权，请重新查看名单后再试。';
      } finally { if (active()) lock(false); }
    }
    async function revoke(address) {
      if (busy || !active()) return;
      lock(true);
      clearInvitation();
      feedback.textContent = '正在移除权限…';
      let revoked = false;
      try {
        await rpc('team_observatory_revoke',{p_email:address});
        if (!active()) return;
        revoked = true;
        await refreshList();
        if (active()) feedback.textContent = '已移除 ' + address + ' 的查看权限。';
      } catch (error) {
        if (active() && !denied(error)) feedback.textContent = revoked ? '权限已移除，名单暂时无法刷新。' : '移除未获确认，请重新查看名单。';
      } finally { if (active()) lock(false); }
    }
    form.onsubmit = event => {
      event.preventDefault();
      void grant(email.value.trim().toLowerCase());
    };
    lock(true);
    refreshList().then(() => {
      if (active()) { feedback.textContent = ''; lock(false); }
    }).catch(error => {
      if (active() && !denied(error)) feedback.textContent = '暂时无法读取名单，请关闭后重试。';
    });
  }
  return dispose;
}
