import { handleBoardInvite, renderBoardLogin } from './accept-invite.js';
import { mountAccessManager } from './manage-access.js';

function element(tag, text) {
  const node = document.createElement(tag);
  node.textContent = text;
  return node;
}

export function startMemberAccess(container, onMemberChange) {
  const config = window.INTERNAL_ACCESS_CONFIG;
  if (!config || !window.supabase) {
    container.textContent = '登录组件未能加载，请刷新页面重试。';
    return;
  }
  const client = window.supabase.createClient(config.url, config.key, { auth: { detectSessionInUrl: false } });
  let currentUser = null;
  let generation = 0;
  let active = true;
  let mode = 'loading';
  let releaseManager = () => {};

  function reset() {
    generation++;
    releaseManager();
    releaseManager = () => {};
    currentUser = null;
    onMemberChange(null);
  }
  function showLogin(message) {
    const alreadyShowing = mode === 'login';
    reset();
    if (alreadyShowing) return;
    mode = 'login';
    renderBoardLogin({ client, container, onComplete: synchronize, message });
  }
  function showDenied() {
    reset();
    mode = 'denied';
    const panel = element('section', '');
    panel.className = 'member-panel';
    const button = element('button', '切换账号');
    button.onclick = signOut;
    panel.append(element('h1', '此账号没有观察台权限'), element('p', '请使用获准的团队账号登录。'), button);
    container.replaceChildren(panel);
  }
  async function signOut() {
    reset();
    mode = 'signing-out';
    container.replaceChildren(element('p', '正在退出…'));
    try {
      const { error } = await client.auth.signOut({ scope: 'local' });
      if (error) throw error;
      showLogin('已退出当前账号。');
    } catch { showLogin('退出失败，请刷新后重试。'); }
  }
  function showMember(email, id) {
    mode = 'member';
    const heading = element('a', '内部工具');
    heading.href = '/';
    const leave = element('button', '退出');
    leave.onclick = signOut;
    const details = element('details', '');
    details.append(element('summary', '更改密码'));
    const form = element('form', '');
    const field = document.createElement('input');
    field.type = 'password'; field.autocomplete = 'new-password'; field.required = true; field.minLength = 12; field.maxLength = 72;
    field.placeholder = '新密码（至少 12 个字符）'; field.setAttribute('aria-label', '新密码');
    const save = element('button', '保存新密码');
    save.type = 'submit';
    const message = element('span', '');
    message.setAttribute('role', 'status');
    form.onsubmit = async e => {
      e.preventDefault();
      save.disabled = true;
      try {
        const {error} = await client.auth.updateUser({ password: field.value });
        message.textContent = error ? '未能更改，请重新登录后再试。' : '密码已更改。';
        if (!error) field.value = '';
      } catch { message.textContent = '未能连接，请稍后重试。'; }
      finally { save.disabled = false; }
    };
    form.append(field, save, message);
    details.append(form);
    const bar = element('nav', '');
    bar.className = 'member-bar';
    bar.setAttribute('aria-label', '成员账号');
    bar.append(heading, element('span', email), details, leave);
    container.replaceChildren(bar);
    const controller = new AbortController();
    const valid = () => active && currentUser === id && !controller.signal.aborted;
    async function managementRpc(name, args = {}) {
      const { data, error } = await client.auth.getSession();
      if (!valid() || error || data.session?.user.id !== id) throw Object.assign(new Error('session expired'),{status:403});
      const result = await fetch(config.url + '/rest/v1/rpc/' + name, {
        method: 'POST', headers: { apikey:config.key, Authorization:'Bearer ' + data.session.access_token, 'Content-Type':'application/json' },
        body: JSON.stringify(args), cache:'no-store', redirect:'error', signal:AbortSignal.any([controller.signal,AbortSignal.timeout(15000)]),
      });
      if (!valid()) throw Object.assign(new Error('session expired'), {status:403});
      if (!result.ok) {
        const detail = await result.json().catch(() => ({}));
        throw Object.assign(new Error('management unavailable'), {status:result.status, reason:detail.message});
      }
      const raw = await result.text();
      return raw.trim() ? JSON.parse(raw) : null;
    }
    const unmount = mountAccessManager(bar,managementRpc);
    releaseManager = () => {controller.abort(); unmount();};
  }
  function rpc(session, signal) {
    return fetch(config.url + '/rest/v1/rpc/team_observatory_member_today', {
      method: 'POST', headers: { apikey: config.key, Authorization: 'Bearer ' + session.access_token, 'Content-Type': 'application/json' },
      body: '{}', cache: 'no-store', redirect: 'error', signal
    });
  }
  async function synchronize() {
    if (!active) return;
    const run = ++generation;
    try {
      const {data, error} = await client.auth.getSession();
      if (run !== generation || !active) return;
      if (error) throw error;
      const session = data.session;
      if (!session) { showLogin('使用已获授权的公司账号查看今天的选题。'); return; }
      const id = session.user.id;
      if (currentUser === id) return;
      releaseManager();
      releaseManager = () => {};
      currentUser = null;
      onMemberChange(null);
      const first = await rpc(session, AbortSignal.timeout(15000));
      if (run !== generation || !active) return;
      if (first.status === 403 || first.status === 401) { showDenied(); return; }
      if (!first.ok) throw new Error('unavailable');
      currentUser = id;
      let initial = first;
      showMember(session.user.email,id);
      onMemberChange({fetchToday: async signal => {
        if (signal.aborted) throw signal.reason;
        if (!active || currentUser !== id) return new Response(null, {status: 403});
        if (initial) { const response = initial; initial = null; return response; }
        const {data: latest, error: sessionError} = await client.auth.getSession();
        if (sessionError || latest.session?.user.id !== id || currentUser !== id) return new Response(null, {status: 403});
        const response = await rpc(latest.session, signal);
        if (active && currentUser === id && [401,403].includes(response.status)) showDenied();
        return response;
      }});
    } catch {
      if (run !== generation || !active) return;
      reset();
      const retry = element('button', '重试');
      retry.onclick = synchronize;
      const panel = element('section', '');
      panel.className = 'member-panel';
      panel.append(element('h1', '暂时无法读取团队观察台'), element('p', '请检查网络后重试。'), retry);
      container.replaceChildren(panel);
    }
  }

  let subscription;
  function observe() {
    if (!active || subscription) return;
    subscription = client.auth.onAuthStateChange((event, session) => {
      if (!active) return;
      if (!session || event === 'SIGNED_OUT') { showLogin('使用已获授权的公司账号查看今天的选题。'); return; }
      if (currentUser && currentUser !== session.user.id) {
        reset();
        mode = 'loading';
        container.replaceChildren(element('p','正在检查访问权限…'));
      }
      setTimeout(synchronize, 0);
    }).data.subscription;
    void synchronize();
  }
  if (!handleBoardInvite({client,container,onComplete:observe})) observe();
  return () => { active = false; reset(); subscription?.unsubscribe(); };
}
