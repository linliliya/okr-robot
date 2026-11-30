async function hashHex(value) {
  const digest = await crypto.subtle.digest('SHA-256', new TextEncoder().encode(value));
  return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, '0')).join('');
}

// The invitation lives only in this closure after the fragment is removed.
function readInvitation() {
  const params = new URLSearchParams(window.location.hash.slice(1));
  if (!params.has('invite')) return null;
  window.history.replaceState(window.history.state, '', window.location.pathname + window.location.search);
  const token = params.get('invite');
  const email = normalizeEmail(params.get('email'));
  if (params.getAll('invite').length !== 1 || params.getAll('email').length !== 1 ||
      !/^[a-f0-9]{64}$/.test(token) || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return { invalid: true };
  return { email, token };
}

function normalizeEmail(email) { return String(email || '').trim().toLowerCase(); }

function node(tag, text = '') {
  const el = document.createElement(tag);
  el.textContent = text;
  return el;
}

function panel(container, title, description) {
  const section = node('section');
  section.className = 'member-panel';
  section.append(node('h1', title), node('p', description));
  container.replaceChildren(section);
  return section;
}

function button(label, callback) {
  const b = node('button', label);
  b.type = 'button';
  b.onclick = callback;
  return b;
}

function authError(error) {
  if (/invalid.login|invalid.credentials/i.test(error?.message || '')) return '邮箱或密码不正确。';
  if (/already.registered|already.exists/i.test(error?.message || '')) return '此邮箱已有账号，请选择登录。';
  if (/rate.limit|too.many/i.test(error?.message || '')) return '请求过于频繁，请稍后再试。';
  return '暂时未能完成。请检查网络和账号信息，或联系管理员核对邀请。';
}

function credentialsForm(section, { email = '', register = false, submitLabel, submit }) {
  const form = node('form');
  form.className = 'observatory-auth-form';
  const address = node('input');
  address.type = 'email'; address.name = 'email'; address.autocomplete = 'username';
  address.required = true; address.value = email; address.readOnly = !!email;
  const password = node('input');
  password.type = 'password'; password.name = 'password'; password.required = true;
  password.autocomplete = register ? 'new-password' : 'current-password';
  if (register) password.minLength = 12;
  const addressLabel = node('label', '工作邮箱');
  addressLabel.append(address);
  const passwordLabel = node('label', register ? '设置密码（至少 12 个字符）' : '密码');
  passwordLabel.append(password);
  const confirm = node('button', submitLabel); confirm.type = 'submit';
  const message = node('p'); message.setAttribute('role', 'status');
  form.append(addressLabel, passwordLabel, confirm, message);
  form.onsubmit = async event => {
    event.preventDefault();
    if (confirm.disabled) return;
    message.textContent = '';
    confirm.disabled = true;
    try {
      await submit(normalizeEmail(address.value), password.value, message);
    } catch (error) {
      message.textContent = authError(error);
    } finally {
      confirm.disabled = false;
    }
  };
  section.append(form);
}

// Invited accounts need to sign in here even when they have no portal staff role.
export function renderBoardLogin({ client, container, onComplete, message }) {
  const section = panel(container, '登录团队选题观察台', message || '请使用获准的工作邮箱登录。');
  credentialsForm(section, { submitLabel: '登录', submit: async (email, password) => {
    const { data, error } = await client.auth.signInWithPassword({ email, password });
    if (error) throw error;
    if (!data.session) throw new Error('No session');
    await onComplete();
  }});
}

export function handleBoardInvite({ client, container, onComplete }) {
  const invitation = readInvitation();
  if (!invitation) return false;

  let active = true;
  let busy = false;
  let register = false;
  let observedSession;
  let lastIdentity;
  let revision = 0;
  let subscription;

  function finish() {
    if (!active) return;
    active = false;
    invitation.token = '';
    subscription?.unsubscribe();
    onComplete();
  }
  function invalid() {
    invitation.token = '';
    subscription?.unsubscribe();
    const section = panel(container, '邀请链接不可用', '邀请可能已过期、已领取或已被替换。已有权限可直接登录，也可联系管理员重新邀请。');
    section.append(button('返回观察台登录', finish));
  }
  if (invitation.invalid) { invalid(); return true; }

  async function claim(expectedUserId, message) {
    // Bind this RPC to the JWT of the exact matching session. A later auth event
    // cannot send the invite under another current identity.
    const { data, error } = await client.auth.getSession();
    if (error) throw error;
    const session = data.session;
    if (!active || !session || session.user.id !== expectedUserId ||
        normalizeEmail(session.user.email) !== invitation.email) {
      if (active) render(session);
      return;
    }
    const {url, key} = window.INTERNAL_ACCESS_CONFIG;
    const response = await fetch(url + '/rest/v1/rpc/team_observatory_claim', {
      method: 'POST', headers: { apikey:key, Authorization:'Bearer ' + session.access_token, 'Content-Type':'application/json' },
      body: JSON.stringify({p_token:invitation.token}), redirect:'error', cache:'no-store', signal:AbortSignal.timeout(15_000),
    });
    if (!active) return;
    if (response.status === 403) { invalid(); return; }
    if (!response.ok) {
      message.textContent = response.status === 401 ? '当前登录已失效，请切换账号后重新登录。' : '暂时无法领取，请重试；也可以返回登录查看已有权限。';
      return;
    }
    // The board always re-reads the current session and its grant on completion.
    finish();
  }

  function endAction() {
    busy = false;
    if (observedSession !== undefined) acceptSession(observedSession);
  }

  function render(session) {
    const section = panel(container, '领取团队观察台邀请', '受邀邮箱为 ' + invitation.email + '。');
    if (session) {
      const matched = normalizeEmail(session.user.email) === invitation.email;
      if (matched) {
        const message = node('p'); message.setAttribute('role','status');
        section.append(button('领取并进入观察台', async () => {
          if (busy || !active) return;
          busy = true;
          try { await claim(session.user.id, message); }
          catch { message.textContent = '领取时未收到确认，请重试或返回登录查看已有权限。'; }
          finally { endAction(); }
        }), message);
      } else {
        section.append(node('p','当前账号为 ' + (session.user.email || '其他账号') + '。请切换到受邀邮箱。'));
      }
      section.append(button('切换账号', async () => {
        if (busy || !active) return;
        busy = true;
        try {
          const { error } = await client.auth.signOut({scope:'local'});
          if (error) throw error;
          if (active) render(null);
        } catch { section.append(node('p','暂时无法退出，请稍后再试。')); }
        finally { endAction(); }
      }));
    } else {
      credentialsForm(section, { email:invitation.email, register, submitLabel:register?'注册并领取':'登录并领取',
        submit:async (email,password,message) => {
          if (busy || !active) return;
          busy = true;
          try {
            let auth;
            if (register) {
              // GoTrue can echo signup metadata. The signup proof cannot redeem this invite.
              const proof = await hashHex('observatory-signup:' + await hashHex(invitation.token));
              auth = await client.auth.signUp({email,password,options:{data:{observatory_invite:proof}}});
            } else {
              auth = await client.auth.signInWithPassword({email,password});
            }
            if (auth.error) throw auth.error;
            const session = auth.data.session;
            if (!session) {
              message.textContent = '暂未建立登录会话。已有账号请先登录；首次注册仍无法进入时，请联系管理员核对邀请。';
              return;
            }
            if (active) await claim(session.user.id,message);
          } finally { endAction(); }
        }});
      section.append(button(register ? '已有账号，使用密码登录' : '首次使用，注册账号', () => {
        if (busy) return;
        register = !register;
        render(null);
      }));
    }
    section.append(button('返回观察台登录', () => { if (!busy) finish(); }));
  }

  function acceptSession(session) {
    if (!active || !invitation.token) return;
    observedSession = session;
    const identity = session?.user?.id || null;
    if (!busy && identity !== lastIdentity) {
      lastIdentity = identity;
      render(session);
    }
  }
  subscription = client.auth.onAuthStateChange((_event, session) => { revision++; acceptSession(session); }).data.subscription;
  const initialRevision = revision;
  client.auth.getSession().then(({data,error}) => {
    if (initialRevision !== revision || !active || !invitation.token) return;
    if (error) throw error;
    acceptSession(data.session);
  }).catch(() => {
    if (active && invitation.token && initialRevision === revision) render(null);
  });
  return true;
}
