/**
 * OfficeCLI 的浏览器半体：插件详情页里的自绘配置卡片（设计稿 §9.1 / T22）。
 *
 * 刻意不用打包器——宿主用 CommonJS 工厂直接加载本文件，React 由宿主的 require 提供。
 * 卡片只负责状态渲染、安装轮询与动作派发；全部业务判断与中文文案都在宿主侧
 * （src/dsh/control.ts），两边不会各写一套规则。
 *
 * 按钮优先使用 @deepseek-ai/dsh-client-ui-primitives 的 Button（老宿主缺失时回退
 * 同色板原生按钮）；样式统一使用 --dsw-alias-* 全局 Token，跟随宿主动态主题切换。
 */

const STATUS_URL = '/api/officecli/status';
const ACTION_URL = '/api/officecli/action';
const POLL_MS = 1500;
const STYLE_ID = 'dsh-officecli-style';

const SOURCE_PRESETS = [
  { value: '', label: '默认（官方镜像优先 + GitHub 兜底）' },
  { value: 'https://d.officecli.ai', label: '官方镜像 (d.officecli.ai)' },
  { value: 'https://github.com/iOfficeAI/OfficeCLI', label: 'GitHub Releases' },
];

const CLEANUP_PRESETS = [
  { value: 'off', label: '不删除 (off)' },
  { value: 'auto', label: '自动删除 (auto，默认)' },
  { value: 'on', label: '总是删除 (on)' },
];

const PREVIEW_PRESETS = [
  { value: 'auto', label: '自动择优 (auto，默认)' },
  { value: 'word-com', label: 'Word COM (word-com)' },
  { value: 'libreoffice', label: 'LibreOffice (libreoffice)' },
  { value: 'html', label: 'HTML 近似 (html)' },
];

const BACKEND_NAMES = {
  'word-com': 'Word COM',
  libreoffice: 'LibreOffice',
  html: 'HTML 近似渲染',
};

const PREFERENCE_NAMES = {
  auto: '自动择优',
  'word-com': 'Word COM',
  libreoffice: 'LibreOffice',
  html: 'HTML 近似',
};

const CARD_CSS = `
.oc_card { display: flex; flex-direction: column; gap: 14px; padding: 16px; border: 1px solid var(--dsw-alias-border-l2); border-radius: 12px; background: var(--dsw-alias-bg-layer-1); color: var(--dsw-alias-label-primary); font-size: 13px; line-height: 1.6; }
.oc_header { display: flex; flex-direction: column; gap: 2px; }
.oc_title { font-size: 14px; font-weight: 600; color: var(--dsw-alias-label-primary); }
.oc_subtitle { color: var(--dsw-alias-label-tertiary); }
.oc_section { display: flex; flex-direction: column; gap: 8px; padding-top: 10px; border-top: 1px solid var(--dsw-alias-border-l1); }
.oc_section_title { font-size: 13px; font-weight: 600; color: var(--dsw-alias-label-secondary); }
.oc_rows { display: grid; grid-template-columns: auto 1fr; gap: 4px 12px; align-items: baseline; }
.oc_label { color: var(--dsw-alias-label-tertiary); white-space: nowrap; }
.oc_value { color: var(--dsw-alias-label-primary); word-break: break-word; }
.oc_value[data-ok="false"] { color: var(--dsw-alias-state-error-primary); }
.oc_note { color: var(--dsw-alias-label-secondary); line-height: 1.6; }
.oc_actions { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
.oc_fields { display: flex; flex-wrap: wrap; gap: 8px 16px; align-items: flex-end; }
.oc_field { display: flex; flex-direction: column; gap: 4px; }
.oc_select { padding: 5px 10px; border: 1px solid var(--dsw-alias-border-l2); border-radius: 8px; background: var(--dsw-alias-bg-layer-2); color: var(--dsw-alias-label-primary); font-size: 13px; font-family: var(--ds-font-family-code, monospace); }
.oc_select:disabled { opacity: 0.5; cursor: default; }
.oc_select:focus-visible { outline: 2px solid var(--dsw-alias-button-primary-fill); outline-offset: 2px; }
.oc_btn { padding: 5px 12px; border: 1px solid var(--dsw-alias-border-l2); border-radius: 8px; background: var(--dsw-alias-bg-layer-2); color: var(--dsw-alias-label-primary); font-size: 13px; cursor: pointer; }
.oc_btn[data-variant="primary"] { border-color: transparent; background: var(--dsw-alias-button-primary-fill); color: var(--dsw-alias-bg-base); }
.oc_btn:hover:not(:disabled) { background: var(--dsw-alias-interactive-bg-hover); }
.oc_btn:disabled { opacity: 0.5; cursor: default; }
.oc_btn:focus-visible { outline: 2px solid var(--dsw-alias-button-primary-fill); outline-offset: 2px; }
.oc_backends { display: flex; flex-direction: column; gap: 4px; }
.oc_result { color: var(--dsw-alias-label-secondary); white-space: pre-wrap; word-break: break-word; }
.oc_result[data-kind="ok"] { color: var(--dsw-alias-state-success-primary); }
.oc_result[data-kind="error"] { color: var(--dsw-alias-state-error-primary); }
`;

window.__ModuleLoader__.load({
  id: 'dsh-officecli',
  factory: (require) => {
    const React = require('react');
    const h = React.createElement;
    const exports = {};

    /**
     * 官方组件库由 package.json 的 dsh.client.inject 声明后才交给 require()。
     * 老宿主可能没这个包，取不到就退回自带样式，别让 apply 抛错把整个客户端带下去。
     */
    function loadPrimitives() {
      try {
        const module = require('@deepseek-ai/dsh-client-ui-primitives');
        return module !== null && typeof module === 'object' ? module : {};
      } catch {
        return {};
      }
    }

    const primitives = loadPrimitives();
    const OfficialButton = typeof primitives.Button === 'function' ? primitives.Button : null;

    /** 样式表只挂一次；宿主可能重复执行本文件，用 DOM 上的 id 去重，不靠模块级变量。 */
    function ensureStyle() {
      if (typeof document === 'undefined' || document === null) return;
      if (
        typeof document.getElementById === 'function' &&
        document.getElementById(STYLE_ID) !== null
      ) {
        return;
      }
      if (typeof document.createElement !== 'function' || !document.head) return;
      const style = document.createElement('style');
      style.id = STYLE_ID;
      style.textContent = CARD_CSS;
      document.head.appendChild(style);
    }

    function isRecord(value) {
      return value !== null && typeof value === 'object' && !Array.isArray(value);
    }

    /** fetch 抛的英文错误换成一句能照着做的话。 */
    function readable(error) {
      const message = error instanceof Error ? error.message : String(error);
      if (message === '' || /fetch|network|load failed/i.test(message)) {
        return '连不上宿主的配置接口。稍后再点一次；一直这样请重启 DSH。';
      }
      return message;
    }

    function isSnapshot(body) {
      if (!isRecord(body) || body.ok !== true || !isRecord(body.data)) return false;
      const data = body.data;
      return (
        isRecord(data.status) &&
        Array.isArray(data.backends) &&
        isRecord(data.status.settings) &&
        Array.isArray(data.status.installed)
      );
    }

    function backendText(item) {
      if (!isRecord(item)) return '未知后端';
      const name = BACKEND_NAMES[item.backend] || String(item.backend || '未知后端');
      const detail =
        typeof item.detail === 'string' && item.detail !== ''
          ? item.detail
          : item.available === true
            ? '可用'
            : '不可用';
      let text = `${name}：${detail}`;
      if (typeof item.reason === 'string' && item.reason !== '') text += `（${item.reason}）`;
      if (typeof item.cooldownRemainingMs === 'number' && item.cooldownRemainingMs > 0) {
        text += `；熔断冷却剩余 ${Math.ceil(item.cooldownRemainingMs / 1000)} 秒`;
      }
      return text;
    }

    function selectedBackendText(settings, backends) {
      const preference =
        settings && typeof settings.previewBackend === 'string' ? settings.previewBackend : 'auto';
      const preferenceName = PREFERENCE_NAMES[preference] || preference;
      if (preference !== 'auto') return `${preferenceName} (${preference})`;
      const first = (backends || []).find(
        (item) => isRecord(item) && item.available === true && typeof item.backend === 'string',
      );
      const chosen = first
        ? `${BACKEND_NAMES[first.backend] || first.backend}（自动择优）`
        : '无可用后端（自动择优）';
      return `自动择优 (auto) → 当前 ${chosen}`;
    }

    function Label({ children }) {
      return h('span', { className: 'oc_label' }, children);
    }

    function Value({ ok, children }) {
      return h(
        'span',
        { className: 'oc_value', 'data-ok': ok === false ? 'false' : undefined },
        children,
      );
    }

    /** 有官方 Button 就用官方 Button（视觉与设置页一致），没有就退回同色板手绘按钮。 */
    function ActionButton({ variant, disabled, onClick, children }) {
      if (OfficialButton !== null) {
        return h(OfficialButton, { variant, disabled, onClick }, children);
      }
      return h(
        'button',
        {
          type: 'button',
          className: 'oc_btn',
          'data-variant': variant,
          disabled,
          onClick,
        },
        children,
      );
    }

    function Card() {
      const [snap, setSnap] = React.useState(null);
      const [busy, setBusy] = React.useState('');
      const [result, setResult] = React.useState(null);
      const [target, setTarget] = React.useState('');
      const inFlightRef = React.useRef(false);

      const load = React.useCallback(async () => {
        try {
          const response = await fetch(STATUS_URL, { headers: { accept: 'application/json' } });
          if (!response || !response.ok) {
            throw new Error(
              `读不到 OfficeCLI 状态（HTTP ${response ? response.status : 0}），稍后再试；一直这样请重启 DSH。`,
            );
          }
          const body = await response.json().catch(() => null);
          if (!isSnapshot(body)) {
            const detail =
              isRecord(body) && typeof body.error === 'string' && body.error !== ''
                ? body.error
                : isRecord(body) && typeof body.text === 'string'
                  ? body.text
                  : '';
            throw new Error(
              detail !== ''
                ? detail
                : '宿主返回的状态不是配置卡片认识的格式，请确认 dsh-officecli 插件已正确加载。',
            );
          }
          setSnap(body.data);
        } catch (error) {
          setResult({ kind: 'error', text: readable(error) });
        }
      }, []);

      React.useEffect(() => {
        void load();
      }, [load]);

      const status = snap !== null && isRecord(snap.status) ? snap.status : null;
      const settings = status !== null && isRecord(status.settings) ? status.settings : null;
      const backends = snap !== null && Array.isArray(snap.backends) ? snap.backends : [];
      const installed = status !== null && Array.isArray(status.installed) ? status.installed : [];
      const versions = installed
        .map((item) => (isRecord(item) && typeof item.version === 'string' ? item.version : ''))
        .filter((version) => version !== '');
      const picked = versions.includes(target) ? target : versions.length > 0 ? versions[0] : '';
      const progress =
        status !== null && isRecord(status.progress) && status.progress.active === true
          ? status.progress
          : null;
      const installing = progress !== null;
      const busyNow = busy !== '';
      const disabled = snap === null || busyNow || installing;

      // 安装期间才轮询：装完 installing 变 false，effect 清理定时器后自然停下。
      React.useEffect(() => {
        if (!installing) return undefined;
        const timer = setTimeout(() => {
          void load();
        }, POLL_MS);
        return () => clearTimeout(timer);
      }, [installing, snap, load]);

      async function run(action, extra, busyKey) {
        if (inFlightRef.current) return;
        inFlightRef.current = true;
        setBusy(busyKey || action);
        setResult(null);
        try {
          const response = await fetch(ACTION_URL, {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ action, ...extra }),
          });
          const body = await response.json().catch(() => null);
          if (body && body.ok === true) {
            setResult({
              kind: 'ok',
              text: typeof body.text === 'string' && body.text !== '' ? body.text : '完成。',
            });
          } else {
            const message =
              body && typeof body.error === 'string' && body.error !== ''
                ? body.error
                : body && typeof body.text === 'string' && body.text !== ''
                  ? body.text
                  : '';
            setResult({
              kind: 'error',
              text: message !== '' ? message : `操作失败（HTTP ${response.status}），稍后再试。`,
            });
          }
        } catch (error) {
          setResult({ kind: 'error', text: readable(error) });
        }
        inFlightRef.current = false;
        setBusy('');
        await load();
      }

      function runSettings(patch) {
        void run('settings', { patch }, 'settings');
      }

      function button(key, action, label, variant, extra, extraDisabled) {
        const isBusy = busy === key;
        return h(
          ActionButton,
          {
            key,
            variant,
            disabled: disabled || extraDisabled === true,
            onClick: () => {
              void run(action, extra, key);
            },
          },
          isBusy ? `${label}…` : label,
        );
      }

      const elements = [];
      elements.push(
        h(
          'div',
          { className: 'oc_header', key: 'header' },
          h('span', { className: 'oc_title' }, 'OfficeCLI 运行时'),
          h(
            'span',
            { className: 'oc_subtitle' },
            '管理受管 OfficeCLI 二进制、三级预览后端与偏好设置。',
          ),
        ),
      );

      const runtimeRows = [];
      if (status === null) {
        runtimeRows.push(
          h(Label, { key: 'loading-label' }, '状态'),
          h(Value, { key: 'loading-value' }, '正在读取运行时状态…'),
        );
      } else {
        const effective = isRecord(status.effective) ? status.effective : null;
        runtimeRows.push(
          h(Label, { key: 'version-label' }, '当前版本'),
          h(
            Value,
            { key: 'version-value', ok: effective !== null },
            effective !== null
              ? `${effective.version}（${effective.asset}）`
              : '尚未安装受管运行时',
          ),
          h(Label, { key: 'source-label' }, '生效来源'),
          h(
            Value,
            { key: 'source-value' },
            effective !== null
              ? `受管运行时 · ${effective.path}`
              : '未就绪（可在宿主配置中只读指定 officecliPath 覆盖）',
          ),
          h(Label, { key: 'download-source-label' }, '下载源'),
          h(
            Value,
            { key: 'download-source-value' },
            typeof status.source === 'string' && status.source !== ''
              ? status.source
              : '默认（官方镜像优先，GitHub 兜底）',
          ),
          h(Label, { key: 'installed-label' }, '已装版本'),
          h(Value, { key: 'installed-value' }, versions.length > 0 ? versions.join(' / ') : '无'),
        );
        if (installing) {
          runtimeRows.push(
            h(Label, { key: 'progress-label' }, '下载进度'),
            h(
              Value,
              { key: 'progress-value' },
              `正在安装 ${typeof progress.version === 'string' ? progress.version : '…'}…`,
            ),
          );
        }
        runtimeRows.push(
          h(Label, { key: 'latest-label' }, '远端最新版本'),
          h(
            Value,
            { key: 'latest-value' },
            snap !== null && typeof snap.latest === 'string' && snap.latest !== ''
              ? snap.latest
              : '尚未检查（点「检查更新」获取）',
          ),
          h(Label, { key: 'check-label' }, '最近检查'),
          h(
            Value,
            { key: 'check-value' },
            typeof status.lastCheck === 'string' && status.lastCheck !== ''
              ? status.lastCheck
              : '尚未检查',
          ),
        );
        if (typeof status.guide === 'string' && status.guide !== '') {
          runtimeRows.push(
            h(Label, { key: 'guide-label' }, '提示'),
            h(Value, { key: 'guide-value' }, status.guide),
          );
        }
      }

      const rollbackOptions = versions.map((version) =>
        h('option', { key: version, value: version }, version),
      );
      elements.push(
        h(
          'div',
          { className: 'oc_section', key: 'runtime' },
          h('span', { className: 'oc_section_title' }, '运行时'),
          h('div', { className: 'oc_rows' }, runtimeRows),
          h(
            'div',
            { className: 'oc_actions' },
            button('install', 'install', '安装最新', 'primary'),
            button('check', 'check', '检查更新', 'outline'),
            button('update', 'update', '更新', 'outline'),
            h(
              'select',
              {
                key: 'rollback-version',
                className: 'oc_select',
                'aria-label': '回退版本',
                value: picked,
                disabled: disabled || versions.length === 0,
                onChange: (event) => setTarget(event.target.value),
              },
              versions.length > 0
                ? rollbackOptions
                : h('option', { key: 'none', value: '' }, '（暂无已装版本）'),
            ),
            button(
              'rollback',
              'rollback',
              '回退',
              'outline',
              { version: picked },
              versions.length === 0,
            ),
          ),
        ),
      );

      const backendItems =
        backends.length > 0
          ? backends.map((item, index) =>
              h(
                'span',
                {
                  key: `backend-${isRecord(item) && typeof item.backend === 'string' ? item.backend : index}`,
                  className: 'oc_value',
                  'data-ok': isRecord(item) && item.available === true ? undefined : 'false',
                },
                backendText(item),
              ),
            )
          : [h('span', { key: 'no-backends', className: 'oc_note' }, '尚未读取预览后端状态。')];

      elements.push(
        h(
          'div',
          { className: 'oc_section', key: 'preview' },
          h('span', { className: 'oc_section_title' }, '预览后端状态'),
          h(
            'div',
            { className: 'oc_rows' },
            h(Label, { key: 'selected-label' }, '当前后端'),
            h(
              Value,
              { key: 'selected-value' },
              snap === null || settings === null
                ? '正在读取…'
                : selectedBackendText(settings, backends),
            ),
          ),
          h('div', { className: 'oc_backends' }, backendItems),
          h('div', { className: 'oc_actions' }, button('probe', 'probe', '重新检测', 'outline')),
        ),
      );

      const storedCleanup =
        settings && typeof settings.cleanupMode === 'string' ? settings.cleanupMode : 'auto';
      const storedPreview =
        settings && typeof settings.previewBackend === 'string' ? settings.previewBackend : 'auto';
      const storedSource =
        settings && typeof settings.binarySource === 'string' ? settings.binarySource : '';
      const sourceOptionList = SOURCE_PRESETS.slice();
      if (storedSource !== '' && !SOURCE_PRESETS.some((item) => item.value === storedSource)) {
        sourceOptionList.push({
          value: storedSource,
          label: `自定义镜像（${storedSource}）`,
        });
      }

      elements.push(
        h(
          'div',
          { className: 'oc_section', key: 'settings' },
          h('span', { className: 'oc_section_title' }, '偏好设置'),
          h(
            'div',
            { className: 'oc_fields' },
            h(
              'label',
              { className: 'oc_field', key: 'cleanup' },
              h('span', { className: 'oc_label' }, '清理模式'),
              h(
                'select',
                {
                  className: 'oc_select',
                  value: storedCleanup,
                  disabled,
                  onChange: (event) => {
                    runSettings({ cleanupMode: event.target.value });
                  },
                },
                CLEANUP_PRESETS.map((item) =>
                  h('option', { key: item.value, value: item.value }, item.label),
                ),
              ),
            ),
            h(
              'label',
              { className: 'oc_field', key: 'preview-pref' },
              h('span', { className: 'oc_label' }, '预览后端偏好'),
              h(
                'select',
                {
                  className: 'oc_select',
                  value: storedPreview,
                  disabled,
                  onChange: (event) => {
                    runSettings({ previewBackend: event.target.value });
                  },
                },
                PREVIEW_PRESETS.map((item) =>
                  h('option', { key: item.value, value: item.value }, item.label),
                ),
              ),
            ),
            h(
              'label',
              { className: 'oc_field', key: 'source' },
              h('span', { className: 'oc_label' }, '下载源'),
              h(
                'select',
                {
                  className: 'oc_select',
                  value: storedSource,
                  disabled,
                  onChange: (event) => {
                    runSettings({ binarySource: event.target.value });
                  },
                },
                sourceOptionList.map((item) =>
                  h(
                    'option',
                    { key: item.value === '' ? 'source-default' : item.value, value: item.value },
                    item.label,
                  ),
                ),
              ),
            ),
          ),
          h(
            'div',
            { className: 'oc_note', key: 'settings-note' },
            '清理模式、预览偏好与下载源立即保存到插件 settings.json；可执行路径覆盖项（officecliPath、pythonPath、pdftoppmPath、sofficePath）仅由宿主配置或环境变量只读提供，卡片不会写入。',
          ),
        ),
      );

      if (result !== null) {
        elements.push(
          h(
            'div',
            {
              key: 'result',
              className: 'oc_result',
              'data-kind': result.kind,
              role: result.kind === 'error' ? 'alert' : 'status',
              'aria-live': 'polite',
            },
            result.text,
          ),
        );
      }

      return h('div', { className: 'oc_card' }, elements);
    }

    // 必须声明 slots：cordis 4 对没 inject 的服务属性访问会直接抛错。
    exports.inject = ['slots'];

    exports.apply = (ctx) => {
      ensureStyle();
      const slots = ctx && ctx.slots;
      if (!slots || typeof slots.inject !== 'function') return;
      slots.inject('plugins.bundle.config', () => {
        if (typeof slots.register !== 'function') return undefined;
        return slots.register({ name: 'plugins.bundle.config', key: 'dsh-officecli' }, Card);
      });
    };

    return exports;
  },
});
