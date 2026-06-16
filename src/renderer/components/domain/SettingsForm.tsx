import { useEffect, useMemo, useState, type ReactNode } from 'react';
import { Github, Save, Server, ShieldCheck } from 'lucide-react';
import { Card, CardBody, CardHeader } from '@renderer/components/ui/Card';
import { Button } from '@renderer/components/ui/Button';
import { Input } from '@renderer/components/ui/Input';
import { PasswordInput } from '@renderer/components/ui/PasswordInput';
import { ThemeToggle } from '@renderer/components/ui/ThemeToggle';
import { ConnectionTestButton } from '@renderer/components/domain/ConnectionTestButton';
import { useSettingsStore } from '@renderer/store/settingsStore';
import { useToastStore } from '@renderer/store/toastStore';
import type { AppSettings } from '@shared/settings';

function RepoLink({ href, label }: { href: string; label: string }) {
  return (
    <a
      href={href}
      target="_blank"
      rel="noreferrer"
      className="inline-flex shrink-0 items-center gap-1 rounded-full border border-border bg-card px-2.5 py-1 font-mono text-[11px] uppercase tracking-[0.12em] text-muted-foreground transition-colors hover:bg-accent/80 hover:text-foreground"
      title={href}
    >
      <Github className="h-3 w-3" />
      {label}
    </a>
  );
}

function Field({
  label,
  hint,
  error,
  children
}: {
  label: string;
  hint?: string;
  error?: string;
  children: ReactNode;
}) {
  return (
    <div className="space-y-2">
      <div className="flex flex-col gap-1">
        <label className="field-label">{label}</label>
        {hint && <span className="field-hint">{hint}</span>}
      </div>
      {children}
      {error && <p className="text-xs text-danger">{error}</p>}
    </div>
  );
}

export function SettingsForm() {
  const data = useSettingsStore((s) => s.data);
  const reload = useSettingsStore((s) => s.reload);
  const push = useToastStore((s) => s.push);
  const [draft, setDraft] = useState<AppSettings | null>(null);
  const [saving, setSaving] = useState(false);

  useEffect(() => {
    if (data && !draft) setDraft(data);
  }, [data, draft]);

  const errors = useMemo(() => {
    if (!draft) return {};
    const next: Record<string, string> = {};
    if (draft.mailProvider !== 'cloudflare' && draft.mailProvider !== 'outlook') {
      next.mailProvider = '请选择验证码邮箱来源';
    }
    if (draft.mailProvider === 'cloudflare') {
      if (!draft.mail.apiBase.trim()) next['mail.apiBase'] = '请填写邮件后端地址';
      if (!draft.mail.adminAuth.trim()) next['mail.adminAuth'] = '请填写邮件后端管理密码';
      if (!draft.mail.domain.trim()) next['mail.domain'] = '请填写邮件域名';
    }
    if (draft.outlookPool.pollTimeoutSec < 30 || draft.outlookPool.pollTimeoutSec > 300) {
      next['outlookPool.pollTimeoutSec'] = '超时必须在 30 到 300 秒之间';
    }
    if (draft.outlookPool.pollIntervalSec < 1 || draft.outlookPool.pollIntervalSec > 15) {
      next['outlookPool.pollIntervalSec'] = '间隔必须在 1 到 15 秒之间';
    }
    return next;
  }, [draft]);

  if (!draft) {
    return <div className="p-8 text-muted-foreground">加载设置…</div>;
  }

  const dirty = !!data && JSON.stringify(data) !== JSON.stringify(draft);
  const valid = Object.keys(errors).length === 0;
  const origin = typeof window === 'undefined' ? 'http://127.0.0.1:8098' : window.location.origin;
  const updateMail = <K extends keyof AppSettings['mail']>(key: K, value: AppSettings['mail'][K]) =>
    setDraft({ ...draft, mail: { ...draft.mail, [key]: value } });
  const updateOutlookPool = <K extends keyof AppSettings['outlookPool']>(
    key: K,
    value: AppSettings['outlookPool'][K]
  ) => setDraft({ ...draft, outlookPool: { ...draft.outlookPool, [key]: value } });

  const save = async () => {
    setSaving(true);
    try {
      await window.api.saveSettings(draft);
      const next = await reload();
      setDraft(next);
      push({ tone: 'ok', title: '邮箱后台配置已保存' });
    } catch (err) {
      push({ tone: 'danger', title: '保存失败', description: String(err) });
    } finally {
      setSaving(false);
    }
  };

  return (
    <div className="space-y-6">
      <Card>
        <CardHeader
          title="WebUI 配置"
          description="账号密码 + HttpOnly Cookie 登录。"
          right={<ThemeToggle />}
        />
        <CardBody className="grid gap-4 md:grid-cols-3">
          <InfoTile Icon={Server} label="访问地址" value={origin} />
          <InfoTile Icon={ShieldCheck} label="登录方式" value="cookie session" />
          <InfoTile Icon={ShieldCheck} label="反向代理" value="未启用" />
        </CardBody>
      </Card>

      <Card>
        <CardHeader
          title="验证码邮箱来源"
          description="可继续使用 cloudflare_temp_email，也可以切换到自有 Outlook 邮箱池。"
          right={
            <div className="flex flex-wrap items-center gap-2">
              <RepoLink
                href="https://github.com/dreamhunter2333/cloudflare_temp_email"
                label="Cloudflare 文档"
              />
              <ConnectionTestButton
                onTest={() => window.api.testMail(draft.mail)}
                disabled={draft.mailProvider !== 'cloudflare' || !valid}
              />
            </div>
          }
        />
        <CardBody className="space-y-5">
          <Field label="mail provider" hint="Outlook 模式会从「邮箱池」页导入的自有账号中分配邮箱。" error={errors.mailProvider}>
            <div className="grid gap-3 md:grid-cols-2">
              <ProviderOption
                title="Cloudflare Temp Email"
                active={draft.mailProvider === 'cloudflare'}
                description="兼容原有邮件后端，需要 API 地址、管理密码和域名。"
                onClick={() => setDraft({ ...draft, mailProvider: 'cloudflare' })}
              />
              <ProviderOption
                title="Outlook 邮箱池"
                active={draft.mailProvider === 'outlook'}
                description="使用你导入的 Outlook/Hotmail 账号池读取验证码。"
                onClick={() => setDraft({ ...draft, mailProvider: 'outlook' })}
              />
            </div>
          </Field>

          <div className={draft.mailProvider === 'cloudflare' ? 'grid gap-5 lg:grid-cols-2' : 'grid gap-5 lg:grid-cols-2 opacity-60'}>
            <Field label="mail api base" hint="例如 https://mail.example.com" error={errors['mail.apiBase']}>
              <Input
                value={draft.mail.apiBase}
                onChange={(e) => updateMail('apiBase', e.target.value)}
                invalid={!!errors['mail.apiBase']}
                disabled={draft.mailProvider !== 'cloudflare'}
              />
            </Field>
            <Field label="mail domain" hint="例如 example.com" error={errors['mail.domain']}>
              <Input
                value={draft.mail.domain}
                onChange={(e) => updateMail('domain', e.target.value)}
                invalid={!!errors['mail.domain']}
                disabled={draft.mailProvider !== 'cloudflare'}
              />
            </Field>
            <div className="lg:col-span-2">
              <Field label="admin auth" hint="Cloudflare Temp Email 后端管理员密码" error={errors['mail.adminAuth']}>
                <PasswordInput
                  value={draft.mail.adminAuth}
                  onChange={(e) => updateMail('adminAuth', e.target.value)}
                  invalid={!!errors['mail.adminAuth']}
                  disabled={draft.mailProvider !== 'cloudflare'}
                />
              </Field>
            </div>
          </div>

          <div className="grid gap-5 rounded-2xl border border-border bg-muted/35 p-4 lg:grid-cols-2">
            <Field label="outlook pool path" hint="留空时 Docker 使用 /data/outlook_mail_pool.json。">
              <Input
                value={draft.outlookPool.poolPath}
                onChange={(e) => updateOutlookPool('poolPath', e.target.value)}
                placeholder="/data/outlook_mail_pool.json"
              />
            </Field>
            <Field
              label="mark used on allocate"
              hint="开启时分配后立即标记已用；关闭时仅短暂保留 reservedAt，适合手动复用账号。"
            >
              <button
                type="button"
                onClick={() => updateOutlookPool('markUsedOnAllocate', !draft.outlookPool.markUsedOnAllocate)}
                className="flex h-11 w-full items-center justify-between rounded-xl border border-input bg-card/85 px-3.5 py-2 text-left text-sm"
              >
                <span>{draft.outlookPool.markUsedOnAllocate ? '开启' : '关闭'}</span>
                <span className="shell-chip">{draft.outlookPool.markUsedOnAllocate ? 'ON' : 'OFF'}</span>
              </button>
            </Field>
            <Field label="poll timeout" hint="验证码最长等待秒数，30-300。" error={errors['outlookPool.pollTimeoutSec']}>
              <Input
                type="number"
                min={30}
                max={300}
                value={draft.outlookPool.pollTimeoutSec}
                onChange={(e) => updateOutlookPool('pollTimeoutSec', Number(e.target.value))}
                invalid={!!errors['outlookPool.pollTimeoutSec']}
              />
            </Field>
            <Field label="poll interval" hint="验证码轮询间隔秒数，1-15。" error={errors['outlookPool.pollIntervalSec']}>
              <Input
                type="number"
                min={1}
                max={15}
                value={draft.outlookPool.pollIntervalSec}
                onChange={(e) => updateOutlookPool('pollIntervalSec', Number(e.target.value))}
                invalid={!!errors['outlookPool.pollIntervalSec']}
              />
            </Field>
          </div>
        </CardBody>
      </Card>

      <div className="sticky bottom-4 z-10 flex justify-end">
        <div className="shell-window flex items-center gap-3 px-3 py-2">
          <span className="px-2 text-[11px] font-mono uppercase tracking-[0.18em] text-muted-foreground">
            {dirty ? (valid ? 'modified' : 'validation error') : 'synced'}
          </span>
          <Button onClick={save} disabled={!dirty || !valid || saving} size="sm">
            <Save className="h-4 w-4" />
            保存配置
          </Button>
        </div>
      </div>
    </div>
  );
}

function ProviderOption({
  title,
  description,
  active,
  onClick
}: {
  title: string;
  description: string;
  active: boolean;
  onClick(): void;
}) {
  return (
    <button
      type="button"
      onClick={onClick}
      className={`rounded-2xl border p-4 text-left transition-colors ${
        active ? 'border-primary bg-primary/8' : 'border-border bg-muted/35 hover:bg-accent/70'
      }`}
    >
      <div className="font-semibold">{title}</div>
      <div className="mt-2 text-xs leading-5 text-muted-foreground">{description}</div>
    </button>
  );
}

function InfoTile({
  Icon,
  label,
  value
}: {
  Icon: typeof Server;
  label: string;
  value: string;
}) {
  return (
    <div className="rounded-2xl border border-border bg-muted/45 p-4">
      <div className="flex items-center gap-2 text-muted-foreground">
        <Icon className="h-4 w-4" />
        <span className="field-label">{label}</span>
      </div>
      <div className="mt-3 break-all font-mono text-sm">{value}</div>
    </div>
  );
}
