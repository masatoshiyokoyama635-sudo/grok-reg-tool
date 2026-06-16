import { useEffect, useMemo, useState } from 'react';
import {
  CheckCircle2,
  Clock3,
  KeyRound,
  Mail,
  RefreshCcw,
  SearchCheck,
  ShieldAlert,
  Trash2,
  UploadCloud
} from 'lucide-react';
import { Button } from '@renderer/components/ui/Button';
import { Input } from '@renderer/components/ui/Input';
import { useOutlookAccountsStore } from '@renderer/store/outlookAccountsStore';
import { useToastStore } from '@renderer/store/toastStore';
import { cn } from '@renderer/lib/cn';
import { fmtBeijing, fmtBeijingTime } from '@renderer/lib/time';
import type { OutlookAccountSafe, OutlookAccountStatus } from '@shared/ipc';

interface ManualDraft {
  email: string;
  clientId: string;
  refreshToken: string;
}

const EMPTY_DRAFT: ManualDraft = {
  email: '',
  clientId: '',
  refreshToken: ''
};

function statusLabel(status: OutlookAccountStatus): string {
  if (status === 'authorized') return '已授权';
  if (status === 'error') return '异常';
  return '待验证';
}

export function OutlookPoolPage() {
  const accounts = useOutlookAccountsStore((s) => s.accounts);
  const summary = useOutlookAccountsStore((s) => s.summary);
  const poolPath = useOutlookAccountsStore((s) => s.poolPath);
  const loading = useOutlookAccountsStore((s) => s.loading);
  const error = useOutlookAccountsStore((s) => s.error);
  const reload = useOutlookAccountsStore((s) => s.reload);
  const importText = useOutlookAccountsStore((s) => s.importText);
  const upsert = useOutlookAccountsStore((s) => s.upsert);
  const patch = useOutlookAccountsStore((s) => s.patch);
  const deleteOne = useOutlookAccountsStore((s) => s.deleteOne);
  const deleteBulk = useOutlookAccountsStore((s) => s.deleteBulk);
  const verify = useOutlookAccountsStore((s) => s.verify);
  const latestCode = useOutlookAccountsStore((s) => s.latestCode);
  const push = useToastStore((s) => s.push);
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [text, setText] = useState('');
  const [draft, setDraft] = useState<ManualDraft>(EMPTY_DRAFT);
  const [lastRefresh, setLastRefresh] = useState<string | null>(null);
  const [busyId, setBusyId] = useState<string | null>(null);

  const doReload = async () => {
    try {
      await reload();
      setLastRefresh(new Date().toISOString());
    } catch (err) {
      push({ tone: 'danger', title: '读取邮箱池失败', description: String(err) });
    }
  };

  useEffect(() => {
    void doReload();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [reload]);

  useEffect(() => {
    const visibleIds = new Set(accounts.map((account) => account.id));
    setSelected((prev) => new Set([...prev].filter((id) => visibleIds.has(id))));
  }, [accounts]);

  const selectedVisibleCount = accounts.filter((account) => selected.has(account.id)).length;
  const allSelected = accounts.length > 0 && selectedVisibleCount === accounts.length;
  const selectedAccounts = useMemo(
    () => accounts.filter((account) => selected.has(account.id)),
    [accounts, selected]
  );

  const toggle = (id: string) => {
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleAll = () => {
    setSelected((prev) =>
      prev.size === accounts.length ? new Set() : new Set(accounts.map((account) => account.id))
    );
  };

  const importPool = async () => {
    if (!text.trim()) {
      push({ tone: 'warn', title: '请先粘贴邮箱池内容' });
      return;
    }
    try {
      const result = await importText(text);
      setText('');
      push({
        tone: result.errors.length > 0 ? 'warn' : 'ok',
        title: '导入完成',
        description: `新增 ${result.imported}，更新 ${result.updated}，跳过 ${result.skipped}`
      });
      if (result.errors[0]) {
        push({ tone: 'warn', title: '部分行未导入', description: result.errors.slice(0, 3).join('；') });
      }
    } catch (err) {
      push({ tone: 'danger', title: '导入失败', description: String(err) });
    }
  };

  const addOne = async () => {
    if (!draft.email.trim() || !draft.clientId.trim() || !draft.refreshToken.trim()) {
      push({ tone: 'warn', title: '请填写 email、client_id、refresh_token' });
      return;
    }
    try {
      await upsert({
        email: draft.email,
        clientId: draft.clientId,
        refreshToken: draft.refreshToken
      });
      setDraft(EMPTY_DRAFT);
      push({ tone: 'ok', title: '账号已保存' });
    } catch (err) {
      push({ tone: 'danger', title: '保存失败', description: String(err) });
    }
  };

  const runAccountAction = async (id: string, action: () => Promise<void>, successTitle: string) => {
    setBusyId(id);
    try {
      await action();
      push({ tone: 'ok', title: successTitle });
    } catch (err) {
      push({ tone: 'danger', title: '操作失败', description: String(err) });
    } finally {
      setBusyId(null);
    }
  };

  const verifyAccount = async (id: string) => {
    setBusyId(id);
    try {
      const result = await verify(id);
      push({
        tone: result.ok ? 'ok' : 'danger',
        title: result.ok ? '账号验证成功' : '账号验证失败',
        description: result.ok ? result.message : result.error || result.message
      });
    } catch (err) {
      push({ tone: 'danger', title: '验证失败', description: String(err) });
    } finally {
      setBusyId(null);
    }
  };

  const getCode = async (id: string) => {
    setBusyId(id);
    try {
      const result = await latestCode(id);
      if (result.code) {
        push({ tone: 'ok', title: `验证码：${result.code}`, description: result.subject || undefined, duration: 8000 });
      } else {
        push({ tone: 'warn', title: '未找到验证码', description: result.error || result.subject || undefined });
      }
    } catch (err) {
      push({ tone: 'danger', title: '取码失败', description: String(err) });
    } finally {
      setBusyId(null);
    }
  };

  const deleteSelected = async () => {
    if (selectedAccounts.length === 0) {
      push({ tone: 'warn', title: '请先选择账号' });
      return;
    }
    try {
      await deleteBulk({ mode: 'ids', ids: selectedAccounts.map((account) => account.id) });
      setSelected(new Set());
      push({ tone: 'ok', title: '已删除选中账号' });
    } catch (err) {
      push({ tone: 'danger', title: '删除失败', description: String(err) });
    }
  };

  const deleteUsed = async () => {
    try {
      await deleteBulk({ mode: 'used' });
      setSelected(new Set());
      push({ tone: 'ok', title: '已删除已用账号' });
    } catch (err) {
      push({ tone: 'danger', title: '删除失败', description: String(err) });
    }
  };

  return (
    <div className="space-y-5">
      <section className="terminal-grid">
        <PoolMetric label="邮箱总量" value={String(summary.total)} note={poolPath || '/data/outlook_mail_pool.json'} Icon={Mail} />
        <PoolMetric label="可用账号" value={String(summary.available)} note="启用、未用、非异常、有 token" Icon={CheckCircle2} />
        <PoolMetric label="已用/停用" value={`${summary.used}/${summary.disabled}`} note="可在卡片里重新设为未用" Icon={Clock3} />
        <PoolMetric label="异常/待验证" value={`${summary.error}/${summary.pending}`} note="异常账号不会参与分配" Icon={ShieldAlert} />
      </section>

      <div className="grid gap-5 xl:grid-cols-[1.2fr_0.8fr]">
        <section className="terminal-card">
          <div className="terminal-card-header">
            <div>
              <h3 className="text-base font-semibold">批量导入 Outlook 邮箱池</h3>
              <p className="mt-1 text-xs text-muted-foreground">格式：email----client_id----refresh_token；旧四列格式会自动忽略 password 列。</p>
            </div>
            <Button size="sm" onClick={() => void importPool()} disabled={loading || !text.trim()}>
              <UploadCloud className="h-3.5 w-3.5" />
              导入
            </Button>
          </div>
          <div className="terminal-card-body space-y-3">
            <textarea
              value={text}
              onChange={(event) => setText(event.target.value)}
              className="min-h-[190px] w-full resize-y rounded-xl border border-input bg-card/85 px-3.5 py-3 font-mono text-xs leading-6 outline-none ring-offset-background placeholder:text-muted-foreground/80 focus-visible:ring-2 focus-visible:ring-ring focus-visible:ring-offset-1"
              placeholder="owned@example.com----client-id----refresh-token"
              spellCheck={false}
            />
            <div className="rounded-xl border border-warn/30 bg-warn/8 p-3 text-xs leading-6 text-warn">
              页面不会展示 refresh_token；Outlook 密码不会保存到邮箱池 JSON。不要把邮箱池文件提交到 Git。
            </div>
          </div>
        </section>

        <section className="terminal-card">
          <div className="terminal-card-header">
            <h3 className="text-base font-semibold">单个添加/更新</h3>
            <KeyRound className="h-4 w-4 text-muted-foreground" />
          </div>
          <div className="terminal-card-body space-y-4">
            <Input value={draft.email} onChange={(e) => setDraft({ ...draft, email: e.target.value })} placeholder="email" />
            <Input value={draft.clientId} onChange={(e) => setDraft({ ...draft, clientId: e.target.value })} placeholder="client_id" />
            <Input
              value={draft.refreshToken}
              onChange={(e) => setDraft({ ...draft, refreshToken: e.target.value })}
              placeholder="refresh_token"
              type="password"
            />
            <Button className="w-full" onClick={() => void addOne()} disabled={loading}>
              保存账号
            </Button>
          </div>
        </section>
      </div>

      <div className="shell-window">
        <div className="shell-bar">
          <div className="flex items-center gap-3">
            <h3 className="text-base font-semibold">邮箱池列表</h3>
            {lastRefresh && (
              <span className="font-mono text-[11px] text-muted-foreground">最后刷新 {fmtBeijingTime(lastRefresh)}</span>
            )}
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <Button variant="ghost" size="sm" onClick={toggleAll} disabled={accounts.length === 0}>
              {allSelected ? '取消全选' : '全选'}
            </Button>
            <Button variant="danger" size="sm" onClick={() => void deleteSelected()} disabled={selectedVisibleCount === 0 || loading}>
              <Trash2 className="h-3.5 w-3.5" />
              删除选中({selectedVisibleCount})
            </Button>
            <Button variant="secondary" size="sm" onClick={() => void deleteUsed()} disabled={summary.used === 0 || loading}>
              清理已用
            </Button>
            <Button variant="secondary" size="sm" onClick={() => void doReload()} disabled={loading}>
              <RefreshCcw className={cn('h-3.5 w-3.5', loading && 'animate-spin')} />
              刷新
            </Button>
          </div>
        </div>
      </div>

      {error && <div className="rounded-2xl border border-danger/35 bg-danger/8 p-4 text-sm text-danger">{error}</div>}

      {accounts.length === 0 ? (
        <div className="rounded-2xl border border-dashed border-border p-12 text-center text-muted-foreground">
          还没有 Outlook 邮箱账号。先在上方批量导入。
        </div>
      ) : (
        <div className="grid gap-4 md:grid-cols-2 xl:grid-cols-3">
          {accounts.map((account) => (
            <OutlookAccountCard
              key={account.id}
              account={account}
              checked={selected.has(account.id)}
              busy={busyId === account.id}
              onToggle={() => toggle(account.id)}
              onVerify={() => void verifyAccount(account.id)}
              onCode={() => void getCode(account.id)}
              onToggleEnabled={() => runAccountAction(account.id, () => patch(account.id, { enabled: !account.enabled }), '账号状态已更新')}
              onToggleUsed={() => runAccountAction(account.id, () => patch(account.id, { used: !account.used }), '使用状态已更新')}
              onDelete={() => runAccountAction(account.id, () => deleteOne(account.id), '账号已删除')}
            />
          ))}
        </div>
      )}

      {selectedAccounts.length > 0 && (
        <div className="rounded-2xl border border-border bg-muted/45 p-3 text-xs text-muted-foreground">
          已选中 {selectedAccounts.length} 个邮箱账号。
        </div>
      )}
    </div>
  );
}

function OutlookAccountCard({
  account,
  checked,
  busy,
  onToggle,
  onVerify,
  onCode,
  onToggleEnabled,
  onToggleUsed,
  onDelete
}: {
  account: OutlookAccountSafe;
  checked: boolean;
  busy: boolean;
  onToggle(): void;
  onVerify(): void;
  onCode(): void;
  onToggleEnabled(): void;
  onToggleUsed(): void;
  onDelete(): void;
}) {
  const statusTone =
    account.status === 'authorized'
      ? 'status-pill-ok'
      : account.status === 'error'
        ? 'status-pill-danger'
        : 'status-pill-idle';

  return (
    <div className={cn('rounded-[1.15rem] border bg-card/90 p-4', checked ? 'border-primary bg-primary/5' : 'border-border')}>
      <div className="flex items-start gap-3">
        <input
          type="checkbox"
          checked={checked}
          onChange={onToggle}
          className="mt-1 h-4 w-4 shrink-0 accent-[hsl(var(--primary))]"
        />
        <div className="min-w-0 flex-1">
          <div className="break-all font-mono text-sm font-semibold leading-5">{account.email}</div>
          <div className="mt-1 flex flex-wrap gap-2">
            <span className={cn('status-pill', statusTone)}>{statusLabel(account.status)}</span>
            <span className={cn('status-pill', account.enabled ? 'status-pill-ok' : 'status-pill-idle')}>
              {account.enabled ? '启用' : '停用'}
            </span>
            <span className={cn('status-pill', account.used ? 'status-pill-warn' : 'status-pill-idle')}>
              {account.used ? '已用' : '未用'}
            </span>
          </div>
        </div>
      </div>

      <div className="mt-4 space-y-2 rounded-xl border border-border/80 bg-muted/40 px-3 py-2 text-xs">
        <InfoRow label="client_id" value={account.clientId} />
        <InfoRow label="refresh_token" value={account.hasRefreshToken ? '已保存（隐藏）' : '未保存'} />
        <InfoRow label="最后授权" value={fmtBeijing(account.lastAuthAt)} />
        <InfoRow label="最后使用" value={fmtBeijing(account.lastUsedAt)} />
      </div>

      {account.lastError && (
        <div className="mt-3 rounded-xl border border-danger/25 bg-danger/8 p-3 text-xs leading-5 text-danger">
          {account.lastError}
        </div>
      )}

      <div className="mt-4 flex flex-wrap gap-2">
        <Button size="sm" onClick={onVerify} disabled={busy}>
          <SearchCheck className={cn('h-3.5 w-3.5', busy && 'animate-pulse')} />
          验证
        </Button>
        <Button variant="secondary" size="sm" onClick={onCode} disabled={busy}>
          取码
        </Button>
        <Button variant="secondary" size="sm" onClick={onToggleEnabled} disabled={busy}>
          {account.enabled ? '停用' : '启用'}
        </Button>
        <Button variant="secondary" size="sm" onClick={onToggleUsed} disabled={busy}>
          {account.used ? '设未用' : '设已用'}
        </Button>
        <Button variant="danger" size="sm" onClick={onDelete} disabled={busy}>
          <Trash2 className="h-3.5 w-3.5" />
          删除
        </Button>
      </div>
    </div>
  );
}

function InfoRow({ label, value }: { label: string; value: string }) {
  return (
    <div className="flex items-start justify-between gap-3">
      <span className="field-label shrink-0">{label}</span>
      <span className="min-w-0 break-all text-right font-mono text-muted-foreground">{value || '--'}</span>
    </div>
  );
}

function PoolMetric({
  label,
  value,
  note,
  Icon
}: {
  label: string;
  value: string;
  note: string;
  Icon: typeof Mail;
}) {
  return (
    <div className="metric-panel">
      <div className="flex items-center justify-between gap-3">
        <div className="metric-kicker">{label}</div>
        <Icon className="h-4 w-4 text-muted-foreground" />
      </div>
      <div className="metric-value">{value}</div>
      <div className="metric-note break-all">{note}</div>
    </div>
  );
}
