import { create } from 'zustand';
import type {
  OutlookAccountInput,
  OutlookAccountPatchInput,
  OutlookAccountSafe,
  OutlookLatestCodeResult,
  OutlookPoolSummary
} from '@shared/ipc';

const EMPTY_SUMMARY: OutlookPoolSummary = {
  total: 0,
  available: 0,
  used: 0,
  disabled: 0,
  error: 0,
  authorized: 0,
  pending: 0
};

interface OutlookAccountsState {
  accounts: OutlookAccountSafe[];
  summary: OutlookPoolSummary;
  poolPath: string;
  loading: boolean;
  error: string;
  lastCode: OutlookLatestCodeResult | null;
  reload(): Promise<void>;
  importText(text: string): Promise<{ imported: number; updated: number; skipped: number; errors: string[] }>;
  upsert(input: OutlookAccountInput): Promise<void>;
  patch(id: string, input: OutlookAccountPatchInput): Promise<void>;
  deleteOne(id: string): Promise<void>;
  deleteBulk(input: { mode: 'used' | 'all' | 'ids'; ids?: string[] }): Promise<void>;
  verify(id: string): Promise<{ ok: boolean; message: string; error?: string }>;
  latestCode(id: string): Promise<OutlookLatestCodeResult>;
}

function messageOf(error: unknown): string {
  return error instanceof Error ? error.message : String(error || '未知错误');
}

function applyList(
  result: { accounts: OutlookAccountSafe[]; summary: OutlookPoolSummary; poolPath: string },
  error = ''
) {
  return {
    accounts: result.accounts,
    summary: result.summary,
    poolPath: result.poolPath,
    loading: false,
    error
  };
}

function replaceAccount(accounts: OutlookAccountSafe[], next: OutlookAccountSafe): OutlookAccountSafe[] {
  return accounts.map((account) => (account.id === next.id ? next : account));
}

function summarize(accounts: OutlookAccountSafe[]): OutlookPoolSummary {
  return accounts.reduce<OutlookPoolSummary>(
    (acc, account) => ({
      total: acc.total + 1,
      available:
        acc.available +
        (account.enabled && !account.used && account.hasRefreshToken && account.status !== 'error' ? 1 : 0),
      used: acc.used + (account.used ? 1 : 0),
      disabled: acc.disabled + (!account.enabled ? 1 : 0),
      error: acc.error + (account.status === 'error' ? 1 : 0),
      authorized: acc.authorized + (account.status === 'authorized' ? 1 : 0),
      pending: acc.pending + (account.status === 'pending' ? 1 : 0)
    }),
    EMPTY_SUMMARY
  );
}

export const useOutlookAccountsStore = create<OutlookAccountsState>((set) => ({
  accounts: [],
  summary: EMPTY_SUMMARY,
  poolPath: '',
  loading: false,
  error: '',
  lastCode: null,
  reload: async () => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.listOutlookAccounts();
      set(applyList(result));
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  },
  importText: async (text) => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.importOutlookAccounts(text);
      set(applyList(result));
      return {
        imported: result.imported,
        updated: result.updated,
        skipped: result.skipped,
        errors: result.errors
      };
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  },
  upsert: async (input) => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.upsertOutlookAccount(input);
      set(applyList(result));
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  },
  patch: async (id, input) => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.patchOutlookAccount(id, input);
      set(applyList(result));
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  },
  deleteOne: async (id) => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.deleteOutlookAccount(id);
      set(applyList(result));
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  },
  deleteBulk: async (input) => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.deleteOutlookAccounts(input);
      set(applyList(result));
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  },
  verify: async (id) => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.verifyOutlookAccount(id);
      set((state) => {
        const accounts = replaceAccount(state.accounts, result.account);
        return {
          accounts,
          summary: summarize(accounts),
          loading: false,
          error: result.ok ? '' : result.error || result.message
        };
      });
      return { ok: result.ok, message: result.message, error: result.error };
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  },
  latestCode: async (id) => {
    set({ loading: true, error: '' });
    try {
      const result = await window.api.getOutlookLatestCode(id);
      set((state) => {
        const accounts = replaceAccount(state.accounts, result.account);
        return {
          accounts,
          summary: summarize(accounts),
          loading: false,
          error: result.ok ? '' : result.error || '未找到验证码',
          lastCode: result
        };
      });
      return result;
    } catch (error) {
      set({ loading: false, error: messageOf(error) });
      throw error;
    }
  }
}));
