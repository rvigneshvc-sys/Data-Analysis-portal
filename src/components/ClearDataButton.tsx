import { useState } from 'react';
import { useMutation, useQueryClient } from '@tanstack/react-query';
import { Trash2 } from 'lucide-react';
import { clearAllDatasets } from '../lib/apiClient';
import { duckDbEngine } from '../lib/duckdbEngine';
import { clearAllLocalFileHandles } from '../lib/liveXlsxManager';
import { useAnalyticsStore } from '../store/useAnalyticsStore';

interface ClearDataButtonProps {
  label?: string;
  compact?: boolean;
  onCleared?: () => void;
}

export function ClearDataButton({ label = 'Clear Data', compact = false, onCleared }: ClearDataButtonProps) {
  const queryClient = useQueryClient();
  const user = useAnalyticsStore((s) => s.user);
  const clearWorkspaceState = useAnalyticsStore((s) => s.clearWorkspaceState);
  const [confirming, setConfirming] = useState(false);

  const clearMutation = useMutation({
    mutationFn: async () => {
      const res = await clearAllDatasets();
      await duckDbEngine.clearTable();
      clearAllLocalFileHandles();
      clearWorkspaceState();
      return res;
    },
    onSuccess: () => {
      setConfirming(false);
      queryClient.invalidateQueries();
      onCleared?.();
    },
  });

  if (user?.role === 'Viewer') return null;

  if (confirming) {
    return (
      <div className="flex items-center gap-1.5">
        <button
          type="button"
          disabled={clearMutation.isPending}
          onClick={() => clearMutation.mutate()}
          className={`flex items-center gap-1 whitespace-nowrap bg-rose-600 font-medium text-white hover:bg-rose-700 disabled:opacity-50 ${
            compact ? 'h-8 px-2.5 text-[11px]' : 'h-9 px-3 text-xs'
          }`}
        >
          <Trash2 className="h-3.5 w-3.5" />
          <span>{clearMutation.isPending ? 'Clearing...' : 'Confirm Delete All'}</span>
        </button>
        <button
          type="button"
          disabled={clearMutation.isPending}
          onClick={() => setConfirming(false)}
          className={`whitespace-nowrap border border-slate-200 bg-white font-medium text-slate-600 hover:bg-slate-50 dark:border-slate-700 dark:bg-slate-900 dark:text-slate-300 dark:hover:bg-slate-800 ${
            compact ? 'h-8 px-2.5 text-[11px]' : 'h-9 px-3 text-xs'
          }`}
        >
          Cancel
        </button>
      </div>
    );
  }

  return (
    <button
      type="button"
      onClick={() => setConfirming(true)}
      className={`flex items-center gap-1.5 whitespace-nowrap border border-rose-200 bg-white font-medium text-rose-700 hover:bg-rose-50 dark:border-rose-900/70 dark:bg-slate-900 dark:text-rose-400 dark:hover:bg-rose-950/30 ${
        compact ? 'h-8 px-2.5 text-[11px]' : 'h-9 px-3 text-xs'
      }`}
    >
      <Trash2 className="h-3.5 w-3.5" />
      <span>{label}</span>
    </button>
  );
}
