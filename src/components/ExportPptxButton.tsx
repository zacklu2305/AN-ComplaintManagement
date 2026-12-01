import { useState } from 'react';
import { Download } from 'lucide-react';
import {
  PPTX_EXPORT_ENABLED,
  exportDashboardToPptx,
  type ExportDashboardPptxParams,
} from '../utils/pptxExport';

export type ExportPptxButtonProps = ExportDashboardPptxParams & {
  externalWarning?: string | null;
};

export function ExportPptxButton(props: ExportPptxButtonProps) {
  const [exporting, setExporting] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  if (!PPTX_EXPORT_ENABLED) {
    return null;
  }

  const handleClick = async () => {
    if (exporting) return;
    setExporting(true);
    setErrorMsg(null);
    try {
      const result = await exportDashboardToPptx(props);
      if (result?.warning) {
        setErrorMsg(result.warning);
      }
    } catch (err) {
      const reason =
        err instanceof Error && err.message.trim()
          ? err.message.trim()
          : 'Export failed. Please try again.';
      setErrorMsg(reason);
    } finally {
      setExporting(false);
    }
  };

  const displayedWarning = errorMsg || props.externalWarning || null;

  return (
    <div className="flex justify-end">
      <div className="glass-translate-wrap">
        {displayedWarning && (
          <span role="alert" className="text-[12px] text-[#ff3b30]">
            {displayedWarning}
          </span>
        )}
        <button
          type="button"
          disabled={exporting}
          onClick={() => void handleClick()}
          className="glass-translate-btn gap-1.5 disabled:opacity-50"
        >
          <Download className="h-3.5 w-3.5" />
          {exporting ? 'Exporting...' : 'Export PPTX'}
        </button>
      </div>
    </div>
  );
}
