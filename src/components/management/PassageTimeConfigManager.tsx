import React, { useEffect, useMemo, useState } from 'react';
import { PassageReadRecord, PassageTimeConfig } from '../../types/deer';
import { computePassageStats } from '../../utils/passageStats';
import {
  ArrowRightLeft,
  Clock,
  Monitor,
} from 'lucide-react';

interface PassageTimeConfigManagerProps {
  passageConfig: PassageTimeConfig;
  passageLogs: PassageReadRecord[];
  onUpdatePassageConfig: (next: PassageTimeConfig) => void;
  onSimulatePassageRead?: (period: 'morning' | 'evening', duplicate?: boolean) => void;
  onGoToCockpit: () => void;
}

export const PassageTimeConfigManager: React.FC<PassageTimeConfigManagerProps> = ({
  passageConfig,
  passageLogs,
  onUpdatePassageConfig,
  onGoToCockpit,
}) => {
  const [draftPassage, setDraftPassage] = useState<PassageTimeConfig>(passageConfig);

  useEffect(() => {
    setDraftPassage(passageConfig);
  }, [passageConfig]);

  const passageStats = useMemo(
    () => computePassageStats(passageLogs, passageConfig),
    [passageLogs, passageConfig]
  );

  const handleSavePassageConfig = (e: React.FormEvent) => {
    e.preventDefault();
    onUpdatePassageConfig(draftPassage);
  };

  return (
    <div className="space-y-4">

      <div className="bg-white rounded-xl border border-[#d6e4db] p-5 shadow-xs space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3 pb-3 border-b border-slate-100">
          <div>
            <h3 className="text-sm font-bold text-slate-900 flex items-center gap-2">
              <ArrowRightLeft className="w-4 h-4 text-emerald-700" />
              通道识别器 · 外出 / 回栏统计时间段与去重配置
            </h3>
          </div>
          <button
            onClick={onGoToCockpit}
            className="px-3.5 py-2 bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg text-xs font-semibold flex items-center gap-1.5 cursor-pointer whitespace-nowrap"
          >
            <Monitor className="w-3.5 h-3.5" />
            <span>前往大屏核验统计</span>
          </button>
        </div>

        <form onSubmit={handleSavePassageConfig} className="space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4 items-stretch">
          <div className="bg-[#f6faf7] border border-[#d6e4db] rounded-xl p-4 space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                <Clock className="w-3.5 h-3.5 text-cyan-700" />
                A. 早上外出统计时段
              </span>
              <span className="text-[11px] font-mono text-cyan-700">默认 08:00 - 09:00</span>
            </div>

            <div className="grid grid-cols-2 gap-3 text-xs">
              <div>
                <label className="block text-slate-600 mb-1">开始时间</label>
                <input
                  type="time"
                  value={draftPassage.morningStart}
                  onChange={(e) => setDraftPassage({ ...draftPassage, morningStart: e.target.value })}
                  className="w-full bg-white border border-[#d6e4db] rounded-lg px-2.5 py-1.5 font-mono text-slate-800 focus:border-emerald-600 focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">结束时间</label>
                <input
                  type="time"
                  value={draftPassage.morningEnd}
                  onChange={(e) => setDraftPassage({ ...draftPassage, morningEnd: e.target.value })}
                  className="w-full bg-white border border-[#d6e4db] rounded-lg px-2.5 py-1.5 font-mono text-slate-800 focus:border-emerald-600 focus:outline-none"
                />
              </div>
            </div>

            <div className="pt-2 border-t border-[#e2ede6] flex items-center justify-between text-xs">
              <span className="text-slate-600">
                原始读卡 <strong className="font-mono text-slate-900 tabular-nums">{passageStats.morningRawCount}</strong> 次
              </span>
              <span className="text-cyan-800 font-semibold">
                去重外出 <strong className="font-mono text-base tabular-nums">{passageStats.morningUniqueCount}</strong> 头
              </span>
            </div>
          </div>

          <div className="bg-[#f6faf7] border border-[#d6e4db] rounded-xl p-4 space-y-3">
            <div className="flex items-center justify-between">
              <span className="text-xs font-bold text-slate-900 flex items-center gap-1.5">
                <Clock className="w-3.5 h-3.5 text-emerald-700" />
                B. 傍晚回栏统计时段
              </span>
              <span className="text-[11px] font-mono text-emerald-700">默认 17:00 - 18:00</span>
            </div>

            <div className="grid grid-cols-2 gap-3 text-xs">
              <div>
                <label className="block text-slate-600 mb-1">开始时间</label>
                <input
                  type="time"
                  value={draftPassage.eveningStart}
                  onChange={(e) => setDraftPassage({ ...draftPassage, eveningStart: e.target.value })}
                  className="w-full bg-white border border-[#d6e4db] rounded-lg px-2.5 py-1.5 font-mono text-slate-800 focus:border-emerald-600 focus:outline-none"
                />
              </div>
              <div>
                <label className="block text-slate-600 mb-1">结束时间</label>
                <input
                  type="time"
                  value={draftPassage.eveningEnd}
                  onChange={(e) => setDraftPassage({ ...draftPassage, eveningEnd: e.target.value })}
                  className="w-full bg-white border border-[#d6e4db] rounded-lg px-2.5 py-1.5 font-mono text-slate-800 focus:border-emerald-600 focus:outline-none"
                />
              </div>
            </div>

            <div className="pt-2 border-t border-[#e2ede6] flex items-center justify-between text-xs">
              <span className="text-slate-600">
                原始读卡 <strong className="font-mono text-slate-900 tabular-nums">{passageStats.eveningRawCount}</strong> 次
              </span>
              <span className="text-emerald-800 font-semibold">
                去重回栏 <strong className="font-mono text-base tabular-nums">{passageStats.eveningUniqueCount}</strong> 头
              </span>
            </div>
          </div>

          </div>

          <div className="flex justify-end">
            <button
              type="submit"
              className="px-5 py-2 bg-emerald-700 hover:bg-emerald-800 text-white rounded-lg text-xs font-bold cursor-pointer transition-colors"
            >
              保存时间段配置并同步大屏
            </button>
          </div>
        </form>
      </div>
    </div>
  );
};
