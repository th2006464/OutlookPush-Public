using System;
using System.Collections.Generic;
using OutlookPush.Configuration;

namespace OutlookPush.Services
{
    /// <summary>
    /// 基于邮件 EntryID 的轻量去重。
    /// 内存里保留最近若干条（快速判断），同时节流持久化到 state.json，
    /// 用于在程序重启 / Outlook 重连后避免重复推送。
    /// 不引入任何数据库。
    /// </summary>
    public sealed class DeduplicationService
    {
        private const int MaxMemoryItems = 500;
        private const int MaxPersistedItems = 200;
        private static readonly TimeSpan SaveThrottle = TimeSpan.FromSeconds(30);

        private readonly object _sync = new object();
        private readonly LinkedList<string> _order = new LinkedList<string>();
        private readonly HashSet<string> _set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private bool _dirty;
        private DateTime _lastSaveUtc = DateTime.MinValue;
        private bool _flushPending;

        /// <summary>是否已完成首次基线初始化。未初始化时补查只做记录、不推送。</summary>
        public bool Initialized { get; private set; }

        private DateTime _lastMailTime = DateTime.MinValue;

        /// <summary>最后一次收到邮件的时间。更新后会标记为待持久化。</summary>
        public DateTime LastMailTime
        {
            get { lock (_sync) return _lastMailTime; }
            set
            {
                lock (_sync)
                {
                    if (value <= _lastMailTime) return;
                    _lastMailTime = value;
                    _dirty = true;
                }
            }
        }

        public static DeduplicationService Load()
        {
            var svc = new DeduplicationService();
            try
            {
                var st = ConfigManager.LoadState();
                svc.Initialized = st.Initialized;
                DateTime parsed;
                if (DateTime.TryParse(st.LastMailTime, out parsed)) svc.LastMailTime = parsed;

                if (st.RecentEntryIds != null)
                {
                    // state.json 里新的在前，这里倒序插入以保持 _order 头部是最新
                    for (int i = st.RecentEntryIds.Length - 1; i >= 0; i--)
                        svc.AddNoPersist(st.RecentEntryIds[i]);
                }
            }
            catch (Exception ex)
            {
                LogService.Warn("加载去重记录失败：" + ex.Message);
            }
            return svc;
        }

        /// <summary>该邮件是否已经处理过。EntryID 为空时无法判重，一律视为未处理。</summary>
        public bool IsDuplicate(string entryId)
        {
            if (string.IsNullOrEmpty(entryId)) return false;
            lock (_sync) return _set.Contains(entryId);
        }

        /// <summary>登记为已处理。会自动节流写盘。</summary>
        public void MarkProcessed(string entryId)
        {
            if (string.IsNullOrEmpty(entryId)) return;

            lock (_sync)
            {
                if (!_set.Add(entryId)) return;
                _order.AddFirst(entryId);
                while (_order.Count > MaxMemoryItems)
                {
                    var last = _order.Last;
                    if (last == null) break;
                    _set.Remove(last.Value);
                    _order.RemoveLast();
                }
                _dirty = true;
            }

            MaybeSaveThrottled();
        }

        /// <summary>立即写盘（退出前调用）。</summary>
        public void Flush()
        {
            Save(true);
        }

        private void MaybeSaveThrottled()
        {
            lock (_sync)
            {
                if (!_dirty) return;

                var now = DateTime.UtcNow;
                if (_lastSaveUtc == DateTime.MinValue)
                {
                    _lastSaveUtc = now;
                    _flushPending = true;
                    return; // 首次改动只打标记，避免连收多封时反复写盘
                }

                if (now - _lastSaveUtc < SaveThrottle)
                {
                    _flushPending = true;
                    return;
                }
            }

            Save(false);
        }

        /// <summary>
        /// 由外部定时器调用：把节流期间累积的改动落盘，保证最多延迟一个节流周期。
        /// </summary>
        public void TickFlush()
        {
            lock (_sync)
            {
                if (!_flushPending) return;
            }
            Save(false);
        }

        public void MarkInitialized()
        {
            Initialized = true;
            Save(true);
        }

        private void AddNoPersist(string entryId)
        {
            if (string.IsNullOrEmpty(entryId)) return;
            lock (_sync)
            {
                if (!_set.Add(entryId)) return;
                _order.AddFirst(entryId);
            }
        }

        private void Save(bool force)
        {
            string[] snapshot;
            lock (_sync)
            {
                // dirty（有新增/时间更新）或 flushPending（节流期间累积）任一成立就落盘
                if (!force && !_dirty && !_flushPending) return;

                int take = Math.Min(_order.Count, MaxPersistedItems);
                snapshot = new string[take];
                var node = _order.First;
                for (int i = 0; i < take && node != null; i++, node = node.Next)
                    snapshot[i] = node.Value;

                _dirty = false;
                _flushPending = false;
                _lastSaveUtc = DateTime.UtcNow;
            }

            try
            {
                ConfigManager.SaveState(new PersistedState
                {
                    RecentEntryIds = snapshot,
                    Initialized = Initialized,
                    LastMailTime = LastMailTime == DateTime.MinValue
                        ? string.Empty
                        : LastMailTime.ToString("yyyy-MM-dd HH:mm:ss")
                });
            }
            catch (Exception ex)
            {
                LogService.Error("持久化去重记录失败。", ex);
            }
        }
    }
}
