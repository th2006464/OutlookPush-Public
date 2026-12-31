using System;
using System.Threading;

namespace OutlookPush.Configuration
{
    /// <summary>Controls only PushPlus delivery. Outlook monitoring/dedupe and the
    /// paired Mail API continue independently, including while notifications are paused.</summary>
    internal sealed class PushDeliveryGate : IDisposable
    {
        private readonly object _sync = new object();
        private AppConfig _current;
        private CancellationTokenSource _session = new CancellationTokenSource();
        private bool _disposed;

        public PushDeliveryGate(AppConfig current)
        {
            _current = current ?? throw new ArgumentNullException(nameof(current));
        }

        public AppConfig Apply(AppConfig candidate, DateTime utcNow)
        {
            lock (_sync)
            {
                if (_disposed) throw new ObjectDisposedException(nameof(PushDeliveryGate));
                var updated = candidate.Clone();
                updated.PreservePushBoundary(_current, utcNow);
                if (updated.PushEnabled != _current.PushEnabled)
                {
                    var previous = _session;
                    _session = new CancellationTokenSource();
                    // Already accepted delivery cannot be recalled, but stop queued work
                    // and any in-progress HTTP retries. Do not dispose a source still in
                    // use by worker tasks; GC collects it once those tasks release tokens.
                    previous.Cancel();
                }
                _current = updated;
                return updated;
            }
        }

        // Persist the exact boundary before publishing the changed state.
        // A failed write leaves current state and cancellation untouched.
        public bool TryApplyPushState(bool desired,DateTime utcNow,Func<AppConfig,bool> persist,out AppConfig active)
        {
            lock(_sync)
            {
                active=_current;
                if(_disposed)return false;
                var candidate=_current.Clone();
                candidate.PushEnabled=desired;
                candidate.PreservePushBoundary(_current,utcNow);
                if(!persist(candidate))return false;
                active=Apply(candidate,utcNow);
                return true;
            }
        }

        public bool TryAcquire(DateTime? receivedTime, out AppConfig settings,
            out CancellationToken cancellationToken)
        {
            lock (_sync)
            {
                cancellationToken = CancellationToken.None;
                settings = null;
                if (_disposed || !_current.PushEnabled ||
                    (receivedTime.HasValue && !_current.IsAfterPushResume(receivedTime.Value)))
                    return false;
                settings = _current;
                cancellationToken = _session.Token;
                return true;
            }
        }

        public void Dispose()
        {
            lock (_sync)
            {
                if (_disposed) return;
                _disposed = true;
                _session.Cancel();
            }
        }
    }
}
