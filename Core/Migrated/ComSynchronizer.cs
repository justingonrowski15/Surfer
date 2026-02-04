
using System;
using System.Data;
using System.Threading;
using Microsoft.Data.SqlClient;

namespace Surfer.Core.LegacyLogic
{
    public static class ModComSynchronizer
    {
        private static readonly object _syncLock = new object();
        private static Timer _syncTimer;
        private static bool _isSynchronizing = false;

        public static void InitializeSynchronizer()
        {
            // Inicializálja a szinkronizáló időzítőt
            if (_syncTimer == null)
            {
                _syncTimer = new Timer(SyncCallback, null, TimeSpan.Zero, TimeSpan.FromMinutes(5));
            }
        }

        public static void DisposeSynchronizer()
        {
            _syncTimer?.Dispose();
            _syncTimer = null;
        }

        private static void SyncCallback(object state)
        {
            if (!_isSynchronizing)
            {
                lock (_syncLock)
                {
                    if (!_isSynchronizing)
                    {
                        _isSynchronizing = true;
                        try
                        {
                            PerformSynchronization();
                        }
                        finally
                        {
                            _isSynchronizing = false;
                        }
                    }
                }
            }
        }

        private static void PerformSynchronization()
        {
            // COM objektumok szinkronizálása az adatbázissal
        }

        public static bool IsSynchronizing()
        {
            return _isSynchronizing;
        }

        public static void ForceSynchronization()
        {
            lock (_syncLock)
            {
                if (!_isSynchronizing)
                {
                    _isSynchronizing = true;
                    try
                    {
                        PerformSynchronization();
                    }
                    finally
                    {
                        _isSynchronizing = false;
                    }
                }
            }
        }
    }
}

