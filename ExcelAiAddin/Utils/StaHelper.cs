using System;
using System.Threading;
using System.Windows.Forms;

namespace ExcelAiAddin.Utils
{
    public static class StaHelper
    {
        private static SynchronizationContext _syncContext;

        public static void Initialize()
        {
            _syncContext = SynchronizationContext.Current
                ?? new WindowsFormsSynchronizationContext();
        }

        public static void Invoke(Action action)
        {
            if (_syncContext == null)
            {
                action();
                return;
            }
            _syncContext.Send(_ => action(), null);
        }

        public static T Invoke<T>(Func<T> func)
        {
            T result = default;
            if (_syncContext == null)
                return func();
            _syncContext.Send(_ => { result = func(); }, null);
            return result;
        }
    }
}
