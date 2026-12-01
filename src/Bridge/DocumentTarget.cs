using System;
using System.Runtime.InteropServices;

namespace AgentOffice.Bridge
{
    // Created and checked on the Office UI thread. Keep the original COM
    // objects alive for this run; names and paths are not stable identities.
    internal sealed class DocumentTarget
    {
        public string Name { get; private set; }
        private readonly Func<bool> _isCurrent;

        private readonly Action<BridgeRequest> _validateContext;

        internal DocumentTarget(string name, Func<bool> isCurrent, Action<BridgeRequest> validateContext = null)
        {
            Name = name;
            _isCurrent = isCurrent;
            _validateContext = validateContext;
        }

        internal void Validate(BridgeRequest request = null)
        {
            try
            {
                if (_isCurrent())
                {
                    if (request != null) _validateContext?.Invoke(request);
                    return;
                }
            }
            catch (COMException) { }
            catch (InvalidComObjectException) { }
            throw new BridgeException("DOCUMENT_CHANGED",
                "The active document changed or was closed. No action was taken. " +
                "Return to '" + Name + "' and send a new request.");
        }

        internal static bool SameObject(object expected, object actual)
        {
            if (expected == null || actual == null) return false;
            if (ReferenceEquals(expected, actual)) return true;
            if (!Marshal.IsComObject(expected) || !Marshal.IsComObject(actual)) return false;
            IntPtr left = IntPtr.Zero, right = IntPtr.Zero;
            try
            {
                left = Marshal.GetIUnknownForObject(expected);
                right = Marshal.GetIUnknownForObject(actual);
                return left == right;
            }
            finally
            {
                if (left != IntPtr.Zero) Marshal.Release(left);
                if (right != IntPtr.Zero) Marshal.Release(right);
            }
        }
    }
}
