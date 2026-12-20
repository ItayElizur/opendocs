using System;
using System.Runtime.InteropServices;

namespace OfficeAi.Shared
{
    public static class ComIdentity
    {
        // True when both RCWs wrap the same COM object (RCW reference equality is not reliable
        // across calls). A dead/closed object throws on QueryInterface or is treated as not-same.
        public static bool Same(object a, object b)
        {
            IntPtr pa = IntPtr.Zero, pb = IntPtr.Zero;
            try
            {
                pa = Marshal.GetIUnknownForObject(a);
                pb = Marshal.GetIUnknownForObject(b);
                return pa == pb;
            }
            catch { return false; }
            finally
            {
                if (pa != IntPtr.Zero) Marshal.Release(pa);
                if (pb != IntPtr.Zero) Marshal.Release(pb);
            }
        }
    }
}
