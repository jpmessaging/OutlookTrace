<#
.NOTES
Copyright (c) 2021 Ryusuke Fujita

This software is released under the MIT License.
http://opensource.org/licenses/mit-license.php

Permission is hereby granted, free of charge, to any person obtaining a copy of this software and associated documentation files (the "Software"), to deal in the Software without restriction, including without limitation the rights to use, copy, modify, merge, publish, distribute, sublicense, and/or sell copies of the Software, and to permit persons to whom the Software is furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE SOFTWARE.
#>

$Version = 'v2026-12-12'
#Requires -Version 3.0

<#
Note on logman provider file:
- A line beginning with either ';', '#', or '*' is skipped.
- If a line starts with '-', the provider will be removed (if previously added)
- If a line includes "<provider>" (with double-quotations), then anything before the first " will be skipped.
  e.g. In the following line, "foo bar " part will be skipped.
  foo bar "{9efff48f-728d-45a1-8001-536349a2db37}" 0xFFFFFFFFFFFFFFFF 64
- A line is tokenized by a space or horizontal tab (\t).
- At most 3 tokens are extracted (provider, flags, level). Anything after is ignored.
#>
# Outlook's ETW providers
$Outlook2016Providers = @'
; Outlook 2016
{9efff48f-728d-45a1-8001-536349a2db37} 0xFFFFFFFFFFFFFFFF 64
{f50d9315-e17e-43c1-8370-3edf6cc057be} 0xFFFFFFFFFFFFFFFF 64
{02fd33df-f746-4a10-93a0-2bc6273bc8e4} 0x00000015         64
{b866d7ae-7c99-4c20-aa98-278fc044fb98} 0xFFFFFFFFFFFFFFFF 64
{35150b03-b441-412b-ace4-291895289743} 0xFFFFFFFFFFFFFFFF 64
{d6dd4818-7123-4abb-ad96-b044c1387b49} 0xFFFFFFFFFFFFFFFF 64
{5457acd3-0d66-4e53-b9e0-3be59f8b9f9d} 0xFFFFFFFFFFFFFFFF 64
{02cac15f-d4be-400e-9127-d54982aa4ae9} 0xFFFFFFFFFFFFFFFF 64
{d8d0510d-3f14-4da9-a096-b9c7ad386da0} 0xFFFFFFFFFFFFFFFF 64
{aa8fa310-0939-4ce3-b9bb-ae05b2695110} 0xFFFFFFFFFFFFFFFF 64
{31c1f514-1937-40ce-b0bf-2db7cb1b6a17} 0xFFFFFFFFFFFFFFFF 64
{6b6b571b-f4e3-4fbb-a83f-0790d11d19ab} 0xFFFFFFFFFFFFFFFF 64
{c911b508-e06d-4f76-8835-ea1b78e2f66d} 0xFFFFFFFFFFFFFFFF 64
{f762ce39-ac6c-4e1c-b55f-0e11586e6d07} 0xFFFFFFFFFFFFFFFF 64
{691e1c12-2693-4d4a-852c-7478657bbe6e} 0xFFFFFFFFFFFFFFFF 64
{081f51e8-2528-44af-ad0b-6e2e5c7242ad} 0xFFFFFFFFFFFFFFFF 64
{284b8d30-4aa6-4a0f-9143-ce2e8e1f10f0} 0xFFFFFFFFFFFFFFFF 64
{265f23e0-615d-4082-8e17-ddcd7e6f7eb4} 0xFFFFFFFFFFFFFFFF 64
{11adbd74-7df2-4e8e-802b-b3bcbfd04a78} 0xFFFFFFFFFFFFFFFF 64
{287bf315-5a11-4b2f-b069-b761ade25a49} 0xFFFFFFFFFFFFF7FF 64
{0dae1c38-7bfb-4960-8ea5-54139b54b751} 0xFFFFFFFFFFFFFFFF 64
{13967ee5-6b23-4bcd-a496-1d788449a8cf} 0xFFFFFFFFFFFFFFFF 64
{31b56255-5883-4f3e-8350-d7d6d88a4908} 0xFFFFFFFFFFFFFFFF 64
{059b2f1f-fc6d-4236-8c06-4357a91b17a1} 0xFFFFFFFFFFFFFFFF 64
{ad58872e-4df6-4b26-9841-5d7887a1c7a5} 0xFFFFFFFFFFFFFFFF 64
{03b1de06-84f4-4fa7-ba4c-cc1b82b56004} 0xFFFFFFFFFFFFFFFF 64
{daf0b914-9c1c-450a-81b2-fea7244f6ffa} 0xFFFFFFFFFFFFFFFF 64
{bb00e856-a12f-4ab7-b2c8-4e80caea5b07} 0xFFFFFFFFFFFFFFFF 64
{a1b69d49-2195-4f59-9d33-bdf30c0fe473} 0xFFFFFFFFFFFFFFFF 64
{b4f150b4-67db-4742-8846-2cd7b16ee60e} 0xFFFFFFFFFFFFFFFF 64
{8736922d-e8b2-47eb-8564-23e77e728cf3} 0x00000414         64
'@

$Outlook2013Providers = @'
; Outlook 2013
{284b8d30-4aa6-4a0f-9143-ce2e8e1f10f0} 0xFFFFFFFFFFFFFFFF 64
{02cac15f-d4be-400e-9127-d54982aa4ae9} 0xFFFFFFFFFFFFFFFF 64
{aa8fa310-0939-4ce3-b9bb-ae05b2695110} 0xFFFFFFFFFFFFFFFF 64
{6b6b571b-f4e3-4fbb-a83f-0790d11d19ab} 0xFFFFFFFFFFFFFFFF 64
{c911b508-e06d-4f76-8835-ea1b78e2f66d} 0xFFFFFFFFFFFFFFFF 64
{f762ce39-ac6c-4e1c-b55f-0e11586e6d07} 0xFFFFFFFFFFFFFFFF 64
{691e1c12-2693-4d4a-852c-7478657bbe6e} 0xFFFFFFFFFFFFFFFF 64
{11adbd74-7df2-4e8e-802b-b3bcbfd04a78} 0xFFFFFFFFFFFFFFFF 64
{287bf315-5a11-4b2f-b069-b761ade25a49} 0xFFFFFFFFFFFFFFFF 64
{265f23e0-615d-4082-8e17-ddcd7e6f7eb4} 0xFFFFFFFFFFFFFFFF 64
{31c1f514-1937-40ce-b0bf-2db7cb1b6a17} 0xFFFFFFFFFFFFFFFF 64
{d8d0510d-3f14-4da9-a096-b9c7ad386da0} 0xFFFFFFFFFFFFFFFF 64
{b9522d9f-e2cd-44d4-b567-0d5182060e55} 0xFFFFFFFFFFFFFFFF 64
{96991e14-71db-4799-a66c-270004757fd8} 0xFFFFFFFFFFFFFFFF 64
{8736922d-e8b2-47eb-8564-23e77e728cf3} 0x0000014          64
{464a42fb-36bd-4749-a67c-02138387138c} 0xFFFFFFFFFFFFFFFF 64
{02fd33df-f746-4a10-93a0-2bc6273bc8e4} 0xFFFFFFFFFFFFFFFF 64
'@

$Outlook2010Providers = @'
; Outlook 2010
{f94cbe33-31c2-492d-9bf8-573beff84c94} 0x0FB7FFEF 64
{e3c8312d-b20c-4831-995e-5ec5f5522215} 0x00124586 64
'@

$WamProviders = @'
; WAM
{2A3C6602-411E-4DC6-B138-EA19D64F5BBA} 0xFFFF 0xff
{EF98103D-8D3A-4BEF-9DF2-2156563E64FA} 0xFFFF 0xff
{FB6A424F-B5D6-4329-B9B5-A975B3A93EAD} 0x000003FF
{D93FE84A-795E-4608-80EC-CE29A96C8658} 0x7FFFFFFF 0xff
{3F8B9EF5-BBD2-4C81-B6C9-DA3CDB72D3C5} 0x7 0xff
{B1108F75-3252-4b66-9239-80FD47E06494} 0x2FF 0xff
{C10B942D-AE1B-4786-BC66-052E5B4BE40E} 0x3FF 0xff
{82c7d3df-434d-44fc-a7cc-453a8075144e} 0x2FF 0xff
{05f02597-fe85-4e67-8542-69567ab8fd4f} 0xFFFFFFFF 0xff
{3C49678C-14AE-47FD-9D3A-4FEF5D796DB9} 0xFFFFFFFF 0xff
{077b8c4a-e425-578d-f1ac-6fdf1220ff68} 0xFFFFFFFF 0xff
{7acf487e-104b-533e-f68a-a7e9b0431edb} 0xFFFFFFFF 0xff
{5836994d-a677-53e7-1389-588ad1420cc5} 0xFFFFFFFF 0xff
{4DE9BC9C-B27A-43C9-8994-0915F1A5E24F} 0xFFFFFFFF 0xff
{bfed9100-35d7-45d4-bfea-6c1d341d4c6b} 0xFFFFFFFF 0xff
{9EBB3B15-B094-41B1-A3B8-0F141B06BADD} 0xFFF 0xff
{6ae51639-98eb-4c04-9b88-9b313abe700f} 0xFFFFFFFF 0xff
{7B79E9B1-DB01-465C-AC8E-97BA9714BDA2} 0xFFFFFFFF 0xff
{86510A0A-FDF4-44FC-B42F-50DD7D77D10D} 0xFFFFFFFF 0xff
{08B15CE7-C9FF-5E64-0D16-66589573C50F} 0xFFFFFF7F 0xff
{63b6c2d2-0440-44de-a674-aa51a251b123} 0xFFFFFFFF 0xff
{4180c4f7-e238-5519-338f-ec214f0b49aa} 0xFFFFFFFF 0xff
{EB65A492-86C0-406A-BACE-9912D595BD69} 0xFFFFFFFF 0xff
{d49918cf-9489-4bf1-9d7b-014d864cf71f} 0xFFFFFFFF 0xff
{5AF52B0D-E633-4ead-828A-4B85B8DAAC2B} 0xFFFF 0xff
{2A6FAF47-5449-4805-89A3-A504F3E221A6} 0xFFFF 0xff
{EC3CA551-21E9-47D0-9742-1195429831BB} 0xFFFFFFFF 0xff
{bb8dd8e5-3650-5ca7-4fea-46f75f152414} 0xFFFFFFFF 0xff
{7fad10b2-2f44-5bb2-1fd5-65d92f9c7290} 0xFFFFFFFF 0xff
{74D91EC4-4680-40D2-A213-45E2D2B95F50} 0xFFFFFFFF 0xff
{556045FD-58C5-4A97-9881-B121F68B79C5} 0xFFFFFFFF 0xff
{5A9ED43F-5126-4596-9034-1DCFEF15CD11} 0xFFFFFFFF 0xff
{F7C77B8D-3E3D-4AA5-A7C5-1DB8B20BD7F0} 0xFFFFFFFF 0xff
'@

$ShellExecuteProvider = @'
; Microsoft.Windows.ShellExecute
{382B5E24-181E-417F-A8D6-2155F749E724} 0xFFFFFFFFFFFFFFFF 0xff
'@

$Win32Interop = @'
namespace Win32
{
    using System;
    using System.Collections;
    using System.Collections.Generic;
    using System.ComponentModel;
    using System.Runtime.InteropServices;
    using System.Text;
    using Microsoft.Win32.SafeHandles;

    public static class Advapi32
    {
        // https://learn.microsoft.com/en-us/windows/win32/api/processthreadsapi/nf-processthreadsapi-openprocesstoken
        [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool OpenProcessToken(
            SafeProcessHandle ProcessToken,
            System.Security.Principal.TokenAccessLevels DesiredAccess,
            out IntPtr TokenHandle);

        [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool OpenProcessToken(
            SafeProcessHandle ProcessToken,
            System.Security.Principal.TokenAccessLevels DesiredAccess,
            out SafeProcessTokenHandle TokenHandle);

        // https://learn.microsoft.com/en-us/windows/win32/api/securitybaseapi/nf-securitybaseapi-gettokeninformation
        [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool GetTokenInformation(
            SafeProcessTokenHandle TokenHandle,
            int TokenInformationClass,
            IntPtr TokenInformation,
            uint TokenInformationLength,
            out uint ReturnLength);

        [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool GetTokenInformation(
            SafeProcessTokenHandle TokenHandle,
            int TokenInformationClass,
            SafeCoTaskMemFreeHandle TokenInformation,
            uint TokenInformationLength,
            out uint ReturnLength);

        [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool GetTokenInformation(
            SafeProcessTokenHandle TokenHandle,
            int TokenInformationClass,
            out TOKEN_ELEVATION TokenElevation,
            uint TokenInformationLength,
            out uint ReturnLength);

        // https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-lookupprivilegenamew
        [DllImport("advapi32.dll", ExactSpelling = true, SetLastError = true, CharSet = CharSet.Unicode)]
        public static extern bool LookupPrivilegeNameW(
            string lpSystemName,
            IntPtr pLUID,
            [Out] char[] lpName,
            out uint cchName);

        // https://learn.microsoft.com/en-us/windows/win32/api/winnt/ns-winnt-token_elevation
        [StructLayout(LayoutKind.Sequential)]
        public struct TOKEN_ELEVATION
        {
            public uint TokenIsElevated;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct TOKEN_PRIVILEGES
        {
            public int PrivilegeCount;
            public LUID_AND_ATTRIBUTES Privileges;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct LUID_AND_ATTRIBUTES
        {
            public LUID Luid;
            public uint Attributes;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct LUID
        {
            public int LowPart;
            public int HighPart;
        }

        // https://docs.microsoft.com/en-us/windows/win32/api/evntrace/ns-evntrace-event_trace_properties
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct EVENT_TRACE_PROPERTIES
        {
            public WNODE_HEADER Wnode;
            public uint BufferSize;
            public uint MinimumBuffers;
            public uint MaximumBuffers;
            public uint MaximumFileSize;
            public uint LogFileMode;
            public uint FlushTimer;
            public uint EnableFlags;
            public int AgeLimit;
            public uint NumberOfBuffers;
            public uint FreeBuffers;
            public uint EventsLost;
            public uint BuffersWritten;
            public uint LogBuffersLost;
            public uint RealTimeBuffersLost;
            public IntPtr LoggerThreadId;
            public int LogFileNameOffset;
            public int LoggerNameOffset;
        }

        // https://docs.microsoft.com/en-us/windows/win32/etw/wnode-header
        [StructLayout(LayoutKind.Sequential)]
        public struct WNODE_HEADER
        {
            public uint BufferSize;
            public uint ProviderId;
            public ulong HistoricalContext;
            public ulong KernelHandle;
            public Guid Guid;
            public uint ClientContext;
            public uint Flags;
        }

        public struct EventTraceProperties
        {
            public EVENT_TRACE_PROPERTIES Properties;
            public string SessionName;
            public string LogFileName;

            public EventTraceProperties(EVENT_TRACE_PROPERTIES properties, string sessionName, string logFileName)
            {
                Properties = properties;
                SessionName = sessionName;
                LogFileName = logFileName;
            }
        }

        //https://docs.microsoft.com/en-us/windows/win32/api/evntrace/nf-evntrace-queryalltracesw
        [DllImport("Advapi32.dll", ExactSpelling = true)]
        public static extern int QueryAllTracesW(IntPtr[] PropertyArray, uint PropertyArrayCount, ref int LoggerCount);

        //https://docs.microsoft.com/en-us/windows/win32/api/evntrace/nf-evntrace-stoptracew
        [DllImport("Advapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern int StopTraceW(ulong TraceHandle, string InstanceName, IntPtr Properties); // TRACEHANDLE is defined as ULONG64

        const int MAX_NAME_COUNT = 1024; // max char count for LogFileName & SessionName

        // https://docs.microsoft.com/en-us/windows/win32/etw/wnode-header
        // > The size of memory must include the room for the EVENT_TRACE_PROPERTIES structure plus the session name string and log file name string that follow the structure in memory.
        static readonly int PropertiesSize = Marshal.SizeOf(typeof(EVENT_TRACE_PROPERTIES)) + 2 * sizeof(char) * MAX_NAME_COUNT; // EVENT_TRACE_PROPERTIES + LogFileName & LoggerName
        static readonly int LoggerNameOffset = Marshal.SizeOf(typeof(EVENT_TRACE_PROPERTIES));
        static readonly int LogFileNameOffset = LoggerNameOffset + sizeof(char) * MAX_NAME_COUNT;

        public static List<EventTraceProperties> QueryAllTraces()
        {
            List<EventTraceProperties> eventProperties = null;

            // Session count used to be maxed with 64, but now it can be greater and must be dynamically adjusted.
            // https://learn.microsoft.com/en-us/windows/win32/api/evntrace/nf-evntrace-queryalltracesw
            // > Windows 10: PropertyArrayCount may be larger than 64 and some systems may support more than 64 tracing sessions.
            int sessionCount = 64;

            EVENT_TRACE_PROPERTIES props = new EVENT_TRACE_PROPERTIES();
            props.Wnode.BufferSize = (uint)PropertiesSize;
            props.LoggerNameOffset = LoggerNameOffset;
            props.LogFileNameOffset = LogFileNameOffset;

            // Wrap the native memory in SafeHandle-derived class
            using (Win32.SafeCoTaskMemFreeHandle safeHandle = new Win32.SafeCoTaskMemFreeHandle())
            {
                int status = 0;
                IntPtr[] sessions;

                do
                {
                    int bufferSize = PropertiesSize * sessionCount;
                    safeHandle.Resize(bufferSize);

                    IntPtr pBuffer = safeHandle.DangerousGetHandle();
                    Win32.Kernel32.RtlZeroMemory(pBuffer, bufferSize);

                    sessions = new IntPtr[sessionCount];

                    for (int i = 0; i < sessionCount; ++i)
                    {
                        //sessions[i] = pBuffer + (i * PropertiesSize); // This does not compile in .NET 2.0
                        sessions[i] = new IntPtr(pBuffer.ToInt64() + (i * PropertiesSize));

                        // Prime the memory pointed by session[i] as an EVENT_TRACE_PROPERTIES
                        Marshal.StructureToPtr(props, sessions[i], false);
                    }

                    status = QueryAllTracesW(sessions, (uint)sessionCount, ref sessionCount);
                }
                while (status == Win32.Error.ERROR_MORE_DATA);

                if (status != Win32.Error.ERROR_SUCCESS)
                {
                    throw new Win32Exception(status);
                }

                eventProperties = new List<EventTraceProperties>();
                for (int i = 0; i < sessionCount; ++i)
                {
                    // Marshal back from native to managed.
                    props = (EVENT_TRACE_PROPERTIES)Marshal.PtrToStructure(sessions[i], typeof(EVENT_TRACE_PROPERTIES));
                    string sessionName = Marshal.PtrToStringUni(new IntPtr(sessions[i].ToInt64() + LoggerNameOffset));
                    string logFileName = Marshal.PtrToStringUni(new IntPtr(sessions[i].ToInt64() + LogFileNameOffset));

                    eventProperties.Add(new EventTraceProperties(props, sessionName, logFileName));
                }
            }

            return eventProperties;
        }

        public static EventTraceProperties StopTrace(string SessionName)
        {
            using (var safeHandle = new SafeCoTaskMemFreeHandle(Marshal.AllocCoTaskMem(PropertiesSize)))
            {
                IntPtr pProps = safeHandle.DangerousGetHandle();
                Win32.Kernel32.RtlZeroMemory(pProps, PropertiesSize);

                EVENT_TRACE_PROPERTIES props = new EVENT_TRACE_PROPERTIES();
                props.Wnode.BufferSize = (uint)PropertiesSize;
                props.LoggerNameOffset = LoggerNameOffset;
                props.LogFileNameOffset = LogFileNameOffset;
                Marshal.StructureToPtr(props, pProps, false);

                int status = StopTraceW(0, SessionName, pProps);

                if (status != Win32.Error.ERROR_SUCCESS)
                {
                    throw new Win32Exception(status);
                }

                props = (EVENT_TRACE_PROPERTIES)Marshal.PtrToStructure(pProps, typeof(EVENT_TRACE_PROPERTIES));
                string sessionName = Marshal.PtrToStringUni(new IntPtr(pProps.ToInt64() + LoggerNameOffset));
                string logFileName = Marshal.PtrToStringUni(new IntPtr(pProps.ToInt64() + LogFileNameOffset));

                return new EventTraceProperties(props, sessionName, logFileName);
            }
        }

        [DllImport("advapi32", ExactSpelling = true, SetLastError = true, CharSet = CharSet.Unicode)]
        public static extern bool CredEnumerateW([MarshalAs(UnmanagedType.LPWStr)] string filter, int flag, out int count, out IntPtr pCredentials);

        [DllImport("advapi32", ExactSpelling = true, SetLastError = true, CharSet = CharSet.Unicode)]
        public static extern bool CredEnumerateW(IntPtr filter, int flag, out int count, out IntPtr pCredentials);

        [DllImport("advapi32", ExactSpelling = true, SetLastError = true, CharSet = CharSet.Unicode)]
        public static extern bool CredDeleteW([MarshalAs(UnmanagedType.LPWStr)] string targetName, CredType type, int flags);

        [DllImport("advapi32", ExactSpelling = true)]
        public static extern void CredFree(IntPtr buffer);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct CREDENTIALW
        {
            public int Flags;
            public CredType Type;
            public string TargetName;
            public string Comment;
            public long LastWritten;
            public int CredentialBlobSize;
            public IntPtr CredentialBlob;
            public int Persist;
            public int AttributeCount;
            public IntPtr Attributes;
            public string TargetAlias;
            public string UserName;
        }

        public enum CredType
        {
            CRED_TYPE_GENERIC = 1,
            CRED_TYPE_DOMAIN_PASSWORD = 2,
            CRED_TYPE_DOMAIN_CERTIFICATE = 3,
            CRED_TYPE_DOMAIN_VISIBLE_PASSWORD = 4,
            CRED_TYPE_GENERIC_CERTIFICATE = 5,
            CRED_TYPE_DOMAIN_EXTENDED = 6,
        }
    } // end of class Advapi32

    public static class Dbghelp
    {
        [Flags]
        public enum MINIDUMP_TYPE {
            MiniDumpNormal                         = 0x00000000,
            MiniDumpWithDataSegs                   = 0x00000001,
            MiniDumpWithFullMemory                 = 0x00000002,
            MiniDumpWithHandleData                 = 0x00000004,
            MiniDumpFilterMemory                   = 0x00000008,
            MiniDumpScanMemory                     = 0x00000010,
            MiniDumpWithUnloadedModules            = 0x00000020,
            MiniDumpWithIndirectlyReferencedMemory = 0x00000040,
            MiniDumpFilterModulePaths              = 0x00000080,
            MiniDumpWithProcessThreadData          = 0x00000100,
            MiniDumpWithPrivateReadWriteMemory     = 0x00000200,
            MiniDumpWithoutOptionalData            = 0x00000400,
            MiniDumpWithFullMemoryInfo             = 0x00000800,
            MiniDumpWithThreadInfo                 = 0x00001000,
            MiniDumpWithCodeSegs                   = 0x00002000,
            MiniDumpWithoutAuxiliaryState          = 0x00004000,
            MiniDumpWithFullAuxiliaryState         = 0x00008000,
            MiniDumpWithPrivateWriteCopyMemory     = 0x00010000,
            MiniDumpIgnoreInaccessibleMemory       = 0x00020000,
            MiniDumpWithTokenInformation           = 0x00040000,
            MiniDumpWithModuleHeaders              = 0x00080000,
            MiniDumpFilterTriage                   = 0x00100000,
            MiniDumpWithAvxXStateContext           = 0x00200000,
            MiniDumpWithIptTrace                   = 0x00400000,
            MiniDumpValidTypeFlags                 = 0x007fffff,
        }

        [DllImport("Dbghelp.dll", SetLastError=true)]
        public static extern bool MiniDumpWriteDump(
            SafeHandle hProcess,
            uint ProcessId,
            SafeHandle hFile,
            uint DumpType,
            IntPtr ExceptionParam,
            IntPtr UserStreamParam,
            IntPtr CallbackParam
        );

        private const int MAX_PATH = 260;

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct SYMSRV_INDEX_INFOW
        {
            public uint sizeofstruct;

            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = MAX_PATH + 1)]
            public string file;

            [MarshalAs(UnmanagedType.Bool)]
            public bool stripped;

            public uint timestamp;
            public uint size;

            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = MAX_PATH + 1)]
            public string dbgfile;

            [MarshalAs(UnmanagedType.ByValTStr, SizeConst = MAX_PATH + 1)]
            public string pdbfile;

            public Guid guid;

            public uint sig;
            public uint age;
        }

        [DllImport("dbghelp.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SymSrvGetFileIndexInfoW(string file, ref SYMSRV_INDEX_INFOW info, uint flags);
    } // end of class Dbghelp

    public static class Kernel32
    {
        // Need GlobalFree to free the memory allocated for WINHTTP_PROXY_INFO & WINHTTP_CURRENT_USER_IE_PROXY_CONFIG
        [DllImport("kernel32.dll", CallingConvention = CallingConvention.StdCall)]
        public static extern IntPtr GlobalFree(IntPtr hMem);

        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool IsWow64Process(SafeHandle hProcess, out bool wow64Process);

        [DllImport("kernel32.dll", ExactSpelling = true)]
        public static extern void RtlZeroMemory(IntPtr dst, int length);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern SafeFileMappingHandle OpenFileMappingW(uint dwDesiredAccess, bool bInheritHandle, string lpName);

        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool CloseHandle(IntPtr handle);

        [DllImport("Kernel32.dll", ExactSpelling = true)]
        public static extern uint GetACP();

        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern SafeProcessHandle OpenProcess(
            uint dwDesiredAccess,
            [MarshalAs(UnmanagedType.Bool)] bool bInheritHandle,
            int dwProcessId);

        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern IntPtr GetConsoleWindow();

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true, SetLastError = true)]
        public static extern IntPtr LoadLibraryW(string lpLibFileName);

        [DllImport("kernel32.dll", ExactSpelling = true, SetLastError = true)]
        public static extern bool FreeLibrary(IntPtr hModule);

        public const uint PROCESS_QUERY_LIMITED_INFORMATION = 0x1000;
        public const uint PROCESS_QUERY_INFORMATION = 0x0400;

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetFileInformationByHandle(
            SafeFileHandle hFile,
            FILE_INFO_BY_HANDLE_CLASS FileInformationClass,
            IntPtr lpFileInformation,
            uint dwBufferSize);

        // File information class for renaming
        public enum FILE_INFO_BY_HANDLE_CLASS
        {
            FileRenameInfo = 3
        }
    }

    // ETW Logging Mode Constants for logman
    // https://docs.microsoft.com/en-us/windows/win32/etw/logging-mode-constants
    public static class Logman
    {
        public static class Mode
        {
            public static string EVENT_TRACE_FILE_MODE_SEQUENTIAL = "sequential";
            public static string EVENT_TRACE_FILE_MODE_CIRCULAR   = "circular";
            public static string EVENT_TRACE_FILE_MODE_APPEND     = "append";
            public static string EVENT_TRACE_FILE_MODE_NEWFILE    = "newfile";
            public static string EVENT_TRACE_USE_GLOBAL_SEQUENCE  = "globalsequence";
            public static string EVENT_TRACE_USE_LOCAL_SEQUENCE   = "localsequence";
        }
    }

    // https://learn.microsoft.com/en-us/windows/win32/api/winnt/ns-winnt-image_file_header
    [Flags]
    public enum IMAGE_FILE_HEADER
    {
        IMAGE_FILE_RELOCS_STRIPPED = 0x0001,
        IMAGE_FILE_EXECUTABLE_IMAGE = 0x0002,
        IMAGE_FILE_LINE_NUMS_STRIPPED = 0x0004,
        IMAGE_FILE_LOCAL_SYMS_STRIPPED = 0x0008,
        IMAGE_FILE_AGGRESIVE_WS_TRIM = 0x0010,
        IMAGE_FILE_LARGE_ADDRESS_AWARE = 0x0020,
        IMAGE_FILE_BYTES_REVERSED_LO = 0x0080,
        IMAGE_FILE_32BIT_MACHINE = 0x0100,
        IMAGE_FILE_DEBUG_STRIPPED = 0x0200,
        IMAGE_FILE_REMOVABLE_RUN_FROM_SWAP = 0x0400,
        IMAGE_FILE_NET_RUN_FROM_SWAP = 0x0800,
        IMAGE_FILE_SYSTEM = 0x1000,
        IMAGE_FILE_DLL = 0x2000,
        IMAGE_FILE_UP_SYSTEM_ONLY = 0x4000,
        IMAGE_FILE_BYTES_REVERSED_HI = 0x8000
    }

    namespace Mapi
    {
        // https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/pidtagresourceflags-canonical-property
        [Flags]
        public enum ResourceFlags
        {
            None = 0,
            STATUS_DEFAULT_OUTBOUND = 1,
            STATUS_DEFAULT_STORE = 2,
            STATUS_PRIMARY_IDENTITY = 4,
            STATUS_SIMPLE_STORE = 8,
            STATUS_XP_PREFER_LAST = 0x10,
            STATUS_NO_PRIMARY_IDENTITY = 0x20,
            STATUS_NO_DEFAULT_STORE = 0x40,
            STATUS_TEMP_SECTION = 0x80,
            STATUS_OWN_STORE = 0x100,
            STATUS_NEED_IPM_TREE = 0x800,
            STATUS_PRIMARY_STORE = 0x1000,
            STATUS_SECONDARY_STORE = 0x2000
        }

        public enum CacheSyncMode
        {
            Headers = 1,
            FullItems = 2,
            Drizzle = 3
        }

        public enum OfflineState
        {
            Offline = 1,
            Online = 2,
            MASK = 3
        }

        [Flags]
        public enum ProfileConfigFlags
        {
            CONFIG_SERVICE = 1,
            CONFIG_SHOW_STARTUP_UI = 2,
            CONFIG_SHOW_CONNECT_UI = 4,
            CONFIG_PROMPT_FOR_CREDENTIALS = 8,
            CONFIG_NO_AUTO_DETECT = 0x10,
            CONFIG_OST_CACHE_ONLY = 0x20,
            CONFIG_USE_SMTP_ADDRESSES = 0x40,
            CONFIG_OST_CACHE_PRIVATE = 0x180,
            CONFIG_OST_DISASTER_RECOVERY = 0x200,
            CONFIG_OST_CACHE_PUBLIC = 0x400,
            CONFIG_OST_CACHE_DELEGATE_PIM = 0x800,
            CONFIG_PUB_FOLDERS_ALIVE = 0x1000,
            CONFIG_PUB_FOLDERS_DEAD = 0x2000,
        }

        public enum SharedCalProfileConfigFlags
        {
            None = 0,
            Rest = 1,
            Mapi = 2
        }
    }

    public static class Msi
    {
        [DllImport("msi.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern uint MsiProvideQualifiedComponentW(
            string lpCategory,
            string lpQualifier,
            int dwInstallMode,
            [Out] char[] lpPathBuf,
            ref uint pcchPathBuf
        );

        public enum InstallMode
        {
            INSTALLMODE_NOSOURCERESOLUTION = -3,  // skip source resolution
            INSTALLMODE_NODETECTION        = -2,  // skip detection
            INSTALLMODE_EXISTING           = -1,  // provide, if available
            INSTALLMODE_DEFAULT            =  0,  // install, if absent
        }
    }

    public static class Netapi32
    {
        public enum NETSETUP_JOIN_STATUS
        {
            NetSetupUnknownStatus = 0,
            NetSetupUnjoined,
            NetSetupWorkgroupName,
            NetSetupDomainName
        }

        [DllImport("Netapi32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern uint NetGetJoinInformation(string server, out IntPtr name, out uint status);

        [DllImport("Netapi32.dll", ExactSpelling = true)]
        public static extern uint NetApiBufferFree(IntPtr Buffer);
    }

    public static class Netlistmgr
    {
        // From netlistmgr.h
        public const string CLSID_NetworkListManager = "DCB00C01-570F-4A9B-8D69-199FDBA5723B";

        [ComImport]
        [Guid("DCB00C01-570F-4A9B-8D69-199FDBA5723B")]
        public class NetworkListManager
        {
        }

        [ComImport]
        [Guid("DCB00000-570F-4A9B-8D69-199FDBA5723B")]
        [InterfaceType(ComInterfaceType.InterfaceIsDual)]
        public interface INetworkListManager
        {
            [return: MarshalAs(UnmanagedType.Interface)]
            object GetNetworks(uint flags);

            [return: MarshalAs(UnmanagedType.Interface)]
            object GetNetwork(Guid networkId);

            [return: MarshalAs(UnmanagedType.Interface)]
            IEnumNetworkConnections GetNetworkConnections();

            [return: MarshalAs(UnmanagedType.Interface)]
            INetworkConnection GetNetworkConnection(Guid connectionId);

            bool IsConnectedToInternet { [return: MarshalAs(UnmanagedType.VariantBool)] get; }

            bool IsConnected { [return: MarshalAs(UnmanagedType.VariantBool)] get; }

            uint GetConnectivity();
        }

        // Note on use of InterfaceIsDual:
        // The following doc says IEnumNetworkConnections inherits from IUnknown, but netlistmgr.h shows it inherits from IDispatch.
        // https://learn.microsoft.com/en-us/windows/win32/api/netlistmgr/nn-netlistmgr-ienumnetworkconnections
        //
        // netlistmgr.h:
        // MIDL_INTERFACE("DCB00006-570F-4A9B-8D69-199FDBA5723B")
        // IEnumNetworkConnections : public IDispatch
        [ComImport]
        [Guid("DCB00006-570F-4A9B-8D69-199FDBA5723B")]
        [InterfaceType(ComInterfaceType.InterfaceIsDual)]
        public interface IEnumNetworkConnections
        {
            [return: MarshalAs(UnmanagedType.Interface)]
            object GetNewEnum();

            // PreserveSig indicates that the method's HRESULT should be preserved rather than converted to an exception.
            // Also note that rgelt param here is a single INetworkConnection whereas native Next() accepts an array of celt pointers.
            // Therefore, **celt must be 1** when using this managed wrapper.
            [PreserveSig]
            int Next(
                uint celt,
                [MarshalAs(UnmanagedType.Interface)]
                out INetworkConnection rgelt,
                ref uint pceltFetched);

            [PreserveSig]
            int Skip(uint celt);

            [PreserveSig]
            int Reset();

            [PreserveSig]
            int Clone(out IEnumNetworkConnections ppEnum);
        }

        [ComImport]
        [Guid("DCB00005-570F-4A9B-8D69-199FDBA5723B")]
        [InterfaceType(ComInterfaceType.InterfaceIsDual)]
        public interface INetworkConnection
        {
            [return: MarshalAs(UnmanagedType.Interface)]
            object GetNetwork();

            bool IsConnectedToInternet { [return: MarshalAs(UnmanagedType.VariantBool)] get; }

            bool IsConnected { [return: MarshalAs(UnmanagedType.VariantBool)] get; }

            Netlistmgr.NLM_CONNECTIVITY GetConnectivity();

            Guid GetConnectionId();

            Guid GetAdapterId();

            NLM_DOMAIN_TYPE GetDomainType();
        }

        // INetworkConnectionCost
        [ComImport]
        [Guid("DCB0000A-570F-4A9B-8D69-199FDBA5723B")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        internal interface INetworkConnectionCost
        {
            // HRESULT is kept by PreserveSig since GetCost() can fail with ERROR_NO_NETWORK according to the documentation:
            // INetworkConnectionCost::GetCost method (netlistmgr.h)
            // https://learn.microsoft.com/en-us/windows/win32/api/netlistmgr/nf-netlistmgr-inetworkconnectioncost-getcost
            [PreserveSig]
            int GetCost(out NLM_CONNECTION_COST cost);

            // GetDataPlanStatus can be added here if needed.
        }

        [ComImport]
        [Guid("DCB00008-570F-4A9B-8D69-199FDBA5723B")]
        [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        public interface INetworkCostManager
        {
            [PreserveSig]
            int GetCost(out NLM_CONNECTION_COST pCost, IntPtr DestIPAddr);

            [PreserveSig]
            int GetDataPlanStatus(IntPtr pDataPlanStatus, IntPtr pDestIPAddr);

            [PreserveSig]
            int SetDestinationAddresses(uint length, IntPtr pDestIPAddrList, bool bAppend);
        }

        // NLM_CONNECTIVITY enumeration
        // https://docs.microsoft.com/en-us/windows/win32/api/netlistmgr/ne-netlistmgr-nlm_connectivity
        [Flags]
        public enum NLM_CONNECTIVITY
        {
            NLM_CONNECTIVITY_DISCONNECTED      = 0,
            NLM_CONNECTIVITY_IPV4_NOTRAFFIC    = 1,
            NLM_CONNECTIVITY_IPV6_NOTRAFFIC    = 2,
            NLM_CONNECTIVITY_IPV4_SUBNET       = 0x10,
            NLM_CONNECTIVITY_IPV4_LOCALNETWORK = 0x20,
            NLM_CONNECTIVITY_IPV4_INTERNET     = 0x40,
            NLM_CONNECTIVITY_IPV6_SUBNET       = 0x100,
            NLM_CONNECTIVITY_IPV6_LOCALNETWORK = 0x200,
            NLM_CONNECTIVITY_IPV6_INTERNET     = 0x400
        }

        // NLM_CONNECTION_COST enumeration
        // https://docs.microsoft.com/en-us/windows/win32/api/netlistmgr/ne-netlistmgr-nlm_connection_cost
        [Flags]
        public enum NLM_CONNECTION_COST
        {
            NLM_CONNECTION_COST_UNKNOWN              = 0,
            NLM_CONNECTION_COST_UNRESTRICTED         = 0x1,
            NLM_CONNECTION_COST_FIXED                = 0x2,
            NLM_CONNECTION_COST_VARIABLE             = 0x4,
            NLM_CONNECTION_COST_OVERDATALIMIT        = 0x10000,
            NLM_CONNECTION_COST_CONGESTED            = 0x20000,
            NLM_CONNECTION_COST_ROAMING              = 0x40000,
            NLM_CONNECTION_COST_APPROACHINGDATALIMIT = 0x80000
        }

        // NLM_DOMAIN_TYPE enumeration (netlistmgr.h)
        // https://learn.microsoft.com/en-us/windows/win32/api/netlistmgr/ne-netlistmgr-nlm_domain_type
        public enum NLM_DOMAIN_TYPE
        {
            NLM_DOMAIN_TYPE_NON_DOMAIN_NETWORK   = 0,
            NLM_DOMAIN_TYPE_DOMAIN_NETWORK       = 1,
            NLM_DOMAIN_TYPE_DOMAIN_AUTHENTICATED = 2
        }

        public struct NetworkConnectionInfo
        {
            public Guid ConnectionId;
            public Guid AdapterId;
            public bool IsConnected;
            public bool IsConnectedToInternet;
            public NLM_CONNECTIVITY Connectivity;
            public NLM_DOMAIN_TYPE DomainType;
            public NLM_CONNECTION_COST NetworkCost;
        }

        public static List<NetworkConnectionInfo> GetNetworkConnections()
        {
            INetworkListManager nlm = (INetworkListManager)(new NetworkListManager());
            IEnumNetworkConnections enumerator = null;

            try
            {
                enumerator = nlm.GetNetworkConnections();
                var connections = new List<NetworkConnectionInfo>();

                while (true)
                {
                    INetworkConnection connection = null;
                    uint fetched = 0;

                    try
                    {
                        // Note: 1st param "celt" must be 1 (see declaration of IEnumNetworkConnections.Next)
                        int hr = enumerator.Next(1, out connection, ref fetched);
                        Marshal.ThrowExceptionForHR(hr);

                        // S_FALSE indicates the end of the enumeration.
                        if (hr == Win32.Error.S_FALSE)
                        {
                            break;
                        }

                        if (hr != Win32.Error.S_OK || fetched != 1 || connection == null)
                        {
                            throw new InvalidOperationException("IEnumNetworkConnections.Next returned an invalid result.");
                        }

                        // Note: If GetCost() fails, it aborts the entire result.
                        // This is intentional, but might revisit later if necessary.
                        NLM_CONNECTION_COST cost = NLM_CONNECTION_COST.NLM_CONNECTION_COST_UNKNOWN;
                        hr = ((INetworkConnectionCost)connection).GetCost(out cost);
                        Marshal.ThrowExceptionForHR(hr);

                        connections.Add(new NetworkConnectionInfo
                        {
                            ConnectionId = connection.GetConnectionId(),
                            AdapterId = connection.GetAdapterId(),
                            IsConnected = connection.IsConnected,
                            IsConnectedToInternet = connection.IsConnectedToInternet,
                            Connectivity = connection.GetConnectivity(),
                            DomainType = connection.GetDomainType(),
                            NetworkCost = cost
                        });
                    }
                    finally
                    {
                        if (connection != null)
                        {
                            Marshal.FinalReleaseComObject(connection);
                        }
                    }
                }

                return connections;
            }
            finally
            {
                if (enumerator != null)
                {
                    Marshal.FinalReleaseComObject(enumerator);
                }

                Marshal.FinalReleaseComObject(nlm);
            }
        }


        public static NLM_CONNECTION_COST GetMeteredNetworkCost()
        {
            Type nlmType = Type.GetTypeFromCLSID(new Guid(CLSID_NetworkListManager));
            INetworkCostManager ncm = Activator.CreateInstance(nlmType) as INetworkCostManager;

            if (ncm == null)
            {
                throw new InvalidOperationException("Failed to obtain INetworkCostManager");
            }

            try
            {
                NLM_CONNECTION_COST cost = NLM_CONNECTION_COST.NLM_CONNECTION_COST_UNKNOWN;
                int hr = ncm.GetCost(out cost, IntPtr.Zero);
                Marshal.ThrowExceptionForHR(hr);
                return cost;
            }
            finally
            {
                Marshal.FinalReleaseComObject(ncm);
            }
        }
    }

    public static class Ole32
    {
        [DllImport("ole32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern uint CLSIDFromProgID(string progOd, out Guid clsid);

        [DllImport("ole32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
        public static extern uint StringFromCLSID([MarshalAs(UnmanagedType.LPStruct)] Guid refclsid, out IntPtr pClsidString);
    }

    public class SafeFileMappingHandle : SafeHandleZeroOrMinusOneIsInvalid
    {
        public SafeFileMappingHandle() : base(true) {}

        override protected bool ReleaseHandle()
        {
            return Win32.Kernel32.CloseHandle(handle);
        }
    }

    // SafeHandle-derived class for the native memory that should be freed by GlobalFree.
    public class SafeGlobalFreeHandle: SafeHandleZeroOrMinusOneIsInvalid
    {
        public SafeGlobalFreeHandle(): base(true) {}
        public SafeGlobalFreeHandle(bool ownsHandle): base(ownsHandle) {}
        public SafeGlobalFreeHandle(IntPtr handle, bool ownsHandle = true): base(ownsHandle)
        {
            SetHandle(handle);
        }

        override protected bool ReleaseHandle()
        {
            return Win32.Kernel32.GlobalFree(handle) == IntPtr.Zero;
        }
    }

    // SafeHandle-derived class for the native Unicode string that should be freed by GlobalFree
    public class SafeGlobalFreeString: SafeGlobalFreeHandle
    {
        public SafeGlobalFreeString(): base(true) {}
        public SafeGlobalFreeString(bool ownsHandle): base(ownsHandle) {}
        public SafeGlobalFreeString(IntPtr handle, bool ownsHandle = true): base(ownsHandle)
        {
            SetHandle(handle);
        }

        public override string ToString()
        {
            return Marshal.PtrToStringUni(handle);
        }
    }

    // SafeHandle-derived class for the native memory that should be freed by CoTaskMemFree.
    public class SafeCoTaskMemFreeHandle: SafeHandle
    {
        public SafeCoTaskMemFreeHandle(): base(IntPtr.Zero, true) {}

        public SafeCoTaskMemFreeHandle(IntPtr handle, bool ownsHandle = true): base(IntPtr.Zero, ownsHandle)
        {
            SetHandle(handle);
        }

        public SafeCoTaskMemFreeHandle(int size) : this(Marshal.AllocCoTaskMem(size)) {}

        public static SafeCoTaskMemFreeHandle InvalidHandle
        {
            get
            {
                return new SafeCoTaskMemFreeHandle();
            }
        }

        public override bool IsInvalid
        {
            get { return IsClosed || handle == IntPtr.Zero; }
        }

        protected override bool ReleaseHandle()
        {
            Marshal.FreeCoTaskMem(handle);
            return true;
        }

        public void Reset(IntPtr handle)
        {
            if (!IsInvalid)
            {
                ReleaseHandle();
            }

            this.handle = handle;
        }

        public void Resize(int cb)
        {
            SetHandle(Marshal.ReAllocCoTaskMem(handle, cb));
        }
    }

    public class SafeProcessTokenHandle : SafeHandleZeroOrMinusOneIsInvalid
    {
        public SafeProcessTokenHandle() : base(true) {}

        public SafeProcessTokenHandle(IntPtr handle) : base(true)
        {
            SetHandle(handle);
        }

        protected override bool ReleaseHandle()
        {
            return Win32.Kernel32.CloseHandle(handle);
        }
    }

    public static class Shell32
    {
        // https://learn.microsoft.com/en-us/windows/win32/api/shellapi/ne-shellapi-query_user_notification_state
        public enum QUERY_USER_NOTIFICATION_STATE
        {
            QUNS_NOT_PRESENT             = 1,
            QUNS_BUSY                    = 2,
            QUNS_RUNNING_D3D_FULL_SCREEN = 3,
            QUNS_PRESENTATION_MODE       = 4,
            QUNS_ACCEPTS_NOTIFICATIONS   = 5,
            QUNS_QUIET_TIME              = 6,
            QUNS_APP                     = 7
        };

        // https://learn.microsoft.com/en-us/windows/win32/api/shellapi/nf-shellapi-shqueryusernotificationstate
        [DllImport("shell32.dll")]
        public static extern uint SHQueryUserNotificationState(out QUERY_USER_NOTIFICATION_STATE pquns);
    }

    public static class User32
    {
        [DllImport("user32.dll")]
        public static extern bool IsHungAppWindow(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool DestroyWindow(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError=true, CharSet=CharSet.Auto)]
        public static extern uint SendMessageTimeoutW(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam, uint fuFlags, uint uTimeout, out IntPtr lpdwResult);

        [DllImport("user32.dll", SetLastError=true)]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [StructLayout(LayoutKind.Sequential)]
        public struct KeyboardInput
        {
            public ushort wVk;
            public ushort wScan;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MouseInput
        {
            public int dx;
            public int dy;
            public uint mouseData;
            public uint dwFlags;
            public uint time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct HardwareInput
        {
            public uint uMsg;
            public ushort wParamL;
            public ushort wParamH;
        }

        [StructLayout(LayoutKind.Explicit)]
        public struct InputUnion
        {
            [FieldOffset(0)] public MouseInput mi;
            [FieldOffset(0)] public KeyboardInput ki;
            [FieldOffset(0)] public HardwareInput hi;
        }

        public struct Input
        {
            public InputType type;
            public InputUnion u;
        }

        public enum InputType
        {
            Mouse = 0,
            Keyboard = 1,
            Hardware = 2
        }

        [Flags]
        public enum KeyEventF
        {
            KeyDown = 0x0000,
            ExtendedKey = 0x0001,
            KeyUp = 0x0002,
            Unicode = 0x0004,
            Scancode = 0x0008
        }

        [DllImport("user32.dll", SetLastError = true)]
        public static extern uint SendInput(int nInputs, Input[] pInputs, int cbSize);

        public static void SendKeyboardInput(ushort vkey, KeyEventF flags)
        {
            Input[] inputs = new Input[1];
            inputs[0].type = InputType.Keyboard;
            inputs[0].u.ki.wVk = vkey;
            inputs[0].u.ki.dwFlags = (uint)flags;

            var count = SendInput(1, inputs, Marshal.SizeOf(typeof(Input)));

            if (count == 0)
            {
                throw new Win32Exception(Marshal.GetLastWin32Error());
            }
        }

        public static void SendCtrl5()
        {
            Input[] inputs = new Input[4];

            inputs[0].type = InputType.Keyboard;
            inputs[0].u.ki.wVk = 0x11; // VK_CONTROL

            inputs[1].type = InputType.Keyboard;
            inputs[1].u.ki.wVk = 0x35; // 5

            inputs[2].type = InputType.Keyboard;
            inputs[2].u.ki.wVk = 0x35; // 5
            inputs[2].u.ki.dwFlags = (uint)(KeyEventF.KeyUp);

            inputs[3].type = InputType.Keyboard;
            inputs[3].u.ki.wVk = 0x11; // VK_CONTROL
            inputs[3].u.ki.dwFlags = (uint)(KeyEventF.KeyUp);

            var count = SendInput(inputs.Length, inputs, Marshal.SizeOf(typeof(Input)));

            if (count == 0)
            {
                throw new Win32Exception(Marshal.GetLastWin32Error());
            }
        }
    }

    public static class WinHttp
    {
        // Some error codes from winhttp.h
        public enum Error
        {
            WINHTTP_ERROR_BASE                      = 12000,
            ERROR_WINHTTP_INTERNAL_ERROR            = WINHTTP_ERROR_BASE + 4,
            ERROR_WINHTTP_NAME_NOT_RESOLVED         = WINHTTP_ERROR_BASE + 7,
            ERROR_WINHTTP_INCORRECT_HANDLE_TYPE     = WINHTTP_ERROR_BASE + 18,
            ERROR_WINHTTP_INCORRECT_HANDLE_STATE    = WINHTTP_ERROR_BASE + 19,
            ERROR_WINHTTP_AUTO_PROXY_SERVICE_ERROR  = WINHTTP_ERROR_BASE + 178,
            ERROR_WINHTTP_BAD_AUTO_PROXY_SCRIPT     = WINHTTP_ERROR_BASE + 166,
            ERROR_WINHTTP_UNABLE_TO_DOWNLOAD_SCRIPT = WINHTTP_ERROR_BASE + 167,
            ERROR_WINHTTP_UNHANDLED_SCRIPT_TYPE     = WINHTTP_ERROR_BASE + 176,
            ERROR_WINHTTP_SCRIPT_EXECUTION_ERROR    = WINHTTP_ERROR_BASE + 177,
            ERROR_WINHTTP_NOT_INITIALIZED           = WINHTTP_ERROR_BASE + 172,
            ERROR_WINHTTP_SECURE_FAILURE            = WINHTTP_ERROR_BASE + 175,
            ERROR_WINHTTP_AUTODETECTION_FAILED      = WINHTTP_ERROR_BASE + 180
        }

        // https://docs.microsoft.com/en-us/windows/win32/api/winhttp/ns-winhttp-winhttp_proxy_info
        public struct WINHTTP_PROXY_INFO
        {
            public ProxyAccessType dwAccessType;
            public IntPtr lpszProxy;
            public IntPtr lpszProxyBypass;
        }

        // https://docs.microsoft.com/en-us/windows/win32/api/winhttp/ns-winhttp-winhttp_current_user_ie_proxy_config
        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        public struct WINHTTP_CURRENT_USER_IE_PROXY_CONFIG
        {
            public bool fAutoDetect;
            public IntPtr lpszAutoConfigUrl;
            public IntPtr lpszProxy;
            public IntPtr lpszProxyBypass;
        }

        // From winhttp.h
        // WinHttpOpen dwAccessType values (also for WINHTTP_PROXY_INFO::dwAccessType)
        public enum ProxyAccessType
        {
            WINHTTP_ACCESS_TYPE_DEFAULT_PROXY = 0,
            WINHTTP_ACCESS_TYPE_NO_PROXY = 1,
            WINHTTP_ACCESS_TYPE_NAMED_PROXY = 3,
            WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY = 4
        }

        [Flags]
        public enum AutoDetectType
        {
            WINHTTP_AUTO_DETECT_TYPE_DHCP = 0x1,
            WINHTTP_AUTO_DETECT_TYPE_DNS_A = 0x2
        }

        // https://docs.microsoft.com/en-us/windows/win32/api/winhttp/nf-winhttp-winhttpgetdefaultproxyconfiguration
        [DllImport("winhttp.dll", SetLastError = true)]
        public static extern bool WinHttpGetDefaultProxyConfiguration(out WINHTTP_PROXY_INFO proxyInfo);

        // https://docs.microsoft.com/en-us/windows/win32/api/winhttp/nf-winhttp-winhttpgetieproxyconfigforcurrentuser
        [DllImport("winhttp.dll", SetLastError = true)]
        public static extern bool WinHttpGetIEProxyConfigForCurrentUser(out WINHTTP_CURRENT_USER_IE_PROXY_CONFIG proxyConfig);

        // https://docs.microsoft.com/en-us/windows/win32/api/winhttp/nf-winhttp-winhttpdetectautoproxyconfigurl
        [DllImport("winhttp.dll", SetLastError = true)]
        public static extern bool WinHttpDetectAutoProxyConfigUrl(AutoDetectType dwAutoDetectFlags, out Win32.SafeGlobalFreeString autoConfigUrlHandle);
    } // end of class WinHttp

    public static class WinInet
    {
        // From wininet.h
        [Flags]
        public enum PER_CONN_FLAGS
        {
            PROXY_TYPE_DIRECT         = 1,
            PROXY_TYPE_PROXY          = 2,
            PROXY_TYPE_AUTO_PROXY_URL = 4,
            PROXY_TYPE_AUTO_DETECT    = 8
        }
    }

    public static class Wscapi
    {
        public enum WSC_SECURITY_PROVIDER_HEALTH
        {
            WSC_SECURITY_PROVIDER_HEALTH_GOOD,
            WSC_SECURITY_PROVIDER_HEALTH_NOTMONITORED,
            WSC_SECURITY_PROVIDER_HEALTH_POOR,
            WSC_SECURITY_PROVIDER_HEALTH_SNOOZE
        }

        // https://docs.microsoft.com/en-us/windows/win32/api/wscapi/ne-wscapi-wsc_security_provider
        [Flags]
        public enum WSC_SECURITY_PROVIDER
        {
            // Represents the aggregation of all firewalls for this computer.
            WSC_SECURITY_PROVIDER_FIREWALL =                   0x1,
            // Represents the Automatic updating settings for this computer.
            WSC_SECURITY_PROVIDER_AUTOUPDATE_SETTINGS  =       0x2,
            // Represents the aggregation of all antivirus products for this comptuer.
            WSC_SECURITY_PROVIDER_ANTIVIRUS =                  0x4,
            // Represents the aggregation of all antispyware products for this comptuer.
            WSC_SECURITY_PROVIDER_ANTISPYWARE =                0x8,
            // Represents the settings that restrict the access of web sites in each of the internet zones.
            WSC_SECURITY_PROVIDER_INTERNET_SETTINGS =          0x10,
            // Represents the User Account Control settings on this machine.
            WSC_SECURITY_PROVIDER_USER_ACCOUNT_CONTROL =       0x20,
            // Represents the running state of the Security Center service on this machine.
            WSC_SECURITY_PROVIDER_SERVICE =                    0x40,

            WSC_SECURITY_PROVIDER_NONE =                       0,

            // Aggregates all of the items that Security Center monitors.
            WSC_SECURITY_PROVIDER_ALL =                             WSC_SECURITY_PROVIDER_FIREWALL |
                                                                    WSC_SECURITY_PROVIDER_AUTOUPDATE_SETTINGS |
                                                                    WSC_SECURITY_PROVIDER_ANTIVIRUS |
                                                                    WSC_SECURITY_PROVIDER_ANTISPYWARE |
                                                                    WSC_SECURITY_PROVIDER_INTERNET_SETTINGS |
                                                                    WSC_SECURITY_PROVIDER_USER_ACCOUNT_CONTROL |
                                                                    WSC_SECURITY_PROVIDER_SERVICE
        }

        // https://docs.microsoft.com/en-us/windows/win32/api/wscapi/nf-wscapi-wscgetsecurityproviderhealth
        [DllImport("Wscapi.dll", SetLastError = true)]
        public static extern int WscGetSecurityProviderHealth(uint Providers, out int pHealth);
    }

    public static class WamInterop
    {
        [DllImport("WamInterop.dll")]
        public static extern int RequestToken(IntPtr hwnd, IntPtr request, out IntPtr result);

        [DllImport("WamInterop.dll")]
        public static extern IntPtr CreateAnchorWindow();
    }

    public static class Error
    {
        public const int S_OK                      = 0;
        public const int ERROR_SUCCESS             = 0;
        public const int S_FALSE                   = 1;
        public const int ERROR_INVALID_FUNCTION    = 1;
        public const int ERROR_FILE_NOT_FOUND      = 2;
        public const int ERROR_PATH_NOT_FOUND      = 3;
        public const int ERROR_TOO_MANY_OPEN_FILES = 4;
        public const int ERROR_ACCESS_DENIED       = 5;
        public const int ERROR_INVALID_HANDLE      = 6;
        public const int ERROR_ARENA_TRASHED       = 7;
        public const int ERROR_NOT_ENOUGH_MEMORY   = 8;
        public const int ERROR_INSUFFICIENT_BUFFER = 122;
        public const int ERROR_MOD_NOT_FOUND       = 126;
        public const int ERROR_MORE_DATA           = 234;
        public const int ERROR_NOT_FOUND           = 1168;
    }
}
'@

function Open-Log {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [switch]$AutoFlush,
        [switch]$WithBOM
    )

    if ($Script:LogWriter) {
        Close-Log
    }

    # Open a file & add header
    try {
        $utf8Encoding = New-Object System.Text.UTF8Encoding -ArgumentList $WithBOM.IsPresent
        $Script:LogWriter = New-Object System.IO.StreamWriter -ArgumentList $Path, <# append #> $true, $utf8Encoding

        if ($AutoFlush) {
            $Script:LogWriter.AutoFlush = $true
        }

        $Script:LogWriter.WriteLine("datetime,thread_relative_delta,thread,function,category,message")
    }
    catch {
        Write-Error -ErrorRecord $_
    }
}

function Write-Log {
    [CmdletBinding()]
    param (
        [Parameter(ValueFromPipeline = $true)]
        [string]$Message,
        [Parameter(ValueFromPipeline = $true)]
        [System.Management.Automation.ErrorRecord]$ErrorRecord,
        [ValidateSet('Information', 'Warning', 'Error')]
        $Category = 'Information',
        # Output the given ErrorRecord
        [Switch]$PassThru
    )

    process {
        # If ErrorRecord is provided, use it.
        if ($ErrorRecord) {
            $errorDetails = $null

            if ($ErrorRecord.ErrorDetails.Message -ne $ErrorRecord.Exception.Message) {
                $errorDetails = $ErrorRecord.ErrorDetails.Message
            }

            $Message = "$Message; [ErrorRecord] $(if ($errorDetails) { "ErrorDetails:$errorDetails, " })ExceptionType:$($ErrorRecord.Exception.GetType().Name), Exception.Message:$($ErrorRecord.Exception.Message), InvocationInfo.Line:'$($ErrorRecord.InvocationInfo.Line.Trim())', ScriptStackTrace:$($ErrorRecord.ScriptStackTrace.Replace([Environment]::NewLine, ' '))"

            if ($PassThru) {
                $ErrorRecord
            }
        }

        # Ignore null or an empty string.
        if (-not $Message) {
            return
        }

        # If Open-Log is not called beforehand, just output to verbose.
        if (-not $Script:LogWriter) {
            Write-Verbose $Message
            return
        }

        # If LogWriter exists but disposed already, something went wrong.
        if (-not $Script:LogWriter.BaseStream.CanWrite) {
            Write-Warning "LogWriter has been disposed already"
            return
        }

        $currentTime = Get-Date
        $currentTimeFormatted = $currentTime.ToString('o')

        # Delta time is relative to thread.
        # Each thread has it's own copy of LastLogTime now.
        [TimeSpan]$delta = 0

        if ($Script:LastLogTime) {
            $delta = $currentTime.Subtract($Script:LastLogTime)
        }

        $caller = '<ScriptBlock>'
        $caller = Get-PSCallStack | Select-Object -Skip 1 | & {
            process {
                if (-not $_.Command.StartsWith('<ScriptBlock>')) {
                    $_.Command
                }
            }
        } | Select-Object -First 1

        # Format as CSV:
        $sb = New-Object System.Text.StringBuilder
        $null = $sb.Append($currentTimeFormatted).Append(',')
        $null = $sb.Append($delta).Append(',')
        $null = $sb.Append([System.Threading.Thread]::CurrentThread.ManagedThreadId).Append(',')
        $null = $sb.Append($caller).Append(',')

        $categoryEmoji = switch ($Category) {
            'Information' { $Script:Emoji.Information; break }
            'Warning' { $Script:Emoji.Warning; break }
            'Error' { $Script:Emoji.Error; break }
        }

        $null = $sb.Append($categoryEmoji).Append(',')

        $null = $sb.Append('"').Append($Message.Replace('"', "'")).Append('"')

        # Protect from concurrent write
        [System.Threading.Monitor]::Enter($Script:LogWriter)

        try {
            $Script:LogWriter.WriteLine($sb.ToString())
        }
        finally {
            [System.Threading.Monitor]::Exit($Script:LogWriter)
        }

        $sb = $null
        $Script:LastLogTime = $currentTime
    }
}

function Close-Log {
    if ($Script:LogWriter) {
        if ($Script:LogWriter.BaseStream.CanWrite) {
            Write-Log "Closing LogWriter"
            $Script:LogWriter.Close()
        }

        $Script:LogWriter = $null
        $Script:LastLogTime = $null
    }
}

function Get-Timestamp {
    [CmdletBinding()]
    [OutputType([long])]
    param()

    [System.Diagnostics.Stopwatch]::GetTimestamp()
}

function Get-Elapsed {
    [CmdletBinding()]
    [OutputType([TimeSpan])]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [long]$StartingTimestamp,
        [long]$EndingTimestamp
    )

    process {
        if ($PSBoundParameters.ContainsKey('EndingTimestamp')) {
            [TimeSpan]::FromTicks($EndingTimestamp - $StartingTimestamp)
        }
        else {
            [TimeSpan]::FromTicks([System.Diagnostics.Stopwatch]::GetTimestamp() - $StartingTimestamp)
        }
    }
}

<#
.SYNOPSIS
Create a runspace pool so that Start-Task commands can use it.
Make sure to call Close-TaskRunspace to dispose the runspace pool.
#>
function Open-TaskRunspace {
    [CmdletBinding()]
    param(
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MinRunspaces = 1,
        # Maximum number of runspaces that pool creates
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MaxRunspaces = $env:NUMBER_OF_PROCESSORS,
        # PowerShell modules to import to InitialSessionState.
        [string[]]$Modules,
        # Variable to import to InitialSessionState.
        [System.Management.Automation.PSVariable[]]$Variables,
        # Import all non-const script-scoped variables to InitialSessionState.
        [switch]$IncludeScriptVariables
    )

    if ($Script:RunspacePool) {
        return
    }

    Write-Log "Setting up a Runspace Pool with an initialSessionState. MinRunspaces:$MinRunspaces, MaxRunspaces:$MaxRunspaces"
    $initialSessionState = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()

    # Add functions from this script module. This will find all the functions including non-exported ones.
    # Note: I just want to call "ImportPSModule". It works, but emits "WARNING: The names of some imported commands ...".
    # Just to avoid this, I'm manually adding each command.
    #   $initialSessionState.ImportPSModule($MyInvocation.MyCommand.Module.Path)
    if ($MyInvocation.MyCommand.Module) {
        Get-Command -Module $MyInvocation.MyCommand.Module | & {
            process {
                $initialSessionState.Commands.Add((New-Object System.Management.Automation.Runspaces.SessionStateFunctionEntry($_.Name, $_.ScriptBlock)))
            }
        }
    }

    # Import extra modules.
    if ($Modules) {
        $initialSessionState.ImportPSModule($Modules)
    }

    # Import Script-scoped variables.
    if ($IncludeScriptVariables) {
        Get-Variable -Scope Script | & {
            process {
                if ($_.Options -notmatch 'Constant' -and $_.Value) {
                    $initialSessionState.Variables.Add((New-Object System.Management.Automation.Runspaces.SessionStateVariableEntry -ArgumentList $_.Name, $_.Value, <# description #> $null))
                }
            }
        }
    }

    # Import given variables
    foreach ($var in $Variables) {
        $initialSessionState.Variables.Add((New-Object System.Management.Automation.Runspaces.SessionStateVariableEntry -ArgumentList $var.Name, $var.Value, <# description #> $null))
    }

    $Script:RunspacePool = [runspacefactory]::CreateRunspacePool($MinRunspaces, $MaxRunspaces, $initialSessionState, $Host)
    $Script:RunspacePool.Open()

    Write-Log "RunspacePool ($($Script:RunspacePool.InstanceId.ToString())) is opened"
}

function Close-TaskRunspace {
    [CmdletBinding()]
    param()

    if (-not $Script:RunspacePool) {
        return
    }

    $id = $Script:RunspacePool.InstanceId.ToString()
    $Script:RunspacePool.Close()
    $Script:RunspacePool = $null
    Write-Log "RunspacePool ($id) is closed"
}

<#
.SYNOPSIS
Start a task to run a command or scriptblock to run asynchronously.

.EXAMPLE
$t = Start-Task { Invoke-LongRunning }
if (Wait-Task $t -Timeout 00:01:00) {
    $t | Receive-Task
}
else {
    Write-Error "Timeout"
}

.EXAMPLE
$t = Start-Task {param ($data) Invoke-LongRunning -Data $data} -ArgumentList $data
Note: Start-Task takes ScriptBlock and ArgumentList, just like Invoke-Command.

.EXAMPLE
Start-Task { Get-ChildItem C:\ } | Receive-Task -AutoRemoveTask
Note: Receive-Task waits for the task to complete and returns the result (and errors too).
#>
function Start-Task {
    [CmdletBinding(PositionalBinding = $false)]
    param (
        # Command to execute.
        [Parameter(ParameterSetName = 'Command', Mandatory = $true, Position = 0)]
        [string]$Command,
        # ScriptBlock to execute.
        [Parameter(ParameterSetName = 'ScriptBlock', Mandatory = $true, Position = 0)]
        [ScriptBlock]$ScriptBlock,
        # ArgumentList (Hashtable or list of argument values)
        $ArgumentList,
        # Optional name of task
        [string]$Name
    )

    if (-not $Script:RunspacePool) {
        Write-Error -Message "Open-TaskRunspace must be called in advance"
        return
    }

    # Create a PowerShell instance and set paramters if any.
    [PowerShell]$ps = [PowerShell]::Create()
    $ps.RunspacePool = $Script:RunspacePool

    switch ($PSCmdlet.ParameterSetName) {
        'Command' {
            $null = $ps.AddCommand($Command)
            break
        }

        'ScriptBlock' {
            $null = $ps.AddScript($ScriptBlock)
            break
        }
    }

    if ($ArgumentList -is [System.Collections.IDictionary]) {
        $null = $ps.AddParameters($ArgumentList)
    }
    else {
        foreach ($arg in $ArgumentList) {
            $null = $ps.AddArgument($arg)
        }
    }

    # Start the command
    $ar = $ps.BeginInvoke()

    # Give a name to this task
    if (-not $Name) {
        if ($Command) {
            $Name = $Command
        }
        else {
            # If ScriptBlock is from a function, its Ast.Name is the function name
            $Name = $ScriptBlock.Ast.Name

            if (-not $Name) {
                if ($ScriptBlock.Ast) {
                    $Name = $ScriptBlock.Ast.ToString()
                }
                else {
                    $Name = "{$ScriptBlock}"
                }
            }
        }
    }

    [PSCustomObject]@{
        AsyncResult  = $ar
        PowerShell   = $ps
        # These are for diagnostic purpose
        ScriptBlock  = $ScriptBlock
        ArgumentList = $ArgumentList
        Name         = $Name
    }
}

<#
.SYNOPSIS
Wait for a task with optional timeout. By default, it waits indefinitely.
It returns the task object if the task completes before the timeout.
When timeout occurs, there is no output.
#>
function Wait-Task {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $Task,
        # By default, it waits indefinitely
        # TimeSpan that represents -1 milliseconds is to wait indefinitely.
        [TimeSpan]$Timeout = [System.Threading.Timeout]::InfiniteTimeSpan
    )

    process {
        foreach ($t in $Task) {
            [IAsyncResult]$ar = $t.AsyncResult
            try {
                if ($ar.AsyncWaitHandle.WaitOne($Timeout)) {
                    $t
                }
            }
            catch {
                Write-Error -ErrorRecord $_
            }
        }
    }
}

# Helper function to format an error message from an ErrorRecord of task.
function Format-TaskError {
    [OutputType([string])]
    param(
        $Task,
        [System.Management.Automation.ErrorRecord]$ErrorRecord,
        [switch]$Terminating
    )

    $msg = New-Object System.Text.StringBuilder "Task $($Task.Name) had a $(if (-not $Terminating) {'non-'})terminating error "
    $null = $msg.Append($ErrorRecord.ScriptStackTrace.Split([System.Environment]::NewLine)[0]).Append('; ')

    if ($ErrorRecord.ErrorDetails.Message) {
        $null = $msg.Append($ErrorRecord.ErrorDetails.Message)
    }
    else {
        $null = $msg.Append($ErrorRecord.Exception.Message)
    }

    $msg.ToString()
}

function Receive-Task {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $Task,
        [switch]$AutoRemoveTask,
        [string]$TaskErrorVariable,
        [switch]$SkipFormatError
    )

    process {
        foreach ($t in $Task) {
            [powershell]$ps = $t.PowerShell
            [IAsyncResult]$ar = $t.AsyncResult

            # To support Ctrl+C, wake up once in while.
            while ($true) {
                if ($ar.AsyncWaitHandle.WaitOne(2000)) {
                    break
                }
            }

            try {
                $ps.EndInvoke($ar)
            }
            catch {
                # "Real" ErrorRecord is inside InnerException (The outermost exception points to EndInvoke() above)
                if ($SkipFormatError) {
                    Write-Error -ErrorRecord $_.Exception.InnerException.ErrorRecord
                }
                else {
                    $errorMessage = Format-TaskError -Task $t -ErrorRecord $_.Exception.InnerException.ErrorRecord -Terminating
                    Write-Error -Message $errorMessage -Exception $_.Exception
                }
            }

            foreach ($err in $ps.Streams.Error) {
                if ($SkipFormatError) {
                    Write-Error -ErrorRecord $err
                }
                else {
                    $errorMessage = Format-TaskError -Task $t -ErrorRecord $err
                    Write-Error -Message $errorMessage -Exception $err.Exception
                }
            }

            if ($TaskErrorVariable -and $ps.Streams.Error.Count -gt 0) {
                # Scope 1 is the parent scope, but it's not necessarily the caller scope.
                # If the caller is a function in this module, then scope 1 is the caller function.
                # However, if it's called from outside of module, scope 1 is the module's script scope. Thus the caller does not get the error.
                # Because this function is meant to be module-internal and should be called only within the moudle, Scope 1 is ok for now.
                New-Variable -Name $TaskErrorVariable -Value $($ps.Streams.Error.ReadAll()) -Scope 1 -Force
            }

            if ($AutoRemoveTask) {
                Remove-Task $t
            }
        }
    }
}

function Remove-Task {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $Task
    )

    process {
        foreach ($t in $Task) {
            [powershell]$ps = $t.PowerShell
            [IAsyncResult]$ar = $t.AsyncResult

            # Note: Disposing PowerShell instance will stop the currently running command & its thread.
            # So there's no need to call EndInvoke() if you don't need the result.
            $ps.Dispose()
            $ar.AsyncWaitHandle.Close()
        }
    }
}

function Stop-Task {
    param (
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $Task
    )

    process {
        foreach ($t in $Task) {
            [powershell]$ps = $t.PowerShell
            $ps.Stop()
        }
    }
}

<#
.SYNOPSIS
    Convert a PSPath to a path without prefix (sucn as "Microsoft.PowerShell.Core\FileSystem::", Microsoft.PowerShell.Core\Registry::)
#>
function ConvertFrom-PSPath {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [string]$Path,
        # Keep provider name such as "FileSystem::" or "Registry::"
        [switch]$KeepProvider
    )

    process {
        if ($Path -match '(?<Prefix>^.*::)(?<Rest>.*)') {
            if ($KeepProvider) {
                $pathWithoutPrefix = $Matches['Rest']

                if ($Matches['Prefix'] -match '(?<Provider>\w+::)') {
                    "$($Matches['Provider'])$pathWithoutPrefix"
                }
            }
            else {
                $Matches['Rest']
            }
        }
        else {
            $Path
        }
    }
}

function Test-RunAsAdministrator {
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    Test-ProcessElevated $PID
}

function Test-ProcessElevated {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        # Process ID. Support pipeline from both Get-Process & WMI Win32_Process
        [Parameter(Mandatory, ValueFromPipeline, ValueFromPipelineByPropertyName, Position = 0)]
        [Alias('ProcessId')]
        # Note about ArgumentCompleter: CompletionResult is not used here, because CompletionResult does not work well for PowerShell (not ISE) when there are a lot of items. It shows "Display all ... possiblities?" (it shows the list, but it ends the command input)
        # [ArgumentCompleter({ Get-Process | Sort-Object Id | Select-Object -ExpandProperty Id })]
        [int]$Id
    )

    begin {
        # https://learn.microsoft.com/en-us/windows/win32/api/winnt/ne-winnt-token_information_class
        $TokenElevation = 20

        $cbSize = [System.Runtime.InteropServices.Marshal]::SizeOf([type]'Win32.Advapi32+TOKEN_ELEVATION')
        $elevation = New-Object Win32.Advapi32+TOKEN_ELEVATION
    }

    process {
        $hProcess = $null
        $hToken = New-Object Win32.SafeProcessTokenHandle

        try {
            $hProcess = [Win32.Kernel32]::OpenProcess([Win32.Kernel32]::PROCESS_QUERY_LIMITED_INFORMATION, $false, $Id)

            if (-not $hProcess -or $hProcess.IsInvalid) {
                $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
                Write-Error -Message "OpenProcess failed for PID $Id. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
                return
            }

            if (-not [Win32.Advapi32]::OpenProcessToken($hProcess, [System.Security.Principal.TokenAccessLevels]::Query, [ref]$hToken)) {
                $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
                Write-Error -Message "OpenProcessToken failed for PID $Id. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
                return
            }

            if (-not [Win32.Advapi32]::GetTokenInformation(
                    $hToken,
                    $TokenElevation,
                    [ref]$elevation,
                    $cbSize,
                    [ref]$cbSize)) {
                $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
                Write-Error -Message "GetTokenInformation failed for PID $Id. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
                return
            }

            # https://learn.microsoft.com/en-us/windows/win32/api/winnt/ns-winnt-token_elevation
            # > "A nonzero value if the token has elevated privileges; otherwise, a zero value"
            $elevation.TokenIsElevated -ne 0
        }
        finally {
            if ($hToken) {
                $hToken.Dispose()
            }

            if ($hProcess) {
                $hProcess.Dispose()
            }
        }
    }
}

function Get-Privilege {
    [CmdletBinding()]
    param()

    # A pseudo handle for the current process (no need to close)
    $hProcess = New-Object Microsoft.Win32.SafeHandles.SafeProcessHandle -ArgumentList (New-Object IntPtr -ArgumentList -1), $false

    $hToken = New-Object Win32.SafeProcessTokenHandle
    $buffer = $null

    try {
        if (-not [Win32.Advapi32]::OpenProcessToken($hProcess, [System.Security.Principal.TokenAccessLevels]::Query, [ref]$hToken)) {
            $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
            Write-Error -Message "OpenProcessToken failed for PID $Id. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
            return
        }

        # https://learn.microsoft.com/en-us/windows/win32/api/winnt/ne-winnt-token_information_class
        $TokenPrivileges = 3

        # Get the necessary buffer size (in bytes)
        $cbSize = 0

        $null = [Win32.Advapi32]::GetTokenInformation(
            $hToken,
            $TokenPrivileges,
            [Win32.SafeCoTaskMemFreeHandle]::InvalidHandle,
            $cbSize,
            [ref]$cbSize)

        # Expected to get ERROR_INSUFFICIENT_BUFFER
        $errorCode = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()

        if ($errorCode -ne [Win32.Error]::ERROR_INSUFFICIENT_BUFFER) {
            $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
            Write-Error -Message "GetTokenInformation failed. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
            return
        }

        # Allocate buffer & retry
        # Note: The following line does not work in PSv4 due to an overload resolution issue:
        #
        #   $buffer = New-Object Win32.SafeCoTaskMemFreeHandle -ArgumentList $cbSize
        #
        # It fails with IndexOutOfRangeException at System.Management.Automation.Adapter.CompareOverloadCandidates()
        # To workaround, manually assign a raw IntPtr to SafeCoTaskMemFreeHandle
        $buffer = New-Object Win32.SafeCoTaskMemFreeHandle
        $buffer.Reset([System.Runtime.InteropServices.Marshal]::AllocCoTaskMem($cbSize))

        if (-not [Win32.Advapi32]::GetTokenInformation(
                $hToken,
                $TokenPrivileges,
                $buffer,
                $cbSize,
                [ref]$cbSize)) {
            $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
            Write-Error -Message "GetTokenInformation failed. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
            return
        }

        # Map the pointer to TOKEN_PRIVILEGES
        # For usage of [Type], see https://support.microsoft.com/en-us/topic/exceptions-in-windows-powershell-other-dynamic-languages-and-dynamically-executed-c-code-when-code-that-targets-the-net-framework-calls-some-methods-680ca719-0782-1052-7999-183d00e9cc93
        $privileges = [System.Runtime.InteropServices.Marshal]::PtrToStructure($buffer.DangerousGetHandle(), [Type][Win32.Advapi32+TOKEN_PRIVILEGES])

        # This is the pointer to LUID_ATTRIBUTES[PrivilegeCount].
        # LUID_ATTRIBUTES[] is at offset 4 of TOKEN_PRIVILEGES (after "DWORD PrivilegeCount").
        $pPrivilges = [IntPtr]::Add($buffer.DangerousGetHandle(), 4)

        # Size of each privilege
        $privSize = [System.Runtime.InteropServices.Marshal]::SizeOf([Type][Win32.Advapi32+LUID_AND_ATTRIBUTES])

        $nameBuffer = New-Object char[] -ArgumentList 256
        $SE_PRIVILEGE_ENABLED = 0x00000002

        for ($i = 0; $i -lt $privileges.PrivilegeCount; ++$i) {
            # Move to the current privilege (type is LUID_AND_ATTRIBUTES)
            $pCurrent = [IntPtr]::Add($pPrivilges, $i * $privSize)
            $priv = [System.Runtime.InteropServices.Marshal]::PtrToStructure($pCurrent, [Type][Win32.Advapi32+LUID_AND_ATTRIBUTES])

            # Get Privilege name
            $cchName = $nameBuffer.Length

            if (-not [Win32.Advapi32]::LookupPrivilegeNameW($null, $pCurrent, $nameBuffer, [ref]$cchName)) {
                Write-Error "LookupPrivilegeNameW failed for $($priv.Luid) with $([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())"
                continue
            }

            $privName = New-Object string -ArgumentList $nameBuffer, 0, $cchName
            $isEnabled = ($priv.Attributes -band $SE_PRIVILEGE_ENABLED) -ne 0

            [PSCustomObject]@{
                Name    = $privName
                Enabled = $isEnabled
            }
        }
    }
    finally {
        if ($buffer) {
            $buffer.Dispose()
        }

        if ($hToken) {
            $hToken.Dispose()
        }
    }
}

function Test-DebugPrivilege {
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    $debugPrivilege = Get-Privilege | Where-Object { $_.Name -eq 'SeDebugPrivilege' }

    if (-not $debugPrivilege) {
        Write-Verbose "The user does not have DebugPrivilege"
        $false
    }
    elseif (-not $debugPrivilege.Enabled) {
        Write-Verbose "DebugPrivilege is not enabled"
        $false
    }
    else {
        $true
    }
}

function Enable-DebugPrivilege {
    [CmdletBinding()]
    param()

    try {
        [System.Diagnostics.Process]::EnterDebugMode()
    }
    catch {
        $msg = "Failed to enable Debug Privilege"
        $runAsAdmin = Test-RunAsAdministrator

        if (-not $runAsAdmin) {
            $msg += " because the process is not running as Administrator"
        }
        else {
            $debugPrivilege = Get-Privilege | Where-Object { $_.Name -eq 'SeDebugPrivilege' }

            if (-not $debugPrivilege) {
                $msg += " because the user does not have DebugPrivilege"
            }
        }

        Write-Error -Message $msg -Exception $_.Exception
    }
}

function Disable-DebugPrivilege {
    [CmdletBinding()]
    param()

    try {
        [System.Diagnostics.Process]::LeaveDebugMode()
    }
    catch {
        Write-Error -Message "Failed to disable Debug Privilege. $_" -Exception $_.Exception
    }
}

<#
.SYNOPSIS
    Get Credentials from Windows Credential Manager.

.EXAMPLE
    Get-StoredCredential -All
    Get all credentials.

.EXAMPLE
    Get-StoredCredential -Filter 'MicrosoftOffice16_Data*'
    Get all credentials that match the filter (Note that the filter must end with an asterisk).
#>
function Get-StoredCredential {
    [CmdletBinding(DefaultParameterSetName = 'NoFilter')]
    param(
        [Parameter(ParameterSetName = 'Filter')]
        # Filter to match TargetName. If not specified, all credentials are returned. Filter must end with an asterisk (*).
        [string]$Filter,
        [Parameter(ParameterSetName = 'NoFilter')]
        # Switch to get extra credential entry using "CRED_ENUMERATE_ALL_CREDENTIALS" flag (Cannot be used together with Filter parameter)
        [switch]$All,
        # Include crendential in the output as Base64 string
        [switch]$IncludeCredential
    )

    $count = 0
    $pCreds = [IntPtr]::Zero

    if ($Filter) {
        # Filter must be followed by an asterisk.
        if (-not $Filter.EndsWith('*')) {
            Write-Error -Message "Filter must end with an asterisk (*)"
            return
        }

        $success = [Win32.Advapi32]::CredEnumerateW($Filter, 0, [ref]$count, [ref]$pCreds)
    }
    else {
        $CRED_ENUMERATE_ALL_CREDENTIALS = 1
        $flags = if ($All) { $CRED_ENUMERATE_ALL_CREDENTIALS } else { 0 }

        $success = [Win32.Advapi32]::CredEnumerateW([IntPtr]::Zero, $flags, [ref]$count, [ref]$pCreds)
    }

    if (-not $success) {
        $ec = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()

        if ($ec -eq [Win32.Error]::ERROR_NOT_FOUND) {
            # No credentials found.
            return
        }

        $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList $ec
        Write-Error -Message "CredEnumerateW failed. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
        return
    }

    Write-Verbose "Found $count credentials"

    for ($i = 0; $i -lt $count; ++$i) {
        # $pCreds is a pointer to an array of pointers to CREDENTIALW structures.
        $pCred = [System.Runtime.Interopservices.Marshal]::ReadIntPtr($pCreds, $i * [IntPtr]::Size)
        $cred = [System.Runtime.InteropServices.Marshal]::PtrToStructure($pCred, [Type][Win32.Advapi32+CREDENTIALW])

        $output = [ordered]@{
            Type       = $cred.Type
            TargetName = $cred.TargetName
            UserName   = $cred.UserName
        }

        if ($IncludeCredential) {
            $output.CredentialBlob = $null

            if ($cred.CredentialBlob -ne [IntPtr]::Zero) {
                $bytes = [System.Array]::CreateInstance([byte], $cred.CredentialBlobSize)
                [System.Runtime.InteropServices.Marshal]::Copy(<# source #>$cred.CredentialBlob, <# destination #>$bytes, <# startIndex #>0, <# length #>$cred.CredentialBlobSize)
                $output.CredentialBlob = [convert]::ToBase64String($bytes)

                # If an ANSI string is assumed:
                # $blob = [System.Runtime.InteropServices.Marshal]::PtrToStringAnsi($cred.CredentialBlob, $cred.CredentialBlobSize)

                # If a UTF-16 string is assumed:
                # $blob = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($cred.CredentialBlob, <# cch #> $cred.CredentialBlobSize / 2)
            }
        }

        [PSCustomObject]$output
    }

    [Win32.Advapi32]::CredFree($pCreds)
}

<#
.SYNOPSIS
    Remove a credential from Windows Credential Manager.

.EXAMPLE
    Get-StoredCredential -Filter "MicrosoftOffice16*" | Remove-StoredCredential
#>
function Remove-StoredCredential {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [string]$TargetName,
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [Win32.Advapi32+CredType]$Type
    )

    process {
        $success = [Win32.Advapi32]::CredDeleteW($TargetName, $Type, <# reserved #>0)

        if (-not $success) {
            $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
            Write-Error -Message "CredDeleteW failed for $TargetName. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
            return
        }

        Write-Verbose "Successfully removed the stored credential for $TargetName"
    }
}

function Download-File {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    [CmdletBinding(PositionalBinding = $false)]
    param (
        [Parameter(Mandatory, Position = 0)]
        # Uri to download
        [string]$Uri,
        [Parameter(Mandatory)]
        # Destination file path
        [string]$OutFile,
        # Used for Write-Progress's Activity parameter. If skipped, no progress report.
        [string]$Activity
    )

    if (-not $Uri.StartsWith('https://', [StringComparison]::OrdinalIgnoreCase)) {
        Write-Error "Only HTTPS is supported"
        return
    }

    $webClient = $null
    $progressChangeId = $null
    $completedId = $null

    $dir = Split-Path $OutFile

    # Directory must exist otherwise WebClient.DownloadFile(Async) fails.
    if (-not (Test-Path $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -ErrorAction Stop
    }

    try {
        $webClient = New-Object System.Net.WebClient
        $start = Get-TimeStamp

        if (-not $Activity) {
            $webClient.DownloadFile($Uri, $OutFile)
        }
        else {
            Write-Progress -Activity $Activity -Status "Starting" -PercentComplete 0
            $waitInterval = [TimeSpan]::FromSeconds(1)
            $progressChangeId = [Guid]::NewGuid().ToString()
            $completedId = [Guid]::NewGuid().ToString()

            Register-ObjectEvent -InputObject $webClient -EventName 'DownloadProgressChanged' -SourceIdentifier $progressChangeId
            Register-ObjectEvent -InputObject $webClient -EventName 'DownloadFileCompleted' -SourceIdentifier $completedId

            $webClient.DownloadFileAsync($Uri, $OutFile)

            while ($true) {
                [System.ComponentModel.AsyncCompletedEventArgs]$completed = Get-Event -SourceIdentifier $completedId -ErrorAction SilentlyContinue `
                | Select-Object -Last 1 -ExpandProperty 'SourceEventArgs'

                if ($completed) {
                    if ($completed.Cancelled -or $completed.Error) {
                        # Remove imcomplete file.
                        Remove-Item -Path $OutFile -ErrorAction SilentlyContinue

                        if ($completed.Cancelled) {
                            Write-Error -Message "Download was cancelled"
                        }
                        elseif ($completed.Error) {
                            Write-Error -Message "WebClient.DownloadFileAsync() failed. $($completed.Error)" -Exception $completed.Error
                        }

                        return
                    }

                    break
                }

                [System.Net.DownloadProgressChangedEventArgs]$progressChanged = Get-Event -SourceIdentifier $progressChangeId -ErrorAction SilentlyContinue `
                | Select-Object -Last 1 -ExpandProperty 'SourceEventArgs'

                if ($progressChanged) {
                    Write-Progress -Activity $Activity -Status "$($progressChanged.ProgressPercentage)% ($($progressChanged.BytesReceived)/$($progressChanged.TotalBytesToReceive))" -PercentComplete $progressChanged.ProgressPercentage
                }

                Start-Sleep -Seconds $waitInterval.TotalSeconds
            }
        }

        [PSCustomObject]@{
            Uri     = $Uri
            OutFile = $OutFile
            Elapsed = Get-Elapsed $start
        }
    }
    catch {
        Write-Error -Message "Failed to download $Uri. $_" -Exception $_.Exception
    }
    finally {
        if ($Activity) {
            Write-Progress -Activity $Activity -Status "Done" -Completed
        }

        if ($progressChangeId) {
            Unregister-Event -SourceIdentifier $progressChangeId -ErrorAction SilentlyContinue
        }

        if ($completedId) {
            Unregister-Event -SourceIdentifier $completedId -ErrorAction SilentlyContinue
        }

        if ($webClient) {
            $webClient.Dispose()
        }
    }
}
<#
.SYNOPSIS
    Save files
.NOTES
    When Copy-Item fails on a single file, it fails the entire operation. This function will continue to copy other files.
#>
function Save-Item {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory, Position = 0)]
        # Path to the items to copy
        [string]$Path,
        # Destination folder path (Renaming by a file path is not supported)
        [Parameter(Mandatory)]
        [string]$Destination,
        # Filter (Forwarded to Get-ChildItem)
        [string]$Filter,
        # Include (Forwarded to Get-ChildItem)
        [string[]]$Include,
        # Exclude (Forwarded to Get-ChildItem)
        [string[]]$Exclude,
        # Include hidden or system files(Add -Force to Get-ChildItem)
        [switch]$IncludeHidden,
        # Recurse (Forwarded to Get-ChildItem)
        [switch]$Recurse,
        [switch]$PassThru
    )

    # Get source directory when recursing so that I know when to create a subdirectory in the destination
    if ($Recurse) {
        $srcItem = Get-Item -Path $Path -ErrorAction SilentlyContinue | Select-Object -First 1

        if (-not $srcItem) {
            Write-Error "$Path is not found"
            return
        }

        if ($srcItem.PSIsContainer) {
            $src = $srcItem.FullName
        }
        else {
            $src = $srcItem.DirectoryName
        }

        $src = $src.TrimEnd('\')
    }

    # Get destination full path.
    # Do not use Convert-Path because it fails when the path does not exist.
    # Do not just use [IO.Path]::GetFullPath() only because it resolves to .NET's current directory, not PowerShell's.
    $Destination = [IO.Path]::GetFullPath([IO.Path]::Combine($PWD.ProviderPath, $Destination)).TrimEnd('\')

    # Without Recurse, Path needs a trailing * in order to use Include or Exclude
    if (-not $Recurse -and ($Include -or $Exclude)) {
        $leaf = Split-Path $Path -Leaf

        if ($leaf.IndexOf('*') -eq -1) {
            $Path = Join-Path $Path -ChildPath '*'
        }
    }

    Get-ChildItem -Path $Path -Filter $Filter -Include $Include -Exclude $Exclude -Force:$IncludeHidden -Recurse:$Recurse -File | & {
        param(
            [Parameter(ValueFromPipeline)]
            [System.IO.FileInfo]$file
        )
        process {
            # If this file is from the destination directory, skip it.
            if ($file.DirectoryName.StartsWith($Destination)) {
                Write-Verbose "Skipping $($file.FullName)"
                return
            }

            $dest = $Destination

            if ($Recurse) {
                $childPath = $file.DirectoryName.SubString($src.Length)

                if ($childPath) {
                    $dest = Join-Path $Destination -ChildPath $childPath
                }
            }

            if (-not (Test-Path $dest)) {
                $null = New-Item -ItemType Directory -Path $dest -ErrorAction Stop
            }

            try {
                # -Force will overwrite even if a hidden file with the same name exits.
                Copy-Item -LiteralPath $file.FullName -Destination $dest -PassThru:$PassThru -Force
            }
            catch {
                Write-Error -Message "Failed to copy '$($file.FullName)'. $_" -Exception $_.Exception
            }
        }
    }
}

function Compress-Folder {
    [CmdletBinding()]
    param(
        # Folder path to compress
        [Parameter(Mandatory = $true)]
        [string]$Path,
        # Destination folder path
        [Parameter(Mandatory = $true)]
        [string]$Destination,
        # Filter for items in $Path
        [string[]]$Filter,
        # DateTime filters
        [DateTime]$FromDateTime,
        [DateTime]$ToDateTime,
        [ValidateSet('Zip', 'Cab')]
        [string]$ArchiveType = 'Zip'
    )

    <#
    .SYNOPSIS
        Create a Zip file using .NET's System.IO.Compression.
    #>
    function New-Zip {
        [CmdletBinding()]
        param(
            # Folder path to compress
            [Parameter(Mandatory = $true)]
            [string]$Path,
            # Destination folder path
            [Parameter(Mandatory = $true)]
            [string]$Destination,
            # Filter for items in $Path
            [string[]]$Filter,
            # DateTime filters
            [DateTime]$FromDateTime,
            [DateTime]$ToDateTime
        )

        if (Test-Path $Path) {
            $Path = Convert-Path -LiteralPath $Path
        }
        else {
            Write-Error "$Path is not found"
            return
        }

        if (-not (Get-Item $Path).PSIsContainer) {
            Write-Error "$Path is not a container"
            return
        }

        # Check if .NET Framework's compression is available.
        try {
            Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
        }
        catch {
            Write-Error -Message "System.IO.Compression is not available. $_" -Exception $_.Exception
            return
        }

        if (Test-Path $Destination) {
            $Destination = Convert-Path -LiteralPath $Destination
        }
        else {
            $Destination = New-Item $Destination -ItemType Directory -ErrorAction Stop | Select-Object -ExpandProperty FullName
        }

        $files = @(
            $Filter | & {
                # Apply filename filters if any. Note: Even if Filter is null, the pipeline will run (unlike foreach keyword)
                param ([Parameter(ValueFromPipeline)]$filter)
                process {
                    Get-ChildItem -LiteralPath $Path -File -Recurse -Force -Filter $filter
                }
            } | & {
                param ([Parameter(ValueFromPipeline)]$file)
                process {
                    if ($FromDateTime -and $file.LastWriteTime -lt $FromDateTime) {
                        return
                    }

                    if ($ToDateTime -and $file.LastWriteTime -gt $ToDateTime) {
                        return
                    }

                    $file
                }
            }
        )

        # If there are no files after filters are applied, bail.
        if ($files.Count -eq 0) {
            Write-Error "There are no files after filters are applied. Server: $env:COMPUTERNAME, Path: $Path, Filter: $Filter, FromDateTime: $FromDateTime, ToDateTime: $ToDateTime"
            return
        }

        # Create a ZIP file
        $zipFileName = Split-Path $Path -Leaf
        $zipFilePath = Join-Path $Destination -ChildPath "$zipFileName.zip"

        if (Test-Path $zipFilePath) {
            # Append a random string to the zip file name.
            $zipFileName = $zipFileName + "_" + [IO.Path]::GetRandomFileName().Substring(0, 8) + '.zip'
            $zipFilePath = Join-Path $Destination $zipFileName
        }

        $zipStream = $zipArchive = $null

        try {
            $null = New-Item $zipFilePath -ItemType file

            $zipStream = New-Object System.IO.FileStream -ArgumentList $zipFilePath, ([IO.FileMode]::Open)
            $zipArchive = New-Object System.IO.Compression.ZipArchive -ArgumentList $zipStream, ([IO.Compression.ZipArchiveMode]::Create)

            $progressInterval = 10
            $prevProgress = - $progressInterval
            $activity = "Creating a zip file $zipFilePath"

            [long]$totalBytes = $files | Measure-Object -Property 'Length' -Sum | Select-Object -ExpandProperty 'Sum'
            [long]$currentBytes = 0

            foreach ($file in $files) {
                $progress = 100 * $currentBytes / $totalBytes

                if ($progress -ge $prevProgress + $progressInterval) {
                    Write-Progress -Activity $activity -Status "Please wait" -PercentComplete $progress
                    $prevProgress = $progress
                }

                $fileStream = $zipEntryStream = $null

                try {
                    $fileStream = New-Object System.IO.FileStream -ArgumentList $file.FullName, ([IO.FileMode]::Open), ([IO.FileAccess]::Read), ([IO.FileShare]::ReadWrite)
                    $zipEntry = $zipArchive.CreateEntry($file.FullName.Substring($Path.TrimEnd('\').Length + 1))
                    $zipEntryStream = $zipEntry.Open()
                    $fileStream.CopyTo($zipEntryStream)

                    $currentBytes += $file.Length
                }
                catch {
                    Write-Error -Message "Failed to add $($file.FullName). $_" -Exception $_.Exception
                }
                finally {
                    if ($fileStream) {
                        $fileStream.Dispose()
                    }

                    if ($zipEntryStream) {
                        $zipEntryStream.Dispose()
                    }
                }
            }
        }
        finally {
            if ($zipArchive) {
                $zipArchive.Dispose()
            }

            if ($zipStream) {
                $zipStream.Dispose()
            }

            Write-Progress -Activity $activity -Status "Done" -Completed
            $archivePath = $zipFilePath
        }

        New-Object PSCustomObject -Property @{
            ArchivePath = $archivePath
        }
    }

    <#
    .SYNOPSIS
        Create a Zip file using Shell.Application COM
    #>
    function New-ZipShell {
        [CmdletBinding()]
        param(
            # Folder path to compress
            [Parameter(Mandatory = $true)]
            [string]$Path,
            # Destination folder path
            [Parameter(Mandatory = $true)]
            [string]$Destination,
            # Filter for items in $Path
            [string[]]$Filter,
            # DateTime filters
            [DateTime]$FromDateTime,
            [DateTime]$ToDateTime
        )

        if (Test-Path $Path) {
            $Path = Convert-Path -LiteralPath $Path
        }
        else {
            Write-Error "$Path is not found"
            return
        }

        if (-not (Get-Item $Path).PSIsContainer) {
            Write-Error "$Path is not a container"
            return
        }

        if (Test-Path $Destination) {
            $Destination = Convert-Path -LiteralPath $Destination
        }
        else {
            $Destination = New-Item $Destination -ItemType Directory -ErrorAction Stop | Select-Object -ExpandProperty FullName
        }

        # If there are no filters to apply, archive the given Path.
        # Otherwise, apply filters and copy the filtered files to a temporary path and archive it.
        if (-not $PSBoundParameters.ContainsKey('Filter') -and -not $PSBoundParameters.ContainsKey('FromDateTime') -and -not $PSBoundParameters.ContainsKey('ToDateTime')) {
            $targetPath = $Path
        }
        else {
            # Apply filters.
            if ($Filter.Count) {
                $files = @(foreach ($f in $Filter) { Get-ChildItem -LiteralPath $Path -Filter $f -Recurse -Force | Where-Object { -not $_.PSIsContainer } })
            }
            else {
                $files = @(Get-ChildItem -LiteralPath $Path -Recurse -Force | Where-Object { -not $_.PSIsContainer })
            }

            if ($PSBoundParameters.ContainsKey('FromDateTime') -and $FromDateTime -ne [DateTime]::MinValue) {
                $files = @($files | Where-Object { $_.LastWriteTime -ge $FromDateTime })
            }

            if ($PSBoundParameters.ContainsKey('ToDateTime') -and $ToDateTime -ne [DateTime]::MaxValue) {
                $files = @($files | Where-Object { $_.LastWriteTime -le $ToDateTime })
            }

            # Remove duplicate by Fullname
            $files = @($files | Group-Object -Property 'FullName' | ForEach-Object { $_.Group | Select-Object -First 1 })

            # If there are no files after filters are applied, bail.
            if ($files.Count -eq 0) {
                Write-Error "There are no files after filters are applied. Server:$env:COMPUTERNAME, Path:$Path, Filter:$Filter, FromDateTime:$FromDateTime, ToDateTime:$ToDateTime"
                return
            }

            # Copy filtered files to a temporary folder
            $tempPath = Join-Path $env:TEMP ([IO.Path]::GetRandomFileName().Substring(0, 8))
            $null = New-Item $tempPath -ItemType Directory

            foreach ($file in $files) {
                $dest = $tempPath
                $subPath = $file.DirectoryName.SubString($Path.Length)
                if ($subPath) {
                    $dest = Join-Path $tempPath $subPath
                    if (-not (Test-Path -LiteralPath $dest)) {
                        $null = New-Item -ItemType Directory -Path $dest
                    }
                }

                try {
                    Copy-Item -LiteralPath $file.FullName -Destination $dest
                }
                catch {
                    Write-Error -Message "Failed to copy $($file.FullName) to a temporary path $dest. $_" -Exception $_.Exception
                }
            }

            $dest = $null
            $targetPath = $tempPath
        }

        Write-Verbose "targetPath:$targetPath"

        # Form the zip file name
        $archiveName = Split-Path $Path -Leaf
        $archivePath = Join-Path $Destination -ChildPath "$archiveName.zip"

        if (Test-Path $archivePath) {
            # Append a random string to the zip file name.
            $archiveName = $archiveName + "_" + [IO.Path]::GetRandomFileName().Substring(0, 8) + '.zip'
            $archivePath = Join-Path $Destination $archiveName
        }

        # Use Shell.Application COM.
        # Create a Zip file manually
        $shellApp = New-Object -ComObject Shell.Application
        Set-Content -LiteralPath $archivePath -Value ("PK" + [char]5 + [char]6 + ("$([char]0)" * 18)) -Encoding Ascii
        (Get-Item $archivePath).IsReadOnly = $false
        $zipFile = $shellApp.NameSpace($archivePath)

        $zipFile.CopyHere($targetPath)

        # Now wait and poll
        $delayMs = 200
        $inProgress = $true
        [System.IO.FileStream]$fileStream = $null
        #Start-Sleep -Milliseconds 3000

        while ($inProgress) {
            Start-Sleep -Milliseconds $delayMs

            $fileStream = $null

            try {
                $fileStream = [IO.File]::Open($archivePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
                $inProgress = $false
            }
            catch {
                # ignore
            }
            finally {
                if ($fileStream) {
                    $fileStream.Dispose()
                }
            }
        }

        if ($tempPath) {
            Remove-Item -LiteralPath $tempPath -Force -Recurse
        }

        $null = [System.Runtime.Interopservices.Marshal]::FinalReleaseComObject($shellApp)

        New-Object PSCustomObject -Property @{
            ArchivePath = $archivePath
        }
    }

    # https://docs.microsoft.com/en-us/windows-server/administration/windows-commands/makecab
    # https://docs.microsoft.com/en-us/previous-versions/bb417343(v=msdn.10)
    function New-Cab {
        [CmdletBinding()]
        param(
            # Folder path to compress
            [Parameter(Mandatory = $true)]
            [string]$Path,
            # Destination folder path
            [Parameter(Mandatory = $true)]
            [string]$Destination,
            # Filter for items in $Path
            [string[]]$Filter,
            # DateTime filters
            [DateTime]$FromDateTime,
            [DateTime]$ToDateTime,
            [ValidateSet('MSZIP', 'LZX')]
            [string]$CompressionType = 'LZX'
        )

        if (Test-Path -LiteralPath $Path) {
            $Path = Convert-Path -LiteralPath $Path
        }
        else {
            Write-Error "Failed to find $Path"
            return
        }

        if (-not (Get-Item $Path).PSIsContainer) {
            Write-Error "$Path is not a container"
            return
        }

        if (Test-Path $Destination) {
            $Destination = Convert-Path -LiteralPath $Destination
        }
        else {
            $Destination = New-Item $Destination -ItemType Directory -ErrorAction Stop | Select-Object -ExpandProperty FullName
        }

        if ($Filter.Count) {
            $files = @(foreach ($f in $Filter) { Get-ChildItem -LiteralPath $Path -Filter $f -Recurse -Force | Where-Object { -not $_.PSIsContainer } })
        }
        else {
            $files = @(Get-ChildItem -LiteralPath $Path -Recurse -Force | Where-Object { -not $_.PSIsContainer })
        }

        if ($PSBoundParameters.ContainsKey('FromDateTime') -and $FromDateTime -ne [DateTime]::MinValue) {
            $files = @($files | Where-Object { $_.LastWriteTime -ge $FromDateTime })
        }

        if ($PSBoundParameters.ContainsKey('ToDateTime') -and $ToDateTime -ne [DateTime]::MaxValue) {
            $files = @($files | Where-Object { $_.LastWriteTime -le $ToDateTime })
        }

        # Remove duplicate by Fullname
        $files = @($files | Group-Object -Property 'FullName' | ForEach-Object { $_.Group | Select-Object -First 1 })

        if ($files.Count -eq 0) {
            Write-Error "There are no files after filters are applied. Server:$env:COMPUTERNAME, Path:$Path, Filter:$Filter, FromDateTime:$FromDateTime, ToDateTime:$ToDateTime"
            return
        }

        # Create a directive file (ddf)
        $ddfFile = Join-Path $env:TEMP $([IO.Path]::GetRandomFileName().Substring(0, 8) + ".ddf")
        $ddfStream = [IO.File]::OpenWrite($ddfFile)
        $ddfStream.Position = 0
        $ddfWriter = New-Object System.IO.StreamWriter($ddfStream)
        $ddfWrittenCount = 0
        $currentDir = $Path

        foreach ($file in $files) {
            # Make sure the file not locked by another process. Otherwise makecab would fail.
            $skip = $false
            try {
                $fileStream = [IO.File]::OpenRead($file.FullName)
            }
            catch {
                $skip = $true
            }
            finally {
                if ($fileStream) {
                    $fileStream.Dispose()
                }
            }

            if ($skip) {
                continue
            }

            if ($file.DirectoryName -ne $currentDir) {

                $subPath = $file.DirectoryName.SubString($Path.TrimEnd('\').Length + 1)
                $ddfWriter.WriteLine(".Set DestinationDir=`"$subPath`"")
                $currentDir = $file.DirectoryName
            }

            $ddfWriter.WriteLine("`"$($file.FullName)`"")
            $ddfWrittenCount++
        }

        if ($ddfWriter) {
            $ddfWriter.Dispose()
        }

        # There are no files to archive. This is not necessarily an error, but write as an error for the caller.
        if ($ddfWrittenCount -eq 0) {
            Write-Error -Message "There are $($files.Count) files in $Path, but none can be opened"
            return
        }

        $cabName = Split-Path $Path -Leaf
        $cabFilePath = Join-Path $Destination -ChildPath "$cabName.cab"

        if (Test-Path $cabFilePath) {
            # Append a random string to the cab file name.
            $cabName = $cabName + "_" + [IO.Path]::GetRandomFileName().Substring(0, 8)
            $cabFilePath = Join-Path $Destination "$cabName.cab"
        }

        Write-Progress -Activity "Creating a cab file" -Status "Please wait" -PercentComplete -1
        $err = $($stdout = & makecab.exe /D CompressionType=$CompressionType /D CabinetNameTemplate="$cabName.cab" /D DiskDirectoryTemplate=CDROM /D DiskDirectory1=$Destination /D MaxDiskSize=0 /D RptFileName=nul /D InfFileName=nul /F $ddfFile) 2>&1
        Remove-Item $ddfFile -Force
        Write-Progress -Activity "Creating a cab file" -Status "Done" -Completed

        if ($LASTEXITCODE -ne 0) {
            Write-Error "MakeCab.exe failed; exitCode:$LASTEXITCODE; stdout:`"$stdout`"; Error:$err"
            return
        }

        New-Object PSCustomObject -Property @{
            ArchivePath = $cabFilePath
            # Message = $stdout
        }
    }

    # Here's main body of Compress-Folder
    if ($FromDateTime -and $ToDateTime -and $FromDateTime -gt $ToDateTime) {
        Write-Error "FromDateTime must be less than or equal to ToDateTime"
        return
    }

    switch ($ArchiveType) {
        'Zip' {
            if ($PSVersionTable.PSVersion.Major -gt 2) {
                $compressCmd = Get-Command 'New-Zip'
            }
            else {
                $compressCmd = Get-Command 'New-ZipShell'
            }
            break
        }
        'Cab' {
            $compressCmd = Get-Command 'New-Cab'
            break
        }
    }

    $params = @{}

    foreach ($paramKvp in $PSBoundParameters.GetEnumerator()) {
        if ($compressCmd.Parameters.ContainsKey($paramKvp.Key)) {
            $params.Add($paramKvp.Key, $paramKvp.Value)
        }
    }

    & $compressCmd @params
}

<#
.SYNOPSIS
    Enable Event Log. This command returns a previous configuration
#>
function Enable-EventLog {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$EventName,
        # Max size in bytes (Default:20MB)
        [int]$MaxSize = 20971520
    )

    # Get the current configuration
    $([xml]$configXml = wevtutil.exe get-log $EventName /format:xml) 2>&1 | ForEach-Object {
        Write-Error -ErrorRecord $_
    }

    if (-not $configXml) {
        return
    }

    # Values are not parsed and kept as string on purpose
    $config = [PSCustomObject]@{
        Name       = $EventName
        Enabled    = $configXml.channel.enabled
        Retention  = $configXml.channel.logging.retention
        AutoBackup = $configXml.channel.logging.autoBackup
        MaxSize    = $configXml.channel.logging.maxSize
    }

    $errs = $($null = wevtutil.exe set-log $EventName /enabled:true /retention:false /maxsize:$MaxSize /quiet:true) 2>&1

    if ($errs) {
        $errs | ForEach-Object { Write-Error -ErrorRecord $_ }
        return
    }

    $config
}

function Disable-EventLog {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$EventName
    )

    $($null = wevtutil.exe set-log $EventName /enabled:false /retention:false /quiet:true) 2>&1 | ForEach-Object {
        Write-Error -ErrorRecord $_
    }
}

<#
.SYNOPSIS
    Restore Event Log configuration using the output of Enable-EventLog
#>
function Restore-EventLog {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        $Configuration
    )

    process {
        $evtArgs = @(
            'set-log'
            $Configuration.Name

            # Use interporated strings here so that there is no space inside "/key:value"
            "/enabled:$($Configuration.Enabled)"
            "/retention:$($Configuration.Retention)"
            "/maxsize:$($Configuration.MaxSize)"
            '/quiet:true'
        )

        $errs = $($null = wevtutil.exe $evtArgs) 2>&1

        if ($errs) {
            foreach ($err in $errs) {
                Write-Error -ErrorRecord $err
            }

            return
        }

        Write-Log "Event Log config is restored for $($Configuration.Name). Enabled:$($Configuration.Enabled), MaxSize:$($Configuration.MaxSize)"
    }
}

function Add-EventLogConfigCache {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        $Configuration
    )

    begin {
        if ($null -eq $Script:EventLogConfigCache) {
            $Script:EventLogConfigCache = @{}
        }
    }

    process {
        if (-not $Script:EventLogConfigCache.ContainsKey($_.Name)) {
            $Script:EventLogConfigCache.Add($_.Name, $_)
        }
    }
}

function Get-EventLogConfigCache {
    [CmdletBinding()]
    param()

    if ($Script:EventLogConfigCache.Count -gt 0) {
        $Script:EventLogConfigCache.Values
    }
}

function Clear-EventLogConfigCache {
    if ($Script:EventLogConfigCache) {
        $Script:EventLogConfigCache.Clear()
    }
}

function Enable-WamEventLog {
    [CmdletBinding(PositionalBinding = $false)]
    param()

    & {
        Enable-EventLog 'Microsoft-Windows-WebAuth/Operational'
        Enable-EventLog 'Microsoft-Windows-WebAuthN/Operational'
        Enable-EventLog 'Microsoft-Windows-AAD/Operational'
        Enable-EventLog 'Microsoft-Windows-AAD/Analytic'
    } | Add-EventLogConfigCache
}

function Disable-WamEventLog {
    [CmdletBinding(PositionalBinding = $false)]
    param()

    Disable-EventLog 'Microsoft-Windows-WebAuth/Operational'
    Disable-EventLog 'Microsoft-Windows-WebAuthN/Operational'
    Disable-EventLog 'Microsoft-Windows-AAD/Analytic'
    Disable-EventLog 'Microsoft-Windows-AAD/Operational'
}

function Start-WamTrace {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$Path,
        [string]$FileName = "WAM_$(Get-DateTimeString).etl",
        [string]$SessionName = 'WamTrace',
        [ValidateSet('NewFile', 'Circular')]
        [string]$LogFileMode = 'NewFile',
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MaxFileSizeMB = 256
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    # Create a provider listing
    $providerFile = Join-Path $Path -ChildPath 'wam.prov'
    Set-Content -LiteralPath $providerFile -Value $WamProviders -Encoding Ascii -ErrorAction Stop

    switch ($LogFileMode) {
        'NewFile' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_NEWFILE) -join ','

            # In order to use newfile, file name must contain "%d"
            if ($FileName -notlike "*%d*") {
                $FileName = [System.IO.Path]::GetFileNameWithoutExtension($FileName) + "_%d.etl"
            }
            break
        }

        'Circular' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_CIRCULAR) -join ','

            if (-not $PSBoundParameters.ContainsKey('MaxFileSizeMB')) {
                $MaxFileSizeMB = 2048
            }
            break
        }
    }

    $traceFile = Join-Path $Path -ChildPath $FileName

    Write-Log "Starting a WAM trace"
    $err = $($stdout = Invoke-Command {
            $ErrorActionPreference = 'Continue'
            & logman.exe start trace $SessionName -pf $providerFile -o $traceFile -bs 128 -max $MaxFileSizeMB -mode $mode -ets
        }) 2>&1

    if ($err -or $LASTEXITCODE -ne 0) {
        Write-Error "logman failed. exit code:$LASTEXITCODE; stdout:`"$stdout`"; error:`"$err`""
        return
    }
}

function Stop-WamTrace {
    [CmdletBinding()]
    param(
        $SessionName = 'WamTrace'
    )

    Write-Log "Stopping $SessionName"
    $null = Stop-EtwSession $SessionName
}

function Start-OutlookTrace {
    [CmdletBinding(SupportsShouldProcess = $true, PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$Path,
        [string]$FileName = "Outlook_$(Get-DateTimeString).etl",
        [string]$SessionName = 'OutlookTrace',
        [ValidateSet('NewFile', 'Circular')]
        [string]$LogFileMode = 'NewFile',
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MaxFileSizeMB = 256
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -Literal $Path
    $providerFile = Join-Path $Path -ChildPath 'Office.prov'
    $officeInfo = Get-OfficeInfo -ErrorAction Stop
    $major = $officeInfo.Version.Split('.')[0] -as [int]
    Write-Log "Creating a provider listing according to the version $major"

    $providers = switch ($major) {
        14 { $Outlook2010Providers; break }
        15 { $Outlook2013Providers; break }
        16 { $Outlook2016Providers; break }
        default { throw "Couldn't find the version from $_" }
    }

    Set-Content -LiteralPath $providerFile -Value $providers -Encoding Ascii -ErrorAction Stop
    Add-Content -LiteralPath $providerFile -Value $ShellExecuteProvider -Encoding Ascii -ErrorAction Stop

    # Configure log file mode, filename, and max file size if necessary.
    switch ($LogFileMode) {
        'NewFile' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_NEWFILE) -join ','

            # In order to use newfile, file name must contain "%d"
            if ($FileName -notlike "*%d*") {
                $FileName = [System.IO.Path]::GetFileNameWithoutExtension($FileName) + "_%d.etl"
            }
            break
        }

        'Circular' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_CIRCULAR) -join ','

            if (-not $PSBoundParameters.ContainsKey('MaxFileSizeMB')) {
                $MaxFileSizeMB = 2048
            }
            break
        }
    }

    $traceFile = Join-Path $Path -ChildPath $FileName

    if ($PSCmdlet.ShouldProcess($env:COMPUTERNAME, 'Starting an ETW session')) {
        Write-Log "Starting an Outlook trace. SessionName:`"$SessionName`", traceFile:`"$traceFile`", logFileMode:`"$mode`", maxFileSize:`"$MaxFileSizeMB`""

        $err = $($stdout = Invoke-Command {
                $ErrorActionPreference = 'Continue'
                & logman.exe start trace $SessionName -pf $providerFile -o $traceFile -bs 128 -max $MaxFileSizeMB -mode $mode -ets
            }) 2>&1

        if ($err -or $LASTEXITCODE -ne 0) {
            Write-Error "logman failed. exit code:$LASTEXITCODE; stdout:`"$stdout`"; error:`"$err`""
            return
        }
    }
}

function Stop-OutlookTrace {
    [CmdletBinding()]
    param(
        $SessionName = 'OutlookTrace'
    )

    Write-Log "Stopping $SessionName"
    $null = Stop-EtwSession $SessionName
}

function Start-NetshTrace {
    [CmdletBinding()]
    param (
        [parameter(Mandatory = $true)]
        $Path,
        $FileName = "Netsh_$(Get-DateTimeString).etl",
        [ValidateSet('None', 'Mini', 'Full')]
        $ReportMode = 'None'
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    # Use "InternetClient_dbg" for Win10
    $win32OS = Get-CimInstance Win32_OperatingSystem
    $osMajor = $win32OS.Version.Split(".")[0] -as [int]
    $win32OS.Dispose()

    if ($osMajor -ge 10) {
        $scenario = "InternetClient_dbg"
    }
    else {
        $scenario = "InternetClient"
    }

    if ($env:PROCESSOR_ARCHITEW6432) {
        $netshexe = Join-Path $env:SystemRoot 'SysNative\netsh.exe'
    }
    else {
        $netshexe = Join-Path $env:SystemRoot 'System32\netsh.exe'
    }

    if (-not (Get-Command $netshexe -ErrorAction SilentlyContinue)) {
        Write-Error "Cannot find $netshexe"
        return
    }

    Write-Log "Clearing dns cache"
    $null = & ipconfig.exe /flushdns

    Write-Log "Starting a netsh trace"
    $traceFile = Join-Path $Path -ChildPath $FileName
    $err = $($stdout = Invoke-Command {
            $ErrorActionPreference = 'Continue'
            & $netshexe trace start scenario=$scenario capture=yes tracefile="`"$traceFile`"" overwrite=yes maxSize=2048 # correlation=yes
        }) 2>&1

    if ($err -or $LASTEXITCODE -ne 0) {
        Write-Error "netsh failed.`nexit code:$LASTEXITCODE; stdout:$stdout; error:$err"
        return
    }

    # Even with "report=no" (by default), "HKEY_CURRENT_USER\System\CurrentControlSet\Control\NetTrace\Session\MiniReportEnabled" might be set to 1.
    # (This depends on Win10 version with a scenario. For InternetClient_dbg scenario, Win10 2004 and above does not generate mini report).
    # In order to suppress generating a minireport (i.e. C:\Windows\System32\gatherNetworkInfo.vbs), set MiniReportEnabled to 0 before netsh trace stop.
    # * You could set "report=disabled", but if you want the mini report specifically (not Full report), you need to manually configure the registry value.
    $netshRegPath = 'HKCU:\System\CurrentControlSet\Control\NetTrace\Session\'
    switch ($ReportMode) {
        'None' { Set-ItemProperty -Path $netshRegPath -Name 'MiniReportEnabled' -Type DWord -Value 0; break }
        'Mini' { Set-ItemProperty -Path $netshRegPath -Name 'MiniReportEnabled' -Type DWord -Value 1; break }
        'Full' { Set-ItemProperty -Path $netshRegPath -Name 'ReportEnabled' -Type DWord -Value 1; break }
    }

    Write-Log "ReportMode $ReportMode is configured"
}

function Stop-NetshTrace {
    [CmdletBinding()]
    param (
        $SessionName = "NetTrace"
    )

    # Netsh session might not be found right after it started. So repeat with some delay (currently 1 + 2 + 3 = 6 seconds max).
    $maxRetry = 3
    $retry = 0
    $sessionFound = $false

    while ($retry -le $maxRetry -and -not $sessionFound) {
        if ($retry) {
            Write-Log "$SessionName was not found. Retrying after $retry seconds"
            Start-Sleep -Seconds $retry
        }

        $sessions = @(Get-EtwSession | Where-Object { $_.SessionName -like "*$SessionName*" })

        if ($sessions.Count -eq 1) {
            $SessionName = $sessions[0].SessionName
            $sessionFound = $true
            break
        }
        elseif ($sessions.Count -gt 1) {
            Write-Error "Found multiple sessions matching $SessionName"
            return
        }

        ++$retry
    }

    if (-not $sessionFound) {
        Write-Error "Cannot find a netsh trace session"
        return
    }

    # Get a netsh trace report mode
    $sessionProps = Get-ItemProperty 'HKCU:\System\CurrentControlSet\Control\NetTrace\Session\'
    $reportMode = 'None'

    if ($sessionProps.ReportEnabled) {
        $reportMode = 'Full'
    }
    elseif ($sessionProps.MiniReportEnabled) {
        $reportMode = 'Mini'
    }

    Write-Log "ReportMode $reportMode is found"

    if ($reportMode -ne 'None') {
        Write-Progress -Activity "Stopping netsh trace" -Status "This might take a while. Generating a $reportMode Report" -PercentComplete -1
    }

    if ($env:PROCESSOR_ARCHITEW6432) {
        $netshexe = Join-Path $env:SystemRoot 'SysNative\netsh.exe'
    }
    else {
        $netshexe = Join-Path $env:SystemRoot 'System32\netsh.exe'
    }

    if (-not (Get-Command $netshexe -ErrorAction SilentlyContinue)) {
        Write-Error "Cannot find $netshexe"
        return
    }

    Write-Log "Stopping $SessionName with netsh trace stop"

    $err = $($stdout = Invoke-Command {
            $ErrorActionPreference = 'Continue'
            & $netshexe trace stop
        }) 2>&1

    if ($err -or $LASTEXITCODE -ne 0) {
        Write-Log "Failed to stop netsh trace ($SessionName). exit code:$LASTEXITCODE; stdout:$stdout; error:$err" -Category Warning
        Write-Log "Stopping with Stop-EtwSession"
        $null = Stop-EtwSession -SessionName $SessionName
    }

    if ($reportMode -ne 'None') {
        Write-Progress -Activity "Stopping netsh trace" -Status "Done" -Completed
    }
}

function Get-EtwSession {
    [CmdletBinding()]
    param()

    try {
        [Win32.Advapi32]::QueryAllTraces()
    }
    catch {
        Write-Error -Message "QueryAllTraces failed. $_" -Exception $_.Exception
    }
}

function Stop-EtwSession {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$SessionName
    )

    try {
        [Win32.Advapi32]::StopTrace($SessionName)
    }
    catch {
        Write-Error -Message "StopTrace for $SessionName failed. $_" -Exception $_.Exception
    }
}

<#
.SYNOPSIS
    Test if PSR is available. This command also checks if PSR is disable by policy.
#>
function Test-PSR {
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    if (-not (Get-Command 'psr.exe' -ErrorAction SilentlyContinue)) {
        Write-Error "psr.exe is not available"
        return $false
    }

    # If PSR is disabled by policy, bail (With admin privilege, it might be possible to change the reg value, but let's respect the policy).
    # https://learn.microsoft.com/en-us/windows/client-management/mdm/policy-csp-admx-appcompat
    $appCompat = Get-ItemProperty 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\AppCompat' -Name 'DisableUAR' -ErrorAction SilentlyContinue

    if ($appCompat.DisableUAR) {
        Write-Error "PSR (Problem Steps Recorder) is disabled by policy. HKLM\SOFTWARE\Policies\Microsoft\Windows\AppCompat\DisableUAR is set to $($appCompat.DisableUAR)"
        return $false
    }

    $true
}

function Start-PSR {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path,
        $FileName = "PSR.mht",
        [switch]$ShowGUI
    )

    if (-not (Test-PSR)) {
        return
    }

    # Make sure psr isn't running already.
    $processes = @(Get-Process psr -ErrorAction SilentlyContinue)

    if ($processes.Count -gt 0) {
        Write-Error "PSR is already running (PID:$($processes.ID -join ','))"
        return
    }

    if (-not (Test-Path $Path -ErrorAction Stop)) {
        $null = New-Item -ItemType Directory $Path -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    # File name must be ***.mht
    if ([IO.Path]::GetExtension($FileName) -ne ".mht") {
        $FileName = [IO.Path]::GetFileNameWithoutExtension($FileName) + '.mht'
    }

    # For Win7, maxsc is 100
    $maxScreenshotCount = 100

    $win32OS = Get-CimInstance Win32_OperatingSystem
    $osMajor = $win32OS.Version.Split(".")[0] -as [int]
    $osMinor = $win32OS.Version.Split(".")[1] -as [int]
    $win32OS.Dispose()

    if ($osMajor -gt 6 -or ($osMajor -eq 6 -and $osMinor -ge 3)) {
        $maxScreenshotCount = 300
    }

    $outputFile = Join-Path $Path -ChildPath $FileName

    if ($outputFile.IndexOf(' ') -ge 0) {
        $outputFile = "`"$outputFile`""
    }

    $psrArgs = @(
        '/start', '/maxsc', $maxScreenshotCount, '/maxlogsize', '10', '/output', $outputFile, '/exitonsave', '1', '/noarc', '1'

        if (-not $ShowGUI) {
            '/gui 0'
        }
    )

    $err = $($process = Start-Process 'psr' -ArgumentList $psrArgs -PassThru) 2>&1 | Select-Object -First 1

    if (-not $process -or $process.HasExited) {
        Write-Error -Message "PSR failed to start. $err" -Exception $err.Exception
        return
    }

    # Why access Handle? To make ExitTime, ExitCode etc available. See blow:
    # https://stackoverflow.com/questions/10262231/obtaining-exitcode-using-start-process-and-waitforexit-instead-of-wait/23797762#23797762
    $null = $process.Handle

    Write-Log "PSR (PID:$($process.Id)) started $(if ($ShowGUI) {'with UI'} else {'without UI'}). maxScreenshotCount:$maxScreenshotCount"

    [PSCustomObject]@{
        Process = $process
    }
}

function Stop-PSR {
    [CmdletBinding()]
    param (
        # Object returned from Start-PSR
        $StartResult
    )

    if ($StartResult) {
        $currentInstance = $StartResult.Process

        try {
            # WaitForExit(0) is used here instead of HasExited in order to detect the following 2 conditions with one shot:
            # 1. The actual process has exited already, but System.Diagnostics.Process has not been disposed yet.
            # 2. System.Diagnostics.Process has been disposed (i.e. invalid input). WaitForExit() throws an exception "No process is associated with this object".
            if ($currentInstance.WaitForExit(0)) {
                Write-Error "psr.exe (PID:$($currentInstance.Id)) has already exited. ExitTime:$($currentInstance.ExitTime), ExitCode:$($currentInstance.ExitCode)"
                $currentInstance.Dispose()
                return
            }
        }
        catch {
            Write-Error -Message "Process object passed by StartResult parameter has been disposed already. $_" -Exception $_.Exception
            return
        }
    }
    else {
        $processes = @(Get-Process -Name psr -ErrorAction SilentlyContinue)

        if ($processes.Count -eq 0) {
            Write-Error 'Cannot find psr.exe process'
            return
        }
        elseif ($processes.Count -eq 1) {
            $currentInstance = $processes[0]
            $null = $currentInstance.Handle
        }
        elseif ($processes.Count -gt 1) {
            # Unexpected to find multiple psr.exe instances.
            Write-Log "There are $($processes.Count) instances of psr.exe (PID:$($processes.ID -join ','))"
            $processes | ForEach-Object { if ($_.Dispose) { $_.Dispose() } }
            return
        }
    }

    # "psr /stop" creates a new instance of psr.exe and it stops the instance currently running.
    $err = $($stopInstance = Start-Process 'psr' -ArgumentList '/stop' -PassThru) 2>&1 | Select-Object -First 1

    if (-not $stopInstance) {
        Write-Error -Message "Failed to run psr.exe /stop. $err" -Exception $err.Exception
        return
    }

    # Do not use Wait-Process here because it can fail with Access Denied when running as non-admin
    $currentInstance.WaitForExit()
    Write-Log "PSR (PID:$($currentInstance.Id)) stopped. ExitCode:$($currentInstance.ExitCode)"

    if ($currentInstance.Dispose) {
        $currentInstance.Dispose()
    }

    try {
        if ($stopInstance.WaitForExit(1000)) {
            return
        }

        # When there were no clicks, the instance of 'psr /stop' remains after the existing instance exits. This causes a hang.
        # The existing instance is supposed to signal an event which 'psr /stop' instance waits for. But it seems this does not happen when there were no clicks.
        # So to avoid this, the following code manually signals the event so that 'psr /stop' shuts down.
        if (-not $stopInstance.HasExited) {
            $PSR_CLEANUP_COMPLETED = '{CD3E5009-5C9D-4E9B-B5B6-CAE1D8799AE3}'
            $h = [System.Threading.EventWaitHandle]::OpenExisting($PSR_CLEANUP_COMPLETED)
            $null = $h.Set()
            Write-Log "PSR_CLEANUP_COMPLETED was manually signaled"
            $stopInstance.WaitForExit()
        }
    }
    catch {
        Write-Log -ErrorRecord $_
    }
    finally {
        if ($stopInstance.Dispose) {
            $stopInstance.Dispose()
        }
    }
}

function Save-EventLog {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $Path
    )

    # Need admin rights to archive event logs.
    if (-not (Test-RunAsAdministrator)) {
        Write-Error "Please run as administrator"
        return
    }

    # If this command is run by itself (not from Collect-OutlookInfo), need to create a runspace pool.
    if (-not $Script:RunspacePool) {
        Open-TaskRunspace
        $runspaceOpened = $true
    }

    if (-not (Test-Path $Path -ErrorAction Stop)) {
        $null = New-Item -ItemType directory $Path
    }
    $Path = Convert-Path -LiteralPath $Path

    $logs = @(
        'Application'
        'System'
        (wevtutil el) -match "Microsoft-Windows-Windows Firewall With Advanced Security|AAD|Microsoft-Windows-Bits-Client|WebAuth|CAPI2|AppLocker|AppxPackaging|AppXDeployment/|AppXDeploymentServer/|Microsoft-Windows-Windows Defender|Microsoft-Windows-DNS-Client/Operational"
    )

    $tasks = @(
        foreach ($log in $logs) {
            $fileName = $log.Replace('/', '_') + '.evtx'
            $filePath = Join-Path $Path -ChildPath $fileName
            Write-Log "Saving '$log' to $filePath"

            Start-Task -Name 'EventLogExportTask' -ScriptBlock {
                param ($Log, $FilePath)
                wevtutil export-log $Log $FilePath /ow
                wevtutil archive-log $FilePath
            } -ArgumentList @{Log = $log; FilePath = $filePath }
        }
    )

    $tasks | Receive-Task -AutoRemoveTask

    if ($Local:runspaceOpened) {
        Close-TaskRunspace
    }
}

function Get-InstalledProgram {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    & {
        'Registry::HKLM\Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
        'Registry::HKLM\Software\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
        Join-Path $userRegRoot 'Software\Microsoft\Windows\CurrentVersion\Uninstall\*'
        Join-Path $userRegRoot 'Software\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*'
    } |
    Get-ItemProperty |
    & {
        process {
            if ($_.DisplayName) {
                $installedDate = $null

                if ($_.InstallDate) {
                    # Usually InstallDate has format "yyyyMMdd" (e.g. "20260415").
                    # However, sometimes it looks like "Tue Jan 27 08:26:13 2026". Ignore error case for now.
                    $year = $_.InstallDate.Substring(0, 4)
                    $month = $_.InstallDate.Substring(4, 2)
                    $day = $_.InstallDate.Substring(6, 2)

                    try {
                        $installedDate = New-Object DateTime -ArgumentList $year, $month, $day
                    }
                    catch {
                        # ignore
                    }
                }

                [PSCustomObject]@{
                    Name            = $_.DisplayName
                    Publisher       = $_.Publisher
                    InstalledOn     = if ($installedDate) { $installedDate.ToString('yyyy-MM-dd') } else { $null }
                    EstimatedSize   = $_.EstimatedSize
                    Version         = $_.DisplayVersion
                    InstallLocation = $_.InstallLocation
                    UninstallString = $_.UninstallString
                    DisplayIcon     = $_.DisplayIcon
                    Path            = Convert-Path $_.PSPath
                }
            }
        }
    }
}

function Get-InstalledUpdate {
    [CmdletBinding()]
    param()

    # Ask items in AppUpdatesFolder from Shell
    # FOLDERID_AppUpdates == a305ce99-f527-492b-8b1a-7e76fa98d6e4
    $shell = $appUpdates = $null

    try {
        $shell = New-Object -ComObject Shell.Application
        $appUpdates = $shell.NameSpace('Shell:AppUpdatesFolder')
        if ($null -eq $appUpdates) {
            Write-Log "Cannot obtain Shell:AppUpdatesFolder. Probabliy 32bit PowerShell is used on 64bit OS"
            Write-Error "Cannot obtain Shell:AppUpdatesFolder"
            return
        }

        $items = $appUpdates.Items()

        foreach ($item in $items) {
            # Raw installedOn includes 0x0e20 (0x200E Left-to-Right char). Remove them.
            $installedOnRaw = $appUpdates.GetDetailsOf($item, 12)
            $installedOn = $null

            if ($installedOnRaw) {
                try {
                    $installedOn = New-Object string -ArgumentList (, $($installedOnRaw.ToCharArray() | Where-Object { $_ -lt 128 }))
                }
                catch {
                    Write-Error -ErrorRecord $_
                }
            }

            # https://docs.microsoft.com/en-us/windows/win32/shell/folder-getdetailsof
            [PSCustomObject]@{
                Name        = $item.Name
                Program     = $appUpdates.GetDetailsOf($item, 2)
                Version     = $appUpdates.GetDetailsOf($item, 3)
                Publisher   = $appUpdates.GetDetailsOf($item, 4)
                URL         = $appUpdates.GetDetailsOf($item, 7)
                InstalledOn = $installedOn
            }

            $null = [System.Runtime.Interopservices.Marshal]::FinalReleaseComObject($item)
        }
    }
    finally {
        if ($appUpdates) {
            $null = [System.Runtime.Interopservices.Marshal]::FinalReleaseComObject($appUpdates)
        }

        if ($shell) {
            $null = [System.Runtime.Interopservices.Marshal]::FinalReleaseComObject($shell)
        }
    }
}

function Resolve-User {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Position = 0, Mandatory = $true)]
        # User Name or SID
        [string]$Identity
    )

    if ($null -eq $Script:ResolveCache) {
        $Script:ResolveCache = @{}
    }

    # Return the cached entry if available.
    if ($Script:ResolveCache.ContainsKey($Identity)) {
        $Script:ResolveCache[$Identity]
        return
    }

    # Note:WMI Win32_UserAccount can be very slow. I'm avoiding here.
    # Get-WmiObject -Class Win32_UserAccount -Filter "Name = '$userName'"

    $sid = $account = $null

    # Is SID?
    try {
        $sid = New-Object System.Security.Principal.SecurityIdentifier($Identity)
        $account = $sid.Translate([System.Security.Principal.NTAccount])
    }
    catch {
        # Ignore
    }

    # If not SID, then must be the account name
    if (-not $sid) {
        try {
            $account = New-Object System.Security.Principal.NTAccount($Identity)
            $sid = $account.Translate([System.Security.Principal.SecurityIdentifier])

            # Translate from SID to acccount so that the account name is more complete (domain\name)
            $account = $sid.Translate([System.Security.Principal.NTAccount])
        }
        catch {
            # Ignore
        }
    }

    if ($null -eq $sid -or $null -eq $account) {
        Write-Error "Cannot resolve $Identity"
        return
    }

    $resolved = [PSCustomObject]@{
        Name = $account.ToString()
        Sid  = $sid.ToString()
    } | Add-Member -MemberType ScriptMethod -Name 'ToString' -Value { $this.Name } -Force -PassThru

    # Add to cache
    if (-not $Script:ResolveCache.ContainsKey($resolved.Name)) {
        $Script:ResolveCache.Add($resolved.Name, $resolved)
    }

    if (-not $Script:ResolveCache.ContainsKey($resolved.Sid)) {
        $Script:ResolveCache.Add($resolved.Sid, $resolved)
    }

    $resolved
}

function Get-LogonUser {
    [CmdletBinding()]
    param()

    # Find unique users of explorer.exe instances.
    Get-CimInstance Win32_Process -Filter 'Name = "explorer.exe"' | & {
        param([Parameter(ValueFromPipeline)]$win32Process)

        begin { $usersCache = @{} }

        process {
            try {
                $owner = $win32Process | Get-ProcessOwner

                if (-not $owner) {
                    Write-Verbose "Cannot obtain the owner of explorer (PID $($win32Process.ProcessId)). Probably you are runnning without admin privilege"
                    return
                }

                if ($usersCache.ContainsKey($owner.Sid)) {
                    return
                }

                $usersCache.Add($owner.Sid, $null)
                $owner
            }
            finally {
                $win32Process.Dispose()
            }
        }
    }
}

function Get-ProcessOwner {
    [CmdletBinding()]
    param(
        [Parameter(ParameterSetName = 'Id', Mandatory, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('ProcessId')]
        [int]$Id,
        [Parameter(ParameterSetName = 'Win32Process', Mandatory, ValueFromPipeline)]
        # CimInstance of Win32_Process (Technically this parameter is not necessary because "ProcessId" alias can match, but it helps to speed up by skipping Get-CimInstance, which is quite slow)
        [Microsoft.Management.Infrastructure.CimInstance]$Win32Process
    )

    process {
        if (-not $Win32Process) {
            $Win32Process = Get-CimInstance Win32_Process -Filter "ProcessId = $Id"
            $needDispose = $true
        }

        # Note: If the process is null or has exited, GetOwnerSid emits non-terminating error. Ignore this error.
        $null = $($owner = Invoke-CimMethod -InputObject $Win32Process -MethodName 'GetOwnerSid') 2>&1

        if ($owner.ReturnValue -eq 0) {
            Resolve-User $owner.Sid
        }

        if ($Win32Process -and $needDispose) {
            $Win32Process.Dispose()
        }
    }
}

<#
.SYNOPSIS
Get a given local user's registry root. If User is empty, it just returns HKCU.
#>
function Get-UserRegistryRoot {
    [CmdletBinding()]
    param(
        # User name or SID
        [string]$User
    )

    if ($User) {
        $resolvedUser = Resolve-User $User

        if (-not $resolvedUser) {
            return
        }

        $userRegRoot = "Registry::HKEY_USERS\$($resolvedUser.Sid)"

        if (-not (Test-Path $userRegRoot)) {
            Write-Error "Cannot find $userRegRoot"
            return
        }
    }
    else {
        Write-Log "User is empty. Use Registry::HKCU"
        $userRegRoot = 'Registry::HKCU'
    }

    $userRegRoot
}

<#
.SYNOPSIS
Get a given user's profile path (i.e. same as USERPROFILE environment variable)
#>
function Get-UserProfilePath {
    [CmdletBinding()]
    param(
        # User name or SID
        [string]$User
    )

    if (-not $User) {
        $User = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    }

    $resolvedUser = Resolve-User $User

    if (-not $resolvedUser) {
        return
    }

    # Get the value of ProfileImagePath
    $userProfile = Get-ItemProperty "Registry::HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList\$($resolvedUser.Sid)\"
    $userProfile.ProfileImagePath
}

<#
.SYNOPSIS
Get given user's Shell Folders (e.g. "LocalAppData", "Desktop" etc.)
Without ShellFolderName parameter, it returns all of them as a Name & Path pair.
If ShellFolderName is given, it returns its path only. If it's missing, it returns $null
#>
function Get-UserShellFolder {
    [CmdletBinding()]
    param(
        # User name or SID
        [string]$User,
        # Shell folder name (e.g. "AppData", "Desktop", "Local AppData" etc.)
        [ValidateSet('AppData', 'Cache', 'Desktop', 'Local AppData', 'Programs', 'Personal', 'Startup')]
        [string]$ShellFolderName
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $shellFolders = $null
    $userProfile = Get-UserProfilePath $User

    try {
        # Do not use Get-ItemProperty here because it'd expand environment variable.
        $shellFolders = Get-Item $(Join-Path $userRegRoot "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")

        $names = @(
            if ($ShellFolderName) {
                $ShellFolderName
            }
            else {
                $shellFolders.GetValueNames()
            }
        )

        $folders = foreach ($name in $names) {
            $path = $shellFolders.GetValue($name)

            if (-not $path) {
                continue
            }

            # Folder path is like "%USERPROFILE%\AppData\Local". Replace USERPROFILE.
            $null = $path.Replace('%USERPROFILE%', $userProfile)

            [PSCustomObject]@{
                Name = $name
                Path = $path
            }
        }
    }
    finally {
        if ($shellFolders) {
            $shellFolders.Dispose()
        }
    }

    # Return only the path if the target ShllFolderName was given.
    if ($ShellFolderName) {
        $folders | Where-Object { $_.Name -eq $ShellFolderName } | Select-Object -ExpandProperty 'Path'
    }
    else {
        $folders
    }
}

<#
.SYNOPSIS
Get a given user's TEMP folder path
#>
function Get-UserTempFolder {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    Join-Path $userRegRoot 'Environment' | Get-ItemProperty -Name 'TEMP' | Select-Object -ExpandProperty 'TEMP'
}

function Save-OfficeRegistry {
    [CmdletBinding()]
    param (
        [parameter(Mandatory = $true)]
        $Path,
        [string]$User
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType directory -ErrorAction Stop
    }

    $registryKeys = @(
        # HKCU
        'HKCU\Software\Microsoft\Exchange'
        'HKCU\Software\Microsoft\Office'
        'HKCU\Software\Wow6432Node\Microsoft\Office'

        'HKCU\Software\Microsoft\Windows\CurrentVersion\Internet Settings'
        'HKCU\Software\Classes\Local Settings\Software\Microsoft\MSIPC'
        'HKCU\Software\IM Providers'
        'HKCU\Software\Microsoft\Windows\CurrentVersion\Notifications'
        'HKCU\Software\Microsoft\AuthN' # for Alternate Login ID. https://docs.microsoft.com/en-us/windows-server/identity/ad-fs/operations/configuring-alternate-login-id
        'HKCU\Software\Microsoft\IdentityCRL' # WAM related

        # HKLM
        'HKLM\SOFTWARE\Microsoft\Office'
        'HKLM\SOFTWARE\WOW6432Node\Microsoft\Office'
        'HKLM\SOFTWARE\Clients\Mail'
        'HKLM\SOFTWARE\WOW6432Node\Clients\Mail'
        'HKLM\SOFTWARE\IM Providers'
        'HKLM\SOFTWARE\Wow6432Node\IM Providers'
        'HKLM\SOFTWARE\Microsoft\MSIPC'
        'HKLM\SOFTWARE\WOW6432Node\Microsoft\MSIPC'
        'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\WinHttp'
        'HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Internet Settings\WinHttp'
        'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies'
        'HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\AeDebug'
        'HKLM\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion\AeDebug'
        'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\AppModelUnlock'
        'HKLM\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols'
        'HKLM\SOFTWARE\Microsoft\WindowsUpdate\Orchestrator'
        'HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Orchestrator'
        'HKLM\SOFTWARE\Classes\Installer\Components'
        'HKLM\SOFTWARE\FSLogix\'

        # Policies
        'HKCU\Software\Policies'
        'HKCU\Software\Wow6432Node\Policies'
        'HKLM\SOFTWARE\Policies'
        'HKLM\SOFTWARE\WOW6432Node\Policies'
    )

    $userRegRoot = Get-UserRegistryRoot $User | Convert-Path -ErrorAction SilentlyContinue

    if ($userRegRoot) {
        $registryKeys = $registryKeys | & { process { $_.Replace("HKCU", $userRegRoot).TrimEnd('\') } }
    }

    # Make sure NOT to use WOW64 version of reg.exe when running on 32bit PowerShell on 64bit OS.
    # I could use "/reg:64" option of reg.exe, but it's not available for Win7.
    if ($env:PROCESSOR_ARCHITEW6432) {
        $regexe = Join-Path $env:SystemRoot 'SysNative\reg.exe'
    }
    else {
        $regexe = Join-Path $env:SystemRoot 'System32\reg.exe'
    }

    # If, for some reason, reg.exe is not available, bail.
    if (-not (Get-Command $regexe -ErrorAction SilentlyContinue)) {
        Write-Error "$regexe is not avaialble"
        return
    }

    foreach ($key in $registryKeys) {
        $err = $($queryResult = Invoke-Command {
                $ErrorActionPreference = 'Continue'
                & $regexe Query $key
            }) 2>&1

        if ($null -eq $queryResult) {
            Write-Log "'$key' does not exist"
            continue;
        }

        # Cannot use Test-Path because when running 32bit PS on 64bit OS, HKLM\Software is redirected to WOW6432Node
        # if (-not (Test-Path $key)) {
        #     Write-Log "$key does not exist"
        #     continue
        # }

        $filePath = Join-Path $Path -ChildPath "$($key.Replace('\','_')).reg"

        if (Test-Path $filePath) {
            Remove-Item $filePath -Force
        }

        Write-Log "Saving '$key' to $filePath"
        $err = $(Invoke-Command {
                $ErrorActionPreference = 'Continue'
                $null = & $regexe export $key $filePath
            }) 2>&1

        if ($LASTEXITCODE -ne 0) {
            Write-Error "$key is not exported. exit code = $LASTEXITCODE. $err"
        }
    }
}

function Save-OSConfiguration {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $Path,
        [Parameter(Mandatory = $true)]
        $User,
        [System.Threading.CancellationToken]$CancellationToken
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType directory -ErrorAction Stop
    }

    & {
        @{ScriptBlock = { Get-CimInstance -ClassName Win32_ComputerSystem }; FileName = 'Win32_ComputerSystem.xml' }
        @{ScriptBlock = { Get-CimInstance -ClassName Win32_OperatingSystem }; FileName = 'Win32_OperatingSystem.xml' }
        @{ScriptBlock = { Get-CimInstance -ClassName Win32_Processor }; FileName = 'Win32_Processor.xml' }
        @{ScriptBlock = { Get-CimInstance -Namespace root\SecurityCenter2 -ClassName AntiVirusProduct }; FileName = 'AntiVirusProduct.xml' }
        @{ScriptBlock = { Get-ComputerInfo } }
        @{ScriptBlock = { Get-WinHttpDefaultProxy } }
        @{ScriptBlock = { Get-NlmConnectivity } }
        @{ScriptBlock = { Get-NlmNetworkConnection } }
        @{ScriptBlock = { Get-MeteredNetworkCost } }
        @{ScriptBlock = { Get-WSCAntivirus } }
        @{ScriptBlock = { Get-InstalledUpdate } }
        @{ScriptBlock = { Get-JoinInformation } }
        @{ScriptBlock = { Get-DeviceJoinStatus }; FileName = 'DeviceJoinStatus.txt' }
        @{ScriptBlock = { Get-ImageFileExecutionOptions } }
        @{ScriptBlock = { Get-SessionManager } }
        @{ScriptBlock = { Get-WinSystemLocale } }
        @{ScriptBlock = { Get-Service } }
        @{ScriptBlock = { Get-SmbMapping } }
        @{ScriptBlock = { Get-AnsiCodePage } }
        @{ScriptBlock = { Get-Volume } }
        @{ScriptBlock = { Get-NetFrameworkVersion } }
        @{ScriptBlock = { cmdkey /list }; FileName = 'cmdkey.txt' }
        @{ScriptBlock = { Get-StoredCredential -All } }
        @{ScriptBlock = { Get-DefaultMailClient } }
        @{ScriptBlock = { $Script:AppUserModelIds.Values | Get-ToastNotifier }; FileName = 'ToastNotifier.xml' }

        $userArg = @{ User = $User }
        @{ScriptBlock = { param($User) Get-WebView2 @PSBoundParameters }; ArgumentList = $userArg }
        @{ScriptBlock = { param($User) Get-AppContainerRegistryAcl @PSBoundParameters }; ArgumentList = $userArg }
        @{ScriptBlock = { param($User) Get-StructuredQuerySchema @PSBoundParameters }; ArgumentList = $userArg }
        @{ScriptBlock = { param($User) Get-InstalledProgram @PSBoundParameters }; ArgumentList = $userArg }
        @{ScriptBlock = { param($User) Get-UserShellFolder @PSBoundParameters }; ArgumentList = $userArg }

        # These are moved to Collect-OutlookInfo so that they run before Fiddler is started
        # @{ScriptBlock = { param($User) Get-WinInetProxy @PSBoundParameters }; ArgumentList = $userArg }
        # @{ScriptBlock = { param($User) Get-ProxyAutoConfig @PSBoundParameters }; ArgumentList = $userArg }

        @{ScriptBlock = { Get-AppxPackage -AllUsers } }
        @{ScriptBlock = { Get-AppxProvisionedPackage -Online } }

        @{ScriptBlock = { Get-NetSymbolInfo } }

        # These are just for troubleshooting.
        @{ScriptBlock = { Get-ChildItem 'Registry::HKEY_USERS' | Select-Object 'Name' }; FileName = 'Users.xml' }
        @{ScriptBlock = { whoami.exe /USER }; FileName = 'whoami.txt' }
        @{ScriptBlock = { Get-Privilege } }
    } | & {
        process {
            if ($CancellationToken.IsCancellationRequested) {
                return
            }

            Invoke-ScriptBlock @_ -Path $Path
        }
    }
}

function Save-NetworkInfo {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $Path,
        [Threading.CancellationToken]$CancellationToken
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType directory -ErrorAction Stop
    }

    # These are from C:\Windows\System32\gatherNetworkInfo.vbs with some extra.
    & {
        @{ScriptBlock = { Get-NetAdapter -IncludeHidden } }
        @{ScriptBlock = { Get-NetAdapterAdvancedProperty } }
        @{ScriptBlock = { Get-NetAdapterBinding -IncludeHidden } }
        @{ScriptBlock = { Get-NetIpConfiguration -Detailed } }
        @{ScriptBlock = { Get-DnsClientNrptPolicy } }
        # @{ScriptBlock = {Resolve-DnsName 'bing.com'}}
        # @{ScriptBlock = {ping bing.com -4}}
        # @{ScriptBlock = {ping bing.com -6}}
        # @{ScriptBlock = {Test-NetConnection 'bing.com' -InformationLevel Detailed}}
        # @{ScriptBlock = {Test-NetConnection 'bing.com' -InformationLevel Detailed -CommonTCPPort HTTP}}
        @{ScriptBlock = { Get-NetRoute } }
        @{ScriptBlock = { Get-NetIPAddress } }
        # @{ScriptBlock = {Get-NetLbfoTeam}}
        # @{ScriptBlock = {Get-Service -Name:VMMS}}
        # @{ScriptBlock = {Get-VMSwitch}}
        # @{ScriptBlock = {Get-VMNetworkAdapter -all}}
        # @{ScriptBlock = {Get-WindowsOptionalFeature -Online}}
        # @{ScriptBlock = {Get-Service}}
        # @{ScriptBlock = {Get-PnpDevice | Get-PnpDeviceProperty -KeyName DEVPKEY_Device_InstanceId,DEVPKEY_Device_DevNodeStatus,DEVPKEY_Device_ProblemCode}}
        @{ScriptBlock = { Get-NetIPInterface } }
        @{ScriptBlock = { Get-NetConnectionProfile } }
        @{ScriptBlock = { Get-NetFirewallProfile } }
        @{ScriptBlock = { Show-NetFirewallRule } }
        @{ScriptBlock = { Get-Content $(Join-Path $env:SystemRoot 'System32\drivers\etc\hosts') }; FileName = 'hosts.txt' }
        @{ScriptBlock = { ipconfig /all } }

        # Dump Windows Firewall config
        @{ScriptBlock = { netsh advfirewall monitor show currentprofile } }
        @{ScriptBlock = { netsh advfirewall monitor show firewall } }
        @{ScriptBlock = { netsh advfirewall monitor show consec } }
        @{ScriptBlock = { netsh advfirewall firewall show rule name=all verbose } }
        @{ScriptBlock = { netsh advfirewall consec show rule name=all verbose } }
        @{ScriptBlock = { netsh advfirewall monitor show firewall rule name=all } }
        @{ScriptBlock = { netsh advfirewall monitor show consec rule name=all } }
    } | & {
        process {
            if ($CancellationToken.IsCancellationRequested) {
                return
            }

            Invoke-ScriptBlock @_ -Path $Path
        }
    }
}

<#
.DESCRIPTION
Run a given script block. If Path is given, save the result there. Any errors (terminating or non-terminating) will be written by Write-Log.
If FileName is given, it's used for the file name for saving the result. If its extension is not ".xml", Set-Content will be used. Otherwise Export-CliXml will be used.
If FileName is not give, the file name will be auto-decided. If the command is an application, then Set-Content will be used. Otherwise Export-CliXml will be used.
#>
function Invoke-ScriptBlock {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true, Position = 0)]
        [ScriptBlock]$ScriptBlock,
        $ArgumentList,
        # Destination folder path
        $Path,
        # File name used for saving
        [string]$FileName
    )

    $result = $null
    $start = Get-Timestamp

    $scriptBlockName = $ScriptBlock.Ast.Name

    if (-not $scriptBlockName) {
        if ($ScriptBlock.Ast) {
            $scriptBlockName = $ScriptBlock.Ast.ToString()
        }
        else {
            $scriptBlockName = "{$ScriptBlock}"
        }
    }

    # Wrap in an array in case a single object is passed as ArgumentList (otherwise, splatting does not work as expected)
    if ($null -ne $ArgumentList -and $ArgumentList -isnot [System.Collections.ICollection]) {
        $ArgumentList = @($ArgumentList)
    }

    # Suppress progress that may be written by the script block
    $savedProgressPreference = $ProgressPreference
    $ProgressPreference = "SilentlyContinue";

    try {
        # To redirect error, call operator (&) is used, instead of $ScriptBlock.InvokeReturnAsIs().
        if ($ArgumentList) {
            $err = $($result = & $ScriptBlock @ArgumentList) 2>&1
        }
        else {
            $err = $($result = & $ScriptBlock) 2>&1
        }

        foreach ($e in $err) {
            Write-Log "$scriptBlockName $(if ($ArgumentList) { "with $(ConvertFrom-ArgumentList $ArgumentList) " })had a non-terminating error. $e" -ErrorRecord $e -Category Warning
        }
    }
    catch {
        Write-Log "$scriptBlockName $(if ($ArgumentList) { "with $(ConvertFrom-ArgumentList $ArgumentList) " })threw a terminating error. $_" -ErrorRecord $_ -Category Error
    }
    finally {
        $ProgressPreference = $savedProgressPreference
    }

    $elapsed = Get-Elapsed $start
    Write-Log "$scriptBlockName took $($elapsed.TotalMilliseconds) ms.$(if ($null -eq $result) {" It returned nothing"})"

    if ($null -eq $result) {
        return
    }

    if (-not $Path) {
        $result
        return
    }

    # If Path is given, save the result.
    if (-not $FileName) {
        # Decide the file name.
        # 1. If the ScriptBlock has FunctionDefinitionAst, use its Name (that is, the function name)
        # 2. Otherwise, search the first statement from ProcessBlock -> EndBlock -> BeginBlock
        # Note that a simple script block such as '{ Get-Foo }' has only EndBlock.
        # When the command type is Application (e.g, netsh), use the entire statement as the file name (so that command with different args are saved as individual files)
        # This is not perfect but if the scriptblock is more complicated, caller should supply FileName parameter.
        $commandName = $ScriptBlock.Ast.Name

        if (-not $commandName) {
            # Get the first statement
            $statement = & {
                $ScriptBlock.Ast.ProcessBlock
                $ScriptBlock.Ast.EndBlock
                $ScriptBlock.Ast.BeginBlock
            } | & {
                process {
                    if ($_) {
                        $_.Statements[0].Extent.Text
                    }
                }
            } | Select-Object -First 1
        }

        $commandName = ([RegEx]::Match($statement, '[\w-\.]+')).Value.Trim()

        if ($commandName) {
            if ($command = Get-Command $commandName -ErrorAction SilentlyContinue) {
                if ($command.CommandType -eq 'Application') {
                    $FileName = $statement.Replace('/', '-') + ".txt"
                }
                else {
                    $FileName = $command.Noun + '.xml'
                }
            }
        }

        if (-not $FileName) {
            $FileName = [Guid]::NewGuid().ToString() + ".xml"
            Write-Log "Cannot determine command name from $scriptBlockName. Saving with a random name $FileName" -Category Error
        }
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction SilentlyContinue
    }

    if ([IO.Path]::GetExtension($FileName) -eq '.xml') {
        $result | Export-Clixml -LiteralPath (Join-Path $Path $FileName)
    }
    else {
        $result | Set-Content -LiteralPath (Join-Path $Path $FileName)
    }

    # Dispose if necessary
    foreach ($item in $result) {
        if ($item.Dispose) {
            $item.Dispose()
        }
    }
}

<#
.SYNOPSIS
    Get WinInet proxy settings for a user.

.DESCRIPTION
    Get WinInet proxy settings for a user. If User is not give, the current user is used.

.EXAMPLE
    Get-WinInetProxy -User user01

    ProxySettingsPerUser :
    User                 : Admin
    Connection           : DefaultConnectionSettings
    AutoDetect           : True
    AutoConfigUrl        :
    Proxy                : myproxy2:8081
    ProxyBypass          : <local>
#>
function Get-WinInetProxy {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Position = 0)]
        [string]$User
    )

    if (-not $User) {
        $User = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    }

    # For now, I want to include the result of WinHttpGetIEProxyConfigForCurrentUser because it automatically gets the WinInet proxy setting of "acitve" connection.
    # I do not know how to determine which connection is active yet.
    $props = [ordered]@{}
    $winInetProxy = New-Object Win32.WinHttp+WINHTTP_CURRENT_USER_IE_PROXY_CONFIG

    if ([Win32.WinHttp]::WinHttpGetIEProxyConfigForCurrentUser([ref] $winInetProxy)) {
        $props['fAutoDetect'] = $winInetProxy.fAutoDetect
        # Wrap the native string data in SafeHandle-derived class so that the memory will be properly freed (By GlobalFree in this case) when GC collects them.
        $props['lpszAutoConfigUrl'] = (New-Object Win32.SafeGlobalFreeString -ArgumentList $winInetProxy.lpszAutoConfigUrl).ToString()
        $props['lpszProxy'] = (New-Object Win32.SafeGlobalFreeString -ArgumentList $winInetProxy.lpszProxy).ToString()
        $props['lpszProxyBypass'] = (New-Object Win32.SafeGlobalFreeString -ArgumentList $winInetProxy.lpszProxyBypass).ToString()
        $props['User'] = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        $currentUserActiveConnProxy = [PSCustomObject]$props
    }
    else {
        Write-Error -Message ("Win32 WinHttpGetIEProxyConfigForCurrentUser failed with 0x{0:x8}" -f [System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
    }

    # If ProxySettingsPerUser is 0, then check HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections, instead of the user's registry.
    $proxySettingsPerUser = Get-ItemProperty 'Registry::HKLM\SOFTWARE\Policies\Microsoft\Windows\CurrentVersion\Internet Settings' -Name 'ProxySettingsPerUser' -ErrorAction SilentlyContinue `
    | Select-Object -ExpandProperty 'ProxySettingsPerUser'

    if ($proxySettingsPerUser -eq 0) {
        $regRoot = 'Registry::HKLM'
    }
    else {
        $err = $($regRoot = Get-UserRegistryRoot -User $User) 2>&1 | Select-Object -First 1

        if (-not $regRoot) {
            Write-Error -Message "Cannot get user $User's registry root. $err" -Exception $err.Exception
            return
        }
    }

    # There might be multiple connections besides "DefaultConnectionSettings" if there are VPNs.
    $connectionsKey = Join-Path $regRoot 'SOFTWARE\Microsoft\Windows\CurrentVersion\Internet Settings\Connections'
    $connections = @(Get-Item $connectionsKey | Select-Object -ExpandProperty Property)

    # It's possible that there is no connection at all (maybe IE has never been started).
    # In this case, return the default configuration (This is what WinHttpGetIEProxyConfigForCurrentUser does anyway).
    if ($connections.Count -eq 0) {
        Write-Log "No connections are found under $connectionsKey. Returning a default setting"

        [PSCustomObject]@{
            ProxySettingsPerUser  = $proxySettingsPerUser
            User                  = $User
            Connection            = 'DefaultConnectionSettings'
            AutoDetect            = $true
            AutoConfigUrl         = $null
            Proxy                 = $null
            ProxyBypass           = $null
            ActiveConnectionProxy = $currentUserActiveConnProxy
        }

        return
    }

    foreach ($connection in $connections) {
        # Skip SavedLegacySettings & WinHttpSettings (in HKLM)
        if ($connection -eq 'SavedLegacySettings' -or $connection -eq 'WinHttpSettings') {
            continue
        }

        $raw = $null
        try {
            # This line could throw a terminating error.
            $raw = Get-ItemProperty $connectionsKey -Name $connection -ErrorAction SilentlyContinue | Select-Object -ExpandProperty $connection
        }
        catch {
            Write-Error -Message "Get-ItemProperty failed for a connection, $connection. $_" -Exception $_.Exception
        }

        if (-not $raw) {
            continue
        }

        # Parse the data
        $structversion = [BitConverter]::ToInt32($raw, 0)
        $settingsVersion = [BitConverter]::ToInt32($raw, 4)
        $flags = [BitConverter]::ToInt32($raw, 8)

        $proxySize = [BitConverter]::ToInt32($raw, 12)
        $proxy = [Text.Encoding]::ASCII.GetString($raw, 16, $proxySize)
        $position = 16 + $proxySize

        $proxyBypassSize = [BitConverter]::ToInt32($raw, $position)
        $proxyBypass = [Text.Encoding]::ASCII.GetString($raw, $position + 4, $proxyBypassSize)
        $position += 4 + $proxyBypassSize

        $autoConfigUrlSize = [BitConverter]::ToInt32($raw, $position)
        $autoConfigUrl = [Text.Encoding]::ASCII.GetString($raw, $position + 4, $autoConfigUrlSize)

        $winInetProxy = [PSCustomObject]@{
            StructVersion   = $structversion
            SettingsVersion = $settingsVersion
            Flags           = $flags -as [Win32.WinInet+PER_CONN_FLAGS]
            Proxy           = $proxy
            ProxyBypass     = $proxyBypass
            AutoConfigUrl   = $autoConfigUrl
        }

        $props = [ordered]@{}
        $props['ProxySettingsPerUser'] = $proxySettingsPerUser
        $props['User'] = $User
        $props['Connection'] = $connection

        $props['AutoDetect'] = ($winInetProxy.Flags -band [Win32.WinInet+PER_CONN_FLAGS]::PROXY_TYPE_AUTO_DETECT) -as [bool]
        $props['AutoConfigUrl'] = if ($winInetProxy.Flags -band [Win32.WinInet+PER_CONN_FLAGS]::PROXY_TYPE_AUTO_PROXY_URL -and $winInetProxy.AutoConfigUrl) { $winInetProxy.AutoConfigUrl }
        $props['Proxy'] = if ($winInetProxy.Flags -band [Win32.WinInet+PER_CONN_FLAGS]::PROXY_TYPE_PROXY -and $winInetProxy.Proxy) { $winInetProxy.Proxy }
        $props['ProxyBypass'] = if ($winInetProxy.Flags -band [Win32.WinInet+PER_CONN_FLAGS]::PROXY_TYPE_PROXY -and $winInetProxy.ProxyBypass) { $winInetProxy.ProxyBypass }

        # This data is temporary.
        if (-not $activeConnAdded -and $currentUserActiveConnProxy) {
            $props['ActiveConnectionProxy'] = $currentUserActiveConnProxy
            $activeConnAdded = $true
        }

        [PSCustomObject]$props
    }
}

<#
.SYNOPSIS
    Helper function to marshal an unmanaged string to a managed string.
    This function will GlobaFree the given pointer.

.Notes
    Not used currently. I'll let SafeHandle-derived classes to take care of resource release and string data marshaling.
    See SafeGlobalHandle defined in Win32Interop type definition.
#>
function MarshalString {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Position = 0)]
        [IntPtr]$Ptr,
        [ValidateSet('Ansi', 'Unicode')]
        [string]$UnmanagedStringType = 'Unicode'
    )

    switch ($UnmanagedStringType) {
        'Ansi' { [Runtime.InteropServices.Marshal]::PtrToStringAnsi($Ptr); break }
        'Unicode' { [Runtime.InteropServices.Marshal]::PtrToStringUni($Ptr); break }
    }

    # Don't use [Runtime.InteropServices.Marshal]::FreeHGlobal($Ptr) here because it uses LocalFree(), not GlobalFree().
    $null = [Win32.Kernel32]::GlobalFree($Ptr)
}

<#
.SYNOPSIS
    Get proxy auto config (PAC) URL & file of WinInet proxy settings.
    It tries both manual PAC URL and WPAD protocol.

.Link
    Web Proxy Auto-Discovery Protocol
    https://datatracker.ietf.org/doc/html/draft-ietf-wrec-wpad-01
#>
function Get-ProxyAutoConfig {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        # Only detect wpad URL, skip downloading.
        [Parameter(Position = 0)]
        [string]$User,
        [switch]$SkipDownload
    )

    # Helper function to download a PAC file.
    # Not using Invoke-RestMethod to avoid garbled text, for a pac file sometimes contains DBCS without correct charset spec.
    function Get-PAC {
        [CmdletBinding()]
        param($Url)

        $result = @{ Url = $Url }

        if ($SkipDownload) {
            $result
            return
        }

        Write-Log "Running Get-PAC with $Url"

        [System.Net.HttpWebRequest]$request = [System.Net.WebRequest]::Create($Url)
        $request.UserAgent = 'Mozilla/5.0 (Windows NT; Windows NT 10.0)'
        $request.Timeout = 10000
        $request.UseDefaultCredentials = $true
        $response = $copied = $null

        try {
            [System.Net.HttpWebResponse]$response = $request.GetResponse()
            $body = $response.GetResponseStream()
            $copied = New-Object System.IO.MemoryStream
            $body.CopyTo($copied)
            $rawBody = $copied.ToArray()

            # Try decoding the data
            if ($response.ContentType -match 'charset=(?<charset>[\w-]+)') {
                $charset = $Matches['charset']
            }
            else {
                $charset = 'utf-8'
            }

            $bodyString = $null
            try {
                [System.Text.Encoding]$encoding = [System.Text.Encoding]::GetEncoding($charset)
                $bodyString = $encoding.GetString($rawBody)

                if ($bodyString.Contains([char]::ConvertFromUtf32(0x0000FFFD))) {
                    # might be a Shift-JIS string.
                    $bodyString = [System.Text.Encoding]::GetEncoding('shift-jis').GetString($rawBody)
                }
            }
            catch {
                Write-Error $_
            }

            $result.Add('Headers', $response.Headers.ToString())
            $result.Add('RawBody', $rawBody)
            $result.Add('Pac', $bodyString)
        }
        catch {
            Write-Error -Message "Failed to download a PAC file from $Url" -Exception $_.Exception
        }
        finally {
            if ($response) { $response.Dispose() }
            if ($copied) { $copied.Dispose() }
        }

        $result
    }

    Get-WinInetProxy -User $User | & {
        param([Parameter(ValueFromPipeline)]$proxy)
        begin {
            # Cache PAC URLs that are already tried.
            $urlCache = @{}
        }

        process {
            if ($proxy.AutoDetect) {
                [Win32.SafeGlobalFreeString]$wpadUrl = $null

                if ([Win32.WinHttp]::WinHttpDetectAutoProxyConfigUrl([Win32.WinHttp+AutoDetectType] 'WINHTTP_AUTO_DETECT_TYPE_DHCP, WINHTTP_AUTO_DETECT_TYPE_DNS_A', [ref]$wpadUrl)) {
                    $pacUrl = $wpadUrl.ToString().ToLowerInvariant()

                    if ($urlCache.ContainsKey($pacUrl)) {
                        Write-Log "Skipped a PAC URL '$pacUrl' (Connection:$($proxy.Connection)) because it's already tried"
                    }
                    else {
                        $urlCache.Add($pacUrl, $true)
                        $pac = Get-PAC $pacUrl
                        $pac.Add('IsWpad', $true)
                        $pac.Add('User', $proxy.User)
                        [PSCustomObject]$pac
                    }
                }
                else {
                    $ec = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
                    $winhttpError = $ec -as [Win32.WinHttp+Error]

                    if ($winhttpError) {
                        Write-Error "WinHttpDetectAutoProxyConfigUrl failed with $winhttpError ($($winhttpError.value__)) for connection $($proxy.Connection)"
                    }
                    else {
                        Write-Error "WinHttpDetectAutoProxyConfigUrl failed with $ec for connection $($proxy.Connection)"
                    }
                }
            }

            if ($proxy.AutoConfigUrl) {
                $pacUrl = $proxy.AutoConfigUrl.ToLowerInvariant()

                if ($urlCache.ContainsKey($pacUrl)) {
                    Write-Log "Skipped $pacUrl because it's already tried"
                }
                else {
                    $urlCache.Add($pacUrl, $true)
                    $pac = Get-PAC $pacUrl
                    $pac.Add('IsWpad', $false)
                    $pac.Add('User', $proxy.User)
                    [PSCustomObject]$pac
                }
            }
        }
    }
}

<#
.SYNOPSIS
    Get WinHttp's default proxy
#>
function Get-WinHttpDefaultProxy {
    [CmdletBinding(PositionalBinding = $false)]
    param()

    $props = [ordered]@{}
    $proxyInfo = New-Object Win32.WinHttp+WINHTTP_PROXY_INFO

    if ([Win32.WinHttp]::WinHttpGetDefaultProxyConfiguration([ref] $proxyInfo)) {
        $props['AccessType'] = $proxyInfo.dwAccessType

        # Wrap the native string data in SafeHandle-derived class so that the memory will be properly freed (By GlobalFree in this case) when GC collects them.
        $props['Proxy'] = (New-Object Win32.SafeGlobalFreeString -ArgumentList $proxyInfo.lpszProxy).ToString()
        $props['ProxyBypass'] = (New-Object Win32.SafeGlobalFreeString -ArgumentList $proxyInfo.lpszProxyBypass).ToString()
        #$props['WINHTTP_PROXY_INFO'] = $proxyInfo # for debugging purpose
    }
    else {
        Write-Error ("Win32 WinHttpGetDefaultProxyConfiguration failed with 0x{0:x8}" -f [System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
    }

    [PSCustomObject]$props
}

<#
.SYNOPSIS
    Get WinHttp default proxy and the user's WinInet proxy settings.

.OUTPUTS
    "WinInet***" properties correspond to WINHTTP_CURRENT_USER_IE_PROXY_CONFIG obtained by WinHttpGetIEProxyConfigForCurrentUser. See https://docs.microsoft.com/en-us/windows/win32/api/winhttp/ns-winhttp-winhttp_proxy_info"
    "WinHttp***" properties correspond to WINHTTP_PROXY_INFO obtained by WinHttpGetDefaultProxyConfiguration. See https://docs.microsoft.com/en-us/windows/win32/api/winhttp/ns-winhttp-winhttp_current_user_ie_proxy_config"

.NOTES
    This function is deprecated. Use Get-WinInetProxy & Get-WinHttpDefaultProxy instead.
#>
function Get-ProxySetting {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [string]$User
    )

    $currentUser = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    Write-Log "Running as $currentUser"

    # props hold the return object properties.
    $props = [ordered]@{}

    # Get WebProxy class to get IE config
    # N.B. GetDefaultProxy won't be really needed, but I'm keeping it for now.
    # It's possible that [System.Net.WebProxy]::GetDefaultProxy() throws
    try {
        $props['WebProxyDefault'] = [System.Net.WebProxy]::GetDefaultProxy()
    }
    catch {
        Write-Log "$_"
    }

    # Get WinHttp's default proxy
    $proxyInfo = New-Object Win32.WinHttp+WINHTTP_PROXY_INFO

    if ([Win32.WinHttp]::WinHttpGetDefaultProxyConfiguration([ref] $proxyInfo)) {
        $props['WinHttpAccessType'] = $proxyInfo.dwAccessType
        $props['WinHttpProxy'] = if ($proxyInfo.lpszProxy) { MarshalString $proxyInfo.lpszProxy }
        $props['WinHttpProxyBypass'] = if ($proxyInfo.lpszProxyBypass) { MarshalString $proxyInfo.lpszProxyBypass }
    }
    else {
        Write-Error ("Win32 WinHttpGetDefaultProxyConfiguration failed with 0x{0:x8}" -f [System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
    }

    # Get User's WinInet proxy
    # If User is not specified or the given user is the current user, then just use WinHttpGetIEProxyConfigForCurrentUser; otherwise use Get-WinInetProxy for the user
    $currentUserName = $currentUser.Split('\') | Select-Object -Last 1
    if (-not $User -or $User -match $currentUserName) {
        Write-Log "Invoking WinHttpGetIEProxyConfigForCurrentUser"
        $winInetProxy = New-Object Win32.WinHttp+WINHTTP_CURRENT_USER_IE_PROXY_CONFIG

        if ([Win32.WinHttp]::WinHttpGetIEProxyConfigForCurrentUser([ref] $winInetProxy)) {
            $props['WinInetAutoDetect'] = $winInetProxy.fAutoDetect
            $props['WinINetAutoConfigUrl'] = if ($winInetProxy.lpszAutoConfigUrl) { MarshalString $winInetProxy.lpszAutoConfigUrl }
            $props['WinInetProxy'] = if ($winInetProxy.lpszProxy) { MarshalString $winInetProxy.lpszProxy }
            $props['WinInetProxyBypass'] = if ($winInetProxy.lpszProxyBypass) { MarshalString $winInetProxy.lpszProxyBypass }
        }
        else {
            Write-Error ("Win32 WinHttpGetIEProxyConfigForCurrentUser failed with 0x{0:x8}" -f [System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
        }
    }
    else {
        Write-Log "`"$User`" does not match current user `"$currentUserName`". Invoking Get-WinInetProxy"
        $winInetProxy = Get-WinInetProxy -User $User
        if ($winInetProxy) {
            $props['WinInetAutoDetect'] = $winInetProxy.AutoDetect
            $props['WinInetAutoConfigUrl'] = $winInetProxy.AutoConfigUrl
            $props['WinInetProxy'] = $winInetProxy.Proxy
            $props['WinInetProxyBypass'] = $winInetProxy.ProxyBypass
            $props['User'] = if ($User) { $User } else { $currentUser }
        }
    }

    [PSCustomObject]$props
}

function Get-NlmConnectivity {
    [CmdletBinding()]
    param()

    $type = [Type]::GetTypeFromCLSID([Win32.Netlistmgr]::CLSID_NetworkListManager)
    $nlm = [Activator]::CreateInstance($type)

    $isConnectedToInternet = $nlm.IsConnectedToInternet
    [Win32.Netlistmgr+NLM_CONNECTIVITY]$connectivity = $nlm.GetConnectivity()
    Write-Log ("INetworkListManager::GetConnectivity:$connectivity (0x$("{0:x8}" -f $connectivity.value__))")

    $refCount = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($nlm)
    Write-Log "NetworkListManager COM object's remaining ref count:$refCount"
    $nlm = $null

    [PSCustomObject]@{
        TimeStamp             = [DateTimeOffset]::Now
        IsConnectedToInternet = $isConnectedToInternet
        Connectivity          = $connectivity
    }
}

<#
.SYNOPSIS
Returns managed snapshots of the Network List Manager's network connections.

.OUTPUTS
Win32.Netlistmgr+NetworkConnectionInfo (see definition for details)
#>
function Get-NlmNetworkConnection {
    [CmdletBinding()]
    param()

    try {
        [Win32.Netlistmgr]::GetNetworkConnections()
    }
    catch {
        Write-Error -Message "GetNetworkConnections failed. $($_.Exception)" -Exception $_.Exception
    }
}

function Get-MeteredNetworkCost {
    [CmdletBinding()]
    param()

    try {
        $cost = [Win32.Netlistmgr]::GetMeteredNetworkCost()
    }
    catch {
        Write-Error -Message "GetMeteredNetworkCost failed. $($_.Exception)" -Exception $_.Exception
        return
    }

    $highCost = $false
    $conservative = $false
    $approachingHighCost = $false

    if ($cost -band [Win32.Netlistmgr+NLM_CONNECTION_COST]::NLM_CONNECTION_COST_ROAMING) {
        $highCost = $true
    }

    if ($cost -band [Win32.Netlistmgr+NLM_CONNECTION_COST]::NLM_CONNECTION_COST_FIXED `
            -or $cost -band [Win32.Netlistmgr+NLM_CONNECTION_COST]::NLM_CONNECTION_COST_VARIABLE) {
        $conservative = $true

        if ($cost -band [Win32.Netlistmgr+NLM_CONNECTION_COST]::NLM_CONNECTION_COST_OVERDATALIMIT) {
            $highCost = $true
        }

        if ($cost -band [Win32.Netlistmgr+NLM_CONNECTION_COST]::NLM_CONNECTION_COST_APPROACHINGDATALIMIT) {
            $approachingHighCost = $true
        }
    }

    if ($highCost) {
        $meteredState = 'HIGH_COST'
    }
    elseif ($approachingHighCost) {
        $meteredState = 'APPROACHING_HIGH_COST'
    }
    elseif ($conservative) {
        $meteredState = 'CONSERVATIVE'
    }
    else {
        $meteredState = 'UNRESTRICTED'
    }

    [PSCustomObject]@{
        Cost         = $cost
        MeteredState = $meteredState
    }
}

function Get-WSCAntivirus {
    [CmdletBinding()]
    param()

    [Win32.Wscapi+WSC_SECURITY_PROVIDER_HEALTH]$health = [Win32.Wscapi+WSC_SECURITY_PROVIDER_HEALTH]::WSC_SECURITY_PROVIDER_HEALTH_POOR

    # This call could fail with a terminating error on the server OS since Wscapi.dll is not available.
    # Catch it and convert it a non-terminating error so that the caller can ignore with ErrorAction.
    try {
        $hr = [Win32.Wscapi]::WscGetSecurityProviderHealth([Win32.Wscapi+WSC_SECURITY_PROVIDER]::WSC_SECURITY_PROVIDER_ANTIVIRUS, [ref]$health)
        [PSCustomObject]@{
            HRESULT = $hr
            Health  = $health
        }
    }
    catch {
        Write-Error -ErrorRecord $_
    }
}

function Get-JoinInformation {
    [CmdletBinding()]
    param()

    [IntPtr]$pName = [IntPtr]::Zero
    [Win32.Netapi32+NETSETUP_JOIN_STATUS]$status = 'NetSetupUnknownStatus'

    $sc = [Win32.Netapi32]::NetGetJoinInformation([NullString]::Value, [ref]$pName, [ref]$status)

    if ($sc -ne 0) {
        Write-Error -Message "NetGetJoinInformation failed with $sc" -Exception (New-Object ComponentModel.Win32Exception($sc))
        return
    }

    $name = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($pName)
    $sc = [Win32.Netapi32]::NetApiBufferFree($pName)

    if ($sc -ne 0) {
        Write-Error -Message "NetApiBufferFree failed with $sc" -Exception (New-Object ComponentModel.Win32Exception($sc))
        return
    }

    [PSCustomObject]@{
        Name       = $name
        JoinStatus = $status
    }
}

# ***********************
# MAPI related constants
# ***********************
# https://docs.microsoft.com/en-us/office/client-developer/outlook/auxiliary/iolkaccountmanager-enumerateaccounts
$AccountManagerCLSIDs = @{
    # Categories
    CLSID_OlkMail         = '{ED475418-B0D6-11D2-8C3B-00104B2A6676}'
    CLSID_OlkAddressBook  = '{ED475419-B0D6-11D2-8C3B-00104B2A6676}'
    CLSID_OlkStore        = '{ED475420-B0D6-11D2-8C3B-00104B2A6676}'

    # Account types
    CLSID_OlkPOP3Account  = '{ED475411-B0D6-11D2-8C3B-00104B2A6676}'
    CLSID_OlkIMAP4Account = '{ED475412-B0D6-11D2-8C3B-00104B2A6676}'
    CLSID_OlkMAPIAccount  = '{ED475414-B0D6-11D2-8C3B-00104B2A6676}'
}

$KnownSections = @{
    Global         = '0a0d020000000000c000000000000046'
    MapiProvider   = '9207f3e0a3b11019908b08002b2a56c2'
    AccountManager = '9375CFF0413111d3B88A00104B2A6676'
}

$PropTags = @{
    PR_ENTRYID                           = '01020fff'
    PR_LAST_OFFLINESTATE_OFFLINE         = '00030398'
    PR_SERVICE_UID                       = '01023d0c'
    PR_STORE_PROVIDERS                   = '01023d00'
    PR_RESOURCE_TYPE                     = '00033e03'
    PR_RESOURCE_FLAGS                    = '00033009'
    PR_DISPLAY_NAME                      = '001f3001'
    PR_PROFILE_USER_SMTP_EMAIL_ADDRESS   = '001f6641'
    PR_PROFILE_PST_PATH                  = '001f6700'
    PR_EMSMDB_SECTION_UID                = '01023d15'
    PR_CACHE_SYNC_MODE                   = '0003041f'
    PR_PROFILE_OFFLINE_STORE_PATH        = '001f6610'
    PR_EMSMDB_CRED_USERNAME              = '001f3d16'
    PR_EMSMDB_CRED_DOMAINNAME            = '001f3d17'
    PR_EMSMDB_IDENTITY_UNIQUEID          = '001f3d1d'
    PR_PROFILE_CONFIG_FLAGS              = '00036601'
    PR_PROFILE_CONFIG_FLAGS_EX           = '1003666e'
    PR_PROFILE_USER_FULL_NAME            = '001f663c'
    PR_PROFILE_SYNC_MONTHS               = '00036649'
    PR_PROFILE_SYNC_DAYS                 = '0003665a'
    PR_PROFILE_ALTERNATE_STORE_TYPE      = '001f65d0'
    PR_PROFILE_TENANT_ID                 = '001f6663'
    PR_PROFILE_OFFICE365_MAILBOX         = '000b6659'
    PR_PROFILE_EXCHANGE_CONSUMER_ACCOUNT = '000b665e'
    PR_PROFILE_USER_EMAIL_ADDRESSES      = '101f6637'
    PR_PROFILE_ACCT_NAME_W               = '001f6620'
    PR_AB_SEARCH_PATH_CUSTOMIZATION      = '00033d1b'
}

function Get-OutlookProfile {
    [CmdletBinding(PositionalBinding = $false)]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseDeclaredVarsMoreThanAssignments', '')]
    param(
        # Target user
        [string]$User,
        # Profile names
        [string[]]$Name
    )

    if (-not $User) {
        $User = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    }

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    Join-Path $userRegRoot 'Software\Microsoft\Office\' `
    | Get-ChildItem -ErrorAction SilentlyContinue | . {
        param ([Parameter(ValueFromPipeline)]$key)
        process {
            if ($key.Name -match '\d\d\.0') {
                if (-not $defaultProfile) {
                    $defaultProfile = Join-Path $key.PSPath 'Outlook' | Get-ItemProperty -Name 'DefaultProfile' -ErrorAction SilentlyContinue `
                    | Select-Object -ExpandProperty 'DefaultProfile'
                }

                $cachedModePolicy = Get-CachedModePolicy -OfficeVersionKey $key
                Get-ChildItem (Join-Path $key.PSPath '\Outlook\Profiles') -ErrorAction SilentlyContinue
            }

            $key.Close()
        }
    } | & {
        param([Parameter(ValueFromPipeline)]$prof)
        process {
            $profileName = $prof.PSChildName

            try {
                if ($Name.Count -gt 0 -and $profileName -notin $Name) {
                    return
                }

                $globalSection = Get-GlobalSection $prof
                $mailAccounts = Get-MailAccount $prof
                $storeProviders = Get-StoreProvider $prof

                # Check default account
                foreach ($store in $storeProviders) {
                    if ($store.ResourceFlags.HasFlag([Win32.Mapi.ResourceFlags]::STATUS_DEFAULT_STORE)) {
                        foreach ($account in $mailAccounts) {
                            if ($account.DisplayName -eq $store.DisplayName) {
                                $account.IsDefaultAccount = $true
                                break
                            }
                        }

                        break
                    }
                }

                # Apply cache mode policy to MAPI accounts
                $mailAccounts | Merge-CachedModePolicy -CachedModePolicy $cachedModePolicy

                # Create a flattened object for data files (mailAccounts could be null if Account Manager is missing CLSID_OlkMail (ED475418-...))
                $dataFiles = $null

                if ($mailAccounts) {
                    $dataFiles = $storeProviders | Get-DataFile -MailAccounts $mailAccounts
                }
                else {
                    Write-Log "Profile '$profileName' does not have mail accounts" -Category Warning
                }

                [PSCustomObject]@{
                    User                      = $User
                    Name                      = $profileName
                    Path                      = $prof.Name
                    IsDefault                 = $profileName -eq $defaultProfile
                    Accounts                  = $mailAccounts
                    StoreProviders            = $storeProviders
                    DataFiles                 = $dataFiles
                    OfflineState              = $globalSection.OfflineState
                    CacheSyncMode             = $globalSection.CacheSyncMode
                    ABSearchPathCustomization = $globalSection.ABSearchPathCustomization
                }
            }
            catch {
                Write-Error -Message "Error parsing a profile '$profileName'. $_" -Exception $_.Exception
            }
            finally {
                $prof.Close()
            }
        }
    }
}

# Helper function to create a flattened object for data files.
function Get-DataFile {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        $StoreProvider,
        [Parameter(Mandatory)]
        $MailAccounts
    )

    begin {
        $emsmdbUidCache = @{}
    }

    process {
        if ($_.PstPath) {
            [PSCustomObject]@{
                Name      = $_.DisplayName
                IsDefault = $_.ResourceFlags.HasFlag([Win32.Mapi.ResourceFlags]::STATUS_DEFAULT_STORE)
                Location  = $_.PstPath
                Size      = $_.PstSize
            }
        }
        elseif ($emsmdbUid = $_.EmsmdbUid) {
            if ($emsmdbUidCache.ContainsKey($emsmdbUid)) {
                return
            }

            $emsmdbUidCache.Add($emsmdbUid, $true)
            $account = $MailAccounts | Where-Object { $_.EmsmdbUid -eq $emsmdbUid } | Select-Object -First 1

            if ($account.OstPath) {
                [PSCustomObject]@{
                    Name      = $_.DisplayName
                    IsDefault = $_.ResourceFlags.HasFlag([Win32.Mapi.ResourceFlags]::STATUS_DEFAULT_STORE)
                    Location  = $account.OstPath
                    Size      = $account.OstSize
                }
            }
        }
    }
}

function Get-CachedModePolicy {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $OfficeVersionKey # e.g, HKCU\Software\Microsoft\Office\16.0
    )

    # Insert 'Policies' in the path and read registry values.
    $cachedModePolicy = $OfficeVersionKey | ConvertTo-PolicyPath `
    | Join-Path -ChildPath 'outlook\cached mode' `
    | Get-ItemProperty -ErrorAction SilentlyContinue

    $props = @{}

    if ($cachedModePolicy.Enable) {
        $props.Enable = $cachedModePolicy.Enable -eq 1
    }

    if ($cachedModePolicy.CachedExchangeMode) {
        $props.SyncMode = [Win32.Mapi.CacheSyncMode]([int]::Parse($cachedModePolicy.CachedExchangeMode))
    }

    if ($syncWindow = Get-SyncWindow -Days $cachedModePolicy.SyncWindowSettingDays -Months $cachedModePolicy.SyncWindowSetting) {
        $props.SyncWindow = $syncWindow
    }

    # Dump other values as-is
    & {
        'CacheOthersMail'
        'NoManualOnlineSync'
        'NoFullItems'
        'NoDrizzle'
        'NoHeaders'
        'NoSlowHeaders'
        'ANR Include Online GAL'
        'SpecifyOfflineAddressBookPath'
    } | & {
        process {
            if ($null -ne $cachedModePolicy.$_) {
                $props.$_ = $cachedModePolicy.$_
            }
        }
    }

    [PSCustomObject]$props
}

function Merge-CachedModePolicy {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $Account,
        [Parameter(Mandatory = $true)]
        $CachedModePolicy
    )

    process {
        if ($Account.AccountType -ne 'MAPI') {
            return
        }

        # If CachedModePolicy is not empty, save it as is; otherwise bail
        if ($CachedModePolicy | Get-Member -MemberType Properties) {
            $Account | Add-Member -NotePropertyName 'CachedModePolicy' -NotePropertyValue $CachedModePolicy
        }
        else {
            return
        }

        $merged = New-Object System.Collections.Generic.List[string]

        if ($null -ne $cachedModePolicy.Enable) {
            $Account.IsCachedMode = $cachedModePolicy.Enable
            $merged.Add('IsCachedMode')
        }

        if ($cachedModePolicy.SyncWindow) {
            $Account.SyncWindow = $cachedModePolicy.SyncWindow
            $merged.Add('SyncWindow')
        }

        if ($merged.Count -gt 0) {
            $Account | Add-Member -NotePropertyName 'CachedModePolicyOverrides' -NotePropertyValue $merged
        }
    }
}

function Get-SyncWindow {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        $Days,
        $Months
    )

    if ($null -ne $Days) {
        # When Online-mode, the value is set to signed int max (0x7fffffff)
        if ($Days -eq [int]::MaxValue) {
            return "None (Online Mode)"
        }
        elseif ($Days -gt 0) {
            return "$Days Days"
        }
    }

    # If Days is explicitly set to 0 then default to 12 months.
    if ($Days -eq 0 -and $null -eq $Months) {
        $Months = 12
    }

    if ($null -ne $Months) {
        # When Online-mode, the value is set to signed int max (0x7fffffff)
        if ($Months -eq [int]::MaxValue) {
            return "None (Online Mode)"
        }
        elseif ($Months -eq 0) {
            return 'All'
        }
        elseif ($Months -lt 12) {
            return "$Months Month$(if ($Months -gt 1) { 's' })"
        }
        else {
            return "$($Months / 12) Year$(if ($Months -gt 12) { 's' })"
        }
    }
}

function Get-MailAccount {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Profile
    )

    $accountManager = Join-Path $Profile.PSPath $KnownSections.AccountManager | Get-ItemProperty -Name $AccountManagerCLSIDs.CLSID_OlkMail -ErrorAction SilentlyContinue
    $accountIdBin = $accountManager.$($AccountManagerCLSIDs.CLSID_OlkMail)
    $accountCount = $accountIdBin.Count / 4

    for ($i = 0; $i -lt $accountCount; ++$i) {
        $accountId = "{0:x8}" -f [BitConverter]::ToInt32($accountIdBin, $i * 4)
        $account = Join-Path $accountManager.PsPath $accountId | Get-ItemProperty

        $acct = switch ($account.clsid) {
            $AccountManagerCLSIDs.CLSID_OlkPOP3Account { Get-Pop3Account $account; break }
            $AccountManagerCLSIDs.CLSID_OlkIMAP4Account { Get-Imap4Account $account; break }
            $AccountManagerCLSIDs.CLSID_OlkMAPIAccount { Get-MapiAccount $account; break }
        }

        # if ($i -eq 0) {
        #     $acct.IsDefaultAccount = $true
        # }

        $acct.Profile = $Profile.PSChildName
        $acct
    }
}

function Get-Pop3Account {
    [CmdletBinding()]
    param(
        $Account
    )

    $Pop3DefaultPort = 110
    $SmtpDefaultPort = 25

    [PSCustomObject]@{
        Profile              = $null
        AccountName          = $Account.'Account Name'
        AccountType          = 'POP3'
        IsDefaultAccount     = $false
        DisplayName          = $Account.'Display Name'
        Email                = $Account.Email
        Pop3Server           = $Account.'POP3 Server'
        Pop3Port             = if ($Account.'Pop3 Port') { $Account.'Pop3 Port' } else { $Pop3DefaultPort }
        Pop3User             = $Account.'POP3 User'
        SmtpServer           = $Account.'SMTP Server'
        SmtpPort             = if ($Account.'SMTP Port') { $Account.'SMTP Port' } else { $SmtpDefaultPort }
        SmtpUser             = $Account.'SMTP User'
        SmtpUseAuth          = $Account.'SMTP Use Auth' -eq 1
        SmtpUseSPA           = $Account.'SMTP Use SPA' -eq 1
        SmtpSecureConnection = switch ($Account.'SMTP Secure Connection') { 0 { 'None'; break } 1 { 'SSL/TLS'; break } 2 { 'STARTTLS'; break } 3 { 'Auto'; break } }
    }
}

function Get-Imap4Account {
    [CmdletBinding()]
    param(
        $Account
    )

    $ImapDefaultPort = 143
    $SmtpDefaultPort = 25

    [PSCustomObject]@{
        Profile              = $null
        AccountName          = $Account.'Account Name'
        AccountType          = 'IMAP4'
        IsDefaultAccount     = $false
        DisplayName          = $Account.'Display Name'
        Email                = $Account.Email
        ImapServer           = $Account.'IMAP Server'
        ImapPort             = if ($Account.'IMAP Port') { $Account.'IMAP Port' } else { $ImapDefaultPort }
        ImapUser             = $Account.'IMAP User'
        ImapUseSPA           = $Account.'IMAP Use SPA' -eq 1
        SmtpServer           = $Account.'SMTP Server'
        SmtpPort             = if ($Account.'SMTP Port') { $Account.'SMTP Port' } else { $SmtpDefaultPort }
        SmtpUser             = $Account.'SMTP User'
        SmtpUseAuth          = $Account.'SMTP Use Auth' -eq 1
        SmtpUseSPA           = $Account.'SMTP Use SPA' -eq 1
        SmtpSecureConnection = switch ($Account.'SMTP Secure Connection') { 0 { 'None'; break } 1 { 'SSL/TLS'; break } 2 { 'STARTTLS'; break } 3 { 'Auto'; break } }
    }
}

function Get-GlobalSection {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $Profile
    )

    $properties = @(
        $PropTags.PR_LAST_OFFLINESTATE_OFFLINE
        $PropTags.PR_CACHE_SYNC_MODE
        $PropTags.PR_AB_SEARCH_PATH_CUSTOMIZATION
    )

    $globalSection = Join-Path $Profile.PSPath $KnownSections.Global | Get-ItemProperty -Name $properties -ErrorAction SilentlyContinue

    # It's possible that Global Section does not have any of above properties and thus null.
    $offlineState = 'Unknown'
    $cacheSyncMode = [Win32.Mapi.CacheSyncMode]::FullItems
    $ABSearchPathCustomization = 1 # "Start with Global Address List"

    if ($globalSection) {
        if ($offlineStateBin = $globalSection.$($PropTags.PR_LAST_OFFLINESTATE_OFFLINE)) {
            # In rare circumstances, offlineStateBin can be 0. In this case, casting to Win32.Mapi.OfflineState fails.
            try {
                [Win32.Mapi.OfflineState]$offlineState = [BitConverter]::ToInt32($offlineStateBin, 0) -band [Win32.Mapi.OfflineState]::Mask
            }
            catch {
                # ignore
            }
        }

        if ($syncModeBin = $globalSection.$($PropTags.PR_CACHE_SYNC_MODE)) {
            $cacheSyncMode = [Win32.Mapi.CacheSyncMode]([BitConverter]::ToInt32($syncModeBin, 0))
        }

        if ($ABSearchPathCustomizationBin = $globalSection.$($PropTags.PR_AB_SEARCH_PATH_CUSTOMIZATION)) {
            $ABSearchPathCustomization = [BitConverter]::ToInt32($ABSearchPathCustomizationBin, 0)
        }

        $ABSearchPathCustomizationName = switch ($ABSearchPathCustomization) {
            0 { 'Custom'; break }
            1 { 'Start with Global Address List'; break }
            2 { 'Start with contact folders'; break }
            default { 'Start with Global Address List'; break }
        }

        [PSCustomObject]@{
            DisplayName               = 'Outlook Global Section'
            Uid                       = $KnownSections.Global
            OfflineState              = $offlineState
            CacheSyncMode             = $cacheSyncMode
            ABSearchPathCustomization = $ABSearchPathCustomizationName
        }
    }
}

function Get-StoreProvider {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Profile
    )

    if ($Profile -is [string]) {
        if (-not $Profile.StartsWith('Registry::')) {
            $Local:Profile = 'Registry::' + $Profile
        }

        $Local:Profile = Get-Item $Profile
    }

    $accountManager = Join-Path $Profile.PSPath $KnownSections.AccountManager | Get-ItemProperty -Name $AccountManagerCLSIDs.CLSID_OlkStore -ErrorAction SilentlyContinue
    $storeBin = $accountManager | Select-Object -ExpandProperty $AccountManagerCLSIDs.CLSID_OlkStore
    $accountCount = $storeBin.Count / 4

    $storeProviderProps = @(
        $PropTags.PR_ENTRYID
        $PropTags.PR_DISPLAY_NAME
        $PropTags.PR_RESOURCE_FLAGS
        $PropTags.PR_PROFILE_PST_PATH
        $PropTags.PR_PROFILE_ALTERNATE_STORE_TYPE
        $PropTags.PR_PROFILE_USER_SMTP_EMAIL_ADDRESS
        $PropTags.PR_PROFILE_TENANT_ID
        $PropTags.PR_EMSMDB_SECTION_UID
    )

    for ($i = 0; $i -lt $accountCount; ++$i) {
        $accountId = "{0:x8}" -f [BitConverter]::ToInt32($storeBin, $i * 4)
        $account = Join-Path $accountManager.PSPath $accountId | Get-ItemProperty
        $serviceUid = [BitConverter]::ToString($account.'Service UID').Replace('-', '').ToLowerInvariant()
        $service = Join-Path $Profile.PSPath $serviceUid | Get-ItemProperty -Name $PropTags.PR_STORE_PROVIDERS -ErrorAction SilentlyContinue
        $storeProvidersBin = $service.$($PropTags.PR_STORE_PROVIDERS)
        $storeProvidersCount = $storeProvidersBin.Count / 16

        for ($j = 0; $j -lt $storeProvidersCount; ++$j) {
            $storeUid = [BitConverter]::ToString($storeProvidersBin, $j * 16, 16).Replace('-', '')
            $store = Join-Path $Profile.PSPath $storeUid | Get-ItemProperty -Name $storeProviderProps -ErrorAction SilentlyContinue

            $props = [ordered]@{}

            if ($displayNameBin = $store.$($PropTags.PR_DISPLAY_NAME)) {
                $props.DisplayName = ConvertFrom-CString $displayNameBin
            }

            if ($resourceFlagsBin = $store.$($PropTags.PR_RESOURCE_FLAGS)) {
                $props.ResourceFlags = [Win32.Mapi.ResourceFlags][BitConverter]::ToUInt32($resourceFlagsBin, 0)
            }

            if ($alternateStoreTypeBin = $store.$($PropTags.PR_PROFILE_ALTERNATE_STORE_TYPE)) {
                $props.AlternateStoreType = ConvertFrom-CString $alternateStoreTypeBin
            }

            if ($pstPath = $store.$($PropTags.PR_PROFILE_PST_PATH)) {
                $props.PstPath = ConvertFrom-CString $pstPath
                $props.PstSize = 'Unknown'

                if ($props.PstPath -and (Test-Path $props.PstPath)) {
                    if ($size = Get-ItemProperty $props.PstPath -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Length | Format-ByteSize) {
                        $props.PstSize = $size
                    }
                }
                else {
                    $props.PstSize = 'Path does not exist'
                }
            }

            if ($userSmtpEmailAddressBin = $store.$($PropTags.PR_PROFILE_USER_SMTP_EMAIL_ADDRESS)) {
                $props.UserSmtpEmailAddress = ConvertFrom-CString $userSmtpEmailAddressBin
            }

            if ($tenantIdBin = $store.$($PropTags.PR_PROFILE_TENANT_ID)) {
                $props.TenantId = ConvertFrom-CString $tenantIdBin
            }

            if ($entryIdBin = $store.$($PropTags.PR_ENTRYID)) {
                $props.EntryId = [BitConverter]::ToSTring($entryIdBin).Replace('-', [String]::Empty).ToLowerInvariant()
            }

            if ($emsmdbUidBin = $store.$($PropTags.PR_EMSMDB_SECTION_UID)) {
                $props.EmsmdbUid = New-Object System.Guid -ArgumentList (, $emsmdbUidBin)
            }

            [PSCustomObject]$props
        }
    }
}

function Get-MapiAccount {
    [CmdletBinding()]
    param(
        $Account
    )

    # Get Profile root path
    $profRoot = $Account.PSPath.SubString(0, $Account.PSPath.IndexOf($KnownSections.AccountManager))

    $accountName = $Account.'Account Name'
    $serviceUid = [BitConverter]::ToString($Account.'Service UID').Replace('-', [String]::Empty)
    $service = Join-Path $profRoot $serviceUid | Get-ItemProperty -Name $PropTags.PR_EMSMDB_SECTION_UID -ErrorAction SilentlyContinue
    $emsmdbUidBin = $service.$($PropTags.PR_EMSMDB_SECTION_UID)
    $emsmdbUid = [BitConverter]::ToString($emsmdbUidBin).Replace('-', '').ToLowerInvariant()

    # Get EMSMDB section properties
    $emsmdbProperties = @(
        $PropTags.PR_DISPLAY_NAME
        $PropTags.PR_EMSMDB_CRED_DOMAINNAME
        $PropTags.PR_EMSMDB_CRED_USERNAME
        $PropTags.PR_EMSMDB_IDENTITY_UNIQUEID
        $PropTags.PR_PROFILE_USER_FULL_NAME
        $PropTags.PR_PROFILE_OFFLINE_STORE_PATH
        $PropTags.PR_PROFILE_CONFIG_FLAGS
        $PropTags.PR_PROFILE_CONFIG_FLAGS_EX
        $PropTags.PR_PROFILE_SYNC_MONTHS
        $PropTags.PR_PROFILE_SYNC_DAYS
        $PropTags.PR_PROFILE_OFFICE365_MAILBOX
        $PropTags.PR_PROFILE_EXCHANGE_CONSUMER_ACCOUNT
        $PropTags.PR_PROFILE_USER_EMAIL_ADDRESSES
        $PropTags.PR_PROFILE_ACCT_NAME_W
    )

    $emsmdb = Join-Path $profRoot $emsmdbUid | Get-ItemProperty -Name $emsmdbProperties -ErrorAction SilentlyContinue

    $props = [ordered]@{
        Path             = Convert-Path -LiteralPath $Account.PSPath
        Profile          = $null
        AccountType      = 'MAPI'
        AccountName      = $accountName
        IsDefaultAccount = $false
        EmsmdbUid        = New-Object System.Guid -ArgumentList (, $emsmdbUidBin)
    }

    if ($Account.'Delivery Folder EntryID') {
        $props.DeliveryFolderEntryID = [BitConverter]::ToString($Account.'Delivery Folder EntryID').Replace('-', [String]::Empty)
    }

    if ($displayNameBin = $emsmdb.$($PropTags.PR_DISPLAY_NAME)) {
        $props.DisplayName = ConvertFrom-CString $displayNameBin
    }

    if ($credDomainName = $emsmdb.$($PropTags.PR_EMSMDB_CRED_DOMAINNAME)) {
        $props.CredentialDomainName = ConvertFrom-CString $credDomainName
    }

    if ($credUserName = $emsmdb.$($PropTags.PR_EMSMDB_CRED_USERNAME)) {
        $props.CredentialUserName = ConvertFrom-CString $credUserName
    }

    if ($identityUniqueIdBin = $emsmdb.$($PropTags.PR_EMSMDB_IDENTITY_UNIQUEID)) {
        $props.IdentityUniqueId = ConvertFrom-CString $identityUniqueIdBin
    }

    if ($userFullNameBin = $emsmdb.$($PropTags.PR_PROFILE_USER_FULL_NAME)) {
        $props.UserFullName = ConvertFrom-CString $userFullNameBin
    }

    if ($ostPath = $emsmdb.$($PropTags.PR_PROFILE_OFFLINE_STORE_PATH)) {
        $props.OstPath = ConvertFrom-CString $ostPath
        $props.OstSize = 'Unknown'

        if ($props.OstPath -and (Test-Path $props.OstPath)) {
            if ($size = Get-ItemProperty $props.OstPath -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Length) {
                $props.OstSize = Format-ByteSize $size
            }
        }
        else {
            $props.OstSize = 'Path does not exist'
        }
    }

    if ($configFlagsBin = $emsmdb.$($PropTags.PR_PROFILE_CONFIG_FLAGS)) {
        [Win32.Mapi.ProfileConfigFlags]$configFlags = [BitConverter]::ToUInt32($configFlagsBin, 0)
        $props.IsCachedMode = $configFlags.HasFlag([Win32.Mapi.ProfileConfigFlags]::CONFIG_OST_CACHE_PRIVATE)
        $props.DownloadPublicFolderFavorites = $configFlags.HasFlag([Win32.Mapi.ProfileConfigFlags]::CONFIG_OST_CACHE_PUBLIC)
        $props.DownloadSharedFolders = $configFlags.HasFlag([Win32.Mapi.ProfileConfigFlags]::CONFIG_OST_CACHE_DELEGATE_PIM)
    }

    if ($isOffice365MailboxBin = $emsmdb.$($PropTags.PR_PROFILE_OFFICE365_MAILBOX)) {
        $props.IsOffice365Mailbox = [System.BitConverter]::ToInt16($isOffice365MailboxBin, 0) -eq 1
    }

    if ($isConsumerAccountBin = $emsmdb.$($PropTags.PR_PROFILE_EXCHANGE_CONSUMER_ACCOUNT)) {
        $props.IsConsumerAccount = [System.BitConverter]::ToInt16($isConsumerAccountBin, 0) -eq 1
    }

    if ($emailAddressesBin = $emsmdb.$($PropTags.PR_PROFILE_USER_EMAIL_ADDRESSES)) {
        # TODO: To be removed later
        try {
            $props.UserEmailAddresses = Convert-MVUnicode $emailAddressesBin
        }
        catch {
            Write-Error -Message "Convert-MVUnicode failed. $_" -Exception $_.Exception
        }
    }

    if ($profAccountNameBin = $emsmdb.$($PropTags.PR_PROFILE_ACCT_NAME_W)) {
        $props.ProfileAccountName = ConvertFrom-CString $profAccountNameBin
    }

    # Get Sync Window
    $syncMonths = $null
    $syncDays = $null

    if ($syncMonthsBin = $emsmdb.$($PropTags.PR_PROFILE_SYNC_MONTHS)) {
        $syncMonths = [System.BitConverter]::ToInt32($syncMonthsBin, 0)
    }

    if ($syncDaysBin = $emsmdb.$($PropTags.PR_PROFILE_SYNC_DAYS)) {
        $syncDays = [System.BitConverter]::ToInt32($syncDaysBin, 0)
    }

    $props.SyncWindow = Get-SyncWindow -Days $syncDays -Months $syncMonths

    # Shared Calendar (low 2 bytes of PR_PROFILE_CONFIG_FLAGS_EX)
    if ($configFlagsExBin = $emsmdb.$($PropTags.PR_PROFILE_CONFIG_FLAGS_EX)) {
        [Win32.Mapi.SharedCalProfileConfigFlags]$props.SharedCalendarOption = [BitConverter]::ToInt32($configFlagsExBin, 0) -band 0xffff
    }

    # Connected Experience
    if ($props.IdentityUniqueId) {
        $props.ConnectedExperienceEnabled = Get-ConnectedExperience $props.IdentityUniqueId | Select-Object -ExpandProperty 'Enabled'
    }

    [PSCustomObject]$props
}

function Format-ByteSize {
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $Size
    )

    $suffix = "B", "KB", "MB", "GB", "TB", "PB"
    $index = 0

    while ($Size -gt 1kb) {
        $Size = $Size / 1kb
        $index++
    }

    "{0:N2} {1}" -f $Size, $suffix[$index]
}

<#
.SYNOPSIS
    Get a string from a byte array of C String (i.e. null-terminated ASCII or UTF-16 char array).
    The data is interpreted as a Unicode character (UTF-16) by default. Use "Ascii" switch for single-byte char.
#>
function ConvertFrom-CString {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [Parameter(Mandatory)]
        [byte[]]$Bin,
        # Interpret as single-byte char
        [switch]$Ascii
    )

    process {
        if ($Ascii) {
            # ASCII char array ends with a single NULL (0x00)
            $terminatingNullCount = 1
            [System.Text.Encoding]::ASCII.GetString($Bin, 0, $Bin.Length - $terminatingNullCount)
        }
        else {
            # Unicode char array ends with a double-byte NULL (0x00 00)
            $terminatingNullCount = 2
            [System.Text.Encoding]::Unicode.GetString($Bin, 0, $Bin.Length - $terminatingNullCount)
        }
    }
}

<#
.SYNOPSIS
    Convert a string to a byte array of a C string (i.e. null-terminated ASCII or UTF-16 char array)
#>
function ConvertTo-CString {
    [CmdletBinding()]
    [OutputType([byte[]])]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [string]$String,
        [switch]$Ascii
    )

    $encoding = if ($Ascii) {
        [System.Text.Encoding]::ASCII
    }
    else {
        [System.Text.Encoding]::Unicode
    }

    @(
        $encoding.GetBytes($String)
        if ($Ascii) { 0x00 } else { 0x00, 0x00 }
    )
}

<#
.SYNOPSIS
    Parse PT_MV_UNICODE value and return an array of strings
#>
function Convert-MVUnicode {
    [CmdletBinding()]
    [OutputType([string[]])]
    param(
        [Parameter(Mandatory)]
        [byte[]]$Bin
    )

    $reader = $null

    try {
        $stream = New-Object System.IO.MemoryStream -ArgumentList (, $Bin)
        $reader = New-Object System.IO.BinaryReader $stream

        # Number of strings
        $count = $reader.ReadInt32()

        # Next 4 or 8 bytes are offset to the start of each string (4 bytes for 32 bit Outlook, 8 bytes 64 bit Outlook)
        # Note: For some unknown reason, sometimes there are mix of both 4 bytes and 8 bytes in different accounts. So, can't just rely on the Office bitness.
        # Because these offsets must be less than 32-bit int max, read 8 bytes first, then if it's greater than 0xffffffff, assume 4 byte offsets.
        $offsets = @(
            for ($i = 0; $i -lt $count; ++$i) {
                $offset64 = $reader.ReadInt64()

                # suffix "L" is for long data type
                if ($offset64 -le 0xffffffffL) {
                    $offset64
                }
                else {
                    # Rewind and read as 4-byte int
                    $reader.BaseStream.Position -= 8
                    $reader.ReadInt32()
                }
            }
        )

        $reader.BaseStream.Position = $offsets[0]

        @(
            for ($i = 0; $i -lt $count; ++$i) {
                $currentOffset = $offsets[$i]

                if ($i -lt $count - 1) {
                    $nextOffset = $offsets[$i + 1]
                }
                else {
                    # For the last string, read to the end
                    $nextOffset = $reader.BaseStream.Length
                }

                $bytes = $reader.ReadBytes($nextOffset - $currentOffset)
                [System.Text.Encoding]::Unicode.GetString($bytes)
            }
        )
    }
    finally {
        if ($reader) {
            $reader.Dispose()
        }
    }
}

<#
.SYNOPSIS
    Set a MAPI account's Accout Name & PR_PROFILE_ACCT_NAME_W
#>
function Set-MapiAccountName {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ProfileName,
        [string]$AccountName,
        [Parameter(Mandatory)]
        [string]$NewName
    )

    $prof = Get-OutlookProfile -Name $ProfileName

    if (-not $prof) {
        Write-Error "Cannot find a profile called `"$ProfileName`""
        return
    }

    $accounts = @(
        if ($PSBoundParameters.ContainsKey('AccountName')) {
            $prof.Accounts | Where-Object { $_.AccountName -eq $AccountName -and $_.AccountType -eq 'MAPI' }
        }
        else {
            $prof.Accounts | Where-Object { $_.AccountType -eq 'MAPI' }
        }
    )

    $account = switch ($accounts.Count) {
        0 {
            if ($PSBoundParameters.ContainsKey('AccountName')) {
                Write-Error "Cannot find a MAPI account called `"$AccountName`" in profile `"$ProfileName`". Available MAPI account(s): $($prof.Accounts | Where-Object {$_.AccountType -eq 'MAPI'} | Select-Object -exp 'AccountName')"
            }
            else {
                Write-Error "Cannot find a MAPI account in profile `"$ProfileName`""
            }

            return
        }
        1 {
            $accounts[0]
            break
        }
        default {
            if ($PSBoundParameters.ContainsKey('AccountName')) {
                # There should be only one account that matches the given name, but just in case.
                Write-Error "Found multiple MAPI accounts called `"$AccountName`" in profile `"$ProfileName`""
            }
            else {
                Write-Error "Found multiple MAPI accounts in profile `"$ProfileName`". MAPI accounts: $($prof.Accounts | Where-Object {$_.AccountType -eq 'MAPI'} | Select-Object -exp 'AccountName').`nSelect the target account with -AccountName parameter"
            }

            return
        }
    }

    # Set "Account Name" (PROP_ACCT_NAME == 0x0002000f)
    $err = Set-ItemProperty -Path ('Registry::' + $account.Path) -Name 'Account Name' -Value $NewName -Type String 2>&1

    if ($err) {
        Write-Error -Message "Failed to set `"Account Name`". $err" -Exception $err.Exception
        return
    }

    # Set PR_PROFILE_ACCT_NAME_W of EMSMDB section
    $emsmdbUid = [BitConverter]::ToString($account.EmsmdbUid.ToByteArray()).Replace('-', '').ToLowerInvariant()
    $emsmdbPath = Join-Path ('Registry::' + $prof.Path) $emsmdbUid
    $mapiString = ConvertTo-CString -String $NewName

    $err = Set-ItemProperty -Path $emsmdbPath -Name $PropTags.PR_PROFILE_ACCT_NAME_W -Value $mapiString -Type Binary 2>&1

    if ($err) {
        Write-Error -Message "Failed to set `"PR_PROFILE_ACCT_NAME_W`". $err" -Exception $err.Exception
    }
}

<#
.SYNOPSIS
    Get corrupt file information stored at 'HKCU\Software\Microsoft\Office\16.0\MAPI\Stores\CorruptFiles'
#>
function Get-MapiCorruptFiles {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    # https://github.com/MicrosoftDocs/OfficeDocs-DeployOffice/blob/public/DeployOffice/privacy/required-diagnostic-data.md
    $NdbType = @(
        'NdbUndefined' # 0
        'NdbSmall'     # 1
        'NdbLarge'     # 2
        'NdbTardis'    # 3
    )

    $corruptFiles = Join-Path $userRegRoot 'Software\Microsoft\Office\16.0\MAPI\Stores\CorruptFiles' | Get-ItemProperty -ErrorAction SilentlyContinue | Select-Object -Property * -ExcludeProperty 'PS*'

    if ($corruptFiles) {
        # Enumerate properties.
        # Reg value is Binary type (e.g. "2024-02-16-06:29::59.0609"=hex:03,00,....)
        foreach ($prop in ($corruptFiles | Get-Member -MemberType Properties)) {
            # Registry name is timestamp. But this string is not formatted in such a way that [DateTime] can parse. So just leave it as is.
            $time = $prop.Name
            $dataBin = $corruptFiles.$time
            $corruptState = [System.BitConverter]::ToUInt32($dataBin, 0)
            $corruptAction = $corruptState -shr 16
            $corruptType = $corruptState -band 0xffff
            $fileName = [System.Text.Encoding]::Unicode.GetString($dataBin[4..($dataBin.Length - 1)])

            [PSCustomObject]@{
                CorruptAction = $corruptAction
                CorruptType   = $NdbType[$corruptType]
                FileName      = $fileName
                TimeStamp     = $time
            }
        }
    }
}

<#
.SYNOPSIS
    Remove DeliveryFolderEntryID from a MAPI account if it's Online mode.
#>
function Remove-DeliveryFolderEntryID {
    [CmdletBinding()]
    param(
        [string]$User,
        [string]$ProfileName
    )

    $olkPrfArgs = @{}

    if ($User) {
        $olkPrfArgs.User = $User
    }

    if ($ProfileName) {
        $olkPrfArgs.Name = $ProfileName
    }

    Get-OutlookProfile @olkPrfArgs | & {
        process {
            foreach ($account in $_.Accounts) {
                if ($account.AccountType -eq 'MAPI' -and -not $account.IsCachedMode -and $account.DeliveryFolderEntryID) {
                    $err = Remove-ItemProperty -Path "Registry::$($account.Path)" -Name 'Delivery Folder EntryID' 2>&1 | Select-Object -First 1

                    if ($err) {
                        Write-Error -Message "Failed to remove 'Delivery Folder EntryID' from a MAPI account `"$($account.DisplayName)`" in Profile `"$($_.Name)`". $err" -Exception $err.Exception
                    }
                    else {
                        Write-Verbose "Successfully removed 'Delivery Folder EntryID' from Profile `"$($account.Profile)`" MAPI Account `"$($account.DisplayName)`""
                    }
                }
            }
        }
    }
}

<#
.SYNOPSIS
    Insert "Policies" after "Software" in the given registry path.
    e.g., 'HKCU:\Software\Microsoft\Office\' --> 'HKCU:\Software\Policies\Microsoft\Office\'

    If the given path is already a policy path, then it is returned as is.
    In both cases, the returned string will be prefixed with 'Registry::'

    * If the path is already prefixed with "Registry::" or "Microsoft.PowerShell.Core\Registry::", no prefix will be added.
#>
function ConvertTo-PolicyPath {
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter(Mandatory, ValueFromPipeline)]
        [string]$Path
    )

    process {
        $policyPath = $Path

        if ($Path -match '(?<Head>^.*\\Software)\\(?<Tail>.*)') {
            # If it looks like "...\Software\Policies\...", then do nothing.
            if (-not $Matches['Tail'].StartsWith('Policies\')) {
                $policyPath = Join-Path $Matches['Head'] 'Policies' `
                | Join-Path -ChildPath $Matches['Tail']
            }
        }

        # Add prefix if necessary.
        # Note that no need to add prefix if it looks like "Microsoft.PowerShell.Core\Registry::"
        if (-not ($policyPath -match 'Registry::')) {
            $policyPath = "Registry::$policyPath"
        }

        $policyPath
    }
}

<#
.SYNOPSIS
    Test if a given registry path is a policy path ("...\Software\Policies\...")
#>
function Test-PolicyPath {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [string]$Path
    )

    process {
        $Path -match '\\Software\\Policies\\'
    }
}

function Get-OutlookOption {
    [CmdletBinding()]
    param (
        $User
    )

    function New-Option {
        param (
            [Parameter(Mandatory)]
            $Name,
            [Parameter(Mandatory)]
            $Description,
            [Parameter(Mandatory)]
            [ValidateSet('Mail', 'Calendar', 'General', 'Tasks', 'Advanced', 'Power', 'Security', 'Setup', 'Search')]
            $Category,
            $Value
        )

        [PSCustomObject]@{
            Name        = $Name
            Description = $Description
            Category    = $Category
            Value       = $Value
            Path        = $null
            IsPolicy    = $false
        }
    }

    function Set-Option {
        param (
            [Parameter(Mandatory)]
            # Name of registry value
            $Name,
            [Parameter(Mandatory)]
            $Property,
            # Default converter just converts non-zero to $true
            [ScriptBlock]$Converter = { param ($val) $val -ne 0 },
            [Parameter(Mandatory)]
            $Options
        )

        $regValue = $Property.$Name

        if ($null -ne $regValue) {
            $option = $Options | Where-Object { $_.Name -eq $Name } | Select-Object -First 1
            $option.Value = & $Converter $regValue $Name
            $option.Path = $Property | Convert-Path -ErrorAction SilentlyContinue

            if (Test-PolicyPath $option.Path) {
                $option.IsPolicy = $true
            }
        }
    }

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    $major = $officeInfo.Version.Split('.')[0]

    $optionsPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Options"
    $prefPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Preferences"
    $powerPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Power"
    $securityPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Security"
    $setupPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Setup"
    $searchPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Search"

    # Set default values for options I'm interested in.
    $options = @(
        New-Option -Name 'Send Mail Immediately' -Description 'Send Mail Immediately' -Category Mail -Value $true
        New-Option -Name 'SaveAllMIMENotJustHeaders' -Description 'Save entire MIME message' -Category Mail -Value $false
        New-Option -Name 'EditorPreference' -Description 'Specifies editor to use for mail items' -Category Mail -Value $null
        New-Option -Name 'NewMailDesktopAlerts' -Description 'Display a Desktop Alert' -Category Mail -Value $true
        New-Option -Name 'NewMailDesktopAlertsDRMPreview' -Description 'Enable preview for Rights Protected messages' -Category Mail -Value $false
        New-Option -Name 'SaveSent' -Description 'Save copies of messages in the Sent Items folder' -Category Mail -Value $true
        New-Option -Name 'DelegateSentItemsStyle' -Description "When set to 1, items sent on behalf of a manager will now go to the manager's sent items box" -Category Mail -Value $false
        New-Option -Name 'EnableAppsInOutlook' -Description "Shows apps in Outlook" -Category General -Value $true
        New-Option -Name 'UseNewOutlook' -Description 'Use the new Outlook for Windows' -Category General -Value $false
        New-Option -Name 'HideNewOutlookToggle' -Description 'Hide the "Try the new Outlook" toggle in Outlook Desktop' -Category General -Value $false
        New-Option -Name 'ShowLegacySharingUX' -Description 'Turn off Calendar Sharing REST API and use Legacy UI' -Category Calendar -Value $false
        New-Option -Name 'EnableMeetingCopy' -Description 'Re-enable copying meetings:' -Category Calendar -Value $false
        New-Option -Name 'ShowLegacyRoomFinder' -Description 'Show legacy room finder' -Category Calendar -Value $false
        New-Option -Name 'CalendarEditorPreference' -Description "Specifies editor to use for calendar items" -Category Calendar -Value $null
        New-Option -Name 'OpenTasksWithToDoApp' -Description 'When opening from a reminder, open tasks with ToDo App' -Category Tasks -Value $false
        New-Option -Name 'Autodetect_CodePageOut' -Description 'Automatically select encoding for outgoing messages' -Category Advanced -Value $true
        New-Option -Name 'Default_CodePageOut' -Description 'Preferred encoding for outgoing messages' -Category Advanced -Value $null
        New-Option -Name 'HighCostMeteredNetworkBehavior' -Description 'Behavior on a high cost metered network' -Category Power -Value 'Default'
        New-Option -Name 'ConservativeMeteredNetworkBehavior' -Description 'Behavior on a conservative metered network' -Category Power -Value 'Default'
        New-Option -Name 'BatteryMode' -Description 'Battery mode' -Category Power -Value 'Default'
        New-Option -Name 'MarkInternalAsUnsafe' -Description 'Use Protected View for attachments received from internal senders' -Category Security -Value $false
        New-Option -Name 'EnableUnsafeClientMailRules' -Description 'Enable executing client side mail rules which start an application, or invoke a VBA macro' -Category Security -Value $false
        New-Option -Name 'EnableRoamingFolderHomePages' -Description 'Enable folder homepage' -Category Security -Value $false
        New-Option -Name 'DisableOffice365SimplifiedAccountCreation' -Description 'Using simplified account creation to add an account to Outlook' -Category Setup -Value $false
        New-Option -Name 'DisableServerAssistedSearch' -Description 'Disables Outlook from requesting and using Search results from Exchange for cached and non-cached mailbox items. Instead it will use search results from windows search service' -Category Search -Value $false
        New-Option -Name 'DisableServerAssistedSuggestions' -Description 'Disables Outlook from requesting search suggestions from Exchange' -Category Search -Value $false
    )

    $PSDefaultParameterValues['Set-Option:Options'] = $options

    & {
        Join-Path $optionsPath 'Mail'
        Join-Path $optionsPath 'Mail' | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'Send Mail Immediately'
            Set-Option -Name 'SaveAllMIMENotJustHeaders'

            Set-Option -Name 'EditorPreference' -Converter {
                param ($regValue)
                switch (($regValue -band 0x00ff0000) -shr 16) {
                    1 { 'PlainText'; break }
                    2 { 'HTML'; break }
                    3 { 'RTF'; break }
                    default { ("Unknown (0x{0:x})" -f $regValue) }
                }
            }
        }
    }

    & {
        Join-Path $optionsPath 'Calendar'
        Join-Path $optionsPath 'Calendar' | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'ShowLegacySharingUX'
            Set-Option -Name 'EnableMeetingCopy'
            Set-Option -Name 'ShowLegacyRoomFinder'

            Set-Option -Name 'CalendarEditorPreference' -Converter {
                param ($regValue)
                switch (($regValue -band 0x00ff0000) -shr 16) {
                    1 { 'PlainText'; break }
                    2 { 'HTML'; break }
                    3 { 'RTF'; break }
                    default { ("Unknown (0x{0:x})" -f $regValue) }
                }
            }
        }
    }

    & {
        Join-Path $optionsPath 'General'
        Join-Path $optionsPath 'General' | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'HideNewOutlookToggle'
        }
    }

    & {
        $prefPath
        $prefPath | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'NewMailDesktopAlerts'
            Set-Option -Name 'NewmailDesktopAlertsDRMPreview'
            Set-Option -Name 'OpenTasksWithToDoApp'
            Set-Option -Name 'SaveSent'
            Set-Option -Name 'DelegateSentItemsStyle'
            Set-Option -Name 'EnableAppsInOutlook'
            Set-Option -Name 'UseNewOutlook'
        }
    }

    & {
        Join-Path $optionsPath 'MSHTML\International\'
        Join-Path $optionsPath 'MSHTML\International\' | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'Autodetect_CodePageOut'
            Set-Option -Name 'Default_CodePageOut' -Converter { param ($regValue) [System.Text.Encoding]::GetEncoding($regValue).WebName }
        }
    }

    & {
        $powerPath
        $powerPath | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_

            $meteredNetworkBehaviorConverter = {
                param ($regValue, $regName)
                switch ($regValue) {
                    0 { 'Default'; break }
                    1 { 'Ignore'; break }
                    2 { if ($regName -eq 'ConservativeMeteredNetworkBehavior') { 'TreatAsHighCost' } else { 'Invalid' }; break }
                    default { 'Invalid'; break }
                }
            }

            Set-Option -Name 'HighCostMeteredNetworkBehavior' -Converter $meteredNetworkBehaviorConverter
            Set-Option -Name 'ConservativeMeteredNetworkBehavior' -Converter $meteredNetworkBehaviorConverter

            $batteryModeConverter = {
                param ($regValue)
                switch ($regValue) {
                    0 { 'Default'; break }
                    1 { 'Always'; break }
                    2 { 'Never'; break }
                    default { 'Invalid'; break }
                }
            }

            Set-Option -Name 'BatteryMode' -Converter $batteryModeConverter
        }
    }

    & {
        $securityPath
        $securityPath | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'MarkInternalAsUnsafe'
            Set-Option -Name 'EnableUnsafeClientMailRules'
            Set-Option -Name 'EnableRoamingFolderHomePages'
        }
    }

    & {
        $setupPath
        $setupPath | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'DisableOffice365SimplifiedAccountCreation'
        }
    }

    & {
        $searchPath
        $searchPath | ConvertTo-PolicyPath
    } | Get-ItemProperty -ErrorAction SilentlyContinue | & {
        process {
            $PSDefaultParameterValues['Set-Option:Property'] = $_
            Set-Option -Name 'DisableServerAssistedSearch'
            Set-Option -Name 'DisableServerAssistedSuggestions'
        }
    }

    $options
}

<#
.SYNOPSIS
    Get Outlook's PickLogonProfile setting.
#>
function Get-PickLogonProfile {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $pickLogonProfile = Get-ItemProperty (Join-Path $userRegRoot 'SOFTWARE\Microsoft\Exchange\Client\Options') -Name 'PickLogonProfile' -ErrorAction SilentlyContinue `
    | Select-Object -ExpandProperty 'PickLogonProfile'

    if ($pickLogonProfile -eq '1') {
        $true
    }
    else {
        $false
    }
}

<#
.SYNOPSIS
    Let Outlook prompt for a profile to be used.
#>
function Enable-PickLogonProfile {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $optionsPath = Join-Path $userRegRoot 'SOFTWARE\Microsoft\Exchange\Client\Options'

    if (-not (Test-Path $optionsPath)) {
        $null = New-Item $optionsPath -Force -ErrorAction Stop
    }

    # Type is string
    Set-ItemProperty $optionsPath -Name 'PickLogonProfile' -Value '1'
}

<#
.SYNOPSIS
    Let Outlook not prompt for a profile to be used.
#>
function Disable-PickLogonProfile {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $optionsPath = Join-Path $userRegRoot 'SOFTWARE\Microsoft\Exchange\Client\Options'

    if (Test-Path $optionsPath) {
        Set-ItemProperty $optionsPath -Name 'PickLogonProfile' -Value '0'
    }
}

function Disable-AccountSetupV2 {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo
    $major = $officeInfo.Version.Split('.')[0]
    $setupPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Setup\"

    if (-not (Test-Path $setupPath)) {
        $null = New-Item $setupPath -ErrorAction Stop
    }

    Set-ItemProperty $setupPath -Name 'DisableOffice365SimplifiedAccountCreation' -Value 1 -Type DWord
}

function Enable-AccountSetupV2 {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo
    $major = $officeInfo.Version.Split('.')[0]
    $setupPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\Setup\"

    if (-not (Test-Path $setupPath)) {
        return
    }

    Remove-ItemProperty $setupPath -Name 'DisableOffice365SimplifiedAccountCreation'
}

function Get-WordMailOption {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo
    $major = $officeInfo.Version.Split('.')[0]

    Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Word\Options\WordMail" `
    | Get-ItemProperty `
    | Select-Object -Property '*' -ExcludeProperty 'PSParentPath', 'PSChildName', 'PSProvider'
}

<#
.SYNOPSIS
Helper function to get the locations of cached Autodiscover XML files.
#>
function Get-CachedAutodiscoverLocation {
    [CmdletBinding()]
    param(
        $User
    )

    # Check %LOCALAPPDATA%\Microsoft\Outlook and path specified by "ForcePSTPath" registry value.

    # LOCALAPPDATA
    if ($localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData') {
        [PSCustomObject]@{
            Name = 'UnderLocalAppData'
            Path = Join-Path $localAppdata -ChildPath 'Microsoft\Outlook'
        }
    }

    # ForcePSTPath if any
    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    $ver = ($officeInfo.Version.Split('.')[0] -as [int]).ToString('00.0')
    $ForcePSTPath = 'ForcePSTPath'

    & {
        "SOFTWARE\Policies\Microsoft\Office\$ver\Outlook"
        "SOFTWARE\Microsoft\Office\$ver\Outlook"
    } `
    | Join-Path -Path $userRegRoot -ChildPath { $_ } `
    | Get-ItemProperty -Name $ForcePSTPath -ErrorAction SilentlyContinue | & {
        process {
            [PSCustomObject]@{
                Name = $ForcePSTPath
                Path = [System.Environment]::ExpandEnvironmentVariables($_.$ForcePSTPath)
            }
        }
    } `
    | Select-Object -First 1  # If ForcePSTPath is found in the policy key, no need to check the rest.
}

<#
.SYNOPSIS
Save cached Autodiscover XML files
#>
function Save-CachedAutodiscover {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        # Where to save
        $Path,
        # Target user name
        [string]$User
    )

    if ($User -and -not (Resolve-User $User)) {
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $cachePaths = Get-CachedAutodiscoverLocation -User $User

    foreach ($cachePath in $cachePaths) {
        Write-Log "Searching $($cachePath.Name) $($cachePath.Path)"

        $saveArgs = @{
            Filter        = '*Autod*.xml'
            IncludeHidden = $true
            PassThru      = $true
        }

        & {
            Save-Item -Path $cachePath.Path -Destination $Path @saveArgs

            if ($cachePath.Name -eq 'UnderLocalAppData') {
                Save-Item -Path "$($cachePath.Path)\16" -Destination "$Path\16" @saveArgs
            }
        } | Remove-HiddenAttribute
    }
}

<#
.SYNOPSIS
Remove cached Autodiscover XML files
#>
function Remove-CachedAutodiscover {
    [CmdletBinding()]
    param(
        # Target user name
        [string]$User
    )

    if ($User -and -not (Resolve-User $User)) {
        return
    }

    Get-CachedAutodiscoverLocation -User $User | & {
        param ([Parameter(ValueFromPipeline)]$cachePath)
        process {
            Get-ChildItem -LiteralPath $cachePath.Path -Filter '*Autod*.xml' -Force -Recurse:($cachePath.Name -eq 'UnderLocalAppData') `
            | Remove-Item -Force
        }
    }
}

<#
.SYNOPSIS
Save cached Outlook/OPX config json files
#>
function Save-CachedOutlookConfig {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        # Where to save
        $Path,
        # Target user name
        [string]$User
    )

    $LocalAppData = 'Local AppData'
    $sourcePath = Get-UserShellFolder -User $User -ShellFolderName $LocalAppData | Join-Path -ChildPath 'Microsoft\Outlook\16'

    if (-not $sourcePath) {
        Write-Error "Cannot find $LocalAppData for $User"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    Save-Item -Path $sourcePath -Filter '*Config*.json' -IncludeHidden -Destination $Path -PassThru | Remove-HiddenAttribute
}

<#
.SYNOPSIS
Save Office WebServiceCache under %LOCALAPPDATA%\Microsoft\Office\16.0\WebServiceCache\
#>
function Save-WebServiceCache {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        # Where to save
        $Path,
        # Target user name
        [string]$User
    )

    $LocalAppData = 'Local AppData'
    $sourcePath = Get-UserShellFolder -User $User -ShellFolderName $LocalAppData | Join-Path -ChildPath 'Microsoft\Office\16.0\WebServiceCache\'

    if (-not $sourcePath) {
        Write-Error "Cannot find $LocalAppData for $User"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    Save-Item -Path $sourcePath -IncludeHidden -Destination $Path -Recurse -PassThru | Remove-HiddenAttribute
}

<#
.SYNOPSIS
    Run MdmDiagnosticsTool.exe and save its output to the given directory.

.EXAMPLE
    Save-MdmDiagnostics -Path "C:\Temp\MdmDiagnostics"
#>
function Save-MdmDiagnostics {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        # Where to save (can be new or existing directory)
        $Path
    )

    if (Test-Path $Path -PathType Leaf) {
        Write-Error "$Path is a file. Please specify a directory path."
        return
    }

    $mdmDiag = Get-Command 'MdmDiagnosticsTool.exe' -ErrorAction SilentlyContinue

    if (-not $mdmDiag) {
        Write-Error "MdmDiagnosticsTool.exe not found"
        return
    }

    # Create the directory if it does not exist
    if (-not (Test-Path $Path)) {
        $null = New-Item -Path $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    $err = $($null = & $mdmDiag -out $Path) 2>&1 | Select-Object -First 1
    $exitCode = $LastExitCode

    if ($exitCode -ne 0) {
        Write-Error "MdmDiagnosticsTool.exe failed with exit code $exitCode. $err"
    }
}

function Remove-HiddenAttribute {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('FullName')]
        # File path
        [string]$Path
    )

    process {
        $prop = Get-ItemProperty $Path

        if (-not $prop) {
            return
        }

        if ($prop.Attributes -band [IO.FileAttributes]::Hidden) {
            Set-ItemProperty $Path -Name Attributes -Value ($prop.Attributes -band -bnot [IO.FileAttributes]::Hidden)
        }
    }
}

<#
.SYNOPSIS
Remove cached OutlookConfig/OPX json files
#>
function Remove-CachedOutlookConfig {
    [CmdletBinding()]
    param(
        # Target user name
        [string]$User
    )

    if ($localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData') {
        $sourcePath = Join-Path $localAppdata -ChildPath 'Microsoft\Outlook'
    }
    else {
        Write-Error "Cannot find LocalAppData for $User"
    }

    Get-ChildItem -LiteralPath $sourcePath -Filter '*Config*.json' -Force -Recurse | Remove-Item -Force
}

<#
.SYNOPSIS
Remove cached Identities & Tokens
#>
function Remove-IdentityCache {
    [CmdletBinding()]
    param(
        [string]$User
    )

    # You need to be elevated to restart TokenBroker service
    if (-not (Test-RunAsAdministrator)) {
        Write-Error "Please run as administrator"
        return
    }

    # Remove Office Identity registry sub keys
    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    Join-Path $userRegRoot 'Software\Microsoft\Office\16.0\Common\Identity' `
    | Get-ChildItem -ErrorAction SilentlyContinue `
    | Remove-Item -Recurse -Force

    $localAppData = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppData) {
        return
    }

    $TokenBrokerService = 'TokenBroker'
    Set-Service $TokenBrokerService -StartupType Disabled
    Stop-Service $TokenBrokerService

    # Remove identity and token cache
    & {
        'Microsoft\OneAuth\accounts'

        # IdentityCache
        'Microsoft\IdentityCache'

        # TokenBroker Cache
        'Microsoft\TokenBroker\Cache'

        # Accounts
        'Packages\Microsoft.AAD.BrokerPlugin_cw5n1h2txyewy\ac\TokenBroker\Accounts'
        'Packages\Microsoft.Windows.CloudExperienceHost_cw5n1h2txyewy\AC\TokenBroker\Accounts'
    } `
    | Join-Path $localAppData -ChildPath { $_ } `
    | Where-Object { Test-Path $_ } `
    | Remove-Item -Recurse -Force

    # Restart TokenBroker service
    Write-Verbose "Restarting TokenBroker service"
    Set-Service $TokenBrokerService -StartupType Manual
    Start-Service $TokenBrokerService
}

function Start-LdapTrace {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true, Position = 0, HelpMessage = "Directory for output file")]
        [string]$Path,
        [Parameter(Mandatory = $true, HelpMessage = "Process name to trace. e.g. Outlook.exe")]
        [Alias('TargetProcess')]
        [string]$TargetExecutable,
        [string]$FileName = "LDAP_$(Get-DateTimeString).etl",
        [string]$SessionName = 'LdapTrace',
        [ValidateSet('NewFile', 'Circular')]
        [string]$LogFileMode = 'NewFile',
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MaxFileSizeMB = 256
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    # Process name must contain the extension such as "Outlook.exe", instead of "Outlook"
    $TargetExecutable = Get-ProcessNameWithExtension $TargetExecutable

    # Create a registry key under HKLM\SYSTEM\CurrentControlSet\Services\ldap\tracing
    $keypath = "Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\ldap\tracing"

    if (-not (Test-Path $keypath)) {
        # Create "tracing" key
        $err = $($null = New-Item (Split-Path $keypath) -Name 'tracing') 2>&1

        if ($err) {
            Write-Error "Failed to create $keypath. Make sure to run as an administrator"
            return
        }
    }

    # Create a key under HKLM\SYSTEM\CurrentControlSet\Services\ldap\tracing
    $err = $($null = New-Item $keypath -Name $TargetExecutable) 2>&1

    if ($err) {
        Write-Error "Failed to create a key under $keypath. Make sure to run as an administrator"
        return
    }

    # Configure ETW session parameters
    switch ($LogFileMode) {
        'NewFile' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_NEWFILE) -join ','

            # In order to use newfile, file name must contain "%d"
            if ($FileName -notlike "*%d*") {
                $FileName = [System.IO.Path]::GetFileNameWithoutExtension($FileName) + "_%d.etl"
            }
            break
        }

        'Circular' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_CIRCULAR) -join ','

            if (-not $PSBoundParameters.ContainsKey('MaxFileSizeMB')) {
                $MaxFileSizeMB = 2048
            }
            break
        }
    }

    $traceFile = Join-Path $Path -ChildPath $FileName

    # Start ETW session
    Write-Log "Starting a LDAP trace for $TargetExecutable"
    $err = $($stdout = Invoke-Command {
            $ErrorActionPreference = 'Continue'
            & logman.exe create trace $SessionName -ow -o $traceFile -p Microsoft-Windows-LDAP-Client 0x1a59afa3 0xff -bs 1024 -mode $mode -max $MaxFileSizeMB -ets
        }) 2>&1

    if ($err -or $LASTEXITCODE -ne 0) {
        Write-Error "Failed to start LDAP trace. exit code:$LASTEXITCODE; stdout:`"$stdout`"; error:`"$err`""
        return
    }
}

function Stop-LdapTrace {
    [CmdletBinding()]
    param(
        $SessionName = 'LdapTrace',
        [Alias('TargetProcess')]
        $TargetExecutable
    )

    $session = Get-EtwSession | Where-Object { $_.SessionName -eq $SessionName }

    if ($session) {
        Write-Log "Stopping $SessionName"
        $null = Stop-EtwSession $SessionName
    }
    else {
        Write-Error "Cannot find an ETW session named `"$SessionName`""
    }

    $tracingKey = "Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Services\ldap\tracing\"

    if ($TargetExecutable) {
        # Process name must contain the extension such as "outlook.exe", instead of "outlook"
        $TargetExecutable = Get-ProcessNameWithExtension $TargetExecutable

        $targetPath = Join-Path $tracingKey -ChildPath $TargetExecutable
    }
    else {
        $tracedApps = @(Get-ChildItem $tracingKey -ErrorAction SilentlyContinue)

        if ($tracedApps.Count -eq 0) {
            return
        }
        elseif ($tracedApps.Count -gt 1) {
            Write-Error "Multiple keys are found under $tracingKey. Please specify the target executable with TargetExecutable parameter."
            return
        }

        $targetPath = $tracedApps[0].PSPath
    }

    # Remove a registry key under HKLM\SYSTEM\CurrentControlSet\Services\ldap\tracing (ignore any errors)
    Write-Log "Removing $targetPath"
    $null = Remove-Item $targetPath -ErrorAction SilentlyContinue
}

function Get-OfficeModuleInfo {
    [CmdletBinding()]
    param (
        # Filter files by their name using -match (e.g. 'outlook.exe','mso\d\d.*\.dll'). These are treated as "OR".
        [string[]]$Filters,
        [Threading.CancellationToken]$CancellationToken
    )

    # If MS Office is not installed, bail.
    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    $officePaths = @(
        $officeInfo.InstallPath

        if ($env:CommonProgramFiles) {
            Join-Path $env:CommonProgramFiles 'microsoft shared'
        }

        if (${env:CommonProgramFiles(x86)}) {
            Join-Path ${env:CommonProgramFiles(x86)} 'microsoft shared'
        }
    ) | Select-Object -Unique

    # Get exe and dll
    # It's slightly faster to run gci twice with -Filter than running once with -Include *exe, *.dll
    $officePaths | & {
        process {
            if ($CancellationToken.IsCancellationRequested) {
                return
            }

            Get-ChildItem -Path $_ -Filter '*.exe' -Recurse -ErrorAction SilentlyContinue
            Get-ChildItem -Path $_ -Filter '*.dll' -Recurse -ErrorAction SilentlyContinue
        }
        end {
            # Not really Office components, but let's get system MSVC Runtime also.
            Get-ChildItem -Path 'C:\Windows\System32' -Filter 'msvcp*' -ErrorAction SilentlyContinue
            Get-ChildItem -Path 'C:\Windows\SysWOW64' -Filter 'msvcp*' -ErrorAction SilentlyContinue
        }
    } | & {
        # Apply filters if any
        param ([Parameter(ValueFromPipeline)]$file)
        process {
            if ($CancellationToken.IsCancellationRequested) {
                return
            }

            if ($Filters.Count -eq 0) {
                $file
                return
            }

            foreach ($filter in $Filters) {
                if ($file.Name -match $filter) {
                    $file
                    break
                }
            }
        }
    } | & {
        param ([Parameter(ValueFromPipeline)]$file)
        process {
            if ($file.VersionInfo.FileVersionRaw) {
                $fileVersion = $file.VersionInfo.FileVersionRaw
            }
            else {
                $fileVersion = $file.VersionInfo.FileVersion
            }

            $arch = Get-ImageInfo $file.FullName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Architecture

            [PSCustomObject]@{
                Name         = $file.Name
                FullName     = $file.FullName
                FileVersion  = $fileVersion
                Architecture = $arch
            }
        }
    }
}

function Save-OfficeModuleInfo {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $Path,
        # filter items by their name using -match (e.g. 'outlook.exe','mso\d\d.*\.dll'). These are treated as "OR".
        [string[]]$Filters,
        # Not implemented currently.
        [Threading.CancellationToken]$CancellationToken
    )

    $null = New-Item $Path -ItemType Directory -ErrorAction SilentlyContinue

    $null = $PSBoundParameters.Remove('Path')
    Get-OfficeModuleInfo @PSBoundParameters | Export-Clixml -LiteralPath (Join-Path $Path "$($MyInvocation.MyCommand.Noun).xml")
}

<#
This is an old implementation using a PowerShell Job.
Not used currently but I'm keeping it for a reference in future development.
This uses a named kernel event object for inter PS process (i.e. Job) communication.
#>
function Start-SavingOfficeModuleInfo_PSJob {
    [CmdletBinding()]
    param(
        [parameter(Mandatory = $true)]
        $Path,
        # filter items by their name using -match (e.g. 'outlook.exe','mso\d\d.*\.dll'). These are treated as "OR".
        [string[]]$Filters
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item -ItemType Directory $Path -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    # If MS Office is not installed, bail.
    $officeInfo = Get-OfficeInfo -ErrorAction SilentlyContinue
    if (-not $officeInfo) {
        Write-Error "MS Office is not installed"
        return
    }

    # Create a named event for inter PS process communication
    $eventName = [Guid]::NewGuid().ToString()
    $namedEvent = New-Object System.Threading.EventWaitHandle($false, [Threading.EventResetMode]::ManualReset, $eventName)

    $job =
    Start-Job -ScriptBlock {
        param (
            $Path,
            $OfficeInfo,
            $Filters,
            $OutputFileName,
            $EventName
        )

        $namedEvent = [System.Threading.EventWaitHandle]::OpenExisting($EventName)

        $officePaths = @(
            $OfficeInfo.InstallPath

            if ($env:CommonProgramFiles) {
                Join-Path $env:CommonProgramFiles 'microsoft shared'
            }

            if (${env:CommonProgramFiles(x86)}) {
                Join-Path ${env:CommonProgramFiles(x86)} 'microsoft shared'
            }
        )

        # Get exe and dll
        # It's slightly faster to run gci twice with -Filter than running once with -Include *exe, *.dll
        $items = @(
            foreach ($officePath in $officePaths) {
                Get-ChildItem -Path $officePath -Filter *.exe -Recurse -ErrorAction SilentlyContinue
                Get-ChildItem -Path $officePath -Filter *.dll -Recurse -ErrorAction SilentlyContinue
            }
        )

        # Apply filters
        if ($Filters.Count) {
            # This is for PowerShell v2. PSv2 iterates a null collection.
            $items = $items | Where-Object {
                foreach ($filter in $Filters) {
                    if ($_.Name -match $filter) {
                        $true
                        break
                    }
                }
            }
        }

        @(
            foreach ($item in $items) {
                if ($item.VersionInfo.FileVersionRaw) {
                    $fileVersion = $item.VersionInfo.FileVersionRaw
                }
                else {
                    $fileVersion = $item.VersionInfo.FileVersion
                }

                [PSCustomObject]@{
                    Name        = $item.Name
                    FullName    = $item.FullName
                    #VersionInfo = $item.VersionInfo # too much info and FileVersionRaw is harder to find
                    FileVersion = $fileVersion
                }

                #  If event is signaled, finish
                if ($namedEvent.WaitOne(0)) {
                    break
                }
            }) | Export-Clixml -Depth 4 -Path $(Join-Path $Path -ChildPath "$OutputFileName.xml") -Encoding UTF8

        $namedEvent.Close()

    } -ArgumentList $Path, $officeInfo, $Filters, 'OfficeModuleInfo', $eventName

    [PSCustomObject]@{
        Job   = $job
        Event = $namedEvent # To be closed by Stop-SavingOfficeModuleInfo_PSJob
    }

    Write-Log "Job (ID:$($job.Id)) has started. A Named Event (Handle:$($namedEvent.Handle), Name:'$eventName') is created"
}

<#
This is an old implementation using a PowerShell Job. Counterpart of Start-SavingOfficeModuleInfo_PSJob
Not used currently but I'm keeping it for a reference in future development.
#>
function Stop-SavingOfficeModuleInfo_PSJob {
    [CmdletBinding()]
    param(
        # Returned from Start-SavingOfficeModuleInfo_PSJob
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $JobDescriptor,

        # Number of seconds to wait for the job.
        # Default value is -1 and this will block till the job completes
        [int]$TimeoutSecond = -1
    )

    process {
        $job = $JobDescriptor.job
        $namedEvent = $JobDescriptor.Event

        # Wait for the job up to timeout
        Write-Log "Waiting for the job (ID:$($job.Id)) up to $TimeoutSecond seconds"
        if (Wait-Job -Job $job -Timeout $TimeoutSecond) {
            # https://docs.microsoft.com/en-us/powershell/module/microsoft.powershell.core/wait-job
            # > This cmdlet returns job objects that represent the completed jobs. If the wait ends because the value of the Timeout parameter is exceeded, Wait-Job does not return any objects.
            Write-Log "Job was completed"
        }
        else {
            Write-Log "Job did not complete. It will be stopped by event signal"
        }

        # Signal the event and close
        try {
            $null = $namedEvent.Set()
            $namedEvent.Close()
            Write-Log "Event (Handle:$($namedEvent.Handle)) was closed"
        }
        catch {
            Write-Error -ErrorRecord $_
        }

        # Let the job finish
        $null = Wait-Job -Job $job
        Stop-Job -Job $job
        # Receive-Job -Job $job
        Remove-Job -Job $job
        Write-Log "Job (ID:$($job.Id)) was removed"
    }
}

function Start-CapiTrace {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$Path,
        [string]$FileName = "CAPI_$(Get-DateTimeString).etl",
        [string]$SessionName = 'CapiTrace',
        [ValidateSet('NewFile', 'Circular')]
        [string]$LogFileMode = 'NewFile',
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MaxFileSizeMB = 256
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType directory -ErrorAction Stop
    }
    $Path = Convert-Path -LiteralPath $Path

    switch ($LogFileMode) {
        'NewFile' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_NEWFILE) -join ','

            # In order to use newfile, file name must contain "%d"
            if ($FileName -notlike "*%d*") {
                $FileName = [System.IO.Path]::GetFileNameWithoutExtension($FileName) + "_%d.etl"
            }
            break
        }

        'Circular' {
            $mode = @([Win32.Logman+Mode]::EVENT_TRACE_USE_GLOBAL_SEQUENCE, [Win32.Logman+Mode]::EVENT_TRACE_FILE_MODE_CIRCULAR) -join ','

            if (-not $PSBoundParameters.ContainsKey('MaxFileSizeMB')) {
                $MaxFileSizeMB = 2048
            }
            break
        }
    }

    $traceFile = Join-Path $Path -ChildPath $FileName

    Write-Log "Starting a CAPI trace"
    $logmanResult = & logman.exe create trace $SessionName -ow -o $traceFile -p "Security: SChannel" 0xffffffffffffffff 0xff -bs 1024 -mode $mode -max $MaxFileSizeMB -ets

    if ($LASTEXITCODE -ne 0) {
        Write-Error "logman failed. exit code:$LASTEXITCODE; stdout:$logmanResult"
        return
    }

    # Note:Depending on the OS version, not all providers are available.
    $logmanResult = & logman.exe update trace $SessionName -p "Schannel" 0xffffffffffffffff 0xff -ets
    $logmanResult = & logman.exe update trace $SessionName -p "{44492B72-A8E2-4F20-B0AE-F1D437657C92}" 0xffffffffffffffff 0xff -ets
    $logmanResult = & logman.exe update trace $SessionName -p "Microsoft-Windows-Schannel-Events" 0xffffffffffffffff 0xff -ets
}

function Stop-CapiTrace {
    [CmdletBinding()]
    param(
        $SessionName = 'CapiTrace'
    )

    Write-Log "Stopping $SessionName"
    $null = Stop-EtwSession $SessionName
}

function Start-FiddlerCap {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path,
        # Do not start FiddlerCap.exe, but ensure it's available (download it if necessary).
        [Switch]$CheckAvailabilityOnly
    )

    if (-not (Test-Path $Path -ErrorAction Stop)) {
        $null = New-Item -ItemType Directory $Path -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path
    $fiddlerPath = Join-Path $Path -ChildPath 'FiddlerCap'
    $fiddlerExe = Join-Path $fiddlerPath -ChildPath 'FiddlerCap.exe'

    #  FiddlerCap is not available.
    if (-not (Test-Path $fiddlerExe)) {
        $fiddlerCapUrl = 'https://telerik-fiddler.s3.amazonaws.com/fiddler/FiddlerCapSetup.exe'
        $fiddlerSetupFile = Join-Path $Path -ChildPath 'FiddlerCapSetup.exe'

        # Check if FiddlerCapSetup.exe is already available locally; Otherwise download the setup file and extract it.
        if (-not (Test-Path $fiddlerSetupFile)) {
            # If it's not connected to internet, bail.
            $connectivity = Get-NlmConnectivity
            if (-not $connectivity.IsConnectedToInternet) {
                Write-Error "It seems there is no connectivity to Internet. Please download FiddlerCapSetup.exe from `"$fiddlerCapUrl`" and place it `"$Path`". Then run again"
                return
            }

            Write-Log "Downloading FiddlerCapSetup.exe"
            $webClient = $null
            try {
                $webClient = New-Object System.Net.WebClient
                Write-Progress -Activity "Downloading FiddlerCap" -Status "Please wait" -PercentComplete -1
                $webClient.DownloadFile($fiddlerCapUrl, $fiddlerSetupFile)
            }
            catch {
                Write-Error -Message "Failed to download FiddlerCapSetup from $fiddlerCapUrl. $_" -Exception $_.Exception
                return
            }
            finally {
                Write-Progress -Activity "Downloading FiddlerCap" -Status "Done" -Completed

                if ($webClient) {
                    $webClient.Dispose()
                }
            }
        }

        # Silently extract. Path must be absolute.
        $process = $null
        try {
            Write-Log "Extracting from FiddlerCapSetup"
            Write-Progress -Activity "Extracting from FiddlerCapSetup" -Status "This may take a while. Please wait" -PercentComplete -1

            Unblock-File $fiddlerSetupFile -ErrorAction SilentlyContinue

            # To redirect & capture error even when this cmdlet is called with ErrorAction:SilentlyContinue, need "Continue" error action.
            # Usually you can simply specify ErrorAction:Continue to the cmdlet. However, Start-Process does not respect that. So, I need to manually set $ErrorActionPreference here.
            $err = $($process = Invoke-Command {
                    $ErrorActionPreference = 'Continue'
                    # Do not double-quote $fiddlerPath here like /D=`"$fiddlerPath`". FiddlerSetupCap.exe doesn't like it for some reason. It's ok to have spaces in the path.
                    Start-Process $fiddlerSetupFile -ArgumentList "/S /D=$fiddlerPath" -Wait -PassThru
                }) 2>&1

            if ($process.ExitCode -ne 0) {
                Write-Error "Failed to extract $fiddlerExe. $(if ($process.ExitCode) {"exit code = $($process.ExitCode)"}) $err"
                return
            }
        }
        finally {
            Write-Progress -Activity "Extracting from FiddlerCapSetup" -Status "Done" -Completed
            if ($process) {
                $process.Dispose()
            }
        }
    }

    if ($CheckAvailabilityOnly) {
        [PSCustomObject]@{ FiddlerPath = $fiddlerExe }
        return
    }

    # Start FiddlerCap.exe
    $process = $null
    try {
        Write-Log "Starting FiddlerCap"
        $err = $($process = Invoke-Command {
                $ErrorActionPreference = 'Continue'
                try {
                    Start-Process $fiddlerExe -PassThru
                }
                catch {
                    Write-Error -ErrorRecord $_
                }
            }) 2>&1

        if (-not $process -or $process.HasExited) {
            Write-Error "FiddlerCap failed to start or prematurely exited. $(if ($null -ne $process.ExitCode) {"exit code = $($process.ExitCode)"}) $err"
            return
        }
    }
    finally {
        if ($process) {
            $process.Dispose()
        }
    }

    [PSCustomObject]@{
        FiddlerPath = $fiddlerPath
    }
}

function Start-FiddlerEverywhereReporter {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path,
        # Do not start FiddlerCap.exe, but ensure it's available (download it if necessary).
        [Switch]$CheckAvailabilityOnly
    )

    if (-not (Test-Path $Path -ErrorAction Stop)) {
        $null = New-Item -ItemType Directory $Path -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path
    $fiddlerName = 'Fiddler Everywhere Reporter'

    if (-not (Test-Path $Path)) {
        $null = New-Item -ItemType Directory $Path -ErrorAction Stop
    }

    # Look for existing one.
    $fiddlerExe = Get-ChildItem -Path $Path -Filter "$fiddlerName*.exe" -ErrorAction SilentlyContinue | Select-Object -First 1 | Select-Object -ExpandProperty FullName

    if ($fiddlerExe) {
        Write-Log "Skip downloading because '$fiddlerExe' is found"
        $version = (Get-ItemProperty $fiddlerExe).VersionInfo.ProductVersion
    }
    else {
        Write-Log "Downloading $fiddlerName"
        $url = 'https://api.getfiddler.com/reporter/win/latest'

        # If it's not connected to internet, bail.
        $connectivity = Get-NlmConnectivity

        if (-not $connectivity.IsConnectedToInternet) {
            Write-Error "It seems there is no connectivity to Internet. Please download $fiddlerName from `"$url`" and place it `"$Path`". Then run again"
            return
        }

        $tempPath = Join-Path $Path -ChildPath "$fiddlerName.exe"

        $err = $($result = Download-File -Uri $url -OutFile $tempPath -Activity "Downloading $fiddlerName") 2>&1 | Select-Object -First 1

        if ($result) {
            Unblock-File $tempPath
            $version = (Get-ItemProperty $tempPath).VersionInfo.ProductVersion
            $newName = "$fiddlerName-$version.exe"
            Rename-Item $tempPath -NewName $newName
            $fiddlerExe = Join-Path (Split-Path $tempPath) $newName

            Write-Log "Successfully downloaded $fiddlerName. It took $($result.Elapsed)"
        }
        else {
            Write-Error -Message "Failed to download $fiddlerName from $url. $err" -Exception $err.Exception
            return
        }
    }

    if ($CheckAvailabilityOnly) {
        [PSCustomObject]@{ FiddlerPath = $fiddlerExe }
        return
    }

    # Verify Authenticode Signature
    Write-Progress -Activity "Verifying Authenticode Signature of $fiddlerExe" -Status 'Please wait'

    if (-not (Test-AuthenticodeSignature -Path $fiddlerExe -SignerCertificateSubjectPattern '^CN=PROGRESS SOFTWARE CORPORATION')) {
        return
    }

    # Start exe file.
    $activity = "Starting $fiddlerName"
    $status = "This may take a while. Please wait"
    $process = $null

    try {
        Write-Log "Starting $fiddlerName (Version: $version)"
        Write-Progress -Activity $activity -Status $status

        $err = $($process = Invoke-Command {
                $ErrorActionPreference = 'Continue'
                try {
                    Start-Process $fiddlerExe -PassThru
                }
                catch {
                    Write-Error -ErrorRecord $_
                }
            }) 2>&1

        if (-not $process -or $process.HasExited) {
            Write-Error "$fiddlerName failed to start or prematurely exited. $(if ($null -ne $process.ExitCode) {"exit code = $($process.ExitCode)"}) $err"
            return
        }

        # Wait for the UI.
        Write-Log "Waiting for $fiddlerName's UI to show up"
        $waitCount = 0
        $waitInterval = [TimeSpan]::FromSeconds(1)

        while ($true) {
            Write-Progress -Activity $activity -Status ($status + '.' * $waitCount)

            if ($process.HasExited) {
                Write-Log "$fiddlerName (PID:$($process.Id)) has prematurely exited before UI shows up" -Category Error
                Write-Error "Something went wrong after $fiddlerName was started."
                return
            }

            $processes = @(Get-Process -Name $fiddlerName -ErrorAction SilentlyContinue)
            $foundUIProcess = $false

            foreach ($proc in $processes) {
                if ($proc.MainWindowHandle -ne [IntPtr]::Zero) {
                    $foundUIProcess = $true
                }

                $proc.Dispose()
            }

            if ($foundUIProcess) {
                break
            }

            Start-Sleep -Seconds $waitInterval.TotalSeconds
            $waitCount = ++$waitCount % 10
        }

        Write-Log "$fiddlerName is successfully started"

        [PSCustomObject]@{
            FiddlerPath = $fiddlerExe
        }
    }
    finally {
        Write-Progress -Activity $activity -Completed

        if ($process) {
            $process.Dispose()
        }
    }
}

function Start-Procmon {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path,
        [Parameter(Mandatory = $true)]
        # Look for existing procmon.exe before downloading
        $ProcmonSearchPath,
        $PmlFileName = "Procmon_$(Get-DateTimeString).pml"
    )

    # Explicitly check admin rights
    if (-not (Test-RunAsAdministrator)) {
        Write-Warning "Please run as administrator"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path
    $procmonFile = $null

    # Search procmon.exe or procmon64.exe under $ProcmonSearchPath (including subfolders).
    if ($ProcmonSearchPath -and (Test-Path $ProcmonSearchPath)) {
        $files = Get-ChildItem -Path $ProcmonSearchPath -Filter 'procmon*.exe' -Exclude 'Procmon64a.exe' -Recurse

        # For x64, prefer Procmon64.exe if available. Otherwise, just use Procmon.exe
        if ($env:PROCESSOR_ARCHITECTURE -eq 'AMD64') {
            $procmonFile = $files | Where-Object { $_.Name -eq 'Procmon64.exe' } | Select-Object -First 1 -ExpandProperty FullName
        }

        if (-not $procmonFile) {
            $procmonFile = $files | Where-Object { $_.Name -eq 'Procmon.exe' } | Select-Object -First 1 -ExpandProperty FullName
        }

        if (-not $procmonFile) {
            Write-Log "ProcmonSearchPath '$ProcmonSearchPath' is provided, but coulnd't find Procmon.exe or Procmon64.exe"
        }
    }

    $procmonZipDownloaded = $false

    if ($procmonFile -and (Test-Path $procmonFile)) {
        Write-Log "$procmonFile is found. Skip searching & downloading ProcessMonitor.zip"
    }
    else {
        $procmonDownloadUrl = 'https://download.sysinternals.com/files/ProcessMonitor.zip'
        $procmonFolderPath = Join-Path $ProcmonSearchPath -ChildPath 'ProcessMonitor'
        $procmonZipFile = Join-Path $ProcmonSearchPath -ChildPath 'ProcessMonitor.zip'

        if ($env:PROCESSOR_ARCHITECTURE -eq 'AMD64') {
            $procmonFile = Join-Path $procmonFolderPath -ChildPath 'Procmon64.exe'
        }
        else {
            $procmonFile = Join-Path $procmonFolderPath -ChildPath 'Procmon.exe'
        }

        if (-not (Test-Path $procmonFolderPath)) {
            $null = New-Item $procmonFolderPath -ItemType Directory -ErrorAction Stop
        }

        if (Test-Path $procmonZipFile) {
            Write-Log "$procmonZipFile is found. Skip downloading"
        }
        else {
            # If 'ProcessMonitor.zip' isn't there, download it.
            $err = $($null = Download-File -Uri $procmonDownloadUrl -OutFile $procmonZipFile -Activity "Downloading Process Monitor") 2>&1 | Select-Object -First 1

            if (-not (Test-Path $procmonZipFile)) {
                Write-Error -ErrorRecord $err
                return
            }
        }

        # Unzip ProcessMonitor.zip
        try {
            Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
            $NETFileSystemAvailable = $true
        }
        catch {
            Write-Log "System.IO.Compression.FileSystem isn't found. Using alternate method"
        }

        if ($NETFileSystemAvailable) {
            # .NET 4 or later
            [System.IO.Compression.ZipFile]::ExtractToDirectory($procmonZipFile, $procmonFolderPath)
        }
        else {
            # Use Shell.Application COM
            # see https://docs.microsoft.com/en-us/previous-versions/windows/desktop/sidebar/system-shell-folder-copyhere
            $shell = New-Object -ComObject Shell.Application
            $shell.NameSpace($procmonFolderPath).CopyHere($shell.NameSpace($procmonZipFile).Items(), 4)
        }
    }

    if (-not ($procmonFile -and (Test-Path $procmonFile))) {
        Write-Error "Failed to find $procmonFile"
        return
    }

    # Check Authenticode Signature
    if (-not (Test-AuthenticodeSignature $procmonFile -SignerCertificateSubjectPattern '^CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US$')) {
        return
    }

    if (-not $PmlFileName.EndsWith('.pml')) {
        $PmlFileName = "$PmlFileName.pml"
    }

    $pmlFile = Join-Path $Path -ChildPath $PmlFileName

    # Start procmon.exe or procmon64.exe depending on the native arch.
    Write-Log "Starting procmon"
    $process = $null
    $err = $($process = Invoke-Command {
            $ErrorActionPreference = 'Continue'
            try {
                Start-Process $procmonFile -ArgumentList "/AcceptEula /Minimized /Quiet /NoFilter /BackingFile `"$pmlFile`"" -PassThru
            }
            catch {
                Write-Error -ErrorRecord $_
            }
        }) 2>&1

    $processId = $process.Id

    try {
        if (-not $process -or $process.HasExited) {
            Write-Error "procmon failed to start or prematurely exited. $(if ($process.ExitCode) {"exit code = $($process.ExitCode)"}) $err"
            return
        }
    }
    finally {
        if ($process) {
            $process.Dispose()
        }
    }

    Write-Log "Procmon successfully started"
    [PSCustomObject]@{
        ProcmonPath          = $procmonFile
        ProcmonProcessId     = $processId
        PmlFile              = $pmlFile
        ProcmonZipDownloaded = $procmonZipDownloaded
        ProcmonFolderPath    = $procmonFolderPath
    }
}

function Stop-Procmon {
    [CmdletBinding()]
    param()

    $process = @(Get-Process -Name Procmon*)

    if ($process.Count -eq 0) {
        Write-Error "Cannot find procmon or procmon64"
        return
    }

    $procmonFile = $process[0].Path

    foreach ($p in $process) {
        $p.Dispose()
    }

    # Stop procmon
    Write-Log "Stopping procmon"

    $process = $null

    try {
        $err = $($process = Invoke-Command {
                $ErrorActionPreference = 'Continue'
                try {
                    Start-Process $procmonFile -ArgumentList "/Terminate" -Wait -PassThru
                }
                catch {
                    Write-Error -ErrorRecord $_
                }
            }) 2>&1

        if ($process.ExitCode -ne 0) {
            Write-Error "procmon failed to stop. $(if ($process.ExitCode) {"exit code = $($process.ExitCode)"}) $err"
        }
    }
    finally {
        if ($process) {
            $process.Dispose()
        }
    }
}

function Start-TcoTrace {
    [CmdletBinding()]
    param(
        [string]$User
    )

    $officeInfo = Get-OfficeInfo -ErrorAction Stop
    $majorVersion = $officeInfo.Version.Split('.')[0]

    # Create registry key & values. Ignore errors (might fail due to existing values)
    $userRegRoot = Get-UserRegistryRoot -User $User -ErrorAction Stop
    $keypath = Join-Path $userRegRoot "Software\Microsoft\Office\$majorVersion.0\Common\Debug"

    Write-Log "Using $keypath"

    if (-not (Test-Path $keypath)) {
        $null = New-Item $keypath -ErrorAction Stop
    }

    Write-Log "Starting a TCO trace by setting up $keypath"
    $null = New-ItemProperty $keypath -Name 'TCOTrace' -PropertyType DWORD -Value 7 -ErrorAction SilentlyContinue
    $null = New-ItemProperty $keypath -Name 'MsoHttpVerbose' -PropertyType DWORD -Value 1 -ErrorAction SilentlyContinue

    # If failed, throw a terminating error
    $null = Get-ItemProperty $keypath -Name 'TCOTrace' -ErrorAction Stop
    $null = Get-ItemProperty $keypath -Name 'MsoHttpVerbose' -ErrorAction Stop
}

function Stop-TcoTrace {
    [CmdletBinding()]
    param(
        [parameter(Mandatory = $true)]
        $Path,
        [string]$User
    )

    $officeInfo = Get-OfficeInfo -ErrorAction Stop
    $majorVersion = $officeInfo.Version.Split('.')[0]

    # Remove registry values
    $userRegRoot = Get-UserRegistryRoot -User $User -ErrorAction Stop
    $keypath = Join-Path $userRegRoot "Software\Microsoft\Office\$majorVersion.0\Common\Debug"

    if (-not (Test-Path $keypath)) {
        Write-Warning "$keypath does not exist"
        return
    }

    Write-Log "Stopping a TCO trace by removing TCOTrace & MsoHttpVerbose from $keypath"
    $null = Remove-ItemProperty $keypath -Name 'TCOTrace' -ErrorAction SilentlyContinue
    $null = Remove-ItemProperty $keypath -Name 'MsoHttpVerbose' -ErrorAction SilentlyContinue

    # TCO Trace logs are in %TEMP%
    Save-Item -Path $env:TEMP -Include "office.log", "*.exe.log" -Destination $Path
}

<#
.SYNOPSIS
    Returns a string representation of the given DateTime in UTC with a format somewhat close to ISO 8601. Without input, it uses the current time.
    Output string does not include commmas (':') in the time portion because Windows does not allow it in file names.
.Notes
    I am aware that Get-Date has FileDateTime & FileDateTimeUniversal with -Format. However I don't think they are easy to read (they use "yyyyMMddTHHmmssffff").
    Consolidate to this function to avoid inconsistency in the format.
#>
function Get-DateTimeString {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [DateTime]$DateTime
    )

    if (-not $PSBoundParameters.ContainsKey('DateTime')) {
        $DateTime = [DateTime]::UtcNow
    }

    $DateTime.ToUniversalTime().ToString('yyyy-MM-ddTHHmmssZ')
}

function Get-ConnTimeout {
    [CmdletBinding()]
    param (
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $path = Join-Path $userRegRoot 'Software\Microsoft\Exchange\'
    $name = 'ConnTimeout'

    $prop = Get-ItemProperty $path -Name $name -ErrorAction SilentlyContinue

    [PSCustomObject]@{
        ConnTimeout = if ($prop) { [TimeSpan]::FromMilliseconds($prop.ConnTimeout) } else { $null }
    }
}

function Set-ConnTimeout {
    [CmdletBinding()]
    param(
        $User,
        [Parameter(Mandatory = $true)]
        [TimeSpan]$Value
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $path = Join-Path $userRegRoot 'Software\Microsoft\Exchange\'
    $name = 'ConnTimeout'

    if (-not (Test-Path $path)) {
        $null = New-Item -Path $path -Force -ErrorAction Stop
    }

    $null = Set-ItemProperty -Path $path -Name $name -Value $Value.TotalMilliseconds -Type ([Microsoft.Win32.RegistryValueKind]::DWord)
    Get-ConnTimeout -User $User
}

function Remove-ConnTimeout {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $path = Join-Path $userRegRoot 'Software\Microsoft\Exchange\'
    $name = 'ConnTimeout'

    Remove-ItemProperty -Path $path -Name $name -ErrorAction SilentlyContinue
}

<#
.SYNOPSIS
There are 2 modes of execution:
1. Without OnLaunch switch
    Start tttracer.exe to launch and trace the given executable
    This mode starts the executable.

2. With OnLaunch switch
    Start tttracer.exe and begin monitoring the new process instance of the given executable.
    This mode does not start the executable.
#>
function Start-TTTracer {
    [CmdletBinding()]
    param(
        # Folder to save to.
        [Parameter(Mandatory = $true)]
        $Path,
        # Executable path (e.g. C:\Windows\System32\notepad.exe)
        [Parameter(Mandatory = $true)]
        $Executable,
        [switch]$OnLaunch
    )

    # Check if tttracer.exe is available (Win10 RS5 and above should include it)
    if (-not ($tttracer = Get-Command 'tttracer.exe' -ErrorAction SilentlyContinue)) {
        Write-Error "tttracer.exe is not available"
        return
    }

    # Make sure $Executable exists.
    if (-not (Test-Path $Executable)) {
        Write-Error "Cannot find $Executable"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $stdout = Join-Path $Path 'stdout.txt'
    $stderr = Join-Path $Path 'stderr.txt'

    if ($OnLaunch) {
        Write-Log "TTD monitoring $Executable"
        # trace file name must include a wildcard ("%") for OnLaunch recording
        $outPath = Join-Path $Path "$([IO.Path]::GetFileNameWithoutExtension($Executable))_$(Get-DateTimeString)_%.run"
        $process = Start-Process $tttracer -ArgumentList "-out `"$outPath`"", "-onLaunch `"$Executable`"", "-parent *" -PassThru -WindowStyle Hidden -RedirectStandardOutput $stdout -RedirectStandardError $stderr
    }
    else {
        Write-Log "TTD launching $Executable"
        $outPath = Join-Path $Path "$([IO.Path]::GetFileNameWithoutExtension($Executable))_$(Get-DateTimeString).run"
        $process = Start-Process $tttracer -ArgumentList "-out `"$outPath`"", "`"$Executable`"" -PassThru -WindowStyle Hidden -RedirectStandardOutput $stdout -RedirectStandardError $stderr
    }

    if (-not $process -or $process.HasExited) {
        Write-Error "tttracer.exe failed to start. ExitCode:$($process.ExitCode). $(Get-Content $stderr)"
        $process.Dispose()
        return
    }

    $targetProcess = $null

    if (-not $OnLaunch) {
        # Find out the new process instantiated by tttracer.exe. This might take a bit.
        # The new process starts as a child process of tttracer.exe.
        $targetName = [IO.Path]::GetFileNameWithoutExtension($Executable)
        $maxRetry = 3
        foreach ($i in 1..$maxRetry) {
            if ($newProcess = Get-CimInstance Win32_Process -Filter "Name='$targetName.exe' AND ParentProcessId='$($process.Id)'") {
                $targetProcess = Get-Process -Id $newProcess.ProcessId
                $newProcess.Dispose()
                break
            }

            Start-Sleep -Seconds $i
        }

        if (-not $targetProcess) {
            Write-Error "Cannot find the new instance of $targetName"
            return
        }

        Write-Log "Target process $($targetProcess.Name) (PID:$($targetProcess.Id)) has started"

        # To get ExitTime etc.
        $targetProcess.EnableRaisingEvents = $true
    }

    # Return a descriptor object with Dispose method.
    [PSCustomObject]@{
        TTTracerProcess = $process
        TargetProcess   = $targetProcess
        OutputFile      = $outPath
        OnLaunch        = $OnLaunch.IsPresent
    } | Add-Member -MemberType ScriptMethod -Name Dispose -Value {
        if ($this.TTTracerProcess) { $this.TTTracerProcess.Dispose() }
        if ($this.TargetProcess) { $this.TargetProcess.Dispose() }
    } -PassThru
}

function Stop-TTTracer {
    [CmdletBinding()]
    param(
        # The returned object of Stop-TTTracer
        [Parameter(Mandatory = $true)]
        $Descriptor,
        [switch]$AutoRemove
    )

    $tttracerProcess = $Descriptor.TTTracerProcess
    $targetProcess = $Descriptor.TargetProcess # could be null
    $onLaunch = $Descriptor.OnLaunch

    if (-not ($tttracer = Get-Command 'tttracer.exe' -ErrorAction SilentlyContinue)) {
        Write-Error "tttracer.exe is not available"
        return
    }

    if (-not ($tttracerProcess.ID)) {
        Write-Error "Invalid input. tttracer PID:$($tttracerProcess.ID), target process PID:$($targetProcess.ID)"
        return
    }

    $stopTarget = 'all'
    if (Get-Process -Id $targetProcess.Id -ErrorAction SilentlyContinue) {
        $stopTarget = $targetProcess.ID
    }
    else {
        Write-Log "Target process $($targetProcess.Name) (PID:$($targetProcess.Id)) does not exist; ExitCode:$($targetProcess.ExitCode), ExitTime:$(if ($targetProcess.ExitTime) {$targetProcess.ExitTime.ToString('o')}), ElapsedTime:$($targetProcess.ExitTime - $targetProcess.StartTime)"
    }

    $exitCode = 0
    [string[]]$message = $null
    $maxRetry = 3
    for ($i = 0; $i -le $maxRetry; $i++) {
        Write-Log "tttracer -stop $stopTarget $(if ($i) {"($i+1/$maxRetry retry)"})"
        $message = & $tttracer -stop $stopTarget
        $exitCode = $LASTEXITCODE

        # When timeout (0x800705b4) occurs, retry
        if ($exitCode -ne 0x800705b4) {
            break
        }
    }

    #  Non zero exitcode indicates an error.
    if ($exitCode -ne 0) {
        Write-Error $("'tttracer -stop' failed. ExitCode:0x{0:x}" -f $exitCode)
    }

    if ($onLaunch) {
        Write-Log "Killing tttracer (PID:$($tttracerProcess.Id)) running in OnLaunch mode"
        $tttracerProcess.Kill()
        $message += ";" + (& $tttracer -cleanup)
    }

    # Wait for the tttracer to exit.
    # Wait-Process writes a non-terminating error when the process has exited. Ignore this error.
    $null = $(Wait-Process -InputObject $tttracerProcess -ErrorAction SilentlyContinue) 2>&1

    [PSCustomObject]@{
        ExitCode = $exitCode  # This is the exit code of "tttracer -stop"
        Message  = $message # message of "tttracer -stop"
    }

    if ($AutoRemove) {
        $Descriptor.Dispose()
    }
}

function Attach-TTTracer {
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    param(
        # Folder to save to.
        [Parameter(Mandatory = $true)]
        $Path,
        # ProcessID of the process to attach to.
        [Parameter(Mandatory = $true)]
        $ProcessID
    )

    # Check if tttracer.exe is available (Win10 RS5 and above should include it)
    if (-not ($tttracer = Get-Command 'tttracer.exe' -ErrorAction SilentlyContinue)) {
        Write-Error "tttracer.exe is not available"
        return
    }

    if ($targetProcess = Get-Process -Id $ProcessID -ErrorAction SilentlyContinue) {
        $targetName = $targetProcess.Name
    }
    else {
        Write-Error "Cannot find a process with PID $ProcessID"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    # Form the output file name.
    $outPath = Join-Path $Path "$($targetName)_$(Get-DateTimeString).run"

    # If a folder path is used, it must not end with "\". If that's the case remove it.
    # $outPath = $Path
    # if ($outPath.EndsWith([IO.Path]::DirectorySeparatorChar)) {
    #     $outPath = $outPath.Substring(0, $outPath.Length - 1)
    # }

    $stdout = Join-Path $Path 'stdout.txt'
    $stderr = Join-Path $Path 'stderr.txt'

    $err = $($process = Invoke-Command {
            $ErrorActionPreference = 'Continue'
            Start-Process $tttracer -ArgumentList "-out `"$outPath`"", "-attach $ProcessID" -PassThru -WindowStyle Hidden -RedirectStandardOutput $stdout -RedirectStandardError $stderr
        }) 2>&1

    # Must wait for a little to see if tttracer succeeded.
    # Wait-Process writes a non-terminating error when timeout occurs. Note that timeout here is a good thing; tttracer is still running.
    $timeout = $(Wait-Process -InputObject $process -Timeout 3 <#seconds#> -ErrorAction Continue) 2>&1

    if ($timeout) {
        # To get ExitTime etc.
        $targetProcess.EnableRaisingEvents = $true

        [PSCustomObject]@{
            TTTracerProcess = $process
            TargetProcess   = $targetProcess
            OutputFile      = $outPath
            OnLaunch        = $false
        } | Add-Member -MemberType ScriptMethod -Name Dispose -Value {
            if ($this.TTTracerProcess) { $this.TTTracerProcess.Dispose() }
            if ($this.TargetProcess) { $this.TargetProcess.Dispose() }
        } -PassThru
    }
    else {
        if ($targetProcess) {
            $targetProcess.Dispose()
        }

        $stderrContent = Get-Content $stderr
        $exitCodeHex = "0x{0:x}" -f $process.ExitCode
        Write-Error "tttracer.exe failed to attach. ExitCode:$exitCodeHex; Error:$err.`n$stderrContent"
    }
}


<#
.SYNOPSIS
    Download TTD.appinstaller & its msixbundle file from https://aka.ms/ttd/download
#>
function Download-TTD {
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    param(
        [Parameter(Mandatory)]
        # Path to download files
        [string]$Path,
        [switch]$SkipCache
    )

    $downloadUrl = 'https://aka.ms/ttd/download'

    if (-not (Test-Path $Path)) {
        $null = New-Item -Path $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    if (-not $SkipCache) {
        # See if TTD.msixbundle exists locally.
        $msixBundlePath = Join-Path $Path 'TTD.msixbundle'

        if (Test-Path $msixBundlePath) {
            Write-Log "Found cached $msixBundlePath"

            [PSCustomObject]@{
                MsixBundlePath = $msixBundlePath
            }

            return
        }
    }

    # First, download appinstaller XML file.
    $appInstallerPath = Join-Path $Path 'TTD.appinstaller'

    if (-not (Test-Path $appInstallerPath)) {
        $err = $($null = Download-File -Uri $downloadUrl -OutFile $appInstallerPath) 2>&1 | Select-Object -First 1

        if (-not (Test-Path $appInstallerPath)) {
            Write-Error -Message "Failed to download TTD.appinstaller from $downloadUrl. $err" -Exception $err.Exception
            return
        }
    }

    # From appinstaller XML, extract MainBundle URI
    $ns = @{ ns = 'http://schemas.microsoft.com/appx/appinstaller/2018' }
    $mainBundle = Select-Xml -Path $appInstallerPath -Namespace $ns -XPath '//ns:MainBundle[@Name="Microsoft.TimeTravelDebugging"]' `
    | Select-Object -ExpandProperty Node

    if (-not $mainBundle.Uri) {
        Write-Error "Failed to find MainBundle element in TTD.appinstaller"
        return
    }

    # Download TTD.msixbundle
    $msixName = Split-Path $mainBundle.Uri -Leaf
    $msixBundlePath = Join-Path $Path $msixName

    $err = $($null = Download-File -Uri $mainBundle.Uri -OutFile $msixBundlePath) 2>&1 | Select-Object -First 1

    if (-not (Test-Path $msixBundlePath)) {
        Write-Error -Message "Failed to download $($mainBundle.Uri). $err" -Exception $err.Exception
        return
    }

    [PSCustomObject]@{
        MsixBundlePath = $msixBundlePath
    }
}

<#
.SYNOPSIS
    Instead of installing public TTD's MsixBundle, simply expand and extract the contents
#>
function Expand-TTDMsixBundle {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        # Path to TTD.msixbundle file
        [string]$MsixBundlePath
    )

    if (-not (Test-Path $MsixBundlePath)) {
        Write-Error "Cannot find $MsixBundlePath"
        return
    }

    $MsixBundlePath = Convert-Path -LiteralPath $MsixBundlePath

    # Helper script block to rename & expand
    $expand = {
        param($Path, $Destination)

        # First rename to "***.zip"
        $dir = [IO.Path]::GetDirectoryName($Path)
        $originalName = [IO.Path]::GetFileName($Path)
        $newName = "$originalName.zip"
        $newFilePath = Join-Path $dir $newName

        if (-not (Test-Path $newFilePath)) {
            Rename-Item -LiteralPath $Path -NewName $newName
        }

        if (-not (Test-Path $Destination)) {
            $null = New-Item $Destination -ItemType Directory -ErrorAction Stop
        }

        try {
            Expand-Archive -LiteralPath $newFilePath -DestinationPath $Destination -Force -ErrorAction SilentlyContinue
        }
        finally {
            # Revert to the original name
            Rename-Item -LiteralPath $newFilePath -NewName $originalName
        }
    }

    # This is to suppress progress on Expand-Archive
    $savedProgressPreference = $Global:ProgressPreference
    $Global:ProgressPreference = "SilentlyContinue"

    try {
        # Expand destination
        $root = [IO.Path]::GetDirectoryName($MsixBundlePath)
        $dest = Join-Path $root 'TTD'

        # See if TTD.exe of the same architecture already exists
        $ttdPath = Get-ChildItem $dest -Filter 'TTD.exe' -File -Recurse | & {
            begin {
                # Map PROCESSOR_ARCHITECTURE to Get-ImageInfo's Architecture value (x86, x64, ARM64)
                $archMap = @{
                    'x86'   = 'x86'
                    'AMD64' = 'x64'
                    'ARM64' = 'ARM64'
                }
            }

            process {
                $image = Get-ImageInfo $_.FullName

                if ($image.Architecture -eq $archMap[$env:PROCESSOR_ARCHITECTURE]) {
                    $_.FullName
                }
            }
        } | Select-Object -First 1

        if ($ttdPath) {
            Write-Log "Skip expanding $MsixBundlePath because TTD.exe (for $env:PROCESSOR_ARCHITECTURE) already exists at $ttdPath"
        }
        else {
            $msixFileName = switch ($env:PROCESSOR_ARCHITECTURE) {
                'AMD64' { 'TTD-x64.msix'; break }
                'x86' { 'TTD-x86.msix'; break }
                'ARM64' { 'TTD-ARM64.msix'; break }
            }

            if (-not $msixFileName) {
                Write-Error "Unsupported Processor Archtecture:$($env:PROCESSOR_ARCHITECTURE)"
                return
            }

            & $expand -Path $MsixBundlePath -Destination $dest

            $msixFilePath = Join-Path $dest $msixFileName
            $dest = Join-Path $dest ([IO.Path]::GetFileNameWithoutExtension($msixFileName))

            & $expand -Path $msixFilePath -Destination $dest

            $ttdPath = Join-Path $dest 'TTD.exe'

            if (-not (Test-Path($ttdPath))) {
                Write-Error "Cannot find $ttdPath"
                return
            }
        }

        [PSCustomObject]@{
            TTDPath = $ttdPath
        }
    }
    finally {
        if ($savedProgressPreference) {
            $Global:ProgressPreference = $savedProgressPreference
        }
    }
}

function Install-TTD {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        # Path to TTD.msixbundle file
        $MsixBundlePath
    )

    Write-Log "Installing TTD. Invoking 'Add-AppxPackage -Path $MsixBundlePath'"

    Invoke-Command {
        $ProgressPreference = "SilentlyContinue";
        Add-AppxPackage -Path $MsixBundlePath
    }
}

function Uninstall-TTD {
    [CmdletBinding()]
    param()

    $package = Get-AppxPackage -Name 'Microsoft.TimeTravelDebugging'

    if (-not $package) {
        Write-Error -Message "TTD is not installed. Cannot find AppxPackage 'Microsoft.TimeTravelDebugging'"
        return
    }

    Cleanup-TTD
    Write-Log "Uninstalling TTD. Invoking 'Remove-AppxPackage -Package $package'"

    Invoke-Command {
        $ProgressPreference = "SilentlyContinue";
        Remove-AppxPackage -Package $package
    }
}

function Start-TTDMonitor {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Path to TTD.exe
        $TTDPath,
        [Parameter(Mandatory)]
        # Output folder path
        $Path,
        # Name of executable (such as outlook.exe)
        [Parameter(Mandatory)]
        $ExecutableName,
        [Alias('CmdLineFilter')]
        [string]$CommandlineFilter,
        [string[]]$Modules,
        [switch]$ShowUI
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item -Path $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    # Make sure extension is ".exe"
    $ExecutableName = Get-ProcessNameWithExtension $ExecutableName

    foreach ($module in $Modules) {
        if (-not [IO.Path]::GetExtension($module)) {
            Write-Error "Module name must have an extension. Invalid module name:`"$module`""
            return
        }
    }

    $outPath = $Path.ToString()

    if ($outPath.IndexOf(' ') -gt 0) {
        $outPath = "`"$outPath`""
    }

    $initCompleteEventName = [Guid]::NewGuid().ToString()
    $initCompleteEvent = New-Object System.Threading.EventWaitHandle -ArgumentList $false, ([System.Threading.EventResetMode]::ManualReset), $initCompleteEventName

    $ttdArgs = @(
        '-acceptEula'
        '-timestampFileName'
        '-out', $outPath
        '-monitor', $ExecutableName

        if ($CommandlineFilter) {
            # As of TTD 1.11.173.0, cmdLineFilter arg must not start with / or - (e.g., '/f' or '-cleanviews' does not work)
            if ($CommandlineFilter.StartsWith('/') -or $CommandlineFilter.StartsWith('-')) {
                $CommandlineFilter = $CommandlineFilter.Substring(1)
                Write-Log "CommandlineFilter cannot start with / or -. Modified to '$CommandlineFilter'"
            }

            '-cmdLineFilter', $CommandlineFilter
        }

        foreach ($module in $Modules) {
            '-module', $module
        }

        if (-not $ShowUI) {
            '-noUI'
        }

        '-onMonitorReadyEvent', $initCompleteEventName
    )

    $stderr = Join-Path $Path 'stderr.txt'
    Write-Log "Invoking 'TTD.exe $($ttdArgs -join ' ')'"

    $process = Start-Process $TTDPath -ArgumentList $ttdArgs -WindowStyle Hidden -RedirectStandardError $stderr -PassThru

    # Make sure TTD.exe started successfully
    $waitInterval = [TimeSpan]::FromSeconds(1)

    while ($true) {
        if (-not $process -or $process.HasExited) {
            # Something went wrong. Clean up and bail.
            $initCompleteEvent.Dispose()

            if ($process) {
                $process.Dispose()
            }

            if (Test-Path $stderr) {
                $errText = [IO.File]::ReadAllText($stderr)
            }

            Write-Error "TTD.exe failed to start. $errText"
            return
        }

        if ($initCompleteEvent.WaitOne($waitInterval)) {
            $initCompleteEvent.Dispose()
            break
        }
    }

    Write-Log "TTD.exe (PID:$($process.Id)) has successfully started"
    $null = $process.Handle

    [PSCustomObject]@{
        TTDPath       = $TTDPath # Need to remember this for Stop-TTDMonitor because if the process dies, System.Diagnostics.Process loses the path
        TTDProcess    = $process
        StandardError = $stderr
    }
}

function Stop-TTDMonitor {
    [CmdletBinding()]
    param(
        [Parameter(ValueFromPipeline)]
        # Output of Start-TTDMonitor
        $InputObject
    )

    if ($InputObject) {
        $ttdPath = $InputObject.TTDPath
        $ttdProcess = $InputObject.TTDProcess
    }
    else {
        # If InputObject is not given, find "TTD.exe -monitor" instance
        $ttdProcess = Get-CimInstance Win32_Process -Filter 'Name = "TTD.exe"' | & {
            process {
                if ($_.CommandLine -match '-monitor') {
                    Get-Process -Id $_.ProcessId
                }

                $_.Dispose()
            }
        } | Select-Object -First 1

        if ($ttdProcess) {
            $ttdPath = $ttdProcess.Path
        }
        else {
            # Without an instance of ttd.exe, "ttd.exe -stop all" fails with timeout anyway. So there's nothing I can do here.
            Write-Error "Cannot find TTD.exe -monitor instance"
            return
        }
    }

    # Stop monitoring
    # It's possible that this instance has died already.
    if ($ttdProcess -and -not $ttdProcess.HasExited) {
        # Stop current tracing, if any
        Write-Log "Invoking 'TTD.exe -stop all'"
        $null = & $ttdPath -stop all

        Write-Log "Stopping TTD.exe (PID:$($ttdProcess.Id))"
        Stop-Process -InputObject $ttdProcess -ErrorAction Stop

        $ttdProcess.WaitForExit()
        $ttdProcess.Dispose()
    }
    else {
        Write-Error "TTD -monitor instance (PID:$($ttdProcess.Id)) has already died (ExitTime:$($ttdProcess.ExitTime), ExitCode:$($ttdProcess.ExitCode))"
    }

    # If StandardError file exists but it's empty, remove it.
    if ($InputObject.StandardError -and (Test-Path $InputObject.StandardError) -and -not (Get-Content $InputObject.StandardError)) {
        Remove-Item $InputObject.StandardError 2>&1 | Write-Log -Category Warning
    }
}

function Cleanup-TTD {
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    param(
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        $TTDPath
    )

    # Clean up ProcLaunchMon
    Write-Log "Invoking 'TTD.exe -cleanup'"
    $null = & $TTDPath -cleanup

    if ($LASTEXITCODE -ne 0) {
        Write-Error "TTD.exe -cleanup failed with $LASTEXITCODE"
    }
}

function Attach-TTD {
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    param(
        [Parameter(Mandatory)]
        # Path to TTD.exe
        $TTDPath,
        [Parameter(Mandatory)]
        # Output folder path
        $Path,
        [Parameter(Mandatory)]
        # Target Process ID
        [ValidateRange(4, [int]::MaxValue)]
        [int]$ProcessId,
        # Module names to trace. Must have extension.
        [string[]]$Modules,
        [switch]$ShowUI,
        # Fail if TTD was previously attached to this process
        [switch]$NoReattach
    )

    # Validate input args
    if (0 -ne ($ProcessId % 4)) {
        Write-Error "Invalid Process ID:$ProcessId"
        return
    }

    if ($process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue) {
        try {
            if ($NoReattach) {
                # If TTD was previously attached to this process, bail because it holds on to the the trace file.
                $ttdRecordDll = $process.Modules | Where-Object { $_.ModuleName -eq 'TTDRecordCPU.dll' } | Select-Object -First 1

                if ($ttdRecordDll) {
                    Write-Error "TTD was previously attached to process `"$($process.Name)`" (PID:$($process.Id)). Please restart this process to capture a TTD trace"
                    return
                }
            }
        }
        finally {
            $process.Dispose()
        }
    }
    else {
        Write-Error "Cannot find a process with $ProcessId"
        return
    }

    foreach ($module in $Modules) {
        if (-not [IO.Path]::GetExtension($module)) {
            Write-Error "Module name must have an extension. Invalid module name:`"$module`""
            return
        }
    }

    # Make sure TTD.exe is available.
    if (-not (Test-Path $TTDPath -PathType Leaf)) {
        Write-Error "TTD is not available"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    # If Path contains spaces, surround by double-quotes
    $outPath = $Path

    if ($outPath.IndexOf(' ') -gt 0) {
        $outPath = "`"$outPath`""
    }

    # Create a named event for onInitCompleteEvent parameter of TTD.exe
    $initCompleteEventName = [Guid]::NewGuid().ToString()
    $initCompleteEvent = New-Object System.Threading.EventWaitHandle -ArgumentList $false, ([System.Threading.EventResetMode]::ManualReset), $initCompleteEventName

    $ttdArgs = @(
        '-acceptEula'
        '-timestampFileName'
        '-out', $outPath
        '-attach', $ProcessId,
        '-onInitCompleteEvent', $initCompleteEventName

        foreach ($module in $Modules) {
            '-module', $module
        }

        if (-not $ShowUI) {
            '-noUI'
        }
    )

    $stderr = Join-Path $Path 'stderr.txt'
    Write-Log "Invoking TTD.exe $($ttdArgs -join ' ')"

    $process = Start-Process $TTDPath -ArgumentList $ttdArgs -WindowStyle Hidden -RedirectStandardError $stderr -PassThru

    $attachStart = Get-Timestamp
    $waitInterval = [TimeSpan]::FromSeconds(1)

    # Check if TTD.exe successfully attached. And if so, wait until TTD.exe signals initCompleteEvent
    while ($true) {
        if (-not $process -or $process.HasExited) {
            $initCompleteEvent.Dispose()

            if ($process) {
                $process.Dispose()
            }

            if (Test-Path $stderr) {
                $errText = [IO.File]::ReadAllText($stderr)
            }

            Write-Error "TTD.exe failed to attach to the target (PID:$ProcessId). $errText"
            return
        }

        if ($initCompleteEvent.WaitOne($waitInterval)) {
            # initCompleteEvent is signaled.
            $initCompleteEvent.Dispose()
            break
        }

        Start-Sleep -Seconds 1
    }

    $attachElapsed = Get-Elapsed $attachStart
    Write-Log "TTD (PID:$($process.Id)) successfully attached to the target (PID:$ProcessId). Attach Wait:$attachElapsed"

    [PSCustomObject]@{
        TTDPath         = $TTDPath
        TTDProcess      = $process
        TargetProcessId = $ProcessId
        IsAttached      = $true
        StandardError   = $stderr
    }
}

function Detach-TTD {
    [CmdletBinding(DefaultParameterSetName = 'InputObject')]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    param(
        [Parameter(ParameterSetName = 'InputObject', Mandatory, ValueFromPipeline)]
        # Output of Attach-TTD
        $InputObject
    )

    $ttdPath = $InputObject.TTDPath
    $targetPid = $InputObject.TargetProcessId

    # The target process might not exist anymore (e.g., it might have crashed)
    $targetProcess = $null

    try {
        $targetProcess = Get-Process -Id $targetPid -ErrorAction SilentlyContinue

        if (-not $targetProcess) {
            Write-Log "Target Process (PID:$targetPid) does not exist anymore"
            return
        }

        Write-Log "Detaching TTD. Invoking 'TTD.exe -stop $targetPid'"
        $null = & $ttdPath -stop $targetPid

        if ($LASTEXITCODE -ne 0) {
            Write-Error "Failed to detach TTD from $targetPid"
        }
    }
    finally {
        if ($targetProcess) {
            $targetProcess.Dispose()
        }

        # Wait for TTD.exe to finish.
        if ($InputObject.TTDProcess) {
            $InputObject.TTDProcess.WaitForExit()
            $InputObject.TTDProcess.Dispose()
        }

        # Remove StandardError file if empty
        if ($InputObject.StandardError -and (Test-Path $InputObject.StandardError) -and -not (Get-Content $InputObject.StandardError)) {
            Remove-Item $InputObject.StandardError 2>&1 | Write-Log -Category Warning
        }
    }
}

function Get-OfficeInfo {
    [CmdletBinding()]
    param(
        [switch]$IgnoreCache
    )

    # Use the cache if it's available
    if ($Script:OfficeInfoCache -and -not $IgnoreCache.IsPresent) {
        Write-Log "Returning a cache"
        return $Script:OfficeInfoCache
    }

    $officeInstallations = @(
        $hklm = $null
        try {
            if ('Microsoft.Win32.RegistryView' -as [type]) {
                Write-Log "Using OpenBaseKey with [Microsoft.Win32.RegistryView]::Registry64"
                $hklm = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [Microsoft.Win32.RegistryView]::Registry64);
            }
            elseif (-not $env:PROCESSOR_ARCHITEW6432) {
                # RegistryView is not available, but it's OK because no WOW64.
                Write-Log "Using OpenRemoteBaseKey"
                $hklm = [Microsoft.Win32.RegistryKey]::OpenRemoteBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, [string]::Empty);
            }
            else {
                # This is the case where registry redirection takes place (32bit PowerShell on 64bit OS). Bail.
                Write-Error "32-bit PowerShell 2.0 is running on 64bit OS. Please run 64bit PowerShell"
                return
            }

            $keysToSearch = @(
                'SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
                # 32bit MSI is under Wow6432Node.
                'SOFTWARE\Wow6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
            )

            foreach ($key in $keysToSearch) {
                $uninstallKey = $hklm.OpenSubKey($key)

                if ($null -eq $uninstallKey) {
                    continue
                }

                foreach ($subKeyName in $uninstallKey.GetSubKeyNames()) {
                    if ($null -eq $subKeyName) {
                        continue
                    }

                    $subKey = $uninstallKey.OpenSubKey($subKeyName)
                    $displayName = $subKey.GetValue('DisplayName')
                    $displayIcon = $subKey.GetValue('DisplayIcon')
                    $modifyPath = $subKey.GetValue('ModifyPath')

                    if (($displayName -like "Microsoft Office*" -or $displayName -like "Microsoft 365 Apps*") -and $displayIcon -and $modifyPath -notlike "*MUI*" -and $displayName -notlike '*.proof') {
                        [PSCustomObject]@{
                            DisplayName = $displayName
                            Version     = $subKey.GetValue('DisplayVersion')
                            Location    = $subKey.GetValue('InstallLocation')
                            ModifyPath  = $modifyPath
                            DisplayIcon = $displayIcon
                        }
                    }

                    $subKey.Close()
                }

                $uninstallKey.Close()
            }
        }
        finally {
            if ($hklm) {
                $hklm.Close()
            }
        }
    )

    $displayName = $version = $installPath = $null

    if ($officeInstallations.Count -gt 0) {
        # There might be more than one version of Office installed (multiple languages, for example).
        # Use the latest
        $latestOffice = $officeInstallations | Sort-Object -Property { [System.Version]$_.Version } -Descending | Select-Object -First 1
        $displayName = $latestOffice.DisplayName
        $version = $latestOffice.Version
        $installPath = $latestOffice.Location

        # Just for logging
        if ($officeInstallations.Count -gt 1) {
            Write-Log "Multiple ($($officeInstallations.Count)) Office installations found. Selected '$displayName' ($version):"

            for ($i = 0; $i -lt $officeInstallations.Count; ++$i) {
                $office = $officeInstallations[$i]
                Write-Log "$($i + 1). '$($office.DisplayName)', Version:$($office.Version), InstallPath:'$($office.Location)'"
            }
        }
    }
    else {
        Write-Log "Cannot find the Office installation from HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall. Fall back to HKLM:\SOFTWARE\Microsoft\Office"
        $keys = @(Get-ChildItem 'Registry::HKLM\SOFTWARE\Microsoft\Office\' -ErrorAction SilentlyContinue | Where-Object { [RegEx]::IsMatch($_.PSChildName, '\d\d\.0') -or $_.PSChildName -eq 'ClickToRun' })

        # If 'ClickToRun' exists, use its "InstallPath" & "VersionToReport".
        $clickToRun = $keys | Where-Object { $_.PSChildName -eq 'ClickToRun' }

        if ($clickToRun) {
            $installPath = Get-ItemProperty $clickToRun.PSPath | Select-Object -ExpandProperty 'InstallPath'
            $version = Get-ItemProperty (Join-Path $clickToRun.PSPath 'Configuration') | Select-Object -ExpandProperty 'VersionToReport'
        }
        else {
            # Otherwise, check "Common\InstallRoot" key's "Path"
            foreach ($key in ($keys | Sort-Object -Property PSChildName -Descending)) {
                $installPath = Get-ItemProperty (Join-Path $key.PSPath 'Common\InstallRoot') -ErrorAction SilentlyContinue | Select-Object -ExpandProperty 'Path'
                if ($installPath) {
                    $version = $key.PSChildName
                    break
                }
            }
        }
    }

    if (-not $installPath) {
        Write-Error "Microsoft Office is not installed"
        return
    }

    # Get Outlook MAPI DLL path.
    $olmapi32 = $null
    $arch = 'Unknown'

    $outlookPath = Get-OutlookInstallPath

    if ($outlookPath) {
        $olmapi32 = Join-Path (Split-Path $outlookPath -Parent) 'olmapi32.dll'

        if (Test-Path $olmapi32) {
            $($arch = Get-ImageInfo -Path $olmapi32 | Select-Object -ExpandProperty Architecture) 2>&1 | Write-Log -Category Error
        }
        else {
            Write-Log -Message "Failed to find $olmapi32" -Category Error
            $olmapi32 = $null
        }
    }

    $Script:OfficeInfoCache = [PSCustomObject]@{
        DisplayName  = $displayName
        Version      = $version
        InstallPath  = $installPath
        OutlookMapi  = $olmapi32
        Architecture = $arch
    }

    $Script:OfficeInfoCache
}

function Add-WerDumpKey {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $Path, # Folder to save dump files
        [Parameter(ValueFromPipeline = $true)]
        [string]$TargetProcess # Target Process (e.g. Outlook.exe)
    )

    begin {
        # Need admin rights to modify HKLM registry values.
        if (-not (Test-RunAsAdministrator)) {
            Write-Error "Please run as administrator"
            return
        }

        if (-not (Test-Path $Path)) {
            $null = New-Item $Path -ItemType Directory -ErrorAction Stop
        }

        $Path = Convert-Path -LiteralPath $Path -ErrorAction Stop

        # Create a key 'LocalDumps' under HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\Windows Error Reporting\LocalDumps, if it doesn't exist
        $werKey = 'HKLM:\SOFTWARE\Microsoft\Windows\Windows Error Reporting'

        if (-not (Test-Path (Join-Path $werKey 'LocalDumps'))) {
            $null = New-Item $werKey -Name 'LocalDumps' -ErrorAction Stop
        }

        $localDumpsKey = Join-Path $werKey 'LocalDumps'

        # Remove global DumpCount if exists (If this is set to 0, no dumps generated)
        $DumpCount = 'DumpCount'
        $globalDumpCount = Get-ItemProperty $localDumpsKey -Name $DumpCount -ErrorAction SilentlyContinue | Select-Object -ExpandProperty $DumpCount

        if ($null -ne $globalDumpCount) {
            Write-Log "Removing global $DumpCount registry value (Value:$globalDumpCount)"
            Remove-ItemProperty $localDumpsKey -Name $DumpCount -ErrorAction SilentlyContinue
        }

        $beginBlockComplete = $true
    }

    process {
        # Bail if begin block failed.
        if (-not $Local:beginBlockComplete) {
            return
        }

        if ($TargetProcess) {
            $TargetProcess = Get-ProcessNameWithExtension $TargetProcess

            # Create a ProcessName key under LocalDumps, if it doesn't exist.
            $targetKey = Join-Path $localDumpsKey $TargetProcess

            if (-not (Test-Path $targetKey)) {
                $null = New-Item $localDumpsKey -Name $TargetProcess -ErrorAction Stop
            }
        }
        else {
            $targetKey = $localDumpsKey
        }

        # Create "CustomDumpFlags", "DumpType", and "DumpFolder" values
        Write-Log "Setting up $targetKey with CustomDumpFlags:0x61826, DumpType:0, DumpFolder:$Path"
        # -Force will overwrite existing value
        # 0x61826 = MiniDumpWithTokenInformation | MiniDumpIgnoreInaccessibleMemory | MiniDumpWithThreadInfo (0x1000) | MiniDumpWithFullMemoryInfo (0x800) |MiniDumpWithUnloadedModules (0x20) | MiniDumpWithHandleData (4)| MiniDumpWithFullMemory (2)
        $null = New-ItemProperty $targetKey -Name 'CustomDumpFlags' -Value 0x00061826 -Force -ErrorAction Stop
        $null = New-ItemProperty $targetKey -Name 'DumpType' -Value 0 -PropertyType DWORD -Force -ErrorAction Stop
        $null = New-ItemProperty $targetKey -Name 'DumpFolder' -Value $Path -PropertyType String -Force -ErrorAction Stop

        $processBlockComplete = $true
    }

    end {
        # If none of process block gets completed, there is no need to configure the rest.
        if (-not $Local:processBlockComplete) {
            return
        }

        # Rename DW Installed keys to "_Installed" in order to disable it temporarily
        & {
            # For C2R
            'HKLM:\Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\PCHealth\ErrorReporting\DW\Installed'
            'HKLM:\Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Wow6432Node\Microsoft\PCHealth\ErrorReporting\DW\Installed'

            # For MSI
            'HKLM:\Software\Microsoft\PCHealth\ErrorReporting\DW\Installed'
            'HKLM:\Software\Wow6432Node\Microsoft\PCHealth\ErrorReporting\DW\Installed'
        } | & {
            process {
                if (Test-Path $_) {
                    Write-Log "Temporarily renaming $_ to `"_Installed`""
                    Rename-Item $_ -NewName '_Installed'
                }
            }
        }

        Write-Log "Temporarily disabling dwwin"
        Disable-DWWin 2>&1 | Write-Log

        Write-Log "Temporarily disabling AeDebug Debugger if any"
        Disable-AeDebugDebugger 2>&1 | Write-Log
    }
}

function Remove-WerDumpKey {
    [CmdletBinding()]
    param (
        [Parameter(ValueFromPipeline = $true)]
        [string]$TargetProcess # Target Process (e.g. Outlook.exe)
    )

    begin {
        $werKey = 'HKLM:\SOFTWARE\Microsoft\Windows\Windows Error Reporting'
        $localDumpsKey = Join-Path $werKey 'LocalDumps'

        if (-not (Test-Path $localDumpsKey)) {
            Write-Log "Cannot find $localDumpsKey"
            return
        }

        $beginBlockComplete = $true
    }

    process {
        if (-not $Local:beginBlockComplete) {
            return
        }

        if ($TargetProcess) {
            $TargetProcess = Get-ProcessNameWithExtension $TargetProcess

            $targetKey = Join-Path $localDumpsKey $TargetProcess
            Write-Log "Removing $targetKey"
            Remove-Item $targetKey
        }
        else {
            Write-Log "Removing values of $localDumpsKey"
            Remove-ItemProperty $localDumpsKey -Name 'CustomDumpFlags', 'DumpType', 'DumpFolder'
        }

        if (-not (Test-Path (Join-Path $localDumpsKey '*'))) {
            Write-Log "Removing $localDumpsKey because it has no subkeys"
            Remove-Item $localDumpsKey
        }
    }

    end {
        # Rename DW "_Installed" keys back to "Installed"
        & {
            # For C2R
            'HKLM:\Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\PCHealth\ErrorReporting\DW\_Installed'
            'HKLM:\Software\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Wow6432Node\Microsoft\PCHealth\ErrorReporting\DW\_Installed'

            # For MSI
            'HKLM:\Software\Microsoft\PCHealth\ErrorReporting\DW\_Installed'
            'HKLM:\Software\Wow6432Node\Microsoft\PCHealth\ErrorReporting\DW\_Installed'
        } | & {
            process {
                if (Test-Path $_) {
                    Write-Log "Renaming $_ back to `"Installed`""
                    Rename-Item $_ -NewName 'Installed'
                }
            }
        }

        Write-Log "Re-enabling dwwin"
        Enable-DWWin 2>&1 | Write-Log

        Write-Log "Re-enabling AeDebug Debugger if it was disabled previously"
        Enable-AeDebugDebugger 2>&1 | Write-Log
    }
}

<#
Prevent dwwin.exe from lauching by adding a fake Debugger key in Image File Execution Options.
#>
function Disable-DWWin {
    [CmdletBinding()]
    param()

    $IFEO = 'Registry::HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options'
    $dwwin = 'dwwin.exe'
    $imageKeyPath = Join-Path $IFEO $dwwin

    if (-not (Test-Path $imageKeyPath)) {
        $null = New-Item $IFEO -Name $dwwin
    }

    # Create "Debugger" key (If the value already exists, an error will be put in verbose stream)
    $null = New-ItemProperty $imageKeyPath -Name 'Debugger' -Value ([Guid]::NewGuid().ToString())
}

function Enable-DWWin {
    [CmdletBinding()]
    param()

    $IFEO = 'Registry::HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options'
    $dwwin = 'dwwin.exe'
    $imageKeyPath = Join-Path $IFEO $dwwin

    if (Test-Path $imageKeyPath) {
        Remove-Item $imageKeyPath
    }
}

function Disable-AeDebugDebugger {
    [CmdletBinding()]
    param()

    $AeDebug = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\AeDebug'
    $AeDebugWow64 = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion\AeDebug'
    $Debugger = 'Debugger'
    $DebuggerTempName = '39f3719a-b064-465c-87c7-ccd09ba007df'

    @($AeDebug, $AeDebugWow64) | & {
        process {
            $value = Get-ItemProperty $_ -Name $Debugger -ErrorAction SilentlyContinue | Select-Object -ExpandProperty $Debugger

            if ($value) {
                Write-Log "AeDebug Debugger is found at $_ (value:$value). Renaming Debugger to $DebuggerTempName"
                Rename-ItemProperty $_ -Name $Debugger -NewName $DebuggerTempName
            }
        }
    }
}

function Enable-AeDebugDebugger {
    [CmdletBinding()]
    param()

    $AeDebug = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\AeDebug'
    $AeDebugWow64 = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows NT\CurrentVersion\AeDebug'
    $Debugger = 'Debugger'
    $DebuggerTempName = '39f3719a-b064-465c-87c7-ccd09ba007df'

    @($AeDebug, $AeDebugWow64) | & {
        process {
            if (Get-ItemProperty $_ -Name $DebuggerTempName -ErrorAction SilentlyContinue) {
                Write-Log "Placeholder is found at $_. Renaming to Debugger"
                Rename-ItemProperty $_ -Name $DebuggerTempName -NewName $Debugger
            }
        }
    }
}

function Enable-PageHeap {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProcessName
    )

    if (-not (Test-RunAsAdministrator)) {
        Write-Error "Please run as administrator"
        return
    }

    $ProcessName = Get-ProcessNameWithExtension $ProcessName

    Disable-PageHeap -ProcessName $ProcessName -ErrorAction SilentlyContinue

    $IFEO = 'Registry::HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options'
    $imageKeyPath = Join-Path $IFEO $ProcessName

    if (-not (Test-Path $imageKeyPath)) {
        $null = New-Item $IFEO -Name $ProcessName
    }

    $success = $true

    foreach ($kvp in @(@{Name = 'GlobalFlag'; Value = 0x2000000 }, @{Name = 'PageHeapFlags'; Value = 3 })) {
        $null = New-ItemProperty $imageKeyPath -Name $kvp.Name -Value $kvp.Value

        # Don't use -ErrorVariable because StopUpstreamCommandsException might populate it
        # https://github.com/PowerShell/PowerShell/pull/10840
        if (-not $?) {
            $success = $false
            break
        }
    }

    if ($success) {
        Write-Log "PageHeap is enabled for $ProcessName"
        $true
    }
}

function Disable-PageHeap {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$ProcessName
    )

    if (-not (Test-RunAsAdministrator)) {
        Write-Error "Please run as administrator"
        return
    }

    $ProcessName = Get-ProcessNameWithExtension $ProcessName

    $IFEO = 'Registry::HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options'
    $imageKeyPath = Join-Path $IFEO $ProcessName

    if (-not (Test-Path $imageKeyPath)) {
        # There's nothing to do.
        return
    }

    $success = $true

    foreach ($name in @('GlobalFlag', 'PageHeapFlags')) {
        Remove-ItemProperty $imageKeyPath -Name $name

        if (-not $?) {
            $success = $false
        }
    }

    if ($success) {
        Write-Log "PageHeap is disabled for $ProcessName"
    }
}

function Start-WfpTrace {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path,
        [Parameter(Mandatory = $true)]
        [TimeSpan]$Interval,
        [TimeSpan]$MaxDuration = [TimeSpan]::FromHours(1)  # Just for safety, make sure to stop after a certaion period
    )

    if (-not (Test-RunAsAdministrator)) {
        Write-Error "Please run as administrator"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item -ItemType directory $Path -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    if ($env:PROCESSOR_ARCHITEW6432) {
        $netshexe = Join-Path $env:SystemRoot 'SysNative\netsh.exe'
    }
    else {
        $netshexe = Join-Path $env:SystemRoot 'System32\netsh.exe'
    }

    # Dump some wfp show commands.
    $now = Get-DateTimeString

    $stateFile = Join-Path $Path "wfpstate_$now.xml"
    $null = & $netshexe wfp show state file=$stateFile

    $bootTimePolicyFile = Join-Path $Path "btpol_$now.xml"
    $null = & $netshexe wfp show boottimepolicy file=$bootTimePolicyFile

    $filterFilePath = Join-Path $Path "filters_$now.xml"
    $null = & $netshexe wfp show filters file=$filterFilePath verbose=on

    Write-Log "Starting WFP trace"
    $filePath = Join-Path $Path 'wfp'
    Start-Process $netshexe -ArgumentList "wfp capture start cab=OFF file=`"$filePath`"" -WindowStyle Hidden

    Write-Log "Starting a WFP job"

    $job = Start-Job -ScriptBlock {
        param($Path, $Interval, $MaxDuration, $GetDateTimeString)

        ${Get-DateTimeString} = [ScriptBlock]::Create($GetDateTimeString)

        if ($env:PROCESSOR_ARCHITEW6432) {
            $netshexe = Join-Path $env:SystemRoot 'SysNative\netsh.exe'
        }
        else {
            $netshexe = Join-Path $env:SystemRoot 'System32\netsh.exe'
        }

        $expiration = [DateTime]::Now.Add($MaxDuration)

        while ($true) {
            $now = [DateTime]::Now

            if ($now -gt $expiration) {
                "WfpTrace job was expired at $($expiration.ToString('HH:mm:ss')) after $MaxDuration"
                return
            }

            # dump netevents
            $eventFilePath = Join-Path $Path "netevents_$(& ${Get-DateTimeString} $now).xml"
            $null = & $netshexe wfp show netevents file="$eventFilePath" timewindow=$($Interval.TotalSeconds)

            Start-Sleep -Seconds $Interval.TotalSeconds
        }
    } -ArgumentList $Path, $Interval, $MaxDuration, ${Function:Get-DateTimeString}

    $job
}

function Stop-WfpTrace {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $WfpJob
    )

    # Stop WFP trace
    if ($env:PROCESSOR_ARCHITEW6432) {
        $netshexe = Join-Path $env:SystemRoot 'SysNative\netsh.exe'
    }
    else {
        $netshexe = Join-Path $env:SystemRoot 'System32\netsh.exe'
    }

    $null = & $netshexe wfp capture stop

    Write-Log "Stopping a WFP job"
    Stop-Job -Job $WfpJob
    Receive-Job -Job $wfpJob -Wait -AutoRemoveJob | Write-Log
}

function Test-Wow64Process {
    [CmdletBinding()]
    [OutputType([bool])]
    param (
        [Parameter(Mandatory, ValueFromPipeline)]
        [System.Diagnostics.Process]$Process
    )

    process {
        $wow64 = $false
        $null = [Win32.Kernel32]::IsWow64Process($Process.SafeHandle, [ref]$wow64)
        $wow64
    }
}

<#
.SYNOPSIS
    Save a user-mode memory dump file of a process.
    By default, this function automatically detects if a process is WOW6432 (i.e. 32bit process on 64bit OS), and it collects 32bit process dump in that case.
    To get a 64bit dump with WOW6432 layer, use SkipWow64Check switch parameter.
#>
function Save-Dump {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        # Folder to save a dump file
        [Parameter(Mandatory = $true)]
        $Path,
        [Parameter(Mandatory = $true)]
        [ValidateRange(1, [int]::MaxValue)]
        [int]$ProcessId,
        [switch]$SkipWow64Check
    )

    # Get the target process.
    $process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue

    if (-not $process) {
        Write-Error "Cannot find a process with PID $ProcessId"
        return
    }

    if (-not $process.SafeHandle) {
        # This scenario is possible for a system process.
        Write-Error "Cannot obtain the process handle of $($process.Name) (PID:$($process.Id))"
        $process.Dispose()
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    if (-not $SkipWow64Check) {
        # If the target is a WOW64 process and current instance of PowerShell is not WOW64, use 32bit PowerShell to write a dump.
        if ((Test-Wow64Process -Process $process) -and -not (Test-Wow64Process (Get-Process -Id $PID))) {
            Write-Log "The target process $($process.Name) (PID:$($process.Id)) is a WOW64 process. Writing a 32bit process dump."
            Start-Wow64Dump -Path $Path -ProcessId $ProcessId | Complete-Wow64Dump
            return
        }
    }

    $dumpType = [Win32.Dbghelp+MINIDUMP_TYPE]'MiniDumpWithIptTrace, MiniDumpWithTokenInformation, MiniDumpIgnoreInaccessibleMemory, MiniDumpWithThreadInfo, MiniDumpWithFullMemoryInfo, MiniDumpWithUnloadedModules, MiniDumpWithHandleData, MiniDumpWithFullMemory'

    $dumpFile = Join-Path $Path "$($process.Name)_PID$($ProcessId)_$(Get-DateTimeString).dmp"
    $dumpFileStream = [System.IO.File]::Create($dumpFile)
    $writeDumpSuccess = $false

    if ([Win32.DbgHelp]::MiniDumpWriteDump($process.SafeHandle, $ProcessId, $dumpFileStream.SafeFileHandle, $dumpType, [IntPtr]::Zero, [IntPtr]::Zero, [IntPtr]::Zero)) {
        [PSCustomObject]@{
            ProcessID   = $ProcessId
            ProcessName = $process.Name
            DumpFile    = $dumpFile
        }

        $writeDumpSuccess = $true
    }
    else {
        Write-Error ("Failed to save a memory dump of $($process.Name) (PID:$($process.Id)). Error = 0x{0:x}" -f [System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
    }

    if ($dumpFileStream) {
        $dumpFileStream.Close()

        if (-not $writeDumpSuccess) {
            Remove-Item $dumpFile -Force -ErrorAction SilentlyContinue
        }
    }

    if ($process) {
        $process.Dispose()
    }
}

function Start-Wow64Dump {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [Parameter(Mandatory)]
        [ValidateRange(4, [int]::MaxValue)]
        [int]$ProcessId
    )

    # Make sure the process with the given PID exits
    if ($proc = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue) {
        $proc.Dispose()
    }
    else {
        Write-Error "Cannot find the process with PID:$ProcessId"
        return
    }

    # waitEvent   : Event PS32 will wait and the main process will signal to generate a dump file.
    # startedEvent: Event the main process will wait and the PS32 will signal to notify that it has started executing the script.
    $waitEventName = [Guid]::NewGuid().ToString()
    $startedEventName = [Guid]::NewGuid().ToString()

    try {
        $waitEvent = New-Object System.Threading.EventWaitHandle -ArgumentList $false, ([System.Threading.EventResetMode]::AutoReset), $waitEventName
        $startedEvent = New-Object System.Threading.EventWaitHandle -ArgumentList $false, ([System.Threading.EventResetMode]::AutoReset), $startedEventName
    }
    catch {
        Write-Error "Failed to create an Event"
        return
    }

    $ps32 = Join-Path $env:SystemRoot 'SysWOW64\WindowsPowerShell\v1.0\powershell.exe'

    $scriptFile = Join-Path $env:TEMP ([Guid]::NewGuid().ToString() + '.ps1')
    $scriptContent = @'
param($ModulePath, $TriggerEventName, $DumpPath, $ProcessId, $StartedEventName)

$err = $(Import-Module $ModulePath -DisableNameChecking) 2>&1

if ($err) {
    Write-Error "Import-Module failed for $ModulePath"
    return
}

try {
    $waitEvent = [System.Threading.EventWaitHandle]::OpenExisting($TriggerEventName)
} catch {
    Write-Error "Failed to open TriggerEvent '$TriggerEventName'"
    return
}

try {
    $startedEvent = [System.Threading.EventWaitHandle]::OpenExisting($StartedEventName)
    $null = $startedEvent.Set()
} catch {
    Write-Error "Failed to open StartedEvent '$StartedEventName'"
    return
}

if ($waitEvent.WaitOne()) {
    Save-Dump -Path $DumpPath -ProcessId $ProcessId
}
'@

    Set-Content -LiteralPath $scriptFile -Value $scriptContent -Encoding UTF8

    # Note: Folder path parameter must be double-quoted and it must not have the trailing backslash because \" is treated as escaped.
    $Path = $Path.TrimEnd('\')

    $startProcArgs = @{
        FilePath               = $ps32
        RedirectStandardOutput = [IO.Path]::GetTempFileName()
        RedirectStandardError  = [IO.Path]::GetTempFileName()
        WindowStyle            = 'Hidden'
        ArgumentList           = "-NoLogo -NoProfile -OutputFormat XML -ExecutionPolicy Unrestricted -File `"$scriptFile`" `"$($Script:MyModulePath)`" $waitEventName `"$Path`" $ProcessId $startedEventName"
    }

    $psProcess = Start-Process @startProcArgs -PassThru

    # Wait until the worker process starts executing the script
    while ($true) {
        if ($startedEvent.WaitOne(0)) {
            [PSCustomObject]@{
                PS32Process = $psProcess
                WaitEvent   = $waitEvent
                StdOutPath  = $startProcArgs.RedirectStandardOutput
                StdErrPath  = $startProcArgs.RedirectStandardError
            }

            break
        }

        if ($psProcess.HasExited) {
            $errMsg = '32-bit PowerShell process has exited. '
            $err = Import-CliXml $startProcArgs.RedirectStandardError | Where-Object { $_.Exception } | Select-Object -First 1

            if ($err) {
                $errMsg += $err.ToString()
            }

            Write-Error $errMsg

            if (Test-Path $startProcArgs.RedirectStandardOutput) {
                Remove-Item $startProcArgs.RedirectStandardOutput -Force -ErrorAction SilentlyContinue
            }

            if (Test-Path $startProcArgs.RedirectStandardError) {
                Remove-Item $startProcArgs.RedirectStandardError -Force -ErrorAction SilentlyContinue
            }

            break
        }

        Start-Sleep -Second 1
    }

    $startedEvent.Dispose()
    Remove-Item $scriptFile -Force -ErrorAction SilentlyContinue
}

function Complete-Wow64Dump {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [ValidateNotNull()]
        [System.Diagnostics.Process]$PS32Process,
        [Parameter(Mandatory, ValueFromPipelineByPropertyName)]
        [ValidateNotNull()]
        [System.Threading.EventWaitHandle]$WaitEvent,
        [Parameter(ValueFromPipelineByPropertyName)]
        [string]$StdOutPath,
        [Parameter(ValueFromPipelineByPropertyName)]
        [string]$StdErrPath,
        [switch]$ForceKill
    )

    if ($ForceKill) {
        Write-Log "Force killing 32bit PowerShell process (PID:$($PS32Process.Id))"

        try {
            $PS32Process.Kill()
        }
        catch {
            Write-Error -Message "Failed to kill 32bit PowerShell process (PID:$($PS32Process.Id)). $_" -Exception $_.Exception
        }
    }

    $null = $WaitEvent.Set()
    $PS32Process.WaitForExit()


    if ($StdOutPath -and (Test-Path $StdOutPath)) {
        Import-CliXml $StdOutPath
        Remove-Item $StdOutPath -Force -ErrorAction SilentlyContinue
    }

    if ($StdErrPath -and (Test-Path $StdErrPath)) {
        $errs = Import-CliXml $StdErrPath | Where-Object { $_.Exception }
        Remove-Item $StdErrPath -Force -ErrorAction SilentlyContinue

        foreach ($err in $errs) {
            Write-Error -Message $err
        }
    }

    $PS32Process.Dispose()
    $WaitEvent.Close()
}

function Save-HangDump {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        # Folder to save dump files
        [Parameter(Mandatory = $true, Position = 0)]
        [string]$Path,
        # Target process ID
        [Parameter(Mandatory = $true, Position = 1)]
        [ValidateRange(1, [int]::MaxValue)]
        [int]$ProcessId,
        [TimeSpan]$Timeout = [TimeSpan]::FromSeconds(5),
        [int]$DumpCount = 1,
        [Threading.CancellationToken]$CancellationToken,
        [TimeSpan]$DumpInterval = [TimeSpan]::FromSeconds(10),
        [switch]$SkipWow64Check
    )

    if (-not ($process = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue)) {
        Write-Error "Cannnot find a process with PID $ProcessId"
        return
    }

    $WM_NULL = 0
    $SMTO_ABORTIFHUNG = 2
    $savedDumpCount = 0
    $interval = [TimeSpan]::FromSeconds(1)
    $wow64Dump = $null

    # Keep monitoring until one of the following is met:
    # - Cancellation is requested
    # - The target process exits
    # - DumpCount is reached.
    try {
        while ($true) {
            if ($CancellationToken.IsCancellationRequested) {
                Write-Log "Cancel request acknowledged"
                return
            }

            if ($process.HasExited) {
                Write-Log "$($process.Name) (PID:$ProcessId) has exited"
                return
            }

            if (-not $process.Handle) {
                Write-Error "Cannot obtain the process handle of $($process.Name) (PID:$($process.Id))"
                return
            }

            # Need to get the process object every time since MainWindowHandle can change during the life time of a process.
            if ($proc = Get-Process -Id $ProcessId -ErrorAction SilentlyContinue) {
                $hWnd = $proc.MainWindowHandle
                $proc.Dispose()

                # During start up and shut down, MainWindowHandle can be 0.
                if ($hWnd -eq 0) {
                    Start-Sleep -Seconds $interval.TotalSeconds
                    continue
                }
            }
            else {
                Write-Error "Cannnot find a process with PID $ProcessId"
                return
            }

            # Check if WOW64 dump is needed.
            if (-not $SkipWow64Check -and -not $wow64Dump -and (Test-Wow64Process $process)) {
                Write-Log "The target process $($process.Name) (PID:$($process.Id)) is a WOW64 process. Preparing WOW64 dump"
                $wow64Dump = Start-Wow64Dump -Path $Path -ProcessId $process.Id
            }

            # > https://groups.google.com/g/microsoft.public.win32.programmer.kernel/c/b-r5qbLwUSA
            # > IsHungAppWindow is a private function used by User32 to determine things like whether SMTO_ABORTIFHUNG should abort or not, or whether it should give up on an application and force-paint its background because the app isn't painting. It is not for general use. (For example, it isn't supported on all Windows platforms)
            # > If you want to see if an app is hung, use SendMessageTimeout with SMTO_ABORTIFHUNG and the WM_NULL message.
            $result = [IntPtr]::Zero
            $ret = [Win32.User32]::SendMessageTimeoutW($hWnd, $WM_NULL, [IntPtr]::Zero, [IntPtr]::Zero, $SMTO_ABORTIFHUNG, $Timeout.TotalMilliseconds, [ref]$result)
            $unresponsive = $ret -eq 0

            if (-not $unresponsive) {
                Start-Sleep -Seconds $interval.TotalSeconds
                continue
            }

            # Hang detected. Save a dump file.
            Write-Log "SendMessageTimeoutW() detected a hang window with $($process.Name) (PID:$ProcessId, hWnd:$hWnd). $($savedDumpCount+1)/$DumpCount" -Category Warning

            if ($wow64Dump) {
                Write-Log "Signaling 32bit PowerShell process to write a dump file"
                $dumpResult = $wow64Dump | Complete-Wow64Dump
                $wow64Dump = $null
            }
            else {
                $dumpResult = Save-Dump -Path $Path -ProcessId $ProcessId -SkipWow64Check:$SkipWow64Check
            }

            if ($dumpResult) {
                $savedDumpCount++
                Write-Log "Dump file is saved as '$($dumpResult.DumpFile)'"
            }

            if ($savedDumpCount -ge $DumpCount) {
                Write-Log "Dump count reached $DumpCount. Exiting"
                return
            }

            Write-Log "Pausing $($DumpInterval.TotalSeconds) seconds (or until canceled via CancellationToken) before next hang check"

            if ($CancellationToken) {
                $null = $CancellationToken.WaitHandle.WaitOne($DumpInterval)
            }
            else {
                Start-Sleep -Seconds $DumpInterval.TotalSeconds
            }

            Write-Log "Resuming hang check"
        }
    }
    finally {
        if ($wow64Dump) {
            Write-Log "Killing pending WOW64 dump process"
            $null = $wow64Dump | Complete-Wow64Dump -ForceKill
        }

        if ($process) {
            $process.Dispose()
        }
    }
}

function Save-MSIPC {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        $Path,
        $User,
        # Copy the entire "MSIPC" folder
        [switch]$All
    )

    # MSIPC info is in %LOCALAPPDATA%\Microsoft\MSIPC
    if ($localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData') {
        $msipcPath = Join-Path $localAppdata 'Microsoft\MSIPC\'

        if (-not (Test-Path $msipcPath)) {
            Write-Error "Cannot find path '$msipcPath'"
            return
        }
    }
    else {
        return
    }

    $saveArgs = @{
        Path          = $msipcPath
        IncludeHidden = $true
        Destination   = $Path
        Recurse       = $true
    }

    if ($All) {
        $saveArgs.Exclude = '*.lock', '*.drm'
    }
    else {
        $saveArgs.Filter = '*.ipclog'
    }

    Save-Item @saveArgs
}

function Save-MIP {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path,
        $User
    )

    # MIP data is in %LOCALAPPDATA%\Microsoft\Outlook\MIPSDK\mip
    if ($localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData') {
        $mipPath = Join-Path $localAppdata 'Microsoft\Outlook\MIPSDK\mip'

        if (-not (Test-Path $mipPath)) {
            Write-Error "Cannot find path '$mipPath'"
            return
        }
    }
    else {
        return
    }

    $saveArgs = @{
        Path          = $mipPath
        Include       = 'AuthInfoStore.json', 'EngineInfoStore.json', 'EngineStore.json', 'mip.protection.json', 'TemplateStore.json'
        IncludeHidden = $true
        Destination   = $Path
        Recurse       = $true
    }

    Save-Item @saveArgs
}

<#
.SYNOPSIS
    Enable extended logging for MIP

.NOTES
    [HKEY_CURRENT_USER\SOFTWARE\Microsoft\Office\16.0\Common\DRM]
    "EnableExtendedLogging"=dword:00000001
#>
function Enable-DrmExtendedLogging {
    [CmdletBinding()]
    param (
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $keyPath = Join-Path $userRegRoot 'SOFTWARE\Microsoft\Office\16.0\Common\DRM'

    if (-not (Test-Path $keyPath)) {
        $null = New-Item -Path $keyPath -ErrorAction Stop
    }

    Set-ItemProperty $keyPath -Name 'EnableExtendedLogging' -Value 1 -Type DWord
}

function Disable-DrmExtendedLogging {
    [CmdletBinding()]
    param (
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    Remove-ItemProperty -Path (Join-Path $userRegRoot 'SOFTWARE\Microsoft\Office\16.0\Common\DRM') -Name 'EnableExtendedLogging' -ErrorAction SilentlyContinue
}

function Get-DRMConfig {
    [CmdletBinding()]
    param (
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        Write-Error "Cannot find user registry root for $User"
        return
    }

    $drmPath = Join-Path $userRegRoot 'SOFTWARE\Microsoft\Office\16.0\Common\DRM'

    & {
        $drmPath
        $drmPath | ConvertTo-PolicyPath
    } `
    | Get-ItemProperty -ErrorAction SilentlyContinue `
    | Split-ItemProperty
}

<#
.SYNOPSIS
    Save Outlook policy nudge files
#>
function Save-PolicyNudge {
    [CmdletBinding(PositionalBinding = $false)]
    param (
        [Parameter(Mandatory = $true)]
        # Destination folder path to save to
        [string]$Path,
        [string]$User
    )

    # Get the path to %LOCALAPPDATA%\Microsoft\Outlook.
    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        Write-Error "Cannot find LocalAppData folder for User $User"
        return
    }

    $sourcePath = Join-Path $localAppdata -ChildPath 'Microsoft\Outlook\'
    $fileNameFilter = 'PolicyNudge*'

    Save-Item -Path $sourcePath -Destination $Path -Filter $fileNameFilter
}


<#
.SYNOPSIS
    Save $env:LOCALAPPDATA\Microsoft\Office\CLP
#>
function Save-CLP {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        # Destination folder path to save to
        [string]$Path,
        [string]$User
    )

    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        Write-Error "Cannot find LocalAppData folder for User $User"
        return
    }

    $sourcePath = Join-Path $localAppdata -ChildPath 'Microsoft\Office\CLP'

    if (-not (Test-Path $sourcePath)) {
        Write-Log "Cannot find $sourcePath"
        return
    }

    Save-Item -Path $sourcePath -Destination $Path -Recurse
}

function Save-DLP {
    [CmdletBinding(PositionalBinding = $false)]
    param (
        [Parameter(Mandatory = $true)]
        # Destination folder path to save to
        [string]$Path,
        [string]$User
    )

    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        Write-Error "Cannot find LocalAppData folder for User $User"
        return
    }

    $sourcePath = Join-Path $localAppdata -ChildPath 'Microsoft\Office\DLP'

    if (-not (Test-Path $sourcePath)) {
        Write-Log "Cannot find $sourcePath"
        return
    }

    Save-Item -Path $sourcePath -Destination $Path -Recurse
}

<#
.SYNOPSIS
This function returns an instance of Microsoft.Identity.Client.LogCallback delegate which calls the given scriptblock when LogCallback is invoked.
#>
function New-LogCallback {
    [CmdletBinding()]
    param (
        # Scriptblock to be called when MSAL invokes LogCallback
        [Parameter(Mandatory = $true)]
        [scriptblock]$Callback,

        # Remaining arguments to be passd to Callback scriptblock via $Event.MessageData
        [Parameter(ValueFromRemainingArguments = $true)]
        [object[]]$ArgumentList
    )

    # Class that exposes an event of type Microsoft.Identity.Client.LogCallback that Register-ObjectEvent can register to.
    $LogCallbackProxyType = @"
        using System;
        using System.Threading;
        using Microsoft.Identity.Client;

        public sealed class LogCallbackProxy
        {
            // This is the exposed event. The sole purpose is for Register-ObjectEvent to hook to.
            public event LogCallback Logging;

            // This is the LogCallback delegate instance.
            public LogCallback Callback
            {
                get { return new LogCallback(OnLogging); }
            }

            // Raise the event
            private void OnLogging(LogLevel level, string message, bool containsPii)
            {
                LogCallback temp = Volatile.Read(ref Logging);
                if (temp != null) {
                    temp(level, message, containsPii);
                }
            }
        }
"@

    if (-not ("LogCallbackProxy" -as [type])) {
        Add-Type $LogCallbackProxyType -ReferencedAssemblies (Join-Path (Split-Path $PSCommandPath) 'modules\Microsoft.Identity.Client.dll')
    }

    $proxy = New-Object LogCallbackProxy
    $null = Register-ObjectEvent -InputObject $proxy -EventName Logging -Action $Callback -MessageData $ArgumentList

    $proxy.Callback
}

<#
.SYNOPSIS
Obtains a modern auth token (maybe from a cached one if available).

.NOTES
You need the following MSAL.NET modules under "modules" sub folder:

 [MSAL.NET](https://www.nuget.org/packages/Microsoft.Identity.Client)
 [MSAL.NET Extensions](https://www.nuget.org/packages/Microsoft.Identity.Client.Extensions.Msal/)

 Folder structure should look like this:

    SomeFolder
    |  OutlookTrace.psm1
    |
    |- modules
          Microsoft.Identity.Client.dll
          Microsoft.Identity.Client.Extensions.Msal.dll

Note about proxy:
MSAL.NET uses System.Net.Http.HttpClient when calling RequestBase.ResolveAuthorityEndpointsAsync(), which reaches "/common/discovery/instance?api-version=1.1&authorization_endpoint=https%3A%2F%2Flogin.microsoftonline.com%2Fcommon%2Foauth2%2Fv2.0%2Fauthorize".
(And this data is cached by Microsoft.Identity.Client.Instance.Discovery.NetworkCacheMetadataProvider in memory. And it won't be fetched next time).
And it also uses System.Windows.Forms.WebBrowser-derived class (named "CustomWebBrowser") when calling InteractiveRequest.GetTokenResponseAsync() to reach "authorize" endpoint
e.g. "/common/oauth2/v2.0/authorize?scope=openid+profile+offline_access&response_type=code&client_id=d3590ed6-52b3-4102-aeff-aad2292ab01d&redirect_uri=https%3A%2F%2Flogin.microsoftonline.com%2Fcommon%2Foauth2%2Fnativeclient...
I can provide the builder's WithHttpClientFactory() with a IMsalHttpClientFactory of a HttpClient with a specific proxy. However I don't think I can do the same for the CustomWebBrowser.
Thus, in order to use a consistent proxy, it's best to configure the user's default proxy in WinInet.

.LINK
[AzureAD/microsoft-authentication-library-for-dotnet](https://github.com/AzureAD/microsoft-authentication-library-for-dotnet)
[AzureAD/microsoft-authentication-extensions-for-dotnet](https://github.com/AzureAD/microsoft-authentication-extensions-for-dotnet)

#>
function Get-Token {
    [CmdletBinding()]
    param(
        # Client ID (Application ID) of the registered application.
        [Parameter(Mandatory = $true)]
        [string]$ClientId,

        # Tenant ID. By default, it uses '/common' endpoint for multi-tenant app. For a single-tenant app, specify the tenant name or GUID (e.g. "contoso.com", "contoso.onmicrosoft.com", "333b3ed5-0ac4-4e75-a1cd-db9e8f593ff3")
        [string]$TenantId = 'common',

        # Array of scopes to request.  By default, "openid", "profile", and "offline_access" are included.
        [string[]]$Scopes,

        # Refirect URI for the application. When this is not given, "https://login.microsoftonline.com/common/oauth2/nativeclient" will be used.
        # Make sure to use the same URI as the one registered for the application.
        [string]$RedirectUri,

        # Clear the cached token and force to get a new token.
        [switch]$ClearCache,

        # Enable MSAL logging. Log file will be msal.log under the script folder.
        [switch]$EnableLogging
    )

    # Need MSAL.NET DLL under modules
    # https://github.com/AzureAD/microsoft-authentication-library-for-dotnet
    # [MSAL.NET](https://www.nuget.org/packages/Microsoft.Identity.Client)
    if (-not ('Microsoft.Identity.Client.AuthenticationResult' -as [type])) {
        try {
            Add-Type -Path (Join-Path (Split-Path $PSCommandPath) 'modules\Microsoft.Identity.Client.dll')
        }
        catch {
            Write-Error -ErrorRecord $_
            return
        }
    }

    # [MSAL.NET Extensions](https://www.nuget.org/packages/Microsoft.Identity.Client.Extensions.Msal/)
    if (-not ('Microsoft.Identity.Client.Extensions.Msal.MsalCacheHelper' -as [type])) {
        try {
            Add-Type -Path (Join-Path (Split-Path $PSCommandPath) 'modules\Microsoft.Identity.Client.Extensions.Msal.dll')
        }
        catch {
            Write-Error -ErrorRecord $_
            return
        }
    }

    # Configure & create a PublicClientApplication
    $builder = [Microsoft.Identity.Client.PublicClientApplicationBuilder]::Create($ClientId).WithAuthority((New-Object System.Uri "https://login.microsoftonline.com/$TenantId/"), <#validateAuthority#> $false)

    if ($RedirectUri) {
        $null = $builder.WithRedirectUri($RedirectUri)
    }
    else {
        # WithDefaultRedirectUri() makes the redirect_uri "https://login.microsoftonline.com/common/oauth2/nativeclient".
        # Without it, redirect_uri would be "urn:ietf:wg:oauth:2.0:oob".
        $null = $builder.WithDefaultRedirectUri()
    }

    $writer = $null

    if ($EnableLogging) {
        $logFile = Join-Path (Split-Path $PSCommandPath) 'msal.log'
        [IO.StreamWriter]$writer = [IO.File]::AppendText($logFile)
        Write-Verbose "MSAL Logging is enabled. Log file:$logFile"

        # Add a CSV header line
        $writer.WriteLine("datetime,level,containsPii,message");

        $null = $builder.WithLogging(
            # Microsoft.Identity.Client.LogCallback
            (New-LogCallback {
                param([Microsoft.Identity.Client.LogLevel]$level, [string]$message, [bool]$containsPii)
                $writer = $Event.MessageData[0]
                $writer.WriteLine("$((Get-Date).ToString('o')),$level,$containsPii,`"$message`"")
            } -ArgumentList $writer),
            [Microsoft.Identity.Client.LogLevel]::Verbose,
            $true, # enablePiiLogging
            $false # enableDefaultPla`tformLogging
        )
    }

    $publicClient = $builder.Build()

    # Configure caching
    $cacheFileName = "msalcache.bin"
    $cacheDir = Split-Path $PSCommandPath
    $storagePropertiesBuilder = New-Object Microsoft.Identity.Client.Extensions.Msal.StorageCreationPropertiesBuilder($cacheFileName, $cacheDir, $ClientId)
    $storageProperties = $storagePropertiesBuilder.Build()
    $cacheHelper = [Microsoft.Identity.Client.Extensions.Msal.MsalCacheHelper]::CreateAsync($storageProperties).GetAwaiter().GetResult()
    $cacheHelper.RegisterCache($publicClient.UserTokenCache)

    if ($ClearCache) {
        $cacheHelper.Clear()
    }

    # Get an account
    $firstAccount = $publicClient.GetAccountsAsync().GetAwaiter().GetResult() | Select-Object -First 1

    # By default, MSAL asks for scopes:openid, profile, and offline_access.
    try {
        $publicClient.AcquireTokenSilent($Scopes, $firstAccount).ExecuteAsync().GetAwaiter().GetResult()
    }
    catch [Microsoft.Identity.Client.MsalUiRequiredException] {
        try {
            $publicClient.AcquireTokenInteractive($Scopes).ExecuteAsync().GetAwaiter().GetResult()
        }
        catch {
            Write-Error -ErrorRecord $_
        }
    }
    catch {
        Write-Error -ErrorRecord $_
    }
    finally {
        if ($writer) {
            $writer.Dispose()
        }
    }
}

<#
.SYNOPSIS
This function makes an Autodiscover request.
#>
function Test-Autodiscover {
    [CmdletBinding(DefaultParameterSetName = 'LegacyAuth')]
    param(
        # Server to send an Autodiscover request. For Exchange Online, use 'outlook.office365.com'
        # When not specified, "autodiscover.{SMTP domain}" will be tried.
        [string]$Server,

        # Target Email address for Autodiscover
        [Parameter(Mandatory = $true)]
        [string]$EmailAddress,

        # Legacy auth credential.
        [Parameter(ParameterSetName = 'LegacyAuth', Mandatory = $true)]
        [System.Management.Automation.PSCredential]
        $Credential,

        # Modern auth access token.
        # To mock an Office client, use ClientId 'd3590ed6-52b3-4102-aeff-aad2292ab01c' and Scope 'https://outlook.office.com/.default'
        # e.g. Get-Token -ClientId 'd3590ed6-52b3-4102-aeff-aad2292ab01c' -Scopes 'https://outlook.office.com/.default' -RedirectUri 'urn:ietf:wg:oauth:2.0:oob'
        [Parameter(ParameterSetName = 'ModernAuth', Mandatory = $true)]
        [string]$Token,

        # Proxy Server
        # e.g. "http://myproxy:8080"
        [string]$Proxy,

        # Skip adding "X-MapiHttpCapability: 1" to the header
        [switch]$SkipMapiHttpCapability,

        # Force Basic auth
        [switch]$ForceBasicAuth,

        # X-AnchorMailbox header value. If this parameter value is missing, $EmailAddress is used.
        # To explicitly turn off X-AnchorMailbox header, specify $null for this parameter.
        [string]$XAnchorMailbox
    )

    $body = @"
<?xml version="1.0" encoding="utf-8"?>
<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/requestschema/2006">
    <Request>
    <EMailAddress></EMailAddress>
    <AcceptableResponseSchema>http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a</AcceptableResponseSchema>
    </Request>
</Autodiscover>
"@

    # To prevent XML Injection, use XmlDocument instead of concatenating EmailAddress
    $xml = New-Object System.Xml.XmlDocument
    $xml.LoadXml($body)
    $xml.Autodiscover.Request.EMailAddress = $EmailAddress

    $mailDomain = $EmailAddress.Substring($EmailAddress.IndexOf("@") + 1)

    # These are the URL to try (+ redirect URLs).
    # Note that the urls are tried in the reverse order because this is a stack.
    $urls = New-Object System.Collections.Generic.Stack[string](, [string[]]@(
            "http://autodiscover.$mailDomain/autodiscover/autodiscover.xml"
            "https://autodiscover.$mailDomain/autodiscover/autodiscover.xml"
            "https://$Server/autodiscover/autodiscover.xml"
        ))

    $step = 1

    while ($urls.Count -gt 0) {
        $url = $urls.Pop()

        # Check if URL is valid (it could be invalid if $Server is not provided).
        $uri = $null
        if (-not [Uri]::TryCreate($url, [UriKind]::Absolute, [ref]$uri)) {
            Write-Log "Skipping $url because it's invalid"
            continue
        }

        # Arguments for Invoke-WebRequest paramters
        if ($uri.Scheme -eq 'https') {
            $arguments = @{
                Method          = 'POST'
                Uri             = $uri
                Headers         = @{'Content-Type' = 'text/xml' }
                Body            = $xml.OuterXml
                UseBasicParsing = $true
            }

            switch -Wildcard ($PSCmdlet.ParameterSetName) {
                'LegacyAuth' {
                    Write-Verbose "Credential is provided. Use it for legacy auth"

                    if ($ForceBasicAuth) {
                        $base64Cred = [System.Convert]::ToBase64String([System.Text.Encoding]::UTF8.GetBytes("$($Credential.UserName):$($Credential.GetNetworkCredential().Password)"))
                        $arguments['Headers'].Add('Authorization', "Basic $base64Cred")
                    }
                    else {
                        $arguments['Credential'] = $Credential
                    }
                    break
                }

                'ModernAuth' {
                    Write-Verbose "Token is provided. Use it for modern auth"
                    $arguments['Headers'].Add('Authorization', "Bearer $Token")
                    break
                }
            }

            if (-not $SkipMapiHttpCapability) {
                $arguments['Headers'].Add('X-MapiHttpCapability', '1')
            }

            # Add X-AnchorMailbox unless XAnchorMailbox param is explicitly given a null
            # By default, use EmailAddress as X-AnchorMailbox.
            if ($PSBoundParameters.ContainsKey('XAnchorMailbox')) {
                if ($XAnchorMailbox) {
                    $arguments['Headers'].Add('X-AnchorMailbox', $XAnchorMailbox)
                }
            }
            else {
                $arguments['Headers'].Add('X-AnchorMailbox', $EmailAddress)
            }
        }
        else {
            $arguments = @{
                Method             = 'GET'
                Uri                = $uri
                MaximumRedirection = 0 # Just get 302 and don't follow the redirect.
                UseBasicParsing    = $true
            }
        }

        if ($Proxy) {
            $arguments['Proxy'] = $Proxy
        }

        # Make a web request.
        Write-Log "Trying $($arguments.Method) $($arguments.Uri)"
        $result = $null
        $err = $($result = Invoke-WebRequest @arguments) 2>&1

        # Check result
        if ($result.StatusCode -eq 200) {
            [PSCustomObject]@{
                Step    = $step++
                URI     = $uri
                Success = $true
                Result  = $result
            }
            return
        }
        elseif ($uri.Scheme -eq 'http' -and $result.StatusCode -eq 302) {
            # See if we got 302 with Location header
            $redirectUrl = $null
            if ($result.StatusCode -eq 302) {
                $redirectUrl = $result.Headers['Location']
            }

            if ($redirectUrl) {
                $result | Add-Member -MemberType ScriptMethod -Name 'ToString' -Force -Value { "Received a redirect URL $($this.Headers['Location'])" }

                [PSCustomObject]@{
                    Step    = $step++
                    URI     = $uri
                    Success = $true
                    Result  = $result
                }

                # Try the given redirect uri next
                Write-Log "Received a redirect URL:$redirectUrl"
                $urls.Push($redirectUrl)
            }
            else {
                [PSCustomObject]@{
                    Step    = $step++
                    URI     = $uri
                    Success = $false
                    Result  = $err
                }
            }
        }
        else {
            [PSCustomObject]@{
                Step    = $step++
                URI     = $uri
                Success = $false
                Result  = $err
            }
        }
    }
}

<#
.SYNOPSIS
Convert a ProgID to CLSID
#>
function ConvertTo-CLSID {
    [CmdletBinding()]
    param(
        [parameter(Mandatory = $true)]
        [string]$ProgId,
        [string]$User
    )

    [Guid]$CLSID = [Guid]::Empty
    [uint32]$hr = [Win32.Ole32]::CLSIDFromProgID($ProgId, [ref]$CLSID)
    $path = $null

    if ($hr -ne [Win32.Error]::S_OK) {
        $userRegRoot = Get-UserRegistryRoot -User $User

        if (-not $userRegRoot) {
            return
        }

        $locations = @(
            # ClickToRun Registry & the user's Classes
            "Registry::HKLM\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Classes\"
            Join-Path $userRegRoot "SOFTWARE\Classes\"
        )

        foreach ($loc in $locations) {
            $clsidProp = Get-ItemProperty (Join-Path $loc "$ProgId\CLSID") -ErrorAction SilentlyContinue

            if (-not $clsidProp) {
                # See if CurVer key is available
                if ($curVerProp = Get-ItemProperty (Join-Path $loc "$ProgId\CurVer") -ErrorAction SilentlyContinue) {
                    $curProgId = $curVerProp.'(default)'
                    $clsidProp = Get-ItemProperty (Join-Path $loc "$curProgId\CLSID") -ErrorAction SilentlyContinue
                }
            }

            if ($clsidProp) {
                $CLSID = $clsidProp.'(default)'
                $path = $clsidProp | Convert-Path -ErrorAction SilentlyContinue
                break
            }
        }

        if ($CLSID -eq [Guid]::Empty) {
            Write-Error -Message $("CLSIDFromProgID for `"$ProgId`" failed with 0x{0:x}. Also, it was not found in the ClickToRun & user registry" -f $hr)
            return
        }
    }

    # CLSID found. Get its string representation.
    [IntPtr]$pClsIdString = [IntPtr]::Zero
    $hr = [Win32.Ole32]::StringFromCLSID($CLSID, [ref]$pCLSIDString)

    if ($hr -eq [Win32.Error]::S_OK -and $pCLSIDString) {
        $CLSIDString = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($pCLSIDString)
        [System.Runtime.InteropServices.Marshal]::FreeCoTaskMem($pCLSIDString)
        $pCLSIDString = [IntPtr]::Zero
    }

    [PSCustomObject]@{
        GUID   = $CLSID
        String = $CLSIDString
        Path   = $path # Where CLSID is found. null indicates it's found by CLSIDFromProgID API
    }
}

<#
.SYNOPSIS
Get Outlook's COM addins
#>
function Get-OutlookAddin {
    [CmdletBinding()]
    param(
        # User name or SID
        [string]$User
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo

    # Depending on the arch type of Outlook/MAPI, change CLSID search paths order. If it is x86, search Wow6432 first.
    # The order of keys matters here for performance.
    # Checking sub key of HKEY_CLASSES_ROOT\CLSID\ & HKEY_CLASSES_ROOT\WOW6432Node\CLSID\ is quite slow when the path does not exist (> 100 ms). Thus they are checked later.
    $arch = $officeInfo.Architecture

    $clsIdSearchPaths = @(
        if ($arch -eq 'x86') {
            'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Classes\Wow6432Node\CLSID'
            'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Classes\CLSID\'
            'Registry::HKEY_CLASSES_ROOT\WOW6432Node\CLSID\'
            'Registry::HKEY_CLASSES_ROOT\CLSID\'
        }
        else {
            # Must be x64
            'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Classes\CLSID\'
            'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Classes\Wow6432Node\CLSID'
            'Registry::HKEY_CLASSES_ROOT\CLSID\'
            'Registry::HKEY_CLASSES_ROOT\WOW6432Node\CLSID\'
        })

    $LoadBehavior = @{
        0  = 'None'
        1  = 'NoneLoaded'
        2  = 'StartupUnloaded'
        3  = 'Startup'
        8  = 'LoadOnDemandUnloaded'
        9  = 'LoadOnDemand'
        16 = 'LoadAtNextStartupOnly'
    }

    @(
        'Registry::HKLM\SOFTWARE\Microsoft\Office\Outlook\Addins'
        'Registry::HKLM\SOFTWARE\WOW6432Node\Microsoft\Office\Outlook\Addins'
        'Registry::HKLM\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\Office\Outlook\Addins'
        'Registry::HKLM\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Wow6432Node\Microsoft\Office\Outlook\AddIns'
        Join-Path $userRegRoot 'Software\Microsoft\Office\Outlook\Addins'
    ) | Get-ChildItem -ErrorAction SilentlyContinue | & {
        param([Parameter(ValueFromPipeline)]$addin)
        begin { $cache = @{} }
        process {
            try {
                $props = [ordered]@{
                    ProgId       = $addin.PSChildName
                    CLSID        = $null
                    # ToDo:text might get garbled in DBCS environment.
                    FriendlyName = $addin.GetValue('FriendlyName')
                    Description  = $addin.GetValue('Description')
                    Location     = $null
                    Path         = $addin.Name
                }

                # First check LoadBehavior and if it's missing, ignore this entry
                $loadBehaviorValue = $addin.GetValue('LoadBehavior')

                if ($loadBehaviorValue) {
                    $props.LoadBehavior = $LoadBehavior[$loadBehaviorValue]
                }
                else {
                    Write-Log "Skipping $($props.ProgId) because its LoadBehavior is null"
                    return
                }

                if ($cache.ContainsKey($props.ProgId)) {
                    Write-Log "Skipping $($props.ProgId) because it's already found"
                    return
                }
                else {
                    $cache.Add($props.ProgId, $null)
                }

                # Try to get CLSID.
                $clsidErr = $($clsid = ConvertTo-CLSID $props.ProgId -User $User -ErrorAction Continue) 2>&1

                if ($clsid) {
                    $props.CLSID = $clsid.String

                    if ($clsid.Path) {
                        Write-Log "CLSID of $($props.ProgId) is found at $($clsid.Path)"
                    }

                    # e.g. "...\CLSID\{C15AC6D0-15EE-49B3-9B2A-948320426B88}\InprocServer32"
                    # Check InprocServer32, LocalServer32, RemoteServer32
                    $null = & { 'InprocServer32'; 'LocalServer32'; 'RemoteServer32' } `
                    | & {
                        param([Parameter(ValueFromPipeline)]$comServerType)
                        process {
                            $clsIdSearchPaths | Join-Path -ChildPath $props.CLSID | Join-Path -ChildPath $comServerType
                        }
                    } `
                    | Get-ItemProperty -ErrorAction SilentlyContinue `
                    | & {
                        param([Parameter(ValueFromPipeline)]$comSpec)
                        process {
                            $props.Location = $comSpec.'(default)'
                            $props.ThreadingModel = $comSpec.ThreadingModel
                            $props.CodeBase = $comSpec.CodeBase
                            # Stop the pipeline
                            $true
                        }
                    } `
                    | Select-Object -First 1
                }
                elseif ($manifest = $addin.GetValue('Manifest')) {
                    # A managed addin does not have CLSID. Check "Manifest" instead.
                    $props.Location = $manifest
                    Write-Log "Manifest is found for $($props.ProgId). This is a VSTO addin"
                }
                else {
                    # If both CLSID & Manifest are missing, ignore this entry.
                    $clsidErr | Write-Log -Category Warning
                    return
                }

                [PSCustomObject]$props
            }
            finally {
                $addin.Close()
            }
        }
    } | Sort-Object -Property 'ProgId'
}

function Get-ClickToRunConfiguration {
    [CmdletBinding()]
    param()

    Get-ItemProperty Registry::HKLM\SOFTWARE\Microsoft\Office\ClickToRun\Configuration
}

function Get-WebView2 {
    [CmdletBinding(PositionalBinding = $false)]
    param (
        [Parameter(Position = 0)]
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    # See https://docs.microsoft.com/en-us/microsoft-edge/webview2/concepts/distribution
    & {
        'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}'
        'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}'
        Join-Path $userRegRoot 'Software\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}'
    } | Get-ItemProperty -ErrorAction SilentlyContinue
}

function Get-DeviceJoinStatus {
    [CmdletBinding()]
    param()

    $dsregcmd = 'dsregcmd.exe'

    if (Get-Command $dsregcmd -ErrorAction SilentlyContinue) {
        & $dsregcmd /status
    }
    else {
        Write-Log "$dsregcmd is not available"
    }
}

<#
This function just starts C:\Windows\System32\gatherNetworkInfo.vbs and returns a process
#>
function Start-GatherNetworkInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item -ItemType Directory -Path $Path -ErrorAction Stop
    }

    Invoke-Command {
        $ErrorActionPreference = 'Continue'
        Start-Process cscript.exe -ArgumentList "C:\windows\system32\gatherNetworkInfo.vbs" -WorkingDirectory $Path -PassThru
    }
}

function Stop-GatherNetworkInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Process,
        [TimeSpan]$Timeout
    )

    Write-Log "Waiting for gatherNetworkInfo.vbs to finish $(if ($Timeout) {"with timeout $Timeout"})"
    if ($null -eq $Timeout) {
        $completed = $process.WaitForExit()
    }
    else {
        $completed = $process.WaitForExit($Timeout.TotalMilliseconds)
    }

    if (-not $completed) {
        Write-Log "gatherNetworkInfo reached timeout $Timeout"
        $process.Kill()
    }

    $process.Dispose()
}

function Start-PerfTrace {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [string]$FileName = "Perf_$(Get-DateTimeString)",
        [ValidateRange(1, [int]::MaxValue)]
        [int]$IntervalSecond = 1,
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MaxFileSizeMB = 1024,
        [ValidateSet('NewFile', 'Circular')]
        [string]$LogFileMode = 'NewFile'
    )

    if (-not (Test-Path -LiteralPath $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }
    $Path = Convert-Path -LiteralPath $Path

    $counters = @(
        '\LogicalDisk(*)\*'
        '\Memory\*'
        '\Network Interface(*)\*'
        '\Paging File(*)\*'
        '\PhysicalDisk(*)\*'
        '\Process(*)\*'
        '\Processor Information(*)\*'
        '\Processor(*)\*'
        '\TCPv4\*'
        '\TCPv6\*'
        '\System\Processor Queue Length'
    )

    $configFile = Join-Path $Path "perf.config"
    # Note:Encoding must be Ascii here ('utf8' will write as UTF-8 with BOM, which does not work for logman)
    Set-Content -LiteralPath $configFile -Value $counters -Encoding Ascii

    $filePath = Join-Path $Path $FileName
    Write-Log "Staring PerfCounter. Mode:$LogFileMode, IntervalSecond:$IntervalSecond, MaxFileSizeMB:$MaxFileSizeMB, FilePath:$filePath"

    switch ($LogFileMode) {
        'NewFile' {
            $stdout = & logman.exe create counter -n 'PerfCounter' -cf $configFile -si $IntervalSecond -max $MaxFileSizeMB -o $filePath -ow --v -f 'bin' -cnf 0
            break
        }

        'Circular' {
            $stdout = & logman.exe create counter -n 'PerfCounter' -cf $configFile -si $IntervalSecond -max $MaxFileSizeMB -o $filePath -ow --v -f 'bincirc' # -cnf 0
            break
        }
    }

    if ($LASTEXITCODE -ne 0) {
        Write-Error "logman failed with 0x$('{0:x}' -f $LASTEXITCODE). $stdout"
        return
    }

    $stdout = & logman.exe start 'PerfCounter'

    if ($LASTEXITCODE -ne 0) {
        Write-Error "logman failed with 0x$('{0:x}' -f $LASTEXITCODE). $stdout"
    }
}

function Stop-PerfTrace {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [string]$DataCollectorSetName = 'PerfCounter'
    )

    $stdout = & logman query $DataCollectorSetName
    if ($LASTEXITCODE -ne 0) {
        Write-Error "logman query $DataCollectorSetName failed with 0x$('{0:x}' -f $LASTEXITCODE). $stdout"
        return
    }

    Write-Log "Stopping $DataCollectorSetName"
    $stdout = & logman.exe stop $DataCollectorSetName
    $stdout = & logman.exe delete $DataCollectorSetName

    if ($LASTEXITCODE -ne 0) {
        Write-Error "logman failed with 0x$('{0:x}' -f $LASTEXITCODE). $stdout"
        return
    }
}

<#
Get processes and its user (only for Outlook.exe & Fiddler*).
PowerShell 4's Get-Process has -IncludeUserName, but I'm using WMI here for now.
#>
function Save-Process {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        $Path,
        # Name of process whose owner info is also saved.
        [string[]]$Name
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item -ItemType Directory -Path $Path -ErrorAction Stop
    }

    $outFileName = "Win32_Process_$(Get-DateTimeString).xml"

    Get-CimInstance Win32_Process | & {
        param([Parameter(ValueFromPipeline)]$win32Process)
        process {
            $processName = [IO.Path]::GetFileNameWithoutExtension($win32Process.ProcessName)

            # For processes specified in Name parameter, save its Owner & Environment Variables.
            if ($Name | Where-Object { $processName -like $_ } | Select-Object -First 1) {
                try {
                    # GetOwner() could fail if the process has exited. Not likely, but be defensive here.
                    $owner = Invoke-CimMethod -InputObject $win32Process -MethodName GetOwner
                    $win32Process | Add-Member -MemberType NoteProperty -Name 'User' -Value "$($owner.Domain)\$($owner.User)"

                    $ownerSid = Invoke-CimMethod -InputObject $win32Process -MethodName GetOwnerSid | Select-Object -ExpandProperty Sid
                    $win32Process | Add-Member -MemberType NoteProperty -Name 'UserSid' -Value $ownerSid

                    # Add Environment variables
                    if ($proc = Get-Process -Id $win32Process.ProcessId -ErrorAction SilentlyContinue) {
                        $win32Process | Add-Member -MemberType NoteProperty -Name 'EnvironmentVariables' -Value $proc.StartInfo.EnvironmentVariables
                        $proc.Dispose()
                    }
                }
                catch {
                    # Ignore
                    Write-Error -ErrorRecord $_
                }
            }

            $win32Process
            $win32Process.Dispose()
        }
    } | Export-Clixml -Path (Join-Path $Path $outFileName)

    Write-Log "Win32_Process saved as $outFileName"
}

<#
.SYNOPSIS
    Helper function to get a hash code of a Process (*), based on ProcessId & CreationDate.
    * Process can be either System.Diagnostics.Process or WIN32_PROCESS CimClass instance.

    Note: Be careful when passing a System.Diagnostics.Process because its StartTime might cause "Access is denied" if running without Debug Privilege
#>
function Get-ProcessHash {
    [OutputType([Int32])]
    param(
        [Parameter(ValueFromPipelineByPropertyName)]
        [Alias('ProcessId')]
        [int]$Id,
        [Parameter(ValueFromPipelineByPropertyName)]
        [Alias('CreationDate')]
        [DateTime]$StartTime
    )

    process {
        Get-CombinedHash $Id.GetHashCode(), $StartTime.GetHashCode()
    }
}

<#
.SYNOPSIS
    Helper function to combine hash values

.NOTES
    It'd be nice to be able to use HashCode.Combine(), but that's only available for .NET Core.
    The current implementation is from boost::hash_combine():
    https://www.boost.org/doc/libs/1_55_0/doc/html/hash/reference.html#boost.hash_combine
#>
function Get-CombinedHash {
    [OutputType([Int32])]
    [CmdletBinding()]
    param(
        [int[]]$HashValues
    )

    [UInt32]$hash = 0

    # The Golden Ratio (i.e. ([Math]::sqrt(5) - 1) / 2 * [Math]::Pow(2, 32)).
    # Suffix "L" for long. Avoid conversion to Double.
    [UInt64]$random = 0x9e3779b9L

    foreach ($val in $HashValues) {
        $hash = $hash -bxor ($val + $random + ($hash -shl 6) + ($hash -shr 2)) % 0x100000000
    }

    ConvertTo-Int32 $hash
}

<#
.SYNOPSIS
    Reinterpret Int32 to UInt32.
    Note that [Convert]::ToUInt32() does not work in general because it throws an OverflowException when the input is a negative value.
#>

function ConvertTo-UInt32 {
    [OutputType([UInt32])]
    param(
        [int]$i
    )

    [UInt32]$u = $i -band 0x7fffffff

    if ($i -band 0x80000000) {
        $u = $u -bor 0x80000000
    }

    $u
}

<#
.SYNOPSIS
    Reinterpret UInt32 to Int32.
    Note that [Convert]::Int32() does not work in general because it throws an OverflowException when the input is larger than [int]::MaxValue.
#>
function ConvertTo-Int32 {
    [OutputType([Int32])]
    param(
        [UInt32]$u
    )

    [int]$i = $u -band 0x7fffffff

    if ($u -band 0x80000000) {
        $i = $i -bor 0x80000000
    }

    $i
}

<#
.SYNOPSIS
    Start enumerating processes
.DESCRIPTION
    This command starts enumerating Win32 processes until canceled via a CancellationToken, and it repeats with the given interval.
    For processes whose name matches the NamePattern parameter, their User and Environment Variables are also retrieved.
#>
function Start-ProcessCapture {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true)]
        # Folder path to save process list
        [string]$Path,
        [Parameter(Mandatory = $true)]
        # Regex Pattern of process names to fetch details
        [string]$NamePattern,
        [System.Threading.CancellationToken]$CancellationToken,
        [TimeSpan]$Interval = [TimeSpan]::FromSeconds(1),
        [System.Threading.EventWaitHandle]$StartedEvent,
        # This is just for testing
        [Switch]$EnablePerfCheck
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    # This is an optimization. Get-Process's IncludeUserName is faster than Win32_Process CimClass's GetOwnerSid method (although Win32_Process's GetOwner(Sid) works without Debug Privilege)
    $useIncludeUserName = (Get-Command Get-Process).Parameters.ContainsKey('IncludeUserName') -and (Test-DebugPrivilege)
    Write-Log "useIncludeUserName:$useIncludeUserName"

    $runAsAdmin = Test-RunAsAdministrator

    # HashTable of final objects to be returned (Using a HashTable is much faster than Where-Object)
    $win32ProcTable = @{}

    # HashTable for System.Diagnostics.Process
    $procTable = @{}

    # If StartedEvent is given, signal after the first iteration.
    $needSignal = $null -ne $StartedEvent

    while ($true) {
        $start = Get-Timestamp

        Get-CimInstance Win32_Process | & {
            param ([Parameter(ValueFromPipeline)]$win32Process)
            process {
                try {
                    # Don't use GetHashCode() because it changes for the same process in each iteration.
                    $key = $win32Process | Get-ProcessHash

                    if ($win32ProcTable.ContainsKey($key)) {
                        # Very rare, but cache collision could occur.
                        $cache = $win32ProcTable[$key]

                        if ($cache.Id -eq $win32Process.ProcessId -and $cache.StartTime -eq $win32Process.CreationDate) {
                            return
                        }
                    }

                    $obj = [ordered]@{
                        Name                 = $win32Process.Name
                        Id                   = $win32Process.ProcessId
                        Path                 = $win32Process.Path
                        CommandLine          = $win32Process.CommandLine
                        ParentProcessId      = $win32Process.ParentProcessId
                        StartTime            = $win32Process.CreationDate
                        ExitTime             = $null
                        Elevated             = $null
                        User                 = $null
                        EnvironmentVariables = $null
                    }

                    if ($useIncludeUserName) {
                        $proc = Get-Process -Id $win32Process.ProcessId -IncludeUserName -ErrorAction SilentlyContinue
                    }
                    else {
                        $proc = Get-Process -Id $win32Process.ProcessId -ErrorAction SilentlyContinue
                    }

                    if ($proc) {
                        $procTable.Add($key, $proc)
                        $obj.User = $proc.UserName

                        # To get ExitTime later, touch Handle property
                        $null = $proc.Handle
                    }

                    # Check if process is elevated, except for "System Idle Process" (PID 0) and "System" (PID 4)
                    if ($win32Process.ProcessId -gt 4) {
                        try {
                            $err = $($obj.Elevated = Test-ProcessElevated $win32Process.ProcessId) 2>&1 | Select-Object -First 1
                        }
                        catch {
                            $err = $_
                        }

                        if ($err) {
                            if (-not $runAsAdmin -and $err.Exception.NativeErrorCode -eq 5) {
                                # If not running as admin, Test-ProcessElevated is expected to fail with Access Denied (5) for some processes. No need to log this error.
                            }
                            else {
                                $errMsg = "Test-ProcessElevated failed for $($win32Process.Name) (PID:$($win32Process.ProcessId))"

                                # Maybe the process is gone already. In this case, OpenProcess would fail with ERROR_INVALID_PARAMETER (87).
                                if ($proc) {
                                    Write-Log $errMsg -ErrorRecord $err -Category Error
                                }
                                else {
                                    Write-Log "$errMsg because the process has already exited"
                                }
                            }
                        }
                    }

                    # For processes specified in NamePattern parameter, save its User, Modules, and EnvironmentVariables
                    if ($win32Process.Name -match $NamePattern) {
                        Write-Log "Found a new instance of $($win32Process.Name) (PID:$($win32Process.ProcessId), Elevated:$($obj.Elevated))"

                        # If not found by Get-Process, then retrieve from WIN32_PROCESS
                        if (-not $obj.User -and ($owner = $win32Process | Get-ProcessOwner)) {
                            $obj.User = $owner.Name
                        }

                        if ($proc) {
                            $obj.EnvironmentVariables = $proc.StartInfo.EnvironmentVariables

                            # To reduce the output size, include only necessary properties
                            $obj.Modules = $proc.Modules | Select-Object ModuleName, FileName, @{N = 'FileVersion'; E = { $_.FileVersionInfo.FileVersion } }, @{N = 'Language'; E = { $_.FileVersionInfo.Language } }
                        }
                    }

                    $win32ProcTable.Add($key, [PSCustomObject]$obj)
                }
                finally {
                    $win32Process.Dispose()
                }
            }
        }

        if ($needSignal) {
            $null = $StartedEvent.Set()
            $needSignal = $false
        }

        if ($EnablePerfCheck) {
            $elapsed = Get-Elapsed $start
            Write-Log "Processing Win32_Process took $($elapsed.TotalMilliseconds) ms"
        }

        if ($CancellationToken.IsCancellationRequested) {
            Write-Log "Cancel request acknowledged"
            break
        }

        Start-Sleep -Seconds $Interval.TotalSeconds
    }

    # Check ExitTime & dispose System.Diagnostics.Process instances
    foreach ($key in $procTable.Keys) {
        $proc = $procTable[$key]
        $err = $($win32ProcTable[$key].ExitTime = $proc.ExitTime) 2>&1

        # TODO: remove later
        if ($err) {
            Write-Log "Failed to get ExitTime of $($proc.Name) (PID:$($proc.Id))"
        }

        $proc.Dispose()
    }

    $win32ProcTable.Values | Export-Clixml -Path (Join-Path $Path 'Win32_Process.xml')
}

<#
.SYNOPSIS
    Start PSR as a task and restart after some time until canceled.
    This creates PSR_***.mht in $Path. When $Circular, only files writen within the last 1 hour will be kept.
#>
function Start-PsrMonitor {
    [CmdletBinding()]
    param(
        [string]$Path,
        [System.Threading.CancellationToken]$CancellationToken,
        [TimeSpan]$WaitInterval,
        [System.Threading.EventWaitHandle]$StartedEvent,
        [bool]$Circular
    )

    if ($StartedEvent) {
        $null = $StartedEvent.Set()
    }

    while ($true) {
        $retry = 0
        $maxRetry = 3
        $retryInterval = [TimeSpan]::FromSeconds(1)
        $startResult = $null

        while ($true) {
            $err = $($startResult = Start-PSR -Path $Path -FileName "PSR_$(Get-DateTimeString)") 2>&1 | Select-Object -First 1

            if ($startResult) {
                break
            }

            # PSR failed to start. Maybe an instance is already running? Retry up to maxRetry times.
            if ($retry -ge $maxRetry) {
                Write-Log -Message "PSR failed to start after $retry retries" -ErrorRecord $err -Category Error
                return
            }

            $retry++
            Write-Log -Message "PSR failed to start. $err. Retrying ($retry/$maxRetry)" -Category Warning
            Stop-PSR -ErrorAction SilentlyContinue
            Start-Sleep -Seconds $retryInterval.TotalSeconds
        }

        $canceled = $CancellationToken.WaitHandle.WaitOne($WaitInterval)
        Stop-PSR -StartResult $startResult

        if ($canceled) {
            Write-Log "PSR task cancellation is acknowledged"
            break
        }

        if ($circular) {
            # Remove mht files older than 1 hour
            Get-ChildItem $Path -Filter '*.mht' | & {
                begin {
                    $cutoff = [DateTime]::Now.AddHours(-1)
                    $removedCount = 0
                }

                process {
                    if ($_.LastWriteTime -lt $cutoff) {
                        Remove-Item $_.FullName
                        ++$removedCount
                    }
                }

                end {
                    if ($removedCount) {
                        Write-Log "$removedCount mht files were removed because they were older than 1 hour"
                    }
                }
            }
        }
    }
}

function Start-HangMonitor {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Destination folder path
        [string]$Path,
        [Parameter(ParameterSetName = 'ById', Mandatory)]
        [int]$Id,
        [Parameter(ParameterSetName = 'ByName', Mandatory)]
        # Name of the target process (e.g. "Outlook")
        [string]$Name,
        [Parameter(ParameterSetName = 'ByName', Mandatory)]
        # Owner of the target process
        $User,
        [TimeSpan]$Timeout,
        [int]$DumpCount,
        [System.Threading.CancellationToken]$CancellationToken,
        [System.Threading.EventWaitHandle]$StartedEvent,
        [switch]$SkipWow64Check
    )

    if ($PSCmdlet.ParameterSetName -eq 'ByName') {
        $Name = Get-ProcessNameWithExtension $Name

        if (-not $User.Sid) {
            $User = Resolve-User $User

            if (-not $User) {
                return
            }
        }
    }

    if ($StartedEvent) {
        $null = $StartedEvent.Set()
    }
    else {
        Write-Log "StartedEvent is missing"
    }

    # Key:Process Hash, Value:true/false for "need to log".
    $procCache = @{}
    $interval = [TimeSpan]::FromSeconds(1)

    # The target process may restart while being monitored. Keep monitoring until canceled (via CancellationToken).
    while ($true) {
        if ($CancellationToken.IsCancellationRequested) {
            return
        }

        # When (process) ID is given, it's simple; just find the one.
        if ($PSBoundParameters.ContainsKey('Id')) {
            $win32Process = Get-CimInstance 'Win32_Process' -Filter "ProcessId = $Id"

            if (-not $win32Process) {
                Write-Error "Cannot find the process with PID:($Id)"
                return
            }

            $target = [PSCustomObject]@{
                Id           = $win32Process.ProcessId
                Name         = $win32Process.Name
                CreationDate = $win32Process.CreationDate
            }

            $win32Process.Dispose()
        }
        else {
            # Wait for the target process ($Name) to come live.
            while ($true) {
                if ($CancellationToken.IsCancellationRequested) {
                    return
                }

                # Find the target processes run by the specified user (There could be multiple process instances)
                $targetList = @(
                    Get-CimInstance 'Win32_Process' -Filter "Name = '$Name'" | & {
                        param([Parameter(ValueFromPipeline)]$win32Process)
                        process {
                            try {
                                # Don't use GetHashCode() because it changes for the same process in each iteration.
                                $key = $win32Process | Get-ProcessHash

                                if ($procCache.ContainsKey($key)) {
                                    if ($procCache[$key]) {
                                        Write-Log "This instance of $($win32Process.Name) (PID:$($win32Process.ProcessId), CreationDate:$($win32Process.CreationDate)) has been seen already. This instance will be not be monitored"
                                        $procCache[$key] = $false
                                    }

                                    return
                                }

                                # Check if the owner matches the User
                                $owner = $win32Process | Get-ProcessOwner

                                if ($owner -and $owner.Sid -ne $User.Sid) {
                                    Write-Log "This instance of $($win32Process.Name) (PID:$($win32Process.ProcessId)) has owner '$owner', and it is different from the target user '$User'. This instance will be not be monitored"
                                    $procCache.Add($key, $false)
                                    return
                                }

                                # Found a target process
                                $procCache.Add($key, $true)

                                [PSCustomObject]@{
                                    Id           = $win32Process.ProcessId
                                    Name         = $win32Process.Name
                                    CreationDate = $win32Process.CreationDate
                                }
                            }
                            finally {
                                $win32Process.Dispose()
                            }
                        }
                    }
                )

                # If there are multiple processes available, pick the one that started earliest.
                $target = $targetList | Sort-Object CreationDate | Select-Object -First 1

                if ($targetList.Count -gt 1) {
                    Write-Log "There are $($targetList.Count) instances of $Name found"
                }

                if ($target) {
                    break
                }

                Start-Sleep -Seconds $interval.TotalSeconds
            }
        }

        Write-Log "Found $($target.Name) (PID:$($target.Id), CreationDate:$($target.CreationDate.ToString('o'))). Starting hang window monitoring"

        $hangDumpArgs = @{
            Path           = $Path
            ProcessId      = $target.Id
            SkipWow64Check = $SkipWow64Check
        }

        if ($DumpCount) {
            $hangDumpArgs.DumpCount = $DumpCount
        }

        if ($Timeout) {
            $hangDumpArgs.Timeout = $Timeout
        }

        if ($CancellationToken) {
            $hangDumpArgs.CancellationToken = $CancellationToken
        }

        Save-HangDump @hangDumpArgs 2>&1 | Write-Log -Category Error -PassThru
    }
}

<#
Check GitHub's latest release and if it's newer, download and import it except if OutlookTrace is installed as module.
#>
function Invoke-AutoUpdate {
    [CmdletBinding()]
    param(
        [uri]$GitHubUri = 'https://api.github.com/repos/jpmessaging/OutlookTrace/releases/latest'
    )

    $autoUpdateSuccess = $false
    $message = $null
    $module = $PSCmdlet.MyInvocation.MyCommand.Module

    if ($module.Version.ToString() -ne '0.0') {
        $message = "Skipped autoupdate because OutlookTrace seems be installed as a module"
    }
    elseif (-not (Get-NlmConnectivity).IsConnectedToInternet) {
        $message = "Skipped autoupdate because there's no connectivity to internet"
    }
    else {
        try {
            Write-Progress -Activity "AutoUpdate" -Status 'Checking if a newer version is available. Please wait' -PercentComplete -1
            $release = Invoke-RestMethod -Uri $GitHubUri -ErrorAction Stop

            if ($Version -ge $release.name) {
                $message = "Skipped because the current script ($Version) is newer than or equal to GitHub's latest release ($($release.name))"
            }
            else {
                if ($release.body -match 'SHA256\W*(?<Hash>\w+)') {
                    $expectedHash = $Matches.Hash
                }

                Write-Verbose "Downloading the latest script"

                $response = Invoke-Command {
                    # Suppress progress on Invoke-WebRequest.
                    $ProgressPreference = "SilentlyContinue"
                    Invoke-WebRequest -Uri $release.assets.browser_download_url -UseBasicParsing
                }

                # Verify the hash
                $tempFile = Join-Path $env:TEMP ([Guid]::NewGuid().ToString() + '.psm1')
                [IO.File]::WriteAllBytes($tempFile, $response.Content)

                $actualHash = Get-FileHash -LiteralPath $tempFile -Algorithm SHA256 | Select-Object -ExpandProperty Hash

                if ($actualHash -ne $expectedHash) {
                    Remove-Item $tempFile -Force
                    throw "SHA256 mismatch for $($release.name). Expected:$expectedHash, Actual:$actualHash"
                }

                Write-Verbose "Lastest script ($($release.name)) was successfully downloaded"

                # Rename the current script and replace with the latest one.
                $newName = [IO.Path]::GetFileNameWithoutExtension($PSCommandPath) + '_' + $Version + [IO.Path]::GetExtension($PSCommandPath)

                if (Test-Path (Join-Path ([IO.Path]::GetDirectoryName($PSCommandPath)) $newName)) {
                    $newName = [IO.Path]::GetFileNameWithoutExtension($PSCommandPath) + '_' + $Version + '_' + [IO.Path]::GetRandomFileName() + [IO.Path]::GetExtension($PSCommandPath)
                }

                Rename-Item -LiteralPath $PSCommandPath -NewName $newName -ErrorAction Stop
                Move-Item -LiteralPath $tempFile -Destination $PSCommandPath -Force

                Import-Module $PSCommandPath -DisableNameChecking -Force -ErrorAction Stop
                $autoUpdateSuccess = $true
            }
        }
        catch {
            $message = "Autoupdate failed. $_"
        }
        finally {
            Write-Progress -Activity "AutoUpdate" -Status "done" -Completed
        }
    }

    [PSCustomObject]@{
        Success    = $autoUpdateSuccess
        Message    = $message
        NewVersion = $release.name
    }
}

function Start-Wpr {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        # Path to store temporary trace files
        [string]$Path,
        [ValidateSet('GeneralProfile', 'CPU', 'DiskIO', 'FileIO', 'Registry', 'Network', 'Heap', 'Pool', 'VirtualAllocation', 'Audio', 'Video', 'Power', 'InternetExplorer', 'EdgeBrowser', 'Minifilter', 'GPU', 'Handle', 'XAMLActivity', 'HTMLActivity', 'DesktopComposition', 'XAMLAppResponsiveness', 'HTMLResponsiveness', 'ReferenceSet', 'ResidentSet', 'XAMLHTMLAppMemoryAnalysis', 'UTC', 'DotNET', 'WdfTraceLoggingProvider', 'HeapSnapshot')]
        [string[]]$Profiles = @('GeneralProfile', 'CPU', 'DiskIO', 'FileIO', 'Registry', 'Network')
    )

    # wpr is available on Win10 and above
    if (-not (Get-Command 'wpr.exe' -ErrorAction SilentlyContinue)) {
        Write-Error "WPR is not available on this machine"
        return
    }

    if ($PSBoundParameters.ContainsKey('Path')) {
        if (-not (Test-Path $Path)) {
            $null = New-Item $Path -ItemType Directory -ErrorAction Stop
        }

        $Path = Convert-Path -LiteralPath $Path
    }

    $wprArgs = @(
        foreach ($prof in $Profiles) {
            '-start', $prof
        }

        '-filemode'
    )

    if ($Path) {
        # For some reason, if the path contains a space & is double-quoted & ends with a backslash, wpr fails with "Invalid temporary trace directory. Error code:0xc5586004"
        # Make sure to remove the last backslash.
        if ($Path.EndsWith('\')) {
            $Path = $Path.Remove($Path.Length - 1)
        }

        $wprArgs += '-RecordTempTo', $Path
    }

    Write-Log "Invoking wpr.exe $wprArgs"

    $errorMsg = $($null = wpr.exe $wprArgs) 2>&1 | & {
        process {
            $_.Exception.Message.Trim()
        }
    }

    if ($LASTEXITCODE -ne 0) {
        Write-Error "wpr failed to start. LASTEXITCODE:0x$('{0:x}' -f $LASTEXITCODE).$errorMsg"
    }
}

function Stop-Wpr {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,
        [string]$FileName = 'wpr.etl'
    )

    # wpr is available on Win10 and above
    if (-not (Get-Command 'wpr.exe' -ErrorAction SilentlyContinue)) {
        Write-Error "WPR is not available on this machine"
        return
    }

    if (-not (Test-Path $Path)) {
        $null = New-Item $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path
    $filePath = Join-Path $Path $FileName

    if ($filePath.IndexOf(' ') -gt 0) {
        $filePath = "`"$filePath`""
    }

    Write-Log "Stopping WPR trace"

    # Here Start-Process is used to suppress progress bar written by wpr.exe.
    $startProcArgs = @{
        FilePath     = 'wpr.exe'
        ArgumentList = @('-stop', $filePath, '-skipPdbGen')
        WindowStyle  = 'Hidden'
        PassThru     = $true
        Wait         = $true
    }

    $process = Start-Process @startProcArgs
    $exitCode = $process.ExitCode
    $process.Dispose()

    # If "Invalid command syntax", retry without -skipPdbGen because the option might not be available (e.g. W2019)
    if ($exitCode -eq 0xc5600602) {
        $startProcArgs.ArgumentList = @('-stop', $filePath)
        $process = Start-Process @startProcArgs
        $exitCode = $process.ExitCode
        $process.Dispose()
    }

    if ($exitCode -ne 0) {
        Write-Error "wpr failed to stop. ExitCode:0x$('{0:x}' -f $exitCode)"
    }
}

function Get-IMProvider {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        $User
    )

    $root = Get-UserRegistryRoot $User

    if (-not $root) {
        return
    }

    $imProvidersPath = Join-Path $root 'SOFTWARE\IM Providers'
    $defaultIMApp = $imProvidersPath | Get-ItemProperty -Name 'DefaultIMApp' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty 'DefaultIMApp'

    if (-not $defaultIMApp) {
        Write-Error "There is no DefaultIMApp in $imProvidersPath"
        return
    }

    [Guid]$clsid = switch ($defaultIMApp) {
        'Teams' { '00425F68-FFC1-445F-8EDF-EF78B84BA1C7'; break }
        'Lync' { 'A0651028-BA7A-4D71-877F-12E0175A5806'; break }
        'MsTeams' { '88435F68-FFC1-445F-8EDF-EF78B84BA1C7'; break }
        default { Write-Error "Failed to get CLSID of DefaultIMApp '$defaultIMApp'"; return }
    }

    # The new Teams client's executable is "ms-teams.exe".
    $exeName = switch ($defaultIMApp) {
        'MsTeams' { 'ms-teams'; break }
        default { $defaultIMApp; break }
    }

    $isRunning = $false
    $process = Get-Process -Name $exeName -ErrorAction SilentlyContinue | Select-Object -First 1

    if ($process) {
        $isRunning = $true
        $process.Dispose()
    }

    # Bail if IM application is not runnning because instantiating its COM object will start the app and can take a long time.
    if (-not $isRunning) {
        [PSCustomObject]@{
            DefaultIMApp = $defaultIMApp
            IsRunning    = $isRunning
        }

        return
    }

    $imProvider = $null
    $punk = $pIUCOfficeIntegration = [IntPtr]::Zero

    try {
        # Create a COM instance
        $createInstance = $false
        $type = [Type]::GetTypeFromCLSID($clsid)
        $imProvider = [Activator]::CreateInstance($type)
        $createInstance = $true

        # Retrieve IUnknown
        $punk = [Runtime.InteropServices.Marshal]::GetIUnknownForObject($imProvider)

        # Get IUCOfficeIntegration
        [Guid]$IID_IUCOfficeIntegration = '6a222195-f65e-467f-8f77-eb180bd85288'
        $hr = [Runtime.InteropServices.Marshal]::QueryInterface($punk, [ref]$IID_IUCOfficeIntegration, [ref]$pIUCOfficeIntegration)

        if ($hr -ne 0) {
            Write-Error $("QueryInterface for IID $IID_IUCOfficeIntegration failed with 0x{0:x}" -f $hr)
        }

        # Call IUCOfficeIntegration->GetAuthenticationInfo()
        $authInfo = $imProvider.GetAuthenticationInfo('15.0.0.0')
    }
    catch {
        if (-not $imProvider) {
            Write-Error -Message "Failed to create an instance of $defaultIMApp (CLSID:{$clsid})" -Exception $_.Exception
        }
        elseif ($pIUCOfficeIntegration -eq [IntPtr]::Zero) {
            Write-Error -Message "Failed to obtain IUCOfficeIntegration interface" -Exception $_.Exception
        }
        else {
            Write-Error -ErrorRecord $_
        }
    }
    finally {
        if ($punk -ne [IntPtr]::Zero) {
            $null = [System.Runtime.InteropServices.Marshal]::Release($punk)
        }

        if ($pIUCOfficeIntegration -ne [IntPtr]::Zero) {
            $null = [System.Runtime.InteropServices.Marshal]::Release($pIUCOfficeIntegration)
        }

        if ($imProvider) {
            $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($imProvider)
        }
    }

    [PSCustomObject]@{
        DefaultIMApp         = $defaultIMApp
        IsRunning            = $isRunning
        CreateInstance       = $createInstance
        IUCOfficeIntegration = $createInstance -and $pIUCOfficeIntegration -ne [IntPtr]::Zero
        AuthenticationInfo   = $authInfo
    }
}

<#
.SYNOPSIS
    Wait and get result of WinRT Async action/operation
.DESCRIPTION
    Wait and get result of WinRT Async action/operation.
    Currently only IAsyncAction and IAsyncOperation<TResult> are supported.
.EXAMPLE
    Receive-WinRTAsyncResult $asyncAction
.EXAMPLE
    Receive-WinRTAsyncResult $asyncOperation -TResult ([Windows.Security.Authentication.Web.Core.FindAllAccountsResult])
.EXAMPLE
    $result = $asyncOperation | Receive-WinRTAsyncResult -TResult ([Windows.Security.Authentication.Web.Core.FindAllAccountsResult])
#>
function Receive-WinRTAsyncResult {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory, Position = 0, ValueFromPipeline)]
        # COM object/RCW (RunTime Callable Wrapper) representing WinRT IAsyncInfo or its derived types (e.g. IAsyncOperation<TResult>, IAsyncAction)
        [System.__ComObject]$IAsyncInfo,
        # TResult of Async Operation
        [System.Reflection.TypeInfo]$TResult
    )

    # Assume that System.Runtime.WindowsRuntime is already loaded by "Add-Type -AssemblyName System.Runtime.WindowsRuntime"

    process {
        # Convert WinRT AsyncInfo to a .NET Task using WindowsRuntimeSystemExtensions's AsTask() method.
        # https://learn.microsoft.com/en-us/dotnet/api/system.windowsruntimesystemextensions
        if ($TResult) {
            # Use AsTask<TResult>(Windows.Foundation.IAsyncOperation<TResult>)
            if (-not $Script:AsTaskOfIAsyncOperation) {
                $methodInfo = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
                    $_.Name -eq 'AsTask' `
                        -and $_.GetParameters().Count -eq 1 `
                        -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
                } | Select-Object -First 1

                $Script:AsTaskOfIAsyncOperation = $methodInfo
            }

            # Create AsTask<TResult> method
            $asTask = $Script:AsTaskOfIAsyncOperation.MakeGenericMethod($TResult)
        }
        else {
            # Use AsTask(Windows.Foundation.IAsyncAction)
            if (-not $Script:AsTaskofIAsyncAction) {
                $methodInfo = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
                    $_.Name -eq 'AsTask' `
                        -and $_.GetParameters().Count -eq 1 `
                        -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
                } | Select-Object -First 1

                $Script:AsTaskofIAsyncAction = $methodInfo
            }

            $asTask = $Script:AsTaskofIAsyncAction
        }

        # Create a Task and wait for it to complete.
        try {
            $task = $asTask.Invoke(<# obj #> $null, <# parameters #> @($IAsyncInfo))
            $result = $task.GetAwaiter().GetResult()

            # For IAsyncAction scenario, Task can be of type Task[System.VoidValueTypeParameter]. Do not return this result.
            if ($TResult) {
                $result
            }

            # Close IAsyncInfo
            if (-not $Script:AsyncInfoClose) {
                $Script:AsyncInfoClose = [Windows.Foundation.IAsyncInfo, Windows, ContentType = WindowsRuntime].GetMethods() | Where-Object Name -eq 'Close' | Select-Object -First 1
            }

            $null = $Script:AsyncInfoClose.Invoke($IAsyncInfo, $null)
        }
        catch {
            Write-Error -ErrorRecord $_
        }
    }
}

# WAM related constants
$WAM = @{
    ProviderId = @{
        # https://learn.microsoft.com/en-us/windows/uwp/security/web-account-manager
        AAD       = 'https://login.windows.net'
        Microsoft = 'https://login.microsoft.com'
        Local     = 'https://login.windows.local'
    }

    Authority  = @{
        Consumers     = 'consumers'
        Organizations = 'organizations'
    }

    ClientId   = @{
        # https://learn.microsoft.com/en-us/troubleshoot/entra/entra-id/governance/verify-first-party-apps-sign-in
        MSOffice  = 'd3590ed6-52b3-4102-aeff-aad2292ab01c'
        MSGraph   = '00000003-0000-0000-c000-000000000000'
        MSOutlook = '5d661950-3475-41cd-a2c3-d671a3162bc1'
    }

    Resource   = @{
        Outlook = 'https://outlook.office365.com/'
    }

    Scopes     = @{
        # Note: scopes are space-delimited strings:
        # https://datatracker.ietf.org/doc/html/rfc6749#section-3.3
        Default = 'offline_access openid profile'
    }
}

<#
.SYNOPSIS
    Sign out of accounts persisted in WAM (Web Account Manager).
.DESCRIPTION
    This command invokes WebAuthenticationCoreManager's SignOutAsync() method to sign out of accounts that persist in WAM.
    When it finds account(s), it asks the user if s/he wants to sign out of each account, unless Force switch is specified in which case it automatically sign out of all accounts.
.EXAMPLE
    Invoke-WamSignOut
    By default, sign out of account associated with MS Office Client ID (d3590ed6-52b3-4102-aeff-aad2292ab01c).
.EXAMPLE
    Invoke-WamSignOut -Force
    Sign out of all the accounts found without user interaction.

.LINK
    WebAccount.SignOutAsync Method
    https://docs.microsoft.com/en-us/uwp/api/windows.security.credentials.webaccount.signoutasync
#>
function Invoke-WamSignOut {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        # Application/Client ID
        [string]$ClientId,
        # Sign out of all the accounts without user interaction.
        [switch]$Force
    )

    if (-not ('Windows.Foundation.Metadata.ApiInformation' -as [type]) -or -not [Windows.Foundation.Metadata.ApiInformation, Windows, ContentType = WindowsRuntime]::IsMethodPresent('Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager', 'FindAllAccountsAsync')) {
        Write-Error "This script is not supported on this Windows version. You can use https://github.com/jpazureid/WPJ-cleanup-tool/blob/master/CleanupTool.zip"
        return
    }

    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $MS_OFFICE_CLIENTID = 'd3590ed6-52b3-4102-aeff-aad2292ab01c'

    # By default use MS Office Client ID.
    if (-not $ClientId) {
        $ClientId = $MS_OFFICE_CLIENTID
    }

    $provider = [Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager, Windows, ContentType = WindowsRuntime]::FindAccountProviderAsync('https://login.microsoft.com', 'organizations') `
    | Receive-WinRTAsyncResult -TResult ([Windows.Security.Credentials.WebAccountProvider, Windows, ContentType = WindowsRuntime])

    $findAllAccountsResult = [Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager, Windows, ContentType = WindowsRuntime]::FindAllAccountsAsync($provider, $ClientId) `
    | Receive-WinRTAsyncResult -TResult ([Windows.Security.Authentication.Web.Core.FindAllAccountsResult, Windows, ContentType = WindowsRuntime])

    $count = $findAllAccountsResult.Accounts | Measure-Object | Select-Object -ExpandProperty Count

    if ($count -eq 0) {
        Write-Log "No account found"
        return
    }

    Write-Log "$count account$(if ($count -gt 1) {'s'}) found"

    foreach ($account in $findAllAccountsResult.Accounts) {
        $accountId = "UserName:$($account.UserName), Id:$($account.Id)"
        $state = $account.State
        Write-Log "Account $accountId's State is $state"

        $signOutMsg = "Signing out an account; $accountId"

        # If Force is not specified, ask the user
        if (-not $Force) {
            $ans = Read-Host "Do you want to sign out the following account? (Y|N)`n  $accountId"

            if ($ans -like 'Y*') {
                Write-Host $signOutMsg -ForegroundColor Green
            }
            else {
                # Skip this account
                continue
            }
        }

        Write-Log $signOutMsg
        $account.SignOutAsync($ClientId) | Receive-WinRTAsyncResult
    }
}

<#
.SYNOPSIS
    Test if WAM API is available.
.NOTES
    WinRT API is not available in PowerShell Core (pwsh.exe).

    Announcing .NET 5.0 Preview 6
    https://devblogs.microsoft.com/dotnet/announcing-net-5-0-preview-6/

    [Breaking change] Removal of built-in WinRT support in .NET 5.0 #37672
    https://github.com/dotnet/runtime/issues/37672

    Built-in support for WinRT is removed from .NET 5.0 #18875
    https://github.com/dotnet/docs/issues/18875
#>
function Test-WinRTApi {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [string]$TypeName,
        [string]$MethodName
    )

    # Check if the specified WinRT API is available.
    $result = 'Windows.Foundation.Metadata.ApiInformation' -as [type] `
        -and [Windows.Foundation.Metadata.ApiInformation, Windows, ContentType = WindowsRuntime]::IsMethodPresent($TypeName, $MethodName)

    if (-not $result) {
        if ($PSVersionTable.PSEdition -eq 'Core') {
            Write-Error "WinRT API is not supported on PowerShell Core (pwsh.exe). Please use Windows PowerShell"
        }
        else {
            Write-Error "This Windows version does not support Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager"
        }
    }

    $result
}

function Test-WamAPI {
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    Test-WinRTApi -TypeName 'Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager' -MethodName 'GetTokenSilentlyAsync'
}

<#
.SYNOPSIS
    Get a Web Account Provider.
.DESCRIPTION
    Get a Web Account Provider using WebAuthenticationCoreManager.FindAccountProviderAsync:
.LINK
    WebAuthenticationCoreManager.FindAccountProviderAsync
    https://learn.microsoft.com/en-us/uwp/api/windows.security.authentication.web.core.webauthenticationcoremanager.findaccountproviderasync?view=winrt-26100
#>
function Get-WebAccountProvider {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        # The Id of the web account provider to find.
        [ValidateSet('https://login.windows.net', 'https://login.microsoft.com', 'https://login.windows.local')]
        [string]$ProviderId = $WAM.ProviderId.Microsoft,
        # The authority of the web account provider to find. For on-premise ADFS, it can be something like "https://adfs.contoso.local/adfs"
        # [ValidateSet('organizations', 'consumers')]
        [string]$Authority = $WAM.Authority.Organizations
    )

    if (-not (Test-WamAPI)) {
        return
    }

    Add-Type -AssemblyName System.Runtime.WindowsRuntime

    [Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager, Windows, ContentType = WindowsRuntime]::FindAccountProviderAsync($ProviderId, $Authority) `
    | Receive-WinRTAsyncResult -TResult ([Windows.Security.Credentials.WebAccountProvider, Windows, ContentType = WindowsRuntime])
}

<#
.SYNOPSIS
    Get Web Accounts
.DESCRIPTION
    Get Web Accounts using WebAuthenticationCoreManager.FindAllAccountsAsync()
.LINK
    WebAuthenticationCoreManager.FindAllAccountsAsync Method
    https://learn.microsoft.com/en-us/uwp/api/windows.security.authentication.web.core.webauthenticationcoremanager.findallaccountsasync
#>
function Get-WebAccount {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        # Web Account Provider ID
        [ValidateSet('https://login.windows.net', 'https://login.microsoft.com', 'https://login.windows.local')]
        [string]$ProviderId = $WAM.ProviderId.Microsoft,
        # The authority of the web account provider
        # [ValidateSet('organizations', 'consumers')]
        [string]$Authority = $WAM.Authority.Organizations,
        [string]$ClientId = $WAM.ClientId.MSOffice
    )

    if (-not (Test-WamAPI)) {
        return
    }

    $provider = Get-WebAccountProvider -ProviderId $ProviderId -Authority $Authority

    if (-not $provider) {
        Write-Error "Failed to get WebAccountProvider for ProviderId:$ProviderId, Authority:$Authority"
        return
    }

    $findAllAccountsResult = [Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager, Windows, ContentType = WindowsRuntime]::FindAllAccountsAsync($provider, $ClientId) `
    | Receive-WinRTAsyncResult -TResult ([Windows.Security.Authentication.Web.Core.FindAllAccountsResult, Windows, ContentType = WindowsRuntime])

    if ($findAllAccountsResult.Status -ne [Windows.Security.Authentication.Web.Core.FindAllWebAccountsStatus]::Success) {
        Write-Error "FindAllAccountsAsync() failed with `"$($findAllAccountsResult.Status)`". ErrorCode:0x$("{0:x8}" -f $findAllAccountsResult.ProviderError.ErrorCode), ErrorMessage:$($findAllAccountsResult.ProviderError.ErrorMessage)"
        return
    }

    $findAllAccountsResult.Accounts

    # Make sure to release COM object *after* outputting the result. Otherwise InvalidComObjectException may be thrown
    $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($findAllAccountsResult)
    $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($provider)
}

function New-WebTokenRequest {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory)]
        $Provider,
        [string]$Scopes,
        [Parameter(Mandatory)]
        [string]$ClientId,
        [Windows.Security.Authentication.Web.Core.WebTokenRequestPromptType]$PromptType = [Windows.Security.Authentication.Web.Core.WebTokenRequestPromptType]::Default,
        [string]$Resource,
        [switch]$AddWamCompat,
        [switch]$AddClaimCapability,
        # Arbitrary properties to add to the request
        [System.Collections.IDictionary]$Properties
    )

    $request = [Windows.Security.Authentication.Web.Core.WebTokenRequest, Windows, ContentType = WindowsRuntime]::new($Provider, $Scopes, $ClientId, $PromptType)

    if ($null -eq $request.Properties) {
        Write-Error "WebTokenRequest.Properties is null"
        return
    }

    # IDictionary<string, string>'s Add() method for request.Properties (exposed as RCW/System.__ComObject)
    $addMethod = [System.Collections.Generic.IDictionary[string, string]].GetMethods() | Where-Object { $_.Name -eq 'Add' } | Select-Object -First 1

    If ($AddWamCompat) {
        $null = $addMethod.Invoke($request.Properties, @('wam_compat', '2.0'))
    }

    if ($Resource) {
        $null = $addMethod.Invoke($request.Properties, @('resource', $Resource))
    }

    if ($AddClaimCapability) {
        $null = $addMethod.Invoke($request.Properties, @('claims', '{"access_token":{"xms_cc":{"values":["CP1"]}}}'))
    }

    if ($null -ne $Properties) {
        foreach ($kvp in $Properties.GetEnumerator()) {
            $null = $addMethod.Invoke($request.Properties, @($kvp.Key, $kvp.Value))
        }
    }

    if ($request.Properties.Count -gt 0) {
        Write-Log "WebTokenRequest.Properties: $($request.Properties)"
    }

    $request
}

<#
.SYNOPSIS
    Invoke WebAccount.SignOutAsync()

.LINK
    WebAccount.SignOutAsync Method
    https://learn.microsoft.com/en-us/uwp/api/windows.security.credentials.webaccount.signoutasync

.EXAMPLE
    Get-WebAccount | Invoke-WebAccountSignOut
#>
function Invoke-WebAccountSignOut {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory, ValueFromPipeline, Position = 0)]
        $WebAccount
    )

    process {
        Write-Log "Invoking SignOutAsync() for WebAccount:$($WebAccount.Id)"
        $WebAccount.SignOutAsync() | Receive-WinRTAsyncResult
    }
}

<#
.SYNOPSIS
    Get a token using WebAuthenticationCoreManager.GetTokenSilentlyAsync()
.DESCRIPTION
    Get a token using WebAuthenticationCoreManager.GetTokenSilentlyAsync().
    If the Token is a JSON Web Token (JWT), its decoded Header & Payload are included in the output.
.LINK
    WebAuthenticationCoreManager.GetTokenSilentlyAsync Method
    https://learn.microsoft.com/en-us/uwp/api/windows.security.authentication.web.core.webauthenticationcoremanager.gettokensilentlyasync
.EXAMPLE
    Get-TokenSilently
.EXAMPLE
    Get-TokenSilently -Resource 'https://outlook.office365.com/' -AddClaimCapability
.EXAMPLE
    Get-TokenSilently -Resource 'https://outlook.office365.com/' -IncludeRawToken
#>
function Get-TokenSilently {
    [CmdletBinding()]
    param(
        # Web Account Provider ID
        [ValidateSet('https://login.windows.net', 'https://login.microsoft.com', 'https://login.windows.local')]
        [string]$ProviderId = $WAM.ProviderId.Microsoft,
        # The authority of the web account provider
        # [ValidateSet('organizations', 'consumers')]
        [string]$Authority = $WAM.Authority.Organizations,
        # Application/Cliend ID (By default, MSOffice 'd3590ed6-52b3-4102-aeff-aad2292ab01c')
        [string]$ClientId = $WAM.ClientId.MSOffice,
        # Scopes are space-delimited strings:
        # https://datatracker.ietf.org/doc/html/rfc6749#section-3.3
        # e.g. "https://outlook.office365.com//.default offline_access openid profile"
        [string]$Scopes,
        # e.g. 'https://outlook.office365.com/', 'https://graph.windows.net'
        [string]$Resource,
        # Add "wam_compat=2.0" to request
        [switch]$AddWamCompat,
        # Add "claim={"access_token":{"xms_cc":{"values":["CP1"]}}}" to request
        [switch]$AddClaimCapability,
        # HashTable for arbitrary Request properties (e.g. @{ 'login_hint' = 'user01@contoso.com' })
        [System.Collections.IDictionary]$RequestProperties,
        # You can use Get-WebAccount command to get a web account
        $WebAccount,
        # Include raw token in the output
        [switch]$IncludeRawToken
    )

    if (-not (Test-WamAPI)) {
        return
    }

    Write-Log "Get-TokenSilently() called with ProviderId:$ProviderId, Authority:$Authority, ClientId:$ClientId, Scopes:$Scopes, Resource:$Resource, AddWamCompat:$AddWamCompat, AddClaimCapability:$AddClaimCapability, IncludeRawToken:$IncludeRawToken, WebAccount:$($WebAccount.Id)"

    $provider = Get-WebAccountProvider -ProviderId $ProviderId -Authority $Authority

    if (-not $provider) {
        Write-Error "Failed to get WebAccountProvider for ProviderId:$ProviderId, Authority:$Authority"
        return
    }

    if ($AddWamCompat -and (-not $Authority.StartsWith('http')) -and (-not $Scopes)) {
        $Scopes = Get-DefaultScopes -Resource $Resource
        Write-Log "AddWamCompat is specified but Scopes is not. Using default Scopes:$Scopes"
    }

    $request = New-WebTokenRequest -Provider $provider -Scopes $Scopes -ClientId $ClientId -Resource $Resource -AddWamCompat:$AddWamCompat -AddClaimCapability:$AddClaimCapability -Properties $RequestProperties

    if ($WebAccount) {
        Write-Log "Invoking GetTokenSilentlyAsync() with WebAccount:$($WebAccount.Id)"

        $requestResult = [Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager, Windows, ContentType = WindowsRuntime]::GetTokenSilentlyAsync($request, $WebAccount) `
        | Receive-WinRTAsyncResult -TResult ([Windows.Security.Authentication.Web.Core.WebTokenRequestResult, Windows, ContentType = WindowsRuntime])
    }
    else {
        Write-Log "Invoking GetTokenSilentlyAsync() without WebAccount"

        $requestResult = [Windows.Security.Authentication.Web.Core.WebAuthenticationCoreManager, Windows, ContentType = WindowsRuntime]::GetTokenSilentlyAsync($request) `
        | Receive-WinRTAsyncResult -TResult ([Windows.Security.Authentication.Web.Core.WebTokenRequestResult, Windows, ContentType = WindowsRuntime])
    }

    if ($requestResult.ResponseStatus -ne [Windows.Security.Authentication.Web.Core.WebTokenRequestStatus]::Success) {
        Write-Error "GetTokenSilentlyAsync() failed with `"$($requestResult.ResponseStatus)`". ErrorCode:0x$("{0:x8}" -f $requestResult.ResponseError.ErrorCode), ErrorMessage:$($requestResult.ResponseError.ErrorMessage)"
        return
    }

    $requestResult | Format-WebTokenRequestResult -IncludeRawToken:$IncludeRawToken

    $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($requestResult)
    $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($request)
    $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($provider)
}

<#
.SYNOPSIS
    Get a token using IWebAuthenticationCoreManagerInterop.RequestTokenForWindowAsync()
.DESCRIPTION
    Get a token using IWebAuthenticationCoreManagerInterop.RequestTokenForWindowAsync()
    If the Token is a JSON Web Token (JWT), its decoded Header & Payload are included in the output.
.LINK
    IWebAuthenticationCoreManagerInterop::RequestTokenForWindowAsync method (webauthenticationcoremanagerinterop.h)
    https://learn.microsoft.com/en-us/windows/win32/api/webauthenticationcoremanagerinterop/nf-webauthenticationcoremanagerinterop-iwebauthenticationcoremanagerinterop-requesttokenforwindowasync
.EXAMPLE
    Invoke-RequestToken -Resource 'https://outlook.office365.com/' -AddClaimCapability
    Request a token for 'https://outlook.office365.com/' with claim capability (i.e. claim to support "Continuous Access Evaluation" (CAE)).
.EXAMPLE
    Invoke-RequestToken -Resource 'https://outlook.office365.com/' -AddClaimCapability -IncludeRawToken
    Same as above, but the output includes the raw token.
.EXAMPLE
    Invoke-RequestToken -Resource 'https://outlook.office365.com/' -AddClaimCapability -IncludeRawToken -RequestProperties @{ 'login_hint' = 'user01@contoso.com' }
    Same as above, but use "login_hint" to skip entering user name.
#>
function Invoke-RequestToken {
    [CmdletBinding()]
    param(
        # Web Account Provider ID
        [ValidateSet('https://login.windows.net', 'https://login.microsoft.com', 'https://login.windows.local')]
        [string]$ProviderId = $WAM.ProviderId.Microsoft,
        # The authority of the web account provider
        # [ValidateSet('organizations', 'consumers')]
        [string]$Authority = $WAM.Authority.Organizations,
        # Application/Cliend ID (By default, MSOffice 'd3590ed6-52b3-4102-aeff-aad2292ab01c')
        [string]$ClientId = $WAM.ClientId.MSOffice,
        # Scopes are space-delimited strings:
        # https://datatracker.ietf.org/doc/html/rfc6749#section-3.3
        # e.g. "https://outlook.office365.com//.default offline_access openid profile"
        [string]$Scopes,
        # e.g. 'https://outlook.office365.com/', 'https://graph.windows.net'
        [string]$Resource,
        # Add "wam_compat=2.0" to request
        [Switch]$AddWamCompat,
        # Add "claim={"access_token":{"xms_cc":{"values":["CP1"]}}}" to request
        [Switch]$AddClaimCapability,
        # HashTable for arbitrary Request properties (e.g. @{ 'login_hint' = 'user01@contoso.com' })
        [System.Collections.IDictionary]$RequestProperties,
        # Include raw token in the output
        [switch]$IncludeRawToken
    )

    if (-not (Test-WamAPI)) {
        return
    }

    $interopDllPath = Join-Path $env:TEMP 'WamInterop.dll'
    $hModule = [IntPtr]::Zero

    $currentProc = Get-Process -Id $PID
    $wamInteropDll = $currentProc.Modules | Where-Object { $_.FileName -eq $interopDllPath } | Select-Object -First 1
    $currentProc.Dispose()

    if (-not $wamInteropDll) {
        # Even if it already exists, try to overwrite it
        $err = Save-WamInteropDll -Path $interopDllPath 2>&1

        if (-not (Test-Path $interopDllPath)) {
            Write-Error "Failed to save WamInterop.dll to $interopDllPath. $err"
            return
        }
        elseif ($err) {
            Write-Log "WamInterop.dll is already in use. Failed to overwrite it. $err" -Category Warning
            # Even when failed to overwrite, load the existing one if & only if the hash matches.
            # This happens when interop DLL is updated and old one is still in use (thus cannot be overridden)
        }
        else {
            Write-Log "WamInterop.dll is successfully written to $interopDllPath"
        }

        if (-not (Test-WamInteropDllHash -Path $interopDllPath)) {
            Write-Error "WamInterop.dll's SHA256 does not match the expected value: $Script:WamInteropSHA256"
            return
        }

        Write-Log "WamInterop.dll's hash check passed. Loading from $interopDllPath"

        # I could add to $env:PATH but let's explicitly load it
        $hModule = [Win32.Kernel32]::LoadLibraryW($interopDllPath)

        if ($hModule -eq [IntPtr]::Zero) {
            # LoadLibraryW() failed. Bail with an error message.
            $ec = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
            $sb = New-Object System.Text.StringBuilder -ArgumentList "Failed to load $interopDllPath."

            if ($ec -eq [Win32.Error]::ERROR_MOD_NOT_FOUND) {
                $null = $sb.AppendLine("LoadLibraryW() failed with ERROR_MOD_NOT_FOUND.`nProbably MSVC runtime is not installed. Please install the latest from https://learn.microsoft.com/en-us/cpp/windows/latest-supported-vc-redist")
            }
            else {
                $null = $sb.AppendLine("LoadLibraryW() failed with 0x$("{0:x}" -f $ec)")
            }

            Write-Error $sb.ToString()
            return
        }
    }
    else {
        Write-Log "WamInterop.dll is already loaded"
    }

    $hwnd = [IntPtr]::Zero
    $runSpaceOpened = $false
    $requestResult = $null
    $provider = $null
    $request = $null

    try {
        $provider = Get-WebAccountProvider -ProviderId $ProviderId -Authority $Authority

        if (-not $provider) {
            Write-Error "Failed to get WebAccountProvider for ProviderId:$ProviderId, Authority:$Authority"
            return
        }

        # When WamCompat is added for Microsoft IdP, scope must be specified.
        if ($AddWamCompat -and (-not $Authority.StartsWith('http')) -and (-not $Scopes)) {
            $Scopes = Get-DefaultScopes -Resource $Resource
            Write-Log "AddWamCompat is specified but Scopes is not. Using default Scopes:$Scopes"
        }

        $request = New-WebTokenRequest -Provider $provider -Scopes $Scopes -ClientId $ClientId -Resource $Resource -AddWamCompat:$AddWamCompat -AddClaimCapability:$AddClaimCapability -Properties $RequestProperties `
            -PromptType ([Windows.Security.Authentication.Web.Core.WebTokenRequestPromptType]::ForceAuthentication)

        if (-not $request) {
            Write-Error "Failed to create WebTokenRequest"
            return
        }

        if (-not $Script:RunspacePool) {
            Open-TaskRunspace
            $runSpaceOpened = $true
        }

        [IntPtr]$hwnd = [Win32.WamInterop]::CreateAnchorWindow()

        if ($hwnd -eq [IntPtr]::Zero) {
            Write-Error "CreateAnchorWindow failed"
            return
        }

        # RequestToken must be invoked on a different thread. This thread needs to process the anchor window msg loop.
        $task = Start-Task {
            param ($hwnd, $request)
            $ptr = [IntPtr]::Zero
            $requestPtr = [System.Runtime.InteropServices.Marshal]::GetIUnknownForObject($request)

            $hr = [Win32.WamInterop]::RequestToken($hwnd, $requestPtr, [ref]$ptr)

            $null = [System.Runtime.InteropServices.Marshal]::Release($requestPtr)

            if ($hr -ne [Win32.Error]::S_OK) {
                Write-Error "RequestToken() failed with 0x$("{0:x}" -f $hr)"
                return
            }

            [System.Runtime.InteropServices.Marshal]::GetObjectForIUnknown($ptr)
            $null = [System.Runtime.InteropServices.Marshal]::Release($ptr)
        } -ArgumentList $hwnd, $request

        $requestResult = $task | Receive-Task -AutoRemoveTask

    }
    catch {
        Write-Error -ErrorRecord $_
    }
    finally {
        if ($request) {
            $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($request)
        }

        if ($provider) {
            $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($provider)
        }

        if ($hwnd -ne [IntPtr]::Zero) {
            # Destroy anchor window
            $destroyed = [Win32.User32]::DestroyWindow($hwnd)

            if (-not $destroyed) {
                $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
                Write-Error -Message "Fail to destroy Anchor Window. $($ex.Message) (ErrorCode:$($ex.NativeErrorCode))" -Exception $ex
            }
        }

        if ($runSpaceOpened) {
            Close-TaskRunspace
        }

        # Note that even if the interop DLL is unloaded here, C# interop will keep the module loaded.
        if ($hModule -ne [IntPtr]::Zero) {
            $null = [Win32.Kernel32]::FreeLibrary($hModule)
        }
    }

    if (-not $requestResult) {
        return
    }

    if ($requestResult.ResponseStatus -eq [Windows.Security.Authentication.Web.Core.WebTokenRequestStatus]::UserCancel) {
        Write-Warning "RequestTokenAsync() was canceled by the user"
    }
    elseif ($requestResult.ResponseStatus -ne [Windows.Security.Authentication.Web.Core.WebTokenRequestStatus]::Success) {
        Write-Error "RequestTokenAsync() failed with `"$($requestResult.ResponseStatus)`". $(if ($requestResult.ResponseError) { "ErrorCode:0x$("{0:x8}" -f $requestResult.ResponseError.ErrorCode), ErrorMessage:$($requestResult.ResponseError.ErrorMessage)"})"
    }

    $requestResult | Format-WebTokenRequestResult -IncludeRawToken:$IncludeRawToken
    $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($requestResult)
}

function Get-DefaultScopes {
    [CmdletBinding(PositionalBinding = $false)]
    [OutputType([string])]
    param(
        [string]$Resource
    )

    $sb = New-Object System.Text.StringBuilder

    if ($Resource) {
        $normalizedResource = $Resource.TrimEnd('/')
        $null = $sb.Append("$normalizedResource/.default ")
    }

    $null = $sb.Append($Script:WAM.Scopes.Default)
    $sb.ToString()
}

function Test-WamInteropDllHash {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        $Path
    )

    $hash = Get-FileHash -Path $Path -Algorithm SHA256 -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Hash
    $hash -eq $Script:WamInteropSHA256
}

function Format-WebTokenRequestResult {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        $WebTokenRequestResult,
        # Include raw token in the output
        [Switch]$IncludeRawToken
    )

    process {
        # Note: Do not use "$WebTokenRequestResult.ResponseData.Properties". It'd cause request.Properties to be null in the next invocation.
        foreach ($webTokenResponse in $WebTokenRequestResult.ResponseData) {
            $result = [ordered]@{
                WebAccount = $webTokenResponse.WebAccount
            }

            if ($IncludeRawToken) {
                $result.Token = $webTokenResponse.Token
            }

            # If token is a JSON Web Token (JWT), decode it.
            $tokenParts = $webTokenResponse.Token.Split('.')

            if ($tokenParts.Count -eq 3) {
                $header = $tokenParts[0]
                $payload = $tokenParts[1]
                $result.JwtHeader = [System.Text.Encoding]::UTF8.GetString((Convert-Base64Url $header))
                $result.JwtPayload = [System.Text.Encoding]::UTF8.GetString((Convert-Base64Url $payload))
            }

            # Since Properties is a RCW (Runtime Callable Wrapper), pack them into a hash table
            $props = @{}

            foreach ($prop in $webTokenResponse.Properties) {
                $props.Add($prop.Key, $prop.Value)
            }

            $result.Properties = [PSCustomObject]$props

            [PSCustomObject]$result
        }
    }
}

function Add-EnvPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path
    )

    $found = $env:Path -split ';' | Where-Object { $_.TrimEnd() -eq $Path } | Select-Object -First 1

    if ($found) {
        return
    }

    $sb = New-Object System.Text.StringBuilder -ArgumentList $Path

    if (-not $env:Path.EndsWith(';')) {
        $null = $sb.Insert(0, ';')
    }

    $env:Path += $sb.ToString()
}

function Save-WamInteropDll {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Destination file path
        [string]$Path
    )

    $deflateStream = $null
    $fileStream = $null

    try {
        $compressedBytes = [Convert]::FromBase64String($Script:CompressedWamInteropBytes)
        $compressedStream = New-Object System.IO.MemoryStream -ArgumentList (, $compressedBytes)
        $deflateStream = New-Object System.IO.Compression.DeflateStream -ArgumentList $compressedStream, ([System.IO.Compression.CompressionMode]::Decompress)
        $fileStream = [IO.File]::Create($Path)
        $deflateStream.CopyTo($fileStream)
    }
    catch {
        Write-Error -ErrorRecord $_
    }
    finally {
        if ($fileStream) {
            $fileStream.Dispose()
        }

        if ($deflateStream) {
            $deflateStream.Dispose()
        }
    }
}

# AppUserModelIds for Outlook family
$AppUserModelIds = @{
    ClassicOutlook = 'Microsoft.Office.OUTLOOK.EXE.15'
    NewOutlook     = 'Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows'
}

<#
.SYNOPSIS
    Get WinRT ToastNotifier's Setting for a specific AppUserModelId

.NOTES
    ToastNotifier's Setting depends on the User. So this command should be run by the user of interest.

.LINK
    - ToastNotifier Class
      https://learn.microsoft.com/en-us/uwp/api/windows.ui.notifications.toastnotifier?view=winrt-28000

    - ToastNotifier.Setting Property
      https://learn.microsoft.com/en-us/uwp/api/windows.ui.notifications.toastnotifier.setting?view=winrt-28000

.EXAMPLE
    Get-ToastNotifier -AppUserModelId 'Microsoft.Office.OUTLOOK.EXE.15'

.EXAMPLE
    Get-ToastNotifier -AppUserModelId 'Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows'
#>
function Get-ToastNotifier {
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param(
        # Target AppUserModelId (e.g. 'Microsoft.Office.OUTLOOK.EXE.15', 'Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows')
        [Parameter(Mandatory, ValueFromPipeline = $true)]
        [string]$AppUserModelId
    )

    begin {
        $beginOk = $false

        # Verify if WinRT API is available.
        if (-not (Test-WinRTApi -TypeName 'Windows.UI.Notifications.ToastNotificationManager' -MethodName 'CreateToastNotifier')) {
            return
        }

        $currentUser = Resolve-User ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) -ErrorAction SilentlyContinue
        $beginOk = $true
    }

    process {
        if (-not $beginOk) {
            return
        }

        $notifier = $null

        try {
            $notifier = [Windows.UI.Notifications.ToastNotificationManager, Windows, ContentType = WindowsRuntime]::CreateToastNotifier($AppUserModelId)
        }
        catch {
            Write-Error -Message "Windows.UI.Notifications.ToastNotificationManager.CreateToastNotifier failed" -Exception $_.Exception
        }

        if ($null -eq $notifier) {
            return
        }

        try {
            [PSCustomObject]@{
                User           = $currentUser
                AppUserModelId = $AppUserModelId
                Setting        = $notifier.Setting
            }
        }
        catch {
            Write-Error -Message "Failed to get ToastNotifier.Setting" -Exception $_.Exception
        }
        finally {
            $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($notifier)
        }
    }
}

<#
.SYNOPSIS
    Show a toast notification using WinRT ToastNotifier for a specific AppUserModelId

.EXAMPLE
    Show-ToastNotification -AppUserModelId 'Microsoft.Office.OUTLOOK.EXE.15' -Message 'This is a test notification'
    Show a toast notification as Classic Outlook.

.EXAMPLE
    Show-ToastNotification -AppUserModelId 'Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows' -Message 'This is a test notification'
    Show a toast notification as New Outlook.

.EXAMPLE
    Show-ToastNotification -AppUserModelId 'Microsoft.Office.OUTLOOK.EXE.15' -Message 'First line', 'Second line', 'Third line'
    Show a toast notification as Classic Outlook with 3 lines of messages.
#>
function Show-ToastNotification {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory)]
        # Target AppUserModelId (e.g. 'Microsoft.Office.OUTLOOK.EXE.15', 'Microsoft.OutlookForWindows_8wekyb3d8bbwe!Microsoft.OutlookforWindows').
        [string]$AppUserModelId,
        # Optional messages to show in the toast notification. At most 3 messages are supported.
        [ValidateCount(1, 3)]
        [string[]]$Message
    )

    # Verify if WinRT API is available.
    if (-not (Test-WinRTApi -TypeName 'Windows.UI.Notifications.ToastNotificationManager' -MethodName 'CreateToastNotifier')) {
        return
    }

    $toastXml = $null
    $toast = $null
    $notifier = $null

    try {
        # ToastTemplateType::ToastText01 and its siblings look like this:
        # <toast><visual><binding template="ToastText01"><text id="1"></text></binding></visual></toast>
        # <toast><visual><binding template="ToastText02"><text id="1"></text><text id="2"></text></binding></visual></toast>
        # <toast><visual><binding template="ToastText03"><text id="1"></text><text id="2"></text></binding></visual></toast>
        # <toast><visual><binding template="ToastText04"><text id="1"></text><text id="2"></text><text id="3"></text></binding></visual></toast>
        # see: https://learn.microsoft.com/en-us/uwp/api/windows.ui.notifications.toasttemplatetype
        # You can use GetXml() method on Windows.Data.Xml.Dom.XmlDocument to get plain xml string.
        $template = [Windows.UI.Notifications.ToastTemplateType, Windows, ContentType = WindowsRuntime]::ToastText04
        $toastXml = [Windows.UI.Notifications.ToastNotificationManager, Windows, ContentType = WindowsRuntime]::GetTemplateContent($template)

        # Add messages to the toast xml
        $i = 0;

        foreach ($msg in $Message) {
            ++$i
            if (-not $msg) { continue }

            if ($node = $toastXml.SelectSingleNode("//text[@id='$i']")) {
                $node.InnerText = $msg
            }
        }

        # Create ToastNotification from XmlDocument
        try {
            $toast = [Windows.UI.Notifications.ToastNotification, Windows, ContentType = WindowsRuntime]::new($toastXml)
        }
        catch {
            Write-Error -Message "Failed to create ToastNotification" -Exception $_.Exception
        }

        if ($null -eq $toast) {
            return
        }

        # Create a ToastNotifier for the specified AppUserModelId and show the toast notification
        try {
            $notifier = [Windows.UI.Notifications.ToastNotificationManager, Windows, ContentType = WindowsRuntime]::CreateToastNotifier($AppUserModelId)
        }
        catch {
            Write-Error -Message "Windows.UI.Notifications.ToastNotificationManager.CreateToastNotifier failed" -Exception $_.Exception
        }

        if ($null -eq $notifier) {
            return
        }

        if ($notifier.Setting -ne [Windows.UI.Notifications.NotificationSetting]::Enabled) {
            $currentUser = Resolve-User ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name) -ErrorAction SilentlyContinue
            Write-Warning "ToastNotification is disabled for AppUserModelId:$AppUserModelId. User:$currentUser, Setting:$($notifier.Setting)"
            # Note: Even if notification is disable, continue to invoke Show() because this command is intended for troubleshooting purpose.
        }

        try {
            $notifier.Show($toast)
        }
        catch {
            Write-Error -Message "Failed to show ToastNotification" -Exception $_.Exception
        }
    }
    finally {
        if ($toast) {
            $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($toast)
        }

        if ($notifier) {
            $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($notifier)
        }

        if ($toastXml) {
            $null = [System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($toastXml)
        }
    }
}

<#
.SYNOPSIS
    Get registry keys under HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains.
#>
function Get-AuthTrustedDomains {
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param()

    $regPath = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains\'

    if (-not (Test-Path -LiteralPath $regPath)) {
        Write-Log "Registry key $regPath does not exist"
        return
    }

    Get-ChildItem -LiteralPath $regPath | & {
        process {
            [PSCustomObject]@{
                Name     = $_.PSChildName
                FullPath = $_.Name
            }

            $_.Dispose()
        }
    }
}

<#
.SYNOPSIS
    Add a registry key with the given URL under 'HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains\'.
    This command adds both the URL with and without trailing forward slash (e.g., 'https://adfs.contoso.com' and 'https://adfs.contoso.com/')

.NOTES
    Enabling Modern Auth in Exchange on-premises
    https://learn.microsoft.com/en-us/exchange/plan-and-deploy/post-installation-tasks/enable-modern-auth-in-exchange-server-on-premises#verify-modern-auth-flow

.EXAMPLE
    Add-AuthTrustedDomains -Url 'https://adfs.contoso.com'
#>
function Add-AuthTrustedDomains {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [ValidateScript({
                # Reject HTTP, relative URLs, paths, queries, credentials, backslashes, and repeated trailing slashes
                $uri = $null

                if ($_ -notmatch '^https://[^/?#]+/?$' -or
                    -not [Uri]::TryCreate($_, [UriKind]::Absolute, [ref]$uri) -or
                    $uri.Scheme -ne [Uri]::UriSchemeHttps -or
                    [string]::IsNullOrEmpty($uri.Host) -or
                    $uri.AbsolutePath -ne '/' -or
                    $uri.Query -or
                    $uri.Fragment -or
                    $uri.UserInfo) {
                    throw "'$_' must be an absolute HTTPS origin, such as https://adfs.contoso.com."
                }

                $true
            })]
        [string]$Url
    )

    begin {
        $beginOk = $false

        # Open or create HKLM\SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains.
        # To create a key with forward slashes in the name, must use .NET Microsoft.Win32.Registry API.
        $hklm = Get-Item 'Registry::HKLM'

        if (-not $hklm) {
            return
        }

        $authTrustedDomains = $null

        try {
            # CreateSubKey() creates or opens an existing key for write access.
            $authTrustedDomains = $hklm.CreateSubKey('SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains')
        }
        catch {
            Write-Error -Message "Failed to create or open registry key HKLM\SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains. $_" -Exception $_.Exception
        }

        $hklm.Dispose()
        $beginOk = $null -ne $authTrustedDomains
    }

    process {
        if (-not $beginOk) {
            return
        }

        # For a given URL, add one with trailing forward slash and one without.
        $UrlWithoutSlash = $Url.TrimEnd('/')
        $UrlWithSlash = "$UrlWithoutSlash/"

        foreach ($key in @($UrlWithSlash, $UrlWithoutSlash)) {
            # CreateSubKey() just return the key if the key already exists.
            $newKey = $authTrustedDomains.CreateSubKey($key)

            if ($newKey) {
                $newKey.Dispose()
            }
        }
    }

    end {
        if ($authTrustedDomains) {
            $authTrustedDomains.Dispose()
        }
    }
}

function Remove-AuthTrustedDomains {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('Name')]
        [ValidateScript({
                # Reject HTTP, relative URLs, paths, queries, credentials, backslashes, and repeated trailing slashes
                $uri = $null

                if ($_ -notmatch '^https://[^/?#]+/?$' -or
                    -not [Uri]::TryCreate($_, [UriKind]::Absolute, [ref]$uri) -or
                    $uri.Scheme -ne [Uri]::UriSchemeHttps -or
                    [string]::IsNullOrEmpty($uri.Host) -or
                    $uri.AbsolutePath -ne '/' -or
                    $uri.Query -or
                    $uri.Fragment -or
                    $uri.UserInfo) {
                    throw "'$_' must be an absolute HTTPS origin, such as https://adfs.contoso.com."
                }

                $true
            })]
        [string]$Url
    )

    begin {
        $beginOk = $false
        $regPath = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains\'

        if (-not (Test-Path -LiteralPath $regPath)) {
            Write-Log "Registry key $regPath does not exist"
            return
        }

        # To delete a key with forward slashes in the name, must use .NET Microsoft.Win32.Registry API.
        $hklm = Get-Item 'Registry::HKLM'

        if (-not $hklm) {
            return
        }

        $authTrustedDomains = $null

        try {
            $authTrustedDomains = $hklm.OpenSubKey('SOFTWARE\Policies\Microsoft\AAD\AuthTrustedDomains', <# writable #> $true)
        }
        catch {
            Write-Error -Message "Failed to open registry key $regPath. $_" -Exception $_.Exception
        }

        $hklm.Dispose()
        $beginOk = $null -ne $authTrustedDomains
    }

    process {
        if (-not $beginOk) {
            return
        }

        # For a given URL, remove one with trailing forward slash and one without.
        $UrlWithoutSlash = $Url.TrimEnd('/')
        $UrlWithSlash = "$UrlWithoutSlash/"

        foreach ($keyName in @($UrlWithSlash, $UrlWithoutSlash)) {
            $key = $null

            try {
                $key = $authTrustedDomains.OpenSubKey($keyName)

                if (-not $key) {
                    Write-Log "Registry key $keyName does not exist"
                    continue
                }

                $authTrustedDomains.DeleteSubKeyTree($keyName)
                Write-Log "Deleted $keyName"
            }
            catch {
                Write-Error "Failed to delete registry key: $keyName. $_"
            }
            finally {
                if ($key) {
                    $key.Dispose()
                }
            }
        }
    }

    end {
        if ($authTrustedDomains) {
            $authTrustedDomains.Dispose()
        }
    }
}

<#
.SYNOPSIS
    Enable on-premises Modern Auth using ADFS

.LINK
    Enabling Modern Auth in Exchange on-premises
    https://learn.microsoft.com/en-us/exchange/plan-and-deploy/post-installation-tasks/enable-modern-auth-in-exchange-server-on-premises#verify-modern-auth-flow

.EXAMPLE
    Enable-AdfsModernAuth -AdfsDomain 'adfs.contoso.com'
#>
function Enable-AdfsModernAuth {
    [CmdletBinding()]
    param (
        $User,
        [Parameter(Mandatory)]
        # ADFS domain such as adfs.contoso.com (No need to include "https://")
        [string]$AdfsDomain
    )

    # AdfsDomain cannot include "https://"
    if ($AdfsDomain -match '^https?://') {
        Write-Error "AdfsDomain cannot include 'https://'. Please provide only the domain, such as 'adfs.contoso.com'."
        return
    }

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $err = ($null = Add-AuthTrustedDomains -Url "https://$AdfsDomain") 2>&1 | Select-Object -First 1

    if ($err) {
        Write-Error -Message "Failed to add AuthTrustedDomains registry key for https://$AdfsDomain. $err" -Exception $err.Exception
        return
    }

    # Add Office Identity's EnableExchangeOnPremModernAuth
    $officeIdentity = Join-Path $userRegRoot 'SOFTWARE\Microsoft\Office\16.0\Common\Identity\'

    if (-not (Test-Path -LiteralPath $officeIdentity)) {
        $null = New-Item -Path $officeIdentity -Force
    }

    $err = ($null = Set-ItemProperty -Path $officeIdentity -Name 'EnableExchangeOnPremModernAuth' -Type DWord -Value 1) 2>&1 | Select-Object -First 1

    if ($err) {
        Write-Error -Message "Failed to set registry value 'EnableExchangeOnPremModernAuth' of $officeIdentity. $err" -Exception $err.Exception
        return
    }
}

<#
.SYNOPSIS
    Disable on-premises Modern Auth using ADFS

.LINK
    Enabling Modern Auth in Exchange on-premises
    https://learn.microsoft.com/en-us/exchange/plan-and-deploy/post-installation-tasks/enable-modern-auth-in-exchange-server-on-premises#verify-modern-auth-flow

.EXAMPLE
    Disable-AdfsModernAuth -AdfsDomain 'adfs.contoso.com'
#>
function Disable-AdfsModernAuth {
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    param (
        $User,
        [Parameter(Mandatory)]
        # ADFS domain such as adfs.contoso.com (No need to include "https://")
        [string]$AdfsDomain
    )

    # Validations
    if ($AdfsDomain -match '^https?://') {
        Write-Error "AdfsDomain cannot include 'https://'. Please provide only the domain, such as 'adfs.contoso.com'."
        return
    }

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    # This will prompt like:
    # > Performing the operation "Remove" on target "Machine-wide AuthTrustedDomain 'adfs.contoso.com'".
    $target = "Machine-wide AuthTrustedDomain '$AdfsDomain'"

    if (-not $PSCmdlet.ShouldProcess($target, 'Remove')) {
        return
    }

    $err = ($null = Remove-AuthTrustedDomains -Url "https://$AdfsDomain") 2>&1 | Select-Object -First 1

    if ($err) {
        Write-Error -Message "Failed to remove AuthTrustedDomains registry key for https://$AdfsDomain. $err" -Exception $err.Exception
        return
    }

    # Remove Office Identity's EnableExchangeOnPremModernAuth
    $officeIdentity = Join-Path $userRegRoot 'SOFTWARE\Microsoft\Office\16.0\Common\Identity\'

    if (-not (Test-Path -LiteralPath $officeIdentity)) {
        Write-Log "Registry key $officeIdentity does not exist"
        return
    }

    if (-not (Get-ItemProperty -Path $officeIdentity -Name 'EnableExchangeOnPremModernAuth' -ErrorAction SilentlyContinue)) {
        Write-Log "Registry value 'EnableExchangeOnPremModernAuth' does not exist in $officeIdentity"
        return
    }

    $err = ($null = Remove-ItemProperty -Path $officeIdentity -Name 'EnableExchangeOnPremModernAuth') 2>&1 | Select-Object -First 1

    if ($err) {
        Write-Error -Message "Failed to remove registry value 'EnableExchangeOnPremModernAuth' of $officeIdentity. $err" -Exception $err.Exception
        return
    }
}

<#
.SYNOPSIS
    Rename using a file handle
.NOTES
    The file handle MUST be opened with DELETE (0x00010000) access flag
#>
function Rename-FileByHandle {
    [CmdletBinding(PositionalBinding = $false)]
    param (
        [Parameter(Mandatory = $true, Position = 0)]
        [Microsoft.Win32.SafeHandles.SafeFileHandle]$FileHandle,
        [Parameter(Mandatory = $true)]
        [string]$NewPath,
        [switch]$ReplaceIfExists
    )

    # Since FILE_RENAME_INFO.RootDirectory is null below, the file path must be fully-qualified.
    if (-not [System.IO.Path]::IsPathRooted($NewPath)) {
        Write-Error "NewPath must be a fully qualified path"
        return
    }

    if ($FileHandle.IsInvalid -or $FileHandle.IsClosed) {
        Write-Error "FileHandle is invalid or closed"
        return
    }

    # FILE_RENAME_INFO layout:
    # https://learn.microsoft.com/en-us/windows/win32/api/winbase/ns-winbase-file_rename_info
    # Note: In 64-bit, BOOLEAN ReplaceIfExists and DWORD Flags (used for FileRenameInfoEx) are a union.
    # The union is 4 byte but padding is 4 bytes to satisfy the alignment requirement of the following HANDLE.
    # | Field           | 32-bit offset | 64-bit offset |
    # |-----------------|---------------|---------------|
    # | ReplaceIfExists | 0             | 0             |
    # | RootDirectory   | 4             | 8             |
    # | FileNameLength  | 8             | 16            |
    # | FileName        | 12            | 20            |
    $is64Bit = [IntPtr]::Size -eq 8
    $headerSize = if ($is64Bit) { 20 } else { 12 }

    $pathBytes = [System.Text.Encoding]::Unicode.GetBytes($NewPath)
    $pathBytesLength = $pathBytes.Length
    $totalSize = $headerSize + $pathBytesLength

    # Allocate unmanaged memory for FILE_RENAME_INFO buffer
    $buffer = New-Object Win32.SafeCoTaskMemFreeHandle -ArgumentList $totalSize

    try {
        # Write ReplaceIfExists (Offset 0)
        $replace = if ($ReplaceIfExists.IsPresent) { 1 } else { 0 }
        [System.Runtime.InteropServices.Marshal]::WriteInt32($buffer.DangerousGetHandle(), 0, $replace)

        # Write RootDirectory handle (Offset 8 for x64, Offset 4 for x86) - IntPtr.Zero for absolute path
        $rootDirOffset = if ($is64Bit) { 8 } else { 4 }
        [System.Runtime.InteropServices.Marshal]::WriteIntPtr($buffer.DangerousGetHandle(), $rootDirOffset, [IntPtr]::Zero)

        # Write FileNameLength in bytes (Offset 16 for x64, Offset 8 for x86)
        $nameLenOffset = if ($is64Bit) { 16 } else { 8 }
        [System.Runtime.InteropServices.Marshal]::WriteInt32($buffer.DangerousGetHandle(), $nameLenOffset, $pathBytesLength)

        # Copy the string bytes into the trailing FileName buffer area
        $fileNameOffset = if ($is64Bit) { 20 } else { 12 }
        [System.Runtime.InteropServices.Marshal]::Copy($pathBytes, 0, [IntPtr]::Add($buffer.DangerousGetHandle(), $fileNameOffset), $pathBytesLength)

        $success = [Win32.Kernel32]::SetFileInformationByHandle(
            $FileHandle,
            [Win32.Kernel32+FILE_INFO_BY_HANDLE_CLASS]::FileRenameInfo,
            $buffer.DangerousGetHandle(),
            [uint32]$totalSize
        )

        if (-not $success) {
            $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
            Write-Error -Message "SetFileInformationByHandle failed. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
        }
    }
    finally {
        if ($buffer) {
            $buffer.Dispose()
        }
    }
}

<#
.SYNOPSIS
    Compress a file using Deflate algorithm. With DestinationPath, compressed data is written to the given file path.
    Otherwise, it is outputted as a Base64 string.
#>
function Compress-File {
    [CmdletBinding(PositionalBinding = $false)]
    [OutputType([string])]
    param(
        [Parameter(Mandatory, Position = 0)]
        [ValidateNotNullOrEmpty()]
        # File path to compress
        [string]$Path,
        [ValidateNotNullOrEmpty()]
        [string]$DestinationPath,
        # Overwrite DestinationPath if it already exists
        [Switch]$Force,
        [System.IO.Compression.CompressionLevel]$CompressionLevel = [System.IO.Compression.CompressionLevel]::Optimal
    )

    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        Write-Error "Cannot find $Path"
        return
    }

    $Path = Convert-Path -LiteralPath $Path

    $outToFile = $PSBoundParameters.ContainsKey('DestinationPath')

    # When writing the compressed result to a file, first write to a temporary and then move/replace it to the final destination.
    # This is to avoid leaving a partially written file if the compression fails in the middle.
    if ($outToFile) {
        $DestinationPath = [IO.Path]::GetFullPath([IO.Path]::Combine($PWD.ProviderPath, $DestinationPath))

        # DestinationPath must be a file path, not a directory.
        if (Test-Path -LiteralPath $DestinationPath -PathType Container) {
            Write-Error "DestinationPath is a directory (`"$DestinationPath`"). Specify a file path."
            return
        }

        if (-not $Force -and (Test-Path -LiteralPath $DestinationPath -PathType Leaf)) {
            Write-Error "DestinationPath already exists (`"$DestinationPath`"). To overwrite, use -Force switch"
            return
        }

        # Prevent self-overwrite, just in case.
        if ($Path -eq $DestinationPath) {
            Write-Error "Path and DestinationPath cannot be the same"
            return
        }
    }

    $istream = $null
    $ostream = $null
    $deflate = $null
    $tempPath = $null
    $tempCreated = $false
    $succeeded = $false

    try {
        $istream = [IO.File]::OpenRead($Path)

        $ostream = if ($outToFile) {
            # Create a temporary file in the same directory as DestinationPath
            $tempPath = Join-Path ([IO.Path]::GetDirectoryName($DestinationPath)) "$([Guid]::NewGuid().ToString('N')).tmp"
            [IO.FileStream]::new($tempPath, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
            $tempCreated = $true
        }
        else {
            [IO.MemoryStream]::new()
        }

        $deflate = [IO.Compression.DeflateStream]::new(
            $ostream,
            $CompressionLevel,
            $false # LeaveOpen is false. Disposing deflate stream will also close the underlying stream (i.e. $ostream)
        )

        $istream.CopyTo($deflate)

        # Record success after Deflate finalization because data may not be written to the underlying stream until disposed.
        $deflate.Dispose()
        $deflate = $null

        # Replace or move the temp file to DestinationPath
        # Note: Strictly speaking, there's a race condition after the temp file is close above and used for move/replace below.
        # To avoid that, I need to keep the file handle (with DELETE access) open and use it to rename/move file using Win32 API SetFileInformationByHandle.
        # But that's an overkill for this scenario.
        if ($outToFile) {
            if (Test-Path -LiteralPath $DestinationPath -PathType Leaf) {
                if (-not $Force) {
                    Write-Error "DestinationPath already exists (`"$DestinationPath`"). To overwrite, use -Force switch"
                    return
                }

                # For the last param, $null cannot be used because param type is string and PowerShell converts $null to an empty string.
                # It'd fail like "MethodInvocationException: Exception calling "Replace" with "3" argument(s): "The path is empty. (Parameter 'path')"
                [IO.File]::Replace($tempPath, $DestinationPath, <# destinationBackupFileName #> [NullString]::Value)
            }
            else {
                # Move the temp file to DestinationPath
                [IO.File]::Move($tempPath, $DestinationPath)
            }
        }

        $succeeded = $true
    }
    catch {
        Write-Error -ErrorRecord $_
    }
    finally {
        if ($deflate) { try { $deflate.Dispose() } catch { Write-Error -ErrorRecord $_ } }
        if ($ostream) { try { $ostream.Dispose() } catch { Write-Error -ErrorRecord $_ } }
        if ($istream) { try { $istream.Dispose() } catch { Write-Error -ErrorRecord $_ } }

        # Just in case CopyTo() or Dispose() fails in the middle of write. Remove incomplete output file.
        if (-not $succeeded -and $tempCreated) {
            Remove-Item -LiteralPath $tempPath -Force -ErrorAction SilentlyContinue
        }
    }

    # Calling MemoryStream's ToArray() after being closed is safe:
    # https://learn.microsoft.com/en-us/dotnet/api/system.io.memorystream.toarray?
    # > This method works when the MemoryStream is closed.
    if ($succeeded -and -not $outToFile) {
        [Convert]::ToBase64String($ostream.ToArray())
    }
}

function Convert-Base64Url {
    [CmdletBinding()]
    [OutputType([byte[]])]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [string]$Base64Url
    )

    process {
        # Replace '-' with '+' and '_' with '/'
        $sb = New-Object System.Text.StringBuilder -ArgumentList $Base64Url
        $null = $sb.Replace('-', '+').Replace('_', '/')

        # Pad the string to make it a multiple of 4
        switch ($sb.Length % 4) {
            0 { break }
            2 { $null = $sb.Append('=='); break }
            3 { $null = $sb.Append('='); break }
            default { Write-Error "Invalid Base64Url string"; return }
        }

        [System.Convert]::FromBase64String($sb.ToString())
    }
}

<#
.SYNOPSIS
Helper command to recursively get registry key and its values.

.DESCRIPTION
Output object has the following properties:

- "KeyName"
- "Properties":PSCustomObject that contains key's properties (i.e. key values)
- Sub keys

Each subkey becomes a property.
e.g. For the following 'Outlook' key,

Outlook
    |- Profiles

The output object will have a property called "Profiles".
#>
function Get-RegistryChildItem {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        # Registry path
        [string]$Path
        # [switch]$IncludeRawItemProperty
    )

    if (-not (Test-Path $Path)) {
        Write-Error "Cannot find $Path"
        return
    }

    # Stack contains a hash table with "Parent" of type PSCustomObject and "Key" of type Microsoft.Win32.RegistryKey
    $stack = New-Object System.Collections.Generic.Stack[object]
    $stack.Push(@{Parent = $null; Key = (Get-Item $Path) })
    $root = $null

    while ($stack.Count -gt 0) {
        $node = $stack.Pop()
        $key = $node.Key
        $parent = $node.Parent

        $props = $key | Get-ItemProperty

        $obj = [PSCustomObject]@{
            PSPath     = $key.PSPath # $key.PSPath.SubString('Microsoft.PowerShell.Core\Registry::'.Length)
            Properties = $props
        }

        # Connect to its parent if exists; otherwise this is the root.
        if ($parent) {
            $(Add-Member -InputObject $parent -MemberType NoteProperty -Name $key.PSChildName -Value $obj) 2>&1 | Write-Log
        }
        else {
            $root = $obj
        }

        # Add child nodes with parent being the current object
        Get-ChildItem $key.PSPath | & {
            process { $stack.Push(@{Parent = $obj; Key = $_ }) }
        }

        $key.Dispose()
    }

    $root
}

function Get-OfficeIdentityConfig {
    [CmdletBinding()]
    param(
        [string]$User
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    Join-Path $userRegRoot 'Software\Microsoft\Office\16.0\Common\Identity' `
    | Get-ItemProperty -ErrorAction SilentlyContinue `
    | Select-Object -Property '*' -ExcludeProperty 'PSParentPath', 'PSChildName', 'PSProvider'
}

function Get-OfficeIdentity {
    [CmdletBinding()]
    param(
        [string]$User
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    $IdpMapping = @{
        0 = 'Unknown'
        1 = 'LiveId'
        2 = 'OrgId'
        3 = 'ActiveDirectory'
        4 = 'ADAL'
        5 = 'SSPI'
        6 = 'OAuth2'
        7 = 'Badger'
    }

    # Get the Office Identities
    $identities = Join-Path $userRegRoot 'Software\Microsoft\Office\16.0\Common\Identity\Identities\*' | Get-ItemProperty -ErrorAction SilentlyContinue

    if (-not $identities) {
        Write-Log "Cannot find Office Identities"
        return
    }

    # Add LastSwitchedTime in profile if avaialble.
    foreach ($id in $identities) {
        $lastSwitchedTime = Join-Path $userRegRoot 'Software\Microsoft\Office\16.0\Common\Identity\Profiles' | Join-Path -ChildPath $id.PSChildName `
        | Get-ItemProperty -Name 'LastSwitchedTime' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty 'LastSwitchedTime'

        if ($lastSwitchedTime) {
            $id | Add-Member -NotePropertyName 'LastSwitchedTime' -NotePropertyValue $lastSwitchedTime
        }
    }

    # Find the one with the latest LastSwitchedTime if any.
    $activeIdentity = $identities | Where-Object { $_.SignedOut -ne 1 -and $_.LastSwitchedTime -and $_.LastSwitchedTime -ne '1601-01-01T00:01:00Z' } `
    | Sort-Object 'LastSwitchedTime' -Descending | Select-Object -First 1

    if ($activeIdentity) {
        Write-Log "Found active identity $($activeIdentity.EmailAddress) based on active profile"
    }
    else {
        # If there is no active profile, then pick one with LiveId, OrgId, or ADAL
        $activeIdentity = $identities `
        | Where-Object { $_.SignedOut -ne 1 -and ($IdpMapping[$_.IdP] -eq 'LiveId' -or $IdpMapping[$_.IdP] -eq 'OrgId' -or $IdpMapping[$_.IdP] -eq 'ADAL') } `
        | Select-Object -First 1

        if ($activeIdentity) {
            Write-Log "Found active identity $($activeIdentity.EmailAddress) based on IdP $($IdpMapping[$activeIdentity.IdP])"
        }
        else {
            $activeIdentity = $identities | Where-Object { $_.SignedOut -ne 1 } | Select-Object -First 1

            if ($activeIdentity) {
                Write-Log "Found active identity $($activeIdentity.EmailAddress) based on not SignedOut"
            }
            else {
                Write-Log "There is no active identity"
            }
        }
    }

    foreach ($identity in $identities) {
        [PSCustomObject]@{
            Profile          = $identity.PSChildName
            LastSwitchedTime = $identity.LastSwitchedTime
            IsActive         = $identity -eq $activeIdentity
            EmailAddress     = $identity.EmailAddress
            FriendlyName     = $identity.FriendlyName
            HomeTenantId     = $identity.HomeTenantId
            SigninName       = $identity.SigninName
            IdP              = $IdpMapping[$identity.IdP]
            SignedOut        = $identity.SignedOut -eq 1
            # Persisted      = $identity.Persisted -eq 1
        }
    }
}

# Get ConnectedExperience state from the Office's roaming settings.
function Get-ConnectedExperience {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Identity
    )

    if (-not $userRegRoot) {
        $userRegRoot = Get-UserRegistryRoot

        if (-not $userRegRoot) {
            return
        }
    }

    # Check Office's roaming settings.
    $roamingSettingsPath = Join-Path $userRegRoot 'Software\Microsoft\Office\16.0\Common\Roaming\Identities' `
    | Join-Path -ChildPath $Identity | Join-Path -ChildPath 'Settings\1272\{00000000-0000-0000-0000-000000000000}'

    if (-not (Test-Path $roamingSettingsPath)) {
        Write-Log "Cannot find roaming settings for $Identity" -Category Warning
        return
    }

    # If PendingChanges is available, use it.
    $pendingChanges = Join-Path $roamingSettingsPath 'PendingChanges' | Get-ItemProperty -Name 'Data' -ErrorAction SilentlyContinue

    if ($pendingChanges) {
        $data = $pendingChanges.Data
    }
    else {
        $roamingSetings = Get-ItemProperty $roamingSettingsPath -Name 'Data' -ErrorAction SilentlyContinue
        $data = $roamingSetings.Data
    }

    if ($data) {
        $value = [BitConverter]::ToInt32($data, 0)
    }
    else {
        Write-Log "There is no roaming data for $Identity"
    }

    # 1 == Enabled, 2 == Disabled
    switch ($value) {
        1 { $enabled = $true; break; }
        2 { $enabled = $false; break; }
        default { $enabled = $null }
    }

    [PSCustomObject]@{
        Enabled        = $enabled
        PendingChanges = $null -ne $pendingChanges
    }
}

function Get-OneAuthAccount {
    [CmdletBinding()]
    param(
        [string]$User
    )

    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        return
    }

    Join-Path $localAppdata 'Microsoft\OneAuth\accounts\*' `
    | Get-ChildItem -ErrorAction SilentlyContinue -File -Exclude 'OneAuthAccounts.zip' | & {
        param([Parameter(ValueFromPipeline)]$file)
        process {
            try {
                Get-Content $file.FullName -Encoding UTF8 | ConvertFrom-Json
            }
            catch {
                Write-Error -Message "Failed to parse $($file.FullName)" -Exception $_.Exception
            }
        }
    }
}

function Save-OneAuthAccount {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Path,
        [string]$User
    )

    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        return
    }

    $src = Join-Path $localAppdata 'Microsoft\OneAuth\accounts'
    Save-Item -Path $src -Destination $Path
}

function Remove-OneAuthAccount {
    [CmdletBinding()]
    param(
        [string]$User
    )

    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        return
    }

    Join-Path $localAppdata 'Microsoft\OneAuth\accounts\*' | Remove-Item
}

<#
Use policy settings to manage privacy controls for Microsoft 365 Apps for enterprise
https://learn.microsoft.com/en-us/deployoffice/privacy/manage-privacy-controls

| Policy setting                                                                     | Registry setting                   | Values                          |
| ---------------------------------------------------------------------------------- | ---------------------------------- | ------------------------------- |
| Configure the level of client software diagnostic data sent by Office to Microsoft | SendTelemetry                      | 1=Required 2=Optional 3=Neither |
| Allow the use of connected experiences in Office that analyze content              | UserContentDisabled                | 1=Enabled 2=Disabled            |
| Allow the use of connected experiences in Office that download online content      | DownloadContentDisabled            | 1=Enabled 2=Disabled            |
| Allow the use of additional optional connected experiences in Office               | ControllerConnectedServicesEnabled | 1=Enabled 2=Disabled            |
| Allow the use of connected experiences in Office                                   | DisconnectedState                  | 1=Enabled 2=Disabled            |
#>
function Get-PrivacyPolicy {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $privacyPolicyPath = Join-Path $userRegRoot 'Software\Policies\Microsoft\office\16.0\common\privacy'

    if (Test-Path $privacyPolicyPath) {
        $privacyPolicy = Get-ItemProperty $privacyPolicyPath -ErrorAction SilentlyContinue

        # Convert 1 -> $true, 2 -> $false, else $null
        $converter = {
            param($value)
            switch ($value) {
                1 { $true; break }
                2 { $false; break }
                default { $null }
            }
        }

        [PSCustomObject]@{
            ConnectedExperiencesEnabled        = & $converter $privacyPolicy.DisconnectedState
            # "Additional connected experiences"
            ControllerConnectedServicesEnabled = & $converter $privacyPolicy.ControllerConnectedServicesEnabled
            # Despite the name, 2 means disabled.
            DownloadedContentEnabled           = & $converter $privacyPolicy.DownloadContentDisabled
            UserContentEnabled                 = & $converter $privacyPolicy.UserContentDisabled
            Path                               = $privacyPolicyPath.Substring(10)
        }
    }
}

<#
.SYNOPSIS
Get Alternate ID support configuration.
https://docs.microsoft.com/en-us/windows-server/identity/ad-fs/operations/configuring-alternate-login-id#step-3-configure-registry-for-impacted-users-using-group-policy
#>
function Get-AlternateId {
    [CmdletBinding()]
    param(
        [string]$User
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    $domainHint = Join-Path $userRegRoot 'Software\Microsoft\AuthN' `
    | Get-ItemProperty -Name 'DomainHint' -ErrorAction SilentlyContinue `
    | Select-Object -ExpandProperty 'DomainHint'

    $enableAlternateIdSupport = Join-Path $userRegRoot 'Software\Microsoft\Office\16.0\Common\Identity' `
    | Get-ItemProperty -Name 'EnableAlternateIdSupport' -ErrorAction SilentlyContinue `
    | Select-Object -ExpandProperty 'EnableAlternateIdSupport'

    if ($domainHint) {
        # Split (e.g., "fs.test.contoso.com" -> "contoso.com" & "fs.test")
        $domains = $domainHint.Split('.')

        if ($domains.Count -ge 2) {
            $root = "$($domains[$domains.Count - 2]).$($domains[$domains.Count - 1])"
        }
        else {
            $root = $domainHint
        }

        $domainZone = Join-Path $userRegRoot "Software\Microsoft\Windows\CurrentVersion\Internet Settings\ZoneMap\Domains\$root" `
        | Get-ChildItem -ErrorAction SilentlyContinue `
        | Get-ItemProperty -ErrorAction SilentlyContinue `
        | & {
            process {
                $hostName = "$($_.PSChildName).$domainHint"
                $property = $_ | Split-ItemProperty | Select-Object -First 1
                $zoneId = $property.Value

                $zoneDisplayName = Join-Path $userRegRoot "Software\Microsoft\Windows\CurrentVersion\Internet Settings\Zones" `
                | Join-Path -ChildPath $zoneId `
                | Get-ItemProperty -Name 'DisplayName' -ErrorAction SilentlyContinue `
                | Select-Object -ExpandProperty 'DisplayName'

                [PSCustomObject]@{
                    HostName        = $hostName
                    Protocol        = $property.Name
                    ZoneId          = $property.Value
                    ZoneDisplayName = $zoneDisplayName
                }
            }
        }
    }

    [PSCustomObject]@{
        DomainHint                 = $domainHint
        EnableAlternateIdSupport   = $enableAlternateIdSupport
        InternetSettingsDomainZone = $domainZone
    }
}

function Get-UseOnlineContent {
    [CmdletBinding()]
    param (
        [string]$User
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    $major = $officeInfo.Version.Split('.')[0]

    & {
        "Software\Microsoft\Office\$major.0\Common\Internet"
        "Software\Policies\Microsoft\office\$major.0\common\Internet"
    }`
    | Join-Path -Path $userRegRoot -ChildPath { $_ } `
    | Get-ItemProperty -Name 'UseOnlineContent' -ErrorAction SilentlyContinue `
    | Split-ItemProperty
}

function Get-AutodiscoverConfig {
    [CmdletBinding()]
    param (
        [string]$User
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    $major = $officeInfo.Version.Split('.')[0]

    & {
        "Software\Microsoft\Office\$major.0\Outlook\AutoDiscover"
        "Software\Policies\Microsoft\Office\$major.0\Outlook\AutoDiscover"
        "Software\Microsoft\Exchange"
        "Software\Policies\Microsoft\Exchange"
    } `
    | Join-Path -Path $userRegRoot -ChildPath { $_ } `
    | Get-ItemProperty -Name 'Exclude*', 'Prefer*', '*Autodiscover*', 'ZeroConfigExchange*' -ErrorAction SilentlyContinue `
    | Split-ItemProperty
}

$Script:AutodiscoverConfigNames = @(
    'ExcludeHttpsRootDomain', 'ExcludeHttpsAutoDiscoverDomain', 'ExcludeHttpRedirect',
    'PreferProvidedEmailInAutoDiscoverAuthPrompts', 'PreferLocalXML', 'ExcludeScpLookup',
    'ExcludeSrvRecord', 'ExcludeLastKnownGoodURL', 'ExcludeExplicitO365Endpoint'
)

function Add-AutodiscoverConfig {
    [CmdletBinding()]
    [OutputType([void])]
    param(
        [string]$User,
        # Keep in sync with $Script:AutodiscoverConfigNames
        [Parameter(Mandatory)]
        [ValidateSet('ExcludeHttpsRootDomain', 'ExcludeHttpsAutoDiscoverDomain', 'ExcludeHttpRedirect', 'PreferProvidedEmailInAutoDiscoverAuthPrompts', 'PreferLocalXML', 'ExcludeScpLookup', 'ExcludeSrvRecord', 'ExcludeLastKnownGoodURL', 'ExcludeExplicitO365Endpoint')]
        [string[]]$Name
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    $major = $officeInfo.Version.Split('.')[0]
    $autoDPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\AutoDiscover"

    if (-not (Test-Path $autoDPath)) {
        $null = New-Item -Path $autoDPath -Force -ErrorAction Stop
    }

    foreach ($regName in $Name) {
        $null = New-ItemProperty $autoDPath -Name $regName -Value 1 -PropertyType ([Microsoft.Win32.RegistryValueKind]::DWord) -Force
    }
}

function Remove-AutodiscoverConfig {
    [CmdletBinding(DefaultParameterSetName = 'Individual')]
    [OutputType([void])]
    param(
        [string]$User,
        # Keep in sync with $Script:AutodiscoverConfigNames
        [Parameter(ParameterSetName = 'Individual', Mandatory)]
        [ValidateSet('ExcludeHttpsRootDomain', 'ExcludeHttpsAutoDiscoverDomain', 'ExcludeHttpRedirect', 'PreferProvidedEmailInAutoDiscoverAuthPrompts', 'PreferLocalXML', 'ExcludeScpLookup', 'ExcludeSrvRecord', 'ExcludeLastKnownGoodURL', 'ExcludeExplicitO365Endpoint')]
        [string[]]$Name,
        [Parameter(ParameterSetName = 'All', Mandatory)]
        [switch]$All
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    $major = $officeInfo.Version.Split('.')[0]
    $autoDPath = Join-Path $userRegRoot "Software\Microsoft\Office\$major.0\Outlook\AutoDiscover"

    if (-not (Test-Path $autoDPath)) {
        # "Remove everything" against a nonexistent key is a no-op, not a warning-worthy condition.
        if ($PSCmdlet.ParameterSetName -eq 'Individual') {
            Write-Warning "$autoDPath does not exist"
        }

        return
    }

    $autoDProps = Get-ItemProperty $autoDPath

    if ($All) {
        $Name = $Script:AutodiscoverConfigNames
    }

    foreach ($regName in $Name) {
        if ($null -eq $autoDProps.$regName) {
            if ($PSCmdlet.ParameterSetName -eq 'Individual') {
                Write-Warning "$regName does not exist"
            }

            continue
        }

        $err = $(Remove-ItemProperty $autoDPath -Name $regName) 2>&1 | Select-Object -First 1

        if ($err) {
            Write-Error -Message "Failed to remove $regName from $autoDPath. $err" -Exception $err.Exception
        }
    }
}

<#
.SYNOPSIS
Take an output of Get-ItemProperty and split its properties into objects with Name, Value, and Path.
#>
function Split-ItemProperty {
    [CmdletBinding()]
    param(
        [Parameter(ValueFromPipeline = $true)]
        [PSCustomObject]$Property,
        [string[]]$ExcludeProperty = @('PSPath', 'PSParentPath', 'PSChildName', 'PSProvider')
    )

    process {
        $Property | Get-Member -MemberType NoteProperty, Property | & {
            param([Parameter(ValueFromPipeline = $true)]$memberDefinition)
            process {
                if ($memberDefinition.Name -in $ExcludeProperty) {
                    return
                }

                [PSCustomObject]@{
                    Name  = $memberDefinition.Name
                    Value = $Property."$($memberDefinition.Name)"
                    Path  = $Property | Convert-Path -ErrorAction SilentlyContinue
                }
            }
        }
    }
}

function Get-SocialConnectorConfig {
    [CmdletBinding()]
    param (
        [string]$User
    )

    $userRegRoot = Get-UserRegistryRoot $User

    if (-not $userRegRoot) {
        return
    }

    & {
        'Software\Microsoft\Office\Outlook\SocialConnector'
        'Software\Policies\Microsoft\Office\Outlook\SocialConnector'
    } `
    | Join-Path -Path $userRegRoot -ChildPath { $_ } `
    | Get-ItemProperty -Name 'DownloadDetailsFromAd' -ErrorAction SilentlyContinue `
    | Split-ItemProperty
}

function Get-ImageFileExecutionOptions {
    [CmdletBinding()]
    param()

    Get-ItemProperty 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Image File Execution Options\*' `
    | Select-Object -Property @{N = 'ImageName'; E = { $_.PSChildName } }, '*', @{N = 'Path'; E = { $_.PSPath.SubString(36) } } -ExcludeProperty 'PSParentPath', 'PSProvider', 'PSPath', 'PSChildName'
}

function Get-SessionManager {
    [CmdletBinding()]
    param()

    Get-ItemProperty 'Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Session Manager' `
    | Select-Object -Property '*' -ExcludeProperty 'PSParentPath', 'PSProvider'
}

function Set-ThreadCulture {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Culture
    )

    try {
        $newCulture = [System.Globalization.CultureInfo]::CreateSpecificCulture($Culture)

        # If CurrentUICulture is already the target culture, no need to change.
        if ($newCulture -eq [System.Threading.Thread]::CurrentThread.CurrentUICulture) {
            Write-Log "CurrentUICulture is already $Culture"
            return
        }

        # Save the current culture, but do not overwrite the saved value so that it can be reset to the original value later.
        if (-not $Script:SavedCulture) {
            $Script:SavedCulture = [System.Threading.Thread]::CurrentThread.CurrentCulture
        }

        if (-not $Script:SavedUICulture) {
            $Script:SavedUICulture = [System.Threading.Thread]::CurrentThread.CurrentUICulture
        }

        [System.Threading.Thread]::CurrentThread.CurrentCulture = $newCulture
        [System.Threading.Thread]::CurrentThread.CurrentUICulture = $newCulture

        # For Windows PowerShell, changing CurrentThread.CurrentCulture & CurrentUICulture is not enough. NativeCultureResolver.m_Culture & m_uiCulture must be changed also.
        # For PowerShell 7 or greater, no need to to this. NativeCultureResolver doesn't even have m_Culture & m_uiCulture fields anymore.
        # https://stackoverflow.com/questions/19869627/forcing-powershell-errors-output-in-english-on-localized-systems/59118816#comment140586911_59118816
        if ($PSVersionTable.PSVersion.Major -ge 7) {
            Write-Log "Skipping NativeCultureResolver's m_Culture & m_uiCulture because PowerShell version is 7 or greater (PSVersion:$($PSVersionTable.PSVersion))"
            return
        }

        $cultureResolverType = [System.Reflection.Assembly]::Load('System.Management.Automation').GetType('Microsoft.PowerShell.NativeCultureResolver')
        $cultureResolverType.GetField('m_Culture', 'NonPublic, Static').SetValue($null, $newCulture)
        $cultureResolverType.GetField('m_uiCulture', 'NonPublic, Static').SetValue($null, $newCulture)
    }
    catch {
        Write-Error -Message "Set-ThreadCulture failed" -Exception $_.Exception
    }
}

function Reset-ThreadCulture {
    [CmdletBinding()]
    param()

    try {
        $cultureResolverType = [System.Reflection.Assembly]::Load('System.Management.Automation').GetType('Microsoft.PowerShell.NativeCultureResolver')

        if ($Script:SavedCulture) {
            [System.Threading.Thread]::CurrentThread.CurrentCulture = $Script:SavedCulture

            if ($PSVersionTable.PSVersion.Major -lt 7) {
                $cultureResolverType.GetField('m_Culture', 'NonPublic, Static').SetValue($null, $Script:SavedCulture)
            }

            $Script:SavedCulture = $null
        }

        if ($Script:SavedUICulture) {
            [System.Threading.Thread]::CurrentThread.CurrentUICulture = $Script:SavedUICulture

            if ($PSVersionTable.PSVersion.Major -lt 7) {
                $cultureResolverType.GetField('m_uiCulture', 'NonPublic, Static').SetValue($null, $Script:SavedUICulture)
            }

            $Script:SavedUICulture = $null
        }
    }
    catch {
        Write-Error -Message "Reset-ThreadCulture failed" -Exception $_.Exception
    }
}

<#
.SYNOPSIS
    Download ZoomIt
#>
function Download-ZoomIt {
    [CmdletBinding()]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    param(
        [Parameter(Mandatory = $true)]
        # Path to save zoomIt
        [string]$Path
    )

    $url = 'https://download.sysinternals.com/files/ZoomIt.zip'
    $zoomItZip = Join-Path $Path 'ZoomIt.zip'

    $err = $($null = Download-File -Uri $url -OutFile $zoomItZip) 2>&1 | Select-Object -First 1

    if (-not (Test-Path $zoomItZip)) {
        Write-Error -ErrorRecord $err
        return
    }

    # Expand ZIP file and remove it
    $err = $($null = Expand-Archive $zoomItZip -DestinationPath $Path) 2>&1

    if (-not $err) {
        Remove-Item $zoomItZip
    }
}

<#
.SYNOPSIS
    Helper function to find a ZoomIt Executable from the given folder (including its subfolders)
#>
function Select-ZoomItExe {
    [OutputType([string])]
    param(
        [string]$SearchPath
    )

    $zoomItExes = @(
        Join-Path $SearchPath 'ZoomIt*.exe' | Get-ChildItem -Recurse -ErrorAction SilentlyContinue | & {
            process {
                [PSCustomObject]@{
                    FullName     = $_.FullName
                    Architecture = $_ | Get-ImageInfo -ErrorAction SilentlyContinue | Select-Object -ExpandProperty 'Architecture'
                }
            }
        }
    )

    # For x64, prefer 64-bit version of ZoomIt (ZoomIt64.exe)
    if ($env:PROCESSOR_ARCHITECTURE -eq 'AMD64') {
        $x64Exe = $zoomItExes | Where-Object { $_.Architecture -eq 'x64' } | Select-Object -First 1 -ExpandProperty 'FullName'

        if ($x64Exe) {
            return $x64Exe
        }
    }

    # Otherwise, select x86 version if any (ignore one for ARM)
    $zoomItExes | Where-Object { $_.Architecture -eq 'x86' } | Select-Object -First 1 -ExpandProperty 'FullName'
}

<#
.SYNOPSIS
    Start recording by using ZoomIt
#>
function Start-Recording {
    [CmdletBinding()]
    param(
        # Path to download ZoomIt if necessary
        [string]$ZoomItDownloadPath,
        # Path to look for zoomit executable, including subfolders
        [string]$ZoomItSearchPath
    )

    # To use ZoomIt's recording feature, OS version must be greater than Win10 1903 (Build 18362)
    $os = Get-CimInstance Win32_OperatingSystem

    try {
        $version = [System.Version]$os.Version

        if (-not ($version.Major -ge 10 -and $version.Build -ge 18362)) {
            Write-Error "Windows version $($os.Version) is not supported"
            return
        }
    }
    finally {
        $os.Dispose()
    }

    $zoomItExe = $null

    # Find the running instance of zoomit if exists and check if its version is >= 6 (Recording feature is available since version 6)
    $zoomIt = Get-Process 'ZoomIt*' | Select-Object -First 1

    if ($zoomIt) {
        $prop = Get-ItemProperty $zoomIt.Path -ErrorAction SilentlyContinue
        $version = [System.Version]$prop.VersionInfo.FileVersion

        if ($version.Major -ge 6) {
            $zoomItExe = $zoomIt.Path
            Write-Log "Found a running instance of $($zoomIt.Path) (version:$($prop.VersionInfo.FileVersion))"
        }
        else {
            Write-Error "$($zoomIt.Name) is running, but its version is older than 6 (version found:$version)"
            $zoomIt.Dispose()
            return
        }
    }

    # Next, look for zoomIt executable under the given path (including subfolders)
    if (-not $zoomItExe -and $ZoomItSearchPath) {
        $zoomItExe = Select-ZoomItExe $ZoomItSearchPath
    }

    # If still not found, try to download.
    $downloaded = $false

    if (-not $zoomItExe -and $ZoomItDownloadPath) {
        Write-Log "Downloading ZoomIt"
        $err = ($null = Download-ZoomIt -Path $ZoomItDownloadPath) 2>&1 | Select-Object -First 1

        if ($err) {
            Write-Error -ErrorRecord $err
            return
        }

        $downloaded = $true
        $zoomItExe = Select-ZoomItExe $ZoomItDownloadPath
    }

    if (-not $zoomItExe) {
        Write-Error "Cannot find ZoomIt executable"
        return
    }

    # Check Authenticode Signature
    if (-not (Test-AuthenticodeSignature $zoomItExe -SignerCertificateSubjectPattern '^CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US$')) {
        return
    }

    Unblock-File $zoomItExe
    $started = $false

    # If there was no running instance, start it.
    if (-not $zoomIt) {
        # Configure "OptionsShown" registry value so that zoomit's option won't be displayed.
        $zoomItPath = 'Registry::HKEY_CURRENT_USER\Software\Sysinternals\ZoomIt'

        if (-not (Test-Path $zoomItPath)) {
            $null = New-Item -Path $zoomItPath -Force
        }

        # Create or set "OptionsShown" to 1
        $null = Set-ItemProperty -Path $zoomItPath -Name 'OptionsShown' -Value 1

        # Start ZoomIt
        Write-Log "Starting $zoomItExe"
        $zoomIt = Start-Process $zoomItExe -ArgumentList '/AcceptEula' -PassThru
        $started = $true
        Write-Log -Message "$($zoomIt.Name) (PID:$($zoomIt.Id)) has started"

        # Wait a little;otherwise zoomIt does not handle Ctrl+5
        # Inherent race condition here because I don't know when ZoomIt becomes ready to accept Ctrl+5. But I cannot send Ctrl+5 multiple times because it will toggle recording on/off.
        # For now, 3 seconds seems to be long enough.
        Start-Sleep -Seconds 3
    }

    # Send Ctrl+5 keyboard input to start recording
    $ctrl5Sent = $false

    try {
        Write-Log "Sending Ctrl+5 to start recording"
        [Win32.User32]::SendCtrl5()
        $ctrl5Sent = $true
    }
    catch {
        Write-Error -Message "Win32.User32.SendCtrl5 failed" -Exception $_.Exception
    }

    # Wait for ZoomIt to start writing to %TEMP%\ZoomIt\zoomit.mp4
    if ($ctrl5Sent) {
        $tempPath = Join-Path $env:TEMP 'ZoomIt\zoomit.mp4'
        $interval = [TimeSpan]::FromMilliseconds(500)
        $maxRetry = 6
        $recordingStarted = $false

        for ($i = 0; $i -lt $maxRetry; ++$i) {
            Start-Sleep -Milliseconds $interval.TotalMilliseconds

            # Check if ZoomIt has started writing to %TEMP%\ZoomIt\zoomit.mp4. This file will be removed by ZoomIt when recording is stopped.
            if (Test-Path $tempPath) {
                $recordingStarted = $true

                [PSCustomObject]@{
                    Downloaded = $downloaded
                    Started    = $started
                }

                break
            }
        }

        if (-not $recordingStarted) {
            Write-Error "Failed to start recording"

            if ($started -and -not $zoomIt.HasExited) {
                $zoomIt.Kill()
            }
        }
    }

    if ($zoomIt) {
        $zoomIt.Dispose()
    }
}

<#
.SYNOPSIS
    Stop recording.

.NOTES
    This does not kill ZoomIt.
#>
function Stop-Recording {
    [CmdletBinding()]
    param()

    # Make sure zoomit is running.
    $zoomIt = Get-Process -Name 'ZoomIt*' | Select-Object -First 1

    if ($zoomIt) {
        Write-Log "$($zoomIt.Name) (PID:$($zoomIt.Id)) is found"
    }
    else {
        Write-Error "Cannot find a running instance of ZoomIt"
        return
    }

    # Send Ctrl+5 to stop recording.
    try {
        [Win32.User32]::SendCtrl5()
    }
    catch {
        Write-Error -Message "Win32.User32.SendCtrl5 failed" -Exception $_.Exception
    }

    if ($zoomIt) {
        # There's a situation where ZoomIt consumes a lot of memory (> 1GB), and in this case Ctrl-5 does not show "Save As" dialog.
        # * Usually ~400MB is Ok.
        # No wordaround but memory usage is a hint. For now, just log the memory usage for a post-mortem analysis.
        Write-Log "ZoomIt PrivateMemorySize64:$(Format-ByteSize $zoomIt.PrivateMemorySize64), WorkingSet64:$(Format-ByteSize $zoomIt.WorkingSet64)"

        $zoomIt.Dispose()
    }
}

function Get-ImageInfo {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        $Path
    )

    process {
        try {
            $stream = [System.IO.File]::OpenRead($Path)

            #  Bail if size is 0
            if ($stream.Length -eq 0) {
                Write-Error "The file size is 0"
                return
            }

            $reader = New-Object System.IO.BinaryReader $stream

            # Read IMAGE_DOS_HEADER. The first 2 bytes is "MZ" (0x5a4d)
            $magic = $reader.ReadUInt16()

            if ($magic -ne 0x5a4d) {
                Write-Error "This is not an executable image"
                return
            }

            # Get NT header offset at 0x3c from the beginning.
            $null = $reader.ReadBytes(0x3c - 2)
            $offsetToNTHeader = $reader.ReadUInt32()

            $reader.BaseStream.Position = $offsetToNTHeader

            # Make sure the signature is 0x00004550
            $signature = $reader.ReadUInt32()

            if ($signature -ne 0x4550) {
                Write-Error "Wrong signature for IMAGE_NT_HEADERS32"
                return
            }

            # The first 2 bytes of IMAGE_FILE_HEADER is the machine architecture
            # https://learn.microsoft.com/en-us/windows/win32/api/winnt/ns-winnt-image_file_header
            $machine = $reader.ReadUInt16()

            $arch = switch ($machine) {
                0x014c { 'x86'; break }
                0x0200 { 'IA64'; break }
                0x8664 { 'x64'; break }
                0xaa64 { 'ARM64'; break }
                default { 'Unknown'; break }
            }

            # Skip next 16 bytes: NumberOfSections (2 bytes), TimeDateStamp (4), PointerToSymbolTable (4), NumberOfSymbols (4), SizeOfOptionalHeader (2)
            $null = $reader.ReadBytes(16)

            $characteristics = $reader.ReadUInt16()

            [PSCustomObject]@{
                Architecture    = $arch
                Characteristics = [Win32.IMAGE_FILE_HEADER]$characteristics
            }
        }
        catch {
            Write-Error -ErrorRecord $_
        }
        finally {
            if ($reader) {
                $reader.Close()
            }

            if ($stream) {
                $stream.Close()
            }
        }
    }
}

function Get-SymbolInfo {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, ValueFromPipeline)]
        [string]$Path
    )

    process {
        if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
            Write-Error "Cannot find $Path"
            return
        }

        $Path = Convert-Path -LiteralPath $Path

        $info = New-Object Win32.Dbghelp+SYMSRV_INDEX_INFOW
        $info.sizeofstruct = [System.Runtime.InteropServices.Marshal]::SizeOf([type]'Win32.Dbghelp+SYMSRV_INDEX_INFOW')

        $success = [Win32.Dbghelp]::SymSrvGetFileIndexInfoW($Path, [ref]$info, <#reserved#> 0)

        if ($success) {
            [PSCustomObject]@{
                Path      = $Path
                File      = $info.file
                Stripped  = $info.stripped
                TimeStamp = $info.timestamp
                Size      = $info.size
                DbgFile   = $info.dbgfile
                PdbFile   = $info.pdbfile
                Guid      = $info.guid
                Sig       = $info.sig
                Age       = $info.age
            }
        }
        else {
            $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([System.Runtime.InteropServices.Marshal]::GetLastWin32Error())
            Write-Error -Message "SymSrvGetFileIndexInfoW failed for $Path. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
        }
    }
}

function Get-NetSymbolInfo {
    [CmdletBinding()]
    param()

    & {
        'C:\Windows\System32\winhttp.dll'
        'C:\Windows\System32\wininet.dll'
        'C:\Windows\System32\webio.dll'
        'C:\Windows\SysWOW64\winhttp.dll'
        'C:\Windows\SysWOW64\wininet.dll'
        'C:\Windows\SysWOW64\webio.dll'
    } | Get-SymbolInfo
}

function Get-OfficeSymbolInfo {
    [CmdletBinding()]
    param()

    $officeInfo = Get-OfficeInfo

    if (-not $officeInfo) {
        return
    }

    if (-not $officeInfo.OutlookMapi) {
        Write-Error "OfficeInfo is missing OutlookMapi property"
        return
    }

    # e.g. officePath looks like "C:\Program Files\Microsoft Office\root\Office16"
    $officePath = Split-Path $officeInfo.OutlookMapi -Parent

    $sharedPath = switch ($officeInfo.Architecture) {
        'x64' { Join-Path $officeInfo.InstallPath 'root\vfs\ProgramFilesCommonX64\Microsoft Shared\OFFICE16' }
        'x86' { Join-Path $officeInfo.InstallPath 'root\vfs\ProgramFilesCommonX86\Microsoft Shared\OFFICE16' }
        default {
            Write-Error "OfficeInfo.Architecture, $($officeInfo.Architecture), is not recognized"
            return
        }
    }

    & {
        Join-Path $officePath 'emsmdb32.dll'
        Join-Path $officePath 'mspst32.dll'
        Join-Path $officePath 'olmapi32.dll'
        Join-Path $officePath 'osf.dll'
        Join-Path $officePath 'osf99.dll'
        Join-Path $officePath 'outlook.exe'
        Join-Path $officePath 'wwlib.dll'

        Join-Path $sharedPath 'mso.dll'
        Join-Path $sharedPath 'mso20win32client.dll'
        Join-Path $sharedPath 'mso30win32client.dll'
        Join-Path $sharedPath 'mso40uiwin32client.dll'
        Join-Path $sharedPath 'mso50win32client.dll'
        Join-Path $sharedPath 'mso98win32client.dll'
    } | Get-SymbolInfo
}

function Get-PresentationMode {
    [CmdletBinding()]
    param()

    $state = [Win32.Shell32+QUERY_USER_NOTIFICATION_STATE]::QUNS_NOT_PRESENT
    $hr = [Win32.Shell32]::SHQueryUserNotificationState([ref]$state)

    if ($hr -gt 0) {
        Write-Error "SHQueryUserNotificationState failed with $hr"
        return
    }

    $PAGE_READONLY = 2;
    $fileMap = 'Local\FullScreenPresentationModeInfo'

    [Win32.SafeFileMappingHandle]$handle = [Win32.Kernel32]::OpenFileMappingW($PAGE_READONLY, $false, $fileMap)

    $fileMapExist = -not $handle.IsInvalid
    $handle.Dispose()

    if ($state -ne [Win32.Shell32+QUERY_USER_NOTIFICATION_STATE]::QUNS_ACCEPTS_NOTIFICATIONS -and $state -ne [Win32.Shell32+QUERY_USER_NOTIFICATION_STATE]::QUNS_QUIET_TIME) {
        $isPresentationMode = $true
    }
    else {
        $isPresentationMode = $fileMapExist
    }

    [PSCustomObject]@{
        User                     = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        IsPresentationMode       = $isPresentationMode
        NotificationState        = $state
        PresentationFileMapExist = $fileMapExist
    }
}

function Get-AADBrokerPlugin {
    [CmdletBinding()]
    param()

    # Get-AppxPackage could throw a terminating error
    try {
        Get-AppxPackage -Name 'Microsoft.AAD.BrokerPlugin'
    }
    catch {
        Write-Error -Message "Get-AppxPackage Microsoft.AAD.BrokerPlugin threw a terminating error" -Exception $_.Exception
    }
}

function Add-LoopbackExempt {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory = $true)]
        [string]$PackageFamilyName
    )

    if (-not (Get-Command 'CheckNetIsolation.exe')) {
        Write-Error "CheckNetIsolation.exe is not available"
        return
    }

    # Check if it's already added.
    $found = CheckNetIsolation.exe LoopbackExempt -s | & {
        process {
            if (Select-String -InputObject $_ -Pattern $PackageFamilyName -SimpleMatch -Quiet) {
                $true
            }
        }
    } | Select-Object -First 1

    if ($found) {
        Write-Error "$PackageFamilyName is already in LoopbackExempt"
        return
    }

    # Add it (Note:package name MUST be double-quoted)
    $null = CheckNetIsolation.exe LoopbackExempt -a -n="$PackageFamilyName"

    if ($LASTEXITCODE -eq 0) {
        Write-Log "$PackageFamilyName is added to LoopbackExempt"
        $true
    }
    else {
        Write-Error "CheckNetIsolation failed with $LASTEXITCODE"
    }
}

function Remove-LoopbackExempt {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$PackageFamilyName
    )

    $null = CheckNetIsolation.exe LoopbackExempt -d -n="$PackageFamilyName"

    if ($LASTEXITCODE -eq 0) {
        Write-Log "$PackageFamilyName is removed from LoopbackExempt"
    }
    else {
        Write-Error "CheckNetIsolation.exe failed with $LASTEXITCODE"
    }
}

function Get-AnsiCodePage {
    [CmdletBinding()]
    param()

    $acp = [Win32.Kernel32]::GetACP()
    [UInt32]$systemAcp = Get-ItemProperty 'Registry::HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Nls\CodePage' -Name 'ACP' | Select-Object -ExpandProperty 'ACP'

    [PSCustomObject]@{
        CurrentAnsiCodePage = $acp
        SystemAnsiCodePage  = $systemAcp
    }
}

function Save-USOSharedLog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $Path
    )

    $src = Join-Path $env:ProgramData 'USOShared\Logs\System'
    Save-Item -Path $src -Destination $Path -Filter 'MsoUsoCoreWorker.*.etl'
}

function Save-GPResult {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory)]
        # Destination folder path
        [string]$Path,
        [string]$User,
        [string]$FileName = 'GPResult',
        [ValidateSet('TEXT', 'HTML', 'XML')]
        [Parameter(Mandatory)]
        [string]$Format,
        [Threading.CancellationToken]$CancellationToken
    )

    if (-not (Get-Command 'gpresult.exe' -ErrorAction SilentlyContinue)) {
        Write-Log "gpresult.exe is not available"
        return
    }

    $argList = New-Object System.Collections.Generic.List[string]

    if ($User) {
        $argList.Add('/USER')
        $argList.Add($User)
    }

    $fileName = [System.IO.Path]::GetFileNameWithoutExtension($FileName)

    switch ($Format) {
        'TEXT' {
            $filePath = Join-Path $Path "$fileName.txt"
            $argList.Add('/V')
            break
        }
        'HTML' {
            $filePath = Join-Path $Path "$fileName.htm"
            $argList.Add('/H')
            break
        }
        'XML' {
            $filePath = Join-Path $Path "$fileName.xml"
            $argList.Add('/X')
            break
        }
    }

    # Add file path argument for HTML & XML
    if ($Format -eq 'HTML' -or $Format -eq 'XML') {
        # If file path contains spaces, it must be double-quoted.
        if ($filePath.IndexOf(' ') -ge 0) {
            $filePath = "`"$filePath`""
        }

        $argList.Add($filePath)
    }

    $startProcArgs = @{
        ArgumentList = $argList
        WindowStyle  = 'Hidden'
        PassThru     = $true
    }

    if ($Format -eq 'TEXT') {
        # TODO:Using -RedirectStandardOutput is very slow. Refactor later by configuring System.Diagnostics.Process with StartInfo
        $startProcArgs.RedirectStandardOutput = $filePath
    }

    $start = Get-Timestamp
    Write-Log "Invoking 'gpresult.exe $argList'"

    $process = Start-Process 'gpresult.exe' @startProcArgs

    while ($true) {
        if ($process.WaitForExit(1000)) {
            # gpresult has finished
            break
        }

        # gpresult is still running. If cancellation is requested, bail.
        if ($CancellationToken.IsCancellationRequested) {
            Write-Log "Cancel request acknowledged"
            $process.Kill()
            break
        }
    }

    if ($process) {
        $process.Dispose()
    }

    $elapsed = Get-Elapsed $start
    Write-Log "gpresult.exe took $elapsed"
}

function Get-AppContainerRegistryAcl {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Position = 0)]
        [string]$User = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $appContainerPath = Join-Path $userRegRoot 'Software\Classes\Local Settings\Software\Microsoft\Windows\CurrentVersion\AppContainer'

    if (-not (Test-Path $appContainerPath)) {
        Write-Error "Cannot find $appContainerPath"
        return
    }

    $appContainerAcl = Get-Acl $appContainerPath

    # Include "Mappings" key's ACL if avaialble.
    $mappingsPath = Join-Path $appContainerPath 'Mappings'

    if (Test-Path $mappingsPath) {
        $mappingsAcl = Get-Acl $mappingsPath
    }

    [PSCustomObject]@{
        User            = $User
        Path            = $appContainerPath
        AppContainerAcl = $appContainerAcl
        MappingsAcl     = $mappingsAcl
    }
}

<#
.SYNOPSIS
    Get StructuredQuery schema related information
#>
function Get-StructuredQuerySchema {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        $User = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
    )

    $resolvedUser = Resolve-User $User
    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    # Get user's Default UI Language (I'm not using Win32 GetUserDefaultUILanguage() or PowerShell's Get-WinUserLanguageList because the user running the command may be different from the target user
    # First, look for HKEY_CURRENT_USER\Control Panel\Desktop\PreferredUILanguages.
    # Note: To be more complete, the policy key (HKCU\Software\Policies\Microsoft\Control Panel\Desktop) should also be inspected, but skipping for now.
    $WinUILanguage = $userRegRoot | Join-Path -ChildPath 'Control Panel\Desktop' `
    | Get-ItemProperty -Name 'PreferredUILanguages' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty 'PreferredUILanguages' | Select-Object -First 1

    if (-not $WinUILanguage) {
        Write-Log "PreferredUILanguages is missing. Looking for MachinePreferredUILanguages"

        # Look for HKEY_CURRENT_USER\Control Panel\Desktop\MuiCached\MachinePreferredUILanguages
        $WinUILanguage = $userRegRoot | Join-Path -ChildPath 'Control Panel\Desktop\MuiCached' `
        | Get-ItemProperty -Name 'MachinePreferredUILanguages' -ErrorAction SilentlyContinue | Select-Object -ExpandProperty 'MachinePreferredUILanguages' | Select-Object -First 1

        if (-not $WinUILanguage) {
            Write-Log "Cannot find Windows User PreferredUILanguage or MachinePreferredUILanguages"
        }
    }

    # See if QWORD registry value "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\StructuredQuer\SchemaChangedLast" exists.
    $schemaChangedLast = Get-ItemProperty 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\StructuredQuery' -Name 'SchemaChangedLast' -ErrorAction SilentlyContinue `
    | & {
        process {
            [DateTimeOffset]::FromFileTime($_.SchemaChangedLast)
        }
    }

    # Look for StructuredQuerySchema.bin under %LOCALAPPDATA%
    # e.g. "C:\Users\<user>\AppData\Local\Microsoft\Windows\1041\StructuredQuerySchema.bin"
    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        return
    }

    $schemas = Join-Path $localAppdata 'Microsoft\Windows' `
    | Get-ChildItem -Filter 'StructuredQuerySchema.bin' -Recurse -ErrorAction SilentlyContinue `
    | & {
        param(
            [Parameter(ValueFromPipeline)]
            [System.IO.FileInfo]$fileInfo
        )

        process {
            $lcid = $null

            if ($fileInfo.FullName -match 'Windows\\(?<LCID>\d{4,5})') {
                $lcid = [int]::Parse($Matches['LCID'])
                $culture = New-Object System.Globalization.CultureInfo -ArgumentList $lcid
                $lastWriteTime = New-Object DateTimeOffset -ArgumentList $fileInfo.LastWriteTime

                [PSCustomObject]@{
                    LocaleName                   = $culture.Name
                    LocaleId                     = $lcid
                    Path                         = $fileInfo.FullName
                    LastWriteTime                = $lastWriteTime
                    IsNewerThanSchemaChangedLast = $schemaChangedLast -lt $lastWriteTime
                }
            }
            else {
                Write-Error "Failed to extract LCID from '$($fileInfo.FullName)'"
            }
        }
    }

    [PSCustomObject]@{
        User                  = $resolvedUser
        WindowsUserUILanguage = $WinUILanguage
        SchemaChangedLast     = $schemaChangedLast
        Schemas               = $schemas
    }
}

function Get-NetFrameworkVersion {
    [CmdletBinding()]
    param (
        [Parameter(ValueFromPipeline)]
        [string]$ComputerName = $env:COMPUTERNAME
    )

    process {
        # Read NDP registry
        $reg = $ndpKey = $null

        try {
            $reg = [Microsoft.Win32.RegistryKey]::OpenRemoteBaseKey([Microsoft.Win32.RegistryHive]::LocalMachine, $ComputerName)
            $ndpKey = $reg.OpenSubKey("SOFTWARE\Microsoft\NET Framework Setup\NDP")

            if (-not $ndpKey) {
                Write-Error "OpenSubKey failed on 'SOFTWARE\Microsoft\NET Framework Setup\NDP'"
                return
            }

            @(
                foreach ($versionKeyName in $ndpKey.GetSubKeyNames()) {
                    # ignore "CDF" etc
                    if ($versionKeyName -notlike "v*") {
                        continue
                    }

                    $versionKey = $null

                    try {
                        $versionKey = $ndpKey.OpenSubKey($versionKeyName)

                        if (-not $versionKey) {
                            Write-Error "OpenSubKey failed on $versionKeyName. Skipping."
                            continue
                        }

                        $version = $versionKey.GetValue('Version', "")
                        $sp = $versionKey.GetValue('SP', "")
                        $install = $versionKey.GetValue('Install', "")

                        if ($version) {
                            [PSCustomObject]@{
                                Version      = $version
                                SP           = $sp
                                Install      = $install
                                SubKey       = $null
                                Release      = $release
                                NET45Version = $null
                                ComputerName = $ComputerName
                            }

                            continue
                        }

                        # for v4 and V4.0, check sub keys
                        foreach ($subKeyName in $versionKey.GetSubKeyNames()) {
                            if (-not $subKeyName) {
                                continue
                            }

                            $subKey = $null

                            try {
                                $subKey = $versionKey.OpenSubKey($subKeyName)

                                if (-not $subKey) {
                                    Write-Error "OpenSubKey failed on $subKeyName. Skipping."
                                    continue
                                }

                                $version = $subKey.GetValue("Version", "")
                                $install = $subKey.GetValue("Install", "")
                                $release = $subKey.GetValue("Release", "")

                                $NET45Version = $null

                                if ($release) {
                                    $NET45Version = Get-Net45Version $release
                                }

                                [PSCustomObject]@{
                                    Version      = $version
                                    SP           = $sp
                                    Install      = $install
                                    SubKey       = $subKeyName
                                    Release      = $release
                                    NET45Version = $NET45Version
                                    ComputerName = $ComputerName
                                }
                            }
                            finally {
                                if ($subKey) {
                                    $subKey.Close()
                                }
                            }
                        }
                    }
                    finally {
                        if ($versionKey) {
                            $versionKey.Close()
                        }
                    }
                }
            ) | Sort-Object -Property Version
        }
        catch {
            Write-Error -ErrorRecord $_
        }
        finally {
            if ($ndpKey) {
                $ndpKey.Close()
            }

            if ($reg) {
                $reg.Close()
            }
        }

    } # end of process block
}

function Get-Net45Version {
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter(Mandatory)]
        $Release
    )

    switch ($Release) {
        { $_ -ge 533320 } { '4.8.1 or later'; break }
        { $_ -ge 528040 } { '4.8'; break }
        { $_ -ge 461808 } { '4.7.2'; break }
        { $_ -ge 460798 } { '4.7'; break }
        { $_ -ge 394802 } { "4.6.2"; break }
        { $_ -ge 394254 } { "4.6.1"; break }
        { $_ -ge 393295 } { "4.6"; break }
        { $_ -ge 379893 } { "4.5.2"; break }
        { $_ -ge 378675 } { '4.5.1'; break }
        { $_ -ge 378389 } { '4.5'; break }
        default { $null }
    }
}

<#
.SYNOPSIS
    Save Monarch related logs
#>
function Save-MonarchLog {
    [CmdletBinding()]
    param(
        # Destination folder path
        [Parameter(Mandatory)]
        [string]$Path,
        $User
    )

    # Collect data in %LOCALAPPDAT%\Microsoft\Olk
    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'
    $olk = Join-Path $localAppdata -ChildPath 'Microsoft\Olk'

    if (-not (Test-Path $olk)) {
        Write-Log "Cannot find '$olk'"
        return
    }

    # For now, explicitly select the items to be copied.
    & {
        @{ Path = $olk; Destination = $Path; Filter = '*.log' }
        @{ Path = $olk; Destination = $Path; Filter = '*.json' }
        @{ Path = $olk; Destination = $Path; Filter = '*.txt' }
        @{ Path = "$olk\logs"; Destination = "$Path\logs"; Recurse = $true }
        @{ Path = "$olk\EBWebView\Crashpad"; Destination = "$Path\EBWebView\Crashpad"; Recurse = $true }
    } | & {
        process {
            if (Test-Path $_.Path -PathType Container) {
                Save-Item @_
            }
            else {
                Write-Log "Path '$($_.Path)' does not exist" -Category Warning
            }
        }
    }
}

function Save-MonarchSetupLog {
    [CmdletBinding()]
    param(
        # Destination folder path
        [Parameter(Mandatory)]
        [string]$Path,
        $User
    )

    # NewOutlookInstaller.exe writes "NewOutlookInstaller_***.log" in %TEMP%
    # setup.exe writes to Setup_***.log in %TEMP%
    # This may change in future, but for now we need to collect both.
    $temp = Get-UserTempFolder -User $User

    if (-not $temp) {
        Write-Error "Failed to find TEMP folder for $User"
        return
    }

    & {
        @{ Path = $temp; Filter = 'setup_*.log' }
        @{ Path = $temp; Filter = 'NewOutlookInstaller_*.log' }
    } | & {
        process {
            Save-Item @_ -Destination $Path
        }
    }
}

<#
.SYNOPSIS
    Add a config entry to Monarch's config.json file. The file will be created if it does not exist
#>
function Add-MonarchConfigEntry {
    [CmdletBinding()]
    param(
        $User,
        [Parameter(Mandatory = $true)]
        # Hashtable of entries to add to the config.json file (e.g., @{ "edgeDevTools" = "autoopen" ; "parameters" = "enableTracing" })
        [System.Collections.Hashtable]$Entries
    )

    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        Write-Error "Failed to get Local AppData folder for user $User"
        return
    }

    $configPath = Join-Path $localAppdata -ChildPath 'Microsoft\Olk\config.json'

    # Unlikely but if New Outlook has never started on this user, the folder does not exist. In this case, bail out.
    $configFolderPath = Split-Path $configPath -Parent

    if (-not (Test-Path $configFolderPath -PathType Container)) {
        Write-Error "'$configFolderPath' does not exist for user $User"
        return
    }

    $config = @{}

    # If config.json exists, copy its properties to config
    if (Test-Path $configPath -PathType Leaf) {
        # ConvertFrom-Json throws on invalid JSON.
        try {
            $existing = Get-Content -Path $configPath -Raw | ConvertFrom-Json
        }
        catch {
            Write-Error -Message "Failed to read existing config.json for user $User. $_" -Exception $_.Exception
            return
        }

        foreach ($prop in $existing.PSObject.Properties) {
            $config.Add($prop.Name, $prop.Value)
        }
    }

    foreach ($key in $Entries.Keys) {
        $config.$key = $Entries[$key]
    }

    # Save the updated configuration back to config.json
    $config | ConvertTo-Json -Depth 10 | Set-Content -Path $configPath -Force
}

<#
.SYNOPSIS
    Remove a config entry from Monarch's config.json file. The file will be removed if the result is empty after removal.
#>
function Remove-MonarchConfigEntry {
    [CmdletBinding()]
    param(
        $User,
        [Parameter(Mandatory = $true)]
        # Collection of entry names to remove from the config.json file (e.g., @("edgeDevTools", "parameters"))
        [string[]]$Entries
    )

    $localAppdata = Get-UserShellFolder -User $User -ShellFolderName 'Local AppData'

    if (-not $localAppdata) {
        Write-Error "Failed to get Local AppData folder for user $User"
        return
    }

    $configPath = Join-Path $localAppdata -ChildPath 'Microsoft\Olk\config.json'

    if (-not (Test-Path $configPath -PathType Leaf)) {
        Write-Error "Config file does not exist for user $User"
        return
    }

    # ConvertFrom-Json throws on invalid JSON.
    try {
        $config = Get-Content -Path $configPath -Raw | ConvertFrom-Json
    }
    catch {
        Write-Error -Message "Failed to read config.json for user $User. $_" -Exception $_.Exception
        return
    }

    foreach ($key in $Entries) {
        if ($config.PSObject.Properties.Name -contains $key) {
            $config.PSObject.Properties.Remove($key)
            Write-Verbose "$key is found and going be removed"
        }
    }

    # Note: Do not compare Count with 0 as it returns null when empty.
    if ($config.PSObject.Properties.Count) {
        $config | ConvertTo-Json -Depth 10 | Set-Content -Path $configPath -Force
    }
    else {
        Remove-Item -Path $configPath -Force
        Write-Verbose "Config file removed as it became empty after removing entries."
    }
}

<#
.SYNOPSIS
    Enable WebView2 DevTools. This takes effect for subsequent launches of WebView2

.NOTES
    There are several ways to enable DevTools for WebView2:

    1. Environment Variable, WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS with "--auto-open-devtools-for-tabs"

    2. Registry Key, HKLM|HKCU\SOFTWARE\Policies\Microsoft\Edge\WebView2\AdditionalBrowserArguments with name "olk.exe" with "--auto-open-devtools-for-tabs"

    Both options apply to any WebView2 apps as explained below:

    Globals
    https://learn.microsoft.com/en-us/microsoft-edge/webview2/reference/win32/webview2-idl?view=webview2-1.0.2535.41#createcorewebview2environmentwithoptions

    WebView2 browser flags
    https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/webview-features-flags?tabs=dotnetcsharp

    This command uses the 2nd method.
#>
function Enable-WebView2DevTools {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Target executable name, such as "olk.exe"
        [string]$ExecutableName,
        $User
    )

    Add-WebView2Flags @PSBoundParameters -FlagNameAndValues @{ 'auto-open-devtools-for-tabs' = $null }
}

function Disable-WebView2DevTools {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Target executable name, such as "olk.exe"
        [string]$ExecutableName,
        $User
    )

    Remove-WebView2Flags @PSBoundParameters -FlagNames 'auto-open-devtools-for-tabs'
}

function Enable-WebView2Netlog {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Target executable name, such as "olk.exe"
        [string]$ExecutableName,
        $User,
        [Parameter(Mandatory)]
        # Folder file path
        [string]$Path,
        [string]$FileName = "netlog_$(Get-DateTimeString).json",
        [ValidateSet('Default', 'IncludeSensitive', 'Everything')]
        [string]$CaptureMode = 'Everything',
        [UInt32]$MaxFileSizeMB
    )

    if (-not (Test-Path $Path)) {
        $null = New-Item -Path $Path -ItemType Directory -ErrorAction Stop
    }

    $Path = Convert-Path -LiteralPath $Path

    $flags = @{
        'log-net-log'          = Join-Path $Path $FileName
        'net-log-capture-mode' = $CaptureMode
    }

    if ($PSBoundParameters.ContainsKey('MaxFileSizeMB')) {
        $flags.Add('net-log-max-size-mb', $MaxFileSizeMB.ToString())
    }

    Add-WebView2Flags -ExecutableName $ExecutableName -User $User -FlagNameAndValues $flags
}

function Disable-WebView2NetLog {
    [CmdletBinding()]
    param (
        [Parameter(Mandatory)]
        # Target executable name, such as "olk.exe"
        [string]$ExecutableName,
        $User
    )

    Remove-WebView2Flags -ExecutableName $ExecutableName -User $User -FlagNames 'log-net-log', 'net-log-capture-mode', 'net-log-max-size-mb'
}

function Get-WebView2Flags {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ExecutableName,
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    $ExecutableName = Get-ProcessNameWithExtension $ExecutableName

    $keyPath = Join-Path $userRegRoot 'SOFTWARE\Policies\Microsoft\Edge\WebView2\AdditionalBrowserArguments'
    $flags = @{}

    if (Test-Path $keyPath) {
        $flagsString = Get-ItemProperty $keyPath -Name $ExecutableName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty $ExecutableName

        if ($flagsString) {
            # sample: --auto-open-devtools-for-tabs --log-net-log="C:\users\admin\desktop\netlog\net log.json" --net-log-capture-mode=Everything

            $current = -1
            $entries = New-Object System.Collections.Generic.List[[string]]

            # First extract entries "--***"
            while ($true) {
                $next = $flagsString.IndexOf('--', <# startIndex #> $current + 1)

                if ($next -eq -1) {
                    if ($current -ne -1) {
                        $entries.Add($flagsString.Substring($current + 2).Trim())
                    }

                    break
                }

                if ($current -ne -1) {
                    $entries.Add($flagsString.Substring($current + 2, $next - $current - 2).Trim())
                }

                $current = $next
            }

            # Next, split each with "name=value" pair. note: "=value" may be missing
            foreach ($entry in $entries) {
                $nameAndValue = $entry.Split('=')
                $name = $nameAndValue[0]
                $value = $null

                if ($nameAndValue.Count -gt 1) {
                    $value = $nameAndValue[1]
                }

                $flags.Add($name, $value)
            }
        }
    }

    [PSCustomObject]@{
        Path  = $keyPath # Make sure to keep "Registry::" prefix here because Add-WebView2Flags uses it with Test-Path
        Name  = $ExecutableName
        Flags = $flags
    }
}

<#
.SYNOPSIS
    Helper function for Add/Remove-WebView2Flags
#>
function Format-WebView2Flags {
    param(
        [Hashtable]$Flags
    )

    $sb = New-Object System.Text.StringBuilder

    foreach ($entry in $Flags.GetEnumerator()) {
        $null = $sb.Append("--$($entry.Key)")

        if ($entry.Value) {
            $value = $entry.Value

            # If there is a space in value, surround by double-quotations
            if ($value.IndexOf(' ') -ge 0) {
                $value = "`"$value`""
            }

            $null = $sb.Append("=$value")
        }

        $null = $sb.Append(' ')
    }

    $sb.ToString()
}

function Add-WebView2Flags {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ExecutableName,
        [Parameter(Mandatory)]
        [Hashtable]$FlagNameAndValues,
        $User
    )

    # For now, support only the following flags:
    $validFlags = @('auto-open-devtools-for-tabs', 'disable-background-timer-throttling', 'log-net-log', 'net-log-capture-mode', 'net-log-max-size-mb')

    foreach ($flagName in $FlagNameAndValues.Keys) {
        if ($flagName -notin $validFlags) {
            Write-Error "Flag '$flagName' is not supported. Supported Flags: $($validFlags -join ',')"
            return
        }
    }

    $wv2Flags = Get-WebView2Flags -ExecutableName $ExecutableName -User $User

    $regValueName = $wv2Flags.Name
    $keyPath = $wv2Flags.Path
    $flags = $wv2Flags.Flags

    if (-not (Test-Path $keyPath)) {
        $err = $($key = New-Item $keyPath -Force) 2>&1 | Select-Object -First 1

        if ($key) {
            $key.Dispose()
        }
        else {
            Write-Error -Message "Failed to create $keyPath. $err" -Exception $err.Exception
            return
        }
    }

    # Consolidate current & new flags
    $isAdded = $false

    foreach ($entry in $FlagNameAndValues.GetEnumerator()) {
        # Add it if the flag does not exist or its value is different
        if (-not $flags.ContainsKey($entry.Key) -or $flags[$entry.Key] -ne $entry.Value) {
            $flags.Remove($entry.Key)
            $flags.Add($entry.Key, $entry.Value)
            $isAdded = $true
        }
    }

    if (-not $isAdded) {
        return
    }

    # Format flags to a string
    # e.g. "--auto-open-devtools-for-tabs --net-log-capture-mode=Everything"
    $flagsString = Format-WebView2Flags $flags

    # Set-ItemProperty either creates a new value or overwrites the existing value.
    $err = Set-ItemProperty $keyPath -Name $regValueName -Value $flagsString 2>&1 | Select-Object -First 1

    if ($err) {
        Write-Error -Message "Failed to set '$regValueName' in $keyPath. $err" -Exception $err.Exception
    }
    else {
        Write-Log "Flags set for $($regValueName): $flagsString"
    }
}

function Get-WorkplaceJoin {
    [CmdletBinding()]
    param()

    $key = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WorkplaceJoin'
    $name = 'BlockAADWorkplaceJoin'

    $props = Get-ItemProperty -Path $key -Name $name -ErrorAction SilentlyContinue

    [PSCustomObject]@{
        Blocked = $null -ne $props.$name -and $props.$name -ne 0
    }
}

<#
.SYNOPSIS
    Disable Entra Workplace Join by adding the following registry value:

    [HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WorkplaceJoin]
    "BlockAADWorkplaceJoin"=dword:00000001
#>
function Disable-WorkplaceJoin {
    [CmdletBinding()]
    param()

    # https://learn.microsoft.com/en-us/entra/identity/devices/faq
    $key = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WorkplaceJoin'
    $name = 'BlockAADWorkplaceJoin'

    if (-not (Test-Path $key)) {
        $err = $($null = New-Item -Path $key) 2>&1

        if ($err) {
            Write-Error -Message "Failed to create $key. $err" -Exception $err.Exception
            return
        }
    }

    $err = Set-ItemProperty -Path $key -Name $name -Value 1 -Type DWord 2>&1

    if ($err) {
        Write-Error -Message "Failed to set $(Join-Path $key $name). $err" -Exception $err.Exception
    }
    else {
        Write-Log "$(Join-Path $key $name) is set to 1"
    }
}

<#
.SYNOPSIS
    Enable Entra Workplace Join by removing the following registry value (if exists):

    [HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WorkplaceJoin]
    "BlockAADWorkplaceJoin"=dword:00000001
#>
function Enable-WorkplaceJoin {
    [CmdletBinding()]
    param()

    $key = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Policies\Microsoft\Windows\WorkplaceJoin'
    $name = 'BlockAADWorkplaceJoin'

    $props = Get-ItemProperty -Path $key -Name $name -ErrorAction SilentlyContinue

    if ($null -ne $props.$name -and $props.$name -ne 0) {
        $err = Remove-ItemProperty -Path $key -Name $name 2>&1

        if ($err) {
            Write-Error -Message "Failed to remove $(Join-Path $key $name). $err" -Exception $err.Exception
        }
    }
}

function Remove-WebView2Flags {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ExecutableName,
        [Parameter(Mandatory)]
        [string[]]$FlagNames,
        $User
    )

    $wv2Flags = Get-WebView2Flags -ExecutableName $ExecutableName -User $User

    $regValueName = $wv2Flags.Name
    $keyPath = $wv2Flags.Path
    $flags = $wv2Flags.Flags
    $originalFlagCount = $flags.Count

    foreach ($flagName in $FlagNames) {
        $flags.Remove("$flagName")
    }

    if ($flags.Count -eq $originalFlagCount) {
        Write-Log "No flags is removed"
        return
    }

    if ($flags.Count) {
        # Format flags to a string
        $flagsString = Format-WebView2Flags $flags

        $err = Set-ItemProperty $keyPath -Name $regValueName -Value $flagsString 2>&1 | Select-Object -First 1

        if ($err) {
            Write-Error -Message "Failed to set '$regValueName' in $keyPath. $err" -Exception $err.Exception
        }
        else {
            Write-Log "Flags set: $flagsString"
        }
    }
    else {
        # If the resulting flags is empty, remove the registry value
        Remove-ItemProperty $keyPath -Name $regValueName -ErrorAction SilentlyContinue
    }
}

function Get-FileExtEditFlags {
    param(
        [Parameter(Mandatory)]
        # File extension such as ".txt", ".jpg"
        $Extension,
        $User
    )

    if (-not $Extension.StartsWith('.')) {
        $Extension = ".$Extension"
    }

    $obj = @{
        Extension = $Extension
    }

    # HKEY_CLASSES_ROOT\<extesion>
    $ext = Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\$Extension" -Name '(default)' -ErrorAction SilentlyContinue

    if ($ext -and $ext.'(default)') {
        $handlerName = $ext.'(default)'
        $handler = Get-ItemProperty "Registry::HKEY_CLASSES_ROOT\$handlerName" -Name 'EditFlags' -ErrorAction SilentlyContinue

        if ($handler) {
            $obj.Path = $handler | Convert-Path -ErrorAction SilentlyContinue

            # EditFlags can be DWORD or BINARY
            if ($handler.EditFlags -is [byte[]]) {
                $obj.EditFlags = [System.BitConverter]::ToUInt32($handler.EditFlags, 0)
            }
            else {
                $obj.EditFlags = $handler.EditFlags
            }

            [PSCustomObject]$obj
        }
    }

    # HKEY_CURRENT_USER\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\FileExts\<extesion>
    $userRegRoot = Get-UserRegistryRoot -User $User
    $fileExt = Join-Path $userRegRoot "SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\FileExts\$Extension" `
    | Get-ItemProperty -Name 'EditFlags' -ErrorAction SilentlyContinue

    if ($fileExt) {
        $obj.Path = $fileExt | Convert-Path -ErrorAction SilentlyContinue

        if ($fileExt.EditFlags -is [byte[]]) {
            $obj.EditFlags = [System.BitConverter]::ToUInt32($fileExt.EditFlags, 0)
        }
        else {
            $obj.EditFlags = $fileExt.EditFlags
        }

        [PSCustomObject]$obj
    }
}

<#
.SYNOPSIS
Check if this sript is too old.
It returns $false if ValidTimeSpan has passed since ReleaseDate.
#>
function Test-ScriptExpiration {
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [DateTime]$ReleaseDate = [DateTime]::Parse($Version.Substring(1)),
        [TimeSpan]$ValidTimeSpan = $Script:ValidTimeSpan
    )

    [DateTime]::Now - $ReleaseDate -le $ValidTimeSpan
}

function Disable-CtrlC {
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    $success = $false

    # This does not work in some environments such as PowerShell ISE.
    try {
        [Console]::TreatControlCAsInput = $true
        $success = $true
    }
    catch {
        # ignore
    }

    $success
}

function Enable-CtrlC {
    [CmdletBinding()]
    [OutputType([bool])]
    param()

    $success = $false

    # This does not work in some environments such as PowerShell ISE.
    try {
        [Console]::TreatControlCAsInput = $false
        $success = $true
    }
    catch {
        # ignore
    }

    $success
}

function Get-ExperimentConfigs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Application name such as "Outlook" (See HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs)
        $AppName,
        $User,
        [switch]$SkipParsing
    )

    function Get-Value {
        param(
            [Parameter(Mandatory, ValueFromPipeline)]
            [string]$data,
            [switch]$Skip
        )

        process {
            if ($Skip) {
                return $data
            }

            # Note: the value can be empty (e.g. "std::wstring|")
            if ($data -Match '(?<DataType>[\w:]+)\|(?<Value>.*)') {
                $typeName = $Matches['DataType']
                $value = $Matches['Value']

                switch ($typeName) {
                    'bool' { if ($value -eq 0) { $false } else { $true } }
                    'Mso::AnyType' { $data } # as-is
                    default { $value }
                }
            }
            else {
                Write-Verbose "Cannot parse $data"
                $data
            }
        }
    }

    $userRegRoot = Get-UserRegistryRoot -User $User
    $key = Join-Path $userRegRoot "Software\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs\$AppName\ConfigContextData"

    # Read ChunkCount and VersionId
    $configContextData = Get-ItemProperty $key -Name 'ChunkCount', 'VersionId' -ErrorAction SilentlyContinue

    if (-not $configContextData) {
        Write-Error "Cannot find ChunkCount & VersionId in $($key | ConvertFrom-PSPath)"
        return
    }

    # ChunkCount is a string like "uint64_t|40". Extract the value
    $chunkCount = $null
    $versionId = $null

    if ($configContextData.ChunkCount -Match '(?<DataType>\w+)\|(?<Value>\w+)') {
        $chunkCount = $Matches['Value'] -as [int]
    }

    if (-not $chunkCount) {
        Write-Error "ChunkCount registry value is missing in $key"
        return
    }

    # VersionId is a string like "uint16_t|1". Extract the value
    if ($configContextData.VersionId -Match '(?<DataType>\w+)\|(?<Value>\w+)') {
        $versionId = $Matches['Value']
    }

    if (-not $versionId) {
        Write-Error "VersionId registry value is missing in $key"
        return
    }

    $sb = New-Object System.Text.StringBuilder

    # Read "1", "1.1", "1.2", ... "1.40"
    for ($chunkIndex = 0; $chunkIndex -le $chunkCount; ++$chunkIndex) {
        $name = $versionId

        if ($chunkIndex -gt 0) {
            $name += ".$chunkIndex"
        }

        $bin = Get-ItemProperty $key -Name $name | Select-Object -ExpandProperty $name
        $null = $sb.Append([System.Text.Encoding]::ASCII.GetString($bin))
    }

    $dataString = $sb.ToString()
    Write-Verbose "Raw string: `n$dataString"

    # Extract "EcsConfigResponseData" json value
    $keyword = 'EcsConfigResponseData|'
    $jsonData = $dataString.Substring($dataString.IndexOf($keyword) + $keyword.Length)

    $config = ConvertFrom-Json $jsonData

    # If SkipParsing is specified, make Get-Value a no-op
    $skipParamKey = 'Get-Value:Skip'

    if ($SkipParsing) {
        $PSDefaultParameterValues[$skipParamKey] = $true
    }

    # Parse FCMap
    # It's an array of kvp, where Key is "F" and Value is "V".
    # Note: fcMap itself should not be an object because it's possible that there are multiple properties with the same name with different cases
    # e.g. "Microsoft.Office.FileIO.NoDocumentVersionsCommandsForHistoricVersions" & "Microsoft.Office.FileIO.nodocumentversionscommandsforhistoricversions"
    $fcMap = @(
        foreach ($item in $config.FCMap) {
            [PSCustomObject]@{
                Name  = $item.F
                Value = $item.V | Get-Value
            }
        }
    )

    # Parse FCGroupMap (It might not exist. That's why SilentlyContinue is necessary for Get-Member)
    # It's an object with properties called "FCGroupMap_1", "FCGroupMap_2" etc. and each group is an array of kvp, where Key is "F" and Value is "V".
    $fcGroupMap = @{}

    $config.FCGroupMap | Get-Member -MemberType Properties -ErrorAction SilentlyContinue | & {
        process {
            $values = @(
                foreach ($item in $config.FCGroupMap.($_.Name)) {
                    [PSCustomObject]@{
                        Name  = $item.F
                        Value = $item.V | Get-Value
                    }
                }
            )

            $fcGroupMap.($_.Name) = $values
        }
    }

    [PSCustomObject]@{
        AppName               = $AppName
        Version               = $config.Ver | Get-Value
        ConfigIds             = $config.ConfIds | Get-Value
        CountryCode           = $config.CC | Get-Value
        DeferredConfigs       = $config.DefConfs | Get-Value
        ExpiryTime            = if ($SkipParsing) { $config.ExpTime } else { [DateTimeOffset]::FromUnixTimeSeconds(($config.ExpTime | Get-Value)) }
        ETag                  = $config.ETag | Get-Value
        FeatureConfigMap      = $fcMap
        GroupFeatureConfigMap = [PSCustomObject]$fcGroupMap
    }

    $PSDefaultParameterValues.Remove($skipParamKey)
}

function Remove-ExperimentConfigs {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        # Application name such as "Outlook" (See HKCU\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs)
        $AppName,
        $User
    )

    # Remove "ETag" & "Expires" registry values from 'HKEY_CURRENT_USER\Software\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs\$AppName'
    $userRegRoot = Get-UserRegistryRoot -User $User
    $key = Join-Path $userRegRoot "Software\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs\$AppName\"

    if (-not (Test-Path $key)) {
        return
    }

    Remove-ItemProperty -Path $key -Name 'ETag', 'Expires' -ErrorAction SilentlyContinue

    # Remove ConfigContextData key
    $key = Join-Path $userRegRoot "Software\Microsoft\Office\16.0\Common\ExperimentConfigs\Ecs\$AppName\ConfigContextData"
    Remove-Item -Path $key -ErrorAction SilentlyContinue
}

function Get-CloudSettings {
    [CmdletBinding()]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    Join-Path $userRegRoot 'Software\Microsoft\Office\Outlook\Settings\Data' `
    | Get-ItemProperty -ErrorAction SilentlyContinue `
    | Split-ItemProperty `
    | & {
        process {
            # Try to convert JSON value to a PSCustomObject. It it fails, keep the original.
            $err = $($value = $_.Value | ConvertFrom-Json) 2>&1

            if ($err) {
                $value = $_.Value
            }

            [PSCustomObject]@{
                Name  = $_.Name
                Value = $value
            }
        }
    }
}

<#
.SYNOPSIS
    Wrapper for MsiProvideQualifiedComponentW
.DESCRIPTION
    This command invokes Win32 API, MsiProvideQualifiedComponentW(), for the given category & qualifier.
.LINK
    MsiProvideQualifiedComponentW function (msi.h)
    https://learn.microsoft.com/en-us/windows/win32/api/msi/nf-msi-msiprovidequalifiedcomponentw
#>
function Get-MsiComponentPath {
    [CmdletBinding()]
    [OutputType([string])]
    param (
        [string]$Category,
        [string]$Qualifier,
        [ValidateSet('Default', 'Existing', 'NoDetection', 'NoSourceResolution')]
        [string]$InstallMode = 'Default'
    )

    $InstallModeMap = @{
        'Default'            = [Win32.Msi+InstallMode]::INSTALLMODE_DEFAULT
        'Existing'           = [Win32.Msi+InstallMode]::INSTALLMODE_EXISTING
        'NoDetection'        = [Win32.Msi+InstallMode]::INSTALLMODE_NODETECTION
        'NoSourceResolution' = [Win32.Msi+InstallMode]::INSTALLMODE_NOSOURCERESOLUTION
    }

    $mode = $InstallModeMap[$InstallMode]
    [UInt32]$cch = 0

    Write-Log "Invoking MsiProvideQualifiedComponentW(Category:$Category, Qualifier:$Qualifier, Mode:$mode)"
    $ec = [Win32.Msi]::MsiProvideQualifiedComponentW($Category, $Qualifier, $mode, $null, [ref]$cch)

    if ($ec -ne [Win32.Error]::ERROR_SUCCESS) {
        $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([int]$ec)
        Write-Error -Message "MsiProvideQualifiedComponentW failed. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
        return
    }

    ++$cch # +1 is for null terminator
    $buffer = New-Object char[] -ArgumentList $cch

    Write-Log "Invoking MsiProvideQualifiedComponentW(Category:$Category, Qualifier:$Qualifier, Mode:$mode, cch: $cch)"
    $ec = [Win32.Msi]::MsiProvideQualifiedComponentW($Category, $Qualifier, $mode, $buffer, [ref]$cch)

    if ($ec -ne [Win32.Error]::ERROR_SUCCESS) {
        $ex = New-Object System.ComponentModel.Win32Exception -ArgumentList ([int]$ec)
        Write-Error -Message "MsiProvideQualifiedComponentW failed. $($ex.Message) (NativeErrorCode:$($ex.NativeErrorCode))" -Exception $ex
        return
    }

    # Note that cch returned does not include the terminating null character.
    New-Object string -ArgumentList $buffer, 0, $cch
}

<#
.SYNOPSIS
    Get path to outlook.exe using MSI API.

.DESCRIPTION
    This command invokes Win32 API, MsiProvideQualifiedComponentW() with Office component IDs and outlook qualifiers.
    Office component IDs are tried from the most recent version to the oldest version: O16, O15, O14, O12, O11, and the first one found will be returned.

.LINK
    MsiProvideQualifiedComponentW function (msi.h)
    https://learn.microsoft.com/en-us/windows/win32/api/msi/nf-msi-msiprovidequalifiedcomponentw

.EXAMPLE
    Get-OutlookInstallPath
#>
function Get-OutlookInstallPath {
    [CmdletBinding()]
    [OutputType([string])]
    param(
        [ValidateSet('Default', 'Existing', 'NoDetection', 'NoSourceResolution')]
        [string]$InstallMode = 'Default'
    )

    $OfficeCategoryMap = [ordered]@{
        'O16' = '{5812C571-53F0-4467-BEFA-0A4F47A9437C}'
        'O15' = '{E83B4360-C208-4325-9504-0D23003A74A5}'
        'O14' = '{1E77DE88-BCAB-4C37-B9E5-073AF52DFD7A}'
        'O12' = '{24AAE126-0911-478F-A019-07B875EB9996}'
        'O11' = '{BC174BAD-2F53-4855-A1D5-0D575C19B1EA}'
    }

    foreach ($cat in $OfficeCategoryMap.Keys) {
        foreach ($qualifier in @('outlook.x64.exe', 'outlook.exe')) {
            $null = $($outlookPath = Get-MsiComponentPath -Category $OfficeCategoryMap[$cat] -Qualifier $qualifier -InstallMode $InstallMode) 2>&1

            if ($outlookPath) {
                return $outlookPath
            }
        }
    }
}

<#
.SYNOPSIS
    Get settings of the default mail client
#>
function Get-DefaultMailClient {
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    param(
        $User
    )

    $userRegRoot = Get-UserRegistryRoot -User $User

    if (-not $userRegRoot) {
        return
    }

    # Walk registry paths:
    # HKLM default mail client -> MSIComponentID/MSIApplicationLCID -> HKCU LCID lookup -> MSI component path.

    $mailClientsKey = 'Registry::HKLM\SOFTWARE\Clients\Mail'

    # With Office ClickToRun, use the redirected path
    $c2rMailClientKey = 'Registry::HKLM\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Clients\Mail'

    if (Test-Path $c2rMailClientKey) {
        $mailClientsKey = $c2rMailClientKey
        Write-Verbose "ClickToRun registry redirection found"
    }

    $clientName = (Get-ItemProperty $mailClientsKey -ErrorAction SilentlyContinue).'(default)'

    if (-not $clientName) {
        Write-Error "No default mail client"
        return
    }

    # Move to the subkey with the name found above
    $clientKey = Join-Path $mailClientsKey $clientName

    if (-not (Test-Path $clientKey)) {
        Write-Error "Mail client key '$clientKey' does not exist"
        return
    }

    # Read MSIComponentID and MSIApplicationLCID.
    $clientProps = Get-ItemProperty $clientKey -Name 'MSIComponentID', 'MSIApplicationLCID' -ErrorAction SilentlyContinue
    $msiComponentId = $clientProps.MSIComponentID

    if (-not $msiComponentId) {
        Write-Error "Cannot find MSIComponentID in $clientKey"
        return
    }

    # Assumption: MSIApplicationLCID is a REG_MULTI_SZ with 2 values (reg sub path and value name)
    if ($clientProps.MSIApplicationLCID -isnot [array]) {
        Write-Error "Registry $clientKey is not REG_MULTI_SZ"
        return
    }

    if ($clientProps.MSIApplicationLCID.Count -lt 2) {
        Write-Error "Registry $clientKey MSIApplicationLCID has less than 2 entries"
        return
    }

    # Navigate to User registry hive
    $lcidKey = Join-Path $userRegRoot 'Software' | Join-Path -ChildPath $clientProps.MSIApplicationLCID[0]
    $lcid = (Get-ItemProperty $lcidKey -Name $clientProps.MSIApplicationLCID[1] -ErrorAction SilentlyContinue).$($clientProps.MSIApplicationLCID[1])

    if (-not $lcid) {
        Write-Error "Failed to find LCID from $lcidKey"
        return
    }

    # Note: When MSI API is invoked inside Outlook (C2R), it'll look for 'HKLM\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Classes\Installer\Components\F1291BD604B860441AB89E60BDEE0F9C'.
    # But when invoked from PowerShell, it'll look for 'HKEY_CLASSES_ROOT\Installer\Components\F1291BD604B860441AB89E60BDEE0F9C'
    # They should match, but they are separate entities.
    $msiArgs = @{
        Category    = $msiComponentId
        Qualifier   = "$lcid\NT"
        InstallMode = 'Existing'
    }

    $componentPath = Get-MsiComponentPath @msiArgs

    if (-not $componentPath) {
        return
    }

    # Note: When MSI API is invoked inside Outlook (C2R), it'll look for HKLM\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Classes\Installer\Components\F1291BD604B860441AB89E60BDEE0F9C.
    # But from PowerShell, it'll look for HKEY_CLASSES_ROOT\Installer\Components\F1291BD604B860441AB89E60BDEE0F9C == `HKLM\SOFTWARE\Classes\Installer\Components\F1291BD604B860441AB89E60BDEE0F9C`
    # They should match, but they are separate entities.
    [PSCustomObject]@{
        Name             = $clientName
        MsiComponentId   = $msiComponentId
        MsiComponentLcid = $lcid
        MsiComponentPath = $componentPath
    }
}

<#
.SYNOPSIS
Wait until user enters Enter key or Ctrl+C.
This is only possible when Console is available.
Console is not available in PowerShell ISE and in this case Ctrl+C will interrupt.
#>
function Wait-EnterOrControlC {
    [CmdletBinding()]
    param()

    # Check if a console is available, and if so, manually detect Enter key and Ctrl+C.
    $consoleAvailable = $false

    try {
        $Host.UI.RawUI.FlushInputBuffer()
        [Console]::TreatControlCAsInput = $true
        $consoleAvailable = $true
    }
    catch {
        # Ignore
    }

    if ($consoleAvailable) {
        $detectedKey = $null

        while ($true) {
            [ConsoleKeyInfo]$keyInfo = [Console]::ReadKey(<# intercept #> $true)

            # Enter or Ctrl+C exits the wait loop
            if ($keyInfo.Key -eq [ConsoleKey]::Enter) {
                Write-Log "Enter key is detected"
                $detectedKey = 'Enter'
            }
            elseif (($keyInfo.Modifiers -band [ConsoleModifiers]'Control') -and ($keyInfo.Key -eq [ConsoleKey]::C)) {
                Write-Log "Ctrl+C is detected" -Category Error
                $detectedKey = 'Ctrl+C'
            }

            if ($detectedKey) {
                break
            }
        }

        [Console]::TreatControlCAsInput = $false
        Write-Host
    }
    else {
        # Read-Host is not used here because it'd block background tasks.
        # When using UI.ReadLine(), Ctrl+C cannot be detected.
        # Note: PowerShell ISE does not implement $host.UI.RawUI.ReadKey().
        $null = $host.UI.ReadLine()
        $detectedKey = 'Enter'
    }

    [PSCustomObject]@{
        Key                = $detectedKey
        IsConsoleAvailable = $consoleAvailable
    }
}

<#
.SYNOPSIS
    Helper function that returns a string of command expression with given parameters.

.EXAMPLE
    Get-CommandExpression -Command Get-Process -Parameters @{ Name = 'Outlook' }

.EXAMPLE
    Get-CommandExpression -Invocation $MyInvocation

.NOTES
    This function does not check if the given parameters belong to the same ParameterSet.
    So, there is no guarantee that the output expression runs successfully.

    For example, the following returns "Get-Process -Name Outlook -Id 123", but "Name" & "Id" parameters cannot be used simultaneously.

    Get-CommandExpression -Command Get-Process -Parameters @{ Name = 'Outlook'; Id = '123' }
#>
function Get-CommandExpression {
    [CmdletBinding(PositionalBinding = $false)]
    [OutputType([string])]
    param(
        [Parameter(ParameterSetName = 'Command', Mandatory)]
        $Command,
        [Parameter(ParameterSetName = 'Command', Mandatory)]
        [Hashtable]$Parameters,
        [Parameter(ParameterSetName = 'Invocation', Mandatory)]
        [System.Management.Automation.InvocationInfo]
        $Invocation
    )

    if ($PSCmdlet.ParameterSetName -eq 'Invocation') {
        $Command = $Invocation.MyCommand
        $Parameters = $Invocation.BoundParameters
    }

    if ($Command -is [string]) {
        $Command = Get-Command $Command -ErrorAction SilentlyContinue

        if (-not $Command) {
            Write-Error "Cannot find $Command"
            return
        }
    }

    if ($Command -isnot [System.Management.Automation.CommandInfo]) {
        Write-Error "Need a CommandInfo for Command paramter"
        return
    }

    # It is expected to be passed a FunctionInfo or CmdletInfo. Anything else (such as ScriptInfo) is not really expected while it just returns an empty string
    if ($Command -isnot [System.Management.Automation.FunctionInfo] -or $Command -isnot [System.Management.Automation.CmdletInfo]) {
        Write-Verbose "Passed Command is of type $($Command.GetType().FullName)"
    }

    $sb = New-Object System.Text.StringBuilder -ArgumentList $Command.Name

    foreach ($param in $Parameters.GetEnumerator()) {
        # Skip if the given parameter name is not available
        if (-not $Command.Parameters.ContainsKey($param.Key)) {
            continue
        }

        $null = $sb.Append(" -$($param.Key)")

        # If this is a Switch parameter, no need to add value
        if ($Command.Parameters[$param.Key].SwitchParameter) {
            continue
        }

        $value = $param.Value

        if ($value -is [string] -and $value.IndexOf(' ') -ge 0) {
            $value = "'$value'"
        }
        elseif ($param.Value -is [System.Collections.ICollection]) {
            $value = $param.Value -join ', '
        }

        $null = $sb.Append(" $value")
    }

    $sb.ToString()
}

<#
.SYNOPSIS
    Helper function to convert an argument Hashtable or Array to a string representation
#>
function ConvertFrom-ArgumentList {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        $ArgumentList
    )

    if ($ArgumentList -is [Hashtable]) {
        if ($ArgumentList.Count -eq 0) {
            '@{}'
            return
        }

        $sb = New-Object System.Text.StringBuilder '@{'

        foreach ($entry in $ArgumentList.GetEnumerator()) {
            $null = $sb.Append(' ').Append($entry.Key).Append(' = ')

            if ($entry.Value -is [string] -and $entry.Value.IndexOf(' ') -ge 0) {
                $null = $sb.Append("'$($entry.Value)'")
            }
            else {
                $null = $sb.Append($entry.Value)
            }

            $null = $sb.Append(';')
        }

        # Remove the last ';' & close with '}'
        $null = $sb.Remove($sb.Length - 1, 1).Append(' }')
    }
    else {
        if ($null -ne $ArgumentList -and $ArgumentList -isnot [Array]) {
            $ArgumentList = @($ArgumentList)
        }

        if ($ArgumentList.Count -eq 0) {
            '@()'
            return
        }

        $sb = New-Object System.Text.StringBuilder '@('

        foreach ($entry in $ArgumentList) {
            $null = $sb.Append(' ').Append($entry).Append(',')
        }

        $null = $sb.Remove($sb.Length - 1, 1).Append(' )')
    }

    $sb.ToString()
}

<#
.SYNOPSIS
    Helper function to add the given extension (default is ".exe") to the name if it does not have it already.
    No op when the name has the extension already.
#>
function Get-ProcessNameWithExtension {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory, ValueFromPipeline, Position = 0)]
        [AllowEmptyString()]
        [string]$Name,
        [string]$Extension = '.exe'
    )

    process {
        if ($Name.EndsWith($Extension) -or [string]::IsNullOrEmpty($Name)) {
            $Name
        }
        else {
            $Name + $Extension
        }
    }
}

<#
.SYNOPSIS
    Helper function to remove the given extension (default is ".exe") from the name.
    No op when the name does not have the exension.
#>
function Get-ProcessNameWithoutExtension {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory, ValueFromPipeline, Position = 0)]
        [AllowEmptyString()]
        [string]$Name,
        [string]$Extension = '.exe'
    )

    process {
        if ($Name.EndsWith($Extension)) {
            [IO.Path]::GetFileNameWithoutExtension($Name)
        }
        else {
            $Name
        }
    }
}

<#
.SYNOPSIS
    Helper function to select a single process instance (owner is also checked when User parameter is given)
    If there are multipile processes, ask the user.
#>
function Get-SingleProcess {
    [CmdletBinding(PositionalBinding = $false)]
    param(
        [Parameter(Mandatory, ParameterSetName = 'ByName')]
        # Process name (such as 'outlook')
        [string]$Name,
        [Parameter(ParameterSetName = 'ByName')]
        $User,
        [Parameter(ParameterSetName = 'ByName')]
        [string]$CommandLineFilter,
        [Parameter(Mandatory, ParameterSetName = 'ById')]
        [int]$Id
    )

    if ($PSCmdlet.ParameterSetName -eq 'ById') {
        $win32Process = Get-CimInstance Win32_Process -Filter "ProcessId = $Id"

        if ($win32Process) {
            [PSCustomObject]@{
                Id          = $win32Process.ProcessId
                Name        = $win32Process.Name
                CommandLine = $win32Process.CommandLine
            }

            $win32Process.Dispose()
        }

        return
    }

    # Do not use [IO.Path]::ChangeExtension() here. Name could be like "aaa.bbb" or "aaa.bbb.exe".
    $processName = Get-ProcessNameWithExtension $Name

    $win32Processes = @(Get-CimInstance Win32_Process -Filter "Name = '$processName'" | & {
            param([Parameter(ValueFromPipeline)]$win32Proc)
            process {
                # Drop if its owner is not the target user
                if ($User) {
                    $owner = $win32Proc | Get-ProcessOwner

                    if ($owner -and $owner.Sid -ne $User.Sid) {
                        Write-Log -Message "Skipping $processName (PID:$($win32Proc.ProcessId)) because its owner is `"$owner`", not the target user `"$User`"" -Category Warning
                        $win32Proc.Dispose()
                        return
                    }
                }

                # Drop if its commandline does not contain the given filter
                if ($CommandLineFilter) {
                    if ($win32Proc.CommandLine.IndexOf($CommandLineFilter, [StringComparison]::OrdinalIgnoreCase) -lt 0) {
                        Write-Log -Message "Skipping $processName (PID:$($win32Proc.ProcessId)) because its command line does not contain the filter `"$CommandLineFilter`"" -Category Warning
                        $win32Proc.Dispose()
                        return
                    }
                }

                $_
            }
        })

    $selectedProcess = $null

    try {
        switch ($win32Processes.Count) {
            0 { <# nothing to return #> break }
            1 { $selectedProcess = $win32Processes[0]; break }

            default {
                # Multiple instances are found. Ask the user to select one.
                $msg = New-Object System.Text.StringBuilder -ArgumentList "Multiple instances of $processName are found:`n`n"

                foreach ($win32Proc in $win32Processes) {
                    $null = $msg.Append("- $($win32Proc.Name) (PID:$($win32Proc.ProcessId))`n")
                }

                Write-Host $msg.ToString() -ForegroundColor Yellow

                while (-not $selectedProcess) {
                    Write-Host "Please enter the PID of the target process: " -NoNewline
                    $userInput = $host.UI.ReadLine()
                    $id = 0

                    if ([int]::TryParse($userInput, [ref]$id)) {
                        $selectedProcess = $win32Processes | Where-Object { $_.ProcessId -eq $id }

                        if (-not $selectedProcess) {
                            Write-Host "Cannot find $processName with PID:$id" -ForegroundColor Yellow
                        }
                    }
                    elseif ($userInput -eq 'q') {
                        break
                    }
                    else {
                        Write-Host "Invalid input `"$userInput`". Please enter a valid PID (to quit, press q)" -ForegroundColor Yellow
                    }
                }
            }
        }

        if ($selectedProcess) {
            # Return an object with minimal info so that the caller does not need to dispose the object
            [PSCustomObject]@{
                Id          = $selectedProcess.ProcessId
                Name        = $selectedProcess.Name
                CommandLine = $selectedProcess.CommandLine
            }
        }
    }
    finally {
        foreach ($win32Proc in $win32Processes) {
            $win32Proc.Dispose()
        }
    }
}

<#
.SYNOPSIS
    Get processes with the specified module. The module name is matched with a regex pattern

.EXAMPLE
    Get-ProcessWithModule -ModuleNamePattern 'olmapi32'
    Get processes with olmapi32
#>
function Get-ProcessWithModule {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$ModuleNamePattern
    )

    Get-Process | & {
        param(
            [Parameter(ValueFromPipeline)]
            [System.Diagnostics.Process]$Process
        )
        process {
            # See if this process contains the given module (name is regex matched)
            $mods = @(
                foreach ($module in $Process.Modules) {
                    if ($module.ModuleName -match $ModuleNamePattern) {
                        [PSCustomObject]@{
                            Name        = [IO.Path]::GetFileNameWithoutExtension($module.ModuleName)
                            Path        = $module.FileName
                            FileVersion = $module.FileVersionInfo.FileVersion # Note: This may not be available
                        }
                    }
                }
            )

            if ($mods.Count -eq 0) {
                return
            }

            [PSCustomObject]@{
                Id          = $Process.Id
                Name        = $Process.Name
                Path        = $Process.Path
                FileVersion = $Process.FileVersion
                Modules     = $mods
            }
        }
    }
}

<#
.SYNOPSIS
    Test Authenticode Signagure of the given file.
    This checks if its Status is Valid and the SignerCertificate's Subject matches the given regex pattern
.EXAMPLE
   Test-AuthenticodeSignature C:\temp\somefile.exe -SignerCertificateSubjectPattern '^CN=Microsoft Corporation'
#>
function Test-AuthenticodeSignature {
    [CmdletBinding(PositionalBinding = $false)]
    [OutputType([bool])]
    param (
        [Parameter(Mandatory, Position = 0)]
        [string]$Path,
        [Parameter(Mandatory)]
        # Regex pattern to match against SignerCertificate Subject (e.g. '^CN=Microsoft Corporation')
        [string]$SignerCertificateSubjectPattern
    )

    $start = Get-Timestamp
    $codeSig = Get-AuthenticodeSignature $Path
    Write-Log "Get-AuthenticodeSignature for '$Path' took $(Get-Elapsed $start)"

    if (-not $codeSig) {
        return $false
    }

    if (-not (
            $codeSig.Status -eq [System.Management.Automation.SignatureStatus]::Valid `
                -and $codeSig.SignerCertificate.Subject `
                -and $codeSig.SignerCertificate.Subject -match $SignerCertificateSubjectPattern
        )) {
        Write-Error "Authenticode Signature check failed for '$Path'. Status:$($codeSig.Status); SignerCertificate.Subject:$($codeSig.SignerCertificate.Subject)"
        return $false
    }

    return $true
}

<#
.SYNOPSIS
    Collect Microsoft Office Outlook related configuration & traces
.DESCRIPTION
    This will collect different kinds of traces & log files depending on the value specified in the "Component" parameter.
.EXAMPLE
    PS C:\> Collect-OutlookInfo -Path C:\temp -Component Configuration, Netsh, Outlook
    This will collect configuration data, Netsh trace, and Outlook ETW trace.
.LINK
    https://github.com/jpmessaging/OutlookTrace
#>
function Collect-OutlookInfo {
    [CmdletBinding(SupportsShouldProcess = $true, PositionalBinding = $false)]
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseApprovedVerbs', '')]
    param (
        # Folder to place collected data
        [Parameter(Mandatory = $true, Position = 0)]
        $Path,
        # What to collect
        [Parameter(Mandatory = $true)]
        [ValidateSet('Outlook', 'Netsh', 'PSR', 'LDAP', 'CAPI', 'Configuration', 'Fiddler', 'TCO', 'Dump', 'CrashDump', 'HangDump', 'HungDump', 'Procmon', 'WAM', 'WFP', 'TTD', 'Performance', 'WPR', 'Recording', 'NewOutlook', 'WebView2')]
        [array]$Component,
        # This controls the level of netsh trace report
        [ValidateSet('None', 'Mini', 'Full')]
        $NetshReportMode = 'None',
        # ETW trace file mode.
        [ValidateSet('NewFile', 'Circular')]
        [string]$LogFileMode = 'NewFile',
        # Max file size for ETW trace files. By default, 256 MB when NewFile and 2048 MB when Circular.
        [ValidateRange(1, [int]::MaxValue)]
        [int]$MaxFileSizeMB,
        # Archive type. Currently supports Zip or Cab. Zip is faster, but Cab is smaller.
        [ValidateSet('Zip', 'Cab')]
        [string]$ArchiveType = 'Zip',
        # Skip archiving
        [switch]$SkipArchive,
        # AutoFlush log file.
        [switch]$AutoFlush,
        # Skip running autoupdate of this script.
        [switch]$SkipAutoUpdate,
        # PSR recycle interval.
        [ValidateRange('00:01:00', '01:00:00')]
        [TimeSpan]$PsrRecycleInterval = [Timespan]::FromMinutes(10),
        # Target user whose configuration is collected. By default, it's the logon user (Note:Not necessarily the current user running the script).
        # [ArgumentCompleter({ Get-LogonUser })]
        [string]$User,
        # Timespan used to detect a hang window when "HangDump" is in Component.
        [ValidateRange('00:00:01', '00:01:00')]
        [Alias('HungTimeout')]
        [TimeSpan]$HangTimeout = [TimeSpan]::FromSeconds(5),
        # Max number of hang dump files to be saved per process instance.
        [ValidateRange(1, 10)]
        [Alias('MaxHungDumpCount')]
        [int]$MaxHangDumpCount = 3,
        # Skip WOW64 check when generating process dumps (including hang & regular dump). Crash dump is not included because it's generated by WER.
        [switch]$SkipWow64Check,
        # Target process name (such as Outlook or olk). This is optional. 'Outlook' is used by default and 'olk' is used when 'NewOutlook' is specified in Component parameter.
        [string]$TargetProcessName,
        # Target process ID. This takes precedence over TargetProcessName parameter.
        [int]$TargetProcessId,
        # Names of the target processes for crash dumps. When not specified, all processes will be the targets.
        [string[]]$CrashDumpTargets,
        # Switch to enable full page heap for the target process (With page heap, Outlook will consume a lot of memory and slow down)
        [switch]$EnablePageHeap,
        # Skip script version check.
        [switch]$SkipVersionCheck,
        # Command line filter for TTD monitor
        [string]$TTDCommandlineFilter,
        # Restrict TTD trace to specified modules (Must have extensions)
        [string[]]$TTDModules,
        # Switch to show TTD UI
        [switch]$TTDShowUI,
        # Switch to allow attaching TTD to a process for which TTD was previously collected.
        [switch]$TTDAllowReattach,
        [ValidateSet('GeneralProfile', 'CPU', 'DiskIO', 'FileIO', 'Registry', 'Network', 'Heap', 'Pool', 'VirtualAllocation', 'Audio', 'Video', 'Power', 'InternetExplorer', 'EdgeBrowser', 'Minifilter', 'GPU', 'Handle', 'XAMLActivity', 'HTMLActivity', 'DesktopComposition', 'XAMLAppResponsiveness', 'HTMLResponsiveness', 'ReferenceSet', 'ResidentSet', 'XAMLHTMLAppMemoryAnalysis', 'UTC', 'DotNET', 'WdfTraceLoggingProvider', 'HeapSnapshot')]
        # WPR profiles
        [string[]]$WprProfiles = @('GeneralProfile', 'CPU', 'DiskIO', 'FileIO', 'Registry', 'Network'),
        # Switch to remove cached identites & authentication tokens
        [switch]$RemoveIdentityCache,
        # Switch to skip adding Microsoft.AAD.BrokerPlugin to LoopbackExempt
        [switch]$SkipLoopbackExempt,
        # Enable WebView2 DevTools for the target process
        [switch]$EnableWebView2DevTools
    )

    $runAsAdmin = Test-RunAsAdministrator

    # Explicitly check admin rights depending on the request.
    # admin privilege is required to enable WebView2 DevTools **except** when the target is Monarch.
    # DevTools can be enabled for Monarch by config.json, which does not require admin privilege.
    if (-not $runAsAdmin -and (
            ($Component -join ' ') -match '^Outlook|Netsh|CAPI|LDAP|WAM|WPR|WFP|CrashDump|TTD' -or
            ($EnableWebView2DevTools -and $Component -notcontains 'NewOutlook') -or
            $EnablePageHeap -or
            $RemoveIdentityCache
        )) {
        Write-Warning "Please run as administrator"
        return
    }

    # Try to enable Debug Privilege if running as admin (It's possible that the user does not have SeDebugPrivilege)
    $debugPrivilegeEnabled = $false
    $debugPrivilegeError = $null

    if ($runAsAdmin) {
        $debugPrivilegeError = Enable-DebugPrivilege 2>&1
        $debugPrivilegeEnabled = $null -eq $debugPrivilegeError
    }

    if ($env:PROCESSOR_ARCHITEW6432) {
        Write-Error "32-bit PowerShell is running on 64-bit OS. Please use 64-bit PowerShell from C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
        return
    }

    if (-not $SkipVersionCheck -and -not (Test-ScriptExpiration)) {
        Write-Error "This script is too old. The script version is $Version and it has passed $($Script:ValidTimeSpan.Days) days.`nPlease download the latest version from https://github.com/jpmessaging/OutlookTrace.`nYou can skip this check by using -SkipVersionCheck switch"
        return
    }

    # MS Office must be installed to collect Outlook and TCO.
    # This is just a fail fast. Start-OutlookTrace/TCOTrace fail anyway.
    if ($Component -contains 'Outlook' -or $Component -contains 'TCO') {
        $err = $($null = Get-OfficeInfo -ErrorAction Continue) 2>&1

        if ($err) {
            Write-Error "Component `"Outlook`" or `"TCO`" is specified, but Microsoft Office is not installed"
            return
        }
    }

    $currentUser = Resolve-User ([System.Security.Principal.WindowsIdentity]::GetCurrent().Name)

    # If User is given, use it as the target user; Otherwise, use the logon user.
    if ($PSBoundParameters.ContainsKey('User')) {
        $targetUser = Resolve-User $User

        if (-not $targetUser) {
            return
        }

        # Make sure the target user is signed in to Windows (otherwise the user registry won't be available)
        $logonUser = Get-LogonUser | Where-Object { $_.Sid -eq $targetUser.Sid } | Select-Object -First 1

        if (-not $logonUser) {
            Write-Error "The target user `"$targetUser`" is not signed in to Windows. Please make sure that the user is signed in and try again."
            return
        }
    }
    else {
        # Get logon users
        $logonUserErrors = $($logonUsers = @(Get-LogonUser)) 2>&1

        if ($logonUserErrors) {
            Write-Error "Failed to get logon users.`n$($logonUserErrors -join "`n")"
            return
        }

        $targetUser = switch ($logonUsers.Count) {
            0 {
                Write-Error "Cannot find any logon user"
                return
            }
            1 {
                $logonUsers[0]
            }
            default {
                # Multiple logon users are found. 'User' parameter needs to be used.
                Write-Error "Found multiple logon users ($($logonUsers.Count) users$(if ($logonUsers.Count -le 3) { "; $($logonUsers.Name -join ',')" })). Please specify the target user by `"-User`" parameter"
                return
            }
        }
    }

    if ($Component -contains 'TTD') {
        # For TTD, the current user must have Debug Privilege (even for his/her own processes)
        if (-not $debugPrivilegeEnabled) {
            Write-Error "Cannot collect TTD because the current user `"$currentUser`" does not have Debug Privilege"
            return
        }

        # Validate TTDModules have extension
        $invalidModules = $TTDModules | Where-Object { -not [IO.Path]::GetExtension($_) }

        if ($invalidModules) {
            Write-Error "Module names in TTDModules parameter must have an extension. Invalid module names:$($invalidModules -join ', ')"
            return
        }
    }

    # Collecting Dump/HangDump is possible when the current user has DebugPrivilege or the target process's user is the same as the current user.
    # Otherwise process's handle is not available (crash dumps are OK because they are collected by WER)
    # Note: Even if this check passes, Save-Dump might still fail if the current user does not have Debug Privilege and the target process is running by a different user.
    if (($Component -contains "Dump" -or $Component -contains 'HungDump' -or $Component -contains 'HangDump') -and ($targetUser.Sid -ne $currentUser.Sid -and -not $debugPrivilegeEnabled)) {
        Write-Error -Message "Cannot collect process dump files (Dump or HangDump) for the target user `"$targetUser`" because the current user `"$currentUser`" does not have Debug Privilege"
        return
    }

    if (-not $SkipAutoUpdate) {
        # Save a copy of Get-CommandExpression because it is not exported and it becomes unavailable after reloading the module.
        ${Get-CommandExpression} = (Get-Command Get-CommandExpression).ScriptBlock

        $autoUpdate = Invoke-AutoUpdate

        if ($autoUpdate.Success) {
            Write-Warning "$([IO.Path]::GetFileName($PSCommandPath)) was auto updated from $Version to $($autoUpdate.NewVersion)"

            # Run with a new powershell.exe or pwsh.exe instance instead of invoking again, because native interop might be updated in the new version.
            $PSBoundParameters.Add('SkipAutoUpdate', $true)
            $expression = & ${Get-CommandExpression} -Command $MyInvocation.MyCommand -Parameters $PSBoundParameters

            $currentProcess = Get-Process -Id $PID
            $powerShellExe = $currentProcess.Path
            $currentProcess.Dispose()
            $fileName = [IO.Path]::GetFileName($powerShellExe)

            # If running with other than powershell.exe or pwsh.exe (such as powershell_ise.exe), then warn the user to start over.
            if ($fileName -notmatch '(powershell|pwsh)\.exe') {
                Write-Warning "Please close $fileName and import the module again"
                return
            }

            & $powerShellExe -NoLogo -NoExit -NoProfile -NonInteractive -Command "& { Import-Module $PSCommandPath -DisableNameChecking -Force -ErrorAction Stop; $expression}"
            return
        }
    }

    if (-not (Test-Path $Path -ErrorAction Stop)) {
        $null = New-Item -ItemType Directory $Path -ErrorAction Stop
    }

    # Determine TargetProcessName (must be without extension)
    $TargetProcessName = if ($TargetProcessId) {
        # If TargetProcessId is given, use it (Bail if the process with the given PID is not found)
        if ($proc = Get-SingleProcess -Id $TargetProcessId) {
            $proc.Name | Get-ProcessNameWithoutExtension
        }
        else {
            Write-Error "Cannot find target process with PID $TargetProcessId"
            return
        }
    }
    elseif ($TargetProcessName) {
        # Keep the name without extension in case the user provides something like "aaa.bbb.exe" (just keep "aaa.bbb")
        Get-ProcessNameWithoutExtension $TargetProcessName
    }
    else {
        if ($Component -contains 'NewOutlook') {
            'olk'
        }
        else {
            'outlook'
        }
    }

    # Create a temporary folder to store data.
    $Path = Convert-Path -LiteralPath $Path
    $tempPath = Join-Path $Path -ChildPath $([Guid]::NewGuid().ToString())
    $null = New-Item $tempPath -ItemType directory -ErrorAction Stop

    # Start logging.
    Open-Log -Path (Join-Path $tempPath 'Log.csv') -WithBOM -AutoFlush:$AutoFlush -ErrorAction Stop
    Write-Log "Script Version:$Script:Version (Module Version $($MyInvocation.MyCommand.Module.Version.ToString())); PID:$pid"
    Write-Log "PSVersion:$($PSVersionTable.PSVersion); CLRVersion:$($PSVersionTable.CLRVersion)"
    Write-Log "PROCESSOR_ARCHITECTURE:$env:PROCESSOR_ARCHITECTURE; PROCESSOR_ARCHITEW6432:$env:PROCESSOR_ARCHITEW6432"
    Write-Log "Running as $($currentUser.Name) ($($currentUser.Sid)); RunningAsAdmin:$runAsAdmin; DebugPrivilegeEnabled:$debugPrivilegeEnabled"
    Write-Log "Target user:$($targetUser.Name) ($($targetUser.Sid))"
    Write-Log "TargetProcessName: $TargetProcessName"
    Write-Log "AutoUpdate:$(if ($SkipAutoUpdate) { 'Skipped due to SkipAutoUpdate switch' } else { $autoUpdate.Message })"

    $invocation = Get-CommandExpression -Invocation $MyInvocation
    Write-Log "Invocation:$invocation"

    if ($runAsAdmin -and -not $debugPrivilegeEnabled) {
        Write-Log -Message "Running as admin, but failed to enable Debug Privilege. $debugPrivilegeError" -ErrorRecord $debugPrivilegeError -Category Error
    }

    $ScriptInfo = [PSCustomObject]@{
        Version    = $Script:Version
        Invocation = $invocation
        RunAsUser  = "$($currentUser.Name) ($($currentUser.Sid))"
        TargetUser = "$($targetUser.Name) ($($targetUser.Sid))"
        Start      = [DateTimeOffSet]::Now
        WaitStart  = $null
        WaitStop   = $null
        End        = $null
    }

    try {
        # Set thread culture to en-US for consitent logging.
        Set-ThreadCulture 'en-US' 2>&1 | Write-Log -Category Error

        # Disable Ctrl+C temporarily while collecting data (this does not work in PowerShell ISE)
        $ctrlCDisabled = Disable-CtrlC

        if ($ctrlCDisabled) {
            Write-Log "Ctrl+C is successfully disabled"
        }

        # Call Get-OfficeInfo to populate $Script:OfficeInfoCache so that it can be imported to other runspaces to skip redundant Office info retrieval.
        # This is a minor optimization.
        $null = Get-OfficeInfo -ErrorAction SilentlyContinue

        # To use Start-Task, make sure to open runspaces first and close it when finished.
        # Currently MaxRunspaces is 8 or more because there are 8 tasks at most. 3 of them, processCaptureTask, psrTask, and hangMonitorTask are long running.
        $minimumMaxRunspacesCount = 8
        $vars = 'LogWriter', 'PSDefaultParameterValues', 'MyModulePath', 'Emoji', 'AppUserModelIds', 'OfficeInfoCache' | Get-Variable -ErrorAction SilentlyContinue
        Open-TaskRunspace -Variables $vars -MinRunspaces ([int]$env:NUMBER_OF_PROCESSORS) -MaxRunspaces ([math]::Max($minimumMaxRunspacesCount, (2 * [int]$env:NUMBER_OF_PROCESSORS)))

        # Configure log file mode and max file size for ETW traces (OutlookTrace, WAM, LDAP, and CAPI)
        $PSDefaultParameterValues['Start-*Trace:LogFileMode'] = $LogFileMode

        if ($PSBoundParameters.ContainsKey('MaxFileSizeMB')) {
            $PSDefaultParameterValues['Start-*Trace:MaxFileSizeMB'] = $MaxFileSizeMB
        }
        else {
            # MaxFileSizeMB is not specified by the user. Use default value depending on the log mode.
            if ($LogFileMode -eq 'NewFile') {
                $PSDefaultParameterValues['Start-*Trace:MaxFileSizeMB'] = 256
            }
            else {
                $PSDefaultParameterValues['Start-*Trace:MaxFileSizeMB'] = 2048
            }
        }

        if ($RemoveIdentityCache) {
            Invoke-ScriptBlock { param($User) Remove-IdentityCache @PSBoundParameters } -ArgumentList @{ User = $targetUser }
        }

        # Enable PageHeap for the target process
        if ($EnablePageHeap) {
            $pageHeapEnabled = Enable-PageHeap -ProcessName $TargetProcessName -ErrorAction Stop
        }

        # List of "Started" events for Wait & Close all at once.
        $startedEventList = New-Object System.Collections.Generic.List[System.Threading.EventWaitHandle]

        Write-Log "Starting traces"

        if ($Component -contains 'Configuration') {
            # Sub directories
            $ConfigDir = Join-Path $tempPath 'Configuration'
            $OSDir = Join-Path $ConfigDir 'OS'
            $OfficeDir = Join-Path $ConfigDir 'Office'
            $RegistryDir = Join-Path $ConfigDir 'Registry'
            $NetworkDir = Join-Path $ConfigDir 'Network'
            $MSIPCDir = Join-Path $ConfigDir 'MSIPC'
            $EventDir = Join-Path $ConfigDir 'EventLog'

            $null = New-Item -Path $OSDir -ItemType Directory -ErrorAction Stop
            $targetUser | Export-Clixml -Path (Join-Path $OSDir 'User.xml')

            $PSDefaultParameterValues['Write-Progress:Activity'] = 'Saving Configuration'
            $PSDefaultParameterValues['Write-Progress:Status'] = 'Please wait'
            Write-Progress -PercentComplete 0

            # First start tasks that might take a while.
            # Note:I could use ${Function:***}, but wrapping in a script block allows Write-Log to find the actual function name.
            # Also use $PSBoundParameters instead of $Args to forward arguments because $Args does not work for switch parameters.
            Write-Log "Starting OfficeModuleInfoTask"
            $officeModuleInfoTaskCts = New-Object System.Threading.CancellationTokenSource
            $officeModuleInfoTask = Start-Task -Name 'OfficeModuleInfoTask' -ScriptBlock { param($Path, $CancellationToken) Save-OfficeModuleInfo @PSBoundParameters } `
                -ArgumentList @{
                Path              = $OfficeDir
                CancellationToken = $officeModuleInfoTaskCts.Token
            }

            Write-Log "Starting NetworkInfoTask"
            $networkInfoTaskCts = New-Object System.Threading.CancellationTokenSource
            $networkInfoTask = Start-Task -Name 'NetworkInfoTask' -ScriptBlock { param($Path, $CancellationToken) Save-NetworkInfo @PSBoundParameters } `
                -ArgumentList @{
                Path              = $NetworkDir
                CancellationToken = $networkInfoTaskCts.Token
            }

            Write-Progress -PercentComplete 20

            Write-Log "Starting OfficeRegistryTask"
            $officeRegistryTask = Start-Task -Name 'OfficeRegistryTask' -ScriptBlock { param($Path, $User) Save-OfficeRegistry @PSBoundParameters } `
                -ArgumentList @{
                Path = $RegistryDir
                User = $targetUser
            }

            Write-Log "Starting OSConfigurationTask"
            $osConfigurationTaskCts = New-Object System.Threading.CancellationTokenSource
            $osConfigurationTask = Start-Task -Name 'OSConfigurationTask' -ScriptBlock { param($Path, $User, $CancellationToken) Save-OSConfiguration @PSBoundParameters } `
                -ArgumentList @{
                Path              = $OSDir
                User              = $targetUser
                CancellationToken = $osConfigurationTaskCts.Token
            }

            Write-Progress -PercentComplete 40

            Write-Log "Starting ProcessCaptureTask"
            $processCaptureTaskCts = New-Object System.Threading.CancellationTokenSource
            $processCaptureStartedEvent = New-Object System.Threading.EventWaitHandle($false, [Threading.EventResetMode]::ManualReset)
            $startedEventList.Add($processCaptureStartedEvent)
            $processCaptureTask = Start-Task -Name 'ProcessCaptureTask' -ScriptBlock { param($Path, $NamePattern, $CancellationToken, $StartedEvent) Start-ProcessCapture @PSBoundParameters } `
                -ArgumentList @{
                Path              = $OSDir
                NamePattern       = 'outlook|fiddler|explorer|backgroundTaskHost'
                CancellationToken = $processCaptureTaskCts.Token
                StartedEvent      = $processCaptureStartedEvent
            }

            Write-Log "Starting GPResultTask"
            $gpresultTaskCts = New-Object System.Threading.CancellationTokenSource
            $gpresultTask = Start-Task -Name 'GPResultTask' -ScriptBlock { param($Path, $User, $Format, $CancellationToken) Save-GPResult @PSBoundParameters } `
                -ArgumentList @{
                Path              = $OSDir
                User              = $targetUser
                Format            = 'HTML'
                CancellationToken = $gpresultTaskCts.Token
            }

            Write-Progress -PercentComplete 60

            $PSDefaultParameterValues['Invoke-ScriptBlock:Path'] = $OfficeDir
            Invoke-ScriptBlock { Get-OfficeInfo }
            Invoke-ScriptBlock { Get-ClickToRunConfiguration }
            Invoke-ScriptBlock { Get-PresentationMode }
            Invoke-ScriptBlock { Get-OfficeSymbolInfo }
            $PSDefaultParameterValues['Invoke-ScriptBlock:ArgumentList'] = @{ User = $targetUser }
            Invoke-ScriptBlock { param($User) Get-OutlookAddin @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-OutlookOption @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-AutodiscoverConfig @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-SocialConnectorConfig @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-IMProvider @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-AlternateId @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-UseOnlineContent @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-OfficeIdentityConfig @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-OfficeIdentity @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-PrivacyPolicy @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-MapiCorruptFiles @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-ExperimentConfigs -AppName 'outlook' @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-CloudSettings @PSBoundParameters }
            Invoke-ScriptBlock { param($User) Get-DRMConfig @PSBoundParameters }
            $PSDefaultParameterValues.Remove('Invoke-ScriptBlock:ArgumentList')
            $PSDefaultParameterValues.Remove('Invoke-ScriptBlock:Path')

            Write-Progress -PercentComplete 80

            Invoke-ScriptBlock { param($User, $Path) Save-CachedAutodiscover @PSBoundParameters } -ArgumentList @{ User = $targetUser; Path = Join-Path $OfficeDir 'Cached AutoDiscover' }
            Invoke-ScriptBlock { param($User, $Path) Save-CachedOutlookConfig @PSBoundParameters } -ArgumentList @{ User = $targetUser; Path = Join-Path $OfficeDir 'Cached OutlookConfig' }
            Invoke-ScriptBlock { param($User, $Path) Save-WebServiceCache @PSBoundParameters } -ArgumentList @{ User = $targetUser; Path = Join-Path $OfficeDir 'WebServiceCache' }

            Invoke-ScriptBlock { param($User, $Path) Save-PolicyNudge @PSBoundParameters } -ArgumentList @{ User = $targetUser; Path = Join-Path $OfficeDir 'PolicyNudge' }
            Invoke-ScriptBlock { param($User, $Path) Save-DLP @PSBoundParameters } -ArgumentList @{ User = $targetUser; Path = Join-Path $OfficeDir 'DLP' }
            Invoke-ScriptBlock { param($User, $Path) Save-CLP @PSBoundParameters } -ArgumentList @{ User = $targetUser; Path = Join-Path $OfficeDir 'CLP' }

            # Gather WinINet related data in case Fiddler is started later.
            Invoke-ScriptBlock { param($User) Get-WinInetProxy @PSBoundParameters } -ArgumentList @{ User = $targetUser } -Path $OSDir
            Invoke-ScriptBlock { param($User) Get-ProxyAutoConfig @PSBoundParameters } -ArgumentList @{ User = $targetUser } -Path $OSDir

            Write-Progress -Completed
        }

        # Save list of LoopbackExempted AppContainers and Package Families.
        if ($OSDir) {
            CheckNetIsolation.exe LoopbackExempt -s | Set-Content -Path (Join-Path $OSDir 'LoopbackExempt.txt')
        }

        # Add Microsoft.AAD.BrokerPlugin to Loopback Exempt list if that's appropriate. If it is already added, Add-LoopbackExempt does nothing.
        if (-not $SkipLoopbackExempt -and ($Component -contains 'Fiddler' -or $Component -contains 'Netsh')) {
            $($brokerPlugin = Get-AADBrokerPlugin) 2>&1 | Write-Log -Category Warning

            if ($brokerPlugin) {
                $($loopbackExemptAdded = Add-LoopbackExempt $brokerPlugin.PackageFamilyName) 2>&1 | Write-Log -Category Warning
            }
        }

        $PSDefaultParameterValues['Write-Progress:Activity'] = 'Starting traces'

        if ($Component -contains 'Fiddler') {
            Write-Progress -Status 'Starting Fiddler'

            if ($targetUser.Sid -eq $currentUser.Sid) {
                # $null = Start-FiddlerCap -Path $Path -ErrorAction Stop
                # Write-Warning "FiddlerCap has started. Please manually configure and start capture"
                $null = Start-FiddlerEverywhereReporter -Path $Path -ErrorAction Stop
                Write-Warning "Fiddler Everywhere Reporter has started. Please manually configure and start capture"
            }
            else {
                # If target user is different from current user, don't start FiddlerCap because it won't be able to capture (WinInet proxy needs to be configured for the target user).
                # $fiddler = Start-FiddlerCap -Path $Path -ErrorAction Stop -CheckAvailabilityOnly
                # Write-Warning "Let the user ($($targetUser.Name)) start $($fiddler.FiddlerPath)"

                $fiddler = Start-FiddlerEverywhereReporter -Path $Path -CheckAvailabilityOnly -ErrorAction Stop
                Write-Warning "Let the user ($($targetUser.Name)) start $($fiddler.FiddlerPath)"
            }

            $fiddlerStarted = $true
        }

        if ($Component -contains 'Netsh') {
            Write-Progress -Status 'Starting Netsh trace'

            Enable-EventLog 'Microsoft-Windows-DNS-Client/Operational' | Add-EventLogConfigCache

            # When netsh trace is run for the first time, it does not capture packets (even with "capture=yes").
            # To workaround, netsh is started and stopped immediately.
            $tempNetshName = 'netsh_test'
            Start-NetshTrace -Path (Join-Path $tempPath $tempNetshName) -FileName "$tempNetshName.etl" -ReportMode 'None' -ErrorAction Stop
            Stop-NetshTrace -ErrorAction Stop
            Remove-Item (Join-Path $tempPath $tempNetshName) -Recurse -Force -ErrorAction SilentlyContinue

            Start-NetshTrace -Path (Join-Path $tempPath 'Netsh') -ReportMode $NetshReportMode -ErrorAction Stop
            $netshTraceStarted = $true
        }

        if ($Component -contains 'Outlook') {
            Write-Progress -Status 'Starting Outlook trace'
            # Stop a lingering session if any.
            Stop-OutlookTrace -ErrorAction SilentlyContinue

            $err = Enable-DrmExtendedLogging -User $targetUser 2>&1 | Select-Object -First 1

            if ($err) {
                Write-Log -Message "Enable-DrmExtendedLogging failed. $err" -ErrorRecord $err -Category Error
            }

            Start-OutlookTrace -Path (Join-Path $tempPath 'Outlook') -ErrorAction Stop
            $outlookTraceStarted = $true
        }

        if ($EnableWebView2DevTools -and $Component -notcontains 'NewOutlook') {
            Enable-WebView2DevTools -ExecutableName $TargetProcessName -User $targetUser -ErrorAction Stop
            $webView2DevToolsEnabled = $true
        }

        if ($Component -contains 'NewOutlook') {
            $monarchConfig = @{ 'parameters' = 'enableTracing' }

            if ($EnableWebView2DevTools) {
                $monarchConfig.Add('edgeDevTools', 'autoopen')
            }

            $err = $($null = Add-MonarchConfigEntry -User $targetUser -Entries $monarchConfig) 2>&1 | Select-Object -First 1

            if ($err) {
                Write-Error -Message "Failed to enable tracing for New Outlook. $err" -Exception $err.Exception
                return
            }

            $newOutlookTraceStarted = $true
        }

        if ($Component -contains 'WebView2') {
            Enable-WebView2Netlog -ExecutableName $TargetProcessName -User $targetUser -Path (Join-Path $tempPath 'WebView2') -MaxFileSizeMB 2048 -ErrorAction Stop
            $webView2TraceStarted = $true
        }

        if ($Component -contains 'PSR') {
            Write-Progress -Status 'Starting PSR'

            $err = $($psrAvailable = Test-PSR) 2>&1

            if (-not $psrAvailable) {
                Write-Error -ErrorRecord $err
                return
            }

            # Make sure psr isn't running already.
            $psrProcesses = @(Get-Process psr -ErrorAction SilentlyContinue)

            if ($psrProcesses.Count -gt 0) {
                Write-Error "PSR is already running (PID:$($psrProcesses.ID -join ',')).`nPlease stop PSR first and run again"
                return
            }

            $psrCts = New-Object System.Threading.CancellationTokenSource
            $psrStartedEvent = New-Object System.Threading.EventWaitHandle($false, [Threading.EventResetMode]::ManualReset)
            $startedEventList.Add($psrStartedEvent)
            Write-Log "Starting PSRTask. PsrRecycleInterval:$PsrRecycleInterval"

            $psrTask = Start-Task -Name 'PSRTask' -ScriptBlock { param($Path, $CancellationToken, $WaitInterval, $StartedEvent, $Circular) Start-PsrMonitor @PSBoundParameters } `
                -ArgumentList @{
                Path              = Join-Path $tempPath 'PSR'
                CancellationToken = $psrCts.Token
                WaitInterval      = $PsrRecycleInterval
                StartedEvent      = $psrStartedEvent
                Circular          = $LogFileMode -eq 'Circular'
            }

            $psrStarted = $true
        }

        if ($Component -contains 'LDAP') {
            Start-LDAPTrace -Path (Join-Path $tempPath 'LDAP') -TargetExecutable $TargetProcessName -ErrorAction Stop
            $ldapTraceStarted = $true
        }

        if ($Component -contains 'CAPI') {
            Enable-EventLog 'Microsoft-Windows-CAPI2/Operational' | Add-EventLogConfigCache
            Start-CAPITrace -Path (Join-Path $tempPath 'CAPI') -ErrorAction Stop
            $capiTraceStarted = $true
        }

        if ($Component -contains 'TCO') {
            Start-TCOTrace
            $tcoTraceStarted = $true
        }

        if ($Component -contains 'WAM') {
            Write-Progress -Status 'Starting WAM trace'
            Enable-WamEventLog -ErrorAction SilentlyContinue
            Stop-WamTrace -ErrorAction SilentlyContinue
            Start-WamTrace -Path (Join-Path $tempPath 'WAM') -ErrorAction Stop
            $wamTraceStarted = $true
        }

        if ($Component -contains 'Procmon') {
            Write-Progress -Status 'Starting Procmon'
            $null = Start-Procmon -Path (Join-Path $tempPath 'Procmon') -ProcmonSearchPath $Path -ErrorAction Stop
            $procmonStarted = $true
        }

        if ($Component -contains 'WFP') {
            Write-Progress -Status 'Starting WFP trace'
            $wfpJob = Start-WfpTrace -Path (Join-Path $tempPath 'WFP') -Interval ([TimeSpan]::FromSeconds(15))
            $wfpStarted = $true
        }

        if ($Component -contains 'Performance') {
            Write-Progress -Status 'Starting performance trace'
            Start-PerfTrace -Path (Join-Path $tempPath 'Performance') -ErrorAction Stop
            $perfStarted = $true
        }

        if ($Component -contains 'WPR') {
            Write-Progress -Status 'Starting WPR trace'
            Start-Wpr -Path (Join-Path $tempPath 'WPR') -Profiles $WprProfiles -ErrorAction Stop
            $wprStarted = $true
        }

        if ($Component -contains 'CrashDump') {
            $CrashDumpTargets | Add-WerDumpKey -Path (Join-Path $tempPath 'WerDump')
            $crashDumpStarted = $true
        }

        if ($Component -contains 'Dump') {
            # Close the progress bar for now.
            Write-Progress -Completed

            # Ask a user when she/he wants to save a dump file
            while ($true) {
                Write-Host "Press enter to save a process dump of $TargetProcessName. To quit, press q: " -NoNewline
                $userInput = $host.UI.ReadLine()

                if ($userInput.ToLower().Trim() -eq 'q') {
                    break
                }

                $process = if ($TargetProcessId) {
                    Get-SingleProcess -Id $TargetProcessId
                }
                else {
                    Get-SingleProcess -Name $TargetProcessName -User $targetUser
                }

                if (-not $process) {
                    if ($TargetProcessId) {
                        Write-Host "Cannot find the process with PID $TargetProcessId" -ForegroundColor Red
                        return
                    }
                    else {
                        Write-Host "Cannot find $TargetProcessName. Please start $TargetProcessName" -ForegroundColor Yellow
                        continue
                    }
                }

                $activity = "Saving a process dump of $TargetProcessName"
                Write-Progress -Activity $activity -Status "Please wait" -PercentComplete -1

                $err = $($dumpResult = Save-Dump -Path (Join-Path $tempPath 'Dump') -ProcessId $process.Id -SkipWow64Check:$SkipWow64Check) 2>&1

                Write-Progress -Activity $activity -Status "Done" -Completed

                if ($dumpResult) {
                    Write-Host "A dump file of $($dumpResult.ProcessName) (PID:$($dumpResult.ProcessId)) was successfully saved" -ForegroundColor Green
                    Write-Log "Saved a dump file of $($dumpResult.ProcessName) (PID:$($dumpResult.ProcessId)):$($dumpResult.DumpFile)"
                }
                else {
                    Write-Error "Failed to save a dump file of $($dumpResult.ProcessName) (PID:$($dumpResult.ProcessId)). $err"
                    Write-Log -Message "Save-Dump failed for $($dumpResult.ProcessName) (PID:$($dumpResult.ProcessId)). $err" -ErrorRecord $err -Category Error
                }
            }
        }

        if ($Component -contains 'HungDump' -or $Component -contains 'HangDump') {
            Write-Progress -Status 'Starting HangMonitorTask'
            $hangDumpCts = New-Object System.Threading.CancellationTokenSource
            $monitorStartedEvent = New-Object System.Threading.EventWaitHandle($false, [Threading.EventResetMode]::ManualReset)
            $startedEventList.Add($monitorStartedEvent)

            $hangMonitorArgs = @{
                Path              = Join-Path $tempPath 'HangDump'
                Timeout           = $HangTimeout
                DumpCount         = $MaxHangDumpCount
                CancellationToken = $hangDumpCts.Token
                StartedEvent      = $monitorStartedEvent
                SkipWow64Check    = $SkipWow64Check
            }

            if ($TargetProcessId) {
                $hangMonitorArgs.Id = $TargetProcessId
                Write-Log "Starting hangMonitorTask. TargetProcessId:$($hangMonitorArgs.Id), HangTimeout:$($hangMonitorArgs.Timeout)"
                $hangMonitorTask = Start-Task -Name 'HangMonitorTask' -ScriptBlock { param($Path, $Id, $Timeout, $DumpCount, $CancellationToken, $StartedEvent, $SkipWow64Check) Start-HangMonitor @PSBoundParameters } -ArgumentList $hangMonitorArgs
            }
            else {
                $hangMonitorArgs.Name = $TargetProcessName
                $hangMonitorArgs.User = $targetUser
                Write-Log "Starting hangMonitorTask. TargetProcessName:$($hangMonitorArgs.Name), HangTimeout:$($hangMonitorArgs.Timeout), User:$targetUser"
                $hangMonitorTask = Start-Task -Name 'HangMonitorTask' -ScriptBlock { param($Path, $Name, $User, $Timeout, $DumpCount, $CancellationToken, $StartedEvent, $SkipWow64Check) Start-HangMonitor @PSBoundParameters } -ArgumentList $hangMonitorArgs
            }

            $hangDumpStarted = $true
        }

        if ($Component -contains 'TTD') {
            Write-Progress -Status 'Starting TTD'

            # Download TTD. Instead of installing TTD msix, expand it.
            $ttdPath = Download-TTD -Path $Path -ErrorAction Stop | Expand-TTDMsixBundle | Select-Object -ExpandProperty 'TTDPath'

            # Log TTD version
            $version = Get-ItemProperty $ttdPath | Select-Object -ExpandProperty 'VersionInfo'
            Write-Log "Using $ttdPath (Version:$($version.FileVersion))"

            # Check Authenticode Signature
            if (-not (Test-AuthenticodeSignature $ttdPath -SignerCertificateSubjectPattern '^CN=Microsoft Corporation, O=Microsoft Corporation, L=Redmond, S=Washington, C=US$')) {
                return
            }

            # Common args for Attach-TTD and Start-TTDMonitor.
            $ttdArgs = @{
                TTDPath = $ttdPath
                Path    = Join-Path $tempPath 'TTD'
                Modules = $TTDModules
                ShowUI  = $TTDShowUI
            }

            # If the target process (Outlook, olk, etc) is already running, attach to it. Otherwise, start monitoring
            $process = if ($TargetProcessId) {
                Get-SingleProcess -Id $TargetProcessId
            }
            else {
                Get-SingleProcess -Name $TargetProcessName -User $targetUser -CommandLineFilter $TTDCommandlineFilter
            }

            if ($process) {
                $logMsg = "Attaching TTD to $($process.Name) (PID:$($process.Id))"
                Write-Log $logMsg

                $ttdArgs.ProcessId = $process.Id
                $ttdArgs.NoReattach = -not $TTDAllowReattach

                # Attach TTD with a background task and asynchronously wait
                $attachTask = Start-Task -Name 'AttachTTD' -ScriptBlock { param($TTDPath, $Path, $ProcessID, $Modules, $ShowUI, $NoReattach) Attach-TTD @PSBoundParameters } -ArgumentList $ttdArgs

                $waitMsg = "$logMsg. This might take a while. Please wait"
                $waitCount = 0
                $waitInterval = [TimeSpan]::FromSeconds(1)

                # Wait for the attach task to finish with a progress notification
                while (-not (Wait-Task -Task $attachTask -Timeout $waitInterval)) {
                    Write-Progress -Status ($waitMsg + '.' * $waitCount)
                    $waitCount = ++$waitCount % 10
                }

                $err = $($ttdProcess = Receive-Task -Task $attachTask -AutoRemoveTask -SkipFormatError) 2>&1

                if ($err) {
                    Write-Log -Message "Failed to attach TTD. $err" -ErrorRecord $err -Category Error
                    Write-Error -Message "Failed to attach TTD. $err" -Exception $err.Exception
                    return
                }
            }
            else {
                $ttdArgs.ExecutableName = $TargetProcessName
                $ttdArgs.CommandlineFilter = $TTDCommandlineFilter

                # If, for some reason, lingering "TTD.exe -monitor" is running, stop it first
                Stop-TTDMonitor -ErrorAction SilentlyContinue

                $ttdProcess = Start-TTDMonitor @ttdArgs -ErrorAction Stop
            }

            $ttdProcess | Add-Member -MemberType NoteProperty -Name 'TargetProcessName' -Value $TargetProcessName
            $ttdStarted = $true

            # Set ConnTimeout registry value if target is Outlook.
            if ($TargetProcessName -eq 'Outlook') {
                $savedConnTimeout = Get-ConnTimeout -User $targetUser
                $connTimeout = Set-ConnTimeout -User $targetUser -Value ([TimeSpan]::FromMinutes(5))
                Write-Log "ConnTimeout is set to $($connTimeout.ConnTimeout). Original value is $(if ($null -eq $savedConnTimeout.ConnTimeout) { "null" } else { $savedConnTimeout.ConnTimeout })"
            }
        }

        if ($Component -contains 'Recording') {
            Write-Progress -Status "Starting screen recording"
            $recording = Start-Recording -ZoomItDownloadPath (Join-Path $Path 'ZoomIt') -ZoomItSearchPath $Path -ErrorAction Stop
            $recordingStarted = $true
        }

        # Wait all "Started" events
        if ($startedEventList.Count -gt 0) {
            Write-Progress -Status "Waiting for all tasks to start"
            Write-Log "Waiting for all tasks to start"

            foreach ($evt in $startedEventList) {
                $null = $evt.WaitOne()
                $evt.Dispose()
            }
        }

        Write-Progress -Completed
        $waitStart = Get-Timestamp
        $waitResult = $null

        if ($netshTraceStarted -or $outlookTraceStarted -or $psrStarted -or $ldapTraceStarted -or $capiTraceStarted -or $tcoTraceStarted -or $fiddlerStarted -or $crashDumpStarted -or $procmonStarted -or $wamTraceStarted -or $wfpStarted -or $ttdStarted -or $perfStarted -or $hangDumpStarted -or $wprStarted -or $recordingStarted -or $webView2DevToolsEnabled -or $webView2TraceStarted -or $newOutlookTraceStarted) {
            Write-Log "Waiting for the user to stop"
            $ScriptInfo.WaitStart = [DateTimeOffset]::Now

            Write-Host 'Press enter to stop: ' -NoNewline
            $waitResult = Wait-EnterOrControlC

            if ($waitResult.Key -eq 'Ctrl+C') {
                Write-Warning "Ctrl+C is detected"
            }
        }

        if (-not $waitResult -or $waitResult.Key -eq 'Enter') {
            $startSuccess = $true
        }
    }
    catch {
        # Log & save the exception so that I can analyze later. Then rethrow.
        Write-Log "Terminating Error occured while staring traces" -ErrorRecord $_ -Category Error
        Export-CliXml -InputObject $_ -Path (Join-Path $tempPath 'Exception.xml')
        throw
    }
    finally {
        Write-Log "Stopping traces. $(if ($waitStart) { "Wait duration:$(Get-Elapsed $waitStart)" })"
        $ScriptInfo.WaitStop = [DateTimeOffset]::Now

        $PSDefaultParameterValues['Write-Progress:Activity'] = 'Stopping traces'

        if ($Local:recordingStarted) {
            # This will show the user a Save As dialog
            $err = Stop-Recording 2>&1 | Write-Log -Category Error -PassThru

            if ($startSuccess -and -not $err) {
                Write-Log "Waiting for user to press enter key after saving a recording"
                Write-Host "Please save the recording (Save As dialog should appear). Then press enter to continue:" -ForegroundColor Yellow -NoNewline
                $waitResult = Wait-EnterOrControlC
            }

            # If zoomit was started above, then kill it.
            if ($recording.Started) {
                $zoomIt = Get-Process -Name 'ZoomIt*' | Select-Object -First 1

                if ($zoomIt) {
                    $zoomIt.Kill()
                    Write-Log "$($zoomIt.Name) (PID:$($zoomIt.Id)) was killed"
                    $zoomIt.Dispose()
                }
            }
        }

        if ($Local:ttdStarted) {
            Write-Progress -Status 'Stopping TTD trace'

            if ($ttdProcess.IsAttached) {
                $err = $($ttdProcess | Detach-TTD) 2>&1 | Write-Log -Category Error -PassThru
            }
            else {
                $err = $($ttdProcess | Stop-TTDMonitor) 2>&1 | Write-Log -Category Error -PassThru
            }

            # Stopping or detaching TTD might fail if TTD.exe died during tracing. In this case, ask the user to shutdown Outlook (or whatever TargetProcess is) manually so that trace file is fully written.
            if ($err) {
                $targetProcs = @(Get-Process -Name $ttdProcess.TargetProcessName -ErrorAction SilentlyContinue | `
                        Where-Object { $_.Modules | Where-Object { $_.ModuleName -eq 'TTDRecordCPU.dll' } | Select-Object -First 1 })

                if ($targetProcs.Count) {
                    Write-Host "Please shutdown $($targetProcs[0].Name) (PID:$($targetProcs.Id -join ','))" -ForegroundColor Yellow

                    foreach ($proc in $targetProcs) {
                        Write-Host "Waiting for $($proc.Name) (PID:$($proc.Id)) to shutdown ..." -ForegroundColor Yellow
                        $proc.WaitForExit()
                        $proc.Dispose()
                    }
                }
            }

            $ttdProcess | Cleanup-TTD
        }

        if ($Local:netshTraceStarted) {
            Write-Progress -Status 'Stopping Netsh trace'
            Stop-NetshTrace 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:outlookTraceStarted) {
            Write-Progress -Status 'Stopping Outlook trace'
            Stop-OutlookTrace 2>&1 | Write-Log -Category Error -PassThru
            Disable-DrmExtendedLogging -User $targetUser
        }

        if ($Local:webView2DevToolsEnabled) {
            Disable-WebView2DevTools -ExecutableName $TargetProcessName -User $targetUser 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:newOutlookTraceStarted) {
            Remove-MonarchConfigEntry -User $targetUser -Entries $monarchConfig.Keys 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Component -contains 'NewOutlook') {
            Save-MonarchLog -User $targetUser -Path (Join-Path $tempPath 'Monarch') 2>&1 | Write-Log -Category Error -PassThru
            Save-MonarchSetupLog -User $targetUser -Path (Join-Path $tempPath 'MonarchSetup') 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:webView2TraceStarted) {
            Disable-WebView2Netlog -ExecutableName $TargetProcessName -User $targetUser -ErrorAction Stop

            # The target process (and its WebView2 instances) must be shutdown so that the netlog will be written to the file.
            $processes = @(Get-Process -Name $TargetProcessName -ErrorAction SilentlyContinue)

            if ($processes.Count -gt 0) {
                Write-Host "Please shutdown $TargetProcessName (PID:$($processes.Id -join ','))" -ForegroundColor Yellow

                foreach ($proc in $processes) {
                    Write-Host "Waiting for $($proc.Name) (PID:$($proc.Id)) to shutdown ..." -ForegroundColor Yellow
                    $proc.WaitForExit()
                    $proc.Dispose()
                }
            }
        }

        if ($Local:ldapTraceStarted) {
            Write-Progress -Status 'Stopping LDAP trace'
            Stop-LDAPTrace -TargetExecutable $TargetProcessName 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:capiTraceStarted) {
            Write-Progress -Status 'Stopping CAPI trace'
            Stop-CAPITrace
        }

        if ($Local:tcoTraceStarted) {
            Stop-TcoTrace -Path (Join-Path $tempPath 'TCO')
        }

        if ($Local:wamTraceStarted) {
            Write-Progress -Status 'Stopping WAM trace'
            Stop-WamTrace
        }

        if ($Local:procmonStarted) {
            Write-Progress -Status 'Stopping Procmon'
            Stop-Procmon 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:wfpStarted) {
            Write-Progress -Status 'Stopping WFP trace'
            Stop-WfpTrace $wfpJob
        }

        if ($Local:perfStarted) {
            Stop-PerfTrace 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:wprStarted) {
            Write-Progress -Status 'Stopping WPR trace'
            Stop-Wpr -Path (Join-Path $tempPath 'WPR') | Write-Log -Category Error -PassThru
        }

        if ($Local:hangDumpStarted) {
            $hangDumpCts.Cancel()
            Receive-Task $hangMonitorTask -AutoRemoveTask 2>&1 | Write-Log -Category Error
            $hangDumpCts.Dispose()
        }

        if ($Local:crashDumpStarted) {
            $CrashDumpTargets | Remove-WerDumpKey
        }

        if ($Local:fiddlerStarted) {
            # Write-Warning "Please stop FiddlerCap and save the capture manually"
            Write-Warning "Please stop Fiddler Everywhere Reporter and save the capture manually"
        }

        if ($Local:psrStarted) {
            Write-Progress -Status "Stopping PSR"
            $psrCts.Cancel()
            Receive-Task $psrTask -AutoRemoveTask 2>&1 | Write-Log -Category Error -PassThru
            $psrCts.Dispose()
        }

        # Restore Event Log configurations
        Get-EventLogConfigCache | Restore-EventLog 2>&1 | Write-Log -Category Error -PassThru
        Clear-EventLogConfigCache

        # Wait for the tasks started earlier and save the event logs
        if ($Component -contains 'Configuration') {
            if ($Local:processCaptureTask) {
                Write-Progress -Status 'Stopping Process capture task'
                $processCaptureTaskCts.Cancel()
                $processCaptureTask | Receive-Task -AutoRemoveTask 2>&1 | Write-Log -Category Error
                $processCaptureTaskCts.Dispose()
                Write-Log "$($processCaptureTask.Name) is complete"
            }

            Invoke-ScriptBlock { param($User) Get-OutlookProfile @PSBoundParameters } -ArgumentList @{ User = $targetUser } -Path $OfficeDir
            Invoke-ScriptBlock { param($User) Get-OneAuthAccount @PSBoundParameters } -ArgumentList @{ User = $targetUser } -Path $OfficeDir
            Invoke-ScriptBlock { param($Path, $User) Save-OneAuthAccount @PSBoundParameters } -ArgumentList @{ Path = Join-Path $OfficeDir 'OneAuthAccount'; User = $targetUser }

            if ($Local:startSuccess) {
                Write-Progress -Status 'Saving Event logs'
                Save-EventLog -Path $EventDir 2>&1 | Write-Log -Category Error

                Write-Progress -Status 'Saving MSIPC logs'
                Invoke-ScriptBlock { param($Path, $User, $All) Save-MSIPC @PSBoundParameters } -ArgumentList @{ Path = $MSIPCDir; User = $targetUser; All = $true }
                Invoke-ScriptBlock { param($Path, $User) Save-MIP @PSBoundParameters } -ArgumentList @{ User = $targetUser; Path = Join-Path $OfficeDir 'MIP' }
            }

            if ($Local:osConfigurationTask) {
                Write-Progress -Status 'Saving OS configuration'

                if (-not $Local:startSuccess) {
                    Write-Log "Canceling osConfigurationTask because startSuccess is false"
                    $osConfigurationTaskCts.Cancel()
                }

                $osConfigurationTask | Receive-Task -AutoRemoveTask 2>&1 | Write-Log -Category Error
                $osConfigurationTaskCts.Dispose()
                Write-Log "$($osConfigurationTask.Name) is complete"
            }

            if ($Local:officeRegistryTask) {
                Write-Progress -Status 'Saving Office Registry'
                $officeRegistryTask | Receive-Task -AutoRemoveTask 2>&1 | Write-Log -Category Error
                Write-Log "$($officeRegistryTask.Name) is complete"
            }

            if ($Local:networkInfoTask) {
                Write-Progress -Status 'Saving Network info'

                if (-not $Local:startSuccess) {
                    Write-Log "Canceling networkInfoTask because startSuccess is false"
                    $networkInfoTaskCts.Cancel()
                }

                $networkInfoTask | Receive-Task -AutoRemoveTask 2>&1 | Write-Log -Category Error
                $networkInfoTaskCts.Dispose()
                Write-Log "$($networkInfoTask.Name) is complete"
            }

            if ($Local:officeModuleInfoTask) {
                Write-Progress -Status "Saving Office module info"

                if ($Local:startSuccess) {
                    $timeout = [TimeSpan]::FromSeconds(30)

                    if (Wait-Task $officeModuleInfoTask -Timeout $timeout) {
                        Write-Log "$($officeModuleInfoTask.Name) is complete before timeout"
                    }
                    else {
                        Write-Log "$($officeModuleInfoTask.Name) timed out after $($timeout.TotalSeconds) seconds. Task will be canceled" -Category Warning
                        $officeModuleInfoTaskCts.Cancel()
                    }
                }
                else {
                    Write-Log "Canceling $($officeModuleInfoTask.Name) because startSuccess is false"
                    $officeModuleInfoTaskCts.Cancel()
                }

                $officeModuleInfoTask | Receive-Task -AutoRemoveTask 2>&1 | Write-Log -Category Error
                $officeModuleInfoTaskCts.Dispose()
                Write-Log "$($officeModuleInfoTask.Name) is complete"
            }

            if ($Local:gpresultTask) {
                Write-Progress -Status 'Saving Group Policy'

                if ($Local:startSuccess) {
                    # If collecting only Configuration, then do not timeout.
                    if ($Component.Count -eq 1) {
                        $timeout = [System.Threading.Timeout]::InfiniteTimeSpan
                    }
                    else {
                        $timeout = [TimeSpan]::FromSeconds(30)
                    }

                    if (Wait-Task -Task $gpresultTask -Timeout $timeout) {
                        Write-Log "$($gpresultTask.Name) is complete before timeout"
                    }
                    else {
                        Write-Log "$($gpresultTask.Name) timed out after $($timeout.TotalSeconds) seconds. Task will be canceled" -Category Warning
                        $gpresultTaskCts.Cancel()
                    }
                }
                else {
                    Write-Log "Canceling $($gpresultTask.Name) because startSuccess is false"
                    $gpresultTaskCts.Cancel()
                }

                $gpresultTask | Receive-Task -AutoRemoveTask 2>&1 | Write-Log -Category Error
                $gpresultTaskCts.Dispose()
                Write-Log "$($gpresultTask.Name) is complete"
            }
        }

        # Restore ConnTimeout
        if ($Local:savedConnTimeout) {
            # null value indicates the registry value did not exist
            if ($null -eq $savedConnTimeout.ConnTimeout) {
                Remove-ConnTimeout -User $targetUser
                Write-Log "ConnTimeout is removed"
            }
            else {
                $null = Set-ConnTimeout -User $targetUser -Value $savedConnTimeout.ConnTimeout
                Write-Log "ConnTimeout is restored to $($savedConnTimeout.ConnTimeout)"
            }
        }

        if ($Local:pageHeapEnabled) {
            Disable-PageHeap -ProcessName $TargetProcessName 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:loopbackExemptAdded) {
            Remove-LoopbackExempt $brokerPlugin.PackageFamilyName 2>&1 | Write-Log -Category Error -PassThru
        }

        if ($Local:debugPrivilegeEnabled) {
            Disable-DebugPrivilege 2>&1 | Write-Log -Category Error
        }

        Write-Progress -Completed
        Reset-ThreadCulture 2>&1 | Write-Log -Category Error
        Close-TaskRunspace 2>&1 | Write-Log -Category Error
        Close-Log

        if ($Local:ctrlCDisabled) {
            $null = Enable-CtrlC
        }

        $ScriptInfo.End = [DateTimeOffset]::Now
        $ScriptInfo | Export-CliXml (Join-Path $tempPath 'ScriptInfo.xml')
    }

    # Bail if something failed or user interruped with Ctrl+C.
    if (-not $Local:startSuccess) {
        Write-Warning "Temporary folder is `"$tempPath`""
        return
    }

    $archiveName = "Outlook_$($env:COMPUTERNAME)_$(Get-DateTimeString)"

    if ($SkipArchive) {
        # Rename with a job because it might take a while if Windows Search's SearchProtocolHost.exe opens the folder.
        $null = Start-Job { param($LiteralPath, $NewName) Rename-Item @PSBoundParameters } -ArgumentList $tempPath, $archiveName
        return
    }

    $archive = Compress-Folder -Path $tempPath -Destination $Path -ArchiveType $ArchiveType -ErrorAction Stop
    Rename-Item $archive.ArchivePath -NewName "$archiveName$([IO.Path]::GetExtension($archive.ArchivePath))"

    if (Test-Path $tempPath) {
        $null = Start-Job { param($LiteralPath) Remove-Item @PSBoundParameters -Recurse -Force } -ArgumentList $tempPath
    }

    Write-Host "The collected data is `"$(Join-Path $Path "$archiveName$([IO.Path]::GetExtension($archive.ArchivePath))")`"" -ForegroundColor Green
    Invoke-Item $Path
}

# Configure Export-Clixml, Out-File, Set-Content to use UTF8 by default.
if ($PSDefaultParameterValues -ne $null -and -not $PSDefaultParameterValues.Contains("Export-CliXml:Encoding")) {
    $PSDefaultParameterValues.Add("Export-Clixml:Encoding", 'UTF8')
}

if ($PSDefaultParameterValues -ne $null -and -not $PSDefaultParameterValues.Contains("Out-File:Encoding")) {
    $PSDefaultParameterValues.Add("Out-File:Encoding", 'utf8')
}

if ($PSDefaultParameterValues -ne $null -and -not $PSDefaultParameterValues.Contains("Set-Content:Encoding")) {
    $PSDefaultParameterValues.Add("Set-Content:Encoding", 'utf8')
}

# Some emoji chars (https://unicode.org/emoji/charts/full-emoji-list.html)
$Script:Emoji = @{
    Information = [Char]::ConvertFromUtf32(0x2139)
    Warning     = [Char]::ConvertFromUtf32(0x26A0)
    Error       = [Char]::ConvertFromUtf32(0x26D4) # This is actually "NoEntry" emoji
}

# Enforce TLS 1.2 or above
[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

# Add type for Win32 interop
if (-not ('Win32.Kernel32' -as [type])) {
    Add-Type -TypeDefinition $Win32Interop
}

# Save this module path ("...\OutlookTrace.psm1") so that functions can easily find it when running in other runspaces.
$Script:MyModulePath = $PSCommandPath

$Script:ValidTimeSpan = [TimeSpan]::FromDays(90)

# This is a hash WamInterop.dll before compression.
$Script:WamInteropSHA256 = 'DB11E70B3840508805DA88A786FD4B468BE6911211A34F1FB09F87EBA67883BE'

$Script:CompressedWamInteropBytes = @'
7X0LfFPl3f8vtzaUlgRstAhK1CB1zFpIxUJBEtroE03/ltIKCtqGNqWZbdLlQovTWQx1hkMc2+Sdr9NXRP+KutexG1Z0W8qtrVQt6GYd77b6zs1T62ZRh0Un5//5Pc9zkpM0Bd7r/+bpp/md7/O7PPf7c86pvHU7aABACwCSBNAN7LLB2a9xAJg2Z980+NmUVy/pVrlevaSm2Rs0twX8GwLuVnOD2+fzh8zrPeZA2Gf2+swVN60yt/obPUV5eTkWbuOCtqd2rZred0L+/+3DR8aqKB0YW0vpq2MVlPaP1U7vO/GV7f1jK6f3nbjVu/ZEiOr0n9BN7zvx8SM91P3jR/rGqim95gSjr1Bc7W1oRvty2KscAI33ZcENNcZG2W0MLjVPVU+zQgkAfI25xfHeSG87VcDv1QBZXEemMMYTEQA0UK+SlWQyEbPb4h0ALQDwyA6AAfRgEGAYaRygk9uj1zDAy5gv3wTYlikz7gEoRHo3gI0GVI4owJB68jwsCnk6QgCgX8gDhPFV+gsAZoD6okCjO+QGeHclswnVAFCaKmcDsBUxMRjKBYA9AIB06wS5eFEbE6RxjPOE/IcM9gLBQANGn6cNpj08kknO0+JvYGmEaUXl/mmC3IrJU+L/z4tEPiiMfKYKZ0mmzXaAbkxmEjlYeGBgYIBE11nMtTevJpEPqoigm74TgFgPkmiFhTiFcSK8T4QTlV3xULazl9nqOmnYghlAuv5i2PJTeiMZtjyLtYNIuit+CECEiy5E0nU8NBPNFxNBQ4QjUpV++xiR8rJ+CDB6Ad79/TkAEquxFIsPoB0BRXsrLLTEoU7MZSklUZfF7IrlDXoBXMIhIvyGmioWhrriHRegto3Kib0qVHJZbCRqIJG7LKUQymGc2/TojctSLB7JAhAOjOq6V0N2JwoTYh0Qb7sYNR+x3M+Sparu9tsO0HTRk+hdloJaInxANn/QSQOlG/snnkCOMSJ8RqK1Yq+DJmiv42UHisR0r34NgEQdfSTm6CZRxx7S6xAxSr2OwTkFVGK+l0oMkV4HFmNwxSpFV0z35gbk1u4hscqd4qgBQKjc2dVvuB9liHCbSKK37SRdx8MWEp1Duo4btjzBE4olLlUTdQAjArpzX4mgccUcIomZHm1GdEQyEsEhkqhDJF3x0M9IrFIUl2Sz7PvaswDW+Bgx/Pii1c8ChC8ivY6d1ErMdPOzSPLqngUQq64EsB4nQt4CdIwaSFd/KJsIKjmPL0XnruMh3cgGSZKI0EuEyjFM6xOzMbaPWDA1ncJao1P4htkp/PG2AyRWOyiumgnAy2RB7Wr7zSkpv/FRRcr/lginSLQ23uugnVkirlNIV39Yb42TqGN41CynLxFUrphjmMRMJ5oAMAEqh0m0crjXsfNHNPmvPrUBwBUN7ya9DmzQoCtuuH8XNbzzx5DKIoKKxGpFqaoUhaI0cSqHxU91AIJD7IqH9UR4XUTRyLg61EF6seuFXkc3toJEMPQ6dgZUE00Kb0hVtq54x2VEOCCn1oFZrGSiENl8EBPCfnsdTaydQp9oKQDYzu8LCgAG+H0uuvc6dmbnp3kTq91JYpV9osZIc/Sue2jY+0Tr/ES6G0k0RBN/NSY+bRRO9DoGPzkPk2nZsSa0eHei4Dqs/Q5r3B67RSW8Ye0X/fMxvOOkK27Ygu0yiToGex1DKBm7cY4Ymo3sQXSNrtGT2BojiZb1luuRPybpjj5NK8c/NaKimkRrB0n0tiEiTOt1iDfRFLt7jPQ6xnmKSVXFXfGOosgrEhGmijAfQFirJ7HKQbFFi9XcFVtnqXIKawudQrDYKfzRXsdSThT6xPfPpylXOSgOTKNRH8A2kkQWQ0gnXqnlzaNtFYl8YCbC26xchXLFB7+CFYtmKIkcNK89MGCrXXXzahJrsfSQzR9gTImgG3hYLqnzhDzhKQAPEbRz1wDAPlYGtH2CVr1YV/g0gOGB52nO5M16GkD87oUAkWWGpwEkQ9cOZm3vEgBrP4k6Xu919GKv3Os4giEgvY63MCCS6cEygJdwcGDtF94gUccfJNOmJQCYJSTqeE8yNSwBeNHAMuRDyeRaQvO9l/Q6JBqVqONTEtP9bj29zSa9DpQFyXQeFczrfAqgKaq7+ykAsXMmthBNZTr/UwCGLc8BgGF13DDdcYFkykdxoY/Eai+QTH9YjPVhzj/O3390XBgXHJexuzHJFGZi+zASkun7ixENka54eIpk+g5D1n7J9MslAIYXTNlPYcnT1WPgeissmIpgfxGHathJVVn70ZWwaKyz2OT+o7fCUow0GrIURu+ymCXTtdR05TysWF/DdnjzQcyvutvX3naAl/3Vcn5HevTiZxoAYbwrHi7Flswa6ZfGDD15X/2fAJERVbiYCDcasVDkifcUYtDK6aBvn5lm2hGxeSbr0UqFXiwpdQe6+jcNSKaZZVhNIz36kW9rWJ2LfFDqEvpJTHfYjYWqR4/RMosH1bSIldI+OvJBYUXUXkAEp1HUFWIG0PJJy6wwnWDXh76pifCKVGXcruzb9Vif5Yh9RLv0t0nM9DZ6Jrxm78ZQS6aHS7HJC08h0TljUnnBqIEIN+pd2Gz/BmuakfXNQshSyiIzMED7vDFDj71Aist+JdIv8jqm1aaCyIeq8DJMpPkk0mPk1es1Wt5v1HP4K2WqLSxITzVp04eS6Y+LWVoJTprk2S5hulNaX9A9DbI7D0xwN0/iXjjBHdtdqb7YyRJQZqfzSyfRsyXdk3nwCmaDVG+0rboZO7DIB4QIupf+ITGqKnYJH2HfFTNl1QG8iBEXf3iBXAUMW7DTITHdiTpW3Olwn0Q1JBbU42CnkPTS2Yi1Xyy9nA14CjFIi2kXV2Exk5jpC66LtmlnhzIC8qLlNPz5OBoqFB2SJI3q5ZLbW15Ax4WLrw1dRiLXQkhPhNfES7D7jl5LuqRQHhGyifC6VKUfVVuPO6MXk0+Pz4p/OjgXUwE9KcaaZTTRckvst9fdvvbAwIBtVS1PCDMRPnMKQ0SosbQRYcT+S/SWCK87hMNO4YRkOn8RlsFQvUM4TGKmodspUzJJV1NnJ3N+u447i8x5IXPOkZ2PUudwHhHewOBvPC1Jo7N4i92ttkHnaB4RXiVRq4hNHK1HZgzqbWsVZVolxWndivRhMVZFRFVYR+tUV3zTp5Kp9hqsw6yvbLEUyNEzrI4T4ZRhuor02mmKkl57gVwxMWtx5iOs0bqENmPk82zDfd/GMOWg4yiJvJpNykRiWCGSWG4rzmtwIKO1nhy9lmw+hZO2wJUkZp9HynoM98Wo0T7RgmndFQ/rYkT36hUk1jaPRP48TKLXjY/qxWxkCmMkWmd0Cr8hmuMkeo1LOECi/gIivCaZ7imhDXlUax39iit2dcHtdEQXvUWW7rUXZOPIRzggmVahbH9TNLcMKyeh47kWS5WceAfEJbQxU/SXzgISOZW90U6H8fmVNEKbP6PxuNQl2Mad8+MkIupJZHxOew5KXAEAozkv6gDg1StcQtyJ8cunWdRbTkOCpbcpqpH7XVquauy19pvt2OwU0nYt75bbsDk7cjXG/Y4ClzDuEhqMRDjknH/QVTbeXnpjrGQpiQaNJPJF9kYdEcpGNUT4/IZY7oabYtrlJGYqoAbuteLY5mRTRbSkfWQtzix+dVqi1z1E6HXOP+gs6zXce7MK4KbYV5c6rCedwqsk0p9Nyl5vn06EX2MKHX2fzN9PysSNK8iLTFe6h2j65eysS2Snic5c+sTa82h2Grb8nLYBitwsIzHtV7DVKOtT2DKsGCex61Vo41tHqUouLTWPOoWTo3oxC80JY5UayRW9w0ii3yi4Kaa1VMawIX+Nxt9NhDIivCWZggsBKoVeEjPNXIfj8gHJVL8QDebToth0XbTEl8g+Itw0TuafIpEP9SQisexrTck+HP82zwAYvQRHtSZTwvpLa7l19ULZatSK493IwUJ7nf12+232dbQuilMAYED8I/7ysVksL7YWs+aqBcwtpkOcqGtRu57EdDm34q2KCD20HY/p+m9hDtivSnOf4LrYL7K+KqZ7GiVwMqESfotikunuBQAnD6hCefuw+mJkfjBdnp7K/ZKyrO8nsTz3LXQcRKJTSWyVnsSI3jBdLZm+soC25kEaCg2LKZbe1Iv2EjGXxSxejs1tzKTxsxmrWfzHObytKUgt7mYieI0u4TMMQNmv22eQ6EojiWwqyN6oIcJM68nRRS7BW1ApvOcUDrnm/4nMP+QqG25f4opuMjox65kUiS29o7Lr3dAUwwuHncJA08fPNUVLVmFM22jdTmbJgZQKQOYfcpYdNNy7WIX5+br1ZKLsOxVl33UOZf8L3pTdYuRln862Ym3znJE/Dztp2b/hbGX/RWXZd9Gyn2PElmsMC70rpm2lc+zoN4w3xpYWO4XXaAqsJ8J8IvxaMm28CiA1EW6Qy315tOSbinJfOU7mj5DIX/Qk8sWc9pwbJpb7V8U2A3plHXnhNM5735BMF0wwT82O/lac+4UkDYgS/g6weUQig+nUq5kIus0PyFMJsVJ4pxLbM1yRIYLu6YexVvU4hbecQiWmXWiKNBjNGulTAYjnXwwgDC0bU2k7wzdYj9m7MQoklnfhGgDx44v4MN308WoAcQhhVzw8tTcL5Ue+hc1RrLJbGqwUDnLz4qGL0GDX8XB29OIRD0r0OuJ8Thm39os3XoQl4dd0NvnOOEa9csgVC/eRyN3D2S7D9eE+0tVv2KJDTamfRPokzE/Dih4ixZ2xpdfZu4toSXjLKbwm/jAXgJT1Grb8BlcJ5h8mR8dJZFwybDlMZQapL+/9HatKZZ/40Sl2Q70ihusr++QIi1NoTMeJUDtEIvv/TsV/9HdJclhP0lWrm1l1W7eaVfPXcH7aFQ+VuKLhbhKr7caoS4Nd8fB5RKjsJoKKpYhk7IqHZrsWh7tDUzClxM//hjF+XfzebIARlSRJFdFFCva/IBv9Pj4uSa7F4fjoLCLQZLt5NkD0Ysr7FaZa5O44UKW4+DS1eZgIlSKOq7qn0nFVc7JO0mnLgOGFnjyA7M6ufsP/wEYv0S6Jn8wCEPrE45IkYZLhStj1NP3eEPTiSDaALMuGri7hlV67/ncDLz27r1eb3RldmevAvpc3r8Lb4q04LU60YNHprJFlNgRTwWosjn0oOFenEEy2k8kZwMAnGLWpbEo9dVb6lDo1XER4m4dLWJEbtecS4QYjibK5VxZbclK2q3J4tt2cCM8OZcBlfluSH87Er0nyazPxS5P8qzPxZyf5pkx8SPL/psnAf7c2wf91Jn5fkv/zTPwfJvk7MvG3J/nhTPxQkl+bib8myb96At9GBF1vNDnnIbGV+sMVlkIViemuqaZ5SqIq7C9junm1vK+j817aa35yBe01L6pN9Jry7OInuJQbOWhTliva/76zMmP/+yyz9EbNhP43Tf/xzPpfY/rPTdQnMd3/rJkw/gisVI4/0vxYltmPLObHNSsn+hHZpEeWCz0yOOz6AxNsjlRltPkTXJJIWEqu6+HQwSa83Y2dKImV3Ebn3WVj7Q3iP9A5aJ9LOGw9Jv7gArrkJAxiazgf5/310TXaqJ5E4rNJdIUxZld9a0VBU9R162wMhrDOsgZzpe4AG7QMY98XM13dIo9i3jifLk7i7b98QXnfuUPmvYA8vn6A+xDyqqPuvm/JXd+4UzjlFOK46HsCGyVhUDgi/uF8ujq2+3uszc53CZUFuJfhEq43EmG1XjBIg6TXMcY7qTFrv/gUqsRux+XfMbpOjGvAVomuE4vJdWJcKz9RzabOd4skevcwwcXjsqHQeSRSRifGR0T9GE6My0an4dQYW+xh8W8f0hZ8jG48VI6Jf/pQkrbTUYN1QBynjeI6S0dihyFtvbUm2fFj9bn/vkTsK4V3hM9cwgneIPLWMLoyl8RuMcpNZ2pMX6aTP2UsT2aK5VQey7BIouFELM9PxvJSjFLU6hJOj053CWWk6ySP65QPJamySwp9nU4hsonQZnYK01iLvtgE4GTLFDiXFF6XfsNae8OWd1I2JuRg5K/ki/IiiVaKVBBX9Ymgsh6TqgrpDsVDf5WkEVwcwTXNSpEIjjHM9hkuAeMsEqHPjqJCpWg9jsEoEQfzAYQxl3C3KAwR6YgzNruuKx660PDCVMn0k3l0iX8LXb2PjKojh6Xwn63HK4UBl3CADULuwILadTx0GVsFKC+IiCpD1+O4XvO1fF5XDliPiQ0U0GCHdOIyRLQMYDqNie/8RZKctBenpeAjDY5u11lsTmFtqVMI2ui6tP12+7q62w4Ir4nVOKgRhkiMzEZ7c1wx7SJM5mk46jANWABG1kiSZD0mmXotOBv68eUAvXA+XcT758sBRhZLktQVN0S9WMVNz16OlSuxl2WsTVYv/3YM92fC27z2rDASoVrvEir1uONGa0+scnjz57i6Ez5fzP2c1ls37iFhAYDzAAY2f65D7kyX0Ct+/CkV2L2eC/xhBhWYplJxgfU4wImZ3pMFfskEVDbgAm4mcHkDF3iUCeBeHROoZwIeWeAuJjAVZAt1TOBJWWAtE8B1HyZwOxP4oyywhAlMx3EyFbiNCVzayAVmMoGahMA6JuCWBcanU4HcRBjWMoGdssBbTGBaQuBWJvAHWWAvE8hLCNzCBC72cIEdTKAgIbCGCdwmC4SYAA7bmMBqJvCILLAKBVzC68Ib4v0sH3EfjLJKkZU+H8XyIuiObqajQtf8fpdwtBJ7nN86I38cZru+u81s8d9u+FWcCK8cOuUbOvSO+/ihU23H4eAfPQXHVc75RwxzcMsKDv0pfMMwibxvPvTFWz1d8fCtpOxo+H175J3Zocud84+SmO4VJw70ew6d9hsP/mvrNvWhL8JHDv3t+LFDX7y1vysevuLQeLuz7FjI1GSYU4EV7H11U8VidUjvLDsWPkHX+mgvpD9waLz9Y8Mv4i/OAYD5fUIPkfqIhvOckXfGQt27taGf8UA75/c3GXx9TQZ3f5OhrR8Mc7bQPe6PDf4VYyTyvrHJEO5pMrwV74qHczDMfx7ZSLcz11n0hl/Eme0DAwMjR07TOVzq1dQk2yNleS92AoSNpKfH2PRpjySFVQdIT79xZL1OsW4W02mc8tjo5H5VKIeuP4gX0+Uh5cpBcgwQyyvYhlX/s0sABF1+J53k6bYBCKbzkBGP6qR7AKKaxA6U/UXcgnIJ2kFB9+49AOVRrUoy/eQSqnlA4INwIs391SWJgqH0b7eA/m1F/zRd8fBMEsvbIQD0auiQgus2XIKbn1K4iOWXw9pPYiafAGDnI4+8W6iZBm4m9GJkXAoNJQIp5NVSYbZblt9HYnnFAsZw4T0A9qjWKHv0mRkDOTKVrRPJ14ifb+qlh19cP43NdWdi53bTNLqEfB7eOxkj9B5LZhL5XApliRE9rkLd9te03MX1KPFpXD1X852YCes5hV3HQssj76tCRfgzO/KZKpSTPHchPpsDYNjLdMVWBXAKg0hHZgKuGsQNO3oovFCljFBib6GQCB+5hBPWfvGKqQBb4oYtuLki5k5Bg0P3V1jqbS+oIsvm49kcQ9cvcfCgm7UVAAMibpyCKqGbxMpcALFDDyD+lJ6UMH1ipqXhT2YAcWkeXVC/Qsxm4rjBcJDxf4788/PQ6OEoO4xjWygZ9h4RvzEVwLZFCpeLR3HaKgyRSCmEzLjQE8+hZvJdwuF9qOEUXiOCRjLZzACSrjqqOJ7CthBYCrP7F3EdWIxNBdg+ob3CoW2xYe8pQZcXxSDfk4cjxXUWG4kcLK47IPVFdZ/cDyB+mC0njjmybDqGO+wSt04BELuyAcTtUzE+J/EsCCba3iPi8zkA1mM2w97XxTdoTg2JP5iCG8wK64pbFsaRHIDtciDpGRtXtMJSEK3BAZ/LoucZaHMKY3Rs13UsXLDYtOp+gHuMLNw4ULTR1fXYCikyrmpfQQTd+9j6dcXD2S9hIo3qJZN+Di7M4CkbPBCC2/wu4TAbwYS/kCRhCOdfONTZoWS9f1xmRSRVeFFXPLyQjvyR99pxHPicNOzoEZ+gi1i6EPM1NE2WkUzfuRigSwrpIpImfG3CrEbhY2geEXRLUsNrlCUlU9XFcrhHs6zHkbIETUY7LX+T+5hOYZxOBfBIk06UtBivXrrfk7ZNORJh7fKLWNBevSJhEWtOpWAvxS5AOCrmQYYzUXxvh/rXUEiEE7aTh7Qhk12w6Z0Na7SfDrka4kTztvOyIdxB+D3h4yccZRULRE80RysMe9WGvTdo7Ia9cUv2Uk0w72SPITSjQugfyVUBCKcqhLcj780J6x3W/pHT1Pv9WqHXfjJuw8Fj/p1E2j+qIZpBh7Xf3jOqswv9jq7joaubtlcY9s4gkf0au7C/R8Tm88IKIW4/uV+NE4/8FWhnNBsFnJpBqcdediTwqkM4igte36erqxeN9kuSYW9O5ynNxoUVhr099s5hgz1mG1+q3ngxx9n2mO3vSzUbp3W+s7zzlNnQhV3ZaJ7dsLdvS3/I2XnK3B5GScPeLRpxEYBd2BZ5cxGAU3NEeoem5uh53Zjuo7ndOEMZ1XXjIinRDNql/RVlbxnu/QY2oFMqDHtvUGHP7IzlLiDCIRIZHifW3AIi3IVZuc5SiltNWLfMt4/8dFySxCLM1O0diwDuWwRwzyKAry8CeHURAKjUoFGpNRqVWpvpSvRnvPYZcS6xzlJqjRt2bT7hC3laNn/k9XmcU49u/vh6jy9cIQxNfYPGBZeYwbBLOBW+fe7YcslAenU/7cAzCDid0e3pwHO1krQsnqWCUOGy+iw1hC5Z1obkQt2eU3+XIuPmdgt5UQX4h5P5J3qC+RWCrmkLgD3Sp6qI6tZuARjNrhB01VuwxzyG5c/msJ60nrRHPs++a421vxtbFsMu4f0K4Yhh3x+nBKfaI33qiqjOvAW7W9VdBirxIvpg2FUhHLNHPrfclduNx3Ct/ejysT3y+RV3zei+grsIH4/qHNZ+61+IoPu0nW+9k8jw6V7dQDvrJnp1h9tZ206iujfaAQz73ssPziGR4Q97dU8nWd3tKPtwOzvkadj33ixD5Ksq6o1qkPT8q5lMHSTRGkuxYd97sw2Rv9CevcJSbMlammXo+j12+rr6doBIn75Xd1M7HrAFiOoq2wHsJ3vMIU+kz9yrW9QOgMUoqitBxuZ3ADSD2M5g4CPDX5Co7irKOIWM8DXMi+Glw+G5RNDlo/28UxsBbCQyfLxX995GFlwS1Y1vxOQngu7DjRj8P10QzCWGfWMFJKr73UYc5u771/OCS5L2riJC3sGNuKv5zqAknbYb9h6O6n5wL9rK++FGmh8bp5LIO78i0bxHuAFT8CLbycOq0AXUDDHsGz4vOJVsntuxEeAeOrBssdhof2dMaQGT+0P3/YWO3o/jNhd12IQDSDq+KSaCbhUG6KWFu/5w5T/iSayyAyEj+XSQRHV3IiNysHgtXaGx4ekAevhbMo3RdZ8KPDZZgadk2i4AEOJkAQV3MBDDg5LMxcvFcf+g5x0zsfYReurAigt41j5Cx3d4xpxc1ke6rYmQHCGGij4SzftxGIB8epRE894Ly0EaILE872bcGJj7LF0MwvHhZoCRXVp+NiumQ5xMj5huZQrG8dhbdPypt4i/Zzfq5MCM8udp6Wjvq3SQiUeDiED07Kxj3nmbAUIzSFlfKJ+7qDYDhP+6kA3K9qhSB3nMPw21lys+/7kkcQnxJ3hmqE88j/mVzfXFKVoAhRHU71z2FM6Nwh7xAWZoHonl/aATQPxXisNGEst7AvExxr+aG2sy+HUvLcVJyj26O1j709bJ2h90wnvSqwtzp8O65Z0AqtQY0PBna+lAbJp4WoM34Vy6Dp0xxon40rCkpwY/44FCdJ1uDDvnEfEFNY3G+ZHPVeHpdOCABy+EXslUS1fuaiwdgovuMxbilu/I2+rEEJf61071Q5gMW/CcIg6DX1UDiLez9JlCXXrYManUETjqW/vFubgujUKz2VGr1PF5fzj7sO6SewBU4genJEn8VE3Twyj+ld6Ep1n7xT+qM6YIiXxQ4BJ6uitvBWharHt0vySFv04a8gb309oZQ6J5ZfNifP4gvKZ7qhrF7AXhStf8/YYX7PkkEi8gmh7DC84sEsuPumK5gySqtTjLekKXC1W5rrL9gQKB6DWvuMp6gtMiHRa4W7swPpq/RzVqJJF44ejRhfHRrIXxUTUNXEH6fjKb7xj2vi0uVNFEzNtyPDzFGiff0l3xzeQ2S5p857LzvkmHvG+HtFuOhfPEP6nYAPh3Kp7pshaJ6TZ9U1H/hH7F4Cptf/2ib9+IbdWy+5GU/SF4oWEOPbLcFQ9lSaYb6HLZAT0p+0NghI3e+Pmygcns3cTskYz2PjvvXOztT1vyoF28QsYaX6xb83UAww56tG1AmrtrOoA0t4L+Xkd/2+hvgP7i+os0988z8HeI/r5Cfz+hvyfpL66XSXM/ovez6f1het9Hfz+jvz+jdpqM+NtMf9dT97uou4/+rjEm/f2E+Ut/bfT3M/prob/nU8lOen8v/W2kvxdTm8PGZCLsUaUmkJVFO7V+s0NOTuGWUiJ8VCmMEWHEKRwlwmtO4ZQrVq4VD38iSScd2iZ6INuwIy7Fu8q1oVku4fVKXAD9DVb/xGmrkd2nJUkedCdPYGVeP5GG0wp4On+uGpfpkuUltrUeAEYK35QkWy2b+78vOEojw1qsDBFP6edEqLSJ+jfZkgUeC96KWyEjOejC799/Q57247jFKNsh8tNTNOR0HT/hh2FvZT11Hdn0d8WagZJvFm//O24LMN0Eh2mVf87PArD+/H0iqAQ6XyyM1tCnIHZ9KEkuwdEm1DYTobJevPczZquYhkPhH9W19m8u1QHEDQ/2CD23HRj4dz9A8uX1f/W17QepuJ+RTv5cW2cfpzh7YJMadt3A9dZw6uN0BqeXc3r6YUbHOH2X02OcLkrz/xjH73L6V07HOTXyZ7++wmkJp9dyejOnLWnPiL2c5k8O7tYorjYeHvl6nj7akry2puGbOa7gdH0a/33+7Jk+zf33HK/j/v2S40FObWnh2MftPJn2LNvWNHwn1/dxejHnl3L6UFo4qrm7L83OYBq2pOmNpeGcRxk9zdP7ZFq638X5D3Gaz6mZUxunRZz+huvv43QPd/8Jx7dyLF8fcPfhNH+Ny9nzmjKN2xgdTqPy5eJy/+mXSq3R6rKyOckGThnJygYVw4xkZQOnlOiQr2Z8SrKygVN1gs+wSsacavk/+s/0NVyfUUoon2GVjDnVJPUZHwliTtUJPsMqGXOKJmT/tcx/LfefUkqY/xRTQv1nFAnXZ3wk1H9G1Qk+wyoZc6pV+M/0NVyfUSSMz7BKxpxqkvqMr+Z8TtUJPsMqGXNKYyjHX8fir+PxR0oJjz9iSlj8KUUix5/ykbD4U4qEx59iJCz+jGp1yfgzfQ3XZxQJjz/TlzGnmqQ+46s5n1N1gs+wSsac6pTxZ/5ruf+UIuH+U4yE+c+oRpvwn/HVnM+pOsFnWCVjTrUK/5m+huszqtbI+gyrZMypJqnP+GrO51Sd4DOskjGncoVPrf88/7N46ZDzP4vlP8WcIknkP/KR8PxHikTOf8RIeP5TqtVlJfOf6mu4PqNI5Pyn+jLmVJPUZ3w153OqTvAZVsmYU12WIv7Mfy33n1Ikcv4z/znmVKNN+M/4as7nVJ3gM6ySMadahf9MX8P1GVVrZH2GVTLmVJPUZ3w153OqTvAZVsmY06xM+c/jjxSJHH/ESHj8KdVodYn4U76a8zlVJ/gMq2TMqVaX9J/pa7g+o2qNrM+wSsacapL6jK/mfE7VCT7DKhlzqssQf+4/pWqNVvafYpWMOdVoE/qMr+Z8TtUJPsMqGXOqneg/12dUrZH5DKtkzKlmgj7HnKrT+WlYpvrs7KzsrCwd/mfpdFqZ4r9Oq9WkY5niv1ajUZ+Nn45liv8atVr1H9U/Gz8dyxT/1SpVYvyjn5IzNTdvmiEVTTOw8UsSKxH+s/47yVcixk/FScR+mf9K/SRi/FScREl9JT+JZH4qlpFM5fgr/ZeR7L8SJ1FSX8lPIpmfimWU6r9SX0YyPxXLSKmv5MsoyU/FcijS46+foow/Q8n4J3ESKeOf5CdRMv5KLKNU/5X6MkrGX4llpNRX8mWU5KdihibGX+k/Q0n/lVhGSn0lX0ZJfipmKN1/pT5DSX4qZihVX8lnSMlPxck8TM//nKnK/EekzH8ZJ1Fq/sv8JFLmfxLLKD3/k/oyUuZ/EssoNf+TfBkp81+JGZoYf6X/DCnzX+k/Q6n5r/Q/nZ+KGUr3X6nPkDL/lZihVH0lnyElPxUjypz/yvgjUsY/iWWUGv8kX0bK+CsxQ+n+K/UZUsZfiRlK1VfyGVLyUzGiTPFX+o9I6b8SM5Sqr+QzpOSnYkQT/VfqI1LyUzGidH0lH1EqPxWn9/Bn6v9T6z/DSZRe/xk/iVLrv4xlNLH+y/oySq3/MpZRev2X+TJKrf9JzGim+p/0n6HU+p/0n6H0+p/0P52fihmaWP+T+gyl1v8kZii9/if5DKXWfyXG38z5r4w/otT6r4w/ovT6r4x/Kj8VMzSx/ivjn6qfihlKr//K+KfzUzGiTPFX+o8otf4r/UeUXv+V/qfzUzGiif4r9RGl1n8lRpSur+QjSuWn4ty8c63/qfkvYxml57/Ml1Fq/icxQxPzP6nPUGr+JzFD6fmf5DOUmv9KjDRT/JX+I0rNf6X/iNLzX+l/Oj8VI5rov1IfUWr+KzGidH0lH1EqPxXnTD23/E+NfxIzlB7/JJ+h1PgrMd5N9F+pjyg1/kqMKF1fyUeUyk/F+innEv9U/5WYrl2k6Sv58rq1Mv5KLK87n8n/VH4qlteNJtc/Mz8dG6dNy52Wm5uD/7k5OXqZ4n+OXp+VjmWK//qsLO3Z+OlYpvifpdWq/6P6Z+OnY5niv1atnrD+kWl9Q4lTxxET54+Z5odKnO7HZP5P1r5N1n6dqXyeMf9zc/W5er0W//Va7Zf7YV/uh325H/blftiX+2Ff7od9uR/2/+F+mHn27ILZBQX5+F+Qn2+UKf7nG4256Vim+I9jibPx07FM5XHIf1T/bPx0PNn4J32cd87jKb0+4/kieV4hzyfkcZo8f0ied2E09XyKcj+aUeX+cWr5SMvPggJjgdGox38Mm3SW62zHpSaTL7yHnc/aeVXqOS3jffyc1xxGu+cx+lBXZnfjlszudvBBAzSDHwKwGnzQCOXQAm4IQpD6o+SbYTV4qYwf2nk41tzL7DxyAaPbObVwGuf00ht//vuP2p6r/X685ReHfrd3TCt2f3Lx5kUVex+pOLLhBXxai130BVoA190fYXrjXL+mgNFGTvs4HeZ0nFPjTEaLOSWcatLsL0rD5X6nryHgafX4QpU19tqge4OHMhrAD62wnqaIB4qgEVrodwvkK90lGAp4fRvMIb/f3OL3bYD17kazOxBwbzL7PO3mFo9vQ6gZ5SpaWq73hOwNIe9Gd8jr913nbgj5A5uges3mnIq7Qjf/9NhnRa6Lr+t/cP77Dw6MDDvj0l8bX/n22u2yP+VL1lXx701c523xBM2FHaWLrli32utr9LcHzTd6Q8F1C4rXOX0NLeFGz7oFxUXFRQsXLSguLipe19DW1u71BULr2O96d9BTRAOluP4T7bcznaImf9jXSCNb1Az4kgx8Dwa+6gLfZoEvrMB3UuBrJ/DNEvjyCHw/BL4CAt/ygC9ywHAd/NN1q7+/1rVir7nw0u+sLvmdnKIPTVK+CyapDzRfWlr8DTRAALW+O3z+dp/Z09HgaWNO9Ppu275773fdveLpl8//3fdO78WnQeilrAlBKIJV4IEGCEMAvBCCTVAEdghDCJrBAz4IgRcawE2pH3xQBKvBA+uhCMppzfIkXM6kJctWght84IYN4IGAnF/z51+12uurrjFv9ASCXr9vyULMkauLrcXWoqsBBu9KbT9SvpXxn3jZ9mQ+TzpUzdxFTidc/0Xhmewq4e1n+jXMwzfG6bgc3lWM6jnFS/6GCj7uOQ8AHrwP4EFfKg8/A5KP57DvA3g5jYcPWedrAAbvAxhM403LEDaZh2/XwgdY340CvPv1f1/8C7fydpLT3JcZLVXED6A4JVt2/gygCr+3cs/kdlG+WcHvSJNFG/Il93P42CXaVV71WNs3A+zcDFAYARjqBNjTCXB/4iT+Wa5/p27h5lRclYY70rDsR/plfDH5jRxlPG33pspt38uoOU1uOM2fQS5nTJMbT5Mz8kdx9GlyxjR/4z9jTw2nh69vc+bwwTmGD84xfHCW8FV1J5sEpVxhmhxeKIdpPZyhXNI+oDOze+Ek7qUZ3Okj3Z0TZfH5kJ0Kf1PGaC+y/F6TIcyD+5jN9Pi1pZWloXszly9luHYr7K95KXO6xdPCMJlNqqvgbX9pkvxK0++89+xhBT4Oq4pkTi9ME4z//Rls7NyTOb3G02T3RABsXQDxrrOHY2iScKBfaNeYGJUmr/hPM4ejM022dAtAfMu5haN+S+ZwoF9o96EM4Rj7aeZ8hjT/zhYGjIs4if/oB9oryKBf8LPM/nemyZ4tL9D/5q7M/qMfaO+hDPq2SfqR8fT4T+I3HYtM4i/aRjvG+1J18NVTmk5Np+s+9s2x0H2s3b6/FOD7pQCflQLcsBgAP9iRVwYwuwygqAxAfy2AzQ5QXMTGXTuvAthpADDbAHBAjzx83qx6VcUq1ztPbT7P03TafeGOhz65zIkvuoLV7lanL+QJ+NuK2hrXs7Bcwv8x/fDFXteX17iwc9hTzL9tZmmlI4o9+JEw+XtnllafpbgYxmwA+GED5taR+FZakRe/TWa5GvWGqtlnzoqKixuaNgAYV7E+pai8usayptxO0yPV7VZ0M6e4OalcYaoblStOcXNRudJUNypnS3GronIk1Y3KVaW41VC5NaluVK5+FcDO+QDyd93k78cxbKmh4b0HIDc74UaH2CX3AeADtNxto78l1NrIx3whTcL9zjvvbFy/AfvfrdzvQKjB4rTT8BhT3G6l4SlQutUwOXOKG5Mr3Mo+T1cUaqET868qMI4Fi2UdxLcyndKtAKVagKIOFte2BwDiWTLGjE9+h6/Iw2Twe3z4DDIvC/h1PKj5PhvDcjcrujV/P6XMlMjP8D2ZnXBjU+w9APjonPx9PGxbMeAUWwJsTJmdwDRuYy8B4Oswi9YH2SIE/yag/O08/B4ey4tgoMFSvIDm6yD7UCF3o+HGuplen9SnTy/rm//98z8QTuuU30A8y5Xo+VVaFWhXAMyclQW5JdMh97v6tuz6rCqbDWDdVoAbMK88WwHu2AqgnnbdcgDtm+pFMPOyLDCF8sFUMgNMH02l8tu2Ap2/UfkdmIG/UKu/Bk+qbQAzL8mC80rOh/M+mjKc3cbsvyzLH9oKcBQLQA5+7iJ+7d9tAPo8DbysLVAXA6iy1JC1UF013aQHU6MRTCUGMH132lhu29Qq23J8rQxA4RQBYLYAkJVTasKXlKEl29fob9Yv1Veos/JlO8Uz52TBdNUs0LVp6zXF6irj1WzdRJWjhZySbMhZmNVG02U9wEyePuhPswBQ3yoAqAtBZcgCQ2M2GEqywLBwatvMmTrIuTdrWNumqccwo018A4lqahZMXZg9TP2qUherZuhhRk0OzCiZAjMWThvObZtar5o+BaavyBubOjxlMDsuS8rhyUqG514AVX4O5JdMg/yFxrFpw7mDOXGWXzMvnQL5+1NsFKurADCdLdtwugdQf8U2APX9MNOkhqyAujgRRhqXXDCUTAVDYGrbzIuywFBiAIOiLDRvA7gRbbSijadg5rwcmNlohJklBpgZmDFmHJ4Wp/lhA3hwG0AZ1iksB49uA9AeygabGlQzsmBGKA9mlOTCjO9OrVLp1KArYT0V/irT+s1tAB3vbAN4dxvAJ2hDb1QDqD9A76d3Yhdzvlqvhpk5akwfWg70MQDvjBhAfgygTU0XWKfn6CBnRTJfqpezPub0AoDWhQD1tIUC6F8I8KYCT6dpr4ec6qw21MG2qcAKsMQK0Mllcq0AVVaAhzlutQJ0KPiINyn4U2ZlwawSA8wKXDBsasuvR7sY719ZAXaWAOyxM0rLabW6SmXTgy2UBYYaPRhKsrGc1aumaGHKDN2wpk1df8ljWnisRg+6kmwwXgMw6xp8cx72o2qAGn2KG7dZPAXT+FKWDrQvXgbw22UAY3ZGVWoVYLlRTdHBlBWKsphhXEHbPsV4BccTNdh5p40HsZ0mDwK0PZi5MRq/mNGH8BORGa7BDP7skT88yy/M06EHAAYz+HGXLItf48lw6X98bvZLv31m+/WT2Ledo/2HzmI/Pon9jnO0P34W++bEamzqtecc7a/Zfmb7nZPYF8/RfvdZ7A9PYt/8k3OzX/CdM9u3fSez/TXnaL/jLPZ3TmL/oXO0P3QW+/DdzPYHz9F+6XfPUv4nsa//6TmW/7PYj09iv+oc7Y+fxb75e5ntbz9H+2u+d5byP4n9eAb7b14+UW4sg1w+LtSmtbfd3wMY/t7Z21t9Br6Rz1PT/elI80c5Z1XKDczLsM40SdufaPcnCWfzz86e7vRz0g9mTu/xSezKlzxebtnB7KjlfNwBUL8DoHkHwDoTwGwjwDd2ADyA71cFlXL+2tjSAuUBjzvksfsamv0Btp8E1Z6vhz3BUI3/Do8PYOihpJ9bHgZoWwnQpnB7/mEA/UqAnfjqTn51/gCgtIrNSxJy+O6TKoAqhe62R/BTvQDjCrmdjwBsrwLo+8ek275HAeqrAQoV7yX5l0cB4tUAuxVypx8FsFUDFCvc4DGAvpUA9Qq3Sx8DGF8JYFa4VTwG0L0SQK9wa34MYOdKgA6F23cfAzBWA8QV8dj7GMCalQCdCrffPwZQgLqKuH3lcQBjFcD9CnuljwOYqwF2KnTrHwcoXQmwXeHW+ThA4UqAhxS6ux4HKK4GqFfIHXwcYBy/wprh+vI9O+z68j07/2+9Z0cFFd6ge32Lp6Y54HE3urzrA+7ApnJ3S0sQTHC9J1Tpbwy3eIjb19jiWY37ddd7QuV+X9Df4uGNHrjbvFe2Bq9s9/qubPAHPFe2MCMtfnejJ3Bly4IrF15ZTFvMCZINzNCVLdakzHNQ4WlipqsC/obVAF61y+9udDb4fathA70vDweC/sBqOKa63hNatSlY7m/xB1YEwsFmgL+qqz0bvMGQJ1De4g4GHR2rAZagXHmL1+MLVXsaQnAT4gpP8I6Qv02OxVx0s/saPMGQPwDrEV3nD3g2BHC7nwvdyRt9BtF07SpHtXUhC/kD6uV1a9hGfp0nEPAHbMFQo812i31NlWNFhe1WgMpVN5dXLSjhMQWoqyvv6Lgu4G7lCRwoAbgM6uqCoca6kCfQ6vW5Qx5YCq2e1oa2TQDX4l3QE8K5HpNK7PPXNfhR4tIJ7o2eYCjg3wTLULfVv9EDZdReaxuutNXVldcF2zwN3iZvQ10zCwSWCgxYTXMAI5k4SDBXDtmmNk+d19fkl23XtXiDIYCby6tr/0eNs9KxoKS4bgGLo9KNudSAe70/EIJSqPP6NrpbvI11bW5MgpAnUOfzo12MnScQ8PkBvgHeYHuwzd3gAXgC2huCLdizFkBTwOOh4W9wt7T4PO3NMBNa6UEIgEVo2RvCBIRrkvd1HlgOdUFPc12TtwU9w+AUQF2D39fk3RAOeOp87kDA317nDmzYCGBlml53i/fOBMvj2+gN+H14vAagJEXC7/N0eEN1IaxMNB88HZ6GcCiNcT7UNSBMrQuB0JWBsC/kbfVgdVnAq0KaBDuSoxRIl2j2uNtS+Bao9rR43EHPqurVLn/DHY6OhpZw0LsRzwTZG74e9gYmchbDavcdHntLS7nf1+jFnL/ZHfCyWF0Fq1o8nrYJnFXVqwFgZdgT2FTlCTT5A61uX4On3B/G4RLk0TYjHAh4fCGs0p5g0NkI0xWurPFxNmLOshod8rTWeFs99iCe2sE7/J5AIrFXubzBEPG4Gye0KMFNvobmSdMoRWLSVqkt4G/yYqt0BittLB4hGvDgZLnG/AtimT6jNS+mU4u/4Q5P4xnlaKtCa2l6SdCAM2mjKhxsdvhCgU00nWAqVPtvCng30NbE5fZtCLs3eBT1GjDNecYQj7sNd6GRXkfrmJre22nVugJWeUKOjbT0Z/G2kELMfihv8Qd5QwaLYLXbiw3oKq9vQ4vnpvVfw3ZXhz653MGQAyMCcL7ss72xMeDBVfI8QF95NwQzAVt7jmhLroJqf8YDZ5AN5X4WIrTASpSnsdIdCDa7sVG7yeWw19bIbXV6ytIjXix9WbouyCyXXsUm8Gn0zyTBfDpTLjf4W1P457KmL89j2O4JvSg827lN+YXi/97r1dvMx5relKTwQ8yv9LNIezpSzycVLbffvN7dWEfPEtb5PO11rMNkXWVG+drmgCcYbgnVuRuwhNY1enxeT6ONpiOqTOZPQq894PdtqGNVNU3tjHo+f6jO29rWQk9Tpvl4Jj25W3MHNoRRVal4Jj1/OFTnb6pbjwOO4L8hfj5/HW1AmtwNnn9L/BpwfERj6d7o9rZgQ55QPze9AB9pTciOM+s3u30bPI11wZA7lB7gM6ZrS4tng7ulrtUTavY30p7/nMIr61H/uO/p4T2XcMt2Gj1IQ546dzDo3UAHA+eWbtgptqSmVab6MaH88LoxmXyLf4O3QTniPFO9w3ZcYTCTXGLseGa5RLyYz5kTNJP9xPhxkvRabknUumAisW21yy127LtvavMEaMtf7kepkKeRj51ttas96+nSC1+GqabBs5X7Ax7bas96mz0cavb4Ql52Vta2ytMQDnhDm2z8MLAcA9t1iQO+6azaYLM74GEjYNvyBcuXL7e0u72huiZ/oK5BDg6G1Jka1P+GoNkwzWwltlvsy+11VXbHiv/CUCy0ltictlu5nykZnzk/W+kksg5HJ3Vh3P32BGyW4uJz1P8/PdE5+O9I+QxBWUiz4kztV4baVIeH5TMkf0Z9lvAW93rv/xGVcE2mcJ8p/sstXzYi/7c0Ipnyr1Uew9Pa3+q+w1OXdEqtgaTKkVpenfyBiDOWp4VWW5XDXuWwr0nUpEzhcPLJxL+1/P2bw3MG+xMuI8BMIzsjhfsV1ukAtq0AJdMBnp8B0LYVYM8MgMvzAXZuBSjMB7jEBPDuVgA8JIOHZuj5KhPAWhOARWB7H5deAPBVgT7/hM9CQYVAn42CX1wAUCXQ56Fg6AKmi/RvFwCsEehzTlBdANAm0Gec4HAB0w3NBLjzQoBOAeCuCwEunwXwkABQMgugZhazg3TDbAD8DmXzbIA3ZrPwvDkb4JcXA7yM/l4McOxiJm+cA7BqDsCbAjt/8J05TH7nHID4HIBhlJ8DsOsSAFEAePISgLcvw8V8gA8uAyiwMHmkq/j9OgvbR8J7pM/ze9x/GuH3H1gAcueye6Rf5fdIXfweaQu/R7qN3yP9Ib9HOsDvkX7A75HmXs7tXw7wVX6P1MXvkbbwe6S4b/jVbYxOn8fccY9wJb/Hfbyf83vcq5P4PR4a3FUIsHQbwJOFADuuAHBtA3joCgBpPkDbNjykB3BJEcCT29jZz9uvAvjZNoDOqwD+6SqA+DZ2FvTIVczm4FUAi4vZva0Y4Pf8HhYAVCxg91ULABoWABzcBtC2AODwApangwsAfr0QoCAGMLwQ4E48axMD6LQC7C0BeDIGEC8B+KKElTE8y3Tl1Uy3+GqAKdcAvBmDlDMwSFeVAnwSY7R7MUAuniFcDDCM/wKjjy0BMD8AMLwE4PMlzCYeaLq+jN1XlQFs4/fbywCmLOXlcCnAYn5vWwpQy+/rlwI8sxSg6gGAPUsB3uXuY0sBtMu47jKAG/l91TKAd5YBFD4AMLYMwHQtSyvztQA38vu2awF+ci0r8/FrAdR4ZgrT2Qaw28bqVNwGsN8GUI9xsQH8Gc9xPQCAx+sutQP8C4bTDnC7HWB8Gzv71MHd8QzTw/we6fP8Hs8o/dkOMBBjZ4b0KwDIJOd2vrz+d10quleOzxmmu+NiUHEGd/x8GeHnTu/O8CDZ0uUdrS3ys3jL5i0oKp5n9vga/I1e34Zl82prrruydJ45GHL7Gt0tfp9n2bxNnuC85dfm5Sx1B4Oe1vUtm8wdrS2+4LJ54YBvSbCh2dPqDl7Z6m0I+IP+phCudS1xB1uLNi6YZ251+7xNnmDoZqVv1+blmM1LQ4FwMOT0Nfm5tUvPYs16KdUzm5cG+fiDY7N5aYCNWzyNVQHvRm+LZ4MnmGAq2Q66fu/1+1yejZ4Wcwv+LpvnDjp9G/13eALzzGGvna5ILZvX5G4JeuaZr0p6ctXkviy9KiVMS69KRA6T7So53a7NyzmXLK9iZ5qHdg3vEneN7RrfpX8C2gDwgMPu3Xt2x3f37R7cPbR7eLe4e2z3+G54hjxT9cyaZ+qfaX5m5zO7n9nzTPcz8Wf6nhl8ZuiZ4WfEZwafG3pu+DnxubHnxp8b++Gaf277545/hucLnjc/X/h88fOlz8OP9D8y/qjgR3geugLPHOwc3Kl/3PZ4x+N7HhcfN+9as+uhXYO79E9UPbH9ifgTY08UPGl7svnJnU/Gn9z+1OBTxt1Vu43PDD675rnt+IHxLy/4j17/Cw==
'@

Export-ModuleMember -Function Test-ProcessElevated, Get-Privilege, Test-DebugPrivilege, Enable-DebugPrivilege, Disable-DebugPrivilege, Start-WamTrace, Stop-WamTrace, Start-OutlookTrace, Stop-OutlookTrace, Start-NetshTrace, Stop-NetshTrace, Start-PSR, Stop-PSR, Save-EventLog, Get-InstalledUpdate, Get-InstalledProgram, Get-UserShellFolder, Save-OfficeRegistry, Get-ProxySetting, Get-WinInetProxy, Get-WinHttpDefaultProxy, Get-ProxyAutoConfig, Save-OSConfiguration, Get-NlmConnectivity, Get-NlmNetworkConnection, Get-WSCAntivirus, Save-CachedAutodiscover, Remove-CachedAutodiscover, Save-CachedOutlookConfig, Remove-CachedOutlookConfig, Remove-IdentityCache, Start-LdapTrace, Stop-LdapTrace, Get-OfficeModuleInfo, Save-OfficeModuleInfo, Start-CAPITrace, Stop-CapiTrace, Start-FiddlerCap, Start-FiddlerEverywhereReporter, Start-Procmon, Stop-Procmon, Start-TcoTrace, Stop-TcoTrace, Get-ConnTimeout, Set-ConnTimeout, Remove-ConnTimeout, Get-OfficeInfo, Add-WerDumpKey, Remove-WerDumpKey, Start-WfpTrace, Stop-WfpTrace, Test-Wow64Process, Save-Dump, Save-HangDump, Save-MSIPC, Save-MIP, Enable-DrmExtendedLogging, Disable-DrmExtendedLogging, Get-DRMConfig, Get-EtwSession, Stop-EtwSession, Get-Token, Test-Autodiscover, Get-LogonUser, Get-JoinInformation, Get-OutlookProfile, Set-MapiAccountName, Get-OutlookAddin, Get-ClickToRunConfiguration, Get-WebView2, Get-DeviceJoinStatus, Save-NetworkInfo, Download-TTD, Expand-TTDMsixBundle, Install-TTD, Uninstall-TTD, Start-TTDMonitor, Stop-TTDMonitor, Cleanup-TTD, Attach-TTD, Detach-TTD, Start-PerfTrace, Stop-PerfTrace, Start-Wpr, Stop-Wpr, Get-IMProvider, Get-MeteredNetworkCost, Save-PolicyNudge, Save-CLP, Save-DLP, Invoke-WamSignOut, Enable-PageHeap, Disable-PageHeap, Get-OfficeIdentityConfig, Get-OfficeIdentity, Get-OneAuthAccount, Remove-OneAuthAccount, Get-AlternateId, Get-UseOnlineContent, Get-AutodiscoverConfig, Add-AutodiscoverConfig, Remove-AutodiscoverConfig, Get-SocialConnectorConfig, Get-ImageFileExecutionOptions, Start-Recording, Stop-Recording, Get-OutlookOption, Get-WordMailOption, Get-ImageInfo, Get-SymbolInfo, Get-OfficeSymbolInfo, Get-PresentationMode, Get-AnsiCodePage, Get-PrivacyPolicy, Save-GPResult, Get-AppContainerRegistryAcl, Get-StructuredQuerySchema, Get-NetFrameworkVersion, Get-MapiCorruptFiles, Save-MonarchLog, Save-MonarchSetupLog, Add-MonarchConfigEntry, Remove-MonarchConfigEntry, Enable-WebView2DevTools, Disable-WebView2DevTools, Enable-WebView2Netlog, Disable-WebView2Netlog, Get-WebView2Flags, Add-WebView2Flags, Remove-WebView2Flags, Get-FileExtEditFlags, Get-ExperimentConfigs, Remove-ExperimentConfigs, Get-CloudSettings, Get-ProcessWithModule, Get-PickLogonProfile, Enable-PickLogonProfile, Disable-PickLogonProfile, Enable-AccountSetupV2, Disable-AccountSetupV2, Save-USOSharedLog, Receive-WinRTAsyncResult, Get-WebAccount, Get-WebAccountProvider, Get-TokenSilently, Invoke-WebAccountSignOut, Invoke-RequestToken, Get-ToastNotifier, Show-ToastNotification, Get-AuthTrustedDomains, Add-AuthTrustedDomains, Remove-AuthTrustedDomains, Enable-AdfsModernAuth, Disable-AdfsModernAuth, Get-WorkplaceJoin, Disable-WorkplaceJoin, Enable-WorkplaceJoin, Add-LoopbackExempt, Remove-LoopbackExempt, Remove-DeliveryFolderEntryID, Get-StoredCredential, Remove-StoredCredential, Get-MsiComponentPath, Get-OutlookInstallPath, Get-DefaultMailClient, Compress-File, Save-MdmDiagnostics, Collect-OutlookInfo
