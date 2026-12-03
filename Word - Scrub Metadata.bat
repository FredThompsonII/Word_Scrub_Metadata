@echo off
REM Word - Scrub Metadata.bat
REM (c) Fred Thompson
REM
REM Writes a scrubbed copy of each Word document beside the original as name_cleaned. The original is never
REM changed. The copy looks the same on the page but loses its document properties, tracked deletions, hidden
REM text, invisible and watermark characters, editing IDs, comment authors, local file paths, off-page text boxes
REM and photo GPS data.
REM
REM With Word installed it also blanks text set in its background color, tiny text, squeezed text and text hidden
REM behind a picture, using spaces stretched to the same width, and it handles .doc, .dot and .rtf files.
REM
REM Drop folders or Word files on this file or into its window. Subfolders are included. Q, EXIT or QUIT quits.
REM The settings below can be changed. The work is done by the C# block at the end of this file, compiled in
REM memory each time it runs.

        cd /d %~dp0
        setlocal DisableDelayedExpansion                                                                                & REM Rule #135 deviation 1: dropped and typed filenames may contain an exclamation mark
        set "EXITCODE=0"

REM -- These are the settings you can change.

        set "COLOR_MATCH=5"                                                                                             & REM Text this close in color to its background is hidden. 0 = exact match only
        set "SQUEEZE_PCT=10"                                                                                            & REM Text squeezed to this width percent or less is hidden
        set "TINY_PT=4"                                                                                                 & REM Text this size in points or smaller is hidden
        set "UPDATE_FORMAT=1"                                                                                           & REM 1 = save .doc, .dot and .rtf as current formats, 0 = keep the old format
        set "WORD_TIMEOUT=120"                                                                                          & REM Seconds Word gets per file before it is closed and the file is listed as failed
        set "YELLOW_MATCH=32"                                                                                           & REM Like COLOR_MATCH, but for yellow against white, which the eye barely separates

REM -- These are the helper file names for this run.

        set "SELF=%~f0"
        set "DATA_DIR=%~dp0- Data"
        set "PS_LOADER=%DATA_DIR%\_Word_Scrub_Loader_%RANDOM%.ps1"
        set "ROOTSFILE="
        set "OLD_CP="

REM -- The console switches to UTF-8 so filenames in any language reach the C# intact.

    REM cmd.exe writes the roots file in the console code page. :CLEANUP puts the old code page back.
        for /f "tokens=2 delims=:." %%C in ('chcp') do set "OLD_CP=%%C"
        if defined OLD_CP set "OLD_CP=%OLD_CP: =%"
        chcp 65001 >nul

REM -- The window is made 45 lines tall so the instructions fit. The scroll-back is kept.

        powershell -NoProfile -Command "try { $ui = $Host.UI.RawUI; $h = [Math]::Min(45, $ui.MaxPhysicalWindowSize.Height); if ($ui.BufferSize.Height -lt $h) { $ui.BufferSize = New-Object Management.Automation.Host.Size($ui.BufferSize.Width, $h) }; if ($ui.WindowSize.Height -lt $h) { $ui.WindowSize = New-Object Management.Automation.Host.Size($ui.WindowSize.Width, $h) } } catch { }" >nul 2>&1

REM -- The - Data folder is created and the loader that compiles the C# block is written into it.

        if not exist "%DATA_DIR%\" mkdir "%DATA_DIR%" >nul 2>&1
        if exist "%DATA_DIR%\" goto :DATA_READY
        echo   ERROR: Can't create the folder "%DATA_DIR%".
        set "EXITCODE=1"
        pause
        goto :CLEANUP

    :DATA_READY

    REM Method A redirect-first: under 20 lines, no backticks. The one pipe is escaped with a caret.
        > "%PS_LOADER%" echo param([string]$BatchFile, [string]$RootsFile)
        >> "%PS_LOADER%" echo $src = New-Object Text.StringBuilder
        >> "%PS_LOADER%" echo $copy = $false
        >> "%PS_LOADER%" echo foreach ($line in [IO.File]::ReadAllLines($BatchFile)) {
        >> "%PS_LOADER%" echo     if ($line -ceq '###END:WordScrub.cs###') { break }
        >> "%PS_LOADER%" echo     if ($copy) { [void]$src.AppendLine($line) }
        >> "%PS_LOADER%" echo     if ($line -ceq '###MEMORY:WordScrub.cs###') { $copy = $true }
        >> "%PS_LOADER%" echo }
        >> "%PS_LOADER%" echo if ($src.Length -eq 0) { Write-Host '  ERROR: The C# block is missing from the batch file.'; exit 2 }
        >> "%PS_LOADER%" echo $options = New-Object CodeDom.Compiler.CompilerParameters
        >> "%PS_LOADER%" echo $options.GenerateInMemory = $true
        >> "%PS_LOADER%" echo foreach ($r in 'System.dll', 'System.Core.dll', 'System.Xml.dll', 'System.IO.Compression.dll', 'Microsoft.CSharp.dll') { [void]$options.ReferencedAssemblies.Add($r) }
        >> "%PS_LOADER%" echo $result = (New-Object Microsoft.CSharp.CSharpCodeProvider).CompileAssemblyFromSource($options, $src.ToString())
        >> "%PS_LOADER%" echo $errors = @($result.Errors ^| Where-Object { -not $_.IsWarning })
        >> "%PS_LOADER%" echo if ($errors.Count -gt 0) { foreach ($e in $errors) { Write-Host ('  C# line ' + $e.Line + ': ' + $e.ErrorText) }; exit 2 }
        >> "%PS_LOADER%" echo exit [int]$result.CompiledAssembly.GetType('FredTools.WordScrub').GetMethod('Run').Invoke($null, [object[]]@($RootsFile))
        if exist "%PS_LOADER%" goto :LOADER_READY
        echo   ERROR: Can't write the loader in "%DATA_DIR%".
        set "EXITCODE=1"
        pause
        goto :CLEANUP

    :LOADER_READY

REM -- Items dropped on this batch file are processed first, then the window falls through to the prompt.

        if "%~1"=="" goto :SHOW_INSTRUCTIONS
        set "ROOTSFILE=%DATA_DIR%\_Word_Scrub_Roots_%RANDOM%.txt"
        if exist "%ROOTSFILE%" del /F /Q "%ROOTSFILE%" >nul 2>&1

    :arg_loop

        if "%~1"=="" goto :args_done
        set "CURRENT_ARG=%~1"
        setlocal EnableDelayedExpansion                                                                                 & REM Writes the path with delayed expansion so its contents are never parsed
        >> "!ROOTSFILE!" echo(!CURRENT_ARG!
        endlocal
        shift
        goto :arg_loop

    :args_done

        echo.
        echo   Scrubbing the dropped items.
        call :PROCESS
        set "ROOTSFILE="
        echo.
        pause
    REM FALL THROUGH - no goto - execution continues to :SHOW_INSTRUCTIONS

REM -- The window shows its instructions and waits for a folder or file to be dropped or typed.

    :SHOW_INSTRUCTIONS

        echo.
        echo   +----------------------------------------------------------------+
        echo   ^|  Word - Scrub Metadata                                         ^|
        echo   ^|                                                                ^|
        echo   ^|  Writes a scrubbed copy of each Word document beside the       ^|
        echo   ^|  original as name_cleaned. The original never changes. The     ^|
        echo   ^|  copy looks the same on the page.                              ^|
        echo   ^|                                                                ^|
        echo   ^|  Removed every time:                                           ^|
        echo   ^|    - Author, company and other document properties             ^|
        echo   ^|    - Comment author names and dates                            ^|
        echo   ^|    - Editing IDs and the document ID                           ^|
        echo   ^|    - Editing time, revision count and template path            ^|
        echo   ^|    - Hidden text                                               ^|
        echo   ^|    - Invisible and watermark characters                        ^|
        echo   ^|    - Links and picture notes that point to files on your PC    ^|
        echo   ^|    - Photo GPS data                                            ^|
        echo   ^|    - Text boxes placed off the page                            ^|
        echo   ^|    - Tracked deletions. Inserted text is kept.                 ^|
        echo   ^|                                                                ^|
        echo   ^|  Word must be installed to remove:                             ^|
        echo   ^|    - Anything from .doc, .dot and .rtf files                   ^|
        echo   ^|    - Text hidden behind a picture                              ^|
        echo   ^|    - Text squeezed to almost no width                          ^|
        echo   ^|    - Text the same color as its background                     ^|
        echo   ^|    - Tiny text                                                 ^|
        echo   ^|                                                                ^|
        echo   ^|  At the prompt below, enter ONE of these:                      ^|
        echo   ^|    - A folder path. All subfolders are included.               ^|
        echo   ^|    - A single Word document path.                              ^|
        echo   ^|    - Q, EXIT or QUIT to quit.                                  ^|
        echo   ^|                                                                ^|
        echo   ^|  Tip: drag a folder or file from Explorer into this            ^|
        echo   ^|  window to paste its path.                                     ^|
        echo   +----------------------------------------------------------------+

    :INPUT_LOOP

        echo.
        echo   Drop or type a folder or Word file path. Q, EXIT or QUIT quits.
        set "INPUT_PATH="
        <nul set /p "= > "
        set /p "INPUT_PATH="                                                                                            & REM Rule #69: delayed expansion is off during capture
        setlocal EnableDelayedExpansion
        if /i "!INPUT_PATH!"=="q" ( endlocal & goto :CLEANUP )
        if /i "!INPUT_PATH!"=="exit" ( endlocal & goto :CLEANUP )
        if /i "!INPUT_PATH!"=="quit" ( endlocal & goto :CLEANUP )
        if not defined INPUT_PATH (
            endlocal
            echo   ERROR: No path entered.
            goto :INPUT_LOOP
        )
    REM Strip the quotes Explorer adds.
        set "INPUT_PATH=!INPUT_PATH:"=!"
        if not exist "!INPUT_PATH!" (
            endlocal
            echo   ERROR: Path not found.
            goto :INPUT_LOOP
        )
        endlocal & set "TYPED_PATH=%INPUT_PATH%"
        set "ROOTSFILE=%DATA_DIR%\_Word_Scrub_Roots_%RANDOM%.txt"
        if exist "%ROOTSFILE%" del /F /Q "%ROOTSFILE%" >nul 2>&1
        setlocal EnableDelayedExpansion                                                                                 & REM Writes the path with delayed expansion so its contents are never parsed
        > "!ROOTSFILE!" echo(!TYPED_PATH!
        endlocal
        call :PROCESS
        set "ROOTSFILE="
        goto :INPUT_LOOP

REM -- Both paths call this to run the C# on the items listed in the roots file.

    :PROCESS

        powershell -NoProfile -ExecutionPolicy Bypass -File "%PS_LOADER%" "%SELF%" "%ROOTSFILE%"
        set "_PS_EC=%ERRORLEVEL%"
        if exist "%ROOTSFILE%" del /F /Q "%ROOTSFILE%" >nul 2>&1
        if not "%_PS_EC%"=="0" set "EXITCODE=1"
        goto :EOF

REM -- This run's helper files are deleted, the code page is restored and the exit code is returned.

    :CLEANUP

        if defined ROOTSFILE if exist "%ROOTSFILE%" del /F /Q "%ROOTSFILE%" >nul 2>&1
        if exist "%PS_LOADER%" del /F /Q "%PS_LOADER%" >nul 2>&1
        if defined OLD_CP chcp %OLD_CP% >nul
        endlocal & exit /b %EXITCODE%

REM -- The C# below is data. The loader reads it and compiles it in memory. Execution never reaches it.

###MEMORY:WordScrub.cs###
// WordScrub.cs - writes a scrubbed copy of each Word document listed in the roots file.
// C# 5 only: this is compiled in memory by the .NET Framework 4.x compiler that ships with Windows.
// Keep this file ASCII. No line may start with a colon, because cmd.exe reads labels out of the batch file.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.Win32;

namespace FredTools
{
    public class ScrubException : Exception
    {
        public ScrubException(string message) : base(message) { }
    }

    // Counts of what was removed from one file, for the report line.
    public class ScrubStats
    {
        public bool Properties;
        public int Revisions;
        public int HiddenRuns;
        public int Characters;
        public int Spaces;
        public int Ids;
        public int CommentAuthors;
        public int Pictures;
        public int Paths;
        public bool Template;
        public int OffPageBoxes;
        public int Colored;
        public int Tiny;
        public int Squeezed;
        public int Covered;
        public int LeftIn;
        public string WordNote;

        public string Describe()
        {
            List<string> parts = new List<string>();
            if (Properties) parts.Add("document properties");
            Add(parts, Colored, "word in background color", "words in background color");
            Add(parts, Covered, "word behind a picture", "words behind pictures");
            Add(parts, Squeezed, "squeezed word", "squeezed words");
            Add(parts, Tiny, "tiny word", "tiny words");
            Add(parts, OffPageBoxes, "off-page text box", "off-page text boxes");
            Add(parts, Revisions, "tracked change", "tracked changes");
            Add(parts, HiddenRuns, "hidden text run", "hidden text runs");
            Add(parts, Characters, "invisible character", "invisible characters");
            Add(parts, Spaces, "special space", "special spaces");
            Add(parts, Ids, "editing ID", "editing IDs");
            Add(parts, CommentAuthors, "comment author", "comment authors");
            Add(parts, Pictures, "picture", "pictures");
            if (Template) parts.Add("template path");
            Add(parts, Paths, "local path", "local paths");
            Add(parts, LeftIn, "word left in, couldn't be measured", "words left in, couldn't be measured");
            if (parts.Count == 0) return "nothing to remove";
            return string.Join(", ", parts.ToArray());
        }

        static void Add(List<string> parts, int count, string one, string many)
        {
            if (count > 0) parts.Add(count + " " + (count == 1 ? one : many));
        }
    }

    // The settings block at the top of the batch file. The batch sets them, so they arrive as environment variables.
    public static class Settings
    {
        public static double ColorMatch = 5;
        public static double SqueezePct = 10;
        public static double TinyPt = 4;
        public static bool UpdateFormat = true;
        public static int WordTimeout = 120;
        public static double YellowMatch = 32;
        public static string DataDir = Path.GetTempPath();

        public static void Load()
        {
            ColorMatch = Number("COLOR_MATCH", ColorMatch);
            SqueezePct = Number("SQUEEZE_PCT", SqueezePct);
            TinyPt = Number("TINY_PT", TinyPt);
            UpdateFormat = Number("UPDATE_FORMAT", 1) != 0;
            WordTimeout = (int)Number("WORD_TIMEOUT", WordTimeout);
            if (WordTimeout < 10) WordTimeout = 10;
            YellowMatch = Number("YELLOW_MATCH", YellowMatch);
            string dir = Environment.GetEnvironmentVariable("DATA_DIR");
            if (!string.IsNullOrEmpty(dir) && Directory.Exists(dir)) DataDir = dir;
        }

        static double Number(string name, double fallback)
        {
            string raw = Environment.GetEnvironmentVariable(name);
            double value;
            if (raw != null && double.TryParse(raw.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out value))
                return value;
            return fallback;
        }
    }

    // Retries calls that Word turns away while it's busy, instead of failing them.
    [ComImport, InterfaceType(ComInterfaceType.InterfaceIsIUnknown), Guid("00000016-0000-0000-C000-000000000046")]
    interface IOleMessageFilter
    {
        [PreserveSig] int HandleInComingCall(int callType, IntPtr taskCaller, int tickCount, IntPtr interfaceInfo);
        [PreserveSig] int RetryRejectedCall(IntPtr taskCallee, int tickCount, int rejectType);
        [PreserveSig] int MessagePending(IntPtr taskCallee, int tickCount, int pendingType);
    }

    class MessageFilter : IOleMessageFilter
    {
        [DllImport("ole32.dll")]
        static extern int CoRegisterMessageFilter(IOleMessageFilter newFilter, out IOleMessageFilter oldFilter);

        public static void Register()
        {
            IOleMessageFilter old;
            try { CoRegisterMessageFilter(new MessageFilter(), out old); } catch { }
        }

        public static void Revoke()
        {
            IOleMessageFilter old;
            try { CoRegisterMessageFilter(null, out old); } catch { }
        }

        int IOleMessageFilter.HandleInComingCall(int callType, IntPtr taskCaller, int tickCount, IntPtr interfaceInfo)
        {
            return 0;
        }

        // 2 = Word said "retry later". Wait 100 ms and try again. Anything else is a real failure.
        int IOleMessageFilter.RetryRejectedCall(IntPtr taskCallee, int tickCount, int rejectType)
        {
            return rejectType == 2 ? 100 : -1;
        }

        int IOleMessageFilter.MessagePending(IntPtr taskCallee, int tickCount, int pendingType)
        {
            return 2;
        }
    }

    // One hidden copy of Word, started on first use and closed when the run ends.
    // A timer closes Word if one file takes longer than WORD_TIMEOUT seconds.
    public class WordHost
    {
        public string Exe;
        public string Problem;
        dynamic app;
        int pid;
        Timer timer;
        volatile bool killed;

        // Word's own registration: Word.Application points to a CLSID, whose LocalServer32 names WINWORD.EXE.
        // Excel, Outlook or any other Office program alone doesn't pass.
        public static string FindWordExe()
        {
            foreach (RegistryView view in new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                try
                {
                    using (RegistryKey root = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, view))
                    using (RegistryKey prog = root.OpenSubKey("Word.Application\\CLSID"))
                    {
                        if (prog == null) continue;
                        string clsid = prog.GetValue("") as string;
                        if (string.IsNullOrEmpty(clsid)) continue;
                        using (RegistryKey server = root.OpenSubKey("CLSID\\" + clsid + "\\LocalServer32"))
                        {
                            if (server == null) continue;
                            string exe = ExeFromCommand(server.GetValue("") as string);
                            if (exe != null && File.Exists(exe) &&
                                Path.GetFileName(exe).Equals("WINWORD.EXE", StringComparison.OrdinalIgnoreCase))
                                return exe;
                        }
                    }
                }
                catch
                {
                }
            }
            return null;
        }

        static string ExeFromCommand(string command)
        {
            if (string.IsNullOrEmpty(command)) return null;
            command = Environment.ExpandEnvironmentVariables(command.Trim());
            if (command.StartsWith("\""))
            {
                int close = command.IndexOf('"', 1);
                return close > 1 ? command.Substring(1, close - 1) : null;
            }
            int exe = command.IndexOf(".exe", StringComparison.OrdinalIgnoreCase);
            return exe > 0 ? command.Substring(0, exe + 4) : null;
        }

        public bool Available
        {
            get { return Exe != null && Problem == null; }
        }

        static HashSet<int> WordPids()
        {
            HashSet<int> pids = new HashSet<int>();
            foreach (Process p in Process.GetProcessesByName("WINWORD")) pids.Add(p.Id);
            return pids;
        }

        void Start()
        {
            if (app != null) return;
            Type type = Type.GetTypeFromProgID("Word.Application");
            if (type == null) throw new InvalidOperationException("Word isn't registered for automation.");
            HashSet<int> before = WordPids();
            app = Activator.CreateInstance(type);
            pid = 0;
            foreach (int id in WordPids()) if (!before.Contains(id)) pid = id;
            app.Visible = false;
            app.DisplayAlerts = 0;
            app.AutomationSecurity = 3;
        }

        // Starts the per-file timer, and Word itself if it isn't running.
        public void BeginFile()
        {
            killed = false;
            Start();
            timer = new Timer(delegate(object state) { Kill(); }, null, Settings.WordTimeout * 1000, Timeout.Infinite);
        }

        public void EndFile()
        {
            if (timer != null) { timer.Dispose(); timer = null; }
            if (killed) { app = null; pid = 0; return; }
            if (app == null) return;
            try
            {
                if (app.Version == null) app = null;
            }
            catch
            {
                app = null;
                pid = 0;
            }
        }

        public bool TimedOut
        {
            get { return killed; }
        }

        void Kill()
        {
            killed = true;
            try { if (pid > 0) Process.GetProcessById(pid).Kill(); } catch { }
        }

        // Opens with a dummy password so a protected file fails instead of asking for one.
        public dynamic Open(string path)
        {
            object missing = Type.Missing;
            dynamic doc = app.Documents.Open(path, false, false, false, "\u0001wsx", "\u0001wsx", false,
                missing, missing, missing, missing, true, false, missing, true);
            try { doc.TrackRevisions = false; } catch { }
            return doc;
        }

        public void SaveAs(dynamic doc, string path, int format)
        {
            try
            {
                doc.SaveAs2(path, format);
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
                doc.SaveAs(path, format);
            }
        }

        public void Close(dynamic doc)
        {
            try { doc.Close(0); } catch { }
        }

        public void Quit()
        {
            if (timer != null) { timer.Dispose(); timer = null; }
            if (app == null) return;
            try { app.NormalTemplate.Saved = true; } catch { }
            try { app.Quit(0); } catch { }
            try { Marshal.FinalReleaseComObject(app); } catch { }
            app = null;
        }
    }

    public static class WordScrub
    {
        const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
        const string W15 = "http://schemas.microsoft.com/office/word/2012/wordml";
        const string W16CEX = "http://schemas.microsoft.com/office/word/2018/wordml/cex";
        const string WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        const string PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        const string A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        const string V = "urn:schemas-microsoft-com:vml";
        const string O = "urn:schemas-microsoft-com:office:office";
        const string CP = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
        const string DC = "http://purl.org/dc/elements/1.1/";
        const string DCTERMS = "http://purl.org/dc/terms/";
        const string XSI = "http://www.w3.org/2001/XMLSchema-instance";
        const string STRICT = "http://purl.oclc.org/ooxml/";
        const string WPS = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
        const string MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";

        const string REL_CORE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
        const string REL_APP = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
        const string REL_CUSTOM = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";
        const string REL_PEOPLE = "http://schemas.microsoft.com/office/2011/relationships/people";

        const string MINIMAL_APP =
            "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
            "<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">" +
            "<Application>Microsoft Office Word</Application>" +
            "</Properties>";

        static readonly string[] WORD_EXTENSIONS = { ".docx", ".docm", ".dotx", ".dotm" };
        static readonly string[] OLD_EXTENSIONS = { ".doc", ".dot", ".rtf" };

        // ---- Entry point -----------------------------------------------------------------------------------------

        static int tempCounter;

        // Returns 0 when every file was cleaned or skipped, 1 when any file failed, 2 when the roots file can't be read.
        // Word automation needs a single-threaded apartment, so the work runs on a thread set up for it.
        public static int Run(string rootsFile)
        {
            int result = 2;
            Thread worker = new Thread(delegate() { result = RunOnSta(rootsFile); });
            worker.SetApartmentState(ApartmentState.STA);
            worker.Start();
            worker.Join();
            return result;
        }

        static int RunOnSta(string rootsFile)
        {
            Settings.Load();
            string[] roots;
            try
            {
                roots = File.ReadAllLines(rootsFile, new UTF8Encoding(false));
            }
            catch (Exception ex)
            {
                Console.WriteLine("  ERROR: Can't read the list of dropped items. " + ex.Message);
                return 2;
            }

            WordHost word = new WordHost();
            word.Exe = WordHost.FindWordExe();
            Console.WriteLine();
            if (word.Exe != null) Console.WriteLine("  Word: " + word.Exe);
            else Console.WriteLine("  Word: not found. Old formats and the Word-only checks are skipped.");

            MessageFilter.Register();
            int cleaned = 0, skipped = 0, failed = 0;
            try
            {
                foreach (string raw in roots)
                {
                    string root = raw.Trim().Trim('"');
                    if (root.Length == 0) continue;
                    if (Directory.Exists(root))
                    {
                        Console.WriteLine();
                        Console.WriteLine("  Folder: " + root);
                        List<string> files = new List<string>();
                        Walk(root, files);
                        int found = 0;
                        foreach (string f in files)
                        {
                            string ext = Path.GetExtension(f).ToLowerInvariant();
                            if (Array.IndexOf(WORD_EXTENSIONS, ext) < 0 && Array.IndexOf(OLD_EXTENSIONS, ext) < 0) continue;
                            if (Path.GetFileName(f).StartsWith("~$")) continue;
                            found++;
                            Tally(ProcessFile(f, word), ref cleaned, ref skipped, ref failed);
                        }
                        if (found == 0) Console.WriteLine("  No Word documents found.");
                    }
                    else if (File.Exists(root))
                    {
                        Console.WriteLine();
                        Tally(ProcessFile(root, word), ref cleaned, ref skipped, ref failed);
                    }
                    else
                    {
                        Console.WriteLine();
                        Console.WriteLine("  Not found: " + root);
                        skipped++;
                    }
                }
            }
            finally
            {
                word.Quit();
                MessageFilter.Revoke();
            }

            Console.WriteLine();
            Console.WriteLine("  Done. Cleaned " + cleaned + ", skipped " + skipped + ", failed " + failed + ".");
            return failed > 0 ? 1 : 0;
        }

        static void Tally(int result, ref int cleaned, ref int skipped, ref int failed)
        {
            if (result == 0) cleaned++;
            else if (result == 1) skipped++;
            else failed++;
        }

        // Lists every file under a folder. A folder that can't be read is reported and passed over.
        static void Walk(string dir, List<string> files)
        {
            string[] here;
            try
            {
                here = Directory.GetFiles(dir);
            }
            catch (Exception ex)
            {
                Console.WriteLine("  Skipped folder: " + dir + " - " + ex.Message);
                return;
            }
            Array.Sort(here, StringComparer.OrdinalIgnoreCase);
            files.AddRange(here);

            string[] subs;
            try
            {
                subs = Directory.GetDirectories(dir);
            }
            catch
            {
                return;
            }
            Array.Sort(subs, StringComparer.OrdinalIgnoreCase);
            foreach (string sub in subs)
            {
                try
                {
                    if ((File.GetAttributes(sub) & FileAttributes.ReparsePoint) != 0) continue;
                }
                catch
                {
                    continue;
                }
                Walk(sub, files);
            }
        }

        // ---- One file --------------------------------------------------------------------------------------------

        // Word's save-as format numbers.
        static int WordFormat(string ext)
        {
            switch (ext.ToLowerInvariant())
            {
                case ".doc": return 0;
                case ".dot": return 1;
                case ".rtf": return 6;
                case ".docm": return 13;
                case ".dotx": return 14;
                case ".dotm": return 15;
                default: return 12;
            }
        }

        // Returns 0 cleaned, 1 skipped, 2 failed. The original file is only ever read.
        static int ProcessFile(string path, WordHost word)
        {
            string name = Path.GetFileName(path);
            string ext = Path.GetExtension(path).ToLowerInvariant();
            string stem = Path.GetFileNameWithoutExtension(path);
            string dir = Path.GetDirectoryName(path);
            bool current = Array.IndexOf(WORD_EXTENSIONS, ext) >= 0;
            bool old = Array.IndexOf(OLD_EXTENSIONS, ext) >= 0;

            if (!current && !old) return Skip(path, "not a Word document.");
            if (name.StartsWith("~$")) return Skip(path, "Word lock file.");
            if (stem.EndsWith("_cleaned", StringComparison.OrdinalIgnoreCase)) return Skip(path, "already a cleaned copy.");
            if ((File.GetAttributes(path) & FileAttributes.ReadOnly) != 0) return Skip(path, "read-only.");
            if (old && !word.Available) return Skip(path, ext + " files need Word, which isn't installed.");

            // A converted old file is named Report.doc_cleaned.docx. Everything else is Report_cleaned.ext.
            string outName = null;
            if (current || !Settings.UpdateFormat)
            {
                outName = stem + "_cleaned" + Path.GetExtension(path);
                if (File.Exists(Path.Combine(dir, outName))) return Skip(path, outName + " already exists.");
            }

            string temp = null;
            List<string> made = new List<string>();
            try
            {
                ScrubStats stats = new ScrubStats();
                byte[] ooxml;
                string ooxmlExt;

                if (current)
                {
                    ooxml = File.ReadAllBytes(path);
                    ooxmlExt = Path.GetExtension(path);
                    if (ooxml.Length >= 4 && ooxml[0] == 0xD0 && ooxml[1] == 0xCF && ooxml[2] == 0x11 && ooxml[3] == 0xE0)
                        return Skip(path, "password-protected, or an old .doc file with a new extension.");
                    if (ooxml.Length < 4 || ooxml[0] != 0x50 || ooxml[1] != 0x4B)
                        return Skip(path, "not a valid Word file.");
                }
                else
                {
                    // Word opens a copy of the old file and saves it as the matching current format.
                    temp = MakeTemp();
                    string copy = Path.Combine(temp, "_in" + ext);
                    File.Copy(path, copy);
                    made.Add(copy);
                    word.BeginFile();
                    try
                    {
                        dynamic doc = word.Open(copy);
                        bool macros = false;
                        try { macros = doc.HasVBProject; } catch { }
                        bool template = ext == ".dot";
                        ooxmlExt = template ? (macros ? ".dotm" : ".dotx") : (macros ? ".docm" : ".docx");
                        string saved = Path.Combine(temp, "_a" + ooxmlExt);
                        word.SaveAs(doc, saved, WordFormat(ooxmlExt));
                        made.Add(saved);
                        word.Close(doc);
                        ooxml = File.ReadAllBytes(saved);
                    }
                    finally
                    {
                        word.EndFile();
                    }
                    if (word.TimedOut) throw new TimeoutException("Word stopped responding after " + Settings.WordTimeout + " seconds and was closed.");
                    if (Settings.UpdateFormat)
                    {
                        outName = name + "_cleaned" + ooxmlExt;
                        if (File.Exists(Path.Combine(dir, outName))) return Skip(path, outName + " already exists.");
                    }
                }

                // Colored, tiny, squeezed and covered text: the C# finds and marks it, Word measures and blanks it.
                HashSet<string> solid = new HashSet<string>();
                int marks = 0;
                byte[] marked = ooxml;
                bool markFailed = false;
                try
                {
                    marked = MarkForWord(ooxml, out solid, out marks);
                }
                catch (Exception)
                {
                    markFailed = true;
                }
                if (markFailed)
                {
                    stats.WordNote = "Couldn't read the text formatting. Not checked: colored, tiny, squeezed and covered text.";
                }
                else if (!word.Available)
                {
                    stats.WordNote = "Not checked, needs Word: colored, tiny, squeezed and covered text.";
                }
                else if (marks > 0 || solid.Count > 0)
                {
                    if (temp == null) temp = MakeTemp();
                    string m = Path.Combine(temp, "_m" + ooxmlExt);
                    string b = Path.Combine(temp, "_b" + ooxmlExt);
                    File.WriteAllBytes(m, marked);
                    made.Add(m);
                    try
                    {
                        word.BeginFile();
                        try
                        {
                            dynamic doc = word.Open(m);
                            WordPass(doc, solid, marks, stats);
                            word.SaveAs(doc, b, WordFormat(ooxmlExt));
                            made.Add(b);
                            word.Close(doc);
                        }
                        finally
                        {
                            word.EndFile();
                        }
                        if (word.TimedOut) throw new TimeoutException("Word stopped responding after " + Settings.WordTimeout + " seconds and was closed.");
                        ooxml = File.ReadAllBytes(b);
                    }
                    catch (Exception ex)
                    {
                        if (old) throw;
                        stats.Colored = stats.Tiny = stats.Squeezed = stats.Covered = stats.LeftIn = 0;
                        stats.WordNote = "Word step failed (" + ex.Message.Trim() +
                            "). Not checked: colored, tiny, squeezed and covered text.";
                    }
                }

                byte[] output = Scrub(ooxml, stats);

                // An old file kept in its own format goes back through Word, with personal information removal on.
                if (old && !Settings.UpdateFormat)
                {
                    string c = Path.Combine(temp, "_c" + ooxmlExt);
                    string d = Path.Combine(temp, "_d" + ext);
                    File.WriteAllBytes(c, output);
                    made.Add(c);
                    word.BeginFile();
                    try
                    {
                        dynamic doc = word.Open(c);
                        try { doc.RemovePersonalInformation = true; } catch { }
                        try { doc.RemoveDateAndTime = true; } catch { }
                        word.SaveAs(doc, d, WordFormat(ext));
                        made.Add(d);
                        word.Close(doc);
                    }
                    finally
                    {
                        word.EndFile();
                    }
                    if (word.TimedOut) throw new TimeoutException("Word stopped responding after " + Settings.WordTimeout + " seconds and was closed.");
                    output = File.ReadAllBytes(d);
                    if (ext == ".rtf") output = CleanRtf(output);
                }

                string outPath = Path.Combine(dir, outName);
                using (FileStream fs = new FileStream(outPath, FileMode.CreateNew, FileAccess.Write))
                {
                    fs.Write(output, 0, output.Length);
                }
                Console.WriteLine("  Cleaned: " + path);
                Console.WriteLine("           -> " + outName + ": " + stats.Describe());
                if (stats.WordNote != null) Console.WriteLine("           " + stats.WordNote);
                return 0;
            }
            catch (ScrubException ex)
            {
                return Skip(path, ex.Message);
            }
            catch (Exception ex)
            {
                string message = ex.Message.Trim();
                if (message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                    return Skip(path, "password-protected.");
                Console.WriteLine("  FAILED:  " + path);
                Console.WriteLine("           " + message);
                return 2;
            }
            finally
            {
                // Only the files this run made, in its own underscore-named folder.
                foreach (string f in made) { try { File.Delete(f); } catch { } }
                if (temp != null) { try { Directory.Delete(temp, false); } catch { } }
            }
        }

        static string MakeTemp()
        {
            tempCounter++;
            string temp = Path.Combine(Settings.DataDir,
                "_Word_Scrub_" + Process.GetCurrentProcess().Id + "_" + tempCounter);
            Directory.CreateDirectory(temp);
            return temp;
        }

        static int Skip(string path, string reason)
        {
            Console.WriteLine("  Skipped: " + path);
            Console.WriteLine("           " + reason);
            return 1;
        }

        // ---- Package ---------------------------------------------------------------------------------------------

        // Holds every part of the .docx in memory, plus the relationship and content-type files being edited.
        class Package
        {
            public List<string> Names = new List<string>();
            public Dictionary<string, byte[]> Data = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            public Dictionary<string, XmlDocument> Xml = new Dictionary<string, XmlDocument>(StringComparer.OrdinalIgnoreCase);
            public HashSet<string> Dirty = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            public PageBox Page = new PageBox();

            public bool Has(string part)
            {
                return Data.ContainsKey(part);
            }

            public XmlDocument Load(string part)
            {
                XmlDocument doc;
                if (Xml.TryGetValue(part, out doc)) return doc;
                if (!Data.ContainsKey(part)) return null;
                doc = ParseXml(Data[part]);
                Xml[part] = doc;
                return doc;
            }

            public void Touch(string part)
            {
                Dirty.Add(part);
            }

            // The .rels file that belongs to a part. The package's own rels belong to the empty part name.
            public static string RelsName(string part)
            {
                int slash = part.LastIndexOf('/');
                string dir = slash < 0 ? "" : part.Substring(0, slash + 1);
                return dir + "_rels/" + part.Substring(slash + 1) + ".rels";
            }

            public List<XmlElement> Relationships(string part)
            {
                List<XmlElement> list = new List<XmlElement>();
                XmlDocument rels = Load(RelsName(part));
                if (rels == null) return list;
                foreach (XmlNode n in rels.DocumentElement.ChildNodes)
                {
                    XmlElement e = n as XmlElement;
                    if (e != null && e.LocalName == "Relationship") list.Add(e);
                }
                return list;
            }

            public XmlElement FindRel(string part, string id)
            {
                if (string.IsNullOrEmpty(id)) return null;
                foreach (XmlElement rel in Relationships(part))
                    if (rel.GetAttribute("Id") == id) return rel;
                return null;
            }

            public void RemoveRel(string part, XmlElement rel)
            {
                if (rel == null || rel.ParentNode == null) return;
                rel.ParentNode.RemoveChild(rel);
                Touch(RelsName(part));
            }

            public void RemoveRelById(string part, string id)
            {
                RemoveRel(part, FindRel(part, id));
            }

            // Turns a relationship target into a part name, relative to the part that owns the relationship.
            public static string Resolve(string part, string target)
            {
                target = Uri.UnescapeDataString(target.Replace('\\', '/'));
                List<string> segments = new List<string>();
                if (!target.StartsWith("/"))
                {
                    int slash = part.LastIndexOf('/');
                    if (slash > 0) segments.AddRange(part.Substring(0, slash).Split('/'));
                }
                foreach (string s in target.Split('/'))
                {
                    if (s.Length == 0 || s == ".") continue;
                    if (s == "..") { if (segments.Count > 0) segments.RemoveAt(segments.Count - 1); continue; }
                    segments.Add(s);
                }
                return string.Join("/", segments.ToArray());
            }

            // Removes a part, its own .rels file and its content-type entry.
            public void RemovePart(string part)
            {
                Data.Remove(part);
                Xml.Remove(part);
                Dirty.Remove(part);
                string rels = RelsName(part);
                Data.Remove(rels);
                Xml.Remove(rels);
                Dirty.Remove(rels);
                XmlDocument types = Load("[Content_Types].xml");
                if (types == null) return;
                List<XmlElement> gone = new List<XmlElement>();
                foreach (XmlNode n in types.DocumentElement.ChildNodes)
                {
                    XmlElement e = n as XmlElement;
                    if (e != null && e.LocalName == "Override" &&
                        string.Equals(e.GetAttribute("PartName"), "/" + part, StringComparison.OrdinalIgnoreCase))
                        gone.Add(e);
                }
                foreach (XmlElement e in gone) e.ParentNode.RemoveChild(e);
                if (gone.Count > 0) Touch("[Content_Types].xml");
            }

            // Removes every relationship of one type from a part, and the parts they point to.
            public int RemoveByType(string part, string type)
            {
                int count = 0;
                foreach (XmlElement rel in Relationships(part))
                {
                    if (rel.GetAttribute("Type") != type) continue;
                    if (rel.GetAttribute("TargetMode") != "External") RemovePart(Resolve(part, rel.GetAttribute("Target")));
                    RemoveRel(part, rel);
                    count++;
                }
                return count;
            }
        }

        static XmlDocument ParseXml(byte[] bytes)
        {
            XmlDocument doc = new XmlDocument();
            doc.PreserveWhitespace = true;
            doc.XmlResolver = null;
            XmlReaderSettings settings = new XmlReaderSettings();
            settings.DtdProcessing = DtdProcessing.Prohibit;
            settings.XmlResolver = null;
            using (MemoryStream ms = new MemoryStream(bytes))
            using (XmlReader reader = XmlReader.Create(ms, settings))
            {
                doc.Load(reader);
            }
            return doc;
        }

        static byte[] SaveXml(XmlDocument doc)
        {
            XmlWriterSettings settings = new XmlWriterSettings();
            settings.Encoding = new UTF8Encoding(false);
            settings.Indent = false;
            settings.NewLineHandling = NewLineHandling.None;
            using (MemoryStream ms = new MemoryStream())
            {
                using (XmlWriter writer = XmlWriter.Create(ms, settings))
                {
                    doc.Save(writer);
                }
                return ms.ToArray();
            }
        }

        // ---- Whole document --------------------------------------------------------------------------------------

        static Package LoadPackage(byte[] input)
        {
            Package pkg = new Package();
            using (MemoryStream ms = new MemoryStream(input))
            using (ZipArchive zip = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                foreach (ZipArchiveEntry entry in zip.Entries)
                {
                    if (entry.FullName.EndsWith("/")) continue;
                    if (pkg.Data.ContainsKey(entry.FullName)) continue;
                    using (Stream es = entry.Open())
                    using (MemoryStream buffer = new MemoryStream())
                    {
                        es.CopyTo(buffer);
                        pkg.Names.Add(entry.FullName);
                        pkg.Data[entry.FullName] = buffer.ToArray();
                    }
                }
            }
            if (!pkg.Has("[Content_Types].xml")) throw new ScrubException("not a valid Word file.");
            return pkg;
        }

        // Writes the package back out in its original part order, every entry dated 1 January 1980 like Word does.
        static byte[] ZipPackage(Package pkg)
        {
            foreach (string name in pkg.Dirty)
                if (pkg.Xml.ContainsKey(name)) pkg.Data[name] = SaveXml(pkg.Xml[name]);

            using (MemoryStream outMs = new MemoryStream())
            {
                using (ZipArchive zip = new ZipArchive(outMs, ZipArchiveMode.Create, true))
                {
                    DateTimeOffset stamp = new DateTimeOffset(new DateTime(1980, 1, 1, 0, 0, 0));
                    foreach (string name in pkg.Names)
                    {
                        if (!pkg.Has(name)) continue;
                        ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Optimal);
                        entry.LastWriteTime = stamp;
                        byte[] bytes = pkg.Data[name];
                        using (Stream s = entry.Open())
                        {
                            s.Write(bytes, 0, bytes.Length);
                        }
                    }
                }
                return outMs.ToArray();
            }
        }

        // The main document part, found through the package relationships.
        static string MainPart(Package pkg)
        {
            foreach (XmlElement rel in pkg.Relationships(""))
                if (rel.GetAttribute("Type").EndsWith("/officeDocument"))
                    return Package.Resolve("", rel.GetAttribute("Target"));
            return "word/document.xml";
        }

        static byte[] Scrub(byte[] input, ScrubStats stats)
        {
            Package pkg = LoadPackage(input);
            pkg.Page = PageBox.FromDocument(pkg.Load(MainPart(pkg)));

            ScrubPackageProperties(pkg, stats);

            // The list of comment authors' accounts goes, wherever it is linked from.
            foreach (string name in new List<string>(pkg.Names))
            {
                if (!name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) || !pkg.Has(name)) continue;
                string owner = OwnerOfRels(name);
                if (owner != null) pkg.RemoveByType(owner, REL_PEOPLE);
            }

            foreach (string name in new List<string>(pkg.Names))
            {
                if (!pkg.Has(name)) continue;
                if (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                if (name.Equals("[Content_Types].xml", StringComparison.OrdinalIgnoreCase)) continue;
                XmlDocument doc;
                try
                {
                    doc = pkg.Load(name);
                }
                catch (XmlException)
                {
                    continue;
                }
                if (doc == null || doc.DocumentElement == null) continue;
                string ns = doc.DocumentElement.NamespaceURI;
                if (ns.StartsWith(STRICT)) throw new ScrubException("saved as Strict Open XML, which this tool doesn't handle.");
                if (ns == W)
                {
                    if (ScrubWordPart(pkg, name, doc, stats)) pkg.Touch(name);
                }
                else if (ns == W16CEX)
                {
                    if (RemoveAttributes(doc, W16CEX, "dateUtc") > 0) pkg.Touch(name);
                }
            }

            foreach (string name in new List<string>(pkg.Names))
            {
                if (!pkg.Has(name) || name.IndexOf("/media/", StringComparison.OrdinalIgnoreCase) < 0) continue;
                byte[] cleaned = ScrubPicture(pkg.Data[name]);
                if (cleaned != null)
                {
                    pkg.Data[name] = cleaned;
                    stats.Pictures++;
                }
            }

            return ZipPackage(pkg);
        }

        // "word/_rels/document.xml.rels" belongs to "word/document.xml"; "_rels/.rels" belongs to the package ("").
        static string OwnerOfRels(string rels)
        {
            int marker = rels.LastIndexOf("_rels/", StringComparison.OrdinalIgnoreCase);
            if (marker < 0) return null;
            string file = rels.Substring(marker + 6);
            if (!file.EndsWith(".rels", StringComparison.OrdinalIgnoreCase)) return null;
            return rels.Substring(0, marker) + file.Substring(0, file.Length - 5);
        }

        // Core, extended and custom properties: author, company, editing time, template, dates and the rest.
        static void ScrubPackageProperties(Package pkg, ScrubStats stats)
        {
            if (pkg.RemoveByType("", REL_CUSTOM) > 0) stats.Properties = true;

            foreach (XmlElement rel in pkg.Relationships(""))
            {
                if (rel.GetAttribute("TargetMode") == "External") continue;
                string type = rel.GetAttribute("Type");
                string part = Package.Resolve("", rel.GetAttribute("Target"));
                if (!pkg.Has(part)) continue;
                if (type == REL_APP)
                {
                    pkg.Data[part] = Encoding.UTF8.GetBytes(MINIMAL_APP);
                    pkg.Xml.Remove(part);
                    stats.Properties = true;
                }
                else if (type == REL_CORE)
                {
                    XmlDocument core = pkg.Load(part);
                    ScrubCore(core);
                    pkg.Touch(part);
                    stats.Properties = true;
                }
            }
        }

        static void ScrubCore(XmlDocument core)
        {
            XmlElement root = core.DocumentElement;
            string[,] remove = {
                { DC, "title" }, { DC, "subject" }, { DC, "creator" }, { CP, "keywords" }, { DC, "description" },
                { CP, "lastModifiedBy" }, { CP, "category" }, { CP, "contentStatus" }, { DC, "identifier" },
                { DC, "language" }, { CP, "version" }, { CP, "lastPrinted" }
            };
            for (int i = 0; i < remove.GetLength(0); i++)
                foreach (XmlElement e in Children(root, remove[i, 0], remove[i, 1])) root.RemoveChild(e);

            foreach (XmlElement e in Children(root, CP, "revision")) e.InnerText = "1";

            string now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ");
            SetDate(core, root, "created", now);
            SetDate(core, root, "modified", now);
        }

        static void SetDate(XmlDocument core, XmlElement root, string name, string value)
        {
            List<XmlElement> found = Children(root, DCTERMS, name);
            if (found.Count > 0)
            {
                foreach (XmlElement e in found) e.InnerText = value;
                return;
            }
            XmlElement created = core.CreateElement("dcterms", name, DCTERMS);
            XmlAttribute type = core.CreateAttribute("xsi", "type", XSI);
            type.Value = "dcterms:W3CDTF";
            created.Attributes.Append(type);
            created.InnerText = value;
            root.AppendChild(created);
        }

        // ---- Word XML parts --------------------------------------------------------------------------------------

        static bool ScrubWordPart(Package pkg, string part, XmlDocument doc, ScrubStats stats)
        {
            int changes = 0;
            XmlElement root = doc.DocumentElement;

            if (root.LocalName == "settings") changes += ScrubSettings(pkg, part, root, stats);

            int revisions = AcceptRevisions(doc);
            stats.Revisions += revisions;
            changes += revisions;

            int hidden = RemoveHiddenRuns(doc);
            stats.HiddenRuns += hidden;
            changes += hidden;

            // Editing permissions name the people allowed to edit a range.
            changes += RemoveElements(doc, W, "permStart") + RemoveElements(doc, W, "permEnd");

            int offPage = RemoveOffPageBoxes(doc, pkg.Page);
            stats.OffPageBoxes += offPage;
            changes += offPage;

            // Marker bookmarks Word couldn't reach, for example in a header, go too.
            changes += RemoveMarkBookmarks(doc);

            changes += ScrubLinks(pkg, part, doc, stats);

            int ids = RemoveIds(doc, root.LocalName == "comments");
            stats.Ids += ids;
            changes += ids;

            if (root.LocalName == "comments")
            {
                int authors = BlankCommentAuthors(doc);
                stats.CommentAuthors += authors;
                changes += authors;
            }

            changes += CleanAllText(doc, stats);
            return changes > 0;
        }

        // Revision IDs, the template path, mail-merge data source, change tracking and the document's own GUIDs.
        static int ScrubSettings(Package pkg, string part, XmlElement root, ScrubStats stats)
        {
            int changes = 0;
            foreach (XmlElement e in Children(root, W, "rsids")) { root.RemoveChild(e); changes++; }
            foreach (XmlElement e in Children(root, W, "attachedTemplate"))
            {
                pkg.RemoveRelById(part, e.GetAttribute("id", R));
                root.RemoveChild(e);
                stats.Template = true;
                changes++;
            }
            foreach (XmlElement e in Children(root, W, "mailMerge"))
            {
                foreach (XmlNode n in e.SelectNodes(".//*"))
                    foreach (XmlAttribute a in n.Attributes)
                        if (a.NamespaceURI == R) pkg.RemoveRelById(part, a.Value);
                root.RemoveChild(e);
                stats.Paths++;
                changes++;
            }
            foreach (XmlElement e in Children(root, W, "trackRevisions")) { root.RemoveChild(e); changes++; }
            foreach (XmlElement e in Children(root, W14, "docId")) { root.RemoveChild(e); stats.Ids++; changes++; }
            foreach (XmlElement e in Children(root, W15, "docId")) { root.RemoveChild(e); stats.Ids++; changes++; }
            return changes;
        }

        // Accepts every tracked change: deleted and moved-away content goes, inserted and moved-to content stays.
        static int AcceptRevisions(XmlDocument doc)
        {
            int count = 0;

            // Deleted table rows.
            foreach (XmlElement d in Snap(doc, W, "del"))
            {
                XmlNode parent = d.ParentNode;
                if (!IsW(parent, "trPr") || !Attached(d)) continue;
                XmlNode row = parent.ParentNode;
                XmlNode table = row.ParentNode;
                table.RemoveChild(row);
                FixTable(table);
                count++;
            }

            // Deleted table cells.
            foreach (XmlElement d in Snap(doc, W, "cellDel"))
            {
                if (!Attached(d) || !IsW(d.ParentNode, "tcPr")) continue;
                XmlNode cell = d.ParentNode.ParentNode;
                XmlNode row = cell.ParentNode;
                row.RemoveChild(cell);
                if (Children((XmlElement)row, W, "tc").Count == 0)
                {
                    XmlNode table = row.ParentNode;
                    table.RemoveChild(row);
                    FixTable(table);
                }
                count++;
            }

            // Deleted or moved-away paragraph marks join the paragraph to the one after it.
            foreach (XmlElement para in Snap(doc, W, "p"))
            {
                if (!Attached(para)) continue;
                XmlElement mark = ParagraphMarkRevision(para);
                if (mark == null) continue;
                mark.ParentNode.RemoveChild(mark);
                count++;
                XmlElement next = NextElement(para);
                if (next == null || !IsW(next, "p")) continue;
                List<XmlNode> moving = new List<XmlNode>();
                foreach (XmlNode c in para.ChildNodes) if (!IsW(c, "pPr")) moving.Add(c);
                List<XmlElement> nextProps = Children(next, W, "pPr");
                XmlNode before = nextProps.Count > 0 ? nextProps[0].NextSibling : next.FirstChild;
                foreach (XmlNode c in moving)
                {
                    para.RemoveChild(c);
                    next.InsertBefore(c, before);
                }
                para.ParentNode.RemoveChild(para);
            }

            // Deleted content, moved-away content, range markers and the records of old formatting.
            string[] gone = {
                "del", "moveFrom", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd",
                "rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tblPrExChange", "tcPrChange", "trPrChange",
                "tblGridChange", "numberingChange", "cellIns", "cellMerge",
                "customXmlDelRangeStart", "customXmlDelRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd",
                "customXmlMoveFromRangeStart", "customXmlMoveFromRangeEnd", "customXmlMoveToRangeStart",
                "customXmlMoveToRangeEnd"
            };
            foreach (string name in gone)
            {
                foreach (XmlElement e in Snap(doc, W, name))
                {
                    if (!Attached(e)) continue;
                    e.ParentNode.RemoveChild(e);
                    count++;
                }
            }

            // Inserted and moved-to content stays; only the wrapper goes. Empty markers just go.
            foreach (string name in new string[] { "ins", "moveTo" })
            {
                foreach (XmlElement e in Snap(doc, W, name))
                {
                    if (!Attached(e)) continue;
                    XmlNode parent = e.ParentNode;
                    if (IsW(parent, "rPr") || IsW(parent, "trPr") || IsW(parent, "numPr") || !e.HasChildNodes)
                        parent.RemoveChild(e);
                    else
                        Unwrap(e);
                    count++;
                }
            }
            return count;
        }

        static XmlElement ParagraphMarkRevision(XmlElement para)
        {
            foreach (XmlElement pPr in Children(para, W, "pPr"))
                foreach (XmlElement rPr in Children(pPr, W, "rPr"))
                    foreach (XmlNode n in rPr.ChildNodes)
                        if (IsW(n, "del") || IsW(n, "moveFrom")) return (XmlElement)n;
            return null;
        }

        // A table left with no rows is removed. A table cell must still end with a paragraph.
        static void FixTable(XmlNode table)
        {
            if (!IsW(table, "tbl") || Children((XmlElement)table, W, "tr").Count > 0) return;
            XmlNode holder = table.ParentNode;
            holder.RemoveChild(table);
            if (IsW(holder, "tc"))
            {
                XmlElement last = holder.LastChild as XmlElement;
                if (last == null || !IsW(last, "p")) holder.AppendChild(holder.OwnerDocument.CreateElement("w", "p", W));
            }
        }

        // Removes runs formatted as hidden text. Runs that carry field codes stay, so index and TOC fields still work.
        static int RemoveHiddenRuns(XmlDocument doc)
        {
            int count = 0;
            foreach (XmlElement run in Snap(doc, W, "r"))
            {
                if (!Attached(run)) continue;
                bool hidden = false;
                foreach (XmlElement rPr in Children(run, W, "rPr"))
                    foreach (XmlElement v in Children(rPr, W, "vanish"))
                    {
                        string val = v.GetAttribute("val", W);
                        hidden = val != "0" && val != "false" && val != "off";
                    }
                if (!hidden) continue;
                if (run.GetElementsByTagName("fldChar", W).Count > 0) continue;
                if (run.GetElementsByTagName("instrText", W).Count > 0) continue;
                run.ParentNode.RemoveChild(run);
                count++;
            }
            return count;
        }

        // Local file paths: links to files on disk, linked-picture paths and picture descriptions holding a path.
        static int ScrubLinks(Package pkg, string part, XmlDocument doc, ScrubStats stats)
        {
            int changes = 0;

            foreach (XmlElement h in Snap(doc, W, "hyperlink"))
            {
                XmlElement rel = pkg.FindRel(part, h.GetAttribute("id", R));
                if (rel == null || rel.GetAttribute("TargetMode") != "External") continue;
                if (!IsLocalPath(rel.GetAttribute("Target"))) continue;
                Unwrap(h);
                pkg.RemoveRel(part, rel);
                stats.Paths++;
                changes++;
            }

            foreach (XmlElement blip in Snap(doc, A, "blip"))
            {
                string link = blip.GetAttribute("link", R);
                if (link.Length == 0 || blip.GetAttribute("embed", R).Length == 0) continue;
                pkg.RemoveRelById(part, link);
                blip.RemoveAttribute("link", R);
                stats.Paths++;
                changes++;
            }

            foreach (XmlElement img in Snap(doc, V, "imagedata"))
            {
                string href = img.GetAttribute("href", R);
                if (href.Length > 0 && img.GetAttribute("id", R).Length > 0)
                {
                    pkg.RemoveRelById(part, href);
                    img.RemoveAttribute("href", R);
                    stats.Paths++;
                    changes++;
                }
                changes += ClearPathAttribute(img, O, "href", stats);
                changes += ClearPathAttribute(img, O, "title", stats);
            }

            foreach (XmlElement e in Snap(doc, WP, "docPr"))
                changes += ClearPathAttribute(e, "", "descr", stats) + ClearPathAttribute(e, "", "title", stats);
            foreach (XmlElement e in Snap(doc, PIC, "cNvPr"))
                changes += ClearPathAttribute(e, "", "descr", stats) + ClearPathAttribute(e, "", "title", stats);
            return changes;
        }

        // Removes an attribute holding a local path. Otherwise strips invisible characters from it.
        static int ClearPathAttribute(XmlElement e, string ns, string name, ScrubStats stats)
        {
            XmlAttribute a = e.GetAttributeNode(name, ns);
            if (a == null) return 0;
            if (IsLocalPath(a.Value))
            {
                e.Attributes.Remove(a);
                stats.Paths++;
                return 1;
            }
            string cleaned = CleanString(a.Value, stats);
            if (cleaned == a.Value) return 0;
            a.Value = cleaned;
            return 1;
        }

        static bool IsLocalPath(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            string t = s.Trim();
            if (t.StartsWith("file:", StringComparison.OrdinalIgnoreCase)) return true;
            if (t.StartsWith("\\\\") || t.StartsWith("//")) return true;
            if (t.Length >= 3 && char.IsLetter(t[0]) && t[1] == ':' && (t[2] == '\\' || t[2] == '/')) return true;
            if (t.IndexOf(":\\", StringComparison.Ordinal) >= 0) return true;
            if (t.StartsWith("/Users/") || t.StartsWith("/home/")) return true;
            return false;
        }

        // Revision-save IDs (rsid) on every element, and paragraph and text IDs outside the comments part.
        // Comments keep their paragraph IDs because the comment-reply part links to them.
        static int RemoveIds(XmlDocument doc, bool isComments)
        {
            int count = 0;
            foreach (XmlElement e in Snap(doc, "*", "*"))
            {
                List<XmlAttribute> gone = new List<XmlAttribute>();
                foreach (XmlAttribute a in e.Attributes)
                {
                    if (a.NamespaceURI == W && a.LocalName.StartsWith("rsid")) gone.Add(a);
                    else if (!isComments && a.NamespaceURI == W14 && (a.LocalName == "paraId" || a.LocalName == "textId")) gone.Add(a);
                }
                foreach (XmlAttribute a in gone) e.Attributes.Remove(a);
                count += gone.Count;
            }
            return count;
        }

        // Comments stay, so the document looks the same, but lose their author, initials and date.
        // "Author" and "A" are what Word's own Document Inspector puts in their place.
        static int BlankCommentAuthors(XmlDocument doc)
        {
            int count = 0;
            foreach (XmlElement c in Snap(doc, W, "comment"))
            {
                bool changed = false;
                XmlAttribute author = c.GetAttributeNode("author", W);
                if (author != null && author.Value != "Author") { author.Value = "Author"; changed = true; }
                XmlAttribute initials = c.GetAttributeNode("initials", W);
                if (initials != null && initials.Value != "A") { initials.Value = "A"; changed = true; }
                if (c.GetAttributeNode("date", W) != null) { c.RemoveAttribute("date", W); changed = true; }
                if (changed) count++;
            }
            return count;
        }

        // ---- Invisible characters --------------------------------------------------------------------------------

        // Cleans text one paragraph at a time, so a character's neighbours are seen even across run boundaries.
        static int CleanAllText(XmlDocument doc, ScrubStats stats)
        {
            List<XmlElement> keys = new List<XmlElement>();
            Dictionary<XmlElement, List<XmlElement>> groups = new Dictionary<XmlElement, List<XmlElement>>();
            CollectText(doc.DocumentElement, doc.DocumentElement, keys, groups);

            int changes = 0;
            foreach (XmlElement key in keys)
            {
                List<XmlElement> texts = groups[key];
                StringBuilder sb = new StringBuilder();
                int[] starts = new int[texts.Count];
                for (int i = 0; i < texts.Count; i++)
                {
                    starts[i] = sb.Length;
                    sb.Append(texts[i].InnerText);
                }
                string all = sb.ToString();
                if (all.Length == 0) continue;
                string[] pieces = CleanText(all, stats);
                for (int i = 0; i < texts.Count; i++)
                {
                    int end = i + 1 < texts.Count ? starts[i + 1] : all.Length;
                    StringBuilder rebuilt = new StringBuilder();
                    for (int j = starts[i]; j < end; j++) rebuilt.Append(pieces[j]);
                    string before = all.Substring(starts[i], end - starts[i]);
                    string after = rebuilt.ToString();
                    if (after == before) continue;
                    texts[i].InnerText = after;
                    if (after.Length > 0 && (char.IsWhiteSpace(after[0]) || char.IsWhiteSpace(after[after.Length - 1])))
                        texts[i].SetAttribute("space", "http://www.w3.org/XML/1998/namespace", "preserve");
                    changes++;
                }
            }
            return changes;
        }

        static void CollectText(XmlNode node, XmlElement para, List<XmlElement> keys,
            Dictionary<XmlElement, List<XmlElement>> groups)
        {
            foreach (XmlNode child in node.ChildNodes)
            {
                XmlElement e = child as XmlElement;
                if (e == null) continue;
                if (e.NamespaceURI == W && e.LocalName == "p")
                {
                    CollectText(e, e, keys, groups);
                    continue;
                }
                if (e.NamespaceURI == W && (e.LocalName == "t" || e.LocalName == "instrText"))
                {
                    List<XmlElement> list;
                    if (!groups.TryGetValue(para, out list))
                    {
                        list = new List<XmlElement>();
                        groups[para] = list;
                        keys.Add(para);
                    }
                    list.Add(e);
                    continue;
                }
                CollectText(e, para, keys, groups);
            }
        }

        static string CleanString(string s, ScrubStats stats)
        {
            return string.Concat(CleanText(s, stats));
        }

        // Returns one output string per UTF-16 code unit of s: the unit itself, a plain space, or nothing.
        static string[] CleanText(string s, ScrubStats stats)
        {
            int n = s.Length;
            string[] pieces = new string[n];
            for (int i = 0; i < n; i++) pieces[i] = s[i].ToString();

            List<int> cps = new List<int>();
            List<int> at = new List<int>();
            for (int i = 0; i < n; )
            {
                int cp = s[i];
                int len = 1;
                if (char.IsHighSurrogate(s[i]) && i + 1 < n && char.IsLowSurrogate(s[i + 1]))
                {
                    cp = char.ConvertToUtf32(s[i], s[i + 1]);
                    len = 2;
                }
                cps.Add(cp);
                at.Add(i);
                i += len;
            }

            int m = cps.Count;
            bool rtl = false;
            foreach (int cp in cps)
                if (!IsCandidate(cp) && IsRtl(cp)) { rtl = true; break; }

            bool[] keep = new bool[m];
            bool inFlag = false;
            for (int k = 0; k < m; k++)
            {
                int cp = cps[k];
                int prev = k > 0 ? cps[k - 1] : -1;
                int next = k + 1 < m ? cps[k + 1] : -1;
                bool prevBase = prev >= 0 && !IsCandidate(prev);
                bool nextBase = next >= 0 && !IsCandidate(next);

                // Tag characters are kept only inside a subdivision flag emoji, such as the flag of Scotland.
                bool flagTag = false;
                if (cp == 0x1F3F4) inFlag = true;
                else if (cp >= 0xE0020 && cp <= 0xE007E) flagTag = inFlag;
                else if (cp == 0xE007F) { flagTag = inFlag; inFlag = false; }
                else inFlag = false;

                if (!IsCandidate(cp)) { keep[k] = true; continue; }

                bool keepIt = false;
                if (cp == 0x200C || cp == 0x200D)
                {
                    // Joiners change the shape of Arabic, Indic and emoji text. Between Latin letters they do nothing.
                    bool left = (prevBase && prev >= 0x250) || ((prev == 0xFE0E || prev == 0xFE0F) && keep[k - 1]);
                    keepIt = left && nextBase && next >= 0x250;
                }
                else if (IsBidi(cp))
                {
                    keepIt = rtl;
                }
                else if (cp >= 0xFE00 && cp <= 0xFE0F)
                {
                    // One variation selector after a symbol, emoji or non-Latin letter. Runs of them are hidden data.
                    keepIt = prevBase && (prev >= 0x250 || ((cp == 0xFE0E || cp == 0xFE0F) && IsKeycapBase(prev)));
                }
                else if (cp >= 0xE0100 && cp <= 0xE01EF)
                {
                    keepIt = prevBase && IsCjk(prev);
                }
                else if (cp >= 0x180B && cp <= 0x180F && cp != 0x180E)
                {
                    keepIt = prevBase && prev >= 0x1820 && prev <= 0x18AA;
                }
                else if (cp >= 0xE0020 && cp <= 0xE007F)
                {
                    keepIt = flagTag;
                }
                keep[k] = keepIt;
            }

            for (int k = 0; k < m; k++)
            {
                int i = at[k];
                if (!keep[k])
                {
                    pieces[i] = "";
                    if (cps[k] > 0xFFFF) pieces[i + 1] = "";
                    stats.Characters++;
                }
                else if (IsSpecialSpace(cps[k]))
                {
                    pieces[i] = " ";
                    stats.Spaces++;
                }
            }
            return pieces;
        }

        // Characters that draw nothing on the page, or carry hidden data, in at least some positions.
        static bool IsCandidate(int cp)
        {
            return cp == 0xAD || cp == 0x34F || cp == 0x61C || cp == 0x115F || cp == 0x1160 ||
                cp == 0x17B4 || cp == 0x17B5 || (cp >= 0x180B && cp <= 0x180F) ||
                (cp >= 0x200B && cp <= 0x200F) || (cp >= 0x202A && cp <= 0x202E) ||
                (cp >= 0x2060 && cp <= 0x206F) || cp == 0x3164 || (cp >= 0xFE00 && cp <= 0xFE0F) ||
                cp == 0xFEFF || cp == 0xFFA0 || (cp >= 0xFFF9 && cp <= 0xFFFB) ||
                (cp >= 0x1D173 && cp <= 0x1D17A) || (cp >= 0xE0000 && cp <= 0xE007F) ||
                (cp >= 0xE0100 && cp <= 0xE01EF);
        }

        static bool IsBidi(int cp)
        {
            return cp == 0x200E || cp == 0x200F || cp == 0x61C || (cp >= 0x202A && cp <= 0x202E) ||
                (cp >= 0x2066 && cp <= 0x2069);
        }

        // Hebrew, Arabic, Syriac, Thaana, NKo and the other right-to-left scripts.
        static bool IsRtl(int cp)
        {
            return (cp >= 0x590 && cp <= 0x8FF) || (cp >= 0xFB1D && cp <= 0xFDFF) || (cp >= 0xFE70 && cp <= 0xFEFE) ||
                (cp >= 0x10800 && cp <= 0x10FFF) || (cp >= 0x1E800 && cp <= 0x1EFFF);
        }

        static bool IsCjk(int cp)
        {
            return (cp >= 0x2E80 && cp <= 0x9FFF) || (cp >= 0xF900 && cp <= 0xFAFF) || (cp >= 0x20000 && cp <= 0x3FFFF);
        }

        // Bases that take a variation selector in keycap emoji and the (c) and (r) signs.
        static bool IsKeycapBase(int cp)
        {
            return cp == '#' || cp == '*' || (cp >= '0' && cp <= '9') || cp == 0xA9 || cp == 0xAE;
        }

        // No-break, narrow, thin, hair, figure and other look-alike spaces, which become a plain space.
        static bool IsSpecialSpace(int cp)
        {
            return cp == 0xA0 || (cp >= 0x2000 && cp <= 0x200A) || cp == 0x202F || cp == 0x205F;
        }

        // ---- Pictures --------------------------------------------------------------------------------------------

        // Returns the cleaned picture, or null when there was nothing to remove.
        static byte[] ScrubPicture(byte[] b)
        {
            if (b.Length > 3 && b[0] == 0xFF && b[1] == 0xD8) return ScrubJpeg(b);
            if (b.Length > 8 && b[0] == 0x89 && b[1] == 0x50 && b[2] == 0x4E && b[3] == 0x47) return ScrubPng(b);
            return null;
        }

        // Removes the GPS block from the camera data and drops XMP blocks, which can hold GPS too.
        // Everything that affects how the picture looks, including colour profiles and orientation, stays.
        static byte[] ScrubJpeg(byte[] b)
        {
            bool changed = false;
            MemoryStream outMs = new MemoryStream();
            outMs.Write(b, 0, 2);
            int pos = 2;
            while (pos + 4 <= b.Length)
            {
                if (b[pos] != 0xFF) break;
                int marker = b[pos + 1];
                if (marker == 0xFF) { outMs.WriteByte(0xFF); pos++; continue; }
                if (marker == 0xDA || marker == 0xD9) break;
                if ((marker >= 0xD0 && marker <= 0xD7) || marker == 0x01)
                {
                    outMs.Write(b, pos, 2);
                    pos += 2;
                    continue;
                }
                int length = (b[pos + 2] << 8) | b[pos + 3];
                int end = pos + 2 + length;
                if (length < 2 || end > b.Length) break;
                if (marker == 0xE1)
                {
                    if (StartsWith(b, pos + 4, "Exif\0\0"))
                    {
                        byte[] seg = new byte[end - pos];
                        Buffer.BlockCopy(b, pos, seg, 0, seg.Length);
                        if (RemoveGps(seg, 10)) changed = true;
                        outMs.Write(seg, 0, seg.Length);
                        pos = end;
                        continue;
                    }
                    if (StartsWith(b, pos + 4, "http://ns.adobe.com/xap/1.0/\0") ||
                        StartsWith(b, pos + 4, "http://ns.adobe.com/xmp/extension/\0"))
                    {
                        changed = true;
                        pos = end;
                        continue;
                    }
                }
                outMs.Write(b, pos, end - pos);
                pos = end;
            }
            if (!changed) return null;
            outMs.Write(b, pos, b.Length - pos);
            return outMs.ToArray();
        }

        static bool StartsWith(byte[] b, int at, string text)
        {
            if (at + text.Length > b.Length) return false;
            for (int i = 0; i < text.Length; i++)
                if (b[at + i] != (byte)text[i]) return false;
            return true;
        }

        // Finds the GPS pointer in the first image directory, wipes the GPS directory and its values,
        // and takes the pointer out of the directory. Leaves the block untouched if anything looks wrong.
        static bool RemoveGps(byte[] seg, int t)
        {
            if (t + 8 > seg.Length) return false;
            bool little;
            if (seg[t] == 'I' && seg[t + 1] == 'I') little = true;
            else if (seg[t] == 'M' && seg[t + 1] == 'M') little = false;
            else return false;
            if (U16(seg, t + 2, little) != 42) return false;

            long ifd0 = t + U32(seg, t + 4, little);
            if (ifd0 + 2 > seg.Length) return false;
            int n = U16(seg, (int)ifd0, little);
            long tableEnd = ifd0 + 2 + 12L * n + 4;
            if (tableEnd > seg.Length) return false;

            int index = -1;
            long gps = 0;
            for (int i = 0; i < n; i++)
            {
                int e = (int)ifd0 + 2 + 12 * i;
                if (U16(seg, e, little) == 0x8825)
                {
                    index = i;
                    gps = t + U32(seg, e + 8, little);
                    break;
                }
            }
            if (index < 0) return false;

            if (gps + 2 <= seg.Length)
            {
                int m = U16(seg, (int)gps, little);
                long gpsEnd = gps + 2 + 12L * m + 4;
                if (gpsEnd <= seg.Length)
                {
                    for (int i = 0; i < m; i++)
                    {
                        int e = (int)gps + 2 + 12 * i;
                        long size = TypeSize(U16(seg, e + 2, little)) * U32(seg, e + 4, little);
                        if (size <= 4) continue;
                        long off = t + U32(seg, e + 8, little);
                        if (off >= 0 && off + size <= seg.Length) Array.Clear(seg, (int)off, (int)size);
                    }
                    Array.Clear(seg, (int)gps, (int)(gpsEnd - gps));
                }
            }

            int entry = (int)ifd0 + 2 + 12 * index;
            int tail = (int)tableEnd - (entry + 12);
            Buffer.BlockCopy(seg, entry + 12, seg, entry, tail);
            Array.Clear(seg, (int)tableEnd - 12, 12);
            W16(seg, (int)ifd0, n - 1, little);
            return true;
        }

        static long TypeSize(int type)
        {
            switch (type)
            {
                case 1: case 2: case 6: case 7: return 1;
                case 3: case 8: return 2;
                case 4: case 9: case 11: return 4;
                case 5: case 10: case 12: return 8;
                default: return 1;
            }
        }

        static int U16(byte[] b, int at, bool little)
        {
            return little ? b[at] | (b[at + 1] << 8) : (b[at] << 8) | b[at + 1];
        }

        static long U32(byte[] b, int at, bool little)
        {
            if (little) return (uint)(b[at] | (b[at + 1] << 8) | (b[at + 2] << 16) | (b[at + 3] << 24));
            return (uint)((b[at] << 24) | (b[at + 1] << 16) | (b[at + 2] << 8) | b[at + 3]);
        }

        static void W16(byte[] b, int at, int value, bool little)
        {
            if (little) { b[at] = (byte)value; b[at + 1] = (byte)(value >> 8); }
            else { b[at] = (byte)(value >> 8); b[at + 1] = (byte)value; }
        }

        // Drops the PNG chunks that hold camera data, text notes and timestamps. None of them change the picture.
        static byte[] ScrubPng(byte[] b)
        {
            bool changed = false;
            MemoryStream outMs = new MemoryStream();
            outMs.Write(b, 0, 8);
            int pos = 8;
            while (pos + 12 <= b.Length)
            {
                long length = U32(b, pos, false);
                long end = pos + 12 + length;
                if (end > b.Length) break;
                string type = Encoding.ASCII.GetString(b, pos + 4, 4);
                if (type == "eXIf" || type == "tEXt" || type == "zTXt" || type == "iTXt" || type == "tIME")
                {
                    changed = true;
                }
                else
                {
                    outMs.Write(b, pos, (int)(end - pos));
                }
                pos = (int)end;
            }
            if (!changed) return null;
            if (pos < b.Length) outMs.Write(b, pos, b.Length - pos);
            return outMs.ToArray();
        }

        // ---- Off-page text boxes ---------------------------------------------------------------------------------

        // Page size and margins in EMU (914400 per inch), read from the document's last section.
        public class PageBox
        {
            public long Width = 12240L * 635, Height = 15840L * 635;
            public long Left = 1440L * 635, Right = 1440L * 635, Top = 1440L * 635, Bottom = 1440L * 635;

            public static PageBox FromDocument(XmlDocument doc)
            {
                PageBox box = new PageBox();
                if (doc == null) return box;
                XmlNodeList sects = doc.GetElementsByTagName("sectPr", W);
                if (sects.Count == 0) return box;
                XmlElement sect = (XmlElement)sects[sects.Count - 1];
                foreach (XmlElement size in Children(sect, W, "pgSz"))
                {
                    box.Width = Twips(size, "w", box.Width);
                    box.Height = Twips(size, "h", box.Height);
                }
                foreach (XmlElement mar in Children(sect, W, "pgMar"))
                {
                    box.Left = Twips(mar, "left", box.Left);
                    box.Right = Twips(mar, "right", box.Right);
                    box.Top = Twips(mar, "top", box.Top);
                    box.Bottom = Twips(mar, "bottom", box.Bottom);
                }
                return box;
            }

            static long Twips(XmlElement e, string name, long fallback)
            {
                long v;
                if (long.TryParse(e.GetAttribute(name, W), NumberStyles.Integer, CultureInfo.InvariantCulture, out v))
                    return Math.Abs(v) * 635;
                return fallback;
            }
        }

        // Removes text boxes placed completely outside the page. Only positions measured from the page or its
        // margins are checked; a box placed relative to a paragraph or line needs Word's layout and is left alone.
        static int RemoveOffPageBoxes(XmlDocument doc, PageBox page)
        {
            int count = 0;
            foreach (XmlElement anchor in Snap(doc, WP, "anchor"))
            {
                if (!Attached(anchor)) continue;
                if (anchor.GetElementsByTagName("txbx", WPS).Count == 0 && anchor.GetElementsByTagName("textbox", V).Count == 0)
                    continue;
                long x, y;
                if (!AnchorAxis(anchor, "positionH", page, true, out x)) continue;
                if (!AnchorAxis(anchor, "positionV", page, false, out y)) continue;
                long cx = 0, cy = 0;
                foreach (XmlElement ext in Children(anchor, WP, "extent"))
                {
                    long.TryParse(ext.GetAttribute("cx"), out cx);
                    long.TryParse(ext.GetAttribute("cy"), out cy);
                }
                if (x + cx > 0 && x < page.Width && y + cy > 0 && y < page.Height) continue;
                RemoveDrawingContainer(anchor);
                count++;
            }
            foreach (XmlElement box in Snap(doc, V, "textbox"))
            {
                if (!Attached(box)) continue;
                XmlElement shape = box.ParentNode as XmlElement;
                if (shape == null || shape.NamespaceURI != V) continue;
                if (InsideAlternateContent(shape)) continue;
                if (!VmlOffPage(shape.GetAttribute("style"), page)) continue;
                XmlNode pict = shape.ParentNode;
                while (pict != null && !IsW(pict, "pict")) pict = pict.ParentNode;
                if (pict == null) continue;
                pict.ParentNode.RemoveChild(pict);
                count++;
            }
            return count;
        }

        static bool AnchorAxis(XmlElement anchor, string axis, PageBox page, bool horizontal, out long value)
        {
            value = 0;
            List<XmlElement> found = Children(anchor, WP, axis);
            if (found.Count == 0) return false;
            List<XmlElement> offsets = Children(found[0], WP, "posOffset");
            if (offsets.Count == 0) return false;
            long offset;
            if (!long.TryParse(offsets[0].InnerText.Trim(), out offset)) return false;
            long start;
            if (!FrameStart(found[0].GetAttribute("relativeFrom"), page, horizontal, out start)) return false;
            value = start + offset;
            return true;
        }

        static bool FrameStart(string from, PageBox page, bool horizontal, out long start)
        {
            start = 0;
            switch (from)
            {
                case "page": return true;
                case "margin": start = horizontal ? page.Left : page.Top; return true;
                case "column": if (!horizontal) return false; start = page.Left; return true;
                case "leftMargin": if (!horizontal) return false; return true;
                case "rightMargin": if (!horizontal) return false; start = page.Width - page.Right; return true;
                case "topMargin": if (horizontal) return false; return true;
                case "bottomMargin": if (horizontal) return false; start = page.Height - page.Bottom; return true;
                default: return false;
            }
        }

        // VML text box style: margin-left, margin-top, width and height, measured from the page or the margin.
        static bool VmlOffPage(string style, PageBox page)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (string item in style.Split(';'))
            {
                int colon = item.IndexOf(':');
                if (colon > 0) map[item.Substring(0, colon).Trim()] = item.Substring(colon + 1).Trim();
            }
            string hRel, vRel;
            if (!map.TryGetValue("position", out hRel) || hRel != "absolute") return false;
            if (!map.TryGetValue("mso-position-horizontal-relative", out hRel)) hRel = "column";
            if (!map.TryGetValue("mso-position-vertical-relative", out vRel)) vRel = "paragraph";
            long hStart, vStart;
            if (!FrameStart(hRel == "left-margin-area" ? "leftMargin" : hRel, page, true, out hStart)) return false;
            if (!FrameStart(vRel == "top-margin-area" ? "topMargin" : vRel, page, false, out vStart)) return false;
            long x, y, w, h;
            if (!VmlLength(map, "margin-left", out x) || !VmlLength(map, "margin-top", out y)) return false;
            if (!VmlLength(map, "width", out w) || !VmlLength(map, "height", out h)) return false;
            x += hStart;
            y += vStart;
            return x + w <= 0 || x >= page.Width || y + h <= 0 || y >= page.Height;
        }

        static bool VmlLength(Dictionary<string, string> map, string key, out long emu)
        {
            emu = 0;
            string raw;
            if (!map.TryGetValue(key, out raw)) return false;
            double factor;
            if (raw.EndsWith("pt")) factor = 12700;
            else if (raw.EndsWith("in")) factor = 914400;
            else if (raw.EndsWith("cm")) factor = 360000;
            else if (raw.EndsWith("mm")) factor = 36000;
            else return false;
            double v;
            if (!double.TryParse(raw.Substring(0, raw.Length - 2), NumberStyles.Float, CultureInfo.InvariantCulture, out v))
                return false;
            emu = (long)(v * factor);
            return true;
        }

        // A drawing inside mc:AlternateContent goes with its VML fallback; otherwise the w:drawing goes.
        static void RemoveDrawingContainer(XmlElement anchor)
        {
            XmlNode n = anchor;
            XmlNode drawing = null;
            while (n != null && n.NodeType == XmlNodeType.Element)
            {
                if (IsW(n, "drawing") && drawing == null) drawing = n;
                if (n.NamespaceURI == MC && n.LocalName == "AlternateContent") { drawing = n; break; }
                if (IsW(n, "r") || IsW(n, "p")) break;
                n = n.ParentNode;
            }
            if (drawing == null) drawing = anchor;
            drawing.ParentNode.RemoveChild(drawing);
        }

        static bool InsideAlternateContent(XmlNode n)
        {
            for (XmlNode p = n.ParentNode; p != null; p = p.ParentNode)
                if (p.NamespaceURI == MC && p.LocalName == "AlternateContent") return true;
            return false;
        }

        static int RemoveMarkBookmarks(XmlDocument doc)
        {
            int count = 0;
            HashSet<string> ids = new HashSet<string>();
            foreach (XmlElement b in Snap(doc, W, "bookmarkStart"))
            {
                if (!b.GetAttribute("name", W).StartsWith(MARK)) continue;
                ids.Add(b.GetAttribute("id", W));
                b.ParentNode.RemoveChild(b);
                count++;
            }
            foreach (XmlElement b in Snap(doc, W, "bookmarkEnd"))
                if (ids.Contains(b.GetAttribute("id", W))) b.ParentNode.RemoveChild(b);
            return count;
        }

        // ---- Colored, tiny and squeezed text: found here, measured and blanked by Word ---------------------------

        const string MARK = "WScrub";

        // Adds a bookmark around every run of colored, tiny or squeezed text, so Word can find it.
        // The bookmark name carries the kind: C colored, T tiny, S squeezed.
        // Also returns the names of pictures with no see-through areas, for the covered-text check.
        static byte[] MarkForWord(byte[] input, out HashSet<string> solid, out int marks)
        {
            Package pkg = LoadPackage(input);
            string main = MainPart(pkg);
            XmlDocument mainDoc = pkg.Load(main);
            XmlDocument styles = null;
            foreach (XmlElement rel in pkg.Relationships(main))
                if (rel.GetAttribute("Type").EndsWith("/styles"))
                    styles = pkg.Load(Package.Resolve(main, rel.GetAttribute("Target")));
            StyleSheet sheet = new StyleSheet(styles);
            int page = PageColor(mainDoc);

            marks = 0;
            int nextId = 900000;
            solid = new HashSet<string>(StringComparer.Ordinal);
            HashSet<string> seeThrough = new HashSet<string>(StringComparer.Ordinal);

            foreach (string name in new List<string>(pkg.Names))
            {
                if (!name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) continue;
                if (name.EndsWith("].xml") || name.IndexOf("_rels/", StringComparison.Ordinal) >= 0) continue;
                XmlDocument doc;
                try { doc = pkg.Load(name); } catch (XmlException) { continue; }
                if (doc == null || doc.DocumentElement == null || doc.DocumentElement.NamespaceURI != W) continue;
                string kind = doc.DocumentElement.LocalName;
                if (kind != "document" && kind != "hdr" && kind != "ftr" && kind != "footnotes" && kind != "endnotes")
                    continue;

                ListPictures(pkg, name, doc, solid, seeThrough);

                bool changed = false;
                foreach (XmlElement run in Snap(doc, W, "r"))
                {
                    char why = HiddenLook(run, sheet, page);
                    if (why == ' ') continue;
                    string id = (nextId++).ToString(CultureInfo.InvariantCulture);
                    XmlElement start = doc.CreateElement("w", "bookmarkStart", W);
                    SetW(doc, start, "id", id);
                    SetW(doc, start, "name", MARK + why + id);
                    XmlElement end = doc.CreateElement("w", "bookmarkEnd", W);
                    SetW(doc, end, "id", id);
                    run.ParentNode.InsertBefore(start, run);
                    run.ParentNode.InsertAfter(end, run);
                    marks++;
                    changed = true;
                }
                if (changed) pkg.Touch(name);
            }
            solid.ExceptWith(seeThrough);
            if (marks == 0) return input;
            return ZipPackage(pkg);
        }

        static void SetW(XmlDocument doc, XmlElement e, string name, string value)
        {
            XmlAttribute a = doc.CreateAttribute("w", name, W);
            a.Value = value;
            e.Attributes.Append(a);
        }

        // ' ' when the run looks normal, otherwise C, T or S. Only runs holding plain text are marked,
        // never field codes, tabs, pictures or deleted text.
        static char HiddenLook(XmlElement run, StyleSheet sheet, int page)
        {
            bool hasText = false;
            foreach (XmlNode c in run.ChildNodes)
            {
                if (c.NodeType != XmlNodeType.Element) continue;
                if (IsW(c, "rPr")) continue;
                if (!IsW(c, "t")) return ' ';
                if (c.InnerText.Trim().Length > 0) hasText = true;
            }
            if (!hasText) return ' ';
            for (XmlNode a = run.ParentNode; a != null; a = a.ParentNode)
                if (IsW(a, "del") || IsW(a, "moveFrom")) return ' ';
            if (OnOff(sheet.Run(run, "vanish"))) return ' ';

            int color = HexColor(Val(sheet.Run(run, "color")));
            if (color >= 0)
            {
                int back = Background(run, sheet, page);
                if (back >= 0 && SameColor(color, back)) return 'C';
            }

            bool complex = OnOff(sheet.Run(run, "rtl")) || OnOff(sheet.Run(run, "cs"));
            double half;
            string size = Val(sheet.Run(run, complex ? "szCs" : "sz"));
            if (size == null || !double.TryParse(size, NumberStyles.Float, CultureInfo.InvariantCulture, out half)) half = 20;
            if (half / 2 <= Settings.TinyPt) return 'T';

            double scale;
            string w = Val(sheet.Run(run, "w"));
            if (w != null && double.TryParse(w.TrimEnd('%'), NumberStyles.Float, CultureInfo.InvariantCulture, out scale)
                && scale <= Settings.SqueezePct) return 'S';
            return ' ';
        }

        static string Val(XmlElement e)
        {
            if (e == null) return null;
            XmlAttribute a = e.GetAttributeNode("val", W);
            return a == null ? "" : a.Value;
        }

        static bool OnOff(XmlElement e)
        {
            if (e == null) return false;
            string v = Val(e);
            return v != "0" && v != "false" && v != "off";
        }

        // -1 none or automatic, otherwise 0xRRGGBB.
        static int HexColor(string v)
        {
            if (string.IsNullOrEmpty(v) || v.Length != 6) return -1;
            int rgb;
            if (int.TryParse(v, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out rgb)) return rgb;
            return -1;
        }

        // What shows behind a run: highlight, run shading, paragraph shading, cell or table shading, the fill of
        // a text box, then the page color. -2 means it can't be known from the file, so the run isn't marked.
        static int Background(XmlElement run, StyleSheet sheet, int page)
        {
            string hl = Val(sheet.Run(run, "highlight"));
            if (!string.IsNullOrEmpty(hl) && hl != "none") return Highlight(hl);
            int c = Shading(sheet.Run(run, "shd"));
            if (c != -1) return c;

            XmlElement para = Ancestor(run, "p");
            if (para != null)
            {
                c = Shading(sheet.Para(para, "shd"));
                if (c != -1) return c;
            }

            for (XmlNode n = para == null ? run.ParentNode : para.ParentNode; n != null; n = n.ParentNode)
            {
                if (IsW(n, "tc"))
                {
                    foreach (XmlElement tcPr in Children((XmlElement)n, W, "tcPr"))
                        foreach (XmlElement shd in Children(tcPr, W, "shd"))
                        {
                            c = Shading(shd);
                            if (c != -1) return c;
                        }
                    XmlElement table = Ancestor((XmlElement)n, "tbl");
                    if (table != null)
                    {
                        foreach (XmlElement tblPr in Children(table, W, "tblPr"))
                        {
                            foreach (XmlElement shd in Children(tblPr, W, "shd"))
                            {
                                c = Shading(shd);
                                if (c != -1) return c;
                            }
                            foreach (XmlElement ts in Children(tblPr, W, "tblStyle"))
                                if (sheet.StyleHasShading(Val(ts))) return -2;
                        }
                    }
                }
                if (IsW(n, "txbxContent")) return BoxFill((XmlElement)n);
            }
            return page;
        }

        static XmlElement Ancestor(XmlElement e, string local)
        {
            for (XmlNode n = e.ParentNode; n != null; n = n.ParentNode)
                if (IsW(n, local)) return (XmlElement)n;
            return null;
        }

        // -1 no shading, -2 a pattern or unknown color, otherwise the color.
        static int Shading(XmlElement shd)
        {
            if (shd == null) return -1;
            string val = shd.GetAttribute("val", W);
            if (val == "nil") return -1;
            if (val == "clear" || val == "")
            {
                string fill = shd.GetAttribute("fill", W);
                if (fill == "" || fill == "auto") return -1;
                int c = HexColor(fill);
                return c >= 0 ? c : -2;
            }
            if (val == "solid")
            {
                string color = shd.GetAttribute("color", W);
                if (color == "" || color == "auto") return 0;
                int c = HexColor(color);
                return c >= 0 ? c : -2;
            }
            return -2;
        }

        static int Highlight(string name)
        {
            switch (name)
            {
                case "black": return 0x000000;
                case "blue": return 0x0000FF;
                case "cyan": return 0x00FFFF;
                case "green": return 0x00FF00;
                case "magenta": return 0xFF00FF;
                case "red": return 0xFF0000;
                case "yellow": return 0xFFFF00;
                case "white": return 0xFFFFFF;
                case "darkBlue": return 0x000080;
                case "darkCyan": return 0x008080;
                case "darkGreen": return 0x008000;
                case "darkMagenta": return 0x800080;
                case "darkRed": return 0x800000;
                case "darkYellow": return 0x808000;
                case "darkGray": return 0x808080;
                case "lightGray": return 0xC0C0C0;
                default: return -2;
            }
        }

        // A text box's own fill. Only a plain RGB fill counts; anything else is unknown.
        static int BoxFill(XmlElement content)
        {
            for (XmlNode n = content.ParentNode; n != null; n = n.ParentNode)
            {
                if (n.NamespaceURI == WPS && n.LocalName == "wsp")
                {
                    foreach (XmlElement spPr in Children((XmlElement)n, WPS, "spPr"))
                        foreach (XmlElement fill in Children(spPr, A, "solidFill"))
                            foreach (XmlElement rgb in Children(fill, A, "srgbClr"))
                                if (!rgb.HasChildNodes) return HexColor(rgb.GetAttribute("val")) >= 0 ? HexColor(rgb.GetAttribute("val")) : -2;
                    return -2;
                }
                if (n.NamespaceURI == V && n.NodeType == XmlNodeType.Element)
                {
                    XmlElement shape = (XmlElement)n;
                    string filled = shape.GetAttribute("filled");
                    if (filled == "f" || filled == "false") return -2;
                    string fc = shape.GetAttribute("fillcolor");
                    if (fc == "") return 0xFFFFFF;
                    if (fc.StartsWith("#") && fc.Length >= 7) return HexColor(fc.Substring(1, 6)) >= 0 ? HexColor(fc.Substring(1, 6)) : -2;
                    if (fc == "white") return 0xFFFFFF;
                    return -2;
                }
            }
            return -2;
        }

        // The page color from Design > Page Color, white when none is set, unknown when it's a picture or gradient.
        static int PageColor(XmlDocument main)
        {
            if (main == null) return 0xFFFFFF;
            foreach (XmlElement bg in Children(main.DocumentElement, W, "background"))
            {
                if (bg.HasChildNodes) return -2;
                int c = HexColor(bg.GetAttribute("color", W));
                return c >= 0 ? c : 0xFFFFFF;
            }
            return 0xFFFFFF;
        }

        // Paragraph and character styles, followed through basedOn, then the document defaults.
        class StyleSheet
        {
            Dictionary<string, XmlElement> styles = new Dictionary<string, XmlElement>(StringComparer.Ordinal);
            string defaultPara;
            XmlElement defaultRun, defaultParaProps;

            public StyleSheet(XmlDocument doc)
            {
                if (doc == null) return;
                foreach (XmlElement s in Snap(doc, W, "style"))
                {
                    string id = s.GetAttribute("styleId", W);
                    if (id.Length > 0) styles[id] = s;
                    if (s.GetAttribute("type", W) == "paragraph" && OnOffAttr(s.GetAttribute("default", W))) defaultPara = id;
                }
                foreach (XmlElement d in Snap(doc, W, "rPrDefault"))
                    foreach (XmlElement r in Children(d, W, "rPr")) defaultRun = r;
                foreach (XmlElement d in Snap(doc, W, "pPrDefault"))
                    foreach (XmlElement p in Children(d, W, "pPr")) defaultParaProps = p;
            }

            static bool OnOffAttr(string v)
            {
                return v == "1" || v == "true" || v == "on";
            }

            XmlElement FromStyle(string id, string container, string local)
            {
                for (int depth = 0; id != null && depth < 20; depth++)
                {
                    XmlElement s;
                    if (!styles.TryGetValue(id, out s)) return null;
                    foreach (XmlElement props in Children(s, W, container))
                        foreach (XmlElement e in Children(props, W, local)) return e;
                    id = null;
                    foreach (XmlElement b in Children(s, W, "basedOn")) id = b.GetAttribute("val", W);
                }
                return null;
            }

            public XmlElement Run(XmlElement run, string local)
            {
                string rStyle = null;
                foreach (XmlElement rPr in Children(run, W, "rPr"))
                {
                    foreach (XmlElement e in Children(rPr, W, local)) return e;
                    foreach (XmlElement rs in Children(rPr, W, "rStyle")) rStyle = rs.GetAttribute("val", W);
                }
                XmlElement found = FromStyle(rStyle, "rPr", local);
                if (found != null) return found;
                XmlElement para = Ancestor(run, "p");
                found = FromStyle(ParaStyle(para), "rPr", local);
                if (found != null) return found;
                if (defaultRun != null) foreach (XmlElement e in Children(defaultRun, W, local)) return e;
                return null;
            }

            public XmlElement Para(XmlElement para, string local)
            {
                foreach (XmlElement pPr in Children(para, W, "pPr"))
                    foreach (XmlElement e in Children(pPr, W, local)) return e;
                XmlElement found = FromStyle(ParaStyle(para), "pPr", local);
                if (found != null) return found;
                if (defaultParaProps != null) foreach (XmlElement e in Children(defaultParaProps, W, local)) return e;
                return null;
            }

            string ParaStyle(XmlElement para)
            {
                if (para == null) return defaultPara;
                foreach (XmlElement pPr in Children(para, W, "pPr"))
                    foreach (XmlElement ps in Children(pPr, W, "pStyle")) return ps.GetAttribute("val", W);
                return defaultPara;
            }

            // A table style that shades anything makes the background behind its text unknown.
            public bool StyleHasShading(string id)
            {
                for (int depth = 0; id != null && depth < 20; depth++)
                {
                    XmlElement s;
                    if (!styles.TryGetValue(id, out s)) return false;
                    if (s.GetElementsByTagName("shd", W).Count > 0) return true;
                    id = null;
                    foreach (XmlElement b in Children(s, W, "basedOn")) id = b.GetAttribute("val", W);
                }
                return false;
            }
        }

        // ---- Color difference ------------------------------------------------------------------------------------

        // True when two colors are close enough that the eye can't easily tell them apart. Uses the CIEDE2000
        // color difference: COLOR_MATCH in general, the wider YELLOW_MATCH for yellow against white.
        static bool SameColor(int a, int b)
        {
            double[] la = Lab(a), lb = Lab(b);
            double limit = YellowWhite(la, lb) || YellowWhite(lb, la) ? Settings.YellowMatch : Settings.ColorMatch;
            return DeltaE2000(la, lb) <= limit;
        }

        static bool YellowWhite(double[] white, double[] yellow)
        {
            double cw = Math.Sqrt(white[1] * white[1] + white[2] * white[2]);
            double cy = Math.Sqrt(yellow[1] * yellow[1] + yellow[2] * yellow[2]);
            double hue = Math.Atan2(yellow[2], yellow[1]) * 180 / Math.PI;
            if (hue < 0) hue += 360;
            return white[0] > 90 && cw < 6 && yellow[0] > 60 && cy >= 6 && hue >= 70 && hue <= 115;
        }

        static double[] Lab(int rgb)
        {
            double r = Linear(((rgb >> 16) & 255) / 255.0);
            double g = Linear(((rgb >> 8) & 255) / 255.0);
            double b = Linear((rgb & 255) / 255.0);
            double x = (0.4124 * r + 0.3576 * g + 0.1805 * b) / 0.95047;
            double y = 0.2126 * r + 0.7152 * g + 0.0722 * b;
            double z = (0.0193 * r + 0.1192 * g + 0.9505 * b) / 1.08883;
            double fx = LabF(x), fy = LabF(y), fz = LabF(z);
            return new double[] { 116 * fy - 16, 500 * (fx - fy), 200 * (fy - fz) };
        }

        static double Linear(double c)
        {
            return c <= 0.04045 ? c / 12.92 : Math.Pow((c + 0.055) / 1.055, 2.4);
        }

        static double LabF(double t)
        {
            return t > 0.008856 ? Math.Pow(t, 1.0 / 3) : 7.787 * t + 16.0 / 116;
        }

        static double DeltaE2000(double[] lab1, double[] lab2)
        {
            double L1 = lab1[0], a1 = lab1[1], b1 = lab1[2], L2 = lab2[0], a2 = lab2[1], b2 = lab2[2];
            double C1 = Math.Sqrt(a1 * a1 + b1 * b1), C2 = Math.Sqrt(a2 * a2 + b2 * b2);
            double Cb = (C1 + C2) / 2;
            double G = 0.5 * (1 - Math.Sqrt(Math.Pow(Cb, 7) / (Math.Pow(Cb, 7) + Math.Pow(25, 7))));
            double a1p = (1 + G) * a1, a2p = (1 + G) * a2;
            double C1p = Math.Sqrt(a1p * a1p + b1 * b1), C2p = Math.Sqrt(a2p * a2p + b2 * b2);
            double h1p = Deg(Math.Atan2(b1, a1p)), h2p = Deg(Math.Atan2(b2, a2p));
            double dLp = L2 - L1, dCp = C2p - C1p;
            double dh = 0;
            if (C1p * C2p != 0)
            {
                dh = h2p - h1p;
                if (dh > 180) dh -= 360;
                else if (dh < -180) dh += 360;
            }
            double dHp = 2 * Math.Sqrt(C1p * C2p) * Math.Sin(Rad(dh / 2));
            double Lbp = (L1 + L2) / 2, Cbp = (C1p + C2p) / 2;
            double hbp;
            if (C1p * C2p == 0) hbp = h1p + h2p;
            else if (Math.Abs(h1p - h2p) <= 180) hbp = (h1p + h2p) / 2;
            else if (h1p + h2p < 360) hbp = (h1p + h2p + 360) / 2;
            else hbp = (h1p + h2p - 360) / 2;
            double T = 1 - 0.17 * Math.Cos(Rad(hbp - 30)) + 0.24 * Math.Cos(Rad(2 * hbp)) +
                0.32 * Math.Cos(Rad(3 * hbp + 6)) - 0.20 * Math.Cos(Rad(4 * hbp - 63));
            double dTheta = 30 * Math.Exp(-Math.Pow((hbp - 275) / 25, 2));
            double Rc = 2 * Math.Sqrt(Math.Pow(Cbp, 7) / (Math.Pow(Cbp, 7) + Math.Pow(25, 7)));
            double Sl = 1 + 0.015 * Math.Pow(Lbp - 50, 2) / Math.Sqrt(20 + Math.Pow(Lbp - 50, 2));
            double Sc = 1 + 0.045 * Cbp, Sh = 1 + 0.015 * Cbp * T;
            double Rt = -Math.Sin(Rad(2 * dTheta)) * Rc;
            return Math.Sqrt(Math.Pow(dLp / Sl, 2) + Math.Pow(dCp / Sc, 2) + Math.Pow(dHp / Sh, 2) +
                Rt * (dCp / Sc) * (dHp / Sh));
        }

        static double Deg(double radians)
        {
            double d = radians * 180 / Math.PI;
            return d < 0 ? d + 360 : d;
        }

        static double Rad(double degrees)
        {
            return degrees * Math.PI / 180;
        }

        // ---- Pictures that can cover text ------------------------------------------------------------------------

        // Records each picture's name, sorted into solid or see-through. A name used by both counts as see-through.
        static void ListPictures(Package pkg, string part, XmlDocument doc, HashSet<string> solid, HashSet<string> seeThrough)
        {
            foreach (XmlElement anchor in Snap(doc, WP, "anchor"))
            {
                string name = null;
                foreach (XmlElement pr in Children(anchor, WP, "docPr")) name = pr.GetAttribute("name");
                if (string.IsNullOrEmpty(name)) continue;
                XmlNodeList blips = anchor.GetElementsByTagName("blip", A);
                if (blips.Count == 0) continue;
                bool clear = false;
                foreach (XmlNode n in blips)
                {
                    XmlElement blip = (XmlElement)n;
                    if (blip.GetElementsByTagName("alphaModFix", A).Count > 0) clear = true;
                    if (!clear) clear = PictureSeeThrough(pkg, part, blip.GetAttribute("embed", R));
                }
                if (clear) seeThrough.Add(name); else solid.Add(name);
            }
            foreach (XmlElement img in Snap(doc, V, "imagedata"))
            {
                XmlElement shape = img.ParentNode as XmlElement;
                if (shape == null) continue;
                string name = shape.GetAttribute("id");
                if (name.Length == 0) continue;
                if (PictureSeeThrough(pkg, part, img.GetAttribute("id", R))) seeThrough.Add(name); else solid.Add(name);
            }
        }

        // PNG with an alpha channel or a transparent color, GIF with a transparent color, and any picture type
        // that can't be checked (drawings such as EMF and WMF usually have clear backgrounds) count as see-through.
        static bool PictureSeeThrough(Package pkg, string part, string relId)
        {
            XmlElement rel = pkg.FindRel(part, relId);
            if (rel == null || rel.GetAttribute("TargetMode") == "External") return true;
            string target = Package.Resolve(part, rel.GetAttribute("Target"));
            if (!pkg.Has(target)) return true;
            byte[] b = pkg.Data[target];
            if (b.Length > 3 && b[0] == 0xFF && b[1] == 0xD8) return false;
            if (b.Length > 26 && b[0] == 0x89 && b[1] == 0x50)
            {
                if (b[25] == 4 || b[25] == 6) return true;
                int pos = 8;
                while (pos + 8 <= b.Length)
                {
                    long length = U32(b, pos, false);
                    string type = Encoding.ASCII.GetString(b, pos + 4, 4);
                    if (type == "tRNS") return true;
                    if (type == "IDAT" || type == "IEND") return false;
                    pos += (int)(12 + length);
                }
                return false;
            }
            if (b.Length > 6 && b[0] == 'G' && b[1] == 'I' && b[2] == 'F')
            {
                for (int i = 0; i + 3 < b.Length; i++)
                    if (b[i] == 0x21 && b[i + 1] == 0xF9 && b[i + 2] == 0x04 && (b[i + 3] & 1) == 1) return true;
                return false;
            }
            if (b.Length > 30 && b[0] == 'B' && b[1] == 'M') return b[28] == 32;
            return true;
        }

        // ---- Word pass -------------------------------------------------------------------------------------------

        // Blanks the marked runs, then text covered by a solid picture, with spaces stretched to the same width.
        static void WordPass(dynamic doc, HashSet<string> solid, int marks, ScrubStats st)
        {
            try { doc.ActiveWindow.View.Type = 3; } catch { }
            doc.Repaginate();

            List<string> names = new List<string>();
            dynamic bookmarks = doc.Bookmarks;
            try { bookmarks.ShowHidden = true; } catch { }
            int count = bookmarks.Count;
            for (int i = 1; i <= count; i++)
            {
                string n = bookmarks.Item(i).Name;
                if (n.StartsWith(MARK)) names.Add(n);
            }
            st.LeftIn += Math.Max(0, marks - names.Count);
            foreach (string n in names)
            {
                dynamic bm = bookmarks.Item(n);
                int start = bm.Range.Start, end = bm.Range.End;
                bm.Delete();
                BlankWords(doc, start, end, n[MARK.Length], st);
            }

            if (solid.Count > 0) CoveredText(doc, solid, st);
        }

        static void Count(ScrubStats st, char kind)
        {
            if (kind == 'C') st.Colored++;
            else if (kind == 'T') st.Tiny++;
            else if (kind == 'S') st.Squeezed++;
            else st.Covered++;
        }

        static List<int[]> WordSpans(dynamic doc, int start, int end)
        {
            List<int[]> spans = new List<int[]>();
            dynamic words = doc.Range(start, end).Words;
            int count = words.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic w = words.Item(i);
                int a = Math.Max((int)w.Start, start), b = Math.Min((int)w.End, end);
                if (b <= a) continue;
                string text = doc.Range(a, b).Text ?? "";
                int lead = 0, trail = 0;
                while (lead < text.Length && Blank(text[lead])) lead++;
                while (trail < text.Length - lead && Blank(text[text.Length - 1 - trail])) trail++;
                a += lead;
                b -= trail;
                if (b <= a) continue;
                bool plain = true;
                foreach (char c in text) if (c < 0x20 && !Blank(c)) plain = false;
                if (plain) spans.Add(new int[] { a, b });
            }
            return spans;
        }

        static bool Blank(char c)
        {
            return c == ' ' || c == '\t' || c == '\r' || c == '\n' || c == '\a' || c == '\v' || c == '\f' || c == '\u00A0';
        }

        static void BlankWords(dynamic doc, int start, int end, char kind, ScrubStats st)
        {
            foreach (int[] span in WordSpans(doc, start, end))
            {
                if (ReplaceExact(doc, span[0], span[1])) Count(st, kind);
                else st.LeftIn++;
            }
        }

        static double PosX(dynamic doc, int at)
        {
            return Convert.ToDouble((object)doc.Range(at, at).Information(5), CultureInfo.InvariantCulture);
        }

        static double PosY(dynamic doc, int at)
        {
            return Convert.ToDouble((object)doc.Range(at, at).Information(6), CultureInfo.InvariantCulture);
        }

        // Swaps the characters for spaces, then sets character spacing so the spaces take up the old width.
        // Returns false and changes nothing when the text can't be measured on one line.
        static bool ReplaceExact(dynamic doc, int a, int b)
        {
            double x1 = PosX(doc, a), x2 = PosX(doc, b), y1 = PosY(doc, a), y2 = PosY(doc, b);
            if (x1 < 0 || x2 < 0 || y1 < 0 || Math.Abs(y1 - y2) > 0.5 || x2 <= x1) return false;
            double target = x2 - x1;
            int n = b - a;
            dynamic r = doc.Range(a, b);
            r.Text = new string(' ', n);
            r = doc.Range(a, a + n);
            double spacing = 0;
            r.Font.Spacing = 0f;
            for (int pass = 0; pass < 4; pass++)
            {
                double now = PosX(doc, a + n) - PosX(doc, a);
                double diff = target - now;
                if (Math.Abs(diff) < 0.1) break;
                spacing += diff / n;
                spacing = Math.Max(-1584, Math.Min(1584, Math.Round(spacing * 20) / 20));
                r.Font.Spacing = (float)spacing;
            }
            return true;
        }

        // Text in the main body that sits completely inside a solid picture set "in front of text".
        static void CoveredText(dynamic doc, HashSet<string> solid, ScrubStats st)
        {
            List<double[]> boxes = new List<double[]>();
            dynamic shapes = doc.Shapes;
            int count = shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                try
                {
                    dynamic s = shapes.Item(i);
                    int type = s.Type;
                    if (type != 13 && type != 11) continue;
                    if (!solid.Contains((string)s.Name)) continue;
                    if ((int)s.WrapFormat.Type != 3) continue;
                    if ((int)s.Visible == 0) continue;
                    if (Math.Abs(Convert.ToDouble((object)s.Rotation)) > 0.01) continue;
                    double[] box = ShapeBox(doc, s);
                    if (box != null) boxes.Add(box);
                }
                catch
                {
                }
            }
            if (boxes.Count == 0) return;

            int pages = doc.ComputeStatistics(2);
            HashSet<string> done = new HashSet<string>();
            foreach (double[] box in boxes)
            {
                int page = (int)box[0];
                int start = doc.GoTo(1, 1, page).Start;
                int end = page < pages ? (int)doc.GoTo(1, 1, page + 1).Start : (int)doc.Content.End;
                foreach (int[] span in WordSpans(doc, start, end))
                {
                    string key = span[0] + ":" + span[1];
                    if (done.Contains(key)) continue;
                    double x1 = PosX(doc, span[0]), x2 = PosX(doc, span[1]), y = PosY(doc, span[0]);
                    if (x1 < 0 || y < 0) continue;
                    double size = Convert.ToDouble((object)doc.Range(span[0], span[1]).Font.Size);
                    if (size <= 0 || size > 1000) size = 12;
                    if (x1 >= box[1] - 0.5 && x2 <= box[3] + 0.5 && y >= box[2] - 0.5 && y + size <= box[4] + 0.5)
                    {
                        done.Add(key);
                        if (ReplaceExact(doc, span[0], span[1])) Count(st, 'P');
                        else st.LeftIn++;
                    }
                }
            }
        }

        // The picture's page and its box on that page in points: { page, left, top, right, bottom }.
        // Returns null for a position Word only works out at layout time, so nothing is removed on a guess.
        static double[] ShapeBox(dynamic doc, dynamic s)
        {
            dynamic anchor = s.Anchor;
            int page = anchor.Information(3);
            dynamic setup = anchor.Sections.Item(1).PageSetup;
            double pw = setup.PageWidth, ph = setup.PageHeight;
            double lm = setup.LeftMargin, rm = setup.RightMargin, tm = setup.TopMargin, bm = setup.BottomMargin;
            double w = s.Width, h = s.Height;

            double fx, fw;
            switch ((int)s.RelativeHorizontalPosition)
            {
                case 1: fx = 0; fw = pw; break;
                case 0: case 2: fx = lm; fw = pw - lm - rm; break;
                case 4: fx = 0; fw = lm; break;
                case 5: fx = pw - rm; fw = rm; break;
                case 3: fx = PosX(doc, (int)anchor.Start); fw = 0; break;
                default: return null;
            }
            double fy, fh;
            switch ((int)s.RelativeVerticalPosition)
            {
                case 1: fy = 0; fh = ph; break;
                case 0: fy = tm; fh = ph - tm - bm; break;
                case 4: fy = 0; fh = tm; break;
                case 5: fy = ph - bm; fh = bm; break;
                case 2: fy = PosY(doc, (int)anchor.Paragraphs.Item(1).Range.Start); fh = 0; break;
                case 3: fy = PosY(doc, (int)anchor.Start); fh = 0; break;
                default: return null;
            }
            double left = s.Left, top = s.Top;
            double x, y;
            if (!Place(left, fx, fw, w, -999998, -999995, -999996, out x)) return null;
            if (!Place(top, fy, fh, h, -999999, -999995, -999997, out y)) return null;
            return new double[] { page, x, y, x + w, y + h };
        }

        static bool Place(double value, double frame, double size, double extent, int near, int center, int far, out double at)
        {
            at = 0;
            int code = (int)Math.Round(value);
            if (code == near) { at = frame; return true; }
            if (code == center) { at = frame + (size - extent) / 2; return true; }
            if (code == far) { at = frame + size - extent; return true; }
            if (code <= -999990) return false;
            at = frame + value;
            return true;
        }

        // ---- RTF -------------------------------------------------------------------------------------------------

        // Word's RTF save still carries its info block (author, dates, editing time), revision IDs and the
        // revision author table. These are removed; everything else is copied byte for byte.
        static byte[] CleanRtf(byte[] input)
        {
            string s = Encoding.GetEncoding(28591).GetString(input);
            StringBuilder sb = new StringBuilder(s.Length);
            string[] groups = { "{\\info", "{\\*\\rsidtbl", "{\\*\\revtbl", "{\\*\\userprops", "{\\*\\template" };
            int i = 0;
            while (i < s.Length)
            {
                char c = s[i];
                if (c == '{')
                {
                    bool drop = false;
                    foreach (string g in groups)
                        if (string.CompareOrdinal(s, i, g, 0, g.Length) == 0 &&
                            (i + g.Length >= s.Length || !char.IsLetter(s[i + g.Length]))) drop = true;
                    if (drop) { i = SkipGroup(s, i); continue; }
                    sb.Append(c);
                    i++;
                    continue;
                }
                if (c == '\\' && i + 1 < s.Length && char.IsLetter(s[i + 1]))
                {
                    int j = i + 1;
                    while (j < s.Length && char.IsLetter(s[j])) j++;
                    string word = s.Substring(i + 1, j - i - 1);
                    int k = j;
                    if (k < s.Length && s[k] == '-') k++;
                    while (k < s.Length && char.IsDigit(s[k])) k++;
                    string param = s.Substring(j, k - j);
                    if (k < s.Length && s[k] == ' ') k++;
                    if (word.EndsWith("rsid") || word == "rsidroot") { i = k; continue; }
                    sb.Append(s, i, k - i);
                    if (word == "bin")
                    {
                        int len;
                        if (int.TryParse(param, out len) && len > 0 && k + len <= s.Length) { sb.Append(s, k, len); k += len; }
                    }
                    i = k;
                    continue;
                }
                if (c == '\\' && i + 1 < s.Length)
                {
                    sb.Append(s, i, 2);
                    i += 2;
                    continue;
                }
                sb.Append(c);
                i++;
            }
            return Encoding.GetEncoding(28591).GetBytes(sb.ToString());
        }

        // Returns the position just past the group that opens at i, honoring escapes and binary data.
        static int SkipGroup(string s, int i)
        {
            int depth = 0;
            while (i < s.Length)
            {
                char c = s[i];
                if (c == '\\' && i + 1 < s.Length)
                {
                    if (char.IsLetter(s[i + 1]))
                    {
                        int j = i + 1;
                        while (j < s.Length && char.IsLetter(s[j])) j++;
                        string word = s.Substring(i + 1, j - i - 1);
                        int k = j;
                        if (k < s.Length && s[k] == '-') k++;
                        while (k < s.Length && char.IsDigit(s[k])) k++;
                        int len;
                        if (word == "bin" && int.TryParse(s.Substring(j, k - j), out len))
                        {
                            if (k < s.Length && s[k] == ' ') k++;
                            k += len;
                        }
                        i = k;
                        continue;
                    }
                    i += 2;
                    continue;
                }
                if (c == '{') depth++;
                else if (c == '}')
                {
                    depth--;
                    if (depth == 0) return i + 1;
                }
                i++;
            }
            return s.Length;
        }

        // ---- XML helpers -----------------------------------------------------------------------------------------

        static bool IsW(XmlNode n, string local)
        {
            return n != null && n.NodeType == XmlNodeType.Element && n.NamespaceURI == W && n.LocalName == local;
        }

        static List<XmlElement> Snap(XmlDocument doc, string ns, string local)
        {
            List<XmlElement> list = new List<XmlElement>();
            foreach (XmlNode n in doc.GetElementsByTagName(local, ns))
            {
                XmlElement e = n as XmlElement;
                if (e != null) list.Add(e);
            }
            return list;
        }

        static List<XmlElement> Children(XmlElement parent, string ns, string local)
        {
            List<XmlElement> list = new List<XmlElement>();
            foreach (XmlNode n in parent.ChildNodes)
            {
                XmlElement e = n as XmlElement;
                if (e != null && e.NamespaceURI == ns && e.LocalName == local) list.Add(e);
            }
            return list;
        }

        static int RemoveElements(XmlDocument doc, string ns, string local)
        {
            int count = 0;
            foreach (XmlElement e in Snap(doc, ns, local))
            {
                if (!Attached(e)) continue;
                e.ParentNode.RemoveChild(e);
                count++;
            }
            return count;
        }

        static int RemoveAttributes(XmlDocument doc, string ns, string local)
        {
            int count = 0;
            foreach (XmlElement e in Snap(doc, "*", "*"))
            {
                if (e.GetAttributeNode(local, ns) == null) continue;
                e.RemoveAttribute(local, ns);
                count++;
            }
            return count;
        }

        static XmlElement NextElement(XmlNode n)
        {
            for (XmlNode s = n.NextSibling; s != null; s = s.NextSibling)
                if (s.NodeType == XmlNodeType.Element) return (XmlElement)s;
            return null;
        }

        static void Unwrap(XmlElement e)
        {
            XmlNode parent = e.ParentNode;
            while (e.FirstChild != null) parent.InsertBefore(e.FirstChild, e);
            parent.RemoveChild(e);
        }

        static bool Attached(XmlNode n)
        {
            for (XmlNode p = n; p != null; p = p.ParentNode)
                if (p.NodeType == XmlNodeType.Document) return true;
            return false;
        }
    }
}
###END:WordScrub.cs###
