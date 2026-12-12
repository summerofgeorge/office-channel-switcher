using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace OfficeChannels
{
    internal static class Channel
    {
        internal const string Current = "Current", Beta = "BetaChannel";
        internal const string CurrentId = "492350f6-3a01-4f97-b9c0-c7c6ddf67d60";
        internal const string BetaId = "5440fd1f-7ecb-4221-8110-145efaa6372f";
        internal static bool IsTarget(string value) { return value == Current || value == Beta; }
        internal static string Normalize(string value)
        {
            if (Current.Equals(value, StringComparison.OrdinalIgnoreCase)) return Current;
            if (Beta.Equals(value, StringComparison.OrdinalIgnoreCase)) return Beta;
            return value;
        }
        internal static string Label(string value)
        {
            if (value == Current) return "Current Channel";
            if (value == Beta) return "Beta Channel";
            return String.IsNullOrEmpty(value) ? "Unknown" : value;
        }
        internal static string FromId(string value)
        {
            switch (value.Trim().ToLowerInvariant()) {
                case CurrentId: return Current;
                case BetaId: return Beta;
                case "64256afe-f5d9-4f86-8936-8840a6a4f5be": return "Current Channel (Preview)";
                case "55336b82-a18d-4dd6-b5f6-9e5095c314a6": return "Monthly Enterprise Channel";
                case "7ffbc6bf-bc32-4f92-8982-f9dd17fd3114": return "Semi-Annual Enterprise Channel";
                default: return "";
            }
        }
        internal static string FromFeed(string url)
        {
            Uri feed;
            if (!Uri.TryCreate(url, UriKind.Absolute, out feed) ||
                (feed.Scheme != "https" && feed.Scheme != "http") ||
                !feed.Host.Equals("officecdn.microsoft.com", StringComparison.OrdinalIgnoreCase)) return "";
            string[] parts = feed.AbsolutePath.Trim('/').Split('/');
            return parts.Length == 2 && parts[0].Equals("pr", StringComparison.OrdinalIgnoreCase)
                ? FromId(parts[1]) : "";
        }
    }

    internal class OfficeState
    {
        internal string Products = "", Platform = "", Build = "", Audience = "", Feed = "", Branch = "";
        internal string Block = "";
        internal bool Changing;
        internal CloudChannel Cloud;
        internal bool Pending {
            get { return Changing || (Target != "" && Target != Audience) || (Feed != "" && Feed != Audience); }
        }
        internal bool CanSwitch(string target)
        {
            return Channel.IsTarget(target) && Channel.IsTarget(Audience) && Block == "" &&
                !Pending && Audience != target;
        }
        internal string Target {
            get { return Cloud != null ? Cloud.Branch : Branch != "" ? Branch : Feed; }
        }
        internal string Guidance {
            get {
                if (Block != "") return Block;
                if (Pending) return "Office is switching channels. Let the update finish, then reopen Excel. Use Check for updates to reopen the updater if needed.";
                if (Cloud != null) return "Cloud Update is active. Only switch if you manage Office updates. The next sync may restore the assigned channel.";
                return "Save your work before switching. To confirm the result in Excel, open File > Account and look under About Excel.";
            }
        }
    }

    internal static class Office
    {
        internal const string Config = @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration";
        internal const string Policy = @"SOFTWARE\Policies\Microsoft\Office\16.0\Common\OfficeUpdate";
        internal const string Cloud = @"SOFTWARE\Policies\Microsoft\Cloud\Office\16.0\Common\OfficeUpdate";
        internal static readonly RegistryView Native = Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;

        internal static string Value(RegistryKey key, string name)
        {
            return key == null ? "" : Convert.ToString(key.GetValue(name, "")).Trim();
        }
        internal static bool On(string value) { return value == "1" || value.Equals("true", StringComparison.OrdinalIgnoreCase); }
        internal static bool Off(string value) { return value == "0" || value.Equals("false", StringComparison.OrdinalIgnoreCase); }
        internal static bool HasAny(RegistryKey key, params string[] names) { return names.Any(n => Value(key, n) != ""); }

        [DllImport("netapi32.dll", CharSet = CharSet.Unicode)]
        static extern int NetGetJoinInformation(string server, out IntPtr name, out int status);
        [DllImport("netapi32.dll")]
        static extern int NetApiBufferFree(IntPtr buffer);
        static bool DomainJoined()
        {
            IntPtr buffer;
            int status;
            int error = NetGetJoinInformation(null, out buffer, out status);
            try {
                if (error != 0) throw new Win32Exception(error);
                return status == 3;
            } finally { if (buffer != IntPtr.Zero) NetApiBufferFree(buffer); }
        }

        static bool GroupPolicySetsBranch()
        {
            string file = Path.Combine(Environment.SystemDirectory, @"GroupPolicy\Machine\Registry.pol");
            try {
                string records = Encoding.Unicode.GetString(File.ReadAllBytes(file)).Replace("\0", "");
                return records.IndexOf(Policy + ";updatebranch;", StringComparison.OrdinalIgnoreCase) >= 0;
            } catch (FileNotFoundException) { return false; }
              catch (DirectoryNotFoundException) { return false; }
        }

        static readonly string[] Suites = { "O365BusinessRetail", "O365ProPlusRetail",
            "O365BusinessEEANoTeamsRetail", "O365ProPlusEEANoTeamsRetail" };
        static readonly string[] Companions = { "OneNoteFreeRetail", "VisioProRetail", "ProjectProRetail",
            "AccessRuntimeRetail", "LanguagePack", "ProofingTools" };
        internal static bool SupportedProducts(string products)
        {
            string[] ids = products.Split(new char[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Trim()).ToArray();
            var cmp = StringComparer.OrdinalIgnoreCase;
            return ids.Intersect(Suites, cmp).Any() && ids.All(x => Suites.Contains(x, cmp) || Companions.Contains(x, cmp));
        }

        internal static OfficeState Read()
        {
            var state = new OfficeState();
            try {
                using (var native = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, Native))
                using (var x86 = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry32))
                using (var config = native.OpenSubKey(Config) ?? x86.OpenSubKey(Config))
                using (var policy = native.OpenSubKey(Policy))
                using (var cloud = native.OpenSubKey(Cloud)) {
                    state.Products = Value(config, "ProductReleaseIds");
                    state.Platform = Value(config, "Platform");
                    state.Build = Value(config, "VersionToReport");
                    state.Audience = Channel.FromId(Value(config, "AudienceId"));
                    string feedUrl = Value(config, "UpdateChannel");
                    state.Feed = Channel.FromFeed(feedUrl);
                    state.Branch = Channel.Normalize(Value(policy, "updatebranch"));
                    state.Cloud = CloudChannel.Read(cloud);
                    state.Changing = On(Value(config, "UpdateChannelChanged"));
                    if (config == null || !SupportedProducts(state.Products))
                        state.Block = "This tool needs Microsoft 365 Apps for business or enterprise on Windows. Check your edition under File > Account.";
                    else if (!Channel.IsTarget(state.Audience) || state.Build == "" ||
                        (feedUrl != "" && !Channel.IsTarget(state.Feed)))
                        state.Block = "This Office installation uses another or unrecognized channel. Check File > Account for its channel and update source.";
                    else if (state.Branch != "" && !Channel.IsTarget(state.Branch))
                        state.Block = "An existing policy selects a different update channel. Check with the person who manages Office updates.";
                    else if (state.Cloud != null && (!state.Cloud.Supported || state.Branch != "" || HasAny(config, "UpdateUrl")))
                        state.Block = "Cloud Update has an unfamiliar feed or a conflicting policy. Check Setup details and contact your Office administrator.";
                    else if (HasAny(policy, "updatepath", "updatetargetversion", "targetversion", "updatechannel") ||
                        On(Value(policy, "officemgmtcom")) || On(Value(config, "OfficeMgmtCOM")) ||
                        HasAny(config, "UpdatePath", "UpdateToVersion") ||
                        (Value(config, "UpdateUrl") != "" && !Channel.IsTarget(Channel.FromFeed(Value(config, "UpdateUrl")))))
                        state.Block = "Office has a managed update source or a fixed version. Use the existing update manager for this PC.";
                    else if (Off(Value(policy, "enableautomaticupdates")) || Off(Value(config, "UpdatesEnabled")) ||
                        Off(Value(config, "UpdatesEnabledByPolicy")))
                        state.Block = "Automatic Office updates are disabled. Check Update Options in Excel or ask the PC administrator.";
                    else {
                        using (var mdm = native.OpenSubKey(@"SOFTWARE\Microsoft\Provisioning\OMADM\Accounts"))
                        using (var service = native.OpenSubKey(@"SYSTEM\CurrentControlSet\Services\ClickToRunSvc")) {
                            if (DomainJoined() || (mdm != null && mdm.SubKeyCount > 0) || GroupPolicySetsBranch())
                                state.Block = "Windows reports device management or an Office channel Group Policy. Use your organization's update process.";
                            else if (service == null || Value(service, "Start") == "4")
                                state.Block = "The Office Click-to-Run service is unavailable. Repair Microsoft 365 Apps before switching.";
                        }
                    }
                }
            } catch (Exception ex) { state.Block = "Windows could not verify the Office settings. " + ex.Message; }
            return state;
        }

        internal static string RegistryArguments(string target)
        {
            if (!Channel.IsTarget(target)) throw new ArgumentOutOfRangeException("target");
            return "add \"HKLM\\" + Policy + "\" /v updatebranch /t REG_SZ /d " + target + " /f /reg:" +
                (Environment.Is64BitOperatingSystem ? "64" : "32");
        }
        internal static int WriteBranch(string target)
        {
            var args = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "reg.exe"), RegistryArguments(target));
            args.UseShellExecute = true;
            args.Verb = "runas";
            args.WindowStyle = ProcessWindowStyle.Hidden;
            args.WorkingDirectory = Environment.SystemDirectory;
            using (var writer = Process.Start(args)) { writer.WaitForExit(); return writer.ExitCode; }
        }
        internal static bool CheckForUpdates()
        {
            var folders = new[] { Environment.SpecialFolder.CommonProgramFiles, Environment.SpecialFolder.CommonProgramFilesX86 };
            foreach (var folder in folders) {
                string root = Environment.GetFolderPath(folder);
                if (String.IsNullOrEmpty(root)) continue;
                string exe = Path.Combine(root, @"Microsoft Shared\ClickToRun\OfficeC2RClient.exe");
                if (!File.Exists(exe)) continue;
                var args = new ProcessStartInfo(exe, "/update user displaylevel=true forceappshutdown=false");
                args.UseShellExecute = false;
                args.WorkingDirectory = Path.GetDirectoryName(exe);
                using (var updater = Process.Start(args)) { return updater != null; }
            }
            return false;
        }

        internal static string Apply(string target, bool cloudRequest, Func<OfficeState> read, Func<string, int> write, Func<bool> check)
        {
            OfficeState before = read();
            if (!before.CanSwitch(target) || cloudRequest != (before.Cloud != null))
                return before.Block != "" ? before.Block : "Office settings changed. Review the channel shown before switching.";
            int result = write(target);
            if (result != 0) return "Windows did not confirm the channel request. Check Setup details and your administrator permissions. Code " + result;
            OfficeState after = read();
            if (cloudRequest != (after.Cloud != null) || (cloudRequest ? !after.Cloud.Supported || after.Cloud.Branch != target : after.Branch != target))
                return "Windows could not verify the requested channel. Check your Office update policies.";
            if (after.Block != "") return "Channel request saved. " + after.Block;
            bool started;
            try { started = check(); } catch (Exception) { started = false; }
            return Channel.Label(target) + " requested. " + (started ?
                "Follow Microsoft's update window. After it finishes, reopen Excel and confirm the channel under File > Account." :
                "Start the update in Excel under File > Account > Update Options > Update Now.");
        }
    }
}
