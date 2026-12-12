using System;
using System.Diagnostics;
using System.Security.Principal;
using Microsoft.Win32;

namespace OfficeChannels
{
    // Cloud Update takes precedence over the ordinary local branch. Only handle a
    // matching pair on Microsoft's CDN, never replace an arbitrary update source.
    internal sealed class CloudChannel
    {
        internal readonly string Branch, Feed;
        internal readonly bool Supported;
        readonly string originalBranch, originalPath, prefix;

        CloudChannel(RegistryKey key)
        {
            originalBranch = key.GetValue("updatebranch") as string;
            originalPath = key.GetValue("updatepath") as string;
            Branch = Channel.Normalize(originalBranch ?? "");
            Feed = Channel.FromFeed(originalPath ?? "");
            if (!Channel.IsTarget(Branch) || Feed != Branch) return;
            prefix = originalPath.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                ? "https://officecdn.microsoft.com/pr/" : "http://officecdn.microsoft.com/pr/";
            Supported = String.Equals(originalPath, PathFor(Branch), StringComparison.OrdinalIgnoreCase)
                && key.GetValueKind("updatepath") == RegistryValueKind.String
                && key.GetValueKind("updatebranch") == RegistryValueKind.String
                && Office.On(Office.Value(key, "ignoregpo"))
                && Office.On(Office.Value(key, "enableautomaticupdates"))
                && Office.Off(Office.Value(key, "officemgmtcom"))
                && !Office.HasAny(key, "updatechannel", "updatetargetversion", "targetversion", "updatetoversion", "updateurl");
        }

        internal static CloudChannel Read(RegistryKey key)
        {
            // Microsoft can leave the previous values behind when offboarding a device.
            if (key == null || key.ValueCount == 0 || Office.Off(Office.Value(key, "ignoregpo"))) return null;
            return new CloudChannel(key);
        }

        string PathFor(string target)
        {
            if (!Channel.IsTarget(target)) throw new ArgumentOutOfRangeException("target");
            return prefix + (target == Channel.Beta ? Channel.BetaId : Channel.CurrentId);
        }

        internal bool Change(RegistryKey key, string target)
        {
            if (!Supported || !Channel.IsTarget(target) || target == Branch) return false;
            var current = Read(key);
            if (current == null || !current.Supported || current.originalBranch != originalBranch
                || current.originalPath != originalPath) return false;

            string path = PathFor(target);
            // Write the higher-priority path last. On failure only undo our own values.
            bool committed = false;
            try {
                key.SetValue("updatebranch", target, RegistryValueKind.String);
                key.SetValue("updatepath", path, RegistryValueKind.String);
                var saved = Read(key);
                committed = saved != null && saved.Supported && saved.Branch == target;
                return committed;
            } finally {
                if (!committed) {
                    if (Office.Value(key, "updatepath") == path)
                        key.SetValue("updatepath", originalPath, RegistryValueKind.String);
                    if (Office.Value(key, "updatebranch") == target)
                        key.SetValue("updatebranch", originalBranch, RegistryValueKind.String);
                }
            }
        }

        internal static int Request(string target)
        {
            if (!Channel.IsTarget(target)) throw new ArgumentOutOfRangeException("target");
            var args = new ProcessStartInfo(System.Windows.Forms.Application.ExecutablePath, "--cloud-channel " + target) {
                UseShellExecute = true, Verb = "runas", WorkingDirectory = Environment.SystemDirectory
            };
            using (var writer = Process.Start(args)) {
                writer.WaitForExit();
                return writer.ExitCode;
            }
        }

        // The elevated instance accepts no path, arbitrary URL or registry value.
        // Recheck everything after UAC, then exit. Only the parent starts the updater.
        internal static int ApplyElevated(string target)
        {
            try {
                if (!Channel.IsTarget(target) ||
                    !new WindowsPrincipal(WindowsIdentity.GetCurrent()).IsInRole(WindowsBuiltInRole.Administrator)) return 1;
                OfficeState state = Office.Read();
                if (state.Cloud == null || !state.CanSwitch(target)) return 2;
                using (var native = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, Office.Native))
                using (var key = native.OpenSubKey(Office.Cloud, true))
                    return state.Cloud.Change(key, target) ? 0 : 3;
            } catch (Exception) { return 4; }
        }
    }
}
