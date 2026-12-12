using System;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OfficeChannels
{
    // The only registry writes are to a new disposable key in the current user's hive.
    // No approvals, real Office changes, downloads or updater launches in this suite.
    internal static class Tests
    {
        static int passed;
        static void Check(bool value, string name)
        {
            if (!value) throw new Exception(name);
            Console.WriteLine("PASS " + name);
            passed++;
        }

        static OfficeState State(string installed, RegistryKey key)
        {
            return new OfficeState { Audience = installed, Feed = installed, Cloud = CloudChannel.Read(key) };
        }

        static void Run(RegistryKey key)
        {
            const string prefix = "http://officecdn.microsoft.com/pr/";
            const string current = Channel.Current, beta = Channel.Beta;
            Check(Office.SupportedProducts("OneNoteFreeRetail,O365BusinessRetail"), "Business with OneNote");
            Check(!Office.SupportedProducts("OneNoteFreeRetail"), "No supported suite");
            Check(CloudChannel.Read(key) == null && CloudChannel.Read(null) == null, "Missing or empty policy");
            var local = State(current, key);
            int updates = 0;
            Func<bool> update = delegate { ++updates; return true; };
            Office.Apply(beta, false, () => local, t => { local.Branch = t; return 0; }, update);
            Check(updates == 1 && local.Pending && !local.CanSwitch(beta), "Local switch and pending protection");
            updates = 0;
            key.SetValue("ignoregpo", 1);
            key.SetValue("enableautomaticupdates", 1);
            key.SetValue("officemgmtcom", 0);
            key.SetValue("updatedeadline", "3");
            key.SetValue("updatebranch", current);
            key.SetValue("updatepath", prefix + Channel.CurrentId);
            var first = State(current, key);
            Check(first.Cloud.Supported && first.Target == current && first.CanSwitch(beta), "Matching cloud profile");
            Check(!first.CanSwitch(current) && !first.CanSwitch("Other"), "Reject current and unknown targets");
            Check(!first.Cloud.Change(key, "Other"), "Writer rejects arbitrary values");
            Check(SwitcherWindow.Confirmation(beta,true).Contains("Cloud Update") &&
                SwitcherWindow.Confirmation(current,false).Contains("Registry Console Tool"), "Confirmation matches write method");
            Office.Apply(beta, true, () => first, t => 1, update);
            Check(updates == 0 && CloudChannel.Read(key).Branch == current, "Canceled write leaves Office alone");
            Office.Apply(beta, true, () => first, t => 0, update);
            Check(updates == 0, "No updater until the write is verified");
            Office.Apply(beta, false, () => first, t => { throw new Exception("Wrong writer"); }, update);
            Check(updates == 0, "Reject a change of control after confirmation");
            Office.Apply(beta, true, () => State(current, key), t => first.Cloud.Change(key, t) ? 0 : 1, update);
            var pending = State(current, key);
            Check(updates == 1 && pending.Target == beta && pending.Pending && !pending.CanSwitch(current)
                && !pending.CanSwitch(beta), "Current to Beta writes both values and starts one update");
            Check(!first.Cloud.Change(key, beta), "A stale request cannot overwrite a new target");
            var installed = State(beta, key);
            Check(installed.CanSwitch(current) && !installed.CanSwitch(beta), "Beta to Current is available");
            using (var window = new SwitcherWindow()) {
                window.Display(installed);
                Check(window.Current.Enabled && !window.Beta.Enabled && window.Check.Enabled && window.Details.Enabled &&
                    window.Requested.Text.Contains("Cloud Update target: Beta Channel"), "Beta window controls");
                window.Display(first);
                Check(window.Beta.Enabled && !window.Current.Enabled && window.Check.Enabled, "Current window controls");
                window.Display(pending);
                Check(!window.Beta.Enabled && !window.Current.Enabled && window.Check.Enabled, "Pending window controls");
                installed.Block = "Other management";
                window.Display(installed);
                Check(!window.Beta.Enabled && !window.Current.Enabled && !window.Check.Enabled && window.Details.Enabled,
                    "Other restrictions still apply");
                installed.Block = "";
            }
            installed.Changing = true;
            Check(!installed.CanSwitch(current), "Office is already changing channels");
            installed.Changing = false;
            Office.Apply(current, true, () => State(beta, key), t => installed.Cloud.Change(key, t) ? 0 : 1, update);
            Check(updates == 2 && (string)key.GetValue("updatepath") == prefix + Channel.CurrentId &&
                (string)key.GetValue("updatebranch") == current, "Beta to Current restores both settings");
            Check((int)key.GetValue("enableautomaticupdates") == 1 && (int)key.GetValue("ignoregpo") == 1 &&
                (string)key.GetValue("updatedeadline") == "3" && key.ValueCount == 6, "Other policy values preserved");
            foreach (string url in new [] { prefix + Channel.BetaId, prefix + Channel.CurrentId + "?extra",
                "https://example.invalid/pr/" + Channel.CurrentId, "" }) {
                key.SetValue("updatepath", url);
                var conflict = CloudChannel.Read(key);
                Check(!conflict.Supported && !conflict.Change(key, beta), "Refuse conflicting or unverified feed");
            }
            key.SetValue("updatepath", "https://officecdn.microsoft.com/pr/" + Channel.CurrentId);
            Check(CloudChannel.Read(key).Change(key, beta) &&
                (string)key.GetValue("updatepath") == "https://officecdn.microsoft.com/pr/" + Channel.BetaId, "Preserve HTTPS");
            key.SetValue("enableautomaticupdates", 0);
            Check(!CloudChannel.Read(key).Supported, "Disabled updates");
            key.SetValue("enableautomaticupdates", 1);
            key.SetValue("targetversion", "16.0.12345.12345");
            Check(!CloudChannel.Read(key).Supported, "Version pin");
            key.DeleteValue("targetversion");
            key.DeleteValue("ignoregpo");
            Check(!CloudChannel.Read(key).Supported, "Ambiguous cloud status");
            key.SetValue("ignoregpo", 0);
            Check(CloudChannel.Read(key) == null, "Ignore inactive cloud settings after offboarding");
        }

        [STAThread] static int Main()
        {
            string path = @"Software\OfficeChannelSwitcher.Tests\" + Guid.NewGuid().ToString("N");
            try {
                Application.EnableVisualStyles();
                using (var key = Registry.CurrentUser.CreateSubKey(path)) Run(key);
                Console.WriteLine("{0} tests passed", passed);
                return 0;
            } catch (Exception e) {
                Console.Error.WriteLine(e);
                return 1;
            } finally { Registry.CurrentUser.DeleteSubKey(path, false); }
        }
    }
}
