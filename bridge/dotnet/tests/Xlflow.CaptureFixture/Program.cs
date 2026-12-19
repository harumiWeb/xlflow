using System.Diagnostics;
using System.Reflection;
using Xlflow.ExcelBridge.Services;
using Xlflow.ExcelBridge.Workers;

// Controlled non-COM subprocess fixtures; never selected by production flags.
if (args[0] == "typedb-lease")
{
    try
    {
        using var lease = TypeDbDestinationLease.Common(args[1], CancellationToken.None);
        Console.WriteLine("ready:" + lease.Key);
        Console.Out.Flush();
        _ = Console.ReadLine();
        return 0;
    }
    catch (IOException ex) { Console.WriteLine("rejected:" + ex.Message); return 41; }
}
if (args[0] == "owned") { Thread.Sleep(Timeout.Infinite); return 0; }
if (args[0] == "stdin-hang") { Phase(args); Thread.Sleep(Timeout.Infinite); return 0; }
if (args[0] == "authority-supervisor")
{
    using var owner = CaptureOwnedProcess.Start(Self("owned"));
    CaptureOwnedProcess? worker = null;
    var exit = 30;
    try
    {
        if (args.Length > 2 && args[2] == "force-authority-hang")
        {
            var startToken = owner.Identity.StartTicks.ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (OperatingSystem.IsLinux())
            { var stat = File.ReadAllText($"/proc/{owner.Identity.Pid}/stat"); startToken = stat[(stat.LastIndexOf(')') + 2)..].Split(' ')[19]; }
            Console.WriteLine(System.Text.Json.JsonSerializer.Serialize(new { Identity = owner.Identity, StartToken = startToken }));
            Console.Out.Flush(); Thread.Sleep(Timeout.Infinite);
        }
        var authorityIdentity = owner.Identity;
        if (args.Length > 1 && int.TryParse(args[1], out var otherPid))
        {
            using var other = Process.GetProcessById(otherPid);
            authorityIdentity = new(other.Id, other.StartTime.ToUniversalTime().Ticks, other.MainModule!.FileName);
        }
        worker = CaptureOwnedProcess.Start(Self("authority-worker"));
        using var input = worker.Process.StandardInput;
        using var output = worker.Process.StandardOutput;
        input.WriteLine(ReferenceCaptureProtocol.Encode(new ReferenceCaptureRequest("fixture", "unused", authorityIdentity)));
        input.Flush();
        if (worker.Wait(5000)) { Console.WriteLine(output.ReadToEnd()); exit = worker.Process.ExitCode; }
    }
    finally
    {
        var workerClean = worker?.StopAndConfirm() ?? true;
        var ownerClean = owner.StopAndConfirm();
        worker?.Dispose();
        Console.Error.WriteLine($"actual owned cleanup confirmed: {workerClean && ownerClean}");
        if (!workerClean || !ownerClean || args.Length > 2 && args[2] == "force-cleanup-unconfirmed")
        { Console.Error.WriteLine("fixture owned cleanup unconfirmed"); exit = 32; }
    }
    return exit;
}
if (args[0] == "authority-worker")
{
    var authorityRequest = ReferenceCaptureProtocol.Decode<ReferenceCaptureRequest>(Console.ReadLine()!);
    try { CaptureWorkerAuthority.ValidateProcesses(authorityRequest.Owner); Console.WriteLine("authorized"); return 0; }
    catch (Exception ex) when (ex is InvalidDataException or InvalidOperationException or ArgumentException)
    { Console.WriteLine("rejected: " + ex.Message); return 31; }
}
var request = ReferenceCaptureProtocol.Decode<ReferenceCaptureRequest>(Console.ReadLine()!);
if (args[0] == "pre-owner-hang") { Phase(args); Thread.Sleep(Timeout.Infinite); return 0; }
if (args[0] == "pre-owner-crash") { return 23; }
if (args[0] == "malformed") { Console.WriteLine("not json"); return 24; }
if (args[0] == "null") { Console.WriteLine("null"); return 24; }
if (args[0] == "truncated") { Console.Write("{"); return 24; }
if (args[0] == "oversized") { Console.WriteLine(new string('x', 1024 * 1024 + 1)); return 24; }
var identity = request.Owner;
var nonce = request.Nonce;
if (args[0] == "wrong-pid") { identity = identity with { Pid = int.Parse(args[1]) }; }
if (args[0] == "reused-pid") { identity = identity with { StartTicks = identity.StartTicks + 1 }; }
if (args[0] == "wrong-image") { identity = identity with { Image = "untrusted.exe" }; }
if (args[0] == "wrong-nonce") { nonce = "not-the-request"; }
ReferenceCaptureProtocol.Write(Console.Out, new ReferenceCaptureMessage("owner", nonce, identity));
if (args[0] == "ack-hang") { Phase(args); Thread.Sleep(Timeout.Infinite); return 0; }
if (Console.ReadLine() != request.Nonce) { return 25; }
if (args[0] is "nativeom-hang" or "com-hang") { Phase(args); Thread.Sleep(Timeout.Infinite); return 0; }
if (args[0] == "child-crash") { return 26; }
if (args[0] == "null-result") { Console.WriteLine("null"); return 24; }
if (args[0] == "truncated-result") { Console.Write("{"); return 24; }
if (args[0] == "wrong-result")
{ ReferenceCaptureProtocol.Write(Console.Out, new ReferenceCaptureMessage("result", "bad-result", References: [])); return 0; }
if (args[0] == "missing-list")
{ ReferenceCaptureProtocol.Write(Console.Out, new ReferenceCaptureMessage("result", nonce)); return 0; }
if (args[0] == "null-entry")
{ Console.WriteLine("{\"Kind\":\"result\",\"Nonce\":\"" + nonce + "\",\"References\":[null]}"); return 0; }
if (args[0] == "missing-source")
{ Console.WriteLine("{\"Kind\":\"result\",\"Nonce\":\"" + nonce + "\",\"References\":[{\"Reference\":{\"Name\":\"Test\",\"LibID\":\"test\"}}]}"); return 0; }
if (args[0] == "worker-error")
{ ReferenceCaptureProtocol.Write(Console.Out, new ReferenceCaptureMessage("error", nonce, Error: "controlled worker error")); return 27; }
ReferenceCaptureProtocol.Write(Console.Out, new ReferenceCaptureMessage("result", nonce, References: []));
if (args[0] == "result-hang") { Phase(args); Thread.Sleep(Timeout.Infinite); }
return 0;

static void Phase(string[] arguments)
{
    if (arguments.Length > 2 && !string.IsNullOrEmpty(arguments[2]))
    { var temporary = arguments[2] + ".ready"; File.WriteAllText(temporary, arguments[0]); File.Move(temporary, arguments[2]); }
}

static ProcessStartInfo Self(string mode)
{
    var info = new ProcessStartInfo(Environment.ProcessPath!) { RedirectStandardInput = true, RedirectStandardOutput = true };
    if (Path.GetFileNameWithoutExtension(info.FileName).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
    { info.ArgumentList.Add(Assembly.GetExecutingAssembly().Location); }
    info.ArgumentList.Add(mode);
    return info;
}
