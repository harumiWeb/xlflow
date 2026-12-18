using Xlflow.ExcelBridge.Workers;

// Controlled non-COM subprocess fixtures; never selected by production flags.
if (args[0] == "owned") { Thread.Sleep(Timeout.Infinite); return 0; }
var request = ReferenceCaptureProtocol.Decode<ReferenceCaptureRequest>(Console.ReadLine()!);
if (args[0] == "pre-owner-hang") { Thread.Sleep(Timeout.Infinite); return 0; }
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
if (args[0] == "ack-hang") { Thread.Sleep(Timeout.Infinite); return 0; }
if (Console.ReadLine() != request.Nonce) { return 25; }
if (args[0] is "nativeom-hang" or "com-hang") { Thread.Sleep(Timeout.Infinite); return 0; }
if (args[0] == "child-crash") { return 26; }
if (args[0] == "null-result") { Console.WriteLine("null"); return 24; }
if (args[0] == "truncated-result") { Console.Write("{"); return 24; }
if (args[0] == "wrong-result")
{ ReferenceCaptureProtocol.Write(Console.Out, new ReferenceCaptureMessage("result", "bad-result", References: [])); return 0; }
ReferenceCaptureProtocol.Write(Console.Out, new ReferenceCaptureMessage("result", nonce, References: []));
if (args[0] == "result-hang") { Thread.Sleep(Timeout.Infinite); }
return 0;
