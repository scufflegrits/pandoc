using System.Runtime.InteropServices;

Console.WriteLine("Unsigned .NET runtime check");
Console.WriteLine($"OS: {RuntimeInformation.OSDescription}");
Console.WriteLine($"Architecture: {RuntimeInformation.OSArchitecture}");
Console.WriteLine($"Framework: {RuntimeInformation.FrameworkDescription}");
Console.WriteLine($"Runtime: {Environment.Version}");
Console.WriteLine($"Process: {Environment.ProcessPath}");
Console.WriteLine("Result: program started successfully");
