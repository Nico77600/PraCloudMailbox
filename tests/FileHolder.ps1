<#
.SYNOPSIS
    Test helper (dot-sourced by the test files): holds a file open for a short time, the way an antivirus does while it scans what was just written.
.DESCRIPTION
    The hold never allows FileShare.Delete, so a move or a rename of the file, and a move that replaces it, fail with a sharing violation or an access denied while it lasts.
    HoldFile holds a file that exists. HoldNext watches a folder and holds the first file whose name matches the pattern, as soon as it can be opened (the name of a
    temporary file is not known in advance). Total counts the files held. Dispose releases the hold and stops the watch.
.NOTES
    Author : Nicolas Fabert
    Version: 2.4.2
#>
#Requires -Version 7.6

if (-not ('PcmTestFileHolder' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Threading;

public sealed class PcmTestFileHolder : IDisposable {
    private readonly object gate = new object();
    private readonly int releaseAfter;
    private FileStream held;
    private Timer timer;
    private Thread watcher;
    private volatile bool stopped;
    private int total;
    private string lastName = "";

    private PcmTestFileHolder(int releaseAfterMilliseconds) { releaseAfter = releaseAfterMilliseconds; }

    public int Total { get { lock (gate) { return total; } } }
    public string Name { get { lock (gate) { return lastName; } } }

    public static PcmTestFileHolder HoldFile(string path, int releaseAfterMilliseconds) {
        PcmTestFileHolder holder = new PcmTestFileHolder(releaseAfterMilliseconds);
        holder.Take(new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite));
        return holder;
    }

    public static PcmTestFileHolder HoldNext(string folder, string pattern, int releaseAfterMilliseconds) {
        PcmTestFileHolder holder = new PcmTestFileHolder(releaseAfterMilliseconds);
        holder.watcher = new Thread(delegate () { holder.Watch(folder, pattern); });
        holder.watcher.IsBackground = true;
        holder.watcher.Start();
        return holder;
    }

    private void Take(FileStream stream) {
        lock (gate) {
            if (stopped || held != null) { stream.Dispose(); return; }
            held = stream;
            lastName = stream.Name;
            total++;
            if (releaseAfter > 0) { timer = new Timer(delegate (object state) { Release(); }, null, releaseAfter, Timeout.Infinite); }
        }
    }

    private void Watch(string folder, string pattern) {
        while (!stopped && Total == 0) {
            try {
                foreach (string file in Directory.EnumerateFiles(folder, pattern)) {
                    try { Take(new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)); return; }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
            catch (IOException) { }
            Thread.Sleep(0);
        }
    }

    public void Release() {
        lock (gate) { if (held != null) { held.Dispose(); held = null; } }
    }

    public void Dispose() {
        stopped = true;
        Release();
        if (timer != null) { timer.Dispose(); }
        if (watcher != null) { watcher.Join(2000); }
    }
}
'@
}
