using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;
namespace PD_WebService.Util
{
    public sealed class NetworkConnectionManager
    {
        private static readonly Lazy<NetworkConnectionManager> _instance =
            new Lazy<NetworkConnectionManager>(() => new NetworkConnectionManager());

        public static NetworkConnectionManager Instance
        {
            get { return _instance.Value; }
        }

        private class ConnectionInfo
        {
            public int RefCount = 0;
            public string Username;
            public string Password;
            public string LocalDrive;
        }

        private readonly ConcurrentDictionary<string, ConnectionInfo> _connections =
            new ConcurrentDictionary<string, ConnectionInfo>();

        private NetworkConnectionManager() { }

        [DllImport("mpr.dll")]
        private static extern int WNetAddConnection2(ref NETRESOURCE netResource,
                                                     string password,
                                                     string username,
                                                     int flags);

        [DllImport("mpr.dll")]
        private static extern int WNetCancelConnection2(string name, int flags, bool force);

        [StructLayout(LayoutKind.Sequential)]
        private struct NETRESOURCE
        {
            public int dwScope;
            public int dwType;
            public int dwDisplayType;
            public int dwUsage;
            public string lpLocalName;
            public string lpRemoteName;
            public string lpComment;
            public string lpProvider;
        }

        public IDisposable Connect(string networkPath, string username, string password, string localDrive = null)
        {
            ConnectionInfo conn = _connections.GetOrAdd(networkPath, key => new ConnectionInfo
            {
                Username = username,
                Password = password,
                LocalDrive = localDrive
            });

            lock (conn)
            {
                if (conn.RefCount == 0)
                {
                    NETRESOURCE netResource = new NETRESOURCE
                    {
                        dwType = 1, // RESOURCETYPE_DISK
                        lpLocalName = localDrive,
                        lpRemoteName = networkPath
                    };

                    int result = WNetAddConnection2(ref netResource, password, username, 0);
                    if (result != 0 && result != 1219)
                    {
                        throw new IOException($"Error al conectar al recurso de red ({result}).", result);
                    }
                }

                conn.RefCount++;
            }

            return new ConnectionHandle(this, networkPath);
        }

        private void Disconnect(string networkPath)
        {
            ConnectionInfo conn;
            if (_connections.TryGetValue(networkPath, out conn))
            {
                lock (conn)
                {
                    conn.RefCount--;
                    if (conn.RefCount <= 0)
                    {
                        WNetCancelConnection2(networkPath, 0, true);
                        ConnectionInfo removed;
                        _connections.TryRemove(networkPath, out removed);
                    }
                }
            }
        }

        private class ConnectionHandle : IDisposable
        {
            private readonly NetworkConnectionManager _manager;
            private readonly string _networkPath;
            private bool _disposed = false;

            public ConnectionHandle(NetworkConnectionManager manager, string path)
            {
                _manager = manager;
                _networkPath = path;
            }

            public void Dispose()
            {
                if (!_disposed)
                {
                    _manager.Disconnect(_networkPath);
                    _disposed = true;
                }
            }
        }

        public bool EnsureConnected(string networkPath)
        {
            return Directory.Exists(networkPath);
        }
    }

}
