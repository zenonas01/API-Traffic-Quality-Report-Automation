"""Reusable SSH-tunnelled MongoDB connection (mongo slave2, MongoDB 3.2.x).

Usage from any script in this folder:

    from mongo_connection import get_db, close_connection

    db = get_db()                      # opens tunnel + client on first call, reuses afterwards
    db['users'].find_one()
    db2 = get_db('other_db')           # different database over the same connection
    # close_connection() is optional - it is registered with atexit.

Database / credentials: set the MONGO_DB / MONGO_USER / MONGO_PASS / MONGO_AUTH_SOURCE env vars,
call configure(mongo_db=..., mongo_user=..., mongo_password=...) before the first get_db(), or pass
them to MongoConnection(...).

SSH tunnel is optional: set MONGO_USE_SSH=0 (with MONGO_HOST / MONGO_PORT env vars) or pass use_ssh=False
to connect directly, e.g. configure(use_ssh=False, mongo_host='db.internal', mongo_port=27017).

Or scoped:

    from mongo_connection import MongoConnection
    with MongoConnection(mongo_db='chilliboot', mongo_user='u', mongo_password='p') as conn:
        conn.db['users'].find_one()
"""
import atexit
import os
import threading

import pymongo
from pymongo.read_preferences import ReadPreference

# --- SSH Tunnel Configuration ---
# Set MONGO_USE_SSH=0 (or use_ssh=False) to connect straight to MONGO_HOST:MONGO_PORT with no tunnel.
# In that case MONGO_HOST / MONGO_PORT are the real address of the Mongo server and sshtunnel isn't needed.
USE_SSH = os.environ.get('MONGO_USE_SSH', '1').strip().lower() not in ('0', 'false', 'no', 'off')
SSH_HOST = '18.195.119.188'  # mongo WiiZiiMaxx slave2 
SSH_PORT = 22
SSH_USER = 'ubuntu'
SSH_PKEY_PATH = r'C:\Users\zenonas.n_redwalking\Desktop\MONGO\Keys\backend-mongo-replicas-20230217-openssh.ppk'

# --- MongoDB Configuration ---
# The IP/hostname of the Mongo server from the perspective of the SSH server
MONGO_HOST = os.environ.get('MONGO_HOST', '127.0.0.1')
MONGO_PORT = int(os.environ.get('MONGO_PORT', '27017'))

# Defaults can be overridden with environment variables, constructor arguments or configure().
MONGO_DB = os.environ.get('MONGO_DB', 'chilliboot')
MONGO_USER = os.environ.get('MONGO_USER', '')  # empty = no auth
MONGO_PASS = os.environ.get('MONGO_PASS', '')
MONGO_AUTH_SOURCE = os.environ.get('MONGO_AUTH_SOURCE', '')  # empty = same as the database name

# Install PyMongo 3 when mongo server version is below 3.6
# For mongo 3.6 and after PyMongo 4 can be used (see _client_options)
#PYMONGO_MAJOR = pymongo.version_tuple[0]


class MongoConnection:
    """Owns an SSH tunnel and a MongoClient; open once, reuse, close when done."""

    def __init__(self, ssh_host=SSH_HOST, ssh_port=SSH_PORT, ssh_user=SSH_USER, ssh_pkey=SSH_PKEY_PATH,
                 mongo_host=MONGO_HOST, mongo_port=MONGO_PORT, mongo_db=None,
                 mongo_user=None, mongo_password=None, auth_source=None, use_ssh=None):
        self._use_ssh = use_ssh if use_ssh is not None else USE_SSH
        self._ssh = (ssh_host, ssh_port, ssh_user, ssh_pkey)
        
        self._mongo = (mongo_host, mongo_port)
        self._db_name = mongo_db if mongo_db is not None else MONGO_DB
        
        self._user = mongo_user if mongo_user is not None else MONGO_USER
        self._password = mongo_password if mongo_password is not None else MONGO_PASS
        self._auth_source = auth_source if auth_source is not None else MONGO_AUTH_SOURCE
        
        self._tunnel = None
        self._client = None
        self._lock = threading.RLock()

    @property
    def is_open(self):
        if self._client is None:
            return False
        return not self._use_ssh or (self._tunnel is not None and self._tunnel.is_active)

    def _client_options(self, host, port):
        options = {
            'host': host,
            'port': port,
            'read_preference': ReadPreference.SECONDARY,
        }
        #if PYMONGO_MAJOR >= 4:
            # slave_ok was removed in PyMongo 4; connect straight to this node instead of discovering the set.
        options['directConnection'] = True
        # else:
        #     # PyMongo 3.x: allow reads from a secondary reached without the replicaSet name.
        #     options['slave_ok'] = True
        if self._user:
            options['username'] = self._user
            options['password'] = self._password
            # Users are defined in a specific database; override with auth_source if it isn't the target db.
            options['authSource'] = self._auth_source or self._db_name
        return options

    def open(self):
        with self._lock:
            if self.is_open:
                return self
            self.close()  # clean up any half-dead state (e.g. dropped tunnel)

            if self._use_ssh:
                from sshtunnel import SSHTunnelForwarder  # imported lazily: not needed without a tunnel

                ssh_host, ssh_port, ssh_user, ssh_pkey = self._ssh
                print("Establishing SSH tunnel...")
                self._tunnel = SSHTunnelForwarder(
                    (ssh_host, ssh_port),
                    ssh_username=ssh_user,
                    ssh_pkey=ssh_pkey,
                    remote_bind_address=self._mongo,
                )
                self._tunnel.start()
                print(f"SSH Tunnel established. Local port bound to: {self._tunnel.local_bind_port}")
                host, port = '127.0.0.1', self._tunnel.local_bind_port
            else:
                host, port = self._mongo
                print(f"Connecting directly to {host}:{port} (no SSH tunnel)")

            self._client = pymongo.MongoClient(**self._client_options(host, port))
            print(f"Connected to MongoDB version: {self._client.server_info()['version']}")
            return self

    def close(self):
        with self._lock:
            if self._client is not None:
                self._client.close()
                self._client = None
                print("MongoDB connection closed.")
            if self._tunnel is not None:
                self._tunnel.stop()
                self._tunnel = None
                print("SSH tunnel closed.")

    @property
    def client(self):
        return self.open()._client

    def get_db(self, db_name=None):
        return self.client[db_name or self._db_name]

    @property
    def db(self):
        return self.get_db()

    def __enter__(self):
        return self.open()

    def __exit__(self, exc_type, exc, tb):
        self.close()


# --- Shared process-wide connection ---
_shared = MongoConnection()
atexit.register(lambda: _shared.close())


def configure(**kwargs):
    """Replace the shared connection's settings (mongo_db, mongo_user, mongo_password, auth_source, ...).

    Closes the current shared connection; the next get_db() reconnects with the new settings.
    """
    global _shared
    _shared.close()
    _shared = MongoConnection(**kwargs)


def get_connection():
    """The shared connection (opened lazily, reopened if the tunnel dropped)."""
    return _shared.open()


def get_client():
    return get_connection().client


def get_db(db_name=None):
    """Database from the shared connection; db_name overrides the configured default."""
    return get_connection().get_db(db_name)


def close_connection():
    _shared.close()
