#!/usr/bin/env python3
import sys
import json
import time

sys.path.insert(0, 'eplan-p8-mcp-server/mcp_server')

from eplan_connection import get_manager

print('Waiting for EPLAN to register remote server...')
time.sleep(5)

print('Testing connection to EPLAN...')
mgr = get_manager('2026')

# Check for active servers
servers = mgr.get_active_servers()
print(f'Active servers found: {len(servers)}')
for s in servers:
    print(f'  Version: {s.get("version")}, Port: {s.get("port")}')

# Try to connect
result = mgr.connect()
print('\nConnection result:')
print(json.dumps(result, indent=2))

if result.get('success'):
    print('\n✓ Successfully connected to EPLAN!')
    status = mgr.get_status()
    print('\nStatus:')
    print(json.dumps(status, indent=2))
