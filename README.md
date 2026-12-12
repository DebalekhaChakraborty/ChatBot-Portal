# Chatbot Portal

The portal can route requests to independently running agent backends. The two
primary support slots are intentionally configured with different local ports:

| Slot | Backend | Local URL |
| --- | --- | --- |
| Service Desk | `sd_chat` | `http://localhost:8000` |
| Collaboration Support | `collab_chat` | `http://localhost:8443` |

Start each backend in a separate terminal, then start the portal:

```bash
# Terminal 1: Service Desk
cd /home/AI_POC/servicedesk-ai
PORT=8000 /home/AI_POC/venvs/debalekha/bin/python sd_chat/server_with_upload.py

# Terminal 2: Collaboration Support
cd /home/AI_POC/collaboration-support-ai
bash collab_chat/scripts/run_local.sh

# Terminal 3: shared frontend portal
cd /home/AI_POC/chatbot-portal
npm run dev
```

Use the agent selector to switch routing. Each agent has its own browser session
ID, so their conversation state remains isolated.

To use different hosts or deployed services, set these before starting Next:

```bash
NEXT_PUBLIC_ITSD_API_BASE_URL=http://service-desk-host:8000
NEXT_PUBLIC_COLLAB_API_BASE_URL=http://collaboration-host:8443
```
