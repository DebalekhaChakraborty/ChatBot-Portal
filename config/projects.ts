export type AdkProject = {
  id: string;
  name: string;
  description?: string;
  apiBaseUrl: string;
  chatPath: string;
  appName: string;
};

export const PROJECTS: AdkProject[] = [
  {
    id: "itsd",
    name: "Intelligent Service Desk",
    description: "AI-powered assistance for service desk operations, incidents, and user support.",
    apiBaseUrl: process.env.NEXT_PUBLIC_ITSD_API_BASE_URL || "http://localhost:8000",
    chatPath: "/run_sse",
    appName: "sd_chat",
  },
  {
    id: "collab",
    name: "Intelligent Collaboration Support",
    description: "AI-assisted support for Slack, Webex, OneDrive, SharePoint, and shared-drive workflows.",
    // Collaboration Support runs independently from Service Desk. Its local
    // launcher uses port 8443, allowing both services to run at once.
    apiBaseUrl: process.env.NEXT_PUBLIC_COLLAB_API_BASE_URL || "http://localhost:8443",
    chatPath: "/run_sse",
    appName: "collab_chat",
  },
  {
    id: "ikb",
    name: "Intelligent Knowledge Base",
    description: "Search, organize, and manage your Knowledge Base Documents with AI assistance.",
    apiBaseUrl: process.env.NEXT_PUBLIC_IKB_API_BASE_URL || "http://localhost:8000",
    chatPath: "/run_sse",
    appName: "rag_agent",
  },
  {
    id: "daa",
    name: "Intelligent Database Analysis",
    description: "Analyze database metrics and identify bottlenecks with AI insights.",
    apiBaseUrl: process.env.NEXT_PUBLIC_DAA_API_BASE_URL || "http://localhost:8000",
    chatPath: "/run_sse",
    appName: "data_analysis",
  },
  {
    id: "jml",
    name: "Intelligent JML Analysis",
    description: "AI-powered agent automating Joiner, Mover, Leaver workflows with access governance.",
    apiBaseUrl: process.env.NEXT_PUBLIC_JML_API_BASE_URL || "http://localhost:8000",
    chatPath: "/run_sse",
    appName: "jml_chat",
  },
];
