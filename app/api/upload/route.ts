import { NextResponse } from "next/server";
import { PROJECTS } from "../../../config/projects";

export const runtime = "nodejs";

export async function POST(req: Request) {
  try {
    const form = await req.formData();
    const file = form.get("file") as File | null;
    const projectId = (form.get("projectId") as string) || "";

    if (!projectId) {
      return NextResponse.json({ error: "Missing projectId" }, { status: 400 });
    }
    if (!file) {
      return NextResponse.json({ error: "No file provided" }, { status: 400 });
    }

    const project = PROJECTS.find((p) => p.id === projectId);
    if (!project) {
      return NextResponse.json({ error: `Unknown projectId: ${projectId}` }, { status: 400 });
    }

    const backendBase = (project.apiBaseUrl || "").replace(/\/$/, "");
    const backendUploadUrl = `${backendBase}/api/upload`;

    // Forward as multipart/form-data to backend
    const forward = new FormData();
    forward.append("file", file, file.name);

    const r = await fetch(backendUploadUrl, {
      method: "POST",
      body: forward,
    });

    const data = await r.json().catch(() => ({}));

    if (!r.ok) {
      return NextResponse.json(
        { error: "Backend upload failed", detail: data, status: r.status },
        { status: r.status }
      );
    }

    // ✅ Expect backend to return ABSOLUTE PATH on the ADK machine:
    // { ok: true, filePath: "/home/.../outputs/uploads/xxx.csv", filename: "...", size: ... }
    return NextResponse.json({ ok: true, ...data });
  } catch (e: any) {
    return NextResponse.json({ error: e?.message || "Upload failed" }, { status: 500 });
  }
}
