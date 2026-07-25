import { NextRequest, NextResponse } from "next/server";

export const runtime = "nodejs";

/**
 * Proxies backend static files like:
 *   /static/charts/chart_xxx.json
 *
 * Usage:
 *   /api/proxy?backendBase=http://127.0.0.1:8000&path=/static/charts/chart.json
 */
export async function GET(req: NextRequest) {
  const { searchParams } = new URL(req.url);
  const backendBase = searchParams.get("backendBase");
  const path = searchParams.get("path");

  if (!backendBase) {
    return NextResponse.json({ error: "Missing backendBase" }, { status: 400 });
  }
  if (!path) {
    return NextResponse.json({ error: "Missing path" }, { status: 400 });
  }

  // Safety: only allow proxying backend /static/*
  if (!path.startsWith("/static/")) {
    return NextResponse.json({ error: "Only /static/* paths are allowed" }, { status: 400 });
  }

  const url = `${backendBase.replace(/\/$/, "")}${path}`;

  try {
    const r = await fetch(url);
    if (!r.ok) {
      const text = await r.text();
      return NextResponse.json({ error: "Backend proxy failed", detail: text }, { status: r.status });
    }

    const buf = await r.arrayBuffer();
    const contentType = r.headers.get("content-type") || "application/octet-stream";

    return new NextResponse(buf, { headers: { "Content-Type": contentType } });
  } catch (e: any) {
    return NextResponse.json({ error: e?.message || "Proxy failed" }, { status: 500 });
  }
}
