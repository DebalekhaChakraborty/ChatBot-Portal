// app/api/download/route.ts  (your uploaded "download-route")
import { NextRequest, NextResponse } from "next/server";

export const runtime = "nodejs";

export async function GET(req: NextRequest) {
  const { searchParams } = new URL(req.url);

  const backendBase = searchParams.get("backendBase");
  const jobId = searchParams.get("jobId") || searchParams.get("job_id");
  const filename = searchParams.get("filename"); // legacy fallback

  if (!backendBase) {
    return NextResponse.json({ error: "Missing backendBase" }, { status: 400 });
  }

  // Prefer job-safe download
  const backendUrl = jobId
    ? `${backendBase.replace(/\/$/, "")}/api/download?job_id=${encodeURIComponent(jobId)}`
    : filename
      ? `${backendBase.replace(/\/$/, "")}/api/download?filename=${encodeURIComponent(filename)}`
      : null;

  if (!backendUrl) {
    return NextResponse.json({ error: "Missing jobId/job_id or filename" }, { status: 400 });
  }

  try {
    const r = await fetch(backendUrl);

    if (!r.ok) {
      const text = await r.text();
      return NextResponse.json(
        { error: "Backend download failed", detail: text },
        { status: r.status }
      );
    }

    const blob = await r.arrayBuffer();

    // If we downloaded by jobId, we don't know filename here; backend sets it.
    // We'll provide a safe default; browsers still use backend header if present.
    const dlName = filename || (jobId ? `analysis_${jobId}.csv` : "download.csv");

    return new NextResponse(blob, {
      headers: {
        "Content-Type": "text/csv",
        "Content-Disposition": `attachment; filename="${dlName}"`,
      },
    });
  } catch (e: any) {
    return NextResponse.json(
      { error: e?.message || "Download failed" },
      { status: 500 }
    );
  }
}
