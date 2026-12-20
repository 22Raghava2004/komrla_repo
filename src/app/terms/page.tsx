import Link from "next/link";

export const metadata = {
  title: "Terms of Service | Komarla LiveOps",
  description: "Terms of Service for Komarla LiveOps",
};

export default function TermsPage() {
  return (
    <main className="min-h-screen bg-[#f4f7f9] text-[#0f172a] py-10 px-5">
      <div className="max-w-3xl mx-auto bg-white rounded-2xl border border-[#d0d7de] p-8 shadow-sm space-y-6">
        <div className="flex items-center justify-between border-b border-[#e2e8f0] pb-4">
          <div>
            <h1 className="text-2xl font-bold text-[#0f172a]">Terms of Service</h1>
            <p className="text-xs text-[#64748b] mt-1">Komarla LiveOps • Multi-User Operations & AI Graph Studio</p>
          </div>
          <Link
            href="/"
            className="px-3.5 py-2 rounded-lg bg-[#0d9488] text-white text-xs font-semibold hover:bg-[#0f766e]"
          >
            ← Back to App
          </Link>
        </div>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">1. Use of Service</h2>
          <p>
            Komarla LiveOps provides a web-based spreadsheet editor, charting studio, and optional Google Sheets integration. You are responsible for the spreadsheets you import, upload, edit, and share through your account.
          </p>
        </section>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">2. Collaborator Access & Permissions</h2>
          <p>
            Workbook owners control who can access their files via <strong>Share With Others</strong>. Collaborators assigned <strong>Editor</strong> permissions can modify sheet values and tabs; <strong>Viewer</strong> and <strong>Commenter</strong> roles have read-only access enforced by the server.
          </p>
        </section>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">3. Third-Party Services</h2>
          <p>
            Google Drive sync and Gemini AI chart suggestions rely on your configured Google OAuth credentials and Gemini API keys. Usage of those APIs is subject to Google&apos;s respective terms and quota limits.
          </p>
        </section>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">4. Availability & Backups</h2>
          <p>
            While edits are saved to the configured database and optionally synced to linked Google Sheets, you should retain primary backups of mission-critical operational data and verify formula outputs before making financial or production decisions.
          </p>
        </section>

        <div className="pt-4 border-t border-[#e2e8f0] flex items-center justify-between text-xs text-[#64748b]">
          <span>Effective: 2026</span>
          <Link href="/privacy" className="text-[#0d9488] font-semibold hover:underline">
            Read Privacy Policy →
          </Link>
        </div>
      </div>
    </main>
  );
}
