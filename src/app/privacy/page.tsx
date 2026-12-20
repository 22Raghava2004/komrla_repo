import Link from "next/link";

export const metadata = {
  title: "Privacy Policy | Komarla LiveOps",
  description: "Privacy Policy for Komarla LiveOps Google Sheets & AI Graph Studio",
};

export default function PrivacyPage() {
  return (
    <main className="min-h-screen bg-[#f4f7f9] text-[#0f172a] py-10 px-5">
      <div className="max-w-3xl mx-auto bg-white rounded-2xl border border-[#d0d7de] p-8 shadow-sm space-y-6">
        <div className="flex items-center justify-between border-b border-[#e2e8f0] pb-4">
          <div>
            <h1 className="text-2xl font-bold text-[#0f172a]">Privacy Policy</h1>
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
          <h2 className="text-base font-bold text-[#0f172a]">1. Account & Authentication Data</h2>
          <p>
            When you click <strong>Sign in with Google</strong>, Komarla LiveOps receives your verified Google email address, display name, and OAuth tokens. We store an HTTP-only HMAC-signed session cookie in your browser so your spreadsheets, Drive imports, and personal settings remain strictly isolated from other signed-in users.
          </p>
        </section>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">2. Google Drive & Google Sheets Scopes</h2>
          <p>
            OAuth access to Google Drive (`drive.readonly`) and Google Sheets (`spreadsheets`) is used exclusively at your direction to list spreadsheets in your Drive, import tabs into your private Komarla LiveOps workspace, push edits you save back to your linked Google Sheet, and sync sharing permissions you configure in <strong>Share With Others</strong>. We never sell or transfer your Google workspace data to third parties or use it to train advertising models.
          </p>
        </section>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">3. Spreadsheet Isolation & Sharing</h2>
          <p>
            Every workbook created or imported in Komarla LiveOps records an explicit owner email. Other users cannot view or edit your workbooks unless you add their email under <strong>Share With Others</strong> (as Viewer, Commenter, or Editor) or enable <strong>Anyone with the link</strong>.
          </p>
        </section>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">4. AI Analysis & Personal Gemini API Keys</h2>
          <p>
            When you use AI chart analysis or the `@` AI Copilot, sheet headers and sample rows are sent to the Google Gemini API using either your optional personal Gemini API key saved in your account settings or the deployment server key.
          </p>
        </section>

        <section className="space-y-2 text-sm text-[#334155] leading-relaxed">
          <h2 className="text-base font-bold text-[#0f172a]">5. Revoking Access & Deleting Data</h2>
          <p>
            You can disconnect Google Drive tokens at any time in <strong>Settings</strong>, delete any workbook you own directly in the app, or revoke Komarla LiveOps access in your Google Account Security permissions.
          </p>
        </section>

        <div className="pt-4 border-t border-[#e2e8f0] flex items-center justify-between text-xs text-[#64748b]">
          <span>Effective: 2026</span>
          <Link href="/terms" className="text-[#0d9488] font-semibold hover:underline">
            Read Terms of Service →
          </Link>
        </div>
      </div>
    </main>
  );
}
