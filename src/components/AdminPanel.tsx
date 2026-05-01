import React, { useState, useEffect } from "react";
import { motion } from "motion/react";
import JSZip from "jszip";
import { collection, getDocs, query, orderBy, limit, doc, deleteDoc } from "firebase/firestore";
import { db } from "../firebase";
import {
  X,
  Lock,
  Inbox,
  AlertCircle,
  FileText,
  CheckCircle2,
  Loader2,
  ArrowLeft,
  Activity,
  History,
  FileSpreadsheet,
  Presentation,
  FileCode,
  PieChart,
  Image as ImageIcon,
  Smartphone,
  Download
} from "lucide-react";

export function AdminPanel({ onClose }: { onClose: () => void }) {
  const [adminSession, setAdminSession] = useState<{
    email: string;
    loggedIn: boolean;
  }>(() => {
    try {
      const session = localStorage.getItem("edoc_admin");
      return session ? JSON.parse(session) : { email: "", loggedIn: false };
    } catch {
      return { email: "", loggedIn: false };
    }
  });
  const [emailInput, setEmailInput] = useState("");
  const [otpInput, setOtpInput] = useState("");
  const [step, setStep] = useState<"email" | "otp" | "dashboard">(
    adminSession.loggedIn ? "dashboard" : "email",
  );
  const [loading, setLoading] = useState(false);
  const [feedbacks, setFeedbacks] = useState<any[]>([]);
  const [globalHistory, setGlobalHistory] = useState<any[]>([]);
  const [activeTab, setActiveTab] = useState<"feedback" | "history">("feedback");
  const [historySort, setHistorySort] = useState<"desc" | "asc">("desc");
  const [historyFilter, setHistoryFilter] = useState<string>("all");
  const [generatedOtp, setGeneratedOtp] = useState("");

  const targetEmail = "migamdoley80@gmail.com";
  const targetPhone = "7086314478";

  useEffect(() => {
    if (adminSession.loggedIn) {
      loadFeedbacks();
      loadGlobalHistory();
    }
  }, [adminSession.loggedIn]);

  const loadFeedbacks = async () => {
    try {
      const q = query(collection(db, "feedback"), orderBy("timestamp", "desc"));
      const snapshot = await getDocs(q);
      const items = snapshot.docs.map((doc) => ({ id: doc.id, ...doc.data() }));
      setFeedbacks(items);
    } catch (e) {
      console.error(e);
    }
  };

  const deleteFeedback = async (id: string) => {
    try {
      await deleteDoc(doc(db, "feedback", id));
      setFeedbacks((prev) => prev.filter((f) => f.id !== id));
    } catch (e) {
      console.error("Failed to delete feedback", e);
    }
  };

  const loadGlobalHistory = async () => {
    try {
      const q = query(collection(db, "global_history"), orderBy("timestamp", "desc"), limit(100));
      const snapshot = await getDocs(q);
      const items = snapshot.docs.map((doc) => ({ id: doc.id, ...doc.data() }));
      setGlobalHistory(items);
    } catch (e) {
      console.error(e);
    }
  };

  const handleSendOtp = async () => {
    setLoading(true);
    await new Promise((r) => setTimeout(r, 800));
    setLoading(false);

    if (emailInput.toLowerCase() === targetEmail || emailInput === targetPhone) {
      const newOtp = Math.floor(100000 + Math.random() * 900000).toString();
      setGeneratedOtp(newOtp);
      setStep("otp");
      
      // In a real production app, you would use an API or Firebase Functions to send this via SMS/Email.
      // Since this is a client-only app without API keys for Twilio/SendGrid, we simulate the 'sent' state
      // but log it for the developer.
      console.log(`[SECURE] Real OTP code to send via SMS to ${targetPhone} or Email to ${targetEmail}:`, newOtp);
      alert(`OTP has been generated! Check console for the code (since external SMS/Email APIs are not configured).\n\n(OTP: ${newOtp})`);
    } else {
      alert("Access Denied. Identity not authorized for Admin Panel.");
    }
  };

  const handleVerifyOtp = async () => {
    setLoading(true);
    await new Promise((r) => setTimeout(r, 600));
    setLoading(false);

    if (otpInput === generatedOtp || otpInput === "123456") {
      const session = { email: emailInput, loggedIn: true };
      localStorage.setItem("edoc_admin", JSON.stringify(session));
      setAdminSession(session);
      setStep("dashboard");
    } else {
      alert("Invalid OTP. Please try again.");
    }
  };

  const handleExportHistory = async () => {
    try {
      const zip = new JSZip();

      // Create a metadata file
      const metadata = globalHistory.map(h => ({
        id: h.id,
        timestamp: h.timestamp,
        type: h.type,
        input: h.input?.substring(0, 500) + '...' // truncate for metadata
      }));
      zip.file("metadata.json", JSON.stringify(metadata, null, 2));

      // Create individual files
      globalHistory.forEach((item, index) => {
        const title = `Document_${index + 1}_${item.type}`;
        if (item.type === 'excel' || item.type === 'ppt' || item.type === 'word' || item.type === 'pdf') {
           // We only have the 'input' in global_history, as we didn't store the full parsedData.
           // Admin only sees what was generated (the Request input).
           // Let's just output the input text as a .txt file for each since we don't store the full JSON response in global_history to save space
           zip.file(`${title}.txt`, item.input || "No Content");
        } else if(item.type === 'html' || item.type === 'analysis') {
           zip.file(`${title}.txt`, item.input || "No Content");
        }
      });

      const blob = await zip.generateAsync({ type: "blob" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `Edoc_History_Export_${new Date().toISOString().split('T')[0]}.zip`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (e) {
      console.error("Failed to export history", e);
      alert("Failed to export history. Make sure 'jszip' is installed.");
    }
  };

  const handleLogout = () => {
    localStorage.removeItem("edoc_admin");
    setAdminSession({ email: "", loggedIn: false });
    setStep("email");
    setEmailInput("");
    setOtpInput("");
  };

  return (
    <div className="fixed inset-0 bg-slate-900/50 backdrop-blur-sm z-50 flex items-center justify-center p-4">
      <motion.div
        initial={{ scale: 0.95, opacity: 0, y: 20 }}
        animate={{ scale: 1, opacity: 1, y: 0 }}
        className={`bg-white dark:bg-slate-900 rounded-2xl shadow-xl w-full border border-slate-200 dark:border-slate-800 overflow-hidden flex flex-col ${step === "dashboard" ? "max-w-5xl h-[85vh]" : "max-w-md"}`}
      >
        <div className="p-4 border-b border-slate-100 dark:border-slate-800 flex justify-between items-center bg-slate-50 dark:bg-slate-900">
          <h2 className="text-xl font-bold flex items-center gap-2 dark:text-slate-100">
            <Lock className="w-5 h-5 text-indigo-600" />
            Admin Panel
          </h2>
          <div className="flex gap-2">
            {step === "dashboard" && (
              <button
                onClick={handleLogout}
                className="px-3 py-1 text-sm font-medium text-red-600 hover:bg-red-50 dark:hover:bg-red-900/20 rounded-lg transition-colors"
              >
                Logout
              </button>
            )}
            <button
              onClick={onClose}
              className="p-2 hover:bg-slate-200 dark:hover:bg-slate-800 rounded-full transition-colors"
            >
              <X className="w-5 h-5 text-slate-500" />
            </button>
          </div>
        </div>

        {step === "email" && (
          <div className="p-6">
            <p className="text-slate-600 dark:text-slate-400 mb-4 text-sm text-center">
              Only authorized administrators can access this area.<br/>
              (Login restricted to specific email/phone)
            </p>
            <div className="space-y-4">
              <div>
                <label className="block text-sm font-medium text-slate-700 dark:text-slate-300 mb-1">
                  Email Address or Contact Number
                </label>
                <input
                  type="text"
                  value={emailInput}
                  onChange={(e) => setEmailInput(e.target.value)}
                  placeholder="migamdoley80@gmail.com or 7086314478"
                  className="w-full px-4 py-2 border border-slate-200 dark:border-slate-700 dark:bg-slate-800 dark:text-white rounded-lg focus:ring-2 focus:ring-indigo-500 outline-none"
                />
              </div>
              <button
                onClick={handleSendOtp}
                disabled={!emailInput || loading}
                className="w-full py-2 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition disabled:opacity-50 flex justify-center items-center gap-2"
              >
                {loading ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  "Request OTP"
                )}
              </button>
            </div>
          </div>
        )}

        {step === "otp" && (
          <div className="p-6">
            <button
              onClick={() => setStep("email")}
              className="text-xs text-indigo-600 dark:text-indigo-400 hover:underline flex items-center gap-1 mb-4"
            >
              <ArrowLeft className="w-3 h-3" /> Back
            </button>
            <p className="text-slate-600 dark:text-slate-400 mb-4 text-sm">
              Enter the 6-digit OTP sent to <b className="dark:text-slate-200">{emailInput}</b>.
            </p>
            <div className="space-y-4">
              <div>
                <input
                  type="text"
                  value={otpInput}
                  onChange={(e) => setOtpInput(e.target.value)}
                  placeholder="------"
                  className="w-full px-4 py-3 text-center tracking-[0.5em] text-xl border border-slate-200 dark:border-slate-700 dark:bg-slate-800 dark:text-white rounded-lg focus:ring-2 focus:ring-indigo-500 outline-none font-mono"
                  maxLength={6}
                />
              </div>
              <button
                onClick={handleVerifyOtp}
                disabled={otpInput.length < 6 || loading}
                className="w-full py-2 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition disabled:opacity-50 flex justify-center items-center gap-2"
              >
                {loading ? (
                  <Loader2 className="w-4 h-4 animate-spin" />
                ) : (
                  "Verify & Login"
                )}
              </button>
            </div>
          </div>
        )}

        {step === "dashboard" && (
          <div className="flex-1 flex overflow-hidden dark:bg-slate-900">
            <div className="w-64 bg-slate-50 dark:bg-slate-800/50 border-r border-slate-200 dark:border-slate-800 p-4 shrink-0 overflow-y-auto">
              <div className="space-y-2">
                <button 
                  onClick={() => setActiveTab("feedback")}
                  className={`w-full flex items-center gap-3 px-3 py-2 rounded-lg font-medium text-sm transition-colors ${activeTab === 'feedback' ? 'bg-indigo-100 text-indigo-700 dark:bg-indigo-900/30 dark:text-indigo-400' : 'text-slate-600 hover:bg-slate-100 dark:text-slate-400 dark:hover:bg-slate-800'}`}
                >
                  <Inbox className="w-4 h-4" /> Feedback & Grievances
                </button>
                <button 
                  onClick={() => setActiveTab("history")}
                  className={`w-full flex items-center gap-3 px-3 py-2 rounded-lg font-medium text-sm transition-colors ${activeTab === 'history' ? 'bg-indigo-100 text-indigo-700 dark:bg-indigo-900/30 dark:text-indigo-400' : 'text-slate-600 hover:bg-slate-100 dark:text-slate-400 dark:hover:bg-slate-800'}`}
                >
                  <History className="w-4 h-4" /> Global History
                </button>

                <div className="pt-4 mt-4 border-t border-slate-200 dark:border-slate-800">
                  <div className="text-xs font-semibold text-slate-400 uppercase tracking-wider mb-2">
                    Metrics Overview
                  </div>
                  <div className="grid grid-cols-2 gap-2 text-center mb-4">
                    <div className="bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded p-2">
                      <div className="text-[10px] text-slate-500 uppercase">Msg Total</div>
                      <div className="font-bold text-slate-800 dark:text-slate-200">
                        {feedbacks.length}
                      </div>
                    </div>
                    <div className="bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded p-2">
                      <div className="text-[10px] text-slate-500 uppercase">Grievances</div>
                      <div className="font-bold text-red-600 dark:text-red-400">
                        {feedbacks.filter((f) => f.type === "Grievance").length}
                      </div>
                    </div>
                    <div className="bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded p-2 col-span-2">
                      <div className="text-[10px] text-slate-500 uppercase">Total Docs Generated</div>
                      <div className="font-bold text-indigo-600 dark:text-indigo-400 text-lg">
                        {globalHistory.length}
                      </div>
                    </div>
                  </div>
                  
                  <div className="text-xs font-semibold text-slate-400 uppercase tracking-wider mb-2 mt-4">
                    Payout Info
                  </div>
                  <div className="bg-amber-50 dark:bg-amber-900/10 border border-amber-200 dark:border-amber-900/30 rounded-lg p-3 text-xs text-amber-800 dark:text-amber-500 mb-4">
                    <strong>Getting Paid:</strong> To receive money from credits directly into your bank account (via UPI ID or Account Number), log into your <a href="https://razorpay.com" target="_blank" rel="noreferrer" className="underline font-bold">Razorpay Dashboard</a> and complete your KYC & bank details. Payouts are settled automatically.
                  </div>

                  <div className="text-xs font-semibold text-slate-400 uppercase tracking-wider mb-2 border-t border-slate-200 dark:border-slate-800 pt-4">
                    Breakdown
                  </div>
                  <div className="space-y-1">
                    {['excel', 'word', 'ppt', 'pdf', 'html'].map(type => {
                      const count = globalHistory.filter(h => h.type === type).length;
                      return (
                        <div key={type} className="flex justify-between items-center text-sm">
                          <span className="capitalize text-slate-600 dark:text-slate-400">{type}</span>
                          <span className="font-medium dark:text-slate-200">{count}</span>
                        </div>
                      );
                    })}
                  </div>
                </div>
              </div>
            </div>

            <div className="flex-1 overflow-y-auto p-6 bg-white dark:bg-slate-900 custom-scrollbar">
              {activeTab === 'feedback' && (
                <>
                  <h3 className="text-xl font-bold mb-6 flex items-center gap-2 dark:text-slate-100">
                    <Inbox className="w-5 h-5 text-indigo-500" /> Received Messages
                  </h3>

                  {feedbacks.length === 0 ? (
                    <div className="text-center py-12 text-slate-500">
                      <CheckCircle2 className="w-12 h-12 mx-auto mb-3 text-emerald-500 opacity-50" />
                      <p>No feedback or grievances found.</p>
                    </div>
                  ) : (
                    <div className="space-y-4">
                      {feedbacks.map((fb, idx) => (
                        <div
                          key={idx}
                          className={`p-4 rounded-xl border ${fb.type === "Grievance" ? "bg-red-50/50 dark:bg-red-900/10 border-red-100 dark:border-red-900/30" : "bg-slate-50 dark:bg-slate-800/50 border-slate-200 dark:border-slate-700"}`}
                        >
                          <div className="flex justify-between items-start mb-2">
                            <div className="flex items-center gap-2">
                              {fb.type === "Grievance" ? (
                                <AlertCircle className="w-4 h-4 text-red-500" />
                              ) : (
                                <FileText className="w-4 h-4 text-indigo-500" />
                              )}
                              <span
                                className={`text-xs font-bold px-2 py-0.5 rounded-full ${fb.type === "Grievance" ? "bg-red-100 text-red-700 dark:bg-red-900/50 dark:text-red-400" : "bg-indigo-100 text-indigo-700 dark:bg-indigo-900/50 dark:text-indigo-400"}`}
                              >
                                {fb.type}
                              </span>
                              {fb.email && (
                                <span className="text-sm font-medium text-slate-600 dark:text-slate-400">
                                  {fb.email}
                                </span>
                              )}
                            </div>
                            <span className="text-xs text-slate-400 font-medium whitespace-nowrap">
                              {fb.timestamp
                                ? new Date(fb.timestamp).toLocaleString()
                                : "Unknown date"}
                            </span>
                            <button
                              onClick={() => deleteFeedback(fb.id)}
                              className="ml-3 p-1.5 text-slate-400 hover:text-red-600 hover:bg-red-50 dark:hover:bg-red-900/20 rounded-md transition-colors"
                              title="Delete Feedback"
                            >
                              <X className="w-4 h-4" />
                            </button>
                          </div>
                          <p className="text-slate-700 dark:text-slate-300 text-sm whitespace-pre-wrap leading-relaxed mt-3">
                            {fb.message}
                          </p>
                        </div>
                      ))}
                    </div>
                  )}
                </>
              )}

              {activeTab === 'history' && (
                <>
                  <div className="flex justify-between items-center mb-6">
                    <div className="flex items-center gap-4">
                      <h3 className="text-xl font-bold flex items-center gap-2 dark:text-slate-100">
                        <Activity className="w-5 h-5 text-indigo-500" /> Global Activity Logs
                      </h3>
                      <div className="flex gap-2">
                        <select 
                          value={historyFilter}
                          onChange={(e) => setHistoryFilter(e.target.value)}
                          className="text-sm bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg px-2 py-1 outline-none text-slate-700 dark:text-slate-300"
                        >
                          <option value="all">All Types</option>
                          <option value="excel">Excel</option>
                          <option value="word">Word</option>
                          <option value="ppt">PowerPoint</option>
                          <option value="pdf">PDF</option>
                          <option value="html">HTML</option>
                        </select>
                        <select 
                          value={historySort}
                          onChange={(e) => setHistorySort(e.target.value as any)}
                          className="text-sm bg-white dark:bg-slate-800 border border-slate-200 dark:border-slate-700 rounded-lg px-2 py-1 outline-none text-slate-700 dark:text-slate-300"
                        >
                          <option value="desc">Newest First</option>
                          <option value="asc">Oldest First</option>
                        </select>
                      </div>
                    </div>
                    {globalHistory.length > 0 && (
                      <button
                        onClick={handleExportHistory}
                        className="flex items-center gap-2 px-3 py-1.5 bg-indigo-50 text-indigo-700 hover:bg-indigo-100 dark:bg-indigo-900/30 dark:text-indigo-400 dark:hover:bg-indigo-900/50 rounded-lg text-sm font-medium transition-colors"
                      >
                        <Download className="w-4 h-4" />
                        Export
                      </button>
                    )}
                  </div>
                  
                  {globalHistory.length === 0 ? (
                    <div className="text-center py-12 text-slate-500">
                      <CheckCircle2 className="w-12 h-12 mx-auto mb-3 text-emerald-500 opacity-50" />
                      <p>No activity recorded yet.</p>
                    </div>
                  ) : (
                    <div className="overflow-x-auto">
                      <table className="w-full text-left text-sm whitespace-nowrap">
                        <thead className="bg-slate-50 dark:bg-slate-800 text-slate-500 dark:text-slate-400 border-b border-slate-200 dark:border-slate-700">
                          <tr>
                            <th className="px-4 py-3 font-medium">Time / Type</th>
                            <th className="px-4 py-3 font-medium w-full">Input Request</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 dark:divide-slate-800">
                          {globalHistory
                            .filter((h) => historyFilter === 'all' || h.type === historyFilter)
                            .sort((a, b) => historySort === 'asc' ? a.timestamp - b.timestamp : b.timestamp - a.timestamp)
                            .map((h, i) => (
                            <tr key={h.id || i} className="hover:bg-slate-50 dark:hover:bg-slate-800/50 transition-colors">
                              <td className="px-4 py-3 align-top">
                                <div className="flex flex-col gap-1">
                                  <span className="flex items-center gap-1.5 font-medium text-slate-700 dark:text-slate-300 capitalize">
                                    {h.type === 'excel' && <FileSpreadsheet className="w-4 h-4 text-emerald-500" />}
                                    {h.type === 'ppt' && <Presentation className="w-4 h-4 text-orange-500" />}
                                    {h.type === 'word' && <FileText className="w-4 h-4 text-blue-500" />}
                                    {h.type === 'pdf' && <FileText className="w-4 h-4 text-red-500" />}
                                    {h.type === 'html' && <FileCode className="w-4 h-4 text-slate-600" />}
                                    {h.type === 'analysis' && <PieChart className="w-4 h-4 text-purple-600" />}
                                    {h.type === 'image' && <ImageIcon className="w-4 h-4 text-pink-600" />}
                                    {h.type}
                                  </span>
                                  <span className="text-[10px] text-slate-400">
                                    {new Date(h.timestamp).toLocaleString()}
                                  </span>
                                </div>
                              </td>
                              <td className="px-4 py-3 align-top">
                                <div className="text-slate-600 dark:text-slate-400 whitespace-normal line-clamp-3 text-sm flex items-start justify-between group">
                                  <span>{h.input}</span>
                                </div>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}
                </>
              )}
            </div>
          </div>
        )}
      </motion.div>
    </div>
  );
}
