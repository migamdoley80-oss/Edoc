import React, { useState, useEffect } from 'react';
import { db, auth } from '../firebase';
import { collection, query, getDocs, doc, deleteDoc, orderBy } from 'firebase/firestore';
import { onAuthStateChanged, signInWithPopup, GoogleAuthProvider, signOut } from 'firebase/auth';
import { Trash2, LogOut, ArrowLeft, Loader2, FileText, Activity, MessageSquare } from 'lucide-react';

const ADMIN_EMAIL = 'migamdoley80@gmail.com';

const Admin = () => {
  const [user, setUser] = useState<any>(null);
  const [loading, setLoading] = useState(true);
  const [documents, setDocuments] = useState<any[]>([]);
  const [feedback, setFeedback] = useState<any[]>([]);
  const [activeTab, setActiveTab] = useState<'docs' | 'feedback'>('docs');
  const [stats, setStats] = useState({ totalDocs: 0, excel: 0, word: 0, ppt: 0, pdf: 0, html: 0, analysis: 0 });

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (currentUser) => {
      setUser(currentUser);
      setLoading(false);
      if (currentUser?.email === ADMIN_EMAIL) {
        fetchData();
        fetchFeedback();
      }
    });
    return () => unsubscribe();
  }, []);

  const login = async () => {
    const provider = new GoogleAuthProvider();
    try {
      await signInWithPopup(auth, provider);
    } catch (error) {
      console.error(error);
    }
  };

  const logout = () => signOut(auth);

  const fetchData = async () => {
    try {
      const q = query(collection(db, 'history'), orderBy('timestamp', 'desc'));
      const querySnapshot = await getDocs(q);
      const docs: any[] = [];
      const newStats = { totalDocs: 0, excel: 0, word: 0, ppt: 0, pdf: 0, html: 0, analysis: 0 };
      
      querySnapshot.forEach((docSnap) => {
        const data = docSnap.data();
        docs.push({ id: docSnap.id, ...data });
        
        newStats.totalDocs++;
        if (data.type in newStats) {
          (newStats as any)[data.type]++;
        }
      });
      
      setDocuments(docs);
      setStats(newStats);
    } catch (error) {
      console.error("Error fetching data:", error);
    }
  };

  const fetchFeedback = async () => {
    try {
      const q = query(collection(db, 'feedback'), orderBy('timestamp', 'desc'));
      const querySnapshot = await getDocs(q);
      const fb: any[] = [];
      querySnapshot.forEach((docSnap) => {
        fb.push({ id: docSnap.id, ...docSnap.data() });
      });
      setFeedback(fb);
    } catch (error) {
      console.error("Error fetching feedback:", error);
    }
  };

  const handleDelete = async (id: string, collectionName: string = 'history') => {
    if (window.confirm('Are you sure you want to delete this record?')) {
      await deleteDoc(doc(db, collectionName, id));
      if (collectionName === 'history') fetchData();
      else fetchFeedback();
    }
  };

  if (loading) return <div className="min-h-screen flex items-center justify-center"><Loader2 className="w-8 h-8 animate-spin" /></div>;

  if (!user) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50">
        <div className="bg-white p-8 rounded-2xl shadow-xl text-center max-w-sm w-full">
          <h1 className="text-2xl font-bold mb-6">Admin Panel</h1>
          <button onClick={login} className="w-full bg-indigo-600 text-white font-medium py-3 rounded-xl hover:bg-indigo-700 transition">
            Sign in with Google
          </button>
        </div>
      </div>
    );
  }

  if (user.email !== ADMIN_EMAIL) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50">
        <div className="bg-white p-8 rounded-2xl shadow-xl text-center max-w-sm w-full">
          <h1 className="text-2xl font-bold text-red-600 mb-2">Access Denied</h1>
          <p className="text-slate-600 mb-6">You do not have permission to view this page.</p>
          <button onClick={logout} className="w-full bg-slate-200 text-slate-800 font-medium py-3 rounded-xl hover:bg-slate-300 transition">
            Sign Out
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 p-6 font-sans text-slate-900">
      <div className="max-w-6xl mx-auto space-y-6">
        
        {/* Header */}
        <div className="flex justify-between items-center bg-white p-4 rounded-2xl shadow-sm">
          <div className="flex items-center gap-4">
            <a href="/" className="p-2 hover:bg-slate-100 rounded-lg"><ArrowLeft className="w-5 h-5" /></a>
            <h1 className="text-xl font-bold">Edoc Admin Dashboard</h1>
          </div>
          <button onClick={logout} className="flex items-center gap-2 text-slate-600 hover:text-red-600 px-4 py-2 rounded-lg hover:bg-slate-100 transition">
            <LogOut className="w-4 h-4" /> Sign out
          </button>
        </div>

        {/* Stats */}
        <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
           {Object.keys(stats).map(key => (
             <div key={key} className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 flex flex-col justify-center items-center text-center">
               <div className="text-sm font-semibold text-slate-500 uppercase mb-1">{key === 'totalDocs' ? 'Total Documents' : key}</div>
               <div className="text-3xl font-bold text-indigo-600">{(stats as any)[key]}</div>
             </div>
           ))}
        </div>

        {/* Data Table */}
        <div className="bg-white rounded-2xl shadow-sm overflow-hidden border border-slate-100">
          <div className="p-4 border-b border-slate-100 bg-slate-50 flex justify-between items-center">
            <div className="flex items-center gap-4">
              <button 
                onClick={() => setActiveTab('docs')}
                className={`font-semibold flex items-center gap-2 px-3 py-1.5 rounded-lg transition-colors ${activeTab === 'docs' ? 'bg-indigo-100 text-indigo-700' : 'text-slate-500 hover:bg-slate-200'}`}
              >
                <Activity className="w-4 h-4"/> Generations
              </button>
              <button 
                onClick={() => setActiveTab('feedback')}
                className={`font-semibold flex items-center gap-2 px-3 py-1.5 rounded-lg transition-colors ${activeTab === 'feedback' ? 'bg-indigo-100 text-indigo-700' : 'text-slate-500 hover:bg-slate-200'}`}
              >
                <MessageSquare className="w-4 h-4"/> Feedback
              </button>
            </div>
          </div>
          
          <div className="overflow-x-auto">
            {activeTab === 'docs' ? (
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 text-slate-500">
                  <tr>
                    <th className="p-4 font-medium">Date</th>
                    <th className="p-4 font-medium">Type</th>
                    <th className="p-4 font-medium">User Input</th>
                    <th className="p-4 font-medium text-right">Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {documents.map(doc => (
                    <tr key={doc.id} className="hover:bg-slate-50">
                      <td className="p-4 text-slate-600 whitespace-nowrap">
                        {new Date(doc.timestamp).toLocaleString()}
                      </td>
                      <td className="p-4">
                        <span className="bg-indigo-50 text-indigo-700 px-2 py-1 rounded-md text-xs font-semibold uppercase">{doc.type}</span>
                      </td>
                      <td className="p-4 text-slate-600 max-w-md truncate">
                        {doc.data}
                      </td>
                      <td className="p-4 text-right">
                        <button onClick={() => handleDelete(doc.id, 'history')} className="text-red-400 hover:text-red-600 p-2 hover:bg-red-50 rounded-lg transition">
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </td>
                    </tr>
                  ))}
                  {documents.length === 0 && (
                    <tr>
                      <td colSpan={4} className="p-8 text-center text-slate-500">No documents generated yet.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            ) : (
              <table className="w-full text-left text-sm">
                <thead className="bg-slate-50 text-slate-500">
                  <tr>
                    <th className="p-4 font-medium">Date</th>
                    <th className="p-4 font-medium">Type</th>
                    <th className="p-4 font-medium">Email</th>
                    <th className="p-4 font-medium">Message</th>
                    <th className="p-4 font-medium text-right">Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {feedback.map(item => (
                    <tr key={item.id} className="hover:bg-slate-50">
                      <td className="p-4 text-slate-600 whitespace-nowrap">
                        {new Date(item.timestamp).toLocaleString()}
                      </td>
                      <td className="p-4">
                        <span className={`px-2 py-1 rounded-md text-xs font-semibold uppercase ${item.type === 'Grievance' ? 'bg-red-50 text-red-700' : 'bg-green-50 text-green-700'}`}>{item.type}</span>
                      </td>
                      <td className="p-4 text-slate-600">
                        {item.email || '-'}
                      </td>
                      <td className="p-4 text-slate-800 break-words max-w-sm">
                        {item.message}
                      </td>
                      <td className="p-4 text-right">
                        <button onClick={() => handleDelete(item.id, 'feedback')} className="text-red-400 hover:text-red-600 p-2 hover:bg-red-50 rounded-lg transition">
                          <Trash2 className="w-4 h-4" />
                        </button>
                      </td>
                    </tr>
                  ))}
                  {feedback.length === 0 && (
                    <tr>
                      <td colSpan={5} className="p-8 text-center text-slate-500">No feedback submitted yet.</td>
                    </tr>
                  )}
                </tbody>
              </table>
            )}
          </div>
        </div>

      </div>
    </div>
  );
};

export default Admin;
