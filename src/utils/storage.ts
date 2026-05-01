import { db as firestoreDb } from '../firebase';
import { collection, doc, setDoc } from 'firebase/firestore';

export const initDB = (): Promise<IDBDatabase> => {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('EdocDB', 1);
    request.onerror = () => reject(request.error);
    request.onsuccess = () => resolve(request.result);
    request.onupgradeneeded = (e: any) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains('history')) {
        db.createObjectStore('history', { keyPath: 'id' });
      }
    };
  });
};

export const saveHistoryToDB = async (history: any[]): Promise<void> => {
  const db = await initDB();
  
  // Also push newly generated items to Firebase for the admin panel
  // We only push the newest items (those generated in the current session)
  const syncToFirebase = async () => {
    try {
       // We only sync the top item to avoid writing the entire DB every time
       if (history.length > 0) {
         const latest = history[0];
         // Only save data strings, not full images to save space in Firestore
         const firestoreItem = { ...latest };
         
         // Fix Firebase undefined error by removing missing props
         Object.keys(firestoreItem).forEach(key => {
           if (firestoreItem[key] === undefined) {
             delete firestoreItem[key];
           }
         });
         
         // Remove image as it's too large
         if ('imageUrl' in firestoreItem) {
           delete firestoreItem.imageUrl; 
         }
         
         // Stringify the parsedData so it fits in Firestore easily
         firestoreItem.parsedData = JSON.stringify(latest.parsedData);
         if (firestoreItem.parsedData.length > 100000) {
            firestoreItem.parsedData = 'Data too large, truncated.';
         }
         await setDoc(doc(firestoreDb, 'history', latest.id), firestoreItem);
       }
    } catch(e) { console.error("Firebase sync error", e) }
  };
  
  syncToFirebase();

  return new Promise((resolve, reject) => {
    const transaction = db.transaction('history', 'readwrite');
    const store = transaction.objectStore('history');
    
    // Clear existing to replace with new array
    const clearRequest = store.clear();
    clearRequest.onsuccess = () => {
      let completed = 0;
      if (history.length === 0) {
        resolve();
        return;
      }
      history.forEach(item => {
        const addRequest = store.add(item);
        addRequest.onsuccess = () => {
          completed++;
          if (completed === history.length) resolve();
        };
        addRequest.onerror = () => reject(addRequest.error);
      });
    };
    clearRequest.onerror = () => reject(clearRequest.error);
  });
};

export const loadHistoryFromDB = async (): Promise<any[]> => {
  const db = await initDB();
  return new Promise((resolve, reject) => {
    const transaction = db.transaction('history', 'readonly');
    const store = transaction.objectStore('history');
    const request = store.getAll();
    request.onsuccess = () => {
      // Sort by timestamp descending
      const result = request.result || [];
      result.sort((a, b) => b.timestamp - a.timestamp);
      resolve(result);
    };
    request.onerror = () => reject(request.error);
  });
};
