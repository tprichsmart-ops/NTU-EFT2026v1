import React, { useState, useEffect, useCallback, useMemo } from 'react';
import { initializeApp } from 'firebase/app';
import { getAuth, signInAnonymously, signInWithCustomToken, onAuthStateChanged } from 'firebase/auth';
import { getFirestore, doc, collection, onSnapshot, setDoc, addDoc, updateDoc, deleteDoc, query, where, getDocs, runTransaction } from 'firebase/firestore';
import { ChevronRight, MapPin, X, Plus, Trash2, Edit, Save, Loader, AlertTriangle, Download, ChevronsDown, ChevronsUp } from 'lucide-react';

// --- Global Firebase Configuration and Utility Functions ---

const appId = typeof __app_id !== 'undefined' ? __app_id : 'ntu-strategy-default-app';
const firebaseConfig = typeof __firebase_config !== 'undefined' ? JSON.parse(__firebase_config) : {};
const initialAuthToken = typeof __initial_auth_token !== 'undefined' ? __initial_auth_token : null;

// Helper to safely stringify and parse complex objects for Firestore (e.g., nested arrays)
const safeStringify = (data) => JSON.stringify(data);
const safeParse = (data) => {
  try {
    return JSON.parse(data);
  } catch (e) {
    return data;
  }
};

// --- Initial Data Structures for Defaults ---

const initialSettings = {
  buildings: [
    { name: '行政大樓', code: 'A1' },
    { name: '博雅教學館', code: 'B2' },
  ],
  machineTypes: ['彩色影印機', '黑白影印機', '複合列表機', '單工列表機'],
  equipmentDB: [
    { brand: 'HP', model: 'M479fdw', type: '複合列表機' },
    { brand: 'Canon', model: 'imageRUNNER DX C357i', type: '彩色影印機' },
  ],
  // New structures
  guidelines: [
    { id: 1, title: '學術/行政分組原則', content: '學術單位需確認是否為「獨立空間」。' },
    { id: 2, title: '本牌客戶結案原則', content: '一旦確認為本牌 (EIP 資料建立)，則該筆進攻對象結案。' },
  ],
  talkScripts: [
    { id: 3, title: '初次拜訪', content: '我們提供節能、高效率的設備，協助貴單位達成綠色採購目標。' },
    { id: 4, title: '設備汰換', content: '提供最新的複合機，搭配客製化維護合約，降低運營成本。' },
  ],
  areaMap: [],
  uploadedMapUrl: 'https://placehold.co/1200x600/3B82F6/FFFFFF?text=Upload+Your+Campus+Map',
};

// --- Custom Hook for Excel Export ---
const useExcelExport = () => {
  useEffect(() => {
    // Load SheetJS library dynamically
    if (typeof window.XLSX === 'undefined') {
      const script = document.createElement('script');
      script.src = "https://cdn.sheetjs.com/xlsx-0.20.2/package/dist/xlsx.full.min.js";
      document.head.appendChild(script);
    }
  }, []);

  const s2ab = (s) => {
    const buf = new ArrayBuffer(s.length);
    const view = new Uint8Array(buf);
    for (let i = 0; i < s.length; i++) view[i] = s.charCodeAt(i) & 0xFF;
    return buf;
  };

  const exportToExcel = (data, filename, sheetName = 'Sheet1', columnHeaders) => {
    if (typeof window.XLSX === 'undefined') {
      alert("Excel 匯出函式庫尚未載入，請稍候再試。");
      return;
    }

    // 1. Prepare data with headers (for clean output and order)
    const headerKeys = columnHeaders.map(h => h.key);
    const headerLabels = columnHeaders.map(h => h.label);

    const worksheetData = [
      headerLabels,
      ...data.map(row => headerKeys.map(key => {
        // Handle complex objects/arrays for display
        const value = row[key];
        if (Array.isArray(value)) {
          return value.map(item => typeof item === 'object' ? JSON.stringify(item) : item).join('; ');
        }
        return value !== undefined ? value : '';
      }))
    ];

    const ws = XLSX.utils.aoa_to_sheet(worksheetData);
    
    // 2. Simple styling: Adjust column widths
    const wscols = columnHeaders.map(h => ({ wch: h.width || 20 }));
    ws['!cols'] = wscols;

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'binary' });

    const blob = new Blob([s2ab(wbout)], { type: 'application/octet-stream' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${filename}_${new Date().toISOString().substring(0, 10)}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  };
  return exportToExcel;
};

// --- App Initialization and State Management ---

const App = () => {
  const [currentTab, setCurrentTab] = useState('targets');
  const [db, setDb] = useState(null);
  const [auth, setAuth] = useState(null);
  const [userId, setUserId] = useState(null);
  const [isLoading, setIsLoading] = useState(true);
  const [globalMessage, setGlobalMessage] = useState({ text: '', type: '' }); // type: 'success', 'error'
  
  const [appData, setAppData] = useState({
    units: [], // Public data
    // Private data (Settings, Map, Calendar)
    settings: initialSettings,
    schedules: [], // Block 2 - Calendar
    meetings: [], // Block 3 - Calendar
  });

  const exportToExcel = useExcelExport();

  // Firestore Paths
  const getUnitCollectionRef = useCallback((database) => collection(database, `artifacts/${appId}/public/data/units`), []);
  const getPrivateDocRef = useCallback((database, uid, collectionName, docId) => doc(database, `artifacts/${appId}/users/${uid}/${collectionName}/${docId}`), []);

  // 1. Firebase Initialization and Authentication
  useEffect(() => {
    try {
      if (Object.keys(firebaseConfig).length === 0) {
        setIsLoading(false);
        return;
      }

      const app = initializeApp(firebaseConfig);
      const database = getFirestore(app);
      const authentication = getAuth(app);
      // setLogLevel('Debug'); // Enable debug logging

      setDb(database);
      setAuth(authentication);

      const unsubscribe = onAuthStateChanged(authentication, async (user) => {
        if (!user) {
          try {
            if (initialAuthToken) {
              const credentials = await signInWithCustomToken(authentication, initialAuthToken);
              setUserId(credentials.user.uid);
            } else {
              const credentials = await signInAnonymously(authentication);
              setUserId(credentials.user.uid);
            }
          } catch (e) {
            console.error("Authentication failed:", e);
            setUserId(crypto.randomUUID());
          }
        } else {
          setUserId(user.uid);
        }
        setIsLoading(false);
      });

      return () => unsubscribe();
    } catch (error) {
      console.error("Firebase initialization failed:", error);
      setIsLoading(false);
    }
  }, []);

  // 2. Data Listeners (Units and Private Data)
  useEffect(() => {
    if (!db || !userId) return;

    // Listener for Public Units Data
    const unsubscribeUnits = onSnapshot(getUnitCollectionRef(db), (snapshot) => {
      const units = snapshot.docs.map(doc => ({
        id: doc.id,
        ...doc.data(),
        equipment: safeParse(doc.data().equipment || '[]'),
        history: safeParse(doc.data().history || '[]'),
        characteristics: doc.data().characteristics || [],
      }));
      setAppData(prev => ({ ...prev, units }));
    }, (error) => console.error("Error listening to units:", error));

    // Listener for Private Settings Data
    const settingsDocRef = getPrivateDocRef(db, userId, 'settings', 'params');
    const unsubscribeSettings = onSnapshot(settingsDocRef, (docSnap) => {
      if (docSnap.exists()) {
        const data = docSnap.data();
        setAppData(prev => ({
          ...prev,
          settings: {
            ...initialSettings,
            ...data,
            // Ensure array fields are parsed if they were stored as strings (though settings should be objects/arrays normally)
            guidelines: data.guidelines || initialSettings.guidelines,
            talkScripts: data.talkScripts || initialSettings.talkScripts,
            areaMap: data.areaMap || initialSettings.areaMap,
            uploadedMapUrl: data.uploadedMapUrl || initialSettings.uploadedMapUrl,
          },
          schedules: data.schedules || [],
          meetings: data.meetings || [],
        }));
      } else {
        // Initialize private data if doc doesn't exist
        setDoc(settingsDocRef, { 
            ...initialSettings,
            schedules: initialSettings.schedules || [],
            meetings: initialSettings.meetings || []
        }).catch(e => console.error("Error setting initial private data:", e));
      }
    }, (error) => console.error("Error listening to settings:", error));

    return () => {
      unsubscribeUnits();
      unsubscribeSettings();
    };
  }, [db, userId]);

  // Utility to update private data (settings, schedules, meetings)
  const updatePrivateData = async (fields) => {
    if (!db || !userId) return;
    try {
      const docRef = getPrivateDocRef(db, userId, 'settings', 'params');
      await updateDoc(docRef, fields);
      setGlobalMessage({ text: '資料更新成功！', type: 'success' });
    } catch (e) {
      console.error("Error updating private data:", e);
      setGlobalMessage({ text: `資料更新失敗: ${e.message}`, type: 'error' });
    }
  };

  // Unit CRUD Operations (Public)
  const updateUnit = async (id, data) => {
    if (!db) return;
    try {
      const docRef = doc(getUnitCollectionRef(db), id);
      const updateData = {};
      Object.keys(data).forEach(key => {
        if (['equipment', 'history'].includes(key) && Array.isArray(data[key])) {
          updateData[key] = safeStringify(data[key]);
        } else {
          updateData[key] = data[key];
        }
      });
      await updateDoc(docRef, updateData);
    } catch (e) {
      console.error("Error updating unit:", e);
    }
  };

  const deleteUnits = async (ids) => {
    if (!db) return;
    try {
      await Promise.all(ids.map(id => deleteDoc(doc(getUnitCollectionRef(db), id))));
    } catch (e) {
      console.error("Error deleting units:", e);
    }
  };

  // --- Print Button Removal: Logic removed as requested. ---

  const LoadingState = () => (
    <div className="flex flex-col items-center justify-center h-full min-h-[60vh] text-gray-500">
      <Loader className="w-8 h-8 animate-spin text-blue-500" />
      <p className="mt-4">正在載入戰情資料...</p>
      <p className="text-sm">使用者 ID: {userId || '等待驗證...'}</p>
    </div>
  );

  // --- Tab 1: 進攻行事曆 (Attack Calendar) ---
  const Tab1Calendar = () => {
    const totalUnits = appData.units.length;
    const currentClients = appData.units.filter(u => u.attackStatus === 'client').length;
    const settledNonClients = appData.units.filter(u => u.attackStatus === 'settled_non_client').length;

    const [isAddingSchedule, setIsAddingSchedule] = useState(false);
    const [isAddingMeeting, setIsAddingMeeting] = useState(false);
    const [scheduleCollapsed, setScheduleCollapsed] = useState(true); // Control collapse/expand
    const [selectedScheduleIds, setSelectedScheduleIds] = useState([]);
    const [selectedMeetingIds, setSelectedMeetingIds] = useState([]);


    // Schedule Table Data Transformation
    const scheduleTableData = useMemo(() => {
      const now = new Date();
      return appData.schedules.map(s => ({
        ...s,
        isExpired: s.scheduleDate && new Date(s.scheduleDate) < now,
      })).sort((a, b) => new Date(a.scheduleDate) - new Date(b.scheduleDate));
    }, [appData.schedules]);

    const filteredSchedules = scheduleTableData.filter(s => scheduleCollapsed ? !s.isExpired : true);


    // Excel Export Handlers
    const exportSchedules = () => {
      const headers = [
        { key: 'scheduleDate', label: '時程', width: 15 },
        { key: 'area', label: '區域', width: 10 },
        { key: 'personnel', label: '人數/家數/區域', width: 30 },
        { key: 'memo', label: '待辦&備忘', width: 40 },
        { key: 'resourceContent', label: '資源(配給內容)', width: 20 },
        { key: 'resourceMonth', label: '配給月份', width: 15 },
        { key: 'resourceAmount', label: '配給金額', width: 15 },
        { key: 'isExpired', label: '是否過期', width: 10 },
      ];
      exportToExcel(scheduleTableData, '進攻行事曆-排程', '排程', headers);
    };

    const exportMeetings = () => {
      const headers = [
        { key: 'date', label: '日期', width: 15 },
        { key: 'attendees', label: '與會人員', width: 20 },
        { key: 'summary', label: '總結', width: 40 },
        { key: 'todo', label: '待辦', width: 40 },
        { key: 'nextMeetingDate', label: '下次開會時間', width: 15 },
        { key: 'nextAttendees', label: '下次與會人員', width: 20 },
        { key: 'nextTopics', label: '下次議題', width: 30 },
      ];
      exportToExcel(appData.meetings, '進攻行事曆-會議紀錄', '戰勤會議紀錄', headers);
    };

    // Batch Delete Handlers
    const deleteSelectedSchedules = () => {
      if (selectedScheduleIds.length === 0) return;
      const updatedSchedules = appData.schedules.filter(s => !selectedScheduleIds.includes(s.id));
      updatePrivateData({ schedules: updatedSchedules });
      setSelectedScheduleIds([]);
    };

    const deleteSelectedMeetings = () => {
      if (selectedMeetingIds.length === 0) return;
      const updatedMeetings = appData.meetings.filter(m => !selectedMeetingIds.includes(m.id));
      updatePrivateData({ meetings: updatedMeetings });
      setSelectedMeetingIds([]);
    };

    // Table Row Component
    const ScheduleRow = ({ schedule, index, isEditing, setIsEditing }) => {
      const [editData, setEditData] = useState(schedule);

      const handleSave = () => {
        const updatedSchedules = appData.schedules.map(s => s.id === schedule.id ? editData : s);
        updatePrivateData({ schedules: updatedSchedules });
        setIsEditing(null);
      };

      return (
        <tr className={`bg-white border-b hover:bg-gray-50 ${schedule.isExpired ? 'opacity-50' : ''}`}>
          <td className="p-3">
            <input
              type="checkbox"
              checked={selectedScheduleIds.includes(schedule.id)}
              onChange={() => {
                setSelectedScheduleIds(prev =>
                  prev.includes(schedule.id) ? prev.filter(id => id !== schedule.id) : [...prev, schedule.id]
                );
              }}
              className="form-checkbox"
            />
          </td>
          <td className="p-3 text-sm font-medium text-gray-900">
            {isEditing === schedule.id ? <input type="date" value={editData.scheduleDate || ''} onChange={(e) => setEditData(p => ({ ...p, scheduleDate: e.target.value }))} className="form-input w-full" /> : schedule.scheduleDate}
          </td>
          <td className="p-3 text-sm text-gray-700 whitespace-nowrap">
            {isEditing === schedule.id ? <input type="text" value={editData.personnel || ''} onChange={(e) => setEditData(p => ({ ...p, personnel: e.target.value }))} className="form-input w-full" placeholder="人員/家數/區域" /> : `${schedule.personnel} / ${schedule.area || 'N/A'}`}
          </td>
          <td className="p-3 text-sm text-gray-700">
            {isEditing === schedule.id ? <textarea value={editData.memo || ''} onChange={(e) => setEditData(p => ({ ...p, memo: e.target.value }))} className="form-textarea w-full" placeholder="待辦&備忘" /> : schedule.memo}
          </td>
          <td className="p-3 text-sm text-gray-700">
            {isEditing === schedule.id ? <input type="text" value={editData.resourceContent || ''} onChange={(e) => setEditData(p => ({ ...p, resourceContent: e.target.value }))} className="form-input w-full" placeholder="配給內容" /> : editData.resourceContent}
          </td>
          <td className="p-3 text-sm text-gray-700 whitespace-nowrap">
            {isEditing === schedule.id ? <input type="month" value={editData.resourceMonth || ''} onChange={(e) => setEditData(p => ({ ...p, resourceMonth: e.target.value }))} className="form-input w-full" /> : editData.resourceMonth}
          </td>
          <td className="p-3 text-sm text-gray-700">
            {isEditing === schedule.id ? <input type="number" value={editData.resourceAmount || 0} onChange={(e) => setEditData(p => ({ ...p, resourceAmount: parseInt(e.target.value) || 0 }))} className="form-input w-full" /> : `$${editData.resourceAmount?.toLocaleString() || 0}`}
          </td>
          <td className="p-3 text-right whitespace-nowrap">
            {isEditing === schedule.id ? (
              <button onClick={handleSave} className="p-1 text-green-600 hover:text-green-800"><Save className="w-5 h-5" /></button>
            ) : (
              <button onClick={() => setIsEditing(schedule.id)} className="p-1 text-blue-600 hover:text-blue-800"><Edit className="w-5 h-5" /></button>
            )}
          </td>
        </tr>
      );
    };

    const MeetingRow = ({ meeting, index, isEditing, setIsEditing }) => {
      const [editData, setEditData] = useState(meeting);

      const handleSave = () => {
        const updatedMeetings = appData.meetings.map(m => m.id === meeting.id ? editData : m);
        updatePrivateData({ meetings: updatedMeetings });
        setIsEditing(null);
      };

      return (
        <tr className="bg-white border-b hover:bg-gray-50">
          <td className="p-3">
            <input
              type="checkbox"
              checked={selectedMeetingIds.includes(meeting.id)}
              onChange={() => {
                setSelectedMeetingIds(prev =>
                  prev.includes(meeting.id) ? prev.filter(id => id !== meeting.id) : [...prev, meeting.id]
                );
              }}
              className="form-checkbox"
            />
          </td>
          <td className="p-3 text-sm font-medium text-gray-900">
            {isEditing === meeting.id ? <input type="date" value={editData.date || ''} onChange={(e) => setEditData(p => ({ ...p, date: e.target.value }))} className="form-input w-full" /> : meeting.date}
          </td>
          <td className="p-3 text-sm text-gray-700">
            {isEditing === meeting.id ? <input type="text" value={editData.attendees || ''} onChange={(e) => setEditData(p => ({ ...p, attendees: e.target.value }))} className="form-input w-full" /> : editData.attendees}
          </td>
          <td className="p-3 text-sm text-gray-700">
            {isEditing === meeting.id ? <textarea value={editData.summary || ''} onChange={(e) => setEditData(p => ({ ...p, summary: e.target.value }))} className="form-textarea w-full" /> : editData.summary}
          </td>
          <td className="p-3 text-sm text-gray-700">
            {isEditing === meeting.id ? <textarea value={editData.todo || ''} onChange={(e) => setEditData(p => ({ ...p, todo: e.target.value }))} className="form-textarea w-full" /> : editData.todo}
          </td>
          <td className="p-3 text-sm text-gray-700 whitespace-nowrap">
            {isEditing === meeting.id ? <input type="date" value={editData.nextMeetingDate || ''} onChange={(e) => setEditData(p => ({ ...p, nextMeetingDate: e.target.value }))} className="form-input w-full" /> : editData.nextMeetingDate}
          </td>
          <td className="p-3 text-right whitespace-nowrap">
            {isEditing === meeting.id ? (
              <button onClick={handleSave} className="p-1 text-green-600 hover:text-green-800"><Save className="w-5 h-5" /></button>
            ) : (
              <button onClick={() => setIsEditing(meeting.id)} className="p-1 text-blue-600 hover:text-blue-800"><Edit className="w-5 h-5" /></button>
            )}
          </td>
        </tr>
      );
    };

    // Form Components
    const AddScheduleForm = () => {
      const [newSchedule, setNewSchedule] = useState({
        id: crypto.randomUUID(),
        scheduleDate: new Date().toISOString().substring(0, 10),
        personnel: '',
        area: '',
        memo: '',
        resourceContent: '',
        resourceMonth: new Date().toISOString().substring(0, 7),
        resourceAmount: 0,
      });

      const handleAdd = () => {
        if (!newSchedule.scheduleDate || !newSchedule.personnel) {
          alert('請填寫時程與人數/家數/區域。');
          return;
        }
        updatePrivateData({ schedules: [...appData.schedules, newSchedule] });
        setIsAddingSchedule(false);
      };

      return (
        <div className="p-4 border rounded-lg bg-yellow-50 space-y-3">
          <h4 className="font-semibold text-lg">新增排程</h4>
          <input type="date" value={newSchedule.scheduleDate} onChange={(e) => setNewSchedule(p => ({ ...p, scheduleDate: e.target.value }))} className="form-input w-full" title="時程" />
          <input type="text" value={newSchedule.personnel} onChange={(e) => setNewSchedule(p => ({ ...p, personnel: e.target.value }))} className="form-input w-full" placeholder="人數/家數/區域 (e.g. Joe/5家/A區)" />
          <input type="text" value={newSchedule.memo} onChange={(e) => setNewSchedule(p => ({ ...p, memo: e.target.value }))} className="form-input w-full" placeholder="待辦&備忘" />
          <div className="flex space-x-2">
            <input type="text" value={newSchedule.resourceContent} onChange={(e) => setNewSchedule(p => ({ ...p, resourceContent: e.target.value }))} className="form-input flex-grow" placeholder="配給內容" />
            <input type="month" value={newSchedule.resourceMonth} onChange={(e) => setNewSchedule(p => ({ ...p, resourceMonth: e.target.value }))} className="form-input w-32" title="配給月份" />
            <input type="number" value={newSchedule.resourceAmount} onChange={(e) => setNewSchedule(p => ({ ...p, resourceAmount: parseInt(e.target.value) || 0 }))} className="form-input w-24" placeholder="金額" />
          </div>
          <div className="flex justify-end space-x-2">
            <button onClick={() => setIsAddingSchedule(false)} className="btn-secondary">取消</button>
            <button onClick={handleAdd} className="btn-primary flex items-center"><Plus className="w-4 h-4 mr-1" /> 新增</button>
          </div>
        </div>
      );
    };

    const AddMeetingForm = () => {
      const [newMeeting, setNewMeeting] = useState({
        id: crypto.randomUUID(),
        date: new Date().toISOString().substring(0, 10),
        attendees: '',
        summary: '',
        todo: '',
        nextMeetingDate: '',
        nextAttendees: '',
        nextTopics: '',
      });

      const handleAdd = () => {
        if (!newMeeting.date || !newMeeting.summary) {
          alert('請填寫日期與會議總結。');
          return;
        }
        updatePrivateData({ meetings: [...appData.meetings, newMeeting] });
        setIsAddingMeeting(false);
      };

      return (
        <div className="p-4 border rounded-lg bg-blue-50 space-y-3">
          <h4 className="font-semibold text-lg">新增戰勤會議紀錄</h4>
          <input type="date" value={newMeeting.date} onChange={(e) => setNewMeeting(p => ({ ...p, date: e.target.value }))} className="form-input w-full" title="日期" />
          <input type="text" value={newMeeting.attendees} onChange={(e) => setNewMeeting(p => ({ ...p, attendees: e.target.value }))} className="form-input w-full" placeholder="與會人員" />
          <textarea value={newMeeting.summary} onChange={(e) => setNewMeeting(p => ({ ...p, summary: e.target.value }))} className="form-textarea w-full" placeholder="總結" />
          <textarea value={newMeeting.todo} onChange={(e) => setNewMeeting(p => ({ ...p, todo: e.target.value }))} className="form-textarea w-full" placeholder="待辦" />

          <h5 className="font-medium mt-3 text-gray-700">下次會議資訊</h5>
          <input type="date" value={newMeeting.nextMeetingDate} onChange={(e) => setNewMeeting(p => ({ ...p, nextMeetingDate: e.target.value }))} className="form-input w-full" title="下次開會時間" />
          <input type="text" value={newMeeting.nextAttendees} onChange={(e) => setNewMeeting(p => ({ ...p, nextAttendees: e.target.value }))} className="form-input w-full" placeholder="下次與會人員" />
          <input type="text" value={newMeeting.nextTopics} onChange={(e) => setNewMeeting(p => ({ ...p, nextTopics: e.target.value }))} className="form-input w-full" placeholder="下次議題" />

          <div className="flex justify-end space-x-2">
            <button onClick={() => setIsAddingMeeting(false)} className="btn-secondary">取消</button>
            <button onClick={handleAdd} className="btn-primary flex items-center"><Plus className="w-4 h-4 mr-1" /> 新增紀錄</button>
          </div>
        </div>
      );
    };

    const [editingScheduleId, setEditingScheduleId] = useState(null);
    const [editingMeetingId, setEditingMeetingId] = useState(null);

    return (
      <div className="space-y-8 p-4">
        <h2 className="text-3xl font-bold text-gray-800">進攻行事曆</h2>

        {/* 第一大塊: 狀態卡 */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
          <StatusCard title="進攻目標總家數" value={totalUnits} color="border-gray-500" />
          <StatusCard title="本牌客戶" value={currentClients} color="border-green-500" />
          <StatusCard title="已進攻暫定結案客戶" value={settledNonClients} color="border-red-500" />
        </div>

        {/* 第二大塊: 進攻排程表 */}
        <div className="bg-white p-6 rounded-xl shadow-xl">
          <h3 className="text-xl font-semibold mb-4 border-b pb-2 text-gray-700">進攻排程</h3>
          
          <div className="flex justify-between items-center mb-4 flex-wrap gap-2">
            {!isAddingSchedule && (
              <button onClick={() => setIsAddingSchedule(true)} className="btn-primary flex items-center"><Plus className="w-4 h-4 mr-1" /> 新增排程</button>
            )}
            <div className="flex space-x-2">
              <button onClick={() => setScheduleCollapsed(p => !p)} className="btn-secondary flex items-center">
                {scheduleCollapsed ? <ChevronsDown className="w-4 h-4 mr-1" /> : <ChevronsUp className="w-4 h-4 mr-1" />}
                {scheduleCollapsed ? '展開所有排程' : '收合已過期排程'}
              </button>
              <button onClick={deleteSelectedSchedules} disabled={selectedScheduleIds.length === 0} className="btn-danger flex items-center">
                <Trash2 className="w-4 h-4 mr-1" /> 批次刪除 ({selectedScheduleIds.length})
              </button>
              <button onClick={exportSchedules} className="btn-info flex items-center"><Download className="w-4 h-4 mr-1" /> 匯出 Excel</button>
            </div>
          </div>
          {isAddingSchedule && <AddScheduleForm />}

          <div className="overflow-x-auto mt-4">
            <table className="min-w-full divide-y divide-gray-200">
              <thead className="bg-gray-100">
                <tr>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">選取</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">時程</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">人數/家數/區域</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">待辦&備忘</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">資源(配給內容)</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">配給月份</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">配給金額</th>
                  <th className="p-3 text-right text-xs font-medium text-gray-500 uppercase tracking-wider">操作</th>
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-gray-200">
                {filteredSchedules.map((schedule, index) => (
                  <ScheduleRow
                    key={schedule.id}
                    schedule={schedule}
                    index={index}
                    isEditing={editingScheduleId}
                    setIsEditing={setEditingScheduleId}
                  />
                ))}
              </tbody>
            </table>
            {filteredSchedules.length === 0 && <p className="text-center text-gray-500 py-4">無排程紀錄。</p>}
          </div>
        </div>

        {/* 第三大塊: 戰勤會議紀錄 */}
        <div className="bg-white p-6 rounded-xl shadow-xl">
          <h3 className="text-xl font-semibold mb-4 border-b pb-2 text-gray-700">戰勤會議紀錄</h3>
          
          <div className="flex justify-between items-center mb-4 flex-wrap gap-2">
            {!isAddingMeeting && (
              <button onClick={() => setIsAddingMeeting(true)} className="btn-primary flex items-center"><Plus className="w-4 h-4 mr-1" /> 新增會議紀錄</button>
            )}
            <div className="flex space-x-2">
              <button onClick={deleteSelectedMeetings} disabled={selectedMeetingIds.length === 0} className="btn-danger flex items-center">
                <Trash2 className="w-4 h-4 mr-1" /> 批次刪除 ({selectedMeetingIds.length})
              </button>
              <button onClick={exportMeetings} className="btn-info flex items-center"><Download className="w-4 h-4 mr-1" /> 匯出 Excel</button>
            </div>
          </div>
          {isAddingMeeting && <AddMeetingForm />}

          <div className="overflow-x-auto mt-4">
            <table className="min-w-full divide-y divide-gray-200">
              <thead className="bg-gray-100">
                <tr>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">選取</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">日期</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">與會人員</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">總結</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">待辦</th>
                  <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">下次開會時間</th>
                  <th className="p-3 text-right text-xs font-medium text-gray-500 uppercase tracking-wider">操作</th>
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-gray-200">
                {appData.meetings.map((meeting, index) => (
                  <MeetingRow
                    key={meeting.id}
                    meeting={meeting}
                    index={index}
                    isEditing={editingMeetingId}
                    setIsEditing={setEditingMeetingId}
                  />
                ))}
              </tbody>
            </table>
            {appData.meetings.length === 0 && <p className="text-center text-gray-500 py-4">無會議紀錄。</p>}
          </div>
        </div>
      </div>
    );
  };


  // --- Tab 2: 攻擊準則 (Attack Guidelines) ---
  const Tab2Guidelines = () => {
    const { guidelines, talkScripts } = appData.settings;
    const [editingId, setEditingId] = useState(null);
    const [newGuideline, setNewGuideline] = useState({ title: '', content: '' });
    const [newTalkScript, setNewTalkScript] = useState({ title: '', content: '' });

    const handleUpdateSettings = async (field, value) => {
      // Use the utility function to update the settings document
      await updatePrivateData({ [field]: value });
      setEditingId(null);
    };

    const handleAddGuideline = () => {
      if (newGuideline.title && newGuideline.content) {
        handleUpdateSettings('guidelines', [...guidelines, { ...newGuideline, id: crypto.randomUUID() }]);
        setNewGuideline({ title: '', content: '' });
      }
    };

    const handleDeleteGuideline = (id) => {
      handleUpdateSettings('guidelines', guidelines.filter(g => g.id !== id));
    };

    const handleAddTalkScript = () => {
      if (newTalkScript.title && newTalkScript.content) {
        handleUpdateSettings('talkScripts', [...talkScripts, { ...newTalkScript, id: crypto.randomUUID() }]);
        setNewTalkScript({ title: '', content: '' });
      }
    };

    const handleDeleteTalkScript = (id) => {
      handleUpdateSettings('talkScripts', talkScripts.filter(t => t.id !== id));
    };

    return (
      <div className="space-y-8 p-4">
        <h2 className="text-3xl font-bold text-gray-800">攻擊準則 (新人培訓與話術)</h2>

        {/* 1. 核心進攻原則 */}
        <div className="bg-white p-6 rounded-xl shadow-xl space-y-6">
          <h3 className="text-xl font-semibold border-b pb-2 text-gray-700">核心進攻原則</h3>
          <div className="space-y-4">
            {guidelines.map(item => (
              <div key={item.id} className="p-4 bg-blue-50 rounded-lg border-l-4 border-blue-500 relative">
                {editingId === item.id ? (
                  <EditBlock
                    item={item}
                    field="guidelines"
                    onSave={handleUpdateSettings}
                    onCancel={() => setEditingId(null)}
                    collection={guidelines}
                  />
                ) : (
                  <>
                    <p className="font-bold text-lg text-blue-800">{item.title}</p>
                    <p className="text-gray-700 mt-2 whitespace-pre-wrap">{item.content}</p>
                    <div className="absolute top-2 right-2 flex space-x-1">
                      <button onClick={() => setEditingId(item.id)} className="text-blue-600 hover:text-blue-800 p-1"><Edit className="w-4 h-4" /></button>
                      <button onClick={() => handleDeleteGuideline(item.id)} className="text-red-600 hover:text-red-800 p-1"><Trash2 className="w-4 h-4" /></button>
                    </div>
                  </>
                )}
              </div>
            ))}
          </div>
          <div className="p-4 border border-blue-200 rounded-lg bg-white">
            <h4 className="font-semibold mb-2">新增原則</h4>
            <input type="text" value={newGuideline.title} onChange={(e) => setNewGuideline(p => ({ ...p, title: e.target.value }))} className="form-input w-full mb-2" placeholder="標題" />
            <textarea value={newGuideline.content} onChange={(e) => setNewGuideline(p => ({ ...p, content: e.target.value }))} className="form-textarea w-full mb-2" placeholder="內容" rows="2" />
            <button onClick={handleAddGuideline} className="btn-primary w-full flex items-center justify-center"><Plus className="w-4 h-4 mr-1" /> 新增原則</button>
          </div>
        </div>

        {/* 2. 標準話術庫 */}
        <div className="bg-white p-6 rounded-xl shadow-xl space-y-6">
          <h3 className="text-xl font-semibold border-b pb-2 text-gray-700">標準話術庫</h3>
          <div className="space-y-4">
            {talkScripts.map(item => (
              <div key={item.id} className="p-4 bg-green-50 rounded-lg border-l-4 border-green-500 relative">
                {editingId === item.id ? (
                  <EditBlock
                    item={item}
                    field="talkScripts"
                    onSave={handleUpdateSettings}
                    onCancel={() => setEditingId(null)}
                    collection={talkScripts}
                  />
                ) : (
                  <>
                    <p className="font-bold text-lg text-green-800">{item.title}</p>
                    <div className="p-3 mt-2 bg-white border border-green-200 rounded-md text-gray-800 whitespace-pre-wrap">
                      {item.content}
                    </div>
                    <div className="absolute top-2 right-2 flex space-x-1">
                      <button onClick={() => setEditingId(item.id)} className="text-blue-600 hover:text-blue-800 p-1"><Edit className="w-4 h-4" /></button>
                      <button onClick={() => handleDeleteTalkScript(item.id)} className="text-red-600 hover:text-red-800 p-1"><Trash2 className="w-4 h-4" /></button>
                    </div>
                  </>
                )}
              </div>
            ))}
          </div>
          <div className="p-4 border border-green-200 rounded-lg bg-white">
            <h4 className="font-semibold mb-2">新增話術</h4>
            <input type="text" value={newTalkScript.title} onChange={(e) => setNewTalkScript(p => ({ ...p, title: e.target.value }))} className="form-input w-full mb-2" placeholder="標題" />
            <textarea value={newTalkScript.content} onChange={(e) => setNewTalkScript(p => ({ ...p, content: e.target.value }))} className="form-textarea w-full mb-2" placeholder="話術內容" rows="3" />
            <button onClick={handleAddTalkScript} className="btn-primary w-full flex items-center justify-center"><Plus className="w-4 h-4 mr-1" /> 新增話術</button>
          </div>
        </div>
      </div>
    );
  };

  const EditBlock = ({ item, field, onSave, onCancel, collection }) => {
    const [editTitle, setEditTitle] = useState(item.title);
    const [editContent, setEditContent] = useState(item.content);

    const handleSave = () => {
      const updatedCollection = collection.map(i =>
        i.id === item.id ? { ...i, title: editTitle, content: editContent } : i
      );
      onSave(field, updatedCollection);
    };

    return (
      <div className="p-2 border border-yellow-500 bg-yellow-100 rounded-lg space-y-2">
        <input type="text" value={editTitle} onChange={(e) => setEditTitle(e.target.value)} className="form-input w-full font-bold text-lg" />
        <textarea value={editContent} onChange={(e) => setEditContent(e.target.value)} className="form-textarea w-full" rows="3" />
        <div className="flex justify-end space-x-2">
          <button onClick={onCancel} className="btn-secondary">取消</button>
          <button onClick={handleSave} className="btn-primary flex items-center"><Save className="w-4 h-4 mr-1" /> 儲存</button>
        </div>
      </div>
    );
  };

  // --- Tab 3: 進攻對象 & 地圖 (Attack Targets & Map) ---
  const Tab3TargetsMap = () => {
    const { units, settings } = appData;
    const { areaMap, uploadedMapUrl, buildings, equipmentDB } = settings;

    // Status Cards Data
    const totalUnits = units.length;
    const currentClients = units.filter(u => u.attackStatus === 'client').length;
    const adminUnits = units.filter(u => u.category === 'Administrative').length;
    const academicUnits = units.filter(u => u.category === 'Academic').length;
    const adminSubgroups = units.filter(u => u.category === 'Administrative' && u.subgroup === '獨立空間').length;
    const academicSubgroups = units.filter(u => u.category === 'Academic' && u.subgroup === '獨立空間').length;

    // Unit Overview and Search State
    const [isFilterCollapsed, setIsFilterCollapsed] = useState(true);
    const [filter, setFilter] = useState({ id: '', type: '', name: '', contact: '', phone: '', brand: '', model: '' });
    const [selectedUnitIds, setSelectedUnitIds] = useState([]);

    const filteredUnits = useMemo(() => {
      return units.filter(unit => {
        const equipmentJson = safeParse(unit.equipment);
        const hasMatchingEquipment = filter.brand || filter.model ?
          equipmentJson.some(eq =>
            (filter.brand === '' || eq.brand.includes(filter.brand)) &&
            (filter.model === '' || eq.model.includes(filter.model))
          ) : true;

        return (
          (filter.id === '' || unit.id.includes(filter.id)) &&
          (filter.type === '' || unit.category === filter.type) &&
          (filter.name === '' || unit.name.includes(filter.name)) &&
          (filter.contact === '' || unit.contactName.includes(filter.contact)) &&
          (filter.phone === '' || unit.contactPhone.includes(filter.phone)) &&
          hasMatchingEquipment
        );
      });
    }, [units, filter]);

    // Map Area Drawing State
    const [mapState, setMapState] = useState({
      isDrawing: false,
      start: null,
      current: null,
      areaCodeInput: '',
      uploadedFile: null,
    });

    const handleMapClick = (e) => {
      const rect = e.currentTarget.getBoundingClientRect();
      const x = (e.clientX - rect.left) / rect.width * 100;
      const y = (e.clientY - rect.top) / rect.height * 100;

      if (!mapState.isDrawing) {
        setMapState(p => ({ ...p, isDrawing: true, start: { x, y }, current: { x, y } }));
      } else {
        const { start, areaCodeInput } = mapState;
        if (!areaCodeInput) {
          alert('請輸入區域代表編號。');
          setMapState(p => ({ ...p, isDrawing: false, start: null, current: null }));
          return;
        }

        const newArea = {
          id: crypto.randomUUID(),
          code: areaCodeInput,
          x1: Math.min(start.x, x),
          y1: Math.min(start.y, y),
          x2: Math.max(start.x, x),
          y2: Math.max(start.y, y),
          unitCount: 0, // Placeholder
        };

        updatePrivateData({ areaMap: [...areaMap, newArea] });
        setMapState(p => ({ ...p, isDrawing: false, start: null, current: null, areaCodeInput: '' }));
      }
    };

    const handleMouseMove = (e) => {
      if (!mapState.isDrawing) return;
      const rect = e.currentTarget.getBoundingClientRect();
      const x = (e.clientX - rect.left) / rect.width * 100;
      const y = (e.clientY - rect.top) / rect.height * 100;
      setMapState(p => ({ ...p, current: { x, y } }));
    };

    const handleMapFileUpload = (event) => {
      const file = event.target.files[0];
      if (file) {
        const reader = new FileReader();
        reader.onloadend = () => {
          updatePrivateData({ uploadedMapUrl: reader.result });
          setMapState(p => ({ ...p, uploadedFile: null }));
        };
        reader.readAsDataURL(file);
      }
    };

    const deleteSelectedUnits = () => {
      if (window.confirm(`確定要刪除選取的 ${selectedUnitIds.length} 個進攻對象嗎？`)) {
        deleteUnits(selectedUnitIds);
        setSelectedUnitIds([]);
      }
    };

    const exportUnits = () => {
      const headers = [
        { key: 'name', label: '客戶名稱', width: 25 },
        { key: 'category', label: '類型', width: 10 },
        { key: 'subgroup', label: '分組', width: 10 },
        { key: 'contactName', label: '聯絡人', width: 15 },
        { key: 'contactPhone', label: '電話', width: 15 },
        { key: 'attackStatus', label: '進攻狀態', width: 15 },
        { key: 'buildingId', label: '棟別代號', width: 10 },
        { key: 'areaCode', label: '區域編號', width: 10 },
        { key: 'characteristics', label: '特性', width: 30 },
        { key: 'equipment', label: '設備清單', width: 50 },
        { key: 'history', label: '拜訪紀錄', width: 50 },
      ];
      exportToExcel(units, '進攻對象概覽', '對象清單', headers);
    };


    return (
      <div className="space-y-8 p-4">
        <h2 className="text-3xl font-bold text-gray-800">進攻對象與地圖戰情</h2>

        {/* 狀態卡 */}
        <div className="grid grid-cols-2 md:grid-cols-4 gap-4">
          <StatusCard title="總家數" value={totalUnits} color="border-gray-500" />
          <StatusCard title="本牌家數" value={currentClients} color="border-green-500" />
          <StatusCard title="行政單位總家數" value={adminUnits} color="border-purple-500" />
          <StatusCard title="學術單位總家數" value={academicUnits} color="border-red-500" />
        </div>

        {/* 單位分佈 */}
        <div className="bg-white p-6 rounded-xl shadow-md">
          <h3 className="text-xl font-semibold mb-4 border-b pb-2 text-gray-700">單位類別分佈 (獨立空間組數量)</h3>
          <div className="flex space-x-8">
            <div>
              <p className="font-bold text-lg text-purple-600">行政單位</p>
              <ul className="list-disc list-inside ml-4 text-gray-700">
                <li>總數: {adminUnits}</li>
                <li>獨立空間: {adminSubgroups}</li>
              </ul>
            </div>
            <div>
              <p className="font-bold text-lg text-red-600">學術單位</p>
              <ul className="list-disc list-inside ml-4 text-gray-700">
                <li>總數: {academicUnits}</li>
                <li>獨立空間: {academicSubgroups}</li>
              </ul>
            </div>
          </div>
        </div>

        {/* 地圖戰情室 */}
        <div className="bg-white p-6 rounded-xl shadow-md space-y-4">
          <h3 className="text-xl font-semibold mb-2 text-gray-700">校園地圖戰情室</h3>
          
          <div className="flex flex-wrap gap-4 items-center border-b pb-4">
            <label className="btn-primary cursor-pointer flex items-center">
              <input type="file" accept="image/*" className="hidden" onChange={handleMapFileUpload} />
              <MapPin className="w-4 h-4 mr-1" /> 上傳地圖圖片
            </label>
            <div className="flex items-center space-x-2">
              <input
                type="text"
                value={mapState.areaCodeInput}
                onChange={(e) => setMapState(p => ({ ...p, areaCodeInput: e.target.value }))}
                className="form-input w-24"
                placeholder="區域編號"
                disabled={mapState.isDrawing}
              />
              <button
                onClick={() => setMapState(p => ({ ...p, isDrawing: !p.isDrawing, start: null, current: null }))}
                className={`btn-secondary ${mapState.isDrawing ? 'bg-red-500 text-white' : ''}`}
                disabled={!uploadedMapUrl}
              >
                {mapState.isDrawing ? '點擊第二次確定區域' : '開始圈選區域'}
              </button>
            </div>
            {mapState.isDrawing && <p className="text-sm text-red-600">請在地圖上點擊兩次以定義區域 ({mapState.areaCodeInput})</p>}
          </div>

          <div
            className={`relative w-full aspect-[2/1] bg-gray-200 border-4 border-gray-300 rounded-lg overflow-hidden transition-all duration-300 ${mapState.isDrawing ? 'cursor-crosshair border-red-500 shadow-xl' : 'cursor-default'}`}
            onClick={handleMapClick}
            onMouseMove={handleMouseMove}
            style={{
              backgroundImage: `url(${uploadedMapUrl})`,
              backgroundSize: 'cover',
              backgroundPosition: 'center',
            }}
          >
            {/* Display Existing Areas */}
            {areaMap.map(area => {
              const unitInArea = units.filter(u => u.areaCode === area.code).length;
              const x = Math.min(area.x1, area.x2);
              const y = Math.min(area.y1, area.y2);
              const width = Math.abs(area.x2 - area.x1);
              const height = Math.abs(area.y2 - area.y1);

              return (
                <div
                  key={area.id}
                  className="absolute border-2 border-red-500 bg-red-500 bg-opacity-30 transition-all duration-200 hover:border-red-800 hover:bg-opacity-50 group"
                  style={{
                    left: `${x}%`,
                    top: `${y}%`,
                    width: `${width}%`,
                    height: `${height}%`,
                  }}
                  title={`區域編號: ${area.code}, 客戶數: ${unitInArea}`}
                >
                  <span className="absolute top-0 left-0 bg-red-600 text-white text-xs px-2 py-0.5 rounded-br-lg font-bold">
                    {area.code} ({unitInArea} 客戶)
                  </span>
                  <button
                    className="absolute top-0 right-0 p-0.5 bg-gray-800 text-white rounded-full opacity-0 group-hover:opacity-100 transition"
                    onClick={(e) => { e.stopPropagation(); updatePrivateData({ areaMap: areaMap.filter(a => a.id !== area.id) }); }}
                    title="刪除區域"
                  >
                    <X className="w-3 h-3" />
                  </button>
                </div>
              );
            })}

            {/* Display Current Drawing Box */}
            {mapState.isDrawing && mapState.start && mapState.current && (
              <div
                className="absolute border-2 border-dashed border-yellow-400 bg-yellow-400 bg-opacity-30"
                style={{
                  left: `${Math.min(mapState.start.x, mapState.current.x)}%`,
                  top: `${Math.min(mapState.start.y, mapState.current.y)}%`,
                  width: `${Math.abs(mapState.start.x - mapState.current.x)}%`,
                  height: `${Math.abs(mapState.start.y - mapState.current.y)}%`,
                }}
              ></div>
            )}
          </div>
        </div>

        {/* 客戶概覽與篩選 */}
        <div className="bg-white p-6 rounded-xl shadow-xl space-y-4">
          <div className="flex justify-between items-center border-b pb-2">
            <h3 className="text-xl font-semibold text-gray-700">進攻對象概覽 ({filteredUnits.length} 筆)</h3>
            <button onClick={() => setIsFilterCollapsed(p => !p)} className="text-blue-600 hover:text-blue-800 text-sm flex items-center">
              {isFilterCollapsed ? '展開篩選' : '收合篩選'}
              {isFilterCollapsed ? <ChevronsDown className="w-4 h-4 ml-1" /> : <ChevronsUp className="w-4 h-4 ml-1" />}
            </button>
          </div>

          {/* 篩選條件區塊 (可收合) */}
          <div className={`transition-all duration-300 overflow-hidden ${isFilterCollapsed ? 'max-h-0 opacity-0' : 'max-h-96 opacity-100 p-4 border rounded-lg bg-gray-50'}`}>
            <div className="grid grid-cols-2 md:grid-cols-4 lg:grid-cols-6 gap-4">
              <FilterInput label="客編 (ID)" value={filter.id} onChange={(e) => setFilter(p => ({ ...p, id: e.target.value }))} />
              <FilterSelect label="類型" value={filter.type} onChange={(e) => setFilter(p => ({ ...p, type: e.target.value }))}>
                <option value="">全部</option>
                <option value="Administrative">行政</option>
                <option value="Academic">學術</option>
              </FilterSelect>
              <FilterInput label="客戶名稱" value={filter.name} onChange={(e) => setFilter(p => ({ ...p, name: e.target.value }))} />
              <FilterInput label="聯絡人" value={filter.contact} onChange={(e) => setFilter(p => ({ ...p, contact: e.target.value }))} />
              <FilterInput label="電話" value={filter.phone} onChange={(e) => setFilter(p => ({ ...p, phone: e.target.value }))} />
              <FilterSelect label="設備廠牌" value={filter.brand} onChange={(e) => setFilter(p => ({ ...p, brand: e.target.value }))}>
                <option value="">全部廠牌</option>
                {[...new Set(equipmentDB.map(e => e.brand))].map(b => <option key={b} value={b}>{b}</option>)}
              </FilterSelect>
              <FilterSelect label="設備型號" value={filter.model} onChange={(e) => setFilter(p => ({ ...p, model: e.target.value }))}>
                <option value="">全部型號</option>
                {[...new Set(equipmentDB.filter(e => filter.brand === '' || e.brand === filter.brand).map(e => e.model))].map(m => <option key={m} value={m}>{m}</option>)}
              </FilterSelect>
            </div>
            <button onClick={() => setFilter({ id: '', type: '', name: '', contact: '', phone: '', brand: '', model: '' })} className="mt-4 btn-secondary">清除篩選</button>
          </div>

          {/* 概覽表格 */}
          <div className="flex justify-end space-x-2 pt-4">
            <button onClick={deleteSelectedUnits} disabled={selectedUnitIds.length === 0} className="btn-danger flex items-center"><Trash2 className="w-4 h-4 mr-1" /> 批次刪除 ({selectedUnitIds.length})</button>
            <button onClick={exportUnits} className="btn-info flex items-center"><Download className="w-4 h-4 mr-1" /> 匯出 Excel</button>
          </div>
          
          <UnitTable
            units={filteredUnits}
            selectedUnitIds={selectedUnitIds}
            setSelectedUnitIds={setSelectedUnitIds}
            setCurrentTab={setCurrentTab}
            setEditingUnitId={setEditingUnitId}
            setIsNewUnit={setIsNewUnit}
          />
        </div>
      </div>
    );
  };

  const FilterInput = ({ label, value, onChange }) => (
    <div className="flex flex-col">
      <label className="text-xs font-medium text-gray-500">{label}</label>
      <input type="text" value={value} onChange={onChange} className="form-input text-sm" />
    </div>
  );

  const FilterSelect = ({ label, value, onChange, children }) => (
    <div className="flex flex-col">
      <label className="text-xs font-medium text-gray-500">{label}</label>
      <select value={value} onChange={onChange} className="form-select text-sm">
        {children}
      </select>
    </div>
  );

  const UnitTable = ({ units, selectedUnitIds, setSelectedUnitIds, setCurrentTab, setEditingUnitId, setIsNewUnit }) => {
    return (
      <div className="overflow-x-auto">
        <table className="min-w-full divide-y divide-gray-200">
          <thead className="bg-gray-100">
            <tr>
              <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">選取</th>
              <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">類型</th>
              <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">客戶名稱</th>
              <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">聯絡人</th>
              <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">電話</th>
              <th className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">進攻狀態</th>
              <th className="p-3 text-right text-xs font-medium text-gray-500 uppercase tracking-wider">檢視</th>
            </tr>
          </thead>
          <tbody className="bg-white divide-y divide-gray-200">
            {units.map(unit => (
              <tr key={unit.id} className="hover:bg-gray-50">
                <td className="p-3 text-sm">
                  <input
                    type="checkbox"
                    checked={selectedUnitIds.includes(unit.id)}
                    onChange={() => setSelectedUnitIds(p => p.includes(unit.id) ? p.filter(id => id !== unit.id) : [...p, unit.id])}
                    className="form-checkbox"
                  />
                </td>
                <td className="p-3 text-sm text-gray-700">{unit.category}</td>
                <td className="p-3 text-sm font-medium text-gray-900">{unit.name}</td>
                <td className="p-3 text-sm text-gray-700">{unit.contactName}</td>
                <td className="p-3 text-sm text-gray-700">{unit.contactPhone}</td>
                <td className="p-3 text-sm text-gray-700">
                  <span className={`px-2 inline-flex text-xs leading-5 font-semibold rounded-full ${
                    unit.attackStatus === 'client' ? 'bg-green-100 text-green-800' :
                    unit.attackStatus === 'settled_non_client' ? 'bg-red-100 text-red-800' : 'bg-yellow-100 text-yellow-800'
                  }`}>
                    {unit.attackStatus === 'client' ? '本牌客戶' : unit.attackStatus === 'settled_non_client' ? '暫定結案' : '進攻中'}
                  </span>
                </td>
                <td className="p-3 text-right">
                  <button
                    onClick={() => { setCurrentTab('record'); setEditingUnitId(unit.id); setIsNewUnit(false); }}
                    className="px-3 py-1 text-xs bg-blue-100 text-blue-600 rounded-lg hover:bg-blue-200 transition"
                  >
                    檢視
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {units.length === 0 && <p className="text-center text-gray-500 py-4">無客戶紀錄。</p>}
      </div>
    );
  };


  // --- Tab 4: 紀錄拜訪行為 (Attack Record) ---

  const [editingUnitId, setEditingUnitId] = useState(null);
  const [isNewUnit, setIsNewUnit] = useState(false);
  const [newUnitData, setNewUnitData] = useState({});
  const [recordFilter, setRecordFilter] = useState({ type: '', area: '' });

  const currentUnit = useMemo(() => {
    return appData.units.find(u => u.id === editingUnitId);
  }, [editingUnitId, appData.units]);

  useEffect(() => {
    // Logic to initialize newUnitData when switching to record view or new unit mode
    if (editingUnitId && currentUnit) {
      setIsNewUnit(false);
      setNewUnitData({
        ...currentUnit,
        equipment: safeParse(currentUnit.equipment),
        history: safeParse(currentUnit.history),
      });
    } else if (isNewUnit) {
      setNewUnitData({
        name: '', category: 'Academic', subgroup: '', buildingId: '',
        attackStatus: 'engaged', contactName: '', contactPhone: '', areaCode: '',
        equipment: [], characteristics: [], history: [],
      });
    }
  }, [editingUnitId, currentUnit, isNewUnit]);

  // Handler for adding new history log (Visit Log)
  const handleAddHistory = (newLog) => {
    const logEntry = {
      ...newLog,
      date: new Date().toISOString().substring(0, 10),
      id: crypto.randomUUID(),
    };
    setNewUnitData(prev => ({
      ...prev,
      history: [...prev.history, logEntry]
    }));
  };

  const handleSaveUnit = async () => {
    if (!newUnitData.name || !newUnitData.buildingId) {
      alert('單位名稱和棟別是必填項。');
      return;
    }
    const dataToSave = {
      ...newUnitData,
      subgroup: newUnitData.category === 'Academic' ? newUnitData.subgroup : '',
    };

    if (isNewUnit) {
      await addDoc(getUnitCollectionRef(db), {
        ...dataToSave,
        createdAt: new Date().toISOString(),
        equipment: safeStringify(dataToSave.equipment || []),
        history: safeStringify(dataToSave.history || []),
        characteristics: dataToSave.characteristics || [],
      });
    } else {
      await updateUnit(editingUnitId, dataToSave);
    }
    setEditingUnitId(null);
    setIsNewUnit(false);
  };

  const Tab4Record = () => {
    // List View Filtering
    const unitsList = appData.units.filter(unit =>
      (recordFilter.type === '' || unit.category === recordFilter.type) &&
      (recordFilter.area === '' || unit.areaCode === recordFilter.area)
    );

    const unitTableHeaders = [
        { key: 'category', label: '類型', width: 10 },
        { key: 'areaCode', label: '區域', width: 10 },
        { key: 'name', label: '客戶名稱', width: 25 },
        { key: 'contactName', label: '聯絡人', width: 15 },
        { key: 'contactPhone', label: '電話', width: 15 },
        { key: 'attackStatus', label: '進攻狀態', width: 15 },
    ];
    const exportRecordUnits = () => {
      exportToExcel(unitsList, '客戶拜訪紀錄清單', '客戶清單', unitTableHeaders);
    };

    if (editingUnitId !== null || isNewUnit) {
      return (
        <UnitRecordView
          newUnitData={newUnitData}
          setNewUnitData={setNewUnitData}
          handleSaveUnit={handleSaveUnit}
          handleAddHistory={handleAddHistory}
          isNewUnit={isNewUnit}
          appData={appData}
          setEditingUnitId={setEditingUnitId}
          setIsNewUnit={setIsNewUnit}
        />
      );
    }

    return (
      <div className="p-4 space-y-6">
        <h2 className="text-3xl font-bold text-gray-800">紀錄拜訪行為</h2>

        {/* 篩選與新增 */}
        <div className="flex flex-wrap gap-4 items-center p-4 border rounded-lg bg-gray-50">
          <FilterSelect label="類型篩選" value={recordFilter.type} onChange={(e) => setRecordFilter(p => ({ ...p, type: e.target.value }))}>
            <option value="">全部類型</option>
            <option value="Administrative">行政</option>
            <option value="Academic">學術</option>
          </FilterSelect>
          <FilterSelect label="區域篩選" value={recordFilter.area} onChange={(e) => setRecordFilter(p => ({ ...p, area: e.target.value }))}>
            <option value="">全部區域</option>
            {appData.settings.areaMap.map(a => <option key={a.code} value={a.code}>{a.code}</option>)}
          </FilterSelect>
          <button onClick={() => { setEditingUnitId(null); setIsNewUnit(true); }} className="btn-primary flex items-center ml-auto"><Plus className="w-4 h-4 mr-1" /> 新增進攻對象</button>
          <button onClick={exportRecordUnits} className="btn-info flex items-center"><Download className="w-4 h-4 mr-1" /> 匯出 Excel</button>
        </div>

        {/* 客戶列表與任務按鈕 */}
        <div className="overflow-x-auto">
          <table className="min-w-full divide-y divide-gray-200">
            <thead className="bg-gray-100">
              <tr>
                {unitTableHeaders.map(h => (
                    <th key={h.key} className="p-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">{h.label}</th>
                ))}
                <th className="p-3 text-right text-xs font-medium text-gray-500 uppercase tracking-wider">動作</th>
              </tr>
            </thead>
            <tbody className="bg-white divide-y divide-gray-200">
              {unitsList.map(unit => (
                <tr key={unit.id} className="hover:bg-gray-50">
                  <td className="p-3 text-sm text-gray-700">{unit.category}</td>
                  <td className="p-3 text-sm text-gray-700">{unit.areaCode || 'N/A'}</td>
                  <td className="p-3 text-sm font-medium text-gray-900">{unit.name}</td>
                  <td className="p-3 text-sm text-gray-700">{unit.contactName}</td>
                  <td className="p-3 text-sm text-gray-700">{unit.contactPhone}</td>
                  <td className="p-3 text-sm text-gray-700">
                     <span className={`px-2 inline-flex text-xs leading-5 font-semibold rounded-full ${unit.attackStatus === 'client' ? 'bg-green-100 text-green-800' : unit.attackStatus === 'settled_non_client' ? 'bg-red-100 text-red-800' : 'bg-yellow-100 text-yellow-800'}`}>
                        {unit.attackStatus === 'client' ? '本牌客戶' : unit.attackStatus === 'settled_non_client' ? '暫定結案' : '進攻中'}
                     </span>
                  </td>
                  <td className="p-3 text-right">
                    <button
                      onClick={() => setEditingUnitId(unit.id)}
                      className="btn-primary"
                    >
                      建立拜訪任務/編輯
                    </button>
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
          {unitsList.length === 0 && <p className="text-center text-gray-500 py-4">無符合篩選條件的客戶紀錄。</p>}
        </div>
      </div>
    );
  };

  // Detailed Unit/Record View (Shared by Tab 3's "檢視" and Tab 4's "建立任務")
  const UnitRecordView = ({ newUnitData, setNewUnitData, handleSaveUnit, handleAddHistory, isNewUnit, appData, setEditingUnitId, setIsNewUnit }) => {
    const { equipment, characteristics, history } = newUnitData;

    const [equipmentSearch, setEquipmentSearch] = useState({ brand: '', model: '' });
    const availableBrands = [...new Set(appData.settings.equipmentDB.map(e => e.brand))];
    const availableModels = [...new Set(appData.settings.equipmentDB.filter(e => e.brand === equipmentSearch.brand).map(e => e.model))];

    return (
      <div className="bg-white p-8 rounded-xl shadow-2xl space-y-8">
        <h3 className="text-3xl font-bold text-gray-800 border-b pb-4">
          {isNewUnit ? '新增進攻對象' : `編輯/紀錄單位: ${newUnitData.name}`}
        </h3>

        {/* Section 1: Basic Unit Info */}
        <div className="grid grid-cols-1 md:grid-cols-3 gap-6 border-b pb-6">
          <InputGroup label="單位名稱 (必填)">
            <input type="text" value={newUnitData.name || ''} onChange={(e) => setNewUnitData(p => ({ ...p, name: e.target.value }))} className="form-input" />
          </InputGroup>

          <InputGroup label="棟別 (下拉選單)">
            <select value={newUnitData.buildingId || ''} onChange={(e) => setNewUnitData(p => ({ ...p, buildingId: e.target.value }))} className="form-select">
              <option value="">選擇棟別</option>
              {appData.settings.buildings.map(b => (
                <option key={b.code} value={b.code}>{b.name} ({b.code})</option>
              ))}
            </select>
          </InputGroup>

          <InputGroup label="區域編號 (地圖連動)">
            <select value={newUnitData.areaCode || ''} onChange={(e) => setNewUnitData(p => ({ ...p, areaCode: e.target.value }))} className="form-select">
              <option value="">無區域</option>
              {appData.settings.areaMap.map(a => (
                <option key={a.code} value={a.code}>{a.code}</option>
              ))}
            </select>
          </InputGroup>

          <InputGroup label="進攻狀態">
            <select value={newUnitData.attackStatus || 'engaged'} onChange={(e) => setNewUnitData(p => ({ ...p, attackStatus: e.target.value }))} className="form-select">
              <option value="engaged">進攻中</option>
              <option value="settled_non_client">已進攻暫定結案</option>
              <option value="client">本牌客戶</option>
            </select>
          </InputGroup>

          <InputGroup label="承辦姓名">
            <input type="text" value={newUnitData.contactName || ''} onChange={(e) => setNewUnitData(p => ({ ...p, contactName: e.target.value }))} className="form-input" />
          </InputGroup>

          <InputGroup label="電話">
            <input type="text" value={newUnitData.contactPhone || ''} onChange={(e) => setNewUnitData(p => ({ ...p, contactPhone: e.target.value }))} className="form-input" />
          </InputGroup>

          <InputGroup label="單位類別">
            <select value={newUnitData.category || 'Academic'} onChange={(e) => setNewUnitData(p => ({ ...p, category: e.target.value }))} className="form-select">
              <option value="Academic">學術單位</option>
              <option value="Administrative">行政單位</option>
            </select>
          </InputGroup>

          {(newUnitData.category === 'Academic' || newUnitData.category === 'Administrative') && (
            <InputGroup label="獨立空間分組">
              <select value={newUnitData.subgroup || ''} onChange={(e) => setNewUnitData(p => ({ ...p, subgroup: e.target.value }))} className="form-select">
                <option value="">一般</option>
                <option value="獨立空間">獨立空間</option>
              </select>
            </InputGroup>
          )}

        </div>

        {/* Section 2: Equipment List and Characteristics (Existing Logic reused) */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-8">
          <div>
            <h4 className="text-xl font-semibold mb-4 text-gray-700">設備清單 ({equipment?.length || 0} 筆)</h4>
            <EquipmentAdder
              availableBrands={availableBrands}
              availableModels={availableModels}
              machineTypes={appData.settings.machineTypes}
              equipmentDB={appData.settings.equipmentDB}
              onAdd={(eq) => setNewUnitData(p => ({ ...p, equipment: [...p.equipment, { ...eq, id: crypto.randomUUID() }] }))}
              equipmentSearch={equipmentSearch}
              setEquipmentSearch={setEquipmentSearch}
            />
            <EquipmentList equipment={equipment} setNewUnitData={setNewUnitData} />
          </div>
          <div>
            <h4 className="text-xl font-semibold mb-4 text-gray-700">客戶特性 (允許刪除)</h4>
            <CharacteristicsEditor characteristics={characteristics} setNewUnitData={setNewUnitData} />
          </div>
        </div>
        
        {/* Section 3: Behavior Log (Visit Log) */}
        <div>
          <h4 className="text-xl font-semibold mb-4 text-gray-700">記錄本次拜訪行為</h4>
          <HistoryLogAdder onAdd={handleAddHistory} />
          <HistoryLogList history={history} />
        </div>

        {/* Save / Cancel Actions */}
        <div className="flex justify-end space-x-4 pt-6 border-t">
          <button
            onClick={() => { setEditingUnitId(null); setIsNewUnit(false); }}
            className="px-6 py-2 bg-gray-200 text-gray-700 rounded-lg hover:bg-gray-300 transition"
          >
            取消
          </button>
          <button
            onClick={handleSaveUnit}
            className="px-6 py-2 bg-green-600 text-white rounded-lg hover:bg-green-700 transition flex items-center"
          >
            <Save className="w-5 h-5 mr-2" /> 儲存單位資料
          </button>
        </div>
      </div>
    );
  };

  // Shared UI Components (reused/updated)

  const StatusCard = ({ title, value, color }) => (
    <div className={`p-4 rounded-xl shadow-lg border-b-4 ${color} bg-white transition hover:shadow-xl`}>
      <p className="text-sm font-medium text-gray-500">{title}</p>
      <p className="text-3xl font-bold mt-1 text-gray-800">{value}</p>
    </div>
  );

  const InputGroup = ({ label, children }) => (
    <div className="flex flex-col space-y-1">
      <label className="text-sm font-medium text-gray-600">{label}</label>
      {children}
    </div>
  );

  const EquipmentAdder = ({ availableBrands, availableModels, machineTypes, equipmentDB, onAdd, equipmentSearch, setEquipmentSearch }) => {
    const [newEq, setNewEq] = useState({ brand: '', model: '', type: '' });
    // ... (Add Equipment Logic - Same as before)
    const handleAdd = () => {
      if (newEq.brand && newEq.model && newEq.type) {
        onAdd(newEq);
        setNewEq({ brand: '', model: '', type: '' });
        setEquipmentSearch({ brand: '', model: '' });
      } else {
        alert('請填寫完整的設備資訊。');
      }
    };

    useEffect(() => {
      const match = equipmentDB.find(e => e.brand === newEq.brand && e.model === newEq.model);
      if (match && newEq.type === '') {
        setNewEq(p => ({ ...p, type: match.type }));
      }
    }, [newEq.brand, newEq.model, equipmentDB]);


    return (
      <div className="flex flex-wrap gap-3 p-4 border rounded-lg bg-indigo-50">
        <select
          value={newEq.brand}
          onChange={(e) => {
            setNewEq(p => ({ ...p, brand: e.target.value, model: '' }));
            setEquipmentSearch(p => ({ ...p, brand: e.target.value }));
          }}
          className="form-select flex-grow min-w-[120px]"
          title="廠牌"
        >
          <option value="">選擇廠牌/快搜</option>
          {availableBrands.map(b => <option key={b} value={b}>{b}</option>)}
        </select>

        <select
          value={newEq.model}
          onChange={(e) => setNewEq(p => ({ ...p, model: e.target.value }))}
          className="form-select flex-grow min-w-[120px]"
          title="型號"
        >
          <option value="">選擇型號/快搜</option>
          {availableModels.map(m => <option key={m} value={m}>{m}</option>)}
        </select>

        <select
          value={newEq.type}
          onChange={(e) => setNewEq(p => ({ ...p, type: e.target.value }))}
          className="form-select flex-grow min-w-[150px]"
          title="機器類型"
        >
          <option value="">選擇機器類型</option>
          {machineTypes.map(t => <option key={t} value={t}>{t}</option>)}
        </select>

        <button
          onClick={handleAdd}
          className="p-2 bg-indigo-600 text-white rounded-md hover:bg-indigo-700 transition flex items-center"
        >
          <Plus className="w-4 h-4 mr-1" /> 新增設備
        </button>
      </div>
    );
  };

  const EquipmentList = ({ equipment, setNewUnitData }) => (
    <div className="space-y-2 mt-4 max-h-48 overflow-y-auto pr-2 border p-2 rounded-lg">
      {(equipment || []).map(eq => (
        <div key={eq.id} className="flex justify-between items-center p-3 bg-gray-50 border rounded-lg">
          <p className="text-gray-800">
            <span className="font-semibold">{eq.brand} {eq.model}</span>
            <span className="text-sm text-gray-500 ml-2">({eq.type})</span>
          </p>
          <button
            onClick={() => setNewUnitData(p => ({ ...p, equipment: p.equipment.filter(e => e.id !== eq.id) }))}
            className="p-1 text-red-500 hover:text-red-700 rounded-full transition"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
      ))}
      {(equipment?.length || 0) === 0 && <p className="text-center text-gray-500 py-2">無設備紀錄。</p>}
    </div>
  );

  const CharacteristicsEditor = ({ characteristics, setNewUnitData }) => {
    const [newChar, setNewChar] = useState('');
    const handleAdd = () => {
      if (newChar) {
        setNewUnitData(p => ({ ...p, characteristics: [...p.characteristics, newChar] }));
        setNewChar('');
      }
    };
    const handleDelete = (char) => {
      setNewUnitData(p => ({ ...p, characteristics: p.characteristics.filter(c => c !== char) }));
    };

    return (
      <div className="space-y-4">
        <div className="flex gap-2">
          <input type="text" value={newChar} onChange={(e) => setNewChar(e.target.value)} className="form-input flex-grow" placeholder="輸入客戶特性 (e.g. 預算緊張)" />
          <button onClick={handleAdd} className="p-2 bg-indigo-600 text-white rounded-md hover:bg-indigo-700 transition"><Plus className="w-4 h-4" /></button>
        </div>
        <div className="flex flex-wrap gap-2 max-h-24 overflow-y-auto pr-2 border p-2 rounded-lg">
          {(characteristics || []).map((char, index) => (
            <span key={index} className="flex items-center bg-yellow-100 text-yellow-800 text-sm px-3 py-1 rounded-full shadow-sm">
              {char}
              <button onClick={() => handleDelete(char)} className="ml-2 text-yellow-600 hover:text-red-700"><X className="w-3 h-3" /></button>
            </span>
          ))}
        </div>
      </div>
    );
  };

  const HistoryLogAdder = ({ onAdd }) => {
    const [newLog, setNewLog] = useState({ activity: '', item: '', quantity: 1, supplement: '' });

    const handleAdd = () => {
      if (newLog.activity) {
        onAdd({
          activity: newLog.activity,
          promotionalItems: newLog.item ? [{ item: newLog.item, quantity: newLog.quantity }] : [],
          characteristicSupplement: newLog.supplement,
        });
        setNewLog({ activity: '', item: '', quantity: 1, supplement: '' });
      } else {
        alert('請填寫實際行為。');
      }
    };

    return (
      <div className="p-4 border rounded-lg bg-green-50 space-y-3">
        <InputGroup label="實際行為紀錄 (必填)">
          <input type="text" value={newLog.activity} onChange={(e) => setNewLog(p => ({ ...p, activity: e.target.value }))} className="form-input" placeholder="e.g. 初次拜訪, 設備demo, 報價" />
        </InputGroup>
        <div className="flex space-x-2">
          <InputGroup label="輔銷物 (物品)">
            <input type="text" value={newLog.item} onChange={(e) => setNewLog(p => ({ ...p, item: e.target.value }))} className="form-input flex-grow" placeholder="e.g. 產品型錄, 試用報告" />
          </InputGroup>
          <InputGroup label="數量">
            <input type="number" value={newLog.quantity} onChange={(e) => setNewLog(p => ({ ...p, quantity: parseInt(e.target.value) || 1 }))} className="form-input w-20" min="1" />
          </InputGroup>
        </div>
        <InputGroup label="客戶特性補充">
          <textarea value={newLog.supplement} onChange={(e) => setNewLog(p => ({ ...p, supplement: e.target.value }))} className="form-textarea" placeholder="本次互動後觀察到的特性補充..."></textarea>
        </InputGroup>
        <button onClick={handleAdd} className="w-full p-2 bg-green-600 text-white rounded-md hover:bg-green-700 transition">
          <Plus className="w-4 h-4 mr-1 inline" /> 記錄本次行為
        </button>
      </div>
    );
  };

  const HistoryLogList = ({ history }) => (
    <div className="mt-8">
      <h4 className="text-xl font-semibold mb-4 text-gray-700">行為歷史紀錄</h4>
      <div className="space-y-4 max-h-96 overflow-y-auto pr-2 border p-2 rounded-lg">
        {(history || []).sort((a, b) => new Date(b.date) - new Date(a.date)).map(log => (
          <div key={log.id} className="p-4 bg-gray-50 border-l-4 border-yellow-400 rounded-lg shadow-sm">
            <p className="font-bold text-gray-800 flex justify-between items-center">
              <span>{log.date}: {log.activity}</span>
              <span className="text-xs font-normal text-yellow-600">ID: {log.id.substring(0, 8)}</span>
            </p>
            {(log.promotionalItems || []).length > 0 && (
              <p className="text-sm text-gray-700 mt-1">
                輔銷物:
                {log.promotionalItems.map((item, i) => (
                  <span key={i} className="ml-2 px-2 py-0.5 bg-yellow-200 rounded-full text-xs">
                    {item.item} x {item.quantity}
                  </span>
                ))}
              </p>
            )}
            {log.characteristicSupplement && (
              <p className="text-sm text-gray-600 mt-2 italic">補充特性: {log.characteristicSupplement}</p>
            )}
          </div>
        ))}
        {(history || []).length === 0 && <p className="text-center text-gray-500 py-4">尚無進攻行為紀錄。</p>}
      </div>
    </div>
  );


  // --- Tab 5: 參數設定 (Parameters) ---
  const Tab5Settings = () => {
    const [newBuilding, setNewBuilding] = useState({ name: '', code: '' });
    const [newEquipment, setNewEquipment] = useState({ brand: '', model: '', type: '' });
    
    // Using updatePrivateData utility for settings
    const handleUpdateSettings = async (field, value) => {
      await updatePrivateData({ [field]: value });
    };

    const handleAddBuilding = () => {
      if (newBuilding.name && newBuilding.code) {
        const updatedBuildings = [...appData.settings.buildings, newBuilding];
        handleUpdateSettings('buildings', updatedBuildings);
        setNewBuilding({ name: '', code: '' });
      }
    };

    const handleDeleteBuilding = (code) => {
      const updatedBuildings = appData.settings.buildings.filter(b => b.code !== code);
      handleUpdateSettings('buildings', updatedBuildings);
    };

    const handleAddEquipmentDB = () => {
      if (newEquipment.brand && newEquipment.model && newEquipment.type) {
        const updatedDB = [...appData.settings.equipmentDB, newEquipment];
        handleUpdateSettings('equipmentDB', updatedDB);

        if (!appData.settings.machineTypes.includes(newEquipment.type)) {
          handleUpdateSettings('machineTypes', [...appData.settings.machineTypes, newEquipment.type]);
        }
        setNewEquipment({ brand: '', model: '', type: '' });
      }
    };

    const handleDeleteEquipmentDB = (brand, model) => {
      const updatedDB = appData.settings.equipmentDB.filter(e => !(e.brand === brand && e.model === model));
      handleUpdateSettings('equipmentDB', updatedDB);
    };

    return (
      <div className="space-y-8 p-4">
        <h2 className="text-3xl font-bold text-gray-800">參數設定</h2>
        <p className="text-gray-600">所有進攻對象和紀錄的下拉選單資料來源都在此處設定。</p>

        {/* 1. 棟別/校區名稱設定 */}
        <div className="bg-white p-6 rounded-xl shadow-md">
          <h3 className="text-xl font-semibold mb-4 border-b pb-2 text-gray-700">棟別設定 (校區名稱/路名 對應 棟別代號)</h3>
          <div className="flex flex-wrap gap-3 mb-4">
            <input type="text" value={newBuilding.name} onChange={(e) => setNewBuilding(p => ({ ...p, name: e.target.value }))} className="form-input flex-grow min-w-[150px]" placeholder="棟別名稱 (e.g. 行政大樓)" />
            <input type="text" value={newBuilding.code} onChange={(e) => setNewBuilding(p => ({ ...p, code: e.target.value }))} className="form-input w-24" placeholder="代號 (e.g. A1)" />
            <button onClick={handleAddBuilding} className="p-2 bg-green-600 text-white rounded-md hover:bg-green-700 transition flex items-center">
              <Plus className="w-4 h-4 mr-1" /> 新增棟別
            </button>
          </div>
          <div className="space-y-2 max-h-60 overflow-y-auto pr-2">
            {appData.settings.buildings.map(b => (
              <div key={b.code} className="flex justify-between items-center p-3 bg-gray-50 border rounded-lg">
                <p className="text-gray-800 font-semibold">{b.name} (<span className="text-blue-600">{b.code}</span>)</p>
                <button onClick={() => handleDeleteBuilding(b.code)} className="p-1 text-red-500 hover:text-red-700 rounded-full transition"><Trash2 className="w-4 h-4" /></button>
              </div>
            ))}
          </div>
        </div>

        {/* 2. 設備資料庫設定 */}
        <div className="bg-white p-6 rounded-xl shadow-md">
          <h3 className="text-xl font-semibold mb-4 border-b pb-2 text-gray-700">設備資料庫 (廠牌/型號/機器類型)</h3>
          <div className="flex flex-wrap gap-3 mb-4 p-4 border rounded-lg bg-indigo-50">
            <select
              value={newEquipment.type}
              onChange={(e) => setNewEquipment(p => ({ ...p, type: e.target.value }))}
              className="form-select flex-grow min-w-[150px]"
              title="機器類型"
            >
              <option value="">選擇機器類型</option>
              {appData.settings.machineTypes.map(t => <option key={t} value={t}>{t}</option>)}
            </select>
            <input type="text" value={newEquipment.brand} onChange={(e) => setNewEquipment(p => ({ ...p, brand: e.target.value }))} className="form-input flex-grow min-w-[120px]" placeholder="廠牌 (e.g. Canon)" />
            <input type="text" value={newEquipment.model} onChange={(e) => setNewEquipment(p => ({ ...p, model: e.target.value }))} className="form-input flex-grow min-w-[120px]" placeholder="型號 (e.g. iR C357i)" />
            <button onClick={handleAddEquipmentDB} className="p-2 bg-green-600 text-white rounded-md hover:bg-green-700 transition flex items-center">
              <Plus className="w-4 h-4 mr-1" /> 新增設備
            </button>
          </div>
          <div className="space-y-2 max-h-96 overflow-y-auto pr-2">
            {appData.settings.equipmentDB.map((e, index) => (
              <div key={index} className="flex justify-between items-center p-3 bg-gray-50 border rounded-lg">
                <p className="text-gray-800">
                  <span className="font-semibold">{e.brand} {e.model}</span>
                  <span className="text-sm text-gray-500 ml-2">({e.type})</span>
                </p>
                <button onClick={() => handleDeleteEquipmentDB(e.brand, e.model)} className="p-1 text-red-500 hover:text-red-700 rounded-full transition"><Trash2 className="w-4 h-4" /></button>
              </div>
            ))}
          </div>
        </div>
      </div>
    );
  };


  // --- Main Render Logic ---

  if (isLoading) {
    return (
      <div className="min-h-screen bg-gray-100 p-4">
        <LoadingState />
      </div>
    );
  }

  const renderTabContent = () => {
    switch (currentTab) {
      case 'calendar': return <Tab1Calendar />;
      case 'guidelines': return <Tab2Guidelines />;
      case 'targets': return <Tab3TargetsMap />;
      case 'record': return <Tab4Record />;
      case 'settings': return <Tab5Settings />;
      default: return <Tab3TargetsMap />;
    }
  };

  const navItems = [
    { id: 'calendar', label: '進攻行事曆' },
    { id: 'guidelines', label: '攻擊準則' },
    { id: 'targets', label: '進攻對象' },
    { id: 'record', label: '紀錄拜訪行為' },
    { id: 'settings', label: '參數設定' },
  ];

  return (
    <div className="min-h-screen bg-gray-100 font-sans antialiased relative">
      {/* Custom form styles for better appearance (Keep the style block) */}
      <style>{`
        .form-input, .form-select, .form-textarea {
          padding: 0.5rem;
          border: 1px solid #d1d5db;
          border-radius: 0.375rem;
          box-shadow: 0 1px 2px 0 rgba(0, 0, 0, 0.05);
          transition: border-color 0.15s ease-in-out, box-shadow 0.15s ease-in-out;
        }
        .form-input:focus, .form-select:focus, .form-textarea:focus {
          border-color: #3b82f6;
          outline: 0;
          box-shadow: 0 0 0 3px rgba(59, 130, 246, 0.5);
        }
        .form-checkbox {
          width: 1.25rem;
          height: 1.25rem;
          color: #3b82f6;
          border-radius: 0.25rem;
          border: 1px solid #d1d5db;
        }
        .btn-primary {
          @apply px-4 py-2 bg-blue-600 text-white rounded-lg hover:bg-blue-700 transition shadow-md;
        }
        .btn-secondary {
          @apply px-4 py-2 bg-gray-200 text-gray-700 rounded-lg hover:bg-gray-300 transition shadow-sm;
        }
        .btn-danger {
          @apply px-4 py-2 bg-red-600 text-white rounded-lg hover:bg-red-700 transition shadow-md disabled:bg-red-300;
        }
        .btn-info {
          @apply px-4 py-2 bg-indigo-600 text-white rounded-lg hover:bg-indigo-700 transition shadow-md;
        }
      `}</style>
      <header className="bg-white shadow-lg sticky top-0 z-40">
        <div className="container mx-auto p-4 flex flex-col md:flex-row md:justify-between items-start md:items-center">
          <h1 className="text-3xl font-extrabold text-blue-800 flex items-center">
            <ChevronRight className="w-6 h-6 mr-2" /> 2026台大攻略戰情室
          </h1>
          <p className="text-xs text-gray-500 mt-1 md:mt-0">用戶 ID: {userId}</p>
        </div>
        <nav className="bg-gray-50 border-t border-gray-200 overflow-x-auto">
          <div className="flex space-x-1 container mx-auto">
            {navItems.map(item => (
              <button
                key={item.id}
                onClick={() => setCurrentTab(item.id)}
                className={`py-3 px-4 text-sm font-medium transition-all duration-200 whitespace-nowrap
                  ${currentTab === item.id
                    ? 'bg-blue-600 text-white shadow-inner rounded-t-lg'
                    : 'text-gray-600 hover:bg-gray-200'
                  }`}
              >
                {item.label}
              </button>
            ))}
          </div>
        </nav>
      </header>
      
      {/* Global Message Box */}
      {globalMessage.text && (
        <div className={`fixed top-20 right-4 p-4 rounded-lg shadow-xl z-50 transition-opacity duration-300 ${globalMessage.type === 'success' ? 'bg-green-500' : 'bg-red-500'} text-white flex items-center space-x-2`}>
          {globalMessage.type === 'success' ? <CheckCircle className="w-5 h-5" /> : <AlertTriangle className="w-5 h-5" />}
          <span>{globalMessage.text}</span>
          <button onClick={() => setGlobalMessage({ text: '', type: '' })} className="ml-2"><X className="w-4 h-4" /></button>
        </div>
      )}

      <main className="container mx-auto py-8">
        {renderTabContent()}
      </main>
    </div>
  );
};

export default App;