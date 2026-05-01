import React, { useState, useEffect } from 'react';
import { AttendanceRecord } from './types';
import { 
  getSessions, 
  saveSession, 
  updateSession, 
  getLoginLogs, 
  saveLoginLog, 
  SessionData, 
  LoginLog 
} from './utils/storageUtils';
import * as XLSX from 'xlsx';

// Define the fixed list of roll numbers
const rollNumbers = [
    '22X01A6261', '22X01A6263', '22X01A6264', '23X05A6201',
    '23X05A6202', '23X05A6203', '23X05A6204', '23X05A6205',
    '23X05A6206', '23X05A6207'
];

// Define the hardcoded login credentials and roles
const ROLES = {
    ADMIN: 'Admin',
    VIEWER: 'Viewer',
    NONE: 'None'
};

const CREDENTIALS: Record<string, string> = {
    SIRIPURAM333: ROLES.ADMIN, // Admin
    VIEW: ROLES.VIEWER,          // Viewer
    ARUNAMAM: ROLES.VIEWER       // New Viewer (ARUNA MAM)
};

// Helper to convert date to Day of the week name
const getDayName = (dateString: string) => {
    if (!dateString) return '';
    const date = new Date(dateString);
    const options: Intl.DateTimeFormatOptions = { weekday: 'long' };
    return date.toLocaleDateString('en-US', options);
};

// Helper to get client IP
const fetchIP = async () => {
    try {
        const response = await fetch('https://api.ipify.org?format=json');
        if (!response.ok) throw new Error('Failed to fetch IP');
        const data = await response.json();
        return data.ip;
    } catch (e) {
        console.error("IP fetch failed:", e);
        return 'IP_FETCH_FAILED'; 
    }
};

// Helper to generate and download Excel
const downloadExcel = (session: SessionData) => {
    const headerRow = [
        'S.No.',
        'Roll No.',
        'Present (Y/N)',
        'Absent (Y/N)',
        'Reason for Absent'
    ];
    
    const rows = session.rollRecords.map((record, index) => {
        const isPresent = record.status === 'Present';
        return [
            index + 1,
            record.rollNo,
            isPresent ? 'Y' : 'N',
            isPresent ? 'N' : 'Y',
            record.reason || ''
        ];
    });

    // Metadata rows
    const metaData = [
        [`Date: ${session.date}`],
        [`Day: ${session.day}`],
        [`Time: ${session.time}`],
        [`Location: ${session.location}`],
        [] // Empty row
    ];

    const worksheetData = [...metaData, headerRow, ...rows];
    const worksheet = XLSX.utils.aoa_to_sheet(worksheetData);
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Attendance");

    // Filename
    const fileName = `Attendance_${session.date}_${session.location.replace(/\s/g, '_')}.xlsx`;
    XLSX.writeFile(workbook, fileName);
};

// Initial state for a single attendance record
const initialRollRecords: AttendanceRecord[] = rollNumbers.map(rollNo => ({
    rollNo: rollNo,
    status: 'Present', 
    reason: ''
}));

const App: React.FC = () => {
    const [loading, setLoading] = useState('');
    const [message, setMessage] = useState('');
    
    // --- AUTHENTICATION STATE ---
    const [isLoggedIn, setIsLoggedIn] = useState(false);
    const [userRole, setUserRole] = useState(ROLES.NONE);
    const [loginUsername, setLoginUsername] = useState('');
    const [loginPassword, setLoginPassword] = useState('');
    const [userId, setUserId] = useState<string>(''); // Simulated User ID (Username)
    // ----------------------------

    // State for the current session input
    const [currentSession, setCurrentSession] = useState({
        date: new Date().toISOString().split('T')[0], // Default to today
        time: '10:00',
        location: 'Lecture Hall 1',
    });
    const [attendanceRecords, setAttendanceRecords] = useState<AttendanceRecord[]>(initialRollRecords);
    
    // State for fetching and displaying saved sessions
    const [savedSessions, setSavedSessions] = useState<SessionData[]>([]);
    const [selectedSessionId, setSelectedSessionId] = useState('');
    
    // Login History State
    const [loginHistory, setLoginHistory] = useState<LoginLog[]>([]);

    // New state to track if we are currently editing an existing document
    const [editingSessionId, setEditingSessionId] = useState<string | null>(null); 

    // Derived state for the currently viewed session data
    const selectedSessionData = savedSessions.find(s => s.id === selectedSessionId);
    
    // Check if the user has write permission
    const canWrite = isLoggedIn && userRole === ROLES.ADMIN;

    // --- LOGIN/LOGOUT LOGIC ---
    const handleLogin = async (e: React.FormEvent) => {
        e.preventDefault();
        setMessage('Authenticating...');

        // Standardize input for case-insensitive comparison (e.g., ARUNA MAM)
        const username = loginUsername.toUpperCase().replace(/\s/g, ''); 
        const password = loginPassword.toUpperCase().replace(/\s/g, ''); 
        
        // Client-side credential check
        if (CREDENTIALS[username] && username === password) {
            const role = CREDENTIALS[username];
            
            // 1. Fetch IP
            const ipAddress = await fetchIP();

            // 2. Save Log to Local Storage
            saveLoginLog({
                userId: loginUsername,
                role: role,
                ipAddress: ipAddress
            });

            // 3. Set State
            setIsLoggedIn(true);
            setUserRole(role);
            setUserId(username);
            setMessage(`Login successful! Role: ${role}`);
        } else {
            setMessage('Invalid username or password.');
            setIsLoggedIn(false);
            setUserRole(ROLES.NONE);
        }
    };
    
    const handleLogout = () => {
        setIsLoggedIn(false);
        setUserRole(ROLES.NONE);
        setLoginUsername('');
        setLoginPassword('');
        setEditingSessionId(null); 
        setMessage('You have been logged out.');
        setSavedSessions([]); // Clear sessions from memory on logout
        setLoginHistory([]);
    };
    
    // --- DATA LISTENERS (Replaced with Local Storage) ---
    
    useEffect(() => {
        if (!isLoggedIn) return;

        setLoading('Loading sessions...');
        const sessions = getSessions();
        setSavedSessions(sessions);
        
        // Auto-select the newest session if nothing is selected
        if (sessions.length > 0 && !selectedSessionId) {
                setSelectedSessionId(sessions[0].id);
        }
        // Handle deletion case
        if (selectedSessionId && !sessions.find(s => s.id === selectedSessionId)) {
            setSelectedSessionId(sessions.length > 0 ? sessions[0].id : '');
        }
        setLoading('');
    }, [isLoggedIn, selectedSessionId]);

    // Admin Login History Listener
    useEffect(() => {
        if (!isLoggedIn || userRole !== ROLES.ADMIN) return;
        setLoginHistory(getLoginLogs());
    }, [isLoggedIn, userRole]);


    // --- DATA HANDLING FUNCTIONS ---

    const handleSessionChange = (e: React.ChangeEvent<HTMLInputElement>) => {
        const { name, value } = e.target;
        setCurrentSession(prev => ({ ...prev, [name]: value }));
    };

    const handleAttendanceChange = (index: number, field: keyof AttendanceRecord, value: string) => {
        if (!canWrite) return;

        const newRecords = [...attendanceRecords];
        // @ts-ignore
        newRecords[index][field] = value;
        
        if (field === 'status' && value === 'Present') {
            newRecords[index]['reason'] = '';
        }
        
        setAttendanceRecords(newRecords);
    };

    const handleEditSession = () => {
        if (!selectedSessionData || !canWrite) return;
        
        setCurrentSession({
            date: selectedSessionData.date,
            time: selectedSessionData.time,
            location: selectedSessionData.location,
        });
        
        setAttendanceRecords(selectedSessionData.rollRecords);
        setEditingSessionId(selectedSessionData.id);
        setMessage(`Editing session: ${selectedSessionData.date} - ${selectedSessionData.location}. Click 'Update Session' to save changes.`);
    };

    const saveAttendance = async () => {
        if (!canWrite) {
            setMessage('Permission denied. Only Admin can save/update attendance.');
            return;
        }

        setMessage(editingSessionId ? 'Updating attendance...' : 'Saving attendance...');
        
        try {
            const sessionData = {
                date: currentSession.date,
                day: getDayName(currentSession.date),
                time: currentSession.time,
                location: currentSession.location,
                rollRecords: attendanceRecords,
                recordedBy: userId
            };

            let success = false;
            if (editingSessionId) {
                success = updateSession(editingSessionId, sessionData);
                if (success) setMessage(`Attendance for ${currentSession.date} UPDATED successfully!`);
            } else {
                success = saveSession(sessionData);
                if (success) setMessage(`Attendance for ${currentSession.date} SAVED successfully!`);
            }

            if (!success) {
                throw new Error("Failed to save to storage");
            }

            // Refresh sessions
            setSavedSessions(getSessions());

            // Reset Form
            setCurrentSession({
                date: new Date().toISOString().split('T')[0], 
                time: '10:00',
                location: currentSession.location, 
            });
            setAttendanceRecords(initialRollRecords); 
            setEditingSessionId(null);

        } catch (error: any) {
            console.error("Error saving: ", error);
            setMessage(`Failed to save: ${error.message}`);
        }
    };

    const handleDownloadSelected = () => {
        if (selectedSessionData) {
            downloadExcel(selectedSessionData);
        } else {
            setMessage('Please select a saved session to download.');
        }
    };

    // --- PDF DOWNLOAD ---
    const handleDownloadPdf = () => {
        if (!selectedSessionData) {
            setMessage('Please select a session to generate PDF.');
            return;
        }
        setMessage('Generating PDF preview. Please use your browser\'s Print dialog (Ctrl+P/Cmd+P) and choose "Save as PDF" to download the document.');
        window.print();
    };

    // --- LOGIN HISTORY EXPORTS ---
    const downloadLoginHistoryCsv = () => {
        if (!loginHistory.length) return;
        
        const header = ['Timestamp', 'User Role', 'Username Entered', 'Login IP'];
        let csv = [header.join(',')];

        loginHistory.forEach(log => {
            const date = log.timestamp ? new Date(log.timestamp).toLocaleString() : 'Pending';
            const row = [
                `"${date}"`,
                `"${log.role}"`,
                `"${log.userId || '-'}"`,
                `"${log.ipAddress}"`
            ];
            csv.push(row.join(','));
        });

        const csvFile = new Blob([csv.join('\n')], { type: 'text/csv;charset=utf-8;' });
        const downloadLink = document.createElement('a');
        downloadLink.download = `Admin_Login_History_${new Date().toISOString().split('T')[0]}.csv`;
        downloadLink.href = window.URL.createObjectURL(csvFile);
        document.body.appendChild(downloadLink);
        downloadLink.click();
        document.body.removeChild(downloadLink);
        setMessage("Login history downloaded as CSV.");
    };

    const downloadLoginHistoryPdf = () => {
        if (!loginHistory.length) {
            setMessage("No login history to export.");
            return;
        }

        const header = ['Timestamp', 'User Role', 'Username', 'IP Address'];
        
        const printContent = `
            <!DOCTYPE html>
            <html>
            <head>
                <title>Login History Report</title>
                <style>
                    body { font-family: Arial, sans-serif; margin: 20px; }
                    h1 { color: #312e81; font-size: 24px; margin-bottom: 20px; }
                    table { width: 100%; border-collapse: collapse; }
                    th, td { border: 1px solid #ccc; padding: 8px; text-align: left; font-size: 12px; }
                    th { background-color: #f0f0f0; }
                    .admin-row { background-color: #fee2e2; }
                </style>
            </head>
            <body>
                <h1>Admin Login History Report</h1>
                <p>Generated on: ${new Date().toLocaleString()}</p>
                <table>
                    <thead><tr>${header.map(h => `<th>${h}</th>`).join('')}</tr></thead>
                    <tbody>
                        ${loginHistory.map(log => `
                            <tr class="${log.role === ROLES.ADMIN ? 'admin-row' : ''}">
                                <td>${log.timestamp ? new Date(log.timestamp).toLocaleString() : 'Pending'}</td>
                                <td>${log.role}</td>
                                <td>${log.userId || '-'}</td>
                                <td>${log.ipAddress}</td>
                            </tr>
                        `).join('')}
                    </tbody>
                </table>
            </body>
            </html>
        `;
        
        const printWindow = window.open('', '_blank');
        if (printWindow) {
            printWindow.document.write(printContent);
            printWindow.document.close();
            printWindow.focus();
            printWindow.print();
            printWindow.close();
            setMessage("Login history PDF generated.");
        } else {
            setMessage("Could not open print window. Please ensure popups are enabled.");
        }
    };

    if (!isLoggedIn) {
        return (
            <div className="min-h-screen bg-slate-50 flex items-center justify-center p-4 font-sans">
                <div className="w-full max-w-md bg-white p-8 rounded-xl shadow-xl border border-slate-200">
                    <h1 className="text-3xl font-bold text-center text-indigo-700 mb-6">Attendance Tracker Login</h1>
                    
                    <form onSubmit={handleLogin} className="space-y-4">
                        <div>
                            <label className="block text-sm font-medium text-slate-700">Username</label>
                            <input
                                type="text"
                                value={loginUsername}
                                onChange={(e) => setLoginUsername(e.target.value)}
                                className="mt-1 block w-full rounded-md border-slate-300 shadow-sm p-2 border focus:ring-indigo-500 focus:border-indigo-500"
                                required
                            />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">Password</label>
                            <input
                                type="password"
                                value={loginPassword}
                                onChange={(e) => setLoginPassword(e.target.value)}
                                className="mt-1 block w-full rounded-md border-slate-300 shadow-sm p-2 border focus:ring-indigo-500 focus:border-indigo-500"
                                required
                            />
                        </div>
                        <button
                            type="submit"
                            className="w-full py-2 px-4 border border-transparent rounded-md shadow-sm text-sm font-medium text-white bg-indigo-600 hover:bg-indigo-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-indigo-500"
                        >
                            Log In
                        </button>
                    </form>
                    {message && <p className="mt-4 text-center text-red-500 text-sm">{message}</p>}
                </div>
            </div>
        );
    }

    return (
        <div className="min-h-screen bg-slate-50 p-4 md:p-8 font-sans">
            <header className="text-center mb-8 print:hidden">
                <h1 className="text-4xl font-extrabold text-indigo-700 tracking-tight">Class Attendance Tracker</h1>
                <p className="text-slate-600 mt-2">
                    Logged in as: <span className={`font-bold ${userRole === ROLES.ADMIN ? 'text-green-600' : 'text-blue-600'}`}>{userRole}</span>
                </p>
                <button
                    onClick={handleLogout}
                    className="mt-2 px-4 py-1 border border-transparent rounded-md shadow-sm text-xs font-medium text-white bg-red-600 hover:bg-red-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-red-500 transition duration-150 ease-in-out"
                >
                    Log Out
                </button>
            </header>

            {loading && (
                <div className="fixed inset-0 bg-slate-900 bg-opacity-75 flex items-center justify-center z-50">
                    <div className="bg-white p-6 rounded-lg shadow-2xl flex items-center space-x-3">
                        <span className="text-indigo-500 font-bold">Loading...</span>
                    </div>
                </div>
            )}

            {message && (
                <div className="mb-4 p-3 bg-yellow-50 border border-yellow-200 text-yellow-800 rounded-lg text-center print:hidden">
                    {message}
                </div>
            )}

            <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
                {/* --- 1. NEW ATTENDANCE FORM --- */}
                <div className="lg:col-span-2 bg-white p-6 rounded-xl shadow-md border border-slate-200 print:shadow-none print:border-none print:col-span-3">
                    <h2 className="text-2xl font-semibold text-indigo-600 mb-4 border-b pb-2 print:hidden">
                        {editingSessionId ? 'EDITING Existing Session' : 'Record New Session Attendance'}
                    </h2>
                    
                    {!canWrite && (
                        <div className="mb-4 p-3 bg-red-50 border border-red-200 text-red-700 rounded-lg font-medium text-sm print:hidden">
                            READ-ONLY MODE: You must log in as Admin to record and modify data.
                        </div>
                    )}

                    {editingSessionId && (
                         <div className="mb-4 p-3 bg-blue-50 border border-blue-200 text-blue-700 rounded-lg font-medium text-sm print:hidden">
                            Currently editing session.
                        </div>
                    )}


                    {/* Session Details Input */}
                    <div className="grid grid-cols-2 md:grid-cols-4 gap-4 mb-6">
                        <div>
                            <label className="block text-sm font-medium text-slate-700">Date</label>
                            <input
                                type="date"
                                name="date"
                                value={currentSession.date}
                                onChange={handleSessionChange}
                                className="mt-1 block w-full rounded-md border-slate-300 shadow-sm focus:border-indigo-500 focus:ring-indigo-500 p-2 border print:border-none print:p-0"
                                disabled={!canWrite}
                            />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">Day</label>
                            <input
                                type="text"
                                value={getDayName(currentSession.date)}
                                className="mt-1 block w-full rounded-md border-slate-300 shadow-sm bg-slate-100 p-2 border text-slate-500 print:bg-transparent print:border-none print:p-0"
                                disabled
                            />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">Time</label>
                            <input
                                type="time"
                                name="time"
                                value={currentSession.time}
                                onChange={handleSessionChange}
                                className="mt-1 block w-full rounded-md border-slate-300 shadow-sm focus:border-indigo-500 focus:ring-indigo-500 p-2 border print:border-none print:p-0"
                                disabled={!canWrite}
                            />
                        </div>
                        <div>
                            <label className="block text-sm font-medium text-slate-700">Location</label>
                            <input
                                type="text"
                                name="location"
                                value={currentSession.location}
                                onChange={handleSessionChange}
                                className="mt-1 block w-full rounded-md border-slate-300 shadow-sm focus:border-indigo-500 focus:ring-indigo-500 p-2 border print:border-none print:p-0"
                                placeholder="e.g., Lab 101"
                                disabled={!canWrite}
                            />
                        </div>
                    </div>

                    {/* Attendance Table */}
                    <div className="overflow-x-auto border rounded-lg print:border-gray-300">
                        <table className="min-w-full divide-y divide-slate-200">
                            <thead className="bg-indigo-50 print:bg-gray-100"><tr>
                                <th className="px-3 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider">S.No.</th>
                                <th className="px-3 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider">Roll No.</th>
                                <th className="px-3 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider">Status</th>
                                <th className="px-3 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider w-1/3">Reason (If Absent)</th>
                            </tr></thead>
                            <tbody className="bg-white divide-y divide-slate-200">
                                {attendanceRecords.map((record, index) => (
                                    <tr key={record.rollNo}>
                                        <td className="px-3 py-2 whitespace-nowrap text-sm font-medium text-slate-900">{index + 1}</td>
                                        <td className="px-3 py-2 whitespace-nowrap text-sm text-slate-500 font-mono">{record.rollNo}</td>
                                        <td className="px-3 py-2 whitespace-nowrap">
                                            <div className="print:hidden">
                                                <select
                                                    value={record.status}
                                                    onChange={(e) => handleAttendanceChange(index, 'status', e.target.value)}
                                                    className={`block w-full rounded-md border shadow-sm text-sm p-1.5 focus:ring-2 focus:ring-offset-1 ${record.status === 'Absent' ? 'border-red-300 bg-red-50 text-red-700 focus:ring-red-500' : 'border-green-300 bg-green-50 text-green-700 focus:ring-green-500'}`}
                                                    disabled={!canWrite}
                                                >
                                                    <option value="Present">Present</option>
                                                    <option value="Absent">Absent</option>
                                                </select>
                                            </div>
                                            <div className="hidden print:block font-bold">
                                                {record.status}
                                            </div>
                                        </td>
                                        <td className="px-3 py-2">
                                            <div className="print:hidden">
                                                <input
                                                    type="text"
                                                    value={record.reason}
                                                    onChange={(e) => handleAttendanceChange(index, 'reason', e.target.value)}
                                                    className="block w-full rounded-md border-slate-300 shadow-sm focus:border-indigo-500 focus:ring-indigo-500 text-sm p-1.5 border disabled:bg-slate-100 disabled:text-slate-400"
                                                    placeholder="Enter reason..."
                                                    disabled={!canWrite}
                                                    readOnly={record.status === 'Present'}
                                                />
                                            </div>
                                            <div className="hidden print:block text-sm">
                                                {record.reason}
                                            </div>
                                        </td>
                                    </tr>
                                ))}
                            </tbody>
                        </table>
                    </div>

                    <button
                        onClick={saveAttendance}
                        className="mt-6 w-full px-4 py-3 border border-transparent rounded-lg shadow-sm text-sm font-bold text-white bg-indigo-600 hover:bg-indigo-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-indigo-500 transition-all disabled:opacity-50 disabled:cursor-not-allowed print:hidden"
                        disabled={!canWrite}
                    >
                        {canWrite 
                            ? (editingSessionId ? 'Update Session in Database' : 'Save Session Attendance to Database') 
                            : 'Permission Denied (Read Only)'
                        }
                    </button>
                    {editingSessionId && canWrite && (
                        <button
                            onClick={() => {setEditingSessionId(null); setAttendanceRecords(initialRollRecords); setCurrentSession(prev => ({...prev, date: new Date().toISOString().split('T')[0], time: '10:00'}))}}
                            className="mt-2 w-full px-4 py-2 border border-slate-300 rounded-lg shadow-sm text-sm font-medium text-slate-700 bg-white hover:bg-slate-50 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-indigo-500 transition-all print:hidden"
                        >
                            Cancel Edit
                        </button>
                    )}
                </div>

                {/* --- 2. SEARCH AND DOWNLOAD SIDEBAR --- */}
                <div className="bg-white p-6 rounded-xl shadow-md border border-slate-200 h-fit print:hidden">
                    <h2 className="text-xl font-semibold text-green-600 mb-4 border-b pb-2">Search & Download</h2>
                    
                    <p className="text-slate-600 mb-4 text-sm">Select a previously saved session to download the Excel sheet.</p>

                    <div className="mb-6">
                        <label htmlFor="session-select" className="block text-sm font-medium text-slate-700 mb-2">
                            Select Session:
                        </label>
                        <select
                            id="session-select"
                            value={selectedSessionId}
                            onChange={(e) => setSelectedSessionId(e.target.value)}
                            className="mt-1 block w-full rounded-md border-slate-300 shadow-sm focus:border-green-500 focus:ring-green-500 p-2 border text-sm"
                            disabled={savedSessions.length === 0}
                        >
                            {savedSessions.length === 0 ? (
                                <option value="">No sessions saved yet</option>
                            ) : (
                                savedSessions.map(session => (
                                    <option key={session.id} value={session.id}>
                                        {session.date} ({session.day}) at {session.time}
                                    </option>
                                ))
                            )}
                        </select>
                    </div>
                    
                    <div className="flex flex-col gap-2">
                        {userId !== 'VIEW' && (
                            <button
                                onClick={handleDownloadSelected}
                                className="w-full px-4 py-2 border border-transparent rounded-lg shadow-sm text-sm font-medium text-white bg-green-600 hover:bg-green-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-green-500 transition-all disabled:opacity-50"
                                disabled={!selectedSessionId}
                            >
                                Download Excel
                            </button>
                        )}

                         {canWrite && (
                            <button
                                onClick={handleDownloadPdf}
                                className="w-full px-4 py-2 border border-transparent rounded-lg shadow-sm text-sm font-medium text-slate-700 bg-slate-200 hover:bg-slate-300 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-slate-500 transition-all disabled:opacity-50"
                                disabled={!selectedSessionId}
                            >
                                Download PDF (Admin)
                            </button>
                        )}
                        
                        {canWrite && selectedSessionData && (
                            <button
                                onClick={handleEditSession}
                                className="w-full px-4 py-2 border border-transparent rounded-lg shadow-sm text-sm font-medium text-white bg-blue-600 hover:bg-blue-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-blue-500 transition-all disabled:opacity-50"
                                disabled={editingSessionId === selectedSessionId}
                            >
                                {editingSessionId === selectedSessionId ? 'Currently Editing...' : 'Edit Selected Session'}
                            </button>
                        )}
                    </div>
                    
                    {/* --- VIEW SAVED DATA SECTION --- */}
                    {selectedSessionData ? (
                        <div className="mt-8 pt-4 border-t border-slate-200">
                            <h3 className="text-md font-semibold text-slate-700 mb-3">Session Preview</h3>
                            
                            <div className="grid grid-cols-1 gap-2 text-xs mb-4 p-3 bg-slate-50 rounded-lg border border-slate-100">
                                <p><span className="font-semibold text-slate-500">Date:</span> <span className="font-bold text-slate-800">{selectedSessionData.date}</span></p>
                                <p><span className="font-semibold text-slate-500">Location:</span> <span className="text-slate-800">{selectedSessionData.location}</span></p>
                            </div>

                            <div className="max-h-60 overflow-y-auto border rounded-lg shadow-inner">
                                <table className="min-w-full divide-y divide-slate-200">
                                    <thead className="bg-slate-100 sticky top-0"><tr>
                                        <th className="px-2 py-2 text-xs font-medium text-slate-600">Roll No.</th>
                                        <th className="px-2 py-2 text-xs font-medium text-slate-600">Status</th>
                                        <th className="px-2 py-2 text-xs font-medium text-slate-600">Reason</th>
                                    </tr></thead>
                                    <tbody className="bg-white divide-y divide-slate-100 text-xs">
                                        {selectedSessionData.rollRecords.map((record, index) => (
                                            <tr key={index} className={record.status === 'Absent' ? 'bg-red-50' : ''}>
                                                <td className="px-2 py-2 font-mono text-slate-900">{record.rollNo}</td>
                                                <td className={`px-2 py-2 font-bold ${record.status === 'Absent' ? 'text-red-600' : 'text-green-600'}`}>{record.status}</td>
                                                <td className="px-2 py-2 text-slate-600 truncate max-w-[100px]">{record.reason || '-'}</td>
                                            </tr>
                                        ))}
                                    </tbody>
                                </table>
                            </div>
                        </div>
                    ) : (
                        <div className="mt-8 pt-4 border-t border-slate-200 text-center text-xs text-slate-500 italic">
                            Select a session to preview.
                        </div>
                    )}

                    {savedSessions.length > 0 && (
                        <div className="mt-4 text-center text-xs text-slate-400 p-2">
                            Total Sessions: {savedSessions.length}
                        </div>
                    )}
                </div>

                {/* --- 3. ADMIN LOGIN HISTORY PANEL (Admin Only) --- */}
                {userRole === ROLES.ADMIN && (
                    <div className="lg:col-span-3 bg-white p-6 rounded-xl shadow-md border border-slate-200 mt-8 print:hidden">
                        <h2 className="text-xl font-semibold text-red-600 mb-4 border-b pb-2">Admin Login History (IP Log)</h2>
                        
                        {/* Login History Download Buttons */}
                        <div className="flex gap-4 mb-4">
                            <button
                                onClick={downloadLoginHistoryCsv}
                                className="px-4 py-2 border border-red-300 rounded-lg shadow-sm text-sm font-medium text-red-700 bg-red-50 hover:bg-red-100 focus:outline-none transition-all"
                                disabled={loginHistory.length === 0}
                            >
                                Download Log as CSV
                            </button>
                            <button
                                onClick={downloadLoginHistoryPdf}
                                className="px-4 py-2 border border-red-300 rounded-lg shadow-sm text-sm font-medium text-red-700 bg-red-50 hover:bg-red-100 focus:outline-none transition-all"
                                disabled={loginHistory.length === 0}
                            >
                                Download Log as PDF
                            </button>
                        </div>
                        
                        <div className="overflow-x-auto border rounded-lg">
                            <table className="min-w-full divide-y divide-slate-200">
                                <thead className="bg-slate-100"><tr>
                                    <th className="px-4 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider">Timestamp</th>
                                    <th className="px-4 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider">User/Role</th>
                                    <th className="px-4 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider">Username Entered</th>
                                    <th className="px-4 py-3 text-left text-xs font-bold text-slate-500 uppercase tracking-wider">Login IP</th>
                                </tr></thead>
                                <tbody className="bg-white divide-y divide-slate-200 text-xs">
                                    {loginHistory.length > 0 ? (
                                        loginHistory.map((log) => (
                                            <tr key={log.id} className={log.role === ROLES.ADMIN ? 'bg-red-50' : 'hover:bg-slate-50'}>
                                                <td className="px-4 py-3 whitespace-nowrap text-slate-700">
                                                    {log.timestamp ? new Date(log.timestamp).toLocaleString() : 'Pending'}
                                                </td>
                                                <td className={`px-4 py-3 whitespace-nowrap font-bold ${log.role === ROLES.ADMIN ? 'text-red-700' : 'text-blue-700'}`}>
                                                    {log.role}
                                                </td>
                                                <td className="px-4 py-3 whitespace-nowrap text-slate-600">
                                                    {log.userId || '-'}
                                                </td>
                                                <td className="px-4 py-3 whitespace-nowrap font-mono text-slate-800">
                                                    {log.ipAddress}
                                                </td>
                                            </tr>
                                        ))
                                    ) : (
                                        <tr>
                                            <td colSpan={4} className="px-4 py-4 text-center text-slate-500 italic">
                                                No login records found.
                                            </td>
                                        </tr>
                                    )}
                                </tbody>
                            </table>
                        </div>
                    </div>
                )}
            </div>
        </div>
    );
};

export default App;