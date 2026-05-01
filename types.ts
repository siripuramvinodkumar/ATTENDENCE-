export interface AttendanceRecord {
  rollNo: string;
  status: 'Present' | 'Absent';
  reason: string;
  timestamp?: string;
  location?: string;
}

export interface SessionData {
  id: string;
  date: string;
  day: string;
  time: string;
  location: string;
  rollRecords: AttendanceRecord[];
  createdAt: any; // Firestore Timestamp
  updatedAt?: any;
  recordedBy?: string;
}

export interface LoginLog {
  id: string;
  userId: string;
  role: string;
  ipAddress: string;
  timestamp: any; // Firestore Timestamp
}