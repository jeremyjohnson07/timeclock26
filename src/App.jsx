import React, { useState, useEffect, useMemo, useCallback } from 'react';
import { jsPDF } from 'jspdf';
import * as XLSX from 'xlsx';
import * as db from './supabase';

// Company Logo (base64 encoded)
const COMPANY_LOGO = '/logo.png';

// Company name
const COMPANY_NAME = 'IVS Group Inc.';

// US Holidays
const getUSHolidays = (year) => {
  const holidays = [];
  
  // New Year's Day - January 1
  holidays.push({
    name: "New Year's Day",
    date: new Date(year, 0, 1)
  });
  
  // Memorial Day - Last Monday in May
  const mayLast = new Date(year, 5, 0); // Last day of May
  const memorialDay = new Date(year, 4, mayLast.getDate() - ((mayLast.getDay() + 6) % 7));
  holidays.push({
    name: "Memorial Day",
    date: memorialDay
  });
  
  // July 4th - Independence Day
  holidays.push({
    name: "Independence Day",
    date: new Date(year, 6, 4)
  });
  
  // Labor Day - First Monday in September
  const laborDay = new Date(year, 8, 1);
  laborDay.setDate(1 + ((8 - laborDay.getDay()) % 7));
  holidays.push({
    name: "Labor Day",
    date: laborDay
  });
  
  // Thanksgiving - Fourth Thursday in November
  const thanksgiving = new Date(year, 10, 1);
  thanksgiving.setDate(1 + ((11 - thanksgiving.getDay()) % 7) + 21);
  holidays.push({
    name: "Thanksgiving",
    date: thanksgiving
  });
  
  // Christmas Day - December 25
  holidays.push({
    name: "Christmas Day",
    date: new Date(year, 11, 25)
  });
  
  return holidays;
};

// Check if a date is a holiday and return holiday info
const getHolidayForDate = (date) => {
  const d = new Date(date);
  d.setHours(0, 0, 0, 0);
  const year = d.getFullYear();
  const holidays = getUSHolidays(year);
  
  for (const holiday of holidays) {
    const hDate = new Date(holiday.date);
    hDate.setHours(0, 0, 0, 0);
    if (d.getTime() === hDate.getTime()) {
      return holiday;
    }
  }
  return null;
};

// Initial demo data
// Earn Codes define pay rules for employees (overtime calculation + holiday eligibility)
const initialEarnCodes = [
  { 
    id: 1, 
    code: 'OFFICE', 
    name: 'Office', 
    overtimeRule: 'weekly', // 'weekly' (after 40/week), 'daily' (after 8/day), 'none' (exempt)
    holidays: {
      newYears: true,
      memorialDay: true,
      july4th: true,
      thanksgiving: true,
      christmas: true
    },
    active: true 
  },
  { 
    id: 2, 
    code: 'SHOP', 
    name: 'Shop', 
    overtimeRule: 'daily',
    holidays: {
      newYears: true,
      memorialDay: true,
      july4th: true,
      thanksgiving: true,
      christmas: true
    },
    active: true 
  },
  { 
    id: 3, 
    code: 'PARTTM', 
    name: 'Part Time', 
    overtimeRule: 'weekly',
    holidays: {
      newYears: false,
      memorialDay: false,
      july4th: false,
      thanksgiving: false,
      christmas: false
    },
    active: true 
  },
  { 
    id: 4, 
    code: 'SALARY', 
    name: 'Salary Exempt', 
    overtimeRule: 'none',
    holidays: {
      newYears: true,
      memorialDay: true,
      july4th: true,
      thanksgiving: true,
      christmas: true
    },
    active: true 
  },
];

const initialUsers = [
  { id: 1, username: 'admin', password: 'admin123', name: 'System Admin', role: 'admin', locationId: null, title: '', managerId: null, earnCodeId: null, employeeNumber: '' },
  { id: 2, username: 'manager', password: 'manager123', name: 'Jane Manager', role: 'manager', locationId: null, title: 'Operations Manager', managerId: null, earnCodeId: 4, employeeNumber: '' },
  { id: 3, username: 'timekeeper', password: 'tk123', name: 'Tom Timekeeper', role: 'timekeeper', locationId: null, title: 'Payroll Specialist', managerId: null, earnCodeId: 4, employeeNumber: '' },
  { id: 4, username: 'employee1', password: 'emp123', name: 'John Smith', role: 'employee', locationId: null, title: 'Sales Associate', managerId: 2, earnCodeId: 1, employeeNumber: 'EMP001' },
  { id: 5, username: 'employee2', password: 'emp123', name: 'Sarah Johnson', role: 'employee', locationId: null, title: 'Customer Service Rep', managerId: 2, earnCodeId: 1, employeeNumber: 'EMP002' },
  { id: 6, username: 'employee3', password: 'emp123', name: 'Mike Williams', role: 'employee', locationId: null, title: 'Warehouse Associate', managerId: 2, earnCodeId: 2, employeeNumber: 'EMP003' },
  { id: 7, username: 'employee4', password: 'emp123', name: 'Emily Davis', role: 'employee', locationId: null, title: 'Administrative Assistant', managerId: 2, earnCodeId: 1, employeeNumber: 'EMP004' },
  { id: 8, username: 'employee5', password: 'emp123', name: 'Chris Martinez', role: 'employee', locationId: null, title: 'Technician', managerId: 2, earnCodeId: 2, employeeNumber: 'EMP005' },
  { id: 9, username: 'employee6', password: 'emp123', name: 'Jessica Brown', role: 'employee', locationId: null, title: 'Receptionist', managerId: 2, earnCodeId: 3, employeeNumber: 'EMP006' },
  { id: 10, username: 'employee7', password: 'emp123', name: 'David Wilson', role: 'employee', locationId: null, title: 'Driver', managerId: 2, earnCodeId: 2, employeeNumber: 'EMP007' },
  { id: 11, username: 'employee8', password: 'emp123', name: 'Amanda Taylor', role: 'employee', locationId: null, title: 'Accountant', managerId: 2, earnCodeId: 4, employeeNumber: 'EMP008' },
  { id: 12, username: 'employee9', password: 'emp123', name: 'Robert Anderson', role: 'employee', locationId: null, title: 'Maintenance', managerId: 2, earnCodeId: 2, employeeNumber: 'EMP009' },
  { id: 13, username: 'employee10', password: 'emp123', name: 'Lisa Thomas', role: 'employee', locationId: null, title: 'HR Coordinator', managerId: 2, earnCodeId: 1, employeeNumber: 'EMP010' },
];

const initialLocations = []; // { id, name, address }

// Generate demo punches for all employees for the past 3 weeks
const generateDemoPunches = () => {
  const punches = [];
  const employees = [4, 5, 6, 7, 8, 9, 10, 11, 12, 13]; // Employee IDs
  const today = new Date();
  let punchId = 1000;
  
  // Generate punches for past 21 days (3 weeks)
  for (let daysAgo = 0; daysAgo < 21; daysAgo++) {
    const date = new Date(today);
    date.setDate(date.getDate() - daysAgo);
    const dayOfWeek = date.getDay();
    
    // Skip weekends for most employees
    if (dayOfWeek === 0 || dayOfWeek === 6) continue;
    
    employees.forEach((empId, empIndex) => {
      // Vary start times between 7:30 AM and 9:00 AM
      const startHour = 7 + Math.floor(empIndex / 4);
      const startMinute = (empIndex * 7 + daysAgo * 3) % 60;
      
      // Vary end times between 4:00 PM and 6:00 PM
      const endHour = 16 + Math.floor(empIndex / 5);
      const endMinute = (empIndex * 11 + daysAgo * 5) % 60;
      
      // Some employees have random variations
      const lateStart = (empIndex + daysAgo) % 7 === 0;
      const earlyEnd = (empIndex + daysAgo) % 11 === 0;
      
      // Skip some days randomly for realism (sick days, PTO, etc)
      if ((empId + daysAgo) % 13 === 0) return;
      
      // Clock in
      const clockIn = new Date(date);
      clockIn.setHours(lateStart ? startHour + 1 : startHour, startMinute, 0, 0);
      
      punches.push({
        id: punchId++,
        userId: empId,
        type: 'in',
        timestamp: clockIn.getTime(),
        lateNote: lateStart ? 'Traffic delay' : null
      });
      
      // Clock out
      const clockOut = new Date(date);
      clockOut.setHours(earlyEnd ? endHour - 1 : endHour, endMinute, 0, 0);
      
      punches.push({
        id: punchId++,
        userId: empId,
        type: 'out',
        timestamp: clockOut.getTime()
      });
      
      // Some employees have lunch punches
      if (empIndex % 3 === 0) {
        const lunchOut = new Date(date);
        lunchOut.setHours(12, 0, 0, 0);
        
        const lunchIn = new Date(date);
        lunchIn.setHours(12, 30, 0, 0);
        
        punches.push({
          id: punchId++,
          userId: empId,
          type: 'out',
          timestamp: lunchOut.getTime()
        });
        
        punches.push({
          id: punchId++,
          userId: empId,
          type: 'in',
          timestamp: lunchIn.getTime()
        });
      }
    });
  }
  
  return punches;
};

const initialPunches = generateDemoPunches();

// Schedule structure: { id, userId, dayOfWeek (0-6, Sun-Sat), startTime: "HH:MM", endTime: "HH:MM" }
const generateDemoSchedules = () => {
  const schedules = [];
  const employees = [4, 5, 6, 7, 8, 9, 10, 11, 12, 13];
  let scheduleId = 100;
  
  employees.forEach((empId, idx) => {
    // Monday through Friday schedules
    for (let day = 1; day <= 5; day++) {
      const startHour = 7 + Math.floor(idx / 4);
      const endHour = 16 + Math.floor(idx / 5);
      
      schedules.push({
        id: scheduleId++,
        userId: empId,
        dayOfWeek: day,
        startTime: `${String(startHour).padStart(2, '0')}:00`,
        endTime: `${String(endHour).padStart(2, '0')}:00`
      });
    }
  });
  
  return schedules;
};

const initialSchedules = generateDemoSchedules();

// Utility functions
const formatTime = (date) => {
  return new Date(date).toLocaleTimeString('en-US', { 
    hour: '2-digit', 
    minute: '2-digit', 
    second: '2-digit',
    hour12: true 
  });
};

const formatDate = (date) => {
  return new Date(date).toLocaleDateString('en-US', { 
    weekday: 'long', 
    year: 'numeric', 
    month: 'long', 
    day: 'numeric' 
  });
};

const formatShortDate = (date) => {
  return new Date(date).toLocaleDateString('en-US', { 
    month: 'short', 
    day: 'numeric'
  });
};

const formatShortDateWithYear = (date) => {
  return new Date(date).toLocaleDateString('en-US', { 
    month: 'short', 
    day: 'numeric',
    year: 'numeric'
  });
};

const formatDateTime = (timestamp) => {
  const d = new Date(timestamp);
  return `${d.toLocaleDateString()} ${d.toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true })}`;
};

// Convert 24-hour time string (HH:MM) to 12-hour format with AM/PM
const formatTime12Hour = (time24) => {
  if (!time24) return '';
  const [hours, minutes] = time24.split(':').map(Number);
  const period = hours >= 12 ? 'PM' : 'AM';
  const hours12 = hours % 12 || 12;
  return `${hours12}:${String(minutes).padStart(2, '0')} ${period}`;
};

// Get the Sunday that starts the week containing the given date
const getWeekStart = (date) => {
  const d = new Date(date);
  const day = d.getDay();
  d.setDate(d.getDate() - day);
  d.setHours(0, 0, 0, 0);
  return d;
};

// Get the Saturday that ends the week containing the given date
const getWeekEnd = (date) => {
  const d = new Date(date);
  const day = d.getDay();
  d.setDate(d.getDate() + (6 - day));
  d.setHours(23, 59, 59, 999);
  return d;
};

const getDayName = (date) => {
  return new Date(date).toLocaleDateString('en-US', { weekday: 'short' });
};

const isWeekend = (date) => {
  const day = new Date(date).getDay();
  return day === 0 || day === 6; // Sunday = 0, Saturday = 6
};

// Calculate hours between two timestamps
const calculateHours = (startTime, endTime) => {
  return (endTime - startTime) / (1000 * 60 * 60);
};

// Punch Validation Rules
const validatePunch = (newPunchTimestamp, newPunchType, userId, existingPunches, approvals, options = {}) => {
  const errors = [];
  const warnings = [];
  const punchDate = new Date(newPunchTimestamp);
  
  // Get punches for the same day
  const dayStart = new Date(punchDate);
  dayStart.setHours(0, 0, 0, 0);
  const dayEnd = new Date(punchDate);
  dayEnd.setHours(23, 59, 59, 999);
  
  const dayPunches = existingPunches
    .filter(p => p.userId === userId && p.timestamp >= dayStart.getTime() && p.timestamp <= dayEnd.getTime())
    .sort((a, b) => a.timestamp - b.timestamp);
  
  const lastPunchOfDay = dayPunches[dayPunches.length - 1];
  
  // === BASIC VALIDATION ===
  
  // Rule: No future punches
  if (newPunchTimestamp > Date.now()) {
    errors.push('Cannot add punches for future dates or times.');
  }
  
  // Rule: No OUT without IN
  if (newPunchType === 'out' && dayPunches.length === 0) {
    errors.push('Cannot add an OUT punch without an IN punch first.');
  }
  
  // Rule: No duplicate IN (can\'t clock in if last punch was IN)
  if (newPunchType === 'in' && lastPunchOfDay && lastPunchOfDay.type === 'in') {
    errors.push('Cannot add an IN punch - employee is already clocked in. Add an OUT punch first.');
  }
  
  // Rule: No duplicate OUT (can\'t clock out if last punch was OUT)
  if (newPunchType === 'out' && lastPunchOfDay && lastPunchOfDay.type === 'out') {
    errors.push('Cannot add an OUT punch - employee is already clocked out. Add an IN punch first.');
  }
  
  // Rule: Chronological order - new punch must be after last punch
  if (lastPunchOfDay && newPunchTimestamp <= lastPunchOfDay.timestamp) {
    const lastPunchTime = new Date(lastPunchOfDay.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true });
    errors.push(`Punch time must be after the last punch at ${lastPunchTime}.`);
  }
  
  // Rule: Minimum time between punches (1 minute)
  if (lastPunchOfDay) {
    const timeDiff = (newPunchTimestamp - lastPunchOfDay.timestamp) / (1000 * 60); // in minutes
    if (timeDiff > 0 && timeDiff < 1) {
      errors.push('Punches must be at least 1 minute apart.');
    }
  }
  
  // === TIME-BASED RULES (Warnings) ===
  
  // Rule: Maximum shift length (16 hours)
  if (newPunchType === 'out' && dayPunches.length > 0) {
    const firstIn = dayPunches.find(p => p.type === 'in');
    if (firstIn) {
      const shiftHours = (newPunchTimestamp - firstIn.timestamp) / (1000 * 60 * 60);
      if (shiftHours > 16) {
        warnings.push(`Warning: This creates a ${shiftHours.toFixed(1)} hour shift. Please verify this is correct.`);
      }
    }
  }
  
  // Rule: Reasonable hours (outside 5 AM - 11 PM)
  const punchHour = punchDate.getHours();
  if (punchHour < 5 || punchHour >= 23) {
    warnings.push('Warning: This punch is outside normal working hours (5 AM - 11 PM). Please verify.');
  }
  
  // === ADMINISTRATIVE RULES ===
  
  // Rule: No edits to processed timesheets
  const weekStart = getWeekStart(punchDate);
  const approval = approvals.find(a => a.userId === userId && a.weekStart === weekStart.getTime());
  
  if (approval?.processedAt) {
    errors.push('Cannot modify punches for a timesheet that has already been processed for payroll.');
  }
  
  // Rule: Warn about approved timesheets (but allow with confirmation)
  if (approval && !approval.processedAt && !options.bypassApprovalWarning) {
    warnings.push('Warning: This timesheet has been approved. Adding/editing punches will require re-approval.');
  }
  
  return {
    isValid: errors.length === 0,
    errors,
    warnings,
    requiresConfirmation: warnings.length > 0
  };
};

// Validate punch edit
const validatePunchEdit = (punchId, newTimestamp, existingPunches, approvals, userId) => {
  const errors = [];
  const warnings = [];
  const punchDate = new Date(newTimestamp);
  
  // Get the punch being edited
  const punchToEdit = existingPunches.find(p => p.id === punchId);
  if (!punchToEdit) {
    errors.push('Punch not found.');
    return { isValid: false, errors, warnings, requiresConfirmation: false };
  }
  
  // Get punches for the same day, excluding the one being edited
  const dayStart = new Date(punchDate);
  dayStart.setHours(0, 0, 0, 0);
  const dayEnd = new Date(punchDate);
  dayEnd.setHours(23, 59, 59, 999);
  
  const otherDayPunches = existingPunches
    .filter(p => p.userId === userId && p.id !== punchId && p.timestamp >= dayStart.getTime() && p.timestamp <= dayEnd.getTime())
    .sort((a, b) => a.timestamp - b.timestamp);
  
  // Rule: No future punches
  if (newTimestamp > Date.now()) {
    errors.push('Cannot set punch time to a future date or time.');
  }
  
  // Rule: Check chronological order with surrounding punches
  const punchBefore = otherDayPunches.filter(p => p.timestamp < newTimestamp).pop();
  const punchAfter = otherDayPunches.find(p => p.timestamp > newTimestamp);
  
  if (punchBefore && punchBefore.type === punchToEdit.type) {
    errors.push(`Cannot have two consecutive ${punchToEdit.type.toUpperCase()} punches.`);
  }
  
  if (punchAfter && punchAfter.type === punchToEdit.type) {
    errors.push(`Cannot have two consecutive ${punchToEdit.type.toUpperCase()} punches.`);
  }
  
  // Rule: Minimum time between punches
  if (punchBefore) {
    const timeDiff = (newTimestamp - punchBefore.timestamp) / (1000 * 60);
    if (timeDiff < 1) {
      errors.push('Punches must be at least 1 minute apart.');
    }
  }
  
  if (punchAfter) {
    const timeDiff = (punchAfter.timestamp - newTimestamp) / (1000 * 60);
    if (timeDiff < 1) {
      errors.push('Punches must be at least 1 minute apart.');
    }
  }
  
  // Rule: Reasonable hours
  const punchHour = punchDate.getHours();
  if (punchHour < 5 || punchHour >= 23) {
    warnings.push('Warning: This punch is outside normal working hours (5 AM - 11 PM). Please verify.');
  }
  
  // Rule: Check for processed timesheet
  const weekStart = getWeekStart(punchDate);
  const approval = approvals.find(a => a.userId === userId && a.weekStart === weekStart.getTime());
  
  if (approval?.processedAt) {
    errors.push('Cannot modify punches for a timesheet that has already been processed for payroll.');
  }
  
  if (approval && !approval.processedAt) {
    warnings.push('Warning: This timesheet has been approved. Editing will require re-approval.');
  }
  
  return {
    isValid: errors.length === 0,
    errors,
    warnings,
    requiresConfirmation: warnings.length > 0
  };
};

// Validate punch deletion
const validatePunchDelete = (punchId, existingPunches, approvals) => {
  const errors = [];
  const warnings = [];
  
  const punchToDelete = existingPunches.find(p => p.id === punchId);
  if (!punchToDelete) {
    errors.push('Punch not found.');
    return { isValid: false, errors, warnings, requiresConfirmation: false };
  }
  
  const punchDate = new Date(punchToDelete.timestamp);
  const weekStart = getWeekStart(punchDate);
  const approval = approvals.find(a => a.userId === punchToDelete.userId && a.weekStart === weekStart.getTime());
  
  if (approval?.processedAt) {
    errors.push('Cannot delete punches from a timesheet that has already been processed for payroll.');
  }
  
  if (approval && !approval.processedAt) {
    warnings.push('Warning: This timesheet has been approved. Deleting will require re-approval.');
  }
  
  return {
    isValid: errors.length === 0,
    errors,
    warnings,
    requiresConfirmation: warnings.length > 0
  };
};

// Main App Component
export default function TimeClockApp() {
  // Database state
  const [users, setUsers] = useState([]);
  const [punches, setPunches] = useState([]);
  const [schedules, setSchedules] = useState([]);
  const [locations, setLocations] = useState([]);
  const [earnCodes, setEarnCodes] = useState([]);
  const [approvals, setApprovals] = useState([]);
  const [notifications, setNotifications] = useState([]);
  const [ptoEntries, setPtoEntries] = useState([]);
  const [missedPunchIssues, setMissedPunchIssues] = useState([]);
  
  // Loading state
  const [isLoading, setIsLoading] = useState(true);
  const [loadError, setLoadError] = useState(null);
  
  // UI state
  const [currentUser, setCurrentUser] = useState(null);
  const [currentTime, setCurrentTime] = useState(new Date());
  const [view, setView] = useState('clock'); // clock, dashboard, timesheet, approvals, payroll, manage-users, schedules
  
  // Set appropriate default view when user logs in
  useEffect(() => {
    if (currentUser?.role === 'admin' || currentUser?.role === 'manager') {
      setView('dashboard');
    } else if (currentUser?.role === 'timekeeper') {
      setView('payroll');
    } else {
      setView('clock');
    }
  }, [currentUser]);
  
  const [selectedWeek, setSelectedWeek] = useState(getWeekStart(new Date()));
  const [dashboardWeek, setDashboardWeek] = useState(getWeekStart(new Date()));
  
  // Reset week to current when switching to certain views
  useEffect(() => {
    if (view === 'timesheet' || view === 'approvals') {
      setSelectedWeek(getWeekStart(new Date()));
    }
    if (view === 'dashboard') {
      setDashboardWeek(getWeekStart(new Date()));
    }
  }, [view]);
  
  const [selectedEmployee, setSelectedEmployee] = useState(null);
  const [loginError, setLoginError] = useState('');
  const [showAddPunch, setShowAddPunch] = useState(false);
  const [showAddPunchForDay, setShowAddPunchForDay] = useState(null); // { userId, date }
  const [showAddUser, setShowAddUser] = useState(false);
  const [showImportUsers, setShowImportUsers] = useState(false);
  const [showEditPunch, setShowEditPunch] = useState(null);
  const [showLateNote, setShowLateNote] = useState(false);
  const [pendingPunch, setPendingPunch] = useState(null);
  const [showManageEarnCodes, setShowManageEarnCodes] = useState(false);
  const [showEditUser, setShowEditUser] = useState(null);
  const [showManageLocations, setShowManageLocations] = useState(false);
  const [showPtoModal, setShowPtoModal] = useState(null); // { date, maxHours }
  const [showApprovalQueue, setShowApprovalQueue] = useState(false);
  const [showMissedPunchModal, setShowMissedPunchModal] = useState(null); // { issue, mode: 'employee' | 'manager' }
  const [showScheduleModal, setShowScheduleModal] = useState(null); // userId for editing schedule

  // Load initial data from Supabase
  useEffect(() => {
    const loadData = async () => {
      try {
        setIsLoading(true);
        setLoadError(null);
        
        const [
          usersData,
          punchesData,
          schedulesData,
          locationsData,
          earnCodesData,
          approvalsData,
          notificationsData,
          ptoData,
          missedPunchData
        ] = await Promise.all([
          db.fetchUsers(),
          db.fetchPunches(),
          db.fetchSchedules(),
          db.fetchLocations(),
          db.fetchEarnCodes(),
          db.fetchApprovals(),
          db.fetchNotifications(),
          db.fetchPtoEntries(),
          db.fetchMissedPunchIssues()
        ]);
        
        setUsers(usersData);
        setPunches(punchesData);
        setSchedules(schedulesData);
        setLocations(locationsData);
        setEarnCodes(earnCodesData);
        setApprovals(approvalsData);
        setNotifications(notificationsData);
        setPtoEntries(ptoData);
        setMissedPunchIssues(missedPunchData);
        
        setIsLoading(false);
      } catch (error) {
        console.error('Error loading data:', error);
        setLoadError(error.message);
        setIsLoading(false);
      }
    };
    
    loadData();
  }, []);

  // Set up real-time subscriptions
  useEffect(() => {
    const subscriptions = [];
    
    // Subscribe to users changes
    subscriptions.push(
      db.subscribeToTable('users', () => {
        db.fetchUsers().then(setUsers).catch(console.error);
      })
    );
    
    // Subscribe to punches changes
    subscriptions.push(
      db.subscribeToTable('punches', () => {
        db.fetchPunches().then(setPunches).catch(console.error);
      })
    );
    
    // Subscribe to schedules changes
    subscriptions.push(
      db.subscribeToTable('schedules', () => {
        db.fetchSchedules().then(setSchedules).catch(console.error);
      })
    );
    
    // Subscribe to locations changes
    subscriptions.push(
      db.subscribeToTable('locations', () => {
        db.fetchLocations().then(setLocations).catch(console.error);
      })
    );
    
    // Subscribe to earn_codes changes
    subscriptions.push(
      db.subscribeToTable('earn_codes', () => {
        db.fetchEarnCodes().then(setEarnCodes).catch(console.error);
      })
    );
    
    // Subscribe to approvals changes
    subscriptions.push(
      db.subscribeToTable('approvals', () => {
        db.fetchApprovals().then(setApprovals).catch(console.error);
      })
    );
    
    // Subscribe to notifications changes
    subscriptions.push(
      db.subscribeToTable('notifications', () => {
        db.fetchNotifications().then(setNotifications).catch(console.error);
      })
    );
    
    // Subscribe to pto_entries changes
    subscriptions.push(
      db.subscribeToTable('pto_entries', () => {
        db.fetchPtoEntries().then(setPtoEntries).catch(console.error);
      })
    );
    
    // Subscribe to missed_punch_issues changes
    subscriptions.push(
      db.subscribeToTable('missed_punch_issues', () => {
        db.fetchMissedPunchIssues().then(setMissedPunchIssues).catch(console.error);
      })
    );
    
    // Cleanup subscriptions on unmount
    return () => {
      subscriptions.forEach(sub => db.unsubscribe(sub));
    };
  }, []);

  // Update clock every second
  useEffect(() => {
    const timer = setInterval(() => setCurrentTime(new Date()), 1000);
    return () => clearInterval(timer);
  }, []);

  // Get last punch for current user
  const getLastPunch = (userId) => {
    const userPunches = punches
      .filter(p => p.userId === userId)
      .sort((a, b) => b.timestamp - a.timestamp);
    return userPunches[0];
  };

  const isClockedIn = currentUser ? getLastPunch(currentUser.id)?.type === 'in' : false;

  // Login handler
  const handleLogin = (username, password) => {
    const user = users.find(u => u.username === username && u.password === password);
    if (user) {
      setCurrentUser(user);
      setLoginError('');
      setView('clock');
    } else {
      setLoginError('Invalid username or password');
    }
  };

  // Check if employee is late based on schedule
  const checkIfLate = (userId) => {
    const now = new Date();
    const dayOfWeek = now.getDay();
    const currentMinutes = now.getHours() * 60 + now.getMinutes();
    
    const todaySchedule = schedules.find(s => s.userId === userId && s.dayOfWeek === dayOfWeek);
    if (!todaySchedule) return false;
    
    const [schedHours, schedMins] = todaySchedule.startTime.split(':').map(Number);
    const scheduledMinutes = schedHours * 60 + schedMins;
    
    // Late if more than 5 minutes past scheduled start
    return currentMinutes > scheduledMinutes + 5;
  };

  // Clock in/out handler
  const handlePunch = async () => {
    const punchType = isClockedIn ? 'out' : 'in';
    
    // Check if clocking in late
    if (punchType === 'in' && checkIfLate(currentUser.id)) {
      setPendingPunch({
        userId: currentUser.id,
        type: punchType,
        timestamp: Date.now()
      });
      setShowLateNote(true);
      return;
    }
    
    try {
      const punchData = {
        userId: currentUser.id,
        type: punchType,
        timestamp: Date.now()
      };
      const newPunch = await db.createPunch(punchData);
      setPunches([...punches, newPunch]);
    } catch (error) {
      console.error('Error recording punch:', error);
      alert('Failed to record punch: ' + error.message);
    }
  };

  // Handle late punch with note
  const handleLatePunchSubmit = async (note) => {
    if (pendingPunch) {
      try {
        const punchData = { ...pendingPunch, lateNote: note };
        const newPunch = await db.createPunch(punchData);
        setPunches([...punches, newPunch]);
        setPendingPunch(null);
        setShowLateNote(false);
      } catch (error) {
        console.error('Error recording late punch:', error);
        alert('Failed to record punch: ' + error.message);
      }
    }
  };

  // Add punch for a specific day (manager/admin function)
  const handleAddPunchForDay = async (userId, date, punchType, hour, minute, ampm) => {
    const punchDate = new Date(date);
    let hours24 = parseInt(hour);
    if (ampm === 'PM' && hours24 !== 12) hours24 += 12;
    if (ampm === 'AM' && hours24 === 12) hours24 = 0;
    punchDate.setHours(hours24, parseInt(minute), 0, 0);
    
    // Validate the punch
    const validation = validatePunch(punchDate.getTime(), punchType, userId, punches, approvals);
    
    if (!validation.isValid) {
      alert('Cannot add punch:\n\n' + validation.errors.join('\n'));
      return false;
    }
    
    // Show warnings and ask for confirmation
    if (validation.warnings.length > 0) {
      const proceed = confirm(validation.warnings.join('\n') + '\n\nDo you want to proceed?');
      if (!proceed) return false;
    }
    
    try {
      const punchData = {
        userId,
        type: punchType,
        timestamp: punchDate.getTime(),
        lateNote: `Added by ${currentUser.name} on ${new Date().toLocaleString()}`
      };
      const newPunch = await db.createPunch(punchData);
      setPunches([...punches, newPunch]);
      return true;
    } catch (error) {
      console.error('Error adding punch:', error);
      alert('Failed to add punch: ' + error.message);
      return false;
    }
  };

  // Add or update schedule
  const handleSaveSchedule = async (userId, dayOfWeek, startTime, endTime) => {
    try {
      const scheduleData = { userId, dayOfWeek, startTime, endTime };
      const savedSchedule = await db.upsertSchedule(scheduleData);
      
      const existingIndex = schedules.findIndex(s => s.userId === userId && s.dayOfWeek === dayOfWeek);
      if (existingIndex >= 0) {
        const updated = [...schedules];
        updated[existingIndex] = savedSchedule;
        setSchedules(updated);
      } else {
        setSchedules([...schedules, savedSchedule]);
      }
    } catch (error) {
      console.error('Error saving schedule:', error);
      alert('Failed to save schedule: ' + error.message);
    }
  };

  // Delete schedule
  const handleDeleteSchedule = async (userId, dayOfWeek) => {
    try {
      const schedule = schedules.find(s => s.userId === userId && s.dayOfWeek === dayOfWeek);
      if (schedule) {
        await db.deleteSchedule(schedule.id);
        setSchedules(schedules.filter(s => !(s.userId === userId && s.dayOfWeek === dayOfWeek)));
      }
    } catch (error) {
      console.error('Error deleting schedule:', error);
      alert('Failed to delete schedule: ' + error.message);
    }
  };

  // Get PTO hours for a user in a specific week
  const getPtoHoursForWeek = (userId, weekStart) => {
    const weekEnd = getWeekEnd(weekStart);
    return ptoEntries
      .filter(p => {
        const ptoDate = new Date(p.date);
        return p.userId === userId && ptoDate >= weekStart && ptoDate <= weekEnd;
      })
      .reduce((sum, p) => sum + p.hours, 0);
  };

  // Get Holiday hours for a user in a specific week
  // Map holiday names to earn code keys
  const getHolidayKey = (holidayName) => {
    const mapping = {
      "New Year's Day": 'newYears',
      "Memorial Day": 'memorialDay',
      "Independence Day": 'july4th',
      "Thanksgiving": 'thanksgiving',
      "Christmas Day": 'christmas'
    };
    return mapping[holidayName] || null;
  };

  // Check if user is eligible for a specific holiday based on their earn code
  const isUserEligibleForHoliday = (userId, holiday) => {
    if (!holiday) return false;
    const user = users.find(u => u.id === userId);
    const earnCode = earnCodes.find(ec => ec.id === user?.earnCodeId);
    if (!earnCode) return false;
    
    const holidayKey = getHolidayKey(holiday.name);
    return holidayKey ? earnCode.holidays?.[holidayKey] === true : false;
  };

  const getHolidayHoursForWeek = (userId, weekStart) => {
    const timesheet = calculateTimesheet(userId, weekStart);
    return timesheet.days.reduce((sum, day) => {
      const holiday = getHolidayForDate(day.date);
      const isEligible = isUserEligibleForHoliday(userId, holiday);
      return sum + (isEligible ? 8 : 0);
    }, 0);
  };

  // Get weeks with punches for a user (for finding pending timesheets)
  const getWeeksWithActivity = (userId) => {
    const userPunches = punches.filter(p => p.userId === userId);
    const weeks = new Set();
    userPunches.forEach(p => {
      const weekStart = getWeekStart(new Date(p.timestamp));
      weeks.add(weekStart.getTime());
    });
    return Array.from(weeks).map(ts => new Date(ts)).sort((a, b) => b - a);
  };

  // Get pending timesheets for approval (for managers - their direct reports, for admins - all)
  const getPendingTimesheets = () => {
    const currentWeekStart = getWeekStart(new Date());
    const employees = users.filter(u => u.role === 'employee');
    const pending = [];

    employees.forEach(emp => {
      // Check if this manager/admin should see this employee
      if (currentUser.role === 'manager' && emp.managerId !== currentUser.id) return;
      
      // Get all weeks with activity for this employee
      const weeks = getWeeksWithActivity(emp.id);
      
      weeks.forEach(weekStart => {
        // Only show completed weeks (before current week)
        if (weekStart.getTime() >= currentWeekStart.getTime()) return;
        
        // Check if already approved
        const approval = approvals.find(a => a.userId === emp.id && a.weekStart === weekStart.getTime());
        if (approval) return;
        
        const timesheet = calculateTimesheet(emp.id, weekStart);
        if (timesheet.totalHours === 0) return; // Skip weeks with no hours
        
        pending.push({
          employee: emp,
          weekStart,
          timesheet,
          ptoHours: getPtoHoursForWeek(emp.id, weekStart),
          holidayHours: getHolidayHoursForWeek(emp.id, weekStart)
        });
      });
    });

    return pending.sort((a, b) => b.weekStart - a.weekStart);
  };

  // Get approved timesheets ready for processing (for timekeepers)
  const getApprovedTimesheets = () => {
    const approvedNotProcessed = approvals.filter(a => !a.processedAt);
    return approvedNotProcessed.map(approval => {
      const emp = users.find(u => u.id === approval.userId);
      const weekStart = new Date(approval.weekStart);
      const timesheet = calculateTimesheet(approval.userId, weekStart);
      const empEarnCode = earnCodes.find(ec => ec.id === emp?.earnCodeId);
      return {
        approval,
        employee: emp,
        earnCode: empEarnCode,
        weekStart,
        timesheet,
        ptoHours: getPtoHoursForWeek(approval.userId, weekStart),
        holidayHours: getHolidayHoursForWeek(approval.userId, weekStart)
      };
    }).sort((a, b) => b.weekStart - a.weekStart);
  };

  // Get approved timesheets for the approvals view (filtered by role)
  const getApprovedTimesheetsForView = () => {
    const currentWeekStart = getWeekStart(new Date());
    return approvals
      .filter(a => {
        // Only show non-processed approvals
        if (a.processedAt) return false;
        
        // Filter by manager if current user is manager
        if (currentUser.role === 'manager') {
          const emp = users.find(u => u.id === a.userId);
          if (!emp || emp.managerId !== currentUser.id) return false;
        }
        
        return true;
      })
      .map(approval => {
        const emp = users.find(u => u.id === approval.userId);
        const weekStart = new Date(approval.weekStart);
        const timesheet = calculateTimesheet(approval.userId, weekStart);
        return {
          approval,
          employee: emp,
          weekStart,
          timesheet,
          ptoHours: getPtoHoursForWeek(approval.userId, weekStart),
          holidayHours: getHolidayHoursForWeek(approval.userId, weekStart)
        };
      })
      .sort((a, b) => b.approval.approvedAt - a.approval.approvedAt);
  };

  // Mark timesheets as processed
  const handleMarkProcessed = async (approvalIds) => {
    try {
      const processData = {
        processedAt: Date.now(),
        processedBy: currentUser.id,
        processedByName: currentUser.name
      };
      
      // Find matching approvals and update them
      const updatedApprovals = [];
      for (const id of approvalIds) {
        if (typeof id === 'object') {
          const approval = approvals.find(a => a.userId === id.userId && a.weekStart === id.weekStart);
          if (approval) {
            await db.updateApproval(approval.id, processData);
            updatedApprovals.push({ ...approval, ...processData });
            
            // Create notification
            const weekStart = new Date(id.weekStart);
            const weekEnd = getWeekEnd(weekStart);
            const notificationData = {
              userId: id.userId,
              message: `Your timesheet for ${formatShortDate(weekStart)} - ${formatShortDate(weekEnd)} has been processed for payroll.`,
              type: 'processed',
              readBy: []
            };
            const newNotification = await db.createNotification(notificationData);
            setNotifications(prev => [...prev, newNotification]);
          }
        }
      }
      
      // Update local state
      setApprovals(approvals.map(a => {
        const updated = updatedApprovals.find(u => u.id === a.id);
        return updated || a;
      }));
    } catch (error) {
      console.error('Error marking as processed:', error);
      alert('Failed to process timesheets: ' + error.message);
    }
  };

  // Approve timesheet
  const handleApproveTimesheet = async (userId, weekStart) => {
    const existingApproval = approvals.find(a => a.userId === userId && a.weekStart === weekStart.getTime());
    if (existingApproval) return; // Already approved
    
    try {
      const newApprovalData = {
        userId,
        weekStart: weekStart.getTime(),
        approvedBy: currentUser.id,
        approvedAt: Date.now(),
        approverName: currentUser.name,
        processedAt: null,
        processedBy: null,
        processedByName: null
      };
      const newApproval = await db.createApproval(newApprovalData);
      setApprovals([...approvals, newApproval]);
      
      // Create notification for the employee
      const weekEnd = getWeekEnd(weekStart);
      const notificationData = {
        userId,
        message: `Your timesheet for ${formatShortDate(weekStart)} - ${formatShortDate(weekEnd)} has been approved by ${currentUser.name}.`,
        type: 'approval',
        readBy: []
      };
      const newNotification = await db.createNotification(notificationData);
      setNotifications(prev => [...prev, newNotification]);
    } catch (error) {
      console.error('Error approving timesheet:', error);
      alert('Failed to approve timesheet: ' + error.message);
    }
  };

  // Dismiss notification
  const dismissNotification = async (notificationId) => {
    try {
      const notification = notifications.find(n => n.id === notificationId);
      if (notification) {
        const updatedReadBy = [...notification.readBy, currentUser.id];
        await db.updateNotification(notificationId, { readBy: updatedReadBy });
        setNotifications(prev => prev.map(n => 
          n.id === notificationId 
            ? { ...n, readBy: updatedReadBy }
            : n
        ));
      }
    } catch (error) {
      console.error('Error dismissing notification:', error);
    }
  };

  // Get unread notifications for current user
  const getUnreadNotifications = () => {
    if (!currentUser) return [];
    return notifications.filter(n => 
      n.userId === currentUser.id && !n.readBy.includes(currentUser.id)
    );
  };

  // Revoke approval
  const handleRevokeApproval = async (userId, weekStart) => {
    try {
      await db.deleteApproval(userId, weekStart.getTime());
      setApprovals(approvals.filter(a => !(a.userId === userId && a.weekStart === weekStart.getTime())));
    } catch (error) {
      console.error('Error revoking approval:', error);
      alert('Failed to revoke approval: ' + error.message);
    }
  };

  // Get approval status
  const getApproval = (userId, weekStart) => {
    return approvals.find(a => a.userId === userId && a.weekStart === weekStart.getTime());
  };

  // Add PTO
  const handleAddPto = async (date, hours) => {
    const dateStart = new Date(date);
    dateStart.setHours(0, 0, 0, 0);
    
    // Find existing PTO for this user/date
    const existingPto = ptoEntries.find(p => 
      p.userId === currentUser.id && p.date === dateStart.getTime()
    );
    
    try {
      if (hours > 0) {
        if (existingPto) {
          // Delete the old one first, then create new
          await db.deletePtoEntry(existingPto.id);
        }
        const newPtoData = {
          userId: currentUser.id,
          date: dateStart.getTime(),
          hours
        };
        const newPto = await db.createPtoEntry(newPtoData);
        const filtered = ptoEntries.filter(p => p.id !== existingPto?.id);
        setPtoEntries([...filtered, newPto]);
      } else if (existingPto) {
        await db.deletePtoEntry(existingPto.id);
        setPtoEntries(ptoEntries.filter(p => p.id !== existingPto.id));
      }
      setShowPtoModal(null);
    } catch (error) {
      console.error('Error saving PTO:', error);
      alert('Failed to save PTO: ' + error.message);
    }
  };

  // Get PTO for a specific user and date
  const getPtoForDate = (userId, date) => {
    const dateStart = new Date(date);
    dateStart.setHours(0, 0, 0, 0);
    return ptoEntries.find(p => p.userId === userId && p.date === dateStart.getTime());
  };

  // Delete PTO
  const handleDeletePto = async (ptoId) => {
    try {
      await db.deletePtoEntry(ptoId);
      setPtoEntries(ptoEntries.filter(p => p.id !== ptoId));
    } catch (error) {
      console.error('Error deleting PTO:', error);
      alert('Failed to delete PTO: ' + error.message);
    }
  };

  // Get punches for a specific date
  const getPunchesForDate = (userId, date) => {
    const dayStart = new Date(date);
    dayStart.setHours(0, 0, 0, 0);
    const dayEnd = new Date(date);
    dayEnd.setHours(23, 59, 59, 999);
    
    return punches.filter(p => 
      p.userId === userId && 
      p.timestamp >= dayStart.getTime() && 
      p.timestamp <= dayEnd.getTime()
    ).sort((a, b) => a.timestamp - b.timestamp);
  };

  // Detect missed punches (odd number of punches for a day)
  const detectMissedPunches = (userId, weekStart) => {
    const issues = [];
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    
    for (let i = 0; i < 7; i++) {
      const day = new Date(weekStart);
      day.setDate(day.getDate() + i);
      day.setHours(0, 0, 0, 0);
      
      // Don't flag today or future days
      if (day >= today) continue;
      
      const dayPunches = getPunchesForDate(userId, day);
      if (dayPunches.length > 0 && dayPunches.length % 2 !== 0) {
        // Check if already has an issue logged
        const existingIssue = missedPunchIssues.find(issue => 
          issue.userId === userId && issue.date === day.getTime()
        );
        
        if (!existingIssue) {
          issues.push({
            userId,
            date: day.getTime(),
            punchCount: dayPunches.length,
            punches: dayPunches
          });
        }
      }
    }
    return issues;
  };

  // Get all missed punch issues for dashboard
  const getAllMissedPunchIssues = (forUserId = null) => {
    const employees = users.filter(u => u.role === 'employee');
    const allIssues = [];
    
    // Check current and past 4 weeks
    for (let w = 0; w < 5; w++) {
      const weekStart = new Date(dashboardWeek);
      weekStart.setDate(weekStart.getDate() - (w * 7));
      
      employees.forEach(emp => {
        // Filter by manager if not admin
        if (forUserId && currentUser?.role === 'manager' && emp.managerId !== currentUser.id) return;
        
        const issues = detectMissedPunches(emp.id, weekStart);
        issues.forEach(issue => {
          // Check if resolved
          const resolved = missedPunchIssues.find(mi => 
            mi.userId === issue.userId && mi.date === issue.date && mi.resolvedAt
          );
          if (!resolved) {
            const existingIssueRecord = missedPunchIssues.find(mi =>
              mi.userId === issue.userId && mi.date === issue.date
            );
            allIssues.push({
              ...issue,
              employee: emp,
              employeeNote: existingIssueRecord?.employeeNote || null,
              issueId: existingIssueRecord?.id || null
            });
          }
        });
      });
    }
    
    return allIssues;
  };

  // Get employee's own missed punch issues
  const getMyMissedPunchIssues = () => {
    if (!currentUser) return [];
    const issues = [];
    
    for (let w = 0; w < 5; w++) {
      const weekStart = new Date();
      weekStart.setDate(weekStart.getDate() - (w * 7));
      const detected = detectMissedPunches(currentUser.id, getWeekStart(weekStart));
      detected.forEach(issue => {
        const resolved = missedPunchIssues.find(mi => 
          mi.userId === issue.userId && mi.date === issue.date && mi.resolvedAt
        );
        if (!resolved) {
          const existingRecord = missedPunchIssues.find(mi =>
            mi.userId === issue.userId && mi.date === issue.date
          );
          issues.push({
            ...issue,
            employeeNote: existingRecord?.employeeNote || null,
            issueId: existingRecord?.id || null
          });
        }
      });
    }
    return issues;
  };

  // Submit employee note for missed punch
  const handleSubmitMissedPunchNote = async (date, note) => {
    const existingIssue = missedPunchIssues.find(mi => 
      mi.userId === currentUser.id && mi.date === date
    );
    
    try {
      if (existingIssue) {
        await db.updateMissedPunchIssue(existingIssue.id, { employeeNote: note });
        const updated = missedPunchIssues.map(mi => 
          mi.id === existingIssue.id ? { ...mi, employeeNote: note } : mi
        );
        setMissedPunchIssues(updated);
      } else {
        const newIssueData = {
          userId: currentUser.id,
          date,
          punchCount: 0,
          employeeNote: note,
          resolvedAt: null,
          resolvedBy: null,
          resolvedByName: null
        };
        const newIssue = await db.createMissedPunchIssue(newIssueData);
        setMissedPunchIssues([...missedPunchIssues, newIssue]);
      }
      setShowMissedPunchModal(null);
    } catch (error) {
      console.error('Error saving missed punch note:', error);
      alert('Failed to save note: ' + error.message);
    }
  };

  // Resolve missed punch (manager/admin)
  const handleResolveMissedPunch = async (userId, date, punchType, hour, minute, ampm) => {
    // Add the missing punch
    const punchDate = new Date(date);
    let hours24 = parseInt(hour);
    if (ampm === 'PM' && hours24 !== 12) hours24 += 12;
    if (ampm === 'AM' && hours24 === 12) hours24 = 0;
    punchDate.setHours(hours24, parseInt(minute), 0, 0);
    
    // For missed punch resolution, we use relaxed validation (allow fixing out-of-order punches)
    // But still check for processed timesheets and future times
    const timestamp = punchDate.getTime();
    
    // Check for future punch
    if (timestamp > Date.now()) {
      alert('Cannot add punches for future times.');
      return;
    }
    
    // Check for processed timesheet
    const weekStart = getWeekStart(punchDate);
    const approval = approvals.find(a => a.userId === userId && a.weekStart === weekStart.getTime());
    if (approval?.processedAt) {
      alert('Cannot add punches to a timesheet that has already been processed for payroll.');
      return;
    }
    
    // Warn about approved timesheets
    if (approval && !approval.processedAt) {
      const proceed = confirm('Warning: This timesheet has been approved. Adding a punch will require re-approval.\n\nDo you want to proceed?');
      if (!proceed) return;
    }
    
    try {
      const punchData = {
        userId,
        type: punchType,
        timestamp,
        lateNote: `Added by ${currentUser.name} to resolve missed punch on ${new Date().toLocaleString()}`
      };
      const newPunch = await db.createPunch(punchData);
      setPunches([...punches, newPunch]);
      
      // Mark issue as resolved
      const existingIssue = missedPunchIssues.find(mi => 
        mi.userId === userId && mi.date === date
      );
      
      const resolutionData = {
        resolvedAt: Date.now(),
        resolvedBy: currentUser.id,
        resolvedByName: currentUser.name
      };
      
      if (existingIssue) {
        await db.updateMissedPunchIssue(existingIssue.id, resolutionData);
        const updated = missedPunchIssues.map(mi => 
          mi.id === existingIssue.id ? { ...mi, ...resolutionData } : mi
        );
        setMissedPunchIssues(updated);
      } else {
        const newIssueData = {
          userId,
          date,
          punchCount: 0,
          ...resolutionData
        };
        const newIssue = await db.createMissedPunchIssue(newIssueData);
        setMissedPunchIssues([...missedPunchIssues, newIssue]);
      }
      
      // Notify employee
      const notificationData = {
        userId,
        message: `Your missed punch for ${formatShortDate(new Date(date))} has been resolved by ${currentUser.name}.`,
        type: 'resolved',
        readBy: []
      };
      const newNotification = await db.createNotification(notificationData);
      setNotifications(prev => [...prev, newNotification]);
      
      setShowMissedPunchModal(null);
    } catch (error) {
      console.error('Error resolving missed punch:', error);
      alert('Failed to resolve missed punch: ' + error.message);
    }
  };

  // Get off-schedule hours for an employee on a given day
  const getOffScheduleInfo = (userId, date, dayPunches) => {
    const user = users.find(u => u.id === userId);
    if (!user) return { lateArrivalMinutes: 0, earlyDepartureMinutes: 0, details: [] };
    
    const dayOfWeek = new Date(date).getDay();
    const schedule = schedules.find(s => s.userId === userId && s.dayOfWeek === dayOfWeek);
    
    if (!schedule || dayPunches.length < 1) return { lateArrivalMinutes: 0, earlyDepartureMinutes: 0, details: [] };
    
    const [schedStartHour, schedStartMin] = schedule.startTime.split(':').map(Number);
    const [schedEndHour, schedEndMin] = schedule.endTime.split(':').map(Number);
    
    const schedStart = schedStartHour * 60 + schedStartMin;
    const schedEnd = schedEndHour * 60 + schedEndMin;
    
    let lateArrivalMinutes = 0;
    let earlyDepartureMinutes = 0;
    const details = [];
    
    // Check first punch (clock in) - only care if they're LATE
    const firstPunch = dayPunches[0];
    if (firstPunch.type === 'in') {
      const punchDate = new Date(firstPunch.timestamp);
      const punchMinutes = punchDate.getHours() * 60 + punchDate.getMinutes();
      
      // Check for late arrival (after scheduled start + grace period)
      if (punchMinutes > schedStart + 5) { // 5 min grace period
        lateArrivalMinutes = punchMinutes - schedStart;
        details.push({ type: 'lateArrival', minutes: lateArrivalMinutes });
      }
    }
    
    // Check last punch (clock out) - only care if they left EARLY
    if (dayPunches.length >= 2) {
      const lastPunch = dayPunches[dayPunches.length - 1];
      if (lastPunch.type === 'out') {
        const punchDate = new Date(lastPunch.timestamp);
        const punchMinutes = punchDate.getHours() * 60 + punchDate.getMinutes();
        
        // Check for early departure (before scheduled end - grace period)
        if (punchMinutes < schedEnd - 5) { // 5 min grace period
          earlyDepartureMinutes = schedEnd - punchMinutes;
          details.push({ type: 'earlyDeparture', minutes: earlyDepartureMinutes });
        }
      }
    }
    
    return { lateArrivalMinutes, earlyDepartureMinutes, details };
  };

  // Get dashboard statistics
  const getDashboardStats = (weekStart) => {
    const employees = users.filter(u => {
      if (u.role !== 'employee') return false;
      if (currentUser?.role === 'manager' && u.managerId !== currentUser?.id) return false;
      return true;
    });
    
    let totalHours = 0;
    let totalOvertime = 0;
    let totalPto = 0;
    let totalHoliday = 0;
    let totalOffScheduleMinutes = 0;
    let latePunches = [];
    let missedPunches = getAllMissedPunchIssues();
    let employeeStats = [];
    
    employees.forEach(emp => {
      const timesheet = calculateTimesheet(emp.id, weekStart);
      const ptoHours = getPtoHoursForWeek(emp.id, weekStart);
      const holidayHours = getHolidayHoursForWeek(emp.id, weekStart);
      
      let empLateArrivalMinutes = 0;
      let empEarlyDepartureMinutes = 0;
      let empLatePunches = [];
      
      timesheet.days.forEach(day => {
        // Check for late arrivals and early departures
        const offInfo = getOffScheduleInfo(emp.id, day.date, day.punches);
        empLateArrivalMinutes += offInfo.lateArrivalMinutes;
        empEarlyDepartureMinutes += offInfo.earlyDepartureMinutes;
        
        // Check for late punches (with notes)
        day.punches.forEach(p => {
          if (p.lateNote && !p.lateNote.startsWith('Added by')) {
            empLatePunches.push({
              ...p,
              employee: emp,
              date: day.date
            });
          }
        });
      });
      
      totalHours += timesheet.totalHours;
      totalOvertime += timesheet.totalOvertime;
      totalPto += ptoHours;
      totalHoliday += holidayHours;
      totalOffScheduleMinutes += empLateArrivalMinutes + empEarlyDepartureMinutes;
      latePunches = [...latePunches, ...empLatePunches];
      
      employeeStats.push({
        employee: emp,
        totalHours: timesheet.totalHours,
        regularHours: timesheet.totalRegular,
        overtimeHours: timesheet.totalOvertime,
        ptoHours,
        holidayHours,
        lateArrivalMinutes: empLateArrivalMinutes,
        earlyDepartureMinutes: empEarlyDepartureMinutes,
        latePunchCount: empLatePunches.length,
        hasMissedPunch: missedPunches.some(mp => mp.userId === emp.id)
      });
    });
    
    return {
      employeeCount: employees.length,
      totalHours,
      totalOvertime,
      totalPto,
      totalHoliday,
      totalOffScheduleMinutes,
      latePunches,
      missedPunches: missedPunches.filter(mp => employees.some(e => e.id === mp.userId)),
      employeeStats,
      pendingApprovals: getPendingTimesheets().length
    };
  };

  // Add location
  const handleAddLocation = async (name, address) => {
    try {
      const newLocation = await db.createLocation(name, address);
      setLocations([...locations, newLocation]);
    } catch (error) {
      console.error('Error adding location:', error);
      alert('Failed to add location: ' + error.message);
    }
  };

  // Delete location
  const handleDeleteLocation = async (locationId) => {
    if (confirm('Delete this location? Employees assigned to it will be unassigned.')) {
      try {
        await db.deleteLocation(locationId);
        setLocations(locations.filter(l => l.id !== locationId));
        // The database foreign key will handle unassigning users
        setUsers(users.map(u => u.locationId === locationId ? { ...u, locationId: null } : u));
      } catch (error) {
        console.error('Error deleting location:', error);
        alert('Failed to delete location: ' + error.message);
      }
    }
  };

  // Add earn code
  const handleAddEarnCode = async (earnCodeData) => {
    try {
      const newEarnCode = await db.createEarnCode(earnCodeData);
      setEarnCodes([...earnCodes, newEarnCode]);
    } catch (error) {
      console.error('Error adding earn code:', error);
      alert('Failed to add earn code: ' + error.message);
    }
  };

  // Edit earn code
  const handleEditEarnCode = async (earnCodeId, updates) => {
    try {
      await db.updateEarnCode(earnCodeId, updates);
      setEarnCodes(earnCodes.map(ec => ec.id === earnCodeId ? { ...ec, ...updates } : ec));
    } catch (error) {
      console.error('Error updating earn code:', error);
      alert('Failed to update earn code: ' + error.message);
    }
  };

  // Delete earn code
  const handleDeleteEarnCode = async (earnCodeId) => {
    try {
      await db.deleteEarnCode(earnCodeId);
      setEarnCodes(earnCodes.filter(ec => ec.id !== earnCodeId));
      // The database foreign key will handle unassigning users
      setUsers(users.map(u => u.earnCodeId === earnCodeId ? { ...u, earnCodeId: null } : u));
    } catch (error) {
      console.error('Error deleting earn code:', error);
      alert('Failed to delete earn code: ' + error.message);
    }
  };

  // Edit user
  const handleEditUser = async (userId, updates) => {
    try {
      await db.updateUser(userId, updates);
      setUsers(users.map(u => u.id === userId ? { ...u, ...updates } : u));
      setShowEditUser(null);
    } catch (error) {
      console.error('Error updating user:', error);
      alert('Failed to update user: ' + error.message);
    }
  };

  // Get location name by id
  const getLocationName = (locationId) => {
    const location = locations.find(l => l.id === locationId);
    return location ? location.name : 'Unassigned';
  };

  // Add manual punch
  const handleAddPunch = async (userId, type, datetime) => {
    const timestamp = new Date(datetime).getTime();
    
    // Validate the punch
    const validation = validatePunch(timestamp, type, parseInt(userId), punches, approvals);
    
    if (!validation.isValid) {
      alert('Cannot add punch:\n\n' + validation.errors.join('\n'));
      return;
    }
    
    // Show warnings and ask for confirmation
    if (validation.warnings.length > 0) {
      const proceed = confirm(validation.warnings.join('\n') + '\n\nDo you want to proceed?');
      if (!proceed) return;
    }
    
    try {
      const punchData = {
        userId: parseInt(userId),
        type,
        timestamp,
        lateNote: `Added by ${currentUser.name} on ${new Date().toLocaleString()}`
      };
      const newPunch = await db.createPunch(punchData);
      setPunches([...punches, newPunch]);
      setShowAddPunch(false);
    } catch (error) {
      console.error('Error adding punch:', error);
      alert('Failed to add punch: ' + error.message);
    }
  };

  // Edit punch
  const handleEditPunch = async (punchId, newTimestamp) => {
    const punch = punches.find(p => p.id === punchId);
    if (!punch) {
      alert('Punch not found.');
      return;
    }
    
    const timestamp = new Date(newTimestamp).getTime();
    
    // Validate the edit
    const validation = validatePunchEdit(punchId, timestamp, punches, approvals, punch.userId);
    
    if (!validation.isValid) {
      alert('Cannot edit punch:\n\n' + validation.errors.join('\n'));
      return;
    }
    
    // Show warnings and ask for confirmation
    if (validation.warnings.length > 0) {
      const proceed = confirm(validation.warnings.join('\n') + '\n\nDo you want to proceed?');
      if (!proceed) return;
    }
    
    try {
      const editNote = punch.lateNote 
        ? `${punch.lateNote} | Edited by ${currentUser.name} on ${new Date().toLocaleString()}`
        : `Edited by ${currentUser.name} on ${new Date().toLocaleString()}`;
      
      await db.updatePunch(punchId, { timestamp, lateNote: editNote });
      setPunches(punches.map(p => 
        p.id === punchId ? { ...p, timestamp, lateNote: editNote } : p
      ));
      setShowEditPunch(null);
    } catch (error) {
      console.error('Error editing punch:', error);
      alert('Failed to edit punch: ' + error.message);
    }
  };

  // Delete punch
  const handleDeletePunch = async (punchId) => {
    // Validate the deletion
    const validation = validatePunchDelete(punchId, punches, approvals);
    
    if (!validation.isValid) {
      alert('Cannot delete punch:\n\n' + validation.errors.join('\n'));
      return;
    }
    
    let confirmMessage = 'Are you sure you want to delete this punch?';
    if (validation.warnings.length > 0) {
      confirmMessage = validation.warnings.join('\n') + '\n\n' + confirmMessage;
    }
    
    if (confirm(confirmMessage)) {
      try {
        await db.deletePunch(punchId);
        setPunches(punches.filter(p => p.id !== punchId));
      } catch (error) {
        console.error('Error deleting punch:', error);
        alert('Failed to delete punch: ' + error.message);
      }
    }
  };

  // Add user
  const handleAddUser = async (userData) => {
    try {
      const newUser = await db.createUser(userData);
      setUsers([...users, newUser]);
      setShowAddUser(false);
    } catch (error) {
      console.error('Error adding user:', error);
      alert('Failed to add user: ' + error.message);
    }
  };

  // Export user import template
  const handleExportUserTemplate = () => {
    const wb = XLSX.utils.book_new();
    
    // Create header row with all fields
    const headers = [
      'Full Name*',
      'Username*',
      'Password*',
      'Role*',
      'Job Title',
      'Employee Number',
      'Location',
      'Manager',
      'Earn Code'
    ];
    
    // Create example data rows
    const exampleData = [
      ['John Doe', 'johndoe', 'password123', 'employee', 'Sales Associate', 'EMP001', '', '', 'OFFICE'],
      ['Jane Smith', 'janesmith', 'password456', 'employee', 'Technician', 'EMP002', '', '', 'SHOP'],
      ['Bob Manager', 'bobmgr', 'manager123', 'manager', '', '', '', '', ''],
    ];
    
    // Create instructions sheet
    const instructionsData = [
      ['USER IMPORT TEMPLATE INSTRUCTIONS'],
      [''],
      ['Required Fields (marked with *):'],
      ['- Full Name: The employee\'s full name'],
      ['- Username: Unique login username (no spaces)'],
      ['- Password: Initial password for the account'],
      ['- Role: Must be one of: employee, manager, timekeeper, admin'],
      [''],
      ['Optional Fields (for employees only):'],
      ['- Job Title: The employee\'s job title'],
      ['- Employee Number: Payroll/HR employee ID'],
      ['- Location: Must match an existing location name exactly'],
      ['- Manager: Must match an existing manager\'s full name exactly'],
      ['- Earn Code: Must match an existing earn code (e.g., OFFICE, SHOP, PARTTM, SALARY)'],
      [''],
      ['Available Locations:'],
      ...locations.map(loc => [`  - ${loc.name}`]),
      locations.length === 0 ? ['  (No locations configured)'] : [],
      [''],
      ['Available Managers:'],
      ...users.filter(u => u.role === 'manager' || u.role === 'admin').map(m => [`  - ${m.name}`]),
      [''],
      ['Available Earn Codes:'],
      ...earnCodes.filter(ec => ec.active).map(ec => [`  - ${ec.code} (${ec.name})`]),
      [''],
      ['NOTES:'],
      ['- Delete the example rows before importing'],
      ['- Do not modify the column headers'],
      ['- Usernames must be unique'],
    ].flat().map(item => Array.isArray(item) ? item : [item]);
    
    const instructionsWs = XLSX.utils.aoa_to_sheet(instructionsData);
    instructionsWs['!cols'] = [{ wch: 60 }];
    XLSX.utils.book_append_sheet(wb, instructionsWs, 'Instructions');
    
    // Create template sheet with headers and examples
    const templateData = [headers, ...exampleData];
    const templateWs = XLSX.utils.aoa_to_sheet(templateData);
    
    // Set column widths
    templateWs['!cols'] = [
      { wch: 20 }, // Full Name
      { wch: 15 }, // Username
      { wch: 15 }, // Password
      { wch: 12 }, // Role
      { wch: 20 }, // Job Title
      { wch: 18 }, // Employee Number
      { wch: 20 }, // Location
      { wch: 20 }, // Manager
      { wch: 15 }, // Earn Code
    ];
    
    XLSX.utils.book_append_sheet(wb, templateWs, 'Users');
    
    const filename = `user_import_template_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, filename);
  };

  // Import users from Excel
  const handleImportUsers = async (importedUsers) => {
    try {
      const newUsers = [];
      for (const userData of importedUsers) {
        const newUser = await db.createUser(userData);
        newUsers.push(newUser);
      }
      setUsers([...users, ...newUsers]);
      setShowImportUsers(false);
    } catch (error) {
      console.error('Error importing users:', error);
      alert('Failed to import users: ' + error.message);
    }
  };

  // Delete user
  const handleDeleteUser = async (userId) => {
    if (confirm('Are you sure you want to delete this user? All their time records will also be deleted.')) {
      try {
        await db.deletePunchesByUserId(userId);
        await db.deleteUser(userId);
        setUsers(users.filter(u => u.id !== userId));
        setPunches(punches.filter(p => p.userId !== userId));
      } catch (error) {
        console.error('Error deleting user:', error);
        alert('Failed to delete user: ' + error.message);
      }
    }
  };

  // Calculate timesheet data
  const calculateTimesheet = (userId, weekStart) => {
    const weekEnd = getWeekEnd(weekStart);
    const userPunches = punches
      .filter(p => p.userId === userId && p.timestamp >= weekStart.getTime() && p.timestamp <= weekEnd.getTime())
      .sort((a, b) => a.timestamp - b.timestamp);

    // Get user's earn code for overtime rules
    const user = users.find(u => u.id === userId);
    const earnCode = earnCodes.find(ec => ec.id === user?.earnCodeId);
    const overtimeRule = earnCode?.overtimeRule || 'weekly'; // default to weekly

    const days = [];
    let totalRegular = 0;
    let totalOvertime = 0;
    let weekdayHours = 0;

    // Process each day
    for (let i = 0; i < 7; i++) {
      const dayStart = new Date(weekStart);
      dayStart.setDate(dayStart.getDate() + i);
      const dayEnd = new Date(dayStart);
      dayEnd.setHours(23, 59, 59, 999);

      const dayPunches = userPunches.filter(
        p => p.timestamp >= dayStart.getTime() && p.timestamp <= dayEnd.getTime()
      );

      let dayHours = 0;
      for (let j = 0; j < dayPunches.length - 1; j += 2) {
        if (dayPunches[j].type === 'in' && dayPunches[j + 1]?.type === 'out') {
          dayHours += calculateHours(dayPunches[j].timestamp, dayPunches[j + 1].timestamp);
        }
      }

      const isWeekendDay = isWeekend(dayStart);
      let dayRegular = 0;
      let dayOvertime = 0;

      if (overtimeRule === 'none') {
        // Salary exempt - no overtime, all hours are regular
        dayRegular = dayHours;
        dayOvertime = 0;
      } else if (overtimeRule === 'daily') {
        // Daily overtime - OT after 8 hours per day
        if (isWeekendDay) {
          // Weekend hours are still overtime for daily rule
          dayOvertime = dayHours;
        } else {
          dayRegular = Math.min(dayHours, 8);
          dayOvertime = Math.max(0, dayHours - 8);
        }
      } else {
        // Weekly overtime (default) - OT after 40 hours per week
        if (isWeekendDay) {
          // All weekend hours are overtime
          dayOvertime = dayHours;
        } else {
          // Weekday - track toward 40 hour threshold
          const remainingRegular = Math.max(0, 40 - weekdayHours);
          dayRegular = Math.min(dayHours, remainingRegular);
          dayOvertime = Math.max(0, dayHours - remainingRegular);
          weekdayHours += dayHours;
        }
      }

      totalRegular += dayRegular;
      totalOvertime += dayOvertime;

      days.push({
        date: new Date(dayStart),
        punches: dayPunches,
        hours: dayHours,
        regular: dayRegular,
        overtime: dayOvertime,
        isWeekend: isWeekendDay
      });
    }

    return { days, totalRegular, totalOvertime, totalHours: totalRegular + totalOvertime };
  };

  // Show loading screen while data is loading
  if (isLoading) {
    return (
      <div style={{
        minHeight: '100vh',
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        background: 'linear-gradient(135deg, #0a0a1a 0%, #1a1a2e 50%, #0f0f23 100%)',
        color: '#fff'
      }}>
        <img src={COMPANY_LOGO} alt="Logo" style={{ width: 80, marginBottom: 20 }} />
        <h1 style={{ marginBottom: 20 }}>{COMPANY_NAME}</h1>
        <div style={{ fontSize: 18, color: 'rgba(255,255,255,0.7)' }}>Loading...</div>
      </div>
    );
  }

  // Show error screen if loading failed
  if (loadError) {
    return (
      <div style={{
        minHeight: '100vh',
        display: 'flex',
        flexDirection: 'column',
        alignItems: 'center',
        justifyContent: 'center',
        background: 'linear-gradient(135deg, #0a0a1a 0%, #1a1a2e 50%, #0f0f23 100%)',
        color: '#fff',
        padding: 20,
        textAlign: 'center'
      }}>
        <img src={COMPANY_LOGO} alt="Logo" style={{ width: 80, marginBottom: 20 }} />
        <h1 style={{ marginBottom: 20 }}>{COMPANY_NAME}</h1>
        <div style={{ 
          background: 'rgba(244, 67, 54, 0.1)', 
          border: '1px solid rgba(244, 67, 54, 0.3)',
          borderRadius: 12,
          padding: 20,
          maxWidth: 400
        }}>
          <h3 style={{ color: '#ef5350', marginBottom: 10 }}>Connection Error</h3>
          <p style={{ color: 'rgba(255,255,255,0.7)', marginBottom: 20 }}>{loadError}</p>
          <button 
            onClick={() => window.location.reload()} 
            style={{
              padding: '12px 24px',
              fontSize: 14,
              fontWeight: 600,
              borderRadius: 10,
              border: 'none',
              background: '#3b82f6',
              color: '#fff',
              cursor: 'pointer'
            }}
          >
            Retry
          </button>
        </div>
      </div>
    );
  }

  if (!currentUser) {
    return <LoginScreen onLogin={handleLogin} error={loginError} />;
  }

  return (
    <div style={styles.container}>
      <Header 
        user={currentUser} 
        onLogout={() => setCurrentUser(null)} 
        view={view}
        setView={setView}
        pendingCount={getPendingTimesheets().length}
        approvedCount={getApprovedTimesheets().length}
        missedPunchCount={getAllMissedPunchIssues().length}
      />
      
      <main style={styles.main}>
        {/* Employee missed punch alerts */}
        {currentUser?.role === 'employee' && getMyMissedPunchIssues().length > 0 && (
          <div style={styles.missedPunchAlertContainer}>
            {getMyMissedPunchIssues().map((issue, idx) => (
              <div key={idx} style={styles.missedPunchAlert}>
                <div style={styles.missedPunchAlertIcon}>⚠️</div>
                <div style={styles.missedPunchAlertContent}>
                  <p style={styles.missedPunchAlertText}>
                    Incomplete time record for {formatShortDate(new Date(issue.date))} - You have {issue.punchCount} punch{issue.punchCount !== 1 ? 'es' : ''}. 
                    {issue.employeeNote ? ' Note submitted.' : ' Please provide details.'}
                  </p>
                </div>
                <button 
                  onClick={() => setShowMissedPunchModal({ issue, mode: 'employee' })}
                  style={styles.missedPunchAlertButton}
                >
                  {issue.employeeNote ? 'Edit Note' : 'Add Note'}
                </button>
              </div>
            ))}
          </div>
        )}

        {/* Notifications */}
        {getUnreadNotifications().length > 0 && (
          <div style={styles.notificationsContainer}>
            {getUnreadNotifications().map(notification => (
              <div key={notification.id} style={{...styles.notificationCard, ...(notification.type === 'processed' ? styles.notificationProcessed : {}), ...(notification.type === 'resolved' ? styles.notificationResolved : {})}}>
                <div style={styles.notificationIcon}>{notification.type === 'processed' ? '💰' : notification.type === 'resolved' ? '🔧' : '✓'}</div>
                <div style={styles.notificationContent}>
                  <p style={styles.notificationMessage}>{notification.message}</p>
                  <span style={styles.notificationTime}>
                    {new Date(notification.createdAt).toLocaleString()}
                  </span>
                </div>
                <button 
                  onClick={() => dismissNotification(notification.id)}
                  style={styles.notificationDismiss}
                >
                  ✕
                </button>
              </div>
            ))}
          </div>
        )}

        {view === 'clock' && (
          <ClockView 
            currentTime={currentTime}
            isClockedIn={isClockedIn}
            onPunch={handlePunch}
            lastPunch={getLastPunch(currentUser.id)}
          />
        )}

        {view === 'dashboard' && (currentUser.role === 'manager' || currentUser.role === 'admin') && (
          <DashboardView 
            stats={getDashboardStats(dashboardWeek)}
            weekStart={dashboardWeek}
            setWeekStart={setDashboardWeek}
            onResolveMissedPunch={(issue) => setShowMissedPunchModal({ issue, mode: 'manager' })}
            users={users}
            schedules={schedules}
          />
        )}
        
        {view === 'timesheet' && (
          <TimesheetView 
            user={currentUser}
            users={users}
            selectedWeek={selectedWeek}
            setSelectedWeek={setSelectedWeek}
            selectedEmployee={selectedEmployee}
            setSelectedEmployee={setSelectedEmployee}
            calculateTimesheet={calculateTimesheet}
            punches={punches}
            onAddPunchForDay={(userId, date) => setShowAddPunchForDay({ userId, date })}
            onEditPunch={currentUser.role !== 'employee' ? setShowEditPunch : null}
            onDeletePunch={currentUser.role === 'admin' ? handleDeletePunch : null}
            onApprove={currentUser.role !== 'employee' ? handleApproveTimesheet : null}
            onRevokeApproval={currentUser.role === 'admin' ? handleRevokeApproval : null}
            getApproval={getApproval}
            ptoEntries={ptoEntries}
            getPtoForDate={getPtoForDate}
            onAddPto={(date, maxHours) => setShowPtoModal({ date, maxHours })}
            onDeletePto={handleDeletePto}
            isUserEligibleForHoliday={isUserEligibleForHoliday}
            earnCodes={earnCodes}
          />
        )}
        
        {view === 'manage-users' && currentUser.role === 'admin' && (
          <ManageUsersView 
            users={users}
            locations={locations}
            earnCodes={earnCodes}
            getLocationName={getLocationName}
            onAddUser={() => setShowAddUser(true)}
            onEditUser={setShowEditUser}
            onDeleteUser={handleDeleteUser}
            onManageLocations={() => setShowManageLocations(true)}
            onManageEarnCodes={() => setShowManageEarnCodes(true)}
            onEditSchedule={(userId) => setShowScheduleModal(userId)}
            onExportTemplate={handleExportUserTemplate}
            onImportUsers={() => setShowImportUsers(true)}
          />
        )}

        {view === 'approvals' && (currentUser.role === 'manager' || currentUser.role === 'admin') && (
          <ApprovalsView 
            pendingTimesheets={getPendingTimesheets()}
            approvedTimesheets={getApprovedTimesheetsForView()}
            onApprove={handleApproveTimesheet}
            onRevoke={handleRevokeApproval}
            users={users}
            currentUser={currentUser}
            selectedWeek={selectedWeek}
            setSelectedWeek={setSelectedWeek}
          />
        )}

        {view === 'payroll' && (currentUser.role === 'timekeeper' || currentUser.role === 'admin') && (
          <PayrollView 
            approvedTimesheets={getApprovedTimesheets()}
            onMarkProcessed={handleMarkProcessed}
            users={users}
            ptoEntries={ptoEntries}
            calculateTimesheet={calculateTimesheet}
            getApproval={getApproval}
            isUserEligibleForHoliday={isUserEligibleForHoliday}
          />
        )}
      </main>

      {showEditUser && (
        <EditUserModal 
          user={users.find(u => u.id === showEditUser)}
          locations={locations}
          earnCodes={earnCodes}
          users={users}
          onSave={handleEditUser}
          onClose={() => setShowEditUser(null)}
        />
      )}

      {showManageLocations && (
        <ManageLocationsModal 
          locations={locations}
          onAddLocation={handleAddLocation}
          onDeleteLocation={handleDeleteLocation}
          onClose={() => setShowManageLocations(false)}
        />
      )}

      {showManageEarnCodes && (
        <ManageEarnCodesModal 
          earnCodes={earnCodes}
          onAddEarnCode={handleAddEarnCode}
          onEditEarnCode={handleEditEarnCode}
          onDeleteEarnCode={handleDeleteEarnCode}
          onClose={() => setShowManageEarnCodes(false)}
        />
      )}

      {showScheduleModal && (
        <ScheduleModal 
          userId={showScheduleModal}
          user={users.find(u => u.id === showScheduleModal)}
          schedules={schedules}
          onSaveSchedule={handleSaveSchedule}
          onDeleteSchedule={handleDeleteSchedule}
          onClose={() => setShowScheduleModal(null)}
        />
      )}

      {showPtoModal && (
        <PtoModal 
          date={showPtoModal.date}
          maxHours={showPtoModal.maxHours}
          onAdd={handleAddPto}
          onClose={() => setShowPtoModal(null)}
        />
      )}

      {showMissedPunchModal && (
        <MissedPunchModal 
          issue={showMissedPunchModal.issue}
          mode={showMissedPunchModal.mode}
          onSubmitNote={handleSubmitMissedPunchNote}
          onResolve={handleResolveMissedPunch}
          onClose={() => setShowMissedPunchModal(null)}
          users={users}
        />
      )}

      {showLateNote && (
        <LateNoteModal 
          onSubmit={handleLatePunchSubmit}
          onClose={() => {
            setShowLateNote(false);
            setPendingPunch(null);
          }}
        />
      )}

      {showAddPunch && (
        <AddPunchModal 
          users={users.filter(u => u.role === 'employee')}
          onAdd={handleAddPunch}
          onClose={() => setShowAddPunch(false)}
        />
      )}

      {showAddPunchForDay && (
        <AddPunchForDayModal 
          userId={showAddPunchForDay.userId}
          date={showAddPunchForDay.date}
          user={users.find(u => u.id === showAddPunchForDay.userId)}
          existingPunches={getPunchesForDate(showAddPunchForDay.userId, showAddPunchForDay.date)}
          onAdd={handleAddPunchForDay}
          onClose={() => setShowAddPunchForDay(null)}
        />
      )}

      {showEditPunch && (
        <EditPunchModal 
          punch={punches.find(p => p.id === showEditPunch)}
          users={users}
          onSave={handleEditPunch}
          onClose={() => setShowEditPunch(null)}
        />
      )}

      {showAddUser && (
        <AddUserModal 
          locations={locations}
          earnCodes={earnCodes}
          users={users}
          onAdd={handleAddUser}
          onClose={() => setShowAddUser(false)}
        />
      )}

      {showImportUsers && (
        <ImportUsersModal 
          users={users}
          locations={locations}
          earnCodes={earnCodes}
          onImport={handleImportUsers}
          onClose={() => setShowImportUsers(false)}
        />
      )}

      {showScheduleModal && (
        <ScheduleModal 
          user={users.find(u => u.id === showScheduleModal)}
          schedules={schedules.filter(s => s.userId === showScheduleModal)}
          onSave={handleSaveSchedule}
          onDelete={handleDeleteSchedule}
          onClose={() => setShowScheduleModal(null)}
        />
      )}
    </div>
  );
}

// Login Screen Component
function LoginScreen({ onLogin, error }) {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');

  const handleSubmit = (e) => {
    e.preventDefault();
    onLogin(username, password);
  };

  return (
    <div style={styles.loginContainer}>
      <div style={styles.loginCard}>
        <div style={styles.loginHeader}>
          <img 
            src={COMPANY_LOGO} 
            alt="IVS Group Inc." 
            style={styles.loginLogo}
          />
          <h1 style={styles.loginTitle}>{COMPANY_NAME}</h1>
          <p style={styles.loginSubtitle}>Employee Time Management</p>
        </div>
        
        <div style={styles.loginForm}>
          <div style={styles.inputGroup}>
            <label style={styles.inputLabel}>Username</label>
            <input
              type="text"
              value={username}
              onChange={(e) => setUsername(e.target.value)}
              style={styles.input}
              placeholder="Enter username"
            />
          </div>
          
          <div style={styles.inputGroup}>
            <label style={styles.inputLabel}>Password</label>
            <input
              type="password"
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              style={styles.input}
              placeholder="Enter password"
            />
          </div>
          
          {error && <p style={styles.errorText}>{error}</p>}
          
          <button onClick={handleSubmit} style={styles.loginButton}>
            Sign In
          </button>
        </div>
        
      </div>
    </div>
  );
}

// Header Component
function Header({ user, onLogout, view, setView, pendingCount, approvedCount, missedPunchCount }) {
  return (
    <header style={styles.header}>
      <div style={styles.headerLeft}>
        <img 
          src={COMPANY_LOGO} 
          alt="IVS Group Inc." 
          style={styles.headerLogo}
        />
        <div style={styles.headerTitleGroup}>
          <span style={styles.headerCompany}>{COMPANY_NAME}</span>
          <span style={styles.headerTitle}>Employee Time Management</span>
        </div>
      </div>
      
      <nav style={styles.nav}>
        {(user.role === 'employee' || user.role === 'manager') && (
          <button 
            onClick={() => setView('clock')} 
            style={{...styles.navButton, ...(view === 'clock' ? styles.navButtonActive : {})}}
          >
            Clock
          </button>
        )}
        {(user.role === 'manager' || user.role === 'admin') && (
          <button 
            onClick={() => setView('dashboard')} 
            style={{...styles.navButton, ...(view === 'dashboard' ? styles.navButtonActive : {})}}
          >
            Dashboard
            {missedPunchCount > 0 && <span style={styles.navBadgeRed}>{missedPunchCount}</span>}
          </button>
        )}
        {user.role !== 'timekeeper' && (
          <button 
            onClick={() => setView('timesheet')} 
            style={{...styles.navButton, ...(view === 'timesheet' ? styles.navButtonActive : {})}}
          >
            Timesheet
          </button>
        )}
        {(user.role === 'manager' || user.role === 'admin') && (
          <button 
            onClick={() => setView('approvals')} 
            style={{...styles.navButton, ...(view === 'approvals' ? styles.navButtonActive : {})}}
          >
            Approvals
            {pendingCount > 0 && <span style={styles.navBadge}>{pendingCount}</span>}
          </button>
        )}
        {(user.role === 'timekeeper' || user.role === 'admin') && (
          <button 
            onClick={() => setView('payroll')} 
            style={{...styles.navButton, ...(view === 'payroll' ? styles.navButtonActive : {})}}
          >
            Payroll
            {approvedCount > 0 && <span style={styles.navBadgeGreen}>{approvedCount}</span>}
          </button>
        )}
        {user.role === 'admin' && (
          <button 
            onClick={() => setView('manage-users')} 
            style={{...styles.navButton, ...(view === 'manage-users' ? styles.navButtonActive : {})}}
          >
            Users
          </button>
        )}
      </nav>
      
      <div style={styles.headerRight}>
        <span style={styles.userName}>{user.name}</span>
        <span style={styles.userRole}>{user.role}</span>
        <button onClick={onLogout} style={styles.logoutButton}>Logout</button>
      </div>
    </header>
  );
}

// Clock View Component
function ClockView({ currentTime, isClockedIn, onPunch, lastPunch }) {
  return (
    <div style={styles.clockContainer}>
      <div style={styles.clockCard}>
        <div style={styles.dateDisplay}>
          {formatDate(currentTime)}
        </div>
        
        <div style={styles.timeDisplay}>
          {formatTime(currentTime)}
        </div>
        
        <div style={styles.statusBadge(isClockedIn)}>
          {isClockedIn ? '● Clocked In' : '○ Clocked Out'}
        </div>
        
        {lastPunch && (
          <div style={styles.lastPunch}>
            Last punch: {lastPunch.type === 'in' ? 'IN' : 'OUT'} at {formatDateTime(lastPunch.timestamp)}
          </div>
        )}
        
        <button 
          onClick={onPunch} 
          style={isClockedIn ? styles.clockOutButton : styles.clockInButton}
        >
          {isClockedIn ? 'Clock Out' : 'Clock In'}
        </button>
      </div>
    </div>
  );
}

// Export to PDF function
const exportToPDF = (timesheet, employeeName, weekStart) => {
  const doc = new jsPDF();
  const weekEnd = getWeekEnd(weekStart);
  
  // Company Header
  doc.setFontSize(22);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(59, 130, 246); // IVS Blue
  doc.text(COMPANY_NAME, 105, 20, { align: 'center' });
  
  // Title
  doc.setFontSize(16);
  doc.setTextColor(0, 0, 0);
  doc.text('Weekly Timecard', 105, 30, { align: 'center' });
  
  // Employee info
  doc.setFontSize(12);
  doc.setFont('helvetica', 'normal');
  doc.text(`Employee: ${employeeName}`, 20, 45);
  doc.text(`Week: ${formatShortDateWithYear(weekStart)} - ${formatShortDateWithYear(weekEnd)}`, 20, 52);
  doc.text(`Generated: ${new Date().toLocaleString()}`, 20, 59);
  
  // Table header
  let y = 75;
  doc.setFillColor(50, 50, 80);
  doc.rect(15, y - 6, 180, 10, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(10);
  doc.text('Day', 20, y);
  doc.text('Date', 45, y);
  doc.text('Punches', 75, y);
  doc.text('Hours', 135, y);
  doc.text('Regular', 155, y);
  doc.text('OT', 180, y);
  
  // Table rows
  doc.setTextColor(0, 0, 0);
  doc.setFont('helvetica', 'normal');
  y += 12;
  
  timesheet.days.forEach((day, idx) => {
    // Calculate row height based on number of punches
    const punchPairs = [];
    const sortedPunches = [...day.punches].sort((a, b) => a.timestamp - b.timestamp);
    for (let i = 0; i < sortedPunches.length; i += 2) {
      punchPairs.push({
        inPunch: sortedPunches[i]?.type === 'in' ? sortedPunches[i] : null,
        outPunch: sortedPunches[i + 1]?.type === 'out' ? sortedPunches[i + 1] : null
      });
    }
    // Handle odd punches
    if (sortedPunches.length > 0 && punchPairs.length === 0) {
      punchPairs.push({ inPunch: sortedPunches[0]?.type === 'in' ? sortedPunches[0] : null, outPunch: null });
    }
    
    const rowHeight = Math.max(10, punchPairs.length * 10);
    
    // Alternate row background
    if (idx % 2 === 0) {
      doc.setFillColor(245, 245, 250);
      doc.rect(15, y - 5, 180, rowHeight, 'F');
    }
    // Weekend highlight
    if (day.isWeekend) {
      doc.setFillColor(255, 248, 230);
      doc.rect(15, y - 5, 180, rowHeight, 'F');
    }
    
    doc.text(getDayName(day.date), 20, y);
    doc.text(formatShortDate(day.date), 45, y);
    
    // Show all punches
    if (punchPairs.length === 0 || (punchPairs.length === 1 && !punchPairs[0].inPunch && !punchPairs[0].outPunch)) {
      doc.text('-', 75, y);
    } else {
      punchPairs.forEach((pair, pIdx) => {
        const punchY = y + (pIdx * 10);
        const inTime = pair.inPunch ? new Date(pair.inPunch.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true }) : '';
        const outTime = pair.outPunch ? new Date(pair.outPunch.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true }) : '';
        const punchText = inTime && outTime ? `${inTime} - ${outTime}` : (inTime || outTime || '-');
        doc.text(punchText, 75, punchY);
      });
    }
    
    doc.text(day.hours.toFixed(2), 135, y);
    doc.text(day.regular.toFixed(2), 155, y);
    
    // Highlight overtime
    if (day.overtime > 0) {
      doc.setTextColor(255, 152, 0);
    }
    doc.text(day.overtime.toFixed(2), 180, y);
    doc.setTextColor(0, 0, 0);
    
    y += rowHeight;
  });
  
  // Totals section
  y += 5;
  doc.setFillColor(50, 50, 80);
  doc.rect(15, y - 5, 180, 12, 'F');
  doc.setTextColor(255, 255, 255);
  doc.setFont('helvetica', 'bold');
  doc.text('TOTALS', 20, y + 2);
  doc.text(timesheet.totalHours.toFixed(2), 135, y + 2);
  doc.text(timesheet.totalRegular.toFixed(2), 155, y + 2);
  doc.setTextColor(255, 200, 100);
  doc.text(timesheet.totalOvertime.toFixed(2), 180, y + 2);
  
  // Footer
  doc.setTextColor(128, 128, 128);
  doc.setFont('helvetica', 'italic');
  doc.setFontSize(9);
  doc.text('* Weekend hours (Sat/Sun) and hours over 40/week are calculated as overtime', 20, y + 25);
  
  // Save
  const filename = `timecard_${employeeName.replace(/\s+/g, '_')}_${formatShortDate(weekStart).replace(/\s+/g, '')}.pdf`;
  doc.save(filename);
};

// Export to Excel function
const exportToExcel = (timesheet, employee, weekStart, earnCode) => {
  const weekEnd = getWeekEnd(weekStart);
  const employeeName = employee?.name || 'Employee';
  const employeeNumber = employee?.employeeNumber || '';
  const earnCodeName = earnCode ? `${earnCode.code} - ${earnCode.name}` : '';
  
  // Create workbook and worksheet
  const wb = XLSX.utils.book_new();
  
  // Header rows
  const data = [
    [COMPANY_NAME],
    ['Weekly Timecard'],
    [],
    ['Employee:', employeeName],
    ['Employee #:', employeeNumber],
    ['Earn Code:', earnCodeName],
    ['Week:', `${formatShortDateWithYear(weekStart)} - ${formatShortDateWithYear(weekEnd)}`],
    ['Generated:', new Date().toLocaleString()],
    [],
    ['Day', 'Date', 'Punches', 'Total Hours', 'Regular Hours', 'Overtime Hours']
  ];
  
  // Add daily data
  timesheet.days.forEach(day => {
    // Format all punches for the day
    const sortedPunches = [...day.punches].sort((a, b) => a.timestamp - b.timestamp);
    const punchStrings = sortedPunches.map(p => {
      const time = new Date(p.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true });
      return `${p.type === 'in' ? 'IN' : 'OUT'}: ${time}`;
    });
    const punchesText = punchStrings.length > 0 ? punchStrings.join(', ') : '-';
    
    data.push([
      getDayName(day.date),
      formatShortDate(day.date),
      punchesText,
      day.hours,
      day.regular,
      day.overtime
    ]);
  });
  
  // Add totals row
  data.push([]);
  data.push([
    'TOTALS', '', '',
    timesheet.totalHours,
    timesheet.totalRegular,
    timesheet.totalOvertime
  ]);
  
  // Add notes based on overtime rule
  data.push([]);
  const otNote = earnCode?.overtimeRule === 'daily' 
    ? '* Overtime calculated after 8 hours per day' 
    : earnCode?.overtimeRule === 'none'
    ? '* Salary exempt - no overtime'
    : '* Overtime calculated after 40 hours per week';
  data.push([otNote]);
  
  // Create worksheet
  const ws = XLSX.utils.aoa_to_sheet(data);
  
  // Set column widths
  ws['!cols'] = [
    { wch: 10 }, // Day
    { wch: 12 }, // Date
    { wch: 40 }, // Punches
    { wch: 12 }, // Total Hours
    { wch: 14 }, // Regular Hours
    { wch: 14 }, // Overtime Hours
  ];
  
  // Add worksheet to workbook
  XLSX.utils.book_append_sheet(wb, ws, 'Timecard');
  
  // Save
  const filename = `timecard_${employeeName.replace(/\s+/g, '_')}_${formatShortDate(weekStart).replace(/\s+/g, '')}.xlsx`;
  XLSX.writeFile(wb, filename);
};

// Timesheet View Component
function TimesheetView({ user, users, selectedWeek, setSelectedWeek, selectedEmployee, setSelectedEmployee, calculateTimesheet, punches, onAddPunchForDay, onEditPunch, onDeletePunch, onApprove, onRevokeApproval, getApproval, ptoEntries, getPtoForDate, onAddPto, onDeletePto, isUserEligibleForHoliday, earnCodes }) {
  const viewingUserId = user.role === 'employee' ? user.id : (selectedEmployee || users.find(u => u.role === 'employee')?.id || user.id);
  const viewingUser = users.find(u => u.id === viewingUserId);
  const viewingUserEarnCode = earnCodes?.find(ec => ec.id === viewingUser?.earnCodeId);
  const timesheet = calculateTimesheet(viewingUserId, selectedWeek);
  const approval = getApproval ? getApproval(viewingUserId, selectedWeek) : null;
  const employees = users.filter(u => u.role === 'employee');
  const isOwnTimesheet = user.id === viewingUserId;
  const exportMenuRef = React.useRef(null);

  const prevWeek = () => {
    const newWeek = new Date(selectedWeek);
    newWeek.setDate(newWeek.getDate() - 7);
    setSelectedWeek(newWeek);
  };

  const nextWeek = () => {
    const newWeek = new Date(selectedWeek);
    newWeek.setDate(newWeek.getDate() + 7);
    setSelectedWeek(newWeek);
  };

  const handleExportPDF = () => {
    exportToPDF(timesheet, viewingUser?.name || 'Employee', selectedWeek);
  };

  const handleExportExcel = () => {
    exportToExcel(timesheet, viewingUser, selectedWeek, viewingUserEarnCode);
  };

  // Bulk export all employees to single PDF
  const handleBulkExportPDF = () => {
    const doc = new jsPDF();
    const weekEnd = getWeekEnd(selectedWeek);
    let isFirstPage = true;

    employees.forEach((emp, empIndex) => {
      const empTimesheet = calculateTimesheet(emp.id, selectedWeek);
      const empApproval = getApproval ? getApproval(emp.id, selectedWeek) : null;
      
      if (!isFirstPage) {
        doc.addPage();
      }
      isFirstPage = false;

      // Company Header
      doc.setFontSize(22);
      doc.setFont('helvetica', 'bold');
      doc.setTextColor(59, 130, 246);
      doc.text(COMPANY_NAME, 105, 20, { align: 'center' });
      
      // Title
      doc.setFontSize(16);
      doc.setTextColor(0, 0, 0);
      doc.text('Weekly Timecard', 105, 30, { align: 'center' });
      
      // Employee info
      doc.setFontSize(12);
      doc.setFont('helvetica', 'normal');
      doc.text(`Employee: ${emp.name}`, 20, 45);
      doc.text(`Week: ${formatShortDateWithYear(selectedWeek)} - ${formatShortDateWithYear(weekEnd)}`, 20, 52);
      doc.text(`Generated: ${new Date().toLocaleString()}`, 20, 59);
      
      // Approval status
      if (empApproval) {
        doc.setTextColor(76, 175, 80);
        doc.text(`✓ Approved by ${empApproval.approverName} on ${new Date(empApproval.approvedAt).toLocaleDateString()}`, 20, 66);
        doc.setTextColor(0, 0, 0);
      }
      
      // Table header
      let y = empApproval ? 80 : 73;
      doc.setFillColor(50, 50, 80);
      doc.rect(15, y - 6, 180, 10, 'F');
      doc.setTextColor(255, 255, 255);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(10);
      doc.text('Day', 20, y);
      doc.text('Date', 45, y);
      doc.text('Punches', 75, y);
      doc.text('Hours', 135, y);
      doc.text('Regular', 155, y);
      doc.text('OT', 180, y);
      
      // Table rows
      doc.setTextColor(0, 0, 0);
      doc.setFont('helvetica', 'normal');
      y += 12;
      
      empTimesheet.days.forEach((day, idx) => {
        // Calculate row height based on number of punches
        const punchPairs = [];
        const sortedPunches = [...day.punches].sort((a, b) => a.timestamp - b.timestamp);
        for (let i = 0; i < sortedPunches.length; i += 2) {
          punchPairs.push({
            inPunch: sortedPunches[i]?.type === 'in' ? sortedPunches[i] : null,
            outPunch: sortedPunches[i + 1]?.type === 'out' ? sortedPunches[i + 1] : null
          });
        }
        if (sortedPunches.length > 0 && punchPairs.length === 0) {
          punchPairs.push({ inPunch: sortedPunches[0]?.type === 'in' ? sortedPunches[0] : null, outPunch: null });
        }
        
        const rowHeight = Math.max(10, punchPairs.length * 10);
        
        if (idx % 2 === 0) {
          doc.setFillColor(245, 245, 250);
          doc.rect(15, y - 5, 180, rowHeight, 'F');
        }
        if (day.isWeekend) {
          doc.setFillColor(255, 248, 230);
          doc.rect(15, y - 5, 180, rowHeight, 'F');
        }
        
        doc.text(getDayName(day.date), 20, y);
        doc.text(formatShortDate(day.date), 45, y);
        
        // Show all punches
        if (punchPairs.length === 0 || (punchPairs.length === 1 && !punchPairs[0].inPunch && !punchPairs[0].outPunch)) {
          doc.text('-', 75, y);
        } else {
          punchPairs.forEach((pair, pIdx) => {
            const punchY = y + (pIdx * 10);
            const inTime = pair.inPunch ? new Date(pair.inPunch.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true }) : '';
            const outTime = pair.outPunch ? new Date(pair.outPunch.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true }) : '';
            const punchText = inTime && outTime ? `${inTime} - ${outTime}` : (inTime || outTime || '-');
            doc.text(punchText, 75, punchY);
          });
        }
        
        doc.text(day.hours.toFixed(2), 135, y);
        doc.text(day.regular.toFixed(2), 155, y);
        
        if (day.overtime > 0) {
          doc.setTextColor(255, 152, 0);
        }
        doc.text(day.overtime.toFixed(2), 180, y);
        doc.setTextColor(0, 0, 0);
        
        y += rowHeight;
      });
      
      // Totals
      y += 5;
      doc.setFillColor(50, 50, 80);
      doc.rect(15, y - 5, 180, 12, 'F');
      doc.setTextColor(255, 255, 255);
      doc.setFont('helvetica', 'bold');
      doc.text('TOTALS', 20, y + 2);
      doc.text(empTimesheet.totalHours.toFixed(2), 135, y + 2);
      doc.text(empTimesheet.totalRegular.toFixed(2), 155, y + 2);
      doc.setTextColor(255, 200, 100);
      doc.text(empTimesheet.totalOvertime.toFixed(2), 180, y + 2);
    });
    
    const filename = `all_timecards_${formatShortDate(selectedWeek).replace(/\\s+/g, '')}.pdf`;
    doc.save(filename);
  };

  // Bulk export all employees to single Excel
  const handleBulkExportExcel = () => {
    const wb = XLSX.utils.book_new();
    const weekEnd = getWeekEnd(selectedWeek);
    
    // Summary sheet
    const summaryData = [
      [COMPANY_NAME],
      ['Weekly Timecards Summary'],
      [`Week: ${formatShortDateWithYear(selectedWeek)} - ${formatShortDateWithYear(weekEnd)}`],
      [`Generated: ${new Date().toLocaleString()}`],
      [],
      ['Emp #', 'Employee', 'Earn Code', 'Total Hours', 'Regular Hours', 'Overtime Hours', 'Status', 'Approved By']
    ];
    
    employees.forEach(emp => {
      const empTimesheet = calculateTimesheet(emp.id, selectedWeek);
      const empApproval = getApproval ? getApproval(emp.id, selectedWeek) : null;
      const empEarnCode = earnCodes?.find(ec => ec.id === emp.earnCodeId);
      summaryData.push([
        emp.employeeNumber || '',
        emp.name,
        empEarnCode ? empEarnCode.code : '',
        empTimesheet.totalHours,
        empTimesheet.totalRegular,
        empTimesheet.totalOvertime,
        empApproval ? 'Approved' : 'Pending',
        empApproval ? empApproval.approverName : ''
      ]);
    });
    
    const summaryWs = XLSX.utils.aoa_to_sheet(summaryData);
    summaryWs['!cols'] = [{ wch: 10 }, { wch: 20 }, { wch: 10 }, { wch: 12 }, { wch: 14 }, { wch: 14 }, { wch: 10 }, { wch: 15 }];
    XLSX.utils.book_append_sheet(wb, summaryWs, 'Summary');
    
    // Individual sheets for each employee
    employees.forEach(emp => {
      const empTimesheet = calculateTimesheet(emp.id, selectedWeek);
      const empApproval = getApproval ? getApproval(emp.id, selectedWeek) : null;
      const empEarnCode = earnCodes?.find(ec => ec.id === emp.earnCodeId);
      
      const data = [
        [COMPANY_NAME],
        ['Weekly Timecard'],
        [],
        ['Employee:', emp.name],
        ['Employee #:', emp.employeeNumber || ''],
        ['Earn Code:', empEarnCode ? `${empEarnCode.code} - ${empEarnCode.name}` : ''],
        ['Week:', `${formatShortDateWithYear(selectedWeek)} - ${formatShortDateWithYear(weekEnd)}`],
        ['Status:', empApproval ? `Approved by ${empApproval.approverName}` : 'Pending Approval'],
        [],
        ['Day', 'Date', 'Punches', 'Total Hours', 'Regular Hours', 'Overtime Hours']
      ];
      
      empTimesheet.days.forEach(day => {
        // Format all punches for the day
        const sortedPunches = [...day.punches].sort((a, b) => a.timestamp - b.timestamp);
        const punchStrings = sortedPunches.map(p => {
          const time = new Date(p.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true });
          return `${p.type === 'in' ? 'IN' : 'OUT'}: ${time}`;
        });
        const punchesText = punchStrings.length > 0 ? punchStrings.join(', ') : '-';
        
        data.push([
          getDayName(day.date),
          formatShortDate(day.date),
          punchesText,
          day.hours,
          day.regular,
          day.overtime
        ]);
      });
      
      data.push([]);
      data.push(['TOTALS', '', '', empTimesheet.totalHours, empTimesheet.totalRegular, empTimesheet.totalOvertime]);
      
      const ws = XLSX.utils.aoa_to_sheet(data);
      ws['!cols'] = [{ wch: 10 }, { wch: 12 }, { wch: 40 }, { wch: 12 }, { wch: 14 }, { wch: 14 }];
      XLSX.utils.book_append_sheet(wb, ws, emp.name.substring(0, 31));
    });
    
    const filename = `all_timecards_${formatShortDate(selectedWeek).replace(/\\s+/g, '')}.xlsx`;
    XLSX.writeFile(wb, filename);
  };

  const [showExportMenu, setShowExportMenu] = useState(false);

  return (
    <div style={styles.timesheetContainer}>
      <div style={styles.timesheetHeaderNew}>
        <h2 style={styles.timesheetTitle}>Weekly Timecard</h2>
        
        <div style={styles.timesheetControlsRow}>
          {/* Employee Selector */}
          {user.role !== 'employee' && (
            <div style={styles.employeeSelectorGroup}>
              <label style={styles.employeeSelectorLabel}>Employee:</label>
              <select 
                value={viewingUserId} 
                onChange={(e) => setSelectedEmployee(parseInt(e.target.value))}
                style={styles.employeeSelectNew}
              >
                {employees.map(u => (
                  <option key={u.id} value={u.id} style={styles.selectOption}>{u.name}</option>
                ))}
              </select>
            </div>
          )}

          {/* Week Navigation */}
          <div style={styles.weekSelectorInline}>
            <button onClick={prevWeek} style={styles.weekNavButton}>← Previous</button>
            <button onClick={() => setSelectedWeek(getWeekStart(new Date()))} style={styles.todayButton}>Today</button>
            <span style={styles.weekLabel}>
              {formatShortDate(selectedWeek)} - {formatShortDate(getWeekEnd(selectedWeek))}
            </span>
            <button onClick={nextWeek} style={styles.weekNavButton}>Next →</button>
          </div>

          {/* Export Dropdown */}
          <div 
            style={styles.exportDropdownContainer}
            ref={exportMenuRef}
            onBlur={(e) => {
              if (!exportMenuRef.current?.contains(e.relatedTarget)) {
                setShowExportMenu(false);
              }
            }}
          >
            <button 
              onClick={() => setShowExportMenu(!showExportMenu)} 
              style={styles.exportDropdownButton}
            >
              <span style={styles.exportIcon}>📥</span> Export <span style={styles.dropdownArrow}>▼</span>
            </button>
            {showExportMenu && (
              <div style={styles.exportDropdownMenu}>
                <button 
                  onClick={() => { handleExportPDF(); setShowExportMenu(false); }} 
                  style={styles.exportMenuItem}
                >
                  📄 Current Timecard PDF
                </button>
                <button 
                  onClick={() => { handleExportExcel(); setShowExportMenu(false); }} 
                  style={styles.exportMenuItem}
                >
                  📊 Current Timecard Excel
                </button>
                {user.role !== 'employee' && (
                  <>
                    <div style={styles.exportMenuDivider}></div>
                    <button 
                      onClick={() => { handleBulkExportPDF(); setShowExportMenu(false); }} 
                      style={styles.exportMenuItem}
                    >
                      📄 All Timecards PDF
                    </button>
                    <button 
                      onClick={() => { handleBulkExportExcel(); setShowExportMenu(false); }} 
                      style={styles.exportMenuItem}
                    >
                      📊 All Timecards Excel
                    </button>
                  </>
                )}
              </div>
            )}
          </div>
        </div>
      </div>

      {/* Approval and Processing status banner */}
      {approval?.processedAt ? (
        <div style={styles.processedBanner}>
          <span style={styles.processedText}>
            💰 Processed for payroll by {approval.processedByName} on {new Date(approval.processedAt).toLocaleDateString()}
          </span>
          <span style={styles.approvedSubtext}>
            (Approved by {approval.approverName} on {new Date(approval.approvedAt).toLocaleDateString()})
          </span>
        </div>
      ) : approval ? (
        <div style={styles.approvalBanner}>
          <span style={styles.approvalText}>
            ✓ Approved by {approval.approverName} on {new Date(approval.approvedAt).toLocaleDateString()}
          </span>
          {onRevokeApproval && (
            <button 
              onClick={() => onRevokeApproval(viewingUserId, selectedWeek)} 
              style={styles.revokeButton}
            >
              Revoke Approval
            </button>
          )}
        </div>
      ) : (
        user.role !== 'employee' && onApprove && viewingUser?.role === 'employee' && (
          <div style={styles.pendingBanner}>
            <span style={styles.pendingText}>⏳ Pending Approval</span>
            <button 
              onClick={() => onApprove(viewingUserId, selectedWeek)} 
              style={styles.approveButton}
            >
              ✓ Approve Timesheet
            </button>
          </div>
        )
      )}

      <div style={styles.timesheetTable}>
        <div style={styles.tableHeader}>
          <div style={styles.tableHeaderCell}>Day</div>
          <div style={styles.tableHeaderCell}>Date</div>
          <div style={styles.tableHeaderCell}>Punches</div>
          <div style={styles.tableHeaderCell}>Hours</div>
          <div style={styles.tableHeaderCell}>Regular</div>
          <div style={styles.tableHeaderCell}>OT</div>
          <div style={styles.tableHeaderCell}>PTO</div>
          <div style={styles.tableHeaderCell}>Holiday</div>
        </div>
        
        {timesheet.days.map((day, idx) => {
          const pto = getPtoForDate ? getPtoForDate(viewingUserId, day.date) : null;
          const ptoHours = pto ? pto.hours : 0;
          const today = new Date();
          today.setHours(0, 0, 0, 0);
          const dayDate = new Date(day.date);
          dayDate.setHours(0, 0, 0, 0);
          const isPastDay = dayDate < today;
          const canAddPto = isPastDay && day.hours < 8 && isOwnTimesheet && user.role === 'employee';
          const maxPtoHours = Math.min(8 - day.hours, 8);
          const holiday = getHolidayForDate(day.date);
          const isHolidayEligible = isUserEligibleForHoliday ? isUserEligibleForHoliday(viewingUserId, holiday) : false;
          const holidayHours = isHolidayEligible ? 8 : 0;
          const dayTotalHours = day.hours + ptoHours + holidayHours;
          const canAddPunch = onAddPunchForDay && (user.role === 'admin' || user.role === 'manager');
          
          return (
            <div 
              key={idx}
              className="timesheet-row"
              style={{
                ...styles.tableRow, 
                ...(day.isWeekend ? styles.weekendRow : {}), 
                ...(holiday ? styles.holidayRow : {}),
                ...(canAddPunch ? styles.tableRowClickable : {})
              }}
              onClick={() => canAddPunch && onAddPunchForDay(viewingUserId, day.date)}
            >
              <div style={styles.tableCell}>{getDayName(day.date)}</div>
              <div style={styles.tableCellDate}>
                {formatShortDate(day.date)}
                {holiday && (
                  <span style={styles.holidayIndicator}>🎄 {holiday.name}</span>
                )}
              </div>
              <div style={styles.tableCellPunches}>
                {day.punches.map((p, pidx) => (
                  <div key={p.id} style={styles.punchBadgeContainer}>
                    <span 
                      style={{...styles.punchBadge, ...(p.type === 'in' ? styles.punchIn : styles.punchOut), ...(onEditPunch ? styles.punchClickable : {})}}
                      onClick={(e) => { e.stopPropagation(); onEditPunch && onEditPunch(p.id); }}
                    >
                      {p.type === 'in' ? 'IN' : 'OUT'} {new Date(p.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true })}
                    </span>
                    {onDeletePunch && (
                      <button 
                        onClick={(e) => { e.stopPropagation(); onDeletePunch(p.id); }}
                        style={styles.punchDeleteButton}
                        title="Delete punch"
                      >
                        ✕
                      </button>
                    )}
                  </div>
                ))}
                {canAddPunch && (
                  <span style={styles.addPunchHint}>
                    {day.punches.length === 0 ? 'Click row to add punch' : '+ Add'}
                  </span>
                )}
              </div>
              <div style={styles.tableCell}>{dayTotalHours.toFixed(2)}</div>
              <div style={styles.tableCell}>{day.regular.toFixed(2)}</div>
              <div style={{...styles.tableCell, ...(day.overtime > 0 ? styles.overtimeText : {})}}>
                {day.overtime.toFixed(2)}
              </div>
              <div style={styles.tableCellPto} onClick={(e) => e.stopPropagation()}>
                {pto ? (
                  <div style={styles.ptoDisplay}>
                    <span style={styles.ptoBadge}>{pto.hours.toFixed(2)} hrs</span>
                    {isOwnTimesheet && user.role === 'employee' && (
                      <button 
                        onClick={() => onDeletePto(pto.id)} 
                        style={styles.ptoDeleteButton}
                      >
                        ✕
                      </button>
                    )}
                  </div>
                ) : canAddPto ? (
                  <button 
                    onClick={() => onAddPto(day.date, maxPtoHours)}
                    style={styles.addPtoButton}
                  >
                    + Add PTO
                  </button>
                ) : (
                  <span style={styles.noPto}>—</span>
                )}
              </div>
              <div style={styles.tableCellHoliday}>
                {holiday && isHolidayEligible ? (
                  <span style={styles.holidayHoursBadge}>8.00 hrs</span>
                ) : (
                  <span style={styles.noPto}>—</span>
                )}
              </div>
            </div>
          );
        })}
        
        <div style={styles.tableTotals}>
          <div style={styles.totalLabel}>Week Totals:</div>
          <div style={styles.totalValue}>
            {(() => {
              const weekPtoHours = ptoEntries
                .filter(p => {
                  const ptoDate = new Date(p.date);
                  const weekStartDate = new Date(selectedWeek);
                  const weekEnd = getWeekEnd(selectedWeek);
                  return p.userId === viewingUserId && ptoDate >= weekStartDate && ptoDate <= weekEnd;
                })
                .reduce((sum, p) => sum + p.hours, 0);
              
              const weekHolidayHours = timesheet.days.reduce((sum, day) => {
                const holiday = getHolidayForDate(day.date);
                const isEligible = isUserEligibleForHoliday ? isUserEligibleForHoliday(viewingUserId, holiday) : false;
                return sum + (isEligible ? 8 : 0);
              }, 0);
              
              const grandTotal = timesheet.totalHours + weekPtoHours + weekHolidayHours;
              
              return (
                <>
                  <span style={styles.totalItem}>Total: {grandTotal.toFixed(2)} hrs</span>
                  <span style={styles.totalItem}>Regular: {timesheet.totalRegular.toFixed(2)} hrs</span>
                  <span style={{...styles.totalItem, ...styles.overtimeText}}>Overtime: {timesheet.totalOvertime.toFixed(2)} hrs</span>
                  {weekPtoHours > 0 && (
                    <span style={styles.totalItemPto}>PTO: {weekPtoHours.toFixed(2)} hrs</span>
                  )}
                  {weekHolidayHours > 0 && (
                    <span style={styles.totalItemHoliday}>Holiday: {weekHolidayHours.toFixed(2)} hrs</span>
                  )}
                </>
              );
            })()}
          </div>
        </div>
      </div>
    </div>
  );
}

// Dashboard View Component
function DashboardView({ stats, weekStart, setWeekStart, onResolveMissedPunch, users, schedules }) {
  const prevWeek = () => {
    const newWeek = new Date(weekStart);
    newWeek.setDate(newWeek.getDate() - 7);
    setWeekStart(newWeek);
  };

  const nextWeek = () => {
    const newWeek = new Date(weekStart);
    newWeek.setDate(newWeek.getDate() + 7);
    setWeekStart(newWeek);
  };

  return (
    <div style={styles.dashboardContainer}>
      <div style={styles.dashboardHeader}>
        <h2 style={styles.dashboardTitle}>Dashboard</h2>
        <div style={styles.weekSelector}>
          <button onClick={prevWeek} style={styles.weekNavButton}>← Previous</button>
          <button onClick={() => setWeekStart(getWeekStart(new Date()))} style={styles.todayButton}>Today</button>
          <span style={styles.weekLabel}>
            {formatShortDate(weekStart)} - {formatShortDate(getWeekEnd(weekStart))}
          </span>
          <button onClick={nextWeek} style={styles.weekNavButton}>Next →</button>
        </div>
      </div>

      {/* Summary Cards */}
      <div style={styles.statsGrid}>
        <div style={styles.statCard}>
          <div style={styles.statIcon}>👥</div>
          <div style={styles.statContent}>
            <div style={styles.statValue}>{stats.employeeCount}</div>
            <div style={styles.statLabel}>Employees</div>
          </div>
        </div>
        <div style={styles.statCard}>
          <div style={styles.statIcon}>⏱️</div>
          <div style={styles.statContent}>
            <div style={styles.statValue}>{stats.totalHours.toFixed(1)}</div>
            <div style={styles.statLabel}>Total Hours</div>
          </div>
        </div>
        <div style={{...styles.statCard, ...styles.statCardOrange}}>
          <div style={styles.statIcon}>⚡</div>
          <div style={styles.statContent}>
            <div style={styles.statValue}>{stats.totalOvertime.toFixed(1)}</div>
            <div style={styles.statLabel}>Overtime Hours</div>
          </div>
        </div>
        <div style={{...styles.statCard, ...styles.statCardYellow}}>
          <div style={styles.statIcon}>📋</div>
          <div style={styles.statContent}>
            <div style={styles.statValue}>{stats.pendingApprovals}</div>
            <div style={styles.statLabel}>Pending Approvals</div>
          </div>
        </div>
      </div>

      {/* Alerts Section */}
      {(stats.missedPunches.length > 0 || stats.latePunches.length > 0 || stats.totalOffScheduleMinutes > 30) && (
        <div style={styles.alertsSection}>
          <h3 style={styles.sectionTitle}>⚠️ Alerts</h3>
          <div style={styles.alertsGrid}>
            {stats.missedPunches.length > 0 && (
              <div style={styles.alertCard}>
                <div style={styles.alertHeader}>
                  <span style={styles.alertIcon}>🚨</span>
                  <span style={styles.alertTitle}>Missed Punches</span>
                  <span style={styles.alertCount}>{stats.missedPunches.length}</span>
                </div>
                <div style={styles.alertList}>
                  {stats.missedPunches.slice(0, 5).map((issue, idx) => (
                    <div key={idx} style={styles.alertItem}>
                      <div style={styles.alertItemInfo}>
                        <span style={styles.alertItemName}>{issue.employee?.name}</span>
                        <span style={styles.alertItemDate}>{formatShortDate(new Date(issue.date))}</span>
                        {issue.employeeNote && <span style={styles.alertItemNote}>📝 Note submitted</span>}
                      </div>
                      <button 
                        onClick={() => onResolveMissedPunch(issue)}
                        style={styles.resolveButton}
                      >
                        Resolve
                      </button>
                    </div>
                  ))}
                </div>
              </div>
            )}
            
            {stats.latePunches.length > 0 && (
              <div style={styles.alertCard}>
                <div style={styles.alertHeader}>
                  <span style={styles.alertIcon}>⏰</span>
                  <span style={styles.alertTitle}>Late Punches</span>
                  <span style={styles.alertCount}>{stats.latePunches.length}</span>
                </div>
                <div style={styles.alertList}>
                  {stats.latePunches.slice(0, 5).map((punch, idx) => (
                    <div key={idx} style={styles.alertItem}>
                      <div style={styles.alertItemInfo}>
                        <span style={styles.alertItemName}>{punch.employee?.name}</span>
                        <span style={styles.alertItemDate}>{formatShortDate(punch.date)}</span>
                        <span style={styles.alertItemReason} title={punch.lateNote}>
                          {punch.lateNote?.length > 30 ? punch.lateNote.substring(0, 30) + '...' : punch.lateNote}
                        </span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {stats.employeeStats.some(e => e.lateArrivalMinutes > 5) && (
              <div style={styles.alertCard}>
                <div style={styles.alertHeader}>
                  <span style={styles.alertIcon}>⏰</span>
                  <span style={styles.alertTitle}>Late Arrivals</span>
                </div>
                <div style={styles.alertList}>
                  {stats.employeeStats.filter(e => e.lateArrivalMinutes > 5).slice(0, 5).map((emp, idx) => (
                    <div key={idx} style={styles.alertItem}>
                      <div style={styles.alertItemInfo}>
                        <span style={styles.alertItemName}>{emp.employee?.name}</span>
                        <span style={styles.alertItemDate}>{Math.round(emp.lateArrivalMinutes)} min late this week</span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}

            {stats.employeeStats.some(e => e.earlyDepartureMinutes > 5) && (
              <div style={styles.alertCard}>
                <div style={styles.alertHeader}>
                  <span style={styles.alertIcon}>🚪</span>
                  <span style={styles.alertTitle}>Early Departures</span>
                </div>
                <div style={styles.alertList}>
                  {stats.employeeStats.filter(e => e.earlyDepartureMinutes > 5).slice(0, 5).map((emp, idx) => (
                    <div key={idx} style={styles.alertItem}>
                      <div style={styles.alertItemInfo}>
                        <span style={styles.alertItemName}>{emp.employee?.name}</span>
                        <span style={styles.alertItemDate}>{Math.round(emp.earlyDepartureMinutes)} min early this week</span>
                      </div>
                    </div>
                  ))}
                </div>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Employee Stats Table */}
      <div style={styles.employeeStatsSection}>
        <h3 style={styles.sectionTitle}>Employee Summary</h3>
        <div style={styles.employeeStatsTable}>
          <div style={styles.employeeStatsHeader}>
            <div style={styles.employeeStatsCell}>Employee</div>
            <div style={styles.employeeStatsCellSmall}>Total</div>
            <div style={styles.employeeStatsCellSmall}>Regular</div>
            <div style={styles.employeeStatsCellSmall}>OT</div>
            <div style={styles.employeeStatsCellSmall}>PTO</div>
            <div style={styles.employeeStatsCellSmall}>Holiday</div>
            <div style={styles.employeeStatsCellSmall}>Status</div>
          </div>
          {stats.employeeStats.map((emp, idx) => (
            <div key={idx} style={styles.employeeStatsRow}>
              <div style={styles.employeeStatsCell}>{emp.employee?.name}</div>
              <div style={styles.employeeStatsCellSmall}>{emp.totalHours.toFixed(1)}</div>
              <div style={styles.employeeStatsCellSmall}>{emp.regularHours.toFixed(1)}</div>
              <div style={{...styles.employeeStatsCellSmall, ...(emp.overtimeHours > 0 ? styles.overtimeText : {})}}>
                {emp.overtimeHours.toFixed(1)}
              </div>
              <div style={{...styles.employeeStatsCellSmall, ...(emp.ptoHours > 0 ? styles.ptoHighlight : {})}}>
                {emp.ptoHours.toFixed(1)}
              </div>
              <div style={{...styles.employeeStatsCellSmall, ...(emp.holidayHours > 0 ? styles.holidayHighlight : {})}}>
                {emp.holidayHours.toFixed(1)}
              </div>
              <div style={styles.employeeStatsCellSmall}>
                {emp.hasMissedPunch && <span style={styles.statusBadgeRed} title="Missed punch">🚨</span>}
                {emp.lateArrivalMinutes > 5 && <span style={styles.statusBadgeYellow} title={`${Math.round(emp.lateArrivalMinutes)} min late`}>⏰</span>}
                {emp.earlyDepartureMinutes > 5 && <span style={styles.statusBadgeBlue} title={`${Math.round(emp.earlyDepartureMinutes)} min early`}>🚪</span>}
                {!emp.hasMissedPunch && emp.lateArrivalMinutes <= 5 && emp.earlyDepartureMinutes <= 5 && (
                  <span style={styles.statusBadgeGreen}>✓</span>
                )}
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

// Approvals View Component
function ApprovalsView({ pendingTimesheets, approvedTimesheets, onApprove, onRevoke, users, currentUser, selectedWeek, setSelectedWeek }) {
  const prevWeek = () => {
    const newWeek = new Date(selectedWeek);
    newWeek.setDate(newWeek.getDate() - 7);
    setSelectedWeek(newWeek);
  };

  const nextWeek = () => {
    const newWeek = new Date(selectedWeek);
    newWeek.setDate(newWeek.getDate() + 7);
    setSelectedWeek(newWeek);
  };

  // Filter pending and approved by selected week
  const weekStart = selectedWeek.getTime();
  const filteredPending = pendingTimesheets.filter(item => item.weekStart.getTime() === weekStart);
  const filteredApproved = approvedTimesheets.filter(item => item.approval.weekStart === weekStart);

  return (
    <div style={styles.manageContainer}>
      {/* Week Selector */}
      <div style={styles.approvalsHeader}>
        <h2 style={styles.manageTitle}>Timesheet Approvals</h2>
        <div style={styles.weekSelector}>
          <button onClick={prevWeek} style={styles.weekNavButton}>← Previous</button>
          <button onClick={() => setSelectedWeek(getWeekStart(new Date()))} style={styles.todayButton}>Today</button>
          <span style={styles.weekLabel}>
            {formatShortDate(selectedWeek)} - {formatShortDate(getWeekEnd(selectedWeek))}
          </span>
          <button onClick={nextWeek} style={styles.weekNavButton}>Next →</button>
        </div>
      </div>

      {/* Pending Approvals Section */}
      <div style={styles.approvalSection}>
        <div style={styles.approvalSectionHeader}>
          <h3 style={styles.approvalSectionTitle}>⏳ Pending Approvals</h3>
          <span style={styles.pendingCountBadge}>
            {filteredPending.length} pending
          </span>
        </div>

        {filteredPending.length === 0 ? (
          <div style={styles.emptyStateBoxSmall}>
            <p style={styles.emptyStateTextSmall}>No pending timesheets for this week</p>
          </div>
        ) : (
          <div style={styles.approvalList}>
            {filteredPending.map((item, idx) => {
              const manager = users.find(u => u.id === item.employee.managerId);
              return (
                <div key={idx} style={styles.approvalCard}>
                  <div style={styles.approvalHeader}>
                    <div style={styles.approvalEmployee}>
                      <span style={styles.approvalName}>{item.employee.name}</span>
                      {item.employee.title && <span style={styles.approvalTitle}>{item.employee.title}</span>}
                      {manager && <span style={styles.approvalManager}>Manager: {manager.name}</span>}
                    </div>
                  </div>
                  
                  <div style={styles.approvalDetails}>
                    <div style={styles.approvalHoursGrid}>
                      <div style={styles.approvalHoursItem}>
                        <span style={styles.hoursLabel}>Total</span>
                        <span style={styles.hoursValue}>{(item.timesheet.totalHours + item.ptoHours + item.holidayHours).toFixed(2)}</span>
                      </div>
                      <div style={styles.approvalHoursItem}>
                        <span style={styles.hoursLabel}>Regular</span>
                        <span style={styles.hoursValue}>{item.timesheet.totalRegular.toFixed(2)}</span>
                      </div>
                      <div style={styles.approvalHoursItem}>
                        <span style={styles.hoursLabel}>OT</span>
                        <span style={{...styles.hoursValue, color: '#ff9800'}}>{item.timesheet.totalOvertime.toFixed(2)}</span>
                      </div>
                      <div style={styles.approvalHoursItem}>
                        <span style={styles.hoursLabel}>PTO</span>
                        <span style={{...styles.hoursValue, color: '#ce93d8'}}>{item.ptoHours.toFixed(2)}</span>
                      </div>
                      <div style={styles.approvalHoursItem}>
                        <span style={styles.hoursLabel}>Holiday</span>
                        <span style={{...styles.hoursValue, color: '#ef5350'}}>{item.holidayHours.toFixed(2)}</span>
                      </div>
                    </div>
                  </div>
                  
                  <div style={styles.approvalActions}>
                    <button 
                      onClick={() => onApprove(item.employee.id, item.weekStart)}
                      style={styles.approveButtonLarge}
                    >
                      ✓ Approve Timesheet
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        )}
      </div>

      {/* Approved Timesheets Section */}
      <div style={styles.approvalSection}>
        <div style={styles.approvalSectionHeader}>
          <h3 style={styles.approvalSectionTitle}>✓ Approved This Week</h3>
          <span style={styles.approvedCountBadge}>
            {filteredApproved.length} approved
          </span>
        </div>

        {filteredApproved.length === 0 ? (
          <div style={styles.emptyStateBoxSmall}>
            <p style={styles.emptyStateTextSmall}>No approved timesheets for this week</p>
          </div>
        ) : (
          <div style={styles.approvedListScrollable}>
            {filteredApproved.map((item, idx) => (
              <div key={idx} style={styles.approvedCard}>
                <div style={styles.approvedInfo}>
                  <span style={styles.approvedName}>{item.employee?.name}</span>
                  <span style={styles.approvedHours}>
                    {(item.timesheet.totalHours + item.ptoHours + item.holidayHours).toFixed(2)} hrs total
                  </span>
                </div>
                <div style={styles.approvedMeta}>
                  <span style={styles.approvedBy}>
                    Approved by {item.approval.approverName}
                  </span>
                  <span style={styles.approvedDate}>
                    {new Date(item.approval.approvedAt).toLocaleDateString()}
                  </span>
                </div>
                <button 
                  onClick={() => onRevoke(item.approval.userId, new Date(item.approval.weekStart))}
                  style={styles.revokeButtonSmall}
                >
                  Revoke
                </button>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
}

// Payroll View Component
function PayrollView({ approvedTimesheets, onMarkProcessed, users, ptoEntries, calculateTimesheet, getApproval, isUserEligibleForHoliday }) {
  const [selectedIds, setSelectedIds] = useState([]);

  const toggleSelect = (userId, weekStart) => {
    const id = { userId, weekStart };
    const exists = selectedIds.find(s => s.userId === userId && s.weekStart === weekStart);
    if (exists) {
      setSelectedIds(selectedIds.filter(s => !(s.userId === userId && s.weekStart === weekStart)));
    } else {
      setSelectedIds([...selectedIds, id]);
    }
  };

  const selectAll = () => {
    if (selectedIds.length === approvedTimesheets.length) {
      setSelectedIds([]);
    } else {
      setSelectedIds(approvedTimesheets.map(t => ({ userId: t.approval.userId, weekStart: t.approval.weekStart })));
    }
  };

  const handleExportAndProcess = () => {
    if (selectedIds.length === 0) return;
    
    // Create workbook with exact accounting software format
    const wb = XLSX.utils.book_new();
    
    // Earn code rows definition (0-indexed, so row 5 = index 4 in the data array after headers)
    const earnCodeRows = [
      { name: 'Foreman Reg', code: 'FR1' },
      { name: 'Foreman OT', code: 'FR2' },
      { name: 'Foreman ST Out of Town', code: 'FR13' },
      { name: 'Foreman OT Out of Town', code: 'FR23' },
      { name: 'Foreman ST Shift Diff', code: 'FR1DF' },
      { name: 'Foreman OT Shift Diff', code: 'FR2DF' },
      { name: 'Field Reg', code: 'FLD1' },
      { name: 'Field OT', code: 'FLD2' },
      { name: 'Field ST Out of Town', code: 'FL13' },
      { name: 'Field OT Out of Town', code: 'FL23' },
      { name: 'Drive Regular', code: 'DRVE1' },
      { name: 'Drive OT', code: 'DRVE2' },
      { name: 'Mileage', code: 'RIDE1' },
      { name: 'Group Mileage Reimb .5', code: 'RIDE3' },
      { name: 'Shop Regular', code: 'SHOP1' },      // Index 14 - for Shop regular hours
      { name: 'Shop OT', code: 'SHOP2' },           // Index 15 - for Shop OT hours
      { name: 'Shop Super Reg', code: 'SS1' },
      { name: 'Shop Super OT', code: 'SS2' },
      { name: 'Office Regular', code: 'OFF1' },    // Index 18 - for Office regular hours
      { name: 'Office OT', code: 'OFF2' },         // Index 19 - for Office OT hours
      { name: 'Salary', code: 'SAL' },
      { name: 'Training Regular', code: 'TRN1' },
      { name: 'Training OT', code: 'TRN2' },
      { name: 'Holiday', code: 'HOL' },
      { name: 'Paid Time Off', code: 'PTO' },
      { name: 'Jury Duty', code: 'JURY' },
      { name: 'Adj for Salary Proration', code: 'ADJ' },
      { name: 'Bereavement', code: 'BRV' },
      { name: 'Sick', code: 'SICK' },
      { name: 'Cell Phone', code: 'CELLP' },
      { name: 'Stipend', code: 'STIPE' },
      { name: 'Bonus', code: 'BON' },
      { name: 'Referral Bonus', code: 'REFBS' },
      { name: 'Employee Advance', code: 'EEADV' },
      { name: 'Misc Non Tax', code: 'MISC' },
      { name: 'Per Diem', code: 'PER' }
    ];
    
    // Map earn code to row indices (0-indexed within earn code section)
    const SHOP_REG_ROW = 14;  // SHOP1
    const SHOP_OT_ROW = 15;   // SHOP2
    const OFFICE_REG_ROW = 18; // OFF1
    const OFFICE_OT_ROW = 19;  // OFF2
    const HOLIDAY_ROW = 23;    // HOL
    const PTO_ROW = 24;        // PTO
    
    // Create a sheet for each selected employee
    selectedIds.forEach(id => {
      const item = approvedTimesheets.find(t => t.approval.userId === id.userId && t.approval.weekStart === id.weekStart);
      if (!item || !item.employee) return;
      
      const weekStart = new Date(item.approval.weekStart);
      const weekEnd = getWeekEnd(weekStart);
      
      // Get employee's earn code to determine Office vs Shop
      const empEarnCode = item.earnCode;
      const isShop = empEarnCode?.code?.toUpperCase().includes('SHOP');
      const regRowIndex = isShop ? SHOP_REG_ROW : OFFICE_REG_ROW;
      const otRowIndex = isShop ? SHOP_OT_ROW : OFFICE_OT_ROW;
      
      // Get dates for each day of the week
      const dayDates = [];
      for (let i = 0; i < 7; i++) {
        const d = new Date(weekStart);
        d.setDate(d.getDate() + i);
        dayDates.push(d);
      }
      
      // Format date as M/D
      const formatMD = (d) => `${d.getMonth() + 1}/${d.getDate()}`;
      
      // Format end date as M/D/YYYY
      const formatMDY = (d) => `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`;
      
      // Initialize hour arrays for each earn code row (7 days + total)
      const hoursData = earnCodeRows.map(() => [null, null, null, null, null, null, null, 0.00]);
      
      // Fill in regular and OT hours for correct row based on earn code
      item.timesheet.days.forEach((day, dayIndex) => {
        if (day.regular > 0) {
          hoursData[regRowIndex][dayIndex] = day.regular;
          hoursData[regRowIndex][7] = (hoursData[regRowIndex][7] || 0) + day.regular;
        }
        if (day.overtime > 0) {
          hoursData[otRowIndex][dayIndex] = day.overtime;
          hoursData[otRowIndex][7] = (hoursData[otRowIndex][7] || 0) + day.overtime;
        }
      });
      
      // Fill in Holiday hours if applicable
      item.timesheet.days.forEach((day, dayIndex) => {
        const holiday = getHolidayForDate(day.date);
        if (holiday && isUserEligibleForHoliday(item.employee.id, holiday)) {
          hoursData[HOLIDAY_ROW][dayIndex] = 8;
          hoursData[HOLIDAY_ROW][7] = (hoursData[HOLIDAY_ROW][7] || 0) + 8;
        }
      });
      
      // Fill in PTO hours
      if (item.ptoHours > 0) {
        // For simplicity, put PTO total in the total column
        // You could also distribute by day if you have that data
        hoursData[PTO_ROW][7] = item.ptoHours;
      }
      
      // Build the worksheet data
      const data = [];
      
      // Row 1: WEEKLY HOURS header
      data.push(['', '', '', '', 'WEEKLY HOURS', '', '', '', '', '', '']);
      
      // Row 2: Employee # and Week Ending
      data.push(['Employee #', item.employee.employeeNumber || '', '', '', 'WEEK', '', 'ENDING', formatMDY(weekEnd), '', '', '']);
      
      // Row 3: Employee name and dates
      data.push([item.employee.name || '', '', formatMD(dayDates[0]), formatMD(dayDates[1]), formatMD(dayDates[2]), formatMD(dayDates[3]), formatMD(dayDates[4]), formatMD(dayDates[5]), formatMD(dayDates[6]), '', '']);
      
      // Row 4: Column headers
      data.push(['', 'Earn Code', 'SUN', 'MON', 'TUE', 'WED', 'THU', 'FRI', 'SAT', '', '']);
      
      // Rows 5-40: Earn code rows with hours
      earnCodeRows.forEach((ec, idx) => {
        const rowHours = hoursData[idx];
        data.push([
          ec.name,
          ec.code,
          rowHours[0] !== null ? rowHours[0] : '',
          rowHours[1] !== null ? rowHours[1] : '',
          rowHours[2] !== null ? rowHours[2] : '',
          rowHours[3] !== null ? rowHours[3] : '',
          rowHours[4] !== null ? rowHours[4] : '',
          rowHours[5] !== null ? rowHours[5] : '',
          rowHours[6] !== null ? rowHours[6] : '',
          rowHours[7] > 0 ? rowHours[7] : 0.00,
          ''
        ]);
      });
      
      // Row 41: Totals row
      const totalsByDay = [0, 0, 0, 0, 0, 0, 0];
      let grandTotal = 0;
      hoursData.forEach(row => {
        for (let i = 0; i < 7; i++) {
          if (row[i] !== null) totalsByDay[i] += row[i];
        }
        grandTotal += row[7] || 0;
      });
      data.push([
        '',
        '',
        totalsByDay[0] || 0.00,
        totalsByDay[1] || 0.00,
        totalsByDay[2] || 0.00,
        totalsByDay[3] || 0.00,
        totalsByDay[4] || 0.00,
        totalsByDay[5] || 0.00,
        totalsByDay[6] || 0.00,
        grandTotal,
        ''
      ]);
      
      // Row 42: Dollar row (empty $ placeholders)
      data.push(['', '$', '-', '$', '-', '$', '-', '$', '-', '$', '-']);
      
      // Row 43-44: Empty rows
      data.push(['']);
      data.push(['']);
      
      // Row 45: DO NOT ALTER row
      const daysWithHours = totalsByDay.filter(t => t > 0).length;
      data.push([
        'PLEASE DO NOT ALTER THIS ROW',
        totalsByDay[0] > 0 ? 1 : 0,
        '',
        totalsByDay[1] > 0 ? 1 : 0,
        '',
        totalsByDay[2] > 0 ? 1 : 0,
        '',
        totalsByDay[3] > 0 ? 1 : 0,
        '',
        daysWithHours,
        item.employee.name || ''
      ]);
      
      // Create worksheet
      const ws = XLSX.utils.aoa_to_sheet(data);
      
      // Set column widths to match the format
      ws['!cols'] = [
        { wch: 22 }, // A - Description
        { wch: 10 }, // B - Code
        { wch: 8 },  // C - SUN
        { wch: 8 },  // D - MON
        { wch: 8 },  // E - TUE
        { wch: 8 },  // F - WED
        { wch: 8 },  // G - THU
        { wch: 8 },  // H - FRI
        { wch: 8 },  // I - SAT
        { wch: 10 }, // J - Total
        { wch: 15 }  // K - Extra
      ];
      
      // Add sheet with employee name (max 31 chars for Excel)
      const sheetName = (item.employee.name || 'Unknown').substring(0, 31).replace(/[\\\/\*\?\[\]:]/g, '');
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    });
    
    // Save workbook
    const filename = `payroll_export_${formatMDYFile(new Date())}.xlsx`;
    XLSX.writeFile(wb, filename);
    
    // Mark as processed
    onMarkProcessed(selectedIds);
    setSelectedIds([]);
  };
  
  // Helper for filename date format
  const formatMDYFile = (d) => `${d.getMonth() + 1}-${d.getDate()}-${d.getFullYear()}`;

  return (
    <div style={styles.manageContainer}>
      <div style={styles.manageHeader}>
        <h2 style={styles.manageTitle}>Payroll Processing</h2>
        <div style={styles.headerButtons}>
          {approvedTimesheets.length > 0 && (
            <>
              <button onClick={selectAll} style={styles.secondaryButton}>
                {selectedIds.length === approvedTimesheets.length ? 'Deselect All' : 'Select All'}
              </button>
              <button 
                onClick={handleExportAndProcess}
                style={{...styles.addButton, ...(selectedIds.length === 0 ? styles.buttonDisabled : {})}}
                disabled={selectedIds.length === 0}
              >
                Export & Process ({selectedIds.length})
              </button>
            </>
          )}
        </div>
      </div>

      {approvedTimesheets.length === 0 ? (
        <div style={styles.emptyStateBox}>
          <div style={styles.emptyStateIcon}>📋</div>
          <p style={styles.emptyStateText}>No approved timesheets ready for payroll processing.</p>
          <p style={styles.emptyStateSubtext}>Timesheets will appear here after managers approve them.</p>
        </div>
      ) : (
        <div style={styles.payrollList}>
          {approvedTimesheets.map((item, idx) => {
            const isSelected = selectedIds.some(s => s.userId === item.approval.userId && s.weekStart === item.approval.weekStart);
            return (
              <div 
                key={idx} 
                style={{...styles.payrollCard, ...(isSelected ? styles.payrollCardSelected : {})}}
                onClick={() => toggleSelect(item.approval.userId, item.approval.weekStart)}
              >
                <div style={styles.payrollCheckbox}>
                  <input 
                    type="checkbox" 
                    checked={isSelected}
                    onChange={() => {}}
                    style={styles.checkbox}
                  />
                </div>
                
                <div style={styles.payrollInfo}>
                  <div style={styles.payrollEmployee}>
                    <span style={styles.payrollName}>{item.employee?.name || 'Unknown'}</span>
                    <span style={styles.payrollWeek}>
                      {formatShortDate(new Date(item.approval.weekStart))} - {formatShortDate(getWeekEnd(new Date(item.approval.weekStart)))}
                    </span>
                  </div>
                  
                  <div style={styles.payrollHours}>
                    <span style={styles.payrollHoursItem}>Regular: {item.timesheet.totalRegular.toFixed(2)}</span>
                    <span style={{...styles.payrollHoursItem, ...styles.overtimeText}}>OT: {item.timesheet.totalOvertime.toFixed(2)}</span>
                    {item.ptoHours > 0 && (
                      <span style={{...styles.payrollHoursItem, ...styles.ptoHighlight}}>PTO: {item.ptoHours.toFixed(2)}</span>
                    )}
                    {item.holidayHours > 0 && (
                      <span style={{...styles.payrollHoursItem, ...styles.holidayHighlight}}>Holiday: {item.holidayHours.toFixed(2)}</span>
                    )}
                  </div>
                </div>
                
                <div style={styles.payrollApproval}>
                  <span style={styles.approvedByText}>Approved by {item.approval.approverName}</span>
                  <span style={styles.approvedAtText}>{new Date(item.approval.approvedAt).toLocaleDateString()}</span>
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// Manage Users View Component
function ManageUsersView({ users, locations, earnCodes, getLocationName, onAddUser, onEditUser, onDeleteUser, onManageLocations, onManageEarnCodes, onEditSchedule, onExportTemplate, onImportUsers }) {
  const getManagerName = (managerId) => {
    const manager = users.find(u => u.id === managerId);
    return manager ? manager.name : 'Unassigned';
  };

  const getEarnCodeName = (earnCodeId) => {
    const earnCode = earnCodes.find(e => e.id === earnCodeId);
    return earnCode ? `${earnCode.code} - ${earnCode.name}` : 'Not Assigned';
  };

  return (
    <div style={styles.manageContainer}>
      <div style={styles.manageHeader}>
        <h2 style={styles.manageTitle}>Manage Users</h2>
        <div style={styles.headerButtons}>
          <button onClick={onExportTemplate} style={styles.templateButton}>📥 Export Template</button>
          <button onClick={onImportUsers} style={styles.importButton}>📤 Import Users</button>
          <button onClick={onManageEarnCodes} style={styles.secondaryButton}>💰 Manage Earn Codes</button>
          <button onClick={onManageLocations} style={styles.secondaryButton}>📍 Manage Locations</button>
          <button onClick={onAddUser} style={styles.addButton}>+ Add User</button>
        </div>
      </div>

      <div style={styles.userList}>
        {users.map(user => (
          <div key={user.id} style={styles.userRowExpanded}>
            <div style={styles.userInfoExpanded}>
              <div style={styles.userMainInfo}>
                <span style={styles.userNameLarge}>{user.name}</span>
                <span style={styles.userUsername}>@{user.username}</span>
                <span style={{...styles.roleBadge, ...styles[`role_${user.role}`]}}>{user.role}</span>
              </div>
              {user.role === 'employee' && (
                <div style={styles.userDetails}>
                  {user.title && <span style={styles.userTitle}>📋 {user.title}</span>}
                  <span style={styles.userLocation}>📍 {getLocationName(user.locationId)}</span>
                  <span style={styles.userManager}>👤 Manager: {getManagerName(user.managerId)}</span>
                  <span style={styles.userEarnCode}>💰 {getEarnCodeName(user.earnCodeId)}</span>
                </div>
              )}
            </div>
            <div style={styles.userActions}>
              <button onClick={() => onEditUser(user.id)} style={styles.editButton}>Edit</button>
              {user.role === 'employee' && (
                <button onClick={() => onEditSchedule(user.id)} style={styles.scheduleButton}>Schedule</button>
              )}
              {user.role !== 'admin' && (
                <button onClick={() => onDeleteUser(user.id)} style={styles.deleteButton}>Delete</button>
              )}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// Schedules View Component
const dayNames = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

function SchedulesView({ users, schedules, onSaveSchedule, onDeleteSchedule }) {
  const [selectedUserId, setSelectedUserId] = useState(users[0]?.id || null);
  const [editingDay, setEditingDay] = useState(null);
  const [startHour, setStartHour] = useState('09');
  const [startMinute, setStartMinute] = useState('00');
  const [startAmpm, setStartAmpm] = useState('AM');
  const [endHour, setEndHour] = useState('05');
  const [endMinute, setEndMinute] = useState('00');
  const [endAmpm, setEndAmpm] = useState('PM');

  const selectedUser = users.find(u => u.id === selectedUserId);
  const userSchedules = schedules.filter(s => s.userId === selectedUserId);

  const getScheduleForDay = (dayOfWeek) => {
    return userSchedules.find(s => s.dayOfWeek === dayOfWeek);
  };

  const time24To12 = (time24) => {
    const [hours, minutes] = time24.split(':').map(Number);
    const ampm = hours >= 12 ? 'PM' : 'AM';
    const hour12 = hours % 12 || 12;
    return { hour: String(hour12).padStart(2, '0'), minute: String(minutes).padStart(2, '0'), ampm };
  };

  const time12To24 = (hour, minute, ampm) => {
    let hours24 = parseInt(hour);
    if (ampm === 'PM' && hours24 !== 12) hours24 += 12;
    if (ampm === 'AM' && hours24 === 12) hours24 = 0;
    return `${String(hours24).padStart(2, '0')}:${minute}`;
  };

  const handleEditDay = (dayOfWeek) => {
    const existing = getScheduleForDay(dayOfWeek);
    if (existing) {
      const start = time24To12(existing.startTime);
      const end = time24To12(existing.endTime);
      setStartHour(start.hour);
      setStartMinute(start.minute);
      setStartAmpm(start.ampm);
      setEndHour(end.hour);
      setEndMinute(end.minute);
      setEndAmpm(end.ampm);
    } else {
      setStartHour('09');
      setStartMinute('00');
      setStartAmpm('AM');
      setEndHour('05');
      setEndMinute('00');
      setEndAmpm('PM');
    }
    setEditingDay(dayOfWeek);
  };

  const handleSave = () => {
    if (selectedUserId !== null && editingDay !== null) {
      const startTime = time12To24(startHour, startMinute, startAmpm);
      const endTime = time12To24(endHour, endMinute, endAmpm);
      onSaveSchedule(selectedUserId, editingDay, startTime, endTime);
      setEditingDay(null);
    }
  };

  const handleDelete = (dayOfWeek) => {
    if (confirm('Remove schedule for this day?')) {
      onDeleteSchedule(selectedUserId, dayOfWeek);
    }
  };

  return (
    <div style={styles.manageContainer}>
      <div style={styles.manageHeader}>
        <h2 style={styles.manageTitle}>Employee Schedules</h2>
      </div>

      <div style={styles.scheduleControls}>
        <label style={styles.inputLabel}>Select Employee</label>
        <select 
          value={selectedUserId || ''} 
          onChange={(e) => setSelectedUserId(parseInt(e.target.value))}
          style={styles.filterSelect}
        >
          {users.map(u => (
            <option key={u.id} value={u.id}>{u.name}</option>
          ))}
        </select>
      </div>

      {selectedUser && (
        <div style={styles.scheduleGrid}>
          <div style={styles.scheduleHeader}>
            <div style={styles.scheduleHeaderCell}>Day</div>
            <div style={styles.scheduleHeaderCell}>Start Time</div>
            <div style={styles.scheduleHeaderCell}>End Time</div>
            <div style={styles.scheduleHeaderCell}>Actions</div>
          </div>
          
          {dayNames.map((dayName, dayIndex) => {
            const schedule = getScheduleForDay(dayIndex);
            const isEditing = editingDay === dayIndex;
            
            return (
              <div key={dayIndex} style={{...styles.scheduleRow, ...(dayIndex === 0 || dayIndex === 6 ? styles.weekendRow : {})}}>
                <div style={styles.scheduleCell}>{dayName}</div>
                
                {isEditing ? (
                  <>
                    <div style={styles.scheduleCell}>
                      <div style={styles.scheduleTimeGroup}>
                        <select value={startHour} onChange={(e) => setStartHour(e.target.value)} style={styles.scheduleTimeSelect}>
                          {[...Array(12)].map((_, i) => {
                            const h = String(i + 1).padStart(2, '0');
                            return <option key={h} value={h}>{h}</option>;
                          })}
                        </select>
                        <span>:</span>
                        <select value={startMinute} onChange={(e) => setStartMinute(e.target.value)} style={styles.scheduleTimeSelect}>
                          {['00', '15', '30', '45'].map(m => <option key={m} value={m}>{m}</option>)}
                        </select>
                        <select value={startAmpm} onChange={(e) => setStartAmpm(e.target.value)} style={styles.scheduleAmpmSelect}>
                          <option value="AM">AM</option>
                          <option value="PM">PM</option>
                        </select>
                      </div>
                    </div>
                    <div style={styles.scheduleCell}>
                      <div style={styles.scheduleTimeGroup}>
                        <select value={endHour} onChange={(e) => setEndHour(e.target.value)} style={styles.scheduleTimeSelect}>
                          {[...Array(12)].map((_, i) => {
                            const h = String(i + 1).padStart(2, '0');
                            return <option key={h} value={h}>{h}</option>;
                          })}
                        </select>
                        <span>:</span>
                        <select value={endMinute} onChange={(e) => setEndMinute(e.target.value)} style={styles.scheduleTimeSelect}>
                          {['00', '15', '30', '45'].map(m => <option key={m} value={m}>{m}</option>)}
                        </select>
                        <select value={endAmpm} onChange={(e) => setEndAmpm(e.target.value)} style={styles.scheduleAmpmSelect}>
                          <option value="AM">AM</option>
                          <option value="PM">PM</option>
                        </select>
                      </div>
                    </div>
                    <div style={styles.scheduleCellActions}>
                      <button onClick={handleSave} style={styles.saveButton}>Save</button>
                      <button onClick={() => setEditingDay(null)} style={styles.cancelButtonSmall}>Cancel</button>
                    </div>
                  </>
                ) : (
                  <>
                    <div style={styles.scheduleCell}>
                      {schedule ? formatTime12Hour(schedule.startTime) : <span style={styles.noSchedule}>—</span>}
                    </div>
                    <div style={styles.scheduleCell}>
                      {schedule ? formatTime12Hour(schedule.endTime) : <span style={styles.noSchedule}>—</span>}
                    </div>
                    <div style={styles.scheduleCellActions}>
                      <button onClick={() => handleEditDay(dayIndex)} style={styles.editButton}>
                        {schedule ? 'Edit' : 'Add'}
                      </button>
                      {schedule && (
                        <button onClick={() => handleDelete(dayIndex)} style={styles.deleteButton}>Remove</button>
                      )}
                    </div>
                  </>
                )}
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

// Schedule Modal (for editing from Users list)
function ScheduleModal({ user, schedules, onSave, onDelete, onClose }) {
  const [editingDay, setEditingDay] = useState(null);
  const [startHour, setStartHour] = useState('09');
  const [startMinute, setStartMinute] = useState('00');
  const [startAmpm, setStartAmpm] = useState('AM');
  const [endHour, setEndHour] = useState('05');
  const [endMinute, setEndMinute] = useState('00');
  const [endAmpm, setEndAmpm] = useState('PM');

  const dayNames = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

  const getScheduleForDay = (dayOfWeek) => {
    return schedules.find(s => s.dayOfWeek === dayOfWeek);
  };

  const time24To12 = (time24) => {
    const [hours, minutes] = time24.split(':').map(Number);
    const ampm = hours >= 12 ? 'PM' : 'AM';
    const hour12 = hours % 12 || 12;
    return { hour: String(hour12).padStart(2, '0'), minute: String(minutes).padStart(2, '0'), ampm };
  };

  const time12To24 = (hour, minute, ampm) => {
    let hours24 = parseInt(hour);
    if (ampm === 'PM' && hours24 !== 12) hours24 += 12;
    if (ampm === 'AM' && hours24 === 12) hours24 = 0;
    return `${String(hours24).padStart(2, '0')}:${minute}`;
  };

  const handleEditDay = (dayOfWeek) => {
    const existing = getScheduleForDay(dayOfWeek);
    if (existing) {
      const start = time24To12(existing.startTime);
      const end = time24To12(existing.endTime);
      setStartHour(start.hour);
      setStartMinute(start.minute);
      setStartAmpm(start.ampm);
      setEndHour(end.hour);
      setEndMinute(end.minute);
      setEndAmpm(end.ampm);
    } else {
      setStartHour('09');
      setStartMinute('00');
      setStartAmpm('AM');
      setEndHour('05');
      setEndMinute('00');
      setEndAmpm('PM');
    }
    setEditingDay(dayOfWeek);
  };

  const handleSave = () => {
    if (editingDay !== null) {
      const startTime = time12To24(startHour, startMinute, startAmpm);
      const endTime = time12To24(endHour, endMinute, endAmpm);
      onSave(user.id, editingDay, startTime, endTime);
      setEditingDay(null);
    }
  };

  const handleDelete = (dayOfWeek) => {
    if (confirm('Remove schedule for this day?')) {
      onDelete(user.id, dayOfWeek);
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={{...styles.modal, maxWidth: '550px', width: '95%'}}>
        <h3 style={styles.modalTitle}>Schedule for {user?.name}</h3>
        
        <div style={styles.scheduleModalGrid}>
          {dayNames.map((dayName, dayIndex) => {
            const schedule = getScheduleForDay(dayIndex);
            const isEditing = editingDay === dayIndex;
            const isWeekend = dayIndex === 0 || dayIndex === 6;
            
            return (
              <div key={dayIndex} style={{...styles.scheduleModalRow, ...(isWeekend ? styles.scheduleModalRowWeekend : {})}}>
                <div style={styles.scheduleModalDay}>{dayName}</div>
                
                {isEditing ? (
                  <div style={styles.scheduleModalEdit}>
                    <div style={styles.scheduleTimeGroup}>
                      <select value={startHour} onChange={(e) => setStartHour(e.target.value)} style={styles.scheduleTimeSelect}>
                        {[...Array(12)].map((_, i) => {
                          const h = String(i + 1).padStart(2, '0');
                          return <option key={h} value={h}>{h}</option>;
                        })}
                      </select>
                      <span>:</span>
                      <select value={startMinute} onChange={(e) => setStartMinute(e.target.value)} style={styles.scheduleTimeSelect}>
                        {['00', '15', '30', '45'].map(m => <option key={m} value={m}>{m}</option>)}
                      </select>
                      <select value={startAmpm} onChange={(e) => setStartAmpm(e.target.value)} style={styles.scheduleAmpmSelect}>
                        <option value="AM">AM</option>
                        <option value="PM">PM</option>
                      </select>
                    </div>
                    <span style={styles.scheduleModalTo}>to</span>
                    <div style={styles.scheduleTimeGroup}>
                      <select value={endHour} onChange={(e) => setEndHour(e.target.value)} style={styles.scheduleTimeSelect}>
                        {[...Array(12)].map((_, i) => {
                          const h = String(i + 1).padStart(2, '0');
                          return <option key={h} value={h}>{h}</option>;
                        })}
                      </select>
                      <span>:</span>
                      <select value={endMinute} onChange={(e) => setEndMinute(e.target.value)} style={styles.scheduleTimeSelect}>
                        {['00', '15', '30', '45'].map(m => <option key={m} value={m}>{m}</option>)}
                      </select>
                      <select value={endAmpm} onChange={(e) => setEndAmpm(e.target.value)} style={styles.scheduleAmpmSelect}>
                        <option value="AM">AM</option>
                        <option value="PM">PM</option>
                      </select>
                    </div>
                    <button onClick={handleSave} style={styles.scheduleSaveBtn}>Save</button>
                    <button onClick={() => setEditingDay(null)} style={styles.scheduleCancelBtn}>✕</button>
                  </div>
                ) : schedule ? (
                  <div style={styles.scheduleModalTimes}>
                    <span style={styles.scheduleModalTimeText}>{formatTime12Hour(schedule.startTime)} - {formatTime12Hour(schedule.endTime)}</span>
                    <button onClick={() => handleEditDay(dayIndex)} style={styles.scheduleEditBtn}>Edit</button>
                    <button onClick={() => handleDelete(dayIndex)} style={styles.scheduleDeleteBtn}>✕</button>
                  </div>
                ) : (
                  <div style={styles.scheduleModalTimes}>
                    <span style={styles.scheduleModalNoSchedule}>No schedule</span>
                    <button onClick={() => handleEditDay(dayIndex)} style={styles.scheduleAddBtn}>+ Add</button>
                  </div>
                )}
              </div>
            );
          })}
        </div>
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.doneButton}>Done</button>
        </div>
      </div>
    </div>
  );
}

// Late Note Modal
function LateNoteModal({ onSubmit, onClose }) {
  const [note, setNote] = useState('');

  const handleSubmit = () => {
    onSubmit(note || 'No reason provided');
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>⚠️ Late Punch</h3>
        <p style={styles.lateMessage}>You are clocking in after your scheduled start time.</p>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Please add a note explaining the late arrival:</label>
          <textarea 
            value={note} 
            onChange={(e) => setNote(e.target.value)} 
            style={styles.textArea}
            placeholder="Enter reason for late arrival..."
            rows={3}
          />
        </div>
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
          <button onClick={handleSubmit} style={styles.submitButton}>Submit & Clock In</button>
        </div>
      </div>
    </div>
  );
}

// Add Punch Modal
function AddPunchModal({ users, onAdd, onClose }) {
  const [userId, setUserId] = useState(users[0]?.id || '');
  const [type, setType] = useState('in');
  const [date, setDate] = useState(new Date().toISOString().slice(0, 10));
  const [hour, setHour] = useState('09');
  const [minute, setMinute] = useState('00');
  const [ampm, setAmpm] = useState('AM');

  const handleSubmit = () => {
    if (userId && date) {
      // Convert to datetime string
      let hours24 = parseInt(hour);
      if (ampm === 'PM' && hours24 !== 12) hours24 += 12;
      if (ampm === 'AM' && hours24 === 12) hours24 = 0;
      const datetime = `${date}T${String(hours24).padStart(2, '0')}:${minute}`;
      onAdd(userId, type, datetime);
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>Add Punch</h3>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Employee</label>
          <select value={userId} onChange={(e) => setUserId(e.target.value)} style={styles.input}>
            {users.map(u => (
              <option key={u.id} value={u.id} style={styles.selectOption}>{u.name}</option>
            ))}
          </select>
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Punch Type</label>
          <select value={type} onChange={(e) => setType(e.target.value)} style={styles.input}>
            <option value="in" style={styles.selectOption}>Clock In</option>
            <option value="out" style={styles.selectOption}>Clock Out</option>
          </select>
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Date</label>
          <input 
            type="date" 
            value={date} 
            onChange={(e) => setDate(e.target.value)} 
            style={styles.input}
          />
        </div>

        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Time</label>
          <div style={styles.timeInputRow}>
            <input 
              type="text"
              value={hour}
              onChange={(e) => {
                const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                setHour(val);
              }}
              placeholder="HH"
              style={styles.timeInput}
              maxLength={2}
            />
            <span style={styles.timeSeparator}>:</span>
            <input 
              type="text"
              value={minute}
              onChange={(e) => {
                const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                setMinute(val);
              }}
              placeholder="MM"
              style={styles.timeInput}
              maxLength={2}
            />
            <select value={ampm} onChange={(e) => setAmpm(e.target.value)} style={styles.ampmSelect}>
              <option value="AM">AM</option>
              <option value="PM">PM</option>
            </select>
          </div>
        </div>
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
          <button onClick={handleSubmit} style={styles.submitButton}>Add Punch</button>
        </div>
      </div>
    </div>
  );
}

// Add Punch For Day Modal (for clicking on timesheet row)
function AddPunchForDayModal({ userId, date, user, existingPunches, onAdd, onClose }) {
  const [type, setType] = useState('in');
  const [hour, setHour] = useState('09');
  const [minute, setMinute] = useState('00');
  const [ampm, setAmpm] = useState('AM');
  const [addedPunches, setAddedPunches] = useState([]);
  const [showSuccess, setShowSuccess] = useState(false);

  const handleSubmit = async () => {
    const success = await onAdd(userId, date, type, hour, minute, ampm);
    
    if (success) {
      // Track added punch locally for display
      setAddedPunches([...addedPunches, { type, hour, minute, ampm }]);
      // Show success message
      setShowSuccess(true);
      setTimeout(() => setShowSuccess(false), 2000);
      // Reset for next punch - toggle type, clear time
      setType(type === 'in' ? 'out' : 'in');
      setHour('');
      setMinute('');
    }
    // If not successful, validation already showed an error - don't do anything else
  };

  const allPunches = [
    ...existingPunches,
    ...addedPunches.map((p, idx) => ({
      id: `new-${idx}`,
      type: p.type,
      timestamp: new Date(date).setHours(
        p.ampm === 'PM' && parseInt(p.hour) !== 12 ? parseInt(p.hour) + 12 : 
        p.ampm === 'AM' && parseInt(p.hour) === 12 ? 0 : parseInt(p.hour),
        parseInt(p.minute), 0, 0
      ),
      isNew: true
    }))
  ].sort((a, b) => a.timestamp - b.timestamp);

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>Add Punch</h3>
        
        <div style={styles.punchDayInfo}>
          <p style={styles.punchDayEmployee}>Employee: <strong>{user?.name}</strong></p>
          <p style={styles.punchDayDate}>Date: <strong>{new Date(date).toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' })}</strong></p>
        </div>

        {showSuccess && (
          <div style={styles.successMessage}>✓ Punch added successfully!</div>
        )}

        {allPunches.length > 0 && (
          <div style={styles.existingPunchesBox}>
            <p style={styles.existingPunchesLabel}>Punches for this day:</p>
            <div style={styles.existingPunchesList}>
              {allPunches.map((p, idx) => (
                <span 
                  key={p.id || idx} 
                  style={{
                    ...styles.punchBadgeMini, 
                    ...(p.type === 'in' ? styles.punchIn : styles.punchOut),
                    ...(p.isNew ? styles.punchNew : {})
                  }}
                >
                  {p.type.toUpperCase()} {new Date(p.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true })}
                  {p.isNew && ' ✓'}
                </span>
              ))}
            </div>
          </div>
        )}
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Punch Type</label>
          <select value={type} onChange={(e) => setType(e.target.value)} style={styles.input}>
            <option value="in">Clock In</option>
            <option value="out">Clock Out</option>
          </select>
        </div>

        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Time</label>
          <div style={styles.timeInputRow}>
            <input 
              type="text"
              value={hour}
              onChange={(e) => {
                const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                setHour(val);
              }}
              placeholder="HH"
              style={styles.timeInput}
              maxLength={2}
            />
            <span style={styles.timeSeparator}>:</span>
            <input 
              type="text"
              value={minute}
              onChange={(e) => {
                const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                setMinute(val);
              }}
              placeholder="MM"
              style={styles.timeInput}
              maxLength={2}
            />
            <select value={ampm} onChange={(e) => setAmpm(e.target.value)} style={styles.ampmSelect}>
              <option value="AM">AM</option>
              <option value="PM">PM</option>
            </select>
          </div>
        </div>
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.doneButton}>Done</button>
          <button 
            onClick={handleSubmit} 
            style={{...styles.submitButton, ...(!hour || !minute ? styles.buttonDisabled : {})}}
            disabled={!hour || !minute}
          >
            Add Punch
          </button>
        </div>
      </div>
    </div>
  );
}

// Edit Punch Modal
function EditPunchModal({ punch, users, onSave, onClose }) {
  const punchDate = new Date(punch.timestamp);
  const [date, setDate] = useState(punchDate.toISOString().slice(0, 10));
  const [hour, setHour] = useState(String(punchDate.getHours() % 12 || 12).padStart(2, '0'));
  const [minute, setMinute] = useState(String(punchDate.getMinutes()).padStart(2, '0'));
  const [ampm, setAmpm] = useState(punchDate.getHours() >= 12 ? 'PM' : 'AM');
  
  const user = users.find(u => u.id === punch.userId);

  const handleSave = () => {
    let hours24 = parseInt(hour);
    if (ampm === 'PM' && hours24 !== 12) hours24 += 12;
    if (ampm === 'AM' && hours24 === 12) hours24 = 0;
    const datetime = `${date}T${String(hours24).padStart(2, '0')}:${minute}`;
    onSave(punch.id, datetime);
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>Edit Punch</h3>
        
        <div style={styles.punchDetail}>
          <span>{user?.name}</span>
          <span style={{...styles.punchTypeBadge, ...(punch.type === 'in' ? styles.punchIn : styles.punchOut)}}>
            {punch.type.toUpperCase()}
          </span>
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Date</label>
          <input 
            type="date" 
            value={date} 
            onChange={(e) => setDate(e.target.value)} 
            style={styles.input}
          />
        </div>

        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Time</label>
          <div style={styles.timeInputRow}>
            <input 
              type="text"
              value={hour}
              onChange={(e) => {
                const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                setHour(val);
              }}
              placeholder="HH"
              style={styles.timeInput}
              maxLength={2}
            />
            <span style={styles.timeSeparator}>:</span>
            <input 
              type="text"
              value={minute}
              onChange={(e) => {
                const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                setMinute(val);
              }}
              placeholder="MM"
              style={styles.timeInput}
              maxLength={2}
            />
            <select value={ampm} onChange={(e) => setAmpm(e.target.value)} style={styles.ampmSelect}>
              <option value="AM">AM</option>
              <option value="PM">PM</option>
            </select>
          </div>
        </div>
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
          <button onClick={handleSave} style={styles.submitButton}>Save Changes</button>
        </div>
      </div>
    </div>
  );
}

// Add User Modal
function AddUserModal({ locations, earnCodes, users, onAdd, onClose }) {
  const [name, setName] = useState('');
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [role, setRole] = useState('employee');
  const [title, setTitle] = useState('');
  const [locationId, setLocationId] = useState('');
  const [managerId, setManagerId] = useState('');
  const [earnCodeId, setEarnCodeId] = useState('');
  const [employeeNumber, setEmployeeNumber] = useState('');

  const managers = users.filter(u => u.role === 'manager' || u.role === 'admin');
  const activeEarnCodes = earnCodes.filter(ec => ec.active);

  const handleSubmit = () => {
    if (name && username && password) {
      onAdd({ 
        name, 
        username, 
        password, 
        role, 
        title: role === 'employee' ? title : '',
        locationId: role === 'employee' && locationId ? parseInt(locationId) : null,
        managerId: role === 'employee' && managerId ? parseInt(managerId) : null,
        earnCodeId: earnCodeId ? parseInt(earnCodeId) : null,
        employeeNumber: role === 'employee' ? employeeNumber.trim() : ''
      });
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>Add New User</h3>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Full Name</label>
          <input 
            type="text" 
            value={name} 
            onChange={(e) => setName(e.target.value)} 
            style={styles.input}
            placeholder="John Doe"
          />
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Username</label>
          <input 
            type="text" 
            value={username} 
            onChange={(e) => setUsername(e.target.value)} 
            style={styles.input}
            placeholder="johndoe"
          />
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Password</label>
          <input 
            type="password" 
            value={password} 
            onChange={(e) => setPassword(e.target.value)} 
            style={styles.input}
            placeholder="••••••••"
          />
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Role</label>
          <select value={role} onChange={(e) => setRole(e.target.value)} style={styles.input}>
            <option value="employee">Employee</option>
            <option value="manager">Manager</option>
            <option value="timekeeper">Timekeeper</option>
            <option value="admin">Admin</option>
          </select>
        </div>

        {role === 'employee' && (
          <>
            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Job Title</label>
              <input 
                type="text" 
                value={title} 
                onChange={(e) => setTitle(e.target.value)} 
                style={styles.input}
                placeholder="e.g. Sales Associate, Technician"
              />
            </div>

            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Employee Number</label>
              <input 
                type="text" 
                value={employeeNumber} 
                onChange={(e) => setEmployeeNumber(e.target.value)} 
                style={styles.input}
                placeholder="e.g. EMP001, 12345"
              />
              <p style={styles.inputHint}>Used for payroll exports only</p>
            </div>
            
            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Location</label>
              <select value={locationId} onChange={(e) => setLocationId(e.target.value)} style={styles.input}>
                <option value="">-- Select Location --</option>
                {locations.map(loc => (
                  <option key={loc.id} value={loc.id}>{loc.name}</option>
                ))}
              </select>
            </div>

            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Assigned Manager</label>
              <select value={managerId} onChange={(e) => setManagerId(e.target.value)} style={styles.input}>
                <option value="">-- Select Manager --</option>
                {managers.map(m => (
                  <option key={m.id} value={m.id}>{m.name} ({m.role})</option>
                ))}
              </select>
            </div>

            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Earn Code</label>
              <select value={earnCodeId} onChange={(e) => setEarnCodeId(e.target.value)} style={styles.input}>
                <option value="">-- Select Earn Code --</option>
                {activeEarnCodes.map(ec => (
                  <option key={ec.id} value={ec.id}>{ec.code} - {ec.name}</option>
                ))}
              </select>
              <p style={styles.inputHint}>Defines overtime rules and holiday eligibility</p>
            </div>
          </>
        )}
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
          <button onClick={handleSubmit} style={styles.submitButton}>Add User</button>
        </div>
      </div>
    </div>
  );
}

// Import Users Modal
function ImportUsersModal({ users, locations, earnCodes, onImport, onClose }) {
  const [file, setFile] = useState(null);
  const [preview, setPreview] = useState([]);
  const [errors, setErrors] = useState([]);
  const [importing, setImporting] = useState(false);
  const [importComplete, setImportComplete] = useState(false);
  const [importedCount, setImportedCount] = useState(0);

  const managers = users.filter(u => u.role === 'manager' || u.role === 'admin');
  const activeEarnCodes = earnCodes.filter(ec => ec.active);

  const handleFileChange = (e) => {
    const selectedFile = e.target.files[0];
    if (selectedFile) {
      setFile(selectedFile);
      parseExcelFile(selectedFile);
    }
  };

  const parseExcelFile = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        
        // Check if workbook has any sheets
        if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
          setErrors([{ row: 0, errors: ['The Excel file contains no worksheets'] }]);
          setPreview([]);
          return;
        }
        
        // Look for Users sheet first, then fall back to first sheet
        let sheetName = workbook.SheetNames.find(name => name.toLowerCase() === 'users');
        if (!sheetName) {
          sheetName = workbook.SheetNames[0];
        }
        
        const worksheet = workbook.Sheets[sheetName];
        const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: '' });
        
        // Check if worksheet has any data rows
        if (!jsonData || jsonData.length === 0) {
          setErrors([{ row: 0, errors: ['The worksheet contains no data rows. Make sure your file has data below the header row.'] }]);
          setPreview([]);
          return;
        }
        
        // Validate and transform the data
        const validatedUsers = [];
        const validationErrors = [];
        
        jsonData.forEach((row, index) => {
          const rowNum = index + 2; // +2 because row 1 is headers, and arrays are 0-indexed
          const rowErrors = [];
          
          // Map column names (handle both with and without asterisks)
          const name = row['Full Name*'] || row['Full Name'] || row['name'] || '';
          const username = row['Username*'] || row['Username'] || row['username'] || '';
          const password = row['Password*'] || row['Password'] || row['password'] || '';
          const role = (row['Role*'] || row['Role'] || row['role'] || 'employee').toLowerCase();
          const title = row['Job Title'] || row['title'] || '';
          const employeeNumber = row['Employee Number'] || row['employeeNumber'] || '';
          const locationName = row['Location'] || row['location'] || '';
          const managerName = row['Manager'] || row['manager'] || '';
          const earnCodeName = row['Earn Code'] || row['earnCode'] || '';
          
          // Skip empty rows
          if (!name && !username && !password) {
            return;
          }
          
          // Validate required fields
          if (!name.trim()) {
            rowErrors.push('Full Name is required');
          }
          if (!username.trim()) {
            rowErrors.push('Username is required');
          } else if (users.some(u => u.username.toLowerCase() === username.trim().toLowerCase())) {
            rowErrors.push(`Username "${username}" already exists`);
          } else if (validatedUsers.some(u => u.username.toLowerCase() === username.trim().toLowerCase())) {
            rowErrors.push(`Username "${username}" is duplicated in the import file`);
          }
          if (!password.trim()) {
            rowErrors.push('Password is required');
          }
          if (!['employee', 'manager', 'timekeeper', 'admin'].includes(role)) {
            rowErrors.push(`Invalid role "${role}". Must be: employee, manager, timekeeper, or admin`);
          }
          
          // Resolve location ID
          let locationId = null;
          if (locationName && role === 'employee') {
            const location = locations.find(l => l.name.toLowerCase() === locationName.trim().toLowerCase());
            if (location) {
              locationId = location.id;
            } else {
              rowErrors.push(`Location "${locationName}" not found`);
            }
          }
          
          // Resolve manager ID
          let managerId = null;
          if (managerName && role === 'employee') {
            const manager = managers.find(m => m.name.toLowerCase() === managerName.trim().toLowerCase());
            if (manager) {
              managerId = manager.id;
            } else {
              rowErrors.push(`Manager "${managerName}" not found`);
            }
          }
          
          // Resolve earn code ID
          let earnCodeId = null;
          if (earnCodeName) {
            const earnCode = activeEarnCodes.find(ec => 
              ec.code.toLowerCase() === earnCodeName.trim().toLowerCase() ||
              ec.name.toLowerCase() === earnCodeName.trim().toLowerCase()
            );
            if (earnCode) {
              earnCodeId = earnCode.id;
            } else {
              rowErrors.push(`Earn Code "${earnCodeName}" not found`);
            }
          }
          
          if (rowErrors.length > 0) {
            validationErrors.push({ row: rowNum, errors: rowErrors });
          } else {
            validatedUsers.push({
              name: name.trim(),
              username: username.trim(),
              password: password.trim(),
              role,
              title: role === 'employee' ? title.trim() : '',
              employeeNumber: role === 'employee' ? employeeNumber.trim() : '',
              locationId: role === 'employee' ? locationId : null,
              managerId: role === 'employee' ? managerId : null,
              earnCodeId
            });
          }
        });
        
        setPreview(validatedUsers);
        setErrors(validationErrors);
      } catch (error) {
        setErrors([{ row: 0, errors: ['Failed to parse Excel file: ' + error.message] }]);
        setPreview([]);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleImport = () => {
    if (preview.length > 0 && errors.length === 0) {
      setImporting(true);
      setTimeout(() => {
        onImport(preview);
        setImportedCount(preview.length);
        setImportComplete(true);
        setImporting(false);
      }, 500);
    }
  };

  const getRoleBadgeStyle = (role) => {
    const baseStyle = {
      padding: '2px 8px',
      borderRadius: '4px',
      fontSize: '11px',
      fontWeight: '600',
      textTransform: 'uppercase',
    };
    const roleColors = {
      admin: { background: 'rgba(244, 67, 54, 0.2)', color: '#ef5350' },
      manager: { background: 'rgba(33, 150, 243, 0.2)', color: '#42a5f5' },
      timekeeper: { background: 'rgba(156, 39, 176, 0.2)', color: '#ab47bc' },
      employee: { background: 'rgba(76, 175, 80, 0.2)', color: '#66bb6a' },
    };
    return { ...baseStyle, ...(roleColors[role] || roleColors.employee) };
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={{...styles.modal, maxWidth: '700px', maxHeight: '80vh', overflow: 'hidden', display: 'flex', flexDirection: 'column'}}>
        <h3 style={styles.modalTitle}>Import Users</h3>
        
        {importComplete ? (
          <div style={{ textAlign: 'center', padding: '40px 20px' }}>
            <div style={{ fontSize: '48px', marginBottom: '16px' }}>✅</div>
            <h4 style={{ color: '#4caf50', marginBottom: '8px' }}>Import Successful!</h4>
            <p style={{ color: 'rgba(255, 255, 255, 0.7)', marginBottom: '24px' }}>
              {importedCount} user{importedCount !== 1 ? 's' : ''} imported successfully.
            </p>
            <button onClick={onClose} style={styles.submitButton}>Done</button>
          </div>
        ) : (
          <>
            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Select Excel File</label>
              <input 
                type="file" 
                accept=".xlsx,.xls"
                onChange={handleFileChange}
                style={{...styles.input, padding: '10px'}}
              />
              <p style={styles.inputHint}>
                Upload an Excel file with columns: Full Name, Username, Password, Role, Job Title, Employee Number, Location, Manager, Earn Code
              </p>
            </div>

            {errors.length > 0 && (
              <div style={{ 
                background: 'rgba(244, 67, 54, 0.1)', 
                border: '1px solid rgba(244, 67, 54, 0.3)',
                borderRadius: '8px',
                padding: '12px',
                marginBottom: '16px',
                maxHeight: '150px',
                overflow: 'auto'
              }}>
                <h4 style={{ color: '#ef5350', margin: '0 0 8px 0', fontSize: '14px' }}>
                  ⚠️ Validation Errors ({errors.length})
                </h4>
                {errors.map((error, idx) => (
                  <div key={idx} style={{ fontSize: '12px', color: 'rgba(255, 255, 255, 0.8)', marginBottom: '4px' }}>
                    {error.row > 0 ? <strong>Row {error.row}:</strong> : null} {error.errors.join(', ')}
                  </div>
                ))}
              </div>
            )}

            {preview.length > 0 && (
              <div style={{ flex: 1, overflow: 'hidden', display: 'flex', flexDirection: 'column' }}>
                <h4 style={{ color: '#4caf50', margin: '0 0 12px 0', fontSize: '14px' }}>
                  ✓ Ready to Import: {preview.length} user{preview.length !== 1 ? 's' : ''}
                </h4>
                <div style={{ 
                  flex: 1,
                  overflow: 'auto',
                  background: 'rgba(0, 0, 0, 0.2)',
                  borderRadius: '8px',
                  padding: '8px'
                }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px' }}>
                    <thead>
                      <tr style={{ borderBottom: '1px solid rgba(255, 255, 255, 0.1)' }}>
                        <th style={{ textAlign: 'left', padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>Name</th>
                        <th style={{ textAlign: 'left', padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>Username</th>
                        <th style={{ textAlign: 'left', padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>Role</th>
                        <th style={{ textAlign: 'left', padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>Title</th>
                        <th style={{ textAlign: 'left', padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>Earn Code</th>
                      </tr>
                    </thead>
                    <tbody>
                      {preview.map((user, idx) => (
                        <tr key={idx} style={{ borderBottom: '1px solid rgba(255, 255, 255, 0.05)' }}>
                          <td style={{ padding: '8px', color: '#fff' }}>{user.name}</td>
                          <td style={{ padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>@{user.username}</td>
                          <td style={{ padding: '8px' }}>
                            <span style={getRoleBadgeStyle(user.role)}>{user.role}</span>
                          </td>
                          <td style={{ padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>{user.title || '-'}</td>
                          <td style={{ padding: '8px', color: 'rgba(255, 255, 255, 0.7)' }}>
                            {user.earnCodeId ? earnCodes.find(ec => ec.id === user.earnCodeId)?.code : '-'}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
            
            <div style={{...styles.modalActions, marginTop: '16px'}}>
              <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
              <button 
                onClick={handleImport} 
                style={{
                  ...styles.submitButton,
                  opacity: (preview.length === 0 || errors.length > 0 || importing) ? 0.5 : 1,
                  cursor: (preview.length === 0 || errors.length > 0 || importing) ? 'not-allowed' : 'pointer'
                }}
                disabled={preview.length === 0 || errors.length > 0 || importing}
              >
                {importing ? 'Importing...' : `Import ${preview.length} User${preview.length !== 1 ? 's' : ''}`}
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

// Edit User Modal
function EditUserModal({ user, locations, earnCodes, users, onSave, onClose }) {
  const [name, setName] = useState(user?.name || '');
  const [password, setPassword] = useState('');
  const [title, setTitle] = useState(user?.title || '');
  const [locationId, setLocationId] = useState(user?.locationId || '');
  const [managerId, setManagerId] = useState(user?.managerId || '');
  const [earnCodeId, setEarnCodeId] = useState(user?.earnCodeId || '');
  const [employeeNumber, setEmployeeNumber] = useState(user?.employeeNumber || '');

  const managers = users ? users.filter(u => u.role === 'manager' || u.role === 'admin') : [];
  const activeEarnCodes = earnCodes ? earnCodes.filter(ec => ec.active) : [];

  const handleSubmit = () => {
    if (!name.trim()) {
      alert('Name is required');
      return;
    }
    const updates = {
      name: name.trim(),
      title,
      locationId: locationId ? parseInt(locationId) : null,
      managerId: managerId ? parseInt(managerId) : null,
      earnCodeId: earnCodeId ? parseInt(earnCodeId) : null,
      employeeNumber: employeeNumber.trim()
    };
    if (password) {
      updates.password = password;
    }
    onSave(user.id, updates);
  };

  if (!user) return null;

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>Edit User</h3>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Full Name *</label>
          <input 
            type="text" 
            value={name} 
            onChange={(e) => setName(e.target.value)} 
            style={styles.input}
            placeholder="Employee name"
          />
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>New Password (leave blank to keep current)</label>
          <input 
            type="password" 
            value={password} 
            onChange={(e) => setPassword(e.target.value)} 
            style={styles.input}
            placeholder="••••••••"
          />
        </div>

        {user.role === 'employee' && (
          <>
            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Job Title</label>
              <input 
                type="text" 
                value={title} 
                onChange={(e) => setTitle(e.target.value)} 
                style={styles.input}
                placeholder="e.g. Sales Associate, Technician"
              />
            </div>

            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Employee Number</label>
              <input 
                type="text" 
                value={employeeNumber} 
                onChange={(e) => setEmployeeNumber(e.target.value)} 
                style={styles.input}
                placeholder="e.g. EMP001, 12345"
              />
              <p style={styles.inputHint}>Used for payroll exports only</p>
            </div>
            
            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Location</label>
              <select value={locationId} onChange={(e) => setLocationId(e.target.value)} style={styles.input}>
                <option value="">-- No Location --</option>
                {locations.map(loc => (
                  <option key={loc.id} value={loc.id}>{loc.name}</option>
                ))}
              </select>
            </div>

            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Assigned Manager</label>
              <select value={managerId} onChange={(e) => setManagerId(e.target.value)} style={styles.input}>
                <option value="">-- No Manager --</option>
                {managers.map(m => (
                  <option key={m.id} value={m.id}>{m.name} ({m.role})</option>
                ))}
              </select>
            </div>

            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Earn Code</label>
              <select value={earnCodeId} onChange={(e) => setEarnCodeId(e.target.value)} style={styles.input}>
                <option value="">-- Select Earn Code --</option>
                {activeEarnCodes.map(ec => (
                  <option key={ec.id} value={ec.id}>{ec.code} - {ec.name}</option>
                ))}
              </select>
              <p style={styles.inputHint}>Defines overtime rules and holiday eligibility</p>
            </div>
          </>
        )}
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
          <button onClick={handleSubmit} style={styles.submitButton}>Save Changes</button>
        </div>
      </div>
    </div>
  );
}

// Manage Locations Modal
function ManageLocationsModal({ locations, onAddLocation, onDeleteLocation, onClose }) {
  const [newName, setNewName] = useState('');
  const [newAddress, setNewAddress] = useState('');

  const handleAdd = () => {
    if (newName.trim()) {
      onAddLocation(newName.trim(), newAddress.trim());
      setNewName('');
      setNewAddress('');
    }
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modalWide}>
        <h3 style={styles.modalTitle}>Manage Locations</h3>
        
        <div style={styles.locationsList}>
          {locations.length === 0 ? (
            <p style={styles.emptyState}>No locations added yet</p>
          ) : (
            locations.map(loc => (
              <div key={loc.id} style={styles.locationRow}>
                <div style={styles.locationInfo}>
                  <span style={styles.locationName}>{loc.name}</span>
                  {loc.address && <span style={styles.locationAddress}>{loc.address}</span>}
                </div>
                <button onClick={() => onDeleteLocation(loc.id)} style={styles.deleteButton}>Delete</button>
              </div>
            ))
          )}
        </div>

        <div style={styles.addLocationForm}>
          <h4 style={styles.subTitle}>Add New Location</h4>
          <div style={styles.inputGroup}>
            <label style={styles.inputLabel}>Location Name *</label>
            <input 
              type="text" 
              value={newName} 
              onChange={(e) => setNewName(e.target.value)} 
              style={styles.input}
              placeholder="e.g. Main Office, Warehouse A"
            />
          </div>
          <div style={styles.inputGroup}>
            <label style={styles.inputLabel}>Address (optional)</label>
            <input 
              type="text" 
              value={newAddress} 
              onChange={(e) => setNewAddress(e.target.value)} 
              style={styles.input}
              placeholder="e.g. 123 Main St, City, State"
            />
          </div>
          <button onClick={handleAdd} style={styles.addButton}>+ Add Location</button>
        </div>
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.submitButton}>Done</button>
        </div>
      </div>
    </div>
  );
}

// Manage Earn Codes Modal
function ManageEarnCodesModal({ earnCodes, onAddEarnCode, onEditEarnCode, onDeleteEarnCode, onClose }) {
  const [showAddForm, setShowAddForm] = useState(false);
  const [editingId, setEditingId] = useState(null);
  const [formData, setFormData] = useState({
    code: '',
    name: '',
    overtimeRule: 'weekly',
    holidays: {
      newYears: true,
      memorialDay: true,
      july4th: true,
      thanksgiving: true,
      christmas: true
    },
    active: true
  });

  const holidayLabels = {
    newYears: "New Year's Day",
    memorialDay: "Memorial Day",
    july4th: "Independence Day (July 4th)",
    thanksgiving: "Thanksgiving",
    christmas: "Christmas Day"
  };

  const overtimeRuleLabels = {
    weekly: 'Weekly (OT after 40 hrs/week)',
    daily: 'Daily (OT after 8 hrs/day)',
    none: 'Exempt (No overtime)'
  };

  const resetForm = () => {
    setFormData({
      code: '',
      name: '',
      overtimeRule: 'weekly',
      holidays: {
        newYears: true,
        memorialDay: true,
        july4th: true,
        thanksgiving: true,
        christmas: true
      },
      active: true
    });
    setShowAddForm(false);
    setEditingId(null);
  };

  const handleAdd = () => {
    if (formData.code.trim() && formData.name.trim()) {
      onAddEarnCode({
        code: formData.code.trim().toUpperCase(),
        name: formData.name.trim(),
        overtimeRule: formData.overtimeRule,
        holidays: { ...formData.holidays },
        active: formData.active
      });
      resetForm();
    }
  };

  const handleEdit = (earnCode) => {
    setEditingId(earnCode.id);
    setFormData({
      code: earnCode.code,
      name: earnCode.name,
      overtimeRule: earnCode.overtimeRule || 'weekly',
      holidays: earnCode.holidays || {
        newYears: false,
        memorialDay: false,
        july4th: false,
        thanksgiving: false,
        christmas: false
      },
      active: earnCode.active
    });
    setShowAddForm(false);
  };

  const handleSaveEdit = () => {
    if (formData.code.trim() && formData.name.trim()) {
      onEditEarnCode(editingId, {
        code: formData.code.trim().toUpperCase(),
        name: formData.name.trim(),
        overtimeRule: formData.overtimeRule,
        holidays: { ...formData.holidays },
        active: formData.active
      });
      resetForm();
    }
  };

  const handleDelete = (id) => {
    if (confirm('Are you sure you want to delete this earn code? This may affect employees assigned to it.')) {
      onDeleteEarnCode(id);
    }
  };

  const toggleHoliday = (key) => {
    setFormData({
      ...formData,
      holidays: {
        ...formData.holidays,
        [key]: !formData.holidays[key]
      }
    });
  };

  const countEligibleHolidays = (holidays) => {
    if (!holidays) return 0;
    return Object.values(holidays).filter(Boolean).length;
  };

  const renderForm = (isEditing) => (
    <div style={styles.earnCodeEditForm}>
      <div style={styles.earnCodeFormRow}>
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Code *</label>
          <input 
            type="text" 
            value={formData.code}
            onChange={(e) => setFormData({...formData, code: e.target.value})}
            style={styles.input}
            placeholder="e.g. OFFICE, SHOP"
            maxLength={10}
          />
        </div>
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>Name *</label>
          <input 
            type="text" 
            value={formData.name}
            onChange={(e) => setFormData({...formData, name: e.target.value})}
            style={styles.input}
            placeholder="e.g. Office Staff"
          />
        </div>
      </div>
      
      <div style={styles.inputGroup}>
        <label style={styles.inputLabel}>Overtime Rule</label>
        <select 
          value={formData.overtimeRule}
          onChange={(e) => setFormData({...formData, overtimeRule: e.target.value})}
          style={styles.filterSelect}
        >
          <option value="weekly">Weekly - Overtime after 40 hours/week</option>
          <option value="daily">Daily - Overtime after 8 hours/day</option>
          <option value="none">Exempt - No overtime (Salary)</option>
        </select>
      </div>

      <div style={styles.inputGroup}>
        <label style={styles.inputLabel}>Holiday Eligibility</label>
        <div style={styles.holidayCheckboxGrid}>
          {Object.entries(holidayLabels).map(([key, label]) => (
            <label key={key} style={styles.holidayCheckboxLabel}>
              <input 
                type="checkbox" 
                checked={formData.holidays[key] || false}
                onChange={() => toggleHoliday(key)}
                style={styles.holidayCheckbox}
              />
              <span>{label}</span>
            </label>
          ))}
        </div>
      </div>

      <div style={styles.checkboxGroup}>
        <label style={styles.checkboxLabel}>
          <input 
            type="checkbox" 
            checked={formData.active}
            onChange={(e) => setFormData({...formData, active: e.target.checked})}
          />
          Active
        </label>
      </div>
      
      <div style={styles.earnCodeEditActions}>
        {isEditing ? (
          <>
            <button onClick={handleSaveEdit} style={styles.saveButton}>Save</button>
            <button onClick={resetForm} style={styles.cancelButtonSmall}>Cancel</button>
          </>
        ) : (
          <>
            <button onClick={handleAdd} style={styles.addButton}>+ Add Earn Code</button>
            <button onClick={resetForm} style={styles.cancelButton}>Cancel</button>
          </>
        )}
      </div>
    </div>
  );

  return (
    <div style={styles.modalOverlay}>
      <div style={{...styles.modalWide, maxWidth: '700px'}}>
        <h3 style={styles.modalTitle}>💰 Manage Earn Codes</h3>
        <p style={styles.modalSubtext}>Earn codes define overtime rules and holiday eligibility for employees</p>
        
        <div style={styles.earnCodesList}>
          {earnCodes.length === 0 ? (
            <p style={styles.emptyState}>No earn codes defined yet</p>
          ) : (
            earnCodes.map(ec => (
              <div key={ec.id} style={{...styles.earnCodeRow, ...(editingId === ec.id ? styles.earnCodeRowEditing : {})}}>
                {editingId === ec.id ? (
                  renderForm(true)
                ) : (
                  <>
                    <div style={styles.earnCodeInfo}>
                      <div style={styles.earnCodeHeader}>
                        <span style={styles.earnCodeCode}>{ec.code}</span>
                        <span style={styles.earnCodeName}>{ec.name}</span>
                        <span style={styles.earnCodeOvertimeBadge}>
                          {ec.overtimeRule === 'daily' ? '⏱️ Daily OT' : ec.overtimeRule === 'none' ? '💼 Exempt' : '📅 Weekly OT'}
                        </span>
                        <span style={styles.earnCodeHolidayCount}>
                          🎄 {countEligibleHolidays(ec.holidays)} holidays
                        </span>
                        {!ec.active && (
                          <span style={styles.earnCodeInactive}>Inactive</span>
                        )}
                      </div>
                    </div>
                    <div style={styles.earnCodeActions}>
                      <button onClick={() => handleEdit(ec)} style={styles.editButton}>Edit</button>
                      <button onClick={() => handleDelete(ec.id)} style={styles.deleteButton}>Delete</button>
                    </div>
                  </>
                )}
              </div>
            ))
          )}
        </div>

        {showAddForm ? (
          <div style={styles.addEarnCodeForm}>
            <h4 style={styles.subTitle}>Add New Earn Code</h4>
            {renderForm(false)}
          </div>
        ) : (
          <button onClick={() => { resetForm(); setShowAddForm(true); }} style={styles.addButton}>+ Add New Earn Code</button>
        )}
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.submitButton}>Done</button>
        </div>
      </div>
    </div>
  );
}

// PTO Modal
function PtoModal({ date, maxHours, onAdd, onClose }) {
  const [hours, setHours] = useState('');
  const [acknowledged, setAcknowledged] = useState(false);

  const handleHoursChange = (e) => {
    const val = e.target.value;
    if (val === '') {
      setHours('');
    } else {
      const num = parseFloat(val);
      if (!isNaN(num)) {
        setHours(Math.min(num, 8).toString());
      }
    }
  };

  const handleSubmit = () => {
    const numHours = parseFloat(hours);
    if (numHours > 0 && numHours <= maxHours && acknowledged) {
      onAdd(date, numHours);
    }
  };

  const isValid = hours !== '' && parseFloat(hours) > 0 && parseFloat(hours) <= maxHours && acknowledged;

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>Add PTO</h3>
        <p style={styles.ptoDateLabel}>
          Date: {new Date(date).toLocaleDateString('en-US', { weekday: 'long', month: 'long', day: 'numeric', year: 'numeric' })}
        </p>
        
        <div style={styles.ptoNotice}>
          <div style={styles.ptoNoticeIcon}>⚠️</div>
          <p style={styles.ptoNoticeText}>
            Please note that any PTO entered here will appear on your timecard; however, payment is contingent upon having sufficient PTO available. If you are unsure of your available PTO balance, please consult your supervisor. PTO Requests should still be made through the IVS Group HRHQ Platform.
          </p>
        </div>
        
        <div style={styles.inputGroup}>
          <label style={styles.inputLabel}>PTO Hours (max {maxHours.toFixed(2)} hrs)</label>
          <input 
            type="text" 
            value={hours} 
            onChange={handleHoursChange}
            placeholder="Enter hours (up to 8)"
            style={styles.input}
          />
        </div>
        
        <div style={styles.ptoAcknowledge}>
          <label style={styles.checkboxLabel}>
            <input 
              type="checkbox" 
              checked={acknowledged}
              onChange={(e) => setAcknowledged(e.target.checked)}
              style={styles.checkbox}
            />
            <span>I understand and acknowledge the above notice</span>
          </label>
        </div>
        
        <div style={styles.modalActions}>
          <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
          <button 
            onClick={handleSubmit} 
            style={{...styles.submitButton, ...(!isValid ? styles.buttonDisabled : {})}}
            disabled={!isValid}
          >
            Add PTO
          </button>
        </div>
      </div>
    </div>
  );
}

// Missed Punch Modal
function MissedPunchModal({ issue, mode, onSubmitNote, onResolve, onClose, users }) {
  const [note, setNote] = useState(issue?.employeeNote || '');
  const [punchType, setPunchType] = useState('out');
  const [hour, setHour] = useState('05');
  const [minute, setMinute] = useState('00');
  const [ampm, setAmpm] = useState('PM');

  const employee = users?.find(u => u.id === issue?.userId);
  const punches = issue?.punches || [];

  const handleSubmitNote = () => {
    if (note.trim()) {
      onSubmitNote(issue.date, note.trim());
    }
  };

  const handleResolve = () => {
    const punchTime = `${hour}:${minute} ${ampm}`;
    onResolve(issue.userId, issue.date, punchType, hour, minute, ampm);
  };

  return (
    <div style={styles.modalOverlay}>
      <div style={styles.modal}>
        <h3 style={styles.modalTitle}>
          {mode === 'employee' ? 'Incomplete Time Record' : 'Resolve Missed Punch'}
        </h3>
        
        <div style={styles.missedPunchInfo}>
          {mode === 'manager' && (
            <p style={styles.missedPunchEmployee}>Employee: <strong>{employee?.name}</strong></p>
          )}
          <p style={styles.missedPunchDate}>
            Date: <strong>{formatShortDate(new Date(issue.date))}</strong>
          </p>
          <p style={styles.missedPunchCount}>
            Recorded punches: <strong>{issue.punchCount}</strong> (should be even)
          </p>
        </div>

        <div style={styles.existingPunchesBox}>
          <p style={styles.existingPunchesLabel}>Existing punches for this day:</p>
          {punches.length > 0 ? (
            <div style={styles.existingPunchesList}>
              {punches.map((p, idx) => (
                <span key={idx} style={{...styles.punchBadgeMini, ...(p.type === 'in' ? styles.punchIn : styles.punchOut)}}>
                  {p.type.toUpperCase()} {new Date(p.timestamp).toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit', hour12: true })}
                </span>
              ))}
            </div>
          ) : (
            <p style={styles.noPunchesText}>No punches recorded</p>
          )}
        </div>

        {mode === 'employee' ? (
          <>
            <div style={styles.inputGroup}>
              <label style={styles.inputLabel}>Please explain what happened:</label>
              <textarea 
                value={note}
                onChange={(e) => setNote(e.target.value)}
                style={styles.textarea}
                placeholder="e.g., I forgot to clock out at 5pm, I left at my normal time."
                rows={4}
              />
            </div>
            
            <div style={styles.modalActions}>
              <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
              <button 
                onClick={handleSubmitNote} 
                style={{...styles.submitButton, ...(!note.trim() ? styles.buttonDisabled : {})}}
                disabled={!note.trim()}
              >
                Submit Note
              </button>
            </div>
          </>
        ) : (
          <>
            {issue.employeeNote && (
              <div style={styles.employeeNoteBox}>
                <p style={styles.employeeNoteLabel}>Employee's Note:</p>
                <p style={styles.employeeNoteText}>"{issue.employeeNote}"</p>
              </div>
            )}

            <div style={styles.resolvePunchForm}>
              <p style={styles.resolveFormLabel}>Add missing punch:</p>
              
              <div style={styles.resolveFormRow}>
                <div style={styles.inputGroup}>
                  <label style={styles.inputLabel}>Punch Type</label>
                  <select 
                    value={punchType} 
                    onChange={(e) => setPunchType(e.target.value)}
                    style={styles.input}
                  >
                    <option value="in">Clock In</option>
                    <option value="out">Clock Out</option>
                  </select>
                </div>
                
                <div style={styles.inputGroup}>
                  <label style={styles.inputLabel}>Time</label>
                  <div style={styles.timeInputRow}>
                    <input 
                      type="text"
                      value={hour}
                      onChange={(e) => {
                        const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                        if (val === '' || (parseInt(val) >= 1 && parseInt(val) <= 12)) {
                          setHour(val);
                        }
                      }}
                      placeholder="HH"
                      style={styles.timeInput}
                      maxLength={2}
                    />
                    <span style={styles.timeSeparator}>:</span>
                    <input 
                      type="text"
                      value={minute}
                      onChange={(e) => {
                        const val = e.target.value.replace(/\D/g, '').slice(0, 2);
                        if (val === '' || (parseInt(val) >= 0 && parseInt(val) <= 59)) {
                          setMinute(val.padStart(2, '0'));
                        }
                      }}
                      placeholder="MM"
                      style={styles.timeInput}
                      maxLength={2}
                    />
                    <select value={ampm} onChange={(e) => setAmpm(e.target.value)} style={styles.ampmSelect}>
                      <option value="AM">AM</option>
                      <option value="PM">PM</option>
                    </select>
                  </div>
                </div>
              </div>
            </div>
            
            <div style={styles.modalActions}>
              <button onClick={onClose} style={styles.cancelButton}>Cancel</button>
              <button onClick={handleResolve} style={styles.submitButton}>
                Add Punch & Resolve
              </button>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

// Styles
const styles = {
  container: {
    minHeight: '100vh',
    background: 'linear-gradient(135deg, #1a1a2e 0%, #16213e 50%, #0f3460 100%)',
    fontFamily: "'Segoe UI', -apple-system, BlinkMacSystemFont, sans-serif",
    color: '#e8e8e8',
    overflowX: 'hidden',
  },
  
  // Login styles
  loginContainer: {
    minHeight: '100vh',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    background: 'linear-gradient(135deg, #1a1a2e 0%, #16213e 50%, #0f3460 100%)',
    padding: '20px',
  },
  loginCard: {
    background: 'rgba(255, 255, 255, 0.05)',
    backdropFilter: 'blur(20px)',
    borderRadius: '24px',
    padding: '48px',
    width: '100%',
    maxWidth: '420px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    boxShadow: '0 25px 50px rgba(0, 0, 0, 0.4)',
  },
  loginHeader: {
    textAlign: 'center',
    marginBottom: '36px',
  },
  loginLogo: {
    width: '120px',
    height: 'auto',
    marginBottom: '16px',
  },
  loginTitle: {
    fontSize: '28px',
    fontWeight: '700',
    color: '#3b82f6',
    margin: '0 0 8px 0',
    letterSpacing: '-0.5px',
    fontFamily: "'Calibri', 'Segoe UI', sans-serif",
  },
  loginSubtitle: {
    fontSize: '22px',
    fontWeight: '600',
    color: '#fff',
    margin: 0,
    fontFamily: "'Calibri', 'Segoe UI', sans-serif",
  },
  loginForm: {
    display: 'flex',
    flexDirection: 'column',
    gap: '20px',
  },
  inputGroup: {
    display: 'flex',
    flexDirection: 'column',
    gap: '8px',
  },
  inputLabel: {
    fontSize: '13px',
    fontWeight: '600',
    fontFamily: 'Calibri, sans-serif',
    color: 'rgba(255, 255, 255, 0.7)',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  input: {
    padding: '12px 14px',
    fontSize: '14px',
    borderRadius: '8px',
    border: '1px solid rgba(255, 255, 255, 0.12)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    outline: 'none',
    transition: 'all 0.15s ease',
    colorScheme: 'dark',
  },
  selectOption: {
    background: '#0d0d1a',
    color: '#e0e0e0',
    padding: '8px',
  },
  errorText: {
    color: '#ff6b6b',
    fontSize: '14px',
    margin: 0,
    textAlign: 'center',
  },
  loginButton: {
    padding: '16px',
    fontSize: '16px',
    fontWeight: '600',
    borderRadius: '12px',
    border: 'none',
    background: 'linear-gradient(135deg, #3b82f6 0%, #1d4ed8 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.3s ease',
    marginTop: '8px',
  },
  demoCredentials: {
    marginTop: '32px',
    padding: '16px',
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
  },
  demoTitle: {
    fontSize: '12px',
    fontWeight: '600',
    color: 'rgba(255, 255, 255, 0.5)',
    margin: '0 0 8px 0',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  demoText: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.4)',
    margin: '4px 0',
    fontFamily: 'monospace',
  },

  // Header styles
  header: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    padding: '12px 16px',
    background: 'rgba(0, 0, 0, 0.2)',
    borderBottom: '1px solid rgba(255, 255, 255, 0.05)',
    flexWrap: 'wrap',
    gap: '12px',
  },
  headerLeft: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
  },
  headerLogo: {
    width: '40px',
    height: 'auto',
  },
  headerTitleGroup: {
    display: 'flex',
    flexDirection: 'column',
  },
  headerCompany: {
    fontSize: '14px',
    fontWeight: '700',
    color: '#3b82f6',
    letterSpacing: '0.5px',
    fontFamily: "'Calibri', 'Segoe UI', sans-serif",
  },
  headerTitle: {
    fontSize: '12px',
    fontWeight: '500',
    color: 'rgba(255, 255, 255, 0.7)',
    fontFamily: "'Calibri', 'Segoe UI', sans-serif",
  },
  nav: {
    display: 'flex',
    gap: '6px',
    flexWrap: 'wrap',
  },
  navButton: {
    padding: '8px 16px',
    fontSize: '13px',
    fontWeight: '500',
    borderRadius: '6px',
    border: 'none',
    background: 'transparent',
    color: 'rgba(255, 255, 255, 0.6)',
    cursor: 'pointer',
    transition: 'all 0.15s ease',
  },
  navButtonActive: {
    background: 'rgba(59, 130, 246, 0.15)',
    color: '#60a5fa',
  },
  headerRight: {
    display: 'flex',
    alignItems: 'center',
    gap: '16px',
  },
  userName: {
    fontSize: '14px',
    fontWeight: '600',
    color: '#fff',
  },
  userRole: {
    fontSize: '12px',
    padding: '4px 10px',
    background: 'rgba(59, 130, 246, 0.2)',
    color: '#3b82f6',
    borderRadius: '20px',
    textTransform: 'capitalize',
  },
  logoutButton: {
    padding: '8px 16px',
    fontSize: '13px',
    fontWeight: '500',
    borderRadius: '6px',
    border: '1px solid rgba(255, 255, 255, 0.2)',
    background: 'transparent',
    color: 'rgba(255, 255, 255, 0.7)',
    cursor: 'pointer',
  },

  // Main content
  main: {
    padding: '16px',
    maxWidth: '1200px',
    margin: '0 auto',
    boxSizing: 'border-box',
  },

  // Clock view styles
  clockContainer: {
    display: 'flex',
    justifyContent: 'center',
    alignItems: 'center',
    minHeight: '60vh',
    padding: '16px',
    boxSizing: 'border-box',
  },
  clockCard: {
    background: 'rgba(255, 255, 255, 0.05)',
    backdropFilter: 'blur(20px)',
    borderRadius: '32px',
    padding: '48px 24px',
    textAlign: 'center',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    boxShadow: '0 25px 50px rgba(0, 0, 0, 0.3)',
    width: '100%',
    maxWidth: '400px',
    boxSizing: 'border-box',
  },
  dateDisplay: {
    fontSize: 'clamp(14px, 4vw, 18px)',
    color: 'rgba(255, 255, 255, 0.6)',
    marginBottom: '8px',
  },
  timeDisplay: {
    fontSize: 'clamp(36px, 10vw, 64px)',
    fontWeight: '300',
    color: '#fff',
    fontFamily: "'SF Mono', 'Fira Code', monospace",
    letterSpacing: '2px',
    marginBottom: '24px',
    wordBreak: 'break-word',
  },
  statusBadge: (isClockedIn) => ({
    display: 'inline-block',
    padding: '8px 20px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '20px',
    background: isClockedIn ? 'rgba(76, 175, 80, 0.2)' : 'rgba(255, 152, 0, 0.2)',
    color: isClockedIn ? '#4caf50' : '#ff9800',
    marginBottom: '24px',
  }),
  lastPunch: {
    fontSize: 'clamp(12px, 3vw, 14px)',
    color: 'rgba(255, 255, 255, 0.5)',
    marginBottom: '32px',
    wordBreak: 'break-word',
  },
  clockInButton: {
    padding: '16px 40px',
    fontSize: '16px',
    fontWeight: '600',
    borderRadius: '16px',
    border: 'none',
    background: 'linear-gradient(135deg, #4caf50 0%, #2e7d32 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.3s ease',
    boxShadow: '0 8px 24px rgba(76, 175, 80, 0.4)',
    width: '100%',
    maxWidth: '280px',
  },
  clockOutButton: {
    padding: '16px 40px',
    fontSize: '16px',
    fontWeight: '600',
    borderRadius: '16px',
    border: 'none',
    background: 'linear-gradient(135deg, #f44336 0%, #c62828 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.3s ease',
    boxShadow: '0 8px 24px rgba(244, 67, 54, 0.4)',
    width: '100%',
    maxWidth: '280px',
  },

  // Timesheet styles
  timesheetContainer: {
    background: 'rgba(255, 255, 255, 0.05)',
    borderRadius: '16px',
    padding: '24px',
    border: '1px solid rgba(255, 255, 255, 0.08)',
  },
  timesheetHeader: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: '20px',
    flexWrap: 'wrap',
    gap: '12px',
  },
  timesheetTitle: {
    fontSize: '18px',
    fontWeight: '600',
    color: '#fff',
    margin: 0,
  },
  headerControls: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    flexWrap: 'wrap',
  },
  exportButtons: {
    display: 'flex',
    gap: '6px',
  },
  exportButton: {
    display: 'flex',
    alignItems: 'center',
    gap: '4px',
    padding: '8px 14px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '6px',
    border: 'none',
    background: 'linear-gradient(135deg, #e53935 0%, #c62828 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.2s ease',
  },
  exportButtonExcel: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    padding: '10px 16px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '8px',
    border: 'none',
    background: 'linear-gradient(135deg, #43a047 0%, #2e7d32 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.2s ease',
  },
  exportIcon: {
    fontSize: '14px',
  },
  employeeSelect: {
    padding: '8px 14px',
    fontSize: '13px',
    borderRadius: '6px',
    border: '1px solid rgba(255, 255, 255, 0.12)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    cursor: 'pointer',
  },
  weekSelector: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: '12px',
    marginBottom: '20px',
  },
  weekNavButton: {
    padding: '6px 14px',
    fontSize: '13px',
    borderRadius: '6px',
    border: '1px solid rgba(255, 255, 255, 0.12)',
    background: 'transparent',
    color: 'rgba(255, 255, 255, 0.7)',
    cursor: 'pointer',
    transition: 'all 0.15s ease',
  },
  todayButton: {
    padding: '6px 14px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '6px',
    border: 'none',
    background: 'rgba(59, 130, 246, 0.2)',
    color: '#60a5fa',
    cursor: 'pointer',
    transition: 'all 0.15s ease',
  },
  weekLabel: {
    fontSize: '14px',
    fontWeight: '600',
    color: '#fff',
    minWidth: '180px',
    textAlign: 'center',
  },
  weekLabelSmall: {
    fontSize: '13px',
    fontWeight: '500',
    color: '#fff',
    minWidth: '150px',
    textAlign: 'center',
  },
  timesheetTable: {
    borderRadius: '12px',
    overflow: 'hidden',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    background: 'rgba(0, 0, 0, 0.2)',
  },
  tableHeader: {
    display: 'grid',
    gridTemplateColumns: '70px 120px 1fr 70px 70px 60px 80px 80px',
    background: 'rgba(0, 0, 0, 0.4)',
    padding: '14px 16px',
    gap: '8px',
  },
  tableHeaderCell: {
    fontSize: '11px',
    fontWeight: '700',
    color: 'rgba(255, 255, 255, 0.6)',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  tableRow: {
    display: 'grid',
    gridTemplateColumns: '70px 120px 1fr 70px 70px 60px 80px 80px',
    padding: '12px 16px',
    gap: '8px',
    borderBottom: '1px solid rgba(255, 255, 255, 0.05)',
    alignItems: 'center',
    transition: 'background 0.15s ease',
  },
  weekendRow: {
    background: 'rgba(255, 152, 0, 0.05)',
  },
  tableCell: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.85)',
  },
  tableCellPunches: {
    display: 'flex',
    flexWrap: 'wrap',
    gap: '4px',
  },
  punchBadge: {
    fontSize: '10px',
    padding: '3px 6px',
    borderRadius: '4px',
    fontWeight: '600',
    cursor: 'pointer',
    whiteSpace: 'nowrap',
  },
  punchIn: {
    background: 'rgba(76, 175, 80, 0.2)',
    color: '#66bb6a',
  },
  punchOut: {
    background: 'rgba(244, 67, 54, 0.2)',
    color: '#ef5350',
  },
  overtimeText: {
    color: '#ffb74d',
    fontWeight: '600',
  },
  tableTotals: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '16px 20px',
    background: 'rgba(0, 0, 0, 0.3)',
    flexWrap: 'wrap',
    gap: '12px',
  },
  totalLabel: {
    fontSize: '14px',
    fontWeight: '600',
    color: '#fff',
  },
  totalValue: {
    display: 'flex',
    gap: '20px',
    flexWrap: 'wrap',
  },
  totalItem: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.8)',
  },

  // Manage views styles
  manageContainer: {
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '16px',
    padding: '24px',
    border: '1px solid rgba(255, 255, 255, 0.08)',
  },
  manageHeader: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: '24px',
    flexWrap: 'wrap',
    gap: '16px',
  },
  manageTitle: {
    fontSize: '20px',
    fontWeight: '600',
    color: '#fff',
    margin: 0,
  },
  addButton: {
    padding: '10px 20px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '8px',
    border: 'none',
    background: 'linear-gradient(135deg, #3b82f6 0%, #2563eb 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.2s ease',
  },
  filterBar: {
    display: 'flex',
    gap: '16px',
    marginBottom: '24px',
    flexWrap: 'wrap',
    alignItems: 'center',
  },
  filterSelect: {
    padding: '10px 16px',
    fontSize: '14px',
    borderRadius: '8px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    cursor: 'pointer',
    minWidth: '180px',
  },
  punchList: {
    display: 'flex',
    flexDirection: 'column',
    gap: '8px',
  },
  punchRow: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '16px 20px',
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
  },
  punchInfo: {
    display: 'flex',
    alignItems: 'center',
    gap: '16px',
    flexWrap: 'wrap',
  },
  punchUserName: {
    fontSize: '15px',
    fontWeight: '600',
    color: '#fff',
    minWidth: '140px',
  },
  punchTypeBadge: {
    fontSize: '12px',
    padding: '4px 12px',
    borderRadius: '4px',
    fontWeight: '600',
  },
  punchDateTime: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.6)',
  },
  punchActions: {
    display: 'flex',
    gap: '8px',
  },
  editButton: {
    padding: '6px 14px',
    fontSize: '12px',
    borderRadius: '6px',
    border: '1px solid rgba(59, 130, 246, 0.25)',
    background: 'rgba(59, 130, 246, 0.1)',
    color: '#60a5fa',
    cursor: 'pointer',
    transition: 'all 0.15s ease',
  },
  deleteButton: {
    padding: '6px 14px',
    fontSize: '12px',
    borderRadius: '6px',
    border: '1px solid rgba(244, 67, 54, 0.25)',
    background: 'rgba(244, 67, 54, 0.1)',
    color: '#ef5350',
    cursor: 'pointer',
    transition: 'all 0.15s ease',
  },
  emptyState: {
    textAlign: 'center',
    padding: '48px',
    color: 'rgba(255, 255, 255, 0.4)',
    fontSize: '14px',
  },

  // User list styles
  userList: {
    display: 'flex',
    flexDirection: 'column',
    gap: '6px',
  },
  userRow: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '14px 18px',
    background: 'rgba(255, 255, 255, 0.02)',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
    transition: 'all 0.15s ease',
  },
  userInfo: {
    display: 'flex',
    alignItems: 'center',
    gap: '14px',
    flexWrap: 'wrap',
  },
  userNameLarge: {
    fontSize: '14px',
    fontWeight: '600',
    color: '#fff',
    minWidth: '140px',
  },
  userUsername: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
    fontFamily: 'monospace',
  },
  roleBadge: {
    fontSize: '11px',
    padding: '4px 10px',
    borderRadius: '12px',
    fontWeight: '600',
    textTransform: 'capitalize',
  },
  role_admin: {
    background: 'rgba(156, 39, 176, 0.15)',
    color: '#ce93d8',
  },
  role_manager: {
    background: 'rgba(33, 150, 243, 0.15)',
    color: '#64b5f6',
  },
  role_timekeeper: {
    background: 'rgba(255, 152, 0, 0.15)',
    color: '#ffb74d',
  },
  role_employee: {
    background: 'rgba(76, 175, 80, 0.15)',
    color: '#81c784',
  },

  // Modal styles
  modalOverlay: {
    position: 'fixed',
    top: 0,
    left: 0,
    right: 0,
    bottom: 0,
    background: 'rgba(0, 0, 0, 0.75)',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    padding: '20px',
    zIndex: 1000,
    backdropFilter: 'blur(4px)',
  },
  modal: {
    background: 'linear-gradient(180deg, #1e1e32 0%, #1a1a2e 100%)',
    borderRadius: '16px',
    padding: '28px',
    width: '100%',
    maxWidth: '420px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    boxShadow: '0 25px 60px rgba(0, 0, 0, 0.5)',
  },
  modalTitle: {
    fontSize: '18px',
    fontWeight: '600',
    color: '#fff',
    margin: '0 0 20px 0',
  },
  punchDetail: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    marginBottom: '16px',
    fontSize: '14px',
    color: '#fff',
  },
  modalActions: {
    display: 'flex',
    gap: '10px',
    marginTop: '24px',
    justifyContent: 'flex-end',
  },
  cancelButton: {
    padding: '10px 20px',
    fontSize: '13px',
    fontWeight: '500',
    borderRadius: '8px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: 'transparent',
    color: 'rgba(255, 255, 255, 0.7)',
    cursor: 'pointer',
    transition: 'all 0.2s ease',
  },
  submitButton: {
    padding: '10px 20px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '8px',
    border: 'none',
    background: 'linear-gradient(135deg, #3b82f6 0%, #2563eb 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.2s ease',
  },

  // Schedule styles
  scheduleControls: {
    marginBottom: '24px',
  },
  scheduleGrid: {
    borderRadius: '16px',
    overflow: 'hidden',
    border: '1px solid rgba(255, 255, 255, 0.1)',
  },
  scheduleHeader: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr 1fr 1fr',
    background: 'rgba(0, 0, 0, 0.3)',
    padding: '16px',
    gap: '8px',
  },
  scheduleHeaderCell: {
    fontSize: '12px',
    fontWeight: '600',
    color: 'rgba(255, 255, 255, 0.5)',
    textTransform: 'uppercase',
    letterSpacing: '0.5px',
  },
  scheduleRow: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr 1fr 1fr',
    padding: '16px',
    gap: '8px',
    borderBottom: '1px solid rgba(255, 255, 255, 0.05)',
    alignItems: 'center',
  },
  scheduleCell: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
  },
  scheduleCellActions: {
    display: 'flex',
    gap: '8px',
    flexWrap: 'wrap',
  },
  timeInput: {
    padding: '8px 12px',
    fontSize: '14px',
    borderRadius: '6px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    width: '100%',
    maxWidth: '140px',
    boxSizing: 'border-box',
    colorScheme: 'dark',
  },
  noSchedule: {
    color: 'rgba(255, 255, 255, 0.3)',
  },
  saveButton: {
    padding: '6px 12px',
    fontSize: '12px',
    borderRadius: '6px',
    border: 'none',
    background: 'linear-gradient(135deg, #4caf50 0%, #2e7d32 100%)',
    color: '#fff',
    cursor: 'pointer',
  },
  cancelButtonSmall: {
    padding: '6px 12px',
    fontSize: '12px',
    borderRadius: '6px',
    border: '1px solid rgba(255, 255, 255, 0.2)',
    background: 'transparent',
    color: 'rgba(255, 255, 255, 0.7)',
    cursor: 'pointer',
  },

  // Late note modal styles
  lateMessage: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.7)',
    marginBottom: '20px',
  },
  textArea: {
    padding: '14px 16px',
    fontSize: '14px',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: 'rgba(255, 255, 255, 0.05)',
    color: '#fff',
    outline: 'none',
    width: '100%',
    boxSizing: 'border-box',
    resize: 'vertical',
    fontFamily: 'inherit',
  },
  lateNoteBadge: {
    fontSize: '12px',
    padding: '4px 8px',
    background: 'rgba(255, 152, 0, 0.2)',
    color: '#ff9800',
    borderRadius: '4px',
    marginLeft: '8px',
  },

  // Approval styles
  approvalBanner: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    padding: '16px 20px',
    background: 'rgba(76, 175, 80, 0.15)',
    borderRadius: '12px',
    marginBottom: '16px',
    border: '1px solid rgba(76, 175, 80, 0.3)',
    flexWrap: 'wrap',
    gap: '12px',
  },
  approvalText: {
    color: '#4caf50',
    fontSize: '14px',
    fontWeight: '600',
  },
  revokeButton: {
    padding: '8px 16px',
    fontSize: '13px',
    fontWeight: '500',
    borderRadius: '6px',
    border: '1px solid rgba(244, 67, 54, 0.3)',
    background: 'rgba(244, 67, 54, 0.1)',
    color: '#f44336',
    cursor: 'pointer',
  },
  pendingBanner: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    padding: '16px 20px',
    background: 'rgba(255, 152, 0, 0.1)',
    borderRadius: '12px',
    marginBottom: '16px',
    border: '1px solid rgba(255, 152, 0, 0.3)',
    flexWrap: 'wrap',
    gap: '12px',
  },
  pendingText: {
    color: '#ff9800',
    fontSize: '14px',
    fontWeight: '500',
  },
  approveButton: {
    padding: '10px 20px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '8px',
    border: 'none',
    background: 'linear-gradient(135deg, #4caf50 0%, #2e7d32 100%)',
    color: '#fff',
    cursor: 'pointer',
  },

  // Bulk export styles
  bulkExportBar: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    padding: '16px 20px',
    background: 'rgba(59, 130, 246, 0.1)',
    borderRadius: '12px',
    marginBottom: '16px',
    border: '1px solid rgba(59, 130, 246, 0.2)',
    flexWrap: 'wrap',
  },
  bulkExportLabel: {
    fontSize: '14px',
    fontWeight: '500',
    color: 'rgba(255, 255, 255, 0.7)',
  },
  bulkExportButton: {
    padding: '8px 16px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '6px',
    border: 'none',
    background: 'linear-gradient(135deg, #e53935 0%, #c62828 100%)',
    color: '#fff',
    cursor: 'pointer',
  },
  bulkExportButtonExcel: {
    padding: '8px 16px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '6px',
    border: 'none',
    background: 'linear-gradient(135deg, #43a047 0%, #2e7d32 100%)',
    color: '#fff',
    cursor: 'pointer',
  },

  // User management styles
  headerButtons: {
    display: 'flex',
    gap: '12px',
    flexWrap: 'wrap',
  },
  secondaryButton: {
    padding: '12px 24px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '10px',
    border: '1px solid rgba(59, 130, 246, 0.3)',
    background: 'rgba(59, 130, 246, 0.1)',
    color: '#3b82f6',
    cursor: 'pointer',
  },
  templateButton: {
    padding: '12px 24px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '10px',
    border: '1px solid rgba(156, 39, 176, 0.3)',
    background: 'rgba(156, 39, 176, 0.1)',
    color: '#ab47bc',
    cursor: 'pointer',
  },
  importButton: {
    padding: '12px 24px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '10px',
    border: '1px solid rgba(76, 175, 80, 0.3)',
    background: 'rgba(76, 175, 80, 0.1)',
    color: '#66bb6a',
    cursor: 'pointer',
  },
  userRowExpanded: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '20px 24px',
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
    marginBottom: '8px',
    flexWrap: 'wrap',
    gap: '12px',
  },
  userInfoExpanded: {
    display: 'flex',
    flexDirection: 'column',
    gap: '8px',
  },
  userMainInfo: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    flexWrap: 'wrap',
  },
  userDetails: {
    display: 'flex',
    gap: '16px',
    flexWrap: 'wrap',
  },
  userTitle: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.6)',
  },
  userLocation: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  userManager: {
    fontSize: '13px',
    color: 'rgba(59, 130, 246, 0.8)',
  },
  userActions: {
    display: 'flex',
    gap: '8px',
  },

  // Modal wide variant
  modalWide: {
    background: '#1a1a2e',
    borderRadius: '20px',
    padding: '32px',
    width: '100%',
    maxWidth: '560px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    boxShadow: '0 25px 50px rgba(0, 0, 0, 0.5)',
    maxHeight: '80vh',
    overflowY: 'auto',
  },
  subTitle: {
    fontSize: '16px',
    fontWeight: '600',
    color: '#fff',
    margin: '24px 0 16px 0',
  },
  locationsList: {
    marginBottom: '16px',
  },
  locationRow: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '12px 16px',
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '8px',
    marginBottom: '8px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
  },
  locationInfo: {
    display: 'flex',
    flexDirection: 'column',
    gap: '4px',
  },
  locationName: {
    fontSize: '14px',
    fontWeight: '600',
    color: '#fff',
  },
  locationAddress: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  addLocationForm: {
    borderTop: '1px solid rgba(255, 255, 255, 0.1)',
    paddingTop: '16px',
  },

  // Earn Code styles
  earnCodesList: {
    marginBottom: '16px',
    maxHeight: '350px',
    overflowY: 'auto',
  },
  earnCodeRow: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    padding: '12px 16px',
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '8px',
    marginBottom: '8px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
  },
  earnCodeRowEditing: {
    background: 'rgba(59, 130, 246, 0.1)',
    border: '1px solid rgba(59, 130, 246, 0.3)',
    flexDirection: 'column',
    alignItems: 'stretch',
  },
  earnCodeInfo: {
    display: 'flex',
    flexDirection: 'column',
    gap: '4px',
  },
  earnCodeHeader: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    flexWrap: 'wrap',
  },
  earnCodeCode: {
    fontSize: '14px',
    fontWeight: '700',
    color: '#60a5fa',
    background: 'rgba(59, 130, 246, 0.15)',
    padding: '2px 8px',
    borderRadius: '4px',
  },
  earnCodeName: {
    fontSize: '14px',
    fontWeight: '600',
    color: '#fff',
  },
  earnCodeTypeBadge: {
    fontSize: '11px',
    fontWeight: '500',
    padding: '2px 8px',
    borderRadius: '4px',
    textTransform: 'uppercase',
  },
  earnCodeTypeHourly: {
    background: 'rgba(76, 175, 80, 0.15)',
    color: '#4caf50',
  },
  earnCodeTypeSalary: {
    background: 'rgba(156, 39, 176, 0.15)',
    color: '#ce93d8',
  },
  earnCodeMultiplier: {
    fontSize: '12px',
    fontWeight: '600',
    color: '#ffa726',
    background: 'rgba(255, 167, 38, 0.15)',
    padding: '2px 6px',
    borderRadius: '4px',
  },
  earnCodeInactive: {
    fontSize: '11px',
    fontWeight: '500',
    color: '#ef5350',
    background: 'rgba(239, 83, 80, 0.15)',
    padding: '2px 8px',
    borderRadius: '4px',
  },
  earnCodeDescription: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  earnCodeActions: {
    display: 'flex',
    gap: '8px',
  },
  earnCodeEditForm: {
    display: 'flex',
    flexDirection: 'column',
    gap: '12px',
    width: '100%',
  },
  earnCodeFormGrid: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr 1fr 1fr',
    gap: '12px',
  },
  earnCodeFormRow: {
    display: 'grid',
    gridTemplateColumns: '1fr 2fr',
    gap: '12px',
  },
  earnCodeEditActions: {
    display: 'flex',
    gap: '8px',
    justifyContent: 'flex-end',
  },
  earnCodeOvertimeBadge: {
    fontSize: '11px',
    fontWeight: '500',
    color: '#ffa726',
    background: 'rgba(255, 167, 38, 0.15)',
    padding: '2px 8px',
    borderRadius: '4px',
  },
  earnCodeHolidayCount: {
    fontSize: '11px',
    fontWeight: '500',
    color: '#4caf50',
    background: 'rgba(76, 175, 80, 0.15)',
    padding: '2px 8px',
    borderRadius: '4px',
  },
  holidayCheckboxGrid: {
    display: 'grid',
    gridTemplateColumns: '1fr 1fr',
    gap: '8px',
    padding: '12px',
    background: 'rgba(0, 0, 0, 0.2)',
    borderRadius: '8px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
  },
  holidayCheckboxLabel: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.8)',
    cursor: 'pointer',
  },
  holidayCheckbox: {
    width: '16px',
    height: '16px',
    cursor: 'pointer',
  },
  addEarnCodeForm: {
    borderTop: '1px solid rgba(255, 255, 255, 0.1)',
    paddingTop: '16px',
    marginBottom: '16px',
  },
  addFormActions: {
    display: 'flex',
    gap: '12px',
    marginTop: '12px',
  },
  modalSubtext: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.5)',
    marginTop: '-8px',
    marginBottom: '16px',
  },
  userEarnCode: {
    fontSize: '12px',
    color: '#60a5fa',
    display: 'flex',
    alignItems: 'center',
    gap: '4px',
  },
  inputHint: {
    fontSize: '11px',
    color: 'rgba(255, 255, 255, 0.4)',
    marginTop: '4px',
  },

  // Notification styles
  notificationsContainer: {
    marginBottom: '20px',
    display: 'flex',
    flexDirection: 'column',
    gap: '12px',
  },
  notificationCard: {
    display: 'flex',
    alignItems: 'center',
    gap: '16px',
    padding: '16px 20px',
    background: 'linear-gradient(135deg, rgba(76, 175, 80, 0.15) 0%, rgba(76, 175, 80, 0.05) 100%)',
    borderRadius: '12px',
    border: '1px solid rgba(76, 175, 80, 0.3)',
  },
  notificationIcon: {
    width: '40px',
    height: '40px',
    borderRadius: '50%',
    background: 'rgba(76, 175, 80, 0.2)',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    fontSize: '18px',
    color: '#4caf50',
    flexShrink: 0,
  },
  notificationContent: {
    flex: 1,
  },
  notificationMessage: {
    margin: '0 0 4px 0',
    fontSize: '14px',
    color: '#fff',
    lineHeight: '1.4',
  },
  notificationTime: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  notificationDismiss: {
    width: '32px',
    height: '32px',
    borderRadius: '50%',
    border: 'none',
    background: 'rgba(255, 255, 255, 0.1)',
    color: 'rgba(255, 255, 255, 0.6)',
    fontSize: '14px',
    cursor: 'pointer',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    flexShrink: 0,
  },

  // PTO styles
  tableCellPto: {
    flex: 1,
    padding: '8px 6px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
  },
  addPtoButton: {
    padding: '4px 8px',
    fontSize: '10px',
    fontWeight: '600',
    borderRadius: '4px',
    border: '1px solid rgba(156, 39, 176, 0.3)',
    background: 'rgba(156, 39, 176, 0.1)',
    color: '#ce93d8',
    cursor: 'pointer',
    whiteSpace: 'nowrap',
    transition: 'all 0.15s ease',
  },
  ptoBadge: {
    padding: '3px 8px',
    fontSize: '11px',
    fontWeight: '600',
    borderRadius: '4px',
    background: 'rgba(156, 39, 176, 0.2)',
    color: '#ce93d8',
  },
  ptoDisplay: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
  },
  ptoDeleteButton: {
    width: '18px',
    height: '18px',
    borderRadius: '50%',
    border: 'none',
    background: 'rgba(244, 67, 54, 0.2)',
    color: '#ef5350',
    fontSize: '9px',
    cursor: 'pointer',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    transition: 'all 0.15s ease',
  },
  noPto: {
    color: 'rgba(255, 255, 255, 0.3)',
  },
  totalItemPto: {
    color: '#ce93d8',
    fontWeight: '600',
  },
  ptoDateLabel: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.7)',
    marginBottom: '16px',
  },
  ptoNotice: {
    display: 'flex',
    gap: '12px',
    padding: '16px',
    background: 'rgba(255, 152, 0, 0.1)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 152, 0, 0.3)',
    marginBottom: '20px',
  },
  ptoNoticeIcon: {
    fontSize: '24px',
    flexShrink: 0,
  },
  ptoNoticeText: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.8)',
    lineHeight: '1.5',
    margin: 0,
  },
  ptoAcknowledge: {
    marginBottom: '20px',
  },
  checkboxLabel: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
    cursor: 'pointer',
  },
  checkbox: {
    width: '18px',
    height: '18px',
    cursor: 'pointer',
  },
  buttonDisabled: {
    opacity: 0.5,
    cursor: 'not-allowed',
  },

  // Holiday styles
  holidayRow: {
    background: 'linear-gradient(90deg, rgba(239, 83, 80, 0.08) 0%, rgba(239, 83, 80, 0.03) 50%, transparent 100%)',
    borderLeft: '3px solid #ef5350',
  },
  tableCellDate: {
    flex: 1,
    padding: '8px 6px',
    display: 'flex',
    flexDirection: 'column',
    gap: '2px',
  },
  holidayIndicator: {
    fontSize: '10px',
    color: '#ef5350',
    fontWeight: '600',
  },
  tableCellHoliday: {
    flex: 1,
    padding: '8px 6px',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
  },
  holidayHoursBadge: {
    padding: '3px 8px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '6px',
    background: 'rgba(244, 67, 54, 0.2)',
    color: '#ef5350',
  },
  holidayDisplay: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    gap: '4px',
  },
  holidayBadge: {
    padding: '4px 10px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '6px',
    background: 'rgba(244, 67, 54, 0.2)',
    color: '#ef5350',
  },
  holidayName: {
    fontSize: '10px',
    color: '#ef5350',
    textAlign: 'center',
  },
  holidayNameOnly: {
    fontSize: '11px',
    color: 'rgba(244, 67, 54, 0.7)',
    fontStyle: 'italic',
  },
  totalItemHoliday: {
    color: '#ef5350',
    fontWeight: '600',
  },
  checkboxGroup: {
    marginBottom: '16px',
  },
  checkboxHint: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
    margin: '6px 0 0 28px',
  },
  holidayEligibleBadge: {
    padding: '4px 10px',
    fontSize: '11px',
    fontWeight: '500',
    borderRadius: '6px',
    background: 'rgba(244, 67, 54, 0.15)',
    color: '#ef5350',
    marginLeft: '8px',
  },
  addPunchButton: {
    padding: '10px 20px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '10px',
    border: 'none',
    background: 'linear-gradient(135deg, #3b82f6 0%, #1d4ed8 100%)',
    color: '#fff',
    cursor: 'pointer',
  },
  punchBadgeContainer: {
    display: 'inline-flex',
    alignItems: 'center',
    gap: '4px',
    marginRight: '8px',
    marginBottom: '4px',
  },
  punchClickable: {
    cursor: 'pointer',
  },
  punchDeleteButton: {
    width: '18px',
    height: '18px',
    borderRadius: '50%',
    border: 'none',
    background: 'rgba(244, 67, 54, 0.3)',
    color: '#f44336',
    fontSize: '10px',
    cursor: 'pointer',
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    padding: 0,
  },

  // Navigation badges
  navBadge: {
    marginLeft: '6px',
    padding: '2px 8px',
    fontSize: '11px',
    fontWeight: '700',
    borderRadius: '10px',
    background: '#f44336',
    color: '#fff',
  },
  navBadgeGreen: {
    marginLeft: '6px',
    padding: '2px 8px',
    fontSize: '11px',
    fontWeight: '700',
    borderRadius: '10px',
    background: '#4caf50',
    color: '#fff',
  },

  // Notification processed style
  notificationProcessed: {
    background: 'linear-gradient(135deg, rgba(156, 39, 176, 0.15) 0%, rgba(156, 39, 176, 0.05) 100%)',
    border: '1px solid rgba(156, 39, 176, 0.3)',
  },

  // Approvals view styles
  pendingCountBadge: {
    padding: '5px 12px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '16px',
    background: 'rgba(255, 152, 0, 0.2)',
    color: '#ffb74d',
  },
  emptyStateBox: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    padding: '48px 20px',
    background: 'rgba(255, 255, 255, 0.02)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
  },
  emptyStateIcon: {
    fontSize: '40px',
    marginBottom: '12px',
  },
  emptyStateText: {
    fontSize: '15px',
    fontWeight: '600',
    color: '#fff',
    margin: 0,
  },
  emptyStateSubtext: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.5)',
    marginTop: '6px',
  },
  approvalList: {
    display: 'flex',
    flexDirection: 'column',
    gap: '12px',
  },
  approvalCard: {
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.06)',
    padding: '18px',
  },
  approvalHeader: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'flex-start',
    marginBottom: '12px',
    flexWrap: 'wrap',
    gap: '10px',
  },
  approvalEmployee: {
    display: 'flex',
    flexDirection: 'column',
    gap: '2px',
  },
  approvalName: {
    fontSize: '15px',
    fontWeight: '600',
    color: '#fff',
  },
  approvalManager: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  approvalTitle: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.6)',
    fontStyle: 'italic',
  },
  approvalWeek: {
    fontSize: '14px',
    fontWeight: '500',
    color: '#3b82f6',
    padding: '6px 12px',
    background: 'rgba(59, 130, 246, 0.1)',
    borderRadius: '8px',
  },
  approvalDetails: {
    display: 'flex',
    flexWrap: 'wrap',
    gap: '16px',
    marginBottom: '20px',
    padding: '16px',
    background: 'rgba(0, 0, 0, 0.2)',
    borderRadius: '10px',
  },
  approvalHours: {
    display: 'flex',
    flexDirection: 'column',
    gap: '2px',
  },
  hoursLabel: {
    fontSize: '10px',
    color: 'rgba(255, 255, 255, 0.5)',
    textTransform: 'uppercase',
    letterSpacing: '0.3px',
  },
  hoursValue: {
    fontSize: '16px',
    fontWeight: '700',
    color: '#fff',
  },
  ptoHighlight: {
    color: '#ce93d8',
  },
  holidayHighlight: {
    color: '#ef5350',
  },
  approvalActions: {
    display: 'flex',
    justifyContent: 'flex-end',
  },
  approveButtonLarge: {
    padding: '10px 20px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '8px',
    border: 'none',
    background: 'linear-gradient(135deg, #43a047 0%, #2e7d32 100%)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.15s ease',
  },

  // New approval section styles
  approvalsHeader: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    marginBottom: '20px',
    flexWrap: 'wrap',
    gap: '12px',
  },
  approvalSection: {
    marginBottom: '24px',
  },
  approvalSectionHeader: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    marginBottom: '12px',
  },
  approvalSectionTitle: {
    fontSize: '16px',
    fontWeight: '600',
    color: '#fff',
    margin: 0,
  },
  approvedCountBadge: {
    padding: '5px 12px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '16px',
    background: 'rgba(76, 175, 80, 0.2)',
    color: '#66bb6a',
  },
  emptyStateBoxSmall: {
    padding: '20px',
    background: 'rgba(255, 255, 255, 0.02)',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
    textAlign: 'center',
  },
  emptyStateTextSmall: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.5)',
    margin: 0,
  },
  approvalHoursGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(5, 1fr)',
    gap: '12px',
  },
  approvalHoursItem: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    gap: '2px',
  },
  approvedListScrollable: {
    maxHeight: '350px',
    overflowY: 'auto',
    display: 'flex',
    flexDirection: 'column',
    gap: '6px',
  },
  approvedCard: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    padding: '12px 16px',
    background: 'rgba(76, 175, 80, 0.04)',
    borderRadius: '10px',
    border: '1px solid rgba(76, 175, 80, 0.12)',
  },
  approvedInfo: {
    flex: 1,
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    flexWrap: 'wrap',
  },
  approvedName: {
    fontSize: '13px',
    fontWeight: '600',
    color: '#fff',
  },
  approvedWeek: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.7)',
  },
  approvedHours: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  approvedMeta: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'flex-end',
    gap: '1px',
  },
  approvedBy: {
    fontSize: '11px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  approvedDate: {
    fontSize: '11px',
    color: 'rgba(255, 255, 255, 0.3)',
  },
  revokeButtonSmall: {
    padding: '8px 16px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '8px',
    border: 'none',
    background: 'rgba(244, 67, 54, 0.15)',
    color: '#ef5350',
    cursor: 'pointer',
  },

  // Payroll view styles
  payrollList: {
    display: 'flex',
    flexDirection: 'column',
    gap: '8px',
  },
  payrollCard: {
    display: 'flex',
    alignItems: 'center',
    gap: '16px',
    padding: '16px 20px',
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.05)',
    cursor: 'pointer',
    transition: 'all 0.2s ease',
  },
  payrollCardSelected: {
    background: 'rgba(76, 175, 80, 0.1)',
    border: '1px solid rgba(76, 175, 80, 0.3)',
  },
  payrollCheckbox: {
    flexShrink: 0,
  },
  payrollInfo: {
    flex: 1,
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    flexWrap: 'wrap',
    gap: '12px',
  },
  payrollEmployee: {
    display: 'flex',
    flexDirection: 'column',
    gap: '4px',
  },
  payrollName: {
    fontSize: '16px',
    fontWeight: '600',
    color: '#fff',
  },
  payrollWeek: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  payrollHours: {
    display: 'flex',
    gap: '16px',
    flexWrap: 'wrap',
  },
  payrollHoursItem: {
    fontSize: '13px',
    color: 'rgba(255, 255, 255, 0.7)',
  },
  payrollApproval: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'flex-end',
    gap: '2px',
  },
  approvedByText: {
    fontSize: '12px',
    color: 'rgba(76, 175, 80, 0.8)',
  },
  approvedAtText: {
    fontSize: '11px',
    color: 'rgba(255, 255, 255, 0.4)',
  },

  // Processed banner
  processedBanner: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    gap: '8px',
    padding: '16px 20px',
    background: 'rgba(156, 39, 176, 0.15)',
    borderRadius: '12px',
    marginBottom: '16px',
    border: '1px solid rgba(156, 39, 176, 0.3)',
  },
  processedText: {
    color: '#ce93d8',
    fontSize: '14px',
    fontWeight: '600',
  },
  approvedSubtext: {
    color: 'rgba(255, 255, 255, 0.5)',
    fontSize: '12px',
  },

  // Navigation badge red
  navBadgeRed: {
    marginLeft: '6px',
    padding: '2px 8px',
    fontSize: '11px',
    fontWeight: '700',
    borderRadius: '10px',
    background: '#f44336',
    color: '#fff',
  },

  // Missed punch alert styles
  missedPunchAlertContainer: {
    marginBottom: '16px',
  },
  missedPunchAlert: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
    padding: '12px 16px',
    background: 'rgba(244, 67, 54, 0.15)',
    borderRadius: '12px',
    border: '1px solid rgba(244, 67, 54, 0.3)',
    marginBottom: '8px',
  },
  missedPunchAlertIcon: {
    fontSize: '20px',
  },
  missedPunchAlertContent: {
    flex: 1,
  },
  missedPunchAlertText: {
    margin: 0,
    fontSize: '14px',
    color: '#fff',
  },
  missedPunchAlertButton: {
    padding: '8px 16px',
    fontSize: '13px',
    fontWeight: '600',
    borderRadius: '8px',
    border: 'none',
    background: '#f44336',
    color: '#fff',
    cursor: 'pointer',
  },
  notificationResolved: {
    background: 'linear-gradient(135deg, rgba(76, 175, 80, 0.15) 0%, rgba(76, 175, 80, 0.05) 100%)',
    border: '1px solid rgba(76, 175, 80, 0.3)',
  },

  // Dashboard styles
  dashboardContainer: {
    maxWidth: '1400px',
    margin: '0 auto',
  },
  dashboardHeader: {
    display: 'flex',
    justifyContent: 'space-between',
    alignItems: 'center',
    marginBottom: '20px',
    flexWrap: 'wrap',
    gap: '12px',
  },
  dashboardTitle: {
    fontSize: '20px',
    fontWeight: '600',
    color: '#fff',
    margin: 0,
  },
  statsGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))',
    gap: '12px',
    marginBottom: '20px',
  },
  statCard: {
    display: 'flex',
    alignItems: 'center',
    gap: '14px',
    padding: '16px 18px',
    background: 'rgba(255, 255, 255, 0.04)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.06)',
    transition: 'all 0.2s ease',
  },
  statCardOrange: {
    background: 'rgba(255, 152, 0, 0.08)',
    border: '1px solid rgba(255, 152, 0, 0.15)',
  },
  statCardYellow: {
    background: 'rgba(255, 193, 7, 0.08)',
    border: '1px solid rgba(255, 193, 7, 0.15)',
  },
  statIcon: {
    fontSize: '28px',
  },
  statContent: {
    display: 'flex',
    flexDirection: 'column',
  },
  statValue: {
    fontSize: '24px',
    fontWeight: '700',
    color: '#fff',
  },
  statLabel: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.6)',
  },

  // Alerts section
  alertsSection: {
    marginBottom: '20px',
  },
  sectionTitle: {
    fontSize: '16px',
    fontWeight: '600',
    color: '#fff',
    marginBottom: '12px',
  },
  alertsGrid: {
    display: 'grid',
    gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))',
    gap: '12px',
  },
  alertCard: {
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.06)',
    overflow: 'hidden',
  },
  alertHeader: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
    padding: '10px 14px',
    background: 'rgba(0, 0, 0, 0.2)',
  },
  alertIcon: {
    fontSize: '16px',
  },
  alertTitle: {
    flex: 1,
    fontSize: '13px',
    fontWeight: '600',
    color: '#fff',
  },
  alertCount: {
    padding: '3px 8px',
    fontSize: '11px',
    fontWeight: '700',
    borderRadius: '10px',
    background: 'rgba(244, 67, 54, 0.2)',
    color: '#ef5350',
  },
  alertList: {
    padding: '6px',
  },
  alertItem: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    padding: '10px 12px',
    borderRadius: '8px',
    background: 'rgba(255, 255, 255, 0.02)',
    marginBottom: '4px',
  },
  alertItemInfo: {
    display: 'flex',
    flexDirection: 'column',
    gap: '2px',
  },
  alertItemName: {
    fontSize: '14px',
    fontWeight: '500',
    color: '#fff',
  },
  alertItemDate: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  alertItemNote: {
    fontSize: '11px',
    color: '#4caf50',
  },
  alertItemReason: {
    fontSize: '11px',
    color: 'rgba(255, 255, 255, 0.5)',
    fontStyle: 'italic',
  },
  resolveButton: {
    padding: '6px 12px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '6px',
    border: 'none',
    background: '#3b82f6',
    color: '#fff',
    cursor: 'pointer',
  },

  // Charts section
  chartsSection: {
    marginBottom: '24px',
  },
  chartCard: {
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '16px',
    border: '1px solid rgba(255, 255, 255, 0.08)',
    padding: '20px',
  },
  pieChartContainer: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'center',
    gap: '40px',
    flexWrap: 'wrap',
  },
  pieChart: {
    width: '200px',
    height: '200px',
  },
  pieSvg: {
    width: '100%',
    height: '100%',
  },
  pieLegend: {
    display: 'flex',
    flexDirection: 'column',
    gap: '12px',
  },
  legendItem: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
  },
  legendColor: {
    width: '16px',
    height: '16px',
    borderRadius: '4px',
  },
  legendLabel: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
  },

  // Employee stats table
  employeeStatsSection: {
    marginBottom: '24px',
  },
  employeeStatsTable: {
    background: 'rgba(255, 255, 255, 0.03)',
    borderRadius: '16px',
    border: '1px solid rgba(255, 255, 255, 0.08)',
    overflow: 'hidden',
  },
  employeeStatsHeader: {
    display: 'flex',
    padding: '12px 16px',
    background: 'rgba(0, 0, 0, 0.3)',
    borderBottom: '1px solid rgba(255, 255, 255, 0.08)',
  },
  employeeStatsRow: {
    display: 'flex',
    padding: '12px 16px',
    borderBottom: '1px solid rgba(255, 255, 255, 0.05)',
  },
  employeeStatsCell: {
    flex: 2,
    fontSize: '14px',
    color: '#fff',
  },
  employeeStatsCellSmall: {
    flex: 1,
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
    textAlign: 'center',
  },
  statusBadgeRed: {
    marginRight: '4px',
  },
  statusBadgeYellow: {
    marginRight: '4px',
  },
  statusBadgeBlue: {
    marginRight: '4px',
  },
  statusBadgeGreen: {
    color: '#4caf50',
  },

  // Missed punch modal styles
  missedPunchInfo: {
    marginBottom: '16px',
  },
  missedPunchEmployee: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
    marginBottom: '4px',
  },
  missedPunchDate: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
    marginBottom: '4px',
  },
  missedPunchCount: {
    fontSize: '14px',
    color: 'rgba(255, 152, 0, 0.9)',
  },
  existingPunchesBox: {
    padding: '12px',
    background: 'rgba(0, 0, 0, 0.2)',
    borderRadius: '8px',
    marginBottom: '16px',
  },
  existingPunchesLabel: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.6)',
    marginBottom: '8px',
  },
  existingPunchesList: {
    display: 'flex',
    flexWrap: 'wrap',
    gap: '8px',
  },
  punchBadgeMini: {
    padding: '4px 8px',
    fontSize: '11px',
    fontWeight: '600',
    borderRadius: '4px',
  },
  noPunchesText: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.4)',
    fontStyle: 'italic',
  },
  textarea: {
    width: '100%',
    padding: '12px',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    background: 'rgba(255, 255, 255, 0.05)',
    color: '#fff',
    fontSize: '14px',
    resize: 'vertical',
    fontFamily: 'inherit',
  },
  employeeNoteBox: {
    padding: '12px',
    background: 'rgba(76, 175, 80, 0.1)',
    borderRadius: '8px',
    marginBottom: '16px',
    border: '1px solid rgba(76, 175, 80, 0.2)',
  },
  employeeNoteLabel: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.6)',
    marginBottom: '4px',
  },
  employeeNoteText: {
    fontSize: '14px',
    color: '#fff',
    fontStyle: 'italic',
    margin: 0,
  },
  resolvePunchForm: {
    marginBottom: '16px',
  },
  resolveFormLabel: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
    marginBottom: '12px',
  },
  resolveFormRow: {
    display: 'flex',
    gap: '16px',
  },

  // Time input styles
  timeInputRow: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
  },
  timeInput: {
    width: '60px',
    padding: '12px',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    background: 'rgba(255, 255, 255, 0.05)',
    color: '#fff',
    fontSize: '16px',
    textAlign: 'center',
  },
  timeSeparator: {
    fontSize: '20px',
    fontWeight: '700',
    color: 'rgba(255, 255, 255, 0.6)',
  },
  ampmSelect: {
    padding: '12px',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    fontSize: '14px',
    cursor: 'pointer',
    colorScheme: 'dark',
  },

  // Clickable table row
  tableRowClickable: {
    cursor: 'pointer',
    transition: 'background 0.15s ease',
  },
  clickToAddHint: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.3)',
    fontStyle: 'italic',
  },
  addPunchHint: {
    fontSize: '11px',
    color: 'rgba(59, 130, 246, 0.7)',
    fontStyle: 'italic',
    padding: '2px 6px',
    borderRadius: '4px',
    background: 'rgba(59, 130, 246, 0.1)',
    marginLeft: '4px',
  },

  // Punch day info styles
  punchDayInfo: {
    marginBottom: '16px',
  },
  punchDayEmployee: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
    marginBottom: '4px',
  },
  punchDayDate: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
  },

  // New Timesheet Header Styles
  timesheetHeaderNew: {
    marginBottom: '20px',
  },
  timesheetControlsRow: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    flexWrap: 'wrap',
    gap: '16px',
    marginTop: '16px',
  },
  employeeSelectorGroup: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    padding: '8px 16px',
    background: 'rgba(255, 255, 255, 0.05)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.1)',
  },
  employeeSelectorLabel: {
    fontSize: '14px',
    fontWeight: '600',
    color: 'rgba(255, 255, 255, 0.7)',
  },
  employeeSelectNew: {
    padding: '8px 12px',
    fontSize: '14px',
    fontWeight: '500',
    borderRadius: '8px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    cursor: 'pointer',
    minWidth: '180px',
    colorScheme: 'dark',
  },
  weekSelectorInline: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
  },
  exportDropdownContainer: {
    position: 'relative',
  },
  exportDropdownButton: {
    display: 'flex',
    alignItems: 'center',
    gap: '8px',
    padding: '10px 16px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: 'rgba(255, 255, 255, 0.08)',
    color: '#fff',
    cursor: 'pointer',
    transition: 'all 0.2s ease',
  },
  dropdownArrow: {
    fontSize: '10px',
    marginLeft: '4px',
  },
  exportDropdownMenu: {
    position: 'absolute',
    top: '100%',
    right: 0,
    marginTop: '8px',
    minWidth: '200px',
    background: 'rgba(30, 30, 50, 0.98)',
    borderRadius: '12px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    boxShadow: '0 10px 40px rgba(0, 0, 0, 0.4)',
    zIndex: 100,
    overflow: 'hidden',
  },
  exportMenuItem: {
    display: 'flex',
    alignItems: 'center',
    gap: '10px',
    width: '100%',
    padding: '12px 16px',
    fontSize: '14px',
    color: '#fff',
    background: 'transparent',
    border: 'none',
    cursor: 'pointer',
    textAlign: 'left',
    transition: 'background 0.2s ease',
  },
  exportMenuDivider: {
    height: '1px',
    background: 'rgba(255, 255, 255, 0.1)',
    margin: '4px 0',
  },

  // Success message
  successMessage: {
    padding: '10px 16px',
    background: 'rgba(76, 175, 80, 0.2)',
    border: '1px solid rgba(76, 175, 80, 0.4)',
    borderRadius: '8px',
    color: '#4caf50',
    fontSize: '14px',
    fontWeight: '600',
    textAlign: 'center',
    marginBottom: '16px',
  },

  // Done button (different from cancel)
  doneButton: {
    padding: '12px 24px',
    fontSize: '14px',
    fontWeight: '600',
    borderRadius: '10px',
    border: '1px solid rgba(255, 255, 255, 0.2)',
    background: 'rgba(255, 255, 255, 0.1)',
    color: '#fff',
    cursor: 'pointer',
  },

  // New punch highlight
  punchNew: {
    boxShadow: '0 0 0 2px rgba(76, 175, 80, 0.5)',
  },

  // Schedule button for users list
  scheduleButton: {
    padding: '6px 12px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '6px',
    border: 'none',
    background: '#9c27b0',
    color: '#fff',
    cursor: 'pointer',
    marginLeft: '8px',
  },

  // Empty chart state
  emptyChartState: {
    display: 'flex',
    flexDirection: 'column',
    alignItems: 'center',
    justifyContent: 'center',
    padding: '40px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  emptyChartIcon: {
    fontSize: '48px',
    marginBottom: '12px',
    opacity: 0.5,
  },
  emptyChartText: {
    fontSize: '14px',
    margin: 0,
  },

  // Schedule button in users list
  scheduleButton: {
    padding: '8px 14px',
    fontSize: '13px',
    fontWeight: '500',
    borderRadius: '8px',
    border: 'none',
    background: 'linear-gradient(135deg, #9c27b0 0%, #7b1fa2 100%)',
    color: '#fff',
    cursor: 'pointer',
  },

  // Schedule Modal styles
  scheduleModalGrid: {
    marginBottom: '20px',
  },
  scheduleModalRow: {
    display: 'flex',
    alignItems: 'center',
    justifyContent: 'space-between',
    padding: '12px 16px',
    borderRadius: '8px',
    background: 'rgba(255, 255, 255, 0.03)',
    marginBottom: '8px',
    flexWrap: 'wrap',
    gap: '8px',
  },
  scheduleModalRowWeekend: {
    background: 'rgba(255, 255, 255, 0.01)',
    opacity: 0.7,
  },
  scheduleModalDay: {
    fontSize: '14px',
    fontWeight: '600',
    color: '#fff',
    minWidth: '90px',
  },
  scheduleModalEdit: {
    display: 'flex',
    alignItems: 'center',
    gap: '6px',
    flexWrap: 'wrap',
  },
  scheduleModalTimes: {
    display: 'flex',
    alignItems: 'center',
    gap: '12px',
  },
  scheduleModalTimeText: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.8)',
  },
  scheduleModalTo: {
    fontSize: '12px',
    color: 'rgba(255, 255, 255, 0.5)',
  },
  scheduleModalNoSchedule: {
    fontSize: '14px',
    color: 'rgba(255, 255, 255, 0.4)',
    fontStyle: 'italic',
  },
  scheduleTimeInput: {
    padding: '6px 10px',
    fontSize: '13px',
    borderRadius: '6px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    colorScheme: 'dark',
  },
  scheduleTimeGroup: {
    display: 'flex',
    alignItems: 'center',
    gap: '2px',
  },
  scheduleTimeSelect: {
    padding: '4px 6px',
    fontSize: '12px',
    borderRadius: '4px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    cursor: 'pointer',
    minWidth: '40px',
  },
  scheduleAmpmSelect: {
    padding: '4px 6px',
    fontSize: '12px',
    borderRadius: '4px',
    border: '1px solid rgba(255, 255, 255, 0.15)',
    background: '#0d0d1a',
    color: '#e0e0e0',
    cursor: 'pointer',
    minWidth: '50px',
  },
  scheduleSaveBtn: {
    padding: '6px 12px',
    fontSize: '12px',
    fontWeight: '600',
    borderRadius: '6px',
    border: 'none',
    background: '#4caf50',
    color: '#fff',
    cursor: 'pointer',
  },
  scheduleCancelBtn: {
    padding: '6px 10px',
    fontSize: '12px',
    borderRadius: '6px',
    border: 'none',
    background: 'rgba(255, 255, 255, 0.1)',
    color: '#fff',
    cursor: 'pointer',
  },
  scheduleEditBtn: {
    padding: '4px 10px',
    fontSize: '11px',
    fontWeight: '600',
    borderRadius: '4px',
    border: 'none',
    background: 'rgba(255, 255, 255, 0.1)',
    color: '#fff',
    cursor: 'pointer',
  },
  scheduleDeleteBtn: {
    padding: '4px 8px',
    fontSize: '11px',
    borderRadius: '4px',
    border: 'none',
    background: 'rgba(244, 67, 54, 0.2)',
    color: '#ef5350',
    cursor: 'pointer',
  },
  scheduleAddBtn: {
    padding: '4px 10px',
    fontSize: '11px',
    fontWeight: '600',
    borderRadius: '4px',
    border: '1px dashed rgba(255, 255, 255, 0.3)',
    background: 'transparent',
    color: 'rgba(255, 255, 255, 0.6)',
    cursor: 'pointer',
  },
};
