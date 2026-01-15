import { createClient } from '@supabase/supabase-js';

const supabaseUrl = import.meta.env.VITE_SUPABASE_URL;
const supabaseAnonKey = import.meta.env.VITE_SUPABASE_ANON_KEY;

if (!supabaseUrl || !supabaseAnonKey) {
  console.error('Missing Supabase environment variables. Please set VITE_SUPABASE_URL and VITE_SUPABASE_ANON_KEY');
}

export const supabase = createClient(supabaseUrl || '', supabaseAnonKey || '');

// Helper functions for database operations

// ============================================
// USERS
// ============================================
export const fetchUsers = async () => {
  const { data, error } = await supabase
    .from('users')
    .select('*')
    .order('id');
  if (error) throw error;
  return data.map(transformUserFromDb);
};

export const createUser = async (userData) => {
  const { data, error } = await supabase
    .from('users')
    .insert([transformUserToDb(userData)])
    .select()
    .single();
  if (error) throw error;
  return transformUserFromDb(data);
};

export const updateUser = async (id, updates) => {
  const { data, error } = await supabase
    .from('users')
    .update(transformUserToDb(updates))
    .eq('id', id)
    .select()
    .single();
  if (error) throw error;
  return transformUserFromDb(data);
};

export const deleteUser = async (id) => {
  const { error } = await supabase
    .from('users')
    .delete()
    .eq('id', id);
  if (error) throw error;
};

// ============================================
// LOCATIONS
// ============================================
export const fetchLocations = async () => {
  const { data, error } = await supabase
    .from('locations')
    .select('*')
    .order('id');
  if (error) throw error;
  return data;
};

export const createLocation = async (name, address) => {
  const { data, error } = await supabase
    .from('locations')
    .insert([{ name, address }])
    .select()
    .single();
  if (error) throw error;
  return data;
};

export const deleteLocation = async (id) => {
  const { error } = await supabase
    .from('locations')
    .delete()
    .eq('id', id);
  if (error) throw error;
};

// ============================================
// EARN CODES
// ============================================
export const fetchEarnCodes = async () => {
  const { data, error } = await supabase
    .from('earn_codes')
    .select('*')
    .order('id');
  if (error) throw error;
  return data.map(transformEarnCodeFromDb);
};

export const createEarnCode = async (earnCodeData) => {
  const { data, error } = await supabase
    .from('earn_codes')
    .insert([transformEarnCodeToDb(earnCodeData)])
    .select()
    .single();
  if (error) throw error;
  return transformEarnCodeFromDb(data);
};

export const updateEarnCode = async (id, updates) => {
  const { data, error } = await supabase
    .from('earn_codes')
    .update(transformEarnCodeToDb(updates))
    .eq('id', id)
    .select()
    .single();
  if (error) throw error;
  return transformEarnCodeFromDb(data);
};

export const deleteEarnCode = async (id) => {
  const { error } = await supabase
    .from('earn_codes')
    .delete()
    .eq('id', id);
  if (error) throw error;
};

// ============================================
// PUNCHES
// ============================================
export const fetchPunches = async () => {
  const { data, error } = await supabase
    .from('punches')
    .select('*')
    .order('timestamp', { ascending: false });
  if (error) throw error;
  return data.map(transformPunchFromDb);
};

export const createPunch = async (punchData) => {
  const { data, error } = await supabase
    .from('punches')
    .insert([transformPunchToDb(punchData)])
    .select()
    .single();
  if (error) throw error;
  return transformPunchFromDb(data);
};

export const updatePunch = async (id, updates) => {
  const { data, error } = await supabase
    .from('punches')
    .update(transformPunchToDb(updates))
    .eq('id', id)
    .select()
    .single();
  if (error) throw error;
  return transformPunchFromDb(data);
};

export const deletePunch = async (id) => {
  const { error } = await supabase
    .from('punches')
    .delete()
    .eq('id', id);
  if (error) throw error;
};

export const deletePunchesByUserId = async (userId) => {
  const { error } = await supabase
    .from('punches')
    .delete()
    .eq('user_id', userId);
  if (error) throw error;
};

// ============================================
// SCHEDULES
// ============================================
export const fetchSchedules = async () => {
  const { data, error } = await supabase
    .from('schedules')
    .select('*')
    .order('id');
  if (error) throw error;
  return data.map(transformScheduleFromDb);
};

export const createSchedule = async (scheduleData) => {
  const { data, error } = await supabase
    .from('schedules')
    .insert([transformScheduleToDb(scheduleData)])
    .select()
    .single();
  if (error) throw error;
  return transformScheduleFromDb(data);
};

export const upsertSchedule = async (scheduleData) => {
  const { data, error } = await supabase
    .from('schedules')
    .upsert([transformScheduleToDb(scheduleData)], { 
      onConflict: 'user_id,day_of_week',
      ignoreDuplicates: false 
    })
    .select()
    .single();
  if (error) throw error;
  return transformScheduleFromDb(data);
};

export const deleteSchedule = async (id) => {
  const { error } = await supabase
    .from('schedules')
    .delete()
    .eq('id', id);
  if (error) throw error;
};

// ============================================
// APPROVALS
// ============================================
export const fetchApprovals = async () => {
  const { data, error } = await supabase
    .from('approvals')
    .select('*')
    .order('id');
  if (error) throw error;
  return data.map(transformApprovalFromDb);
};

export const createApproval = async (approvalData) => {
  const { data, error } = await supabase
    .from('approvals')
    .insert([transformApprovalToDb(approvalData)])
    .select()
    .single();
  if (error) throw error;
  return transformApprovalFromDb(data);
};

export const updateApproval = async (id, updates) => {
  const { data, error } = await supabase
    .from('approvals')
    .update(transformApprovalToDb(updates))
    .eq('id', id)
    .select()
    .single();
  if (error) throw error;
  return transformApprovalFromDb(data);
};

export const deleteApproval = async (userId, weekStart) => {
  const { error } = await supabase
    .from('approvals')
    .delete()
    .eq('user_id', userId)
    .eq('week_start', weekStart);
  if (error) throw error;
};

// ============================================
// PTO ENTRIES
// ============================================
export const fetchPtoEntries = async () => {
  const { data, error } = await supabase
    .from('pto_entries')
    .select('*')
    .order('id');
  if (error) throw error;
  return data.map(transformPtoFromDb);
};

export const createPtoEntry = async (ptoData) => {
  const { data, error } = await supabase
    .from('pto_entries')
    .insert([transformPtoToDb(ptoData)])
    .select()
    .single();
  if (error) throw error;
  return transformPtoFromDb(data);
};

export const deletePtoEntry = async (id) => {
  const { error } = await supabase
    .from('pto_entries')
    .delete()
    .eq('id', id);
  if (error) throw error;
};

// ============================================
// NOTIFICATIONS
// ============================================
export const fetchNotifications = async () => {
  const { data, error } = await supabase
    .from('notifications')
    .select('*')
    .order('created_at', { ascending: false });
  if (error) throw error;
  return data.map(transformNotificationFromDb);
};

export const createNotification = async (notificationData) => {
  const { data, error } = await supabase
    .from('notifications')
    .insert([transformNotificationToDb(notificationData)])
    .select()
    .single();
  if (error) throw error;
  return transformNotificationFromDb(data);
};

export const updateNotification = async (id, updates) => {
  const { data, error } = await supabase
    .from('notifications')
    .update(transformNotificationToDb(updates))
    .eq('id', id)
    .select()
    .single();
  if (error) throw error;
  return transformNotificationFromDb(data);
};

export const deleteNotification = async (id) => {
  const { error } = await supabase
    .from('notifications')
    .delete()
    .eq('id', id);
  if (error) throw error;
};

// ============================================
// MISSED PUNCH ISSUES
// ============================================
export const fetchMissedPunchIssues = async () => {
  const { data, error } = await supabase
    .from('missed_punch_issues')
    .select('*')
    .order('id');
  if (error) throw error;
  return data.map(transformMissedPunchFromDb);
};

export const createMissedPunchIssue = async (issueData) => {
  const { data, error } = await supabase
    .from('missed_punch_issues')
    .insert([transformMissedPunchToDb(issueData)])
    .select()
    .single();
  if (error) throw error;
  return transformMissedPunchFromDb(data);
};

export const updateMissedPunchIssue = async (id, updates) => {
  const { data, error } = await supabase
    .from('missed_punch_issues')
    .update(transformMissedPunchToDb(updates))
    .eq('id', id)
    .select()
    .single();
  if (error) throw error;
  return transformMissedPunchFromDb(data);
};

// ============================================
// TRANSFORM FUNCTIONS (DB <-> App format)
// ============================================

// Users
const transformUserFromDb = (dbUser) => ({
  id: dbUser.id,
  username: dbUser.username,
  password: dbUser.password,
  name: dbUser.name,
  role: dbUser.role,
  title: dbUser.title || '',
  locationId: dbUser.location_id,
  managerId: dbUser.manager_id,
  earnCodeId: dbUser.earn_code_id,
  employeeNumber: dbUser.employee_number || ''
});

const transformUserToDb = (user) => {
  const dbUser = {};
  if (user.username !== undefined) dbUser.username = user.username;
  if (user.password !== undefined) dbUser.password = user.password;
  if (user.name !== undefined) dbUser.name = user.name;
  if (user.role !== undefined) dbUser.role = user.role;
  if (user.title !== undefined) dbUser.title = user.title;
  if (user.locationId !== undefined) dbUser.location_id = user.locationId;
  if (user.managerId !== undefined) dbUser.manager_id = user.managerId;
  if (user.earnCodeId !== undefined) dbUser.earn_code_id = user.earnCodeId;
  if (user.employeeNumber !== undefined) dbUser.employee_number = user.employeeNumber;
  return dbUser;
};

// Earn Codes
const transformEarnCodeFromDb = (dbEc) => ({
  id: dbEc.id,
  code: dbEc.code,
  name: dbEc.name,
  overtimeRule: dbEc.overtime_rule,
  holidays: {
    newYears: dbEc.holiday_new_years,
    memorialDay: dbEc.holiday_memorial_day,
    july4th: dbEc.holiday_july_4th,
    laborDay: dbEc.holiday_labor_day,
    thanksgiving: dbEc.holiday_thanksgiving,
    christmas: dbEc.holiday_christmas
  },
  active: dbEc.active
});

const transformEarnCodeToDb = (ec) => {
  const dbEc = {};
  if (ec.code !== undefined) dbEc.code = ec.code;
  if (ec.name !== undefined) dbEc.name = ec.name;
  if (ec.overtimeRule !== undefined) dbEc.overtime_rule = ec.overtimeRule;
  if (ec.holidays !== undefined) {
    if (ec.holidays.newYears !== undefined) dbEc.holiday_new_years = ec.holidays.newYears;
    if (ec.holidays.memorialDay !== undefined) dbEc.holiday_memorial_day = ec.holidays.memorialDay;
    if (ec.holidays.july4th !== undefined) dbEc.holiday_july_4th = ec.holidays.july4th;
    if (ec.holidays.laborDay !== undefined) dbEc.holiday_labor_day = ec.holidays.laborDay;
    if (ec.holidays.thanksgiving !== undefined) dbEc.holiday_thanksgiving = ec.holidays.thanksgiving;
    if (ec.holidays.christmas !== undefined) dbEc.holiday_christmas = ec.holidays.christmas;
  }
  if (ec.active !== undefined) dbEc.active = ec.active;
  return dbEc;
};

// Punches
const transformPunchFromDb = (dbPunch) => ({
  id: dbPunch.id,
  userId: dbPunch.user_id,
  type: dbPunch.type,
  timestamp: dbPunch.timestamp,
  lateNote: dbPunch.late_note
});

const transformPunchToDb = (punch) => {
  const dbPunch = {};
  if (punch.userId !== undefined) dbPunch.user_id = punch.userId;
  if (punch.type !== undefined) dbPunch.type = punch.type;
  if (punch.timestamp !== undefined) dbPunch.timestamp = punch.timestamp;
  if (punch.lateNote !== undefined) dbPunch.late_note = punch.lateNote;
  return dbPunch;
};

// Schedules
const transformScheduleFromDb = (dbSched) => ({
  id: dbSched.id,
  userId: dbSched.user_id,
  dayOfWeek: dbSched.day_of_week,
  startTime: dbSched.start_time,
  endTime: dbSched.end_time
});

const transformScheduleToDb = (sched) => {
  const dbSched = {};
  if (sched.userId !== undefined) dbSched.user_id = sched.userId;
  if (sched.dayOfWeek !== undefined) dbSched.day_of_week = sched.dayOfWeek;
  if (sched.startTime !== undefined) dbSched.start_time = sched.startTime;
  if (sched.endTime !== undefined) dbSched.end_time = sched.endTime;
  return dbSched;
};

// Approvals
const transformApprovalFromDb = (dbApproval) => ({
  id: dbApproval.id,
  userId: dbApproval.user_id,
  weekStart: dbApproval.week_start,
  approvedBy: dbApproval.approved_by,
  approvedAt: dbApproval.approved_at,
  approverName: dbApproval.approver_name,
  processedAt: dbApproval.processed_at,
  processedBy: dbApproval.processed_by,
  processedByName: dbApproval.processed_by_name
});

const transformApprovalToDb = (approval) => {
  const dbApproval = {};
  if (approval.userId !== undefined) dbApproval.user_id = approval.userId;
  if (approval.weekStart !== undefined) dbApproval.week_start = approval.weekStart;
  if (approval.approvedBy !== undefined) dbApproval.approved_by = approval.approvedBy;
  if (approval.approvedAt !== undefined) dbApproval.approved_at = approval.approvedAt;
  if (approval.approverName !== undefined) dbApproval.approver_name = approval.approverName;
  if (approval.processedAt !== undefined) dbApproval.processed_at = approval.processedAt;
  if (approval.processedBy !== undefined) dbApproval.processed_by = approval.processedBy;
  if (approval.processedByName !== undefined) dbApproval.processed_by_name = approval.processedByName;
  return dbApproval;
};

// PTO Entries
const transformPtoFromDb = (dbPto) => ({
  id: dbPto.id,
  userId: dbPto.user_id,
  date: dbPto.date,
  hours: parseFloat(dbPto.hours)
});

const transformPtoToDb = (pto) => {
  const dbPto = {};
  if (pto.userId !== undefined) dbPto.user_id = pto.userId;
  if (pto.date !== undefined) dbPto.date = pto.date;
  if (pto.hours !== undefined) dbPto.hours = pto.hours;
  return dbPto;
};

// Notifications
const transformNotificationFromDb = (dbNotif) => ({
  id: dbNotif.id,
  userId: dbNotif.user_id,
  message: dbNotif.message,
  type: dbNotif.type,
  readBy: dbNotif.read_by || [],
  createdAt: new Date(dbNotif.created_at).getTime()
});

const transformNotificationToDb = (notif) => {
  const dbNotif = {};
  if (notif.userId !== undefined) dbNotif.user_id = notif.userId;
  if (notif.message !== undefined) dbNotif.message = notif.message;
  if (notif.type !== undefined) dbNotif.type = notif.type;
  if (notif.readBy !== undefined) dbNotif.read_by = notif.readBy;
  return dbNotif;
};

// Missed Punch Issues
const transformMissedPunchFromDb = (dbIssue) => ({
  id: dbIssue.id,
  userId: dbIssue.user_id,
  date: dbIssue.date,
  punchCount: dbIssue.punch_count,
  employeeNote: dbIssue.employee_note,
  resolvedAt: dbIssue.resolved_at,
  resolvedBy: dbIssue.resolved_by,
  resolvedByName: dbIssue.resolved_by_name
});

const transformMissedPunchToDb = (issue) => {
  const dbIssue = {};
  if (issue.userId !== undefined) dbIssue.user_id = issue.userId;
  if (issue.date !== undefined) dbIssue.date = issue.date;
  if (issue.punchCount !== undefined) dbIssue.punch_count = issue.punchCount;
  if (issue.employeeNote !== undefined) dbIssue.employee_note = issue.employeeNote;
  if (issue.resolvedAt !== undefined) dbIssue.resolved_at = issue.resolvedAt;
  if (issue.resolvedBy !== undefined) dbIssue.resolved_by = issue.resolvedBy;
  if (issue.resolvedByName !== undefined) dbIssue.resolved_by_name = issue.resolvedByName;
  return dbIssue;
};

// ============================================
// REAL-TIME SUBSCRIPTIONS
// ============================================
export const subscribeToTable = (tableName, callback) => {
  return supabase
    .channel(`${tableName}_changes`)
    .on('postgres_changes', 
      { event: '*', schema: 'public', table: tableName },
      callback
    )
    .subscribe();
};

export const unsubscribe = (subscription) => {
  supabase.removeChannel(subscription);
};
