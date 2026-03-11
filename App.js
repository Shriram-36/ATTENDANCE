import { useState, useEffect, createContext, useContext } from "react";
import * as XLSX from "xlsx";

// ============================================================
// GLOBAL STYLES
// ============================================================
const globalStyles = `
  @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@300;400;500;600;700&family=Playfair+Display:wght@600;700&display=swap');
  *, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
  :root {
    --navy: #0f2035; --navy-mid: #1a3350; --navy-light: #254568;
    --teal: #0ea5a0; --teal-light: #14c4be;
    --amber: #f59e0b; --red: #ef4444; --green: #22c55e;
    --bg: #f0f4f8; --surface: #ffffff; --surface2: #f7fafc;
    --border: #e2e8f0; --text: #0f2035; --text-muted: #64748b;
    --radius: 12px;
    --shadow: 0 1px 3px rgba(15,32,53,0.08), 0 4px 16px rgba(15,32,53,0.06);
    --shadow-lg: 0 8px 32px rgba(15,32,53,0.12);
  }
  body { font-family: 'DM Sans', sans-serif; background: var(--bg); color: var(--text); }
  .app-wrapper { display: flex; min-height: 100vh; }
  .sidebar { width: 260px; min-height: 100vh; background: var(--navy); display: flex; flex-direction: column; position: fixed; left: 0; top: 0; z-index: 100; box-shadow: 4px 0 24px rgba(15,32,53,0.2); transition: width 0.25s cubic-bezier(.4,0,.2,1); overflow: hidden; }
  .sidebar.collapsed { width: 64px; }
  .sidebar.collapsed .sidebar-logo p,
  .sidebar.collapsed .sidebar-logo h1,
  .sidebar.collapsed .user-info,
  .sidebar.collapsed .nav-section-label,
  .sidebar.collapsed .nav-item span.nav-label,
  .sidebar.collapsed .logout-btn span.nav-label { display: none; }
  .sidebar.collapsed .sidebar-logo { padding: 20px 0; display: flex; justify-content: center; border-bottom: 1px solid rgba(255,255,255,0.08); }
  .sidebar.collapsed .sidebar-user { padding: 14px 0; justify-content: center; }
  .sidebar.collapsed .nav-item { justify-content: center; padding: 12px 0; }
  .sidebar.collapsed .logout-btn { justify-content: center; padding: 12px 0; }
  .sidebar.collapsed .sidebar-nav { padding: 16px 8px; }
  .sidebar.collapsed .sidebar-footer { padding: 12px 8px; }
  .sidebar-toggle { position: fixed; top: 18px; left: 248px; z-index: 200; width: 28px; height: 28px; border-radius: 50%; background: var(--teal); border: 2px solid var(--surface); color: white; cursor: pointer; display: flex; align-items: center; justify-content: center; font-size: 0.75rem; font-weight: 700; box-shadow: 0 2px 8px rgba(14,165,160,0.4); transition: left 0.25s cubic-bezier(.4,0,.2,1), transform 0.25s; }
  .sidebar-toggle.collapsed { left: 52px; }
  .sidebar-toggle:hover { background: var(--teal-light); transform: scale(1.1); }
  .sidebar-logo { padding: 28px 24px 20px; border-bottom: 1px solid rgba(255,255,255,0.08); }
  .sidebar-logo h1 { font-family: 'Playfair Display', serif; color: #fff; font-size: 1.5rem; }
  .sidebar-logo h1 span { color: var(--teal); }
  .sidebar-logo p { color: rgba(255,255,255,0.4); font-size: 0.72rem; margin-top: 2px; letter-spacing: 1.5px; text-transform: uppercase; }
  .sidebar-user { padding: 16px 24px; border-bottom: 1px solid rgba(255,255,255,0.08); display: flex; align-items: center; gap: 12px; cursor: pointer; transition: background 0.15s; }
  .sidebar-user:hover { background: rgba(255,255,255,0.04); }
  .user-avatar { width: 38px; height: 38px; border-radius: 50%; background: linear-gradient(135deg, var(--teal), var(--navy-light)); display: flex; align-items: center; justify-content: center; color: white; font-weight: 700; font-size: 0.85rem; flex-shrink: 0; }
  .user-info p { color: #fff; font-size: 0.85rem; font-weight: 500; }
  .user-info span { color: rgba(255,255,255,0.4); font-size: 0.72rem; text-transform: capitalize; }
  .user-info small { color: var(--teal); font-size: 0.65rem; display: block; }
  .sidebar-nav { padding: 16px 12px; flex: 1; }
  .nav-section-label { color: rgba(255,255,255,0.3); font-size: 0.65rem; letter-spacing: 2px; text-transform: uppercase; padding: 8px 12px 4px; font-weight: 600; }
  .nav-item { display: flex; align-items: center; gap: 10px; padding: 10px 14px; border-radius: 8px; cursor: pointer; margin-bottom: 2px; color: rgba(255,255,255,0.6); font-size: 0.875rem; font-weight: 500; transition: all 0.15s ease; }
  .nav-item:hover { background: rgba(255,255,255,0.06); color: #fff; }
  .nav-item.active { background: rgba(14,165,160,0.2); color: var(--teal-light); }
  .sidebar-footer { padding: 16px 12px; border-top: 1px solid rgba(255,255,255,0.08); }
  .logout-btn { display: flex; align-items: center; gap: 10px; padding: 10px 14px; border-radius: 8px; cursor: pointer; color: rgba(255,255,255,0.4); font-size: 0.875rem; font-weight: 500; transition: all 0.15s; width: 100%; background: none; border: none; font-family: 'DM Sans', sans-serif; }
  .logout-btn:hover { background: rgba(239,68,68,0.15); color: #fca5a5; }
  .main-content { margin-left: 260px; flex: 1; display: flex; flex-direction: column; transition: margin-left 0.25s cubic-bezier(.4,0,.2,1); }
  .main-content.collapsed { margin-left: 64px; }
  .page-header { background: var(--surface); border-bottom: 1px solid var(--border); padding: 20px 32px; display: flex; align-items: center; justify-content: space-between; position: sticky; top: 0; z-index: 50; }
  .page-header h2 { font-size: 1.25rem; font-weight: 700; color: var(--navy); }
  .page-header p { color: var(--text-muted); font-size: 0.8rem; margin-top: 2px; }
  .page-body { padding: 28px 32px; flex: 1; }
  .card { background: var(--surface); border-radius: var(--radius); border: 1px solid var(--border); box-shadow: var(--shadow); }
  .card-header { padding: 18px 22px; border-bottom: 1px solid var(--border); display: flex; align-items: center; justify-content: space-between; }
  .card-header h3 { font-size: 0.95rem; font-weight: 700; color: var(--navy); }
  .card-body { padding: 22px; }
  .stats-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 16px; margin-bottom: 24px; }
  .stat-card { background: var(--surface); border-radius: var(--radius); border: 1px solid var(--border); padding: 20px 22px; box-shadow: var(--shadow); position: relative; overflow: hidden; }
  .stat-card::before { content: ''; position: absolute; top: 0; left: 0; right: 0; height: 3px; background: var(--accent, var(--teal)); }
  .stat-label { font-size: 0.72rem; font-weight: 600; color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.8px; }
  .stat-value { font-size: 2rem; font-weight: 700; color: var(--navy); margin: 6px 0 2px; line-height: 1; font-family: 'Playfair Display', serif; }
  .stat-sub { font-size: 0.78rem; color: var(--text-muted); }
  .btn { display: inline-flex; align-items: center; gap: 6px; padding: 9px 18px; border-radius: 8px; font-size: 0.85rem; font-weight: 600; cursor: pointer; border: none; transition: all 0.15s; font-family: 'DM Sans', sans-serif; }
  .btn-primary { background: var(--teal); color: white; }
  .btn-primary:hover { background: var(--teal-light); transform: translateY(-1px); box-shadow: 0 4px 12px rgba(14,165,160,0.35); }
  .btn-outline { background: transparent; color: var(--navy); border: 1.5px solid var(--border); }
  .btn-outline:hover { border-color: var(--teal); color: var(--teal); }
  .btn-danger { background: #fee2e2; color: var(--red); border: none; }
  .btn-danger:hover { background: var(--red); color: white; }
  .btn-green { background: #dcfce7; color: #16a34a; border: none; }
  .btn-green:hover { background: var(--green); color: white; }
  .btn-navy { background: var(--navy); color: white; border: none; }
  .btn-amber { background: #fef3c7; color: #92400e; border: none; }
  .btn-amber:hover { background: var(--amber); color: white; }
  .btn-sm { padding: 6px 12px; font-size: 0.78rem; }
  .form-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 16px; }
  .form-group { display: flex; flex-direction: column; gap: 6px; }
  .form-label { font-size: 0.78rem; font-weight: 600; color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.5px; }
  .form-input { padding: 9px 12px; border-radius: 8px; border: 1.5px solid var(--border); font-size: 0.875rem; font-family: 'DM Sans', sans-serif; color: var(--text); background: var(--surface); transition: border 0.15s; outline: none; }
  .form-input:focus { border-color: var(--teal); box-shadow: 0 0 0 3px rgba(14,165,160,0.12); }
  .pw-wrap { position: relative; }
  .pw-wrap .form-input { width: 100%; padding-right: 40px; }
  .pw-eye { position: absolute; right: 10px; top: 50%; transform: translateY(-50%); background: none; border: none; cursor: pointer; color: var(--text-muted); font-size: 1rem; padding: 2px 4px; line-height: 1; transition: color 0.15s; }
  .pw-eye:hover { color: var(--teal); }
  .form-actions { display: flex; gap: 10px; margin-top: 8px; }
  .table-wrap { overflow-x: auto; border-radius: var(--radius); border: 1px solid var(--border); }
  table { width: 100%; border-collapse: collapse; font-size: 0.875rem; }
  thead th { background: var(--surface2); padding: 12px 16px; text-align: left; font-size: 0.72rem; font-weight: 700; color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.8px; border-bottom: 1px solid var(--border); }
  tbody td { padding: 13px 16px; border-bottom: 1px solid var(--border); color: var(--text); vertical-align: middle; }
  tbody tr:last-child td { border-bottom: none; }
  tbody tr:hover td { background: #f8fbff; }
  tbody tr.detention-row td { background: #fff5f5 !important; }
  tbody tr.detention-row:hover td { background: #fee2e2 !important; }
  .badge { display: inline-flex; align-items: center; padding: 3px 10px; border-radius: 99px; font-size: 0.72rem; font-weight: 700; }
  .badge-green { background: #dcfce7; color: #16a34a; }
  .badge-red { background: #fee2e2; color: #dc2626; }
  .badge-amber { background: #fef3c7; color: #d97706; }
  .badge-blue { background: #dbeafe; color: #2563eb; }
  .badge-teal { background: #ccfbf1; color: #0d9488; }
  .badge-purple { background: #ede9fe; color: #7c3aed; }
  .progress-bar { height: 6px; background: var(--border); border-radius: 99px; overflow: hidden; }
  .progress-fill { height: 100%; border-radius: 99px; transition: width 0.4s ease; }
  .roll-grid { display: flex; flex-wrap: wrap; gap: 8px; }
  .roll-chip { width: 52px; height: 52px; border-radius: 8px; display: flex; flex-direction: column; align-items: center; justify-content: center; font-size: 0.75rem; font-weight: 700; cursor: pointer; transition: all 0.15s; border: 2px solid transparent; user-select: none; }
  .roll-chip.present { background: #dcfce7; color: #16a34a; border-color: #22c55e; }
  .roll-chip.absent { background: #fee2e2; color: #dc2626; border-color: #ef4444; }
  .roll-chip.neutral { background: var(--surface2); color: var(--text-muted); border-color: var(--border); }
  .roll-chip:hover { transform: scale(1.08); }
  .roll-chip .chip-name { font-size: 0.55rem; font-weight: 400; margin-top: 1px; max-width: 48px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .login-page { min-height: 100vh; display: flex; background: var(--navy); }
  .login-left { flex: 1; display: flex; align-items: center; justify-content: center; padding: 48px; background: linear-gradient(135deg, var(--navy) 0%, var(--navy-mid) 100%); position: relative; overflow: hidden; }
  .login-left::before { content: ''; position: absolute; width: 500px; height: 500px; background: radial-gradient(circle, rgba(14,165,160,0.15) 0%, transparent 70%); top: -100px; right: -100px; border-radius: 50%; }
  .login-brand h1 { font-family: 'Playfair Display', serif; color: white; font-size: 3rem; margin-bottom: 12px; }
  .login-brand h1 span { color: var(--teal); }
  .login-brand p { color: rgba(255,255,255,0.5); font-size: 1.1rem; line-height: 1.6; max-width: 320px; }
  .login-features { margin-top: 40px; display: flex; flex-direction: column; gap: 12px; }
  .login-feature { display: flex; align-items: center; gap: 12px; color: rgba(255,255,255,0.7); font-size: 0.875rem; }
  .login-feature-dot { width: 8px; height: 8px; border-radius: 50%; background: var(--teal); flex-shrink: 0; }
  .login-right { width: 440px; background: var(--surface); display: flex; align-items: center; justify-content: center; padding: 48px; overflow-y: auto; }
  .login-form-box { width: 100%; }
  .role-tabs { display: flex; gap: 8px; margin-bottom: 24px; }
  .role-tab { flex: 1; padding: 10px; border-radius: 8px; border: 2px solid var(--border); background: none; cursor: pointer; font-family: 'DM Sans', sans-serif; font-size: 0.875rem; font-weight: 600; color: var(--text-muted); transition: all 0.15s; }
  .role-tab.active { border-color: var(--teal); color: var(--teal); background: rgba(14,165,160,0.06); }
  .empty-state { text-align: center; padding: 48px 24px; color: var(--text-muted); }
  .empty-state .empty-icon { font-size: 3rem; margin-bottom: 12px; }
  .empty-state h3 { font-size: 1rem; font-weight: 600; color: var(--navy); margin-bottom: 6px; }
  .alert { padding: 12px 16px; border-radius: 8px; font-size: 0.875rem; margin-bottom: 16px; }
  .alert-warning { background: #fef3c7; color: #92400e; border: 1px solid #fde68a; }
  .alert-success { background: #dcfce7; color: #166534; border: 1px solid #bbf7d0; }
  .alert-info { background: #dbeafe; color: #1e40af; border: 1px solid #bfdbfe; }
  .alert-red { background: #fee2e2; color: #991b1b; border: 1px solid #fecaca; }
  .modal-overlay { position: fixed; inset: 0; background: rgba(15,32,53,0.5); display: flex; align-items: center; justify-content: center; z-index: 1000; backdrop-filter: blur(4px); }
  .modal { background: var(--surface); border-radius: 16px; padding: 28px; width: 90%; max-width: 600px; box-shadow: var(--shadow-lg); max-height: 90vh; overflow-y: auto; }
  .modal-header { display: flex; align-items: center; justify-content: space-between; margin-bottom: 20px; }
  .modal-header h3 { font-size: 1.1rem; font-weight: 700; color: var(--navy); }
  .modal-close { background: none; border: none; font-size: 1.3rem; cursor: pointer; color: var(--text-muted); padding: 4px 8px; }
  .lecture-row { display: flex; align-items: center; justify-content: space-between; padding: 14px 18px; border-radius: 10px; border: 1px solid var(--border); margin-bottom: 8px; background: var(--surface); transition: all 0.15s; }
  .lecture-row:hover { border-color: var(--teal); box-shadow: 0 2px 8px rgba(14,165,160,0.1); }
  .filter-bar { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 20px; align-items: center; }
  .att-detail-row { display: flex; align-items: center; justify-content: space-between; padding: 10px 14px; border-radius: 8px; background: var(--surface2); margin-bottom: 6px; font-size: 0.85rem; }
  .subject-card { background: var(--surface); border-radius: var(--radius); border: 1px solid var(--border); padding: 20px; box-shadow: var(--shadow); transition: all 0.2s; cursor: pointer; }
  .subject-card:hover { border-color: var(--teal); box-shadow: 0 4px 20px rgba(14,165,160,0.1); transform: translateY(-2px); }
  .detention-badge { display: inline-flex; align-items: center; gap: 4px; padding: 4px 10px; background: #fee2e2; color: #dc2626; border-radius: 99px; font-size: 0.72rem; font-weight: 700; border: 1px solid #fca5a5; }
  .tabs { display: flex; gap: 4px; background: var(--surface2); padding: 4px; border-radius: 10px; margin-bottom: 20px; }
  .tab { flex: 1; padding: 8px 16px; border-radius: 8px; border: none; background: none; cursor: pointer; font-family: 'DM Sans', sans-serif; font-size: 0.85rem; font-weight: 600; color: var(--text-muted); transition: all 0.15s; }
  .tab.active { background: var(--surface); color: var(--navy); box-shadow: var(--shadow); }
  .dsy-badge { display: inline-flex; align-items: center; padding: 2px 8px; background: #ede9fe; color: #7c3aed; border-radius: 99px; font-size: 0.68rem; font-weight: 700; }
  /* PROFILE */
  .profile-avatar-big { width: 96px; height: 96px; border-radius: 50%; background: linear-gradient(135deg, var(--teal), var(--navy-light)); display: flex; align-items: center; justify-content: center; color: white; font-weight: 700; font-size: 2rem; margin: 0 auto 20px; }
  .profile-card { background: var(--surface); border-radius: var(--radius); border: 1px solid var(--border); box-shadow: var(--shadow); overflow: hidden; }
  .profile-banner { height: 80px; background: linear-gradient(135deg, var(--navy) 0%, var(--navy-light) 100%); }
  .profile-info { padding: 0 28px 28px; margin-top: -48px; }
  .profile-field { display: flex; flex-direction: column; gap: 4px; padding: 14px 0; border-bottom: 1px solid var(--border); }
  .profile-field:last-child { border-bottom: none; }
  .profile-field label { font-size: 0.72rem; font-weight: 700; color: var(--text-muted); text-transform: uppercase; letter-spacing: 0.5px; }
  .profile-field span { font-size: 0.95rem; color: var(--text); font-weight: 500; }
`;

// ============================================================
// SEED DATA
// ============================================================
const SEED_TEACHERS = [
  { id: "t1", name: "Prof. Rajesh Kumar", email: "teacher@demo.com", password: "demo123", role: "teacher", department: "Computer Science", phone: "9876543210", college: "Demo Engineering College" },
  { id: "t2", name: "Prof. Meena Joshi",  email: "meena@demo.com",   password: "demo123", role: "teacher", department: "Computer Science", phone: "9876543211", college: "Demo Engineering College" },
];

const SEED_STUDENTS_AUTH = [
  { id: "sa1", email: "aarav@demo.com",  password: "demo123", role: "student" },
  { id: "sa2", email: "priya@demo.com",  password: "demo123", role: "student" },
  { id: "sa3", email: "rohan@demo.com",  password: "demo123", role: "student" },
  { id: "sa4", email: "sneha@demo.com",  password: "demo123", role: "student" },
  { id: "sa5", email: "kiran@demo.com",  password: "demo123", role: "student" },
  { id: "sa6", email: "ananya@demo.com", password: "demo123", role: "student" },
  { id: "sa7", email: "dev@demo.com",    password: "demo123", role: "student" },
  { id: "sa8", email: "tanya@demo.com",  password: "demo123", role: "student" },
];

const SEED_STUDENTS = [
  { id: "s1", name: "Aarav Sharma",  roll_number: "01", email: "aarav@demo.com",  year: "SE", branch: "CSE", division: "A", admission_date: "2024-07-01", is_dsy: false },
  { id: "s2", name: "Priya Patel",   roll_number: "02", email: "priya@demo.com",  year: "SE", branch: "CSE", division: "A", admission_date: "2024-07-01", is_dsy: false },
  { id: "s3", name: "Rohan Mehta",   roll_number: "03", email: "rohan@demo.com",  year: "SE", branch: "CSE", division: "A", admission_date: "2024-07-01", is_dsy: false },
  { id: "s4", name: "Sneha Desai",   roll_number: "04", email: "sneha@demo.com",  year: "SE", branch: "CSE", division: "A", admission_date: "2024-07-01", is_dsy: false },
  { id: "s5", name: "Kiran Joshi",   roll_number: "05", email: "kiran@demo.com",  year: "SE", branch: "CSE", division: "A", admission_date: "2024-07-01", is_dsy: false },
  { id: "s6", name: "DSY Ananya",    roll_number: "06", email: "ananya@demo.com", year: "SE", branch: "CSE", division: "A", admission_date: "2024-11-15", is_dsy: true  },
  { id: "s7", name: "Dev Kumar",     roll_number: "07", email: "dev@demo.com",    year: "SE", branch: "CSE", division: "B", admission_date: "2024-07-01", is_dsy: false },
  { id: "s8", name: "Tanya Singh",   roll_number: "08", email: "tanya@demo.com",  year: "SE", branch: "CSE", division: "B", admission_date: "2024-07-01", is_dsy: false },
];

const SEED_TIMETABLE = [
  { id: "tt1", teacher_id: "t1", subject: "Mathematics",     year: "SE", branch: "CSE", division: "A", day: "Monday",    time_slot: "9:00-10:00"  },
  { id: "tt2", teacher_id: "t1", subject: "Data Structures", year: "SE", branch: "CSE", division: "A", day: "Monday",    time_slot: "10:00-11:00" },
  { id: "tt3", teacher_id: "t1", subject: "Mathematics",     year: "SE", branch: "CSE", division: "A", day: "Wednesday", time_slot: "9:00-10:00"  },
  { id: "tt4", teacher_id: "t2", subject: "DBMS",            year: "SE", branch: "CSE", division: "A", day: "Tuesday",   time_slot: "11:00-12:00" },
  { id: "tt5", teacher_id: "t1", subject: "Data Structures", year: "SE", branch: "CSE", division: "B", day: "Tuesday",   time_slot: "11:00-12:00" },
];

const SEED_ATTENDANCE = [
  { id: "ar1", timetable_id: "tt1", teacher_id: "t1", subject: "Mathematics",     year: "SE", branch: "CSE", division: "A", date: "2025-01-06", time_slot: "9:00-10:00",  present_rolls: ["01","02","03","05","06"], absent_rolls: ["04"],             total_students: 6, is_extra: false },
  { id: "ar2", timetable_id: "tt2", teacher_id: "t1", subject: "Data Structures", year: "SE", branch: "CSE", division: "A", date: "2025-01-06", time_slot: "10:00-11:00", present_rolls: ["01","02","04","05"],       absent_rolls: ["03","06"],         total_students: 6, is_extra: false },
  { id: "ar3", timetable_id: "tt1", teacher_id: "t1", subject: "Mathematics",     year: "SE", branch: "CSE", division: "A", date: "2025-01-08", time_slot: "9:00-10:00",  present_rolls: ["01","03","04","05","06"], absent_rolls: ["02"],             total_students: 6, is_extra: false },
  { id: "ar4", timetable_id: "tt2", teacher_id: "t1", subject: "Data Structures", year: "SE", branch: "CSE", division: "A", date: "2025-01-08", time_slot: "10:00-11:00", present_rolls: ["01","02","03","04","05","06"], absent_rolls: [],            total_students: 6, is_extra: false },
  { id: "ar5", timetable_id: "tt4", teacher_id: "t2", subject: "DBMS",            year: "SE", branch: "CSE", division: "A", date: "2025-01-07", time_slot: "11:00-12:00", present_rolls: ["01","03","05"],           absent_rolls: ["02","04","06"],   total_students: 6, is_extra: false },
  { id: "ar6", timetable_id: "tt4", teacher_id: "t2", subject: "DBMS",            year: "SE", branch: "CSE", division: "A", date: "2025-01-14", time_slot: "11:00-12:00", present_rolls: ["02","04"],                absent_rolls: ["01","03","05","06"], total_students: 6, is_extra: false },
];

// ============================================================
// CONSTANTS
// ============================================================
const DAYS     = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"];
const YEARS    = ["FE","SE","TE","BE"];
const BRANCHES = ["CSE","IT","ECE","Mech","Civil"];
const DIVISIONS= ["A","B","C","D"];
const TIME_SLOTS = ["8:00-9:00","9:00-10:00","10:00-11:00","11:00-12:00","12:00-1:00","1:00-2:00","2:00-3:00","3:00-4:00","4:00-5:00"];
const SUBJECTS = ["Mathematics","Data Structures","DBMS","Operating Systems","Networks","Algorithms","Compiler Design","Software Engineering"];
const TODAY_DAY = ["Sunday","Monday","Tuesday","Wednesday","Thursday","Friday","Saturday"][new Date().getDay()];
const genId = () => Math.random().toString(36).slice(2,10);

// ============================================================
// HELPERS
// ============================================================
function calcAttendance(records, roll, admissionDate) {
  const relevant = records.filter(r => r.date >= admissionDate);
  const total   = relevant.length;
  const present = relevant.filter(r => r.present_rolls.includes(roll)).length;
  const pct     = total > 0 ? Math.round(present / total * 100) : 100;
  return { total, present, absent: total - present, pct };
}

function getSubjectStats(allRecords, studentRecord) {
  const { roll_number, year, branch, division, admission_date } = studentRecord;
  const myRecords = allRecords.filter(r => r.year===year && r.branch===branch && r.division===division);
  const subjects  = {};
  myRecords.forEach(r => { if (!subjects[r.subject]) subjects[r.subject] = []; subjects[r.subject].push(r); });
  const result = {};
  Object.entries(subjects).forEach(([sub, recs]) => {
    result[sub] = calcAttendance(recs, roll_number, admission_date);
    result[sub].records = recs;
  });
  return result;
}

// ============================================================
// CONTEXT
// ============================================================
const AppContext = createContext({});

// ============================================================
// REUSABLE PASSWORD INPUT WITH SHOW/HIDE TOGGLE
// ============================================================
function PasswordInput({ value, onChange, placeholder, onKeyDown, className="form-input" }) {
  const [show, setShow] = useState(false);
  return (
    <div className="pw-wrap">
      <input
        className={className}
        type={show ? "text" : "password"}
        value={value}
        onChange={onChange}
        placeholder={placeholder || "••••••••"}
        onKeyDown={onKeyDown}
        autoComplete="off"
      />
      <button
        type="button"
        className="pw-eye"
        onClick={() => setShow(s => !s)}
        tabIndex={-1}
        title={show ? "Hide password" : "Show password"}
      >
        {show ? "🙈" : "👁️"}
      </button>
    </div>
  );
}

// ============================================================
// LOGIN PAGE
// ============================================================
function LoginPage({ onLogin }) {
  const [mode,        setMode]        = useState("login");
  const [role,        setRole]        = useState("teacher");
  const [email,       setEmail]       = useState("");
  const [password,    setPassword]    = useState("");
  const [error,       setError]       = useState("");
  const [success,     setSuccess]     = useState("");
  const [regName,     setRegName]     = useState("");
  const [regEmail,    setRegEmail]    = useState("");
  const [regPassword, setRegPassword] = useState("");
  const [regConfirm,  setRegConfirm]  = useState("");

  const reset = () => { setEmail(""); setPassword(""); setError(""); setSuccess(""); setRegName(""); setRegEmail(""); setRegPassword(""); setRegConfirm(""); };

  const handleLogin = (db) => {
    setError("");
    if (role === "teacher") {
      const t = db.teachers.find(t => t.email.toLowerCase()===email.toLowerCase().trim() && t.password===password);
      if (t) { onLogin({...t}); return; }
    } else {
      const sa = db.studentsAuth.find(s => s.email.toLowerCase()===email.toLowerCase().trim() && s.password===password);
      if (sa) {
        const profile = db.students.find(s => s.email.toLowerCase()===email.toLowerCase().trim());
        if (profile) { onLogin({...sa, name: profile.name}); return; }
        else { setError("Your profile hasn't been created yet. Contact your teacher."); return; }
      }
    }
    setError("Invalid email or password.");
  };

  const handleRegister = (db, setDb) => {
    setError(""); setSuccess("");
    if (!regName.trim())    return setError("Full name is required.");
    if (!regEmail.trim())   return setError("Email is required.");
    if (regPassword.length < 6) return setError("Password must be at least 6 characters.");
    if (regPassword !== regConfirm) return setError("Passwords do not match.");
    if (db.teachers.find(t => t.email.toLowerCase()===regEmail.toLowerCase().trim())) return setError("An account with this email already exists.");
    const newT = { id: genId(), name: regName.trim(), email: regEmail.trim().toLowerCase(), password: regPassword, role: "teacher", department: "", phone: "", college: "" };
    setDb(d => ({...d, teachers: [...d.teachers, newT]}));
    setSuccess("Account created! You can now sign in.");
    reset();
    setTimeout(() => { setMode("login"); setRole("teacher"); }, 1500);
  };

  return (
    <AppContext.Consumer>
      {({ db, setDb }) => (
        <div className="login-page">
          <div className="login-left">
            <div className="login-brand">
              <h1>Attend<span>Ease</span></h1>
              <p>Smart attendance management for modern educational institutions.</p>
              <div className="login-features">
                {["Real-time attendance tracking","Automated % calculation","DSY student support","Excel export with detention highlight","Subject-wise analytics"].map(f => (
                  <div className="login-feature" key={f}><div className="login-feature-dot"/>{f}</div>
                ))}
              </div>
            </div>
          </div>
          <div className="login-right">
            <div className="login-form-box">
              <div style={{display:"flex",marginBottom:"28px",border:"1.5px solid var(--border)",borderRadius:"10px",overflow:"hidden"}}>
                <button style={{flex:1,padding:"11px",background:mode==="login"?"var(--navy)":"transparent",color:mode==="login"?"#fff":"var(--text-muted)",border:"none",cursor:"pointer",fontFamily:"'DM Sans',sans-serif",fontWeight:700,fontSize:"0.875rem",transition:"all 0.15s"}} onClick={()=>{setMode("login");reset();}}>Sign In</button>
                <button style={{flex:1,padding:"11px",background:mode==="register"?"var(--teal)":"transparent",color:mode==="register"?"#fff":"var(--text-muted)",border:"none",cursor:"pointer",fontFamily:"'DM Sans',sans-serif",fontWeight:700,fontSize:"0.875rem",transition:"all 0.15s"}} onClick={()=>{setMode("register");reset();}}>Register as Teacher</button>
              </div>

              {mode==="login" && (
                <>
                  <h2 style={{fontSize:"1.5rem",fontWeight:700,color:"var(--navy)",marginBottom:"4px"}}>Welcome back</h2>
                  <p style={{color:"var(--text-muted)",fontSize:"0.875rem",marginBottom:"24px"}}>Sign in to your AttendEase account</p>
                  <div className="role-tabs">
                    <button className={`role-tab${role==="teacher"?" active":""}`} onClick={()=>setRole("teacher")}>👨‍🏫 Teacher</button>
                    <button className={`role-tab${role==="student"?" active":""}`} onClick={()=>setRole("student")}>👨‍🎓 Student</button>
                  </div>
                  {error   && <div className="alert alert-red">{error}</div>}
                  {success && <div className="alert alert-success">✓ {success}</div>}
                  <div style={{display:"flex",flexDirection:"column",gap:"16px"}}>
                    <div className="form-group"><label className="form-label">Email Address</label><input className="form-input" type="email" placeholder="your@email.com" value={email} onChange={e=>setEmail(e.target.value)} onKeyDown={e=>e.key==="Enter"&&handleLogin(db)} /></div>
                    <div className="form-group"><label className="form-label">Password</label><PasswordInput value={password} onChange={e=>setPassword(e.target.value)} onKeyDown={e=>e.key==="Enter"&&handleLogin(db)} /></div>
                    <button className="btn btn-primary" style={{width:"100%",justifyContent:"center",padding:"12px"}} onClick={()=>handleLogin(db)}>Sign In →</button>
                  </div>
                  <p style={{marginTop:"20px",fontSize:"0.8rem",color:"var(--text-muted)",textAlign:"center"}}>New teacher? <span style={{color:"var(--teal)",cursor:"pointer",fontWeight:600}} onClick={()=>{setMode("register");reset();}}>Create an account</span></p>
                </>
              )}

              {mode==="register" && (
                <>
                  <h2 style={{fontSize:"1.5rem",fontWeight:700,color:"var(--navy)",marginBottom:"4px"}}>Create Teacher Account</h2>
                  <p style={{color:"var(--text-muted)",fontSize:"0.875rem",marginBottom:"24px"}}>Register to start managing attendance</p>
                  {error   && <div className="alert alert-red">{error}</div>}
                  {success && <div className="alert alert-success">✓ {success}</div>}
                  <div style={{display:"flex",flexDirection:"column",gap:"16px"}}>
                    <div className="form-group"><label className="form-label">Full Name</label><input className="form-input" type="text" placeholder="Prof. Your Name" value={regName} onChange={e=>setRegName(e.target.value)} /></div>
                    <div className="form-group"><label className="form-label">Email Address</label><input className="form-input" type="email" placeholder="teacher@college.edu" value={regEmail} onChange={e=>setRegEmail(e.target.value)} /></div>
                    <div className="form-group"><label className="form-label">Password (min 6 chars)</label><PasswordInput value={regPassword} onChange={e=>setRegPassword(e.target.value)} placeholder="Choose a strong password" /></div>
                    <div className="form-group"><label className="form-label">Confirm Password</label><PasswordInput value={regConfirm} onChange={e=>setRegConfirm(e.target.value)} placeholder="Repeat password" onKeyDown={e=>e.key==="Enter"&&handleRegister(db,setDb)} /></div>
                    {regConfirm && <div style={{fontSize:"0.78rem",color:regPassword===regConfirm?"var(--green)":"var(--red)",marginTop:"-8px"}}>{regPassword===regConfirm?"✓ Passwords match":"✗ Passwords do not match"}</div>}
                    <button className="btn btn-primary" style={{width:"100%",justifyContent:"center",padding:"12px"}} onClick={()=>handleRegister(db,setDb)}>Create Account →</button>
                  </div>
                  <p style={{marginTop:"20px",fontSize:"0.8rem",color:"var(--text-muted)",textAlign:"center"}}>Already have an account? <span style={{color:"var(--teal)",cursor:"pointer",fontWeight:600}} onClick={()=>{setMode("login");reset();}}>Sign in</span></p>
                </>
              )}
            </div>
          </div>
        </div>
      )}
    </AppContext.Consumer>
  );
}

// ============================================================
// SIDEBAR
// ============================================================
function Sidebar({ user, activePage, setPage, onLogout, collapsed }) {
  const teacherNav = [
    { id:"teacher-dashboard", label:"Dashboard",        icon:"⊞" },
    { id:"timetable",         label:"Timetable",        icon:"📅" },
    { id:"students",          label:"Students",         icon:"👥" },
    { id:"extra-lecture",     label:"Extra Lecture",    icon:"➕" },
    { id:"edit-attendance",   label:"Edit Attendance",  icon:"✏️" },
    { id:"reports",           label:"Reports & Export", icon:"📊" },
    { id:"profile",           label:"My Profile",       icon:"👤" },
  ];
  const studentNav = [
    { id:"student-dashboard", label:"My Attendance", icon:"📊" },
    { id:"profile",           label:"My Profile",   icon:"👤" },
  ];
  const nav = user.role==="teacher" ? teacherNav : studentNav;
  const initials = (user.name||"U").split(" ").map(n=>n[0]).join("").slice(0,2).toUpperCase();

  return (
    <div className={`sidebar${collapsed?" collapsed":""}`}>
      <div className="sidebar-logo">
        {collapsed
          ? <span style={{fontSize:"1.4rem",fontFamily:"'Playfair Display',serif",color:"var(--teal)",fontWeight:700}}>A</span>
          : <><h1>Attend<span>Ease</span></h1><p>Smart Attendance System</p></>
        }
      </div>
      <div className="sidebar-user" onClick={()=>setPage("profile")} title={collapsed?user.name:""}>
        <div className="user-avatar">{initials}</div>
        {!collapsed && (
          <div className="user-info">
            <p>{user.name}</p>
            <span>{user.role}</span>
            <small>View Profile →</small>
          </div>
        )}
      </div>
      <nav className="sidebar-nav">
        {!collapsed && <div className="nav-section-label">Navigation</div>}
        {nav.map(item => (
          <div key={item.id} className={`nav-item${activePage===item.id?" active":""}`} onClick={()=>setPage(item.id)} title={collapsed?item.label:""}>
            <span style={{width:20,textAlign:"center",fontSize:"1rem"}}>{item.icon}</span>
            {!collapsed && <span className="nav-label">{item.label}</span>}
          </div>
        ))}
      </nav>
      <div className="sidebar-footer">
        <button className="logout-btn" onClick={onLogout} title={collapsed?"Sign Out":""}>
          <span>→</span>
          {!collapsed && <span className="nav-label">Sign Out</span>}
        </button>
      </div>
    </div>
  );
}

// ============================================================
// TEACHER PROFILE PAGE
// ============================================================
function TeacherProfilePage({ user, setUser }) {
  const { db, setDb } = useContext(AppContext);
  const [editing, setEditing]     = useState(false);
  const [pwMode,  setPwMode]      = useState(false);
  const [saved,   setSaved]       = useState(false);

  const teacher = db.teachers.find(t => t.id === user.id) || user;
  const [form, setForm] = useState({ name: teacher.name, department: teacher.department||"", phone: teacher.phone||"", college: teacher.college||"" });
  const [pw, setPw]     = useState({ current:"", newPw:"", confirm:"" });
  const [pwErr, setPwErr] = useState("");

  const saveProfile = () => {
    if (!form.name.trim()) return alert("Name is required");
    setDb(d => ({...d, teachers: d.teachers.map(t => t.id===user.id ? {...t,...form} : t)}));
    setUser(u => ({...u, name: form.name}));
    setEditing(false);
    setSaved(true); setTimeout(()=>setSaved(false), 2000);
  };

  const changePassword = () => {
    setPwErr("");
    const t = db.teachers.find(t=>t.id===user.id);
    if (t.password !== pw.current)      return setPwErr("Current password is incorrect.");
    if (pw.newPw.length < 6)            return setPwErr("New password must be at least 6 characters.");
    if (pw.newPw !== pw.confirm)        return setPwErr("Passwords do not match.");
    setDb(d => ({...d, teachers: d.teachers.map(t => t.id===user.id ? {...t, password: pw.newPw} : t)}));
    setPw({current:"",newPw:"",confirm:""}); setPwMode(false);
    setSaved(true); setTimeout(()=>setSaved(false), 2000);
  };

  const mySubjects = [...new Set(db.timetable.filter(t=>t.teacher_id===user.id).map(t=>t.subject))];
  const myClasses  = [...new Set(db.timetable.filter(t=>t.teacher_id===user.id).map(t=>`${t.year} ${t.branch} Div-${t.division}`))];

  return (
    <div>
      <div className="page-header"><div><h2>My Profile</h2><p>Manage your personal information</p></div></div>
      <div className="page-body">
        {saved && <div className="alert alert-success">✓ Changes saved successfully!</div>}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"20px",marginBottom:"20px"}}>
          {/* Profile Card */}
          <div className="profile-card">
            <div className="profile-banner"/>
            <div className="profile-info">
              <div className="profile-avatar-big">{(teacher.name||"T").split(" ").map(n=>n[0]).join("").slice(0,2).toUpperCase()}</div>
              {!editing ? (
                <>
                  <h3 style={{textAlign:"center",fontSize:"1.3rem",fontWeight:700,marginBottom:"4px"}}>{teacher.name}</h3>
                  <p style={{textAlign:"center",color:"var(--text-muted)",marginBottom:"20px",fontSize:"0.875rem"}}>{teacher.email}</p>
                  <div className="profile-field"><label>Department</label><span>{teacher.department||"—"}</span></div>
                  <div className="profile-field"><label>Phone</label><span>{teacher.phone||"—"}</span></div>
                  <div className="profile-field"><label>College / Institution</label><span>{teacher.college||"—"}</span></div>
                  <div className="profile-field"><label>Role</label><span><span className="badge badge-teal">Teacher</span></span></div>
                  <div style={{marginTop:"20px",display:"flex",gap:"10px"}}>
                    <button className="btn btn-primary" onClick={()=>setEditing(true)}>✏️ Edit Profile</button>
                    <button className="btn btn-outline" onClick={()=>setPwMode(true)}>🔒 Change Password</button>
                  </div>
                </>
              ) : (
                <>
                  <h3 style={{textAlign:"center",marginBottom:"20px",fontSize:"1.1rem",fontWeight:700}}>Edit Profile</h3>
                  <div style={{display:"flex",flexDirection:"column",gap:"14px"}}>
                    <div className="form-group"><label className="form-label">Full Name</label><input className="form-input" value={form.name} onChange={e=>setForm({...form,name:e.target.value})} /></div>
                    <div className="form-group"><label className="form-label">Department</label><input className="form-input" value={form.department} onChange={e=>setForm({...form,department:e.target.value})} placeholder="e.g. Computer Science" /></div>
                    <div className="form-group"><label className="form-label">Phone</label><input className="form-input" value={form.phone} onChange={e=>setForm({...form,phone:e.target.value})} placeholder="10-digit mobile" /></div>
                    <div className="form-group"><label className="form-label">College / Institution</label><input className="form-input" value={form.college} onChange={e=>setForm({...form,college:e.target.value})} placeholder="College name" /></div>
                    <div style={{display:"flex",gap:"10px"}}>
                      <button className="btn btn-primary" onClick={saveProfile}>Save</button>
                      <button className="btn btn-outline" onClick={()=>{setEditing(false);setForm({name:teacher.name,department:teacher.department||"",phone:teacher.phone||"",college:teacher.college||""});}}>Cancel</button>
                    </div>
                  </div>
                </>
              )}
            </div>
          </div>

          {/* Stats + Password */}
          <div style={{display:"flex",flexDirection:"column",gap:"16px"}}>
            <div className="card">
              <div className="card-header"><h3>Teaching Overview</h3></div>
              <div className="card-body">
                <div className="stats-grid" style={{marginBottom:0}}>
                  <div className="stat-card" style={{"--accent":"var(--teal)"}}><div className="stat-label">Subjects</div><div className="stat-value">{mySubjects.length}</div></div>
                  <div className="stat-card" style={{"--accent":"#8b5cf6"}}><div className="stat-label">Classes</div><div className="stat-value">{myClasses.length}</div></div>
                  <div className="stat-card" style={{"--accent":"#22c55e"}}><div className="stat-label">Records</div><div className="stat-value">{db.attendance.filter(r=>r.teacher_id===user.id).length}</div></div>
                </div>
              </div>
            </div>

            <div className="card">
              <div className="card-header"><h3>Subjects Teaching</h3></div>
              <div className="card-body">
                <div style={{display:"flex",flexWrap:"wrap",gap:"8px"}}>
                  {mySubjects.length===0 ? <span style={{color:"var(--text-muted)",fontSize:"0.875rem"}}>No subjects yet</span> : mySubjects.map(s=><span key={s} className="badge badge-blue">{s}</span>)}
                </div>
              </div>
            </div>

            {pwMode && (
              <div className="card">
                <div className="card-header"><h3>Change Password</h3><button className="modal-close" onClick={()=>{setPwMode(false);setPwErr("");}}>✕</button></div>
                <div className="card-body">
                  {pwErr && <div className="alert alert-red">{pwErr}</div>}
                  <div style={{display:"flex",flexDirection:"column",gap:"12px"}}>
                    <div className="form-group"><label className="form-label">Current Password</label><PasswordInput value={pw.current} onChange={e=>setPw({...pw,current:e.target.value})} placeholder="Current password" /></div>
                    <div className="form-group"><label className="form-label">New Password</label><PasswordInput value={pw.newPw} onChange={e=>setPw({...pw,newPw:e.target.value})} placeholder="New password (min 6 chars)" /></div>
                    <div className="form-group"><label className="form-label">Confirm New Password</label><PasswordInput value={pw.confirm} onChange={e=>setPw({...pw,confirm:e.target.value})} placeholder="Repeat new password" /></div>
                    <button className="btn btn-primary btn-sm" onClick={changePassword}>Update Password</button>
                  </div>
                </div>
              </div>
            )}
          </div>
        </div>
      </div>
    </div>
  );
}

// ============================================================
// STUDENT PROFILE PAGE
// ============================================================
function StudentProfilePage({ user }) {
  const { db, setDb } = useContext(AppContext);
  const [pwMode,  setPwMode]  = useState(false);
  const [pwErr,   setPwErr]   = useState("");
  const [saved,   setSaved]   = useState(false);
  const [pw, setPw] = useState({ current:"", newPw:"", confirm:"" });

  const studentRecord = db.students.find(s=>s.email===user.email);
  if (!studentRecord) return <div className="page-body"><div className="alert alert-warning">Profile not found. Contact your teacher.</div></div>;

  const subjectStats  = getSubjectStats(db.attendance, studentRecord);
  const subjects      = Object.entries(subjectStats);
  const totalClasses  = subjects.reduce((a,[,v])=>a+v.total,0);
  const totalPresent  = subjects.reduce((a,[,v])=>a+v.present,0);
  const overallPct    = totalClasses > 0 ? Math.round(totalPresent/totalClasses*100) : 100;
  const initials      = studentRecord.name.split(" ").map(n=>n[0]).join("").slice(0,2).toUpperCase();

  const changePassword = () => {
    setPwErr("");
    const sa = db.studentsAuth.find(s=>s.email===user.email);
    if (sa.password !== pw.current)  return setPwErr("Current password is incorrect.");
    if (pw.newPw.length < 6)         return setPwErr("New password must be at least 6 characters.");
    if (pw.newPw !== pw.confirm)     return setPwErr("Passwords do not match.");
    setDb(d => ({...d, studentsAuth: d.studentsAuth.map(s => s.email===user.email ? {...s, password: pw.newPw} : s)}));
    setPw({current:"",newPw:"",confirm:""}); setPwMode(false);
    setSaved(true); setTimeout(()=>setSaved(false), 2000);
  };

  return (
    <div>
      <div className="page-header"><div><h2>My Profile</h2><p>Your personal information and attendance overview</p></div></div>
      <div className="page-body">
        {saved && <div className="alert alert-success">✓ Password updated successfully!</div>}
        <div style={{display:"grid",gridTemplateColumns:"1fr 1fr",gap:"20px"}}>
          {/* Profile Card */}
          <div className="profile-card">
            <div className="profile-banner"/>
            <div className="profile-info">
              <div className="profile-avatar-big">{initials}</div>
              <h3 style={{textAlign:"center",fontSize:"1.3rem",fontWeight:700,marginBottom:"4px"}}>{studentRecord.name}</h3>
              <p style={{textAlign:"center",color:"var(--text-muted)",marginBottom:"4px",fontSize:"0.875rem"}}>{studentRecord.email}</p>
              <p style={{textAlign:"center",marginBottom:"20px"}}>{studentRecord.is_dsy && <span className="dsy-badge">DSY Student</span>}</p>
              <div className="profile-field"><label>Roll Number</label><span><strong style={{fontSize:"1.1rem"}}>#{studentRecord.roll_number}</strong></span></div>
              <div className="profile-field"><label>Year</label><span>{studentRecord.year}</span></div>
              <div className="profile-field"><label>Branch</label><span>{studentRecord.branch}</span></div>
              <div className="profile-field"><label>Division</label><span>{studentRecord.division}</span></div>
              <div className="profile-field"><label>Admission Date</label><span>{studentRecord.admission_date}</span></div>
              <div className="profile-field"><label>Student Type</label><span>{studentRecord.is_dsy ? <span className="dsy-badge">DSY (Late Admission)</span> : <span className="badge badge-teal">Regular</span>}</span></div>
              <div style={{marginTop:"20px"}}>
                <button className="btn btn-outline" onClick={()=>setPwMode(!pwMode)}>🔒 Change Password</button>
              </div>
              {pwMode && (
                <div style={{marginTop:"16px",padding:"16px",background:"var(--surface2)",borderRadius:"10px"}}>
                  {pwErr && <div className="alert alert-red">{pwErr}</div>}
                  <div style={{display:"flex",flexDirection:"column",gap:"12px"}}>
                    <div className="form-group"><label className="form-label">Current Password</label><PasswordInput value={pw.current} onChange={e=>setPw({...pw,current:e.target.value})} placeholder="Current password" /></div>
                    <div className="form-group"><label className="form-label">New Password</label><PasswordInput value={pw.newPw} onChange={e=>setPw({...pw,newPw:e.target.value})} placeholder="New password (min 6 chars)" /></div>
                    <div className="form-group"><label className="form-label">Confirm New Password</label><PasswordInput value={pw.confirm} onChange={e=>setPw({...pw,confirm:e.target.value})} placeholder="Repeat new password" /></div>
                    <div style={{display:"flex",gap:"8px"}}>
                      <button className="btn btn-primary btn-sm" onClick={changePassword}>Update</button>
                      <button className="btn btn-outline btn-sm" onClick={()=>{setPwMode(false);setPwErr("");}}>Cancel</button>
                    </div>
                  </div>
                </div>
              )}
            </div>
          </div>

          {/* Attendance Summary */}
          <div style={{display:"flex",flexDirection:"column",gap:"16px"}}>
            <div className="stats-grid" style={{marginBottom:0}}>
              <div className="stat-card" style={{"--accent":overallPct>=75?"var(--teal)":"var(--red)"}}>
                <div className="stat-label">Overall %</div>
                <div className="stat-value" style={{color:overallPct>=75?"var(--teal)":"var(--red)"}}>{overallPct}%</div>
                <div style={{marginTop:"8px"}}><div className="progress-bar"><div className="progress-fill" style={{width:`${overallPct}%`,background:overallPct>=75?"var(--green)":"var(--red)"}}/></div></div>
              </div>
              <div className="stat-card"><div className="stat-label">Attended</div><div className="stat-value">{totalPresent}</div><div className="stat-sub">of {totalClasses}</div></div>
            </div>
            <div className="card">
              <div className="card-header"><h3>Subject-wise Attendance</h3></div>
              <div className="card-body" style={{display:"flex",flexDirection:"column",gap:"12px"}}>
                {subjects.length===0 ? <p style={{color:"var(--text-muted)",fontSize:"0.875rem"}}>No records yet</p> : subjects.map(([sub, data]) => {
                  const color = data.pct>=75?"var(--green)":data.pct>=60?"var(--amber)":"var(--red)";
                  return (
                    <div key={sub}>
                      <div style={{display:"flex",justifyContent:"space-between",marginBottom:"4px",fontSize:"0.85rem"}}>
                        <span style={{fontWeight:600}}>{sub}</span>
                        <span style={{color,fontWeight:700}}>{data.pct}% <span style={{color:"var(--text-muted)",fontWeight:400,fontSize:"0.75rem"}}>({data.present}/{data.total})</span></span>
                      </div>
                      <div className="progress-bar"><div className="progress-fill" style={{width:`${data.pct}%`,background:color}}/></div>
                    </div>
                  );
                })}
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
}

// ============================================================
// TEACHER DASHBOARD
// ============================================================
function TeacherDashboard({ user, setPage, setPageData }) {
  const { db } = useContext(AppContext);
  const todayStr  = new Date().toISOString().split("T")[0];
  const mySlots   = db.timetable.filter(t => t.teacher_id===user.id && t.day===TODAY_DAY);
  const myRecords = db.attendance.filter(r => r.teacher_id===user.id);

  return (
    <div>
      <div className="page-header"><div><h2>Teacher Dashboard</h2><p>{new Date().toLocaleDateString("en-IN",{weekday:"long",year:"numeric",month:"long",day:"numeric"})}</p></div></div>
      <div className="page-body">
        <div className="stats-grid">
          <div className="stat-card" style={{"--accent":"var(--teal)"}}><div className="stat-label">Today's Lectures</div><div className="stat-value">{mySlots.length}</div><div className="stat-sub">{TODAY_DAY}</div></div>
          <div className="stat-card" style={{"--accent":"#22c55e"}}><div className="stat-label">Marked Today</div><div className="stat-value">{myRecords.filter(r=>r.date===todayStr).length}</div><div className="stat-sub">of {mySlots.length} lectures</div></div>
          <div className="stat-card" style={{"--accent":"#f59e0b"}}><div className="stat-label">My Subjects</div><div className="stat-value">{[...new Set(db.timetable.filter(t=>t.teacher_id===user.id).map(t=>t.subject))].length}</div></div>
          <div className="stat-card" style={{"--accent":"#8b5cf6"}}><div className="stat-label">Total Records</div><div className="stat-value">{myRecords.length}</div></div>
        </div>
        <div className="card">
          <div className="card-header"><h3>Today's Schedule — {TODAY_DAY}</h3></div>
          <div className="card-body">
            {mySlots.length===0 ? <div className="empty-state"><div className="empty-icon">🎉</div><h3>No lectures today!</h3></div>
            : mySlots.map(slot => {
              const marked = db.attendance.find(r=>r.timetable_id===slot.id&&r.date===todayStr);
              return (
                <div className="lecture-row" key={slot.id}>
                  <div><strong style={{fontSize:"0.9rem"}}>{slot.subject}</strong><p style={{fontSize:"0.78rem",color:"var(--text-muted)",marginTop:"2px"}}>{slot.year} {slot.branch} Div-{slot.division} • {slot.time_slot}</p></div>
                  <div style={{display:"flex",gap:"8px",alignItems:"center"}}>
                    {marked ? <span className="badge badge-green">✓ Marked</span> : <span className="badge badge-amber">Pending</span>}
                    <button className="btn btn-primary btn-sm" onClick={()=>{setPageData({slot,date:todayStr});setPage("mark-attendance");}}>{marked?"Edit":"Mark"}</button>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
        <div style={{marginTop:"20px"}} className="card">
          <div className="card-header"><h3>Recent Attendance Records</h3></div>
          <div className="table-wrap">
            <table>
              <thead><tr><th>Date</th><th>Subject</th><th>Class</th><th>Present</th><th>Absent</th><th>%</th></tr></thead>
              <tbody>
                {myRecords.slice().reverse().slice(0,8).map(r=>(
                  <tr key={r.id}><td>{r.date}</td><td><strong>{r.subject}</strong></td><td>{r.year} {r.branch} {r.division}</td><td><span className="badge badge-green">{r.present_rolls.length}</span></td><td><span className="badge badge-red">{r.absent_rolls.length}</span></td><td>{r.total_students>0?`${Math.round(r.present_rolls.length/r.total_students*100)}%`:"—"}</td></tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}

// ============================================================
// TIMETABLE PAGE
// ============================================================
function TimetablePage({ user }) {
  const { db, setDb } = useContext(AppContext);
  const [showForm, setShowForm] = useState(false);
  const [editId,   setEditId]   = useState(null);
  const [form, setForm] = useState({ subject:"", year:"SE", branch:"CSE", division:"A", day:"Monday", time_slot:"9:00-10:00" });
  const mySlots = db.timetable.filter(t=>t.teacher_id===user.id);

  const save = () => {
    if (!form.subject) return alert("Please enter a subject");
    if (editId) { setDb(d=>({...d,timetable:d.timetable.map(t=>t.id===editId?{...t,...form}:t)})); setEditId(null); }
    else        { setDb(d=>({...d,timetable:[...d.timetable,{id:genId(),...form,teacher_id:user.id}]})); }
    setForm({subject:"",year:"SE",branch:"CSE",division:"A",day:"Monday",time_slot:"9:00-10:00"}); setShowForm(false);
  };
  const del = id=>{ if(window.confirm("Delete this slot?")) setDb(d=>({...d,timetable:d.timetable.filter(t=>t.id!==id)})); };

  return (
    <div>
      <div className="page-header"><div><h2>Timetable</h2><p>Manage your weekly lecture schedule</p></div><button className="btn btn-primary" onClick={()=>{setEditId(null);setShowForm(true);}}>+ Add Slot</button></div>
      <div className="page-body">
        {showForm && (
          <div className="card" style={{marginBottom:"20px"}}>
            <div className="card-header"><h3>{editId?"Edit Slot":"New Lecture Slot"}</h3><button className="modal-close" onClick={()=>setShowForm(false)}>✕</button></div>
            <div className="card-body">
              <div className="form-grid">
                <div className="form-group"><label className="form-label">Subject</label><input className="form-input" list="subj-list" value={form.subject} onChange={e=>setForm({...form,subject:e.target.value})} placeholder="Subject name"/><datalist id="subj-list">{SUBJECTS.map(s=><option key={s} value={s}/>)}</datalist></div>
                {[["year",YEARS],["branch",BRANCHES],["division",DIVISIONS],["day",DAYS],["time_slot",TIME_SLOTS]].map(([f,opts])=>(
                  <div className="form-group" key={f}><label className="form-label">{f.replace("_"," ")}</label><select className="form-input" value={form[f]} onChange={e=>setForm({...form,[f]:e.target.value})}>{opts.map(o=><option key={o}>{o}</option>)}</select></div>
                ))}
              </div>
              <div className="form-actions"><button className="btn btn-primary" onClick={save}>Save Slot</button><button className="btn btn-outline" onClick={()=>setShowForm(false)}>Cancel</button></div>
            </div>
          </div>
        )}
        {DAYS.map(day=>{
          const slots=mySlots.filter(s=>s.day===day); if(!slots.length) return null;
          return (
            <div key={day} style={{marginBottom:"16px"}} className="card">
              <div className="card-header"><h3>{day}</h3><span className="badge badge-teal">{slots.length} lecture{slots.length>1?"s":""}</span></div>
              <div className="table-wrap"><table><thead><tr><th>Time</th><th>Subject</th><th>Year</th><th>Branch</th><th>Division</th><th>Actions</th></tr></thead>
                <tbody>{slots.map(s=>(
                  <tr key={s.id}><td>{s.time_slot}</td><td><strong>{s.subject}</strong></td><td>{s.year}</td><td>{s.branch}</td><td>Div-{s.division}</td>
                    <td><div style={{display:"flex",gap:"6px"}}><button className="btn btn-outline btn-sm" onClick={()=>{setForm({...s});setEditId(s.id);setShowForm(true);}}>Edit</button><button className="btn btn-danger btn-sm" onClick={()=>del(s.id)}>Delete</button></div></td>
                  </tr>
                ))}</tbody>
              </table></div>
            </div>
          );
        })}
        {mySlots.length===0&&!showForm&&<div className="empty-state card card-body"><div className="empty-icon">📅</div><h3>No slots yet</h3></div>}
      </div>
    </div>
  );
}

// ============================================================
// MANAGE STUDENTS PAGE
// ============================================================
function ManageStudentsPage() {
  const { db, setDb } = useContext(AppContext);
  const [filterYear,   setFilterYear]   = useState("All");
  const [filterBranch, setFilterBranch] = useState("All");
  const [filterDiv,    setFilterDiv]    = useState("All");
  const [search,       setSearch]       = useState("");
  const [showForm,     setShowForm]     = useState(false);
  const [editId,       setEditId]       = useState(null);
  const [originalEmail,setOriginalEmail]= useState("");
  const [form, setForm] = useState({ name:"", roll_number:"", email:"", password:"", year:"SE", branch:"CSE", division:"A", admission_date: new Date().toISOString().split("T")[0], is_dsy: false });

  const filtered = db.students.filter(s=>
    (filterYear==="All"||s.year===filterYear)&&(filterBranch==="All"||s.branch===filterBranch)&&
    (filterDiv==="All"||s.division===filterDiv)&&(s.name.toLowerCase().includes(search.toLowerCase())||s.roll_number.includes(search))
  );

  const save = () => {
    if (!form.name||!form.roll_number||!form.email) return alert("Name, Roll Number, and Email are required");
    if (editId) {
      setDb(d=>({...d,
        students: d.students.map(s=>s.id===editId?{...s,...form,password:undefined}:s),
        studentsAuth: d.studentsAuth.map(sa=>sa.email===originalEmail?{...sa,email:form.email,password:form.password||sa.password}:sa),
      }));
      setEditId(null); setOriginalEmail("");
    } else {
      if (!form.password) return alert("Password is required for new student");
      const existing = db.studentsAuth.find(sa=>sa.email===form.email);
      setDb(d=>({...d,
        students:[...d.students,{id:genId(),name:form.name,roll_number:form.roll_number,email:form.email,year:form.year,branch:form.branch,division:form.division,admission_date:form.admission_date,is_dsy:form.is_dsy}],
        studentsAuth: existing?d.studentsAuth:[...d.studentsAuth,{id:genId(),email:form.email,password:form.password,role:"student"}],
      }));
    }
    setForm({name:"",roll_number:"",email:"",password:"",year:"SE",branch:"CSE",division:"A",admission_date:new Date().toISOString().split("T")[0],is_dsy:false});
    setShowForm(false);
  };

  const del = id=>{ if(window.confirm("Delete student?")){ const s=db.students.find(s=>s.id===id); setDb(d=>({...d,students:d.students.filter(s=>s.id!==id),studentsAuth:d.studentsAuth.filter(sa=>sa.email!==s.email)})); }};
  const startEdit = s=>{ const sa=db.studentsAuth.find(sa=>sa.email===s.email); setOriginalEmail(s.email); setForm({...s,password:sa?.password||""}); setEditId(s.id); setShowForm(true); };

  return (
    <div>
      <div className="page-header"><div><h2>Manage Students</h2><p>{db.students.length} students registered</p></div><button className="btn btn-primary" onClick={()=>{setEditId(null);setShowForm(true);}}>+ Add Student</button></div>
      <div className="page-body">
        {showForm&&(
          <div className="card" style={{marginBottom:"20px"}}>
            <div className="card-header"><h3>{editId?"Edit Student":"Add New Student"}</h3><button className="modal-close" onClick={()=>setShowForm(false)}>✕</button></div>
            <div className="card-body">
              <div className="form-grid">
                <div className="form-group"><label className="form-label">Full Name</label><input className="form-input" value={form.name} onChange={e=>setForm({...form,name:e.target.value})} placeholder="Student full name"/></div>
                <div className="form-group"><label className="form-label">Roll Number</label><input className="form-input" value={form.roll_number} onChange={e=>setForm({...form,roll_number:e.target.value})} placeholder="e.g. 01"/></div>
                <div className="form-group"><label className="form-label">Email (Login ID)</label><input className="form-input" type="email" value={form.email} onChange={e=>setForm({...form,email:e.target.value})} placeholder="student@email.com"/></div>
                <div className="form-group"><label className="form-label">Password {editId?"(blank = keep)":"(required)"}</label><PasswordInput value={form.password} onChange={e=>setForm({...form,password:e.target.value})} placeholder={editId?"Leave blank to keep":"Set login password"} /></div>
                {[["year",YEARS],["branch",BRANCHES],["division",DIVISIONS]].map(([f,opts])=>(
                  <div className="form-group" key={f}><label className="form-label">{f}</label><select className="form-input" value={form[f]} onChange={e=>setForm({...form,[f]:e.target.value})}>{opts.map(o=><option key={o}>{o}</option>)}</select></div>
                ))}
                <div className="form-group"><label className="form-label">Admission Date</label><input className="form-input" type="date" value={form.admission_date} onChange={e=>setForm({...form,admission_date:e.target.value})}/></div>
                <div className="form-group"><label className="form-label">Student Type</label><select className="form-input" value={form.is_dsy?"dsy":"regular"} onChange={e=>setForm({...form,is_dsy:e.target.value==="dsy"})}><option value="regular">Regular</option><option value="dsy">DSY (Late Admission)</option></select></div>
              </div>
              <div className="form-actions"><button className="btn btn-primary" onClick={save}>Save Student</button><button className="btn btn-outline" onClick={()=>setShowForm(false)}>Cancel</button></div>
            </div>
          </div>
        )}
        <div className="filter-bar">
          <input className="form-input" style={{width:"220px"}} placeholder="Search name or roll…" value={search} onChange={e=>setSearch(e.target.value)}/>
          {[["Year",["All",...YEARS],filterYear,setFilterYear],["Branch",["All",...BRANCHES],filterBranch,setFilterBranch],["Division",["All",...DIVISIONS],filterDiv,setFilterDiv]].map(([l,o,v,s])=>(
            <select key={l} className="form-input" style={{width:"130px"}} value={v} onChange={e=>s(e.target.value)}>{o.map(x=><option key={x}>{x}</option>)}</select>
          ))}
        </div>
        <div className="table-wrap"><table>
          <thead><tr><th>Roll</th><th>Name</th><th>Email</th><th>Year</th><th>Branch</th><th>Div</th><th>Admission</th><th>Type</th><th>Actions</th></tr></thead>
          <tbody>
            {filtered.length===0?<tr><td colSpan={9} style={{textAlign:"center",padding:"32px",color:"var(--text-muted)"}}>No students found</td></tr>
            :filtered.map(s=>(
              <tr key={s.id}>
                <td><strong>{s.roll_number}</strong></td><td>{s.name}</td><td style={{color:"var(--text-muted)",fontSize:"0.82rem"}}>{s.email}</td>
                <td>{s.year}</td><td>{s.branch}</td><td>{s.division}</td><td style={{fontSize:"0.82rem"}}>{s.admission_date}</td>
                <td>{s.is_dsy?<span className="dsy-badge">DSY</span>:<span className="badge badge-teal">Regular</span>}</td>
                <td><div style={{display:"flex",gap:"6px"}}><button className="btn btn-outline btn-sm" onClick={()=>startEdit(s)}>Edit</button><button className="btn btn-danger btn-sm" onClick={()=>del(s.id)}>Delete</button></div></td>
              </tr>
            ))}
          </tbody>
        </table></div>
      </div>
    </div>
  );
}

// ============================================================
// MARK ATTENDANCE PAGE
// ============================================================
function MarkAttendancePage({ user, pageData, isExtra=false, setPage }) {
  const { db, setDb } = useContext(AppContext);
  const today = new Date().toISOString().split("T")[0];
  const slot  = pageData?.slot;

  const [form, setForm] = useState({ subject:slot?.subject||"", year:slot?.year||"SE", branch:slot?.branch||"CSE", division:slot?.division||"A", date:pageData?.date||today, time_slot:slot?.time_slot||"9:00-10:00" });
  const existingRecord  = slot ? db.attendance.find(r=>r.timetable_id===slot.id&&r.date===form.date) : null;

  const [attendance, setAttendance] = useState(()=>{
    const a={};
    db.students.filter(s=>s.year===form.year&&s.branch===form.branch&&s.division===form.division)
      .forEach(s=>{a[s.roll_number]=existingRecord?(existingRecord.present_rolls.includes(s.roll_number)?"present":"absent"):"present";});
    return a;
  });

  useEffect(()=>{ const a={}; db.students.filter(s=>s.year===form.year&&s.branch===form.branch&&s.division===form.division).forEach(s=>{a[s.roll_number]="present";}); setAttendance(a); },[form.year,form.branch,form.division]);

  const [saved, setSaved] = useState(false);
  const cur = db.students.filter(s=>s.year===form.year&&s.branch===form.branch&&s.division===form.division);
  const presentRolls = cur.filter(s=>attendance[s.roll_number]==="present").map(s=>s.roll_number);
  const absentRolls  = cur.filter(s=>attendance[s.roll_number]==="absent").map(s=>s.roll_number);

  const save = ()=>{
    if (!form.subject) return alert("Please fill in subject");
    const record = { id:existingRecord?.id||genId(), timetable_id:slot?.id||null, teacher_id:user.id, subject:form.subject, year:form.year, branch:form.branch, division:form.division, date:form.date, time_slot:form.time_slot, present_rolls:presentRolls, absent_rolls:absentRolls, total_students:cur.length, is_extra:isExtra };
    if (existingRecord) { setDb(d=>({...d,attendance:d.attendance.map(r=>r.id===record.id?record:r)})); }
    else { setDb(d=>({...d,attendance:[...d.attendance,record]})); }
    setSaved(true); setTimeout(()=>{setSaved(false);setPage("teacher-dashboard");},1500);
  };

  return (
    <div>
      <div className="page-header"><div><h2>{isExtra?"Extra Lecture":"Mark Attendance"}</h2><p>{slot?`${slot.subject} — ${slot.time_slot}`:"Fill in lecture details"}</p></div><button className="btn btn-outline" onClick={()=>setPage("teacher-dashboard")}>← Back</button></div>
      <div className="page-body">
        {saved&&<div className="alert alert-success">✓ Attendance saved!</div>}
        <div className="card" style={{marginBottom:"20px"}}>
          <div className="card-body">
            <div className="form-grid">
              <div className="form-group"><label className="form-label">Subject</label><input className="form-input" list="subj-att" value={form.subject} onChange={e=>setForm({...form,subject:e.target.value})} readOnly={!!slot}/><datalist id="subj-att">{SUBJECTS.map(s=><option key={s} value={s}/>)}</datalist></div>
              <div className="form-group"><label className="form-label">Date</label><input className="form-input" type="date" value={form.date} onChange={e=>setForm({...form,date:e.target.value})}/></div>
              {[["year",YEARS],["branch",BRANCHES],["division",DIVISIONS],["time_slot",TIME_SLOTS]].map(([f,opts])=>(
                <div className="form-group" key={f}><label className="form-label">{f.replace("_"," ")}</label><select className="form-input" value={form[f]} onChange={e=>setForm({...form,[f]:e.target.value})} disabled={!!slot&&f!=="time_slot"}>{opts.map(o=><option key={o}>{o}</option>)}</select></div>
              ))}
            </div>
          </div>
        </div>
        <div className="card">
          <div className="card-header"><h3>Students ({cur.length})</h3>
            <div style={{display:"flex",gap:"8px"}}>
              <button className="btn btn-green btn-sm" onClick={()=>{const a={};cur.forEach(s=>a[s.roll_number]="present");setAttendance(a);}}>All Present</button>
              <button className="btn btn-danger btn-sm" onClick={()=>{const a={};cur.forEach(s=>a[s.roll_number]="absent");setAttendance(a);}}>All Absent</button>
            </div>
          </div>
          <div className="card-body">
            {cur.length===0?<div className="empty-state"><div className="empty-icon">👥</div><h3>No students in this class</h3></div>
            :<>
              <div style={{display:"flex",gap:"20px",marginBottom:"16px",fontSize:"0.8rem"}}>
                <span>🟢 Present: <strong style={{color:"var(--green)"}}>{presentRolls.length}</strong></span>
                <span>🔴 Absent: <strong style={{color:"var(--red)"}}>{absentRolls.length}</strong></span>
                <span>📊 {cur.length>0?`${Math.round(presentRolls.length/cur.length*100)}%`:"—"}</span>
              </div>
              <div className="roll-grid">
                {cur.map(s=>(
                  <div key={s.id} className={`roll-chip ${attendance[s.roll_number]||"neutral"}`} onClick={()=>setAttendance(a=>({...a,[s.roll_number]:a[s.roll_number]==="present"?"absent":"present"}))} title={s.name}>
                    <span>{s.roll_number}</span><span className="chip-name">{s.name.split(" ")[0]}</span>
                  </div>
                ))}
              </div>
              <p style={{marginTop:"14px",fontSize:"0.78rem",color:"var(--text-muted)"}}>Click a student to toggle Present ↔ Absent</p>
            </>}
          </div>
          <div style={{padding:"16px 22px",borderTop:"1px solid var(--border)",display:"flex",gap:"10px"}}><button className="btn btn-primary" onClick={save}>💾 Save Attendance</button></div>
        </div>
      </div>
    </div>
  );
}

// ============================================================
// EDIT ATTENDANCE PAGE
// ============================================================
function EditAttendancePage({ user }) {
  const { db, setDb } = useContext(AppContext);
  const [editRecord, setEditRecord] = useState(null);
  const [attEdit,    setAttEdit]    = useState({});
  const myRecords = db.attendance.filter(r=>r.teacher_id===user.id).slice().reverse();

  const openEdit = r=>{ const students=db.students.filter(s=>s.year===r.year&&s.branch===r.branch&&s.division===r.division); const a={}; students.forEach(s=>{a[s.roll_number]=r.present_rolls.includes(s.roll_number)?"present":"absent";}); setAttEdit(a); setEditRecord(r); };
  const saveEdit = ()=>{ const students=db.students.filter(s=>s.year===editRecord.year&&s.branch===editRecord.branch&&s.division===editRecord.division); const p=students.filter(s=>attEdit[s.roll_number]==="present").map(s=>s.roll_number); const ab=students.filter(s=>attEdit[s.roll_number]==="absent").map(s=>s.roll_number); setDb(d=>({...d,attendance:d.attendance.map(r=>r.id===editRecord.id?{...r,present_rolls:p,absent_rolls:ab}:r)})); setEditRecord(null); };

  return (
    <div>
      <div className="page-header"><div><h2>Edit Attendance</h2><p>Modify past attendance records (e.g. valid absence)</p></div></div>
      <div className="page-body">
        <div className="alert alert-info">ℹ️ Use this to grant attendance to students who had a valid reason for absence.</div>
        <div className="table-wrap"><table>
          <thead><tr><th>Date</th><th>Subject</th><th>Class</th><th>Time</th><th>Present</th><th>Absent</th><th>Type</th><th>Action</th></tr></thead>
          <tbody>
            {myRecords.length===0?<tr><td colSpan={8} style={{textAlign:"center",padding:"32px",color:"var(--text-muted)"}}>No records</td></tr>
            :myRecords.map(r=>(
              <tr key={r.id}><td>{r.date}</td><td><strong>{r.subject}</strong></td><td>{r.year} {r.branch} {r.division}</td><td>{r.time_slot}</td>
                <td><span className="badge badge-green">{r.present_rolls.length}</span></td><td><span className="badge badge-red">{r.absent_rolls.length}</span></td>
                <td>{r.is_extra?<span className="badge badge-amber">Extra</span>:<span className="badge badge-blue">Regular</span>}</td>
                <td><button className="btn btn-outline btn-sm" onClick={()=>openEdit(r)}>Edit</button></td>
              </tr>
            ))}
          </tbody>
        </table></div>
        {editRecord&&(
          <div className="modal-overlay" onClick={e=>e.target===e.currentTarget&&setEditRecord(null)}>
            <div className="modal">
              <div className="modal-header"><h3>Edit: {editRecord.subject} — {editRecord.date}</h3><button className="modal-close" onClick={()=>setEditRecord(null)}>✕</button></div>
              <p style={{fontSize:"0.8rem",color:"var(--text-muted)",marginBottom:"16px"}}>{editRecord.year} {editRecord.branch} Div-{editRecord.division} • {editRecord.time_slot}</p>
              <div className="roll-grid">
                {db.students.filter(s=>s.year===editRecord.year&&s.branch===editRecord.branch&&s.division===editRecord.division).map(s=>(
                  <div key={s.id} className={`roll-chip ${attEdit[s.roll_number]||"neutral"}`} onClick={()=>setAttEdit(a=>({...a,[s.roll_number]:a[s.roll_number]==="present"?"absent":"present"}))} title={s.name}>
                    <span>{s.roll_number}</span><span className="chip-name">{s.name.split(" ")[0]}</span>
                  </div>
                ))}
              </div>
              <div style={{marginTop:"20px",display:"flex",gap:"10px"}}><button className="btn btn-primary" onClick={saveEdit}>Save Changes</button><button className="btn btn-outline" onClick={()=>setEditRecord(null)}>Cancel</button></div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}

// ============================================================
// REPORTS & EXCEL EXPORT PAGE  ← FIXED
// ============================================================
function ReportsPage() {
  const { db } = useContext(AppContext);
  const [filterYear,   setFilterYear]   = useState("SE");
  const [filterBranch, setFilterBranch] = useState("CSE");
  const [filterDiv,    setFilterDiv]    = useState("A");
  const [activeTab,    setActiveTab]    = useState("summary");
  const [exporting,    setExporting]    = useState(false);

  const students     = db.students.filter(s=>s.year===filterYear&&s.branch===filterBranch&&s.division===filterDiv);
  const records      = db.attendance.filter(r=>r.year===filterYear&&r.branch===filterBranch&&r.division===filterDiv);
  const subjects     = [...new Set(records.map(r=>r.subject))];

  const studentStats = students.map(s=>{
    const subStats={};
    subjects.forEach(sub=>{ subStats[sub]=calcAttendance(records.filter(r=>r.subject===sub),s.roll_number,s.admission_date); });
    const tot=Object.values(subStats).reduce((a,v)=>a+v.total,0);
    const pre=Object.values(subStats).reduce((a,v)=>a+v.present,0);
    const pct=tot>0?Math.round(pre/tot*100):100;
    return {...s,subStats,overallPct:pct,totalClasses:tot,totalPresent:pre,inDetention:pct<75};
  });
  const detentionList = studentStats.filter(s=>s.inDetention);

  // ---- EXCEL EXPORT using npm xlsx package ----
  const exportXLSX = () => {
    setExporting(true);
    try {
      const wb = XLSX.utils.book_new();

      // ---- SHEET 1: SUMMARY ----
      const summaryData = [
        [`AttendEase — Attendance Report`],
        [`Class: ${filterYear} ${filterBranch} Division ${filterDiv}`],
        [`Generated: ${new Date().toLocaleDateString("en-IN")}`],
        [],
        ["Roll", "Name", "Type", "Admission Date", ...subjects, "Overall %", "Status"],
        ...studentStats.map(s => [
          s.roll_number,
          s.name,
          s.is_dsy ? "DSY" : "Regular",
          s.admission_date,
          ...subjects.map(sub => {
            const st = s.subStats[sub];
            return st ? `${st.present}/${st.total} (${st.pct}%)` : "N/A";
          }),
          `${s.overallPct}%`,
          s.inDetention ? "DETENTION" : "OK",
        ])
      ];
      const ws1 = XLSX.utils.aoa_to_sheet(summaryData);
      ws1["!cols"] = [{wch:8},{wch:24},{wch:10},{wch:14},...subjects.map(()=>({wch:22})),{wch:12},{wch:12}];
      XLSX.utils.book_append_sheet(wb, ws1, "Summary");

      // ---- SHEET 2: DETENTION LIST ----
      const detData = [
        [`Detention List — ${filterYear} ${filterBranch} Div-${filterDiv}`],
        [`Students with overall attendance below 75%`],
        [],
        ["Roll", "Name", "Type", "Overall %", "Subjects in Detention"],
        ...(detentionList.length === 0
          ? [["", "No students in detention", "", "", ""]]
          : detentionList.map(s => [
              s.roll_number,
              s.name,
              s.is_dsy ? "DSY" : "Regular",
              `${s.overallPct}%`,
              subjects
                .filter(sub => s.subStats[sub] && s.subStats[sub].pct < 75)
                .map(sub => `${sub}: ${s.subStats[sub].pct}%`)
                .join(", "),
            ]))
      ];
      const ws2 = XLSX.utils.aoa_to_sheet(detData);
      ws2["!cols"] = [{wch:8},{wch:24},{wch:10},{wch:12},{wch:50}];
      XLSX.utils.book_append_sheet(wb, ws2, "Detention List");

      // ---- SHEET PER SUBJECT ----
      subjects.forEach(sub => {
        const subData = [
          [`Subject: ${sub}`],
          [`Class: ${filterYear} ${filterBranch} Div-${filterDiv}`],
          [],
          ["Roll", "Name", "Type", "Admission Date", "Present", "Total", "Percentage", "Status"],
          ...studentStats
            .map(s => {
              const st = s.subStats[sub];
              if (!st) return null;
              return [
                s.roll_number, s.name,
                s.is_dsy ? "DSY" : "Regular",
                s.admission_date,
                st.present, st.total,
                `${st.pct}%`,
                st.pct < 75 ? "DETENTION" : "OK",
              ];
            })
            .filter(Boolean),
        ];
        const wsS = XLSX.utils.aoa_to_sheet(subData);
        wsS["!cols"] = [{wch:8},{wch:24},{wch:10},{wch:14},{wch:10},{wch:8},{wch:12},{wch:12}];
        XLSX.utils.book_append_sheet(wb, wsS, sub.slice(0, 31));
      });

      XLSX.writeFile(wb, `AttendEase_${filterYear}_${filterBranch}_Div${filterDiv}_${new Date().toISOString().split("T")[0]}.xlsx`);
    } catch (e) {
      alert("Export failed: " + e.message);
    }
    setExporting(false);
  };

  return (
    <div>
      <div className="page-header">
        <div><h2>Reports & Export</h2><p>Attendance summary, detention list, download</p></div>
        <button className="btn btn-primary" onClick={exportXLSX} disabled={exporting}>
          {exporting ? "⏳ Preparing…" : "⬇ Download Excel (.xlsx)"}
        </button>
      </div>
      <div className="page-body">
        <div className="filter-bar">
          {[["Year",YEARS,filterYear,setFilterYear],["Branch",BRANCHES,filterBranch,setFilterBranch],["Division",DIVISIONS,filterDiv,setFilterDiv]].map(([l,o,v,s])=>(
            <select key={l} className="form-input" style={{width:"130px"}} value={v} onChange={e=>s(e.target.value)}>{o.map(x=><option key={x}>{x}</option>)}</select>
          ))}
        </div>
        <div className="tabs">
          <button className={`tab${activeTab==="summary"?" active":""}`} onClick={()=>setActiveTab("summary")}>📋 Summary</button>
          <button className={`tab${activeTab==="detention"?" active":""}`} onClick={()=>setActiveTab("detention")}>
            ⚠️ Detention List {detentionList.length>0&&<span className="badge badge-red" style={{marginLeft:"6px"}}>{detentionList.length}</span>}
          </button>
        </div>

        {activeTab==="summary"&&(
          <div className="table-wrap"><table>
            <thead><tr><th>Roll</th><th>Name</th><th>Type</th>{subjects.map(s=><th key={s}>{s}</th>)}<th>Overall %</th><th>Status</th></tr></thead>
            <tbody>
              {studentStats.length===0?<tr><td colSpan={5+subjects.length} style={{textAlign:"center",padding:"32px",color:"var(--text-muted)"}}>No data for this class</td></tr>
              :studentStats.map(s=>(
                <tr key={s.id} className={s.inDetention?"detention-row":""}>
                  <td><strong>{s.roll_number}</strong></td><td>{s.name}</td>
                  <td>{s.is_dsy?<span className="dsy-badge">DSY</span>:<span className="badge badge-teal">Regular</span>}</td>
                  {subjects.map(sub=>{ const st=s.subStats[sub]; if(!st) return <td key={sub}>—</td>; return <td key={sub}><span style={{color:st.pct<75?"var(--red)":st.pct<85?"var(--amber)":"var(--green)",fontWeight:600}}>{st.pct}%</span><span style={{color:"var(--text-muted)",fontSize:"0.72rem",marginLeft:"4px"}}>({st.present}/{st.total})</span></td>; })}
                  <td><strong style={{color:s.overallPct<75?"var(--red)":s.overallPct<85?"var(--amber)":"var(--green)",fontSize:"1rem"}}>{s.overallPct}%</strong></td>
                  <td>{s.inDetention?<span className="detention-badge">⚠ Detention</span>:<span className="badge badge-green">✓ OK</span>}</td>
                </tr>
              ))}
            </tbody>
          </table></div>
        )}

        {activeTab==="detention"&&(
          detentionList.length===0
            ?<div className="empty-state card card-body"><div className="empty-icon">🎉</div><h3>No students in detention!</h3><p>All students have ≥75% attendance.</p></div>
            :<>
              <div className="alert alert-warning">⚠️ {detentionList.length} student{detentionList.length>1?"s":""} in detention (below 75%)</div>
              <div className="table-wrap"><table>
                <thead><tr><th>Roll</th><th>Name</th><th>Type</th><th>Admission</th><th>Overall %</th><th>Subjects Below 75%</th></tr></thead>
                <tbody>
                  {detentionList.map(s=>(
                    <tr key={s.id} className="detention-row">
                      <td><strong>{s.roll_number}</strong></td><td><strong>{s.name}</strong></td>
                      <td>{s.is_dsy?<span className="dsy-badge">DSY</span>:"Regular"}</td>
                      <td style={{fontSize:"0.8rem"}}>{s.admission_date}</td>
                      <td><strong style={{color:"var(--red)",fontSize:"1.1rem"}}>{s.overallPct}%</strong></td>
                      <td><div style={{display:"flex",gap:"4px",flexWrap:"wrap"}}>{subjects.filter(sub=>s.subStats[sub]&&s.subStats[sub].pct<75).map(sub=><span key={sub} className="badge badge-red">{sub}: {s.subStats[sub].pct}%</span>)}</div></td>
                    </tr>
                  ))}
                </tbody>
              </table></div>
            </>
        )}
      </div>
    </div>
  );
}

// ============================================================
// STUDENT DASHBOARD
// ============================================================
function StudentDashboard({ user, setPage, setPageData }) {
  const { db } = useContext(AppContext);
  const studentRecord = db.students.find(s=>s.email===user.email);

  if (!studentRecord) return (
    <div><div className="page-header"><div><h2>My Attendance</h2></div></div>
    <div className="page-body"><div className="alert alert-warning">⚠️ Your student profile hasn't been set up yet. Please contact your teacher.</div></div></div>
  );

  const subjectStats = getSubjectStats(db.attendance, studentRecord);
  const subjects     = Object.entries(subjectStats);
  const totalClasses = subjects.reduce((a,[,v])=>a+v.total,0);
  const totalPresent = subjects.reduce((a,[,v])=>a+v.present,0);
  const overallPct   = totalClasses>0?Math.round(totalPresent/totalClasses*100):100;
  const atRisk       = subjects.filter(([,v])=>v.pct<75);

  return (
    <div>
      <div className="page-header">
        <div><h2>My Attendance</h2>
          <p>{studentRecord.name} • Roll {studentRecord.roll_number} • {studentRecord.year} {studentRecord.branch} Div-{studentRecord.division}
            {studentRecord.is_dsy&&<span className="dsy-badge" style={{marginLeft:"8px"}}>DSY — from {studentRecord.admission_date}</span>}
          </p>
        </div>
      </div>
      <div className="page-body">
        <div className="stats-grid">
          <div className="stat-card" style={{"--accent":overallPct>=75?"var(--teal)":"var(--red)"}}><div className="stat-label">Overall Attendance</div><div className="stat-value" style={{color:overallPct>=75?"var(--teal)":"var(--red)"}}>{overallPct}%</div><div style={{marginTop:"8px"}}><div className="progress-bar"><div className="progress-fill" style={{width:`${overallPct}%`,background:overallPct>=75?"var(--green)":"var(--red)"}}/></div></div></div>
          <div className="stat-card"><div className="stat-label">Classes Attended</div><div className="stat-value">{totalPresent}</div><div className="stat-sub">of {totalClasses} total</div></div>
          <div className="stat-card"><div className="stat-label">Subjects</div><div className="stat-value">{subjects.length}</div></div>
          <div className="stat-card" style={{"--accent":atRisk.length>0?"var(--red)":"var(--green)"}}><div className="stat-label">At Risk</div><div className="stat-value" style={{color:atRisk.length>0?"var(--red)":"var(--green)"}}>{atRisk.length}</div><div className="stat-sub">Subjects below 75%</div></div>
        </div>
        {overallPct<75&&<div className="alert alert-red">⚠️ <strong>Detention Warning!</strong> Your overall attendance is {overallPct}%. Minimum required is 75%.</div>}
        {atRisk.length>0&&overallPct>=75&&<div className="alert alert-warning">⚠️ Below 75% in: <strong>{atRisk.map(([s])=>s).join(", ")}</strong></div>}
        {studentRecord.is_dsy&&<div className="alert alert-info">ℹ️ DSY student — attendance calculated from <strong>{studentRecord.admission_date}</strong></div>}
        <div style={{display:"grid",gridTemplateColumns:"repeat(auto-fill,minmax(260px,1fr))",gap:"16px"}}>
          {subjects.map(([subject,data])=>{
            const color=data.pct>=75?"var(--green)":data.pct>=60?"var(--amber)":"var(--red)";
            return (
              <div key={subject} className="subject-card" onClick={()=>{setPageData({subject,data,studentRecord});setPage("subject-detail");}}>
                <h4>{subject}</h4>
                <div style={{display:"flex",justifyContent:"space-between",marginBottom:"8px",fontSize:"0.82rem",color:"var(--text-muted)"}}><span>{data.present}/{data.total} lectures</span><strong style={{color,fontSize:"1rem"}}>{data.pct}%</strong></div>
                <div className="progress-bar"><div className="progress-fill" style={{width:`${data.pct}%`,background:color}}/></div>
                {data.pct<75&&<div className="detention-badge" style={{marginTop:"10px"}}>⚠ Detention Risk</div>}
                <p style={{fontSize:"0.72rem",color:"var(--text-muted)",marginTop:"8px"}}>Click for details →</p>
              </div>
            );
          })}
        </div>
        {subjects.length===0&&<div className="empty-state card card-body"><div className="empty-icon">📊</div><h3>No attendance records yet</h3></div>}
      </div>
    </div>
  );
}

// ============================================================
// SUBJECT DETAIL PAGE
// ============================================================
function SubjectDetailPage({ pageData, setPage }) {
  const { subject, data, studentRecord } = pageData;
  const color = data.pct>=75?"var(--green)":data.pct>=60?"var(--amber)":"var(--red)";
  const sorted = [...(data.records||[])].sort((a,b)=>b.date.localeCompare(a.date));
  const neededFor75 = Math.max(0,Math.ceil((0.75*data.total-data.present)/(1-0.75)));

  return (
    <div>
      <div className="page-header"><div><h2>{subject}</h2><p>Subject-wise attendance detail</p></div><button className="btn btn-outline" onClick={()=>setPage("student-dashboard")}>← Back</button></div>
      <div className="page-body">
        <div className="stats-grid">
          <div className="stat-card" style={{"--accent":color}}><div className="stat-label">Attendance %</div><div className="stat-value" style={{color}}>{data.pct}%</div><div style={{marginTop:"8px"}}><div className="progress-bar"><div className="progress-fill" style={{width:`${data.pct}%`,background:color}}/></div></div></div>
          <div className="stat-card"><div className="stat-label">Present</div><div className="stat-value" style={{color:"var(--green)"}}>{data.present}</div></div>
          <div className="stat-card"><div className="stat-label">Absent</div><div className="stat-value" style={{color:"var(--red)"}}>{data.absent}</div></div>
          <div className="stat-card"><div className="stat-label">Total Lectures</div><div className="stat-value">{data.total}</div></div>
        </div>
        {data.pct<75&&neededFor75>0&&<div className="alert alert-warning">⚠️ You need to attend <strong>{neededFor75} more consecutive lectures</strong> to reach 75%.</div>}
        {studentRecord.is_dsy&&<div className="alert alert-info">ℹ️ DSY — lectures before <strong>{studentRecord.admission_date}</strong> excluded.</div>}
        <div className="card">
          <div className="card-header"><h3>Lecture History</h3></div>
          <div className="card-body">
            {sorted.map((r,i)=>{
              const after = r.date>=studentRecord.admission_date;
              const pres  = r.present_rolls.includes(studentRecord.roll_number);
              return (
                <div key={i} className="att-detail-row" style={{opacity:after?1:0.4}}>
                  <div><strong>{r.date}</strong><span style={{marginLeft:"12px",color:"var(--text-muted)",fontSize:"0.78rem"}}>{r.time_slot}</span>{!after&&<span className="dsy-badge" style={{marginLeft:"8px"}}>Pre-admission</span>}</div>
                  <span className={`badge ${pres?"badge-green":"badge-red"}`}>{pres?"✓ Present":"✗ Absent"}</span>
                </div>
              );
            })}
          </div>
        </div>
      </div>
    </div>
  );
}

// ============================================================
// APP ROOT
// ============================================================
export default function AttendEaseApp() {
  const [db, setDb] = useState(() => {
    try { const s=localStorage.getItem("attendEaseDB"); return s?JSON.parse(s):{teachers:SEED_TEACHERS,studentsAuth:SEED_STUDENTS_AUTH,students:SEED_STUDENTS,timetable:SEED_TIMETABLE,attendance:SEED_ATTENDANCE}; }
    catch { return {teachers:SEED_TEACHERS,studentsAuth:SEED_STUDENTS_AUTH,students:SEED_STUDENTS,timetable:SEED_TIMETABLE,attendance:SEED_ATTENDANCE}; }
  });

  const [user, setUser] = useState(() => {
    try { const s=localStorage.getItem("attendEaseUser"); return s?JSON.parse(s):null; } catch { return null; }
  });

  const [page,     setPage]     = useState(user?.role==="teacher"?"teacher-dashboard":"student-dashboard");
  const [pageData, setPageData] = useState(null);

  useEffect(() => { try { localStorage.setItem("attendEaseDB",JSON.stringify(db)); } catch {} }, [db]);

  const handleLogin  = acc => { setUser(acc); try{localStorage.setItem("attendEaseUser",JSON.stringify(acc));}catch{} setPage(acc.role==="teacher"?"teacher-dashboard":"student-dashboard"); };
  const handleLogout = ()  => { try{localStorage.removeItem("attendEaseUser");}catch{} setUser(null); setPage("teacher-dashboard"); };

  // Wrap setUser to also persist
  const updateUser = fn => { setUser(prev => { const next = typeof fn==="function"?fn(prev):fn; try{localStorage.setItem("attendEaseUser",JSON.stringify(next));}catch{} return next; }); };

  const renderPage = () => {
    if (!user) return null;
    switch(page) {
      case "teacher-dashboard": return <TeacherDashboard user={user} setPage={setPage} setPageData={setPageData}/>;
      case "timetable":         return <TimetablePage user={user}/>;
      case "students":          return <ManageStudentsPage/>;
      case "mark-attendance":   return <MarkAttendancePage user={user} pageData={pageData} setPage={setPage}/>;
      case "extra-lecture":     return <MarkAttendancePage user={user} pageData={null} isExtra={true} setPage={setPage}/>;
      case "edit-attendance":   return <EditAttendancePage user={user}/>;
      case "reports":           return <ReportsPage/>;
      case "profile":           return user.role==="teacher"?<TeacherProfilePage user={user} setUser={updateUser}/>:<StudentProfilePage user={user}/>;
      case "student-dashboard": return <StudentDashboard user={user} setPage={setPage} setPageData={setPageData}/>;
      case "subject-detail":    return <SubjectDetailPage pageData={pageData} setPage={setPage}/>;
      default:                  return <TeacherDashboard user={user} setPage={setPage} setPageData={setPageData}/>;
    }
  };

  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);

  return (
    <AppContext.Provider value={{db,setDb}}>
      <style>{globalStyles}</style>
      {!user ? <LoginPage onLogin={handleLogin}/>
      : <div className="app-wrapper">
          <Sidebar user={user} activePage={page} setPage={setPage} onLogout={handleLogout} collapsed={sidebarCollapsed}/>
          {/* Floating toggle button */}
          <button
            className={`sidebar-toggle${sidebarCollapsed?" collapsed":""}`}
            onClick={()=>setSidebarCollapsed(c=>!c)}
            title={sidebarCollapsed?"Expand sidebar":"Collapse sidebar"}
          >
            {sidebarCollapsed ? "▶" : "◀"}
          </button>
          <div className={`main-content${sidebarCollapsed?" collapsed":""}`}>{renderPage()}</div>
        </div>
      }
    </AppContext.Provider>
  );
}