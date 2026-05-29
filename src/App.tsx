import React, { useState, useEffect } from 'react';
import { Upload, Mail, Settings, PlayCircle, Pause, Trash2, Plus, Eye, EyeOff, X, Moon, Sun, LayoutDashboard, Users, FileText, User, Cloud, CloudOff, RefreshCw, FileSpreadsheet, Check, AlertTriangle, ArrowRight } from 'lucide-react';
import techgritLogo from './assets/techgrit-logo.png';

const API_BASE = 'http://localhost:8000';

export default function HREmailAutomation() {
  const [activeTab, setActiveTab] = useState('dashboard');
  const [employees, setEmployees] = useState([]);
  const [templates, setTemplates] = useState([]);
  const [automationEnabled, setAutomationEnabled] = useState(true);
  const [todayEvents, setTodayEvents] = useState([]);
  const [newEmployee, setNewEmployee] = useState({ name: '', email: '', dob: '', doj: '', photo: null as any });
  const [showNewForm, setShowNewForm] = useState(false);
  const [apiKey, setApiKey] = useState('');
  const [showApiKey, setShowApiKey] = useState(false);
  const [smtpSettings, setSmtpSettings] = useState({ EMAIL_USER: '', EMAIL_PASSWORD: '', EMAIL_FROM: '', BROADCAST_EMAIL: '' });
  const [showSmtpPassword, setShowSmtpPassword] = useState(false);
  const [automationTime, setAutomationTime] = useState('09:00');
  const [modal, setModal] = useState({ show: false, title: '', message: '', type: 'info' });
  const [editingTemplate, setEditingTemplate] = useState(null);
  const [selectedEmployees, setSelectedEmployees] = useState([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [isLoading, setIsLoading] = useState(false);
  const [isUploading, setIsUploading] = useState(false);
  const [editingEmployee, setEditingEmployee] = useState(null);
  const [emailLogs, setEmailLogs] = useState([]);
  const [selectedLogs, setSelectedLogs] = useState([]);
  const [templateNaturalSize, setTemplateNaturalSize] = useState({ width: 1000, height: 1000 });
  const [theme, setTheme] = useState('light');
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false);
  const [isAuthenticated, setIsAuthenticated] = useState(false);
  const [authMode, setAuthMode] = useState('login'); // 'login' or 'signup'
  const [authData, setAuthData] = useState({ email: '', password: '', name: '' });

  // Microsoft Account Integration
  const [msStatus, setMsStatus] = useState({ connected: false, email: '', displayName: '' });
  const [msLoading, setMsLoading] = useState(false);

  // Excel Preview Modal
  const [previewModal, setPreviewModal] = useState({ show: false, data: null, source: '', fileName: '', fileId: '', formData: null });
  const [previewLoading, setPreviewLoading] = useState(false);

  // OneDrive File Picker
  const [oneDriveModal, setOneDriveModal] = useState({ show: false, files: [], loading: false });
  const [oneDriveSearch, setOneDriveSearch] = useState('');
  const [currentUser, setCurrentUser] = useState(null);

  useEffect(() => {
    // Check for saved session
    const savedUser = localStorage.getItem('hr_user');
    if (savedUser) {
      setCurrentUser(JSON.parse(savedUser));
      setIsAuthenticated(true);
    }
  }, []);

  const handleLogin = (e) => {
    e.preventDefault();
    if (authData.email && authData.password) {
      const user = { email: authData.email, name: authData.email.split('@')[0] };
      setCurrentUser(user);
      setIsAuthenticated(true);
      localStorage.setItem('hr_user', JSON.stringify(user));
      showAlert('Welcome', `Logged in as ${user.name}`, 'success');
    }
  };

  const handleSignup = (e) => {
    e.preventDefault();
    if (authData.email && authData.password && authData.name) {
      const user = { email: authData.email, name: authData.name };
      setCurrentUser(user);
      setIsAuthenticated(true);
      localStorage.setItem('hr_user', JSON.stringify(user));
      showAlert('Success', 'Account created successfully!', 'success');
    }
  };

  const handleLogout = () => {
    setIsAuthenticated(false);
    setCurrentUser(null);
    localStorage.removeItem('hr_user');
    showAlert('Success', 'Logged out successfully', 'success');
  };

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme);
  }, [theme]);

  const toggleTheme = () => {
    setTheme(prev => prev === 'light' ? 'dark' : 'light');
  };

  useEffect(() => {
    // Check for Microsoft OAuth redirect query parameters
    const params = new URLSearchParams(window.location.search);
    const msConnected = params.get('ms_connected');
    const msEmail = params.get('ms_email');
    const msError = params.get('ms_error');

    if (msConnected === 'true') {
      showAlert('Microsoft Connected', `Successfully connected to Microsoft account: ${msEmail}`, 'success');
      // Clean up URL query parameters
      window.history.replaceState({}, document.title, window.location.pathname);
      fetchMsStatus();
    } else if (msError) {
      showAlert('Microsoft Connection Error', `Failed to connect Microsoft account: ${decodeURIComponent(msError)}`, 'error');
      window.history.replaceState({}, document.title, window.location.pathname);
    }
  }, []);

  const fetchMsStatus = async () => {
    try {
      const response = await fetch(`${API_BASE}/microsoft/status`);
      const data = await response.json();
      setMsStatus(data);
    } catch (error) {
      console.error('Failed to fetch Microsoft status:', error);
    }
  };

  const connectMicrosoft = () => {
    setMsLoading(true);
    fetch(`${API_BASE}/microsoft/auth-url`)
      .then(res => res.json())
      .then(data => {
        if (data.url) {
          window.location.href = data.url;
        } else {
          showAlert('Error', 'Failed to get Microsoft login URL', 'error');
        }
      })
      .catch(err => {
        console.error(err);
        showAlert('Error', 'Failed to initiate Microsoft connection', 'error');
      })
      .finally(() => setMsLoading(false));
  };

  const disconnectMicrosoft = async () => {
    if (!window.confirm('Are you sure you want to disconnect your Microsoft account?')) return;
    setMsLoading(true);
    try {
      const response = await fetch(`${API_BASE}/microsoft/disconnect`, { method: 'POST' });
      const result = await response.json();
      if (result.success) {
        setMsStatus({ connected: false, email: '', displayName: '' });
        showAlert('Disconnected', 'Microsoft account disconnected successfully.', 'success');
      }
    } catch (error) {
      console.error(error);
      showAlert('Error', 'Failed to disconnect Microsoft account', 'error');
    } finally {
      setMsLoading(false);
    }
  };

  const fetchOneDriveFiles = async () => {
    setOneDriveModal(prev => ({ ...prev, show: true, loading: true }));
    try {
      const response = await fetch(`${API_BASE}/microsoft/files`);
      const result = await response.json();
      if (result.success) {
        setOneDriveModal(prev => ({ ...prev, files: result.files, loading: false }));
      } else {
        showAlert('Error', 'Failed to list OneDrive files. Please reconnect your Microsoft account.', 'error');
        setOneDriveModal(prev => ({ ...prev, show: false, loading: false }));
      }
    } catch (error) {
      console.error(error);
      showAlert('Error', 'Failed to fetch OneDrive files', 'error');
      setOneDriveModal(prev => ({ ...prev, show: false, loading: false }));
    }
  };

  const handleLocalPreview = async (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const formData = new FormData();
    formData.append('file', file);

    setPreviewLoading(true);
    try {
      const response = await fetch(`${API_BASE}/employees/preview-upload`, {
        method: 'POST',
        body: formData,
      });
      const result = await response.json();
      setPreviewModal({
        show: true,
        data: result,
        source: 'local',
        fileName: file.name,
        fileId: '',
        formData: formData
      });
    } catch (error) {
      console.error('Local preview failed:', error);
      showAlert('Error', 'Failed to parse Excel file preview. Please verify file columns (Name, Email, DOB, DOJ).', 'error');
    } finally {
      setPreviewLoading(false);
    }
  };

  const handleOneDrivePreview = async (fileId, fileName) => {
    setOneDriveModal(prev => ({ ...prev, show: false }));
    setPreviewLoading(true);
    try {
      const response = await fetch(`${API_BASE}/microsoft/file-data?fileId=${fileId}`);
      const result = await response.json();
      if (result.success) {
        setPreviewModal({
          show: true,
          data: result,
          source: 'onedrive',
          fileName,
          fileId,
          formData: null
        });
      } else {
        showAlert('Error', 'Failed to read file from OneDrive.', 'error');
      }
    } catch (error) {
      console.error('OneDrive preview failed:', error);
      showAlert('Error', 'Failed to parse OneDrive file preview.', 'error');
    } finally {
      setPreviewLoading(false);
    }
  };

  const importPreviewedData = async () => {
    setPreviewLoading(true);
    try {
      if (previewModal.source === 'local') {
        const response = await fetch(`${API_BASE}/employees/upload`, {
          method: 'POST',
          body: previewModal.formData,
        });
        const result = await response.json();
        showAlert('Upload Status', `✅ Import completed!\nAdded: ${result.added}\nUpdated: ${result.updated}\nErrors: ${result.errors.length}${result.errors.length > 0 ? '\n\nFirst error: ' + result.errors[0] : ''}`, result.errors.length > 0 ? 'warning' : 'success');
      } else if (previewModal.source === 'onedrive') {
        const response = await fetch(`${API_BASE}/microsoft/import?fileId=${previewModal.fileId}`, {
          method: 'POST'
        });
        const result = await response.json();
        showAlert('OneDrive Status', `✅ Import completed!\nAdded: ${result.added}\nUpdated: ${result.updated}\nErrors: ${result.errors.length}${result.errors.length > 0 ? '\n\nFirst error: ' + result.errors[0] : ''}`, result.errors.length > 0 ? 'warning' : 'success');
      }
      setPreviewModal({ show: false, data: null, source: '', fileName: '', fileId: '', formData: null });
      fetchEmployees();
      fetchEvents();
    } catch (error) {
      console.error('Import failed:', error);
      showAlert('Error', 'Failed to import employee data.', 'error');
    } finally {
      setPreviewLoading(false);
    }
  };

  useEffect(() => {
    loadAllData();
  }, []);

  const loadAllData = async () => {
    setIsLoading(true);
    try {
      await Promise.all([
        fetchEmployees(),
        fetchEvents(),
        fetchTemplates(),
        fetchSmtpSettings(),
        fetchAutomationSchedule(),
        fetchEmailLogs(),
        fetchMsStatus()
      ]);
    } catch (error) {
      console.error('Failed to load initial data:', error);
    } finally {
      setIsLoading(false);
    }
  };

  const fetchEmailLogs = async () => {
    try {
      const response = await fetch(`${API_BASE}/emails/logs`);
      const data = await response.json();
      if (Array.isArray(data)) {
        setEmailLogs(data.reverse().slice(0, 5));
      } else {
        setEmailLogs([]);
      }
    } catch (error) {
      console.error('Failed to fetch email logs:', error);
    }
  };

  const fetchEmployees = async () => {
    try {
      const response = await fetch(`${API_BASE}/employees`);
      const data = await response.json();
      setEmployees(Array.isArray(data) ? data : []);
    } catch (error) {
      console.error('Failed to fetch employees:', error);
    }
  };

  const fetchEvents = async () => {
    try {
      const response = await fetch(`${API_BASE}/employees/today-events`);
      const data = await response.json();
      setTodayEvents(Array.isArray(data) ? data : []);
    } catch (error) {
      console.error('Failed to fetch events:', error);
    }
  };

  const fetchTemplates = async () => {
    try {
      const response = await fetch(`${API_BASE}/templates`);
      const data = await response.json();
      setTemplates(Array.isArray(data) ? data : []);
    } catch (error) {
      console.error('Failed to fetch templates:', error);
    }
  };

  const handleAddEmployee = async () => {
    if (newEmployee.name && newEmployee.email && newEmployee.dob && newEmployee.doj) {
      setIsLoading(true);
      try {
        const url = editingEmployee ? `${API_BASE}/employees/${editingEmployee.id}` : `${API_BASE}/employees`;
        const method = editingEmployee ? 'PATCH' : 'POST';

        const response = await fetch(url, {
          method,
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            name: newEmployee.name,
            email: newEmployee.email,
            dob: newEmployee.dob,
            doj: newEmployee.doj
          }),
        });
        const savedEmployee = await response.json();

        if (newEmployee.photo && (savedEmployee.id || editingEmployee?.id)) {
          const empId = editingEmployee ? editingEmployee.id : savedEmployee.id;
          const formData = new FormData();
          formData.append('file', newEmployee.photo);
          await fetch(`${API_BASE}/employees/${empId}/photo`, {
            method: 'POST',
            body: formData,
          });
        }

        setNewEmployee({ name: '', email: '', dob: '', doj: '', photo: null });
        setShowNewForm(false);
        setEditingEmployee(null);
        fetchEmployees();
        fetchEvents();
        showAlert('Success', editingEmployee ? 'Employee updated successfully!' : 'Employee added successfully!', 'success');
      } catch (error) {
        console.error('Failed to save employee:', error);
        showAlert('Error', 'Failed to save employee data.', 'error');
      } finally {
        setIsLoading(false);
      }
    }
  };

  const handleEditEmployee = (emp) => {
    // Format dates for input type="date" (YYYY-MM-DD)
    const formatDate = (dateStr) => {
      if (!dateStr) return '';
      return new Date(dateStr).toISOString().split('T')[0];
    };

    setNewEmployee({
      name: emp.name,
      email: emp.email,
      dob: formatDate(emp.dob),
      doj: formatDate(emp.doj),
      photo: null
    });
    setEditingEmployee(emp);
    setShowNewForm(true);
    // Scroll to form
    window.scrollTo({ top: 0, behavior: 'smooth' });
  };

  const handleDeleteEmployee = async (id) => {
    if (!window.confirm('Are you sure you want to delete this employee?')) return;
    try {
      await fetch(`${API_BASE}/employees/${id}`, { method: 'DELETE' });
      fetchEmployees();
      fetchEvents();
      setSelectedEmployees(selectedEmployees.filter(empId => empId !== id));
    } catch (error) {
      console.error('Failed to delete employee:', error);
      showAlert('Error', 'Failed to delete employee.', 'error');
    }
  };

  const handleBulkDelete = async () => {
    if (selectedEmployees.length === 0) return;
    if (!window.confirm(`Are you sure you want to delete ${selectedEmployees.length} employees?`)) return;
    
    try {
      await fetch(`${API_BASE}/employees/bulk-delete`, { 
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ ids: selectedEmployees })
      });
      fetchEmployees();
      fetchEvents();
      setSelectedEmployees([]);
      showAlert('Success', `Successfully deleted ${selectedEmployees.length} employees.`, 'success');
    } catch (error) {
      console.error('Failed to delete employees:', error);
      showAlert('Error', 'Failed to delete employees.', 'error');
    }
  };

  const toggleEmployeeSelection = (id) => {
    if (selectedEmployees.includes(id)) {
      setSelectedEmployees(selectedEmployees.filter(empId => empId !== id));
    } else {
      setSelectedEmployees([...selectedEmployees, id]);
    }
  };

  const toggleSelectAll = () => {
    if (selectedEmployees.length === employees.length) {
      setSelectedEmployees([]);
    } else {
      setSelectedEmployees(employees.map(emp => emp.id));
    }
  };

  const toggleLogSelection = (id) => {
    if (selectedLogs.includes(id)) {
      setSelectedLogs(selectedLogs.filter(logId => logId !== id));
    } else {
      setSelectedLogs([...selectedLogs, id]);
    }
  };

  const toggleSelectAllLogs = () => {
    if (selectedLogs.length === emailLogs.length) {
      setSelectedLogs([]);
    } else {
      setSelectedLogs(emailLogs.map(log => log.id));
    }
  };

  const handleBulkDeleteLogs = async () => {
    if (selectedLogs.length === 0) return;
    if (!window.confirm(`Are you sure you want to delete ${selectedLogs.length} logs?`)) return;
    
    try {
      await fetch(`${API_BASE}/emails/bulk-delete`, { 
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ ids: selectedLogs })
      });
      fetchEmailLogs();
      setSelectedLogs([]);
      showAlert('Success', `Successfully deleted ${selectedLogs.length} logs.`, 'success');
    } catch (error) {
      console.error('Failed to delete logs:', error);
      showAlert('Error', 'Failed to delete logs.', 'error');
    }
  };

  const handleFileUpload = async (event) => {
    const file = event.target.files[0];
    if (!file) return;

    const formData = new FormData();
    formData.append('file', file);

    setIsUploading(true);
    try {
      const response = await fetch(`${API_BASE}/employees/upload`, {
        method: 'POST',
        body: formData,
      });
      const result = await response.json();
      showAlert('Upload Status', `✅ Upload completed!\nAdded: ${result.added}\nUpdated: ${result.updated}\nErrors: ${result.errors.length}${result.errors.length > 0 ? '\n\nFirst error: ' + result.errors[0] : ''}`, result.errors.length > 0 ? 'warning' : 'success');
      fetchEmployees();
      fetchEvents();
    } catch (error) {
      console.error('Upload failed:', error);
      showAlert('Error', '❌ Upload failed. Please check the file format.', 'error');
    } finally {
      setIsUploading(false);
    }
  };

  const handleTemplateImageUpload = async (templateId, event) => {
    const file = event.target.files[0];
    if (!file) return;

    const formData = new FormData();
    formData.append('file', file);

    setIsUploading(true);
    try {
      const response = await fetch(`${API_BASE}/templates/${templateId}/image`, {
        method: 'POST',
        body: formData,
      });
      const result = await response.json();
      if (result.imageUrl) {
        showAlert('Success', 'Template background image uploaded successfully!', 'success');
        fetchTemplates();
      }
    } catch (error) {
      console.error('Failed to upload template image:', error);
      showAlert('Error', 'Failed to upload image.', 'error');
    } finally {
      setIsUploading(false);
    }
  };

  const handleSendEmails = async () => {
    try {
      const response = await fetch(`${API_BASE}/automation/trigger`, {
        method: 'POST',
      });
      const result = await response.json();
      if (result.success) {
        showAlert('Success', `✅ ${result.message}`, 'success');
        fetchEmailLogs();
      } else {
        showAlert('Failed', `❌ Failed: ${result.message}`, 'error');
      }
    } catch (error) {
      console.error('Send failed:', error);
      showAlert('Error', '❌ Failed to trigger email sending.', 'error');
    }
  };

  const fetchSmtpSettings = async () => {
    try {
      const response = await fetch(`${API_BASE}/emails/settings`);
      const data = await response.json();
      setSmtpSettings(data);
    } catch (error) {
      console.error('Failed to fetch SMTP settings:', error);
    }
  };

  const handleSaveSmtpSettings = async () => {
    try {
      const response = await fetch(`${API_BASE}/emails/settings`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(smtpSettings),
      });
      const result = await response.json();
      if (result.success) {
        showAlert('Success', '✅ SMTP Settings saved successfully!', 'success');
        fetchSmtpSettings();
      }
    } catch (error) {
      console.error('Failed to save SMTP settings:', error);
      showAlert('Error', '❌ Failed to save settings.', 'error');
    }
  };

  const fetchAutomationSchedule = async () => {
    try {
      const response = await fetch(`${API_BASE}/automation/schedule`);
      const data = await response.json();
      setAutomationTime(data.time);
    } catch (error) {
      console.error('Failed to fetch automation schedule:', error);
    }
  };

  const handleSaveAutomationTime = async () => {
    try {
      const response = await fetch(`${API_BASE}/automation/schedule`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ time: automationTime }),
      });
      const result = await response.json();
      if (result.success) {
        showAlert('Success', `✅ Automation rescheduled to ${automationTime}`, 'success');
        fetchAutomationSchedule();
      }
    } catch (error) {
      console.error('Failed to save automation time:', error);
      showAlert('Error', '❌ Failed to save automation time.', 'error');
    }
  };

  const showAlert = (title, message, type = 'info') => {
    setModal({ show: true, title, message, type });
  };

  const handleUpdateTemplate = async () => {
    if (!editingTemplate) return;
    try {
      await fetch(`${API_BASE}/templates/${editingTemplate.id}`, {
        method: 'PATCH',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          subject: editingTemplate.subject,
          htmlContent: editingTemplate.htmlContent,
          imageConfig: editingTemplate.imageConfig,
          nameConfig: editingTemplate.nameConfig,
        }),
      });
      setEditingTemplate(null);
      fetchTemplates();
      showAlert('Success', 'Template updated successfully!', 'success');
    } catch (error) {
      console.error('Failed to update template:', error);
      showAlert('Error', 'Failed to update template.', 'error');
    }
  };

  const handleSetDefaultTemplate = async (id) => {
    try {
      await fetch(`${API_BASE}/templates/${id}/set-default`, { method: 'POST' });
      fetchTemplates();
      showAlert('Success', 'Default template updated!', 'success');
    } catch (error) {
      console.error('Failed to set default template:', error);
      showAlert('Error', 'Failed to update default template.', 'error');
    }
  };

  return (
    <div style={{ background: 'var(--color-background-secondary)', minHeight: '100vh', padding: '1.5rem', position: 'relative' }}>
      {/* Global Loader */}
      {isLoading && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(255,255,255,0.7)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 2000 }}>
          <div className="loader" style={{ width: '50px', height: '50px', border: '5px solid #f3f3f3', borderTop: '5px solid #3498db', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
        </div>
      )}
      {/* Custom Modal */}
      {modal.show && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ background: 'var(--color-background-primary)', padding: '1.5rem', borderRadius: 'var(--border-radius-lg)', width: '90%', maxWidth: '400px', boxShadow: 'var(--shadow-lg)' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1rem' }}>
              <h3 style={{ fontSize: '18px', fontWeight: '600', margin: 0, color: modal.type === 'error' ? '#d32f2f' : 'var(--color-text-primary)' }}>
                {modal.title}
              </h3>
              <button onClick={() => setModal({ ...modal, show: false })} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: 'var(--color-text-secondary)' }}>
                <X size={20} />
              </button>
            </div>
            <p style={{ fontSize: '14px', color: 'var(--color-text-secondary)', margin: '0 0 1.5rem', whiteSpace: 'pre-wrap' }}>
              {modal.message}
            </p>
            <button
              onClick={() => setModal({ ...modal, show: false })}
              style={{ width: '100%', padding: '10px', background: 'var(--color-background-info)', color: '#1976d2', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', fontWeight: '500' }}
            >
              OK
            </button>
          </div>
        </div>
      )}

      {/* Template Edit Modal */}
      {editingTemplate && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ background: 'var(--color-background-primary)', padding: '1.5rem', borderRadius: 'var(--border-radius-lg)', width: '90%', maxWidth: '600px', boxShadow: 'var(--shadow-lg)' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem' }}>
              <h3 style={{ fontSize: '18px', fontWeight: '600', margin: 0, textTransform: 'capitalize' }}>
                Edit {editingTemplate.type} Template
              </h3>
              <button onClick={() => setEditingTemplate(null)} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: 'var(--color-text-secondary)' }}>
                <X size={20} />
              </button>
            </div>
            
            <div style={{ display: 'grid', gap: '1rem', marginBottom: '1.5rem' }}>
              <div>
                <label style={{ fontSize: '13px', fontWeight: '500', display: 'block', marginBottom: '6px' }}>Subject Line</label>
                <input
                  type="text"
                  value={editingTemplate.subject}
                  onChange={e => setEditingTemplate({ ...editingTemplate, subject: e.target.value })}
                  style={{ width: '100%', padding: '10px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px' }}
                />
              </div>
              <div>
                <label style={{ fontSize: '13px', fontWeight: '500', display: 'block', marginBottom: '6px' }}>Email Content (HTML)</label>
                <textarea
                  value={editingTemplate.htmlContent}
                  onChange={e => setEditingTemplate({ ...editingTemplate, htmlContent: e.target.value })}
                  style={{ width: '100%', height: '200px', padding: '10px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px', fontFamily: 'monospace' }}
                />
                <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', marginTop: '4px' }}>
                  Available variables: {'{NAME}'}, {editingTemplate.type === 'birthday' ? '{AGE}' : '{YEARS}'}
                </p>
              </div>
              <div style={{ padding: '16px', background: 'var(--color-background-secondary)', borderRadius: 'var(--border-radius-lg)', border: '1px solid var(--color-border-tertiary)' }}>
                <label style={{ fontSize: '14px', fontWeight: '600', display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '12px', color: 'var(--color-text-primary)' }}>
                  🖼️ Card Layout Designer
                </label>
                
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr 1fr', gap: '16px', marginBottom: '1.5rem' }}>
                  <div style={{ background: 'white', padding: '12px', borderRadius: 'var(--border-radius-md)', border: '1px solid var(--color-border-tertiary)' }}>
                    <p style={{ fontSize: '12px', fontWeight: '600', color: 'var(--color-text-secondary)', marginBottom: '10px', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Photo Placement</p>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>X Position</label>
                        <input type="number" value={editingTemplate.imageConfig?.x || 0} onChange={e => setEditingTemplate({ ...editingTemplate, imageConfig: { ...(editingTemplate.imageConfig || { x: 0, y: 0, width: 200, height: 200 }), x: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Y Position</label>
                        <input type="number" value={editingTemplate.imageConfig?.y || 0} onChange={e => setEditingTemplate({ ...editingTemplate, imageConfig: { ...(editingTemplate.imageConfig || { x: 0, y: 0, width: 200, height: 200 }), y: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Width</label>
                        <input type="number" value={editingTemplate.imageConfig?.width || 200} onChange={e => setEditingTemplate({ ...editingTemplate, imageConfig: { ...(editingTemplate.imageConfig || { x: 0, y: 0, width: 200, height: 200 }), width: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Height</label>
                        <input type="number" value={editingTemplate.imageConfig?.height || 200} onChange={e => setEditingTemplate({ ...editingTemplate, imageConfig: { ...(editingTemplate.imageConfig || { x: 0, y: 0, width: 200, height: 200 }), height: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                    </div>
                  </div>

                  <div style={{ background: 'white', padding: '12px', borderRadius: 'var(--border-radius-md)', border: '1px solid var(--color-border-tertiary)' }}>
                    <p style={{ fontSize: '12px', fontWeight: '600', color: 'var(--color-text-secondary)', marginBottom: '10px', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Name Overlay</p>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>X Position</label>
                        <input type="number" value={editingTemplate.nameConfig?.x || 0} onChange={e => setEditingTemplate({ ...editingTemplate, nameConfig: { ...(editingTemplate.nameConfig || { x: 0, y: 0, fontSize: 48, color: '#2c3e50' }), x: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Y Position</label>
                        <input type="number" value={editingTemplate.nameConfig?.y || 0} onChange={e => setEditingTemplate({ ...editingTemplate, nameConfig: { ...(editingTemplate.nameConfig || { x: 0, y: 0, fontSize: 48, color: '#2c3e50' }), y: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Font Size</label>
                        <input type="number" value={editingTemplate.nameConfig?.fontSize || 48} onChange={e => setEditingTemplate({ ...editingTemplate, nameConfig: { ...(editingTemplate.nameConfig || { x: 0, y: 0, fontSize: 48, color: '#2c3e50' }), fontSize: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Color (Hex)</label>
                        <input type="text" value={editingTemplate.nameConfig?.color || '#2c3e50'} onChange={e => setEditingTemplate({ ...editingTemplate, nameConfig: { ...(editingTemplate.nameConfig || { x: 0, y: 0, fontSize: 48, color: '#2c3e50' }), color: e.target.value } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                    </div>
                  </div>

                  <div style={{ background: 'white', padding: '12px', borderRadius: 'var(--border-radius-md)', border: '1px solid var(--color-border-tertiary)' }}>
                    <p style={{ fontSize: '12px', fontWeight: '600', color: 'var(--color-text-secondary)', marginBottom: '10px', textTransform: 'uppercase', letterSpacing: '0.05em' }}>Greeting Text</p>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr', gap: '8px', marginBottom: '8px' }}>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Template ({'{AGE}'}, {'{ORDINAL}'})</label>
                        <input type="text" value={editingTemplate.greetingTemplate || ''} onChange={e => setEditingTemplate({ ...editingTemplate, greetingTemplate: e.target.value })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                    </div>
                    <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '8px' }}>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>X Position</label>
                        <input type="number" value={editingTemplate.greetingConfig?.x || 0} onChange={e => setEditingTemplate({ ...editingTemplate, greetingConfig: { ...(editingTemplate.greetingConfig || { x: 0, y: 0, fontSize: 24, color: '#7f8c8d' }), x: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Y Position</label>
                        <input type="number" value={editingTemplate.greetingConfig?.y || 0} onChange={e => setEditingTemplate({ ...editingTemplate, greetingConfig: { ...(editingTemplate.greetingConfig || { x: 0, y: 0, fontSize: 24, color: '#7f8c8d' }), y: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Font Size</label>
                        <input type="number" value={editingTemplate.greetingConfig?.fontSize || 24} onChange={e => setEditingTemplate({ ...editingTemplate, greetingConfig: { ...(editingTemplate.greetingConfig || { x: 0, y: 0, fontSize: 24, color: '#7f8c8d' }), fontSize: parseInt(e.target.value) || 0 } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                      <div>
                        <label style={{ fontSize: '11px', color: '#666' }}>Color (Hex)</label>
                        <input type="text" value={editingTemplate.greetingConfig?.color || '#7f8c8d'} onChange={e => setEditingTemplate({ ...editingTemplate, greetingConfig: { ...(editingTemplate.greetingConfig || { x: 0, y: 0, fontSize: 24, color: '#7f8c8d' }), color: e.target.value } })} style={{ width: '100%', padding: '6px', border: '1px solid #ddd', borderRadius: '4px', fontSize: '12px' }} />
                      </div>
                    </div>
                  </div>
                </div>

                {editingTemplate.imageUrl ? (
                  <div style={{ marginTop: '10px' }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                      <p style={{ fontSize: '12px', fontWeight: '600', color: 'var(--color-text-primary)', margin: 0 }}>Live Preview</p>
                      <span id="img-size-badge" style={{ fontSize: '10px', background: '#e0e7ff', color: '#4338ca', padding: '2px 6px', borderRadius: '4px' }}>Detecting size...</span>
                    </div>
                    <div style={{ position: 'relative', width: '100%', border: '1px solid #eee', background: '#f8f9fa', borderRadius: '8px', overflow: 'hidden' }}>
                      <img 
                        src={editingTemplate.imageUrl} 
                        style={{ width: '100%', height: 'auto', display: 'block' }} 
                        onLoad={(e) => {
                          const img = e.target as HTMLImageElement;
                          setTemplateNaturalSize({ width: img.naturalWidth, height: img.naturalHeight });
                          const badge = document.getElementById('img-size-badge');
                          if (badge) badge.innerText = `${img.naturalWidth} x ${img.naturalHeight}px`;
                        }}
                        id="template-preview-image"
                      />
                      
                      {/* Photo Overlay Preview */}
                      <div style={{ 
                        position: 'absolute', 
                        top: `${((editingTemplate.imageConfig?.y || 0) / templateNaturalSize.height) * 100}%`, 
                        left: `${((editingTemplate.imageConfig?.x || 0) / templateNaturalSize.width) * 100}%`, 
                        width: `${((editingTemplate.imageConfig?.width || 200) / templateNaturalSize.width) * 100}%`, 
                        height: `${((editingTemplate.imageConfig?.height || 200) / templateNaturalSize.height) * 100}%`, 
                        border: '2px solid #3b82f6', 
                        borderRadius: '50%',
                        background: 'rgba(59, 130, 246, 0.2)',
                        display: 'flex',
                        alignItems: 'center',
                        justifyContent: 'center',
                        fontSize: '10px',
                        color: '#1d4ed8',
                        fontWeight: '600',
                        pointerEvents: 'none',
                        boxShadow: '0 0 0 1px rgba(255,255,255,0.5)'
                      }}>
                        Photo
                      </div>

                      {/* Name Overlay Preview */}
                      <div style={{ 
                        position: 'absolute', 
                        top: `${((editingTemplate.nameConfig?.y || 0) / templateNaturalSize.height) * 100}%`, 
                        left: `${((editingTemplate.nameConfig?.x || 0) / templateNaturalSize.width) * 100}%`, 
                        fontSize: `${((editingTemplate.nameConfig?.fontSize || 48) / templateNaturalSize.width) * (document.getElementById('template-preview-image')?.clientWidth || 1000)}px`, 
                        color: editingTemplate.nameConfig?.color || '#2c3e50',
                        fontWeight: 'bold',
                        whiteSpace: 'nowrap',
                        pointerEvents: 'none',
                        transform: editingTemplate.nameConfig?.x === (templateNaturalSize.width / 2) ? 'translateX(-50%)' : 'none'
                      }}>
                        Employee Name
                      </div>

                      {/* Greeting Overlay Preview */}
                      <div style={{ 
                        position: 'absolute', 
                        top: `${((editingTemplate.greetingConfig?.y || 0) / templateNaturalSize.height) * 100}%`, 
                        left: `${((editingTemplate.greetingConfig?.x || 0) / templateNaturalSize.width) * 100}%`, 
                        fontSize: `${((editingTemplate.greetingConfig?.fontSize || 24) / templateNaturalSize.width) * (document.getElementById('template-preview-image')?.clientWidth || 1000)}px`, 
                        color: editingTemplate.greetingConfig?.color || '#7f8c8d',
                        whiteSpace: 'nowrap',
                        pointerEvents: 'none',
                        transform: editingTemplate.greetingConfig?.x === (templateNaturalSize.width / 2) ? 'translateX(-50%)' : 'none'
                      }}>
                        {editingTemplate.greetingTemplate?.replace('{AGE}', '25').replace('{ORDINAL}', 'th').replace('{YEARS}', '5') || 'Happy Birthday!'}
                      </div>
                    </div>
                    <p style={{ fontSize: '11px', color: '#6b7280', marginTop: '8px', fontStyle: 'italic' }}>
                      * Overlay positions are relative to the image's original dimensions.
                    </p>
                  </div>
                ) : (
                  <div style={{ height: '200px', background: '#f3f4f6', borderRadius: '8px', display: 'flex', alignItems: 'center', justifyContent: 'center', color: '#9ca3af', fontSize: '14px', border: '2px dashed #e5e7eb' }}>
                    Upload a background image to see placement preview
                  </div>
                )}
              </div>
            </div>

            <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
              <button onClick={() => setEditingTemplate(null)} style={{ padding: '10px 20px', background: 'transparent', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer' }}>
                Cancel
              </button>
              <button onClick={handleUpdateTemplate} style={{ padding: '10px 20px', background: 'var(--color-background-info)', color: '#1976d2', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', fontWeight: '500' }}>
                Save Changes
              </button>
            </div>
          </div>
        </div>
      )}

      {/* OneDrive File Picker Modal */}
      {oneDriveModal.show && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ background: 'var(--color-background-primary)', padding: '1.5rem', borderRadius: 'var(--border-radius-lg)', width: '90%', maxWidth: '600px', maxHeight: '80vh', display: 'flex', flexDirection: 'column', boxShadow: 'var(--shadow-lg)' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <Cloud size={24} style={{ color: '#0078d4' }} />
                <h3 style={{ fontSize: '18px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>
                  Select File from OneDrive
                </h3>
              </div>
              <button onClick={() => setOneDriveModal(prev => ({ ...prev, show: false }))} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: 'var(--color-text-secondary)' }}>
                <X size={20} />
              </button>
            </div>

            <div style={{ marginBottom: '1rem' }}>
              <input
                type="text"
                placeholder="Search OneDrive files..."
                value={oneDriveSearch}
                onChange={e => setOneDriveSearch(e.target.value)}
                style={{
                  width: '100%',
                  padding: '10px 12px',
                  border: '0.5px solid var(--color-border-secondary)',
                  borderRadius: 'var(--border-radius-md)',
                  fontSize: '14px',
                  background: 'var(--color-background-secondary)',
                  color: 'var(--color-text-primary)'
                }}
              />
            </div>

            <div style={{ flex: 1, overflowY: 'auto', minHeight: '200px', maxHeight: '400px', marginBottom: '1.5rem', border: '1px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-md)' }}>
              {oneDriveModal.loading ? (
                <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', height: '250px', gap: '12px' }}>
                  <div className="loader" style={{ width: '40px', height: '40px', border: '4px solid #f3f3f3', borderTop: '4px solid #0078d4', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                  <p style={{ fontSize: '14px', color: 'var(--color-text-secondary)', margin: 0 }}>Connecting to OneDrive...</p>
                </div>
              ) : oneDriveModal.files.filter(f => f.name.toLowerCase().includes(oneDriveSearch.toLowerCase())).length === 0 ? (
                <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', height: '250px', color: 'var(--color-text-secondary)' }}>
                  <CloudOff size={48} style={{ opacity: 0.5, marginBottom: '12px' }} />
                  <p style={{ fontSize: '14px', margin: 0 }}>No Excel files found in your OneDrive.</p>
                </div>
              ) : (
                <div style={{ display: 'grid' }}>
                  {oneDriveModal.files
                    .filter(f => f.name.toLowerCase().includes(oneDriveSearch.toLowerCase()))
                    .map(file => (
                      <div
                        key={file.id}
                        onClick={() => handleOneDrivePreview(file.id, file.name)}
                        style={{
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'space-between',
                          padding: '12px 16px',
                          cursor: 'pointer',
                          background: 'transparent',
                          transition: 'background 0.2s',
                          borderBottom: '1px solid var(--color-border-tertiary)'
                        }}
                        onMouseEnter={e => e.currentTarget.style.background = 'var(--color-background-secondary)'}
                        onMouseLeave={e => e.currentTarget.style.background = 'transparent'}
                      >
                        <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                          <FileSpreadsheet size={20} style={{ color: '#107c41' }} />
                          <div style={{ textAlign: 'left' }}>
                            <p style={{ fontSize: '14px', fontWeight: '500', margin: 0, color: 'var(--color-text-primary)', wordBreak: 'break-all' }}>{file.name}</p>
                            <p style={{ fontSize: '11px', color: 'var(--color-text-secondary)', margin: '2px 0 0' }}>
                              Folder: {file.folder} • {(file.size / 1024).toFixed(1)} KB
                            </p>
                          </div>
                        </div>
                        <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                          <span style={{ fontSize: '11px', color: 'var(--color-text-secondary)' }}>
                            {new Date(file.lastModified).toLocaleDateString()}
                          </span>
                          <ArrowRight size={14} style={{ color: 'var(--color-text-secondary)' }} />
                        </div>
                      </div>
                    ))}
                </div>
              )}
            </div>

            <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
              <button onClick={() => setOneDriveModal(prev => ({ ...prev, show: false }))} style={{ padding: '8px 16px', background: 'transparent', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', color: 'var(--color-text-primary)', fontSize: '13px' }}>
                Cancel
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Excel Data Preview Modal */}
      {previewModal.show && previewModal.data && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ background: 'var(--color-background-primary)', padding: '1.5rem', borderRadius: 'var(--border-radius-lg)', width: '95%', maxWidth: '800px', maxHeight: '90vh', display: 'flex', flexDirection: 'column', boxShadow: 'var(--shadow-lg)' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                <FileSpreadsheet size={24} style={{ color: '#107c41' }} />
                <div style={{ textAlign: 'left' }}>
                  <h3 style={{ fontSize: '18px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>
                    Preview Excel Data
                  </h3>
                  <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', margin: '2px 0 0' }}>
                    File: <strong style={{ color: 'var(--color-text-primary)' }}>{previewModal.fileName}</strong> ({previewModal.source === 'onedrive' ? 'OneDrive' : 'Local'})
                  </p>
                </div>
              </div>
              <button onClick={() => setPreviewModal({ show: false, data: null, source: '', fileName: '', fileId: '', formData: null })} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: 'var(--color-text-secondary)' }}>
                <X size={20} />
              </button>
            </div>

            {/* Summary Stats Cards */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(130px, 1fr))', gap: '12px', marginBottom: '1.5rem' }}>
              <div style={{ background: 'var(--color-background-secondary)', border: '1px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-md)', padding: '10px 12px', textAlign: 'center' }}>
                <p style={{ fontSize: '11px', color: 'var(--color-text-secondary)', margin: '0 0 4px', textTransform: 'uppercase', fontWeight: '500' }}>Total Rows</p>
                <p style={{ fontSize: '20px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>{previewModal.data.totalRows}</p>
              </div>
              <div style={{ background: 'rgba(46, 125, 50, 0.05)', border: '1px solid rgba(46, 125, 50, 0.15)', borderRadius: 'var(--border-radius-md)', padding: '10px 12px', textAlign: 'center' }}>
                <p style={{ fontSize: '11px', color: '#2e7d32', margin: '0 0 4px', textTransform: 'uppercase', fontWeight: '500' }}>Valid Rows</p>
                <p style={{ fontSize: '20px', fontWeight: '600', margin: 0, color: '#2e7d32' }}>{previewModal.data.validRows}</p>
              </div>
              <div style={{ background: 'rgba(211, 47, 47, 0.05)', border: '1px solid rgba(211, 47, 47, 0.15)', borderRadius: 'var(--border-radius-md)', padding: '10px 12px', textAlign: 'center' }}>
                <p style={{ fontSize: '11px', color: '#c62828', margin: '0 0 4px', textTransform: 'uppercase', fontWeight: '500' }}>Errors</p>
                <p style={{ fontSize: '20px', fontWeight: '600', margin: 0, color: '#c62828' }}>{previewModal.data.invalidRows}</p>
              </div>
              <div style={{ background: 'rgba(25, 118, 210, 0.05)', border: '1px solid rgba(25, 118, 210, 0.15)', borderRadius: 'var(--border-radius-md)', padding: '10px 12px', textAlign: 'center' }}>
                <p style={{ fontSize: '11px', color: '#1565c0', margin: '0 0 4px', textTransform: 'uppercase', fontWeight: '500' }}>New Additions</p>
                <p style={{ fontSize: '20px', fontWeight: '600', margin: 0, color: '#1565c0' }}>{previewModal.data.newEmployees}</p>
              </div>
              <div style={{ background: 'rgba(239, 108, 0, 0.05)', border: '1px solid rgba(239, 108, 0, 0.15)', borderRadius: 'var(--border-radius-md)', padding: '10px 12px', textAlign: 'center' }}>
                <p style={{ fontSize: '11px', color: '#e65100', margin: '0 0 4px', textTransform: 'uppercase', fontWeight: '500' }}>Updates</p>
                <p style={{ fontSize: '20px', fontWeight: '600', margin: 0, color: '#e65100' }}>{previewModal.data.existingEmployees}</p>
              </div>
            </div>

            {/* Data Table */}
            <div style={{ flex: 1, overflow: 'auto', border: '1px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-md)', marginBottom: '1.5rem' }}>
              <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px', textAlign: 'left' }}>
                <thead style={{ background: 'var(--color-background-secondary)', position: 'sticky', top: 0, zIndex: 1, borderBottom: '1px solid var(--color-border-tertiary)' }}>
                  <tr>
                    <th style={{ padding: '10px 12px', color: 'var(--color-text-secondary)', fontWeight: '600', width: '60px' }}>Row</th>
                    <th style={{ padding: '10px 12px', color: 'var(--color-text-secondary)', fontWeight: '600' }}>Name</th>
                    <th style={{ padding: '10px 12px', color: 'var(--color-text-secondary)', fontWeight: '600' }}>Email</th>
                    <th style={{ padding: '10px 12px', color: 'var(--color-text-secondary)', fontWeight: '600', width: '100px' }}>DOB</th>
                    <th style={{ padding: '10px 12px', color: 'var(--color-text-secondary)', fontWeight: '600', width: '100px' }}>DOJ</th>
                    <th style={{ padding: '10px 12px', color: 'var(--color-text-secondary)', fontWeight: '600', width: '120px' }}>Status</th>
                  </tr>
                </thead>
                <tbody>
                  {previewModal.data.rows.map((row) => (
                    <tr key={row.rowIndex} style={{ borderBottom: '1px solid var(--color-border-tertiary)', background: row.valid ? 'transparent' : 'rgba(211, 47, 47, 0.02)' }}>
                      <td style={{ padding: '10px 12px', color: 'var(--color-text-secondary)', fontWeight: '500' }}>{row.rowIndex}</td>
                      <td style={{ padding: '10px 12px', color: 'var(--color-text-primary)', fontWeight: '500' }}>{row.name}</td>
                      <td style={{ padding: '10px 12px', color: 'var(--color-text-primary)' }}>{row.email}</td>
                      <td style={{ padding: '10px 12px', color: 'var(--color-text-primary)' }}>{row.dob}</td>
                      <td style={{ padding: '10px 12px', color: 'var(--color-text-primary)' }}>{row.doj}</td>
                      <td style={{ padding: '10px 12px' }}>
                        {row.valid ? (
                          <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                            <Check size={14} style={{ color: '#2e7d32' }} />
                            <span style={{
                              fontSize: '11px',
                              background: row.action === 'update' ? '#fff3e0' : '#e8f5e9',
                              color: row.action === 'update' ? '#e65100' : '#2e7d32',
                              padding: '2px 6px',
                              borderRadius: '4px',
                              fontWeight: '600'
                            }}>
                              {row.action === 'update' ? 'Update' : 'Add'}
                            </span>
                          </div>
                        ) : (
                          <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }} title={row.error}>
                            <AlertTriangle size={14} style={{ color: '#c62828' }} />
                            <span style={{ fontSize: '11px', color: '#c62828', fontWeight: '500', maxWidth: '100px', whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                              {row.error}
                            </span>
                          </div>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            {/* Error alerts if any */}
            {previewModal.data.invalidRows > 0 && (
              <div style={{ padding: '10px 12px', background: 'rgba(211, 47, 47, 0.05)', border: '1px solid rgba(211, 47, 47, 0.1)', borderRadius: 'var(--border-radius-md)', marginBottom: '1.5rem', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <AlertTriangle size={16} style={{ color: '#c62828', flexShrink: 0 }} />
                <p style={{ fontSize: '12px', color: '#c62828', margin: 0, textAlign: 'left' }}>
                  Warning: <strong>{previewModal.data.invalidRows}</strong> rows have errors and will be skipped during the import process.
                </p>
              </div>
            )}

            <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end' }}>
              <button
                onClick={() => setPreviewModal({ show: false, data: null, source: '', fileName: '', fileId: '', formData: null })}
                style={{ padding: '10px 20px', background: 'transparent', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', color: 'var(--color-text-primary)' }}
              >
                Cancel
              </button>
              <button
                onClick={importPreviewedData}
                disabled={previewModal.data.validRows === 0}
                style={{
                  padding: '10px 20px',
                  background: previewModal.data.validRows === 0 ? '#cccccc' : 'var(--color-primary)',
                  color: '#ffffff',
                  border: 'none',
                  borderRadius: 'var(--border-radius-md)',
                  cursor: previewModal.data.validRows === 0 ? 'not-allowed' : 'pointer',
                  fontWeight: '600',
                  boxShadow: previewModal.data.validRows === 0 ? 'none' : '0 2px 4px rgba(255, 123, 0, 0.2)',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '8px'
                }}
              >
                {previewLoading ? <div className="loader" style={{ width: '16px', height: '16px', border: '2px solid #ccc', borderTop: '2px solid #333', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div> : <Check size={16} />}
                Import {previewModal.data.validRows} Employees
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Login / Signup Screen */}
      {!isAuthenticated ? (
        <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'center', minHeight: '100vh', background: 'var(--color-background-secondary)' }}>
          <div style={{ background: 'var(--color-background-primary)', padding: '2.5rem', borderRadius: '24px', boxShadow: 'var(--shadow-xl)', width: '100%', maxWidth: '400px', textAlign: 'center' }}>
            <img src={techgritLogo} alt="Logo" style={{ height: '60px', marginBottom: '1.5rem' }} />
            <h1 style={{ fontSize: '24px', fontWeight: '700', marginBottom: '0.5rem', color: 'var(--color-text-primary)' }}>
              {authMode === 'login' ? 'Welcome Back' : 'Create Account'}
            </h1>
            <p style={{ color: 'var(--color-text-secondary)', marginBottom: '2rem', fontSize: '14px' }}>
              {authMode === 'login' ? 'Please enter your details to sign in' : 'Join the HR automation system'}
            </p>

            <form onSubmit={authMode === 'login' ? handleLogin : handleSignup} style={{ display: 'grid', gap: '1rem' }}>
              {authMode === 'signup' && (
                <input
                  type="text"
                  placeholder="Full Name"
                  required
                  value={authData.name}
                  onChange={(e) => setAuthData({ ...authData, name: e.target.value })}
                  style={{ padding: '12px 16px', borderRadius: '12px', border: '1px solid var(--color-border-secondary)', background: 'var(--color-background-secondary)', color: 'var(--color-text-primary)' }}
                />
              )}
              <input
                type="email"
                placeholder="Email Address"
                required
                value={authData.email}
                onChange={(e) => setAuthData({ ...authData, email: e.target.value })}
                style={{ padding: '12px 16px', borderRadius: '12px', border: '1px solid var(--color-border-secondary)', background: 'var(--color-background-secondary)', color: 'var(--color-text-primary)' }}
              />
              <input
                type="password"
                placeholder="Password"
                required
                value={authData.password}
                onChange={(e) => setAuthData({ ...authData, password: e.target.value })}
                style={{ padding: '12px 16px', borderRadius: '12px', border: '1px solid var(--color-border-secondary)', background: 'var(--color-background-secondary)', color: 'var(--color-text-primary)' }}
              />
              <button
                type="submit"
                style={{ padding: '12px', background: 'var(--color-primary)', color: 'white', border: 'none', borderRadius: '12px', fontWeight: '600', cursor: 'pointer', marginTop: '1rem' }}
              >
                {authMode === 'login' ? 'Sign In' : 'Sign Up'}
              </button>
            </form>

            <p style={{ marginTop: '1.5rem', fontSize: '14px', color: 'var(--color-text-secondary)' }}>
              {authMode === 'login' ? "Don't have an account? " : "Already have an account? "}
              <button
                onClick={() => setAuthMode(authMode === 'login' ? 'signup' : 'login')}
                style={{ background: 'transparent', border: 'none', color: 'var(--color-primary)', fontWeight: '600', cursor: 'pointer' }}
              >
                {authMode === 'login' ? 'Sign Up' : 'Sign In'}
              </button>
            </p>
          </div>
        </div>
      ) : (
      <div className="app-layout" style={{ maxWidth: '1400px', margin: '0 auto', display: 'flex', flexDirection: 'column', minHeight: '100vh' }}>
        
        {/* Top Navbar */}
        <div className="top-navbar" style={{ 
          display: 'flex', 
          alignItems: 'center', 
          marginBottom: '2rem', 
          gap: '16px', 
          padding: '1rem', 
          background: 'var(--color-background-primary)',
          borderRadius: '16px',
          border: '1px solid var(--color-border-tertiary)',
          boxShadow: '0 2px 4px rgba(0,0,0,0.02)'
        }}>
          <img 
            src={techgritLogo} 
            alt="TechGrit Logo" 
            style={{ height: '50px', width: 'auto', objectFit: 'contain' }} 
          />
          <h2 style={{ fontSize: '16px', fontWeight: '500', color: 'var(--color-text-secondary)', margin: 0, whiteSpace: 'nowrap' }}>
            HR automated mailing system
          </h2>
          
          <div style={{ marginLeft: 'auto', display: 'flex', alignItems: 'center', gap: '16px' }}>
            <div style={{ textAlign: 'right' }}>
              <p style={{ fontSize: '13px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>{currentUser?.name}</p>
              <p style={{ fontSize: '11px', margin: 0, color: 'var(--color-text-secondary)' }}>{currentUser?.email}</p>
            </div>
            <button 
              onClick={toggleTheme}
              style={{
                padding: '8px',
                borderRadius: '50%',
                background: 'var(--color-background-secondary)',
                border: '1px solid var(--color-border-secondary)',
                color: 'var(--color-text-primary)',
                cursor: 'pointer',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'center'
              }}
              title={`Switch to ${theme === 'light' ? 'dark' : 'light'} mode`}
            >
              {theme === 'light' ? <Moon size={20} /> : <Sun size={20} />}
            </button>
            <button
              onClick={handleLogout}
              style={{ padding: '8px 16px', background: '#fee2e2', color: '#b91c1c', border: 'none', borderRadius: '8px', fontSize: '13px', fontWeight: '600', cursor: 'pointer' }}
            >
              Logout
            </button>
          </div>
        </div>


        <div style={{ display: 'flex', gap: '2rem', alignItems: 'flex-start', flex: 1 }}>
          {/* Sidebar */}
          <div className="sidebar" style={{ 
            width: isSidebarCollapsed ? '80px' : '260px', 
            background: '#0F172A', 
            borderRadius: '16px', 
            padding: isSidebarCollapsed ? '1.5rem 0.75rem' : '1.5rem', 
            display: 'flex', 
            flexDirection: 'column',
            boxShadow: '0 4px 6px -1px rgba(0, 0, 0, 0.1)',
            position: 'sticky',
            top: '2rem',
            height: 'calc(100vh - 8rem)',
            transition: 'width 0.3s ease'
          }}>
            <button 
              onClick={() => setIsSidebarCollapsed(!isSidebarCollapsed)}
              style={{ position: 'absolute', right: '-12px', top: '24px', background: 'var(--color-primary)', color: 'white', border: 'none', borderRadius: '50%', width: '24px', height: '24px', display: 'flex', alignItems: 'center', justifyContent: 'center', cursor: 'pointer', zIndex: 10 }}
            >
              <X size={14} style={{ transform: isSidebarCollapsed ? 'rotate(45deg)' : 'none', transition: 'transform 0.3s' }} />
            </button>
            
            {/* Tabs Navigation */}
          <nav className="nav-menu" style={{ display: 'flex', flexDirection: 'column', gap: '8px', flex: 1 }}>
            {[
              { id: 'dashboard', label: 'Dashboard', icon: <LayoutDashboard size={20} /> },
              { id: 'employees', label: 'Employees', icon: <Users size={20} /> },
              { id: 'templates', label: 'Templates', icon: <FileText size={20} /> },
              { id: 'settings', label: 'Settings', icon: <Settings size={20} /> },
              { id: 'profile', label: 'Profile', icon: <User size={20} /> }
            ].map(tab => (
              <button
                key={tab.id}
                onClick={() => setActiveTab(tab.id)}
                style={{
                  padding: '12px 16px',
                  background: activeTab === tab.id ? 'rgba(255, 123, 0, 0.15)' : 'transparent',
                  border: 'none',
                  borderLeft: activeTab === tab.id ? '4px solid var(--color-primary)' : '4px solid transparent',
                  borderRadius: '0 8px 8px 0',
                  cursor: 'pointer',
                  fontSize: '15px',
                  fontWeight: activeTab === tab.id ? '600' : '500',
                  color: activeTab === tab.id ? 'var(--color-primary)' : 'var(--color-text-secondary)',
                  transition: 'all 0.2s',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '12px',
                  justifyContent: isSidebarCollapsed ? 'center' : 'flex-start',
                  overflow: 'hidden',
                  whiteSpace: 'nowrap'
                }}
                title={isSidebarCollapsed ? tab.label : ''}
              >
                {tab.icon}
                {!isSidebarCollapsed && <span>{tab.label}</span>}
              </button>
            ))}
          </nav>



        </div>

        {/* Main Content Area */}
        <div className="main-content" style={{ flex: 1, minWidth: 0 }}>

        {/* Dashboard Tab */}
        {activeTab === 'dashboard' && (
          <div>
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(160px, 1fr))', gap: '12px', marginBottom: '1.5rem' }}>
              <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem' }}>
                <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px' }}>Total Employees</p>
                <p style={{ fontSize: '24px', fontWeight: '500', margin: 0 }}>{employees.length}</p>
              </div>
              <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem' }}>
                <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px' }}>Today's Events</p>
                <p style={{ fontSize: '24px', fontWeight: '500', margin: 0 }}>{todayEvents.length}</p>
              </div>
              <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem' }}>
                <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px' }}>Automation</p>
                <p style={{ fontSize: '14px', fontWeight: '500', margin: 0, color: automationEnabled ? '#2e7d32' : '#d32f2f' }}>
                  {automationEnabled ? '🟢 Active' : '🔴 Inactive'}
                </p>
              </div>
            </div>

            <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem 1.25rem', marginBottom: '1.5rem' }}>
              <h2 style={{ fontSize: '16px', fontWeight: '500', margin: '0 0 1rem', color: 'var(--color-text-primary)' }}>
                📅 Today's Events
              </h2>
              {todayEvents.length > 0 ? (
                <div>
                  {todayEvents.map(event => (
                    <div key={event.id} style={{ borderLeft: `2px solid ${event.type === 'birthday' ? '#64b5f6' : '#81c784'}`, padding: '12px 0 12px 12px', marginBottom: '12px' }}>
                      <p style={{ fontSize: '14px', fontWeight: '500', margin: '0 0 4px', color: 'var(--color-text-primary)' }}>
                        {event.type === 'birthday' ? '🎂' : '🎯'} {event.name} {event.type === 'birthday' ? `(${event.age} yrs)` : `(${event.years} yrs)`}
                      </p>
                      <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: 0 }}>{event.email}</p>
                      <span style={{ display: 'inline-block', background: '#e8f5e9', color: '#2e7d32', padding: '2px 8px', borderRadius: '4px', fontSize: '12px', fontWeight: '500', marginTop: '4px' }}>
                        ✓ Ready
                      </span>
                    </div>
                  ))}
                </div>
              ) : (
                <p style={{ fontSize: '14px', color: 'var(--color-text-secondary)', margin: 0 }}>No events today</p>
              )}
            </div>

            <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem 1.25rem', marginBottom: '1.5rem' }}>
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1rem' }}>
                <h2 style={{ fontSize: '16px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>
                  ✉️ Recent Sent Emails
                </h2>
                {selectedLogs.length > 0 && (
                  <button
                    onClick={handleBulkDeleteLogs}
                    style={{
                      padding: '6px 12px',
                      background: '#fee2e2',
                      border: '1px solid #ef4444',
                      borderRadius: 'var(--border-radius-md)',
                      cursor: 'pointer',
                      color: '#b91c1c',
                      fontWeight: '500',
                      fontSize: '12px',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '4px'
                    }}
                  >
                    <Trash2 size={14} /> Delete Selected ({selectedLogs.length})
                  </button>
                )}
              </div>
              {emailLogs.length > 0 ? (
                <div style={{ maxHeight: '350px', overflowY: 'auto', border: '1px solid var(--color-border-tertiary)', borderRadius: '12px' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px' }}>
                    <thead style={{ position: 'sticky', top: 0, background: 'var(--color-background-primary)', zIndex: 1 }}>
                      <tr style={{ borderBottom: '1px solid var(--color-border-tertiary)' }}>
                        <th style={{ textAlign: 'left', padding: '12px' }}>
                          <input
                            type="checkbox"
                            checked={selectedLogs.length === emailLogs.length && emailLogs.length > 0}
                            onChange={toggleSelectAllLogs}
                            style={{ cursor: 'pointer', width: '16px', height: '16px' }}
                          />
                        </th>
                        <th style={{ textAlign: 'left', padding: '12px', color: 'var(--color-text-secondary)', fontWeight: '600' }}>Recipient</th>
                        <th style={{ textAlign: 'left', padding: '12px', color: 'var(--color-text-secondary)', fontWeight: '600' }}>Type</th>
                        <th style={{ textAlign: 'left', padding: '12px', color: 'var(--color-text-secondary)', fontWeight: '600' }}>Status</th>
                        <th style={{ textAlign: 'left', padding: '12px', color: 'var(--color-text-secondary)', fontWeight: '600' }}>Time</th>
                      </tr>
                    </thead>
                    <tbody>
                      {emailLogs.map(log => (
                        <tr key={log.id} style={{ borderBottom: '0.5px solid var(--color-border-tertiary)', background: selectedLogs.includes(log.id) ? 'var(--color-background-secondary)' : 'transparent', transition: 'background 0.2s' }}>
                          <td style={{ padding: '12px' }}>
                            <input
                              type="checkbox"
                              checked={selectedLogs.includes(log.id)}
                              onChange={() => toggleLogSelection(log.id)}
                              style={{ cursor: 'pointer', width: '16px', height: '16px' }}
                            />
                          </td>
                          <td style={{ padding: '12px', fontWeight: '500' }}>{log.recipientEmail}</td>
                          <td style={{ padding: '12px' }}>
                            <span style={{ 
                              padding: '4px 10px', 
                              borderRadius: '20px', 
                              fontSize: '11px', 
                              fontWeight: '600',
                              textTransform: 'uppercase',
                              background: log.type === 'birthday' ? '#eef2ff' : '#ecfdf5',
                              color: log.type === 'birthday' ? '#4f46e5' : '#10b981'
                            }}>
                              {log.type}
                            </span>
                          </td>
                          <td style={{ padding: '12px' }}>
                            <span style={{ 
                              display: 'inline-flex', 
                              alignItems: 'center', 
                              gap: '4px',
                              color: log.status === 'sent' ? '#059669' : '#dc2626',
                              fontWeight: '600'
                            }}>
                              {log.status === 'sent' ? '✓ Sent' : '✗ Failed'}
                            </span>
                          </td>
                          <td style={{ padding: '12px', color: 'var(--color-text-secondary)' }}>
                            {new Date(log.createdAt).toLocaleString([], { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' })}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

              ) : (
                <p style={{ fontSize: '14px', color: 'var(--color-text-secondary)', margin: 0 }}>No recent activity</p>
              )}
            </div>

            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '12px' }}>
              <button
                onClick={handleSendEmails}
                disabled={todayEvents.length === 0}
                style={{
                  padding: '12px 16px',
                  background: todayEvents.length > 0 ? '#FF7B00' : 'var(--color-background-tertiary)',
                  color: todayEvents.length > 0 ? '#ffffff' : 'var(--color-text-secondary)',
                  border: 'none',
                  borderRadius: 'var(--border-radius-md)',
                  cursor: todayEvents.length > 0 ? 'pointer' : 'not-allowed',
                  fontWeight: '600',
                  fontSize: '14px',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  gap: '8px'
                }}
              >
                <Mail size={16} /> Send Emails Now
              </button>
              <button
                onClick={() => setAutomationEnabled(!automationEnabled)}
                style={{
                  padding: '12px 16px',
                  background: 'var(--color-background-primary)',
                  border: '0.5px solid var(--color-border-secondary)',
                  borderRadius: 'var(--border-radius-md)',
                  cursor: 'pointer',
                  fontWeight: '500',
                  fontSize: '14px',
                  display: 'flex',
                  alignItems: 'center',
                  justifyContent: 'center',
                  gap: '8px',
                  color: 'var(--color-text-primary)'
                }}
              >
                {automationEnabled ? <Pause size={16} /> : <PlayCircle size={16} />}
                {automationEnabled ? 'Pause' : 'Resume'} Schedule
              </button>
            </div>
          </div>
        )}

        {/* Employees Tab */}
        {activeTab === 'employees' && (
          <div>
            <div style={{ display: 'flex', gap: '1rem', marginBottom: '1.5rem', flexWrap: 'wrap', alignItems: 'center' }}>
              <button
                onClick={() => setShowNewForm(!showNewForm)}
                style={{
                  padding: '10px 16px',
                  background: 'var(--color-primary)',
                  border: 'none',
                  borderRadius: 'var(--border-radius-md)',
                  cursor: 'pointer',
                  fontWeight: '600',
                  fontSize: '14px',
                  display: 'flex',
                  alignItems: 'center',
                  gap: '8px',
                  color: '#ffffff',
                  boxShadow: '0 2px 4px rgba(255, 123, 0, 0.2)'
                }}
              >
                <Plus size={16} /> {showNewForm ? 'Hide Form' : 'Add Employee'}
              </button>

              <div style={{
                display: 'flex',
                alignItems: 'center',
                gap: '8px',
                background: 'var(--color-background-primary)',
                border: '0.5px solid var(--color-border-secondary)',
                padding: '4px 8px',
                borderRadius: 'var(--border-radius-md)',
                height: '42px'
              }}>
                <div style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
                  <button
                    style={{
                      padding: '6px 12px',
                      background: 'transparent',
                      border: 'none',
                      borderRadius: 'var(--border-radius-sm)',
                      cursor: 'pointer',
                      fontWeight: '500',
                      fontSize: '13px',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px',
                      color: 'var(--color-text-primary)'
                    }}
                  >
                    {previewLoading && previewModal.source === 'local' ? (
                      <div className="loader" style={{ width: '14px', height: '14px', border: '2px solid #ccc', borderTop: '2px solid #333', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                    ) : (
                      <Upload size={14} />
                    )}
                    Local Excel
                  </button>
                  <input
                    type="file"
                    accept=".xlsx, .xls"
                    onChange={handleLocalPreview}
                    style={{
                      position: 'absolute',
                      top: 0,
                      left: 0,
                      opacity: 0,
                      width: '100%',
                      height: '100%',
                      cursor: 'pointer'
                    }}
                  />
                </div>

                <div style={{ width: '1px', background: 'var(--color-border-secondary)', height: '20px' }} />

                <button
                  onClick={msStatus.connected ? fetchOneDriveFiles : connectMicrosoft}
                  style={{
                    padding: '6px 12px',
                    background: msStatus.connected ? 'rgba(0, 120, 212, 0.08)' : 'transparent',
                    border: 'none',
                    borderRadius: 'var(--border-radius-sm)',
                    cursor: 'pointer',
                    fontWeight: '500',
                    fontSize: '13px',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px',
                    color: msStatus.connected ? '#0078d4' : 'var(--color-text-secondary)',
                    transition: 'all 0.2s'
                  }}
                  title={msStatus.connected ? `OneDrive Connected: ${msStatus.email}` : 'Link Microsoft OneDrive'}
                >
                  {oneDriveModal.loading ? (
                    <div className="loader" style={{ width: '14px', height: '14px', border: '2px solid #ccc', borderTop: '2px solid #0078d4', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                  ) : (
                    <Cloud size={14} />
                  )}
                  {msStatus.connected ? 'OneDrive' : 'Link OneDrive'}
                </button>
              </div>

              <div style={{ flex: 1, position: 'relative' }}>
                <input
                  type="text"
                  placeholder="Search employees by name or email..."
                  value={searchQuery}
                  onChange={e => setSearchQuery(e.target.value)}
                  style={{
                    width: '100%',
                    padding: '10px 16px',
                    border: '0.5px solid var(--color-border-secondary)',
                    borderRadius: 'var(--border-radius-md)',
                    fontSize: '14px',
                    background: 'var(--color-background-primary)',
                    color: 'var(--color-text-primary)'
                  }}
                />
              </div>
            </div>

            {showNewForm && (
              <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem 1.25rem', marginBottom: '1.5rem' }}>
                <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '12px', marginBottom: '12px' }}>
                  <input
                    type="text"
                    placeholder="Full Name"
                    value={newEmployee.name}
                    onChange={e => setNewEmployee({ ...newEmployee, name: e.target.value })}
                    style={{ padding: '8px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px' }}
                  />
                  <input
                    type="email"
                    placeholder="Email"
                    value={newEmployee.email}
                    onChange={e => setNewEmployee({ ...newEmployee, email: e.target.value })}
                    style={{ padding: '8px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px' }}
                  />
                  <input
                    type="date"
                    placeholder="Date of Birth"
                    value={newEmployee.dob}
                    onChange={e => setNewEmployee({ ...newEmployee, dob: e.target.value })}
                    style={{ padding: '8px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px' }}
                  />
                  <input
                    type="date"
                    placeholder="Date of Joining"
                    value={newEmployee.doj}
                    onChange={e => setNewEmployee({ ...newEmployee, doj: e.target.value })}
                    style={{ padding: '8px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px' }}
                  />
                  <input
                    type="file"
                    accept="image/*"
                    onChange={e => setNewEmployee({ ...newEmployee, photo: e.target.files[0] })}
                    style={{ padding: '8px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px' }}
                  />
                </div>
                <button
                  onClick={handleAddEmployee}
                  style={{
                    padding: '8px 16px',
                    background: 'var(--color-primary)',
                    color: '#ffffff',
                    border: 'none',
                    borderRadius: 'var(--border-radius-md)',
                    cursor: 'pointer',
                    fontWeight: '600',
                    fontSize: '14px'
                  }}
                >
                  {editingEmployee ? 'Update Employee' : 'Save Employee'}
                </button>
                {editingEmployee && (
                  <button
                    onClick={() => {
                      setEditingEmployee(null);
                      setNewEmployee({ name: '', email: '', dob: '', doj: '', photo: null });
                      setShowNewForm(false);
                    }}
                    style={{
                      padding: '8px 16px',
                      background: 'transparent',
                      border: '0.5px solid var(--color-border-secondary)',
                      borderRadius: 'var(--border-radius-md)',
                      cursor: 'pointer',
                      fontWeight: '500',
                      fontSize: '14px',
                      marginLeft: '10px'
                    }}
                  >
                    Cancel Edit
                  </button>
                )}
              </div>
            )}

            {employees.length > 0 && (
              <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1rem', background: 'var(--color-background-primary)', padding: '12px 1rem', borderRadius: 'var(--border-radius-lg)', border: '0.5px solid var(--color-border-tertiary)' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <input
                    type="checkbox"
                    checked={selectedEmployees.length === employees.length && employees.length > 0}
                    onChange={toggleSelectAll}
                    style={{ width: '16px', height: '16px', cursor: 'pointer' }}
                  />
                  <span style={{ fontSize: '14px', fontWeight: '500', color: 'var(--color-text-primary)' }}>Select All</span>
                </div>
                {selectedEmployees.length > 0 && (
                  <button
                    onClick={handleBulkDelete}
                    style={{
                      padding: '8px 12px',
                      background: '#fee2e2',
                      border: '1px solid #ef4444',
                      borderRadius: 'var(--border-radius-md)',
                      cursor: 'pointer',
                      color: '#b91c1c',
                      fontWeight: '500',
                      fontSize: '13px',
                      display: 'flex',
                      alignItems: 'center',
                      gap: '6px'
                    }}
                  >
                    <Trash2 size={14} /> Delete Selected ({selectedEmployees.length})
                  </button>
                )}
              </div>
            )}

            <div style={{ display: 'grid', gap: '12px' }}>
              {employees
                .filter(emp => 
                  emp.name.toLowerCase().includes(searchQuery.toLowerCase()) || 
                  emp.email.toLowerCase().includes(searchQuery.toLowerCase())
                )
                .map(emp => (
                <div key={emp.id} style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                    <input
                      type="checkbox"
                      checked={selectedEmployees.includes(emp.id)}
                      onChange={() => toggleEmployeeSelection(emp.id)}
                      style={{ width: '16px', height: '16px', cursor: 'pointer', marginRight: '8px' }}
                    />
                    <div style={{ width: '40px', height: '40px', borderRadius: '50%', background: 'var(--color-background-secondary)', display: 'flex', alignItems: 'center', justifyContent: 'center', fontWeight: '500', fontSize: '12px' }}>
                      {emp.name.split(' ').map(n => n[0]).join('')}
                    </div>
                    <div>
                      <p style={{ fontSize: '14px', fontWeight: '500', margin: '0 0 4px', color: 'var(--color-text-primary)' }}>{emp.name}</p>
                      <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', margin: 0 }}>{emp.email}</p>
                      <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', margin: '4px 0 0' }}>DOB: {new Date(emp.dob).toLocaleDateString()} | DOJ: {new Date(emp.doj).toLocaleDateString()}</p>
                    </div>
                  </div>
                  <div style={{ display: 'flex', gap: '8px' }}>
                    <button
                      onClick={() => handleEditEmployee(emp)}
                      style={{
                        padding: '8px 12px',
                        background: 'transparent',
                        border: '0.5px solid var(--color-border-secondary)',
                        borderRadius: 'var(--border-radius-md)',
                        cursor: 'pointer',
                        color: '#1976d2'
                      }}
                    >
                      Edit
                    </button>
                    <button
                      onClick={() => handleDeleteEmployee(emp.id)}
                      style={{
                        padding: '8px 12px',
                        background: 'transparent',
                        border: '0.5px solid var(--color-border-secondary)',
                        borderRadius: 'var(--border-radius-md)',
                        cursor: 'pointer',
                        color: '#d32f2f'
                      }}
                    >
                      <Trash2 size={16} />
                    </button>
                  </div>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Templates Tab */}
        {activeTab === 'templates' && (
          <div style={{ display: 'grid', gap: '12px' }}>
            {templates.map(template => (
              <div key={template.id} style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem 1.25rem' }}>
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '8px' }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                    <p style={{ fontSize: '14px', fontWeight: '500', margin: 0, color: 'var(--color-text-primary)', textTransform: 'capitalize' }}>{template.type}</p>
                    {template.isDefault && (
                      <span style={{ background: '#e8f5e9', color: '#2e7d32', padding: '2px 8px', borderRadius: '4px', fontSize: '10px', fontWeight: '600', textTransform: 'uppercase' }}>
                        Default
                      </span>
                    )}
                  </div>
                  <div style={{ display: 'flex', gap: '8px' }}>
                    {!template.isDefault && (
                      <button 
                        onClick={() => handleSetDefaultTemplate(template.id)}
                        style={{ padding: '8px 12px', background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', fontSize: '12px', fontWeight: '500', color: 'var(--color-text-primary)' }}
                      >
                        Set as Default
                      </button>
                    )}
                    <button 
                      onClick={() => setEditingTemplate(template)}
                      style={{ padding: '8px 12px', background: 'var(--color-background-secondary)', border: 'none', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', fontSize: '12px', fontWeight: '500', color: 'var(--color-text-primary)' }}
                    >
                      Edit
                    </button>
                  </div>
                </div>
                <div style={{ marginTop: '1rem', borderTop: '1px solid var(--color-border-secondary)', paddingTop: '1rem' }}>
                  <div style={{ display: 'flex', gap: '2rem' }}>
                    <div style={{ flex: 1 }}>
                      <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', marginBottom: '8px' }}>Official TechGrit Design</p>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '12px' }}>
                        <input
                          type="file"
                          accept="image/*"
                          onChange={(e) => handleTemplateImageUpload(template.id, e)}
                          style={{ fontSize: '12px' }}
                        />
                        {isUploading ? (
                          <div style={{ width: '16px', height: '16px', border: '2px solid #ccc', borderTop: '2px solid #333', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                        ) : template.imageUrl && (
                          <span style={{ fontSize: '12px', color: '#2e7d32', fontWeight: '500' }}>✓ Design active</span>
                        )}
                      </div>
                    </div>
                    {template.imageUrl && (
                      <div style={{ width: '150px', height: '150px', border: '1px dashed var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', overflow: 'hidden', display: 'flex', alignItems: 'center', justifyContent: 'center', background: '#fafafa' }}>
                        <img src={template.imageUrl} alt={`${template.type} Design`} style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain' }} />
                      </div>
                    )}
                  </div>
                </div>
              </div>
            ))}
          </div>
        )}

        {/* Settings Tab */}
        {activeTab === 'settings' && (
          <div style={{ background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-tertiary)', borderRadius: 'var(--border-radius-lg)', padding: '1rem 1.25rem' }}>
            <div style={{ marginTop: '0rem' }}>
              <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px', fontWeight: '500' }}>Automation Schedule</p>
              <div style={{ background: 'var(--color-background-secondary)', padding: '16px', borderRadius: 'var(--border-radius-md)', display: 'flex', alignItems: 'center', gap: '16px', justifyContent: 'space-between' }}>
                <div>
                  <p style={{ fontSize: '14px', margin: 0, color: 'var(--color-text-primary)', fontWeight: '500' }}>⏰ Scheduled daily at {automationTime}</p>
                  <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', margin: '4px 0 0' }}>Checks for birthdays and anniversaries across all employees</p>
                </div>
                <div style={{ display: 'flex', gap: '8px' }}>
                  <input
                    type="time"
                    value={automationTime}
                    onChange={e => setAutomationTime(e.target.value)}
                    style={{ padding: '8px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px' }}
                  />
                  <button
                    onClick={handleSaveAutomationTime}
                    style={{ padding: '8px 16px', background: 'var(--color-background-primary)', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', fontSize: '13px', fontWeight: '500' }}
                  >
                    Update
                  </button>
                </div>
              </div>
            </div>

            <div style={{ marginTop: '2rem', borderTop: '1px solid var(--color-border-tertiary)', paddingTop: '2rem' }}>
              <h2 style={{ fontSize: '16px', fontWeight: '500', margin: '0 0 1.5rem', color: 'var(--color-text-primary)' }}>Email Sender Configuration (SMTP)</h2>
              
              <div style={{ display: 'grid', gap: '1rem' }}>
                <div>
                  <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px', fontWeight: '500' }}>SMTP User (Gmail)</p>
                  <input
                    type="text"
                    value={smtpSettings.EMAIL_USER}
                    onChange={e => setSmtpSettings({ ...smtpSettings, EMAIL_USER: e.target.value })}
                    style={{ width: '100%', padding: '10px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px' }}
                    placeholder="example@gmail.com"
                  />
                </div>

                <div>
                  <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px', fontWeight: '500' }}>SMTP Password / App Password</p>
                  <div style={{ display: 'flex', gap: '8px' }}>
                    <input
                      type={showSmtpPassword ? 'text' : 'password'}
                      value={smtpSettings.EMAIL_PASSWORD}
                      onChange={e => setSmtpSettings({ ...smtpSettings, EMAIL_PASSWORD: e.target.value })}
                      style={{ flex: 1, padding: '10px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px' }}
                      placeholder="Enter app password"
                    />
                    <button onClick={() => setShowSmtpPassword(!showSmtpPassword)} style={{ padding: '8px 12px', background: 'var(--color-background-secondary)', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer' }}>
                      {showSmtpPassword ? <EyeOff size={16} /> : <Eye size={16} />}
                    </button>
                  </div>
                </div>

                <div>
                  <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px', fontWeight: '500' }}>Display Name / From Email</p>
                  <input
                    type="text"
                    value={smtpSettings.EMAIL_FROM}
                    onChange={e => setSmtpSettings({ ...smtpSettings, EMAIL_FROM: e.target.value })}
                    style={{ width: '100%', padding: '10px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px' }}
                    placeholder="HR Team <hr@company.com>"
                  />
                </div>

                <div style={{ padding: '16px', background: 'var(--color-background-info)', borderRadius: 'var(--border-radius-md)', border: '1px dashed var(--color-border-secondary)', marginTop: '0.5rem' }}>
                  <p style={{ fontSize: '13px', color: 'var(--color-primary)', margin: '0 0 8px', fontWeight: '600' }}>📢 Organization Broadcast (Optional)</p>
                  <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', margin: '0 0 12px' }}>Enter a group email (e.g. all@company.com) to notify the whole organization about birthdays/anniversaries.</p>
                  <input
                    type="email"
                    value={smtpSettings.BROADCAST_EMAIL || ''}
                    onChange={e => setSmtpSettings({ ...smtpSettings, BROADCAST_EMAIL: e.target.value })}
                    style={{ width: '100%', padding: '10px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px' }}
                    placeholder="all@company.com"
                  />
                </div>

                <button
                  onClick={handleSaveSmtpSettings}
                  style={{
                    marginTop: '0.5rem',
                    padding: '12px 24px',
                    background: 'var(--color-primary)',
                    color: '#ffffff',
                    border: 'none',
                    borderRadius: 'var(--border-radius-md)',
                    cursor: 'pointer',
                    fontWeight: '600',
                    fontSize: '14px',
                    width: 'fit-content',
                    boxShadow: '0 2px 4px rgba(255, 123, 0, 0.2)'
                  }}
                >
                  Save SMTP Settings
                </button>
              </div>
            </div>

            {/* Microsoft Account Integration Card */}
            <div style={{ marginTop: '2rem', borderTop: '1px solid var(--color-border-tertiary)', paddingTop: '2rem' }}>
              <h2 style={{ fontSize: '16px', fontWeight: '500', margin: '0 0 0.5rem', color: 'var(--color-text-primary)', display: 'flex', alignItems: 'center', gap: '8px' }}>
                <Cloud size={20} style={{ color: '#0078d4' }} /> Microsoft Integration
              </h2>
              <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', margin: '0 0 1.5rem', textAlign: 'left' }}>
                Connect your corporate or personal Microsoft account to import bulk employee lists directly from your OneDrive.
              </p>

              <div style={{
                background: 'var(--color-background-secondary)',
                border: '1px solid var(--color-border-tertiary)',
                borderRadius: 'var(--border-radius-lg)',
                padding: '1.5rem',
                display: 'flex',
                alignItems: 'center',
                justifyContent: 'space-between',
                flexWrap: 'wrap',
                gap: '1.5rem'
              }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '1rem' }}>
                  <div style={{
                    width: '48px',
                    height: '48px',
                    borderRadius: '12px',
                    background: msStatus.connected ? 'rgba(0, 120, 212, 0.1)' : 'var(--color-background-primary)',
                    display: 'flex',
                    alignItems: 'center',
                    justifyContent: 'center',
                    border: '1px solid var(--color-border-secondary)'
                  }}>
                    {msStatus.connected ? (
                      <Cloud size={24} style={{ color: '#0078d4' }} />
                    ) : (
                      <CloudOff size={24} style={{ color: 'var(--color-text-secondary)' }} />
                    )}
                  </div>
                  <div style={{ textAlign: 'left' }}>
                    <p style={{ fontSize: '14px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>
                      {msStatus.connected ? 'Microsoft Account Connected' : 'Microsoft Account Disconnected'}
                    </p>
                    <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', margin: '4px 0 0' }}>
                      {msStatus.connected ? (
                        <span>Connected as <strong style={{ color: 'var(--color-text-primary)' }}>{msStatus.displayName || msStatus.email}</strong> ({msStatus.email})</span>
                      ) : (
                        'No Microsoft account connected to this organization yet.'
                      )}
                    </p>
                  </div>
                </div>

                <div>
                  {msStatus.connected ? (
                    <div style={{ display: 'flex', gap: '12px' }}>
                      <button
                        onClick={fetchOneDriveFiles}
                        style={{
                          padding: '10px 16px',
                          background: 'rgba(0, 120, 212, 0.1)',
                          color: '#0078d4',
                          border: 'none',
                          borderRadius: 'var(--border-radius-md)',
                          cursor: 'pointer',
                          fontWeight: '600',
                          fontSize: '13px',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '6px'
                        }}
                      >
                        <RefreshCw size={14} /> Browse OneDrive
                      </button>
                      <button
                        onClick={disconnectMicrosoft}
                        disabled={msLoading}
                        style={{
                          padding: '10px 16px',
                          background: 'transparent',
                          border: '1px solid #ef4444',
                          color: '#ef4444',
                          borderRadius: 'var(--border-radius-md)',
                          cursor: 'pointer',
                          fontWeight: '500',
                          fontSize: '13px'
                        }}
                      >
                        {msLoading ? 'Disconnecting...' : 'Disconnect'}
                      </button>
                    </div>
                  ) : (
                    <button
                      onClick={connectMicrosoft}
                      disabled={msLoading}
                      style={{
                        padding: '10px 20px',
                        background: '#0078d4',
                        color: 'white',
                        border: 'none',
                        borderRadius: 'var(--border-radius-md)',
                        cursor: 'pointer',
                        fontWeight: '600',
                        fontSize: '13px',
                        display: 'flex',
                        alignItems: 'center',
                        gap: '8px',
                        boxShadow: '0 2px 4px rgba(0, 120, 212, 0.2)'
                      }}
                    >
                      {msLoading ? (
                        <div className="loader" style={{ width: '14px', height: '14px', border: '2px solid #ccc', borderTop: '2px solid #333', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                      ) : (
                        <Cloud size={16} />
                      )}
                      Connect Microsoft Account
                    </button>
                  )}
                </div>
              </div>
            </div>
          </div>
        )}

        {/* Profile Tab */}
        {activeTab === 'profile' && (
          <div style={{ maxWidth: '800px', margin: '0 auto' }}>
            <div style={{ background: 'white', borderRadius: '16px', padding: '2rem', boxShadow: 'var(--shadow-sm)' }}>
              <h2 style={{ fontSize: '1.5rem', fontWeight: '700', marginBottom: '2rem', color: 'var(--color-text-primary)' }}>Organization Profile</h2>
              
              <div style={{ display: 'grid', gap: '2rem' }}>
                <div style={{ display: 'flex', alignItems: 'center', gap: '2rem' }}>
                  <div style={{ 
                    width: '120px', 
                    height: '120px', 
                    borderRadius: '16px', 
                    background: '#f8fafc', 
                    display: 'flex', 
                    alignItems: 'center', 
                    justifyContent: 'center',
                    border: '2px dashed #e2e8f0'
                  }}>
                    <img src="http://localhost:3001/uploads/birthday_official.png" style={{ maxWidth: '80%', height: 'auto', opacity: 0.5 }} alt="Logo Placeholder" />
                  </div>
                  <div>
                    <button style={{ 
                      padding: '0.75rem 1.5rem', 
                      background: 'var(--color-primary)', 
                      color: 'white', 
                      borderRadius: '8px', 
                      border: 'none', 
                      fontWeight: '600',
                      cursor: 'pointer'
                    }}>Change Organization Logo</button>
                    <p style={{ marginTop: '0.5rem', fontSize: '0.875rem', color: 'var(--color-text-secondary)' }}>Recommended size: 512x512px. PNG or SVG.</p>
                  </div>
                </div>

                <div style={{ display: 'grid', gap: '1.25rem' }}>
                  <div>
                    <label style={{ display: 'block', marginBottom: '0.5rem', fontSize: '0.875rem', fontWeight: '600', color: 'var(--color-text-secondary)' }}>Organization Name</label>
                    <input 
                      type="text" 
                      defaultValue="TechGrit" 
                      style={{ width: '100%', padding: '0.75rem', borderRadius: '8px', border: '1px solid var(--color-border-primary)', outline: 'none' }} 
                    />
                  </div>
                  <div>
                    <label style={{ display: 'block', marginBottom: '0.5rem', fontSize: '0.875rem', fontWeight: '600', color: 'var(--color-text-secondary)' }}>Domain</label>
                    <input 
                      type="text" 
                      defaultValue="techgrit.com" 
                      style={{ width: '100%', padding: '0.75rem', borderRadius: '8px', border: '1px solid var(--color-border-primary)', outline: 'none' }} 
                    />
                  </div>
                </div>

                <div style={{ paddingTop: '1rem', borderTop: '1px solid #f1f5f9', display: 'flex', justifyContent: 'flex-end' }}>
                  <button style={{ 
                    padding: '0.75rem 2rem', 
                    background: 'var(--color-primary)', 
                    color: 'white', 
                    borderRadius: '8px', 
                    border: 'none', 
                    fontWeight: '600',
                    cursor: 'pointer',
                    boxShadow: '0 4px 6px -1px rgba(255, 123, 0, 0.2)'
                  }}>Save Profile Changes</button>
                </div>
              </div>
            </div>
          </div>
        )}
        </div>
        </div>
      </div>
    )}
    </div>
  );
}