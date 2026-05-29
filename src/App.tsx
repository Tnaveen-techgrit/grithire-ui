import React, { useState, useEffect } from 'react';
import { Upload, Mail, Settings, PlayCircle, Pause, Trash2, Plus, Eye, EyeOff, X, Moon, Sun, LayoutDashboard, Users, FileText, User, ChevronLeft, ChevronRight } from 'lucide-react';
import techgritLogo from './assets/techgrit-logo.png';

const API_BASE = 'http://localhost:8000';

export default function HREmailAutomation() {
  const [activeTab, setActiveTab] = useState('dashboard');
  const [employees, setEmployees] = useState([]);
  const [templates, setTemplates] = useState([]);
  const [automationEnabled, setAutomationEnabled] = useState(true);
  const [todayEvents, setTodayEvents] = useState([]);
  const [newEmployee, setNewEmployee] = useState({ name: '', email: '', dob: '', doj: '' });
  const [showNewForm, setShowNewForm] = useState(false);
  const [apiKey, setApiKey] = useState('');
  const [showApiKey, setShowApiKey] = useState(false);
  const [smtpSettings, setSmtpSettings] = useState({ EMAIL_USER: '', EMAIL_PASSWORD: '', EMAIL_FROM: '' });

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
  const [currentUser, setCurrentUser] = useState(null);
  const [isMicrosoftConnected, setIsMicrosoftConnected] = useState(false);
  const [showMicrosoftLogin, setShowMicrosoftLogin] = useState(false);
  const [isSyncing, setIsSyncing] = useState(false);
  const [onedriveFiles, setOnedriveFiles] = useState([]);
  const [showFilePicker, setShowFilePicker] = useState(false);
  const [onedriveLinked, setOnedriveLinked] = useState({ linked: false, fileId: null, fileName: null });
  const [previewData, setPreviewData] = useState(null);
  const [isPreviewLoading, setIsPreviewLoading] = useState(false);

  useEffect(() => {
    // Check for saved session
    const savedUser = localStorage.getItem('hr_user');
    if (savedUser) {
      setCurrentUser(JSON.parse(savedUser));
      setIsAuthenticated(true);
    }

    // Check for Microsoft 365 redirect query parameters
    const params = new URLSearchParams(window.location.search);
    const msConnected = params.get('ms_connected');
    const msEmail = params.get('ms_email');
    const msError = params.get('ms_error');

    if (msConnected === 'true') {
      setIsMicrosoftConnected(true);
      showAlert('Success', `Connected to Microsoft 365! (${msEmail})`, 'success');
      window.history.replaceState({}, document.title, window.location.pathname);
    } else if (msError) {
      showAlert('Connection Failed', `Failed to connect Microsoft 365: ${decodeURIComponent(msError)}`, 'error');
      window.history.replaceState({}, document.title, window.location.pathname);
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
        fetchMicrosoftStatus(),
        fetchAutomationStatus(),
        fetchOneDriveLinked()
      ]);
    } catch (error) {
      console.error('Failed to load initial data:', error);
    } finally {
      setIsLoading(false);
    }
  };

  const fetchOneDriveLinked = async () => {
    try {
      const response = await fetch(`${API_BASE}/automation/onedrive`);
      const data = await response.json();
      if (data && typeof data.linked !== 'undefined') {
        setOnedriveLinked({ linked: !!data.linked, fileId: data.fileId || null, fileName: data.fileName || null });
      }
    } catch (error) {
      console.error('Failed to fetch OneDrive linked file info:', error);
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

  const fetchMicrosoftStatus = async () => {
    try {
      const response = await fetch(`${API_BASE}/microsoft/status`);
      const data = await response.json();
      setIsMicrosoftConnected(!!data.connected);
    } catch (error) {
      console.error('Failed to fetch Microsoft status:', error);
    }
  };

  const fetchAutomationStatus = async () => {
    try {
      const response = await fetch(`${API_BASE}/automation/status`);
      const data = await response.json();
      setAutomationEnabled(!!data.enabled);
    } catch (error) {
      console.error('Failed to fetch automation status:', error);
    }
  };

  const handleToggleAutomation = async () => {
    setIsLoading(true);
    const nextState = !automationEnabled;
    try {
      const response = await fetch(`${API_BASE}/automation/toggle`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ enabled: nextState })
      });
      const data = await response.json();
      setAutomationEnabled(nextState);
      showAlert('Success', data.message || `Automation schedule status updated.`, 'success');
    } catch (error) {
      console.error('Failed to toggle automation schedule:', error);
      showAlert('Error', 'Failed to update automation schedule on server.', 'error');
    } finally {
      setIsLoading(false);
    }
  };

  const handleConnectMicrosoft = async () => {
    setIsLoading(true);
    try {
      const response = await fetch(`${API_BASE}/microsoft/auth-url`);
      const data = await response.json();
      if (data.url) {
        window.location.href = data.url;
      } else {
        showAlert('Error', 'Failed to retrieve Microsoft auth URL.', 'error');
      }
    } catch (error) {
      console.error('Failed to retrieve Microsoft auth URL:', error);
      showAlert('Error', 'Failed to connect to Microsoft service.', 'error');
    } finally {
      setIsLoading(false);
    }
  };

  const handleFinishMicrosoftLogin = () => {
    setIsLoading(true);
    setShowMicrosoftLogin(false);
    setTimeout(() => {
      setIsMicrosoftConnected(true);
      setIsLoading(false);
      showAlert('Success', 'Connected to Microsoft 365!', 'success');
    }, 1000);
  };

  const handleDisconnectMicrosoft = async () => {
    setIsLoading(true);
    try {
      const response = await fetch(`${API_BASE}/microsoft/disconnect`, { method: 'POST' });
      const data = await response.json();
      if (data.success) {
        setIsMicrosoftConnected(false);
        showAlert('Disconnected', 'Microsoft account has been disconnected.', 'info');
      } else {
        showAlert('Error', 'Failed to disconnect Microsoft account.', 'error');
      }
    } catch (error) {
      console.error('Failed to disconnect Microsoft account:', error);
      showAlert('Error', 'Failed to disconnect Microsoft account.', 'error');
    } finally {
      setIsLoading(false);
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

  const handleLoadPreview = async (fileId, fileName) => {
    setIsPreviewLoading(true);
    setPreviewData(null);
    try {
      const response = await fetch(`${API_BASE}/microsoft/file-data?fileId=${fileId}`);
      const data = await response.json();
      if (data.success) {
        setPreviewData({
          fileId,
          fileName,
          totalRows: data.totalRows,
          validRows: data.validRows,
          invalidRows: data.invalidRows,
          newEmployees: data.newEmployees,
          existingEmployees: data.existingEmployees,
          rows: data.rows || [],
          errors: data.errors || []
        });
      } else {
        showAlert('Preview Error', data.message || 'Failed to retrieve Excel preview data.', 'error');
      }
    } catch (err) {
      console.error('Failed to load file preview:', err);
      showAlert('Preview Error', 'Failed to retrieve file preview from server.', 'error');
    } finally {
      setIsPreviewLoading(false);
    }
  };

  const handleOneDriveSync = async (selectedFileId = null, selectedFileName = null) => {
    setIsSyncing(true);
    // Ensure we don't pass React synthetic events
    const fileId = typeof selectedFileId === 'string' ? selectedFileId : null;
    const fileName = typeof selectedFileName === 'string' ? selectedFileName : null;
    try {
      const response = await fetch(`${API_BASE}/automation/sync-onedrive`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ 
          fileId: fileId || undefined,
          fileName: fileName || undefined
        })
      });
      const result = await response.json();
      if (result.success) {
        setShowFilePicker(false);
        showAlert('OneDrive Sync Status', `✅ OneDrive sync completed successfully!\nFile: ${result.message}\nAdded: ${result.added}\nUpdated: ${result.updated}\nErrors: ${result.errors.length}${result.errors.length > 0 ? '\n\nFirst error: ' + result.errors[0] : ''}`, result.errors.length > 0 ? 'warning' : 'success');
        fetchEmployees();
        fetchEvents();
        fetchOneDriveLinked();
      } else if (result.code === 'FILE_NOT_FOUND') {
        // Fetch files to present the manual file picker
        setIsLoading(true);
        try {
          const filesResponse = await fetch(`${API_BASE}/microsoft/files`);
          const filesResult = await filesResponse.json();
          if (filesResult.success && Array.isArray(filesResult.files)) {
            setOnedriveFiles(filesResult.files);
            setShowFilePicker(true);
            setPreviewData(null);
            showAlert('Select OneDrive File', filesResult.message || 'Please select the Excel file you want to link from your OneDrive.', 'info');
          } else {
            showAlert('OneDrive Sync Status', filesResult.message || '❌ No file found, and we could not load your OneDrive files. Ensure Microsoft 365 is connected in Settings.', 'error');
          }
        } catch (fileErr) {
          console.error('Failed to load OneDrive files:', fileErr);
          showAlert('OneDrive Sync Status', '❌ Connection failed. Ensure Microsoft Account is connected under Settings.', 'error');
        } finally {
          setIsLoading(false);
        }
      } else {
        // Detect common auth/token errors and prompt a reconnect
        const msg = result.message || '';
        const authIssue = /not connected|token expired|not connected or token expired|invalid_grant|invalid_request/i.test(msg) || result.code === 'AUTH_REQUIRED';
        if (authIssue) {
          // Refresh status and prompt user to reconnect
          try { await fetchMicrosoftStatus(); } catch (e) { /* ignore */ }
          showAlert('Microsoft Connection', 'Microsoft account appears disconnected or the token expired. Please reconnect via Settings → Connect Microsoft.', 'error');
        } else {
          showAlert('OneDrive Sync Status', `❌ Sync failed: ${msg}`, 'error');
        }
      }
    } catch (error) {
      console.error('OneDrive Sync failed:', error);
      const errMsg = (error && (error.message || JSON.stringify(error))) || 'Connection failed';
      const authIssue = /not connected|token expired|invalid_grant|invalid_request/i.test(errMsg);
      if (authIssue) {
        try { await fetchMicrosoftStatus(); } catch (e) { /* ignore */ }
        showAlert('Microsoft Connection', 'Microsoft account appears disconnected or the token expired. Please reconnect via Settings → Connect Microsoft.', 'error');
      } else {
        showAlert('Error', '❌ Connection failed. Ensure Microsoft Account is connected under Settings.', 'error');
      }
    } finally {
      setIsSyncing(false);
    }
  };

  const handleUnlinkOneDrive = async () => {
    setIsLoading(true);
    try {
      const response = await fetch(`${API_BASE}/automation/unlink-onedrive`, {
        method: 'POST',
      });
      const result = await response.json();
      if (result.success) {
        showAlert('Success', 'OneDrive file successfully unlinked.', 'success');
        fetchOneDriveLinked();
      } else {
        showAlert('Error', result.message || 'Failed to unlink file.', 'error');
      }
    } catch (error) {
      console.error('Failed to unlink OneDrive file:', error);
      showAlert('Error', 'Failed to connect to the server.', 'error');
    } finally {
      setIsLoading(false);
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

      {/* OneDrive File Picker Modal */}
      {showFilePicker && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ 
            background: 'var(--color-background-primary)', 
            padding: '1.5rem', 
            borderRadius: 'var(--border-radius-lg)', 
            width: '90%', 
            maxWidth: previewData ? '850px' : '500px', 
            maxHeight: '85vh', 
            boxShadow: 'var(--shadow-lg)', 
            display: 'flex', 
            flexDirection: 'column',
            transition: 'max-width 0.3s ease-in-out'
          }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem', flexShrink: 0 }}>
              <h3 style={{ fontSize: '18px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>
                {previewData ? `📊 Preview: ${previewData.fileName}` : '☁️ Pick Excel File from OneDrive'}
              </h3>
              <button onClick={() => setShowFilePicker(false)} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: 'var(--color-text-secondary)' }}>
                <X size={20} />
              </button>
            </div>

            <div style={{ overflowY: 'auto', flexGrow: 1, marginBottom: '1.5rem', display: 'flex', flexDirection: 'column', gap: '12px' }}>
              {isPreviewLoading ? (
                <div style={{ display: 'flex', flexDirection: 'column', alignItems: 'center', justifyContent: 'center', padding: '40px', gap: '12px' }}>
                  <div className="loader" style={{ width: '40px', height: '40px', border: '3px solid var(--color-border-secondary)', borderTop: '3px solid var(--color-text-link)', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>
                  <span style={{ fontSize: '14px', color: 'var(--color-text-secondary)' }}>Downloading and parsing Excel data...</span>
                </div>
              ) : previewData ? (
                // PREVIEW VIEW
                <div style={{ display: 'flex', flexDirection: 'column', gap: '16px' }}>
                  {/* Summary Cards */}
                  <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(130px, 1fr))', gap: '10px' }}>
                    <div style={{ padding: '12px', background: 'var(--color-background-secondary)', border: '1px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', textAlign: 'center' }}>
                      <div style={{ fontSize: '20px', fontWeight: 'bold', color: 'var(--color-text-primary)' }}>{previewData.totalRows}</div>
                      <div style={{ fontSize: '11px', color: 'var(--color-text-secondary)' }}>Total Rows</div>
                    </div>
                    <div style={{ padding: '12px', background: '#d4edda', border: '1px solid #c3e6cb', borderRadius: 'var(--border-radius-md)', textAlign: 'center' }}>
                      <div style={{ fontSize: '20px', fontWeight: 'bold', color: '#155724' }}>{previewData.validRows}</div>
                      <div style={{ fontSize: '11px', color: '#155724' }}>Valid Rows</div>
                    </div>
                    <div style={{ padding: '12px', background: '#f8d7da', border: '1px solid #f5c6cb', borderRadius: 'var(--border-radius-md)', textAlign: 'center' }}>
                      <div style={{ fontSize: '20px', fontWeight: 'bold', color: '#721c24' }}>{previewData.invalidRows}</div>
                      <div style={{ fontSize: '11px', color: '#721c24' }}>Invalid Rows</div>
                    </div>
                    <div style={{ padding: '12px', background: '#cce5ff', border: '1px solid #b8daff', borderRadius: 'var(--border-radius-md)', textAlign: 'center' }}>
                      <div style={{ fontSize: '20px', fontWeight: 'bold', color: '#004085' }}>{previewData.newEmployees}</div>
                      <div style={{ fontSize: '11px', color: '#004085' }}>To Add</div>
                    </div>
                    <div style={{ padding: '12px', background: '#fff3cd', border: '1px solid #ffeeba', borderRadius: 'var(--border-radius-md)', textAlign: 'center' }}>
                      <div style={{ fontSize: '20px', fontWeight: 'bold', color: '#856404' }}>{previewData.existingEmployees}</div>
                      <div style={{ fontSize: '11px', color: '#856404' }}>To Update</div>
                    </div>
                  </div>

                  {/* Excel Rows Table */}
                  <div style={{ border: '1px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', overflowX: 'auto', maxHeight: '300px' }}>
                    <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px', textAlign: 'left' }}>
                      <thead>
                        <tr style={{ background: 'var(--color-background-secondary)', borderBottom: '1px solid var(--color-border-secondary)' }}>
                          <th style={{ padding: '10px 12px', fontWeight: '600', color: 'var(--color-text-primary)' }}>Row</th>
                          <th style={{ padding: '10px 12px', fontWeight: '600', color: 'var(--color-text-primary)' }}>Name</th>
                          <th style={{ padding: '10px 12px', fontWeight: '600', color: 'var(--color-text-primary)' }}>Email</th>
                          <th style={{ padding: '10px 12px', fontWeight: '600', color: 'var(--color-text-primary)' }}>DOB</th>
                          <th style={{ padding: '10px 12px', fontWeight: '600', color: 'var(--color-text-primary)' }}>DOJ</th>
                          <th style={{ padding: '10px 12px', fontWeight: '600', color: 'var(--color-text-primary)' }}>Status / Action</th>
                        </tr>
                      </thead>
                      <tbody>
                        {previewData.rows.map((row, idx) => (
                          <tr key={idx} style={{ borderBottom: '0.5px solid var(--color-border-tertiary)' }}>
                            <td style={{ padding: '8px 12px', color: 'var(--color-text-secondary)' }}>{row.rowIndex}</td>
                            <td style={{ padding: '8px 12px', fontWeight: '500', color: 'var(--color-text-primary)' }}>{row.name}</td>
                            <td style={{ padding: '8px 12px', color: 'var(--color-text-secondary)' }}>{row.email}</td>
                            <td style={{ padding: '8px 12px', color: 'var(--color-text-secondary)' }}>{row.dob || '-'}</td>
                            <td style={{ padding: '8px 12px', color: 'var(--color-text-secondary)' }}>{row.doj || '-'}</td>
                            <td style={{ padding: '8px 12px' }}>
                              {!row.valid ? (
                                <span style={{ color: '#d32f2f', fontWeight: '500' }} title={row.error}>
                                  ❌ Invalid: {row.error}
                                </span>
                              ) : (
                                <span style={{ 
                                  padding: '2px 8px', 
                                  borderRadius: '12px', 
                                  fontSize: '11px', 
                                  fontWeight: 'bold',
                                  background: row.action === 'add' ? '#e2f0d9' : '#fff2cc',
                                  color: row.action === 'add' ? '#385723' : '#7f6000'
                                }}>
                                  {row.action === 'add' ? '🆕 Add' : '🔄 Update'}
                                </span>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>

                  {/* Errors Summary if any */}
                  {previewData.errors.length > 0 && (
                    <div style={{ padding: '12px', background: '#fff3cd', border: '1px solid #ffeeba', borderRadius: 'var(--border-radius-md)', fontSize: '12px', color: '#856404' }}>
                      <strong>⚠️ Errors found in file:</strong>
                      <ul style={{ margin: '4px 0 0 16px', padding: 0 }}>
                        {previewData.errors.slice(0, 3).map((err, idx) => (
                          <li key={idx}>{err}</li>
                        ))}
                        {previewData.errors.length > 3 && <li>...and {previewData.errors.length - 3} more errors</li>}
                      </ul>
                    </div>
                  )}
                </div>
              ) : (
                // FILE LIST VIEW
                <>
                  <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px' }}>
                    Select an Excel file from your OneDrive to view its data preview before importing and linking:
                  </p>
                  {onedriveFiles.length > 0 ? (
                    <div style={{ display: 'flex', flexDirection: 'column', gap: '8px' }}>
                      {onedriveFiles.map(file => (
                        <button
                          key={file.id}
                          onClick={() => handleLoadPreview(file.id, file.name)}
                          style={{
                            padding: '12px 16px',
                            background: 'var(--color-background-secondary)',
                            border: '1px solid var(--color-border-tertiary)',
                            borderRadius: 'var(--border-radius-md)',
                            textAlign: 'left',
                            cursor: 'pointer',
                            display: 'flex',
                            flexDirection: 'column',
                            gap: '4px',
                            transition: 'background 0.2s',
                            color: 'var(--color-text-primary)'
                          }}
                          onMouseEnter={e => e.currentTarget.style.background = 'var(--color-background-tertiary)'}
                          onMouseLeave={e => e.currentTarget.style.background = 'var(--color-background-secondary)'}
                        >
                          <span style={{ fontSize: '14px', fontWeight: '600' }}>📊 {file.name}</span>
                          <span style={{ fontSize: '11px', color: 'var(--color-text-secondary)' }}>
                            Folder: {file.folder} | Size: {(file.size / 1024).toFixed(1)} KB
                          </span>
                        </button>
                      ))}
                    </div>
                  ) : (
                    <div style={{ padding: '24px', textAlign: 'center', color: 'var(--color-text-secondary)', fontSize: '14px', border: '1px dashed var(--color-border-secondary)', borderRadius: '8px' }}>
                      No Excel files (.xlsx) found on your connected OneDrive account.
                    </div>
                  )}
                </>
              )}
            </div>

            <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', flexShrink: 0, borderTop: '1px solid var(--color-border-tertiary)', paddingTop: '1.25rem' }}>
              {previewData && (
                <button 
                  onClick={() => setPreviewData(null)} 
                  style={{ 
                    padding: '10px 20px', 
                    background: 'transparent', 
                    border: '0.5px solid var(--color-border-secondary)', 
                    borderRadius: 'var(--border-radius-md)', 
                    cursor: 'pointer', 
                    color: 'var(--color-text-primary)' 
                  }}
                >
                  ← Back to Files
                </button>
              )}
              <button 
                onClick={() => setShowFilePicker(false)} 
                style={{ 
                  padding: '10px 20px', 
                  background: 'transparent', 
                  border: '0.5px solid var(--color-border-secondary)', 
                  borderRadius: 'var(--border-radius-md)', 
                  cursor: 'pointer', 
                  color: 'var(--color-text-secondary)' 
                }}
              >
                Cancel
              </button>
              {previewData && (
                <button 
                  onClick={() => handleOneDriveSync(previewData.fileId, previewData.fileName)} 
                  disabled={isSyncing}
                  style={{ 
                    padding: '10px 20px', 
                    background: 'var(--color-background-info)', 
                    color: '#1976d2', 
                    border: '0.5px solid var(--color-border-secondary)', 
                    borderRadius: 'var(--border-radius-md)', 
                    cursor: 'pointer', 
                    fontWeight: '600',
                    display: 'flex',
                    alignItems: 'center',
                    gap: '6px'
                  }}
                >
                  {isSyncing && <div className="loader" style={{ width: '14px', height: '14px', border: '2px solid #ccc', borderTop: '2px solid #333', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div>}
                  Import & Link File
                </button>
              )}
            </div>
          </div>
        </div>
      )}

      {/* Template Edit Modal */}
      {editingTemplate && (
        <div style={{ position: 'fixed', top: 0, left: 0, right: 0, bottom: 0, background: 'rgba(0,0,0,0.5)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ background: 'var(--color-background-primary)', padding: '1.5rem', borderRadius: 'var(--border-radius-lg)', width: '90%', maxWidth: '600px', maxHeight: '85vh', boxShadow: 'var(--shadow-lg)', display: 'flex', flexDirection: 'column' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1.5rem', flexShrink: 0 }}>
              <h3 style={{ fontSize: '18px', fontWeight: '600', margin: 0, textTransform: 'capitalize' }}>
                Edit {editingTemplate.type} Template
              </h3>
              <button onClick={() => setEditingTemplate(null)} style={{ background: 'transparent', border: 'none', cursor: 'pointer', color: 'var(--color-text-secondary)' }}>
                <X size={20} />
              </button>
            </div>

            <div style={{ overflowY: 'auto', flexGrow: 1, paddingRight: '8px', marginBottom: '1.5rem' }}>
              <div style={{ display: 'grid', gap: '1.5rem' }}>
                <div>
                  <label style={{ fontSize: '13px', fontWeight: '500', display: 'block', marginBottom: '6px' }}>Subject Line</label>
                  <input
                    type="text"
                    value={editingTemplate.subject}
                    onChange={e => setEditingTemplate({ ...editingTemplate, subject: e.target.value })}
                    style={{ width: '100%', padding: '10px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px', boxSizing: 'border-box' }}
                    placeholder="E.g., Happy Birthday {NAME}!"
                  />
                </div>

                <div>
                  <label style={{ fontSize: '13px', fontWeight: '500', display: 'block', marginBottom: '6px' }}>Email Content (HTML)</label>
                  <textarea
                    value={editingTemplate.htmlContent}
                    onChange={e => setEditingTemplate({ ...editingTemplate, htmlContent: e.target.value })}
                    style={{ width: '100%', height: '120px', padding: '10px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '14px', fontFamily: 'monospace', overflowY: 'auto', resize: 'none', boxSizing: 'border-box' }}
                  />
                  <p style={{ fontSize: '12px', color: 'var(--color-text-secondary)', marginTop: '4px' }}>
                    Available variables: {'{NAME}'}
                    {editingTemplate.type === 'birthday' && ', {AGE}'}
                    {editingTemplate.type === 'anniversary' && ', {YEARS}'}
                    {editingTemplate.type === 'custom' && ', {EVENT_NAME}'}
                  </p>
                </div>

                <div style={{ borderTop: '0.5px solid var(--color-border-tertiary)', paddingTop: '1.5rem' }}>
                  <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '1rem' }}>
                    <h4 style={{ fontSize: '14px', fontWeight: '600', margin: 0 }}>Live Preview</h4>
                    {editingTemplate.imageUrl && (
                      <span style={{ fontSize: '10px', padding: '2px 8px', background: '#eef2ff', color: '#4f46e5', borderRadius: '100px', fontWeight: '500' }}>
                        {templateNaturalSize.width} x {templateNaturalSize.height}px
                      </span>
                    )}
                  </div>

                  {editingTemplate.imageUrl ? (
                    <div style={{ position: 'relative', width: '100%', border: '1px solid var(--color-border-tertiary)', background: '#f8fafc', borderRadius: '8px', overflow: 'hidden' }}>
                      <div style={{ position: 'relative', display: 'flex', justifyContent: 'center', background: '#f8fafc', padding: '1rem' }}>
                        <img
                          id="template-preview-image"
                          src={editingTemplate.imageUrl}
                          alt="Preview"
                          style={{ maxWidth: '100%', display: 'block' }}
                        />
                        {/* Photo Overlay Preview */}
                        <div style={{
                          position: 'absolute',
                          top: `${((editingTemplate.imageConfig?.y || 0) / templateNaturalSize.height) * 100}%`,
                          left: `${((editingTemplate.imageConfig?.x || 0) / templateNaturalSize.width) * 100}%`,
                          width: `${((Math.min(editingTemplate.imageConfig?.width || 50, 80)) / templateNaturalSize.width) * 100}%`,
                          height: `${((Math.min(editingTemplate.imageConfig?.height || 50, 80)) / templateNaturalSize.height) * 100}%`,
                          border: '2px solid #3b82f6',
                          borderRadius: '50%',
                          background: 'rgba(59, 130, 246, 0.2)',
                          pointerEvents: 'none',
                          boxShadow: '0 0 0 9999px rgba(0,0,0,0.1)'
                        }}></div>
                      </div>
                      <p style={{ fontSize: '11px', color: '#6b7280', margin: '8px', fontStyle: 'italic', textAlign: 'center' }}>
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
            </div>

            <div style={{ display: 'flex', gap: '12px', justifyContent: 'flex-end', flexShrink: 0, borderTop: '1px solid var(--color-border-tertiary)', paddingTop: '1.25rem' }}>
              <button onClick={() => setEditingTemplate(null)} style={{ padding: '10px 20px', background: 'transparent', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', cursor: 'pointer' }}>
                Cancel
              </button>
              <button onClick={handleUpdateTemplate} style={{ padding: '10px 20px', background: 'var(--color-primary)', color: '#ffffff', border: 'none', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', fontWeight: '600' }}>
                Save Changes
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
              <div style={{ textAlign: 'right', display: window.innerWidth > 768 ? 'block' : 'none' }}>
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
                {isSidebarCollapsed ? <ChevronRight size={18} /> : <ChevronLeft size={18} />}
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
                      color: activeTab === tab.id ? 'var(--color-primary)' : (theme === 'light' ? '#ffffff' : 'var(--color-text-secondary)'),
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
                        {todayEvents.map(event => {
                          let borderLeftColor = '#64b5f6';
                          let icon = '🎂';
                          let label = '';
                          
                          if (event.type === 'birthday') {
                            borderLeftColor = '#64b5f6';
                            icon = '🎂';
                            label = `(${event.age} yrs)`;
                          } else if (event.type === 'anniversary') {
                            borderLeftColor = '#81c784';
                            icon = '🎯';
                            label = `(${event.years} yrs)`;
                          } else if (event.type === 'benefits') {
                            borderLeftColor = '#3498db';
                            icon = '💼';
                            label = '(Benefits Reminder)';
                          } else if (event.type === 'training') {
                            borderLeftColor = '#9b59b6';
                            icon = '📚';
                            label = '(Training Reminder)';
                          } else if (event.type === 'custom') {
                            borderLeftColor = '#1abc9c';
                            icon = '⭐';
                            label = `(${event.eventName || 'Custom Event'})`;
                          }

                          return (
                            <div key={event.id} style={{ borderLeft: `2px solid ${borderLeftColor}`, padding: '12px 0 12px 12px', marginBottom: '12px' }}>
                              <p style={{ fontSize: '14px', fontWeight: '500', margin: '0 0 4px', color: 'var(--color-text-primary)' }}>
                                {icon} {event.name} {label}
                              </p>
                              <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: 0 }}>{event.email}</p>
                              <span style={{ display: 'inline-block', background: '#e8f5e9', color: '#2e7d32', padding: '2px 8px', borderRadius: '4px', fontSize: '12px', fontWeight: '500', marginTop: '4px' }}>
                                ✓ Ready
                              </span>
                            </div>
                          );
                        })}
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
                      onClick={handleToggleAutomation}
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
                  <div className="controls-row" style={{ display: 'flex', gap: '12px', marginBottom: '1.5rem', alignItems: 'center' }}>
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
                      <Plus size={16} /> Add Employee
                    </button>

                    <div style={{ position: 'relative', overflow: 'hidden' }}>
                      <button
                        style={{
                          padding: '10px 16px',
                          background: 'var(--color-background-primary)',
                          border: '0.5px solid var(--color-border-secondary)',
                          borderRadius: 'var(--border-radius-md)',
                          cursor: 'pointer',
                          fontWeight: '500',
                          fontSize: '14px',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          color: 'var(--color-text-primary)'
                        }}
                      >
                        {isUploading ? <div className="loader" style={{ width: '16px', height: '16px', border: '2px solid #ccc', borderTop: '2px solid #333', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div> : <Upload size={16} />}
                        {isUploading ? 'Uploading...' : 'Upload Excel'}
                      </button>
                      <input
                        type="file"
                        accept=".xlsx, .xls"
                        onChange={handleFileUpload}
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

                    <div style={{ display: 'flex', alignItems: 'center', gap: '8px' }}>
                      <button
                        onClick={() => handleOneDriveSync()}
                        disabled={isSyncing}
                        style={{
                          padding: '10px 16px',
                          background: 'var(--color-background-primary)',
                          border: '0.5px solid var(--color-border-secondary)',
                          borderRadius: 'var(--border-radius-md)',
                          cursor: 'pointer',
                          fontWeight: '500',
                          fontSize: '14px',
                          display: 'flex',
                          alignItems: 'center',
                          gap: '8px',
                          color: 'var(--color-text-primary)'
                        }}
                      >
                        {isSyncing ? <div className="loader" style={{ width: '16px', height: '16px', border: '2px solid #ccc', borderTop: '2px solid #333', borderRadius: '50%', animation: 'spin 1s linear infinite' }}></div> : <span>☁️</span>}
                        {isSyncing ? 'Syncing...' : 'Sync OneDrive'}
                      </button>

                      {onedriveLinked.linked && (
                        <div style={{ display: 'flex', alignItems: 'center', gap: '6px', padding: '10px 14px', background: 'var(--color-background-secondary)', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px' }}>
                          <span style={{ color: 'var(--color-text-secondary)' }}>Linked:</span>
                          <span style={{ fontWeight: '500', color: 'var(--color-text-primary)', maxWidth: '180px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={onedriveLinked.fileName}>
                            📊 {onedriveLinked.fileName || 'Linked File'}
                          </span>
                          <button
                            onClick={handleUnlinkOneDrive}
                            style={{
                              background: 'transparent',
                              border: 'none',
                              color: 'var(--color-text-secondary)',
                              cursor: 'pointer',
                              display: 'flex',
                              alignItems: 'center',
                              padding: '2px',
                              borderRadius: '4px',
                              marginLeft: '4px'
                            }}
                            onMouseEnter={e => e.currentTarget.style.color = '#ef4444'}
                            onMouseLeave={e => e.currentTarget.style.color = 'var(--color-text-secondary)'}
                            title="Unlink file"
                          >
                            <X size={14} />
                          </button>
                        </div>
                      )}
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
                          style={{ padding: '8px 16px', background: 'var(--color-primary)', border: 'none', borderRadius: 'var(--border-radius-md)', cursor: 'pointer', fontSize: '13px', fontWeight: '600', color: '#ffffff' }}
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
                        <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', margin: '0 0 8px', fontWeight: '500' }}>Display Name / From Email</p>
                        <input
                          type="text"
                          value={smtpSettings.EMAIL_FROM}
                          onChange={e => setSmtpSettings({ ...smtpSettings, EMAIL_FROM: e.target.value })}
                          style={{ width: '100%', padding: '10px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px', boxSizing: 'border-box' }}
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
                          style={{ width: '100%', padding: '10px 12px', border: '0.5px solid var(--color-border-secondary)', borderRadius: 'var(--border-radius-md)', fontSize: '13px', boxSizing: 'border-box' }}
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

                  {/* Microsoft Account Section */}
                  <div style={{ marginTop: '2rem', borderTop: '1px solid var(--color-border-tertiary)', paddingTop: '2rem' }}>
                    <div style={{ marginBottom: '1rem' }}>
                      <h2 style={{ fontSize: '16px', fontWeight: '600', margin: 0, color: 'var(--color-text-primary)' }}>Microsoft Account</h2>
                    </div>
                    <p style={{ fontSize: '13px', color: 'var(--color-text-secondary)', marginBottom: '1.5rem', lineHeight: '1.5' }}>
                      Connect your TechGrit Microsoft 365 account.
                    </p>

                    <div style={{
                      display: 'flex',
                      alignItems: 'center',
                      gap: '8px',
                      marginBottom: '12px'
                    }}>
                      <div style={{
                        display: 'flex',
                        alignItems: 'center',
                        gap: '6px',
                        padding: '4px 10px',
                        borderRadius: '100px',
                        background: isMicrosoftConnected ? '#ecfdf5' : 'var(--color-background-secondary)',
                        color: isMicrosoftConnected ? '#059669' : 'var(--color-text-secondary)',
                        fontSize: '12px',
                        fontWeight: '600',
                        border: isMicrosoftConnected ? '1px solid #d1fae5' : '1px solid var(--color-border-tertiary)'
                      }}>
                        <div style={{ width: '6px', height: '6px', borderRadius: '50%', background: isMicrosoftConnected ? '#10b981' : '#94a3b8' }}></div>
                        {isMicrosoftConnected ? 'Connected' : 'Not connected'}
                      </div>
                    </div>

                        <div style={{ display: 'flex', gap: '12px', alignItems: 'center' }}>
                          {isMicrosoftConnected ? (
                            <>
                              <button
                                onClick={handleDisconnectMicrosoft}
                                style={{
                                  padding: '10px 20px',
                                  background: '#fff1f2',
                                  color: '#e11d48',
                                  border: '1px solid #fecdd3',
                                  borderRadius: '8px',
                                  cursor: 'pointer',
                                  fontSize: '14px',
                                  fontWeight: '600',
                                  transition: 'all 0.2s'
                                }}
                              >
                                Disconnect
                              </button>

                              {onedriveLinked.linked && (
                                <button
                                  onClick={async () => {
                                    setIsLoading(true);
                                    try {
                                      const resp = await fetch(`${API_BASE}/automation/unlink-onedrive`, { method: 'POST' });
                                      const body = await resp.json();
                                      if (body.success) {
                                        setOnedriveLinked({ linked: false, fileId: null, fileName: null });
                                        showAlert('Unlinked', 'Successfully unlinked OneDrive file.', 'success');
                                      } else {
                                        showAlert('Error', 'Failed to unlink OneDrive file.', 'error');
                                      }
                                    } catch (err) {
                                      console.error('Failed to unlink OneDrive file:', err);
                                      showAlert('Error', 'Failed to unlink OneDrive file.', 'error');
                                    } finally {
                                      setIsLoading(false);
                                    }
                                  }}
                                  style={{
                                    padding: '10px 20px',
                                    background: '#fffaf0',
                                    color: '#92400e',
                                    border: '1px solid #fde68a',
                                    borderRadius: '8px',
                                    cursor: 'pointer',
                                    fontSize: '14px',
                                    fontWeight: '600'
                                  }}
                                >
                                  Unlink OneDrive File
                                </button>
                              )}
                            </>
                          ) : (
                            <button
                              onClick={handleConnectMicrosoft}
                              style={{
                                padding: '10px 24px',
                                background: 'var(--color-primary)',
                                color: '#ffffff',
                                border: 'none',
                                borderRadius: '8px',
                                cursor: 'pointer',
                                fontSize: '14px',
                                fontWeight: '600',
                                transition: 'all 0.2s',
                                boxShadow: '0 2px 4px rgba(0, 120, 212, 0.2)'
                              }}
                            >
                              Connect Microsoft
                            </button>
                          )}
                        </div>
                  </div>
                </div>
              )}

              {/* Profile Tab */}
              {activeTab === 'profile' && (
                <div style={{ maxWidth: '800px', margin: '0 auto' }}>
                  <div style={{ background: 'var(--color-background-primary)', borderRadius: '16px', padding: '2rem', boxShadow: 'var(--shadow-sm)', border: '1px solid var(--color-border-tertiary)' }}>
                    <h2 style={{ fontSize: '1.5rem', fontWeight: '700', marginBottom: '2rem', color: 'var(--color-text-primary)' }}>Organization Profile</h2>

                    <div style={{ display: 'grid', gap: '2rem' }}>
                      <div style={{ display: 'flex', alignItems: 'center', gap: '2rem' }}>
                        <div style={{
                          width: '120px',
                          height: '120px',
                          borderRadius: '16px',
                          background: 'var(--color-background-secondary)',
                          display: 'flex',
                          alignItems: 'center',
                          justifyContent: 'center',
                          border: '2px dashed var(--color-border-primary)'
                        }}>
                          <img src={`${API_BASE}/uploads/birthday_official.png`} style={{ maxWidth: '80%', height: 'auto', opacity: 0.5 }} alt="Logo Placeholder" />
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
                            style={{ width: '100%', padding: '0.75rem', borderRadius: '8px', border: '1px solid var(--color-border-primary)', outline: 'none', background: 'var(--color-background-secondary)', color: 'var(--color-text-primary)', boxSizing: 'border-box' }}
                          />
                        </div>
                        <div>
                          <label style={{ display: 'block', marginBottom: '0.5rem', fontSize: '0.875rem', fontWeight: '600', color: 'var(--color-text-secondary)' }}>Domain</label>
                          <input
                            type="text"
                            defaultValue="techgrit.com"
                            style={{ width: '100%', padding: '0.75rem', borderRadius: '8px', border: '1px solid var(--color-border-primary)', outline: 'none', background: 'var(--color-background-secondary)', color: 'var(--color-text-primary)', boxSizing: 'border-box' }}
                          />
                        </div>
                      </div>

                      <div style={{ paddingTop: '1rem', borderTop: '1px solid var(--color-border-tertiary)', display: 'flex', justifyContent: 'flex-end' }}>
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