/**
 * Job Hunting Tracker - Personal Career CRM Logic
 * Pure Vanilla JavaScript implementation with SheetJS / XLSX integration & LocalStorage
 */

// Application State
let applications = [];
let pendingFormData = null;
let editingId = null;

// LocalStorage Key
const STORAGE_KEY = 'jobHuntingApplications_v3';

// Excel Column Schema Mapping
const EXCEL_COLUMNS = [
    "ID", "Company", "Job Title", "Location", "Work Type", "Employment Type",
    "Platform", "Job URL", "Application Method", "Application Link",
    "CV Sent", "CV Version", "CV Sent Method", "Cover Letter Sent", "Cover Letter Notes",
    "Email Sent To", "Email Subject", "Email Sent Date", "Email Status",
    "Contact Person", "Contact Position", "Contact Email", "Contact Phone", "Contact LinkedIn",
    "Referral", "Referred By", "Referral Notes",
    "Applied Date", "Status", "Priority", "Salary", "Expected Salary",
    "Follow-up Date", "Follow-up Status", "Follow-up Method",
    "Interview Date", "Interview Type", "Interview Platform", "Interview Notes",
    "Assessment Required", "Assessment Type", "Assessment Deadline", "Assessment Status",
    "Notes", "Created Date", "Last Updated"
];

// Initialize on DOM Ready
document.addEventListener('DOMContentLoaded', () => {
    initApp();
});

function initApp() {
    loadApplications();
    loadAiSettings();
    renderDashboard();
    renderAnalytics();
    applyFiltersAndRender();
    initOcrListeners();
}

/**
 * Load applications from LocalStorage (defaults to empty array for a clean start)
 */
function loadApplications() {
    // Clear legacy dummy cache if present from earlier versions
    if (localStorage.getItem('jobHuntingApplications')) {
        localStorage.removeItem('jobHuntingApplications');
    }
    if (localStorage.getItem('jobHuntingApplications_v2')) {
        localStorage.removeItem('jobHuntingApplications_v2');
    }

    const data = localStorage.getItem(STORAGE_KEY);
    if (data) {
        try {
            applications = JSON.parse(data);
        } catch (e) {
            console.error('Failed to parse local storage applications', e);
            applications = [];
            saveApplications(false);
        }
    } else {
        applications = [];
        saveApplications(false);
    }
}

/**
 * Save applications state to LocalStorage
 */
function saveApplications(notify = true, msg = 'Application updated successfully.') {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(applications));
    renderDashboard();
    renderAnalytics();
    applyFiltersAndRender();
    if (notify) {
        showNotification(msg, 'success');
    }
}

/**
 * Default sample records for Sri Lankan / Global tech scene
 */
function getSampleApplications() {
    const today = new Date();
    const formatDate = (d) => d.toISOString().split('T')[0];

    const d1 = new Date(today); d1.setDate(today.getDate() - 3);
    const d2 = new Date(today); d2.setDate(today.getDate() - 7);
    const d3 = new Date(today); d3.setDate(today.getDate() - 12);
    const d4 = new Date(today); d4.setDate(today.getDate() - 15);
    const d5 = new Date(today); d5.setDate(today.getDate() - 20);
    const d6 = new Date(today); d6.setDate(today.getDate() - 2);

    const nextFollowUp = new Date(today); nextFollowUp.setDate(today.getDate() + 2);
    const overdueFollowUp = new Date(today); overdueFollowUp.setDate(today.getDate() - 2);

    return [
        {
            id: 10001,
            company: 'WSO2',
            jobTitle: 'Associate Software Engineer',
            location: 'Colombo',
            workType: 'Hybrid',
            employmentType: 'Full-time',
            platform: 'LinkedIn',
            jobUrl: 'https://www.linkedin.com/jobs/view/wso2-associate-se',
            applicationMethod: 'Company Career Website',
            applicationLink: 'https://careers.wso2.com/jobs/ase-colombo',
            cvSent: 'Yes',
            cvVersion: 'Software Engineer CV v3',
            cvSentMethod: 'Uploaded on Website',
            coverLetterSent: 'Yes',
            coverLetterNotes: 'Tailored cover letter highlighting Java and cloud microservices.',
            emailSentTo: 'careers@wso2.com',
            emailSubject: '',
            emailSentDate: '',
            emailStatus: 'Not Sent',
            contactPerson: 'John Perera',
            contactPosition: 'Technical Recruiter',
            contactEmail: 'johnp@wso2.com',
            contactPhone: '+94 77 123 4567',
            contactLinkedin: 'https://linkedin.com/in/john-perera-wso2',
            referral: 'No',
            referredBy: '',
            referralNotes: '',
            appliedDate: formatDate(d1),
            status: 'Technical Interview',
            priority: 'High',
            salary: 'LKR 180,000 - 220,000',
            expectedSalary: 'LKR 200,000',
            followUpDate: formatDate(nextFollowUp),
            followUpStatus: 'Need to Follow Up',
            followUpMethod: 'Email',
            interviewDate: formatDate(nextFollowUp) + 'T14:00',
            interviewType: 'Technical Interview',
            interviewPlatform: 'Google Meet',
            interviewNotes: 'Focus on distributed systems, REST APIs, and core Java concepts.',
            assessmentRequired: 'Yes',
            assessmentType: 'HackerRank',
            assessmentDeadline: formatDate(d1),
            assessmentStatus: 'Passed',
            notes: 'Found through LinkedIn. Completed online assessment. Recruiter scheduled technical interview.',
            createdDate: formatDate(d1),
            lastUpdated: formatDate(today)
        },
        {
            id: 10002,
            company: 'IFS',
            jobTitle: 'Software Engineer - React & Node.js',
            location: 'Colombo',
            workType: 'Hybrid',
            employmentType: 'Full-time',
            platform: 'LinkedIn',
            jobUrl: 'https://www.linkedin.com/jobs/view/ifs-se-react',
            applicationMethod: 'LinkedIn Easy Apply',
            applicationLink: '',
            cvSent: 'Yes',
            cvVersion: 'Frontend Developer CV 2026',
            cvSentMethod: 'LinkedIn',
            coverLetterSent: 'No',
            coverLetterNotes: '',
            emailSentTo: '',
            emailSubject: '',
            emailSentDate: '',
            emailStatus: 'Not Sent',
            contactPerson: 'Sarah Fernando',
            contactPosition: 'HR Manager',
            contactEmail: 'sarah.f@ifs.com',
            contactPhone: '',
            contactLinkedin: '',
            referral: 'No',
            referredBy: '',
            referralNotes: '',
            appliedDate: formatDate(d2),
            status: 'Applied',
            priority: 'High',
            salary: 'LKR 220,000 - 280,000',
            expectedSalary: 'LKR 250,000',
            followUpDate: formatDate(overdueFollowUp),
            followUpStatus: 'Need to Follow Up',
            followUpMethod: 'LinkedIn',
            interviewDate: '',
            interviewType: 'HR Interview',
            interviewPlatform: '',
            interviewNotes: '',
            assessmentRequired: 'No',
            assessmentType: '',
            assessmentDeadline: '',
            assessmentStatus: 'Not Started',
            notes: 'Applied using Easy Apply option. Follow-up recommended.',
            createdDate: formatDate(d2),
            lastUpdated: formatDate(d2)
        },
        {
            id: 10003,
            company: 'Virtusa',
            jobTitle: 'Associate Full Stack Developer',
            location: 'Colombo',
            workType: 'On-site',
            employmentType: 'Full-time',
            platform: 'Friend / Referral',
            jobUrl: 'https://careers.virtusa.com/job/fullstack',
            applicationMethod: 'Email',
            applicationLink: '',
            cvSent: 'Yes',
            cvVersion: 'Kavisha_CV_2026_v3.pdf',
            cvSentMethod: 'Email Attachment',
            coverLetterSent: 'Yes',
            coverLetterNotes: 'Attached with referral email.',
            emailSentTo: 'careers-lk@virtusa.com',
            emailSubject: 'Application for Associate Full Stack Developer - Referral by Kamal Silva',
            emailSentDate: formatDate(d3),
            emailStatus: 'Reply Received',
            contactPerson: 'Kamal Silva',
            contactPosition: 'Senior Architect',
            contactEmail: 'kamals@virtusa.com',
            contactPhone: '+94 71 987 6543',
            contactLinkedin: '',
            referral: 'Yes',
            referredBy: 'Kamal Silva',
            referralNotes: 'Sent CV directly to engineering team internally.',
            appliedDate: formatDate(d3),
            status: 'HR Interview',
            priority: 'Medium',
            salary: 'LKR 160,000 - 200,000',
            expectedSalary: 'LKR 180,000',
            followUpDate: formatDate(today),
            followUpStatus: 'Need to Follow Up',
            followUpMethod: 'Email',
            interviewDate: formatDate(today) + 'T10:30',
            interviewType: 'HR Interview',
            interviewPlatform: 'Microsoft Teams',
            interviewNotes: 'Initial HR screening regarding availability and salary expectations.',
            assessmentRequired: 'No',
            assessmentType: '',
            assessmentDeadline: '',
            assessmentStatus: 'Not Started',
            notes: 'Internal referral processed fast. HR call today.',
            createdDate: formatDate(d3),
            lastUpdated: formatDate(today)
        },
        {
            id: 10004,
            company: 'Sysco LABS',
            jobTitle: 'Associate Quality Engineer',
            location: 'Colombo',
            workType: 'Hybrid',
            employmentType: 'Full-time',
            platform: 'TopJobs',
            jobUrl: 'http://www.topjobs.lk/syscolabs/qe',
            applicationMethod: 'Company Career Website',
            applicationLink: 'https://syscolabs.lk/careers',
            cvSent: 'Yes',
            cvVersion: 'Software Engineer CV v3',
            cvSentMethod: 'Uploaded on Website',
            coverLetterSent: 'No',
            coverLetterNotes: '',
            emailSentTo: '',
            emailSubject: '',
            emailSentDate: '',
            emailStatus: 'Not Sent',
            contactPerson: '',
            contactPosition: '',
            contactEmail: '',
            contactPhone: '',
            contactLinkedin: '',
            referral: 'No',
            referredBy: '',
            referralNotes: '',
            appliedDate: formatDate(d4),
            status: 'Assessment',
            priority: 'Medium',
            salary: 'LKR 170,000 - 210,000',
            expectedSalary: 'LKR 190,000',
            followUpDate: formatDate(nextFollowUp),
            followUpStatus: 'Not Required',
            followUpMethod: 'Email',
            interviewDate: '',
            interviewType: 'Technical Interview',
            interviewPlatform: '',
            interviewNotes: '',
            assessmentRequired: 'Yes',
            assessmentType: 'Take-home Assignment',
            assessmentDeadline: formatDate(nextFollowUp),
            assessmentStatus: 'In Progress',
            notes: 'Building automated test suite in JS.',
            createdDate: formatDate(d4),
            lastUpdated: formatDate(d6)
        },
        {
            id: 10005,
            company: '99x',
            jobTitle: 'Trainee / Associate Software Engineer',
            location: 'Colombo',
            workType: 'Hybrid',
            employmentType: 'Full-time',
            platform: 'Company Website',
            jobUrl: 'https://99x.io/careers/ase',
            applicationMethod: 'Company Career Website',
            applicationLink: 'https://99x.io/careers/apply',
            cvSent: 'Yes',
            cvVersion: 'Fullstack_CV_v2.pdf',
            cvSentMethod: 'Uploaded on Website',
            coverLetterSent: 'Yes',
            coverLetterNotes: 'Focused on agile practice and React experience.',
            emailSentTo: '',
            emailSubject: '',
            emailSentDate: '',
            emailStatus: 'Not Sent',
            contactPerson: 'Nimali Jayawardena',
            contactPosition: 'Talent Partner',
            contactEmail: 'nimali@99x.io',
            contactPhone: '',
            contactLinkedin: '',
            referral: 'No',
            referredBy: '',
            referralNotes: '',
            appliedDate: formatDate(d5),
            status: 'Offer',
            priority: 'High',
            salary: 'LKR 200,000',
            expectedSalary: 'LKR 190,000',
            followUpDate: '',
            followUpStatus: 'Reply Received',
            followUpMethod: 'Email',
            interviewDate: formatDate(d6) + 'T11:00',
            interviewType: 'Final Interview',
            interviewPlatform: 'Office - Colombo 03',
            interviewNotes: 'Final discussion with VP of Engineering went great.',
            assessmentRequired: 'Yes',
            assessmentType: 'Coding Challenge',
            assessmentDeadline: formatDate(d4),
            assessmentStatus: 'Passed',
            notes: 'Offer letter received! Reviewing contract terms.',
            createdDate: formatDate(d5),
            lastUpdated: formatDate(today)
        },
        {
            id: 10006,
            company: 'Dialog Axiata',
            jobTitle: 'Backend Engineer - Node.js',
            location: 'Colombo',
            workType: 'On-site',
            employmentType: 'Full-time',
            platform: 'XpressJobs',
            jobUrl: 'https://www.xpress.jobs/dialog/backend',
            applicationMethod: 'Online Application Form',
            applicationLink: '',
            cvSent: 'Yes',
            cvVersion: 'Backend CV v1',
            cvSentMethod: 'Uploaded on Website',
            coverLetterSent: 'No',
            coverLetterNotes: '',
            emailSentTo: '',
            emailSubject: '',
            emailSentDate: '',
            emailStatus: 'Not Sent',
            contactPerson: '',
            contactPosition: '',
            contactEmail: '',
            contactPhone: '',
            contactLinkedin: '',
            referral: 'No',
            referredBy: '',
            referralNotes: '',
            appliedDate: formatDate(d2),
            status: 'Applied',
            priority: 'Low',
            salary: 'LKR 150,000',
            expectedSalary: 'LKR 170,000',
            followUpDate: formatDate(nextFollowUp),
            followUpStatus: 'Need to Follow Up',
            followUpMethod: 'Email',
            interviewDate: '',
            interviewType: '',
            interviewPlatform: '',
            interviewNotes: '',
            assessmentRequired: 'No',
            assessmentType: '',
            assessmentDeadline: '',
            assessmentStatus: 'Not Started',
            notes: 'Awaiting initial response from HR portal.',
            createdDate: formatDate(d2),
            lastUpdated: formatDate(d2)
        },
        {
            id: 10007,
            company: 'Creative Software',
            jobTitle: 'Junior Web Developer',
            location: 'Colombo',
            workType: 'Hybrid',
            employmentType: 'Full-time',
            platform: 'LinkedIn',
            jobUrl: 'https://linkedin.com/jobs/view/creative-web',
            applicationMethod: 'LinkedIn External Link',
            applicationLink: 'https://creativesoftware.com/apply',
            cvSent: 'Yes',
            cvVersion: 'Frontend Developer CV 2026',
            cvSentMethod: 'Uploaded on Website',
            coverLetterSent: 'No',
            coverLetterNotes: '',
            emailSentTo: '',
            emailSubject: '',
            emailSentDate: '',
            emailStatus: 'Not Sent',
            contactPerson: 'David Wickrama',
            contactPosition: 'Recruitment Lead',
            contactEmail: 'david@creativesoftware.com',
            contactPhone: '',
            contactLinkedin: '',
            referral: 'No',
            referredBy: '',
            referralNotes: '',
            appliedDate: formatDate(d5),
            status: 'Rejected',
            priority: 'Low',
            salary: 'LKR 140,000',
            expectedSalary: 'LKR 160,000',
            followUpDate: '',
            followUpStatus: 'Not Required',
            followUpMethod: '',
            interviewDate: formatDate(d4) + 'T15:30',
            interviewType: 'Technical Interview',
            interviewPlatform: 'Zoom',
            interviewNotes: 'Looking for 2+ years experience in PHP.',
            assessmentRequired: 'No',
            assessmentType: '',
            assessmentDeadline: '',
            assessmentStatus: 'Not Started',
            notes: 'Position closed due to experience mismatch.',
            createdDate: formatDate(d5),
            lastUpdated: formatDate(d4)
        },
        {
            id: 10008,
            company: 'Surge Global',
            jobTitle: 'Frontend Engineer',
            location: 'Remote',
            workType: 'Remote',
            employmentType: 'Full-time',
            platform: 'LinkedIn',
            jobUrl: 'https://linkedin.com/jobs/view/surge-fe',
            applicationMethod: 'Company Career Website',
            applicationLink: 'https://surgeglobal.com/careers',
            cvSent: 'No',
            cvVersion: 'Software Engineer CV v3',
            cvSentMethod: 'Not Sent',
            coverLetterSent: 'No',
            coverLetterNotes: '',
            emailSentTo: '',
            emailSubject: '',
            emailSentDate: '',
            emailStatus: 'Not Sent',
            contactPerson: '',
            contactPosition: '',
            contactEmail: '',
            contactPhone: '',
            contactLinkedin: '',
            referral: 'No',
            referredBy: '',
            referralNotes: '',
            appliedDate: '',
            status: 'Planning to Apply',
            priority: 'High',
            salary: 'LKR 250,000 - 300,000',
            expectedSalary: 'LKR 280,000',
            followUpDate: formatDate(today),
            followUpStatus: 'Need to Follow Up',
            followUpMethod: 'LinkedIn',
            interviewDate: '',
            interviewType: '',
            interviewPlatform: '',
            interviewNotes: '',
            assessmentRequired: 'No',
            assessmentType: '',
            assessmentDeadline: '',
            assessmentStatus: 'Not Started',
            notes: 'Great remote culture. Preparing customized portfolio links.',
            createdDate: formatDate(today),
            lastUpdated: formatDate(today)
        }
    ];
}

/**
 * Dashboard Counters Rendering
 */
function renderDashboard() {
    const total = applications.length;
    const planning = applications.filter(a => ['Saved', 'Planning to Apply', 'Preparing CV', 'Ready to Apply'].includes(a.status)).length;
    const applied = applications.filter(a => ['Applied', 'Application Viewed', 'Assessment', 'Technical Test'].includes(a.status)).length;
    const interviews = applications.filter(a => ['HR Interview', 'Technical Interview', 'Second Interview', 'Final Interview', 'Reference Check'].includes(a.status)).length;
    const offers = applications.filter(a => a.status === 'Offer').length;
    const rejected = applications.filter(a => ['Rejected', 'Withdrawn', 'No Response', 'Position Closed'].includes(a.status)).length;

    document.getElementById('cardTotalJobs').innerText = total;
    document.getElementById('cardPlanning').innerText = planning;
    document.getElementById('cardApplied').innerText = applied;
    document.getElementById('cardInterviews').innerText = interviews;
    document.getElementById('cardOffers').innerText = offers;
    document.getElementById('cardRejected').innerText = rejected;
}

/**
 * Analytics Drawer Breakdown & Rates Calculation
 */
function renderAnalytics() {
    const total = applications.length;
    if (total === 0) {
        document.getElementById('valResponseRate').innerText = '0%';
        document.getElementById('valInterviewRate').innerText = '0%';
        document.getElementById('valOfferRate').innerText = '0%';
        document.getElementById('statAppWeek').innerText = '0';
        document.getElementById('statAppMonth').innerText = '0';
        document.getElementById('statCvsSent').innerText = '0';
        document.getElementById('statNoResponse').innerText = '0';
        document.getElementById('platformStatsList').innerHTML = '<div class="stat-row"><span>No data available</span></div>';
        document.getElementById('methodStatsList').innerHTML = '<div class="stat-row"><span>No data available</span></div>';
        return;
    }

    // Response, Interview, Offer Rates
    const appliedOrBeyond = applications.filter(a => a.status !== 'Saved' && a.status !== 'Planning to Apply' && a.status !== 'Preparing CV' && a.status !== 'Ready to Apply');
    const appliedCount = Math.max(appliedOrBeyond.length, 1);

    const responses = applications.filter(a => ['Application Viewed', 'Assessment', 'Technical Test', 'HR Interview', 'Technical Interview', 'Second Interview', 'Final Interview', 'Reference Check', 'Offer', 'Rejected'].includes(a.status)).length;
    const interviews = applications.filter(a => ['HR Interview', 'Technical Interview', 'Second Interview', 'Final Interview', 'Reference Check', 'Offer'].includes(a.status)).length;
    const offers = applications.filter(a => a.status === 'Offer').length;

    const responseRate = Math.round((responses / appliedCount) * 100);
    const interviewRate = Math.round((interviews / appliedCount) * 100);
    const offerRate = Math.round((offers / appliedCount) * 100);

    document.getElementById('valResponseRate').innerText = `${responseRate}%`;
    document.getElementById('valInterviewRate').innerText = `${interviewRate}%`;
    document.getElementById('valOfferRate').innerText = `${offerRate}%`;

    // Timeline stats
    const now = new Date();
    const oneWeekAgo = new Date(now.getTime() - 7 * 24 * 60 * 60 * 1000);
    const oneMonthAgo = new Date(now.getTime() - 30 * 24 * 60 * 60 * 1000);

    const weekApps = applications.filter(a => a.appliedDate && new Date(a.appliedDate) >= oneWeekAgo).length;
    const monthApps = applications.filter(a => a.appliedDate && new Date(a.appliedDate) >= oneMonthAgo).length;
    const cvsSent = applications.filter(a => a.cvSent === 'Yes').length;
    const noResp = applications.filter(a => a.status === 'No Response' || (a.status === 'Applied' && !a.followUpDate)).length;

    document.getElementById('statAppWeek').innerText = weekApps;
    document.getElementById('statAppMonth').innerText = monthApps;
    document.getElementById('statCvsSent').innerText = cvsSent;
    document.getElementById('statNoResponse').innerText = noResp;

    // Platform breakdown
    const platformCounts = {};
    applications.forEach(a => {
        const p = a.platform || 'Other';
        platformCounts[p] = (platformCounts[p] || 0) + 1;
    });

    let platformHtml = '';
    Object.entries(platformCounts)
        .sort((a, b) => b[1] - a[1])
        .forEach(([plat, count]) => {
            const pct = Math.round((count / total) * 100);
            platformHtml += `
                <div>
                    <div class="stat-row">
                        <span>${escapeHtml(plat)}</span>
                        <strong>${count}</strong>
                    </div>
                    <div class="stat-bar-container">
                        <div class="stat-bar-fill" style="width: ${pct}%"></div>
                    </div>
                </div>
            `;
        });
    document.getElementById('platformStatsList').innerHTML = platformHtml || '<div>No data</div>';

    // Application Method Breakdown with performance stats
    const methodStats = {};
    applications.forEach(a => {
        const m = a.applicationMethod || 'Other';
        if (!methodStats[m]) {
            methodStats[m] = { total: 0, responses: 0, interviews: 0 };
        }
        methodStats[m].total++;
        if (['Application Viewed', 'Assessment', 'Technical Test', 'HR Interview', 'Technical Interview', 'Second Interview', 'Final Interview', 'Reference Check', 'Offer', 'Rejected'].includes(a.status)) {
            methodStats[m].responses++;
        }
        if (['HR Interview', 'Technical Interview', 'Second Interview', 'Final Interview', 'Reference Check', 'Offer'].includes(a.status)) {
            methodStats[m].interviews++;
        }
    });

    let methodHtml = '';
    Object.entries(methodStats)
        .sort((a, b) => b[1].total - a[1].total)
        .forEach(([method, data]) => {
            methodHtml += `
                <div style="margin-bottom: 0.5rem; padding-bottom: 0.5rem; border-bottom: 1px dashed #e2e8f0;">
                    <div class="stat-row">
                        <strong>${escapeHtml(method)}</strong>
                        <span class="badge badge-website">${data.total} applied</span>
                    </div>
                    <div class="stat-row" style="font-size: 0.775rem; color: #64748b; margin-top: 0.2rem;">
                        <span>Responses: ${data.responses}</span>
                        <span>Interviews: ${data.interviews}</span>
                    </div>
                </div>
            `;
        });
    document.getElementById('methodStatsList').innerHTML = methodHtml || '<div>No data</div>';
}

/**
 * Filter, Search, Sort & Render Table
 */
function applyFiltersAndRender() {
    const searchTerm = document.getElementById('searchInput').value.toLowerCase().trim();
    const statusFilter = document.getElementById('filterStatus').value;
    const platformFilter = document.getElementById('filterPlatform').value;
    const methodFilter = document.getElementById('filterMethod').value;
    const priorityFilter = document.getElementById('filterPriority').value;
    const sortBy = document.getElementById('sortBy').value;

    let filtered = applications.filter(app => {
        // Search filter
        if (searchTerm) {
            const matches =
                (app.company && app.company.toLowerCase().includes(searchTerm)) ||
                (app.jobTitle && app.jobTitle.toLowerCase().includes(searchTerm)) ||
                (app.platform && app.platform.toLowerCase().includes(searchTerm)) ||
                (app.applicationMethod && app.applicationMethod.toLowerCase().includes(searchTerm)) ||
                (app.contactPerson && app.contactPerson.toLowerCase().includes(searchTerm)) ||
                (app.location && app.location.toLowerCase().includes(searchTerm)) ||
                (app.notes && app.notes.toLowerCase().includes(searchTerm));
            if (!matches) return false;
        }

        // Status Filter
        if (statusFilter && app.status !== statusFilter) return false;

        // Platform Filter
        if (platformFilter && app.platform !== platformFilter) return false;

        // Method Filter
        if (methodFilter && app.applicationMethod !== methodFilter) return false;

        // Priority Filter
        if (priorityFilter && app.priority !== priorityFilter) return false;

        return true;
    });

    // Sorting
    filtered.sort((a, b) => {
        switch (sortBy) {
            case 'newest':
                return new Date(b.appliedDate || b.createdDate || 0) - new Date(a.appliedDate || a.createdDate || 0);
            case 'oldest':
                return new Date(a.appliedDate || a.createdDate || 0) - new Date(b.appliedDate || b.createdDate || 0);
            case 'company-asc':
                return (a.company || '').localeCompare(b.company || '');
            case 'company-desc':
                return (b.company || '').localeCompare(a.company || '');
            case 'followup':
                return new Date(a.followUpDate || '9999-12-31') - new Date(b.followUpDate || '9999-12-31');
            case 'interview':
                return new Date(a.interviewDate || '9999-12-31') - new Date(b.interviewDate || '9999-12-31');
            case 'priority': {
                const pMap = { High: 3, Medium: 2, Low: 1 };
                return (pMap[b.priority] || 0) - (pMap[a.priority] || 0);
            }
            case 'updated':
                return new Date(b.lastUpdated || 0) - new Date(a.lastUpdated || 0);
            default:
                return 0;
        }
    });

    renderTableRows(filtered);
}

/**
 * Render Rows into Table Body
 */
function renderTableRows(items) {
    const tbody = document.getElementById('jobsTableBody');
    const emptyState = document.getElementById('emptyStateContainer');

    if (items.length === 0) {
        tbody.innerHTML = '';
        emptyState.classList.remove('hidden');
        return;
    }

    emptyState.classList.add('hidden');
    let html = '';

    items.forEach(job => {
        const platformBadgeClass = getPlatformBadgeClass(job.platform);
        const priorityClass = getPriorityClass(job.priority);
        const statusClass = getStatusSelectClass(job.status);
        const followUpAlert = checkFollowUpAlert(job);
        const assessmentAlert = checkAssessmentAlert(job);

        // CV sent indicator
        const cvBadge = job.cvSent === 'Yes'
            ? `<span class="badge badge-website" title="Version: ${escapeHtml(job.cvVersion || 'Default')}">📄 CV Sent</span>`
            : `<span class="badge" style="background:#f1f5f9; color:#94a3b8;">No CV</span>`;

        // Job Link Button
        const jobLinkBtn = job.jobUrl
            ? `<a href="${escapeHtml(job.jobUrl)}" target="_blank" rel="noopener noreferrer" class="btn btn-outline btn-sm">View Job ↗</a>`
            : `<span style="color:#94a3b8; font-size:0.8rem;">No Link</span>`;

        // Follow-up column markup
        let followUpMarkup = '-';
        if (job.followUpDate) {
            followUpMarkup = `<div>${escapeHtml(job.followUpDate)}</div>`;
            if (followUpAlert) {
                followUpMarkup += `<div class="alert-pill ${followUpAlert.class}">${followUpAlert.text}</div>`;
            }
            if (job.followUpStatus === 'Need to Follow Up') {
                followUpMarkup += `<button class="btn btn-outline btn-sm" style="margin-top:0.2rem; padding:0.15rem 0.4rem; font-size:0.7rem;" onclick="quickMarkFollowUpSent(${job.id})">Mark Sent</button>`;
            }
        }

        html += `
            <tr id="job-row-${job.id}">
                <td>
                    <div class="company-cell">
                        <span class="company-name">${escapeHtml(job.company)}</span>
                        <span class="company-location">📍 ${escapeHtml(job.location || 'N/A')} • ${escapeHtml(job.workType || '')}</span>
                    </div>
                </td>
                <td>
                    <span class="job-title-text">${escapeHtml(job.jobTitle)}</span>
                    ${assessmentAlert ? `<div class="alert-pill ${assessmentAlert.class}" style="margin-top:0.2rem;">${assessmentAlert.text}</div>` : ''}
                </td>
                <td>
                    <span class="badge ${platformBadgeClass}">${escapeHtml(job.platform || 'Other')}</span>
                </td>
                <td>
                    <span class="badge badge-website">${escapeHtml(job.applicationMethod || 'Not Specified')}</span>
                </td>
                <td>${cvBadge}</td>
                <td>${job.appliedDate ? escapeHtml(job.appliedDate) : '<span style="color:#94a3b8;">Not Applied</span>'}</td>
                <td>
                    <select class="status-select ${statusClass}" onchange="quickUpdateStatus(${job.id}, this.value)">
                        ${getStatusOptionsHtml(job.status)}
                    </select>
                </td>
                <td>
                    <span class="priority-pill ${priorityClass}">${escapeHtml(job.priority || 'Medium')}</span>
                </td>
                <td>${followUpMarkup}</td>
                <td>${jobLinkBtn}</td>
                <td>
                    <div class="table-actions">
                        <button class="icon-btn" title="View Full Details" onclick="showApplicationDetails(${job.id})">👁️</button>
                        <button class="icon-btn" title="Edit Job Application" onclick="editApplication(${job.id})">✏️</button>
                        <button class="icon-btn delete" title="Delete Job Application" onclick="deleteApplication(${job.id})">🗑️</button>
                    </div>
                </td>
            </tr>
        `;
    });

    tbody.innerHTML = html;
}

/**
 * Check Follow-Up Alert Status
 */
function checkFollowUpAlert(job) {
    // Closed statuses do not show overdue messages
    if (['Offer', 'Rejected', 'Withdrawn', 'Position Closed'].includes(job.status)) {
        return null;
    }
    if (!job.followUpDate || job.followUpStatus === 'Follow-up Sent' || job.followUpStatus === 'Reply Received') {
        return null;
    }

    const todayStr = new Date().toISOString().split('T')[0];
    if (job.followUpDate === todayStr) {
        return { text: 'Follow up today', class: 'alert-today' };
    } else if (job.followUpDate < todayStr) {
        return { text: 'Follow-up overdue', class: 'alert-overdue' };
    }
    return null;
}

/**
 * Check Assessment Deadline Alert Status
 */
function checkAssessmentAlert(job) {
    if (job.assessmentRequired !== 'Yes' || !job.assessmentDeadline || job.assessmentStatus === 'Submitted' || job.assessmentStatus === 'Passed') {
        return null;
    }

    const todayStr = new Date().toISOString().split('T')[0];
    const deadlineStr = job.assessmentDeadline;

    if (deadlineStr < todayStr) {
        return { text: 'Assessment overdue', class: 'alert-overdue' };
    } else {
        const diffDays = Math.ceil((new Date(deadlineStr) - new Date(todayStr)) / (1000 * 60 * 60 * 24));
        if (diffDays <= 3) {
            return { text: 'Assessment due soon', class: 'alert-today' };
        }
    }
    return null;
}

/**
 * CSS Badge Classes Helpers
 */
function getPlatformBadgeClass(platform) {
    switch ((platform || '').toLowerCase()) {
        case 'linkedin': return 'badge-linkedin';
        case 'indeed': return 'badge-indeed';
        case 'glassdoor': return 'badge-glassdoor';
        case 'topjobs': return 'badge-topjobs';
        case 'xpressjobs': return 'badge-xpressjobs';
        case 'company website': return 'badge-website';
        case 'friend / referral': return 'badge-referral';
        case 'recruiter': return 'badge-recruiter';
        case 'email': return 'badge-email';
        default: return 'badge-other';
    }
}

function getPriorityClass(priority) {
    switch (priority) {
        case 'High': return 'priority-high';
        case 'Medium': return 'priority-medium';
        case 'Low': return 'priority-low';
        default: return 'priority-medium';
    }
}

function getStatusSelectClass(status) {
    switch (status) {
        case 'Saved':
        case 'Planning to Apply': return 'status-planning';
        case 'Preparing CV':
        case 'Ready to Apply': return 'status-planning';
        case 'Applied':
        case 'Application Viewed': return 'status-applied';
        case 'Assessment':
        case 'Technical Test': return 'status-assessment';
        case 'HR Interview':
        case 'Technical Interview':
        case 'Second Interview':
        case 'Final Interview':
        case 'Reference Check': return 'status-interview';
        case 'Offer': return 'status-offer';
        case 'Rejected':
        case 'Withdrawn':
        case 'No Response':
        case 'Position Closed': return 'status-rejected';
        default: return 'status-saved';
    }
}

function getStatusOptionsHtml(currentStatus) {
    const statuses = [
        'Saved', 'Planning to Apply', 'Preparing CV', 'Ready to Apply', 'Applied',
        'Application Viewed', 'Assessment', 'Technical Test', 'HR Interview',
        'Technical Interview', 'Second Interview', 'Final Interview', 'Reference Check',
        'Offer', 'Rejected', 'Withdrawn', 'No Response', 'Position Closed'
    ];
    return statuses.map(st => `<option value="${st}" ${st === currentStatus ? 'selected' : ''}>${st}</option>`).join('');
}

/**
 * Modal Drawer Functions
 */
function openModal(modalId) {
    document.getElementById(modalId).classList.add('active');
}

function closeModal(modalId) {
    document.getElementById(modalId).classList.remove('active');
}

function openAddJobModal() {
    editingId = null;
    document.getElementById('jobForm').reset();
    document.getElementById('fieldId').value = '';
    document.getElementById('formModalTitle').innerText = 'Job Application Details';
    document.getElementById('fieldStatus').value = 'Planning to Apply';
    document.getElementById('fieldPriority').value = 'Medium';
    document.getElementById('fieldCvSent').value = 'No';
    document.getElementById('fieldCoverLetterSent').value = 'No';
    document.getElementById('fieldReferral').value = 'No';
    document.getElementById('fieldWorkType').value = 'Hybrid';
    document.getElementById('fieldEmploymentType').value = 'Full-time';

    switchAutofillTab('screenshot');
    toggleConditionalFormFields();
    openModal('jobFormModal');
}

function editApplication(id) {
    const job = applications.find(a => a.id === id);
    if (!job) return;

    editingId = id;
    document.getElementById('formModalTitle').innerText = 'Edit Job Application Details';
    document.getElementById('fieldId').value = job.id;

    document.getElementById('fieldCompany').value = job.company || '';
    document.getElementById('fieldJobTitle').value = job.jobTitle || '';
    document.getElementById('fieldLocation').value = job.location || '';
    document.getElementById('fieldWorkType').value = job.workType || 'Hybrid';
    document.getElementById('fieldEmploymentType').value = job.employmentType || 'Full-time';

    document.getElementById('fieldPlatform').value = job.platform || 'LinkedIn';
    document.getElementById('fieldJobUrl').value = job.jobUrl || '';
    document.getElementById('fieldAppMethod').value = job.applicationMethod || 'Company Career Website';
    document.getElementById('fieldAppUrl').value = job.applicationLink || '';

    document.getElementById('fieldCvSent').value = job.cvSent || 'No';
    document.getElementById('fieldCvVersion').value = job.cvVersion || '';
    document.getElementById('fieldCvSentMethod').value = job.cvSentMethod || 'Not Sent';
    document.getElementById('fieldCoverLetterSent').value = job.coverLetterSent || 'No';
    document.getElementById('fieldCoverLetterNotes').value = job.coverLetterNotes || '';

    document.getElementById('fieldEmailSentTo').value = job.emailSentTo || '';
    document.getElementById('fieldEmailSubject').value = job.emailSubject || '';
    document.getElementById('fieldEmailSentDate').value = job.emailSentDate || '';
    document.getElementById('fieldEmailStatus').value = job.emailStatus || 'Not Sent';

    document.getElementById('fieldContactPerson').value = job.contactPerson || '';
    document.getElementById('fieldContactPosition').value = job.contactPosition || '';
    document.getElementById('fieldContactEmail').value = job.contactEmail || '';
    document.getElementById('fieldContactPhone').value = job.contactPhone || '';
    document.getElementById('fieldContactLinkedin').value = job.contactLinkedin || '';

    document.getElementById('fieldReferral').value = job.referral || 'No';
    document.getElementById('fieldReferredBy').value = job.referredBy || '';
    document.getElementById('fieldReferralNotes').value = job.referralNotes || '';

    document.getElementById('fieldAppliedDate').value = job.appliedDate || '';
    document.getElementById('fieldStatus').value = job.status || 'Planning to Apply';
    document.getElementById('fieldPriority').value = job.priority || 'Medium';

    document.getElementById('fieldSalary').value = job.salary || '';
    document.getElementById('fieldExpectedSalary').value = job.expectedSalary || '';

    document.getElementById('fieldFollowUpDate').value = job.followUpDate || '';
    document.getElementById('fieldFollowUpStatus').value = job.followUpStatus || 'Not Required';
    document.getElementById('fieldFollowUpMethod').value = job.followUpMethod || 'Email';

    document.getElementById('fieldInterviewDate').value = job.interviewDate || '';
    document.getElementById('fieldInterviewType').value = job.interviewType || 'HR Interview';
    document.getElementById('fieldInterviewPlatform').value = job.interviewPlatform || '';
    document.getElementById('fieldInterviewNotes').value = job.interviewNotes || '';

    document.getElementById('fieldAssessmentRequired').value = job.assessmentRequired || 'No';
    document.getElementById('fieldAssessmentType').value = job.assessmentType || '';
    document.getElementById('fieldAssessmentDeadline').value = job.assessmentDeadline || '';
    document.getElementById('fieldAssessmentStatus').value = job.assessmentStatus || 'Not Started';

    document.getElementById('fieldNotes').value = job.notes || '';

    toggleConditionalFormFields();
    openModal('jobFormModal');
}

/**
 * Handle Form Submission & Duplicate Check
 */
function handleFormSubmit(event) {
    event.preventDefault();
    const todayStr = new Date().toISOString().split('T')[0];

    const company = document.getElementById('fieldCompany').value.trim();
    const jobTitle = document.getElementById('fieldJobTitle').value.trim();

    const formData = {
        id: editingId ? Number(editingId) : Date.now(),
        company: company,
        jobTitle: jobTitle,
        location: document.getElementById('fieldLocation').value.trim(),
        workType: document.getElementById('fieldWorkType').value,
        employmentType: document.getElementById('fieldEmploymentType').value,
        platform: document.getElementById('fieldPlatform').value,
        jobUrl: document.getElementById('fieldJobUrl').value.trim(),
        applicationMethod: document.getElementById('fieldAppMethod').value,
        applicationLink: document.getElementById('fieldAppUrl').value.trim(),
        cvSent: document.getElementById('fieldCvSent').value,
        cvVersion: document.getElementById('fieldCvVersion').value.trim(),
        cvSentMethod: document.getElementById('fieldCvSentMethod').value,
        coverLetterSent: document.getElementById('fieldCoverLetterSent').value,
        coverLetterNotes: document.getElementById('fieldCoverLetterNotes').value.trim(),
        emailSentTo: document.getElementById('fieldEmailSentTo').value.trim(),
        emailSubject: document.getElementById('fieldEmailSubject').value.trim(),
        emailSentDate: document.getElementById('fieldEmailSentDate').value,
        emailStatus: document.getElementById('fieldEmailStatus').value,
        contactPerson: document.getElementById('fieldContactPerson').value.trim(),
        contactPosition: document.getElementById('fieldContactPosition').value.trim(),
        contactEmail: document.getElementById('fieldContactEmail').value.trim(),
        contactPhone: document.getElementById('fieldContactPhone').value.trim(),
        contactLinkedin: document.getElementById('fieldContactLinkedin').value.trim(),
        referral: document.getElementById('fieldReferral').value,
        referredBy: document.getElementById('fieldReferredBy').value.trim(),
        referralNotes: document.getElementById('fieldReferralNotes').value.trim(),
        appliedDate: document.getElementById('fieldAppliedDate').value,
        status: document.getElementById('fieldStatus').value,
        priority: document.getElementById('fieldPriority').value,
        salary: document.getElementById('fieldSalary').value.trim(),
        expectedSalary: document.getElementById('fieldExpectedSalary').value.trim(),
        followUpDate: document.getElementById('fieldFollowUpDate').value,
        followUpStatus: document.getElementById('fieldFollowUpStatus').value,
        followUpMethod: document.getElementById('fieldFollowUpMethod').value,
        interviewDate: document.getElementById('fieldInterviewDate').value,
        interviewType: document.getElementById('fieldInterviewType').value,
        interviewPlatform: document.getElementById('fieldInterviewPlatform').value.trim(),
        interviewNotes: document.getElementById('fieldInterviewNotes').value.trim(),
        assessmentRequired: document.getElementById('fieldAssessmentRequired').value,
        assessmentType: document.getElementById('fieldAssessmentType').value.trim(),
        assessmentDeadline: document.getElementById('fieldAssessmentDeadline').value,
        assessmentStatus: document.getElementById('fieldAssessmentStatus').value,
        notes: document.getElementById('fieldNotes').value.trim(),
        createdDate: editingId ? (applications.find(a => a.id === editingId)?.createdDate || todayStr) : todayStr,
        lastUpdated: todayStr
    };

    // Check Duplicate (Company + Job Title)
    const isDuplicate = applications.some(a =>
        a.id !== formData.id &&
        a.company.toLowerCase() === company.toLowerCase() &&
        a.jobTitle.toLowerCase() === jobTitle.toLowerCase()
    );

    if (isDuplicate && !editingId) {
        pendingFormData = formData;
        document.getElementById('duplicateWarningText').innerText = `You may have already added an application for "${company}" - "${jobTitle}".`;
        openModal('duplicateWarningModal');
        return;
    }

    saveFormData(formData);
}

function confirmDuplicateSubmission() {
    if (pendingFormData) {
        saveFormData(pendingFormData);
        pendingFormData = null;
        closeModal('duplicateWarningModal');
    }
}

function saveFormData(formData) {
    if (editingId) {
        const index = applications.findIndex(a => a.id === editingId);
        if (index !== -1) {
            applications[index] = formData;
        }
    } else {
        applications.unshift(formData);
    }

    closeModal('jobFormModal');
    saveApplications(true, editingId ? 'Application updated successfully.' : 'Job added successfully.');
    editingId = null;
}

/**
 * Delete Application
 */
function deleteApplication(id) {
    const job = applications.find(a => a.id === id);
    if (!job) return;

    if (confirm(`Are you sure you want to delete the application for "${job.company} - ${job.jobTitle}"?`)) {
        applications = applications.filter(a => a.id !== id);
        saveApplications(true, 'Application deleted successfully.');
    }
}

/**
 * View Application Details Modal
 */
function showApplicationDetails(id) {
    const job = applications.find(a => a.id === id);
    if (!job) return;

    document.getElementById('detailsModalTitle').innerText = `${job.company} — ${job.jobTitle}`;

    const jobUrlMarkup = job.jobUrl
        ? `<a href="${escapeHtml(job.jobUrl)}" target="_blank" rel="noopener noreferrer" class="btn btn-primary btn-sm">View Job Vacancy ↗</a>`
        : 'Not provided';

    const appUrlMarkup = job.applicationLink
        ? `<a href="${escapeHtml(job.applicationLink)}" target="_blank" rel="noopener noreferrer" class="btn btn-outline btn-sm">Open Application Link ↗</a>`
        : 'Same as job posting / Not provided';

    let html = `
        <div class="details-grid">
            <div class="detail-item">
                <div class="detail-label">Company</div>
                <div class="detail-value">${escapeHtml(job.company)}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Position / Job Title</div>
                <div class="detail-value">${escapeHtml(job.jobTitle)}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Location & Type</div>
                <div class="detail-value">${escapeHtml(job.location || 'N/A')} (${escapeHtml(job.workType || 'Hybrid')} • ${escapeHtml(job.employmentType || 'Full-time')})</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Platform / Source</div>
                <div class="detail-value"><span class="badge ${getPlatformBadgeClass(job.platform)}">${escapeHtml(job.platform || 'N/A')}</span></div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Job Vacancy Link</div>
                <div class="detail-value">${jobUrlMarkup}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Application Method</div>
                <div class="detail-value">${escapeHtml(job.applicationMethod || 'N/A')}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Application Submitted Link</div>
                <div class="detail-value">${appUrlMarkup}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">CV Sent</div>
                <div class="detail-value">${escapeHtml(job.cvSent || 'No')} ${job.cvVersion ? `(${escapeHtml(job.cvVersion)})` : ''}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">CV Method</div>
                <div class="detail-value">${escapeHtml(job.cvSentMethod || 'N/A')}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Cover Letter</div>
                <div class="detail-value">${escapeHtml(job.coverLetterSent || 'No')} ${job.coverLetterNotes ? `— ${escapeHtml(job.coverLetterNotes)}` : ''}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Applied Date</div>
                <div class="detail-value">${escapeHtml(job.appliedDate || 'Not applied yet')}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Current Status</div>
                <div class="detail-value"><span class="badge ${getStatusSelectClass(job.status)}">${escapeHtml(job.status || 'Planning to Apply')}</span></div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Priority</div>
                <div class="detail-value"><span class="priority-pill ${getPriorityClass(job.priority)}">${escapeHtml(job.priority || 'Medium')}</span></div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Salary / Expected</div>
                <div class="detail-value">${escapeHtml(job.salary || 'N/A')} ${job.expectedSalary ? `(Exp: ${escapeHtml(job.expectedSalary)})` : ''}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Follow-up Info</div>
                <div class="detail-value">${escapeHtml(job.followUpDate || 'No date set')} (${escapeHtml(job.followUpStatus || 'N/A')})</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Recruiter / Contact</div>
                <div class="detail-value">${escapeHtml(job.contactPerson || 'N/A')} ${job.contactPosition ? `(${escapeHtml(job.contactPosition)})` : ''} ${job.contactEmail ? `— ${escapeHtml(job.contactEmail)}` : ''}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Referral Information</div>
                <div class="detail-value">${job.referral === 'Yes' ? `Yes — Referred by ${escapeHtml(job.referredBy || 'Friend')}` : 'No referral'}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Interview Schedule</div>
                <div class="detail-value">${job.interviewDate ? `${escapeHtml(job.interviewDate.replace('T', ' '))} (${escapeHtml(job.interviewType || 'Interview')}) via ${escapeHtml(job.interviewPlatform || 'N/A')}` : 'No interview scheduled'}</div>
            </div>
            <div class="detail-item">
                <div class="detail-label">Assessment Details</div>
                <div class="detail-value">${job.assessmentRequired === 'Yes' ? `${escapeHtml(job.assessmentType || 'Assessment')} (Status: ${escapeHtml(job.assessmentStatus || 'N/A')}, Deadline: ${escapeHtml(job.assessmentDeadline || 'N/A')})` : 'Not required'}</div>
            </div>
        </div>
    `;

    if (job.notes) {
        html += `
            <div style="margin-top: 1.5rem;">
                <div class="detail-label">Full Application Notes</div>
                <div class="detail-notes">${escapeHtml(job.notes)}</div>
            </div>
        `;
    }

    document.getElementById('detailsModalBody').innerHTML = html;
    document.getElementById('detailsModalEditBtn').onclick = () => {
        closeModal('jobDetailsModal');
        editApplication(job.id);
    };

    openModal('jobDetailsModal');
}

/**
 * Quick inline table updates
 */
function quickUpdateStatus(id, newStatus) {
    const index = applications.findIndex(a => a.id === id);
    if (index !== -1) {
        applications[index].status = newStatus;
        applications[index].lastUpdated = new Date().toISOString().split('T')[0];
        saveApplications(true, 'Application status updated.');
    }
}

function quickMarkFollowUpSent(id) {
    const index = applications.findIndex(a => a.id === id);
    if (index !== -1) {
        applications[index].followUpStatus = 'Follow-up Sent';
        applications[index].lastUpdated = new Date().toISOString().split('T')[0];
        saveApplications(true, 'Follow-up marked as sent.');
    }
}

/**
 * Filter & Search Controls
 */
function handleSearchInput() {
    applyFiltersAndRender();
}

function resetFilters() {
    document.getElementById('searchInput').value = '';
    document.getElementById('filterStatus').value = '';
    document.getElementById('filterPlatform').value = '';
    document.getElementById('filterMethod').value = '';
    document.getElementById('filterPriority').value = '';
    document.getElementById('sortBy').value = 'newest';
    applyFiltersAndRender();
    showNotification('Filters reset.', 'info');
}

function toggleAnalyticsDrawer() {
    const content = document.getElementById('analyticsContent');
    const icon = document.getElementById('analyticsToggleIcon');
    if (content.classList.contains('hidden')) {
        content.classList.remove('hidden');
        icon.innerText = '▲';
    } else {
        content.classList.add('hidden');
        icon.innerText = '▼';
    }
}

function toggleConditionalFormFields() {
    const method = document.getElementById('fieldAppMethod').value;
    const isEmail = method === 'Email';
    const emailSec = document.getElementById('emailTrackingSection');
    if (emailSec) {
        emailSec.style.display = isEmail ? 'block' : 'none';
    }

    const referral = document.getElementById('fieldReferral').value;
    const isRef = referral === 'Yes';
    const refBy = document.getElementById('groupReferredBy');
    const refNotes = document.getElementById('groupReferralNotes');
    if (refBy) refBy.style.display = isRef ? 'flex' : 'none';
    if (refNotes) refNotes.style.display = isRef ? 'flex' : 'none';
}

/**
 * Excel Export Logic using SheetJS
 */
async function exportExcel() {
    if (typeof XLSX === 'undefined') {
        showNotification('SheetJS library failed to load. Check internet connection.', 'error');
        return;
    }

    try {
        const rows = applications.map(app => ({
            "ID": app.id || '',
            "Company": app.company || '',
            "Job Title": app.jobTitle || '',
            "Location": app.location || '',
            "Work Type": app.workType || '',
            "Employment Type": app.employmentType || '',
            "Platform": app.platform || '',
            "Job URL": app.jobUrl || '',
            "Application Method": app.applicationMethod || '',
            "Application Link": app.applicationLink || '',
            "CV Sent": app.cvSent || '',
            "CV Version": app.cvVersion || '',
            "CV Sent Method": app.cvSentMethod || '',
            "Cover Letter Sent": app.coverLetterSent || '',
            "Cover Letter Notes": app.coverLetterNotes || '',
            "Email Sent To": app.emailSentTo || '',
            "Email Subject": app.emailSubject || '',
            "Email Sent Date": app.emailSentDate || '',
            "Email Status": app.emailStatus || '',
            "Contact Person": app.contactPerson || '',
            "Contact Position": app.contactPosition || '',
            "Contact Email": app.contactEmail || '',
            "Contact Phone": app.contactPhone || '',
            "Contact LinkedIn": app.contactLinkedin || '',
            "Referral": app.referral || '',
            "Referred By": app.referredBy || '',
            "Referral Notes": app.referralNotes || '',
            "Applied Date": app.appliedDate || '',
            "Status": app.status || '',
            "Priority": app.priority || '',
            "Salary": app.salary || '',
            "Expected Salary": app.expectedSalary || '',
            "Follow-up Date": app.followUpDate || '',
            "Follow-up Status": app.followUpStatus || '',
            "Follow-up Method": app.followUpMethod || '',
            "Interview Date": app.interviewDate || '',
            "Interview Type": app.interviewType || '',
            "Interview Platform": app.interviewPlatform || '',
            "Interview Notes": app.interviewNotes || '',
            "Assessment Required": app.assessmentRequired || '',
            "Assessment Type": app.assessmentType || '',
            "Assessment Deadline": app.assessmentDeadline || '',
            "Assessment Status": app.assessmentStatus || '',
            "Notes": app.notes || '',
            "Created Date": app.createdDate || '',
            "Last Updated": app.lastUpdated || ''
        }));

        const worksheet = XLSX.utils.json_to_sheet(rows, { header: EXCEL_COLUMNS });

        // Set column widths
        const colWidths = EXCEL_COLUMNS.map(col => {
            if (col === 'Job URL' || col === 'Application Link' || col === 'Notes') return { wch: 35 };
            if (col === 'Company' || col === 'Job Title') return { wch: 25 };
            return { wch: 18 };
        });
        worksheet['!cols'] = colWidths;

        const workbook = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(workbook, worksheet, 'Job Applications');

        // Check if browser supports File System Access API
        if ('showSaveFilePicker' in window) {
            try {
                const handle = await window.showSaveFilePicker({
                    suggestedName: 'job_hunting_plan.xlsx',
                    types: [{
                        description: 'Excel Spreadsheet',
                        accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
                    }]
                });
                const wbout = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
                const writable = await handle.createWritable();
                await writable.write(wbout);
                await writable.close();
                showNotification('Excel saved successfully via File Access API!', 'success');
                return;
            } catch (err) {
                if (err.name === 'AbortError') return; // User cancelled picker
                // Fallback to normal download if permission denied or error
            }
        }

        // Standard Web Download Fallback
        XLSX.writeFile(workbook, 'job_hunting_plan.xlsx');
        showNotification('Excel saved successfully as job_hunting_plan.xlsx!', 'success');
    } catch (e) {
        console.error(e);
        showNotification('Error exporting to Excel: ' + e.message, 'error');
    }
}

/**
 * Excel Import Trigger & Handling
 */
function triggerImportExcel() {
    document.getElementById('excelFileInput').click();
}

function handleExcelImport(event) {
    const file = event.target.files[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });

            const firstSheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[firstSheetName];

            const jsonData = XLSX.utils.sheet_to_json(worksheet, { defval: '' });

            if (!jsonData || jsonData.length === 0) {
                showNotification('The selected Excel file contains no records.', 'warning');
                return;
            }

            const importedApps = jsonData.map((row, idx) => ({
                id: row["ID"] ? Number(row["ID"]) : Date.now() + idx,
                company: String(row["Company"] || 'Unknown Company'),
                jobTitle: String(row["Job Title"] || 'Position'),
                location: String(row["Location"] || ''),
                workType: String(row["Work Type"] || 'Hybrid'),
                employmentType: String(row["Employment Type"] || 'Full-time'),
                platform: String(row["Platform"] || 'LinkedIn'),
                jobUrl: String(row["Job URL"] || ''),
                applicationMethod: String(row["Application Method"] || 'Company Career Website'),
                applicationLink: String(row["Application Link"] || ''),
                cvSent: String(row["CV Sent"] || 'No'),
                cvVersion: String(row["CV Version"] || ''),
                cvSentMethod: String(row["CV Sent Method"] || 'Not Sent'),
                coverLetterSent: String(row["Cover Letter Sent"] || 'No'),
                coverLetterNotes: String(row["Cover Letter Notes"] || ''),
                emailSentTo: String(row["Email Sent To"] || ''),
                emailSubject: String(row["Email Subject"] || ''),
                emailSentDate: String(row["Email Sent Date"] || ''),
                emailStatus: String(row["Email Status"] || 'Not Sent'),
                contactPerson: String(row["Contact Person"] || ''),
                contactPosition: String(row["Contact Position"] || ''),
                contactEmail: String(row["Contact Email"] || ''),
                contactPhone: String(row["Contact Phone"] || ''),
                contactLinkedin: String(row["Contact LinkedIn"] || ''),
                referral: String(row["Referral"] || 'No'),
                referredBy: String(row["Referred By"] || ''),
                referralNotes: String(row["Referral Notes"] || ''),
                appliedDate: String(row["Applied Date"] || ''),
                status: String(row["Status"] || 'Planning to Apply'),
                priority: String(row["Priority"] || 'Medium'),
                salary: String(row["Salary"] || ''),
                expectedSalary: String(row["Expected Salary"] || ''),
                followUpDate: String(row["Follow-up Date"] || ''),
                followUpStatus: String(row["Follow-up Status"] || 'Not Required'),
                followUpMethod: String(row["Follow-up Method"] || 'Email'),
                interviewDate: String(row["Interview Date"] || ''),
                interviewType: String(row["Interview Type"] || ''),
                interviewPlatform: String(row["Interview Platform"] || ''),
                interviewNotes: String(row["Interview Notes"] || ''),
                assessmentRequired: String(row["Assessment Required"] || 'No'),
                assessmentType: String(row["Assessment Type"] || ''),
                assessmentDeadline: String(row["Assessment Deadline"] || ''),
                assessmentStatus: String(row["Assessment Status"] || 'Not Started'),
                notes: String(row["Notes"] || ''),
                createdDate: String(row["Created Date"] || new Date().toISOString().split('T')[0]),
                lastUpdated: String(row["Last Updated"] || new Date().toISOString().split('T')[0])
            }));

            applications = importedApps;
            saveApplications(true, `Successfully imported ${importedApps.length} applications from Excel!`);
        } catch (err) {
            console.error(err);
            showNotification('Failed to parse Excel file: ' + err.message, 'error');
        }
    };
    reader.readAsArrayBuffer(file);
    event.target.value = ''; // Reset file input
}

/**
 * Reset Data back to default sample records
 */
function loadSampleData(force = false) {
    if (force || confirm('Reset all data to default sample records? Current data will be replaced.')) {
        applications = getSampleApplications();
        saveApplications(true, 'Sample records loaded successfully.');
    }
}

/**
 * Clear All Local Data completely
 */
function clearAllData(confirmFirst = true) {
    if (!confirmFirst || confirm('Are you sure you want to clear all job application data? This will reset all summary cards to 0.')) {
        localStorage.removeItem(STORAGE_KEY);
        localStorage.removeItem('jobHuntingApplications');
        applications = [];
        saveApplications(true, 'All application data cleared. Summary metrics reset to 0.');
    }
}

/**
 * Toast Notification System
 */
function showNotification(message, type = 'success') {
    const container = document.getElementById('toastContainer');
    const toast = document.createElement('div');
    toast.className = `toast ${type}`;

    let icon = '✅';
    if (type === 'error') icon = '❌';
    if (type === 'warning') icon = '⚠️';
    if (type === 'info') icon = 'ℹ️';

    toast.innerHTML = `<span>${icon}</span> <span>${escapeHtml(message)}</span>`;
    container.appendChild(toast);

    setTimeout(() => {
        toast.style.opacity = '0';
        toast.style.transform = 'translateY(10px)';
        setTimeout(() => toast.remove(), 300);
    }, 3500);
}

/**
 * In-App Web / HTML Viewer Functions
 */
function openInAppViewer(url, title = 'Job Posting Preview') {
    if (!url) {
        showNotification('No URL available to preview.', 'warning');
        return;
    }

    let validUrl = url;
    if (!validUrl.startsWith('http://') && !validUrl.startsWith('https://')) {
        validUrl = 'https://' + validUrl;
    }

    document.getElementById('viewerModalTitle').innerText = title;
    document.getElementById('viewerUrlBar').value = validUrl;
    document.getElementById('viewerExternalLink').href = validUrl;

    const iframe = document.getElementById('inAppIframe');
    iframe.src = validUrl;

    // Show banner notice regarding X-Frame-Options embedding restrictions
    const banner = document.getElementById('iframeSecurityBanner');
    if (banner) {
        banner.classList.remove('hidden');
    }

    openModal('inAppViewerModal');
    showNotification('Opening In-App HTML Viewer...', 'info');
}

function reloadInAppIframe() {
    const iframe = document.getElementById('inAppIframe');
    if (iframe && iframe.src) {
        iframe.src = iframe.src;
        showNotification('Reloaded viewer.', 'info');
    }
}

function copyViewerUrl() {
    const urlBar = document.getElementById('viewerUrlBar');
    if (urlBar && urlBar.value) {
        navigator.clipboard.writeText(urlBar.value).then(() => {
            showNotification('URL copied to clipboard!', 'success');
        }).catch(() => {
            showNotification('Failed to copy URL.', 'error');
        });
    }
}

/**
 * Utility: HTML Escape String
 */
function escapeHtml(str) {
    if (str === null || str === undefined) return '';
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#039;');
}

/**
 * Screenshot OCR Auto-Fill & Clipboard Listener Functions
 */
function initOcrListeners() {
    const dropZone = document.getElementById('ocrDropZone');
    if (!dropZone) return;

    ['dragenter', 'dragover', 'dragleave', 'drop'].forEach(eventName => {
        dropZone.addEventListener(eventName, preventDefaults, false);
    });

    function preventDefaults(e) {
        e.preventDefault();
        e.stopPropagation();
    }

    ['dragenter', 'dragover'].forEach(eventName => {
        dropZone.addEventListener(eventName, () => dropZone.classList.add('dragover'), false);
    });

    ['dragleave', 'drop'].forEach(eventName => {
        dropZone.addEventListener(eventName, () => dropZone.classList.remove('dragover'), false);
    });

    dropZone.addEventListener('drop', (e) => {
        const dt = e.dataTransfer;
        const files = dt.files;
        if (files && files.length > 0) {
            processScreenshotFile(files[0]);
        }
    }, false);

    // Global Clipboard Paste (Ctrl+V) listener
    document.addEventListener('paste', (e) => {
        const modal = document.getElementById('jobFormModal');
        if (!modal || !modal.classList.contains('active')) return;

        const items = (e.clipboardData || e.originalEvent.clipboardData).items;
        for (let item of items) {
            if (item.kind === 'file' && item.type.startsWith('image/')) {
                const blob = item.getAsFile();
                if (blob) {
                    processScreenshotFile(blob);
                    showNotification('Screenshot pasted from clipboard!', 'info');
                    break;
                }
            }
        }
    });
}

function openScreenshotAutoFill() {
    openAddJobModal();
    switchAutofillTab('screenshot');
    const dropZone = document.getElementById('ocrDropZone');
    if (dropZone) {
        dropZone.scrollIntoView({ behavior: 'smooth' });
    }
}

function triggerScreenshotFileInput() {
    const fileInput = document.getElementById('screenshotFileInput');
    if (fileInput) fileInput.click();
}

function handleScreenshotFileSelect(event) {
    const file = event.target.files[0];
    if (file) {
        processScreenshotFile(file);
    }
}

function processScreenshotFile(file) {
    if (!file || !file.type.startsWith('image/')) {
        showNotification('Please select a valid image screenshot file.', 'warning');
        return;
    }

    if (typeof Tesseract === 'undefined') {
        showNotification('OCR engine is still loading. Please try again in a few seconds.', 'error');
        return;
    }

    const progressContainer = document.getElementById('ocrProgressContainer');
    const progressLabel = document.getElementById('ocrProgressLabel');
    const progressFill = document.getElementById('ocrProgressFill');

    if (progressContainer) progressContainer.classList.remove('hidden');
    if (progressLabel) progressLabel.innerText = 'Extracting text from screenshot... 0%';
    if (progressFill) progressFill.style.width = '0%';

    showNotification('Processing job screenshot via client-side OCR...', 'info');

    Tesseract.recognize(file, 'eng', {
        logger: m => {
            if (m.status === 'recognizing text' && progressLabel && progressFill) {
                const pct = Math.round((m.progress || 0) * 100);
                progressLabel.innerText = `Extracting job details... ${pct}%`;
                progressFill.style.width = `${pct}%`;
            }
        }
    }).then(({ data: { text } }) => {
        if (progressContainer) progressContainer.classList.add('hidden');

        if (!text || text.trim().length === 0) {
            showNotification('Could not detect clear text in screenshot. Try a clearer image.', 'warning');
            return;
        }

        parseAndPopulateFormFromText(text);
    }).catch(err => {
        console.error('OCR Error:', err);
        if (progressContainer) progressContainer.classList.add('hidden');
        showNotification('Error processing screenshot: ' + err.message, 'error');
    });
}

/**
 * Heuristic Parser for OCR Extracted Text
 */
function parseAndPopulateFormFromText(rawText) {
    const lines = rawText.split('\n').map(l => l.trim()).filter(l => l.length > 0);
    const fullText = rawText;

    let detectedCompany = '';
    let detectedJobTitle = '';
    let detectedLocation = '';
    let detectedWorkType = 'Hybrid';
    let detectedPlatform = 'LinkedIn';
    let detectedSalary = '';
    let detectedEmail = '';
    let detectedUrl = '';

    // Common Job Titles
    const titleKeywords = [
        'Associate Software Engineer', 'Software Engineer', 'Frontend Developer', 'Backend Developer',
        'Full Stack Developer', 'Fullstack Developer', 'Software Developer', 'Web Developer',
        'Quality Engineer', 'QA Engineer', 'Test Engineer', 'Product Manager', 'Project Manager',
        'UI/UX Designer', 'UX Designer', 'Data Engineer', 'Data Analyst', 'Data Scientist',
        'DevOps Engineer', 'Cloud Engineer', 'Mobile Developer', 'System Administrator',
        'Engineering Lead', 'Tech Lead', 'Architect', 'Intern', 'Trainee'
    ];

    for (const title of titleKeywords) {
        if (new RegExp('\\b' + title + '\\b', 'i').test(fullText)) {
            detectedJobTitle = title;
            break;
        }
    }

    // Common Tech Companies
    const companyKeywords = [
        'WSO2', 'IFS', 'Virtusa', 'Dialog', 'Sysco LABS', 'Sysco', '99x', 'Creative Software',
        'Surge Global', 'Google', 'Microsoft', 'Amazon', 'Meta', 'Uber', 'Apple', 'Oracle',
        'Cisco', 'Pearson', 'Axiata', 'MillenniumIT', 'CodeGen', 'Zone24x7', 'PickMe', 'SLT',
        'Mobitel', 'John Keells', 'Hayleys', 'Brandix', 'MAS Holdings'
    ];

    for (const company of companyKeywords) {
        if (new RegExp('\\b' + company + '\\b', 'i').test(fullText)) {
            detectedCompany = company;
            break;
        }
    }

    // Location detection
    if (/colombo/i.test(fullText)) detectedLocation = 'Colombo';
    else if (/kandy/i.test(fullText)) detectedLocation = 'Kandy';
    else if (/galle/i.test(fullText)) detectedLocation = 'Galle';
    else if (/singapore/i.test(fullText)) detectedLocation = 'Singapore';
    else if (/remote/i.test(fullText)) detectedLocation = 'Remote';

    // Work Type
    if (/hybrid/i.test(fullText)) detectedWorkType = 'Hybrid';
    else if (/remote/i.test(fullText)) detectedWorkType = 'Remote';
    else if (/on-site|onsite|office/i.test(fullText)) detectedWorkType = 'On-site';

    // Platform detection
    if (/linkedin/i.test(fullText)) detectedPlatform = 'LinkedIn';
    else if (/topjobs/i.test(fullText)) detectedPlatform = 'TopJobs';
    else if (/xpressjobs/i.test(fullText)) detectedPlatform = 'XpressJobs';
    else if (/indeed/i.test(fullText)) detectedPlatform = 'Indeed';
    else if (/glassdoor/i.test(fullText)) detectedPlatform = 'Glassdoor';
    else if (/facebook/i.test(fullText)) detectedPlatform = 'Facebook';

    // Email regex
    const emailMatch = fullText.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
    if (emailMatch) {
        detectedEmail = emailMatch[0];
    }

    // URL regex
    const urlMatch = fullText.match(/https?:\/\/[^\s]+/);
    if (urlMatch) {
        detectedUrl = urlMatch[0];
    }

    // Salary regex
    const salaryMatch = fullText.match(/(?:LKR|USD|\$|Rs\.?)\s*[\d,]+(?:\s*-\s*[\d,]+)?/i);
    if (salaryMatch) {
        detectedSalary = salaryMatch[0];
    }

    // Fallback: If company/title not found via keywords, check first few non-empty lines
    if (!detectedJobTitle && lines.length > 0) {
        detectedJobTitle = lines[0].substring(0, 50);
    }
    if (!detectedCompany && lines.length > 1) {
        detectedCompany = lines[1].substring(0, 40);
    }

    // Fill Form Inputs & Highlight
    const autofilledCount = [];

    if (detectedCompany) {
        document.getElementById('fieldCompany').value = detectedCompany;
        highlightField('fieldCompany');
        autofilledCount.push('Company');
    }
    if (detectedJobTitle) {
        document.getElementById('fieldJobTitle').value = detectedJobTitle;
        highlightField('fieldJobTitle');
        autofilledCount.push('Job Title');
    }
    if (detectedLocation) {
        document.getElementById('fieldLocation').value = detectedLocation;
        highlightField('fieldLocation');
        autofilledCount.push('Location');
    }
    if (detectedWorkType) {
        document.getElementById('fieldWorkType').value = detectedWorkType;
        highlightField('fieldWorkType');
    }
    if (detectedPlatform) {
        document.getElementById('fieldPlatform').value = detectedPlatform;
        highlightField('fieldPlatform');
    }
    if (detectedSalary) {
        document.getElementById('fieldSalary').value = detectedSalary;
        highlightField('fieldSalary');
        autofilledCount.push('Salary');
    }
    if (detectedEmail) {
        document.getElementById('fieldContactEmail').value = detectedEmail;
        highlightField('fieldContactEmail');
        autofilledCount.push('Contact Email');
    }
    if (detectedUrl) {
        document.getElementById('fieldJobUrl').value = detectedUrl;
        highlightField('fieldJobUrl');
        autofilledCount.push('Job Link');
    }

    // Append full OCR text to notes
    const existingNotes = document.getElementById('fieldNotes').value;
    document.getElementById('fieldNotes').value = (existingNotes ? existingNotes + '\n\n' : '') + '--- Auto-extracted from Screenshot ---\n' + rawText.substring(0, 500);
    highlightField('fieldNotes');

    showNotification(`✨ Auto-filled ${autofilledCount.length > 0 ? autofilledCount.join(', ') : 'fields'} from screenshot!`, 'success');
}

function highlightField(fieldId) {
    const el = document.getElementById(fieldId);
    if (el) {
        el.classList.add('autofilled-highlight');
        setTimeout(() => el.classList.remove('autofilled-highlight'), 2000);
    }
}

// AI Settings State
let aiSettings = {
    provider: 'gemini',
    apiKey: '',
    model: 'gemini-1.5-flash'
};

const AI_SETTINGS_KEY = 'jobTracker_aiSettings';

function loadAiSettings() {
    const saved = localStorage.getItem(AI_SETTINGS_KEY);
    if (saved) {
        try {
            aiSettings = JSON.parse(saved);
        } catch (e) {
            console.error('Failed to parse AI settings', e);
        }
    }
    updateAiStatusLabel();
}

function saveAiSettings(event) {
    if (event) event.preventDefault();

    const provider = document.getElementById('aiProviderSelect').value;
    const model = document.getElementById('aiModelSelect').value;
    const apiKey = document.getElementById('aiApiKeyInput').value.trim();

    aiSettings = { provider, model, apiKey };
    localStorage.setItem(AI_SETTINGS_KEY, JSON.stringify(aiSettings));

    closeModal('aiSettingsModal');
    updateAiStatusLabel();
    showNotification('AI Settings saved successfully!', 'success');
}

function clearAiSettings() {
    aiSettings = { provider: 'gemini', apiKey: '', model: 'gemini-1.5-flash' };
    localStorage.removeItem(AI_SETTINGS_KEY);
    document.getElementById('aiApiKeyInput').value = '';
    closeModal('aiSettingsModal');
    updateAiStatusLabel();
    showNotification('AI API key cleared.', 'info');
}

function openAiSettingsModal() {
    document.getElementById('aiProviderSelect').value = aiSettings.provider || 'gemini';
    toggleAiModelOptions();
    document.getElementById('aiModelSelect').value = aiSettings.model || 'gemini-1.5-flash';
    document.getElementById('aiApiKeyInput').value = aiSettings.apiKey || '';
    openModal('aiSettingsModal');
}

function toggleAiModelOptions() {
    const provider = document.getElementById('aiProviderSelect').value;
    const modelSelect = document.getElementById('aiModelSelect');
    if (!modelSelect) return;

    if (provider === 'gemini') {
        modelSelect.innerHTML = `
            <option value="gemini-1.5-flash">Gemini 1.5 Flash (Fast & Free)</option>
            <option value="gemini-1.5-pro">Gemini 1.5 Pro</option>
        `;
    } else {
        modelSelect.innerHTML = `
            <option value="gpt-4o-mini">GPT-4o mini (Fast & Cheap)</option>
            <option value="gpt-4o">GPT-4o (High Precision)</option>
        `;
    }
}

function updateAiStatusLabel() {
    const label = document.getElementById('promptAiStatusText');
    if (!label) return;

    if (aiSettings.apiKey) {
        const provName = aiSettings.provider === 'gemini' ? 'Gemini' : 'OpenAI';
        label.innerText = `✨ ${provName} AI Extraction Active`;
    } else {
        label.innerText = `✨ Smart Offline Parser Ready (Optional AI Key Available)`;
    }
}

function togglePasswordMask(inputId) {
    const input = document.getElementById(inputId);
    if (input) {
        input.type = input.type === 'password' ? 'text' : 'password';
    }
}

function switchAutofillTab(tabName) {
    const btnScreenshot = document.getElementById('tabBtnScreenshot');
    const btnPrompt = document.getElementById('tabBtnPrompt');
    const contentScreenshot = document.getElementById('tabContentScreenshot');
    const contentPrompt = document.getElementById('tabContentPrompt');

    if (!contentScreenshot || !contentPrompt) return;

    if (tabName === 'screenshot') {
        if (btnScreenshot) btnScreenshot.classList.add('active');
        if (btnPrompt) btnPrompt.classList.remove('active');
        contentScreenshot.classList.remove('hidden');
        contentScreenshot.style.display = 'block';
        contentPrompt.classList.add('hidden');
        contentPrompt.style.display = 'none';
    } else {
        if (btnPrompt) btnPrompt.classList.add('active');
        if (btnScreenshot) btnScreenshot.classList.remove('active');
        contentPrompt.classList.remove('hidden');
        contentPrompt.style.display = 'block';
        contentScreenshot.classList.add('hidden');
        contentScreenshot.style.display = 'none';
    }
}

/**
 * Extract Job Details from Raw Text / Prompt
 */
async function extractFromPromptText() {
    const promptText = document.getElementById('rawJobPromptInput').value.trim();
    if (!promptText) {
        showNotification('Please paste a job description or text prompt first.', 'warning');
        return;
    }

    if (aiSettings.apiKey) {
        showNotification(`Calling ${aiSettings.provider === 'gemini' ? 'Gemini' : 'OpenAI'} API...`, 'info');
        try {
            const parsedData = await callLlmExtractionApi(promptText);
            populateFormFromJson(parsedData);
            showNotification(`✨ Form auto-filled via ${aiSettings.provider === 'gemini' ? 'Gemini' : 'OpenAI'} AI!`, 'success');
        } catch (err) {
            console.error('LLM API Error:', err);
            showNotification('AI API failed: ' + err.message + '. Falling back to Smart Offline Parser.', 'warning');
            parseAndPopulateFormFromText(promptText);
        }
    } else {
        parseAndPopulateFormFromText(promptText);
    }
}

/**
 * Call Gemini / OpenAI REST API for Structured JSON Extraction
 */
async function callLlmExtractionApi(inputText) {
    const systemPrompt = `You are an expert job posting parser. Extract structured job application details from the provided text into a valid JSON object matching this exact JSON schema:
{
  "company": "Company Name",
  "jobTitle": "Job Title",
  "location": "City or Location",
  "workType": "Hybrid" | "Remote" | "On-site" | "Unknown",
  "employmentType": "Full-time" | "Part-time" | "Internship" | "Contract" | "Other",
  "platform": "LinkedIn" | "Indeed" | "TopJobs" | "XpressJobs" | "Company Website" | "Email" | "Other",
  "applicationMethod": "Company Career Website" | "LinkedIn Easy Apply" | "Email" | "Referral" | "Other",
  "salary": "Salary string or range",
  "contactPerson": "Recruiter or Contact Name",
  "contactEmail": "Contact Email",
  "jobUrl": "Posting URL",
  "notes": "Short summary of responsibilities & key requirements"
}
Return ONLY raw valid JSON. Do not include markdown code block syntax.`;

    if (aiSettings.provider === 'gemini') {
        const endpoint = `https://generativelanguage.googleapis.com/v1beta/models/${aiSettings.model || 'gemini-1.5-flash'}:generateContent?key=${aiSettings.apiKey}`;
        const response = await fetch(endpoint, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                contents: [{
                    parts: [{ text: systemPrompt + '\n\nInput Text:\n' + inputText }]
                }]
            })
        });

        if (!response.ok) {
            const errData = await response.json().catch(() => ({}));
            throw new Error(errData.error?.message || `HTTP ${response.status}`);
        }

        const data = await response.json();
        const rawJsonText = data.candidates?.[0]?.content?.parts?.[0]?.text || '';
        const cleanJsonText = rawJsonText.replace(/```json/g, '').replace(/```/g, '').trim();
        return JSON.parse(cleanJsonText);
    } else {
        // OpenAI API
        const endpoint = 'https://api.openai.com/v1/chat/completions';
        const response = await fetch(endpoint, {
            method: 'POST',
            headers: {
                'Content-Type': 'application/json',
                'Authorization': `Bearer ${aiSettings.apiKey}`
            },
            body: JSON.stringify({
                model: aiSettings.model || 'gpt-4o-mini',
                messages: [
                    { role: 'system', content: systemPrompt },
                    { role: 'user', content: inputText }
                ],
                response_format: { type: 'json_object' }
            })
        });

        if (!response.ok) {
            const errData = await response.json().catch(() => ({}));
            throw new Error(errData.error?.message || `HTTP ${response.status}`);
        }

        const data = await response.json();
        const content = data.choices?.[0]?.message?.content || '{}';
        return JSON.parse(content);
    }
}

/**
 * Populate Form Fields from Parsed JSON Object
 */
function populateFormFromJson(data) {
    if (!data) return;

    if (data.company) {
        document.getElementById('fieldCompany').value = data.company;
        highlightField('fieldCompany');
    }
    if (data.jobTitle) {
        document.getElementById('fieldJobTitle').value = data.jobTitle;
        highlightField('fieldJobTitle');
    }
    if (data.location) {
        document.getElementById('fieldLocation').value = data.location;
        highlightField('fieldLocation');
    }
    if (data.workType) {
        document.getElementById('fieldWorkType').value = data.workType;
        highlightField('fieldWorkType');
    }
    if (data.employmentType) {
        document.getElementById('fieldEmploymentType').value = data.employmentType;
        highlightField('fieldEmploymentType');
    }
    if (data.platform) {
        document.getElementById('fieldPlatform').value = data.platform;
        highlightField('fieldPlatform');
    }
    if (data.applicationMethod) {
        document.getElementById('fieldAppMethod').value = data.applicationMethod;
        highlightField('fieldAppMethod');
    }
    if (data.salary) {
        document.getElementById('fieldSalary').value = data.salary;
        highlightField('fieldSalary');
    }
    if (data.contactPerson) {
        document.getElementById('fieldContactPerson').value = data.contactPerson;
        highlightField('fieldContactPerson');
    }
    if (data.contactEmail) {
        document.getElementById('fieldContactEmail').value = data.contactEmail;
        highlightField('fieldContactEmail');
    }
    if (data.jobUrl) {
        document.getElementById('fieldJobUrl').value = data.jobUrl;
        highlightField('fieldJobUrl');
    }
    if (data.notes) {
        const existingNotes = document.getElementById('fieldNotes').value;
        document.getElementById('fieldNotes').value = (existingNotes ? existingNotes + '\n\n' : '') + '--- AI Extracted Summary ---\n' + data.notes;
        highlightField('fieldNotes');
    }
}
