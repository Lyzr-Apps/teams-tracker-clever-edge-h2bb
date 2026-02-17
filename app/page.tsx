'use client'

import React, { useState, useEffect, useCallback, useMemo } from 'react'
import { callAIAgent, type AIAgentResponse } from '@/lib/aiAgent'
import parseLLMJson from '@/lib/jsonParser'
import { useLyzrAgentEvents } from '@/lib/lyzrAgentEvents'
import { AgentActivityPanel } from '@/components/AgentActivityPanel'
import { Card, CardContent, CardHeader, CardTitle } from '@/components/ui/card'
import { Button } from '@/components/ui/button'
import { Input } from '@/components/ui/input'
import { Badge } from '@/components/ui/badge'
import { Separator } from '@/components/ui/separator'
import { ScrollArea } from '@/components/ui/scroll-area'
import { Skeleton } from '@/components/ui/skeleton'
import { Switch } from '@/components/ui/switch'
import { Label } from '@/components/ui/label'
import { Checkbox } from '@/components/ui/checkbox'
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from '@/components/ui/select'
import {
  HiOutlineRefresh,
  HiOutlineFilter,
  HiOutlineDownload,
  HiOutlineSearch,
  HiOutlineClipboardList,
  HiOutlineCog,
  HiOutlineExclamationCircle,
  HiOutlineCheckCircle,
  HiOutlineClock,
  HiOutlineChevronDown,
  HiOutlineChevronRight,
  HiOutlineChevronUp,
  HiOutlineViewGrid,
  HiOutlineUser,
  HiOutlineCalendar,
  HiOutlineChat,
  HiOutlineStatusOnline,
  HiOutlineDocumentText,
  HiOutlineArrowsExpand,
} from 'react-icons/hi'
import { FiActivity, FiDatabase, FiHash, FiMessageSquare } from 'react-icons/fi'
import { MdDashboard, MdOutlineSync } from 'react-icons/md'

// --- Constants ---
const MANAGER_AGENT_ID = '69944693eba02103fb1d41da'
const TEAMS_READER_AGENT_ID = '699446700c6f10d89cc2442b'
const STATUS_ANALYZER_AGENT_ID = '69944682dde39d5b618f718a'

const AGENT_MESSAGE = 'Scan all configured Microsoft Teams channels and generate a comprehensive project tracking report. List all teams first, then scan channels for recent conversations about Looker dashboard projects. Extract project statuses, blockers, dependency owners, action items, and expected delivery dates.'

// --- TypeScript Interfaces ---
interface ActionItem {
  task: string
  assignee: string
}

interface Project {
  project_name: string
  status: string
  dependency_owner: string
  blocker: string
  action_items: ActionItem[]
  expected_delivery_date: string
  last_activity_date: string
  last_update_summary: string
  conversation_excerpts: string[]
}

interface TrackerSummary {
  total_projects: number
  total_channels_scanned: number
  total_messages_analyzed: number
  generated_at: string
}

interface TrackerData {
  tracker_summary: TrackerSummary
  projects: Project[]
}

interface ChannelConfig {
  name: string
  enabled: boolean
}

interface TeamConfig {
  team_name: string
  channels: ChannelConfig[]
}

type SortField = 'project_name' | 'status' | 'dependency_owner' | 'expected_delivery_date' | 'last_activity_date'
type SortDir = 'asc' | 'desc'

// --- Sample Data ---
const SAMPLE_DATA: TrackerData = {
  tracker_summary: {
    total_projects: 5,
    total_channels_scanned: 6,
    total_messages_analyzed: 142,
    generated_at: '2025-01-15T14:30:00Z',
  },
  projects: [
    {
      project_name: 'Looker Campaign Performance Dashboard',
      status: 'In Progress',
      dependency_owner: 'Web Analytics Team',
      blocker: 'Waiting on GA4 data layer updates from engineering',
      action_items: [
        { task: 'Finalize KPI definitions with stakeholders', assignee: 'Sarah Chen' },
        { task: 'Set up BigQuery data pipeline', assignee: 'Mike Rodriguez' },
      ],
      expected_delivery_date: '2025-02-01',
      last_activity_date: '2025-01-14',
      last_update_summary: 'Data pipeline design reviewed. GA4 schema mapping 70% complete. Blocked on custom dimension approvals.',
      conversation_excerpts: [
        'Sarah: The GA4 custom dimensions need approval from the data governance team before we proceed.',
        'Mike: I have the BigQuery pipeline skeleton ready. Just need the final schema mapping.',
      ],
    },
    {
      project_name: 'Paid Media Attribution Model',
      status: 'Blocked',
      dependency_owner: 'Paid Media Team',
      blocker: 'Third-party pixel integration failing on staging',
      action_items: [
        { task: 'Debug pixel firing issues on staging', assignee: 'Alex Kim' },
        { task: 'Coordinate with vendor on API rate limits', assignee: 'Jordan Lee' },
      ],
      expected_delivery_date: '2025-02-15',
      last_activity_date: '2025-01-13',
      last_update_summary: 'Pixel integration blocked since Monday. Vendor support ticket #4521 escalated.',
      conversation_excerpts: [
        'Alex: The pixel fires correctly in dev but fails silently in staging. Could be a CSP issue.',
        'Jordan: Vendor confirmed API rate limits at 100 req/min. We need to batch our calls.',
      ],
    },
    {
      project_name: 'Executive Weekly KPI Report',
      status: 'Complete',
      dependency_owner: 'Web Analytics Team',
      blocker: 'None',
      action_items: [
        { task: 'Set up automated email distribution', assignee: 'Priya Patel' },
      ],
      expected_delivery_date: '2025-01-10',
      last_activity_date: '2025-01-10',
      last_update_summary: 'Dashboard deployed and shared with executive team. Automated refresh scheduled daily at 6am EST.',
      conversation_excerpts: [
        'Priya: Dashboard is live! Automated distribution set for Mon/Wed/Fri at 8am.',
      ],
    },
    {
      project_name: 'Taxonomy Standardization v2',
      status: 'Awaiting Input',
      dependency_owner: 'External',
      blocker: 'Waiting on agency to confirm naming conventions',
      action_items: [
        { task: 'Send follow-up to agency partner', assignee: 'Chris Thompson' },
        { task: 'Document current taxonomy gaps', assignee: 'Dana Nguyen' },
        { task: 'Prepare migration script once conventions confirmed', assignee: 'Mike Rodriguez' },
      ],
      expected_delivery_date: '2025-03-01',
      last_activity_date: '2025-01-12',
      last_update_summary: 'Agency partner meeting rescheduled to next Tuesday. Internal gap analysis 80% done.',
      conversation_excerpts: [
        'Chris: Agency pushed the meeting again. Targeting Tuesday for final naming convention alignment.',
        'Dana: I have documented 23 taxonomy inconsistencies across the paid media campaigns.',
      ],
    },
    {
      project_name: 'Real-Time Bidding Dashboard',
      status: 'Not Started',
      dependency_owner: 'Paid Media Team',
      blocker: 'Requirements gathering not yet initiated',
      action_items: [
        { task: 'Schedule kickoff meeting with programmatic team', assignee: 'Jordan Lee' },
      ],
      expected_delivery_date: '2025-04-01',
      last_activity_date: '2025-01-08',
      last_update_summary: 'Project added to Q1 backlog. Prioritization pending sprint planning.',
      conversation_excerpts: [
        'Jordan: Adding RTB dashboard to next sprint planning. Need to align with programmatic team first.',
      ],
    },
  ],
}

const DEFAULT_TEAM_CONFIGS: TeamConfig[] = [
  {
    team_name: 'Web Analytics',
    channels: [
      { name: '#dashboard-projects', enabled: true },
      { name: '#looker-requests', enabled: true },
      { name: '#general', enabled: false },
    ],
  },
  {
    team_name: 'Paid Media',
    channels: [
      { name: '#campaign-tracking', enabled: true },
      { name: '#taxonomy-requests', enabled: true },
      { name: '#general', enabled: false },
    ],
  },
]

// --- Utility Functions ---
function getStatusColor(status: string): string {
  const s = (status ?? '').toLowerCase()
  if (s.includes('progress')) return 'bg-[hsl(220,75%,50%)] text-white'
  if (s.includes('block')) return 'bg-[hsl(0,70%,50%)] text-white'
  if (s.includes('await') || s.includes('input')) return 'bg-[hsl(35,80%,50%)] text-white'
  if (s.includes('complete')) return 'bg-[hsl(160,65%,40%)] text-white'
  if (s.includes('not started')) return 'bg-muted text-muted-foreground'
  return 'bg-secondary text-secondary-foreground'
}

function getOwnerColor(owner: string): string {
  const o = (owner ?? '').toLowerCase()
  if (o.includes('web analytics')) return 'bg-[hsl(280,55%,55%)] text-white'
  if (o.includes('paid media')) return 'bg-[hsl(220,75%,50%)] text-white'
  if (o.includes('external')) return 'bg-muted text-muted-foreground'
  return 'bg-secondary text-secondary-foreground'
}

function formatDate(dateStr: string): string {
  if (!dateStr) return '--'
  try {
    const d = new Date(dateStr)
    if (isNaN(d.getTime())) return dateStr
    return d.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' })
  } catch {
    return dateStr
  }
}

function formatTimestamp(ts: string): string {
  if (!ts) return '--'
  try {
    const d = new Date(ts)
    if (isNaN(d.getTime())) return ts
    return d.toLocaleString('en-US', { month: 'short', day: 'numeric', year: 'numeric', hour: 'numeric', minute: '2-digit' })
  } catch {
    return ts
  }
}

function renderMarkdown(text: string) {
  if (!text) return null
  return (
    <div className="space-y-1">
      {text.split('\n').map((line, i) => {
        if (line.startsWith('### '))
          return <h4 key={i} className="font-semibold text-sm mt-2 mb-0.5">{line.slice(4)}</h4>
        if (line.startsWith('## '))
          return <h3 key={i} className="font-semibold text-sm mt-2 mb-0.5">{line.slice(3)}</h3>
        if (line.startsWith('# '))
          return <h2 key={i} className="font-bold text-base mt-3 mb-1">{line.slice(2)}</h2>
        if (line.startsWith('- ') || line.startsWith('* '))
          return <li key={i} className="ml-4 list-disc text-xs leading-relaxed">{formatInline(line.slice(2))}</li>
        if (/^\d+\.\s/.test(line))
          return <li key={i} className="ml-4 list-decimal text-xs leading-relaxed">{formatInline(line.replace(/^\d+\.\s/, ''))}</li>
        if (!line.trim()) return <div key={i} className="h-0.5" />
        return <p key={i} className="text-xs leading-relaxed">{formatInline(line)}</p>
      })}
    </div>
  )
}

function formatInline(text: string) {
  const parts = text.split(/\*\*(.*?)\*\*/g)
  if (parts.length === 1) return text
  return parts.map((part, i) =>
    i % 2 === 1 ? <strong key={i} className="font-semibold">{part}</strong> : part
  )
}

function exportToCsv(projects: Project[], filename: string) {
  if (!Array.isArray(projects) || projects.length === 0) return
  const headers = ['Project Name', 'Status', 'Ball In Court', 'Blocker', 'Expected Delivery', 'Last Activity', 'Last Update Summary', 'Action Items']
  const rows = projects.map(p => [
    `"${(p.project_name ?? '').replace(/"/g, '""')}"`,
    `"${(p.status ?? '').replace(/"/g, '""')}"`,
    `"${(p.dependency_owner ?? '').replace(/"/g, '""')}"`,
    `"${(p.blocker ?? '').replace(/"/g, '""')}"`,
    `"${(p.expected_delivery_date ?? '').replace(/"/g, '""')}"`,
    `"${(p.last_activity_date ?? '').replace(/"/g, '""')}"`,
    `"${(p.last_update_summary ?? '').replace(/"/g, '""')}"`,
    `"${(Array.isArray(p.action_items) ? p.action_items.map(a => `${a.task} (${a.assignee})`).join('; ') : '').replace(/"/g, '""')}"`,
  ])
  const csv = [headers.join(','), ...rows.map(r => r.join(','))].join('\n')
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' })
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = url
  link.download = filename
  link.click()
  URL.revokeObjectURL(url)
}

// --- Sub Components ---

function SidebarNav({ activeTab, onTabChange }: { activeTab: string; onTabChange: (t: string) => void }) {
  return (
    <div className="w-56 bg-[hsl(220,14%,95%)] border-r border-[hsl(220,14%,90%)] flex flex-col h-full">
      <div className="p-4 border-b border-[hsl(220,14%,90%)]">
        <div className="flex items-center gap-2">
          <div className="w-7 h-7 rounded bg-[hsl(220,75%,50%)] flex items-center justify-center">
            <HiOutlineClipboardList className="w-4 h-4 text-white" />
          </div>
          <span className="font-semibold text-sm text-foreground tracking-tight">Project Tracker</span>
        </div>
      </div>
      <nav className="flex-1 p-2 space-y-0.5">
        <button
          onClick={() => onTabChange('dashboard')}
          className={`w-full flex items-center gap-2.5 px-3 py-2 text-xs font-medium rounded-sm transition-colors ${activeTab === 'dashboard' ? 'bg-[hsl(220,75%,50%)] text-white' : 'text-foreground hover:bg-[hsl(220,10%,90%)]'}`}
        >
          <MdDashboard className="w-4 h-4" />
          Dashboard
        </button>
        <button
          onClick={() => onTabChange('settings')}
          className={`w-full flex items-center gap-2.5 px-3 py-2 text-xs font-medium rounded-sm transition-colors ${activeTab === 'settings' ? 'bg-[hsl(220,75%,50%)] text-white' : 'text-foreground hover:bg-[hsl(220,10%,90%)]'}`}
        >
          <HiOutlineCog className="w-4 h-4" />
          Channel Settings
        </button>
      </nav>
      <div className="p-3 border-t border-[hsl(220,14%,90%)]">
        <div className="text-[10px] text-muted-foreground leading-tight">
          <div className="flex items-center gap-1.5 mb-1">
            <FiActivity className="w-3 h-3" />
            <span className="font-medium">Agent Cluster</span>
          </div>
          <div className="ml-4.5 space-y-0.5">
            <div className="flex items-center gap-1">
              <span className="w-1.5 h-1.5 rounded-full bg-[hsl(160,65%,40%)]" />
              Coordinator
            </div>
            <div className="flex items-center gap-1">
              <span className="w-1.5 h-1.5 rounded-full bg-[hsl(160,65%,40%)]" />
              Teams Reader
            </div>
            <div className="flex items-center gap-1">
              <span className="w-1.5 h-1.5 rounded-full bg-[hsl(160,65%,40%)]" />
              Status Analyzer
            </div>
          </div>
        </div>
      </div>
    </div>
  )
}

function SummaryCards({ summary }: { summary: TrackerSummary | null }) {
  if (!summary) return null
  return (
    <div className="grid grid-cols-4 gap-3">
      <Card className="border border-border rounded-sm shadow-none">
        <CardContent className="p-3">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-[10px] text-muted-foreground uppercase tracking-wide font-medium">Total Projects</p>
              <p className="text-2xl font-bold text-foreground leading-none mt-1">{summary.total_projects ?? 0}</p>
            </div>
            <div className="w-8 h-8 rounded-sm bg-[hsl(220,75%,50%)]/10 flex items-center justify-center">
              <HiOutlineViewGrid className="w-4 h-4 text-[hsl(220,75%,50%)]" />
            </div>
          </div>
        </CardContent>
      </Card>
      <Card className="border border-border rounded-sm shadow-none">
        <CardContent className="p-3">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-[10px] text-muted-foreground uppercase tracking-wide font-medium">Channels Scanned</p>
              <p className="text-2xl font-bold text-foreground leading-none mt-1">{summary.total_channels_scanned ?? 0}</p>
            </div>
            <div className="w-8 h-8 rounded-sm bg-[hsl(160,65%,40%)]/10 flex items-center justify-center">
              <FiHash className="w-4 h-4 text-[hsl(160,65%,40%)]" />
            </div>
          </div>
        </CardContent>
      </Card>
      <Card className="border border-border rounded-sm shadow-none">
        <CardContent className="p-3">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-[10px] text-muted-foreground uppercase tracking-wide font-medium">Messages Analyzed</p>
              <p className="text-2xl font-bold text-foreground leading-none mt-1">{summary.total_messages_analyzed ?? 0}</p>
            </div>
            <div className="w-8 h-8 rounded-sm bg-[hsl(280,55%,55%)]/10 flex items-center justify-center">
              <FiMessageSquare className="w-4 h-4 text-[hsl(280,55%,55%)]" />
            </div>
          </div>
        </CardContent>
      </Card>
      <Card className="border border-border rounded-sm shadow-none">
        <CardContent className="p-3">
          <div className="flex items-center justify-between">
            <div>
              <p className="text-[10px] text-muted-foreground uppercase tracking-wide font-medium">Generated At</p>
              <p className="text-sm font-semibold text-foreground leading-tight mt-1">{formatTimestamp(summary.generated_at ?? '')}</p>
            </div>
            <div className="w-8 h-8 rounded-sm bg-[hsl(35,80%,50%)]/10 flex items-center justify-center">
              <HiOutlineClock className="w-4 h-4 text-[hsl(35,80%,50%)]" />
            </div>
          </div>
        </CardContent>
      </Card>
    </div>
  )
}

function ExpandedRow({ project }: { project: Project }) {
  const actionItems = Array.isArray(project?.action_items) ? project.action_items : []
  const excerpts = Array.isArray(project?.conversation_excerpts) ? project.conversation_excerpts : []
  return (
    <div className="bg-[hsl(220,15%,97%)] border-t border-border px-6 py-4">
      <div className="grid grid-cols-3 gap-4">
        <div>
          <h4 className="text-[10px] uppercase tracking-wide font-semibold text-muted-foreground mb-2 flex items-center gap-1">
            <HiOutlineClipboardList className="w-3 h-3" />
            Action Items ({actionItems.length})
          </h4>
          {actionItems.length === 0 ? (
            <p className="text-xs text-muted-foreground">No action items</p>
          ) : (
            <div className="space-y-1.5">
              {actionItems.map((item, idx) => (
                <div key={idx} className="flex items-start gap-2 text-xs">
                  <span className="w-4 h-4 rounded-sm bg-[hsl(220,75%,50%)]/10 flex items-center justify-center flex-shrink-0 mt-0.5">
                    <span className="text-[9px] font-bold text-[hsl(220,75%,50%)]">{idx + 1}</span>
                  </span>
                  <div>
                    <p className="text-foreground leading-tight">{item?.task ?? ''}</p>
                    <p className="text-muted-foreground mt-0.5 flex items-center gap-1">
                      <HiOutlineUser className="w-3 h-3" />
                      {item?.assignee ?? 'Unassigned'}
                    </p>
                  </div>
                </div>
              ))}
            </div>
          )}
        </div>
        <div>
          <h4 className="text-[10px] uppercase tracking-wide font-semibold text-muted-foreground mb-2 flex items-center gap-1">
            <HiOutlineDocumentText className="w-3 h-3" />
            Last Update Summary
          </h4>
          <div className="text-xs text-foreground leading-relaxed">
            {renderMarkdown(project?.last_update_summary ?? '')}
          </div>
        </div>
        <div>
          <h4 className="text-[10px] uppercase tracking-wide font-semibold text-muted-foreground mb-2 flex items-center gap-1">
            <HiOutlineChat className="w-3 h-3" />
            Conversation Excerpts ({excerpts.length})
          </h4>
          {excerpts.length === 0 ? (
            <p className="text-xs text-muted-foreground">No excerpts captured</p>
          ) : (
            <div className="space-y-1.5">
              {excerpts.map((excerpt, idx) => (
                <div key={idx} className="text-xs text-foreground bg-white border border-border rounded-sm p-2 leading-relaxed">
                  {excerpt ?? ''}
                </div>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  )
}

function TrackerTable({
  projects,
  sortField,
  sortDir,
  onSort,
  expandedRows,
  onToggleExpand,
}: {
  projects: Project[]
  sortField: SortField
  sortDir: SortDir
  onSort: (field: SortField) => void
  expandedRows: Set<number>
  onToggleExpand: (idx: number) => void
}) {
  const safeProjects = Array.isArray(projects) ? projects : []

  function SortHeader({ field, label }: { field: SortField; label: string }) {
    const isActive = sortField === field
    return (
      <button
        onClick={() => onSort(field)}
        className="flex items-center gap-1 text-[10px] uppercase tracking-wide font-semibold text-muted-foreground hover:text-foreground transition-colors"
      >
        {label}
        {isActive ? (
          sortDir === 'asc' ? <HiOutlineChevronUp className="w-3 h-3" /> : <HiOutlineChevronDown className="w-3 h-3" />
        ) : (
          <HiOutlineChevronDown className="w-3 h-3 opacity-30" />
        )}
      </button>
    )
  }

  if (safeProjects.length === 0) {
    return (
      <Card className="border border-border rounded-sm shadow-none">
        <CardContent className="p-12 text-center">
          <HiOutlineClipboardList className="w-12 h-12 text-muted-foreground mx-auto mb-3 opacity-40" />
          <p className="text-sm font-medium text-foreground mb-1">No tracker generated yet</p>
          <p className="text-xs text-muted-foreground">Click &quot;Generate Project Tracker&quot; to scan your Teams channels.</p>
        </CardContent>
      </Card>
    )
  }

  return (
    <Card className="border border-border rounded-sm shadow-none overflow-hidden">
      <div className="overflow-x-auto">
        <table className="w-full text-xs">
          <thead>
            <tr className="border-b border-border bg-[hsl(220,14%,95%)]">
              <th className="w-8 px-3 py-2.5" />
              <th className="text-left px-3 py-2.5"><SortHeader field="project_name" label="Project Name" /></th>
              <th className="text-left px-3 py-2.5"><SortHeader field="status" label="Status" /></th>
              <th className="text-left px-3 py-2.5"><SortHeader field="dependency_owner" label="Ball In Court" /></th>
              <th className="text-left px-3 py-2.5 min-w-[180px]">
                <span className="text-[10px] uppercase tracking-wide font-semibold text-muted-foreground">Blocker</span>
              </th>
              <th className="text-left px-3 py-2.5"><SortHeader field="expected_delivery_date" label="Expected Date" /></th>
              <th className="text-left px-3 py-2.5"><SortHeader field="last_activity_date" label="Last Activity" /></th>
            </tr>
          </thead>
          <tbody>
            {safeProjects.map((project, idx) => {
              const isExpanded = expandedRows.has(idx)
              return (
                <React.Fragment key={idx}>
                  <tr
                    className="border-b border-border hover:bg-[hsl(220,15%,97%)] cursor-pointer transition-colors"
                    onClick={() => onToggleExpand(idx)}
                  >
                    <td className="px-3 py-2.5 text-center">
                      {isExpanded ? (
                        <HiOutlineChevronDown className="w-3.5 h-3.5 text-muted-foreground" />
                      ) : (
                        <HiOutlineChevronRight className="w-3.5 h-3.5 text-muted-foreground" />
                      )}
                    </td>
                    <td className="px-3 py-2.5 font-medium text-foreground max-w-[220px]">
                      <span className="truncate block">{project?.project_name ?? 'Untitled'}</span>
                    </td>
                    <td className="px-3 py-2.5">
                      <Badge className={`${getStatusColor(project?.status ?? '')} text-[10px] font-medium rounded-sm px-2 py-0.5`}>
                        {project?.status ?? 'Unknown'}
                      </Badge>
                    </td>
                    <td className="px-3 py-2.5">
                      <Badge className={`${getOwnerColor(project?.dependency_owner ?? '')} text-[10px] font-medium rounded-sm px-2 py-0.5`}>
                        {project?.dependency_owner ?? 'Unknown'}
                      </Badge>
                    </td>
                    <td className="px-3 py-2.5 text-muted-foreground max-w-[220px]">
                      <span className="truncate block">{project?.blocker ?? 'None'}</span>
                    </td>
                    <td className="px-3 py-2.5 text-foreground whitespace-nowrap">
                      <span className="flex items-center gap-1">
                        <HiOutlineCalendar className="w-3 h-3 text-muted-foreground" />
                        {formatDate(project?.expected_delivery_date ?? '')}
                      </span>
                    </td>
                    <td className="px-3 py-2.5 text-muted-foreground whitespace-nowrap">
                      {formatDate(project?.last_activity_date ?? '')}
                    </td>
                  </tr>
                  {isExpanded && (
                    <tr>
                      <td colSpan={7} className="p-0">
                        <ExpandedRow project={project} />
                      </td>
                    </tr>
                  )}
                </React.Fragment>
              )
            })}
          </tbody>
        </table>
      </div>
    </Card>
  )
}

function LoadingSkeleton() {
  return (
    <Card className="border border-border rounded-sm shadow-none overflow-hidden">
      <div className="p-0">
        <div className="bg-[hsl(220,14%,95%)] h-10 border-b border-border" />
        {[1, 2, 3, 4].map((i) => (
          <div key={i} className="flex items-center gap-4 px-4 py-3 border-b border-border">
            <Skeleton className="h-4 w-4 rounded-sm" />
            <Skeleton className="h-4 w-48 rounded-sm" />
            <Skeleton className="h-5 w-20 rounded-sm" />
            <Skeleton className="h-5 w-28 rounded-sm" />
            <Skeleton className="h-4 w-40 rounded-sm" />
            <Skeleton className="h-4 w-20 rounded-sm" />
            <Skeleton className="h-4 w-20 rounded-sm" />
          </div>
        ))}
      </div>
    </Card>
  )
}

function ChannelSettingsScreen({
  teamConfigs,
  onUpdateTeamConfigs,
}: {
  teamConfigs: TeamConfig[]
  onUpdateTeamConfigs: (configs: TeamConfig[]) => void
}) {
  const safeConfigs = Array.isArray(teamConfigs) ? teamConfigs : []
  const [saved, setSaved] = useState(false)

  const handleToggleChannel = (teamIdx: number, chanIdx: number) => {
    const updated = safeConfigs.map((team, ti) => {
      if (ti !== teamIdx) return team
      return {
        ...team,
        channels: team.channels.map((ch, ci) => {
          if (ci !== chanIdx) return ch
          return { ...ch, enabled: !ch.enabled }
        }),
      }
    })
    onUpdateTeamConfigs(updated)
  }

  const handleToggleAll = (teamIdx: number, enabled: boolean) => {
    const updated = safeConfigs.map((team, ti) => {
      if (ti !== teamIdx) return team
      return {
        ...team,
        channels: team.channels.map(ch => ({ ...ch, enabled })),
      }
    })
    onUpdateTeamConfigs(updated)
  }

  const handleSave = () => {
    try {
      localStorage.setItem('pdt_channel_configs', JSON.stringify(safeConfigs))
      setSaved(true)
      setTimeout(() => setSaved(false), 2000)
    } catch {
      // localStorage unavailable
    }
  }

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <div>
          <h2 className="text-sm font-semibold text-foreground">Channel Configuration</h2>
          <p className="text-xs text-muted-foreground mt-0.5">Select which Microsoft Teams channels to scan for project updates.</p>
        </div>
        <div className="flex items-center gap-2">
          <div className="flex items-center gap-1.5 text-xs text-[hsl(160,65%,40%)]">
            <HiOutlineStatusOnline className="w-3.5 h-3.5" />
            <span className="font-medium">MS Teams Connected</span>
          </div>
        </div>
      </div>

      <div className="grid grid-cols-2 gap-3">
        {safeConfigs.map((team, teamIdx) => {
          const safeChannels = Array.isArray(team?.channels) ? team.channels : []
          const allEnabled = safeChannels.length > 0 && safeChannels.every(ch => ch.enabled)
          const someEnabled = safeChannels.some(ch => ch.enabled)
          return (
            <Card key={teamIdx} className="border border-border rounded-sm shadow-none">
              <CardHeader className="p-3 pb-2">
                <div className="flex items-center justify-between">
                  <CardTitle className="text-xs font-semibold flex items-center gap-1.5">
                    <FiDatabase className="w-3.5 h-3.5 text-[hsl(220,75%,50%)]" />
                    {team?.team_name ?? `Team ${teamIdx + 1}`}
                  </CardTitle>
                  <button
                    onClick={() => handleToggleAll(teamIdx, !allEnabled)}
                    className="text-[10px] text-[hsl(220,75%,50%)] hover:underline font-medium"
                  >
                    {allEnabled ? 'Deselect All' : 'Select All'}
                  </button>
                </div>
              </CardHeader>
              <CardContent className="p-3 pt-0 space-y-2">
                {safeChannels.map((ch, chanIdx) => (
                  <div key={chanIdx} className="flex items-center gap-2">
                    <Checkbox
                      id={`ch-${teamIdx}-${chanIdx}`}
                      checked={ch.enabled}
                      onCheckedChange={() => handleToggleChannel(teamIdx, chanIdx)}
                      className="rounded-sm"
                    />
                    <Label htmlFor={`ch-${teamIdx}-${chanIdx}`} className="text-xs font-normal cursor-pointer">
                      {ch?.name ?? `Channel ${chanIdx + 1}`}
                    </Label>
                  </div>
                ))}
              </CardContent>
            </Card>
          )
        })}
      </div>

      <div className="flex items-center gap-3">
        <Button onClick={handleSave} size="sm" className="rounded-sm text-xs h-8 px-4 bg-[hsl(220,75%,50%)] hover:bg-[hsl(220,75%,45%)]">
          Save Configuration
        </Button>
        {saved && (
          <span className="text-xs text-[hsl(160,65%,40%)] flex items-center gap-1">
            <HiOutlineCheckCircle className="w-3.5 h-3.5" />
            Configuration saved
          </span>
        )}
      </div>
    </div>
  )
}

// --- Main Page ---
export default function Page() {
  const [activeTab, setActiveTab] = useState<string>('dashboard')
  const [trackerData, setTrackerData] = useState<TrackerData | null>(null)
  const [loading, setLoading] = useState(false)
  const [loadingPhase, setLoadingPhase] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [sampleMode, setSampleMode] = useState(false)
  const [statusFilter, setStatusFilter] = useState('all')
  const [ownerFilter, setOwnerFilter] = useState('all')
  const [searchQuery, setSearchQuery] = useState('')
  const [sortField, setSortField] = useState<SortField>('project_name')
  const [sortDir, setSortDir] = useState<SortDir>('asc')
  const [expandedRows, setExpandedRows] = useState<Set<number>>(new Set())
  const [teamConfigs, setTeamConfigs] = useState<TeamConfig[]>(DEFAULT_TEAM_CONFIGS)
  const [sessionId, setSessionId] = useState<string | null>(null)
  const [activeAgentId, setActiveAgentId] = useState<string | null>(null)
  const [lastRefreshed, setLastRefreshed] = useState<string | null>(null)
  const [showActivityPanel, setShowActivityPanel] = useState(false)

  const agentEvents = useLyzrAgentEvents(sessionId ?? '')

  // Load persisted data on mount
  useEffect(() => {
    try {
      const savedConfigs = localStorage.getItem('pdt_channel_configs')
      if (savedConfigs) {
        const parsed = JSON.parse(savedConfigs)
        if (Array.isArray(parsed)) setTeamConfigs(parsed)
      }
      const savedTracker = localStorage.getItem('pdt_tracker_data')
      if (savedTracker) {
        const parsed = JSON.parse(savedTracker)
        if (parsed && parsed.projects) {
          setTrackerData(parsed)
          setLastRefreshed(parsed.tracker_summary?.generated_at ?? null)
        }
      }
    } catch {
      // ignore
    }
  }, [])

  const parseResponseData = useCallback((result: AIAgentResponse): TrackerData | null => {
    let data: any = result?.response?.result
    if (data && typeof data === 'object' && Array.isArray(data.projects)) {
      return data as TrackerData
    }

    // Try deeper parsing
    if (data && typeof data === 'object' && data.result && typeof data.result === 'object' && Array.isArray(data.result.projects)) {
      return data.result as TrackerData
    }

    // Fallback: parseLLMJson
    try {
      const parsed = parseLLMJson(result?.raw_response || result?.response)
      if (parsed && typeof parsed === 'object') {
        if (Array.isArray(parsed.projects)) return parsed as TrackerData
        if (parsed.result && Array.isArray(parsed.result.projects)) return parsed.result as TrackerData
      }
    } catch {
      // ignore
    }

    // Try text field
    try {
      const textVal = result?.response?.result?.text || result?.response?.message
      if (typeof textVal === 'string') {
        const parsed = parseLLMJson(textVal)
        if (parsed && typeof parsed === 'object' && Array.isArray(parsed.projects)) return parsed as TrackerData
      }
    } catch {
      // ignore
    }

    return null
  }, [])

  const handleGenerate = useCallback(async () => {
    setLoading(true)
    setError(null)
    setExpandedRows(new Set())
    setLoadingPhase('Connecting to Microsoft Teams...')
    setActiveAgentId(MANAGER_AGENT_ID)

    try {
      const phaseTimer1 = setTimeout(() => setLoadingPhase('Fetching channel messages...'), 3000)
      const phaseTimer2 = setTimeout(() => setLoadingPhase('Analyzing conversations for project data...'), 8000)
      const phaseTimer3 = setTimeout(() => setLoadingPhase('Extracting statuses, blockers, and action items...'), 14000)

      const result = await callAIAgent(AGENT_MESSAGE, MANAGER_AGENT_ID)

      clearTimeout(phaseTimer1)
      clearTimeout(phaseTimer2)
      clearTimeout(phaseTimer3)

      if (result?.session_id) {
        setSessionId(result.session_id)
      }

      if (result.success) {
        const parsed = parseResponseData(result)
        if (parsed) {
          setTrackerData(parsed)
          setLastRefreshed(parsed.tracker_summary?.generated_at ?? new Date().toISOString())
          try {
            localStorage.setItem('pdt_tracker_data', JSON.stringify(parsed))
          } catch {
            // ignore
          }
        } else {
          setError('Response received but could not parse project data. Try generating again.')
        }
      } else {
        setError(result.error || result.response?.message || 'Failed to generate tracker. Please try again.')
      }
    } catch (e) {
      setError(e instanceof Error ? e.message : 'An unexpected error occurred.')
    } finally {
      setLoading(false)
      setLoadingPhase('')
      setActiveAgentId(null)
    }
  }, [parseResponseData])

  // Display data: sample mode uses SAMPLE_DATA, otherwise trackerData
  const displayData = sampleMode ? SAMPLE_DATA : trackerData

  // Filtering
  const filteredProjects = useMemo(() => {
    const projects = Array.isArray(displayData?.projects) ? displayData.projects : []
    return projects.filter(p => {
      if (statusFilter !== 'all') {
        if ((p?.status ?? '').toLowerCase() !== statusFilter.toLowerCase()) return false
      }
      if (ownerFilter !== 'all') {
        if (!(p?.dependency_owner ?? '').toLowerCase().includes(ownerFilter.toLowerCase())) return false
      }
      if (searchQuery.trim()) {
        const q = searchQuery.trim().toLowerCase()
        const name = (p?.project_name ?? '').toLowerCase()
        const blocker = (p?.blocker ?? '').toLowerCase()
        const summary = (p?.last_update_summary ?? '').toLowerCase()
        if (!name.includes(q) && !blocker.includes(q) && !summary.includes(q)) return false
      }
      return true
    })
  }, [displayData, statusFilter, ownerFilter, searchQuery])

  // Sorting
  const sortedProjects = useMemo(() => {
    const sorted = [...filteredProjects]
    sorted.sort((a, b) => {
      const aVal = (a?.[sortField] ?? '') as string
      const bVal = (b?.[sortField] ?? '') as string
      const cmp = aVal.localeCompare(bVal)
      return sortDir === 'asc' ? cmp : -cmp
    })
    return sorted
  }, [filteredProjects, sortField, sortDir])

  const handleSort = (field: SortField) => {
    if (sortField === field) {
      setSortDir(prev => (prev === 'asc' ? 'desc' : 'asc'))
    } else {
      setSortField(field)
      setSortDir('asc')
    }
    setExpandedRows(new Set())
  }

  const handleToggleExpand = (idx: number) => {
    setExpandedRows(prev => {
      const next = new Set(prev)
      if (next.has(idx)) {
        next.delete(idx)
      } else {
        next.add(idx)
      }
      return next
    })
  }

  const handleExportCsv = () => {
    exportToCsv(sortedProjects, `project-tracker-${new Date().toISOString().slice(0, 10)}.csv`)
  }

  return (
    <div className="flex h-screen bg-background text-foreground font-sans" style={{ lineHeight: '1.3', letterSpacing: '0em' }}>
      {/* Sidebar */}
      <SidebarNav activeTab={activeTab} onTabChange={setActiveTab} />

      {/* Main */}
      <div className="flex-1 flex flex-col min-w-0">
        {/* Header */}
        <header className="h-12 border-b border-border bg-card flex items-center justify-between px-5 flex-shrink-0">
          <div className="flex items-center gap-3">
            <h1 className="text-sm font-bold text-foreground tracking-tight">Project Dashboard Tracker</h1>
            {lastRefreshed && !sampleMode && (
              <span className="text-[10px] text-muted-foreground flex items-center gap-1">
                <HiOutlineClock className="w-3 h-3" />
                Last refreshed: {formatTimestamp(lastRefreshed)}
              </span>
            )}
          </div>
          <div className="flex items-center gap-3">
            <div className="flex items-center gap-2">
              <Label htmlFor="sample-toggle" className="text-[10px] text-muted-foreground font-medium uppercase tracking-wide">Sample Data</Label>
              <Switch
                id="sample-toggle"
                checked={sampleMode}
                onCheckedChange={setSampleMode}
                className="h-4 w-8"
              />
            </div>
            <Button
              variant="outline"
              size="sm"
              onClick={() => setShowActivityPanel(prev => !prev)}
              className="rounded-sm text-[10px] h-7 px-2 border-border"
            >
              <FiActivity className="w-3 h-3 mr-1" />
              Agent Activity
            </Button>
          </div>
        </header>

        {/* Content */}
        <div className="flex-1 flex min-h-0">
          <ScrollArea className="flex-1">
            <div className="p-5 space-y-4">
              {activeTab === 'dashboard' && (
                <>
                  {/* Generate Button + Filters */}
                  <div className="flex items-center justify-between gap-3">
                    <div className="flex items-center gap-2 flex-1">
                      <Button
                        onClick={handleGenerate}
                        disabled={loading}
                        size="sm"
                        className="rounded-sm text-xs h-8 px-4 bg-[hsl(220,75%,50%)] hover:bg-[hsl(220,75%,45%)] flex-shrink-0"
                      >
                        {loading ? (
                          <>
                            <MdOutlineSync className="w-3.5 h-3.5 mr-1.5 animate-spin" />
                            Scanning...
                          </>
                        ) : (
                          <>
                            <HiOutlineRefresh className="w-3.5 h-3.5 mr-1.5" />
                            Generate Project Tracker
                          </>
                        )}
                      </Button>

                      <Separator orientation="vertical" className="h-6" />

                      <div className="flex items-center gap-1.5">
                        <HiOutlineFilter className="w-3.5 h-3.5 text-muted-foreground" />
                        <Select value={statusFilter} onValueChange={setStatusFilter}>
                          <SelectTrigger className="h-7 w-[130px] text-xs rounded-sm border-border">
                            <SelectValue placeholder="Status" />
                          </SelectTrigger>
                          <SelectContent className="rounded-sm">
                            <SelectItem value="all" className="text-xs">All Statuses</SelectItem>
                            <SelectItem value="in progress" className="text-xs">In Progress</SelectItem>
                            <SelectItem value="blocked" className="text-xs">Blocked</SelectItem>
                            <SelectItem value="awaiting input" className="text-xs">Awaiting Input</SelectItem>
                            <SelectItem value="complete" className="text-xs">Complete</SelectItem>
                            <SelectItem value="not started" className="text-xs">Not Started</SelectItem>
                          </SelectContent>
                        </Select>

                        <Select value={ownerFilter} onValueChange={setOwnerFilter}>
                          <SelectTrigger className="h-7 w-[150px] text-xs rounded-sm border-border">
                            <SelectValue placeholder="Owner" />
                          </SelectTrigger>
                          <SelectContent className="rounded-sm">
                            <SelectItem value="all" className="text-xs">All Owners</SelectItem>
                            <SelectItem value="web analytics" className="text-xs">Web Analytics Team</SelectItem>
                            <SelectItem value="paid media" className="text-xs">Paid Media Team</SelectItem>
                            <SelectItem value="external" className="text-xs">External</SelectItem>
                          </SelectContent>
                        </Select>
                      </div>

                      <div className="relative flex-1 max-w-[220px]">
                        <HiOutlineSearch className="w-3.5 h-3.5 absolute left-2 top-1/2 -translate-y-1/2 text-muted-foreground" />
                        <Input
                          placeholder="Search projects..."
                          value={searchQuery}
                          onChange={(e) => setSearchQuery(e.target.value)}
                          className="h-7 text-xs pl-7 rounded-sm border-border"
                        />
                      </div>
                    </div>

                    {(Array.isArray(displayData?.projects) && displayData.projects.length > 0) && (
                      <Button
                        variant="outline"
                        size="sm"
                        onClick={handleExportCsv}
                        className="rounded-sm text-xs h-7 px-3 border-border flex-shrink-0"
                      >
                        <HiOutlineDownload className="w-3.5 h-3.5 mr-1" />
                        Export CSV
                      </Button>
                    )}
                  </div>

                  {/* Loading Phase */}
                  {loading && loadingPhase && (
                    <div className="flex items-center gap-2 text-xs text-[hsl(220,75%,50%)]">
                      <MdOutlineSync className="w-3.5 h-3.5 animate-spin" />
                      <span>{loadingPhase}</span>
                    </div>
                  )}

                  {/* Error */}
                  {error && (
                    <Card className="border border-[hsl(0,70%,50%)]/30 rounded-sm shadow-none bg-[hsl(0,70%,50%)]/5">
                      <CardContent className="p-3 flex items-center gap-2">
                        <HiOutlineExclamationCircle className="w-4 h-4 text-[hsl(0,70%,50%)] flex-shrink-0" />
                        <p className="text-xs text-[hsl(0,70%,50%)]">{error}</p>
                        <Button
                          variant="outline"
                          size="sm"
                          onClick={handleGenerate}
                          className="ml-auto rounded-sm text-[10px] h-6 px-2 border-[hsl(0,70%,50%)]/30 text-[hsl(0,70%,50%)]"
                        >
                          Retry
                        </Button>
                      </CardContent>
                    </Card>
                  )}

                  {/* Summary Cards */}
                  {displayData?.tracker_summary && (
                    <SummaryCards summary={displayData.tracker_summary} />
                  )}

                  {/* Table or Loading or Empty */}
                  {loading ? (
                    <LoadingSkeleton />
                  ) : (
                    <TrackerTable
                      projects={sortedProjects}
                      sortField={sortField}
                      sortDir={sortDir}
                      onSort={handleSort}
                      expandedRows={expandedRows}
                      onToggleExpand={handleToggleExpand}
                    />
                  )}

                  {/* Filter result count */}
                  {displayData && !loading && (
                    <div className="flex items-center justify-between text-[10px] text-muted-foreground">
                      <span>
                        Showing {sortedProjects.length} of {Array.isArray(displayData?.projects) ? displayData.projects.length : 0} projects
                        {(statusFilter !== 'all' || ownerFilter !== 'all' || searchQuery.trim()) && ' (filtered)'}
                      </span>
                      {sortedProjects.length > 0 && (
                        <button
                          onClick={() => {
                            if (expandedRows.size === sortedProjects.length) {
                              setExpandedRows(new Set())
                            } else {
                              setExpandedRows(new Set(sortedProjects.map((_, i) => i)))
                            }
                          }}
                          className="flex items-center gap-1 hover:text-foreground transition-colors"
                        >
                          <HiOutlineArrowsExpand className="w-3 h-3" />
                          {expandedRows.size === sortedProjects.length ? 'Collapse All' : 'Expand All'}
                        </button>
                      )}
                    </div>
                  )}
                </>
              )}

              {activeTab === 'settings' && (
                <ChannelSettingsScreen
                  teamConfigs={teamConfigs}
                  onUpdateTeamConfigs={setTeamConfigs}
                />
              )}
            </div>
          </ScrollArea>

          {/* Agent Activity Panel */}
          {showActivityPanel && (
            <div className="w-80 border-l border-border bg-card flex-shrink-0">
              <div className="p-3 border-b border-border flex items-center justify-between">
                <span className="text-xs font-semibold flex items-center gap-1.5">
                  <FiActivity className="w-3.5 h-3.5 text-[hsl(220,75%,50%)]" />
                  Agent Activity
                </span>
                <button
                  onClick={() => setShowActivityPanel(false)}
                  className="text-muted-foreground hover:text-foreground text-xs"
                >
                  Close
                </button>
              </div>
              <ScrollArea className="h-[calc(100vh-96px)]">
                <div className="p-2">
                  <AgentActivityPanel sessionId={sessionId ?? ''} />
                </div>
              </ScrollArea>
            </div>
          )}
        </div>
      </div>
    </div>
  )
}
